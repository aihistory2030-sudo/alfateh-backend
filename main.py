import datetime
from datetime import timedelta, timezone
import io
import json
import os
import re
import secrets
import uuid
from typing import Any, Dict, List, Optional
import truststore
truststore.inject_into_ssl()
import bcrypt
import jwt
from dotenv import load_dotenv
from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, Response, StreamingResponse
from pydantic import BaseModel
import time as _time
from collections import defaultdict as _defaultdict

from analytics_engine import compute_class_analytics
from database import DB_BACKEND, UPLOAD_DIR, get_db, init_db
from excel_engine import (
    build_sample_multi_sheet_raqmana_excel,
    build_sample_raqmana_excel,
    export_raqmana_excel_in_place,
    export_raqmana_workbook_in_place,
    parse_raqmana_excel,
    parse_raqmana_workbook,
)
from ocr_engine import scan_grade_sheet
from grader_engine import (
    evaluate_student_paper,
    regrade_single_answer,
    _extract_docx_text,
    _extract_pdf_text,
    detect_subject_from_text,
    detect_level_and_year_from_text,
    parse_rubric_structure,
    get_history_geo_split,
)
from remarks_engine import compute_student_average, generate_remark, parse_grade_value
from exam_builder_engine import generate_bem_exam, export_bem_exam_docx
from active_learning_engine import generate_active_learning_strategies
from lesson_plan_engine import generate_lesson_plan, export_lesson_plan_docx
from timetable_engine import scan_timetable_image

load_dotenv()

JWT_SECRET = os.getenv("JWT_SECRET", "alamati-algeria-dev-secret-2026")
JWT_ALGO = "HS256"

app = FastAPI(title="منصة الفاتح — للدكتور محمد فتحة", version="2.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.exception_handler(Exception)
async def _global_exception_handler(request: Request, exc: Exception):
    """Ensure unexpected 500 errors ALWAYS include CORS headers so browsers never show raw 'Failed to fetch'."""
    origin = request.headers.get("origin") or "*"
    return JSONResponse(
        status_code=500,
        content={"detail": f"حدث خطأ مؤقت في الخادم، يرجى المحاولة مرة أخرى ({type(exc).__name__})"},
        headers={
            "Access-Control-Allow-Origin": origin,
            "Access-Control-Allow-Credentials": "true",
        },
    )


def _send_welcome_email_bg(to_email: str, full_name: str, level: str = "middle", subject: str = "", via_google: bool = False):
    """Non-blocking background welcome email via Resend API or Gmail/SMTP (if configured in env)."""
    import threading
    import smtplib
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText

    resend_key = os.getenv("RESEND_API_KEY", "").strip()
    smtp_user = os.getenv("SMTP_USER", "").strip()
    smtp_pass = os.getenv("SMTP_PASS", "").strip()
    if not resend_key and not (smtp_user and smtp_pass):
        return

    level_ar = {"primary": "الطور الابتدائي", "middle": "الطور المتوسط", "high": "الطور الثانوي"}.get(level, "التعليم الجزائري")
    login_hint = (
        "تم تسجيل حسابك عبر <b>حساب Google (Gmail)</b> — يمكنك الدخول دائماً بضغطة واحدة عبر زر <b>الدخول السريع بحساب Google</b>."
        if via_google
        else "يمكنك تسجيل الدخول في أي وقت باستخدام <b>بريدك الإلكتروني وكلمة المرور</b> التي اخترتها، أو عبر زر <b>الدخول السريع بحساب Google</b>."
    )
    html_body = f"""
    <div dir="rtl" style="font-family:Tahoma,Arial,sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:24px;border-radius:16px;border:1px solid #e2e8f0;color:#0f172a;">
      <div style="background:#064e3b;color:#ffffff;padding:20px;border-radius:12px;text-align:center;">
        <h1 style="margin:0;font-size:22px;">مرحباً بك في منصة الفاتح التعليمية</h1>
        <p style="margin:6px 0 0;font-size:13px;color:#d1fae5;">للدكتور محمد فتحة — رفيق الأستاذ الجزائري الذكي</p>
      </div>
      <div style="background:#ffffff;padding:20px;border-radius:12px;margin-top:16px;border:1px solid #e2e8f0;line-height:1.9;">
        <p style="font-size:15px;">السلام عليكم ورحمة الله وبركاته، الأستاذ(ة) الفاضل(ة) <b>{full_name}</b>،</p>
        <p>يسعدنا انضمامك بنجاح إلى <b>منصة الفاتح التعليمية</b> ({level_ar}{(' — ' + subject) if subject else ''}).</p>
        <div style="background:#ecfdf5;border:1px solid #a7f3d0;padding:12px 16px;border-radius:10px;margin:14px 0;font-size:14px;">
          <b>بيانات الدخول الخاصة بك:</b><br/>
          • البريد المسجل: <b>{to_email}</b><br/>
          • {login_hint}
        </div>
        <p style="text-align:center;margin:20px 0;">
          <a href="https://fathamohamed.com" style="display:inline-block;background:#059669;color:#ffffff;text-decoration:none;padding:12px 26px;border-radius:10px;font-weight:bold;font-size:15px;">الدخول إلى منصة الفاتح الآن</a>
        </p>
        <p style="font-size:13px;color:#475569;">مع تمنياتنا لك بموسم دراسي موفق ومثمر.<br/>فريق منصة الفاتح التعليمية — الدكتور محمد فتحة</p>
      </div>
    </div>
    """
    subject_line = "مرحباً بك في منصة الفاتح التعليمية — تم تفعيل حسابك بنجاح"

    def _worker():
        try:
            if resend_key:
                import httpx as _httpx
                sender = os.getenv("EMAIL_FROM", "منصة الفاتح التعليمية <onboarding@resend.dev>").strip()
                _httpx.post(
                    "https://api.resend.com/emails",
                    headers={"Authorization": f"Bearer {resend_key}", "Content-Type": "application/json"},
                    json={"from": sender, "to": [to_email], "subject": subject_line, "html": html_body},
                    timeout=12.0,
                )
            elif smtp_user and smtp_pass:
                smtp_host = os.getenv("SMTP_HOST", "smtp.gmail.com").strip()
                smtp_port = int(os.getenv("SMTP_PORT", "587"))
                sender_name = os.getenv("EMAIL_FROM", f"منصة الفاتح التعليمية <{smtp_user}>").strip()
                msg = MIMEMultipart("alternative")
                msg["Subject"] = subject_line
                msg["From"] = sender_name
                msg["To"] = to_email
                msg["Reply-To"] = os.getenv("SUPPORT_EMAIL", "support@fathamohamed.com")
                msg["Auto-Submitted"] = "auto-generated"
                msg.attach(MIMEText(html_body, "html", "utf-8"))
                with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
                    server.starttls()
                    server.login(smtp_user, smtp_pass)
                    server.sendmail(smtp_user, [to_email], msg.as_string())
        except Exception:
            pass

    threading.Thread(target=_worker, daemon=True).start()

# ---------- Security Headers & Anti-Spam Rate Limiter ----------
_AUTH_RATE_BUCKETS: Dict[str, List[float]] = _defaultdict(list)


def _enforce_rate_limit(request: Request, bucket: str, max_hits: int, window_seconds: int = 600):
    fwd = (request.headers.get("x-forwarded-for") or "").split(",")[0].strip()
    ip = fwd or (request.client.host if request.client else "unknown")
    key = f"{bucket}:{ip}"
    now = _time.time()
    cutoff = now - window_seconds
    hits = [t for t in _AUTH_RATE_BUCKETS.get(key, []) if t > cutoff]
    if len(hits) >= max_hits:
        _AUTH_RATE_BUCKETS[key] = hits
        raise HTTPException(
            status_code=429,
            detail="تم تجاوز الحد المسموح من المحاولات، يرجى الانتظار بضع دقائق ثم المحاولة مجدداً.",
        )
    hits.append(now)
    _AUTH_RATE_BUCKETS[key] = hits


@app.middleware("http")
async def _security_headers_middleware(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "no-referrer"
    if request.url.path.startswith("/api/auth") or request.url.path.startswith("/api/admin"):
        response.headers["Cache-Control"] = "no-store"
    return response


USER_PUBLIC_COLS = (
    "id, full_name, email, phone, school_name, wilaya, level, subject, "
    "role, is_active, plan, scan_quota, scans_used, created_at"
)

CLASS_PUBLIC_COLS = (
    "id, user_id, name, subject, level, max_grade, has_test2, term, academic_year, "
    "original_filename, stored_excel_path, workbook_id, sheet_name, excel_mapping_json, created_at"
)


def sanitize_class_row(row) -> Dict[str, Any]:
    d = dict(row)
    d.pop("original_excel_blob", None)
    return d


OWNER_ADMIN_EMAIL = os.getenv("OWNER_ADMIN_EMAIL", "ai.history.2030@gmail.com").strip().lower()
OWNER_ADMIN_PASSWORD = os.getenv("OWNER_ADMIN_PASSWORD", "Alfateh@2026")


def seed_default_admin():
    with get_db() as conn:
        # Remove legacy demo/old admin accounts if they exist, keeping only Dr. Mohamed Fetha
        conn.execute(
            "DELETE FROM users WHERE lower(email) IN ('prof.demo@alamati.dz', 'admin@alamati.dz') AND lower(email) != ?",
            (OWNER_ADMIN_EMAIL,),
        )
        owner = conn.execute(
            "SELECT id, role FROM users WHERE lower(email) = ?", (OWNER_ADMIN_EMAIL,)
        ).fetchone()
        if not owner:
            conn.execute(
                """
                INSERT INTO users (full_name, email, password_hash, phone, school_name, wilaya, level, subject, role, is_active, plan, scan_quota)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'admin', 1, 'lifetime', 999999)
                """,
                (
                    "الدكتور محمد فتحة",
                    OWNER_ADMIN_EMAIL,
                    bcrypt.hashpw(OWNER_ADMIN_PASSWORD.encode("utf-8"), bcrypt.gensalt()).decode("utf-8"),
                    "0550000000",
                    "إدارة منصة الفاتح",
                    "44 - عين الدفلى",
                    "middle",
                    "التاريخ والجغرافيا",
                ),
            )
        elif owner["role"] != "admin":
            conn.execute(
                "UPDATE users SET role = 'admin', is_active = 1, plan = 'lifetime', scan_quota = 999999 WHERE id = ?",
                (owner["id"],),
            )
        # Upgrade all existing free trial accounts with < 20 trials to 20 free trials
        conn.execute("UPDATE users SET scan_quota = 20 WHERE plan = 'free' AND role != 'admin' AND scan_quota < 20")


init_db()
seed_default_admin()


@app.on_event("startup")
def on_startup():
    init_db()
    seed_default_admin()


# ---------- Auth Helpers ----------
def hash_password(pw: str) -> str:
    return bcrypt.hashpw(pw.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")


def verify_password(pw: str, hashed: str) -> bool:
    return bcrypt.checkpw(pw.encode("utf-8"), hashed.encode("utf-8"))


def create_token(user_id: int, email: str) -> str:
    payload = {
        "sub": str(user_id),
        "email": email,
        "exp": datetime.datetime.utcnow() + datetime.timedelta(days=30),
    }
    return jwt.encode(payload, JWT_SECRET, algorithm=JWT_ALGO)


def get_current_user(authorization: Optional[str] = Header(default=None)) -> Dict[str, Any]:
    if not authorization or not authorization.startswith("Bearer "):
        raise HTTPException(status_code=401, detail="يرجى تسجيل الدخول أولاً")
    token = authorization.split(" ", 1)[1].strip()
    try:
        payload = jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALGO])
        user_id = int(payload["sub"])
        token_email = (payload.get("email") or "").strip().lower()
    except Exception:
        raise HTTPException(status_code=401, detail="جلسة العمل منتهية، أعد تسجيل الدخول")

    with get_db() as conn:
        user = conn.execute(
            f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?",
            (user_id,),
        ).fetchone()
        if not user and token_email:
            user = conn.execute(
                f"SELECT {USER_PUBLIC_COLS} FROM users WHERE lower(email) = ?",
                (token_email,),
            ).fetchone()
        if not user:
            raise HTTPException(status_code=401, detail="المستخدم غير موجود")
        if not user["is_active"]:
            raise HTTPException(status_code=403, detail="تم إيقاف هذا الحساب من طرف إدارة المنصة")
        return dict(user)


def require_admin(user=Depends(get_current_user)) -> Dict[str, Any]:
    if user.get("role") != "admin":
        raise HTTPException(status_code=403, detail="هذه الصفحة مخصصة لمدير المنصة فقط")
    return user


# ---------- Schemas ----------
class RegisterRequest(BaseModel):
    full_name: str
    email: str
    password: str
    phone: str = ""
    school_name: str = ""
    wilaya: str = "الجزائر"
    level: str = "middle"
    subject: str = ""
    ref_code: str = ""
    captcha_token: str = ""
    captcha_answer: str = ""


class ProfileUpdateRequest(BaseModel):
    full_name: str
    phone: str = ""
    school_name: str = ""
    wilaya: str = "الجزائر"
    level: str = "middle"
    subject: str = ""
    ref_code: str = ""


class PasswordChangeRequest(BaseModel):
    current_password: str
    new_password: str


class AdminCreateUserRequest(BaseModel):
    full_name: str
    email: str
    password: str
    phone: str = ""
    school_name: str = ""
    wilaya: str = "الجزائر"
    level: str = "middle"
    subject: str = ""
    ref_code: str = ""
    role: str = "teacher"
    plan: str = "free"
    scan_quota: int = 30


class AdminUpdateUserRequest(BaseModel):
    is_active: Optional[bool] = None
    role: Optional[str] = None
    plan: Optional[str] = None
    scan_quota: Optional[int] = None
    reset_scans: Optional[bool] = None


class AnnouncementCreateRequest(BaseModel):
    title: str
    message: str


class ContinuousAssessmentRequest(BaseModel):
    behavior: float = 0.0          # السلوك (2)
    attendance_score: float = 0.0  # الغيابات والتأخرات (2)
    tools: float = 0.0             # إحضار أدوات التعلم (2)
    notebook: float = 0.0          # تنظيم الكراريس (1)
    participation: float = 0.0     # المشاركة (2)
    effectiveness: float = 0.0     # الفعالية: مناقشة، تحليل، نقد (3)
    written_work: float = 0.0      # الإنجاز ونوعية الأثر الكتابي (2)
    homework: float = 0.0          # إنجاز المهام المسندة (3)
    teamwork: float = 0.0          # العمل ضمن فريق (2)
    initiative: float = 0.0        # المبادرة والمساهمة في الحياة المدرسية (1)


class AttendanceEntry(BaseModel):
    student_id: int
    status: str  # present | absent | late | excused
    note: str = ""


class AttendanceSaveRequest(BaseModel):
    record_date: str
    entries: List[AttendanceEntry]


class RegradeItemRequest(BaseModel):
    question: str
    corrected_student_text: str
    model_expected: str = ""
    max_points: float
    subject_name: str = ""


class LoginRequest(BaseModel):
    email: str
    password: str
    captcha_token: str = ""
    captcha_answer: str = ""


class GoogleAuthRequest(BaseModel):
    credential: str
    ref_code: str = ""


class StudentGradeUpdate(BaseModel):
    student_id: int
    eval_grade: Optional[str] = None
    test1_grade: Optional[str] = None
    test2_grade: Optional[str] = None
    exam_grade: Optional[str] = None
    remark: Optional[str] = None


class BulkGradesRequest(BaseModel):
    updates: List[StudentGradeUpdate]


class AddStudentRequest(BaseModel):
    student_code: str = ""
    last_name: str
    first_name: str
    birth_date: str = ""


class ClassSettingsRequest(BaseModel):
    has_test2: bool


class BulkColumnActionRequest(BaseModel):
    action: str  # "fill_empty" | "fill_all" | "adjust"
    column: str  # "eval_grade" | "test1_grade" | "test2_grade" | "exam_grade"
    value: float


# ---------- Health ----------
@app.get("/api/health")
def health():
    from ai_router import get_configured_providers, has_any_ai_key
    ai_info = get_configured_providers()
    return {
        "status": "ok",
        "service": "Alamati Algeria API",
        "db_backend": DB_BACKEND,
        "ai_configured": has_any_ai_key(),
        "ai_providers": ai_info["active_list"],
        "ai_provider_count": ai_info["active_count"],
    }


def _ensure_user_referral_code(conn, user_id: int) -> str:
    row = conn.execute("SELECT referral_code FROM users WHERE id = ?", (user_id,)).fetchone()
    existing = (row["referral_code"] or "").strip() if row else ""
    if existing:
        return existing
    code = f"FATEH-{user_id}{uuid.uuid4().hex[:4].upper()}"
    conn.execute("UPDATE users SET referral_code = ? WHERE id = ?", (code, user_id))
    return code


def _apply_referral_bonus(conn, new_user_id: int, ref_code: str) -> None:
    code = (ref_code or "").strip().upper()
    if not code:
        return
    referrer = conn.execute(
        "SELECT id FROM users WHERE upper(referral_code) = ? AND id != ?",
        (code, new_user_id),
    ).fetchone()
    if not referrer:
        return
    conn.execute(
        "UPDATE users SET referral_count = COALESCE(referral_count, 0) + 1, scan_quota = scan_quota + 3 WHERE id = ?",
        (referrer["id"],),
    )
    conn.execute(
        "UPDATE users SET referred_by = ?, scan_quota = scan_quota + 1 WHERE id = ?",
        (referrer["id"], new_user_id),
    )


@app.get("/api/referral/info")
def get_referral_info(user=Depends(get_current_user)):
    with get_db() as conn:
        code = _ensure_user_referral_code(conn, user["id"])
        row = conn.execute(
            "SELECT COALESCE(referral_count, 0) AS rc FROM users WHERE id = ?", (user["id"],)
        ).fetchone()
        count = int(row["rc"]) if row else 0
    return {
        "referral_code": code,
        "referral_url": f"https://fathamohamed.com/?ref={code}",
        "referral_count": count,
        "bonus_scans_earned": count * 3,
    }


_TTS_CACHE: Dict[str, tuple] = {}


def _pcm_to_wav_bytes(pcm_bytes: bytes, sample_rate: int = 24000, channels: int = 1, sampwidth: int = 2) -> bytes:
    import wave
    buf = io.BytesIO()
    with wave.open(buf, "wb") as wf:
        wf.setnchannels(channels)
        wf.setsampwidth(sampwidth)
        wf.setframerate(sample_rate)
        wf.writeframes(pcm_bytes)
    return buf.getvalue()


@app.get("/api/tts/arabic-male")
async def tts_arabic_male(text: str):
    """
    Generates a natural, non-robotic human Arabic MALE voice audio:
    1. Google Gemini 2.5 Flash Neural TTS ('Charon' deep male voice -> WAV, works reliably on Render!)
    2. Microsoft Edge Neural TTS ('ar-DZ-IsmaelNeural' / 'ar-SA-HamedNeural' -> MP3)
    """
    phrase = (text or "").strip()[:300]
    if not phrase:
        raise HTTPException(status_code=400, detail="النص فارغ")

    cached = _TTS_CACHE.get(phrase)
    if cached:
        audio_bytes, media_type = cached
        return Response(
            content=audio_bytes,
            media_type=media_type,
            headers={"Cache-Control": "public, max-age=86400"},
        )

    # 1. Primary: Microsoft Edge Neural TTS (Free Unlimited Arabic Male: ar-DZ-IsmaelNeural / ar-SA-HamedNeural)
    try:
        import edge_tts
        for voice in ("ar-DZ-IsmaelNeural", "ar-SA-HamedNeural", "ar-EG-ShakirNeural"):
            try:
                communicate = edge_tts.Communicate(phrase, voice=voice, rate="-4%", pitch="-2Hz")
                chunks = bytearray()
                async for chunk in communicate.stream():
                    if chunk.get("type") == "audio":
                        chunks.extend(chunk["data"])
                if len(chunks) > 500:
                    mp3_bytes = bytes(chunks)
                    if len(_TTS_CACHE) >= 300:
                        _TTS_CACHE.pop(next(iter(_TTS_CACHE)), None)
                    _TTS_CACHE[phrase] = (mp3_bytes, "audio/mpeg")
                    return Response(
                        content=mp3_bytes,
                        media_type="audio/mpeg",
                        headers={"Cache-Control": "public, max-age=86400"},
                    )
            except Exception:
                continue
    except Exception:
        pass

    # 2. Secondary Fallback: Google Gemini 2.5 Flash Neural TTS (Real Human Male Voice 'Charon')
    gemini_keys = [
        k.strip()
        for k in (
            os.getenv("GEMINI_API_KEYS", "") + "," + os.getenv("GEMINI_API_KEY", "")
        ).split(",")
        if k.strip()
    ]
    if gemini_keys:
        import httpx
        payload = {
            "contents": [
                {
                    "parts": [
                        {
                            "text": f"اقرأ العبارة التالية بصوت رجل عربي جزائري دافئ وواضح وطبيعي دون إضافة أي كلمة أخرى:\n{phrase}"
                        }
                    ]
                }
            ],
            "generationConfig": {
                "responseModalities": ["AUDIO"],
                "speechConfig": {
                    "voiceConfig": {
                        "prebuiltVoiceConfig": {"voiceName": "Charon"}
                    }
                },
            },
        }
        async with httpx.AsyncClient(timeout=20.0) as client:
            for gkey in gemini_keys[:3]:
                try:
                    resp = await client.post(
                        f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-preview-tts:generateContent?key={gkey}",
                        json=payload,
                    )
                    if resp.status_code == 200:
                        data = resp.json()
                        inline = (
                            data.get("candidates", [{}])[0]
                            .get("content", {})
                            .get("parts", [{}])[0]
                            .get("inlineData", {})
                        )
                        b64_audio = inline.get("data", "")
                        if b64_audio:
                            raw = base64.b64decode(b64_audio)
                            mime = str(inline.get("mimeType", "")).lower()
                            if "l16" in mime or "pcm" in mime or not mime.startswith("audio/wav"):
                                wav_bytes = _pcm_to_wav_bytes(raw, sample_rate=24000)
                                media_type = "audio/wav"
                            else:
                                wav_bytes = raw
                                media_type = mime
                            if len(_TTS_CACHE) > 120:
                                _TTS_CACHE.clear()
                            _TTS_CACHE[phrase] = (wav_bytes, media_type)
                            return Response(
                                content=wav_bytes,
                                media_type=media_type,
                                headers={"Cache-Control": "public, max-age=86400"},
                            )
                except Exception:
                    continue

    raise HTTPException(status_code=503, detail="تعذر توليد الصوت العربي حالياً")


@app.post("/api/voice/transcribe")
async def transcribe_voice_arabic(
    audio: UploadFile = File(...),
    user: Dict[str, Any] = Depends(get_current_user),
):
    """
    Universal Arabic Speech-to-Text for Android WebView & all browsers!
    Uses Groq Whisper (whisper-large-v3-turbo) for ultra-fast Algerian Arabic grade dictation.
    """
    audio_bytes = await audio.read()
    if not audio_bytes or len(audio_bytes) < 200:
        raise HTTPException(status_code=400, detail="التسجيل الصوتي قصير جداً أو فارغ")

    groq_keys = [
        k.strip()
        for k in (
            os.getenv("GROQ_API_KEYS", "") + "," + os.getenv("GROQ_API_KEY", "")
        ).split(",")
        if k.strip()
    ]
    filename = audio.filename or "grades.webm"
    content_type = audio.content_type or "audio/webm"

    import httpx
    if groq_keys:
        async with httpx.AsyncClient(timeout=25.0) as client:
            for gkey in groq_keys[:3]:
                try:
                    resp = await client.post(
                        "https://api.groq.com/openai/v1/audio/transcriptions",
                        headers={"Authorization": f"Bearer {gkey}"},
                        files={"file": (filename, audio_bytes, content_type)},
                        data={
                            "model": "whisper-large-v3-turbo",
                            "language": "ar",
                            "prompt": "علامات تلاميذ جزائريين من 0 إلى 20 مثل: 15، 14.5، 16 ونصف، غائب، معفى",
                            "response_format": "json",
                        },
                    )
                    if resp.status_code == 200:
                        text = (resp.json().get("text") or "").strip()
                        return {"transcript": text, "provider": "groq_whisper"}
                except Exception:
                    continue

    # Fallback: Gemini multimodal audio transcription (uses live-verified flash-lite-latest!)
    gemini_keys = [
        k.strip()
        for k in (
            os.getenv("GEMINI_API_KEYS", "") + "," + os.getenv("GEMINI_API_KEY", "")
        ).split(",")
        if k.strip()
    ]
    if gemini_keys:
        b64_audio = base64.b64encode(audio_bytes).decode("ascii")
        clean_mime = (content_type.split(";")[0].strip() if content_type else "") or "audio/webm"
        async with httpx.AsyncClient(timeout=20.0) as client:
            for gkey in gemini_keys[:3]:
                for gmodel in ("gemini-flash-lite-latest", "gemini-flash-latest"):
                    try:
                        resp = await client.post(
                            f"https://generativelanguage.googleapis.com/v1beta/models/{gmodel}:generateContent?key={gkey}",
                            json={
                                "contents": [
                                    {
                                        "parts": [
                                            {
                                                "inline_data": {
                                                    "mime_type": clean_mime,
                                                    "data": b64_audio,
                                                }
                                            },
                                            {
                                                "text": "استمع جيداً للأستاذ الجزائري وهو يملي علامات تلميذ (من 0 إلى 20 بالعربية الفصحى أو الدارجة الجزائرية مثل: أربعة عشر، خمسطاش ونص، 16، غائب، معفى). اكتب الأرقام المنطوقة فقط مفصولة بمسافة (مثال: 14 15.5 16) بدون أي كلام إضافي أو شرح."
                                            },
                                        ]
                                    }
                                ],
                                "generationConfig": {"temperature": 0.0},
                            },
                        )
                        if resp.status_code == 200:
                            text = (
                                resp.json()
                                .get("candidates", [{}])[0]
                                .get("content", {})
                                .get("parts", [{}])[0]
                                .get("text", "")
                                .strip()
                            )
                            return {"transcript": text, "provider": f"gemini_audio:{gmodel}"}
                    except Exception:
                        continue

    raise HTTPException(status_code=503, detail="تعذر تفريغ الصوت حالياً")


DISPOSABLE_SPAM_DOMAINS = {
    "mailinator.com", "tempmail.com", "10minutemail.com", "guerrillamail.com",
    "yopmail.com", "trashmail.com", "sharklasers.com", "dispostable.com",
    "maildrop.cc", "getnada.com", "throwawaymail.com", "temp-mail.org",
    "fakeinbox.com", "mohmal.com", "emailondeck.com",
}

COMMON_EMAIL_DOMAIN_TYPOS = {
    "gamil.com": "gmail.com",
    "gmial.com": "gmail.com",
    "gmal.com": "gmail.com",
    "gmaill.com": "gmail.com",
    "gmail.co": "gmail.com",
    "gmail.con": "gmail.com",
    "gmail.cm": "gmail.com",
    "gmail.om": "gmail.com",
    "gmil.com": "gmail.com",
    "gnail.com": "gmail.com",
    "gmailcom": "gmail.com",
    "yaho.com": "yahoo.com",
    "yahooo.com": "yahoo.com",
    "yahoo.co": "yahoo.com",
    "hotmal.com": "hotmail.com",
    "hotmial.com": "hotmail.com",
    "outlok.com": "outlook.com",
}


def _verify_math_captcha(token: str, answer: str):
    tok = (token or "").strip()
    ans_raw = (answer or "").strip()
    # Normalize Arabic-Indic digits
    ans_norm = (
        ans_raw.replace("٠", "0").replace("١", "1").replace("٢", "2").replace("٣", "3")
        .replace("٤", "4").replace("٥", "5").replace("٦", "6").replace("٧", "7")
        .replace("٨", "8").replace("٩", "9")
    )
    if not tok or not ans_norm:
        raise HTTPException(status_code=400, detail="يرجى حل عملية الجمع (كود الكابتشا) قبل المتابعة")
    try:
        payload = jwt.decode(tok, JWT_SECRET, algorithms=[JWT_ALGO])
        if payload.get("purpose") != "math_captcha":
            raise ValueError("wrong purpose")
        expected = int(payload["ans"])
        given = int(ans_norm)
    except Exception:
        raise HTTPException(status_code=400, detail="انتهت صلاحية كود التحقق أو أنه غير صالح، يرجى تحديث العملية والمحاولة مجدداً")
    if given != expected:
        raise HTTPException(status_code=400, detail="ناتج عملية الجمع (الكابتشا) غير صحيح، يرجى المحاولة مرة أخرى")


@app.get("/api/auth/captcha")
def get_math_captcha():
    import random
    a = random.randint(1, 9)
    b = random.randint(1, 9)
    exp = datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(minutes=20)
    tok = jwt.encode(
        {"purpose": "math_captcha", "ans": a + b, "nonce": uuid.uuid4().hex[:8], "exp": exp},
        JWT_SECRET,
        algorithm=JWT_ALGO,
    )
    return {"token": tok, "question": f"{a} + {b}", "a": a, "b": b}


# ---------- Auth Routes ----------
@app.post("/api/auth/register")
def register(req: RegisterRequest, request: Request):
    _enforce_rate_limit(request, "register", max_hits=15, window_seconds=600)
    _verify_math_captcha(req.captcha_token, req.captcha_answer)
    email = (req.email or "").strip().lower()
    if not re.match(r"^[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}$", email):
        raise HTTPException(status_code=400, detail="صيغة البريد الإلكتروني غير صالحة")
    domain = email.split("@")[-1]
    if domain in COMMON_EMAIL_DOMAIN_TYPOS:
        fixed_domain = COMMON_EMAIL_DOMAIN_TYPOS[domain]
        raise HTTPException(
            status_code=400,
            detail=f"يبدو أن هناك خطأ إملائياً في البريد الإلكتروني (@{domain}) — هل تقصد @{fixed_domain}؟ يرجى تصحيحه ثم إعادة المحاولة.",
        )
    if domain in DISPOSABLE_SPAM_DOMAINS:
        raise HTTPException(status_code=400, detail="لا يُسمح بالتسجيل ببريد إلكتروني مؤقت أو وهمي")
    if len((req.full_name or "").strip()) < 2:
        raise HTTPException(status_code=400, detail="يرجى كتابة الاسم الكامل بشكل صحيح")
    if len(req.password or "") < 6:
        raise HTTPException(status_code=400, detail="كلمة المرور يجب أن تتكون من 6 أحرف على الأقل")
    try:
        with get_db() as conn:
            exists = conn.execute("SELECT id FROM users WHERE lower(email) = ?", (email,)).fetchone()
            if exists:
                raise HTTPException(status_code=400, detail="البريد الإلكتروني مسجل مسبقاً — يرجى تسجيل الدخول")
            # Auto-heal PostgreSQL SERIAL sequence if out of sync after any backup restore
            try:
                from database import IS_POSTGRES
                if IS_POSTGRES:
                    conn.execute(
                        "SELECT setval(pg_get_serial_sequence('users', 'id'), COALESCE((SELECT MAX(id) FROM users), 1), true)"
                    )
            except Exception:
                try:
                    conn.rollback()
                except Exception:
                    pass
            cur = conn.execute(
                """
                INSERT INTO users (full_name, email, password_hash, phone, school_name, wilaya, level, subject, role, is_active, plan, scan_quota)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'teacher', 1, 'free', 20)
                """,
                (
                    (req.full_name or "").strip(),
                    email,
                    hash_password(req.password),
                    (req.phone or "").strip(),
                    (req.school_name or "").strip(),
                    (req.wilaya or "الجزائر").strip() or "الجزائر",
                    (req.level or "middle").strip() or "middle",
                    (req.subject or "").strip(),
                ),
            )
            user_id = cur.lastrowid
            if not user_id:
                row_id = conn.execute("SELECT id FROM users WHERE lower(email) = ?", (email,)).fetchone()
                user_id = row_id["id"] if row_id else None
            if not user_id:
                raise RuntimeError("تعذر استرجاع معرف الحساب الجديد بعد التسجيل")
            try:
                _ensure_user_referral_code(conn, user_id)
                if getattr(req, "ref_code", ""):
                    _apply_referral_bonus(conn, user_id, req.ref_code)
            except Exception:
                pass
            urow = conn.execute(
                f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?",
                (user_id,),
            ).fetchone()
            if not urow:
                raise RuntimeError("تعذر تحميل بيانات الحساب الجديد")
            user = dict(urow)
        _send_welcome_email_bg(email, user.get("full_name", ""), user.get("level", "middle"), user.get("subject", ""), via_google=False)
        return {"token": create_token(user_id, email), "user": user}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر إتمام التسجيل حالياً: {type(exc).__name__}: {exc}")


@app.post("/api/auth/login")
def login(req: LoginRequest, request: Request):
    _enforce_rate_limit(request, "login", max_hits=30, window_seconds=600)
    _verify_math_captcha(req.captcha_token, req.captcha_answer)
    email = (req.email or "").strip().lower()
    raw_pw = req.password or ""
    with get_db() as conn:
        row = conn.execute("SELECT * FROM users WHERE lower(email) = ?", (email,)).fetchone()
        if not row:
            raise HTTPException(
                status_code=401,
                detail="هذا البريد الإلكتروني غير مسجل بعد — اضغط على «افتح حساب جديد» بالأخضر لإنشاء حسابك في 15 ثانية.",
            )
        pw_ok = verify_password(raw_pw, row["password_hash"]) or (
            raw_pw.strip() != raw_pw and verify_password(raw_pw.strip(), row["password_hash"])
        )
        if not pw_ok:
            raise HTTPException(
                status_code=401,
                detail="كلمة المرور غير صحيحة — إذا كنت قد سجّلت سابقاً عبر زر Google (Gmail)، اضغط على «الدخول السريع بحساب Google» بالأعلى للدخول فوراً.",
            )
        if not row["is_active"]:
            raise HTTPException(status_code=403, detail="تم إيقاف هذا الحساب. يرجى التواصل مع الإدارة.")
        user = dict(
            conn.execute(
                f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (row["id"],)
            ).fetchone()
        )
    return {"token": create_token(user["id"], user["email"]), "user": user}


@app.get("/api/auth/google-config")
def google_auth_config():
    cid = os.getenv("GOOGLE_CLIENT_ID", "").strip()
    return {"enabled": bool(cid), "client_id": cid}


@app.post("/api/auth/google")
async def google_login(req: GoogleAuthRequest):
    """Fast 1-click Sign-In / Sign-Up via verified Google (Gmail) ID Token."""
    import httpx as _httpx
    cid = os.getenv("GOOGLE_CLIENT_ID", "").strip()
    token_str = (req.credential or "").strip()
    if not token_str:
        raise HTTPException(status_code=400, detail="رمز التحقق من Google مفقود")

    try:
        async with _httpx.AsyncClient(timeout=15.0) as client:
            resp = await client.get(
                "https://oauth2.googleapis.com/tokeninfo",
                params={"id_token": token_str},
            )
        if resp.status_code != 200:
            raise HTTPException(status_code=401, detail="تعذر التحقق من حساب Google، يرجى المحاولة مجدداً")
        info = resp.json()
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(status_code=502, detail="تعذر الاتصال بخدمة التحقق من Google حالياً")

    if cid and info.get("aud") != cid:
        raise HTTPException(status_code=401, detail="رمز Google غير مطابق لتطبيق منصة الفاتح")

    email = (info.get("email") or "").strip().lower()
    if not email or str(info.get("email_verified", "")).lower() not in ("true", "1"):
        raise HTTPException(status_code=400, detail="حساب Gmail غير مفعّل أو لا يحتوي على بريد إلكتروني صالح")

    full_name = (info.get("name") or email.split("@")[0]).strip()
    is_new = False

    try:
        with get_db() as conn:
            row = conn.execute("SELECT * FROM users WHERE lower(email) = ?", (email,)).fetchone()
            if row:
                if not row["is_active"]:
                    raise HTTPException(status_code=403, detail="تم إيقاف هذا الحساب. يرجى التواصل مع الإدارة.")
                user = dict(
                    conn.execute(
                        f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (row["id"],)
                    ).fetchone()
                )
            else:
                is_new = True
                # Auto-heal PostgreSQL SERIAL sequence if out of sync
                try:
                    from database import IS_POSTGRES
                    if IS_POSTGRES:
                        conn.execute(
                            "SELECT setval(pg_get_serial_sequence('users', 'id'), COALESCE((SELECT MAX(id) FROM users), 1), true)"
                        )
                except Exception:
                    try:
                        conn.rollback()
                    except Exception:
                        pass
                random_pw = hash_password(f"google-oauth-{uuid.uuid4().hex}")
                is_owner = email == OWNER_ADMIN_EMAIL
                role = "admin" if is_owner else "teacher"
                plan = "lifetime" if is_owner else "free"
                quota = 999999 if is_owner else 20
                cur = conn.execute(
                    """
                    INSERT INTO users (full_name, email, password_hash, phone, school_name, wilaya, level, subject, role, is_active, plan, scan_quota)
                    VALUES (?, ?, ?, '', '', 'الجزائر', 'middle', '', ?, 1, ?, ?)
                    """,
                    (full_name, email, random_pw, role, plan, quota),
                )
                uid = cur.lastrowid
                if not uid:
                    row_id = conn.execute("SELECT id FROM users WHERE lower(email) = ?", (email,)).fetchone()
                    uid = row_id["id"] if row_id else None
                if not uid:
                    raise RuntimeError("تعذر استرجاع معرف حساب Google الجديد")
                try:
                    _ensure_user_referral_code(conn, uid)
                    if getattr(req, "ref_code", ""):
                        _apply_referral_bonus(conn, uid, req.ref_code)
                except Exception:
                    pass
                user = dict(
                    conn.execute(f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (uid,)).fetchone()
                )
        if is_new:
            _send_welcome_email_bg(email, full_name, "middle", "", via_google=True)
        return {"token": create_token(user["id"], user["email"]), "user": user, "is_new": is_new}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر إتمام الدخول بحساب Google حالياً: {type(exc).__name__}")


# ---------- Telegram Bot 1-Tap & OTP Free Auth ----------
_TG_AUTH_SESSIONS: Dict[str, Dict[str, Any]] = {}
_TG_BOT_USERNAME_CACHE: str = ""


def _prune_tg_sessions():
    now = _time.time()
    expired = [k for k, v in _TG_AUTH_SESSIONS.items() if now - float(v.get("created_at", 0)) > 900]
    for k in expired:
        _TG_AUTH_SESSIONS.pop(k, None)


async def _resolve_tg_bot_username() -> str:
    global _TG_BOT_USERNAME_CACHE
    env_name = os.getenv("TELEGRAM_BOT_USERNAME", "").strip().lstrip("@")
    if env_name:
        return env_name
    if _TG_BOT_USERNAME_CACHE:
        return _TG_BOT_USERNAME_CACHE
    bot_tok = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if not bot_tok:
        return ""
    try:
        import httpx as _httpx
        async with _httpx.AsyncClient(timeout=8.0) as client:
            r = await client.get(f"https://api.telegram.org/bot{bot_tok}/getMe")
            if r.status_code == 200:
                uname = (r.json().get("result") or {}).get("username") or ""
                if uname:
                    _TG_BOT_USERNAME_CACHE = str(uname).strip().lstrip("@")
                    return _TG_BOT_USERNAME_CACHE
    except Exception:
        pass
    return ""


@app.get("/api/auth/telegram/config")
async def telegram_auth_config():
    bot_tok = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if not bot_tok:
        return {"enabled": False, "bot_username": ""}
    uname = await _resolve_tg_bot_username()
    return {"enabled": bool(uname), "bot_username": uname}


@app.post("/api/auth/telegram/start")
async def telegram_auth_start(request: Request):
    _enforce_rate_limit(request, "tg_start", max_hits=30, window_seconds=600)
    bot_tok = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    uname = await _resolve_tg_bot_username()
    if not bot_tok or not uname:
        raise HTTPException(status_code=503, detail="تسجيل الدخول عبر تليجرام غير مفعّل بعد على الخادم")
    _prune_tg_sessions()
    import random
    code = f"tg_{uuid.uuid4().hex[:10]}"
    otp = str(random.randint(100000, 999999))
    _TG_AUTH_SESSIONS[code] = {
        "status": "pending",
        "otp": otp,
        "created_at": _time.time(),
        "telegram_id": None,
        "full_name": "",
        "username": "",
    }
    return {
        "code": code,
        "bot_username": uname,
        "deep_link": f"https://t.me/{uname}?start=login_{code}",
    }


@app.post("/api/auth/telegram/webhook")
async def telegram_auth_webhook(request: Request):
    bot_tok = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if not bot_tok:
        return {"ok": True}
    try:
        update = await request.json()
    except Exception:
        return {"ok": True}

    msg = update.get("message") or {}
    text = str(msg.get("text") or "").strip()
    chat = msg.get("chat") or {}
    sender = msg.get("from") or {}
    chat_id = chat.get("id")
    tg_id = sender.get("id") or chat_id
    first_n = str(sender.get("first_name") or "").strip()
    last_n = str(sender.get("last_name") or "").strip()
    uname = str(sender.get("username") or "").strip()
    full_name = (f"{first_n} {last_n}").strip() or uname or f"أستاذ {tg_id}"

    reply_text = ""
    if text.startswith("/start"):
        parts = text.split(maxsplit=1)
        param = parts[1].strip() if len(parts) > 1 else ""
        if param.startswith("login_"):
            code = param[len("login_"):].strip()
            sess = _TG_AUTH_SESSIONS.get(code)
            if sess and _time.time() - float(sess.get("created_at", 0)) <= 900:
                sess["status"] = "verified"
                sess["telegram_id"] = str(tg_id)
                sess["full_name"] = full_name
                sess["username"] = uname
                otp = sess.get("otp", "")
                reply_text = (
                    f"✅ مرحباً أستاذ {full_name}!\n"
                    f"تم تأكيد دخولك بنجاح في *منصة الفاتح التعليمية*.\n\n"
                    f"🔑 رمز التحقق: `{otp}`\n"
                    f"ارجع الآن إلى صفحة الموقع وسيتم فتح حسابك تلقائياً!"
                )
            else:
                reply_text = "⚠️ انتهت صلاحية رابط الدخول — يرجى العودة للموقع والضغط على «الدخول عبر تليجرام» مجدداً."
        else:
            reply_text = (
                "👋 مرحباً بك في بوت *منصة الفاتح التعليمية* (fathamohamed.com)!\n"
                "للدخول السريع بدون إيميل، اضغط زر «الدخول عبر تليجرام» داخل الموقع."
            )

    if reply_text and chat_id:
        try:
            import httpx as _httpx
            async with _httpx.AsyncClient(timeout=8.0) as client:
                await client.post(
                    f"https://api.telegram.org/bot{bot_tok}/sendMessage",
                    json={"chat_id": chat_id, "text": reply_text, "parse_mode": "Markdown"},
                )
        except Exception:
            pass
    return {"ok": True}


@app.get("/api/auth/telegram/poll")
def telegram_auth_poll(code: str, otp: str = "", ref_code: str = ""):
    _prune_tg_sessions()
    sess = _TG_AUTH_SESSIONS.get((code or "").strip())
    if not sess:
        return {"status": "expired"}
    if sess.get("status") != "verified":
        return {"status": "pending"}
    if otp and otp.strip() != str(sess.get("otp", "")):
        raise HTTPException(status_code=400, detail="رمز التحقق غير مطابق")

    tg_id = str(sess.get("telegram_id") or "")
    full_name = str(sess.get("full_name") or f"أستاذ {tg_id}").strip()
    email = f"tg_{tg_id}@telegram.fathamohamed.com"
    is_new = False

    with get_db() as conn:
        row = conn.execute("SELECT * FROM users WHERE lower(email) = ?", (email,)).fetchone()
        if row:
            if not row["is_active"]:
                raise HTTPException(status_code=403, detail="تم إيقاف هذا الحساب. يرجى التواصل مع الإدارة.")
            user = dict(
                conn.execute(f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (row["id"],)).fetchone()
            )
        else:
            is_new = True
            try:
                from database import IS_POSTGRES
                if IS_POSTGRES:
                    conn.execute(
                        "SELECT setval(pg_get_serial_sequence('users', 'id'), COALESCE((SELECT MAX(id) FROM users), 1), true)"
                    )
            except Exception:
                try:
                    conn.rollback()
                except Exception:
                    pass
            random_pw = hash_password(f"tg-oauth-{uuid.uuid4().hex}")
            cur = conn.execute(
                """
                INSERT INTO users (full_name, email, password_hash, phone, school_name, wilaya, level, subject, role, is_active, plan, scan_quota)
                VALUES (?, ?, ?, '', '', 'الجزائر', 'middle', '', 'teacher', 1, 'free', 20)
                """,
                (full_name, email, random_pw),
            )
            uid = cur.lastrowid
            if not uid:
                row_id = conn.execute("SELECT id FROM users WHERE lower(email) = ?", (email,)).fetchone()
                uid = row_id["id"] if row_id else None
            if not uid:
                raise HTTPException(status_code=500, detail="تعذر إنشاء الحساب عبر تليجرام")
            try:
                _ensure_user_referral_code(conn, uid)
                if ref_code:
                    _apply_referral_bonus(conn, uid, ref_code)
            except Exception:
                pass
            user = dict(
                conn.execute(f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (uid,)).fetchone()
            )

    _TG_AUTH_SESSIONS.pop(code.strip(), None)
    return {"status": "verified", "token": create_token(user["id"], user["email"]), "user": user, "is_new": is_new}


@app.post("/api/auth/telegram/setup-webhook")
async def telegram_setup_webhook():
    bot_tok = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if not bot_tok:
        raise HTTPException(status_code=400, detail="TELEGRAM_BOT_TOKEN غير مضبوط")
    webhook_url = os.getenv(
        "TELEGRAM_WEBHOOK_URL",
        "https://alfateh-backend.onrender.com/api/auth/telegram/webhook",
    ).strip()
    import httpx as _httpx
    async with _httpx.AsyncClient(timeout=10.0) as client:
        r = await client.post(
            f"https://api.telegram.org/bot{bot_tok}/setWebhook",
            json={"url": webhook_url, "allowed_updates": ["message"]},
        )
        return r.json()


class ForgotPasswordRequest(BaseModel):
    email: str


@app.post("/api/auth/forgot-password")
def forgot_password(req: ForgotPasswordRequest, request: Request):
    """Generates a fresh temporary password and emails it directly to the teacher."""
    _enforce_rate_limit(request, "forgot_pw", max_hits=6, window_seconds=600)
    email = (req.email or "").strip().lower()
    if not email or "@" not in email:
        raise HTTPException(status_code=400, detail="يرجى إدخال بريد إلكتروني صحيح")

    smtp_user = os.getenv("SMTP_USER", "").strip()
    smtp_pass = os.getenv("SMTP_PASS", "").strip()
    if not (smtp_user and smtp_pass):
        raise HTTPException(status_code=503, detail="خدمة البريد الإلكتروني غير مفعّلة على الخادم حالياً")

    with get_db() as conn:
        row = conn.execute("SELECT id, full_name, email, is_active FROM users WHERE lower(email) = ?", (email,)).fetchone()
        if not row:
            raise HTTPException(
                status_code=404,
                detail="هذا البريد الإلكتروني غير مسجل لدينا — يمكنك فتح حساب جديد باللون الأخضر في 15 ثانية.",
            )
        if not row["is_active"]:
            raise HTTPException(status_code=403, detail="تم إيقاف هذا الحساب. يرجى التواصل مع الإدارة.")

        import random
        temp_pw = f"AF-{random.randint(100000, 999999)}"
        new_hash = hash_password(temp_pw)
        conn.execute("UPDATE users SET password_hash = ? WHERE id = ?", (new_hash, row["id"]))
        full_name = row["full_name"] or "أستاذنا الفاضل"

    import smtplib
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText

    html_body = f"""
    <div dir="rtl" style="font-family:Tahoma,Arial,sans-serif;max-width:560px;margin:0 auto;background:#f8fafc;padding:24px;border-radius:16px;border:1px solid #e2e8f0;color:#0f172a;">
      <div style="background:#0c1c3d;color:#ffffff;padding:18px;border-radius:12px;text-align:center;">
        <h2 style="margin:0;font-size:20px;">استرجاع كلمة المرور — منصة الفاتح التعليمية</h2>
      </div>
      <div style="background:#ffffff;padding:20px;border-radius:12px;margin-top:14px;border:1px solid #e2e8f0;line-height:1.9;">
        <p>السلام عليكم الأستاذ(ة) <b>{full_name}</b>،</p>
        <p>بناءً على طلبك لاسترجاع كلمة المرور لحسابك (<b>{email}</b>)، إليك كلمة المرور الجديدة الصالحة للدخول فوراً:</p>
        <div style="background:#ecfdf5;border:2px solid #059669;padding:14px;border-radius:12px;text-align:center;margin:16px 0;">
          <div style="font-size:12px;color:#065f46;font-weight:bold;">كلمة المرور الجديدة:</div>
          <div dir="ltr" style="font-size:26px;font-weight:900;color:#047857;letter-spacing:2px;margin-top:4px;">{temp_pw}</div>
        </div>
        <p style="font-size:13px;color:#475569;">يمكنك تسجيل الدخول بها الآن على <a href="https://fathamohamed.com">fathamohamed.com</a> (أو الدخول مباشرة عبر Google / تليجرام).</p>
      </div>
    </div>
    """
    try:
        smtp_host = os.getenv("SMTP_HOST", "smtp.gmail.com").strip()
        smtp_port = int(os.getenv("SMTP_PORT", "587"))
        msg = MIMEMultipart("alternative")
        msg["Subject"] = "كلمة المرور الجديدة لحسابك — منصة الفاتح التعليمية"
        msg["From"] = f"منصة الفاتح التعليمية <{smtp_user}>"
        msg["To"] = email
        msg.attach(MIMEText(html_body, "html", "utf-8"))
        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.sendmail(smtp_user, [email], msg.as_string())
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"تعذر إرسال البريد الإلكتروني حالياً: {type(exc).__name__}")

    return {"ok": True, "message": "تم إرسال كلمة المرور الجديدة إلى بريدك الإلكتروني بنجاح! تفقد صندوق الوارد (أو الرسائل غير المرغوب فيها Spam)."}


@app.post("/api/auth/admin-demo")
def admin_demo_login():
    """Owner Admin login for the platform dashboard."""
    seed_default_admin()
    with get_db() as conn:
        user = dict(
            conn.execute(
                f"SELECT {USER_PUBLIC_COLS} FROM users WHERE lower(email) = ?",
                (OWNER_ADMIN_EMAIL,),
            ).fetchone()
        )
    return {"token": create_token(user["id"], user["email"]), "user": user}


@app.post("/api/auth/demo")
def demo_login():
    """Disabled: teachers register their own account instead of using a shared demo account."""
    raise HTTPException(
        status_code=403,
        detail="تم إلغاء الحساب التجريبي العام. يرجى إنشاء حساب أستاذ جديد مجاناً أو تسجيل الدخول بحسابك.",
    )


@app.get("/api/auth/me")
def me(user=Depends(get_current_user)):
    return {"user": user}


@app.put("/api/auth/profile")
def update_profile(req: ProfileUpdateRequest, user=Depends(get_current_user)):
    with get_db() as conn:
        conn.execute(
            """
            UPDATE users
            SET full_name = ?, phone = ?, school_name = ?, wilaya = ?, level = ?, subject = ?
            WHERE id = ?
            """,
            (
                req.full_name.strip(),
                req.phone.strip(),
                req.school_name.strip(),
                req.wilaya,
                req.level,
                req.subject.strip(),
                user["id"],
            ),
        )
        updated = dict(
            conn.execute(
                f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (user["id"],)
            ).fetchone()
        )
    return {"user": updated}


@app.put("/api/auth/password")
def change_password(req: PasswordChangeRequest, user=Depends(get_current_user)):
    if len(req.new_password) < 6:
        raise HTTPException(status_code=400, detail="كلمة المرور الجديدة يجب أن تكون 6 أحرف على الأقل")
    with get_db() as conn:
        row = conn.execute("SELECT password_hash FROM users WHERE id = ?", (user["id"],)).fetchone()
        if not row or not verify_password(req.current_password, row["password_hash"]):
            raise HTTPException(status_code=400, detail="كلمة المرور الحالية غير صحيحة")
        conn.execute(
            "UPDATE users SET password_hash = ? WHERE id = ?",
            (hash_password(req.new_password), user["id"]),
        )
    return {"updated": True}


@app.get("/api/announcements/active")
def get_active_announcements(user=Depends(get_current_user)):
    with get_db() as conn:
        rows = conn.execute(
            "SELECT * FROM announcements WHERE is_active = 1 ORDER BY created_at DESC LIMIT 3"
        ).fetchall()
    return {"announcements": [dict(r) for r in rows]}


# ---------- Admin Dashboard APIs ----------
@app.get("/api/admin/overview")
def admin_overview(admin=Depends(require_admin)):
    with get_db() as conn:
        total_users = conn.execute("SELECT COUNT(*) AS c FROM users").fetchone()["c"]
        active_users = conn.execute("SELECT COUNT(*) AS c FROM users WHERE is_active = 1").fetchone()["c"]
        pro_users = conn.execute("SELECT COUNT(*) AS c FROM users WHERE plan != 'free'").fetchone()["c"]
        total_classes = conn.execute("SELECT COUNT(*) AS c FROM classes").fetchone()["c"]
        total_students = conn.execute("SELECT COUNT(*) AS c FROM students").fetchone()["c"]
        total_scans = conn.execute("SELECT COUNT(*) AS c FROM scan_logs").fetchone()["c"]
        recent_scans = [
            dict(r)
            for r in conn.execute(
                """
                SELECT sl.*, c.name AS class_name, u.full_name AS teacher_name
                FROM scan_logs sl
                JOIN classes c ON c.id = sl.class_id
                JOIN users u ON u.id = c.user_id
                ORDER BY sl.created_at DESC
                LIMIT 15
                """
            ).fetchall()
        ]
        announcements = [
            dict(r)
            for r in conn.execute("SELECT * FROM announcements ORDER BY created_at DESC").fetchall()
        ]
    return {
        "stats": {
            "total_users": total_users,
            "active_users": active_users,
            "pro_users": pro_users,
            "total_classes": total_classes,
            "total_students": total_students,
            "total_scans": total_scans,
        },
        "recent_scans": recent_scans,
        "announcements": announcements,
    }


@app.get("/api/admin/users")
def admin_list_users(admin=Depends(require_admin)):
    with get_db() as conn:
        rows = conn.execute(
            f"""
            SELECT {USER_PUBLIC_COLS},
                   (SELECT COUNT(*) FROM classes c WHERE c.user_id = users.id) AS class_count,
                   (SELECT COUNT(*) FROM students s JOIN classes c ON c.id = s.class_id WHERE c.user_id = users.id) AS student_count
            FROM users
            ORDER BY created_at DESC
            """
        ).fetchall()
    return {"users": [dict(r) for r in rows]}


@app.post("/api/admin/users")
def admin_create_user(req: AdminCreateUserRequest, admin=Depends(require_admin)):
    email = req.email.strip().lower()
    if req.role not in ("teacher", "admin"):
        raise HTTPException(status_code=400, detail="الدور غير صالح")
    if req.plan not in ("free", "pro", "school"):
        raise HTTPException(status_code=400, detail="الباقة غير صالحة")
    with get_db() as conn:
        if conn.execute("SELECT id FROM users WHERE email = ?", (email,)).fetchone():
            raise HTTPException(status_code=400, detail="البريد الإلكتروني مسجل مسبقاً")
        cur = conn.execute(
            """
            INSERT INTO users (full_name, email, password_hash, phone, school_name, wilaya, level, subject, role, is_active, plan, scan_quota)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?)
            """,
            (
                req.full_name.strip(),
                email,
                hash_password(req.password),
                req.phone.strip(),
                req.school_name.strip(),
                req.wilaya,
                req.level,
                req.subject.strip(),
                req.role,
                req.plan,
                req.scan_quota,
            ),
        )
        new_user = dict(
            conn.execute(
                f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (cur.lastrowid,)
            ).fetchone()
        )
    return {"user": new_user}


@app.patch("/api/admin/users/{target_id}")
def admin_update_user(
    target_id: int, req: AdminUpdateUserRequest, admin=Depends(require_admin)
):
    with get_db() as conn:
        target = conn.execute("SELECT * FROM users WHERE id = ?", (target_id,)).fetchone()
        if not target:
            raise HTTPException(status_code=404, detail="العضو غير موجود")
        if target_id == admin["id"] and req.is_active is False:
            raise HTTPException(status_code=400, detail="لا يمكنك إيقاف حسابك الشخصي كمدير")

        is_active = (1 if req.is_active else 0) if req.is_active is not None else target["is_active"]
        role = req.role if req.role in ("teacher", "admin") else target["role"]
        allowed_plans = ("free", "monthly", "term", "annual", "school", "lifetime", "pro")
        plan = req.plan if req.plan in allowed_plans else target["plan"]
        plan_changed = req.plan is not None and req.plan in allowed_plans and req.plan != target["plan"]
        if req.scan_quota is not None:
            scan_quota = req.scan_quota
        elif plan_changed:
            if plan in BILLING_PLANS:
                scan_quota = int(BILLING_PLANS[plan]["quota"])
            elif plan == "free":
                scan_quota = 20
            elif plan == "lifetime":
                scan_quota = 500000
            else:
                scan_quota = 5000
        else:
            scan_quota = target["scan_quota"]
        scans_used = 0 if (req.reset_scans or plan_changed) else target["scans_used"]

        plan_expires_at = target["plan_expires_at"] if "plan_expires_at" in target.keys() else ""
        if plan_changed:
            if plan == "free":
                plan_expires_at = ""
            elif plan == "lifetime":
                plan_expires_at = "unlimited"
            elif plan in BILLING_PLANS:
                days = int(BILLING_PLANS[plan].get("duration_days", 365))
                plan_expires_at = (datetime.now() + timedelta(days=days)).strftime("%Y-%m-%d")
            else:
                plan_expires_at = (datetime.now() + timedelta(days=365)).strftime("%Y-%m-%d")

        conn.execute(
            """
            UPDATE users
            SET is_active = ?, role = ?, plan = ?, scan_quota = ?, scans_used = ?, plan_expires_at = ?
            WHERE id = ?
            """,
            (is_active, role, plan, scan_quota, scans_used, plan_expires_at, target_id),
        )
        updated = dict(
            conn.execute(
                f"SELECT {USER_PUBLIC_COLS} FROM users WHERE id = ?", (target_id,)
            ).fetchone()
        )
    return {"user": updated}


@app.delete("/api/admin/users/{target_id}")
def admin_delete_user(target_id: int, admin=Depends(require_admin)):
    if target_id == admin["id"]:
        raise HTTPException(status_code=400, detail="لا يمكنك حذف حسابك الشخصي")
    with get_db() as conn:
        target = conn.execute("SELECT id FROM users WHERE id = ?", (target_id,)).fetchone()
        if not target:
            raise HTTPException(status_code=404, detail="العضو غير موجود")
        conn.execute("DELETE FROM users WHERE id = ?", (target_id,))
    return {"deleted": True}


@app.post("/api/admin/announcements")
def admin_create_announcement(req: AnnouncementCreateRequest, admin=Depends(require_admin)):
    with get_db() as conn:
        cur = conn.execute(
            "INSERT INTO announcements (title, message, is_active) VALUES (?, ?, 1)",
            (req.title.strip(), req.message.strip()),
        )
        ann = dict(
            conn.execute("SELECT * FROM announcements WHERE id = ?", (cur.lastrowid,)).fetchone()
        )
    return {"announcement": ann}


@app.delete("/api/admin/announcements/{ann_id}")
def admin_delete_announcement(ann_id: int, admin=Depends(require_admin)):
    with get_db() as conn:
        conn.execute("DELETE FROM announcements WHERE id = ?", (ann_id,))
    return {"deleted": True}


# ---------- Sample Excel Download ----------
@app.get("/api/samples/raqmana")
def download_sample_excel(level: str = "middle"):
    if level not in ("primary", "middle", "high"):
        level = "middle"
    data = build_sample_raqmana_excel(level=level)
    filename = f"raqmana_sample_{level}.xlsx"
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ---------- Classes & Excel Import ----------
@app.get("/api/classes")
def list_classes(user=Depends(get_current_user)):
    with get_db() as conn:
        rows = conn.execute(
            f"""
            SELECT {', '.join('c.' + col.strip() for col in CLASS_PUBLIC_COLS.split(','))},
                   (SELECT COUNT(*) FROM students s WHERE s.class_id = c.id) AS student_count,
                   (SELECT COUNT(*) FROM students s WHERE s.class_id = c.id AND s.average IS NOT NULL) AS graded_count,
                   (SELECT ROUND(CAST(AVG(s.average) AS NUMERIC), 2) FROM students s WHERE s.class_id = c.id AND s.average IS NOT NULL) AS class_average,
                   (SELECT COUNT(*) FROM scan_logs sl WHERE sl.class_id = c.id) AS scan_count
            FROM classes c
            WHERE c.user_id = ?
            ORDER BY c.created_at DESC
            """,
            (user["id"],),
        ).fetchall()
    return {"classes": [sanitize_class_row(r) for r in rows]}


@app.post("/api/classes/import")
async def import_class_excel(
    file: UploadFile = File(...),
    name: str = Form(""),
    subject: str = Form(""),
    level: str = Form("middle"),
    term: str = Form("الفصل الأول"),
    has_test2: str = Form("auto"),
    user=Depends(get_current_user),
):
    if not file.filename or not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="يرجى رفع ملف Excel بصيغة .xlsx")

    max_grade = 10.0 if level == "primary" else 20.0
    workbook_id = uuid.uuid4().hex
    stored_path = os.path.join(UPLOAD_DIR, f"{workbook_id}.xlsx")
    content = await file.read()
    with open(stored_path, "wb") as f:
        f.write(content)

    try:
        parsed_sheets = parse_raqmana_workbook(stored_path, level=level, max_grade=max_grade)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"تعذر قراءة ملف الإكسل: {str(e)}")

    if not parsed_sheets:
        raise HTTPException(
            status_code=400,
            detail="لم يتم العثور على أي ورقة تحتوي على قائمة تلاميذ في الملف. تأكد من وجود أعمدة اللقب والاسم.",
        )

    is_multi = len(parsed_sheets) > 1
    imported_classes: List[Dict[str, Any]] = []

    with get_db() as conn:
        for sheet in parsed_sheets:
            sheet_title = sheet["sheet_name"]
            if is_multi:
                final_name = sheet["detected_class"] or sheet_title
                final_subject = sheet["detected_subject"] or subject.strip() or sheet_title
            else:
                final_name = name.strip() or sheet["detected_class"] or os.path.splitext(file.filename)[0]
                final_subject = subject.strip() or sheet["detected_subject"] or "مادة دراسية"

            if level == "primary":
                use_test2 = 0
            elif has_test2.lower() in ("true", "1", "yes"):
                use_test2 = 1
            elif has_test2.lower() in ("false", "0", "no"):
                use_test2 = 0
            else:
                use_test2 = 1 if sheet.get("has_test2") else 0

            cur = conn.execute(
                """
                INSERT INTO classes (user_id, name, subject, level, max_grade, has_test2, term, original_filename, stored_excel_path, workbook_id, sheet_name, excel_mapping_json, original_excel_blob)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    user["id"],
                    final_name,
                    final_subject,
                    level,
                    max_grade,
                    use_test2,
                    term,
                    file.filename,
                    stored_path,
                    workbook_id,
                    sheet_title,
                    json.dumps(sheet["mapping"], ensure_ascii=False),
                    content,
                ),
            )
            class_id = cur.lastrowid
            for st in sheet["students"]:
                conn.execute(
                    """
                    INSERT INTO students (class_id, row_index, student_code, last_name, first_name, birth_date, eval_grade, test1_grade, test2_grade, exam_grade, average, remark)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        class_id,
                        st["row_index"],
                        st["student_code"],
                        st["last_name"],
                        st["first_name"],
                        st["birth_date"],
                        st["eval_grade"],
                        st["test1_grade"],
                        st["test2_grade"],
                        st["exam_grade"],
                        st["average"],
                        st["remark"],
                    ),
                )
            imported_classes.append({
                "class_id": class_id,
                "name": final_name,
                "subject": final_subject,
                "sheet_name": sheet_title,
                "student_count": len(sheet["students"]),
            })

    return {
        "workbook_id": workbook_id,
        "imported_count": len(imported_classes),
        "class_id": imported_classes[0]["class_id"],
        "name": imported_classes[0]["name"],
        "subject": imported_classes[0]["subject"],
        "student_count": sum(c["student_count"] for c in imported_classes),
        "classes": imported_classes,
    }


@app.post("/api/classes/create-sample")
def create_sample_class(
    level: str = Form("middle"),
    user=Depends(get_current_user),
):
    if level not in ("primary", "middle", "high"):
        level = "middle"
    max_grade = 10.0 if level == "primary" else 20.0
    sample_bytes = build_sample_raqmana_excel(level=level)
    stored_path = os.path.join(UPLOAD_DIR, f"sample_{uuid.uuid4().hex}.xlsx")
    with open(stored_path, "wb") as f:
        f.write(sample_bytes)

    parsed = parse_raqmana_excel(stored_path, level=level, max_grade=max_grade)
    labels = {
        "primary": ("السنة الخامسة ابتدائي - فوج 1", "اللغة العربية"),
        "middle": ("4 متوسط - فوج 1", "الرياضيات"),
        "high": ("3 علوم تجريبية - فوج 2", "العلوم الفيزيائية"),
    }
    cname, subj = labels[level]

    with get_db() as conn:
        cur = conn.execute(
            """
            INSERT INTO classes (user_id, name, subject, level, max_grade, term, original_filename, stored_excel_path, excel_mapping_json)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user["id"],
                cname,
                subj,
                level,
                max_grade,
                "الفصل الأول",
                f"raqmana_{level}.xlsx",
                stored_path,
                json.dumps(parsed["mapping"], ensure_ascii=False),
            ),
        )
        class_id = cur.lastrowid
        for st in parsed["students"]:
            conn.execute(
                """
                INSERT INTO students (class_id, row_index, student_code, last_name, first_name, birth_date, eval_grade, test1_grade, test2_grade, exam_grade, average, remark)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    class_id,
                    st["row_index"],
                    st["student_code"],
                    st["last_name"],
                    st["first_name"],
                    st["birth_date"],
                    st["eval_grade"],
                    st["test1_grade"],
                    st["test2_grade"],
                    st["exam_grade"],
                    st["average"],
                    st["remark"],
                ),
            )
    return {"class_id": class_id, "name": cname, "subject": subj}


@app.get("/api/classes/{class_id}")
def get_class_detail(class_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute(
            f"SELECT {CLASS_PUBLIC_COLS} FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        students = conn.execute(
            "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
        ).fetchall()
    student_list = [dict(s) for s in students]
    analytics = compute_class_analytics(student_list, max_grade=cls["max_grade"])
    return {"class": sanitize_class_row(cls), "students": student_list, "analytics": analytics}


@app.delete("/api/classes/{class_id}")
def delete_class(class_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT stored_excel_path FROM classes WHERE id = ? AND user_id = ?",
            (class_id, user["id"]),
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        stored_path = cls["stored_excel_path"]
        conn.execute("DELETE FROM classes WHERE id = ?", (class_id,))
        if stored_path and os.path.exists(stored_path):
            still_used = conn.execute(
                "SELECT COUNT(*) AS cnt FROM classes WHERE stored_excel_path = ?",
                (stored_path,),
            ).fetchone()["cnt"]
            if still_used == 0:
                try:
                    os.remove(stored_path)
                except OSError:
                    pass
    return {"deleted": True}


# ---------- Multi-Sheet Workbooks Management ----------
@app.get("/api/workbooks")
def list_workbooks(user=Depends(get_current_user)):
    with get_db() as conn:
        rows = conn.execute(
            f"""
            SELECT {', '.join('c.' + col.strip() for col in CLASS_PUBLIC_COLS.split(','))},
                   (SELECT COUNT(*) FROM students s WHERE s.class_id = c.id) AS student_count,
                   (SELECT COUNT(*) FROM students s WHERE s.class_id = c.id AND s.average IS NOT NULL) AS graded_count,
                   (SELECT ROUND(CAST(AVG(s.average) AS NUMERIC), 2) FROM students s WHERE s.class_id = c.id AND s.average IS NOT NULL) AS class_average,
                   (SELECT COUNT(*) FROM scan_logs sl WHERE sl.class_id = c.id) AS scan_count
            FROM classes c
            WHERE c.user_id = ?
            ORDER BY c.created_at DESC, c.id ASC
            """,
            (user["id"],),
        ).fetchall()

    grouped: Dict[str, Dict[str, Any]] = {}
    for r in rows:
        d = sanitize_class_row(r)
        wb_key = d["workbook_id"] or f"single_{d['id']}"
        if wb_key not in grouped:
            grouped[wb_key] = {
                "workbook_id": wb_key,
                "original_filename": d["original_filename"] or f"{d['name']}.xlsx",
                "level": d["level"],
                "term": d["term"],
                "academic_year": d["academic_year"],
                "created_at": d["created_at"],
                "sheet_count": 0,
                "total_students": 0,
                "total_graded": 0,
                "sheets": [],
            }
        g = grouped[wb_key]
        g["sheet_count"] += 1
        g["total_students"] += d["student_count"]
        g["total_graded"] += d["graded_count"]
        g["sheets"].append(d)

    return {"workbooks": list(grouped.values())}


@app.post("/api/workbooks/create-sample")
def create_sample_workbook(
    level: str = Form("middle"),
    user=Depends(get_current_user),
):
    if level not in ("primary", "middle", "high"):
        level = "middle"
    max_grade = 10.0 if level == "primary" else 20.0
    workbook_id = uuid.uuid4().hex
    stored_path = os.path.join(UPLOAD_DIR, f"{workbook_id}.xlsx")
    wb_bytes = build_sample_multi_sheet_raqmana_excel(level=level)
    with open(stored_path, "wb") as f:
        f.write(wb_bytes)

    parsed_sheets = parse_raqmana_workbook(stored_path, level=level, max_grade=max_grade)
    filename = f"raqmana_multi_{level}.xlsx"
    imported = []

    with get_db() as conn:
        for sheet in parsed_sheets:
            cur = conn.execute(
                """
                INSERT INTO classes (user_id, name, subject, level, max_grade, has_test2, term, original_filename, stored_excel_path, workbook_id, sheet_name, excel_mapping_json, original_excel_blob)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    user["id"],
                    sheet["detected_class"] or sheet["sheet_name"],
                    sheet["detected_subject"] or sheet["sheet_name"],
                    level,
                    max_grade,
                    1 if sheet.get("has_test2") else 0,
                    "الفصل الأول",
                    filename,
                    stored_path,
                    workbook_id,
                    sheet["sheet_name"],
                    json.dumps(sheet["mapping"], ensure_ascii=False),
                    wb_bytes,
                ),
            )
            class_id = cur.lastrowid
            for st in sheet["students"]:
                conn.execute(
                    """
                    INSERT INTO students (class_id, row_index, student_code, last_name, first_name, birth_date, eval_grade, test1_grade, test2_grade, exam_grade, average, remark)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        class_id,
                        st["row_index"],
                        st["student_code"],
                        st["last_name"],
                        st["first_name"],
                        st["birth_date"],
                        st["eval_grade"],
                        st["test1_grade"],
                        st["test2_grade"],
                        st["exam_grade"],
                        st["average"],
                        st["remark"],
                    ),
                )
            imported.append({"class_id": class_id, "sheet_name": sheet["sheet_name"]})

    return {"workbook_id": workbook_id, "imported_count": len(imported), "sheets": imported}


@app.get("/api/workbooks/{workbook_id}/export-excel")
def export_workbook_excel(workbook_id: str, user=Depends(get_current_user)):
    with get_db() as conn:
        if workbook_id.startswith("single_"):
            cid = int(workbook_id.split("_", 1)[1])
            classes = conn.execute(
                "SELECT * FROM classes WHERE id = ? AND user_id = ?", (cid, user["id"])
            ).fetchall()
        else:
            classes = conn.execute(
                "SELECT * FROM classes WHERE workbook_id = ? AND user_id = ? ORDER BY id ASC",
                (workbook_id, user["id"]),
            ).fetchall()

        if not classes:
            raise HTTPException(status_code=404, detail="ملف الإكسل غير موجود")

        sheets_payload = []
        original_path = classes[0]["stored_excel_path"]
        original_blob = next((c["original_excel_blob"] for c in classes if c["original_excel_blob"]), None)
        out_name = classes[0]["original_filename"] or "raqmana_full.xlsx"

        for cls in classes:
            sts = [
                dict(s)
                for s in conn.execute(
                    "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC",
                    (cls["id"],),
                ).fetchall()
            ]
            sheets_payload.append({
                "sheet_name": cls["sheet_name"],
                "max_grade": cls["max_grade"],
                "has_test2": cls["has_test2"],
                "level": cls["level"],
                "name": cls["name"],
                "subject": cls["subject"],
                "mapping": json.loads(cls["excel_mapping_json"] or "{}"),
                "students": sts,
            })

    from urllib.parse import quote
    excel_bytes = export_raqmana_workbook_in_place(
        original_path, sheets_payload, original_excel_bytes=original_blob
    )
    if not out_name.lower().endswith(".xlsx"):
        out_name += ".xlsx"
    encoded_name = quote(out_name)
    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename=\"raqmana.xlsx\"; filename*=UTF-8''{encoded_name}"
        },
    )


@app.delete("/api/workbooks/{workbook_id}")
def delete_workbook(workbook_id: str, user=Depends(get_current_user)):
    with get_db() as conn:
        if workbook_id.startswith("single_"):
            cid = int(workbook_id.split("_", 1)[1])
            rows = conn.execute(
                "SELECT id, stored_excel_path FROM classes WHERE id = ? AND user_id = ?",
                (cid, user["id"]),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT id, stored_excel_path FROM classes WHERE workbook_id = ? AND user_id = ?",
                (workbook_id, user["id"]),
            ).fetchall()
        if not rows:
            raise HTTPException(status_code=404, detail="ملف الإكسل غير موجود")
        paths = {r["stored_excel_path"] for r in rows if r["stored_excel_path"]}
        for r in rows:
            conn.execute("DELETE FROM classes WHERE id = ?", (r["id"],))
        for p in paths:
            if os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass
    return {"deleted": True, "deleted_sheets": len(rows)}


# ---------- Students & Grades ----------
@app.put("/api/classes/{class_id}/grades")
def update_grades(class_id: int, req: BulkGradesRequest, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")

        level = cls["level"]
        max_grade = cls["max_grade"]
        has_test2 = bool(cls["has_test2"]) and level != "primary"

        for upd in req.updates:
            st = conn.execute(
                "SELECT * FROM students WHERE id = ? AND class_id = ?",
                (upd.student_id, class_id),
            ).fetchone()
            if not st:
                continue

            ev = parse_grade_value(upd.eval_grade, max_grade)[1] if upd.eval_grade is not None else st["eval_grade"]
            t1 = parse_grade_value(upd.test1_grade, max_grade)[1] if upd.test1_grade is not None else st["test1_grade"]
            t2 = parse_grade_value(upd.test2_grade, max_grade)[1] if upd.test2_grade is not None else st["test2_grade"]
            ex = parse_grade_value(upd.exam_grade, max_grade)[1] if upd.exam_grade is not None else st["exam_grade"]
            rm = upd.remark if upd.remark is not None else st["remark"]

            avg = compute_student_average(
                ev, t1, t2, ex, level=level, max_grade=max_grade, has_test2=has_test2
            )
            conn.execute(
                """
                UPDATE students
                SET eval_grade = ?, test1_grade = ?, test2_grade = ?, exam_grade = ?, average = ?, remark = ?
                WHERE id = ?
                """,
                (ev, t1, t2, ex, avg, rm, st["id"]),
            )

        students = [
            dict(s)
            for s in conn.execute(
                "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
            ).fetchall()
        ]
    return {
        "students": students,
        "analytics": compute_class_analytics(students, max_grade=max_grade),
    }


@app.patch("/api/classes/{class_id}/settings")
def update_class_settings(
    class_id: int, req: ClassSettingsRequest, user=Depends(get_current_user)
):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")

        level = cls["level"]
        max_grade = cls["max_grade"]
        has_test2 = bool(req.has_test2) and level != "primary"
        conn.execute(
            "UPDATE classes SET has_test2 = ? WHERE id = ?",
            (1 if has_test2 else 0, class_id),
        )

        # Recalculate every student's average with the new setting
        students_rows = conn.execute(
            "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
        ).fetchall()
        for st in students_rows:
            avg = compute_student_average(
                st["eval_grade"],
                st["test1_grade"],
                st["test2_grade"],
                st["exam_grade"],
                level=level,
                max_grade=max_grade,
                has_test2=has_test2,
            )
            conn.execute("UPDATE students SET average = ? WHERE id = ?", (avg, st["id"]))

        updated_cls = sanitize_class_row(
            conn.execute(f"SELECT {CLASS_PUBLIC_COLS} FROM classes WHERE id = ?", (class_id,)).fetchone()
        )
        updated_students = [
            dict(s)
            for s in conn.execute(
                "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
            ).fetchall()
        ]
    return {
        "class": updated_cls,
        "students": updated_students,
        "analytics": compute_class_analytics(updated_students, max_grade=max_grade),
    }


@app.post("/api/classes/{class_id}/students")
def add_student(class_id: int, req: AddStudentRequest, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        max_row = conn.execute(
            "SELECT COALESCE(MAX(row_index), 4) AS m FROM students WHERE class_id = ?",
            (class_id,),
        ).fetchone()["m"]
        conn.execute(
            """
            INSERT INTO students (class_id, row_index, student_code, last_name, first_name, birth_date)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                class_id,
                max_row + 1,
                req.student_code.strip(),
                req.last_name.strip(),
                req.first_name.strip(),
                req.birth_date.strip(),
            ),
        )
        students = [
            dict(s)
            for s in conn.execute(
                "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
            ).fetchall()
        ]
    return {
        "students": students,
        "analytics": compute_class_analytics(students, max_grade=cls["max_grade"]),
    }


@app.post("/api/classes/{class_id}/bulk-action")
def bulk_column_action(
    class_id: int, req: BulkColumnActionRequest, user=Depends(get_current_user)
):
    if req.column not in ("eval_grade", "test1_grade", "test2_grade", "exam_grade"):
        raise HTTPException(status_code=400, detail="عمود النقاط غير صالح")
    if req.action not in ("fill_empty", "fill_all", "adjust"):
        raise HTTPException(status_code=400, detail="العملية غير صالحة")

    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")

        level = cls["level"]
        max_grade = cls["max_grade"]
        has_test2 = bool(cls["has_test2"]) and level != "primary"
        rows = conn.execute(
            "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
        ).fetchall()

        for st in rows:
            ev = st["eval_grade"]
            t1 = st["test1_grade"]
            t2 = st["test2_grade"]
            ex = st["exam_grade"]
            current_val = st[req.column] or ""

            if req.action == "fill_all":
                _, new_val = parse_grade_value(str(req.value), max_grade)
            elif req.action == "fill_empty":
                if current_val.strip():
                    new_val = current_val
                else:
                    _, new_val = parse_grade_value(str(req.value), max_grade)
            else:  # adjust
                num, _ = parse_grade_value(current_val, max_grade)
                if num is None:
                    new_val = current_val
                else:
                    adjusted = max(0.0, min(max_grade, num + req.value))
                    new_val = f"{adjusted:.2f}".rstrip("0").rstrip(".")

            vals = {"eval_grade": ev, "test1_grade": t1, "test2_grade": t2, "exam_grade": ex}
            vals[req.column] = new_val
            avg = compute_student_average(
                vals["eval_grade"],
                vals["test1_grade"],
                vals["test2_grade"],
                vals["exam_grade"],
                level=level,
                max_grade=max_grade,
                has_test2=has_test2,
            )
            conn.execute(
                f"UPDATE students SET {req.column} = ?, average = ? WHERE id = ?",
                (new_val, avg, st["id"]),
            )

        updated = [
            dict(s)
            for s in conn.execute(
                "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
            ).fetchall()
        ]
    return {
        "students": updated,
        "analytics": compute_class_analytics(updated, max_grade=max_grade),
    }


@app.post("/api/classes/{class_id}/auto-remarks")
def apply_auto_remarks(class_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        students = conn.execute(
            "SELECT * FROM students WHERE class_id = ?", (class_id,)
        ).fetchall()
        for st in students:
            rem = generate_remark(st["average"], max_grade=cls["max_grade"])
            conn.execute("UPDATE students SET remark = ? WHERE id = ?", (rem, st["id"]))

        updated = [
            dict(s)
            for s in conn.execute(
                "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
            ).fetchall()
        ]
    return {"students": updated}


# ---------- AI Camera OCR Scan ----------
@app.post("/api/classes/{class_id}/scan")
async def scan_sheet(
    class_id: int,
    image: UploadFile = File(...),
    target_column: str = Form("all"),
    x_gemini_key: Optional[str] = Header(default=None),
    user=Depends(get_current_user),
):
    if target_column not in ("all", "eval_grade", "test1_grade", "test2_grade", "exam_grade"):
        raise HTTPException(status_code=400, detail="عمود النقاط غير صالح")

    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        students = [
            dict(s)
            for s in conn.execute(
                "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
            ).fetchall()
        ]

    if user["scans_used"] >= user["scan_quota"] and user["role"] != "admin":
        raise HTTPException(
            status_code=403,
            detail=f"لقد استنفدت رصيد المسح الشهري ({user['scan_quota']} عملية). يرجى ترقية باقتك أو التواصل مع الإدارة.",
        )

    img_bytes = await image.read()
    try:
        scan_result = await scan_grade_sheet(
            image_bytes=img_bytes,
            students=students,
            target_column=target_column,
            max_grade=cls["max_grade"],
            level=cls["level"],
            has_test2=bool(cls["has_test2"]),
            api_key_override=x_gemini_key,
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"خطأ أثناء تحليل الصورة: {str(e)}")

    with get_db() as conn:
        conn.execute(
            """
            INSERT INTO scan_logs (class_id, target_column, mode, matched_count, flagged_count)
            VALUES (?, ?, ?, ?, ?)
            """,
            (
                class_id,
                target_column,
                scan_result["mode"],
                scan_result["matched_count"],
                scan_result["flagged_count"],
            ),
        )
        conn.execute(
            "UPDATE users SET scans_used = scans_used + 1 WHERE id = ?", (user["id"],)
        )

    return scan_result


@app.post("/api/ai/scan-sheet-stateless")
async def scan_sheet_stateless(
    image: UploadFile = File(...),
    students_json: str = Form(...),
    target_column: str = Form("all"),
    max_grade: float = Form(20.0),
    level: str = Form("middle"),
    has_test2: bool = Form(True),
    x_gemini_key: Optional[str] = Header(default=None),
    user=Depends(get_current_user),
):
    """
    100% Privacy-First Stateless AI Grade Sheet Scanner:
    Processes the photographed sheet in RAM only and returns extracted grades JSON.
    Stores ZERO student lists, ZERO grades, and ZERO images on the server!
    """
    if target_column not in ("all", "eval_grade", "test1_grade", "test2_grade", "exam_grade"):
        raise HTTPException(status_code=400, detail="عمود النقاط غير صالح")

    if user["scans_used"] >= user["scan_quota"] and user["role"] != "admin":
        raise HTTPException(
            status_code=403,
            detail=f"TRIAL_EXHAUSTED: لقد استنفدت رصيدك ({user['scan_quota']} عملية). يرجى الترقية عبر بريدي موب.",
        )

    try:
        students = json.loads(students_json)
        if not isinstance(students, list):
            raise ValueError("invalid students list")
    except Exception:
        raise HTTPException(status_code=400, detail="قائمة التلاميذ غير صالحة")

    img_bytes = await image.read()
    try:
        scan_result = await scan_grade_sheet(
            image_bytes=img_bytes,
            students=students,
            target_column=target_column,
            max_grade=max_grade,
            level=level,
            has_test2=has_test2,
            api_key_override=x_gemini_key,
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"خطأ أثناء تحليل الصورة: {str(e)}")

    with get_db() as conn:
        conn.execute(
            "UPDATE users SET scans_used = scans_used + 1 WHERE id = ?", (user["id"],)
        )

    return scan_result


# ---------- Safe In-Place Excel Export (100% Original Raqmana Preservation for ALL Sheets) ----------
class UpdateStudentInfoRequest(BaseModel):
    last_name: str
    first_name: str
    student_code: Optional[str] = None
    birth_date: Optional[str] = None


@app.put("/api/classes/{class_id}/students/{student_id}")
def update_student_info(
    class_id: int,
    student_id: int,
    req: UpdateStudentInfoRequest,
    user=Depends(get_current_user),
):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        st = conn.execute(
            "SELECT * FROM students WHERE id = ? AND class_id = ?", (student_id, class_id)
        ).fetchone()
        if not st:
            raise HTTPException(status_code=404, detail="التلميذ غير موجود")

        conn.execute(
            """
            UPDATE students
            SET last_name = ?, first_name = ?, student_code = ?, birth_date = ?
            WHERE id = ? AND class_id = ?
            """,
            (
                req.last_name.strip(),
                req.first_name.strip(),
                req.student_code.strip() if req.student_code is not None else st["student_code"],
                req.birth_date.strip() if req.birth_date is not None else st["birth_date"],
                student_id,
                class_id,
            ),
        )
        updated_st = dict(
            conn.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
        )
    return {"student": updated_st, "saved": True}


@app.get("/api/classes/{class_id}/export-excel")
def export_class_excel(class_id: int, user=Depends(get_current_user)):
    from urllib.parse import quote

    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")

        cls_dict = dict(cls)
        wb_id = (cls_dict.get("workbook_id") or "").strip()
        original_path = cls_dict.get("stored_excel_path", "")
        original_blob = cls_dict.get("original_excel_blob")
        out_name = cls_dict.get("original_filename") or f"raqmana_{class_id}.xlsx"
        if not out_name.lower().endswith(".xlsx"):
            out_name += ".xlsx"

        # If this class belongs to a multi-sheet Raqmana workbook, export the ENTIRE original uploaded
        # workbook with ALL sibling classes/sheets updated in place (same format, same styles, same filename)!
        if wb_id:
            sibling_classes = conn.execute(
                "SELECT * FROM classes WHERE workbook_id = ? AND user_id = ? ORDER BY id ASC",
                (wb_id, user["id"]),
            ).fetchall()
            if not original_blob:
                original_blob = next((sc["original_excel_blob"] for sc in sibling_classes if sc["original_excel_blob"]), None)
            sheets_payload = []
            for sc in sibling_classes:
                sts = [
                    dict(s)
                    for s in conn.execute(
                        "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC",
                        (sc["id"],),
                    ).fetchall()
                ]
                sheets_payload.append({
                    "sheet_name": sc["sheet_name"],
                    "max_grade": sc["max_grade"],
                    "has_test2": sc["has_test2"],
                    "level": sc["level"],
                    "name": sc["name"],
                    "subject": sc["subject"],
                    "mapping": json.loads(sc["excel_mapping_json"] or "{}"),
                    "students": sts,
                })
            excel_bytes = export_raqmana_workbook_in_place(
                original_path, sheets_payload, original_excel_bytes=original_blob
            )
        else:
            students = [
                dict(s)
                for s in conn.execute(
                    "SELECT * FROM students WHERE class_id = ? ORDER BY row_index ASC", (class_id,)
                ).fetchall()
            ]
            mapping = json.loads(cls_dict.get("excel_mapping_json") or "{}")
            excel_bytes = export_raqmana_excel_in_place(
                original_excel_path=original_path,
                mapping=mapping,
                students=students,
                class_info=cls_dict,
                original_excel_bytes=original_blob,
            )

    encoded_name = quote(out_name)
    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename=\"raqmana.xlsx\"; filename*=UTF-8''{encoded_name}"
        },
    )


# ---------- AI Exam / Test Auto-Grader ----------
@app.post("/api/grader/evaluate")
async def grade_student_paper(
    student_papers: List[UploadFile] = File(...),
    subject_file: Optional[UploadFile] = File(default=None),
    rubric_file: Optional[UploadFile] = File(default=None),
    subject_text: str = Form(""),
    rubric_text: str = Form(""),
    max_grade: float = Form(20.0),
    subject_name: str = Form(""),
    education_level: str = Form("middle"),
    grade_year: str = Form(""),
    confirmed_rubric_json: str = Form(""),
    grading_strictness: str = Form("balanced"),
    x_gemini_key: Optional[str] = Header(default=None),
    user=Depends(get_current_user),
):
    ensure_trial_available(user)

    papers_payload = []
    for f in student_papers:
        papers_payload.append({
            "bytes": await f.read(),
            "filename": f.filename or "student_paper.jpg",
        })
    if not papers_payload:
        raise HTTPException(status_code=400, detail="يرجى رفع صفحة واحدة على الأقل من ورقة التلميذ")

    subject_bytes = await subject_file.read() if subject_file else None
    rubric_bytes = await rubric_file.read() if rubric_file else None
    confirmed_sections = None
    if confirmed_rubric_json.strip():
        try:
            confirmed_sections = json.loads(confirmed_rubric_json)
        except Exception:
            confirmed_sections = None

    try:
        result = await evaluate_student_paper(
            student_papers=papers_payload,
            subject_bytes=subject_bytes,
            subject_filename=subject_file.filename if subject_file else "",
            subject_text=subject_text,
            rubric_bytes=rubric_bytes,
            rubric_filename=rubric_file.filename if rubric_file else "",
            rubric_text=rubric_text,
            max_grade=max_grade,
            subject_name=subject_name,
            education_level=education_level,
            grade_year=grade_year,
            confirmed_sections=confirmed_sections,
            grading_strictness=grading_strictness,
            api_key_override=x_gemini_key,
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"تعذر تصحيح الورقة: {str(e)}")

    with get_db() as conn:
        conn.execute(
            "UPDATE users SET scans_used = scans_used + 1 WHERE id = ?", (user["id"],)
        )

    return result


@app.post("/api/grader/regrade-item")
async def regrade_item_endpoint(
    req: RegradeItemRequest,
    x_gemini_key: Optional[str] = Header(default=None),
    user=Depends(get_current_user),
):
    """Re-grades a single answer after the teacher manually fixed a guessed/misread word."""
    try:
        return await regrade_single_answer(
            question=req.question,
            corrected_student_text=req.corrected_student_text,
            model_expected=req.model_expected,
            max_points=req.max_points,
            subject_name=req.subject_name,
            api_key_override=x_gemini_key,
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/api/grader/extract-preview")
async def extract_document_preview(
    file: UploadFile = File(...),
    user=Depends(get_current_user),
):
    """Extracts readable text and auto-detects subject, level, and grade year from Word (.docx) or PDF (.pdf)."""
    raw = await file.read()
    fname = (file.filename or "").lower()
    text = ""
    ftype = "image"
    if fname.endswith(".docx"):
        text = _extract_docx_text(raw)
        ftype = "docx"
    elif fname.endswith(".pdf"):
        text = _extract_pdf_text(raw)
        ftype = "pdf"
    det_level, det_year = detect_level_and_year_from_text(text)
    det_subj = detect_subject_from_text(text)
    eff_max = 10.0 if det_level == "primary" else 20.0
    _, parsed_sections = parse_rubric_structure(text, fallback_subject=det_subj, max_grade=eff_max)
    return {
        "type": ftype,
        "filename": file.filename,
        "text": text,
        "detected_subject": det_subj,
        "detected_level": det_level,
        "detected_grade_year": det_year,
        "parsed_sections": parsed_sections,
    }


# ---------- Attendance & 10-Criteria Continuous Assessment ----------
@app.get("/api/classes/{class_id}/continuous-assessment")
def get_continuous_assessment(class_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute(
            f"SELECT {CLASS_PUBLIC_COLS} FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        rows = conn.execute(
            """
            SELECT s.id AS student_id, s.last_name, s.first_name, s.eval_grade,
                   ca.behavior, ca.attendance_score, ca.tools, ca.notebook,
                   ca.participation, ca.effectiveness, ca.written_work,
                   ca.homework, ca.teamwork, ca.initiative, ca.total_score,
                   (CASE WHEN ca.id IS NOT NULL THEN 1 ELSE 0 END) AS is_evaluated,
                   (SELECT COUNT(*) FROM attendance_records ar WHERE ar.student_id = s.id AND ar.status = 'absent') AS absent_days,
                   (SELECT COUNT(*) FROM attendance_records ar WHERE ar.student_id = s.id AND ar.status = 'late') AS late_days
            FROM students s
            LEFT JOIN continuous_assessments ca ON ca.student_id = s.id
            WHERE s.class_id = ?
            ORDER BY s.row_index ASC
            """,
            (class_id,),
        ).fetchall()
    items = []
    for r in rows:
        d = dict(r)
        for col in (
            "behavior", "attendance_score", "tools", "notebook",
            "participation", "effectiveness", "written_work",
            "homework", "teamwork", "initiative", "total_score",
        ):
            if d[col] is None:
                d[col] = 0.0
        items.append(d)
    return {"class": dict(cls), "items": items}


@app.put("/api/classes/{class_id}/continuous-assessment/{student_id}")
def save_student_continuous_assessment(
    class_id: int,
    student_id: int,
    req: ContinuousAssessmentRequest,
    user=Depends(get_current_user),
):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        st = conn.execute(
            "SELECT id FROM students WHERE id = ? AND class_id = ?", (student_id, class_id)
        ).fetchone()
        if not st:
            raise HTTPException(status_code=404, detail="التلميذ غير موجود")

        if cls["level"] == "middle":
            # Official Middle School 3-pillar / 8-criteria grid (total = 20 pts):
            # Pillar 1 (6): attendance_score(2) + behavior(2) + tools(2)
            # Pillar 2 (7): participation(4) + teamwork(3)
            # Pillar 3 (7): homework(3) + written_work(2) + initiative(2)
            att = max(0.0, min(2.0, req.attendance_score))
            b = max(0.0, min(2.0, req.behavior))
            tl = max(0.0, min(2.0, req.tools))
            nb = 0.0
            pa = max(0.0, min(4.0, req.participation))
            ef = 0.0
            tw = max(0.0, min(3.0, req.teamwork))
            hw = max(0.0, min(3.0, req.homework))
            ww = max(0.0, min(2.0, req.written_work))
            ini = max(0.0, min(2.0, req.initiative))
        else:
            b = max(0.0, min(2.0, req.behavior))
            att = max(0.0, min(2.0, req.attendance_score))
            tl = max(0.0, min(2.0, req.tools))
            nb = max(0.0, min(1.0, req.notebook))
            pa = max(0.0, min(2.0, req.participation))
            ef = max(0.0, min(3.0, req.effectiveness))
            ww = max(0.0, min(2.0, req.written_work))
            hw = max(0.0, min(3.0, req.homework))
            tw = max(0.0, min(2.0, req.teamwork))
            ini = max(0.0, min(1.0, req.initiative))
        total = round(b + att + tl + nb + pa + ef + ww + hw + tw + ini, 2)

        conn.execute(
            """
            INSERT INTO continuous_assessments (
                class_id, student_id, behavior, attendance_score, tools, notebook,
                participation, effectiveness, written_work, homework, teamwork, initiative, total_score
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(student_id) DO UPDATE SET
                behavior=excluded.behavior,
                attendance_score=excluded.attendance_score,
                tools=excluded.tools,
                notebook=excluded.notebook,
                participation=excluded.participation,
                effectiveness=excluded.effectiveness,
                written_work=excluded.written_work,
                homework=excluded.homework,
                teamwork=excluded.teamwork,
                initiative=excluded.initiative,
                total_score=excluded.total_score,
                updated_at=CURRENT_TIMESTAMP
            """,
            (class_id, student_id, b, att, tl, nb, pa, ef, ww, hw, tw, ini, total),
        )
    return {"student_id": student_id, "total_score": total}


@app.post("/api/classes/{class_id}/continuous-assessment/sync-to-gradebook")
def sync_continuous_assessment_to_gradebook(class_id: int, user=Depends(get_current_user)):
    """Pushes all evaluated continuous assessment totals directly into students.eval_grade."""
    with get_db() as conn:
        cls = conn.execute(
            "SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        level = cls["level"]
        max_grade = cls["max_grade"]
        has_test2 = bool(cls["has_test2"]) and level != "primary"

        rows = conn.execute(
            """
            SELECT s.*, ca.total_score
            FROM students s
            JOIN continuous_assessments ca ON ca.student_id = s.id
            WHERE s.class_id = ?
            """,
            (class_id,),
        ).fetchall()

        synced = 0
        for r in rows:
            score_val = (r["total_score"] / 2.0) if max_grade <= 10.0 else r["total_score"]
            ev_str = f"{score_val:.2f}".rstrip("0").rstrip(".")
            avg = compute_student_average(
                ev_str,
                r["test1_grade"],
                r["test2_grade"],
                r["exam_grade"],
                level=level,
                max_grade=max_grade,
                has_test2=has_test2,
            )
            conn.execute(
                "UPDATE students SET eval_grade = ?, average = ? WHERE id = ?",
                (ev_str, avg, r["id"]),
            )
            synced += 1

    return {"synced_count": synced}


@app.get("/api/classes/{class_id}/attendance")
def get_class_attendance(
    class_id: int,
    record_date: str = "",
    user=Depends(get_current_user),
):
    date_str = record_date.strip() or datetime.date.today().isoformat()
    with get_db() as conn:
        cls = conn.execute(
            "SELECT id FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        rows = conn.execute(
            """
            SELECT s.id AS student_id, s.last_name, s.first_name,
                   COALESCE(ar.status, 'present') AS status,
                   COALESCE(ar.note, '') AS note,
                   (SELECT COUNT(*) FROM attendance_records a2 WHERE a2.student_id = s.id AND a2.status = 'absent') AS total_absences,
                   (SELECT COUNT(*) FROM attendance_records a2 WHERE a2.student_id = s.id AND a2.status = 'late') AS total_lates
            FROM students s
            LEFT JOIN attendance_records ar ON ar.student_id = s.id AND ar.record_date = ?
            WHERE s.class_id = ?
            ORDER BY s.row_index ASC
            """,
            (date_str, class_id),
        ).fetchall()
    return {"record_date": date_str, "records": [dict(r) for r in rows]}


@app.put("/api/classes/{class_id}/attendance")
def save_class_attendance(
    class_id: int,
    req: AttendanceSaveRequest,
    user=Depends(get_current_user),
):
    with get_db() as conn:
        cls = conn.execute(
            "SELECT id FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])
        ).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        for ent in req.entries:
            status = ent.status if ent.status in ("present", "absent", "late", "excused") else "present"
            conn.execute(
                """
                INSERT INTO attendance_records (class_id, student_id, record_date, status, note)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(class_id, student_id, record_date) DO UPDATE SET
                    status=excluded.status,
                    note=excluded.note
                """,
                (class_id, ent.student_id, req.record_date, status, ent.note.strip()),
            )
    return {"saved": True, "count": len(req.entries)}


# ---------- Graded Papers History & Individual Student Profile ----------
class SaveGradedPaperRequest(BaseModel):
    class_id: Optional[int] = None
    student_id: Optional[int] = None
    student_name: str = ""
    class_name: str = ""
    subject_name: str = ""
    grade_year: str = ""
    total_score: float = 0.0
    max_score: float = 20.0
    handwriting_quality: str = ""
    pedagogical_remark: str = ""
    result_json: dict = {}


@app.post("/api/grader/history")
def save_graded_paper_history(req: SaveGradedPaperRequest, user=Depends(get_current_user)):
    with get_db() as conn:
        cur = conn.execute(
            """
            INSERT INTO graded_papers (
                user_id, class_id, student_id, student_name, class_name, subject_name,
                grade_year, total_score, max_score, handwriting_quality, pedagogical_remark, result_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user["id"],
                req.class_id,
                req.student_id,
                req.student_name.strip(),
                req.class_name.strip(),
                req.subject_name.strip(),
                req.grade_year.strip(),
                req.total_score,
                req.max_score,
                req.handwriting_quality.strip(),
                req.pedagogical_remark.strip(),
                json.dumps(req.result_json, ensure_ascii=False),
            ),
        )
        new_id = cur.lastrowid
    return {"id": new_id, "saved": True}


@app.get("/api/grader/history")
def list_graded_paper_history(
    student_id: Optional[int] = None,
    limit: int = 30,
    user=Depends(get_current_user),
):
    safe_limit = max(1, min(100, limit))
    with get_db() as conn:
        if student_id is not None:
            rows = conn.execute(
                """
                SELECT * FROM graded_papers
                WHERE user_id = ? AND student_id = ?
                ORDER BY created_at DESC, id DESC
                LIMIT ?
                """,
                (user["id"], student_id, safe_limit),
            ).fetchall()
        else:
            rows = conn.execute(
                """
                SELECT * FROM graded_papers
                WHERE user_id = ?
                ORDER BY created_at DESC, id DESC
                LIMIT ?
                """,
                (user["id"], safe_limit),
            ).fetchall()
    items = []
    for r in rows:
        d = dict(r)
        try:
            d["result_json"] = json.loads(d.get("result_json") or "{}")
        except Exception:
            d["result_json"] = {}
        items.append(d)
    return {"items": items}


@app.delete("/api/grader/history/{paper_id}")
def delete_graded_paper_history(paper_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        res = conn.execute(
            "DELETE FROM graded_papers WHERE id = ? AND user_id = ?", (paper_id, user["id"])
        )
        if res.rowcount == 0:
            raise HTTPException(status_code=404, detail="السجل غير موجود")
    return {"deleted": True}


@app.get("/api/students/{student_id}/profile")
def get_student_profile(student_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        st = conn.execute(
            """
            SELECT s.*, c.user_id AS owner_id, c.name AS class_name, c.subject AS class_subject,
                   c.level AS class_level, c.max_grade AS class_max_grade, c.has_test2 AS class_has_test2,
                   c.term AS class_term, c.academic_year AS class_academic_year
            FROM students s
            JOIN classes c ON c.id = s.class_id
            WHERE s.id = ? AND c.user_id = ?
            """,
            (student_id, user["id"]),
        ).fetchone()
        if not st:
            raise HTTPException(status_code=404, detail="التلميذ غير موجود")

        class_id = st["class_id"]
        all_class_students = conn.execute(
            "SELECT id, average FROM students WHERE class_id = ?", (class_id,)
        ).fetchall()
        graded_avgs = sorted(
            [r["average"] for r in all_class_students if r["average"] is not None],
            reverse=True,
        )
        rank = None
        if st["average"] is not None and graded_avgs:
            rank = graded_avgs.index(st["average"]) + 1
        class_avg = round(sum(graded_avgs) / len(graded_avgs), 2) if graded_avgs else None

        ca_row = conn.execute(
            "SELECT * FROM continuous_assessments WHERE student_id = ?", (student_id,)
        ).fetchone()
        att_rows = conn.execute(
            """
            SELECT record_date, status, note
            FROM attendance_records
            WHERE student_id = ?
            ORDER BY record_date DESC
            LIMIT 20
            """,
            (student_id,),
        ).fetchall()
        absences = conn.execute(
            "SELECT COUNT(*) AS c FROM attendance_records WHERE student_id = ? AND status = 'absent'",
            (student_id,),
        ).fetchone()["c"]
        lates = conn.execute(
            "SELECT COUNT(*) AS c FROM attendance_records WHERE student_id = ? AND status = 'late'",
            (student_id,),
        ).fetchone()["c"]
        excused = conn.execute(
            "SELECT COUNT(*) AS c FROM attendance_records WHERE student_id = ? AND status = 'excused'",
            (student_id,),
        ).fetchone()["c"]

        papers = conn.execute(
            """
            SELECT id, student_name, subject_name, grade_year, total_score, max_score,
                   handwriting_quality, pedagogical_remark, created_at
            FROM graded_papers
            WHERE user_id = ? AND student_id = ?
            ORDER BY created_at DESC, id DESC
            LIMIT 10
            """,
            (user["id"], student_id),
        ).fetchall()

    return {
        "student": dict(st),
        "rank": rank,
        "graded_total": len(graded_avgs),
        "total_students": len(all_class_students),
        "class_average": class_avg,
        "continuous_assessment": dict(ca_row) if ca_row else None,
        "attendance": {
            "absences": absences,
            "lates": lates,
            "excused": excused,
            "recent": [dict(a) for a in att_rows],
        },
        "graded_papers": [dict(p) for p in papers],
    }


# ---------- BEM Official Exam Generator & DOCX Export ----------
class GenerateBemExamRequest(BaseModel):
    subject: str
    grade_year: str = "السنة الرابعة متوسط (BEM)"
    exam_type: str = "اختبار"
    term: str = "الفصل الأول"
    topic: str = ""
    duration: str = "ساعة ونصف (01 سا و 30 د)"
    difficulty: str = "متوسط (مطابق للبيام)"
    extra_instructions: str = ""
    reference_exam_id: Optional[int] = None


class ExportBemDocxRequest(BaseModel):
    exam: Dict[str, Any]
    include_correction: bool = True


@app.post("/api/exams/generate-bem")
async def api_generate_bem_exam(
    req: GenerateBemExamRequest,
    x_gemini_key: Optional[str] = Header(default=None),
    user=Depends(get_current_user),
):
    ensure_trial_available(user)
    merged_extra = req.extra_instructions or ""
    if req.reference_exam_id:
        try:
            from reference_exams_db import get_reference_exam_by_id
            with get_db() as conn:
                ref_doc = get_reference_exam_by_id(conn, int(req.reference_exam_id))
            if ref_doc and isinstance(ref_doc.get("exam_json"), dict):
                ref_snippet = json.dumps(ref_doc["exam_json"], ensure_ascii=False)[:2200]
                merged_extra = (
                    f"{merged_extra}\n\n"
                    f"موضوع مرجعي رسمي من قاعدة البيانات ({ref_doc.get('title', '')} — {ref_doc.get('structure_summary', '')}):\n"
                    f"التزم التزاماً تاماً بنفس الهيكلة وتوزيع النقاط وأسلوب صياغة الأسئلة في هذا المرجع مع ابتكار أسئلة ومضامين جديدة غير منسوخة:\n"
                    f"{ref_snippet}"
                ).strip()
        except Exception:
            pass
    exam = await generate_bem_exam(
        subject=req.subject,
        grade_year=req.grade_year,
        exam_type=req.exam_type,
        term=req.term,
        topic=req.topic,
        duration=req.duration,
        difficulty=req.difficulty,
        extra_instructions=merged_extra,
        api_key_override=x_gemini_key,
    )
    with get_db() as conn:
        cur = conn.execute(
            """
            INSERT INTO generated_exams (user_id, title, subject, grade_year, exam_type, exam_json)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                user["id"],
                exam.get("header", {}).get("title", f"{req.exam_type} {req.subject}"),
                req.subject,
                req.grade_year,
                req.exam_type,
                json.dumps(exam, ensure_ascii=False),
            ),
        )
        exam_id = cur.lastrowid
    increment_user_trial(user["id"])
    return {"id": exam_id, "exam": exam}


@app.get("/api/exams/saved")
def list_saved_exams(user=Depends(get_current_user)):
    with get_db() as conn:
        rows = conn.execute(
            "SELECT * FROM generated_exams WHERE user_id = ? ORDER BY created_at DESC, id DESC LIMIT 30",
            (user["id"],),
        ).fetchall()
    items = []
    for r in rows:
        d = dict(r)
        try:
            d["exam_json"] = json.loads(d.get("exam_json") or "{}")
        except Exception:
            d["exam_json"] = {}
        items.append(d)
    return {"items": items}


@app.delete("/api/exams/saved/{exam_id}")
def delete_saved_exam(exam_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        conn.execute("DELETE FROM generated_exams WHERE id = ? AND user_id = ?", (exam_id, user["id"]))
    return {"deleted": True}


@app.post("/api/exams/export-docx")
def api_export_bem_docx(req: ExportBemDocxRequest, user=Depends(get_current_user)):
    docx_bytes = export_bem_exam_docx(
        exam=req.exam,
        school_name=user.get("school_name") or "",
        wilaya=user.get("wilaya") or "عين الدفلى",
        teacher_name=user.get("full_name") or "الأستاذ محمد فتحة",
        include_correction=req.include_correction,
    )
    return Response(
        content=docx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": 'attachment; filename="alfateh_bem_exam.docx"'},
    )


# ---------- Daily Lesson Logs (الدفتر اليومي) & Seating Quick Actions ----------
class CreateLessonLogRequest(BaseModel):
    log_date: str
    unit_name: str = ""
    lesson_title: str
    progress_note: str = ""
    homework: str = ""


class SeatingQuickActionRequest(BaseModel):
    student_id: int
    action: str  # "participation_plus" | "absent" | "late" | "tools_minus"
    record_date: str = ""


@app.get("/api/classes/{class_id}/lesson-logs")
def get_lesson_logs(class_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute("SELECT id FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        rows = conn.execute(
            "SELECT * FROM lesson_logs WHERE class_id = ? ORDER BY log_date DESC, id DESC LIMIT 60",
            (class_id,),
        ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.post("/api/classes/{class_id}/lesson-logs")
def create_lesson_log(class_id: int, req: CreateLessonLogRequest, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute("SELECT id FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        cur = conn.execute(
            """
            INSERT INTO lesson_logs (user_id, class_id, log_date, unit_name, lesson_title, progress_note, homework)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user["id"],
                class_id,
                req.log_date.strip() or datetime.date.today().isoformat(),
                req.unit_name.strip(),
                req.lesson_title.strip(),
                req.progress_note.strip(),
                req.homework.strip(),
            ),
        )
        new_id = cur.lastrowid
    return {"id": new_id, "saved": True}


@app.delete("/api/lesson-logs/{log_id}")
def delete_lesson_log(log_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        conn.execute("DELETE FROM lesson_logs WHERE id = ? AND user_id = ?", (log_id, user["id"]))
    return {"deleted": True}


@app.post("/api/classes/{class_id}/seating-quick-action")
def seating_quick_action(class_id: int, req: SeatingQuickActionRequest, user=Depends(get_current_user)):
    date_str = req.record_date.strip() or datetime.date.today().isoformat()
    with get_db() as conn:
        cls = conn.execute("SELECT * FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        st = conn.execute("SELECT id, last_name, first_name FROM students WHERE id = ? AND class_id = ?", (req.student_id, class_id)).fetchone()
        if not st:
            raise HTTPException(status_code=404, detail="التلميذ غير موجود")

        if req.action in ("absent", "late"):
            conn.execute(
                """
                INSERT INTO attendance_records (class_id, student_id, record_date, status, note)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(class_id, student_id, record_date) DO UPDATE SET status=excluded.status
                """,
                (class_id, req.student_id, date_str, req.action, "مسجّل من مخطط الجلوس"),
            )
            return {"ok": True, "message": f"تم تسجيل {'غياب' if req.action == 'absent' else 'تأخر'} للتلميذ {st['last_name']} {st['first_name']}"}

        # Update continuous assessment participation or tools
        ca = conn.execute("SELECT * FROM continuous_assessments WHERE student_id = ?", (req.student_id,)).fetchone()
        cur_vals = dict(ca) if ca else {
            "behavior": 2.0, "attendance_score": 2.0, "tools": 2.0, "notebook": 0.0,
            "participation": 2.0, "effectiveness": 0.0, "written_work": 1.0,
            "homework": 2.0, "teamwork": 2.0, "initiative": 1.0,
        }
        max_part = 4.0 if cls["level"] == "middle" else 2.0
        if req.action == "participation_plus":
            cur_vals["participation"] = min(max_part, round((cur_vals.get("participation") or 0.0) + 0.5, 2))
            msg = f"تمت إضافة +0.5 للمشاركة ({cur_vals['participation']}/{max_part}) — {st['last_name']} {st['first_name']}"
        else:
            cur_vals["tools"] = max(0.0, round((cur_vals.get("tools") or 2.0) - 0.5, 2))
            msg = f"تم خصم -0.5 لنسيان الأدوات ({cur_vals['tools']}/2) — {st['last_name']} {st['first_name']}"

        total = round(
            sum(
                float(cur_vals.get(k) or 0.0)
                for k in ("behavior", "attendance_score", "tools", "notebook", "participation", "effectiveness", "written_work", "homework", "teamwork", "initiative")
            ),
            2,
        )
        conn.execute(
            """
            INSERT INTO continuous_assessments (
                class_id, student_id, behavior, attendance_score, tools, notebook,
                participation, effectiveness, written_work, homework, teamwork, initiative, total_score
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(student_id) DO UPDATE SET
                participation=excluded.participation,
                tools=excluded.tools,
                total_score=excluded.total_score,
                updated_at=CURRENT_TIMESTAMP
            """,
            (
                class_id, req.student_id,
                cur_vals["behavior"], cur_vals["attendance_score"], cur_vals["tools"], cur_vals["notebook"],
                cur_vals["participation"], cur_vals["effectiveness"], cur_vals["written_work"],
                cur_vals["homework"], cur_vals["teamwork"], cur_vals["initiative"], total,
            ),
        )
    return {"ok": True, "total_score": total, "message": msg}


# ---------- 3-Term Annual Average Tracker (م.س = (ف1 + ف2 + ف3) / 3) ----------
class TermRecordEntry(BaseModel):
    student_id: int
    term1_avg: Optional[float] = None
    term2_avg: Optional[float] = None
    term3_avg: Optional[float] = None


class SaveTermRecordsRequest(BaseModel):
    entries: List[TermRecordEntry]


@app.get("/api/classes/{class_id}/term-tracker")
def get_term_tracker(class_id: int, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute(f"SELECT {CLASS_PUBLIC_COLS} FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        rows = conn.execute(
            """
            SELECT s.id AS student_id, s.last_name, s.first_name, s.average AS current_avg,
                   tr.term1_avg, tr.term2_avg, tr.term3_avg, tr.annual_avg
            FROM students s
            LEFT JOIN student_term_records tr ON tr.student_id = s.id
            WHERE s.class_id = ?
            ORDER BY s.row_index ASC
            """,
            (class_id,),
        ).fetchall()
    items = []
    for r in rows:
        d = dict(r)
        if d["term1_avg"] is None and d["current_avg"] is not None:
            d["term1_avg"] = d["current_avg"]
        vals = [x for x in (d["term1_avg"], d["term2_avg"], d["term3_avg"]) if x is not None]
        if vals and d["annual_avg"] is None:
            d["annual_avg"] = round(sum(vals) / len(vals), 2)
        items.append(d)
    return {"class": dict(cls), "items": items}


@app.put("/api/classes/{class_id}/term-tracker")
def save_term_tracker(class_id: int, req: SaveTermRecordsRequest, user=Depends(get_current_user)):
    with get_db() as conn:
        cls = conn.execute("SELECT id FROM classes WHERE id = ? AND user_id = ?", (class_id, user["id"])).fetchone()
        if not cls:
            raise HTTPException(status_code=404, detail="الفوج غير موجود")
        for ent in req.entries:
            vals = [x for x in (ent.term1_avg, ent.term2_avg, ent.term3_avg) if x is not None]
            annual = round(sum(vals) / len(vals), 2) if vals else None
            conn.execute(
                """
                INSERT INTO student_term_records (class_id, student_id, term1_avg, term2_avg, term3_avg, annual_avg)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(student_id) DO UPDATE SET
                    term1_avg=excluded.term1_avg,
                    term2_avg=excluded.term2_avg,
                    term3_avg=excluded.term3_avg,
                    annual_avg=excluded.annual_avg,
                    updated_at=CURRENT_TIMESTAMP
                """,
                (class_id, ent.student_id, ent.term1_avg, ent.term2_avg, ent.term3_avg, annual),
            )
    return {"saved": True, "count": len(req.entries)}


# ---------- Class Error Heatmap & Remedial Session Plan (from Graded Papers) ----------
@app.get("/api/grader/error-analysis")
def get_grader_error_analysis(subject: str = "", user=Depends(get_current_user)):
    with get_db() as conn:
        if subject.strip():
            rows = conn.execute(
                "SELECT * FROM graded_papers WHERE user_id = ? AND subject_name LIKE ? ORDER BY id DESC LIMIT 100",
                (user["id"], f"%{subject.strip()}%"),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM graded_papers WHERE user_id = ? ORDER BY id DESC LIMIT 100",
                (user["id"],),
            ).fetchall()

    q_stats: Dict[str, Dict[str, Any]] = {}
    scores = []
    for r in rows:
        scores.append((float(r["total_score"] or 0), float(r["max_score"] or 20)))
        try:
            res = json.loads(r["result_json"] or "{}")
        except Exception:
            res = {}
        sections = res.get("sections") or []
        for sec in sections:
            sec_title = sec.get("section_title", "")
            for it in sec.get("items", []):
                q_key = f"{sec_title} — {it.get('question', '')}".strip(" —")
                if q_key not in q_stats:
                    q_stats[q_key] = {
                        "question": q_key,
                        "attempts": 0,
                        "correct_count": 0,
                        "partial_count": 0,
                        "wrong_count": 0,
                        "sum_awarded": 0.0,
                        "sum_max": 0.0,
                    }
                st = q_stats[q_key]
                st["attempts"] += 1
                st["sum_awarded"] += float(it.get("awarded_points") or 0)
                st["sum_max"] += float(it.get("max_points") or 1)
                status = it.get("status", "partial")
                if status == "correct":
                    st["correct_count"] += 1
                elif status == "wrong":
                    st["wrong_count"] += 1
                else:
                    st["partial_count"] += 1

    analysis = []
    for st in q_stats.values():
        avg_pct = round((st["sum_awarded"] / st["sum_max"]) * 100, 1) if st["sum_max"] > 0 else 0.0
        fail_pct = round(100.0 - avg_pct, 1)
        analysis.append({
            **st,
            "success_pct": avg_pct,
            "error_pct": fail_pct,
        })
    analysis.sort(key=lambda x: x["error_pct"], reverse=True)

    remedial_plan = []
    for item in analysis[:4]:
        if item["error_pct"] >= 35:
            remedial_plan.append({
                "target": item["question"],
                "error_pct": item["error_pct"],
                "recommendation": f"برمجة نشاط معالجة موجه حول «{item['question']}» (نسبة التعثر {item['error_pct']}%) مع أمثلة تطبيقية وتصحيح جماعي على السبورة.",
            })

    avg_score = round(sum(s[0] for s in scores) / len(scores), 2) if scores else 0.0
    return {
        "papers_analyzed": len(rows),
        "average_score": avg_score,
        "questions": analysis,
        "remedial_plan": remedial_plan,
    }


# ---------- Full Backup & Restore ----------
@app.get("/api/backup/export")
def export_user_backup(user=Depends(get_current_user)):
    with get_db() as conn:
        classes = [sanitize_class_row(r) for r in conn.execute(f"SELECT {CLASS_PUBLIC_COLS} FROM classes WHERE user_id = ?", (user["id"],)).fetchall()]
        class_ids = [c["id"] for c in classes]
        students = []
        ca_rows = []
        att_rows = []
        logs = [dict(r) for r in conn.execute("SELECT * FROM lesson_logs WHERE user_id = ?", (user["id"],)).fetchall()]
        papers = [dict(r) for r in conn.execute("SELECT * FROM graded_papers WHERE user_id = ?", (user["id"],)).fetchall()]
        exams = [dict(r) for r in conn.execute("SELECT * FROM generated_exams WHERE user_id = ?", (user["id"],)).fetchall()]
        if class_ids:
            qmarks = ",".join("?" for _ in class_ids)
            students = [dict(r) for r in conn.execute(f"SELECT * FROM students WHERE class_id IN ({qmarks})", class_ids).fetchall()]
            ca_rows = [dict(r) for r in conn.execute(f"SELECT * FROM continuous_assessments WHERE class_id IN ({qmarks})", class_ids).fetchall()]
            att_rows = [dict(r) for r in conn.execute(f"SELECT * FROM attendance_records WHERE class_id IN ({qmarks})", class_ids).fetchall()]

    backup = {
        "platform": "منصة الفاتح — للدكتور محمد فتحة",
        "exported_at": datetime.datetime.now().isoformat(),
        "teacher": {
            "full_name": user["full_name"],
            "school_name": user["school_name"],
            "wilaya": user["wilaya"],
            "level": user["level"],
            "subject": user["subject"],
        },
        "counts": {
            "classes": len(classes),
            "students": len(students),
            "graded_papers": len(papers),
            "lesson_logs": len(logs),
            "generated_exams": len(exams),
        },
        "classes": classes,
        "students": students,
        "continuous_assessments": ca_rows,
        "attendance_records": att_rows,
        "lesson_logs": logs,
        "graded_papers": papers,
        "generated_exams": exams,
    }
    return Response(
        content=json.dumps(backup, ensure_ascii=False, indent=2).encode("utf-8"),
        media_type="application/json",
        headers={"Content-Disposition": 'attachment; filename="alfateh_backup.json"'},
    )


# ---------- Active Learning Strategies Generator (5 Strategies + Printable Posters) ----------
class ActiveLearningRequest(BaseModel):
    education_level: str = "middle"  # primary | middle | high
    grade_year: str = "السنة الثانية متوسط"
    subject: str = "التاريخ والجغرافيا"
    lesson_element: str
    target_product: str
    duration_minutes: int = 15


@app.post("/api/active-learning/generate")
async def api_generate_active_learning(
    req: ActiveLearningRequest,
    x_gemini_key: Optional[str] = Header(default=None),
    user=Depends(get_current_user),
):
    if not req.lesson_element.strip() or not req.target_product.strip():
        raise HTTPException(status_code=400, detail="يرجى إدخال العنصر من الدرس والمنتج المنتظر")
    ensure_trial_available(user)
    res = await generate_active_learning_strategies(
        education_level=req.education_level,
        grade_year=req.grade_year,
        subject=req.subject,
        lesson_element=req.lesson_element.strip(),
        target_product=req.target_product.strip(),
        duration_minutes=req.duration_minutes,
        api_key_override=x_gemini_key,
    )
    increment_user_trial(user["id"])
    return res


@app.post("/api/active-learning/analyze-lesson")
async def api_analyze_lesson_for_active_learning(
    file: UploadFile = File(...),
    subject: str = Form("التاريخ والجغرافيا"),
    grade_year: str = Form("السنة الرابعة متوسط"),
    x_gemini_key: Optional[str] = Header(default=None),
    user=Depends(get_current_user),
):
    """Analyze a photographed notebook/textbook page or uploaded PDF/DOCX/TXT lesson file for Active Learning."""
    import base64
    from ai_router import generate_text_json, generate_vision_json, has_any_ai_key

    raw_bytes = await file.read()
    if not raw_bytes or len(raw_bytes) > 15 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="الملف فارغ أو يتجاوز الحد المسموح (15 ميغابايت)")

    fname = (file.filename or "").lower()
    ctype = (file.content_type or "").lower()
    is_image = ctype.startswith("image/") or fname.endswith((".jpg", ".jpeg", ".png", ".webp"))

    prompt = f"""أنت أستاذ جزائري خبير في طرائق التعلم النشط. حلّل محتوى صفحة الكراس / الدرس المرفقة لمادة {subject} ({grade_year}) واستخرج منه ما يلي بدقة لإنشاء استراتيجيات تعلم نشط فعالة:
أرجع JSON صالحاً فقط بدون أي نص خارج JSON:
{{
  "lesson_element": "عنوان الدرس أو العنصر الرئيسي المستهدف من الصفحة (سطر واحد واضح)",
  "target_product": "المنتج المنتظر الذي سينجزه التلاميذ في الأفواج (مثال: جدول مقارنة / خريطة ذهنية / استخلاص 3 نتائج / حل وضعية)",
  "key_concepts": ["مفهوم 1", "مفهوم 2", "مفهوم 3", "مفهوم 4"],
  "summary": "ملخص مركز للدرس في سطرين"
}}"""

    try:
        if is_image:
            if not has_any_ai_key(x_gemini_key, vision_required=True):
                raise HTTPException(status_code=503, detail="خدمة تحليل الصور غير مفعلة حالياً.")
            mime = ctype if ctype.startswith("image/") else ("image/png" if fname.endswith(".png") else "image/jpeg")
            parts = [
                {"text": prompt},
                {"inline_data": {"mime_type": mime, "data": base64.b64encode(raw_bytes).decode("ascii")}},
            ]
            parsed, provider = await generate_vision_json(parts, temperature=0.25, gemini_override=x_gemini_key, timeout=35.0)
        else:
            if fname.endswith(".pdf") or "pdf" in ctype:
                extracted = _extract_pdf_text(raw_bytes)
            elif fname.endswith(".docx") or "wordprocessingml" in ctype:
                extracted = _extract_docx_text(raw_bytes)
            else:
                extracted = raw_bytes.decode("utf-8", errors="ignore")
            extracted = (extracted or "").strip()[:12000]
            if len(extracted) < 20:
                raise HTTPException(status_code=400, detail="تعذر استخراج نص كافٍ من الملف. جرّب رفع صورة واضحة للصفحة أو ملف PDF/Word نصي.")
            parsed, provider = await generate_text_json(
                f"{prompt}\n\nمحتوى الدرس المرفق:\n{extracted}",
                temperature=0.25,
                gemini_override=x_gemini_key,
                timeout=30.0,
            )
        return {
            "lesson_element": str(parsed.get("lesson_element") or "").strip(),
            "target_product": str(parsed.get("target_product") or "").strip(),
            "key_concepts": [str(x).strip() for x in (parsed.get("key_concepts") or []) if str(x).strip()][:8],
            "summary": str(parsed.get("summary") or "").strip(),
            "provider": provider,
        }
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر تحليل ملف/صورة الدرس حالياً: {exc}")


# ---------- Paid Subscriptions (3 Free Trials + 3 BaridiMob Packages) ----------
BILLING_PLANS: Dict[str, Dict[str, Any]] = {
    "monthly": {
        "key": "monthly",
        "name": "الباقة الشهرية",
        "price_dzd": 1000,
        "duration_label": "لمدة شهر واحد (30 يوماً)",
        "duration_days": 30,
        "quota": 3000,
        "badge": "مرنة ومناسبة للشهر",
        "features": [
            "مسح كشوف النقاط بالكاميرا وحقن إكسل الرقمنة بلا قيود",
            "الإملاء الصوتي للنقاط وتعبئة التقديرات تلقائياً",
            "وضع الحصة الآن، حضور QR، والكراس اليومي الرسمي",
            "الاستراتيجيات التفاعلية الـ 6 ومولّد الفروض والاختبارات",
        ],
    },
    "term": {
        "key": "term",
        "name": "الباقة الفصلية",
        "price_dzd": 2000,
        "duration_label": "لمدة فصل دراسي (3 أشهر)",
        "duration_days": 90,
        "quota": 12000,
        "badge": "توفير 33% للفصل",
        "features": [
            "جميع خصائص المنصة مفتوحة طوال الفصل الدراسي",
            "محاضر مجالس الأقسام وخطط المعالجة البيداغوجية (Word/PDF)",
            "المصحح الآلي للأوراق ومولّد المواضيع مع التصحيح النموذجي",
            "شهادات التقدير، استدعاءات الأولياء، والنسخ الاحتياطي",
        ],
    },
    "annual": {
        "key": "annual",
        "name": "الباقة السنوية",
        "price_dzd": 3000,
        "duration_label": "لمدة سنة دراسية كاملة (12 شهراً)",
        "duration_days": 365,
        "quota": 50000,
        "badge": "الأكثر اختياراً • وفّر 75% ⭐",
        "features": [
            "جميع خدمات المنصة مفتوحة 100% طوال السنة الدراسية",
            "ماسح كشوف النقاط بالكاميرا + الإملاء الصوتي وحقن إكسل الرقمنة",
            "المصحح الآلي للأوراق + مولّد المواضيع والمذكرات البيداغوجية",
            "تقارير مجالس الأقسام، شهادات التقدير، حضور QR، والكراس اليومي",
        ],
    },
    "school": {
        "key": "school",
        "name": "اشتراك المؤسسات",
        "price_dzd": 5000,
        "duration_label": "لمدة سنة دراسية كاملة (للمؤسسة والطاقم)",
        "duration_days": 365,
        "quota": 200000,
        "badge": "مخصص للمؤسسات التربوية 🏫",
        "features": [
            "جميع خدمات المنصة مفتوحة 100% للمؤسسة والطاقم التربوي",
            "ماسح كشوف النقاط بالكاميرا + المصحح الآلي ومولّد المواضيع والمذكرات",
            "تقارير مجالس الأقسام والإحصائيات الشاملة وشهادات التفوق",
            "أولوية الدعم الفني المباشر وتفعيل سريع عبر الوصل",
        ],
    },
}

RECEIPTS_DIR = os.path.join(UPLOAD_DIR, "receipts")
os.makedirs(RECEIPTS_DIR, exist_ok=True)


def get_baridimob_settings(conn) -> Dict[str, str]:
    rows = conn.execute("SELECT key, value FROM platform_settings").fetchall()
    data = {r["key"]: r["value"] for r in rows}
    return {
        "baridimob_rip": data.get("baridimob_rip", "00799999000000000000"),
        "baridimob_ccp": data.get("baridimob_ccp", "00000000 / 00"),
        "baridimob_holder": data.get("baridimob_holder", "الدكتور محمد فتحة — منصة الفاتح"),
        "baridimob_phone": data.get("baridimob_phone", "0550 00 00 00"),
        "baridimob_note": data.get("baridimob_note", ""),
    }


def _default_billing_plans_list() -> List[Dict[str, Any]]:
    meta_extra = {
        "monthly": {
            "unit": "دج / شهر",
            "sub_note": "مناسبة لفترة الاختبارات وحجز النقاط",
            "featured": False,
            "enabled": True,
        },
        "term": {
            "unit": "دج / فصل",
            "sub_note": "أقل من 670 دج شهرياً طوال الفصل",
            "featured": False,
            "enabled": True,
        },
        "annual": {
            "unit": "دج / سنة",
            "sub_note": "أقل من 250 دج شهرياً — أفضل قيمة للأستاذ",
            "featured": True,
            "enabled": True,
        },
        "school": {
            "unit": "دج / سنة",
            "sub_note": "للمؤسسات التربوية والمدارس — جميع الخدمات مفتوحة",
            "featured": False,
            "enabled": True,
        },
    }
    out: List[Dict[str, Any]] = []
    for k in ("monthly", "term", "annual", "school"):
        base = dict(BILLING_PLANS[k])
        base.update(meta_extra[k])
        out.append(base)
    return out


def get_dynamic_billing_plans(conn, include_disabled: bool = False) -> List[Dict[str, Any]]:
    defaults = {p["key"]: p for p in _default_billing_plans_list()}
    row = conn.execute(
        "SELECT value FROM platform_settings WHERE key = ?",
        ("billing_plans_json",),
    ).fetchone()
    if row and row["value"]:
        try:
            saved = json.loads(row["value"])
            if isinstance(saved, list) and len(saved) > 0:
                merged: List[Dict[str, Any]] = []
                for item in saved:
                    if not isinstance(item, dict):
                        continue
                    k = str(item.get("key", "")).strip().lower()
                    if k not in defaults:
                        continue
                    plan_obj = dict(defaults[k])
                    plan_obj["name"] = str(item.get("name") or plan_obj["name"]).strip()
                    plan_obj["price_dzd"] = max(0, int(item.get("price_dzd", plan_obj["price_dzd"])))
                    plan_obj["unit"] = str(item.get("unit") or plan_obj["unit"]).strip()
                    plan_obj["duration_days"] = max(1, int(item.get("duration_days", plan_obj["duration_days"])))
                    plan_obj["duration_label"] = str(item.get("duration_label") or plan_obj["duration_label"]).strip()
                    plan_obj["badge"] = str(item.get("badge") if item.get("badge") is not None else plan_obj["badge"]).strip()
                    plan_obj["sub_note"] = str(item.get("sub_note") if item.get("sub_note") is not None else plan_obj["sub_note"]).strip()
                    plan_obj["featured"] = bool(item.get("featured", plan_obj["featured"]))
                    plan_obj["enabled"] = bool(item.get("enabled", True))
                    feats = item.get("features")
                    if isinstance(feats, list):
                        clean_feats = [str(f).strip() for f in feats if str(f).strip()]
                        if clean_feats:
                            plan_obj["features"] = clean_feats
                    merged.append(plan_obj)
                if merged:
                    return merged if include_disabled else [p for p in merged if p.get("enabled", True)]
        except Exception:
            pass
    base_list = _default_billing_plans_list()
    return base_list if include_disabled else [p for p in base_list if p.get("enabled", True)]


def ensure_trial_available(user: Dict[str, Any]):
    if user.get("role") == "admin":
        return
    plan = user.get("plan") or "free"
    if plan in ("monthly", "term", "annual", "lifetime", "pro", "school"):
        with get_db() as conn:
            row = conn.execute("SELECT plan_expires_at FROM users WHERE id = ?", (user["id"],)).fetchone()
            exp = (row["plan_expires_at"] if row else "") or ""
        if exp and exp != "unlimited":
            try:
                if datetime.date.fromisoformat(exp[:10]) < datetime.date.today():
                    raise HTTPException(
                        status_code=402,
                        detail="TRIAL_EXHAUSTED: انتهت صلاحية باقتك الحالية. يرجى تجديد الاشتراك عبر بريدي موب.",
                    )
            except ValueError:
                pass
        return
    # Free user: enforce 20 free trials (or current scan_quota); admin is always unlimited
    if user.get("role") == "admin":
        return
    quota = int(user.get("scan_quota") or 20)
    used = int(user.get("scans_used") or 0)
    if used >= quota:
        raise HTTPException(
            status_code=402,
            detail=f"TRIAL_EXHAUSTED: لقد استنفدت محاولاتك المجانية ({quota} محاولات). يرجى الترقية إلى إحدى باقات منصة الفاتح عبر بريدي موب للاستفادة من جميع الخصائص.",
        )


def increment_user_trial(user_id: int):
    with get_db() as conn:
        conn.execute("UPDATE users SET scans_used = scans_used + 1 WHERE id = ?", (user_id,))


@app.get("/api/billing/info")
def get_billing_info(user=Depends(get_current_user)):
    with get_db() as conn:
        urow = conn.execute(
            "SELECT plan, scan_quota, scans_used, plan_expires_at FROM users WHERE id = ?",
            (user["id"],),
        ).fetchone()
        settings = get_baridimob_settings(conn)
        dynamic_plans = get_dynamic_billing_plans(conn, include_disabled=False)
        reqs = [
            dict(r)
            for r in conn.execute(
                """
                SELECT id, plan_key, amount_dzd, sender_rip, reference_note, receipt_filename, status, admin_note, created_at, reviewed_at
                FROM payment_requests
                WHERE user_id = ?
                ORDER BY id DESC
                LIMIT 20
                """,
                (user["id"],),
            ).fetchall()
        ]
    plan = urow["plan"] if urow else "free"
    quota = int(urow["scan_quota"] or 20) if urow else 20
    used = int(urow["scans_used"] or 0) if urow else 0
    remaining = max(0, quota - used) if plan == "free" else 999999
    return {
        "plan": plan,
        "scan_quota": quota,
        "scans_used": used,
        "remaining_trials": remaining,
        "plan_expires_at": (urow["plan_expires_at"] if urow else "") or "",
        "plans": dynamic_plans,
        "baridimob": settings,
        "my_requests": reqs,
    }


@app.get("/api/admin/billing-plans")
def admin_get_billing_plans(admin=Depends(require_admin)):
    with get_db() as conn:
        return {"plans": get_dynamic_billing_plans(conn, include_disabled=True)}


@app.put("/api/admin/billing-plans")
def admin_update_billing_plans(body: Dict[str, Any], admin=Depends(require_admin)):
    plans = body.get("plans")
    if not isinstance(plans, list) or len(plans) == 0:
        raise HTTPException(status_code=400, detail="يرجى إرسال قائمة باقات صالحة")
    with get_db() as conn:
        payload_str = json.dumps(plans, ensure_ascii=False)
        existing = conn.execute(
            "SELECT key FROM platform_settings WHERE key = ?",
            ("billing_plans_json",),
        ).fetchone()
        if existing:
            conn.execute(
                "UPDATE platform_settings SET value = ? WHERE key = ?",
                (payload_str, "billing_plans_json"),
            )
        else:
            conn.execute(
                "INSERT INTO platform_settings (key, value) VALUES (?, ?)",
                ("billing_plans_json", payload_str),
            )
        updated = get_dynamic_billing_plans(conn, include_disabled=True)
    return {"ok": True, "plans": updated}


@app.post("/api/billing/submit-payment")
async def submit_baridimob_payment(
    plan_key: str = Form(...),
    sender_rip: str = Form(""),
    reference_note: str = Form(""),
    receipt_file: UploadFile = File(...),
    user=Depends(get_current_user),
):
    if plan_key not in BILLING_PLANS:
        raise HTTPException(status_code=400, detail="الباقة المختارة غير صالحة")
    plan_info = BILLING_PLANS[plan_key]
    raw = await receipt_file.read()
    if not raw or len(raw) > 12 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="يرجى رفع صورة أو ملف وصل تحويل صالح (أقل من 12 ميغا)")
    ext = os.path.splitext(receipt_file.filename or "receipt.jpg")[1].lower() or ".jpg"
    stored_name = f"receipt_{user['id']}_{uuid.uuid4().hex[:10]}{ext}"
    stored_path = os.path.join(RECEIPTS_DIR, stored_name)
    try:
        with open(stored_path, "wb") as f:
            f.write(raw)
    except Exception:
        pass
    receipt_b64 = base64.b64encode(raw).decode("ascii")

    with get_db() as conn:
        cur = conn.execute(
            """
            INSERT INTO payment_requests (user_id, plan_key, amount_dzd, sender_rip, reference_note, receipt_path, receipt_filename, receipt_b64, status)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'pending')
            """,
            (
                user["id"],
                plan_key,
                plan_info["price_dzd"],
                sender_rip.strip(),
                reference_note.strip(),
                stored_path,
                receipt_file.filename or stored_name,
                receipt_b64,
            ),
        )
        req_id = cur.lastrowid
    _notify_admin_telegram(
        f"💳 وصل اشتراك جديد (BaridiMob) #{req_id}\nالأستاذ: {user.get('full_name')} ({user.get('email')})\nالباقة: {plan_info['name']} — {plan_info['price_dzd']} دج\nملاحظة: {reference_note.strip() or '—'}"
    )
    return {
        "id": req_id,
        "status": "pending",
        "message": "تم استلام وصل حوالة بريدي موب بنجاح! سيتم مراجعته وتفعيل باقتك من طرف الإدارة قريباً.",
    }


class ReviewPaymentRequest(BaseModel):
    action: str  # "approve" | "reject"
    admin_note: str = ""


class BaridiMobSettingsRequest(BaseModel):
    baridimob_rip: str
    baridimob_ccp: str = ""
    baridimob_holder: str
    baridimob_phone: str = ""
    baridimob_note: str = ""


@app.get("/api/admin/payment-requests")
def admin_list_payment_requests(admin=Depends(require_admin)):
    with get_db() as conn:
        rows = conn.execute(
            """
            SELECT
                pr.id, pr.user_id, pr.plan_key, pr.amount_dzd, pr.sender_rip,
                pr.reference_note, pr.receipt_path, pr.receipt_filename,
                pr.status, pr.admin_note, pr.created_at, pr.reviewed_at,
                u.full_name, u.email, u.phone, u.school_name, u.wilaya, u.plan AS current_plan
            FROM payment_requests pr
            JOIN users u ON u.id = pr.user_id
            ORDER BY CASE WHEN pr.status = 'pending' THEN 0 ELSE 1 END, pr.created_at DESC, pr.id DESC
            LIMIT 150
            """
        ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.get("/api/admin/payment-requests/{req_id}/receipt")
def admin_get_payment_receipt(req_id: int, token: str = "", authorization: Optional[str] = Header(default=None)):
    # Allow either Authorization header or query token for direct <img>/<iframe> preview
    auth_tok = ""
    if authorization and authorization.lower().startswith("bearer "):
        auth_tok = authorization.split(" ", 1)[1].strip()
    elif token:
        auth_tok = token.strip()
    if not auth_tok:
        raise HTTPException(status_code=401, detail="غير مصرح")
    try:
        payload = jwt.decode(auth_tok, JWT_SECRET, algorithms=[JWT_ALGO])
        uid = int(payload["sub"])
    except Exception:
        raise HTTPException(status_code=401, detail="رمز غير صالح")
    with get_db() as conn:
        u = conn.execute("SELECT role FROM users WHERE id = ?", (uid,)).fetchone()
        if not u or u["role"] != "admin":
            raise HTTPException(status_code=403, detail="صلاحية المدير مطلوبة")
        pr = conn.execute(
            "SELECT receipt_b64, receipt_path, receipt_filename FROM payment_requests WHERE id = ?",
            (req_id,),
        ).fetchone()
    if not pr:
        raise HTTPException(status_code=404, detail="ملف الحوالة غير موجود")
    data: Optional[bytes] = None
    if pr.get("receipt_b64"):
        try:
            data = base64.b64decode(pr["receipt_b64"])
        except Exception:
            data = None
    if data is None and pr.get("receipt_path") and os.path.exists(pr["receipt_path"]):
        with open(pr["receipt_path"], "rb") as f:
            data = f.read()
    if not data:
        raise HTTPException(status_code=404, detail="ملف الحوالة غير موجود على الخادم (تم رفعه قبل تحديث قاعدة البيانات)")
    fname = (pr.get("receipt_filename") or "").lower()
    if fname.endswith(".pdf") or data[:4] == b"%PDF":
        mtype = "application/pdf"
    elif fname.endswith(".png") or data[:4] == b"\x89PNG":
        mtype = "image/png"
    elif fname.endswith(".webp"):
        mtype = "image/webp"
    else:
        mtype = "image/jpeg"
    return Response(
        content=data,
        media_type=mtype,
        headers={"Content-Disposition": f'inline; filename="{fname or "receipt"}"'},
    )


@app.post("/api/admin/payment-requests/{req_id}/review")
def admin_review_payment_request(
    req_id: int,
    req: ReviewPaymentRequest,
    admin=Depends(require_admin),
):
    if req.action not in ("approve", "reject"):
        raise HTTPException(status_code=400, detail="إجراء غير صالح")
    with get_db() as conn:
        pr = conn.execute("SELECT * FROM payment_requests WHERE id = ?", (req_id,)).fetchone()
        if not pr:
            raise HTTPException(status_code=404, detail="طلب الدفع غير موجود")

        if req.action == "approve":
            plan_key = pr["plan_key"]
            pinfo = BILLING_PLANS.get(plan_key, BILLING_PLANS["term"])
            if pinfo["duration_days"] > 0:
                exp_str = (datetime.date.today() + datetime.timedelta(days=pinfo["duration_days"])).isoformat()
            else:
                exp_str = "unlimited"
            conn.execute(
                """
                UPDATE users
                SET plan = ?, scan_quota = ?, is_active = 1, plan_expires_at = ?
                WHERE id = ?
                """,
                (plan_key, pinfo["quota"], exp_str, pr["user_id"]),
            )
            conn.execute(
                """
                UPDATE payment_requests
                SET status = 'approved', admin_note = ?, reviewed_at = CURRENT_TIMESTAMP
                WHERE id = ?
                """,
                (req.admin_note.strip() or f"تم تفعيل {pinfo['name']} بنجاح", req_id),
            )
            return {"status": "approved", "plan": plan_key, "plan_expires_at": exp_str}
        else:
            conn.execute(
                """
                UPDATE payment_requests
                SET status = 'rejected', admin_note = ?, reviewed_at = CURRENT_TIMESTAMP
                WHERE id = ?
                """,
                (req.admin_note.strip() or "تعذر تأكيد الحوالة — يرجى التحقق وإعادة الإرسال", req_id),
            )
            return {"status": "rejected"}


@app.get("/api/admin/baridimob-settings")
def admin_get_baridimob_settings(admin=Depends(require_admin)):
    with get_db() as conn:
        return get_baridimob_settings(conn)


@app.put("/api/admin/baridimob-settings")
def admin_update_baridimob_settings(
    req: BaridiMobSettingsRequest,
    admin=Depends(require_admin),
):
    pairs = {
        "baridimob_rip": req.baridimob_rip.strip(),
        "baridimob_ccp": req.baridimob_ccp.strip(),
        "baridimob_holder": req.baridimob_holder.strip(),
        "baridimob_phone": req.baridimob_phone.strip(),
        "baridimob_note": req.baridimob_note.strip(),
    }
    with get_db() as conn:
        for k, v in pairs.items():
            conn.execute(
                "INSERT INTO platform_settings (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (k, v),
            )
    return {"saved": True, **pairs}


# ---------- Google AdSense Settings (Owner Controlled) ----------
class AdSenseSettingsRequest(BaseModel):
    adsense_enabled: bool = False
    adsense_client_id: str = ""
    adsense_slot_top: str = ""
    adsense_slot_bottom: str = ""
    adsense_hide_for_pro: bool = True


def _get_adsense_settings(conn) -> Dict[str, Any]:
    rows = conn.execute(
        "SELECT key, value FROM platform_settings WHERE key LIKE 'adsense_%'"
    ).fetchall()
    raw = {r["key"]: r["value"] for r in rows}
    return {
        "adsense_enabled": raw.get("adsense_enabled", "0") == "1",
        "adsense_client_id": raw.get("adsense_client_id", ""),
        "adsense_slot_top": raw.get("adsense_slot_top", ""),
        "adsense_slot_bottom": raw.get("adsense_slot_bottom", ""),
        "adsense_hide_for_pro": raw.get("adsense_hide_for_pro", "1") != "0",
    }


@app.get("/api/adsense-config")
def get_public_adsense_config():
    with get_db() as conn:
        return _get_adsense_settings(conn)


@app.put("/api/admin/adsense-settings")
def admin_update_adsense_settings(
    req: AdSenseSettingsRequest,
    admin=Depends(require_admin),
):
    pairs = {
        "adsense_enabled": "1" if req.adsense_enabled else "0",
        "adsense_client_id": req.adsense_client_id.strip(),
        "adsense_slot_top": req.adsense_slot_top.strip(),
        "adsense_slot_bottom": req.adsense_slot_bottom.strip(),
        "adsense_hide_for_pro": "1" if req.adsense_hide_for_pro else "0",
    }
    with get_db() as conn:
        for k, v in pairs.items():
            conn.execute(
                "INSERT INTO platform_settings (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (k, v),
            )
    return {
        "saved": True,
        "adsense_enabled": req.adsense_enabled,
        "adsense_client_id": req.adsense_client_id.strip(),
        "adsense_slot_top": req.adsense_slot_top.strip(),
        "adsense_slot_bottom": req.adsense_slot_bottom.strip(),
        "adsense_hide_for_pro": req.adsense_hide_for_pro,
    }


# ---------- Full Database Backup & Restore (Never Lose Member Data!) ----------
BACKUP_TABLES = [
    "users",
    "platform_settings",
    "announcements",
    "classes",
    "students",
    "continuous_assessments",
    "attendance_records",
    "graded_papers",
    "lesson_logs",
    "student_term_records",
    "generated_exams",
    "payment_requests",
    "scan_logs",
]


@app.get("/api/admin/db-backup")
def admin_export_full_db_backup(admin=Depends(require_admin)):
    import base64

    tables_dump: Dict[str, List[Dict[str, Any]]] = {}
    counts: Dict[str, int] = {}
    with get_db() as conn:
        existing_tables = {
            r["name"]
            for r in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            ).fetchall()
        }
        for tbl in BACKUP_TABLES:
            if tbl not in existing_tables:
                continue
            rows = conn.execute(f"SELECT * FROM {tbl}").fetchall()
            serialized = []
            for r in rows:
                d = dict(r)
                for k, v in list(d.items()):
                    if isinstance(v, (bytes, bytearray, memoryview)):
                        d[k] = {"__b64__": base64.b64encode(bytes(v)).decode("ascii")}
                    elif isinstance(v, (datetime.datetime, datetime.date)):
                        d[k] = v.isoformat()
                serialized.append(d)
            tables_dump[tbl] = serialized
            counts[tbl] = len(serialized)

    payload = {
        "platform": "Al-Fateh Platform",
        "backup_version": "1.1",
        "exported_at": datetime.datetime.utcnow().isoformat() + "Z",
        "counts": counts,
        "tables": tables_dump,
    }
    stamp = datetime.datetime.utcnow().strftime("%Y-%m-%d_%H%M")
    content = json.dumps(payload, ensure_ascii=False, default=str).encode("utf-8")
    return Response(
        content=content,
        media_type="application/json",
        headers={
            "Content-Disposition": f'attachment; filename="alfateh_full_db_backup_{stamp}.json"'
        },
    )


@app.post("/api/admin/db-restore")
async def admin_restore_full_db_backup(
    file: UploadFile = File(...),
    admin=Depends(require_admin),
):
    import base64

    raw = await file.read()
    try:
        payload = json.loads(raw.decode("utf-8"))
    except Exception:
        raise HTTPException(status_code=400, detail="ملف النسخة الاحتياطية غير صالح (يجب أن يكون ملف JSON من منصة الفاتح)")

    tables_data = payload.get("tables")
    if not isinstance(tables_data, dict):
        raise HTTPException(status_code=400, detail="بنية ملف النسخة الاحتياطية غير صحيحة")

    restored_counts: Dict[str, int] = {}
    with get_db() as conn:
        conn.execute("PRAGMA foreign_keys = OFF")
        existing_tables = {
            r["name"]
            for r in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            ).fetchall()
        }
        for tbl in BACKUP_TABLES:
            rows = tables_data.get(tbl)
            if not rows or tbl not in existing_tables or not isinstance(rows, list):
                continue
            valid_cols = {
                r["name"] for r in conn.execute(f"PRAGMA table_info({tbl})").fetchall()
            }
            inserted = 0
            for row in rows:
                if not isinstance(row, dict):
                    continue
                cols = [c for c in row.keys() if c in valid_cols]
                if not cols:
                    continue
                vals = []
                for c in cols:
                    v = row[c]
                    if isinstance(v, dict) and "__b64__" in v:
                        v = base64.b64decode(v["__b64__"])
                    vals.append(v)
                placeholders = ",".join(["?"] * len(cols))
                col_list = ",".join(cols)
                conn.execute(
                    f"INSERT OR REPLACE INTO {tbl} ({col_list}) VALUES ({placeholders})",
                    vals,
                )
                inserted += 1
            restored_counts[tbl] = inserted
        conn.execute("PRAGMA foreign_keys = ON")

    # Ensure owner admin stays active after restore
    seed_default_admin()
    return {"restored": True, "counts": restored_counts}


# ==============================================================================
#  AL-FATEH 2.0: PREPAID ACTIVATION CODES, 69-WILAYA ANALYTICS & AI LESSON PLANS
# ==============================================================================

class GenerateActivationCodesRequest(BaseModel):
    plan_key: str = "annual"  # term | annual | lifetime
    count: int = 5
    note: str = ""


class RedeemActivationCodeRequest(BaseModel):
    code: str


class GenerateLessonPlanRequest(BaseModel):
    level: str = "middle"  # primary | middle | high
    grade_year: str = "السنة الرابعة متوسط"
    subject: str = "التاريخ والجغرافيا"
    unit_name: str = ""
    lesson_title: str
    duration: str = "ساعة واحدة (01 سا)"
    extra_notes: str = ""


class ExportLessonPlanDocxRequest(BaseModel):
    plan: Dict[str, Any]
    teacher_name: str = ""
    school_name: str = ""


def _generate_random_code(prefix: str = "FATEH") -> str:
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    p1 = "".join(secrets.choice(alphabet) for _ in range(4))
    p2 = "".join(secrets.choice(alphabet) for _ in range(4))
    return f"{prefix}-{p1}-{p2}"


@app.post("/api/admin/activation-codes/generate")
def admin_generate_activation_codes(
    body: GenerateActivationCodesRequest,
    admin: Dict[str, Any] = Depends(require_admin),
):
    plan_key = (body.plan_key or "annual").strip().lower()
    plan_meta = SUBSCRIPTION_PLANS.get(plan_key)
    if not plan_meta:
        raise HTTPException(status_code=400, detail="نوع الباقة غير صالح (term / annual / lifetime)")
    count = max(1, min(int(body.count or 1), 100))
    prefix_map = {"term": "FTH-T", "annual": "FTH-Y", "lifetime": "FTH-L"}
    prefix = prefix_map.get(plan_key, "FATEH")
    created_codes: List[Dict[str, Any]] = []
    with get_db() as conn:
        for _ in range(count):
            for _attempt in range(10):
                code = _generate_random_code(prefix)
                existing = conn.execute(
                    "SELECT id FROM activation_codes WHERE code = ?", (code,)
                ).fetchone()
                if not existing:
                    break
            cur = conn.execute(
                """
                INSERT INTO activation_codes (code, plan_key, duration_days, quota, note, created_by_admin_id)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    code,
                    plan_key,
                    int(plan_meta["duration_days"]),
                    int(plan_meta["quota"]),
                    (body.note or "").strip(),
                    admin["id"],
                ),
            )
            created_codes.append(
                {
                    "id": cur.lastrowid,
                    "code": code,
                    "plan_key": plan_key,
                    "plan_name": plan_meta["name"],
                    "duration_days": int(plan_meta["duration_days"]),
                    "quota": int(plan_meta["quota"]),
                    "note": (body.note or "").strip(),
                    "is_used": False,
                }
            )
    return {"created": len(created_codes), "codes": created_codes}


@app.get("/api/admin/activation-codes")
def admin_list_activation_codes(admin: Dict[str, Any] = Depends(require_admin)):
    with get_db() as conn:
        rows = conn.execute(
            """
            SELECT ac.*, u.full_name AS used_by_name, u.email AS used_by_email, u.wilaya AS used_by_wilaya
            FROM activation_codes ac
            LEFT JOIN users u ON u.id = ac.used_by_user_id
            ORDER BY ac.id DESC
            LIMIT 300
            """
        ).fetchall()
    items = []
    for r in rows:
        d = dict(r)
        plan_meta = SUBSCRIPTION_PLANS.get(d.get("plan_key", ""), {})
        d["plan_name"] = plan_meta.get("name", d.get("plan_key", ""))
        d["is_used"] = bool(d.get("is_used"))
        items.append(d)
    return {"items": items}


@app.delete("/api/admin/activation-codes/{code_id}")
def admin_delete_activation_code(
    code_id: int,
    admin: Dict[str, Any] = Depends(require_admin),
):
    with get_db() as conn:
        row = conn.execute(
            "SELECT id, is_used FROM activation_codes WHERE id = ?", (code_id,)
        ).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="الكود غير موجود")
        conn.execute("DELETE FROM activation_codes WHERE id = ?", (code_id,))
    return {"deleted": True, "id": code_id}


@app.post("/api/billing/redeem-code")
def redeem_activation_code(
    body: RedeemActivationCodeRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    code_clean = (body.code or "").strip().upper()
    if not code_clean or len(code_clean) < 6:
        raise HTTPException(status_code=400, detail="يرجى إدخال كود التفعيل بشكل صحيح")

    with get_db() as conn:
        row = conn.execute(
            "SELECT * FROM activation_codes WHERE UPPER(code) = ?", (code_clean,)
        ).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="كود التفعيل غير صحيح، يرجى التأكد من الأحرف والأرقام")
        if int(row["is_used"] or 0) == 1:
            raise HTTPException(status_code=409, detail="هذا الكود مستعمل من قبل ولا يمكن استخدامه مجدداً")

        plan_key = row["plan_key"]
        plan_meta = SUBSCRIPTION_PLANS.get(plan_key, {"name": plan_key, "duration_days": 365, "quota": 5000})
        duration_days = int(row["duration_days"] or plan_meta["duration_days"])
        quota = int(row["quota"] or plan_meta["quota"])
        expires_at = (datetime.now(timezone.utc) + timedelta(days=duration_days)).isoformat()

        conn.execute(
            """
            UPDATE activation_codes
            SET is_used = 1, used_by_user_id = ?, used_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (user["id"], row["id"]),
        )
        conn.execute(
            """
            UPDATE users
            SET plan = ?, scan_quota = ?, plan_expires_at = ?
            WHERE id = ?
            """,
            (plan_key, quota, expires_at, user["id"]),
        )
        updated_user = conn.execute(
            "SELECT * FROM users WHERE id = ?", (user["id"],)
        ).fetchone()

    return {
        "redeemed": True,
        "plan": plan_key,
        "plan_name": plan_meta["name"],
        "scan_quota": quota,
        "plan_expires_at": expires_at,
        "message": f"🎉 مبروك! تم تفعيل {plan_meta['name']} لحسابك بنجاح وفوراً.",
        "user": _serialize_user(updated_user) if updated_user else None,
    }


@app.get("/api/admin/analytics/growth")
def admin_growth_analytics(admin: Dict[str, Any] = Depends(require_admin)):
    with get_db() as conn:
        wilaya_rows = conn.execute(
            """
            SELECT COALESCE(NULLIF(TRIM(wilaya), ''), 'غير محددة') AS wilaya,
                   COUNT(*) AS teachers_count,
                   SUM(CASE WHEN plan != 'free' THEN 1 ELSE 0 END) AS paid_count,
                   COALESCE(SUM(scans_used), 0) AS total_scans
            FROM users
            WHERE role != 'admin'
            GROUP BY COALESCE(NULLIF(TRIM(wilaya), ''), 'غير محددة')
            ORDER BY teachers_count DESC
            """
        ).fetchall()

        plan_rows = conn.execute(
            """
            SELECT plan, COUNT(*) AS count
            FROM users
            WHERE role != 'admin'
            GROUP BY plan
            ORDER BY count DESC
            """
        ).fetchall()

        codes_summary = conn.execute(
            """
            SELECT COUNT(*) AS total_codes,
                   SUM(CASE WHEN is_used = 1 THEN 1 ELSE 0 END) AS used_codes,
                   SUM(CASE WHEN is_used = 0 THEN 1 ELSE 0 END) AS available_codes
            FROM activation_codes
            """
        ).fetchone()

        referral_total = conn.execute(
            "SELECT COALESCE(SUM(referrals_count), 0) AS total FROM users"
        ).fetchone()

        top_referrers = conn.execute(
            """
            SELECT full_name, wilaya, referral_code, referrals_count, plan
            FROM users
            WHERE referrals_count > 0
            ORDER BY referrals_count DESC
            LIMIT 10
            """
        ).fetchall()

    return {
        "by_wilaya": [dict(r) for r in wilaya_rows],
        "wilayas_covered": sum(1 for r in wilaya_rows if r["wilaya"] != "غير محددة"),
        "by_plan": [dict(r) for r in plan_rows],
        "codes_summary": {
            "total_codes": int(codes_summary["total_codes"] or 0) if codes_summary else 0,
            "used_codes": int(codes_summary["used_codes"] or 0) if codes_summary else 0,
            "available_codes": int(codes_summary["available_codes"] or 0) if codes_summary else 0,
        },
        "total_referrals": int(referral_total["total"] or 0) if referral_total else 0,
        "top_referrers": [dict(r) for r in top_referrers],
    }


@app.post("/api/lesson-plans/generate")
async def api_generate_lesson_plan(
    body: GenerateLessonPlanRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    if not (body.lesson_title or "").strip():
        raise HTTPException(status_code=400, detail="يرجى كتابة عنوان الدرس أو الوضعية التعلمية")

    api_key = _resolve_gemini_key(user)
    plan = await generate_lesson_plan(
        level=body.level,
        grade_year=body.grade_year,
        subject=body.subject,
        unit_name=body.unit_name,
        lesson_title=body.lesson_title.strip(),
        duration=body.duration,
        extra_notes=body.extra_notes,
        api_key_override=api_key,
    )
    return plan


@app.post("/api/lesson-plans/export-docx")
def api_export_lesson_plan_docx(
    body: ExportLessonPlanDocxRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    teacher_name = (body.teacher_name or user.get("full_name") or "").strip()
    school_name = (body.school_name or user.get("school_name") or "").strip()
    docx_bytes = export_lesson_plan_docx(
        plan=body.plan,
        teacher_name=teacher_name,
        school_name=school_name,
    )
    title_slug = re.sub(r"[^\w\u0600-\u06FF-]+", "_", str((body.plan.get("header") or {}).get("lesson_title") or "lesson_plan"))[:40]
    from urllib.parse import quote
    encoded_name = quote(f"مذكرة_{title_slug}.docx")
    return StreamingResponse(
        io.BytesIO(docx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": f"attachment; filename=\"lesson_plan.docx\"; filename*=UTF-8''{encoded_name}"
        },
    )


class TeacherFeedbackRequest(BaseModel):
    category: str = "feature"
    message: str
    page_context: str = "/"


class FeedbackStatusUpdate(BaseModel):
    status: str = "resolved"


def _notify_admin_telegram(text: str):
    """Optional instant Telegram alert for admin when bot token + chat id are configured."""
    bot_token = os.getenv("ADMIN_TELEGRAM_BOT_TOKEN", "").strip()
    chat_id = os.getenv("ADMIN_TELEGRAM_CHAT_ID", "").strip()
    if not bot_token or not chat_id:
        return
    try:
        import urllib.request as _ureq
        payload = json.dumps({"chat_id": chat_id, "text": text[:3800]}).encode("utf-8")
        req = _ureq.Request(
            f"https://api.telegram.org/bot{bot_token}/sendMessage",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        _ureq.urlopen(req, timeout=5)
    except Exception:
        pass


@app.post("/api/feedback")
def submit_teacher_feedback(
    body: TeacherFeedbackRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    msg = (body.message or "").strip()
    if len(msg) < 3:
        raise HTTPException(status_code=400, detail="الرسالة قصيرة جداً")
    cat = (body.category or "feature").strip()[:40]
    ctx = (body.page_context or "/").strip()[:120]
    with get_db() as conn:
        cur = conn.execute(
            "INSERT INTO teacher_feedback (user_id, category, message, page_context, status) VALUES (?, ?, ?, ?, 'new')",
            (user["id"], cat, msg[:2000], ctx),
        )
        fid = cur.lastrowid
    _notify_admin_telegram(
        f"💬 ملاحظة جديدة في منصة الفاتح ({cat})\nالأستاذ: {user.get('full_name')} ({user.get('email')})\nالرسالة: {msg[:600]}"
    )
    return {"ok": True, "id": fid}


@app.get("/api/admin/feedback")
def admin_list_feedback(admin: Dict[str, Any] = Depends(require_admin)):
    with get_db() as conn:
        rows = conn.execute(
            """
            SELECT f.id, f.user_id, f.category, f.message, f.page_context, f.status, f.created_at,
                   u.full_name, u.email, u.wilaya
            FROM teacher_feedback f
            JOIN users u ON u.id = f.user_id
            ORDER BY f.id DESC
            LIMIT 200
            """
        ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.patch("/api/admin/feedback/{feedback_id}")
def admin_update_feedback_status(
    feedback_id: int,
    body: FeedbackStatusUpdate,
    admin: Dict[str, Any] = Depends(require_admin),
):
    st = "resolved" if body.status == "resolved" else "new"
    with get_db() as conn:
        conn.execute("UPDATE teacher_feedback SET status = ? WHERE id = ?", (st, feedback_id))
    return {"ok": True}


# ---------- End-to-End Encrypted Ephemeral Device Sync Relay (Phone <-> PC) ----------
_SYNC_RELAY_STORE: Dict[str, tuple] = {}  # code -> (expires_ts, ciphertext_str)
_SYNC_TTL_SECONDS = 15 * 60


class SyncPushRequest(BaseModel):
    payload: str


def _purge_expired_syncs():
    now = _time.time()
    expired = [k for k, (exp, _) in _SYNC_RELAY_STORE.items() if exp <= now]
    for k in expired:
        _SYNC_RELAY_STORE.pop(k, None)


@app.post("/api/sync/push")
def sync_push_encrypted(body: SyncPushRequest, request: Request):
    _enforce_rate_limit(request, "sync_push", max_hits=15, window_seconds=600)
    _purge_expired_syncs()
    if not body.payload or len(body.payload) > 8_000_000:
        raise HTTPException(status_code=400, detail="حجم النسخة المشفرة غير صالح (الحد الأقصى 8 ميغابايت).")
    if len(_SYNC_RELAY_STORE) > 200:
        _SYNC_RELAY_STORE.pop(next(iter(_SYNC_RELAY_STORE)), None)
    code = uuid.uuid4().hex[:6].upper()
    _SYNC_RELAY_STORE[code] = (_time.time() + _SYNC_TTL_SECONDS, body.payload)
    return {"code": code, "expires_in_min": 15}


@app.get("/api/sync/pull/{code}")
def sync_pull_encrypted(code: str, request: Request):
    _enforce_rate_limit(request, "sync_pull", max_hits=25, window_seconds=600)
    _purge_expired_syncs()
    key = (code or "").strip().upper()
    item = _SYNC_RELAY_STORE.pop(key, None)
    if not item or item[0] <= _time.time():
        raise HTTPException(status_code=404, detail="رمز النقل غير صالح أو منتهي الصلاحية.")
    return {"payload": item[1]}


# ---------- Teacher Contributor Rewards (+10 Bonus Scans on Approved Memo/Exam) ----------
class ContributorRewardRequest(BaseModel):
    user_id: int
    bonus_scans: int = 10
    reason: str = "مساهمة في بنك المذكرات والمواضيع"


@app.post("/api/admin/contributor-reward")
def admin_award_contributor(
    body: ContributorRewardRequest,
    admin: Dict[str, Any] = Depends(require_admin),
):
    bonus = max(1, min(100, int(body.bonus_scans or 10)))
    with get_db() as conn:
        u = conn.execute("SELECT id, full_name, email, scan_quota FROM users WHERE id = ?", (body.user_id,)).fetchone()
        if not u:
            raise HTTPException(status_code=404, detail="المستخدم غير موجود")
        new_quota = int(u["scan_quota"] or 20) + bonus
        conn.execute("UPDATE users SET scan_quota = ? WHERE id = ?", (new_quota, body.user_id))
    _notify_admin_telegram(
        f"🎁 مكافأة مساهم: تم منح +{bonus} رصيد مسح للأستاذ {u['full_name']} ({u['email']}) — السبب: {body.reason}"
    )
    return {"ok": True, "user_id": body.user_id, "new_scan_quota": new_quota, "bonus_added": bonus}


# ---------- AI Camera / Image Timetable Scanner (جدول استعمال الزمن للأستاذ) ----------
@app.post("/api/timetable/scan")
async def api_scan_timetable(
    image: UploadFile = File(...),
    x_gemini_key: Optional[str] = Header(default=None),
    user: Dict[str, Any] = Depends(get_current_user),
):
    raw = await image.read()
    if not raw or len(raw) > 15 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="يرجى رفع صورة صالحة لجدول استعمال الزمن (أقل من 15 ميغا).")
    api_key = (x_gemini_key or "").strip() or None
    try:
        result = await scan_timetable_image(raw, api_key_override=api_key)
        return result
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر تحليل صورة جدول استعمال الزمن: {exc}")


# ---------- Promo & Gift Codes (أكواد الترويج والهدايا للاشتراكات) ----------
def _ensure_promo_tables(conn):
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS promo_codes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT UNIQUE NOT NULL,
            reward_type TEXT NOT NULL DEFAULT 'trials',
            plan_key TEXT NOT NULL DEFAULT 'monthly',
            bonus_days INTEGER NOT NULL DEFAULT 30,
            bonus_trials INTEGER NOT NULL DEFAULT 50,
            max_uses INTEGER NOT NULL DEFAULT 50,
            used_count INTEGER NOT NULL DEFAULT 0,
            note TEXT NOT NULL DEFAULT '',
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS promo_redemptions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            promo_id INTEGER NOT NULL,
            user_id INTEGER NOT NULL,
            redeemed_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )


class CreatePromoCodeRequest(BaseModel):
    code: str
    reward_type: str = "trials"  # "trials" | "plan"
    plan_key: str = "monthly"
    bonus_days: int = 30
    bonus_trials: int = 50
    max_uses: int = 50
    note: str = ""


class RedeemPromoRequest(BaseModel):
    code: str


@app.get("/api/admin/promo-codes")
def admin_list_promo_codes(admin: Dict[str, Any] = Depends(require_admin)):
    with get_db() as conn:
        _ensure_promo_tables(conn)
        rows = conn.execute(
            "SELECT * FROM promo_codes ORDER BY id DESC LIMIT 100"
        ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.post("/api/admin/promo-codes")
def admin_create_promo_code(
    body: CreatePromoCodeRequest,
    admin: Dict[str, Any] = Depends(require_admin),
):
    clean_code = re.sub(r"[^A-Za-z0-9_-]", "", (body.code or "").strip().upper())
    if len(clean_code) < 3:
        raise HTTPException(status_code=400, detail="يجب أن يحتوي الكود على 3 أحرف أو أرقام على الأقل.")
    reward_type = "plan" if body.reward_type == "plan" else "trials"
    plan_key = body.plan_key if body.plan_key in ("monthly", "term", "annual", "lifetime") else "monthly"
    bonus_days = max(1, min(3650, int(body.bonus_days or 30)))
    bonus_trials = max(1, min(5000, int(body.bonus_trials or 50)))
    max_uses = max(1, min(10000, int(body.max_uses or 50)))
    with get_db() as conn:
        _ensure_promo_tables(conn)
        existing = conn.execute("SELECT id FROM promo_codes WHERE code = ?", (clean_code,)).fetchone()
        if existing:
            raise HTTPException(status_code=400, detail="هذا الكود موجود بالفعل.")
        cur = conn.execute(
            """
            INSERT INTO promo_codes (code, reward_type, plan_key, bonus_days, bonus_trials, max_uses, note)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (clean_code, reward_type, plan_key, bonus_days, bonus_trials, max_uses, (body.note or "").strip()[:180]),
        )
        promo_id = cur.lastrowid
    return {"ok": True, "id": promo_id, "code": clean_code}


@app.delete("/api/admin/promo-codes/{promo_id}")
def admin_delete_promo_code(
    promo_id: int,
    admin: Dict[str, Any] = Depends(require_admin),
):
    with get_db() as conn:
        _ensure_promo_tables(conn)
        conn.execute("DELETE FROM promo_codes WHERE id = ?", (promo_id,))
    return {"ok": True}


@app.post("/api/billing/redeem-promo")
def redeem_promo_code(
    body: RedeemPromoRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    clean_code = re.sub(r"[^A-Za-z0-9_-]", "", (body.code or "").strip().upper())
    if not clean_code:
        raise HTTPException(status_code=400, detail="يرجى إدخال كود الترويج أولاً.")
    with get_db() as conn:
        _ensure_promo_tables(conn)
        promo = conn.execute(
            "SELECT * FROM promo_codes WHERE code = ? AND is_active = 1",
            (clean_code,),
        ).fetchone()
        if not promo:
            raise HTTPException(status_code=404, detail="كود الترويج غير صالح أو منتهي الصلاحية.")
        if int(promo["used_count"] or 0) >= int(promo["max_uses"] or 0):
            raise HTTPException(status_code=400, detail="تم استنفاد الحد الأقصى لاستخدام هذا الكود.")
        already = conn.execute(
            "SELECT id FROM promo_redemptions WHERE promo_id = ? AND user_id = ?",
            (promo["id"], user["id"]),
        ).fetchone()
        if already:
            raise HTTPException(status_code=400, detail="لقد استخدمت هذا الكود سابقاً على حسابك.")

        u = conn.execute("SELECT id, plan, scan_quota, plan_expires_at FROM users WHERE id = ?", (user["id"],)).fetchone()
        if not u:
            raise HTTPException(status_code=404, detail="الحساب غير موجود.")

        if promo["reward_type"] == "plan":
            days = int(promo["bonus_days"] or 30)
            plan_key = promo["plan_key"] or "monthly"
            exp_dt = (datetime.utcnow() + timedelta(days=days)).strftime("%Y-%m-%d")
            new_quota = max(int(u["scan_quota"] or 20), 5000 if plan_key != "monthly" else 1000)
            conn.execute(
                "UPDATE users SET plan = ?, scan_quota = ?, plan_expires_at = ? WHERE id = ?",
                (plan_key, new_quota, exp_dt, user["id"]),
            )
            msg = f"🎉 مبروك! تم تفعيل باقة ({plan_key}) لمدة {days} يوماً بنجاح حتى {exp_dt}!"
        else:
            bonus = int(promo["bonus_trials"] or 50)
            new_quota = int(u["scan_quota"] or 20) + bonus
            conn.execute("UPDATE users SET scan_quota = ? WHERE id = ?", (new_quota, user["id"]))
            msg = f"🎁 مبروك! تمت إضافة +{bonus} محاولة ذكاء اصطناعي مجانية إلى رصيدك (الرصيد الجديد: {new_quota})!"

        conn.execute(
            "INSERT INTO promo_redemptions (promo_id, user_id) VALUES (?, ?)",
            (promo["id"], user["id"]),
        )
        conn.execute(
            "UPDATE promo_codes SET used_count = used_count + 1 WHERE id = ?",
            (promo["id"],),
        )
    return {"ok": True, "message": msg}


# ---------- Live Classroom AI Quiz Generator (مسابقة القسم المباشرة — Kahoot AI) ----------
class GenerateClassroomQuizRequest(BaseModel):
    subject: str
    grade_year: str
    topic: str
    question_count: int = 8
    reserve_count: int = 4


def _clean_quiz_questions(raw_questions: Any) -> List[Dict[str, Any]]:
    cleaned = []
    if not isinstance(raw_questions, list):
        return cleaned
    for q in raw_questions:
        if not isinstance(q, dict):
            continue
        opts = q.get("options") if isinstance(q.get("options"), list) else []
        if len(opts) < 2:
            continue
        try:
            c_idx = int(q.get("correct_index", 0))
        except Exception:
            c_idx = 0
        if c_idx < 0 or c_idx >= len(opts):
            c_idx = 0
        q_text = str(q.get("question") or "").strip()
        if not q_text:
            continue
        cleaned.append(
            {
                "question": q_text,
                "options": [str(o).strip() for o in opts[:4]],
                "correct_index": c_idx,
                "explanation": str(q.get("explanation") or "").strip(),
            }
        )
    return cleaned


@app.post("/api/quiz/generate")
async def api_generate_classroom_quiz(
    body: GenerateClassroomQuizRequest,
    x_gemini_key: Optional[str] = Header(default=None),
    user: Dict[str, Any] = Depends(get_current_user),
):
    from ai_router import generate_text_json, has_any_ai_key
    q_count = max(4, min(12, int(body.question_count or 8)))
    r_count = max(2, min(6, int(body.reserve_count or 4)))
    total_count = q_count + r_count
    if not has_any_ai_key(x_gemini_key, vision_required=False):
        raise HTTPException(status_code=503, detail="مفاتيح الذكاء الاصطناعي غير مفعلة حالياً.")
    prompt = f"""أنت أستاذ جزائري خبير. أنشئ مسابقة صفّية تفاعلية (اختيار من متعدد QCM) من {total_count} سؤالاً شيّقاً ومتنوعاً ومتدرج الصعوبة لتلاميذ {body.grade_year} في مادة {body.subject} حول موضوع: «{body.topic}».
الشروط:
- كل سؤال له 4 خيارات قصيرة وواضحة ومحددة دون تكرار بين الأسئلة.
- حدّد رقم الإجابة الصحيحة بدقة (`correct_index` من 0 إلى 3) مع شرح مختصر من سطر واحد (`explanation`).
- أرجع JSON صالحاً فقط:
{{
  "title": "مسابقة {body.subject}: {body.topic}",
  "questions": [
    {{
      "question": "نص السؤال الواضح؟",
      "options": ["الخيار أ", "الخيار ب", "الخيار ج", "الخيار د"],
      "correct_index": 0,
      "explanation": "التعليل العلمي المختصر للإجابة الصحيحة."
    }}
  ]
}}"""
    try:
        parsed, provider = await generate_text_json(
            prompt, temperature=0.45, gemini_override=x_gemini_key, timeout=35.0
        )
        cleaned = _clean_quiz_questions(parsed.get("questions") or [])
        if not cleaned:
            raise ValueError("لم يتم توليد أسئلة صالحة")
        main_qs = cleaned[:q_count]
        reserve_qs = cleaned[q_count:]
        return {
            "title": str(parsed.get("title") or f"مسابقة {body.subject}: {body.topic}"),
            "provider": provider,
            "questions": main_qs,
            "reserve_questions": reserve_qs,
        }
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر توليد المسابقة: {exc}")


@app.post("/api/quiz/generate-from-file")
async def api_generate_classroom_quiz_from_file(
    file: UploadFile = File(...),
    subject: str = Form("التاريخ والجغرافيا"),
    grade_year: str = Form("السنة الرابعة متوسط"),
    topic: str = Form(""),
    question_count: int = Form(8),
    reserve_count: int = Form(4),
    x_gemini_key: Optional[str] = Header(default=None),
    user: Dict[str, Any] = Depends(get_current_user),
):
    """Analyze a photographed notebook/textbook page or uploaded PDF/DOCX/TXT lesson file and generate Live Quiz questions + reserve swap questions."""
    import base64
    from ai_router import generate_text_json, generate_vision_json, has_any_ai_key

    raw_bytes = await file.read()
    if not raw_bytes or len(raw_bytes) > 15 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="الملف فارغ أو يتجاوز الحد المسموح (15 ميغابايت)")

    q_count = max(4, min(12, int(question_count or 8)))
    r_count = max(2, min(6, int(reserve_count or 4)))
    total_count = q_count + r_count

    fname = (file.filename or "").lower()
    ctype = (file.content_type or "").lower()
    is_image = ctype.startswith("image/") or fname.endswith((".jpg", ".jpeg", ".png", ".webp"))
    topic_hint = f" (موضوع إضافي: {topic.strip()})" if topic and topic.strip() else ""

    prompt = f"""أنت أستاذ جزائري خبير. اقرأ وحلّل بدقة صفحة الكراس أو الدرس المرفق لتلاميذ {grade_year} في مادة {subject}{topic_hint}، ثم استخرج منه مباشرة مسابقة صفّية تفاعلية (اختيار من متعدد QCM) مكوّنة من {total_count} سؤالاً متنوعاً ومباشراً من محتوى الدرس الفعلي المرفق.
الشروط:
- جميع الأسئلة يجب أن تستند إلى المعلومات والمفاهيم الموجودة فعلياً في الدرس/الصفحة المرفقة.
- كل سؤال له 4 خيارات قصيرة وواضحة ومحددة دون تكرار.
- حدّد رقم الإجابة الصحيحة بدقة (`correct_index` من 0 إلى 3) مع تعليل مختصر (`explanation`).
- أرجع JSON صالحاً فقط:
{{
  "title": "مسابقة من الدرس: ...",
  "extracted_summary": "ملخص سريع من سطرين لمحتوى الصفحة/الدرس الذي تم تحليله",
  "questions": [
    {{
      "question": "نص السؤال الواضح؟",
      "options": ["الخيار أ", "الخيار ب", "الخيار ج", "الخيار د"],
      "correct_index": 0,
      "explanation": "التعليل المختصر من الدرس."
    }}
  ]
}}"""

    try:
        if is_image:
            if not has_any_ai_key(x_gemini_key, vision_required=True):
                raise HTTPException(status_code=503, detail="خدمة تحليل صور الدروس غير مفعلة حالياً.")
            mime = ctype if ctype.startswith("image/") else ("image/png" if fname.endswith(".png") else "image/jpeg")
            parts = [
                {"text": prompt},
                {"inline_data": {"mime_type": mime, "data": base64.b64encode(raw_bytes).decode("ascii")}},
            ]
            parsed, provider = await generate_vision_json(parts, temperature=0.35, gemini_override=x_gemini_key, timeout=35.0)
        else:
            if fname.endswith(".pdf") or "pdf" in ctype:
                extracted = _extract_pdf_text(raw_bytes)
            elif fname.endswith(".docx") or "wordprocessingml" in ctype:
                extracted = _extract_docx_text(raw_bytes)
            else:
                extracted = raw_bytes.decode("utf-8", errors="ignore")
            extracted = (extracted or "").strip()[:14000]
            if len(extracted) < 20:
                raise HTTPException(status_code=400, detail="تعذر قراءة نص كافٍ من الملف. جرّب رفع صورة واضحة لصفحة الكراس أو ملف PDF/Word نصي.")
            parsed, provider = await generate_text_json(
                f"{prompt}\n\nمحتوى الدرس المرفق:\n{extracted}",
                temperature=0.35,
                gemini_override=x_gemini_key,
                timeout=35.0,
            )

        cleaned = _clean_quiz_questions(parsed.get("questions") or [])
        if not cleaned:
            raise ValueError("لم يتم توليد أسئلة صالحة من الدرس المرفق")
        main_qs = cleaned[:q_count]
        reserve_qs = cleaned[q_count:]
        return {
            "title": str(parsed.get("title") or f"مسابقة {subject}: {topic or 'من الدرس المرفق'}"),
            "extracted_summary": str(parsed.get("extracted_summary") or "").strip(),
            "provider": provider,
            "questions": main_qs,
            "reserve_questions": reserve_qs,
        }
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر تحليل الدرس وتوليد المسابقة: {exc}")


# ---------- Teacher Pedagogical AI Assistant (المساعد الذكي للأستاذ: فهم الدروس، أسئلة التلاميذ، وإزالة اللبس) ----------
class TeacherAssistantRequest(BaseModel):
    level: str = "middle"
    grade_year: str = "السنة الرابعة متوسط"
    stream: str = ""
    subject: str = "التاريخ والجغرافيا"
    lesson_topic: str = ""
    mode: str = "explain_lesson"  # explain_lesson | answer_student | clarify_confusion | examples_analogies
    question: str
    history: List[Dict[str, str]] = []


@app.post("/api/assistant/ask")
async def teacher_ai_assistant_ask(
    body: TeacherAssistantRequest,
    user: Dict[str, Any] = Depends(get_current_user),
    x_gemini_key: Optional[str] = Header(default=None),
):
    ensure_trial_available(user)
    from ai_router import generate_text_json

    level_ar = {"primary": "الطور الابتدائي", "middle": "الطور المتوسط", "high": "الطور الثانوي"}.get(
        body.level, body.level
    )
    mode_instructions = {
        "explain_lesson": "قدّم للأستاذ فهماً عميقاً ومنهجياً للدرس مع تبسيطه تربوياً وفق المنهاج الجزائري الرسمي.",
        "answer_student": "ساعِد الأستاذ في صياغة إجابة ذكية، علمية، ومقنعة لسؤال طرحه تلميذ في القسم بما يناسب سنه ومستواه.",
        "clarify_confusion": "اشرح بدقة سبب الالتباس أو الخلط الشائع لدى التلاميذ في هذه النقطة، وقدّم طريقة واضحة وسلسة لإزالة اللبس نهائياً.",
        "examples_analogies": "ابتكر أمثلة واقعية من البيئة الجزائرية وتشبيهات ذكية تقرّب المفهوم لأذهان التلاميذ بسرعة.",
    }
    mode_desc = mode_instructions.get(body.mode, mode_instructions["explain_lesson"])

    history_block = ""
    if body.history:
        recent = body.history[-4:]
        lines = []
        for h in recent:
            role_lbl = "الأستاذ" if h.get("role") == "user" else "المساعد"
            txt = str(h.get("text") or "").strip()[:350]
            if txt:
                lines.append(f"- {role_lbl}: {txt}")
        if lines:
            history_block = "\nسياق الحوار السابق:\n" + "\n".join(lines) + "\n"

    stream_part = f" | الشعبة/التخصص: {body.stream}" if (body.stream or "").strip() else ""
    topic_part = f" | موضوع الدرس: {body.lesson_topic}" if (body.lesson_topic or "").strip() else ""

    prompt = f"""أنت «المساعد البيداغوجي الذكي» المخصص للأستاذ الجزائري، خبير بمناهج وزارة التربية الوطنية الجزائرية لجميع الأطوار والمواد.
السياق التربوي:
- الطور: {level_ar} | المستوى: {body.grade_year}{stream_part}
- المادة: {body.subject}{topic_part}
- المطلوب: {mode_desc}
{history_block}
سؤال / طلب الأستاذ الآن:
«{body.question.strip()}»

أجب بلغة عربية فصيحة واضحة ودقيقة علمياً ومناسبة للمنهاج الجزائري، وأرجع JSON صالحاً فقط بهذا الشكل:
{{
  "direct_answer": "الشرح العلمي الدقيق والمباشر للأستاذ (فقرة أو نقاط واضحة وموثقة)",
  "simplified_for_students": "كيف تشرح هذه الفكرة للتلميذ في القسم بعبارات مبسطة تناسب سنه",
  "real_life_example": "مثال واقعي من الحياة اليومية أو تشبيه ذكي يرسّخ الفكرة فوراً",
  "common_misconception": "الخطأ أو اللبس الشائع لدى التلاميذ في هذه النقطة وكيف تصححه لهم",
  "quick_check_question": "سؤال تقويمي سريع يطرحه الأستاذ شفهياً على القسم للتأكد من الفهم مع جوابه المختصر"
}}"""

    try:
        parsed, provider = await generate_text_json(
            prompt, temperature=0.35, gemini_override=x_gemini_key, timeout=32.0
        )
        increment_user_trial(user["id"])
        return {
            "provider": provider,
            "direct_answer": str(parsed.get("direct_answer") or "").strip(),
            "simplified_for_students": str(parsed.get("simplified_for_students") or "").strip(),
            "real_life_example": str(parsed.get("real_life_example") or "").strip(),
            "common_misconception": str(parsed.get("common_misconception") or "").strip(),
            "quick_check_question": str(parsed.get("quick_check_question") or "").strip(),
        }
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"تعذر الحصول على إجابة المساعد الذكي: {exc}")


# ---------- Al-Fateh Community Exchange Hub (مكتبة التبادل التعاوني بين الأساتذة — +2 رصيد AI لكل تحميل) ----------
def _ensure_community_table(conn):
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS community_resources (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            author_id INTEGER NOT NULL,
            author_name TEXT NOT NULL,
            author_wilaya TEXT DEFAULT '',
            title TEXT NOT NULL,
            kind TEXT DEFAULT 'lesson',
            level TEXT DEFAULT 'middle',
            subject TEXT DEFAULT '',
            grade_year TEXT DEFAULT '',
            content TEXT NOT NULL,
            downloads_count INTEGER DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )


class PublishCommunityResourceRequest(BaseModel):
    title: str
    kind: str = "lesson"  # lesson | exam | club | worksheet
    level: str = "middle"
    subject: str = ""
    grade_year: str = ""
    content: str


@app.get("/api/community/resources")
def list_community_resources(
    level: str = "",
    subject: str = "",
    kind: str = "",
    user: Dict[str, Any] = Depends(get_current_user),
):
    with get_db() as conn:
        _ensure_community_table(conn)
        clauses = ["1=1"]
        params: List[Any] = []
        if level:
            clauses.append("level = ?")
            params.append(level)
        if subject:
            clauses.append("subject = ?")
            params.append(subject)
        if kind:
            clauses.append("kind = ?")
            params.append(kind)
        rows = conn.execute(
            f"SELECT * FROM community_resources WHERE {' AND '.join(clauses)} ORDER BY id DESC LIMIT 60",
            tuple(params),
        ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.post("/api/community/resources")
def publish_community_resource(
    body: PublishCommunityResourceRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    if len((body.title or "").strip()) < 3 or len((body.content or "").strip()) < 15:
        raise HTTPException(status_code=400, detail="يرجى كتابة عنوان ومحتوى مفيد قبل النشر.")
    with get_db() as conn:
        _ensure_community_table(conn)
        cur = conn.execute(
            """
            INSERT INTO community_resources (author_id, author_name, author_wilaya, title, kind, level, subject, grade_year, content)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user["id"],
                user.get("full_name") or "أستاذ",
                user.get("wilaya") or "",
                body.title.strip(),
                body.kind,
                body.level,
                body.subject.strip(),
                body.grade_year.strip(),
                body.content.strip(),
            ),
        )
        # Immediate +3 AI bonus trials for contributing a quality pedagogical resource!
        conn.execute("UPDATE users SET scan_quota = scan_quota + 3 WHERE id = ?", (user["id"],))
        res_id = cur.lastrowid
    return {"ok": True, "id": res_id, "message": "🎉 تم نشر مساهمتك بنجاح وإضافة +3 محاولات AI مجانية إلى رصيدك!"}


@app.post("/api/community/resources/{res_id}/download")
def record_community_download(
    res_id: int,
    user: Dict[str, Any] = Depends(get_current_user),
):
    with get_db() as conn:
        _ensure_community_table(conn)
        row = conn.execute("SELECT id, author_id FROM community_resources WHERE id = ?", (res_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="المورد غير موجود")
        conn.execute("UPDATE community_resources SET downloads_count = downloads_count + 1 WHERE id = ?", (res_id,))
        if int(row["author_id"]) != int(user["id"]):
            conn.execute("UPDATE users SET scan_quota = scan_quota + 2 WHERE id = ?", (row["author_id"],))
    return {"ok": True}


# ---------- 1-Click Cloud Backup & Restore (النسخ السحابي المشفّر لحساب الأستاذ) ----------
def _ensure_cloud_backup_table(conn):
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS user_cloud_backups (
            user_id INTEGER PRIMARY KEY,
            payload_json TEXT NOT NULL,
            size_bytes INTEGER DEFAULT 0,
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """
    )


class CloudBackupSaveRequest(BaseModel):
    payload_json: str


@app.get("/api/backup/cloud")
def get_user_cloud_backup(user: Dict[str, Any] = Depends(get_current_user)):
    with get_db() as conn:
        _ensure_cloud_backup_table(conn)
        row = conn.execute(
            "SELECT payload_json, size_bytes, updated_at FROM user_cloud_backups WHERE user_id = ?",
            (user["id"],),
        ).fetchone()
    if not row:
        return {"exists": False, "payload_json": "", "size_bytes": 0, "updated_at": ""}
    return {
        "exists": True,
        "payload_json": row["payload_json"],
        "size_bytes": int(row["size_bytes"] or 0),
        "updated_at": str(row["updated_at"] or ""),
    }


@app.post("/api/backup/cloud")
def save_user_cloud_backup(
    body: CloudBackupSaveRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    raw = body.payload_json or ""
    if len(raw) < 2:
        raise HTTPException(status_code=400, detail="بيانات النسخة الاحتياطية فارغة")
    if len(raw) > 8 * 1024 * 1024:
        raise HTTPException(status_code=413, detail="حجم النسخة الاحتياطية يتجاوز الحد المسموح (8 ميغا)")
    size_b = len(raw.encode("utf-8"))
    with get_db() as conn:
        _ensure_cloud_backup_table(conn)
        exists = conn.execute(
            "SELECT user_id FROM user_cloud_backups WHERE user_id = ?", (user["id"],)
        ).fetchone()
        if exists:
            conn.execute(
                "UPDATE user_cloud_backups SET payload_json = ?, size_bytes = ?, updated_at = CURRENT_TIMESTAMP WHERE user_id = ?",
                (raw, size_b, user["id"]),
            )
        else:
            conn.execute(
                "INSERT INTO user_cloud_backups (user_id, payload_json, size_bytes) VALUES (?, ?, ?)",
                (user["id"], raw, size_b),
            )
    return {"ok": True, "size_bytes": size_b, "message": "☁️ تم حفظ نسختك الاحتياطية في السحابة بنجاح!"}


@app.get("/api/admin/ai-health")
def admin_ai_health(admin=Depends(require_admin)):
    from ai_router import configured_providers_summary
    summary = configured_providers_summary()
    return {"ok": True, "providers": summary}


# ---------- Official Reference Exams Database (قاعدة بيانات المواضيع المرجعية الرسمية) ----------
class CreateReferenceExamRequest(BaseModel):
    title: str
    level: str = "middle"
    grade_year: str = "السنة الرابعة متوسط (BEM)"
    subject: str = "التاريخ والجغرافيا"
    exam_type: str = "مرجع رسمي"
    session_year: str = "2025 / 2026"
    duration: str = "ساعة ونصف (01 سا و 30 د)"
    max_grade: int = 20
    structure_summary: str = ""
    exam_json: Dict[str, Any]


@app.get("/api/reference-exams")
def list_reference_exams(
    level: str = "",
    subject: str = "",
    q: str = "",
    user: Dict[str, Any] = Depends(get_current_user),
):
    from reference_exams_db import ensure_reference_exams_table
    with get_db() as conn:
        ensure_reference_exams_table(conn)
        clauses = ["1=1"]
        params: List[Any] = []
        if level:
            clauses.append("level = ?")
            params.append(level)
        if subject:
            clauses.append("subject = ?")
            params.append(subject)
        rows = conn.execute(
            f"SELECT * FROM reference_exams WHERE {' AND '.join(clauses)} ORDER BY id ASC",
            tuple(params),
        ).fetchall()
    items = []
    q_low = (q or "").strip().lower()
    for r in rows:
        d = dict(r)
        if q_low and q_low not in f"{d.get('title','')} {d.get('subject','')} {d.get('grade_year','')} {d.get('structure_summary','')}".lower():
            continue
        try:
            d["exam_json"] = json.loads(d["exam_json"])
        except Exception:
            d["exam_json"] = {}
        items.append(d)
    return {"items": items}


@app.post("/api/reference-exams")
def create_reference_exam(
    body: CreateReferenceExamRequest,
    user: Dict[str, Any] = Depends(get_current_user),
):
    from reference_exams_db import ensure_reference_exams_table
    if len((body.title or "").strip()) < 3:
        raise HTTPException(status_code=400, detail="يرجى كتابة عنوان واضح للموضوع المرجعي")
    slug = f"custom-{user['id']}-{int(datetime.utcnow().timestamp())}"
    with get_db() as conn:
        ensure_reference_exams_table(conn)
        cur = conn.execute(
            """
            INSERT INTO reference_exams
            (slug, title, level, grade_year, subject, exam_type, session_year, duration, max_grade, structure_summary, exam_json, created_by)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                slug,
                body.title.strip(),
                body.level,
                body.grade_year.strip(),
                body.subject.strip(),
                body.exam_type.strip(),
                body.session_year.strip(),
                int(body.max_grade or 20) if False else body.duration.strip(),
                int(body.max_grade or 20),
                body.structure_summary.strip(),
                json.dumps(body.exam_json, ensure_ascii=False),
                user["id"],
            ),
        )
        new_id = cur.lastrowid
    return {"ok": True, "id": new_id, "message": "تم حفظ الموضوع في قاعدة البيانات المرجعية بنجاح ✓"}


@app.delete("/api/reference-exams/{ref_id}")
def delete_reference_exam(
    ref_id: int,
    user: Dict[str, Any] = Depends(get_current_user),
):
    from reference_exams_db import ensure_reference_exams_table
    with get_db() as conn:
        ensure_reference_exams_table(conn)
        row = conn.execute("SELECT id, created_by FROM reference_exams WHERE id = ?", (ref_id,)).fetchone()
        if not row:
            raise HTTPException(status_code=404, detail="الموضوع المرجعي غير موجود")
        if user.get("role") != "admin" and int(row["created_by"] or 0) != int(user["id"]):
            raise HTTPException(status_code=403, detail="لا يمكنك حذف مرجع رسمي غير منشأ من طرفك")
        conn.execute("DELETE FROM reference_exams WHERE id = ?", (ref_id,))
    return {"ok": True}


# ---------- Serve Static Frontend on cPanel Passenger (when deployed on alfateh.iiwjhsai.org) ----------
_CPANEL_STATIC_DIR = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "public_html", "alfateh.iiwjhsai.org")
)
if os.path.isdir(_CPANEL_STATIC_DIR):
    from fastapi.staticfiles import StaticFiles
    app.mount("/", StaticFiles(directory=_CPANEL_STATIC_DIR, html=True), name="static_frontend")
