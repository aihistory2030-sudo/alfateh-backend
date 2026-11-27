import base64
import io
import json
import os
import random
from typing import Any, Dict, List, Optional
import httpx
from PIL import Image, ImageEnhance, ImageOps
from remarks_engine import parse_grade_value


def preprocess_image(image_bytes: bytes, high_detail: bool = False) -> bytes:
    """
    Enhances contrast, auto-orients EXIF rotation, sharpens faint/messy handwriting,
    and resizes large phone photos for maximum AI OCR accuracy.
    """
    img = Image.open(io.BytesIO(image_bytes))
    img = ImageOps.exif_transpose(img)
    if img.mode != "RGB":
        img = img.convert("RGB")
    max_dim = 2400 if high_detail else 1900
    if max(img.size) > max_dim:
        img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    img = ImageOps.autocontrast(img, cutoff=1)
    img = ImageEnhance.Contrast(img).enhance(1.35 if high_detail else 1.2)
    img = ImageEnhance.Sharpness(img).enhance(1.6 if high_detail else 1.2)
    out = io.BytesIO()
    img.save(out, format="JPEG", quality=94 if high_detail else 88)
    return out.getvalue()


async def scan_grade_sheet(
    image_bytes: bytes,
    students: List[Dict[str, Any]],
    target_column: str,
    max_grade: float = 20.0,
    level: str = "middle",
    has_test2: bool = True,
    api_key_override: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Reads handwritten grades from a photographed grade sheet and matches them to students.
    Supports single-column scanning OR 'all' (simultaneous eval + test1 + test2 + exam).
    Uses Google Gemini Vision API when GEMINI_API_KEY is available.
    Falls back to a realistic interactive Demo OCR simulator when no API key is configured.
    """
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    header_key = (api_key_override or "").strip()
    api_key = env_key or header_key
    processed_bytes = preprocess_image(image_bytes)

    if not api_key:
        return _simulate_demo_ocr(students, target_column, max_grade, level, has_test2)

    return await _call_gemini_vision(
        processed_bytes, students, target_column, max_grade, level, has_test2, api_key
    )


async def _call_gemini_vision(
    image_bytes: bytes,
    students: List[Dict[str, Any]],
    target_column: str,
    max_grade: float,
    level: str,
    has_test2: bool,
    api_key: str,
) -> Dict[str, Any]:
    b64_img = base64.b64encode(image_bytes).decode("utf-8")

    student_roster = [
        {
            "student_id": s["id"],
            "order": idx + 1,
            "full_name": f"{s['last_name']} {s['first_name']}".strip(),
            "student_code": s.get("student_code", ""),
        }
        for idx, s in enumerate(students)
    ]

    if target_column == "all":
        cols_desc = (
            "التقويم المستمر (eval_grade) والاختبار (exam_grade)"
            if level == "primary"
            else (
                "التقويم المستمر (eval_grade)، الفرض 1 (test1_grade)، الفرض 2 (test2_grade)، والاختبار (exam_grade)"
                if has_test2
                else "التقويم المستمر (eval_grade)، الفرض (test1_grade)، والاختبار (exam_grade)"
            )
        )
        prompt = f"""أنت خبير دقيق في قراءة كشوف النقاط المدرسية الجزائرية المكتوبة بخط اليد.
المطلوب: استخراج جميع علامات كل تلميذ معاً في دفعة واحدة: {cols_desc}.
السلم الأقصى للعلامة هو: {max_grade}.
إذا كان التلميذ غائباً اكتب "غ". إذا لم تجد علامة في عمود معين اتركه "".
أعطِ لكل تلميذ درجة ثقة (confidence) بين 0.0 و 1.0 (أقل من 0.85 إذا كان خط اليد غير واضح).

قائمة التلاميذ:
{json.dumps(student_roster, ensure_ascii=False)}

أرجع النتيجة بصيغة JSON فقط بدون أي نص إضافي على هذا الشكل:
{{
  "results": [
    {{
      "student_id": 1,
      "eval_grade": "15",
      "test1_grade": "13.5",
      "test2_grade": "14",
      "exam_grade": "14.5",
      "confidence": 0.95,
      "note": ""
    }}
  ]
}}"""
    else:
        prompt = f"""أنت خبير دقيق في قراءة كشوف النقاط المدرسية الجزائرية المكتوبة بخط اليد.
المطلوب: استخراج علامات التلاميذ من الصورة المرفقة ومطابقتها مع قائمة التلاميذ التالية بدقة عالية.
السلم الأقصى للعلامة هو: {max_grade}.
إذا كان التلميذ غائباً (غ / غائب / abs) اكتب "غ".
إذا لم تجد علامة للتلميذ اتركها "".
أعطِ لكل علامة درجة ثقة (confidence) بين 0.0 و 1.0 (اجعلها أقل من 0.85 إذا كان خط اليد غير واضح أو به شطب).

قائمة التلاميذ:
{json.dumps(student_roster, ensure_ascii=False)}

أرجع النتيجة بصيغة JSON فقط بدون أي نص إضافي على هذا الشكل:
{{
  "results": [
    {{
      "student_id": 1,
      "extracted_grade": "14.5",
      "confidence": 0.96,
      "note": ""
    }}
  ]
}}"""

    candidate_models = [
        "gemini-flash-latest",
        "gemini-3-flash-preview",
        "gemini-3.1-flash-lite",
        "gemini-flash-lite-latest",
    ]
    payload = {
        "contents": [
            {
                "role": "user",
                "parts": [
                    {"text": prompt},
                    {"inline_data": {"mime_type": "image/jpeg", "data": b64_img}},
                ],
            }
        ],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
        },
    }

    data = None
    last_err = ""
    async with httpx.AsyncClient(timeout=45.0) as client:
        for model_name in candidate_models:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={api_key}"
            try:
                resp = await client.post(url, json=payload)
                if resp.status_code == 200:
                    data = resp.json()
                    break
                if resp.status_code in (404, 429, 500, 503):
                    try:
                        last_err = resp.json().get("error", {}).get("message", f"HTTP {resp.status_code}")
                    except Exception:
                        last_err = f"HTTP {resp.status_code}"
                    continue
                detail_msg = ""
                try:
                    detail_msg = resp.json().get("error", {}).get("message", "")
                except Exception:
                    detail_msg = resp.text[:200]
                raise RuntimeError(
                    f"رفض خادم Gemini الطلب (كود {resp.status_code}): {detail_msg or 'تأكد من صلاحية المفتاح'}"
                )
            except httpx.TimeoutException:
                last_err = f"انتهت مهلة الانتظار للنموذج {model_name}"
                continue

    if not data:
        raise RuntimeError(f"جميع نماذج Gemini مشغولة حالياً: {last_err}")

    text = data["candidates"][0]["content"]["parts"][0]["text"]
    parsed = json.loads(text)
    raw_results = parsed.get("results", [])

    by_id = {r["student_id"]: r for r in raw_results if "student_id" in r}
    final_results = []
    flagged = 0
    matched = 0

    for st in students:
        r = by_id.get(st["id"], {})
        conf = float(r.get("confidence", 0.9))

        if target_column == "all":
            _, ev = parse_grade_value(str(r.get("eval_grade", "")), max_grade)
            _, t1 = parse_grade_value(str(r.get("test1_grade", "")), max_grade) if level != "primary" else (None, "")
            _, t2 = parse_grade_value(str(r.get("test2_grade", "")), max_grade) if (level != "primary" and has_test2) else (None, "")
            _, ex = parse_grade_value(str(r.get("exam_grade", "")), max_grade)
            has_any = any([ev, t1, t2, ex])
            needs_review = bool(has_any and conf < 0.85)
            if has_any:
                matched += 1
            if needs_review:
                flagged += 1
            final_results.append({
                "student_id": st["id"],
                "last_name": st["last_name"],
                "first_name": st["first_name"],
                "extracted_grade": ex,
                "eval_grade": ev,
                "test1_grade": t1,
                "test2_grade": t2,
                "exam_grade": ex,
                "confidence": round(conf, 2),
                "needs_review": needs_review,
                "note": r.get("note", ""),
            })
        else:
            raw_grade = str(r.get("extracted_grade", "")).strip()
            _, norm_grade = parse_grade_value(raw_grade, max_grade)
            needs_review = bool(norm_grade and conf < 0.85)
            if norm_grade:
                matched += 1
            if needs_review:
                flagged += 1
            final_results.append({
                "student_id": st["id"],
                "last_name": st["last_name"],
                "first_name": st["first_name"],
                "extracted_grade": norm_grade,
                "confidence": round(conf, 2),
                "needs_review": needs_review,
                "note": r.get("note", ""),
            })

    return {
        "mode": "gemini_ai",
        "target_column": target_column,
        "matched_count": matched,
        "flagged_count": flagged,
        "results": final_results,
    }


def _simulate_demo_ocr(
    students: List[Dict[str, Any]],
    target_column: str,
    max_grade: float,
    level: str = "middle",
    has_test2: bool = True,
) -> Dict[str, Any]:
    rng = random.Random(len(students) * 31 + len(target_column))
    pool = (
        [4.5, 5.5, 6.0, 7.25, 8.0, 8.5, 9.25, 9.5, 6.75]
        if max_grade <= 10.0
        else [7.5, 9.0, 10.5, 11.25, 12.5, 13.75, 14.5, 15.25, 16.5, 17.75, 18.5]
    )

    def pick() -> str:
        val = rng.choice(pool)
        return f"{val:.2f}".rstrip("0").rstrip(".")

    results = []
    flagged = 0
    for idx, st in enumerate(students):
        is_absent = idx == len(students) - 2 and len(students) > 4
        if idx in (2, 6):
            conf = round(rng.uniform(0.68, 0.81), 2)
            note = "خط غير واضح — يرجى التحقق"
        else:
            conf = round(rng.uniform(0.91, 0.99), 2)
            note = "غائب (مكتوب غ)" if is_absent else ""

        needs_review = conf < 0.85
        if needs_review:
            flagged += 1

        if target_column == "all":
            ev = pick()
            t1 = "" if level == "primary" else pick()
            t2 = "" if (level == "primary" or not has_test2) else pick()
            ex = "غ" if is_absent else pick()
            results.append({
                "student_id": st["id"],
                "last_name": st["last_name"],
                "first_name": st["first_name"],
                "extracted_grade": ex,
                "eval_grade": ev,
                "test1_grade": t1,
                "test2_grade": t2,
                "exam_grade": ex,
                "confidence": conf,
                "needs_review": needs_review,
                "note": note,
            })
        else:
            grade_str = "غ" if is_absent else pick()
            results.append({
                "student_id": st["id"],
                "last_name": st["last_name"],
                "first_name": st["first_name"],
                "extracted_grade": grade_str,
                "confidence": conf,
                "needs_review": needs_review,
                "note": note,
            })

    return {
        "mode": "demo_simulator",
        "target_column": target_column,
        "matched_count": len(results),
        "flagged_count": flagged,
        "results": results,
    }
