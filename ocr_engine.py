import base64
import io
import json
import random
import re
from typing import Any, Dict, List, Optional, Tuple
from PIL import Image, ImageEnhance, ImageOps
from remarks_engine import parse_grade_value
from ai_router import generate_vision_json, has_any_ai_key


COLUMN_LABELS_AR: Dict[str, str] = {
    "eval_grade": "التقويم المستمر / معدل تقويم النشاطات / المراقبة المستمرة",
    "test1_grade": "الفرض الأول (فرض 1 / الفرض)",
    "test2_grade": "الفرض الثاني (فرض 2) أو التعبير الشفوي / الأعمال التطبيقية",
    "exam_grade": "علامة الاختبار الفصلي",
}


def preprocess_image(image_bytes: bytes, high_detail: bool = True) -> bytes:
    """
    Enhances contrast, auto-orients EXIF rotation, sharpens faint/messy handwriting,
    and preserves high resolution (2400px) so decimal points (.25, .5, .75) and
    vertical table grid lines remain razor-sharp for Vision OCR.
    """
    img = Image.open(io.BytesIO(image_bytes))
    img = ImageOps.exif_transpose(img)
    if img.mode != "RGB":
        img = img.convert("RGB")
    max_dim = 2400 if high_detail else 1900
    if max(img.size) > max_dim:
        img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    img = ImageOps.autocontrast(img, cutoff=1)
    img = ImageEnhance.Contrast(img).enhance(1.32 if high_detail else 1.2)
    img = ImageEnhance.Sharpness(img).enhance(1.55 if high_detail else 1.2)
    out = io.BytesIO()
    img.save(out, format="JPEG", quality=94 if high_detail else 88)
    return out.getvalue()


def _normalize_ar_name(s: str) -> str:
    if not s:
        return ""
    s = re.sub(r"[\u064B-\u0652\u0640]", "", str(s))
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ة", "ه").replace("ى", "ي")
    return " ".join(s.strip().split())


def _safe_parse_scanned_grade(raw_val: Any, max_grade: float) -> Tuple[str, bool, str]:
    """
    Parses a scanned grade safely WITHOUT silently clamping out-of-range OCR mistakes
    like '145' (missing dot for 14.5) to '20'.
    Returns (normalized_grade_str, is_suspect, warning_note).
    """
    if raw_val is None:
        return "", False, ""
    raw = str(raw_val).strip()
    if not raw or raw in ("-", "--", "—", "/", "null", "None"):
        return "", False, ""

    # Normalize Arabic-Indic digits, Arabic decimal separator, fractions
    trans = str.maketrans("٠١٢٣٤٥٦٧٨٩،٫", "0123456789..")
    cleaned = raw.translate(trans).replace(",", ".").replace("½", ".5").replace("¼", ".25").replace("¾", ".75").strip()

    if cleaned in ("غ", "غائب", "غائبة", "abs", "ABS", "غ.", "A"):
        return "غ", False, ""
    if cleaned in ("معفى", "معفي", "معفاة", "م"):
        return "معفى", False, ""

    # Strip trailing "/20" or "/10" if AI included denominator
    cleaned = re.sub(r"\s*/\s*(20|10)\s*$", "", cleaned)

    try:
        num = float(cleaned)
    except ValueError:
        _, norm = parse_grade_value(raw, max_grade)
        return norm, bool(norm), f"تحقق من القراءة: {raw}" if norm else ""

    if num < 0:
        return "", True, f"قراءة سالبة غير صالحة ({raw})"

    if num > max_grade:
        # Smart missing-decimal recovery (e.g. 145 -> 14.5 on /20, or 75 -> 7.5 on /10)
        if num / 10.0 <= max_grade:
            recovered = round(num / 10.0, 2)
            fmt = f"{recovered:.2f}".rstrip("0").rstrip(".")
            return fmt, True, f"تحقق: قُرئت ({raw}) وتم تصحيحها إلى {fmt}"
        if num / 100.0 <= max_grade:
            recovered = round(num / 100.0, 2)
            fmt = f"{recovered:.2f}".rstrip("0").rstrip(".")
            return fmt, True, f"تحقق: قُرئت ({raw}) وتم تصحيحها إلى {fmt}"
        return "", True, f"قراءة خارج السلم ({raw} > {int(max_grade)}) — يرجى الإدخال يدوياً"

    formatted = f"{num:.2f}".rstrip("0").rstrip(".")
    return formatted, False, ""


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
    Reads handwritten or printed grades from a photographed Algerian grade sheet
    and maps every grade strictly to the right student row and exact column.
    """
    processed_bytes = preprocess_image(image_bytes, high_detail=True)

    if not has_any_ai_key(api_key_override, vision_required=True):
        return _simulate_demo_ocr(students, target_column, max_grade, level, has_test2)

    return await _call_gemini_vision(
        processed_bytes, students, target_column, max_grade, level, has_test2, api_key_override or ""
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
            "1) التقويم المستمر (eval_grade) | 2) الاختبار (exam_grade)"
            if level == "primary"
            else (
                "1) التقويم المستمر / المراقبة (eval_grade) | 2) الفرض 1 (test1_grade) | 3) الفرض 2 أو الشفوي/التطبيقي (test2_grade) | 4) الاختبار (exam_grade)"
                if has_test2
                else "1) التقويم المستمر / المراقبة (eval_grade) | 2) الفرض (test1_grade) | 3) الاختبار (exam_grade)"
            )
        )
        prompt = f"""أنت خبير فائق الدقة في قراءة كشوف النقاط المدرسية الجزائرية (كشوف الرقمنة أو الكشوف الورقية المكتوبة بخط اليد).

قواعد صارمة لضمان وضع كل علامة في مكانها الصحيح 100%:
1. اقرأ الجدول من اليمين إلى اليسار (RTL): يبدأ عادةً بالرقم ثم اللقب والاسم ثم أعمدة النقاط بالترتيب.
2. قبل قراءة أي سطر، حدّد عناوين الأعمدة الموجودة في رأس الجدول بدقة واكتبها في "detected_columns"، وطابق كل عمود بحقله الصحيح:
   {cols_desc}
   تنبيه مهم: لا تضع علامة الفرض في خانة التقويم ولا علامة الاختبار في خانة الفرض! إذا كان عمود معين فارغاً أو غير موجود في الورقة اتركه "".
3. طابق كل سطر في الصورة بالتلميذ الموافق له عبر **الاسم واللقب** وأيضاً **الرقم التسلسلي (order)**. لا تُزح الصفوف أبداً عند وجود سطر فارغ أو تلميذ غائب!
4. إذا كان التلميذ غير ظاهر في هذه الصفحة (مثلاً هذه الصفحة تحتوي التلاميذ من 1 إلى 20 فقط) اترك جميع خاناته "".
5. السلم الأقصى للعلامة هو {max_grade}. انتبه بدقة للفاصلة العشرية (.25 / .5 / .75) مثل 14.5 و 08.75 و 12.25، ولا تقرأ 14.5 كـ 145.
6. إذا كان التلميذ غائباً (غ / غائب / abs) اكتب "غ". إذا كان معفى اكتب "معفى".
7. أعطِ درجة ثقة (confidence) بين 0.0 و 1.0 (اجعلها أقل من 0.85 إذا كان خط اليد مشطوباً أو غير واضح، مع توضيح السبب في note).

قائمة تلاميذ الفوج:
{json.dumps(student_roster, ensure_ascii=False)}

أرجع JSON صالح فقط بدون أي نص خارجي:
{{
  "detected_columns": ["اللقب والاسم", "التقويم المستمر", "الفرض", "الاختبار"],
  "results": [
    {{
      "student_id": 1,
      "matched_name": "اللقب والاسم كما ظهر في الورقة",
      "eval_grade": "15",
      "test1_grade": "13.5",
      "test2_grade": "",
      "exam_grade": "14.5",
      "confidence": 0.96,
      "note": ""
    }}
  ]
}}"""
    else:
        col_ar = COLUMN_LABELS_AR.get(target_column, target_column)
        prompt = f"""أنت خبير فائق الدقة في قراءة كشوف النقاط المدرسية الجزائرية (كشوف الرقمنة أو الكشوف الورقية المكتوبة بخط اليد).

المطلوب بدقة: استخراج علامات عمود واحد فقط وهو: **{col_ar}** (وتجاهل باقي الأعمدة تماماً إذا كانت الورقة تحتوي عدة أعمدة!).

قواعد صارمة لضمان وضع كل علامة في مكانها الصحيح 100%:
1. اقرأ رأس الجدول من اليمين إلى اليسار (RTL)، حدّد العمود الموافق لـ **{col_ar}** فقط، واذكر العناوين المكتشفة في "detected_columns".
2. طابق كل سطر بالتلميذ الموافق له عبر **الاسم واللقب** وأيضاً **الرقم التسلسلي (order)**. لا تُزح الصفوف أبداً عند وجود سطر فارغ أو تلميذ غائب!
3. إذا لم يكن التلميذ موجوداً في هذه الصفحة أو كانت خانته فارغة اترك "extracted_grade": "".
4. السلم الأقصى للعلامة هو {max_grade}. انتبه للفاصلة العشرية (.25 / .5 / .75) مثل 13.5 و 09.25.
5. للغائب اكتب "غ"، وللمعفى اكتب "معفى".
6. اجعل confidence أقل من 0.85 إذا كان الرقم غير واضح أو مشطوباً مع ذكر السبب في note.

قائمة تلاميذ الفوج:
{json.dumps(student_roster, ensure_ascii=False)}

أرجع JSON صالح فقط بدون أي نص خارجي:
{{
  "detected_columns": ["اللقب والاسم", "{col_ar}"],
  "results": [
    {{
      "student_id": 1,
      "matched_name": "اللقب والاسم كما ظهر في الورقة",
      "extracted_grade": "14.5",
      "confidence": 0.96,
      "note": ""
    }}
  ]
}}"""

    parts = [
        {"text": prompt},
        {"inline_data": {"mime_type": "image/jpeg", "data": b64_img}},
    ]
    parsed, _provider_used = await generate_vision_json(
        parts, temperature=0.05, gemini_override=api_key, timeout=60.0
    )
    raw_results = parsed.get("results", [])
    detected_columns = parsed.get("detected_columns", [])
    if not isinstance(detected_columns, list):
        detected_columns = []

    by_id: Dict[int, Dict[str, Any]] = {}
    by_name: Dict[str, Dict[str, Any]] = {}
    for r in raw_results:
        if not isinstance(r, dict):
            continue
        sid = r.get("student_id")
        if sid is not None:
            try:
                by_id[int(sid)] = r
            except (TypeError, ValueError):
                pass
        mname = _normalize_ar_name(r.get("matched_name", ""))
        if mname:
            by_name[mname] = r

    final_results = []
    flagged = 0
    matched = 0

    for st in students:
        r = by_id.get(st["id"])
        if not r:
            full_norm = _normalize_ar_name(f"{st['last_name']} {st['first_name']}")
            rev_norm = _normalize_ar_name(f"{st['first_name']} {st['last_name']}")
            r = by_name.get(full_norm) or by_name.get(rev_norm) or {}

        try:
            conf = float(r.get("confidence", 0.9))
        except (TypeError, ValueError):
            conf = 0.85
        conf = max(0.0, min(1.0, conf))
        notes: List[str] = []
        if r.get("note"):
            notes.append(str(r.get("note")).strip())

        if target_column == "all":
            ev, s_ev, n_ev = _safe_parse_scanned_grade(r.get("eval_grade", ""), max_grade)
            t1, s_t1, n_t1 = (
                _safe_parse_scanned_grade(r.get("test1_grade", ""), max_grade)
                if level != "primary"
                else ("", False, "")
            )
            t2, s_t2, n_t2 = (
                _safe_parse_scanned_grade(r.get("test2_grade", ""), max_grade)
                if (level != "primary" and has_test2)
                else ("", False, "")
            )
            ex, s_ex, n_ex = _safe_parse_scanned_grade(r.get("exam_grade", ""), max_grade)
            for n in (n_ev, n_t1, n_t2, n_ex):
                if n:
                    notes.append(n)
            any_suspect = any([s_ev, s_t1, s_t2, s_ex])
            if any_suspect:
                conf = min(conf, 0.72)
            has_any = any([ev, t1, t2, ex])
            needs_review = bool(any_suspect or (has_any and conf < 0.85))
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
                "note": " • ".join(notes),
            })
        else:
            norm_grade, suspect, warn_note = _safe_parse_scanned_grade(r.get("extracted_grade", ""), max_grade)
            if warn_note:
                notes.append(warn_note)
            if suspect:
                conf = min(conf, 0.72)
            needs_review = bool(suspect or (norm_grade and conf < 0.85))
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
                "note": " • ".join(notes),
            })

    return {
        "mode": "gemini_ai",
        "target_column": target_column,
        "detected_columns": [str(c) for c in detected_columns[:10]],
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
        "detected_columns": ["اللقب والاسم", "التقويم المستمر", "الفرض", "الاختبار"],
        "matched_count": len(results),
        "flagged_count": flagged,
        "results": results,
    }
