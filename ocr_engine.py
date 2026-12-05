import base64
import difflib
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
    Enhances contrast gently, auto-orients EXIF rotation, sharpens faint/messy handwriting,
    and preserves ultra-high resolution (2800px) so thin decimal dots/commas (.25, .5, .75)
    and vertical table grid lines remain razor-sharp for Vision OCR without bleaching dots.
    """
    img = Image.open(io.BytesIO(image_bytes))
    img = ImageOps.exif_transpose(img)
    if img.mode != "RGB":
        img = img.convert("RGB")
    max_dim = 2800 if high_detail else 2000
    if max(img.size) > max_dim:
        img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
    img = ImageOps.autocontrast(img, cutoff=0.5)
    img = ImageEnhance.Contrast(img).enhance(1.22 if high_detail else 1.15)
    img = ImageEnhance.Sharpness(img).enhance(1.65 if high_detail else 1.25)
    out = io.BytesIO()
    img.save(out, format="JPEG", quality=95 if high_detail else 90)
    return out.getvalue()


def _normalize_ar_name(s: str) -> str:
    if not s:
        return ""
    s = re.sub(r"[\u064B-\u0652\u0640]", "", str(s))
    s = (
        s.replace("أ", "ا")
        .replace("إ", "ا")
        .replace("آ", "ا")
        .replace("ة", "ه")
        .replace("ى", "ي")
        .replace("عبد الرحمان", "عبد الرحمن")
    )
    s = re.sub(r"[^\w\s\u0600-\u06FF]", " ", s)
    return " ".join(s.strip().split())


def _snap_algerian_quarter(num: float, max_grade: float) -> float:
    """
    Algerian school grades overwhelmingly use quarter steps (.0, .25, .5, .75).
    Gently snaps tiny OCR noise near quarter steps (e.g. 14.24 -> 14.25, 14.48 -> 14.5,
    14.76 -> 14.75) while preserving intentional non-quarter decimals if far from quarters.
    """
    whole = int(num)
    frac = round(num - whole, 4)
    if 0.0 < frac <= 0.04:
        res = float(whole)
    elif 0.21 <= frac <= 0.29:
        res = whole + 0.25
    elif 0.46 <= frac <= 0.54:
        res = whole + 0.5
    elif 0.71 <= frac <= 0.79:
        res = whole + 0.75
    elif frac >= 0.96:
        res = float(whole + 1)
    else:
        res = round(num, 2)
    return min(res, max_grade)


def _safe_parse_scanned_grade(raw_val: Any, max_grade: float) -> Tuple[str, bool, str]:
    """
    Smart parser for Algerian handwritten/printed grades:
    - Recovers Arabic/Western digits, commas, apostrophes, spaces, dashes (14 5 -> 14.5, 14'25 -> 14.25)
    - Recovers Arabic spoken fractions (ونصف -> .5, وربع -> .25) and symbols (½, ¼, ¾)
    - Recovers missing decimal points prioritizing .25 / .5 / .75 (1425 -> 14.25, 145 -> 14.5, 975 -> 9.75)
    - Snaps subtle OCR noise to .25 / .5 / .75 without silently clamping wildly invalid values.
    Returns (normalized_grade_str, is_suspect, warning_note).
    """
    if raw_val is None:
        return "", False, ""
    raw = str(raw_val).strip()
    if not raw or raw in ("-", "--", "—", "/", "null", "None", "N/A"):
        return "", False, ""

    # Normalize Arabic-Indic & Persian digits, Arabic decimal separators, fractions
    trans = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹،٫", "01234567890123456789..")
    cleaned = raw.translate(trans).replace(",", ".").strip()

    low = cleaned.lower()
    if low in ("غ", "غائب", "غائبة", "abs", "غ.", "a", "ab", "absent"):
        return "غ", False, ""
    if low in ("معفى", "معفي", "معفاة", "م", "disp", "dispense"):
        return "معفى", False, ""

    # Spoken / symbolic fractions (e.g. "14 ونصف", "14½", "12 وربع")
    cleaned = (
        cleaned.replace("وثلاثة أرباع", ".75")
        .replace("وثلاثة ارباع", ".75")
        .replace("ونصف", ".5")
        .replace("و نصف", ".5")
        .replace("وربع", ".25")
        .replace("و ربع", ".25")
        .replace("½", ".5")
        .replace("¼", ".25")
        .replace("¾", ".75")
    )

    # Strip trailing "/20", "/10", "ن", "pts", parentheses/brackets
    cleaned = re.sub(r"\s*/\s*(20|10)\s*$", "", cleaned)
    cleaned = re.sub(r"[()\[\]ن]", "", cleaned).strip()

    # Recover OCR-misread decimal separators between integer & quarter decimal:
    # e.g. "14 5", "14 25", "14 75", "14-5", "14'5", "14;5", "14:5", "14_5"
    m_sep = re.match(r"^(\d{1,2})\s*[\s'\-;:_]\s*(25|50|75|5)\s*$", cleaned)
    if m_sep:
        dec_part = "5" if m_sep.group(2) in ("5", "50") else m_sep.group(2)
        cleaned = f"{m_sep.group(1)}.{dec_part}"
    else:
        # Collapse spaces around a real dot: "14 . 5" -> "14.5"
        cleaned = re.sub(r"\s*\.\s*", ".", cleaned)
        # If multiple dots appear (e.g. "14..5"), keep single dot
        cleaned = re.sub(r"\.{2,}", ".", cleaned)

    try:
        num = float(cleaned)
    except ValueError:
        # Try extracting first valid numeric token from noisy string like "14.5 ن"
        m_tok = re.search(r"(\d{1,4}(?:\.\d{1,2})?)", cleaned)
        if m_tok:
            try:
                num = float(m_tok.group(1))
            except ValueError:
                _, norm = parse_grade_value(raw, max_grade)
                return norm, bool(norm), f"تحقق من القراءة: {raw}" if norm else ""
        else:
            _, norm = parse_grade_value(raw, max_grade)
            return norm, bool(norm), f"تحقق من القراءة: {raw}" if norm else ""

    if num < 0:
        return "", True, f"قراءة سالبة غير صالحة ({raw})"

    if num > max_grade:
        # Smart missing-decimal recovery prioritizing quarter steps (.25, .5, .75):
        # e.g. 1425 -> 14.25, 1475 -> 14.75, 1450 -> 14.5, 975 -> 9.75, 145 -> 14.5
        cands: List[float] = []
        if num / 100.0 <= max_grade and int(num) % 25 == 0:
            cands.append(round(num / 100.0, 2))
        if num / 10.0 <= max_grade:
            cands.append(round(num / 10.0, 2))
        if num / 100.0 <= max_grade:
            cands.append(round(num / 100.0, 2))
        if cands:
            recovered = _snap_algerian_quarter(cands[0], max_grade)
            fmt = f"{recovered:.2f}".rstrip("0").rstrip(".")
            return fmt, True, f"تحقق: قُرئت ({raw}) وتم تصحيحها إلى {fmt}"
        return "", True, f"قراءة خارج السلم ({raw} > {int(max_grade)}) — يرجى الإدخال يدوياً"

    snapped = _snap_algerian_quarter(num, max_grade)
    formatted = f"{snapped:.2f}".rstrip("0").rstrip(".")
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

قواعد صارمة جداً لعدم ضياع أي رقم وضبط الفاصلة العشرية 100%:
1. اقرأ **كل سطر ظاهر في الصورة من الأعلى إلى الأسفل دون تخطي أي تلميذ أو أي رقم مكتوب**! إذا كان الرقم مكتوباً بوضوح أو بخط خفيف انقله ولا تتركه فارغاً أبداً.
2. اقرأ الجدول من اليمين إلى اليسار (RTL): يبدأ عادةً بالرقم التسلسلي (order) ثم اللقب والاسم ثم أعمدة النقاط بالترتيب.
3. حدّد عناوين الأعمدة في رأس الجدول واكتبها في "detected_columns"، وطابق كل عمود بحقله الصحيح:
   {cols_desc}
   (في الابتدائي إن وُجدت 4 معايير مثل التعبير الشفهي، القراءة والمحفوظات، الإنتاج الكتابي، والاختبار، ضعها بالترتيب في eval_grade, test1_grade, test2_grade, exam_grade).
4. **تنبيه حاسم بخصوص الترتيب**: ترتيب أسماء التلاميذ في دفتر التنقيط الورقي قد يختلف عن ترتيبهم في ملف الرقمنة! ابحث دائماً عن **الاسم واللقب الدقيق** لكل تلميذ داخل القائمة واربط علامته بـ `student_id` الصحيح الخاص باسمه، ولا تعتمد على رقم السطر أبداً إذا اختلف الاسم! لا تُزح الصفوف أبداً عند وجود سطر فارغ أو غائب!
5. إذا كان التلميذ غير ظاهر في هذه الصفحة اترك جميع خاناته "".
6. **انتباه فائق للفاصلة العشرية**: السلم الأقصى هو {max_grade}. في الجزائر تكون الأرقام بعد الفاصلة عادةً **0.5 أو 0.25 أو 0.75** (وقد يكتبها الأستاذ: 14,5 أو 14.5 أو 14,50 أو 14,25 أو 14,75 أو 09,75 أو 12½ أو 12¼). افحص يمين/يسار كل رقم صحيح بدقة بالغة حتى لا تُسقط الفاصلة أو ما بعدها، ولا تقرأ 14.5 كـ 145!
7. للغائب (غ / غائب / abs) اكتب "غ"، وللمعفى اكتب "معفى".
8. اجعل confidence أقل من 0.85 فقط إذا كان الرقم مشطوباً أو غامضاً فعلاً، مع ذكر السبب في note.

قائمة تلاميذ الفوج:
{json.dumps(student_roster, ensure_ascii=False)}

أرجع JSON صالح فقط بدون أي نص خارجي:
{{
  "detected_columns": ["اللقب والاسم", "التقويم المستمر", "الفرض", "الاختبار"],
  "results": [
    {{
      "order": 1,
      "student_id": 1,
      "matched_name": "اللقب والاسم كما ظهر في الورقة",
      "eval_grade": "15",
      "test1_grade": "13.25",
      "test2_grade": "",
      "exam_grade": "14.75",
      "confidence": 0.96,
      "note": ""
    }}
  ]
}}"""
    else:
        col_ar = COLUMN_LABELS_AR.get(target_column, target_column)
        prompt = f"""أنت خبير فائق الدقة في قراءة كشوف النقاط المدرسية الجزائرية (كشوف الرقمنة أو الكشوف الورقية المكتوبة بخط اليد).

المطلوب بدقة: استخراج علامات عمود واحد فقط وهو: **{col_ar}** (وإذا كانت الورقة تحتوي عمود نقاط واحد فقط بجوار الأسماء فاستخرج ذلك العمود بالكامل).

قواعد صارمة جداً لعدم ضياع أي رقم وضبط الفاصلة العشرية 100%:
1. اقرأ **كل سطر ظاهر في الصورة من الأعلى إلى الأسفل دون تخطي أي تلميذ أو أي رقم مكتوب**! لا تترك أي رقم واضح فارغاً أبداً.
2. اقرأ رأس الجدول من اليمين إلى اليسار (RTL)، حدّد العمود الموافق لـ **{col_ar}**، واذكر العناوين في "detected_columns".
3. **تنبيه حاسم بخصوص الترتيب**: ترتيب أسماء التلاميذ في دفتر التنقيط الورقي قد يختلف عن ترتيبهم في ملف الرقمنة! ابحث دائماً عن **الاسم واللقب الدقيق** لكل تلميذ داخل القائمة واربط علامته بـ `student_id` الصحيح الخاص باسمه، ولا تعتمد على رقم السطر أبداً إذا اختلف الاسم!
4. إذا لم يكن التلميذ ظاهراً في هذه الصفحة أو كانت خانته فارغة تماماً اترك "extracted_grade": "".
5. **انتباه فائق للفاصلة العشرية**: السلم الأقصى هو {max_grade}. في الجزائر تكون الأرقام بعد الفاصلة عادةً **0.5 أو 0.25 أو 0.75** (مثل 13.5، 09.25، 14.75، 11,50). افحص كل رقم بدقة حتى لا تُسقط النقطة/الفاصلة أو ما بعدها!
6. للغائب اكتب "غ"، وللمعفى اكتب "معفى".
7. اجعل confidence أقل من 0.85 فقط إذا كان الرقم غير واضح أو مشطوباً مع ذكر السبب في note.

قائمة تلاميذ الفوج:
{json.dumps(student_roster, ensure_ascii=False)}

أرجع JSON صالح فقط بدون أي نص خارجي:
{{
  "detected_columns": ["اللقب والاسم", "{col_ar}"],
  "results": [
    {{
      "order": 1,
      "student_id": 1,
      "matched_name": "اللقب والاسم كما ظهر في الورقة",
      "extracted_grade": "14.75",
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
        parts, temperature=0.0, gemini_override=api_key, timeout=65.0
    )
    raw_results = parsed.get("results", [])
    detected_columns = parsed.get("detected_columns", [])
    if not isinstance(detected_columns, list):
        detected_columns = []

    # Build multi-tier lookup tables (student_id, exact name, order, and fuzzy name fallback)
    valid_rows: List[Dict[str, Any]] = [r for r in raw_results if isinstance(r, dict)]
    by_id: Dict[int, int] = {}
    by_name: Dict[str, int] = {}
    by_order: Dict[int, int] = {}
    norm_row_names: List[str] = []

    for r_idx, r in enumerate(valid_rows):
        sid = r.get("student_id")
        if sid is not None:
            try:
                by_id[int(sid)] = r_idx
            except (TypeError, ValueError):
                pass
        ord_val = r.get("order")
        if ord_val is not None:
            try:
                by_order[int(ord_val)] = r_idx
            except (TypeError, ValueError):
                pass
        mname = _normalize_ar_name(r.get("matched_name", ""))
        norm_row_names.append(mname)
        if mname and mname not in by_name:
            by_name[mname] = r_idx

    claimed_indices: set = set()
    matched_row_for_student: Dict[int, Dict[str, Any]] = {}

    # Pass 1: Strict Arabic Name match FIRST (immune to order mismatch between notebook & Raqmana!),
    # then verified student_id match (only when matched_name agrees or is blank)
    aligned_order_hits = 0
    name_matched_total = 0

    for idx, st in enumerate(students):
        full_norm = _normalize_ar_name(f"{st['last_name']} {st['first_name']}")
        rev_norm = _normalize_ar_name(f"{st['first_name']} {st['last_name']}")
        r_idx: Optional[int] = None

        cand = by_name.get(full_norm)
        if cand is None:
            cand = by_name.get(rev_norm)
        if cand is not None and cand not in claimed_indices:
            r_idx = cand
            name_matched_total += 1
            try:
                if int(valid_rows[r_idx].get("order") or -1) == idx + 1:
                    aligned_order_hits += 1
            except (TypeError, ValueError):
                pass
        elif st["id"] in by_id and by_id[st["id"]] not in claimed_indices:
            cand_id = by_id[st["id"]]
            rname = norm_row_names[cand_id]
            # Verify name similarity before trusting AI's student_id (prevents shifted-order mismatch!)
            if not rname:
                r_idx = cand_id
            else:
                sim = max(
                    difflib.SequenceMatcher(None, full_norm, rname).ratio(),
                    difflib.SequenceMatcher(None, rev_norm, rname).ratio(),
                )
                if sim >= 0.62:
                    r_idx = cand_id
                    name_matched_total += 1
                    try:
                        if int(valid_rows[r_idx].get("order") or -1) == idx + 1:
                            aligned_order_hits += 1
                    except (TypeError, ValueError):
                        pass

        if r_idx is not None:
            claimed_indices.add(r_idx)
            matched_row_for_student[st["id"]] = valid_rows[r_idx]

    # Pass 2: Fuzzy Arabic name match across ENTIRE sheet (handles any order difference + 1-2 letter typos)
    sheet_order_aligned = (
        name_matched_total >= 3 and (aligned_order_hits / max(1, name_matched_total)) >= 0.65
    )
    for idx, st in enumerate(students):
        if st["id"] in matched_row_for_student:
            continue
        full_norm = _normalize_ar_name(f"{st['last_name']} {st['first_name']}")
        rev_norm = _normalize_ar_name(f"{st['first_name']} {st['last_name']}")
        st_tokens = set(full_norm.split())

        best_r_idx: Optional[int] = None
        best_score = 0.0
        for r_idx, rname in enumerate(norm_row_names):
            if r_idx in claimed_indices or not rname:
                continue
            s1 = difflib.SequenceMatcher(None, full_norm, rname).ratio()
            s2 = difflib.SequenceMatcher(None, rev_norm, rname).ratio()
            r_tokens = set(rname.split())
            overlap = len(st_tokens & r_tokens) / max(1, min(len(st_tokens), len(r_tokens)))
            score = max(s1, s2, overlap * 0.88 if len(st_tokens & r_tokens) >= 2 else 0.0)
            if score > best_score:
                best_score = score
                best_r_idx = r_idx

        if best_r_idx is not None and best_score >= 0.68:
            claimed_indices.add(best_r_idx)
            matched_row_for_student[st["id"]] = valid_rows[best_r_idx]
        elif sheet_order_aligned:
            # Only use row order fallback if the sheet order is proven aligned AND the row has no conflicting name
            ord_idx = by_order.get(idx + 1)
            if ord_idx is not None and ord_idx not in claimed_indices and not norm_row_names[ord_idx]:
                claimed_indices.add(ord_idx)
                matched_row_for_student[st["id"]] = valid_rows[ord_idx]

    final_results = []
    flagged = 0
    matched = 0

    for st in students:
        r = matched_row_for_student.get(st["id"], {})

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
            t1, s_t1, n_t1 = _safe_parse_scanned_grade(r.get("test1_grade", ""), max_grade)
            t2, s_t2, n_t2 = (
                _safe_parse_scanned_grade(r.get("test2_grade", ""), max_grade)
                if (has_test2 or level == "primary" or bool(str(r.get("test2_grade", "")).strip()))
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
            if not has_any:
                notes.append("لم تُقرأ النقطة — يرجى إدخالها يدوياً")
            needs_review = bool(any_suspect or not has_any or conf < 0.85)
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
            if not norm_grade:
                notes.append("لم تُقرأ النقطة — يرجى إدخالها يدوياً")
            needs_review = bool(suspect or not norm_grade or conf < 0.85)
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
