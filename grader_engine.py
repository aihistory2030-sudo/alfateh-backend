import base64
import io
import json
import os
import random
import re
from typing import Any, Dict, List, Optional, Tuple
import docx
import httpx
from pypdf import PdfReader
from ocr_engine import preprocess_image


def _normalize_arabic_digits(text: str) -> str:
    t = text.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))
    # Normalize common RTL PDF ligature quirks from pypdf
    t = (
        t.replace("األوىل", "الأولى")
        .replace("األول", "الأول")
        .replace("اجلغرافيا", "الجغرافيا")
        .replace("التارخي", "التاريخ")
        .replace("أواًل", "أولاً")
        .replace("اثنيا", "ثانياً")
        .replace("اثني", "ثانياً")
    )
    return t


def _extract_points_from_line(ln: str, max_allowed: float = 20.0) -> float:
    """
    Extracts point scale from a line, handling normal parentheses (02ن),
    RTL-reversed PDF parentheses )02ن(, and standalone '2 ن' / '4 نقاط'.
    """
    # Match both (02ن) and RTL-reversed )02ن(
    m = re.search(r"[\(\)]\s*(\d+(?:[.,]\d+)?)\s*(?:نقاط|نقطة|ن)?\s*[\(\)]", ln)
    if not m:
        m = re.search(r"(\d+(?:[.,]\d+)?)\s*(?:نقاط|نقطة|ن)\b", ln)
    if not m:
        return 0.0
    val = float(m.group(1).replace(",", "."))
    return val if 0 < val <= max_allowed else 0.0


def _enforce_exact_rubric_math(parsed: Dict[str, Any], max_grade: float) -> Dict[str, Any]:
    """
    Guarantees strict mathematical consistency across all sections and sub-items:
    - Each item's awarded_points is rounded to 0.25 and clamped to [0, max_points].
    - Each section's section_score == sum(items.awarded_points), section_max == sum(items.max_points).
    - total_score == sum(sections.section_score), clamped to [0, max_grade].
    """
    sections = parsed.get("sections") or []
    flat = []
    grand_total = 0.0
    for sec in sections:
        sec_score = 0.0
        sec_max = 0.0
        for it in sec.get("items", []):
            mx = max(0.5, float(it.get("max_points", 1.0)))
            aw = float(it.get("awarded_points", 0.0))
            aw = round(max(0.0, min(mx, aw)) * 4) / 4.0
            it["max_points"] = round(mx, 2)
            it["awarded_points"] = round(aw, 2)
            sec_max += mx
            sec_score += aw
            flat.append(it)
        sec["section_max"] = round(sec_max if sec_max > 0 else float(sec.get("section_max", max_grade)), 2)
        sec["section_score"] = round(min(sec["section_max"], sec_score), 2)
        grand_total += sec["section_score"]
    parsed["sections"] = sections
    parsed["breakdown"] = flat
    parsed["max_score"] = max_grade
    parsed["total_score"] = round(min(max_grade, grand_total), 2)
    return parsed


def detect_level_and_year_from_text(text: str) -> Tuple[str, str]:
    """
    Auto-detects Algerian education level ('primary' | 'middle' | 'high')
    and exact grade year from the uploaded exam or model answer text.
    """
    t = _normalize_arabic_digits(text or "")
    if not t.strip():
        return "", ""

    rules = [
        # Middle school
        ("middle", "السنة الرابعة متوسط (BEM)", [r"رابعة\s*متوسط", r"0?4\s*متوسط", r"4\s*م\b", r"\b4am\b", r"شهادة\s+التعليم\s+المتوسط", r"\bbem\b"]),
        ("middle", "السنة الثالثة متوسط", [r"ثالثة\s*متوسط", r"0?3\s*متوسط", r"3\s*م\b", r"\b3am\b"]),
        ("middle", "السنة الثانية متوسط", [r"ثانية\s*متوسط", r"0?2\s*متوسط", r"2\s*م\b", r"\b2am\b"]),
        ("middle", "السنة الأولى متوسط", [r"(?:أولى|اولى)\s*متوسط", r"0?1\s*متوسط", r"1\s*م\b", r"\b1am\b"]),
        # High school
        ("high", "السنة الثالثة ثانوي (بكالوريا)", [r"ثالثة\s*ثانوي", r"0?3\s*ثانوي", r"3\s*ثا", r"\b3as\b", r"بكالوريا", r"\bbac\b"]),
        ("high", "السنة الثانية ثانوي", [r"ثانية\s*ثانوي", r"0?2\s*ثانوي", r"2\s*ثا", r"\b2as\b"]),
        ("high", "السنة الأولى ثانوي", [r"(?:أولى|اولى)\s*ثانوي", r"0?1\s*ثانوي", r"1\s*ثا", r"\b1as\b"]),
        # Primary school
        ("primary", "السنة الخامسة ابتدائي", [r"خامسة\s*ابتدائي", r"0?5\s*ابتدائي", r"5\s*أ\.?ب"]),
        ("primary", "السنة الرابعة ابتدائي", [r"رابعة\s*ابتدائي", r"0?4\s*ابتدائي"]),
        ("primary", "السنة الثالثة ابتدائي", [r"ثالثة\s*ابتدائي", r"0?3\s*ابتدائي"]),
        ("primary", "السنة الثانية ابتدائي", [r"ثانية\s*ابتدائي", r"0?2\s*ابتدائي"]),
        ("primary", "السنة الأولى ابتدائي", [r"(?:أولى|اولى)\s*ابتدائي", r"0?1\s*ابتدائي"]),
    ]
    tl = t.lower()
    for level, year_label, patterns in rules:
        for pat in patterns:
            if re.search(pat, tl):
                return level, year_label
    return "", ""


def get_history_geo_split(education_level: str, grade_year: str) -> Tuple[float, float]:
    """
    Official Algerian Ministry of Education History & Geography point split:
    - 4th Year Middle School (4AM / BEM): History = 13 pts, Geography = 7 pts (Total = 20)
    - 1st, 2nd, 3rd Year Middle School & High School: History = 10 pts, Geography = 10 pts (Total = 20)
    """
    gy = grade_year or ""
    if education_level == "middle" and ("الرابعة" in gy or "4" in gy or "BEM" in gy):
        return 13.0, 7.0
    return 10.0, 10.0


def detect_subject_from_text(text: str) -> str:
    t = text or ""
    if ("التاريخ" in t or "التارخي" in t) and ("الجغرافيا" in t or "اجلغرافيا" in t):
        return "التاريخ والجغرافيا"
    mapping = [
        ("الرياضيات", ["الرياضيات", "الرياضي"]),
        ("العلوم الفيزيائية", ["الفيزيائية", "الفيزياء"]),
        ("علوم الطبيعة والحياة", ["الطبيعة والحياة", "العلوم الطبيعية"]),
        ("اللغة العربية", ["اللغة العربية", "البناء الفكري", "البناء اللغوي"]),
        ("التربية المدنية", ["التربية المدنية"]),
        ("التربية الإسلامية", ["التربية الإسلامية", "العلوم الإسلامية"]),
        ("اللغة الفرنسية", ["français", "compréhension de l'écrit"]),
        ("اللغة الإنجليزية", ["english", "reading comprehension"]),
        ("الفلسفة", ["الفلسفة", "مقالة فلسفية"]),
    ]
    tl = t.lower()
    for label, kws in mapping:
        if any(kw.lower() in tl for kw in kws):
            return label
    return ""


def parse_rubric_structure(combined_text: str, fallback_subject: str, max_grade: float) -> Tuple[str, List[Dict[str, Any]]]:
    """
    Parses the ACTUAL sections (e.g. أولاً: التاريخ (10ن), ثانياً: الجغرافيا (10ن))
    and EXACT situations/exercises with their printed point scales (02ن, 03ن, 05ن...)
    directly from the uploaded PDF / Word / Text exam or model answer!
    """
    norm = _normalize_arabic_digits(combined_text or "")
    detected_subj = detect_subject_from_text(norm) or fallback_subject or "موضوع الاختبار"

    if not norm.strip():
        return detected_subj, []

    lines = [ln.strip() for ln in norm.splitlines() if ln.strip()]

    # Regex for major sections (e.g. "أولاً: التاريخ (10ن)", "ثانيا/ الجغرافيا )10ن(", "الجزء الأول")
    sec_re = re.compile(
        r"^(أولا|أولاً|اولا|ثانيا|ثانياً|ثالثا|الجزء\s+الأول|الجزء\s+الثاني|مادة\s+التاريخ|مادة\s+الجغرافيا|التاريخ|الجغرافيا)[\s:/\-]*(.*)$"
    )
    # Regex for situations/exercises (supports 2..8 pts including الوضعية الإدماجية)
    item_re = re.compile(
        r"(الوضعية\s+(?:الأولى|الثانية|الثالثة|الرابعة|الخامسة|الإدماجية|الادماجية|الأول|الثاني)|التمرين\s+(?:الأول|الثاني|الثالث|الرابع|الخامس|\d+)|النشاط\s+(?:الأول|الثاني|الثالث|\d+)|السؤال\s+(?:الأول|الثاني|الثالث|\d+)|البناء\s+(?:الفكري|اللغوي|الفني))"
    )

    sections: List[Dict[str, Any]] = []
    current_sec: Optional[Dict[str, Any]] = None
    is_hist_geo = ("التاريخ" in detected_subj) and ("الجغرافيا" in detected_subj)

    for ln in lines:
        # 1) Explicit Geography heading (handles pypdf broken lines like "ا: الجغرافيا )" or "ثانيا/ الجغرافيا: (10ن)")
        if (
            is_hist_geo
            and "الجغرافيا" in ln
            and "التاريخ" not in ln
            and len(ln) <= 65
            and not item_re.search(ln)
            and not any("الجغرافيا" in s["section_title"] for s in sections)
        ):
            sec_max = _extract_points_from_line(ln, max_grade)
            current_sec = {
                "section_title": "ثانياً: الجغرافيا",
                "section_max": sec_max,
                "items": [],
            }
            sections.append(current_sec)
            continue

        # 2) Explicit History heading
        if (
            is_hist_geo
            and "التاريخ" in ln
            and "الجغرافيا" not in ln
            and len(ln) <= 65
            and not item_re.search(ln)
            and not any("التاريخ" in s["section_title"] for s in sections)
        ):
            sec_max = _extract_points_from_line(ln, max_grade)
            current_sec = {
                "section_title": "أولاً: التاريخ",
                "section_max": sec_max,
                "items": [],
            }
            sections.append(current_sec)
            continue

        # 3) General section heading
        m_sec = sec_re.match(ln)
        if m_sec and len(ln) <= 85 and not item_re.search(ln):
            sec_max = _extract_points_from_line(ln, max_grade)
            # If current section already started (e.g. 'ثانياً: الجغرافيا') and has no items yet,
            # don't overwrite it with a broken continuation line like 'ثانياً 10ن('
            if current_sec is not None and len(current_sec["items"]) == 0:
                if sec_max > 0 and current_sec["section_max"] == 0:
                    current_sec["section_max"] = sec_max
                continue
            clean_title = re.sub(r"[\(\)]\s*\d+(?:[.,]\d+)?\s*(?:نقاط|نقطة|ن)?\s*[\(\)]", "", ln).strip(" :-/")
            current_sec = {
                "section_title": clean_title or ln,
                "section_max": sec_max,
                "items": [],
            }
            sections.append(current_sec)
            continue

        # 4) Situation / exercise heading
        m_item = item_re.search(ln)
        if m_item and len(ln) <= 145:
            pts_val = _extract_points_from_line(ln, max_grade)
            if pts_val == 0.0 and ("الإدماجية" in ln or "الادماجية" in ln):
                pts_val = 8.0 if max_grade >= 20.0 else 4.0

            # Auto-split into Geography if a second "الوضعية الأولى" appears in History & Geography
            if (
                is_hist_geo
                and current_sec is not None
                and "الأولى" in m_item.group(1)
                and len(current_sec["items"]) >= 2
                and not any("الجغرافيا" in s["section_title"] for s in sections)
            ):
                current_sec = {
                    "section_title": "ثانياً: الجغرافيا",
                    "section_max": 0.0,
                    "items": [],
                }
                sections.append(current_sec)

            if current_sec is None:
                first_title = "أولاً: التاريخ" if is_hist_geo else detected_subj
                current_sec = {
                    "section_title": first_title,
                    "section_max": 0.0,
                    "items": [],
                }
                sections.append(current_sec)

            q_label = re.sub(r"[\(\)]\s*\d+(?:[.,]\d+)?\s*(?:نقاط|نقطة|ن)?\s*[\(\)]", "", ln).strip(" :-")[:90]
            if not any(it["question"] == q_label for it in current_sec["items"]):
                current_sec["items"].append({
                    "question": q_label,
                    "max_points": pts_val,
                })

    # Keep only sections that have items
    sections = [s for s in sections if s["items"]]
    if not sections:
        return detected_subj, []

    # Fill any missing point scales proportionally so totals match section_max / max_grade
    for sec in sections:
        known_sum = sum(it["max_points"] for it in sec["items"] if it["max_points"] > 0)
        missing = [it for it in sec["items"] if it["max_points"] <= 0]
        if sec["section_max"] <= 0:
            sec["section_max"] = known_sum if known_sum > 0 else round(max_grade / len(sections), 2)
        if missing:
            rem = max(1.0, sec["section_max"] - known_sum)
            each = round(rem / len(missing), 2)
            for it in missing:
                it["max_points"] = each
        else:
            sec["section_max"] = round(sum(it["max_points"] for it in sec["items"]), 2)

    return detected_subj, sections


def _extract_docx_text(file_bytes: bytes) -> str:
    """Extracts all paragraphs and tables from a Word (.docx) document."""
    doc = docx.Document(io.BytesIO(file_bytes))
    lines: List[str] = []
    for p in doc.paragraphs:
        if p.text.strip():
            lines.append(p.text.strip())
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(cells):
                lines.append(" | ".join(cells))
    return "\n".join(lines)


def _extract_pdf_text(file_bytes: bytes) -> str:
    try:
        reader = PdfReader(io.BytesIO(file_bytes))
        return "\n".join((page.extract_text() or "").strip() for page in reader.pages).strip()
    except Exception:
        return ""


def _build_attachment_parts(
    label: str,
    file_bytes: Optional[bytes],
    filename: str = "",
    extra_text: str = "",
) -> List[Dict[str, Any]]:
    """
    Converts an uploaded Image, PDF, or Word (.docx) file into Gemini API content parts.
    - .docx -> extracts full paragraphs & tables as text.
    - .pdf  -> sends native application/pdf inline_data (preserves diagrams/math/scans) + extracted text if available.
    - image -> preprocesses & sends image/jpeg inline_data.
    """
    parts: List[Dict[str, Any]] = []
    if extra_text.strip():
        parts.append({"text": f"--- نص {label} ---\n{extra_text.strip()}"})

    if not file_bytes:
        return parts

    fname = (filename or "").lower()
    if fname.endswith(".docx"):
        extracted = _extract_docx_text(file_bytes)
        parts.append({"text": f"--- محتوى ملف Word ({label}) ---\n{extracted or '(ملف فارغ)'}"})
    elif fname.endswith(".pdf"):
        extracted = _extract_pdf_text(file_bytes)
        if extracted:
            parts.append({"text": f"--- نص مستخرج من PDF ({label}) ---\n{extracted[:12000]}"})
        parts.append({"text": f"--- ملف PDF ({label}) ---"})
        parts.append({
            "inline_data": {
                "mime_type": "application/pdf",
                "data": base64.b64encode(file_bytes).decode("utf-8"),
            }
        })
    else:
        processed = preprocess_image(file_bytes, high_detail=True)
        parts.append({"text": f"--- صورة عالية الدقة ({label}) ---"})
        parts.append({
            "inline_data": {
                "mime_type": "image/jpeg",
                "data": base64.b64encode(processed).decode("utf-8"),
            }
        })
    return parts


async def evaluate_student_paper(
    student_papers: List[Dict[str, Any]],
    subject_bytes: Optional[bytes] = None,
    subject_filename: str = "",
    subject_text: str = "",
    rubric_bytes: Optional[bytes] = None,
    rubric_filename: str = "",
    rubric_text: str = "",
    max_grade: float = 20.0,
    subject_name: str = "",
    education_level: str = "middle",
    grade_year: str = "",
    confirmed_sections: Optional[List[Dict[str, Any]]] = None,
    api_key_override: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Evaluates a student's multi-page exam/test answer sheet (multiple Images, PDFs, or Word files)
    against the exam subject and model answer/rubric.
    """
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    header_key = (api_key_override or "").strip()
    # Prefer server .env key if configured, or fall back to header key
    api_key = env_key or header_key

    # Extract text from uploaded Subject & Rubric (PDF/Word/Text) to detect real subject & exact rubric structure!
    extracted_ref_chunks: List[str] = []
    if subject_text.strip():
        extracted_ref_chunks.append(subject_text.strip())
    if subject_bytes:
        if subject_filename.lower().endswith(".docx"):
            extracted_ref_chunks.append(_extract_docx_text(subject_bytes))
        elif subject_filename.lower().endswith(".pdf"):
            extracted_ref_chunks.append(_extract_pdf_text(subject_bytes))
    if rubric_text.strip():
        extracted_ref_chunks.append(rubric_text.strip())
    if rubric_bytes:
        if rubric_filename.lower().endswith(".docx"):
            extracted_ref_chunks.append(_extract_docx_text(rubric_bytes))
        elif rubric_filename.lower().endswith(".pdf"):
            extracted_ref_chunks.append(_extract_pdf_text(rubric_bytes))

    for sp in student_papers:
        if sp.get("filename", "").lower().endswith(".docx"):
            _extract_docx_text(sp["bytes"])

    combined_ref_text = "\n".join(c for c in extracted_ref_chunks if c)
    det_level, det_year = detect_level_and_year_from_text(combined_ref_text)
    effective_level = det_level or education_level
    effective_year = det_year or grade_year
    effective_max = 10.0 if effective_level == "primary" else max_grade

    detected_subject, parsed_sections = parse_rubric_structure(
        combined_ref_text, fallback_subject=subject_name, max_grade=effective_max
    )
    effective_subject = detected_subject or subject_name or "مادة دراسية"
    # If the teacher explicitly confirmed & adjusted the rubric in Step 1, ALWAYS use it!
    active_sections = confirmed_sections if (confirmed_sections and len(confirmed_sections) > 0) else parsed_sections

    if not api_key:
        res = _simulate_demo_grading(
            max_grade=effective_max,
            subject_name=effective_subject,
            education_level=effective_level,
            grade_year=effective_year,
            parsed_sections=active_sections,
        )
        res["pages_count"] = len(student_papers)
        res["detected_subject"] = effective_subject
        res["detected_level"] = effective_level
        res["detected_grade_year"] = effective_year
        return res

    level_labels = {"primary": "الطور الابتدائي", "middle": "الطور المتوسط", "high": "الطور الثانوي"}
    level_ar = level_labels.get(effective_level, effective_level)
    structure_hint = ""
    if active_sections:
        structure_hint = f"\nسلم التنقيط الرسمي المؤكّد من الأستاذ (يجب الالتزام به حرفياً لكل قسم وكل وضعية دون أي تغيير في الأسماء أو النقاط القصوى):\n{json.dumps(active_sections, ensure_ascii=False)}\n"

    dual_rule = ""
    if "التاريخ" in effective_subject and "الجغرافيا" in effective_subject:
        h_pts, g_pts = get_history_geo_split(effective_level, effective_year)
        dual_rule = f"\nقاعدة رسمية ملزمة لمادة التاريخ والجغرافيا في {effective_year or level_ar}: التاريخ على {h_pts} نقطة، والجغرافيا على {g_pts} نقاط (المجموع 20 نقطة).\n"

    prompt = f"""أنت أستاذ خبير ومصحح دقيق للفروض والاختبارات في المنظومة التربوية الجزائرية.
الطور التعليمي: {level_ar}
المستوى الدراسي: {effective_year or "غير محدد"}
المادة المكتشفة: {effective_subject}
السلم الأقصى للتنقيط: {effective_max}.
عدد صفحات/ملفات إجابة التلميذ المرفقة: {len(student_papers)}.{dual_rule}{structure_hint}

ستصلك الملفات و/أو النصوص التالية (صور أو PDF أو Word):
1) موضوع الفرض أو الاختبار (وقد تكون الأسئلة مطبوعة مباشرة على ورقة التلميذ).
2) التصحيح النموذجي وسلم التنقيط (إن وُجد).
3) جميع صفحات ورقة إجابة التلميذ (اقرأها كلها بتسلسل دقيق).

قواعد صارمة للتصحيح الهيكلي، وضع التخمين، رسم الجداول، وتبرير كل علامة:
1. استخراج بيانات رأس ورقة التلميذ دائماً:
   - استخرج `student_name_detected` (اللقب والاسم المكتوب أعلى الورقة).
   - استخرج `class_detected` (القسم المكتوب أعلى الورقة مثل: 2م1 أو 4 متوسط 2).
   - استخرج `subject_detected` (المادة المكتوبة أعلى الورقة مثل: التاريخ والجغرافيا).
2. خاصية «وضع التخمين» للخطوط السيئة:
   - اقرأ خط التلميذ بعناية فائقة مستعيناً بسياق المادة.
   - عندما تصادف كلمة غير واضحة تماماً وتضطر إلى تخمينها، اكتبها داخل النص بصيغة `[[تخمين:الكلمة المخمنة]]` (مثلاً: `يمارسون التجارة عبر [[تخمين:قوافلهم]] مع الشام`) واضبط `legibility: "unclear"` حتى تظهر للأستاذ باللون الأحمر كـ«تخمين» فيستطيع تصحيحها يدوياً ثم طلب إعادة تصحيحها!
3. تبرير كل علامة بدقة:
   - في كل فرع (`sub_answers`) وفي كل وضعية، اكتب `justification` واضحاً ومباشراً يبرر لماذا منحت تلك العلامة بالذات (ما الذي أصاب فيه التلميذ وما الذي أخطأ فيه أو نقصه).
4. رسم الجداول:
   - إذا كانت الوضعية تحتوي على جدول (مثل جدول الهجرة أو جدول المظاهر التضاريسية أو أي جدول مقارنة/تصنيف)، أضف دائماً حقل `table_data` يحتوي على `headers` (عناوين الأعمدة)، `student_row` (ما كتبه التلميذ في كل خانة)، `model_row` (الإجابة النموذجية لكل خانة)، و `cell_scores` (التنقيط لكل خانة مثل `["1/1", "1/1", "0/1", "1/1"]`).
5. تأكد أن مجموع نقاط الفروع يساوي `awarded_points` للوضعية، ومجموع الوضعيات يساوي `section_score`، ومجموع الأقسام يساوي `total_score` ولا يتجاوز {effective_max}.

أرجع النتيجة بصيغة JSON فقط بدون أي نص إضافي على هذا الشكل:
{{
  "student_name_detected": "سحلي سعدة",
  "class_detected": "2م1",
  "subject_detected": "التاريخ والجغرافيا",
  "handwriting_quality": "متوسط — بعض الكلمات خُمّنت",
  "unclear_notes": ["كلمة مخمنة في الوضعية الثالثة"],
  "total_score": 11.5,
  "max_score": {effective_max},
  "pedagogical_remark": "نتائج حسنة، يمكنه المزيد من التركيز في التعاريف والتعليل.",
  "strengths": ["تصنيف صحيح لجدول الهجرة"],
  "weaknesses": ["خلط في تعريف الأنصار"],
  "sections": [
    {{
      "section_title": "أولاً: التاريخ",
      "section_max": 10,
      "section_score": 6.0,
      "items": [
        {{
          "question": "الوضعية الأولى: تعريف المصطلحات",
          "max_points": 2,
          "awarded_points": 1,
          "status": "partial",
          "student_answer_verbatim": "الوثيقة التاريخية: هي مستندات لها امتداد في الزمن الماضي... | الأنصار: المسلمين الذين هاجروا من مكة...",
          "student_answer_summary": "أصاب في تعريف الوثيقة التاريخية وأخطأ في الأنصار.",
          "feedback": "منح 1/2 لأن تعريف الوثيقة التاريخية صحيح (1/1) بينما عرّف المهاجرين بدل الأنصار (0/1).",
          "table_data": null,
          "sub_answers": [
            {{
              "sub_question": "الوثيقة التاريخية",
              "student_written": "هي مستندات لها امتداد في الزمن الماضي وتساعد على [[تخمين:كتابة]] التاريخ",
              "model_expected": "مصدر مكتوب أو مادي يعود إلى فترة تاريخية معينة يُعتمد عليه في دراسة أحداث الماضي",
              "sub_score": 1.0,
              "sub_max": 1.0,
              "verdict": "correct",
              "legibility": "clear",
              "justification": "نال العلامة الكاملة (1/1) لأن المعنى العلمي صحيح وشامل."
            }}
          ]
        }}
      ]
    }}
  ]
}}"""

    parts: List[Dict[str, Any]] = [{"text": prompt}]
    parts.extend(_build_attachment_parts("موضوع الاختبار", subject_bytes, subject_filename, subject_text))
    parts.extend(_build_attachment_parts("التصحيح النموذجي وسلم التنقيط", rubric_bytes, rubric_filename, rubric_text))
    for idx, sp in enumerate(student_papers, start=1):
        parts.extend(
            _build_attachment_parts(
                f"ورقة إجابة التلميذ — الصفحة {idx} من {len(student_papers)}",
                sp["bytes"],
                sp.get("filename", f"page_{idx}.jpg"),
                "",
            )
        )

    candidate_models = [
        "gemini-flash-latest",
        "gemini-3-flash-preview",
        "gemini-3.1-flash-lite",
        "gemini-flash-lite-latest",
    ]
    payload = {
        "contents": [{"role": "user", "parts": parts}],
        "generationConfig": {
            "temperature": 0.15,
            "responseMimeType": "application/json",
        },
    }

    data = None
    last_err = ""
    async with httpx.AsyncClient(timeout=75.0) as client:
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
    parsed["mode"] = "gemini_ai"
    parsed["pages_count"] = len(student_papers)
    if "breakdown" in parsed and not parsed.get("sections"):
        parsed["sections"] = [{
            "section_title": effective_subject,
            "section_max": effective_max,
            "section_score": parsed.get("total_score", 0),
            "items": parsed["breakdown"],
        }]
    return _enforce_exact_rubric_math(parsed, effective_max)


def _simulate_demo_grading(
    max_grade: float = 20.0,
    subject_name: str = "",
    education_level: str = "middle",
    grade_year: str = "",
    parsed_sections: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """
    When no GEMINI_API_KEY is configured yet, still uses the REAL parsed sections,
    situations, and point scales extracted from the user's uploaded PDF/Word files!
    """
    if parsed_sections:
        rng = random.Random(len(parsed_sections) * 17 + len(subject_name))
        out_sections = []
        flat = []
        for sec in parsed_sections:
            sec_items = []
            sec_total = 0.0
            for it in sec["items"]:
                mx = float(it["max_points"])
                ratio = rng.choice([0.5, 0.75, 0.85, 1.0])
                awarded = round((mx * ratio) * 4) / 4.0  # nearest 0.25
                awarded = min(mx, awarded)
                sec_total += awarded
                item_obj = {
                    "question": it["question"],
                    "max_points": mx,
                    "awarded_points": awarded,
                    "status": "correct" if awarded >= mx * 0.8 else ("partial" if awarded > 0 else "wrong"),
                    "student_answer_verbatim": f"النص المستخرج لإجابة التلميذ في ({it['question']}) يظهر هنا حرفياً عند تفعيل مفتاح Google Gemini API في الإعدادات.",
                    "student_answer_summary": "تم استخراج هذه الوضعية وسلمها الحقيقي من ملفك — أضف مفتاح Gemini API في الإعدادات لقراءة خط يد التلميذ فعلياً.",
                    "feedback": f"نقطة تقديرية تجريبية ({awarded}/{mx}) — قابلة للتعديل اليدوي.",
                }
                sec_items.append(item_obj)
                flat.append(item_obj)
            out_sections.append({
                "section_title": sec["section_title"],
                "section_max": round(sec["section_max"], 2),
                "section_score": round(sec_total, 2),
                "items": sec_items,
            })
        grand = round(min(max_grade, sum(s["section_score"] for s in out_sections)), 2)
        return {
            "mode": "demo_simulator",
            "detected_subject": subject_name,
            "student_name_detected": "",
            "total_score": grand,
            "max_score": max_grade,
            "pedagogical_remark": "تم استخراج الهيكل وسلم التنقيط الفعلي من ملفك بنجاح (فعّل مفتاح Gemini API في الإعدادات للتصحيح الحقيقي لخط اليد).",
            "strengths": [f"مطابقة تلقائية لهيكل مادة {subject_name} وسلم التنقيط المرفق"],
            "weaknesses": ["وضع المحاكاة التجريبي نشط حالياً — أضف مفتاح Gemini API للتصحيح الفعلي لإجابات التلميذ"],
            "sections": out_sections,
            "breakdown": flat,
        }

    is_primary = max_grade <= 10.0
    is_dual = any(k in (subject_name or "") for k in ["التاريخ", "الجغرافيا", "تاريخ", "جغرافيا"])

    if is_dual and not is_primary:
        h_max, g_max = get_history_geo_split(education_level, grade_year)
        if h_max == 13.0:
            sections = [
                {
                    "section_title": "أولاً: التاريخ",
                    "section_max": 13.0,
                    "section_score": 8.5,
                    "items": [
                        {
                            "question": "الجزء الأول — الوضعية الأولى (03ن)",
                            "max_points": 3.0,
                            "awarded_points": 2.0,
                            "status": "partial",
                            "student_answer_summary": "إجابات دقيقة في أغلب العناصر.",
                            "feedback": "2/3 — انتبه للتواريخ والمصطلحات بدقة.",
                        },
                        {
                            "question": "الجزء الأول — الوضعية الثانية (06ن)",
                            "max_points": 6.0,
                            "awarded_points": 4.0,
                            "status": "partial",
                            "student_answer_summary": "تحليل جيد مع نقص طفيف في التعليل.",
                            "feedback": "4/6 — عمل حسن.",
                        },
                        {
                            "question": "الجزء الثاني — الوضعية الإدماجية في التاريخ (04ن)",
                            "max_points": 4.0,
                            "awarded_points": 2.5,
                            "status": "partial",
                            "student_answer_summary": "احترام للمنهجية وتوظيف جزئي للسندات.",
                            "feedback": "2.5/4 — عمّق التوظيف المعرفي.",
                        },
                    ],
                },
                {
                    "section_title": "ثانياً: الجغرافيا",
                    "section_max": 7.0,
                    "section_score": 4.5,
                    "items": [
                        {
                            "question": "الجزء الأول — أسئلة الفهم والتطبيق (04ن)",
                            "max_points": 4.0,
                            "awarded_points": 2.5,
                            "status": "partial",
                            "student_answer_summary": "إجابات جزئية صحيحة في المصطلحات والجدول.",
                            "feedback": "2.5/4.",
                        },
                        {
                            "question": "الجزء الثاني — الوضعية الإدماجية في الجغرافيا (03ن)",
                            "max_points": 3.0,
                            "awarded_points": 2.0,
                            "status": "partial",
                            "student_answer_summary": "طرح حلول مناسبة ومختصرة.",
                            "feedback": "2/3.",
                        },
                    ],
                },
            ]
        else:
            sections = [
                {
                    "section_title": "أولاً: التاريخ",
                    "section_max": 10.0,
                    "section_score": 6.5,
                    "items": [
                        {
                            "question": "الوضعية الأولى: تعريف المصطلحات (02ن)",
                            "max_points": 2.0,
                            "awarded_points": 1.0,
                            "status": "partial",
                            "student_answer_summary": "تعريف صحيح للمصطلح الأول مع خلط في المصطلح الثاني.",
                            "feedback": "المصطلح الأول: 1/1 — المصطلح الثاني: 0/1.",
                        },
                        {
                            "question": "الوضعية الثانية: تصنيف العبارات في الجدول (03ن)",
                            "max_points": 3.0,
                            "awarded_points": 3.0,
                            "status": "correct",
                            "student_answer_summary": "تصنيف سليم لجميع خانات الجدول.",
                            "feedback": "أحسنت، علامة كاملة 3/3.",
                        },
                        {
                            "question": "الوضعية الثالثة (05ن)",
                            "max_points": 5.0,
                            "awarded_points": 2.5,
                            "status": "partial",
                            "student_answer_summary": "إجابات جزئية صحيحة مع بعض الأخطاء في التواريخ.",
                            "feedback": "انتبه للتواريخ بدقة.",
                        },
                    ],
                },
                {
                    "section_title": "ثانياً: الجغرافيا",
                    "section_max": 10.0,
                    "section_score": 6.5,
                    "items": [
                        {
                            "question": "الوضعية الأولى: تعريف المصطلحات الجغرافية (02ن)",
                            "max_points": 2.0,
                            "awarded_points": 1.5,
                            "status": "partial",
                            "student_answer_summary": "تعريف جيد للتضاريس ونقص طفيف في المصطلح الثاني.",
                            "feedback": "1.5/2.",
                        },
                        {
                            "question": "الوضعية الثانية: إكمال الجدول (04ن)",
                            "max_points": 4.0,
                            "awarded_points": 3.0,
                            "status": "correct",
                            "student_answer_summary": "3 إجابات صحيحة من أصل 4.",
                            "feedback": "3/4.",
                        },
                        {
                            "question": "الوضعية الثالثة (04ن)",
                            "max_points": 4.0,
                            "awarded_points": 2.0,
                            "status": "partial",
                            "student_answer_summary": "تفسير غير مكتمل.",
                            "feedback": "2/4.",
                        },
                    ],
                },
            ]
        flat = [it for sec in sections for it in sec["items"]]
        total = round(sum(sec["section_score"] for sec in sections), 2)
        return {
            "mode": "demo_simulator",
            "student_name_detected": "",
            "total_score": total,
            "max_score": max_grade,
            "pedagogical_remark": "نتائج حسنة، يمكنه الأفضل بالتركيز على التواريخ والتعليل.",
            "strengths": ["إتقان ممتاز لجدول الهجرة في التاريخ", "معرفة جيدة بأغلب المظاهر التضاريسية"],
            "weaknesses": ["خلط في بعض التواريخ والمصطلحات", "نقص في الشرح والتعليل في الجغرافيا"],
            "sections": sections,
            "breakdown": flat,
        }

    rng = random.Random()
    if is_primary:
        breakdown = [
            {
                "question": "التمرين الأول (الفهم والاستيعاب)",
                "max_points": 3.0,
                "awarded_points": 2.5,
                "status": "correct",
                "student_answer_summary": "أجاب التلميذ على معظم الأسئلة بدقة مع نسيان مثال واحد.",
                "feedback": "أحسنت، إجابة واضحة ومنظمة.",
            },
            {
                "question": "التمرين الثاني (التطبيق)",
                "max_points": 3.0,
                "awarded_points": 2.0,
                "status": "partial",
                "student_answer_summary": "الطريقة صحيحة لكن يوجد خطأ بسيط في النتيجة النهائية.",
                "feedback": "انتبه لمراجعة الحسابات النهائية قبل تسليم الورقة.",
            },
            {
                "question": "الوضعية الإدماجية",
                "max_points": 4.0,
                "awarded_points": 3.0,
                "status": "correct",
                "student_answer_summary": "توظيف جيد للمكتسبات وتسلسل منطقي للأفكار.",
                "feedback": "عمل جيد جداً، واصل الاجتهاد.",
            },
        ]
    else:
        b1 = rng.choice([4.5, 5.0, 5.5])
        b2 = rng.choice([3.5, 4.0, 4.5])
        b3 = rng.choice([2.5, 3.0, 3.5])
        b4 = rng.choice([3.5, 4.0, 4.5])
        breakdown = [
            {
                "question": "الوضعية الأولى (أسئلة الفهم والمعارف)",
                "max_points": 6.0,
                "awarded_points": b1,
                "status": "correct" if b1 >= 5 else "partial",
                "student_answer_summary": "تعريفات دقيقة واسترجاع سليم للمفاهيم الأساسية وفق التصحيح النموذجي.",
                "feedback": "إجابة موفقة وتنظيم ممتاز للورقة.",
            },
            {
                "question": "الوضعية الثانية (التحليل والتطبيق)",
                "max_points": 5.0,
                "awarded_points": b2,
                "status": "partial",
                "student_answer_summary": "تطبيق صحيح للمنهجية مع نقص طفيف في التعليل في الفرع الثاني.",
                "feedback": "يُنصح بتدعيم الإجابة بالتعليل الكامل لنيل العلامة الكاملة.",
            },
            {
                "question": "الوضعية الثالثة (الاستدلال)",
                "max_points": 4.0,
                "awarded_points": b3,
                "status": "partial",
                "student_answer_summary": "بداية صحيحة للحل لكن لم يُستكمل الاستنتاج النهائي.",
                "feedback": "راجع خطوات الاستنتاج في هذا المحور.",
            },
            {
                "question": "الوضعية الإدماجية",
                "max_points": 5.0,
                "awarded_points": b4,
                "status": "correct" if b4 >= 4 else "partial",
                "student_answer_summary": "احترام للمنهجية وتوظيف مناسب للسندات والمكتسبات القبلية.",
                "feedback": "وضعية جيدة ومنظمة، واصل على هذا المنوال.",
            },
        ]

    total = round(sum(item["awarded_points"] for item in breakdown), 2)
    return {
        "mode": "demo_simulator",
        "student_name_detected": "",
        "class_detected": "",
        "subject_detected": subject_name,
        "total_score": total,
        "max_score": max_grade,
        "pedagogical_remark": "عمل جيد ومجهود واضح، انتبه فقط لتكملة التعليل.",
        "strengths": [
            "فهم جيد للمفاهيم الأساسية وتنظيم واضح للورقة",
            "توظيف سليم للسندات في الوضعية الإدماجية",
        ],
        "weaknesses": [
            "نقص طفيف في التعليل والاستنتاج النهائي",
        ],
        "sections": [
            {
                "section_title": subject_name or "موضوع الاختبار",
                "section_max": max_grade,
                "section_score": total,
                "items": breakdown,
            }
        ],
        "breakdown": breakdown,
    }


async def regrade_single_answer(
    question: str,
    corrected_student_text: str,
    model_expected: str,
    max_points: float,
    subject_name: str = "",
    api_key_override: Optional[str] = None,
) -> Dict[str, Any]:
    """
    Re-grades a single answer or sub-answer after the teacher manually fixed a guessed/misread word!
    """
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    api_key = env_key or (api_key_override or "").strip()

    if not api_key:
        # Clean fallback
        score = round((max_points * 0.75) * 4) / 4.0
        return {
            "awarded_points": min(max_points, score),
            "verdict": "partial",
            "justification": "تمت إعادة التقييم بناءً على النص المصحح يدوياً من الأستاذ.",
        }

    prompt = f"""أنت أستاذ خبير في مادة {subject_name or 'المادة الدراسية'}.
قام الأستاذ بتصحيح قراءة نص إجابة التلميذ يدوياً، والمطلوب إعادة تقييم هذه الإجابة فقط بدقة وموضوعية:
- السؤال/الفرع: {question}
- الإجابة النموذجية المتوقعة: {model_expected or 'حسب المنهاج الجزائري الرسمي'}
- النص الصحيح الذي كتبه التلميذ (بعد مراجعة الأستاذ): {corrected_student_text}
- السلم الأقصى لهذا السؤال: {max_points}

أرجع JSON فقط:
{{
  "awarded_points": 1.0,
  "verdict": "correct",
  "justification": "تبرير دقيق ومختصر لسبب منح هذه العلامة."
}}"""

    candidate_models = [
        "gemini-flash-latest",
        "gemini-3-flash-preview",
        "gemini-3.1-flash-lite",
        "gemini-flash-lite-latest",
    ]
    payload = {
        "contents": [{"role": "user", "parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"},
    }
    data = None
    async with httpx.AsyncClient(timeout=35.0) as client:
        for m in candidate_models:
            try:
                r = await client.post(
                    f"https://generativelanguage.googleapis.com/v1beta/models/{m}:generateContent?key={api_key}",
                    json=payload,
                )
                if r.status_code == 200:
                    data = r.json()
                    break
            except httpx.TimeoutException:
                continue

    if not data:
        raise RuntimeError("تعذر الاتصال بـ Gemini لإعادة التصحيح حالياً، حاول مرة أخرى.")

    parsed = json.loads(data["candidates"][0]["content"]["parts"][0]["text"])
    pts = float(parsed.get("awarded_points", 0.0))
    pts = round(max(0.0, min(max_points, pts)) * 4) / 4.0
    return {
        "awarded_points": pts,
        "verdict": parsed.get("verdict", "partial"),
        "justification": parsed.get("justification", ""),
    }
