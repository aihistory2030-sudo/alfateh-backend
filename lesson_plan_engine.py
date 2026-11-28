"""
Official Algerian 2nd-Generation Curriculum AI Lesson Plan Generator (مولّد المذكرات البيداغوجية)
Supports Primary, Middle, and High School across ALL Algerian subjects via Multi-AI Smart Router.
Exports authentic RTL Arabic Word (.docx) official lesson plan sheets.
"""
import io
import os
from typing import Any, Dict, Optional
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

from ai_router import generate_text_json, has_any_ai_key


def _build_fallback_lesson_plan(
    level: str, grade_year: str, subject: str, unit_name: str, lesson_title: str, duration: str
) -> Dict[str, Any]:
    return {
        "mode": "offline_template",
        "header": {
            "level": level,
            "grade_year": grade_year,
            "subject": subject,
            "unit_name": unit_name or "المقطع التعلمي الأول",
            "lesson_title": lesson_title,
            "duration": duration or "ساعة واحدة (01 سا)",
            "academic_year": "2026 / 2027",
        },
        "pedagogical_meta": {
            "domain": f"ميدان {subject}",
            "final_competency": f"يستوعب المتعلم مفاهيم ومعارف درس «{lesson_title}» ويوظفها في وضعيات دالة.",
            "competency_components": [
                "استثمار السندات والوثائق المدرسية لتحليل عناصر الدرس.",
                "بناء ملخص منظم واستنتاج القواعد/المفاهيم الأساسية.",
                "توظيف المكتسبات في حل تمرين أو وضعية تقويمية.",
            ],
            "teaching_aids": ["الكتاب المدرسي", "السبورة", "سندات ووثائق بيداغوجية", "جهاز العرض (إن توفر)"],
            "values": ["التعاون والعمل الجماعي", "الدقة العلمية والمنهجية", "احترام الوقت والانضباط"],
        },
        "phases": [
            {
                "phase_name": "1. مرحلة الانطلاق (الوضعية المشكلة الجزئية)",
                "duration": "10 دقائق",
                "teacher_activity": f"طرح وضعية مشكلة محفّزة ومرتبطة بمكتسبات التلاميذ القبلية للتمهيد لدرس «{lesson_title}».",
                "student_activity": "قراءة الوضعية، استرجاع المكتسبات القبلية، واقتراح فرضيات أولية.",
                "board_summary": f"الوضعية المشكلة: كيف نفسّر ونفهم «{lesson_title}» وما أبرز عناصره وتطبيقاته؟",
                "assessment_indicator": "يتفاعل مع الوضعية ويستدعي مكتسباته القبلية.",
            },
            {
                "phase_name": "2. مرحلة بناء التعلمات",
                "duration": "35 دقيقة",
                "teacher_activity": "توجيه التلاميذ لتحليل السندات والأنشطة المتدرجة، وتدوين الاستنتاجات المرحلية على السبورة.",
                "student_activity": "العمل في أفواج أو ثنائيات لتحليل السندات والإجابة عن التعليمات وبناء الأثر الكتابي.",
                "board_summary": f"أولاً: المفهوم الأساسي لـ {lesson_title}.\nثانياً: العناصر والخصائص الرئيسية.\nثالثاً: أمثلة تطبيقية من المنهاج.",
                "assessment_indicator": "يستخرج العناصر الأساسية بدقة ويدوّن الأثر الكتابي المنظم.",
            },
            {
                "phase_name": "3. مرحلة استثمار المكتسبات (التقويم المرحلي)",
                "duration": "15 دقيقة",
                "teacher_activity": "تقديم تمرين تطبيقي أو إدماج جزئي للتأكد من تحقق أهداف الدرس وتصحيحه جماعياً.",
                "student_activity": "إنجاز التطبيق فردياً على كراس المحاولات ثم المشاركة في التصحيح النموذجي.",
                "board_summary": f"تطبيق: لخّص في 3 نقاط أهم ما استخلصته من درس «{lesson_title}» مع مثال تطبيقي.",
                "assessment_indicator": "يوظف مكتسباته الجديدة بشكل سليم في وضعية تطبيقية.",
            },
        ],
    }


async def generate_lesson_plan(
    level: str,
    grade_year: str,
    subject: str,
    unit_name: str,
    lesson_title: str,
    duration: str = "ساعة واحدة (01 سا)",
    extra_notes: str = "",
    api_key_override: Optional[str] = None,
) -> Dict[str, Any]:
    if not has_any_ai_key(api_key_override, vision_required=False):
        return _build_fallback_lesson_plan(level, grade_year, subject, unit_name, lesson_title, duration)

    level_ar = {"primary": "الطور الابتدائي", "middle": "الطور المتوسط", "high": "الطور الثانوي"}.get(level, level)
    prompt = f"""أنت مفتش وأستاذ مكون في وزارة التربية الوطنية الجزائرية (مناهج الجيل الثاني).
المطلوب: إعداد **مذكرة بيداغوجية رسمية كاملة وجاهزة للطباعة** مطابقة 100% للوثيقة المرافقة ومنهاج الجيل الثاني الجزائري.

المعطيات:
- الطور التعليمي: {level_ar}
- المستوى الدراسي: {grade_year}
- المادة التعليمية: {subject}
- المقطع التعلمي / الوحدة: {unit_name or 'حسب التدرج السنوي الرسمي'}
- عنوان الدرس / الوضعية التعلمية: {lesson_title}
- المدة الزمنية: {duration}
- توجيهات إضافية من الأستاذ: {extra_notes or 'لا يوجد'}

أرجع JSON صالحاً فقط بدون أي نص خارج JSON على هذا الشكل الدقيق:
{{
  "header": {{
    "level": "{level_ar}",
    "grade_year": "{grade_year}",
    "subject": "{subject}",
    "unit_name": "{unit_name or 'المقطع التعلمي'}",
    "lesson_title": "{lesson_title}",
    "duration": "{duration}",
    "academic_year": "2026 / 2027"
  }},
  "pedagogical_meta": {{
    "domain": "اسم الميدان الرسمي في المنهاج الجزائري",
    "final_competency": "الكفاءة الختامية الرسمية المستهدفة",
    "competency_components": ["مركّبة كفاءة 1", "مركّبة كفاءة 2", "مركّبة كفاءة 3"],
    "teaching_aids": ["الكتاب المدرسي", "السبورة", "وسيلة بيداغوجية محددة للدرس"],
    "values": ["قيمة وطنية/تربوية 1", "قيمة 2"]
  }},
  "phases": [
    {{
      "phase_name": "1. مرحلة الانطلاق (الوضعية المشكلة الجزئية)",
      "duration": "10 دقائق",
      "teacher_activity": "نشاط الأستاذ المفصل وطرح الوضعية المشكلة...",
      "student_activity": "نشاط المتعلم المتوقع وتفاعله...",
      "board_summary": "نص الوضعية المشكلة الانطلاقية الدقيقة للدرس...",
      "assessment_indicator": "مؤشر التقويم التشخيصي"
    }},
    {{
      "phase_name": "2. مرحلة بناء التعلمات",
      "duration": "35 دقيقة",
      "teacher_activity": "تسيير النشاطات والأسئلة التوجيهية المتدرجة...",
      "student_activity": "تحليل السندات واستخلاص المفاهيم والنتائج...",
      "board_summary": "الأثر الكتابي الكامل والمنظم (أولاً، ثانياً، ثالثاً...) الذي يكتبه التلميذ على كراسه بدقة علمية كاملة!",
      "assessment_indicator": "مؤشر التقويم التكويني"
    }},
    {{
      "phase_name": "3. مرحلة استثمار المكتسبات (التقويم المرحلي)",
      "duration": "15 دقيقة",
      "teacher_activity": "تقديم تمرين تطبيقي أو وضعية إدماج جزئي...",
      "student_activity": "حل التمرين فردياً والمشاركة في التصحيح...",
      "board_summary": "نص التمرين التطبيقي المباشر + عناصر حله النموذجي...",
      "assessment_indicator": "مؤشر التقويم التحصيلي"
    }}
  ]
}}"""

    try:
        parsed, provider_used = await generate_text_json(
            prompt, temperature=0.45, gemini_override=api_key_override, timeout=80.0
        )
        parsed["mode"] = "ai_generated"
        parsed["ai_provider"] = provider_used
        return parsed
    except Exception:
        return _build_fallback_lesson_plan(level, grade_year, subject, unit_name, lesson_title, duration)


def _set_rtl(p):
    pPr = p._p.get_or_add_pPr()
    pPr.append(OxmlElement("w:bidi"))


def _set_table_rtl(table):
    tblPr = table._tbl.tblPr
    tblPr.append(OxmlElement("w:bidiVisual"))


def _shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def export_lesson_plan_docx(plan: Dict[str, Any], teacher_name: str = "", school_name: str = "", wilaya: str = "") -> bytes:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.5)
        sec.bottom_margin = Inches(0.5)
        sec.left_margin = Inches(0.55)
        sec.right_margin = Inches(0.55)

    hdr = plan.get("header", {})
    meta = plan.get("pedagogical_meta", {})

    def add_p(txt: str, bold=False, size=13, align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=3):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = Pt(space_after)
        _set_rtl(p)
        r = p.add_run(txt)
        r.bold = bold
        r.font.name = "Traditional Arabic"
        r.font.size = Pt(size)
        r.font.color.rgb = RGBColor(0, 0, 0)
        return p

    add_p("الجمهورية الجزائرية الديمقراطية الشعبية — وزارة التربية الوطنية", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p(f"مذكرة بيداغوجية تقنية — {hdr.get('subject', '')} ({hdr.get('grade_year', '')})", bold=True, size=15, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

    # Metadata Header Grid
    mtbl = doc.add_table(rows=4, cols=2)
    _set_table_rtl(mtbl)
    mtbl.style = "Table Grid"
    mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_rows = [
        (f"المؤسسة: {school_name or '—'} ({wilaya or 'الجزائر'})", f"الأستاذ(ة): {teacher_name or '—'} • السنة الدراسية: {hdr.get('academic_year', '2026/2027')}"),
        (f"الميدان: {meta.get('domain', '—')}", f"المقطع التعلمي: {hdr.get('unit_name', '—')}"),
        (f"الوضعية التعلمية (الدرس): {hdr.get('lesson_title', '—')}", f"المدة الزمنية: {hdr.get('duration', '01 سا')}"),
        (f"الكفاءة الختامية: {meta.get('final_competency', '—')}", f"الوسائل التعليمية: {' • '.join(meta.get('teaching_aids', []))}"),
    ]
    for r_i, (c0, c1) in enumerate(meta_rows):
        for c_i, val in enumerate((c0, c1)):
            cell = mtbl.cell(r_i, c_i)
            if r_i == 2:
                _shade_cell(cell, "FEF3C7")
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _set_rtl(p)
            r = p.add_run(val)
            r.bold = r_i == 2
            r.font.name = "Traditional Arabic"
            r.font.size = Pt(12)

    add_p("", space_after=4)

    # 3-Phase Pedagogical Table
    phases = plan.get("phases", [])
    ptbl = doc.add_table(rows=len(phases) + 1, cols=4)
    _set_table_rtl(ptbl)
    ptbl.style = "Table Grid"
    ptbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["المراحل والمدة", "نشاط الأستاذ والمتعلم", "الأثر الكتابي / السبورة", "مؤشر التقويم"]
    for c_i, h in enumerate(headers):
        cell = ptbl.cell(0, c_i)
        _shade_cell(cell, "0C1C3D")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_rtl(p)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Traditional Arabic"
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(255, 255, 255)

    for r_i, ph in enumerate(phases, start=1):
        vals = [
            f"{ph.get('phase_name', '')}\n({ph.get('duration', '')})",
            f"الأستاذ: {ph.get('teacher_activity', '')}\n\nالمتعلم: {ph.get('student_activity', '')}",
            ph.get("board_summary", ""),
            ph.get("assessment_indicator", ""),
        ]
        for c_i, v in enumerate(vals):
            cell = ptbl.cell(r_i, c_i)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _set_rtl(p)
            r = p.add_run(v)
            r.bold = c_i == 0
            r.font.name = "Traditional Arabic"
            r.font.size = Pt(11.5)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
