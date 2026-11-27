import io
import json
import os
from typing import Any, Dict, List, Optional
import httpx
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

GEMINI_MODELS = [
    "gemini-flash-latest",
    "gemini-3-flash-preview",
    "gemini-3.1-flash-lite",
    "gemini-flash-lite-latest",
]


def _extract_json(text: str) -> Dict[str, Any]:
    cleaned = text.strip()
    if cleaned.startswith("```"):
        cleaned = cleaned.split("\n", 1)[1] if "\n" in cleaned else cleaned
        if cleaned.endswith("```"):
            cleaned = cleaned[:-3]
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start != -1 and end != -1:
        cleaned = cleaned[start : end + 1]
    return json.loads(cleaned)


def _build_fallback_bem_exam(
    subject: str,
    grade_year: str,
    exam_type: str,
    term: str,
    topic: str,
    duration: str,
) -> Dict[str, Any]:
    is_hist_geo = "التاريخ" in subject and "الجغرافيا" in subject
    is_4am = "الرابعة" in grade_year or "BEM" in grade_year

    if is_hist_geo:
        h_pts = 13 if is_4am else 10
        g_pts = 7 if is_4am else 10
        part1_sections = [
            {
                "section_title": f"أولاً: مادة التاريخ ({h_pts:02d} نقاط)",
                "section_points": h_pts,
                "items": [
                    {
                        "title": "الوضعية الأولى (03 نقاط)",
                        "points": 3,
                        "prompt": f"عرّف المصطلحات التاريخية المرتبطة بموضوع ({topic or 'المقطع المبرمج'}) ثم رتب الأحداث الآتية زمنياً.",
                        "sub_questions": [
                            "1. عرّف المصطلحين المبرمجين في المقطع.",
                            "2. اذكر حدثين بارزين وتاريخهما بدقة.",
                        ],
                    },
                    {
                        "title": f"الوضعية الثانية ({h_pts - 7:02d} نقاط)" if is_4am else "الوضعية الثانية (03 نقاط)",
                        "points": h_pts - 7 if is_4am else 3,
                        "prompt": "أجب بدقة وباستعمال السندات التاريخية المدروسة:",
                        "sub_questions": [
                            "1. بيّن الأسباب الرئيسية للظاهرة التاريخية المدروسة.",
                            "2. استخلص أبرز النتائج المترتبة عنها.",
                        ],
                    },
                ],
            },
            {
                "section_title": f"ثانياً: مادة الجغرافيا ({g_pts:02d} نقاط)",
                "section_points": g_pts,
                "items": [
                    {
                        "title": "الوضعية الأولى (04 نقاط)",
                        "points": 4,
                        "prompt": "أكمل الجدول الآتي وصنّف المعطيات الجغرافية المطلوبة:",
                        "sub_questions": [
                            "1. حدّد الموقع الفلكي والجغرافي للإقليم المدروس.",
                            "2. اذكر عاملين مؤثرين في التوزيع السكاني أو المناخي.",
                        ],
                    }
                ],
            },
        ]
        part2_pts = 4 if is_4am else 4
    else:
        part1_sections = [
            {
                "section_title": "الجزء الأول (12 نقطة)",
                "section_points": 12,
                "items": [
                    {
                        "title": "الوضعية الأولى (06 نقاط)",
                        "points": 6,
                        "prompt": f"انطلاقاً مما درسته في مقطع ({topic or subject}):",
                        "sub_questions": [
                            "1. أجب عن السؤال المفاهيمي الأول بدقة.",
                            "2. علّل الظاهرة أو القاعدة المدروسة مع ذكر مثال.",
                            "3. طبّق المعارف المكتسبة على الحالة المقترحة.",
                        ],
                    },
                    {
                        "title": "الوضعية الثانية (06 نقاط)",
                        "points": 6,
                        "prompt": "تأمّل المعطيات الآتية ثم أنجز المطلوب:",
                        "sub_questions": [
                            "1. استخرج العناصر الأساسية من السند.",
                            "2. قارن بين المعطيين في جدول منظم.",
                        ],
                    },
                ],
            }
        ]
        part2_pts = 8

    exam: Dict[str, Any] = {
        "mode": "template_fallback",
        "header": {
            "exam_type": exam_type,
            "title": f"{exam_type} {term} في مادة {subject}",
            "subject": subject,
            "grade_year": grade_year,
            "term": term,
            "duration": duration,
            "academic_year": "2026 / 2027",
            "max_grade": 20,
        },
        "text_passage": "",
        "part1_sections": part1_sections,
        "part2_integration": {
            "title": f"الجزء الثاني: الوضعية الإدماجية ({part2_pts:02d} نقاط)",
            "points": part2_pts,
            "context": f"أثناء حوار علمي حول ({topic or subject})، اختلف زملاؤك في تفسير أبعاده ونتائجه، فطلبوا منك توضيحاً منهجياً مدعماً بالأدلة.",
            "supports": [
                "السند 01: معطيات ووثيقة مرتبطة بالمقطع البيداغوجي المدروس.",
                "السند 02: مقولة أو جدول إحصائي مساعد على التحليل والاستنتاج.",
            ],
            "instruction": "اعتماداً على مكتسباتك القبلية والسندات (01 و 02)، حرر فقرة منسجمة من 10 إلى 12 سطراً تعالج فيها الإشكالية المطروحة مع تقديم حلول أو استنتاجات واضحة.",
        },
        "correction_rows": [
            {
                "section": "الوضعية الأولى",
                "element": "تعريف المصطلحات بدقة مع ذكر العناصر الأساسية المطلوبة.",
                "partial_points": "01.5 × 2",
                "total_points": "03 ن",
            },
            {
                "section": "الوضعية الأولى",
                "element": "التعليل السليم والتمثيل الصحيح وفق ما ورد في المنهاج.",
                "partial_points": "01.5 × 2",
                "total_points": "03 ن",
            },
            {
                "section": "الوضعية الثانية",
                "element": "الاستخراج الدقيق للمعطيات وتصنيفها بشكل صحيح في الجدول.",
                "partial_points": "01.5 × 4",
                "total_points": "06 ن",
            },
        ],
        "integration_rubric": [
            {
                "criterion": "الملاءمة مع الوضعية",
                "indicators": [
                    "فهم التعليمة واحترام منصوصها (الحجم المطلوب).",
                    "تضمين الفقرة العناصر الأساسية المطلوبة في الموضوع.",
                ],
                "no_mastery": "00",
                "partial_mastery": "0.5 ن",
                "full_mastery": "01 ن",
                "partial_points": "0.5 ن",
                "total_points": "01 ن",
            },
            {
                "criterion": "استعمال أدوات ومفاهيم المادة",
                "indicators": [
                    "الاستعمال والتوظيف السليم لأدوات ومفاهيم المادة.",
                    "استثمار السندات المقترحة في المنتوج.",
                ],
                "no_mastery": "00",
                "partial_mastery": "01 ن",
                "full_mastery": "02 ن",
                "partial_points": "01 ن",
                "total_points": "02 ن",
            },
            {
                "criterion": "الانسجام والاتساق",
                "indicators": [
                    "المنهجية (مقدمة — عرض — خاتمة).",
                    "التسلسل والترتيب المنطقي للأفكار وتكاملها.",
                ],
                "no_mastery": "00",
                "partial_mastery": "0.25 ن",
                "full_mastery": "0.5 ن",
                "partial_points": "0.25 ن",
                "total_points": "0.5 ن",
            },
            {
                "criterion": "الإتقان والتمايز",
                "indicators": [
                    "المقروئية — الخط الواضح — تجنّب التشطيب — التميز والتفرد.",
                ],
                "no_mastery": "00",
                "partial_mastery": "0.25 ن",
                "full_mastery": "0.5 ن",
                "partial_points": "0.25 ن",
                "total_points": "0.5 ن",
            },
        ],
    }
    exam["rubric_plain_text"] = build_rubric_plain_text(exam)
    return exam


def build_rubric_plain_text(exam: Dict[str, Any]) -> str:
    hdr = exam.get("header", {})
    lines = [
        f"الإجابة النموذجية وسلّم التنقيط — {hdr.get('title', '')} ({hdr.get('grade_year', '')}) — السلم: {hdr.get('max_grade', 20)} نقطة",
        "",
    ]
    for r in exam.get("correction_rows", []):
        lines.append(f"• {r.get('section', '')} ({r.get('total_points', '')}): {r.get('element', '')} [{r.get('partial_points', '')}]")
    if exam.get("integration_rubric"):
        lines.append("")
        lines.append("شبكة تقويم الوضعية الإدماجية:")
        for cr in exam["integration_rubric"]:
            inds = " / ".join(cr.get("indicators", []))
            lines.append(f"• {cr.get('criterion', '')} ({cr.get('total_points', '')}): {inds}")
    return "\n".join(lines)


async def generate_bem_exam(
    subject: str,
    grade_year: str,
    exam_type: str = "اختبار",
    term: str = "الفصل الأول",
    topic: str = "",
    duration: str = "ساعة ونصف (01 سا و 30 د)",
    difficulty: str = "متوسط (مطابق للبيام)",
    extra_instructions: str = "",
    api_key_override: Optional[str] = None,
) -> Dict[str, Any]:
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    header_key = (api_key_override or "").strip()
    api_key = env_key or header_key

    if not api_key:
        return _build_fallback_bem_exam(subject, grade_year, exam_type, term, topic, duration)

    prompt = f"""أنت أستاذ مكون ومفتش في وزارة التربية الوطنية الجزائرية ومُعدّ مواضيع امتحان شهادة التعليم المتوسط (BEM — الديوان الوطني للامتحانات والمسابقات ONEC).
المطلوب: إعداد موضوع رسمي كامل مع الإجابة النموذجية وسلّم التنقيط الرسمي مطابق 100% لشكل وهيكل امتحانات شهادة التعليم المتوسط الجزائرية (آخر 7 سنوات 2019–2025).

المعطيات:
- نوع التقييم: {exam_type}
- الفصل: {term}
- المستوى: {grade_year}
- المادة: {subject}
- المقطع / المحاور المطلوبة: {topic or 'محاور الفصل المبرمجة في المنهاج الجزائري الرسمي'}
- المدة: {duration}
- مستوى الصعوبة: {difficulty}
- توجيهات إضافية من الأستاذ: {extra_instructions or 'لا يوجد'}

القواعد الصارمة لبناء الموضوع والتصحيح وفق ONEC (BEM):
1. المجموع الكلي للعلامات يساوي بدقة 20 نقطة.
2. احترام الهيكل الرسمي للمادة في شهادة التعليم المتوسط:
   - في التاريخ والجغرافيا: السنة الرابعة متوسط = التاريخ (13ن: جزء أول 9ن + وضعية إدماجية 4ن) + الجغرافيا (7ن: جزء أول 4ن + وضعية إدماجية 3ن)؛ والسنوات 1م–3م = التاريخ 10ن + الجغرافيا 10ن.
   - في اللغة العربية: نص أصيل + الجزء الأول (12ن: الوضعية الأولى للفهم 6ن + الوضعية الثانية للبناء اللغوي 6ن) + الجزء الثاني (08ن: الوضعية الإدماجية).
   - في الرياضيات / الفيزياء / علوم الطبيعة / التربية الإسلامية / المدنية / اللغات: الجزء الأول (12ن: تمارين/وضعيات) + الجزء الثاني (08ن: الوضعية الإدماجية بـ السياق + السندات + التعليمة).
3. الإجابة النموذجية وسلّم التنقيط يجب أن تكون مفصلة بجدول ONEC الرسمي (عناصر الإجابة | العلامة مجزأة | العلامة المجموع).
4. الوضعية الإدماجية يجب أن تُرفق بشبكة التقويم الرسمية ذات المعايير الأربعة: (الوجاهة/الملاءمة، الاستعمال السليم لأدوات المادة، الانسجام والتناسق، الإتقان والتميز) مع مؤشرات دقيقة وتنقيط مجزأ ومجموع.

أرجع النتيجة بصيغة JSON صالحة فقط بدون أي نص خارج JSON:
{{
  "header": {{
    "exam_type": "{exam_type}",
    "title": "{exam_type} {term} في مادة {subject}",
    "subject": "{subject}",
    "grade_year": "{grade_year}",
    "term": "{term}",
    "duration": "{duration}",
    "academic_year": "2026 / 2027",
    "max_grade": 20
  }},
  "text_passage": "نص الموضوع إذا كانت المادة لغوية (أو سلسلة فارغة لباقي المواد)",
  "part1_sections": [
    {{
      "section_title": "الجزء الأول (12 نقطة)",
      "section_points": 12,
      "items": [
        {{
          "title": "الوضعية الأولى (06 نقاط)",
          "points": 6,
          "prompt": "تمهيد أو معطيات الوضعية",
          "sub_questions": ["1. ...", "2. ..."]
        }}
      ]
    }}
  ],
  "part2_integration": {{
    "title": "الجزء الثاني: الوضعية الإدماجية (08 نقاط)",
    "points": 8,
    "context": "السياق الواقعي للوضعية...",
    "supports": ["السند 01: ...", "السند 02: ..."],
    "instruction": "التعليمة الواضحة والمحددة..."
  }},
  "correction_rows": [
    {{
      "section": "الوضعية الأولى",
      "element": "عناصر الإجابة النموذجية الدقيقة...",
      "partial_points": "01 × 2",
      "total_points": "02 ن"
    }}
  ],
  "integration_rubric": [
    {{
      "criterion": "الملاءمة مع الوضعية",
      "indicators": ["فهم التعليمة واحترام منصوصها", "معالجة صلب الإشكالية"],
      "no_mastery": "00",
      "partial_mastery": "0.5 ن",
      "full_mastery": "01 ن",
      "partial_points": "0.5 ن",
      "total_points": "01 ن"
    }},
    {{
      "criterion": "استعمال أدوات ومفاهيم المادة",
      "indicators": ["توظيف المصطلحات والمفاهيم بدقة", "استثمار السندات في المنتوج"],
      "no_mastery": "00",
      "partial_mastery": "01 ن",
      "full_mastery": "02 ن",
      "partial_points": "01 ن",
      "total_points": "02 ن"
    }},
    {{
      "criterion": "الانسجام والاتساق",
      "indicators": ["المنهجية (مقدمة - عرض - خاتمة)", "ترابط الأفكار وتسلسلها"],
      "no_mastery": "00",
      "partial_mastery": "0.25 ن",
      "full_mastery": "0.5 ن",
      "partial_points": "0.25 ن",
      "total_points": "0.5 ن"
    }},
    {{
      "criterion": "الإتقان والتمايز",
      "indicators": ["المقروئية - الخط الواضح - تجنب التشطيب - التميز"],
      "no_mastery": "00",
      "partial_mastery": "0.25 ن",
      "full_mastery": "0.5 ن",
      "partial_points": "0.25 ن",
      "total_points": "0.5 ن"
    }}
  ]
}}"""

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {
            "temperature": 0.4,
            "responseMimeType": "application/json",
        },
    }

    last_err = ""
    async with httpx.AsyncClient(timeout=90.0) as client:
        for model in GEMINI_MODELS:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
            try:
                resp = await client.post(url, json=payload)
                if resp.status_code in (404, 429, 500, 503):
                    last_err = f"{model}: {resp.status_code}"
                    continue
                if resp.status_code != 200:
                    last_err = f"{model}: {resp.status_code}"
                    continue
                data = resp.json()
                raw_text = data["candidates"][0]["content"]["parts"][0]["text"]
                parsed = _extract_json(raw_text)
                parsed["mode"] = "gemini_ai"
                parsed["rubric_plain_text"] = build_rubric_plain_text(parsed)
                return parsed
            except Exception as e:
                last_err = str(e)
                continue

    fb = _build_fallback_bem_exam(subject, grade_year, exam_type, term, topic, duration)
    fb["fallback_reason"] = last_err
    return fb


def _set_rtl(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    pPr.append(bidi)


def _shade_cell(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _add_bottom_border(paragraph, size="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="{size}" w:space="4" w:color="000000"/></w:pBdr>')
    pPr.append(pBdr)


def _set_table_rtl(table):
    tblPr = table._tbl.tblPr
    bidi = OxmlElement("w:bidiVisual")
    tblPr.append(bidi)


def _remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def export_bem_exam_docx(
    exam: Dict[str, Any],
    school_name: str = "",
    wilaya: str = "عين الدفلى",
    teacher_name: str = "الأستاذ محمد فتحة",
    include_correction: bool = True,
) -> bytes:
    """Exports an authentic monochrome official Algerian BEM (ONEC) Word (.docx) exam + model correction."""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)

    style = doc.styles["Normal"]
    style.font.name = "Traditional Arabic"
    style.font.size = Pt(13)

    hdr = exam.get("header", {})

    def add_ar_p(text: str, bold=False, size=13, align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=3, bottom_rule=False):
        p = doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = Pt(space_after)
        _set_rtl(p)
        if bottom_rule:
            _add_bottom_border(p)
        run = p.add_run(text)
        run.bold = bold
        run.font.name = "Traditional Arabic"
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor(0, 0, 0)
        return p

    # Official ONEC / BEM Header (exact monochrome 2-column layout with horizontal rules)
    add_ar_p("الجمهورية الجزائرية الديمقراطية الشعبية", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)

    htbl = doc.add_table(rows=2, cols=2)
    _set_table_rtl(htbl)
    _remove_table_borders(htbl)
    h_rows = [
        ("وزارة التربية الوطنية", f"مديرية التربية لولاية {wilaya or 'عين الدفلى'} — {school_name or 'المتوسطة'}"),
        (f"{hdr.get('exam_type', 'اختبار')} {hdr.get('term', 'الفصل الأول')} — {hdr.get('grade_year', '')}", f"السنة الدراسية: {hdr.get('academic_year', '2026 / 2027')}"),
    ]
    for r_i, (right_txt, left_txt) in enumerate(h_rows):
        pr = htbl.cell(r_i, 0).paragraphs[0]
        pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _set_rtl(pr)
        rr = pr.add_run(right_txt)
        rr.bold = True
        rr.font.name = "Traditional Arabic"
        rr.font.size = Pt(13)

        pl = htbl.cell(r_i, 1).paragraphs[0]
        pl.alignment = WD_ALIGN_PARAGRAPH.LEFT
        _set_rtl(pl)
        rl = pl.add_run(left_txt)
        rl.bold = True
        rl.font.name = "Traditional Arabic"
        rl.font.size = Pt(13)

    add_ar_p("", space_after=2, bottom_rule=True)

    stbl = doc.add_table(rows=1, cols=2)
    _set_table_rtl(stbl)
    _remove_table_borders(stbl)
    pr2 = stbl.cell(0, 0).paragraphs[0]
    pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_rtl(pr2)
    rr2 = pr2.add_run(f"{hdr.get('exam_type', 'اختبار')} في مادة: {hdr.get('subject', '')}")
    rr2.bold = True
    rr2.font.name = "Traditional Arabic"
    rr2.font.size = Pt(13.5)

    pl2 = stbl.cell(0, 1).paragraphs[0]
    pl2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _set_rtl(pl2)
    rl2 = pl2.add_run(f"المدة: {hdr.get('duration', '')}")
    rl2.bold = True
    rl2.font.name = "Traditional Arabic"
    rl2.font.size = Pt(13.5)

    add_ar_p("", space_after=6, bottom_rule=True)

    # Optional Reading Passage
    if exam.get("text_passage"):
        add_ar_p("السند (النص):", bold=True, size=13.5)
        add_ar_p(exam["text_passage"], size=13, space_after=6)

    # Part 1 Sections (exact clean monochrome BEM hierarchy)
    for sec in exam.get("part1_sections", []):
        add_ar_p(sec.get("section_title", ""), bold=True, size=14, space_after=3)
        for it in sec.get("items", []):
            add_ar_p(it.get("title", ""), bold=True, size=13.5, space_after=2)
            if it.get("prompt"):
                add_ar_p(it["prompt"], size=13, space_after=2)
            for sq in it.get("sub_questions", []):
                add_ar_p(f"   {sq}", size=13, space_after=2)

    # Part 2 Integration Situation (exact BEM format: Context + Supports + Instruction)
    p2 = exam.get("part2_integration")
    if p2:
        add_ar_p(p2.get("title", "الجزء الثاني: (08 ن)"), bold=True, size=14, space_after=2)
        add_ar_p("الوضعية الإدماجية:", bold=True, size=13.5, space_after=2)
        if p2.get("context"):
            add_ar_p(p2["context"], size=13, space_after=3)
        if p2.get("supports"):
            add_ar_p("السندات:", bold=True, size=13, space_after=2)
            for sup in p2.get("supports", []):
                add_ar_p(sup, size=12.5, space_after=2)
        if p2.get("instruction"):
            add_ar_p(f"التعليمة: {p2['instruction']}", bold=True, size=13, space_after=6)

    add_ar_p("", space_after=2, bottom_rule=True)
    add_ar_p(f"صفحة 1 من 1  |  الأستاذ: {teacher_name}", bold=True, size=11, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Page 2: Exact Official ONEC Model Answer & Grading Scale Table
    if include_correction:
        doc.add_page_break()
        add_ar_p(
            f"الإجابة النموذجية لموضوع {hdr.get('exam_type', 'اختبار')} {hdr.get('term', '')} — {hdr.get('grade_year', '')}",
            bold=True,
            size=14,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_after=4,
        )
        add_ar_p(
            f"{hdr.get('exam_type', 'اختبار')} مادة: {hdr.get('subject', '')}          المدة: {hdr.get('duration', '')}",
            bold=True,
            size=12.5,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            space_after=6,
        )

        rows = exam.get("correction_rows", [])
        if rows:
            tbl = doc.add_table(rows=len(rows) + 2, cols=3)
            _set_table_rtl(tbl)
            tbl.style = "Table Grid"
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            # 2-row ONEC header: عناصر الإجابة (rowspan 2) | العلامة (colspan 2 -> مجزأة | مجموع)
            tbl.cell(0, 0).merge(tbl.cell(1, 0))
            tbl.cell(0, 1).merge(tbl.cell(0, 2))
            for cell, txt in [
                (tbl.cell(0, 0), "عناصر الإجابة"),
                (tbl.cell(0, 1), "العلامة"),
                (tbl.cell(1, 1), "مجزأة"),
                (tbl.cell(1, 2), "مجموع"),
            ]:
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _set_rtl(p)
                r = p.add_run(txt)
                r.bold = True
                r.font.name = "Traditional Arabic"
                r.font.size = Pt(12.5)

            for r_i, row in enumerate(rows, start=2):
                vals = [
                    f"{row.get('section', '')}:\n{row.get('element', '')}",
                    str(row.get("partial_points", "")),
                    str(row.get("total_points", "")),
                ]
                for c_i, v in enumerate(vals):
                    cell = tbl.cell(r_i, c_i)
                    p = cell.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i == 0 else WD_ALIGN_PARAGRAPH.CENTER
                    _set_rtl(p)
                    r = p.add_run(v)
                    r.font.name = "Traditional Arabic"
                    r.font.size = Pt(12)
                    if c_i == 2:
                        r.bold = True

        # Exact 6-column ONEC Integration Situation Rubric (المعايير | المؤشرات | عدم التمكن | تمكن جزئي | تمكن كلي | المجموع)
        rubric = exam.get("integration_rubric", [])
        if rubric:
            doc.add_paragraph()
            add_ar_p("الجزء الثاني: الوضعية الإدماجية (شبكة التقويم الرسمية):", bold=True, size=13.5, space_after=4)
            rtbl = doc.add_table(rows=len(rubric) + 2, cols=6)
            _set_table_rtl(rtbl)
            rtbl.style = "Table Grid"
            rtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            rtbl.cell(0, 0).merge(rtbl.cell(1, 0))
            rtbl.cell(0, 1).merge(rtbl.cell(1, 1))
            rtbl.cell(0, 2).merge(rtbl.cell(0, 5))

            for cell, txt in [
                (rtbl.cell(0, 0), "المعايير"),
                (rtbl.cell(0, 1), "المؤشرات"),
                (rtbl.cell(0, 2), "توزيع العلامة"),
                (rtbl.cell(1, 2), "عدم التمكن"),
                (rtbl.cell(1, 3), "تمكن جزئي"),
                (rtbl.cell(1, 4), "تمكن كلي"),
                (rtbl.cell(1, 5), "المجموع"),
            ]:
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _set_rtl(p)
                r = p.add_run(txt)
                r.bold = True
                r.font.name = "Traditional Arabic"
                r.font.size = Pt(11.5)

            for r_i, cr in enumerate(rubric, start=2):
                vals = [
                    cr.get("criterion", ""),
                    "\n".join(f"- {ind}" for ind in cr.get("indicators", [])),
                    str(cr.get("no_mastery", "00")),
                    str(cr.get("partial_mastery", cr.get("partial_points", "0.5 ن"))),
                    str(cr.get("full_mastery", cr.get("total_points", "01 ن"))),
                    str(cr.get("total_points", "")),
                ]
                for c_i, v in enumerate(vals):
                    cell = rtbl.cell(r_i, c_i)
                    p = cell.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_i == 1 else WD_ALIGN_PARAGRAPH.CENTER
                    _set_rtl(p)
                    r = p.add_run(v)
                    r.font.name = "Traditional Arabic"
                    r.font.size = Pt(11.5)
                    if c_i in (0, 5):
                        r.bold = True

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
