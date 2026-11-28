import io
import json
import os
from typing import Any, Dict, List, Optional, Tuple
import httpx
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from ai_router import generate_text_json, has_any_ai_key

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


def _get_onec_subject_blueprint(subject: str, grade_year: str, exam_type: str) -> Tuple[str, int]:
    """
    Returns (detailed_arabic_onec_blueprint, max_grade) strictly modeled after
    official Algerian ONEC BEM 2019–2025 (and Primary / BAC) exam papers.
    """
    is_primary = "ابتدائي" in grade_year
    max_grade = 10 if is_primary else 20
    s = (subject or "").strip()
    is_4am = ("الرابعة متوسط" in grade_year) or ("BEM" in grade_year.upper())

    if is_primary:
        return (
            """هيكلة الطور الابتدائي (السلم الكلي 10 نقاط بدقة):
- الجزء الأول (06 نقاط): 3 تمارين متدرجة (التمرين الأول 02ن، التمرين الثاني 02ن، التمرين الثالث 02ن) بصياغة واضحة ومبسطة ومناسبة لعمر التلميذ.
- الجزء الثاني (04 نقاط): الوضعية الإدماجية (سياق من الحياة اليومية + سند قصير + تعليمة واضحة من 6 إلى 8 أسطر أو 3 أسئلة حسابية).""",
            10,
        )

    if "التاريخ" in s and "الجغرافيا" in s:
        if is_4am:
            return (
                """هيكلة امتحان شهادة التعليم المتوسط الرسمية (ONEC BEM 2019–2025) لمادة التاريخ والجغرافيا — السنة الرابعة متوسط (المجموع 20 نقطة = التاريخ 13ن + الجغرافيا 07ن):
⚠️ هام جداً: مادة التاريخ ومادة الجغرافيا تُقدَّمان كقسمين مستقلين تماماً في `part1_sections`، ولكل منهما جزؤه الأول ووضعيته الإدماجية المستقلة في حقل `integration` الخاص بالقسم (واجعل `part2_integration` = null):
1. القسم الأول في `part1_sections`: `أولاً: مادة التاريخ (13 نقطة)`:
   - الجزء الأول (09 نقاط) يتكون من 3 وضعيات حقيقية من المنهاج الجزائري (4م):
     * الوضعية الأولى (03 نقاط): مصطلحات تاريخية أو أحداث وتواريخ معلمية (مثال: معركة نافارين، بيان أول نوفمبر، هجومات الشمال القسنطيني، مؤتمر الصومام...) أو ترتيب أحداث على سلم زمني / تصنيف في جدول (`table`).
     * الوضعية الثانية (03 نقاط): دراسة وتقديم وثيقة تاريخية (رسالة بولينياك / نداء دي بورمون / بيان أول نوفمبر...) أو تعليل وتفسير تاريخي (أسباب الاحتلال الفرنسي، فشل المقاومات الشعبية، أسباب التحول للكفاح المسلح...).
     * الوضعية الثالثة (03 نقاط): تحليل مقارنة أو استنتاج تاريخي من جدول (`table`) أو سند تاريخي قصير.
   - الجزء الثاني (داخل حقل `integration` الخاص بقسم التاريخ): `الجزء الثاني: الوضعية الإدماجية في التاريخ (04 نقاط)` تتضمن:
     * `context`: سياق تاريخي واقعي محفّز (حوار/شريط وثائقي/مناسبة وطنية).
     * `supports`: سندين موثّقين بالمصدر (`السند 01: "..." (المصدر: ...)` و `السند 02: "..." (المصدر: ...)`).
     * `instruction`: تعليمة دقيقة: «اعتماداً على السندين ومكتسباتك القبلية، اكتب فقرة من 10 إلى 12 سطراً تبيّن فيها ...».
2. القسم الثاني في `part1_sections`: `ثانياً: مادة الجغرافيا (07 نقاط)`:
   - الجزء الأول (04 نقاط) يتكون من وضعيتين:
     * الوضعية الأولى (02 نقاط): شرح مصطلحين جغرافيين من المنهاج (التصحر، النزوح الريفي، المدى الحراري، الميزان التجاري، الكثافة السكانية، التضاريس...) أو تعليل ظاهرة جغرافية جزائرية.
     * الوضعية الثانية (02 نقاط): جدول إحصائي حقيقي للجزائر داخل حقل `table` (`headers` + `rows`) (مثل تطور السكان، أو الصادرات والواردات، أو إنتاج الحبوب) مع سؤال تمثيل بياني (أعمدة بيانية أو منحنى بمقياس رسم محدد مثل: 1سم ← ... و 1سم ← ...) + التعليق على الرسم/الجدول.
   - الجزء الثاني (داخل حقل `integration` الخاص بقسم الجغرافيا): `الجزء الثاني: الوضعية الإدماجية في الجغرافيا (03 نقاط)` تتضمن `context` + `supports` (سندين موثّقين) + `instruction` (فقرة من 08 إلى 10 أسطر).
3. في التصحيح: أدرج `integration_rubric` لشبكة تقويم الوضعية الإدماجية للتاريخ (مجموعها 04 نقاط)، وأدرج `secondary_integration_rubric` لشبكة تقويم الوضعية الإدماجية للجغرافيا (مجموعها 03 نقاط)!""",
                20,
            )
        return (
            """هيكلة اختبار التاريخ والجغرافيا للطور المتوسط (1م–3م) (المجموع 20 نقطة = التاريخ 10ن + الجغرافيا 10ن):
⚠️ قسّم الموضوع في `part1_sections` إلى قسمين مستقلين (واجعل `part2_integration` = null):
1. القسم الأول: `أولاً: مادة التاريخ (10 نقاط)` — الجزء الأول (06 نقاط: الوضعية الأولى 02ن + الوضعية الثانية 04ن مع جدول تصنيف أو وثيقة) + `integration` (الوضعية الإدماجية في التاريخ 04 نقاط: سياق + سند 01 + سند 02 + تعليمة من 8 إلى 10 أسطر).
2. القسم الثاني: `ثانياً: مادة الجغرافيا (10 نقاط)` — الجزء الأول (06 نقاط: الوضعية الأولى 02ن مصطلحات/تضاريس + الوضعية الثانية 04ن تتضمن جدولاً إحصائياً حقيقياً في `table` للتصنيف أو التمثيل) + `integration` (الوضعية الإدماجية في الجغرافيا 04 نقاط: سياق + سند 01 + سند 02 + تعليمة).
3. أدرج `integration_rubric` للتاريخ (04ن) و`secondary_integration_rubric` للجغرافيا (04ن).""",
            20,
        )

    if "العربية" in s:
        return (
            """هيكلة امتحان شهادة التعليم المتوسط الرسمية (ONEC BEM 2019–2025) لمادة اللغة العربية (20 نقطة — ساعتان):
- `text_passage`: نص أدبي/اجتماعي/وطني أصيل ومشكول (12 إلى 16 سطراً) مع ذكر اسم الكاتب والمصدر في نهايته، يتضمن مفردات مسطّرة وجملتين بين قوسين للإعراب.
- الجزء الأول (12 نقطة) في `part1_sections`:
  * الوضعية الأولى (06 نقاط — فهم النص): 1) صياغة فكرة عامة مناسبة للنص (01ن)، 2) سؤالان مباشرا الفهم من النص (02ن)، 3) شرح مفردتين من النص أو هات ضدّهما وتوظيف إحداهما في جملة (02ن)، 4) استخلاص قيمة تربوية/وطنية (01ن).
  * الوضعية الثانية (06 نقاط — قواعد اللغة والتذوق الأدبي): 1) إعراب مفردتين مسطّرتين إعراباً تاماً (01ن)، 2) بيان المحل الإعرابي لجملتين بين قوسين (01ن)، 3) استخراج صورة بيانية (تشبيه/استعارة/كناية) وشرحها (01.5ن)، 4) استخراج محسن بديعي وبيان نوعه وأثره (01ن)، 5) تحديد النمط الغالب على النص مع مؤشرين + مظهر من مظاهر الاتساق والانسجام (01.5ن).
- الجزء الثاني (`part2_integration` — 08 نقاط): الوضعية الإدماجية (السياق + السند: آية/حديث/حكمة + التعليمة: اكتب نصاً من 16 سطراً بنمط محدد موظفاً قواعد محددة).""",
            20,
        )

    if "الرياضيات" in s:
        return (
            """هيكلة امتحان شهادة التعليم المتوسط الرسمية (ONEC BEM 2019–2025) لمادة الرياضيات (20 نقطة — ساعتان):
- الجزء الأول (12 نقطة) في `part1_sections`: يتكون بدقة من **4 تمارين (03 نقاط لكل تمرين)**:
  * التمرين الأول (03 نقاط): القاسم المشترك الأكبر PGCD أو الجذور التربيعية والكتابة العلمية.
  * التمرين الثاني (03 نقاط): النشر والتبسيط، التحليل إلى جداء عاملين، وحل معادلة أو متراجحة وتمثيل حلولها.
  * التمرين الثالث (03 نقاط): الهندسة المستوية (نظرية طاليس وعكسها، فيثاغورس، النسب المثلثية sin/cos/tan).
  * التمرين الرابع (03 نقاط): المعلم المتعامد والمتجانس (إحداثيات نقط، حساب أطوال، الأشعة والانسحاب، أو الدوال الخطية والتآلفية).
- الجزء الثاني (`part2_integration` — 08 نقاط): المسألة (وضعية إدماجية واقعية: قطعة أرض / تسعيرتان / خزان، مقسّمة إلى جزأين مترابطين بأرقام مضبوطة وحل رياضي دقيق بدون أخطاء حسابية!).""",
            20,
        )

    if "الفيزيائية" in s:
        return (
            """هيكلة امتحان شهادة التعليم المتوسط الرسمية (ONEC BEM 2019–2025) للعلوم الفيزيائية والتكنولوجيا (20 نقطة):
- الجزء الأول (12 نقطة): التمرين الأول (06 نقاط — الظواهر الكهربائية أو المادة وتحولاتها، مع معادلات كيميائية موزونة) + التمرين الثاني (06 نقاط — الظواهر الميكانيكية: دافعة أرخميدس / توازن جسم صلب / الثقل، أو الظواهر الضوئية).
- الجزء الثاني (`part2_integration` — 08 نقاط): الوضعية الإدماجية (مشكلة أمن كهربائي منزلي أو ميكانيكي + سندات تقنية + 3 تعليمات متدرجة).""",
            20,
        )

    if "الطبيعة" in s:
        return (
            """هيكلة امتحان شهادة التعليم المتوسط الرسمية (ONEC BEM 2019–2025) لعلوم الطبيعة والحياة (20 نقطة):
- الجزء الأول (12 نقطة): التمرين الأول (06 نقاط — استرجاع منظم للمعارف في التغذية أو التنسيق الوظيفي أو المناعة أو الوراثة) + التمرين الثاني (06 نقاط — استدلال علمي يتضمن جدولاً تجريبياً حقيقياً في `table` للتحليل والتفسير).
- الجزء الثاني (`part2_integration` — 08 نقاط): الوضعية الإدماجية (حالة صحية/طبية واقعية + 3 سندات علمية موثّقة + 3 تعليمات: فسّر الأعراض، استنتج السبب، قدّم نصيحتين وقائيتين).""",
            20,
        )

    if "الإسلامية" in s or "المدنية" in s:
        return (
            f"""هيكلة امتحان شهادة التعليم المتوسط الرسمية (ONEC BEM 2019–2025) لمادة {s} (20 نقطة — ساعة واحدة):
- الجزء الأول (12 نقطة): الوضعية الأولى (06 نقاط — {'استظهار آية قرآنية أو حديث نبوي شريف مضبوط بالشكل التام + شرح مفردتين + إرشادين' if 'الإسلامية' in s else 'مفاهيم ومصطلحات مدنية + تحليل مؤسسة دستورية/اجتماعية'}) + الوضعية الثانية (06 نقاط — تصنيف في جدول `table` أو مقارنة أو استدلال).
- الجزء الثاني (`part2_integration` — 08 نقاط): الوضعية الإدماجية (السياق + السند الشرعي/الدستوري + التعليمة: فقرة من 10 إلى 12 سطراً).""",
            20,
        )

    if "الفرنسية" in s or "الإنجليزية" in s:
        lang = "الفرنسية (Français)" if "الفرنسية" in s else "الإنجليزية (English)"
        return (
            f"""هيكلة امتحان شهادة التعليم المتوسط الرسمية (ONEC BEM 2019–2025) لمادة {s} (20 نقطة — اكتب كامل الموضوع والتصحيح بلغة {lang}):
- `text_passage`: نص أصيل متماسك (15–18 سطراً) مع العنوان والمصدر.
- الجزء الأول (13 نقطة للفرنسية / 14 نقطة للإنجليزية): أسئلة الفهم + القواعد والمفردات (`Compréhension de l'écrit` / `Reading Comprehension & Mastery of Language`) مع جدول تصنيف في `table`.
- الجزء الثاني (`part2_integration` — 07 نقاط للفرنسية / 06 نقاط للإنجليزية): `Situation d'intégration / Written Expression`.""",
            20,
        )

    return (
        f"""هيكلة الاختبار الرسمي الجزائري (ONEC) لمادة {s} ({grade_year} — المجموع 20 نقطة):
- الجزء الأول (12 نقطة): وضعيتان أو 3 تمارين متدرجة وفق صنافة بلوم (معرفة ← فهم ← تطبيق ← تحليل)، مع إدراج جدول منظم (`table`) عند الحاجة.
- الجزء الثاني (`part2_integration` — 08 نقاط): الوضعية الإدماجية (سياق واقعي + سندين موثّقين + تعليمة محدّدة).""",
        20,
    )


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

    if not has_any_ai_key(api_key_override, vision_required=False):
        return _build_fallback_bem_exam(subject, grade_year, exam_type, term, topic, duration)

    blueprint, max_grade = _get_onec_subject_blueprint(subject, grade_year, exam_type)

    prompt = f"""أنت أستاذ مكون ومفتش مركزي في وزارة التربية الوطنية الجزائرية ومُعدّ مواضيع امتحان شهادة التعليم المتوسط (BEM — الديوان الوطني للامتحانات والمسابقات ONEC).
المطلوب: إعداد موضوع رسمي كامل **مطابق 100% شكلاً ومضموناً ومنهجيةً لمواضيع شهادة التعليم المتوسط الجزائرية في السبع سنوات الأخيرة (2019–2025)**، مع الإجابة النموذجية وسلّم التنقيط الرسمي المفصّل.

المعطيات:
- نوع التقييم: {exam_type}
- الفصل: {term}
- المستوى: {grade_year}
- المادة: {subject}
- المقطع / المحاور المطلوبة: {topic or 'محاور الفصل المبرمجة في المنهاج الجزائري الرسمي (وزارة التربية الوطنية)'}
- المدة: {duration}
- مستوى الصعوبة: {difficulty}
- توجيهات وتغذية راجعة إضافية من الأستاذ: {extra_instructions or 'لا يوجد'}

{blueprint}

شروط الجودة الصارمة (ممنوع الإخلال بها):
1. المجموع الكلي للعلامات يساوي بدقة **{max_grade} نقطة** (تحقق حسابياً من جمع نقاط كل الأجزاء والوضعيات).
2. استخدم الأفعال الإجرائية الرسمية للديوان الوطني للامتحانات والمسابقات (عرّف، حدّد، علّل، فسّر، صنّف في الجدول، مثّل بيانياً، استنتج، أبرز، حرر فقرة من ... أسطر).
3. عند الحاجة لجدول (جدول إحصائي في الجغرافيا، جدول تصنيف في التاريخ/المدنية/العلوم)، ضعه بصيغة منظمة داخل حقل `table` (`headers` و `rows`) وليس كنص مبعثر!
4. الإجابة النموذجية (`correction_rows`) يجب أن تكون مفصلة بدقة بـ `partial_points` (مثل `0.5 × 4` أو `01 × 3`) و `total_points` (مثل `02 ن` أو `03 ن`) مع إجابات علمية دقيقة وكاملة (وليست مختصرة أو عامة!).
5. شبكة تقويم الوضعية الإدماجية (`integration_rubric`، و`secondary_integration_rubric` لمادة الجغرافيا في حالة التاريخ والجغرافيا) تلتزم بالمعايير الأربعة الرسمية للديوان: الملاءمة مع الوضعية، الاستعمال السليم لأدوات المادة، الانسجام والتناسق، الإتقان والتميز.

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
    "max_grade": {max_grade}
  }},
  "text_passage": "نص الموضوع إذا كانت المادة لغوية (أو سلسلة فارغة لباقي المواد)",
  "part1_sections": [
    {{
      "section_title": "أولاً: مادة التاريخ (13 نقطة) — أو الجزء الأول (12 نقطة)",
      "section_points": 12,
      "items": [
        {{
          "title": "الوضعية الأولى (03 نقاط):",
          "points": 3,
          "prompt": "تمهيد أو معطيات الوضعية (أو وثيقة قصيرة)",
          "table": null,
          "sub_questions": ["1- ...", "2- ..."]
        }}
      ],
      "integration": null
    }}
  ],
  "part2_integration": {{
    "title": "الجزء الثاني: الوضعية الإدماجية (08 نقاط)",
    "points": 8,
    "context": "السياق الواقعي للوضعية...",
    "supports": ["السند 01: «...» (المصدر: ...)", "السند 02: «...» (المصدر: ...)"],
    "instruction": "اعتماداً على السندين ومكتسباتك القبلية، اكتب فقرة من 10 إلى 12 سطراً..."
  }},
  "correction_rows": [
    {{
      "section": "الوضعية الأولى",
      "element": "عناصر الإجابة النموذجية الكاملة والدقيقة...",
      "partial_points": "01 × 3",
      "total_points": "03 ن"
    }}
  ],
  "integration_rubric": [
    {{
      "criterion": "الملاءمة مع الوضعية",
      "indicators": ["الالتزام بالموضوع وبحجم الفقرة المطلوب", "الإجابة عن المطلوب في التعليمة"],
      "no_mastery": "00",
      "partial_mastery": "0.5 ن",
      "full_mastery": "01 ن",
      "partial_points": "0.5 ن",
      "total_points": "01 ن"
    }},
    {{
      "criterion": "استعمال أدوات ومفاهيم المادة",
      "indicators": ["توظيف المصطلحات والمفاهيم التاريخية/العلمية بدقة", "استثمار السندات المقدمة"],
      "no_mastery": "00",
      "partial_mastery": "01 ن",
      "full_mastery": "02 ن",
      "partial_points": "01 ن",
      "total_points": "02 ن"
    }},
    {{
      "criterion": "الانسجام والتناسق",
      "indicators": ["احترام المنهجية (مقدمة - عرض - خاتمة)", "تسلسل الأفكار وترابطها المنطقي"],
      "no_mastery": "00",
      "partial_mastery": "0.25 ن",
      "full_mastery": "0.5 ن",
      "partial_points": "0.25 ن",
      "total_points": "0.5 ن"
    }},
    {{
      "criterion": "الإتقان والتميز",
      "indicators": ["سلامة اللغة، نظافة الورقة، وضوح الخط"],
      "no_mastery": "00",
      "partial_mastery": "0.25 ن",
      "full_mastery": "0.5 ن",
      "partial_points": "0.25 ن",
      "total_points": "0.5 ن"
    }}
  ],
  "secondary_integration_rubric": []
}}"""

    last_err = ""
    try:
        parsed, provider_used = await generate_text_json(
            prompt, temperature=0.4, gemini_override=api_key, timeout=90.0
        )
        parsed["mode"] = "gemini_ai"
        parsed["ai_provider"] = provider_used
        parsed["rubric_plain_text"] = build_rubric_plain_text(parsed)
        return parsed
    except Exception as e:
        last_err = str(e)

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

    # Part 1 Sections (exact clean monochrome BEM hierarchy with real tables & per-section integration)
    for sec in exam.get("part1_sections", []):
        add_ar_p(sec.get("section_title", ""), bold=True, size=14.5, space_after=4, bottom_rule=True)
        for it in sec.get("items", []):
            add_ar_p(it.get("title", ""), bold=True, size=13.5, space_after=2)
            if it.get("prompt"):
                add_ar_p(it["prompt"], size=13, space_after=2)
            tbl_data = it.get("table")
            if isinstance(tbl_data, dict) and tbl_data.get("headers"):
                headers_t = tbl_data.get("headers") or []
                rows_t = tbl_data.get("rows") or []
                if headers_t:
                    q_tbl = doc.add_table(rows=len(rows_t) + 1, cols=len(headers_t))
                    _set_table_rtl(q_tbl)
                    q_tbl.style = "Table Grid"
                    q_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    for c_i, htxt in enumerate(headers_t):
                        cell = q_tbl.cell(0, c_i)
                        _shade_cell(cell, "E2E8F0")
                        p = cell.paragraphs[0]
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        _set_rtl(p)
                        r = p.add_run(str(htxt))
                        r.bold = True
                        r.font.name = "Traditional Arabic"
                        r.font.size = Pt(12)
                    for r_i, rvals in enumerate(rows_t, start=1):
                        for c_i in range(len(headers_t)):
                            val = rvals[c_i] if c_i < len(rvals) else ""
                            cell = q_tbl.cell(r_i, c_i)
                            p = cell.paragraphs[0]
                            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            _set_rtl(p)
                            r = p.add_run(str(val))
                            r.font.name = "Traditional Arabic"
                            r.font.size = Pt(12)
                    add_ar_p("", space_after=2)
            for sq in it.get("sub_questions", []):
                add_ar_p(f"   {sq}", size=13, space_after=2)
        sec_int = sec.get("integration")
        if isinstance(sec_int, dict) and (sec_int.get("context") or sec_int.get("instruction")):
            add_ar_p(sec_int.get("title", "الجزء الثاني: الوضعية الإدماجية"), bold=True, size=13.5, space_after=2)
            if sec_int.get("context"):
                add_ar_p(f"السياق: {sec_int['context']}", size=13, space_after=2)
            if sec_int.get("supports"):
                add_ar_p("السندات:", bold=True, size=13, space_after=1)
                for sup in sec_int.get("supports", []):
                    add_ar_p(f"   • {sup}", size=12.5, space_after=2)
            if sec_int.get("instruction"):
                add_ar_p(f"التعليمة: {sec_int['instruction']}", bold=True, size=13, space_after=5)

    # Part 2 Integration Situation (for single-subject exams)
    p2 = exam.get("part2_integration")
    if isinstance(p2, dict) and (p2.get("context") or p2.get("instruction")):
        add_ar_p(p2.get("title", "الجزء الثاني: (08 ن)"), bold=True, size=14, space_after=2, bottom_rule=True)
        add_ar_p("الوضعية الإدماجية:", bold=True, size=13.5, space_after=2)
        if p2.get("context"):
            add_ar_p(f"السياق: {p2['context']}", size=13, space_after=3)
        if p2.get("supports"):
            add_ar_p("السندات:", bold=True, size=13, space_after=2)
            for sup in p2.get("supports", []):
                add_ar_p(f"   • {sup}", size=12.5, space_after=2)
        if p2.get("instruction"):
            add_ar_p(f"التعليمة: {p2['instruction']}", bold=True, size=13, space_after=6)

    add_ar_p("", space_after=2, bottom_rule=True)
    add_ar_p(f"انتهى — بالتوفيق للجميع   |   صفحة 1 من 1   |   الأستاذ: {teacher_name}", bold=True, size=11.5, align=WD_ALIGN_PARAGRAPH.CENTER)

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
