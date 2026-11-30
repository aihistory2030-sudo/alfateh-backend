import json
import os
from typing import Any, Dict, List, Optional
import httpx
from ai_router import generate_text_json, has_any_ai_key

GEMINI_MODELS = [
    "gemini-flash-latest",
    "gemini-3-flash-preview",
    "gemini-3.1-flash-lite",
    "gemini-flash-lite-latest",
]

LEVEL_LABELS = {
    "primary": "الطور الابتدائي",
    "middle": "الطور المتوسط",
    "high": "الطور الثانوي",
}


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


def _build_fallback_strategies(
    education_level: str,
    grade_year: str,
    subject: str,
    lesson_element: str,
    target_product: str,
    duration_minutes: int,
) -> Dict[str, Any]:
    el = lesson_element or "العنصر المستهدف من الدرس"
    prod = target_product or "المنتج التعليمي المطلوب"

    if education_level == "primary":
        strategies = [
            {
                "name": "استراتيجية فكّر — زاوج — شارك (Think-Pair-Share)",
                "category": "تعاونية سريعة",
                "why_suitable": "مناسبة جداً لتلاميذ الابتدائي لأنها تمنح كل تلميذ فرصة التفكير الهادئ ثم التعاون مع زميله دون خجل.",
                "duration": f"{min(15, duration_minutes)} دقيقة",
                "group_size": "ثنائيات (تلميذان في الطاولة)",
                "materials_needed": ["بطاقات ملونة", "ألواح أو أوراق بيضاء", "أقلام تلوين"],
                "implementation_steps": [
                    f"يعرض الأستاذ عنصر الدرس ({el}) بصيغة سؤال مبسط على السبورة.",
                    "يفكر كل تلميذ بمفرده لمدة دقيقتين ويدوّن فكرته على اللوحة.",
                    f"يناقش زميله في الطاولة لدمج الأفكار وإنتاج ({prod}).",
                    "تعرض بعض الثنائيات منتجها أمام القسم مع تشجيع الأستاذ.",
                ],
                "concrete_example": f"يسأل الأستاذ حول ({el})، يكتب التلميذ الأول فكرة والثاني يضيف مثالاً، ثم يقدمان معاً ({prod}) على بطاقة ملونة.",
                "teacher_tips": "استعمل مؤقتاً بصرياً وشجّع التلاميذ الخجولين بعبارات تحفيزية.",
                "printable_cards": [
                    {"badge": "مرحلة 1: فكّر", "title": "تفكير فردي (2 د)", "content": f"اقرأ عنصر الدرس: «{el}» وفكّر في إجابتك الخاصة.", "color": "#1e3a8a"},
                    {"badge": "مرحلة 2: زاوج", "title": "ناقش زميلك (4 د)", "content": f"تعاون مع زميلك لإنجاز المنتج: «{prod}».", "color": "#0f766e"},
                    {"badge": "مرحلة 3: شارك", "title": "عرض القسم (4 د)", "content": "ارفع بطاقتك واعرض عملكما بوضوح أمام زملائك!", "color": "#b45309"},
                ],
            },
            {
                "name": "استراتيجية قطار المفاهيم",
                "category": "بصرية وحركية",
                "why_suitable": "تحوّل عنصر الدرس إلى عربات مرئية ممتعة تساعد تلميذ الابتدائي على الترتيب والتذكر.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج من 4 تلاميذ",
                "materials_needed": ["ملصقات على شكل عربات قطار", "مقص ولصاق", "ورق مقوى"],
                "implementation_steps": [
                    "يوزّع الأستاذ عربات القطار الورقية على كل فوج.",
                    f"يكتب التلاميذ في القاطرة عنوان العنصر: ({el}).",
                    f"يملاؤون كل عربة بجزء من ({prod}) بالتعاون.",
                    "تُعلّق القطارات على جدار القسم للمقارنة والتصحيح.",
                ],
                "concrete_example": f"القاطرة تحمل «{el}» والعربات تحمل العناصر الفرعية المرتبة للوصول إلى ({prod}).",
                "teacher_tips": "اطبع الملصقات على ورق ملون لزيادة الحماس البصري لدى التلاميذ.",
                "printable_cards": [
                    {"badge": "القاطرة", "title": el, "content": "اكتب هنا الفكرة الرئيسية للدرس.", "color": "#0c1c3d"},
                    {"badge": "العربة 1", "title": "المعلومة الأولى", "content": f"أول جزء من: {prod}", "color": "#1d4ed8"},
                    {"badge": "العربة 2", "title": "المعلومة الثانية", "content": "الجزء الثاني مع مثال بسيط.", "color": "#059669"},
                ],
            },
            {
                "name": "استراتيجية بطاقات المروحة (Fan-N-Pick)",
                "category": "لعبية وتفاعلية",
                "why_suitable": "تنمّي روح اللعب والتنافس الإيجابي وتجعل كل تلميذ يأخذ دوراً واضحاً داخل الفوج.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج من 4 تلاميذ",
                "materials_needed": ["بطاقات أسئلة مطبوعة", "ورقة إنجاز المنتج"],
                "implementation_steps": [
                    "التلميذ 1 يمسك البطاقات على شكل مروحة ويقول: اختر بطاقة.",
                    "التلميذ 2 يسحب بطاقة ويقرأ السؤال المرتبط بعنصر الدرس.",
                    "التلميذ 3 يجيب ويكتب الجزء الخاص به في المنتج.",
                    "التلميذ 4 يشجّع أو يصوّب ثم تتبادل الأدوار.",
                ],
                "concrete_example": f"تتضمن البطاقات 4 أسئلة متدرجة حول ({el})، وبجمع إجاباتها يكتمل ({prod}).",
                "teacher_tips": "احرص على تدوير الأدوار بعد كل بطاقة لضمان مشاركة الجميع.",
                "printable_cards": [
                    {"badge": "الدور 1", "title": "حامل المروحة", "content": "اعرض البطاقات على زميلك لاختيار واحدة.", "color": "#7c3aed"},
                    {"badge": "الدور 2", "title": "القارئ", "content": f"اقرأ السؤال الخاص بـ «{el}» بصوت واضح.", "color": "#0369a1"},
                    {"badge": "الدور 3", "title": "المجيب والكاتب", "content": f"أجب وسجّل في منتج الفوج: «{prod}».", "color": "#b45309"},
                ],
            },
            {
                "name": "استراتيجية ساعي البريد",
                "category": "حركية مشوّقة",
                "why_suitable": "تكسر الملل وتنشّط حركة التلاميذ في الطور الابتدائي مع تثبيت المعلومات.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج من 4 تلاميذ",
                "materials_needed": ["أظرفة بريدية", "بطاقات المهام المطبوعة"],
                "implementation_steps": [
                    f"يضع الأستاذ مهمة ({el}) داخل أظرفة مغلقة.",
                    "يمر «ساعي البريد» ليوزّع ظرفاً على كل فوج.",
                    f"يفتح الفوج الظرف ويتعاون لإعداد ({prod}).",
                    "يُعاد الظرف إلى صندوق البريد وتُعرض أفضل الرسائل.",
                ],
                "concrete_example": f"رسالة البريد تطلب من الفوج إنجاز ({prod}) حول ({el}) في 8 دقائق.",
                "teacher_tips": "اختر تلميذاً نشيطاً لدور ساعي البريد في كل حصة لتحفيز الانضباط.",
                "printable_cards": [
                    {"badge": "ملصق الظرف", "title": "بريد الفوج السريع ✉️", "content": f"المهمة السرية: {el}", "color": "#be123c"},
                    {"badge": "بطاقة الرد", "title": "المنتج المطلوب", "content": prod, "color": "#0c1c3d"},
                ],
            },
            {
                "name": "استراتيجية أعواد المثلجات والتقويم الفوري",
                "category": "مشاركة عادلة",
                "why_suitable": "تضمن العدالة في اختيار التلاميذ وتُبقي كامل القسم في حالة انتباه واستعداد.",
                "duration": "10 دقائق",
                "group_size": "عمل فردي ثم جماعي",
                "materials_needed": ["أعواد خشبية بأسماء التلاميذ", "كأس ورقي", "بطاقة ملخص"],
                "implementation_steps": [
                    f"يشرح الأستاذ المطلوب في ({el}) ويمهل الجميع للتفكير.",
                    "يسحب الأستاذ عوداً عشوائياً ليشارك صاحبه في بناء جزء من المنتج على السبورة.",
                    f"يتكامل عمل التلاميذ المختارين حتى يظهر ({prod}) كاملاً.",
                ],
                "concrete_example": f"كل تلميذ يُسحب اسمه يضيف سطراً أو فكرة لإكمال ({prod}) حول ({el}).",
                "teacher_tips": "أعد العود بعد السحب أو ضعه في كأس «المشاركين» حتى يشارك الجميع بالتساوي.",
                "printable_cards": [
                    {"badge": "ملصق الكأس", "title": "أبطال المشاركة ⭐", "content": f"نشاط: {el}", "color": "#d97706"},
                    {"badge": "بطاقة التلميذ", "title": "إسهامي في المنتج", "content": f"أضفت إلى «{prod}» الفكرة التالية...", "color": "#047857"},
                ],
            },
        ]
    elif education_level == "high":
        strategies = [
            {
                "name": "استراتيجية حوض السمك (Fishbowl Discussion)",
                "category": "حوار وتفكير ناقد",
                "why_suitable": "مناسبة جداً لمستوى الثانوي لأنها تعزّز الحجاج العلمي، الإنصات النقدي، وبناء المعرفة الجماعية.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "حلقة داخلية (5 تلاميذ) + حلقة خارجية ملاحظة",
                "materials_needed": ["بطاقات الملاحظة النقدية", "ملصق محاور النقاش"],
                "implementation_steps": [
                    f"يجلس 5 تلاميذ في الحلقة الداخلية لمناقشة إشكالية ({el}).",
                    "تراقب الحلقة الخارجية وتدوّن الحجج والثغرات على بطاقات الملاحظة.",
                    "يتم تبديل المقاعد لتطوير النقاش وتصويب الأفكار.",
                    f"يُصاغ في الختام ({prod}) بشكل علمي محكم.",
                ],
                "concrete_example": f"تناقش الحلقة الداخلية أبعاد ({el}) بالأدلة، بينما توثّق الحلقة الخارجية العناصر الأساسية لصياغة ({prod}).",
                "teacher_tips": "حدّد قواعد النقاش الأكاديمي بوضوح (الاستدلال، احترام الدور، عدم المقاطعة).",
                "printable_cards": [
                    {"badge": "الحلقة الداخلية", "title": "محور النقاش العلمي", "content": f"الإشكالية: {el}", "color": "#0c1c3d"},
                    {"badge": "الحلقة الخارجية", "title": "شبكة الملاحظة والتقويم", "content": f"سجّل أقوى 3 حجج لإدراجها في: {prod}", "color": "#7c3aed"},
                ],
            },
            {
                "name": "استراتيجية جيكسو الخبراء (Jigsaw)",
                "category": "تعاونية متقدمة",
                "why_suitable": "تُعمّق الفهم في الدروس المركّبة بالثانوي عبر تقسيم العنصر إلى مهام تخصصية يتبادلها الخبراء.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج أم (4 تلاميذ) + أفواج خبراء",
                "materials_needed": ["بطاقات المهام التخصصية", "ورقة تجميع المنتج النهائي"],
                "implementation_steps": [
                    f"يُقسّم عنصر ({el}) إلى 4 محاور فرعية داخل كل فوج أم.",
                    "يجتمع أصحاب المحور نفسه في «فوج الخبراء» للتعمق فيه (6 دقائق).",
                    "يعود كل خبير إلى فوجه الأم ليشرح محوره لزملائه.",
                    f"يدمج الفوج كل المحاور لإنتاج ({prod}) بصيغة متكاملة.",
                ],
                "concrete_example": f"خبير التعريف، خبير التحليل، خبير الأمثلة، وخبير الاستنتاج يتكاملون لإخراج ({prod}).",
                "teacher_tips": "زوّد كل فوج خبراء بسند قصير أو أسئلة موجهة لتفادي التشتت.",
                "printable_cards": [
                    {"badge": "بطاقة الخبير 1", "title": "التحليل والمفاهيم", "content": f"تعمّق في الجانب المفاهيمي لـ: {el}", "color": "#1e3a8a"},
                    {"badge": "بطاقة الخبير 2", "title": "الأدلة والتطبيق", "content": f"استخرج الأدلة والأمثلة لدعم: {prod}", "color": "#0f766e"},
                    {"badge": "الفوج الأم", "title": "ورقة الدمج النهائي", "content": f"المنتج المتكامل: {prod}", "color": "#92400e"},
                ],
            },
            {
                "name": "استراتيجية المناظرة الموجهة (Structured Debate)",
                "category": "حجاجية ونقدية",
                "why_suitable": "تنمّي مهارة البرهنة والتحليل النقدي المطلوبة في البكالوريا.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "فريقان متقابلان + لجنة تحكيم",
                "materials_needed": ["بطاقات الحجج", "شبكة تحكيم"],
                "implementation_steps": [
                    f"تُطرح زاويتان أو فرضيتان حول ({el}).",
                    "يجهّز كل فريق 3 حجج علمية مدعّمة.",
                    "يُجري الفريقان جولة عرض وردّ منظمة أمام لجنة التحكيم.",
                    f"تُحوَّل خلاصة المناظرة إلى ({prod}).",
                ],
                "concrete_example": f"فريق يدافع عن فرضية وفريق يناقش البدائل حول ({el})، ثم يُكتب ({prod}) كتركيب متوازن.",
                "teacher_tips": "أشرك التلاميذ في وضع معايير التحكيم (قوة الحجة، الدقة العلمية، وضوح العرض).",
                "printable_cards": [
                    {"badge": "الفريق أ", "title": "بطاقة الحجج المؤيدة", "content": f"الأدلة العلمية حول: {el}", "color": "#1d4ed8"},
                    {"badge": "الفريق ب", "title": "بطاقة النقد والبدائل", "content": "الاعتراضات والأسئلة النقدية...", "color": "#be123c"},
                    {"badge": "التحكيم", "title": "خلاصة المنتج النهائي", "content": prod, "color": "#0c1c3d"},
                ],
            },
            {
                "name": "استراتيجية الخرائط المفاهيمية التنافسية",
                "category": "بصرية تحليلية",
                "why_suitable": "تساعد تلميذ الثانوي على ربط المفاهيم المجردة بعلاقات سببية ومنهجية واضحة.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج من 3–4 تلاميذ",
                "materials_needed": ["أوراق A3", "أقلام لبدية ملونة", "بطاقة المصطلحات المفتاحية"],
                "implementation_steps": [
                    f"يقدّم الأستاذ قائمة المفاهيم المفتاحية المرتبطة بـ ({el}).",
                    f"يبني كل فوج خريطة مفاهيمية بأسهم وروابط دقيقة لتحقيق ({prod}).",
                    "تُقارَن الخرائط وتُصوَّب الروابط الخاطئة جماعياً.",
                ],
                "concrete_example": f"تتفرع من ({el}) الفروع الرئيسية والروابط السببية لتشكيل ({prod}) بصري قابل للمراجعة.",
                "teacher_tips": "ركّز على صحة «كلمات الربط» فوق الأسهم وليس فقط تجميل الشكل.",
                "printable_cards": [
                    {"badge": "المفهوم المركزي", "title": el, "content": "ارسم التفرعات مع كتابة كلمة ربط دقيقة على كل سهم.", "color": "#0c1c3d"},
                    {"badge": "معيار التقييم", "title": "شروط جودة الخريطة", "content": f"شمولية الأفكار + دقة الروابط + وضوح ({prod}).", "color": "#047857"},
                ],
            },
            {
                "name": "استراتيجية التدريس التبادلي (Reciprocal Teaching)",
                "category": "ما وراء المعرفة",
                "why_suitable": "تدرّب تلاميذ الثانوي على الفهم العميق للنصوص والوثائق عبر 4 مهارات: التلخيص، التساؤل، التوضيح، والتنبؤ.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج رباعية",
                "materials_needed": ["بطاقات الأدوار الأربعة", "السند أو نص الدرس"],
                "implementation_steps": [
                    "يقرأ الفوج السند المرتبط بعنصر الدرس قراءة متأنية.",
                    "يقود كل تلميذ مهمته: الملخّص، السائل، الموضّح، والمتنبّئ.",
                    f"يدوّن الفوج الخلاصة الموحدة في صورة ({prod}).",
                ],
                "concrete_example": f"يطبق الفوج الأدوار الأربعة على ({el}) لإنتاج ({prod}) متقن ومراجع ذاتياً.",
                "teacher_tips": "اطبع بطاقات الأدوار وغلّفها حرارياً لإعادة استعمالها طوال السنة.",
                "printable_cards": [
                    {"badge": "الدور 1", "title": "الملخّص", "content": f"لخّص جوهر «{el}» في 3 أفكار مركزة.", "color": "#1e3a8a"},
                    {"badge": "الدور 2", "title": "السائل الناقد", "content": "اطرح سؤالين عميقين قد يردان في الاختبار.", "color": "#be123c"},
                    {"badge": "الدور 3", "title": "الموضّح والرابط", "content": f"اشرح المصطلحات الصعبة وساهم في: {prod}", "color": "#0f766e"},
                ],
            },
        ]
    else:
        # Middle School (الطور المتوسط)
        strategies = [
            {
                "name": "استراتيجية الرؤوس المرقمة معاً (Numbered Heads Together)",
                "category": "تعاونية منظمة",
                "why_suitable": "مثالية لتلاميذ التعليم المتوسط لأنها تضبط الانضباط داخل الفوج وتلزم كل تلميذ بفهم المنتج قبل عرضه.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج من 4 تلاميذ (مرقمين من 1 إلى 4)",
                "materials_needed": ["بطاقات أرقام 1–4", "ورقة عمل الفوج", "أقلام ملونة"],
                "implementation_steps": [
                    "يُرقّم الأستاذ أفراد كل فوج من 1 إلى 4.",
                    f"يطرح المهمة المرتبطة بـ ({el}) ويوضح شكل ({prod}).",
                    "«تتقارب الرؤوس» للتشاور وإنجاز المنتج مع التأكد من فهم جميع الأعضاء.",
                    "ينادي الأستاذ رقماً عشوائياً (مثلاً: الرقم 3) ليعرض عمل فوجه أمام القسم.",
                ],
                "concrete_example": f"يتعاون الفوج حول ({el}) لصياغة ({prod})، ثم يشرح صاحب الرقم المختار النتيجة باسم الفوج.",
                "teacher_tips": "تجنّب إعلان الرقم المختار إلا بعد انتهاء وقت التشاور لضمان اندماج الجميع.",
                "printable_cards": [
                    {"badge": "ملصق الفوج", "title": "الرؤوس المرقمة (1-2-3-4)", "content": f"المهمة: {el} | المنتج: {prod}", "color": "#0c1c3d"},
                    {"badge": "بطاقة التحدي", "title": "شرط النجاح", "content": "يجب أن يكون كل فرد قادراً على شرح المنتج عند النداء على رقمه!", "color": "#b45309"},
                    {"badge": "بطاقة العرض", "title": "خلاصة الفوج", "content": f"أنجزنا حول «{el}» ما يلي...", "color": "#0f766e"},
                ],
            },
            {
                "name": "استراتيجية المعرض الجوّال (Gallery Walk)",
                "category": "حركية وتقويم أقران",
                "why_suitable": "تمنح تلميذ المتوسط نشاطاً منظماً يجمع بين الإنتاج الجماعي وتقويم أعمال الزملاء.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج من 4–5 تلاميذ",
                "materials_needed": ["أوراق كبيرة A3", "ملصقات الملاحظات (Sticky Notes)", "شريط لاصق"],
                "implementation_steps": [
                    f"ينجز كل فوج ({prod}) حول ({el}) على ورقة كبيرة ويعلّقها على الجدار.",
                    "تتجول الأفواج بنظام (دقيقتان لكل محطة) لقراءة أعمال الزملاء.",
                    "يضع كل فوج ملصق «نجمة إيجابية ⭐» أو «اقتراح تحسين ✏️» على كل عمل.",
                    "يعود كل فوج للوحه ويحسّن منتجه بناءً على الملاحظات.",
                ],
                "concrete_example": f"تُعلّق منتجات الأفواج حول ({el}) كمعرض صفي، ويتم اختيار أفضل ({prod}) بتصويت معلّل.",
                "teacher_tips": "حدّد اتجاه حركة الأفواج بعقارب الساعة لتفادي الفوضى.",
                "printable_cards": [
                    {"badge": "ملصق المحطة", "title": f"محطة عرض: {el}", "content": f"المنتج المعروض: {prod}", "color": "#1e3a8a"},
                    {"badge": "بطاقة الزائر ⭐", "title": "نقطة قوة أعجبتني", "content": "أعجبني في هذا العمل...", "color": "#059669"},
                    {"badge": "بطاقة التحسين ✏️", "title": "اقتراح للتطوير", "content": "أقترح إضافة أو توضيح...", "color": "#d97706"},
                ],
            },
            {
                "name": "استراتيجية جدول التعلّم (K-W-L)",
                "category": "معرفية بنائية",
                "why_suitable": "تربط مكتسبات تلميذ المتوسط القبلية بالمعلومة الجديدة وتجعله يقيس تعلّمه بنفسه.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "فردي ثم ثنائي",
                "materials_needed": ["بطاقة جدول KWL مطبوعة"],
                "implementation_steps": [
                    f"العمود 1 (ماذا أعرف؟): يكتب التلميذ معارفه السابقة حول ({el}).",
                    "العمود 2 (ماذا أريد أن أعرف؟): يطرح سؤالين يثيران فضوله.",
                    f"بعد دراسة السند، يملأ العمود 3 (ماذا تعلمت؟) ليُشكّل ({prod}).",
                ],
                "concrete_example": f"يمتلئ العمود الثالث بخلاصة دقيقة عن ({el}) تُستخدم مباشرة في بناء ({prod}).",
                "teacher_tips": "استثمر أسئلة العمود الثاني لتوجيه شرحك للدرس.",
                "printable_cards": [
                    {"badge": "العمود 1 (K)", "title": "ماذا أعرف مسبقاً؟", "content": f"مكتسباتي حول: {el}", "color": "#0c1c3d"},
                    {"badge": "العمود 2 (W)", "title": "ماذا أريد أن أعرف؟", "content": "أسئلتي حول هذا العنصر...", "color": "#1d4ed8"},
                    {"badge": "العمود 3 (L)", "title": "ماذا تعلّمت؟ (المنتج)", "content": prod, "color": "#047857"},
                ],
            },
            {
                "name": "استراتيجية جيكسو الخبراء المبسّطة (Jigsaw)",
                "category": "تعاونية متكاملة",
                "why_suitable": "تحوّل كل تلميذ في المتوسط إلى «أستاذ صغير» مسؤول عن جزء من الدرس أمام زملائه.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج رباعية",
                "materials_needed": ["بطاقات المهام الفرعية", "ورقة تجميع المنتج"],
                "implementation_steps": [
                    f"تُوزّع أجزاء ({el}) على 4 بطاقات داخل الفوج.",
                    "يجتمع المتشابهون في المهمة ليتقنوا جزءهم في 5 دقائق.",
                    f"يعودون لأفواجهم الأم لتركيب ({prod}) كاملاً.",
                ],
                "concrete_example": f"كل تلميذ يتقن جانباً من ({el}) ثم ينقله لفوجه ليكتمل ({prod}).",
                "teacher_tips": "تأكّد من وضوح المهمة لكل بطاقة ومرّ بين أفواج الخبراء للتوجيه.",
                "printable_cards": [
                    {"badge": "بطاقة خبير أ", "title": "المهمة الأولى", "content": f"استخرج الفكرة الأولى من: {el}", "color": "#7c3aed"},
                    {"badge": "بطاقة خبير ب", "title": "المهمة الثانية", "content": "استخرج الأمثلة والأدلة الداعمة.", "color": "#0369a1"},
                    {"badge": "بطاقة التجميع", "title": "المنتج الموحّد", "content": prod, "color": "#92400e"},
                ],
            },
            {
                "name": "استراتيجية قبعات التفكير الست (المختصرة في 4 قبعات)",
                "category": "تفكير ناقد وإبداعي",
                "why_suitable": "تعلّم تلميذ المتوسط النظر إلى الموضوع من زوايا متعددة: الحقائق، المشاعر، الإيجابيات، والإبداع.",
                "duration": f"{duration_minutes} دقيقة",
                "group_size": "أفواج من 4 تلاميذ",
                "materials_needed": ["ملصقات القبعات الملونة المطبوعة"],
                "implementation_steps": [
                    "يرتدي أو يختار كل تلميذ بطاقة قبعة لونية.",
                    f"البيضاء (الحقائق)، الصفراء (الإيجابيات)، السوداء (التحديات)، الخضراء (الحلول الإبداعية) حول ({el}).",
                    f"تُجمع زوايا النظر الأربع لصياغة ({prod}) شامل ومقنع.",
                ],
                "concrete_example": f"يعالج الفوج ({el}) عبر 4 قبعات متكاملة ليخرج بـ ({prod}) غني بالأفكار.",
                "teacher_tips": "اطبع ملصقات القبعات بألوانها المميزة لتثبيتها على الطاولات.",
                "printable_cards": [
                    {"badge": "القبعة البيضاء", "title": "الحقائق والمعطيات", "content": f"ما المعلومات الأكيدة في «{el}»؟", "color": "#475569"},
                    {"badge": "القبعة الصفراء", "title": "الإيجابيات والفوائد", "content": "ما الجوانب الإيجابية والنتائج الحسنة؟", "color": "#ca8a04"},
                    {"badge": "القبعة الخضراء", "title": "الأفكار الإبداعية", "content": f"كيف نطوّر أو نعرض «{prod}» بابتكار؟", "color": "#15803d"},
                ],
            },
        ]

    return {
        "mode": "template_fallback",
        "meta": {
            "education_level": education_level,
            "level_label": LEVEL_LABELS.get(education_level, "الطور المتوسط"),
            "grade_year": grade_year,
            "subject": subject,
            "lesson_element": el,
            "target_product": prod,
            "duration_minutes": duration_minutes,
        },
        "strategies": [
            {
                **st,
                "scrambled_strips": st.get("scrambled_strips") or [
                    {"text": el, "hint": "العنوان الرئيسي", "color": "#0c1c3d"},
                    {"text": "المفهوم الأساسي الأول", "hint": "رتّب على السبورة", "color": "#1d4ed8"},
                    {"text": "المثال التطبيقي", "hint": "بطاقة مبعثرة", "color": "#b45309"},
                    {"text": "السبب / العنصر الرابط", "hint": "بطاقة مبعثرة", "color": "#047857"},
                    {"text": "النتيجة والاستنتاج", "hint": "بطاقة مبعثرة", "color": "#be123c"},
                    {"text": prod, "hint": "المنتج النهائي", "color": "#6d28d9"},
                ],
            }
            for st in strategies
        ],
    }


async def generate_active_learning_strategies(
    education_level: str,
    grade_year: str,
    subject: str,
    lesson_element: str,
    target_product: str,
    duration_minutes: int = 15,
    api_key_override: Optional[str] = None,
) -> Dict[str, Any]:
    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    header_key = (api_key_override or "").strip()
    api_key = env_key or header_key

    if not has_any_ai_key(api_key_override, vision_required=False):
        return _build_fallback_strategies(
            education_level, grade_year, subject, lesson_element, target_product, duration_minutes
        )

    level_label = LEVEL_LABELS.get(education_level, "الطور المتوسط")
    prompt = f"""أنت خبير بيداغوجي جزائري ومكوّن في استراتيجيات التعلم النشط لجميع الأطوار التعليمية (ابتدائي، متوسط، ثانوي).
أدخل الأستاذ المعطيات التالية ويريد بالضبط 5 استراتيجيات تعلم نشط متنوعة وعملية وجاهزة للتطبيق والطباعة:

- الطور التعليمي: {level_label}
- المستوى الدراسي: {grade_year}
- المادة التعليمية: {subject}
- العنصر من الدرس: {lesson_element}
- المنتج / الأثر التعليمي المنتظر من التلميذ: {target_product}
- المدة الزمنية المقترحة للنشاط: {duration_minutes} دقيقة

الشروط الإلزامية:
1. اقترح بالضبط **5 استراتيجيات متنوعة** (مثلاً: تعاونية، بصرية، حركية، تفكير ناقد، لعبية/بنائية) ومراعية بدقة لعمر وقدرات تلاميذ **{level_label} ({grade_year})**.
2. لكل استراتيجية أعطِ:
   - اسم الاستراتيجية واضحاً.
   - التصنيف، سبب الملاءمة لهذا المستوى والعنصر والمنتج، المدة، تنظيم الفوج، الوسائل المطلوبة.
   - خطوات التطبيق العملية المرقّمة (4 إلى 5 خطوات واضحة).
   - **مثال تطبيقي حقيقي ومفصّل** على نفس العنصر ({lesson_element}) والمنتج ({target_product}) في مادة ({subject}).
   - نصيحة ذهبية للأستاذ لإدارة الصف.
   - **سؤال تقويم تكويني فوري (`assessment_check`)** مع إجابته النموذجية المختصرة ليتأكد الأستاذ من تحقق الكفاءة في آخر النشاط.
   - **تكييف للفروق الفردية (`differentiation_tip`)**: كيف يدعم الأستاذ التلميذ المتعثر ويُحفّز المتفوق داخل نفس الاستراتيجية.
   - **3 ملصقات / بطاقات جاهزة للقص والطباعة** (`printable_cards`) تحمل نصوصاً حقيقية مخصصة لهذا الدرس بالذات (وليس كلاماً عاماً!) ليطبعها الأستاذ ويضعها مباشرة على طاولات التلاميذ أو السبورة.
   - **6 قصاصات كلمات/عبارات مبعثرة للسبورة** (`scrambled_strips`): كلمات أو عبارات قصيرة (من 2 إلى 6 كلمات لكل قصاصة) مستخرجة بدقة من عنصر الدرس ({lesson_element}) ومرتبطة بالمنتج ({target_product}) ومُرتَّبة بشكل **مبعثر عمداً** حتى يطبعها الأستاذ بحجم ضخم أفقي ويعلقها على السبورة ليقوم التلاميذ بترتيبها أو تصنيفها!

أرجع JSON صالحاً فقط بدون أي نص خارج JSON:
{{
  "strategies": [
    {{
      "name": "اسم الاستراتيجية",
      "category": "نوعها (تعاونية / بصرية / حركية / تفكير ناقد / لعبية)",
      "why_suitable": "سبب ملاءمتها لهذا الطور والعنصر والمنتج",
      "duration": "{duration_minutes} دقيقة",
      "group_size": "تنظيم الفوج",
      "materials_needed": ["وسيلة 1", "وسيلة 2"],
      "implementation_steps": ["1. ...", "2. ...", "3. ...", "4. ..."],
      "concrete_example": "مثال تطبيقي دقيق على عنصر الدرس والمنتج المطلوب...",
      "teacher_tips": "نصيحة عملية لإنجاح النشاط وضبط الوقت",
      "assessment_check": "سؤال تقويم تكويني سريع + الإجابة المنتظرة...",
      "differentiation_tip": "للمتعثر: ... | للمتفوق: ...",
      "printable_cards": [
        {{"badge": "بطاقة 1", "title": "عنوان الملصق", "content": "النص العملي المطبوع على البطاقة للتلميذ...", "color": "#0c1c3d"}},
        {{"badge": "بطاقة 2", "title": "عنوان الملصق 2", "content": "النص العملي...", "color": "#1e3a8a"}},
        {{"badge": "بطاقة 3", "title": "عنوان الملصق 3", "content": "النص العملي...", "color": "#b45309"}}
      ],
      "scrambled_strips": [
        {{"text": "عبارة أو كلمة مبعثرة قصيرة 1", "hint": "قصاصة سبورة", "color": "#0c1c3d"}},
        {{"text": "عبارة أو كلمة مبعثرة قصيرة 2", "hint": "قصاصة سبورة", "color": "#1d4ed8"}},
        {{"text": "عبارة أو كلمة مبعثرة قصيرة 3", "hint": "قصاصة سبورة", "color": "#047857"}},
        {{"text": "عبارة أو كلمة مبعثرة قصيرة 4", "hint": "قصاصة سبورة", "color": "#b45309"}},
        {{"text": "عبارة أو كلمة مبعثرة قصيرة 5", "hint": "قصاصة سبورة", "color": "#be123c"}},
        {{"text": "عبارة أو كلمة مبعثرة قصيرة 6", "hint": "قصاصة سبورة", "color": "#6d28d9"}}
      ]
    }}
  ]
}}"""

    last_err = ""
    try:
        parsed, provider_used = await generate_text_json(
            prompt, temperature=0.55, gemini_override=api_key, timeout=32.0
        )
        raw_strategies = parsed.get("strategies") or []
        if len(raw_strategies) >= 3:
            normalized = []
            for st in raw_strategies[:5]:
                if not isinstance(st, dict):
                    continue
                normalized.append(
                    {
                        "name": str(st.get("name") or "استراتيجية تعلم نشط").strip(),
                        "category": str(st.get("category") or "تعاونية").strip(),
                        "why_suitable": str(st.get("why_suitable") or "").strip(),
                        "duration": str(st.get("duration") or f"{duration_minutes} دقيقة").strip(),
                        "group_size": str(st.get("group_size") or "أفواج من 4 تلاميذ").strip(),
                        "materials_needed": st.get("materials_needed") if isinstance(st.get("materials_needed"), list) else ["بطاقات ملونة", "أقلام"],
                        "implementation_steps": st.get("implementation_steps") if isinstance(st.get("implementation_steps"), list) else [],
                        "concrete_example": str(st.get("concrete_example") or "").strip(),
                        "teacher_tips": str(st.get("teacher_tips") or "").strip(),
                        "assessment_check": str(st.get("assessment_check") or f"اسأل تلميذين عشوائياً لتلخيص أبرز فكرة حول ({lesson_element}) في جملة واحدة.").strip(),
                        "differentiation_tip": str(st.get("differentiation_tip") or "للمتعثر: بطاقة مساعدة بمفاتيح الإجابة | للمتفوق: تكليفه بدور المنسّق وتلخيص نتائج الفوج.").strip(),
                        "printable_cards": st.get("printable_cards") if isinstance(st.get("printable_cards"), list) else [],
                        "scrambled_strips": st.get("scrambled_strips") if isinstance(st.get("scrambled_strips"), list) else [],
                    }
                )
            if len(normalized) >= 3:
                return {
                    "mode": "gemini_ai",
                    "ai_provider": provider_used,
                    "meta": {
                        "education_level": education_level,
                        "level_label": level_label,
                        "grade_year": grade_year,
                        "subject": subject,
                        "lesson_element": lesson_element,
                        "target_product": target_product,
                        "duration_minutes": duration_minutes,
                    },
                    "strategies": normalized,
                }
    except Exception as e:
        last_err = str(e)

    fb = _build_fallback_strategies(
        education_level, grade_year, subject, lesson_element, target_product, duration_minutes
    )
    fb["fallback_reason"] = last_err
    return fb
