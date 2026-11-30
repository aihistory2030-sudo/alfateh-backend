"""
AI Vision Timetable Scanner for Official Algerian School Timetables (جدول استعمال الزمن للأستاذ)
Reads photographed or uploaded Algerian school schedules (FET / Raqmana / Excel prints)
with RTL days (الأحد..الخميس), 7 periods (08:00-12:00 & 13:30-16:30), class codes (e.g. 2م2, 4م3),
subjects, rooms (e.g. ق5), and special slots (استقبال الأولياء / تنسيق / معالجة).
"""
import base64
import re
from typing import Any, Dict, List, Optional
from ocr_engine import preprocess_image
from ai_router import generate_vision_json, has_any_ai_key

DEFAULT_TIME_SLOTS = [
    ("08:00", "09:00"),
    ("09:00", "10:00"),
    ("10:00", "11:00"),
    ("11:00", "12:00"),
    ("13:30", "14:30"),
    ("14:30", "15:30"),
    ("15:30", "16:30"),
]


async def scan_timetable_image(
    image_bytes: bytes,
    api_key_override: Optional[str] = None,
) -> Dict[str, Any]:
    processed = preprocess_image(image_bytes, high_detail=True)
    if not has_any_ai_key(api_key_override, vision_required=True):
        raise ValueError("لا يوجد مفتاح ذكاء اصطناعي مفعّل على الخادم لقراءة الصورة حالياً.")

    b64_img = base64.b64encode(processed).decode("utf-8")

    prompt = """أنت خبير دقيق جداً في قراءة جداول استعمال الزمن المدرسية الجزائرية (مطبوعات FET أو الرقمنة أو إكسل) من الصور الملتقطة بالكاميرا.

انظر بدقة شديدة إلى الجدول العربي (من اليمين إلى اليسار RTL):
- الصفوف الخمسة تمثل أيام الأسبوع:
  0 = الأحد
  1 = الإثنين
  2 = الثلاثاء
  3 = الأربعاء
  4 = الخميس
- كل صف مقسوم بعمود «راحة» رمادي في الوسط إلى نصفين واضحين:
  1) النصف الصباحي على يمين عمود الراحة (`morning_4`): 4 خانات بالضبط من اليمين إلى اليسار:
     - الخانة 0: الحصة 1 (08:00 - 09:00)
     - الخانة 1: الحصة 2 (09:00 - 10:00)
     - الخانة 2: الحصة 3 (10:00 - 11:00)
     - الخانة 3: الحصة 4 (11:00 - 12:00)
  2) النصف المسائي على يسار عمود الراحة (`afternoon_3`): 3 خانات بالضبط من اليمين إلى اليسار (لا تحسب عمود الراحة!):
     - الخانة 0: الحصة 5 (13:30 - 14:30 — أول خانة مباشرة ملاصقة لعمود الراحة من اليسار)
     - الخانة 1: الحصة 6 (14:30 - 15:30 — الخانة الوسطى في المساء)
     - الخانة 2: الحصة 7 (15:30 - 16:30 — الخانة الأخيرة على أقصى اليسار)

⚠️ قواعد حاسمة جداً:
1. ضع `null` للخانة الفارغة في موضعها الصحيح داخل `morning_4` (طول المصفوفة دائماً 4) و `afternoon_3` (طول المصفوفة دائماً 3). مثلاً إذا كانت الحصة 7 (أقصى اليسار) فارغة، يكون العنصر الأخير في `afternoon_3` هو `null`!
2. **ترتيب أرقام القسم في الجزائر (من اليمين إلى اليسار — لا تعكس الرقمين أبداً!)**:
   - في المتوسط المستويات هي 1م، 2م، 3م، 4م فقط. الرقم قبل «م» هو المستوى والرقم بعد «م» هو الفوج: `2م5` (وليس `5م2`)، `4م3` (وليس `3م4`)، `2م1` (وليس `1م2`).
   - استعن بجدول التلخيص السفلي أسفل الورقة إن وُجد وأدرج قائمة الأقسام الصحيحة في `summary_classes`.
3. لكل خانة مملوءة أرجع كائناً: `{"class_label": "2م2", "subject": "اجتماعيات", "room": "ق5", "kind": "lesson"}` (واجعل `kind: "activity"` لاستقبال الأولياء / التنسيق / الاجتماع).
4. استخرج من الترويسة: `teacher_name`، `school_name`، `wilaya`، `academic_year`، وهل الفترة المسائية تبدأ `13:30` أم `14:00` في `afternoon_start`.

أرجع JSON صالحاً فقط بهذا الشكل بالضبط:
{
  "teacher_name": "",
  "school_name": "",
  "wilaya": "",
  "academic_year": "",
  "afternoon_start": "13:30",
  "summary_classes": ["4م3", "2م1", "2م2", "2م3", "2م4", "2م5"],
  "rows": [
    {"day": 0, "morning_4": [null, null, null, null], "afternoon_3": [null, null, null]},
    {"day": 1, "morning_4": [{"class_label": "2م2", "subject": "اجتماعيات", "room": "ق5", "kind": "lesson"}, null, null, null], "afternoon_3": [null, null, null]},
    {"day": 2, "morning_4": [null, null, null, null], "afternoon_3": [null, null, null]},
    {"day": 3, "morning_4": [null, null, null, null], "afternoon_3": [null, null, null]},
    {"day": 4, "morning_4": [null, null, null, null], "afternoon_3": [null, null, null]}
  ]
}"""

    parsed, provider_used = await generate_vision_json(
        gemini_parts=[
            {"text": prompt},
            {
                "inline_data": {
                    "mime_type": "image/jpeg",
                    "data": b64_img,
                }
            },
        ],
        temperature=0.05,
        gemini_override=api_key_override,
        timeout=75.0,
    )

    raw_slots = list(parsed.get("slots") or []) if isinstance(parsed, dict) else []
    raw_rows = parsed.get("rows") if isinstance(parsed, dict) else None
    afternoon_is_14 = str(parsed.get("afternoon_start") or "").strip().startswith("14") if isinstance(parsed, dict) else False
    active_time_slots = [
        ("08:00", "09:00"),
        ("09:00", "10:00"),
        ("10:00", "11:00"),
        ("11:00", "12:00"),
        ("14:00", "15:00") if afternoon_is_14 else ("13:30", "14:30"),
        ("15:00", "16:00") if afternoon_is_14 else ("14:30", "15:30"),
        ("16:00", "17:00") if afternoon_is_14 else ("15:30", "16:30"),
    ]
    if isinstance(raw_rows, list) and raw_rows:
        for row in raw_rows:
            if not isinstance(row, dict):
                continue
            day_val = row.get("day")
            m4 = row.get("morning_4") or []
            a3 = row.get("afternoon_3") or []
            if isinstance(m4, list):
                for idx, cell in enumerate(m4[:4]):
                    if isinstance(cell, dict):
                        raw_slots.append({
                            **cell,
                            "day": day_val,
                            "slot_index": idx,
                            "period_number": idx + 1,
                            "start_hour": active_time_slots[idx][0],
                            "end_hour": active_time_slots[idx][1],
                        })
            if isinstance(a3, list):
                for idx, cell in enumerate(a3[:3]):
                    if isinstance(cell, dict):
                        sidx_a = 4 + idx
                        raw_slots.append({
                            **cell,
                            "day": day_val,
                            "slot_index": sidx_a,
                            "period_number": sidx_a + 1,
                            "start_hour": active_time_slots[sidx_a][0],
                            "end_hour": active_time_slots[sidx_a][1],
                        })
    summary_classes_raw = parsed.get("summary_classes") if isinstance(parsed, dict) else []
    summary_set = {
        re.sub(r"\s+", "", str(c)).strip()
        for c in (summary_classes_raw or [])
        if str(c).strip()
    }

    def _fix_rtl_class_code(label: str) -> str:
        clean = re.sub(r"\s+", "", label).strip()
        # Match Algerian shorthand like "5م2" / "3م4" / "1م2" (digit + cycle letter + digit)
        m = re.fullmatch(r"([1-9])([مأث])([1-9][0-9]?)", clean)
        if not m:
            return label.strip()
        d1, cyc, d2 = m.group(1), m.group(2), m.group(3)
        swapped = f"{d2}{cyc}{d1}"
        # 1. If summary_classes explicitly lists the swapped form and NOT clean, prefer summary_classes!
        if summary_set and swapped in summary_set and clean not in summary_set:
            return swapped
        # 2. Impossible Middle School level (no 5م..9م in Algeria!) -> swap automatically
        if cyc == "م" and int(d1) > 4 and int(d2) <= 4:
            return swapped
        # 3. Impossible High School level (no 4ث..9ث in Algeria!) -> swap automatically
        if cyc == "ث" and int(d1) > 3 and int(d2) <= 3:
            return swapped
        # 4. Impossible Primary level (no 6أ..9أ in Algeria!) -> swap automatically
        if cyc == "أ" and int(d1) > 5 and int(d2) <= 5:
            return swapped
        return clean

    clean_slots: List[Dict[str, Any]] = []
    seen = set()

    for item in raw_slots or []:
        if not isinstance(item, dict):
            continue
        try:
            day = int(item.get("day", -1))
        except (TypeError, ValueError):
            continue
        if day < 0 or day > 4:
            continue

        # Prefer printed period_number (1..7) over raw slot_index to prevent post-break drift!
        sidx = -1
        if item.get("period_number") is not None:
            try:
                pnum = int(item.get("period_number"))
                if 1 <= pnum <= len(DEFAULT_TIME_SLOTS):
                    sidx = pnum - 1
            except (TypeError, ValueError):
                pass
        if sidx < 0:
            try:
                sidx = int(item.get("slot_index", -1))
            except (TypeError, ValueError):
                sidx = -1

        start_h = str(item.get("start_hour") or "").strip()
        end_h = str(item.get("end_hour") or "").strip()

        if 0 <= sidx < len(DEFAULT_TIME_SLOTS):
            if not start_h:
                start_h = DEFAULT_TIME_SLOTS[sidx][0]
            if not end_h:
                end_h = DEFAULT_TIME_SLOTS[sidx][1]
        else:
            # Infer slot_index from start_hour
            matched_idx = 0
            for i, (ds, de) in enumerate(DEFAULT_TIME_SLOTS):
                if start_h and start_h[:2] == ds[:2]:
                    matched_idx = i
                    if not end_h:
                        end_h = de
                    break
            sidx = matched_idx
            if not start_h:
                start_h, end_h = DEFAULT_TIME_SLOTS[sidx]

        # Normalize HH:MM (e.g. "8:00" -> "08:00")
        def _pad(hhmm: str, fallback: str) -> str:
            parts = hhmm.replace(".", ":").split(":")
            if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
                return f"{int(parts[0]):02d}:{int(parts[1]):02d}"
            return fallback

        start_h = _pad(start_h, DEFAULT_TIME_SLOTS[sidx][0])
        end_h = _pad(end_h, DEFAULT_TIME_SLOTS[sidx][1])
        # Keep start_h/end_h aligned with period_number when standard morning/afternoon shift matches
        if sidx == 4 and start_h.startswith("14:") and end_h.startswith("15:"):
            # Could be a 14:00-15:00 school; allow it
            pass

        cls_label = _fix_rtl_class_code(str(item.get("class_label") or "").strip())
        subject = str(item.get("subject") or "").strip()
        room = str(item.get("room") or "").strip()
        kind = "activity" if str(item.get("kind") or "").lower() == "activity" or "أولياء" in cls_label or "أولياء" in subject or "تنسيق" in cls_label else "lesson"

        if not cls_label and not subject:
            continue
        dedup_key = (day, sidx)
        if dedup_key in seen:
            continue
        seen.add(dedup_key)

        clean_slots.append({
            "day": day,
            "slot_index": sidx,
            "start_hour": start_h,
            "end_hour": end_h,
            "class_label": cls_label or subject,
            "subject": subject,
            "room": room,
            "kind": kind,
        })

    clean_slots.sort(key=lambda x: (x["day"], x["slot_index"]))

    return {
        "teacher_name": str(parsed.get("teacher_name") or "").strip() if isinstance(parsed, dict) else "",
        "school_name": str(parsed.get("school_name") or "").strip() if isinstance(parsed, dict) else "",
        "wilaya": str(parsed.get("wilaya") or "").strip() if isinstance(parsed, dict) else "",
        "academic_year": str(parsed.get("academic_year") or "").strip() if isinstance(parsed, dict) else "",
        "slots": clean_slots,
        "total_hours": len(clean_slots),
        "provider": provider_used,
    }
