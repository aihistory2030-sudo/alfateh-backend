from typing import Optional, Tuple

DEFAULT_REMARKS_20 = [
    (18.0, "ممتاز، نتائج رائعة واصل"),
    (16.0, "جيد جداً، عمل متميز"),
    (14.0, "جيد، نتائج مرضية"),
    (12.0, "قريب من الجيد، يمكنه الأفضل"),
    (10.0, "متوسط، يحتاج إلى مزيد من التركيز"),
    (8.0, "دون المتوسط، يجب بذل مجهود أكبر"),
    (0.0, "ضعيف، يحتاج إلى مرافقة ومراجعة جادة"),
]

DEFAULT_REMARKS_10 = [
    (9.0, "ممتاز، بارك الله فيك"),
    (8.0, "جيد جداً، واصل التفوق"),
    (7.0, "جيد، عمل حسن"),
    (6.0, "قريب من الجيد"),
    (5.0, "متوسط، يحتاج لمزيد من الاجتهاد"),
    (4.0, "ناقص، يجب المراجعة المستمرة"),
    (0.0, "ضعيف، يحتاج إلى دعم ومرافقة"),
]


def parse_grade_value(val: Optional[str], max_grade: float = 20.0) -> Tuple[Optional[float], str]:
    """
    Returns (numeric_value_or_None, normalized_string).
    Handles Arabic/French decimals, 'غ' (absent), 'معفى' (exempt).
    """
    if val is None:
        return None, ""
    raw = str(val).strip()
    if not raw:
        return None, ""
    if raw in ("غ", "غائب", "abs", "ABS", "غ."):
        return None, "غ"
    if raw in ("معفى", "معفي", "م"):
        return None, "معفى"

    # Normalize Arabic-Indic digits and comma
    arabic_digits = str.maketrans("٠١٢٣٤٥٦٧٨٩،", "0123456789.")
    cleaned = raw.translate(arabic_digits).replace(",", ".")
    try:
        num = float(cleaned)
        if num < 0:
            num = 0.0
        if num > max_grade:
            num = max_grade
        # Format cleanly (e.g., 14.5 -> 14.5, 14.0 -> 14)
        formatted = f"{num:.2f}".rstrip("0").rstrip(".")
        return num, formatted
    except ValueError:
        return None, raw


def compute_student_average(
    eval_grade: Optional[str],
    test1_grade: Optional[str],
    test2_grade: Optional[str],
    exam_grade: Optional[str],
    level: str = "middle",
    max_grade: float = 20.0,
    has_test2: bool = True,
) -> Optional[float]:
    """
    Official Algerian Ministry of National Education Circular 522/2026 (24 Oct 2026 — 2026/2027):
    - Primary (/10): (التقييم المستمر + الاختبار) / 2 (or continuous-only / exam-only filled value).
    - Middle School (/20):
        معدل التقييم المستمر (م.ت.م) = (معدل تقييم النشاطات + علامة الفرض) / 2
        المعدل الفصلي للمادة (م.ف.م.ت) = (م.ت.م + علامة الاختبار * 2) / 3
    - High School (/20):
        * Languages (التعبير الشفوي) & Practical Sciences (الأعمال التطبيقية):
          (التقييم المستمر + الفرض + الشفوي/الأعمال التطبيقية + الاختبار * 2) / 5
        * Other subjects (standard):
          (التقييم المستمر + الفرض + الاختبار * 2) / 4
    """
    ev, _ = parse_grade_value(eval_grade, max_grade)
    t1, _ = parse_grade_value(test1_grade, max_grade)
    t2, _ = parse_grade_value(test2_grade, max_grade) if has_test2 else (None, "")
    ex, _ = parse_grade_value(exam_grade, max_grade)

    if level == "primary" or max_grade <= 10.0:
        nums = [x for x in (ev, ex) if x is not None]
        if not nums:
            nums = [x for x in (t1, t2) if x is not None]
        if not nums:
            return None
        return round(sum(nums) / len(nums), 2)

    # Official Middle School Formula (مرحلة التعليم المتوسط — المنشور 522/2026)
    if level == "middle":
        tests = [x for x in (t1, t2) if x is not None]
        test_avg = (sum(tests) / len(tests)) if tests else None
        if ev is not None and test_avg is not None:
            mtm = (ev + test_avg) / 2.0
        elif ev is not None:
            mtm = ev
        elif test_avg is not None:
            mtm = test_avg
        else:
            mtm = None

        if mtm is not None and ex is not None:
            return round((mtm + ex * 2.0) / 3.0, 2)
        if ex is not None:
            return round(ex, 2)
        if mtm is not None:
            return round(mtm, 2)
        return None

    # Official High School Formula (مرحلة التعليم الثانوي العام والتكنولوجي — المنشور 522/2026)
    # test2_grade represents التعبير الشفوي (Languages) or الأعمال التطبيقية (Practical Sciences)
    weighted_sum = 0.0
    total_weight = 0.0
    if ev is not None:
        weighted_sum += ev
        total_weight += 1.0
    if t1 is not None:
        weighted_sum += t1
        total_weight += 1.0
    if has_test2 and t2 is not None:
        weighted_sum += t2
        total_weight += 1.0
    if ex is not None:
        weighted_sum += ex * 2.0
        total_weight += 2.0

    if total_weight == 0.0:
        return None
    return round(weighted_sum / total_weight, 2)


def generate_remark(average: Optional[float], max_grade: float = 20.0) -> str:
    if average is None:
        return ""
    scale = DEFAULT_REMARKS_10 if max_grade <= 10.0 else DEFAULT_REMARKS_20
    for threshold, text in scale:
        if average >= threshold:
            return text
    return scale[-1][1]
