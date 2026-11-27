import math
from typing import Any, Dict, List
from remarks_engine import parse_grade_value


def compute_class_analytics(students: List[Dict[str, Any]], max_grade: float = 20.0) -> Dict[str, Any]:
    is_primary = max_grade <= 10.0
    pass_mark = 5.0 if is_primary else 10.0

    avgs = [(s["average"], s) for s in students if s.get("average") is not None]
    total = len(students)
    graded_count = len(avgs)

    # Count absences & exemptions across exam or any grade field
    absent_count = sum(
        1
        for s in students
        if str(s.get("exam_grade", "")).strip() == "غ"
        or (s.get("average") is None and any(str(s.get(f, "")).strip() == "غ" for f in ("eval_grade", "test1_grade", "test2_grade")))
    )
    exempt_count = sum(
        1
        for s in students
        if any(str(s.get(f, "")).strip() == "معفى" for f in ("eval_grade", "test1_grade", "test2_grade", "exam_grade"))
    )

    # Component averages (Eval, Tests, Exam)
    def _col_avg(fields: List[str]):
        vals = []
        for s in students:
            row_vals = []
            for f in fields:
                num, _ = parse_grade_value(s.get(f, ""), max_grade)
                if num is not None:
                    row_vals.append(num)
            if row_vals:
                vals.append(sum(row_vals) / len(row_vals))
        return round(sum(vals) / len(vals), 2) if vals else None

    component_averages = {
        "eval_avg": _col_avg(["eval_grade"]),
        "test_avg": _col_avg(["test1_grade", "test2_grade"]),
        "exam_avg": _col_avg(["exam_grade"]),
    }

    if graded_count == 0:
        return {
            "total_students": total,
            "graded_students": 0,
            "absent_count": absent_count,
            "exempt_count": exempt_count,
            "pass_mark": pass_mark,
            "max_grade": max_grade,
            "class_average": None,
            "median": None,
            "std_dev": None,
            "pass_count": 0,
            "fail_count": 0,
            "pass_rate": 0.0,
            "fail_rate": 0.0,
            "highest": None,
            "lowest": None,
            "component_averages": component_averages,
            "top_students": [],
            "struggling_students": [],
            "near_pass_students": [],
            "honor_students": [],
            "distribution": [],
        }

    values = sorted([a for a, _ in avgs])
    class_avg = round(sum(values) / graded_count, 2)

    mid = graded_count // 2
    median = round(
        values[mid] if graded_count % 2 == 1 else (values[mid - 1] + values[mid]) / 2.0, 2
    )
    variance = sum((v - class_avg) ** 2 for v in values) / graded_count
    std_dev = round(math.sqrt(variance), 2)

    pass_count = sum(1 for a in values if a >= pass_mark)
    fail_count = graded_count - pass_count
    pass_rate = round((pass_count / graded_count) * 100.0, 1)
    fail_rate = round(100.0 - pass_rate, 1)

    sorted_avgs = sorted(avgs, key=lambda x: x[0], reverse=True)
    top_students = [
        {
            "id": s["id"],
            "full_name": f"{s['last_name']} {s['first_name']}".strip(),
            "average": a,
        }
        for a, s in sorted_avgs[:5]
    ]

    near_lo = 4.0 if is_primary else 8.0
    honor_lo = 8.0 if is_primary else 16.0

    honor_students = [
        {
            "id": s["id"],
            "full_name": f"{s['last_name']} {s['first_name']}".strip(),
            "average": a,
        }
        for a, s in sorted_avgs
        if a >= honor_lo
    ]

    near_pass_students = [
        {
            "id": s["id"],
            "full_name": f"{s['last_name']} {s['first_name']}".strip(),
            "average": a,
        }
        for a, s in sorted_avgs
        if near_lo <= a < pass_mark
    ]

    struggling_students = [
        {
            "id": s["id"],
            "full_name": f"{s['last_name']} {s['first_name']}".strip(),
            "average": a,
        }
        for a, s in reversed(sorted_avgs)
        if a < near_lo
    ]

    if is_primary:
        buckets = [
            ("أقل من 4", "ضعيف (دعم مكثف)", 0.0, 4.0, "#e11d48"),
            ("4 - 4.99", "قريب من المعدل", 4.0, 5.0, "#f97316"),
            ("5 - 5.99", "متوسط", 5.0, 6.0, "#eab308"),
            ("6 - 6.99", "مستحسن", 6.0, 7.0, "#14b8a6"),
            ("7 - 7.99", "جيد (تشجيع)", 7.0, 8.0, "#0ea5e9"),
            ("8 - 8.99", "جيد جداً (تهنئة)", 8.0, 9.0, "#2563eb"),
            ("9 - 10", "ممتاز (لوحة شرف)", 9.0, 10.01, "#059669"),
        ]
    else:
        buckets = [
            ("أقل من 8", "ضعيف (دعم مكثف)", 0.0, 8.0, "#e11d48"),
            ("8 - 9.99", "قريب من المعدل", 8.0, 10.0, "#f97316"),
            ("10 - 11.99", "متوسط", 10.0, 12.0, "#eab308"),
            ("12 - 13.99", "قريب من الجيد", 12.0, 14.0, "#14b8a6"),
            ("14 - 15.99", "جيد (تشجيع)", 14.0, 16.0, "#0ea5e9"),
            ("16 - 17.99", "جيد جداً (تهنئة)", 16.0, 18.0, "#2563eb"),
            ("18 - 20", "ممتاز (لوحة شرف)", 18.0, 20.01, "#059669"),
        ]

    distribution = []
    for label, remark, lo, hi, color in buckets:
        matched = [
            f"{s['last_name']} {s['first_name']}".strip()
            for a, s in sorted_avgs
            if lo <= a < hi
        ]
        count = len(matched)
        distribution.append({
            "label": label,
            "remark": remark,
            "color": color,
            "count": count,
            "percentage": round((count / graded_count) * 100.0, 1),
            "students": matched,
        })

    return {
        "total_students": total,
        "graded_students": graded_count,
        "absent_count": absent_count,
        "exempt_count": exempt_count,
        "pass_mark": pass_mark,
        "max_grade": max_grade,
        "class_average": class_avg,
        "median": median,
        "std_dev": std_dev,
        "pass_count": pass_count,
        "fail_count": fail_count,
        "pass_rate": pass_rate,
        "fail_rate": fail_rate,
        "highest": max(values),
        "lowest": min(values),
        "component_averages": component_averages,
        "top_students": top_students,
        "struggling_students": struggling_students,
        "near_pass_students": near_pass_students,
        "honor_students": honor_students,
        "distribution": distribution,
    }
