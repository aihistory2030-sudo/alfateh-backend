import io
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, Dict, List, Optional, Tuple
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from remarks_engine import compute_student_average, parse_grade_value

HEADER_KEYWORDS = {
    "student_code": ["رقم التعريف", "رقم التسجيل", "التعريف", "id", "code", "matricule"],
    "last_name": ["اللقب", "اللقب والاسم", "الاسم واللقب", "nom", "last"],
    "first_name": ["الاسم", "الإسم", "prenom", "first"],
    "birth_date": ["تاريخ الميلاد", "الميلاد", "تاريخ الازدياد", "birth", "date"],
    "eval_grade": ["معدل تقويم النشاطات", "تقويم النشاطات", "التقويم", "تقويم", "معدل التقويم", "المستمر", "المراقبة", "eval", "نشاط"],
    "test1_grade": ["الفرض 1", "الفرض الأول", "معدل الفروض", "الفرض", "فروض", "فرض 1", "devoir 1", "devoir"],
    "test2_grade": ["الفرض 2", "الفرض الثاني", "فرض 2", "أعمال تطبيقية", "تطبيقية", "devoir 2", "tp"],
    "exam_grade": ["الاختبار", "الإختبار", "الامتحان", "الاختبار الفصلي", "exam", "compo"],
    "remark": ["التقديرات", "الملاحظات", "التقدير", "الملاحظة", "appreciation", "remarque"],
}


def _norm(text: Any) -> str:
    if text is None:
        return ""
    return " ".join(str(text).strip().lower().replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").split())


def _detect_header_and_columns(ws) -> Tuple[int, Dict[str, int]]:
    """
    Scans the first 25 rows of an Excel worksheet to locate the Raqmana table header row
    and map logical column keys to 1-based Excel column indices.
    """
    best_row = 1
    best_mapping: Dict[str, int] = {}

    max_scan_rows = min(ws.max_row or 1, 25)
    max_scan_cols = min(ws.max_column or 1, 20)

    for r in range(1, max_scan_rows + 1):
        row_mapping: Dict[str, int] = {}
        for c in range(1, max_scan_cols + 1):
            cell_val = _norm(ws.cell(row=r, column=c).value)
            if not cell_val:
                continue
            for field, keywords in HEADER_KEYWORDS.items():
                if field in row_mapping:
                    continue
                for kw in keywords:
                    kw_norm = _norm(kw)
                    if kw_norm == cell_val or kw_norm in cell_val:
                        # Avoid matching "اللقب والاسم" as first_name if already matched as last_name
                        if field == "first_name" and row_mapping.get("last_name") == c:
                            continue
                        # Avoid matching test1 as test2
                        if field == "test1_grade" and ("2" in cell_val or "ثاني" in cell_val):
                            continue
                        row_mapping[field] = c
                        break
        if len(row_mapping) > len(best_mapping):
            best_mapping = row_mapping
            best_row = r

    return best_row, best_mapping


def _parse_single_worksheet(
    ws,
    level: str = "middle",
    max_grade: float = 20.0,
) -> Dict[str, Any]:
    header_row, col_map = _detect_header_and_columns(ws)

    # Extract metadata from rows above header if present
    meta = {"sheet_name": ws.title, "header_row": header_row, "columns": col_map}
    detected_class = ""
    detected_subject = ""
    for r in range(1, header_row):
        row_texts = [
            str(ws.cell(row=r, column=c).value or "").strip()
            for c in range(1, min((ws.max_column or 1) + 1, 15))
        ]
        joined = " ".join(t for t in row_texts if t)
        if not joined:
            continue

        # Real Algerian Raqmana format:
        # "وثيقة حجز النقاط الخاصة بـ: الفصل الأول السنة الدراسية: 2026-2027 الفوج التربوي : ثانية متوسط 1 مادة : التاريخ والجغرافيا"
        if not detected_class and "الفوج" in joined:
            m_cls = re.search(
                r"الفوج\s*(?:التربوي)?\s*:?\s*(.+?)(?=\s*(?:(?:ال)?مادة|الفصل|السنة|الأستاذ|\||$))",
                joined,
            )
            if m_cls:
                detected_class = " ".join(m_cls.group(1).strip(" :-|").split())

        if not detected_subject and ("مادة" in joined or "المادة" in joined):
            m_sub = re.search(
                r"(?:ال)?مادة\s*:?\s*(.+?)(?=\s*(?:الفوج|الفصل|السنة|الأستاذ|\||$))",
                joined,
            )
            if m_sub:
                detected_subject = " ".join(m_sub.group(1).strip(" :-|").split())

    students: List[Dict[str, Any]] = []
    last_col = col_map.get("last_name")
    first_col = col_map.get("first_name")
    code_col = col_map.get("student_code")
    has_test2 = ("test2_grade" in col_map) and (level != "primary")

    for r in range(header_row + 1, (ws.max_row or header_row) + 1):
        raw_last = str(ws.cell(row=r, column=last_col).value or "").strip() if last_col else ""
        raw_first = str(ws.cell(row=r, column=first_col).value or "").strip() if first_col else ""
        raw_code = str(ws.cell(row=r, column=code_col).value or "").strip() if code_col else ""

        # Skip empty rows or summary/footer rows
        if not raw_last and not raw_first:
            continue
        if any(skip in raw_last for skip in ["المعدل العام", "المجموع", "إمضاء", "الأستاذ", "المدير"]):
            continue

        # Handle combined full name column if first_name column wasn't separate
        if raw_last and not raw_first and not first_col and " " in raw_last:
            parts = raw_last.split(" ", 1)
            raw_last, raw_first = parts[0], parts[1]

        def get_cell(field: str) -> str:
            c = col_map.get(field)
            if not c:
                return ""
            val = ws.cell(row=r, column=c).value
            return "" if val is None else str(val).strip()

        _, ev = parse_grade_value(get_cell("eval_grade"), max_grade)
        _, t1 = parse_grade_value(get_cell("test1_grade"), max_grade)
        _, t2 = parse_grade_value(get_cell("test2_grade"), max_grade)
        _, ex = parse_grade_value(get_cell("exam_grade"), max_grade)
        remark = get_cell("remark")
        dob = get_cell("birth_date")

        avg = compute_student_average(
            ev, t1, t2, ex, level=level, max_grade=max_grade, has_test2=has_test2
        )

        students.append({
            "row_index": r,
            "student_code": raw_code,
            "last_name": raw_last,
            "first_name": raw_first,
            "birth_date": dob,
            "eval_grade": ev,
            "test1_grade": t1,
            "test2_grade": t2,
            "exam_grade": ex,
            "average": avg,
            "remark": remark,
        })

    return {
        "sheet_name": ws.title,
        "mapping": meta,
        "detected_class": detected_class,
        "detected_subject": detected_subject,
        "has_test2": has_test2,
        "students": students,
    }


def parse_raqmana_excel(
    file_path: str,
    level: str = "middle",
    max_grade: float = 20.0,
) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    result = _parse_single_worksheet(ws, level=level, max_grade=max_grade)
    wb.close()
    return result


def parse_raqmana_workbook(
    file_path: str,
    level: str = "middle",
    max_grade: float = 20.0,
) -> List[Dict[str, Any]]:
    """
    Parses ALL sheets in a multi-sheet Algerian Raqmana Excel workbook
    (multiple classes or multiple subjects in a single .xlsx file).
    """
    wb = openpyxl.load_workbook(file_path, data_only=True)
    parsed_sheets: List[Dict[str, Any]] = []
    for name in wb.sheetnames:
        ws = wb[name]
        sheet_data = _parse_single_worksheet(ws, level=level, max_grade=max_grade)
        if sheet_data["students"]:
            parsed_sheets.append(sheet_data)
    wb.close()
    return parsed_sheets


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _col_idx_to_letter(col_idx: int) -> str:
    return openpyxl.utils.get_column_letter(col_idx)


def _col_letters_to_idx(letters: str) -> int:
    idx = 0
    for ch in letters:
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _cell_ref_col_idx(ref: str) -> int:
    m = re.match(r"^([A-Z]+)", ref or "")
    return _col_letters_to_idx(m.group(1)) if m else 0


def _patch_worksheet_xml(sheet_xml_bytes: bytes, cell_updates: Dict[Tuple[int, int], Tuple[bool, Any]]) -> bytes:
    """
    Patches ONLY the targeted <c> cell values inside a worksheet XML while keeping
    100% of original styles (s="..."), merged cells, protection, formulas, column widths,
    drawings, conditional formatting, and Raqmana structure completely untouched.
    cell_updates maps (row_index, col_index) -> (is_numeric, value).
    """
    if not cell_updates:
        return sheet_xml_bytes

    ET.register_namespace("", MAIN_NS)
    ET.register_namespace("r", REL_NS)
    ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
    ET.register_namespace("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
    ET.register_namespace("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
    ET.register_namespace("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2")
    ET.register_namespace("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")

    root = ET.fromstring(sheet_xml_bytes)
    sheet_data = root.find(f"{{{MAIN_NS}}}sheetData")
    if sheet_data is None:
        return sheet_xml_bytes

    # Group updates by row
    by_row: Dict[int, Dict[int, Tuple[bool, Any]]] = {}
    for (r_idx, c_idx), val_tuple in cell_updates.items():
        by_row.setdefault(r_idx, {})[c_idx] = val_tuple

    # Index existing <row> elements by row number
    row_elems: Dict[int, ET.Element] = {}
    for row_el in sheet_data.findall(f"{{{MAIN_NS}}}row"):
        r_attr = row_el.get("r")
        if r_attr and r_attr.isdigit():
            row_elems[int(r_attr)] = row_el

    for r_idx, col_updates in by_row.items():
        row_el = row_elems.get(r_idx)
        if row_el is None:
            row_el = ET.Element(f"{{{MAIN_NS}}}row", {"r": str(r_idx)})
            # Insert in sorted row order
            inserted = False
            for pos, existing_row in enumerate(list(sheet_data)):
                er = existing_row.get("r")
                if er and er.isdigit() and int(er) > r_idx:
                    sheet_data.insert(pos, row_el)
                    inserted = True
                    break
            if not inserted:
                sheet_data.append(row_el)
            row_elems[r_idx] = row_el

        existing_cells: Dict[str, ET.Element] = {}
        for c_el in row_el.findall(f"{{{MAIN_NS}}}c"):
            ref = c_el.get("r")
            if ref:
                existing_cells[ref] = c_el

        for c_idx, (is_numeric, value) in col_updates.items():
            ref = f"{_col_idx_to_letter(c_idx)}{r_idx}"
            c_el = existing_cells.get(ref)
            if c_el is None:
                c_el = ET.Element(f"{{{MAIN_NS}}}c", {"r": ref})
                # Insert cell in sorted column order
                inserted = False
                for pos, ec in enumerate(list(row_el)):
                    if _cell_ref_col_idx(ec.get("r", "")) > c_idx:
                        row_el.insert(pos, c_el)
                        inserted = True
                        break
                if not inserted:
                    row_el.append(c_el)
                existing_cells[ref] = c_el

            # NEVER overwrite an existing Excel formula in Raqmana sheets!
            if c_el.find(f"{{{MAIN_NS}}}f") is not None:
                continue

            # Preserve exact original cell style attribute (s="...")
            style_attr = c_el.get("s")
            # Remove old value children (<v>, <is>)
            for child in list(c_el):
                c_el.remove(child)

            if is_numeric:
                if "t" in c_el.attrib:
                    del c_el.attrib["t"]
                if style_attr is not None:
                    c_el.set("s", style_attr)
                v_el = ET.SubElement(c_el, f"{{{MAIN_NS}}}v")
                v_el.text = str(value)
            else:
                c_el.set("t", "inlineStr")
                if style_attr is not None:
                    c_el.set("s", style_attr)
                is_el = ET.SubElement(c_el, f"{{{MAIN_NS}}}is")
                t_el = ET.SubElement(is_el, f"{{{MAIN_NS}}}t")
                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                t_el.text = str(value)

    # Preserve the ENTIRE original worksheet XML byte-for-byte outside <sheetData>...</sheetData>
    # (prevents ElementTree from stripping xmlns:* declarations referenced by mc:Ignorable,
    # which causes Excel / WPS / Android Excel to render the patched sheet BLANK!).
    orig_text = sheet_xml_bytes.decode("utf-8-sig", errors="replace")
    sd_start = orig_text.find("<sheetData")
    if sd_start == -1:
        return sheet_xml_bytes
    sd_close = orig_text.find("</sheetData>", sd_start)
    if sd_close != -1:
        sd_end = sd_close + len("</sheetData>")
    else:
        # Self-closing <sheetData/>
        sd_self_end = orig_text.find("/>", sd_start)
        if sd_self_end == -1:
            return sheet_xml_bytes
        sd_end = sd_self_end + 2

    new_sd = ET.tostring(sheet_data, encoding="unicode")
    # Strip redundant default namespace declaration added by ET.tostring on the inner <sheetData> element
    new_sd = re.sub(
        r'\s+xmlns="http://schemas\.openxmlformats\.org/spreadsheetml/2006/main"',
        "",
        new_sd,
        count=1,
    )
    patched_text = orig_text[:sd_start] + new_sd + orig_text[sd_end:]
    return patched_text.encode("utf-8")


def patch_raqmana_xlsx_exact(
    original_bytes: bytes,
    sheets_payload: List[Dict[str, Any]],
) -> bytes:
    """
    Produces a 100% format-identical copy of the original uploaded Raqmana .xlsx file:
    every theme, style, font, color, border, drawing, logo, protection, formula, and
    untouched sheet is copied byte-for-byte identically, with ONLY the updated grade/remark
    cells patched in place inside their worksheet XML.
    """
    in_buf = io.BytesIO(original_bytes)
    with zipfile.ZipFile(in_buf, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

        rid_to_target: Dict[str, str] = {}
        for rel in rels_xml.findall(f"{{{PKG_REL_NS}}}Relationship"):
            rid = rel.get("Id", "")
            target = rel.get("Target", "").lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            rid_to_target[rid] = target

        sheet_name_to_zip_path: Dict[str, str] = {}
        first_sheet_path: Optional[str] = None
        sheets_el = wb_xml.find(f"{{{MAIN_NS}}}sheets")
        if sheets_el is not None:
            for sh in sheets_el.findall(f"{{{MAIN_NS}}}sheet"):
                s_name = sh.get("name", "")
                rid = sh.get(f"{{{REL_NS}}}id", "")
                zp = rid_to_target.get(rid)
                if zp:
                    sheet_name_to_zip_path[s_name] = zp
                    if first_sheet_path is None:
                        first_sheet_path = zp

        # Build per-zip-path cell updates map
        updates_by_zip_path: Dict[str, Dict[Tuple[int, int], Tuple[bool, Any]]] = {}
        for item in sheets_payload:
            mapping = item.get("mapping") or {}
            col_map: Dict[str, int] = mapping.get("columns", {})
            if not col_map:
                continue
            sheet_name = mapping.get("sheet_name") or item.get("sheet_name")
            zp = sheet_name_to_zip_path.get(sheet_name) if sheet_name else first_sheet_path
            if not zp or zp not in zin.namelist():
                continue

            max_grade = item.get("max_grade", 20.0)
            has_test2 = bool(item.get("has_test2", 1))
            fields = (
                ("eval_grade", "test1_grade", "test2_grade", "exam_grade", "remark")
                if has_test2
                else ("eval_grade", "test1_grade", "exam_grade", "remark")
            )
            cell_map = updates_by_zip_path.setdefault(zp, {})
            for st in item.get("students", []):
                r = st["row_index"]
                for field in fields:
                    col_idx = col_map.get(field)
                    if not col_idx:
                        continue
                    val = st.get(field, "")
                    if val is None or str(val).strip() == "":
                        continue
                    if field != "remark":
                        num, norm_str = parse_grade_value(val, max_grade)
                        if num is not None:
                            cell_map[(r, col_idx)] = (True, num)
                        elif norm_str:
                            cell_map[(r, col_idx)] = (False, norm_str)
                    else:
                        cell_map[(r, col_idx)] = (False, str(val).strip())

        out_buf = io.BytesIO()
        with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                raw = zin.read(info.filename)
                if info.filename in updates_by_zip_path and updates_by_zip_path[info.filename]:
                    raw = _patch_worksheet_xml(raw, updates_by_zip_path[info.filename])
                    clean_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    clean_info.compress_type = zipfile.ZIP_DEFLATED
                    zout.writestr(clean_info, raw)
                else:
                    clean_info = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                    clean_info.compress_type = info.compress_type
                    zout.writestr(clean_info, raw)
        return out_buf.getvalue()


def _load_original_bytes(original_excel_path: str, original_excel_bytes: Optional[bytes]) -> Optional[bytes]:
    if original_excel_bytes and len(original_excel_bytes) > 0:
        return bytes(original_excel_bytes)
    if original_excel_path and os.path.exists(original_excel_path):
        with open(original_excel_path, "rb") as f:
            return f.read()
    return None


def export_raqmana_excel_in_place(
    original_excel_path: str,
    mapping: Dict[str, Any],
    students: List[Dict[str, Any]],
    class_info: Dict[str, Any],
    original_excel_bytes: Optional[bytes] = None,
) -> bytes:
    """
    Opens the EXACT original Ministry Excel file (from DB blob or disk) and patches ONLY
    the grade/remark cells in place via exact OOXML ZIP patching without touching any
    formatting, themes, logos, protection, formulas, or headers.
    """
    raw_bytes = _load_original_bytes(original_excel_path, original_excel_bytes)
    if raw_bytes and mapping.get("columns"):
        payload = [{
            "sheet_name": mapping.get("sheet_name") or class_info.get("sheet_name"),
            "max_grade": class_info.get("max_grade", 20.0),
            "has_test2": class_info.get("has_test2", 1),
            "mapping": mapping,
            "students": students,
        }]
        try:
            return patch_raqmana_xlsx_exact(raw_bytes, payload)
        except Exception:
            # Safe fallback to openpyxl in-place if XML has unusual non-standard structure
            wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
            sheet_name = mapping.get("sheet_name")
            ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
            col_map: Dict[str, int] = mapping.get("columns", {})
            for st in students:
                r = st["row_index"]
                has_test2 = bool(class_info.get("has_test2", 1))
                fields = (
                    ("eval_grade", "test1_grade", "test2_grade", "exam_grade", "remark")
                    if has_test2
                    else ("eval_grade", "test1_grade", "exam_grade", "remark")
                )
                for field in fields:
                    col_idx = col_map.get(field)
                    if not col_idx:
                        continue
                    cell = ws.cell(row=r, column=col_idx)
                    if isinstance(cell.value, str) and cell.value.strip().startswith("="):
                        continue
                    val = st.get(field, "")
                    if val is None or str(val).strip() == "":
                        continue
                    if field != "remark":
                        num, norm_str = parse_grade_value(val, class_info.get("max_grade", 20.0))
                        cell.value = num if num is not None else (norm_str or cell.value)
                    else:
                        cell.value = str(val).strip()
            buf = io.BytesIO()
            wb.save(buf)
            wb.close()
            return buf.getvalue()

    # Fallback ONLY when class was created manually without uploading an Excel file
    return build_sample_raqmana_excel(
        level=class_info.get("level", "middle"),
        class_name=class_info.get("name", "1 متوسط 1"),
        subject=class_info.get("subject", "الرياضيات"),
        custom_students=students,
    )


def build_sample_raqmana_excel(
    level: str = "middle",
    class_name: Optional[str] = None,
    subject: Optional[str] = None,
    custom_students: Optional[List[Dict[str, Any]]] = None,
) -> bytes:
    """
    Generates a realistic Algerian Ministry of Education (الرقمنة) Excel workbook
    ready for testing imports and exports.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "حجز النقاط"
    ws.views.sheetView[0].rightToLeft = True

    if level == "primary":
        default_class = class_name or "السنة الخامسة ابتدائي - فوج 1"
        default_subject = subject or "اللغة العربية"
        max_grade = 10.0
    elif level == "high":
        default_class = class_name or "3 علوم تجريبية - فوج 2"
        default_subject = subject or "العلوم الفيزيائية"
        max_grade = 20.0
    else:
        default_class = class_name or "4 متوسط - فوج 1"
        default_subject = subject or "الرياضيات"
        max_grade = 20.0

    title_font = Font(name="Calibri", size=13, bold=True, color="0F5132")
    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:I1")
    ws["A1"] = "الجمهورية الجزائرية الديمقراطية الشعبية - وزارة التربية الوطنية (النظام المعلوماتي للرقمنة)"
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:D2")
    ws["A2"] = f"الفوج التربوي: {default_class}"
    ws.merge_cells("E2:I2")
    ws["E2"] = f"المادة: {default_subject}  |  الفصل الأول 2026/2027"

    if level == "primary":
        headers = ["رقم التعريف", "اللقب", "الاسم", "تاريخ الميلاد", "التقويم المستمر", "الاختبار", "التقديرات"]
    else:
        headers = [
            "رقم التعريف",
            "اللقب",
            "الاسم",
            "تاريخ الميلاد",
            "التقويم المستمر",
            "الفرض 1",
            "الفرض 2",
            "الاختبار",
            "التقديرات",
        ]

    header_row = 4
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    sample_names = [
        ("2011160100045101", "بن علي", "محمد أمين", "2012-03-14"),
        ("2011160100045102", "بلقاسم", "سارة", "2012-07-22"),
        ("2011160100045103", "بوزيد", "يوسف", "2012-01-09"),
        ("2011160100045104", "حداد", "مريم", "2012-11-30"),
        ("2011160100045105", "منصوري", "عبد الرحمن", "2012-05-18"),
        ("2011160100045106", "قاسمي", "إيناس", "2012-09-05"),
        ("2011160100045107", "تواتي", "أيمن", "2012-02-27"),
        ("2011160100045108", "شريف", "نور الهدى", "2012-06-11"),
        ("2011160100045109", "زروقي", "آدم", "2012-08-19"),
        ("2011160100045110", "سليماني", "لينة", "2012-04-02"),
        ("2011160100045111", "عمراني", "رياض", "2012-10-15"),
        ("2011160100045112", "مرابط", "شيماء", "2012-12-08"),
    ]

    rows_data = custom_students if custom_students is not None else [
        {
            "student_code": c,
            "last_name": ln,
            "first_name": fn,
            "birth_date": bd,
            "eval_grade": "",
            "test1_grade": "",
            "test2_grade": "",
            "exam_grade": "",
            "remark": "",
        }
        for c, ln, fn, bd in sample_names
    ]

    for idx, st in enumerate(rows_data, start=header_row + 1):
        if level == "primary":
            vals = [
                st.get("student_code", ""),
                st.get("last_name", ""),
                st.get("first_name", ""),
                st.get("birth_date", ""),
                st.get("eval_grade", ""),
                st.get("exam_grade", ""),
                st.get("remark", ""),
            ]
        else:
            vals = [
                st.get("student_code", ""),
                st.get("last_name", ""),
                st.get("first_name", ""),
                st.get("birth_date", ""),
                st.get("eval_grade", ""),
                st.get("test1_grade", ""),
                st.get("test2_grade", ""),
                st.get("exam_grade", ""),
                st.get("remark", ""),
            ]
        for col_i, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col_i)
            if col_i >= 5 and col_i < len(vals):
                num, norm_str = parse_grade_value(val, max_grade)
                c.value = num if num is not None else (norm_str or None)
            else:
                c.value = val or None
            c.border = border
            c.alignment = Alignment(horizontal="center" if col_i != 2 and col_i != 3 else "right")

    widths = [20, 16, 16, 14, 15, 12, 12, 12, 28]
    for i, w in enumerate(widths[: len(headers)], start=1):
        col_letter = openpyxl.utils.get_column_letter(i)
        ws.column_dimensions[col_letter].width = w

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def export_raqmana_workbook_in_place(
    original_excel_path: str,
    sheets_payload: List[Dict[str, Any]],
    original_excel_bytes: Optional[bytes] = None,
) -> bytes:
    """
    Updates ALL sheets in a multi-sheet Algerian Raqmana Excel workbook in place
    via exact OOXML ZIP patching (100% identical format/styles/themes/formulas/protection)
    and returns the complete .xlsx bytes.
    """
    raw_bytes = _load_original_bytes(original_excel_path, original_excel_bytes)
    if raw_bytes:
        try:
            return patch_raqmana_xlsx_exact(raw_bytes, sheets_payload)
        except Exception:
            wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
            for item in sheets_payload:
                mapping = item.get("mapping") or {}
                col_map: Dict[str, int] = mapping.get("columns", {})
                if not col_map:
                    continue
                sheet_name = mapping.get("sheet_name") or item.get("sheet_name")
                ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active
                max_grade = item.get("max_grade", 20.0)
                has_test2 = bool(item.get("has_test2", 1))
                fields = (
                    ("eval_grade", "test1_grade", "test2_grade", "exam_grade", "remark")
                    if has_test2
                    else ("eval_grade", "test1_grade", "exam_grade", "remark")
                )
                for st in item.get("students", []):
                    r = st["row_index"]
                    for field in fields:
                        col_idx = col_map.get(field)
                        if not col_idx:
                            continue
                        cell = ws.cell(row=r, column=col_idx)
                        if isinstance(cell.value, str) and cell.value.strip().startswith("="):
                            continue
                        val = st.get(field, "")
                        if val is None or str(val).strip() == "":
                            continue
                        if field != "remark":
                            num, norm_str = parse_grade_value(val, max_grade)
                            cell.value = num if num is not None else (norm_str or cell.value)
                        else:
                            cell.value = str(val).strip()

            buf = io.BytesIO()
            wb.save(buf)
            wb.close()
            return buf.getvalue()

    # Fallback if original file missing: build a fresh multi-sheet workbook
    if sheets_payload:
        first = sheets_payload[0]
        return export_raqmana_excel_in_place(
            "",
            first.get("mapping") or {},
            first.get("students", []),
            first,
        )
    return build_sample_raqmana_excel()


def build_sample_multi_sheet_raqmana_excel(level: str = "middle") -> bytes:
    """
    Generates a realistic multi-sheet Algerian Raqmana Excel file (3 sheets in one workbook):
    - Primary: 3 subjects for 5th grade (اللغة العربية، الرياضيات، التربية العلمية)
    - Middle: 3 classes (4 متوسط 1، 4 متوسط 2، 3 متوسط 1)
    - High: 3 classes (3 علوم تجريبية 1، 2 علوم تجريبية 1، 1 جذع مشترك علوم 1)
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    if level == "primary":
        specs = [
            ("اللغة العربية", "السنة الخامسة ابتدائي - فوج 1", "اللغة العربية", False),
            ("الرياضيات", "السنة الخامسة ابتدائي - فوج 1", "الرياضيات", False),
            ("التربية العلمية", "السنة الخامسة ابتدائي - فوج 1", "التربية العلمية", False),
        ]
    elif level == "high":
        specs = [
            ("3 ع ت 1", "3 علوم تجريبية - فوج 1", "العلوم الفيزيائية", True),
            ("2 ع ت 1", "2 علوم تجريبية - فوج 1", "العلوم الفيزيائية", True),
            ("1 ج م ع 1", "1 جذع مشترك علوم - فوج 1", "العلوم الفيزيائية", False),
        ]
    else:
        specs = [
            ("4 متوسط 1", "4 متوسط - فوج 1", "الرياضيات", True),
            ("4 متوسط 2", "4 متوسط - فوج 2", "الرياضيات", True),
            ("3 متوسط 1", "3 متوسط - فوج 1", "التربية المدنية", False),
        ]

    title_font = Font(name="Calibri", size=12, bold=True, color="0F5132")
    header_fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    base_names = [
        ("بن علي", "محمد أمين"),
        ("بلقاسم", "سارة"),
        ("بوزيد", "يوسف"),
        ("حداد", "مريم"),
        ("منصوري", "عبد الرحمن"),
        ("قاسمي", "إيناس"),
        ("تواتي", "أيمن"),
        ("شريف", "نور الهدى"),
    ]

    for s_idx, (tab_title, class_label, subj_label, include_t2) in enumerate(specs, start=1):
        ws = wb.create_sheet(title=tab_title)
        ws.views.sheetView[0].rightToLeft = True
        ws.merge_cells("A1:I1")
        ws["A1"] = "الجمهورية الجزائرية الديمقراطية الشعبية - وزارة التربية الوطنية (الرقمنة)"
        ws["A1"].font = title_font
        ws["A1"].alignment = Alignment(horizontal="center")
        ws.merge_cells("A2:D2")
        ws["A2"] = f"الفوج التربوي: {class_label}"
        ws.merge_cells("E2:I2")
        ws["E2"] = f"المادة: {subj_label}"

        if level == "primary":
            headers = ["رقم التعريف", "اللقب", "الاسم", "تاريخ الميلاد", "التقويم المستمر", "الاختبار", "التقديرات"]
        elif include_t2:
            headers = ["رقم التعريف", "اللقب", "الاسم", "تاريخ الميلاد", "التقويم المستمر", "الفرض 1", "الفرض 2", "الاختبار", "التقديرات"]
        else:
            headers = ["رقم التعريف", "اللقب", "الاسم", "تاريخ الميلاد", "التقويم المستمر", "الفرض 1", "الاختبار", "التقديرات"]

        for col_i, h in enumerate(headers, start=1):
            cell = ws.cell(row=4, column=col_i, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")
            cell.border = border

        for row_offset, (ln, fn) in enumerate(base_names, start=1):
            r = 4 + row_offset
            code = f"2012160{s_idx}000{4500 + row_offset}"
            vals = [code, ln, fn, f"2012-0{(row_offset % 9) + 1}-1{row_offset % 9}"] + [""] * (len(headers) - 4)
            for col_i, val in enumerate(vals, start=1):
                c = ws.cell(row=r, column=col_i, value=val or None)
                c.border = border
                c.alignment = Alignment(horizontal="center" if col_i not in (2, 3) else "right")

        for i in range(1, len(headers) + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 16 if i <= 4 else 14

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()
