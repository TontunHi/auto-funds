"""Pre-flight Excel inspection and validation for user-selected workbooks."""

from pathlib import Path

import openpyxl

from phase1_probe import (
    DEFAULT_SHEET_NAME,
    clean_cid,
    clean_id_text,
    normalize_headers,
    parse_labs,
    parse_thai_date,
)
from step1_booking import matches_excel_labs

REQUIRED_COLUMNS = ("vn", "cid", "hn", "ptname", "vstdate", "labname")
OPTIONAL_COLUMNS = ("pttypename", "hospmain")


HEADER_SCAN_ROWS = 10


def _find_header_row(ws) -> tuple[int, list[str]]:
    """Scan the first HEADER_SCAN_ROWS rows for the header row.

    Returns (1-based row number, normalized headers). Picks the first row holding
    every required column; otherwise the row matching the most required columns
    (falling back to row 1) so the caller can report what is missing.
    """
    req_set = set(REQUIRED_COLUMNS)
    best_row, best_headers, best_hits = 1, [], -1
    for row_no, raw in enumerate(
        ws.iter_rows(min_row=1, max_row=HEADER_SCAN_ROWS, values_only=True), start=1
    ):
        headers = normalize_headers(raw)
        hits = len(req_set.intersection(headers))
        if hits == len(req_set):
            return row_no, headers
        if hits > best_hits:
            best_row, best_headers, best_hits = row_no, headers, hits
    return best_row, best_headers


def _pick_best_sheet(wb: openpyxl.Workbook, requested_sheet: str | None = None) -> str:
    """Pick requested sheet, DEFAULT_SHEET_NAME, or first sheet containing required headers."""
    if requested_sheet:
        if requested_sheet not in wb.sheetnames:
            raise ValueError(f"ไม่พบ Sheet '{requested_sheet}' ในไฟล์")
        return requested_sheet
    if DEFAULT_SHEET_NAME in wb.sheetnames:
        return DEFAULT_SHEET_NAME

    req_set = set(REQUIRED_COLUMNS)
    for name in wb.sheetnames:
        _, headers = _find_header_row(wb[name])
        if req_set.issubset(headers):
            return name
    return wb.sheetnames[0]


def validate_excel_file(path: str | Path, sheet_name: str | None = None) -> dict:
    """Validate an arbitrary Excel file before running the bot.

    Returns a summary dict with `ok`, `sheets`, `sheet_name`, `missing_columns`,
    `valid_rows`, `invalid_rows`, `warnings`, `errors`, and `stats`.
    """
    file_path = Path(path)
    result: dict = {
        "ok": False,
        "path": str(file_path),
        "file_name": file_path.name,
        "sheets": [],
        "sheet_name": "",
        "headers": [],
        "header_row": 1,
        "missing_columns": [],
        "missing_optional": [],
        "total_rows": 0,
        "valid_rows": [],
        "invalid_rows": [],
        "warnings": [],
        "errors": [],
        "stats": {
            "s03_count": 0,
            "s04_count": 0,
            "no_lab_count": 0,
            "duplicate_vn_count": 0,
        },
    }

    if not file_path.exists():
        result["errors"].append(f"ไม่พบไฟล์: {file_path}")
        return result
    if file_path.suffix.lower() not in (".xlsx", ".xlsm"):
        result["errors"].append("รองรับเฉพาะไฟล์ Excel นามสกุล .xlsx หรือ .xlsm เท่านั้น")
        return result

    try:
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    except Exception as exc:
        result["errors"].append(f"เปิดไฟล์ Excel ไม่สำเร็จ (ไฟล์อาจเสียหายหรือกำลังติดรหัสผ่าน): {exc}")
        return result

    try:
        result["sheets"] = list(wb.sheetnames)
        if not result["sheets"]:
            result["errors"].append("ไฟล์ Excel นี้ไม่มี Sheet อยู่เลย")
            return result

        chosen = _pick_best_sheet(wb, sheet_name)
        result["sheet_name"] = chosen
        ws = wb[chosen]
        header_row, headers = _find_header_row(ws)
        if not any(headers):
            result["errors"].append(f"Sheet '{chosen}' ว่างเปล่า ไม่มีแถวหัวตาราง (Header)")
            return result

        result["headers"] = headers
        result["header_row"] = header_row
        header_set = set(headers)

        missing_req = [col for col in REQUIRED_COLUMNS if col not in header_set]
        missing_opt = [col for col in OPTIONAL_COLUMNS if col not in header_set]
        result["missing_columns"] = missing_req
        result["missing_optional"] = missing_opt

        if missing_req:
            result["errors"].append(
                f"Sheet '{chosen}' ขาดคอลัมน์จำเป็น: {', '.join(missing_req)}"
            )
            return result
        if missing_opt:
            result["warnings"].append(
                f"ไม่พบคอลัมน์เสริม ({', '.join(missing_opt)}) — ระบบยังทำงานได้แต่ในไฟล์ผลลัพธ์จะเว้นว่างไว้"
            )

        seen_vns: set[str] = set()
        dup_vns = 0
        s03_count = 0
        s04_count = 0
        no_lab_count = 0

        data_start = header_row + 1
        rows_iter = ws.iter_rows(min_row=data_start, values_only=True)
        for idx, raw_row in enumerate(rows_iter, start=data_start):
            if not any(raw_row):
                continue
            result["total_rows"] += 1
            item = dict(zip(headers, raw_row))
            item["_excel_row"] = idx
            item["vn"] = clean_id_text(item.get("vn"))
            item["hn"] = clean_id_text(item.get("hn"))
            item["cid"] = clean_cid(item.get("cid"))
            item["ptname"] = str(item.get("ptname") or "").strip()

            row_problems: list[str] = []
            if not item["vn"]:
                row_problems.append("ไม่มีค่า vn")
            elif item["vn"] in seen_vns:
                dup_vns += 1
            else:
                seen_vns.add(item["vn"])

            if not (item["cid"].isdigit() and len(item["cid"]) == 13):
                row_problems.append(f"เลขบัตร cid ไม่ครบ 13 หลัก ('{item['cid']}')")
            if not item["ptname"]:
                row_problems.append("ไม่มีชื่อ-สกุล (ptname)")

            try:
                item["service_date"] = parse_thai_date(item.get("vstdate"))
            except Exception as exc:
                row_problems.append(f"วันที่ vstdate ไม่ถูกต้อง ({exc})")

            item["labs"] = parse_labs(item.get("labname", ""))
            has_s03 = matches_excel_labs("S03", item["labs"])
            has_s04 = matches_excel_labs("S04", item["labs"])

            if row_problems:
                result["invalid_rows"].append({
                    "excel_row": idx,
                    "vn": item["vn"],
                    "ptname": item["ptname"],
                    "reason": "; ".join(row_problems),
                })
                continue

            if has_s03:
                s03_count += 1
            if has_s04:
                s04_count += 1
            if not (has_s03 or has_s04):
                no_lab_count += 1

            result["valid_rows"].append(item)

        result["stats"] = {
            "s03_count": s03_count,
            "s04_count": s04_count,
            "no_lab_count": no_lab_count,
            "duplicate_vn_count": dup_vns,
        }

        if result["total_rows"] == 0:
            result["errors"].append(f"Sheet '{chosen}' มีหัวตารางครบ แต่ไม่มีข้อมูลคนไข้")
            return result
        if not result["valid_rows"]:
            result["errors"].append("ไม่พบแถวข้อมูลที่ผ่านการตรวจสอบเลย กรุณาดูรายละเอียดแถวที่ไม่ผ่าน")
            return result

        if result["invalid_rows"]:
            result["warnings"].append(
                f"พบ {len(result['invalid_rows'])} แถวที่ข้อมูลไม่สมบูรณ์ (ระบบจะข้ามแถวเหล่านี้อัตโนมัติ)"
            )
        if dup_vns > 0:
            result["warnings"].append(f"พบ vn ซ้ำกัน {dup_vns} แถวในไฟล์นี้")
        if no_lab_count > 0:
            result["warnings"].append(
                f"มี {no_lab_count} แถวที่ไม่มีค่าแล็บ FPG หรือ Cholesterol+HDL (จะถูกข้ามเมื่อถึง Step 1/2)"
            )

        result["ok"] = True
        return result
    finally:
        wb.close()
