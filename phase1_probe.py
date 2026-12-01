"""Phase 1 read-only probe: login/session save, visual page tour, master dropdowns, and Excel preview."""

import argparse
import json
from datetime import date, datetime
from pathlib import Path

from app_paths import DATA_DIR

import openpyxl

from ktb_client import APP_URL, KtbSession

EXCEL_PATH = DATA_DIR.joinpath("รอบ_2CHO_HDL_FPG_opd_690709-690930_คัดแล้ว.xlsx")
DEFAULT_SHEET_NAME = "ข้อมูลที่คัดกรองแล้ว"
PROBE_OUT = DATA_DIR.joinpath("probe_output.json")

CANONICAL_COLUMNS = {
    "vn": "vn",
    "cid": "cid",
    "hn": "hn",
    "ptname": "ptname",
    "vstdate": "vstdate",
    "labname": "labname",
    "pttypename": "pttypename",
    "hospmain": "hospmain",
}


def clean_cid(value: object) -> str:
    """Normalize CID cell value (handles numeric cells, spaces, and dashes)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value)
    return text.replace(" ", "").replace("-", "").strip()


def clean_id_text(value: object) -> str:
    """Normalize HN/VN cell value without losing leading zeros when stored as text."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_thai_date(value: object) -> str:
    """Convert Thai Buddhist/Gregorian date string or Excel date object -> 'YYYY-MM-DD'."""
    if isinstance(value, datetime):
        year = value.year - 543 if value.year > 2400 else value.year
        return datetime(year, value.month, value.day).strftime("%Y-%m-%d")
    if isinstance(value, date):
        year = value.year - 543 if value.year > 2400 else value.year
        return date(year, value.month, value.day).strftime("%Y-%m-%d")

    text = str(value or "").strip()
    if not text:
        raise ValueError("ค่าวันที่ว่างเปล่า")
    if "/" in text:
        d, m, y = text.split("/", 2)
        year = int(y) - 543 if int(y) > 2400 else int(y)
        return datetime(year, int(m), int(d)).strftime("%Y-%m-%d")
    if "-" in text:
        parts = text.split(" ")[0].split("-")
        if len(parts) == 3:
            y, m, d = (int(p) for p in parts)
            year = y - 543 if y > 2400 else y
            return datetime(year, m, d).strftime("%Y-%m-%d")
    raise ValueError(f"รูปแบบวันที่ไม่ถูกต้อง: {text}")


def parse_labs(lab_text: str) -> dict[str, str]:
    """Parse 'LDL-Cholesterol#126,Total Cholesterol#187,HDL-Cholesterol#38,FPG#92'."""
    labs: dict[str, str] = {}
    for part in str(lab_text or "").split(","):
        if "#" in part:
            k, v = part.split("#", 1)
            labs[k.strip()] = v.strip()
    return labs


def resolve_sheet_name(wb: openpyxl.Workbook, sheet_name: str | None = None) -> str:
    """Resolve requested sheet, falling back to DEFAULT_SHEET_NAME or the first sheet."""
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"ไม่พบ Sheet '{sheet_name}' ในไฟล์ Excel")
        return sheet_name
    if DEFAULT_SHEET_NAME in wb.sheetnames:
        return DEFAULT_SHEET_NAME
    return wb.sheetnames[0]


def normalize_headers(raw_headers: tuple[object, ...] | list[object]) -> list[str]:
    """Strip header cells and map known column names case-insensitively."""
    normalized: list[str] = []
    for h in raw_headers:
        text = str(h or "").strip()
        normalized.append(CANONICAL_COLUMNS.get(text.lower(), text))
    return normalized


def read_excel_rows(
    path: Path = EXCEL_PATH,
    limit: int | None = None,
    sheet_name: str | None = None,
) -> list[dict]:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        chosen_sheet = resolve_sheet_name(wb, sheet_name)
        ws = wb[chosen_sheet]
        rows_iter = ws.iter_rows(values_only=True)
        raw_headers = next(rows_iter, None)
        if raw_headers is None:
            return []
        headers = normalize_headers(raw_headers)
        records: list[dict] = []
        for idx, row in enumerate(rows_iter, start=2):
            if not any(row):
                continue
            item = dict(zip(headers, row))
            item["_excel_row"] = idx
            item["vn"] = clean_id_text(item.get("vn"))
            item["hn"] = clean_id_text(item.get("hn"))
            item["cid"] = clean_cid(item.get("cid"))
            item["ptname"] = str(item.get("ptname") or "").strip()
            item["service_date"] = parse_thai_date(item.get("vstdate"))
            item["labs"] = parse_labs(item.get("labname", ""))
            records.append(item)
            if limit and len(records) >= limit:
                break
        return records
    finally:
        wb.close()


def run_probe(headless: bool = False) -> None:
    sample_rows = read_excel_rows(limit=3)
    print(f"[EXCEL] อ่านตัวอย่าง {len(sample_rows)} แถวแรก (จากไฟล์ {EXCEL_PATH.name}):")
    for r in sample_rows:
        print(f"  Row {r['_excel_row']}: cid={r['cid']} hn={r['hn']} date={r['service_date']} labs={r['labs']}")

    captured_api_calls: list[dict] = []
    with KtbSession(headless=headless) as ktb:
        profile = ktb.ensure_login()
        priv_codes = [p.get("objectCode") for p in profile.get("privileges", []) if p.get("doAccess") == "Y"]
        print("\n[PROFILE] ข้อมูลผู้ใช้:")
        print(f"  ชื่อ: {profile.get('name')} {profile.get('lastName')} | claimSystem={profile.get('claimSystem')}")
        print(f"  สิทธิ์อัปโหลดไฟล์ (FUNCTION_MEDICAL_RESULT_UPLOAD): {'FUNCTION_MEDICAL_RESULT_UPLOAD' in priv_codes}")

        # Passive listener to record read-only API calls triggered by visiting the 3 pages
        def on_request(req):
            if "/api/v1/" in req.url:
                captured_api_calls.append({"method": req.method, "url": req.url})

        ktb.page.on("request", on_request)

        for label, route in [
            ("Step 1: บันทึกการรับบริการย้อนหลัง", "bookingBackWard/kycType"),
            ("Step 2: บันทึกข้อมูลการให้บริการ", "medical-result/list"),
            ("Step 3: สร้างใบเบิกจ่าย", "claim/hosp"),
        ]:
            print(f"\n[UI TOUR] กำลังเปิดหน้า {label} ({route}) ...")
            ktb.page.goto(f"{APP_URL}/{route}", wait_until="domcontentloaded")
            ktb.page.wait_for_timeout(3500)

        # Read-only API probes for dropdowns / backward rules
        probes = {}
        for name, endpoint, body in [
            ("backward_status", "pp/management/backward-nhso/checkStatus", {}),
            ("fiscal_years", "medicalresult/dropdown/fiscalYear/get", None),
            ("claim_hospitals", "hosp-dropdown/hospital/get", {}),
        ]:
            try:
                probes[name] = ktb.api_post(endpoint, body)
                print(f"[API PROBE] {name}: OK")
            except Exception as exc:
                probes[name] = {"error": str(exc)}
                print(f"[API PROBE] {name}: {exc}")

        out = {
            "profile_summary": {
                "claimSystem": profile.get("claimSystem"),
                "dataAccess": profile.get("dataAccess"),
                "has_upload_menu": "FUNCTION_MEDICAL_RESULT_UPLOAD" in priv_codes,
                "privileges_count": len(priv_codes),
            },
            "observed_page_api_calls": captured_api_calls,
            "probes": probes,
            "sample_excel_rows": sample_rows,
        }
        PROBE_OUT.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\n[DONE] บันทึกผล probe ลง {PROBE_OUT.name} แล้ว (ไม่มีการบันทึก/แก้ไขข้อมูลคนไข้ใดๆ)")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="KTB Health Platform Phase 1 read-only probe")
    parser.add_argument("--headless", action="store_true", help="Run browser headless after login")
    args = parser.parse_args()
    run_probe(headless=args.headless)
