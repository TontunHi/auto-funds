"""Step 2: KTB medical result entry & submit (medical-result/list -> mr-common)."""

import argparse
import csv
import json
from datetime import datetime
from pathlib import Path

from ktb_client import KtbSession
from phase1_probe import EXCEL_PATH, read_excel_rows

STEP2_LOG = Path(__file__).with_name("step2_log.csv")


def thai_fiscal_year(service_date_iso: str) -> str:
    """Thai fiscal year runs Oct 1 - Sep 30 (e.g. 2026-07-09 -> '2569', 2026-10-01 -> '2570')."""
    dt = datetime.strptime(service_date_iso, "%Y-%m-%d")
    be_year = dt.year + 543
    return str(be_year + 1 if dt.month >= 10 else be_year)


def format_list_date(service_date_iso: str) -> str:
    """Format '2026-07-09' -> '9/7/2026' (exact format expected by medicalresult/inquire/list)."""
    dt = datetime.strptime(service_date_iso, "%Y-%m-%d")
    return f"{dt.day}/{dt.month}/{dt.year}"


def match_lab_value(title: str, field_name: str, labs: dict[str, str]) -> str | None:
    """Match a dynamic mr-common question label/name against Excel labname values."""
    hay = f"{field_name} {title}".lower()
    if "hdl" in hay:
        return labs.get("HDL-Cholesterol")
    if "ldl" in hay:
        return labs.get("LDL-Cholesterol")
    if "cholesterol" in hay or "คอเลสเตอรอล" in hay:
        return labs.get("Total Cholesterol")
    if "fpg" in hay or "ระดับน้ำตาล" in hay or "น้ำตาลในเลือด" in hay:
        return labs.get("FPG")
    return None


def build_mr_common_data(get_resp: dict, labs: dict[str, str], gender: str | None = None) -> tuple[dict, list[str]]:
    """Build `data` payload from medicalresult/get schema + Excel labs. Returns (data, missing_fields)."""
    existing = dict(get_resp.get("medicalResultData") or get_resp.get("data") or {})
    pages = get_resp.get("medicalPage") or []
    records = pages[0].get("records", []) if pages else []
    if not records:
        return {}, ["non-dynamic-form (no medicalPage records)"]

    form_data: dict = {}
    missing: list[str] = []

    for rec in records:
        type_opt = str(rec.get("typeOption") or "")
        if "HIDE_MALE" in type_opt and str(gender or "").upper() in ("M", "1", "MALE"):
            continue
        name = rec.get("name")
        if not name:
            continue

        comp = rec.get("component")
        title = str(rec.get("title") or "")
        val = existing.get(name)

        if comp in ("inputNumber", "inputText"):
            matched = match_lab_value(title, name, labs)
            if matched is not None:
                val = int(matched) if comp == "inputNumber" and str(matched).isdigit() else matched
            # Require Excel value for every top-level input even when UI omits mandatory '*' (e.g. S04)
            if val in (None, "") and not rec.get("parentKey"):
                missing.append(f"{name} ({title})")
            form_data[name] = val
        elif comp == "radio" and "CHECK_INPUT_S03" in type_opt:
            parent_val = form_data.get(rec.get("parentKey") or "fpg")
            subs = rec.get("subComponent") or []
            if parent_val not in (None, "") and len(subs) >= 3:
                num = float(parent_val)
                idx = 0 if num >= 126 else (1 if num >= 110 else 2)
                val = subs[idx].get("value")
            form_data[name] = val
        else:
            if val in (None, "") and rec.get("mandatory") and not rec.get("parentKey"):
                missing.append(f"{name} ({title})")
            form_data[name] = val

        for sub in rec.get("subComponent") or []:
            sname = sub.get("name")
            if sname and sname not in ("min", "max") and sname not in form_data:
                form_data[sname] = existing.get(sname)

    if get_resp.get("medicalId"):
        form_data["medicalId"] = get_resp["medicalId"]
    return form_data, missing


def run_step2_patient(
    ktb: KtbSession,
    row: dict,
    sub_item_nos: list[str] | None = None,
    commit: bool = False,
) -> dict:
    """Process ALL pending Step 2 services for this patient on service_date until all are submitted."""
    cid = str(row["cid"]).replace(" ", "").strip()
    service_date = row["service_date"]
    fy = thai_fiscal_year(service_date)
    d_str = format_list_date(service_date)
    filter_codes = set(sub_item_nos) if sub_item_nos else None

    list_req = {
        "hCode": "",
        "fiscalYear": fy,
        "subItemNo": "",
        "pid": cid,
        "orderBy": "",
        "startDate": d_str,
        "endDate": d_str,
        "medicalResultStatus": "",
        "searchText": "",
        "tabType": "1",
        "authenCode": "",
        "claimCode": "",
    }
    list_resp = ktb.api_post("medicalresult/inquire/list?page=0&size=100", list_req)
    body = list_resp if isinstance(list_resp, dict) and "content" in list_resp else (list_resp.get("resBody") or list_resp.get("data") or list_resp)
    items = [
        it for it in (body.get("content") or [])
        if it.get("medicalStatus") != "S"
        and (not filter_codes or it.get("subItemNo") in filter_codes)
    ]

    if not items:
        return {"vn": row["vn"], "cid": cid, "service_date": service_date, "status": "SKIP", "reason": "ไม่พบรายการรอบันทึก/รอนำส่งใน Step 2"}

    results = []
    for item in items:
        get_req = {
            "bookingId": item.get("bookingId"),
            "medicalId": item.get("medicalId"),
            "subItemNo": item.get("subItemNo"),
        }
        mr_resp = ktb.api_post("medicalresult/get", get_req)
        mr_body = mr_resp if isinstance(mr_resp, dict) and ("medicalPage" in mr_resp or "citizenProfile" in mr_resp) else (mr_resp.get("resBody") or mr_resp.get("data") or mr_resp)
        gender = (mr_body.get("citizenProfile") or {}).get("gender")
        form_data, missing = build_mr_common_data(mr_body, row.get("labs", {}), gender=gender)

        if missing:
            results.append({"subItemNo": item.get("subItemNo"), "status": "SKIP", "reason": f"ขาดค่า lab/ฟอร์มไม่รองรับ: {', '.join(missing)}"})
            continue

        save_req = {
            "subItemNo": item.get("subItemNo"),
            "bookingId": item.get("bookingId"),
            "medicalId": mr_body.get("medicalId") or item.get("medicalId"),
            "data": form_data,
        }
        if not commit:
            results.append({"subItemNo": item.get("subItemNo"), "status": "DRY_RUN", "answers": form_data, "payload": save_req})
            continue

        save_resp = ktb.api_post("medicalresult/save", save_req)
        if isinstance(save_resp, dict) and (save_resp.get("isErrorCase") or save_resp.get("error")):
            results.append({"subItemNo": item.get("subItemNo"), "status": "ERR", "stage": "save", "answers": form_data, "response": save_resp})
            continue

        submit_resp = ktb.api_post("medicalresult/submit/claim", save_req)
        ok = not (isinstance(submit_resp, dict) and (submit_resp.get("isErrorCase") or submit_resp.get("error")))
        results.append({
            "subItemNo": item.get("subItemNo"),
            "status": "OK" if ok else "ERR",
            "answers": form_data,
            "save_response": save_resp,
            "submit_response": submit_resp,
        })

    statuses = {r["status"] for r in results}
    if not commit:
        overall = "DRY_RUN" if "DRY_RUN" in statuses else "SKIP"
    elif "ERR" in statuses:
        overall = "ERR"
    elif statuses == {"OK"}:
        overall = "OK"
    elif "OK" in statuses:
        overall = "PARTIAL_OK"
    else:
        overall = "SKIP"
    return {"vn": row["vn"], "cid": cid, "hn": row["hn"], "service_date": service_date, "status": overall, "items": results}


def append_log(result: dict) -> None:
    new_file = not STEP2_LOG.exists()
    with STEP2_LOG.open("a", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=["vn", "cid", "hn", "service_date", "status", "detail"])
        if new_file:
            writer.writeheader()
        writer.writerow({
            "vn": result.get("vn"),
            "cid": result.get("cid"),
            "hn": result.get("hn"),
            "service_date": result.get("service_date"),
            "status": result.get("status"),
            "detail": json.dumps(result.get("items") or result.get("reason") or "", ensure_ascii=False),
        })


def main() -> None:
    parser = argparse.ArgumentParser(description="KTB Step 2 Medical Result Entry & Submit")
    parser.add_argument("--row", type=int, default=3, help="Excel row number (default: 3)")
    parser.add_argument("--sub-item", type=str, default="", help="Optional subItemNo filter")
    parser.add_argument("--commit", action="store_true", help="Actually save and submit claim")
    parser.add_argument("--headless", action="store_true", help="Run headless after login")
    args = parser.parse_args()

    rows = read_excel_rows(EXCEL_PATH)
    target_row = next((r for r in rows if r["_excel_row"] == args.row), None)
    if not target_row:
        raise SystemExit(f"ไม่พบแถวที่ {args.row} ในไฟล์ Excel")

    with KtbSession(headless=args.headless) as ktb:
        ktb.ensure_login()
        sub_codes = [args.sub_item] if args.sub_item else None
        res = run_step2_patient(ktb, target_row, sub_item_nos=sub_codes, commit=args.commit)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        if args.commit:
            append_log(res)


if __name__ == "__main__":
    main()
