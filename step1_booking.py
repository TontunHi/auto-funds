"""Step 1: KTB backward booking (bookingBackWard/kycType) — dry-run by default."""

import argparse
import csv
import json
from pathlib import Path

from ktb_client import KtbSession
from phase1_probe import EXCEL_PATH, read_excel_rows

STEP1_LOG = Path(__file__).with_name("step1_log.csv")
THAI_PREFIXES = ("นางสาว", "เด็กหญิง", "เด็กชาย", "นาย", "นาง", "ด.ญ.", "ด.ช.", "น.ส.", "พระ")
RISK_PRIORITY_KEYWORDS = ("ญาติสายตรง", "โรคอ้วน", "ความดันโลหิตสูง")


def split_thai_name(full_name: str) -> tuple[str, str]:
    text = str(full_name or "").strip()
    for prefix in THAI_PREFIXES:
        if text.startswith(prefix):
            text = text[len(prefix):].strip()
            break
    parts = [p for p in text.split() if p]
    if len(parts) >= 2:
        return parts[0], " ".join(parts[1:])
    return text, ""


def pick_default_time(param_rows: list[dict]) -> str:
    for row in param_rows or []:
        if row.get("paramCode") == "DEFAULT_TIME":
            return str(row.get("paramValue") or "09:00:00")
    return "09:00:00"


def is_sub_item_bookable(item: dict) -> bool:
    """Matches Angular's exact template guard for showing the 'รับบริการ' button."""
    return (
        item.get("activeWalkIn") == "Y"
        and item.get("activeDurationBackward") != "N"
        and item.get("bookingType") in ("WALK-IN", "ACTIVE")
        and not item.get("tooltipMessage")
    )


def matches_excel_labs(sub_item_no: str, labs: dict[str, str]) -> bool:
    """Book sub-items under group 25 only when all required lab values exist in Excel."""
    if sub_item_no == "S03":
        return "FPG" in labs
    if sub_item_no == "S04":
        return "Total Cholesterol" in labs and "HDL-Cholesterol" in labs
    return True


def pick_health_conditions(risk_rows: list[dict], sex: str | None = None) -> list[dict]:
    """Select one risk condition by priority: ญาติสายตรง > โรคอ้วน > ความดันโลหิตสูง."""
    def is_disabled(row: dict) -> bool:
        if row.get("check") in ("D", "DY", "DYO"):
            return True
        g = row.get("gender")
        return (sex == "2" and g == "M") or (sex == "1" and g == "F")

    chosen_idx: int | None = None
    for kw in RISK_PRIORITY_KEYWORDS:
        for idx, row in enumerate(risk_rows):
            if not is_disabled(row) and kw in str(row.get("txt", "")):
                chosen_idx = idx
                break
        if chosen_idx is not None:
            break

    if chosen_idx is None:
        for idx, row in enumerate(risk_rows):
            if not is_disabled(row):
                chosen_idx = idx
                break

    out = []
    for idx, row in enumerate(risk_rows):
        pre_checked = row.get("check") in ("Y", "DY", "DYO")
        checked = pre_checked or (idx == chosen_idx)
        out.append({"txt": row.get("txt"), "check": "Y" if checked else "N"})
    return out


def check_step1_patient(
    ktb: KtbSession,
    profile: dict,
    row: dict,
    main_item_no: str = "25",
    sub_item_no: str | None = None,
    commit: bool = False,
) -> dict:
    """Run Step 1 eligibility checks for main_item_no (default '25') and optionally submit walk-in."""
    cid = str(row["cid"]).replace(" ", "").strip()
    service_date = row["service_date"]
    first_name, last_name = split_thai_name(row.get("ptname", ""))

    citizen_resp = ktb.api_post(
        "hosp-checkpeople/set/citizenProfile",
        {"kycType": "301", "pid": cid, "eligibleDate": service_date},
    )
    if str(citizen_resp.get("code")) != "200" or citizen_resp.get("isErrorCase"):
        return {"vn": row["vn"], "cid": cid, "hn": row["hn"], "service_date": service_date, "status": "SKIP", "reason": str(citizen_resp.get("message") or citizen_resp)}
    citizen = citizen_resp["data"]

    ktb.api_post("kyc/verify/checkAuthen", {"pid": cid, "eligibleDate": service_date, "kycType": "backward"})

    fy_resp = ktb.api_post("pp-bureau/fiscalYear", {"eligibleDate": service_date, "nhso": profile.get("nhso")})
    fy_list = fy_resp if isinstance(fy_resp, list) else fy_resp.get("data", [])
    fiscal_year = next((f["fiscalYear"] for f in fy_list if f.get("defaultYear") == "Y"), fy_list[0]["fiscalYear"])

    birthdate = str(citizen.get("birthDateEn") or citizen.get("birthDate", "")).replace("-", "")
    eligible_resp = ktb.api_post(
        "hosp-eligible/booking/check/eligible",
        {
            "sex": citizen.get("sex"),
            "pid": cid,
            "birthdate": birthdate,
            "fiscalYear": fiscal_year,
            "channel": "WEB",
            "kycType": "backward",
            "eligibleDate": service_date,
            "mainInscl": citizen.get("mainInscl"),
            "thaiFlag": citizen.get("thaiFlag"),
            "pageService": "Booking-Info-BackwardFrombookingBackWard",
        },
    )

    flat_items = []
    for grp in eligible_resp.get("eligibleMapItemData") or []:
        grp_handbook = str(grp.get("handbookItemId") or grp.get("serviceCode") or grp.get("mainItemNo") or "")
        for item in grp.get("subItemList") or [grp]:
            item_copy = dict(item)
            # UI displays handbookItemId (e.g. 25), while walk-in API requires item's real mainItemNo (e.g. 73)
            item_copy["_handbook_id"] = str(item_copy.get("hangbookItemId") or item_copy.get("handbookItemId") or grp_handbook)
            flat_items.append(item_copy)

    targets = [
        it for it in flat_items
        if it.get("_handbook_id") == str(main_item_no)
        and is_sub_item_bookable(it)
        and matches_excel_labs(str(it.get("subItemNo") or ""), row.get("labs", {}))
        and (not sub_item_no or it.get("subItemNo") == sub_item_no)
    ]

    result = {
        "vn": row["vn"],
        "cid": cid,
        "hn": row["hn"],
        "excel_name": f"{first_name} {last_name}".strip(),
        "nhso_name": f"{citizen.get('firstname', '')} {citizen.get('lastname', '')}".strip(),
        "mainInscl": citizen.get("mainInscl"),
        "service_date": service_date,
        "fiscal_year": fiscal_year,
        "matched_sub_items": [
            {"subItemNo": it.get("subItemNo"), "subItemName": it.get("subItemName")}
            for it in targets
        ],
    }

    if not targets:
        result["status"] = "SKIP"
        result["reason"] = f"ไม่พบรหัสกิจกรรม {main_item_no} ที่กดรับบริการได้"
        return result

    param_rows = ktb.api_post("legacy/parameter/inquire/by/param/group", {"group": "KYC_BACKWARD"})
    if isinstance(param_rows, dict):
        param_rows = param_rows.get("data", [])
    service_time = pick_default_time(param_rows)

    actions = []
    for target in targets:
        risk_resp = ktb.api_post(
            "booking/inquire/health/condition",
            {
                "fiscalYear": fiscal_year,
                "subItemNo": target["subItemNo"],
                "pid": cid,
                "ppPlanId": target.get("ppPlanId"),
                "eligibleDate": service_date,
                "thaiFlag": citizen.get("thaiFlag"),
            },
        )
        risk_rows = risk_resp if isinstance(risk_resp, list) else risk_resp.get("data", [])
        health_cond = pick_health_conditions(risk_rows, sex=str(citizen.get("sex") or ""))

        dept_code = target.get("departmentCode")
        if not dept_code or str(dept_code) == "null":
            dept_resp = ktb.api_post(
                "booking/inquiry/backward/department?page=0&size=999",
                {
                    "fiscalYear": fiscal_year,
                    "mainItemNo": target.get("mainItemNo"),
                    "subItemNo": target["subItemNo"],
                    "eligibleDate": service_date,
                },
            )
            depts = dept_resp.get("content") or []
            dept_code = depts[0]["departmentCode"] if depts else None

        walkin_payload = {
            "pid": cid,
            "hcode": profile.get("hCode"),
            "departmentCode": dept_code,
            "fiscalYear": fiscal_year,
            "mainItemNo": target.get("mainItemNo"),
            "subItemNo": target["subItemNo"],
            "ppPlanId": target.get("ppPlanId"),
            "groupServiceId": target.get("groupServiceId"),
            "healthCondition": json.dumps(health_cond, ensure_ascii=False),
            "kycType": "301",
            "serviceDate": service_date,
            "serviceTime": service_time,
            "validationConditionName": "KYC_BACKWARD",
            "standardCode": {"tmt": None, "icd10": None, "icd9": None},
            "pageService": "RiskGroupBackwardFromEligible-pp-backward",
        }

        chosen_texts = [c["txt"] for c in health_cond if c["check"] == "Y"]
        if not commit:
            actions.append({
                "subItemNo": target["subItemNo"],
                "status": "DRY_RUN",
                "health_condition": chosen_texts,
                "departmentCode": dept_code,
                "payload": walkin_payload,
            })
            continue

        walkin_resp = ktb.api_post("hosp-backward-walkin/walk-in", walkin_payload)
        ok = str(walkin_resp.get("code")) == "200" and not walkin_resp.get("isErrorCase")
        actions.append({
            "subItemNo": target["subItemNo"],
            "status": "OK" if ok else "ERR",
            "health_condition": chosen_texts,
            "departmentCode": dept_code,
            "response": walkin_resp,
        })

    result["actions"] = actions
    if not commit:
        result["status"] = "DRY_RUN"
    elif all(a["status"] == "OK" for a in actions):
        result["status"] = "OK"
    else:
        result["status"] = "ERR"
        result["reason"] = "; ".join(f"{a['subItemNo']}:{a.get('response')}" for a in actions if a["status"] != "OK")
    return result


def append_log(result: dict) -> None:
    new_file = not STEP1_LOG.exists()
    with STEP1_LOG.open("a", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=["vn", "cid", "hn", "service_date", "status", "reason"])
        if new_file:
            writer.writeheader()
        writer.writerow({
            "vn": result.get("vn"),
            "cid": result.get("cid"),
            "hn": result.get("hn"),
            "service_date": result.get("service_date"),
            "status": result.get("status"),
            "reason": result.get("reason") or "",
        })


def main() -> None:
    parser = argparse.ArgumentParser(description="KTB Step 1 Backward Booking (Main Item 25)")
    parser.add_argument("--row", type=int, default=3, help="Excel row number (default: 3)")
    parser.add_argument("--main-item", type=str, default="25", help="Main activity code (default: 25)")
    parser.add_argument("--sub-item", type=str, default=None, help="Optional filter for specific subItemNo")
    parser.add_argument("--commit", action="store_true", help="Actually submit walk-in booking")
    parser.add_argument("--headless", action="store_true", help="Run headless after login")
    args = parser.parse_args()

    rows = read_excel_rows(EXCEL_PATH)
    target_row = next((r for r in rows if r["_excel_row"] == args.row), None)
    if not target_row:
        raise SystemExit(f"ไม่พบแถวที่ {args.row} ในไฟล์ Excel")

    with KtbSession(headless=args.headless) as ktb:
        profile = ktb.ensure_login()
        res = check_step1_patient(
            ktb,
            profile,
            target_row,
            main_item_no=args.main_item,
            sub_item_no=args.sub_item,
            commit=args.commit,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        if args.commit:
            append_log(res)


if __name__ == "__main__":
    main()
