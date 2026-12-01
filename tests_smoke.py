"""Minimal smoke checks for KTB crypto, Excel parsing, Step 1, and Step 2 rules."""

from datetime import datetime
import json
from pathlib import Path

import openpyxl

from excel_validator import validate_excel_file
from ktb_client import decrypt_gcm, encrypt_body, encrypt_gcm, random_aes_key
from phase1_probe import EXCEL_PATH, parse_labs, parse_thai_date, read_excel_rows
from step1_booking import check_step1_patient, is_sub_item_bookable, matches_excel_labs, pick_health_conditions, split_thai_name
from step2_medical_result import build_mr_common_data, format_list_date, match_lab_value, thai_fiscal_year
from run_bot import append_audit, format_log_row, load_completed_vns


def test_crypto_roundtrip() -> None:
    key = random_aes_key(32)
    assert len(key) == 32
    msg = {"pid": "1100000000001", "thai": "ทดสอบภาษาไทย"}
    packed = encrypt_body(msg, key)
    assert "param1" in packed and "param2" in packed
    roundtrip = json.loads(decrypt_gcm(packed["param1"], key))
    assert roundtrip == msg
    raw_b64 = encrypt_gcm("ok", key)
    assert decrypt_gcm(raw_b64, key) == "ok"


def test_excel_parsing() -> None:
    assert parse_thai_date("09/07/2569") == "2026-07-09"
    labs = parse_labs("LDL-Cholesterol#126,Total Cholesterol#187,HDL-Cholesterol#38,FPG#92")
    assert labs == {
        "LDL-Cholesterol": "126",
        "Total Cholesterol": "187",
        "HDL-Cholesterol": "38",
        "FPG": "92",
    }
    rows = read_excel_rows(limit=2)
    assert 1 <= len(rows) <= 2
    assert len(str(rows[0]["cid"])) == 13
    assert rows[0]["service_date"].startswith("2026-")
    assert "FPG" in rows[0]["labs"]
    assert split_thai_name("นายสมชาย ทดสอบ") == ("สมชาย", "ทดสอบ")
    assert split_thai_name("นางสาวสมหญิง ใจดี") == ("สมหญิง", "ใจดี")


def test_step1_rules() -> None:
    assert is_sub_item_bookable({"activeWalkIn": "Y", "activeDurationBackward": "Y", "bookingType": "WALK-IN"})
    assert not is_sub_item_bookable({"activeWalkIn": "N", "activeDurationBackward": "Y", "bookingType": "WALK-IN"})
    assert not is_sub_item_bookable({"activeWalkIn": "Y", "activeDurationBackward": "Y", "bookingType": "WALK-IN", "tooltipMessage": "x"})

    risks = [
        {"txt": "โรคอ้วน ดัชนีมวลกายมากกว่าหรือเท่ากับ 25", "check": "N"},
        {"txt": "ประวัติมีญาติสายตรง พ่อ/แม่", "check": "N"},
        {"txt": "เป็นโรคความดันโลหิตสูงหรือกำลังกินยาควบคุมความดันโลหิต", "check": "N"},
    ]
    picked = pick_health_conditions(risks, sex="1")
    assert [r["check"] for r in picked] == ["N", "Y", "N"]
    picked2 = pick_health_conditions([risks[2], risks[0]], sex="1")
    assert [r["check"] for r in picked2] == ["N", "Y"]
    assert matches_excel_labs("S03", {"FPG": "112"})
    assert not matches_excel_labs("S04", {"FPG": "112"})
    assert not matches_excel_labs("S04", {"Total Cholesterol": "264", "FPG": "92"})
    assert matches_excel_labs("S04", {"Total Cholesterol": "264", "HDL-Cholesterol": "40", "FPG": "92"})

    # Verify handbookItemId=25 matches while preserving real mainItemNo='73'
    class FakeKtb:
        def api_post(self, path, payload):
            if "set/citizenProfile" in path:
                return {"code": "200", "data": {"birthDateEn": "19690101", "sex": "1", "mainInscl": "WEL", "thaiFlag": "Y", "firstname": "A", "lastname": "B"}}
            if "fiscalYear" in path:
                return [{"fiscalYear": "2569", "defaultYear": "Y"}]
            if "check/eligible" in path:
                return {"eligibleMapItemData": [{"handbookItemId": 25, "subItemList": [{"subItemNo": "S03", "mainItemNo": "73", "ppPlanId": 1245, "groupServiceId": "1", "activeWalkIn": "Y", "activeDurationBackward": "Y", "bookingType": "WALK-IN", "departmentCode": "11152"}]}]}
            if "health/condition" in path:
                return [{"txt": "ประวัติมีญาติสายตรง พ่อ/แม่", "check": "N"}]
            if "param/group" in path:
                return [{"paramCode": "DEFAULT_TIME", "paramValue": "09:00:00"}]
            return {}

    fake_row = {"vn": "1", "cid": "1234567890123", "hn": "1", "ptname": "นายA B", "service_date": "2026-07-10", "labs": {"FPG": "100"}}
    s1 = check_step1_patient(FakeKtb(), {"hCode": "11152", "nhso": "N"}, fake_row, commit=False)
    assert s1["status"] == "DRY_RUN"
    assert s1["actions"][0]["subItemNo"] == "S03"
    assert s1["actions"][0]["payload"]["mainItemNo"] == "73"


def test_step2_rules() -> None:
    assert thai_fiscal_year("2026-07-09") == "2569"
    assert thai_fiscal_year("2026-10-01") == "2570"
    assert format_list_date("2026-07-09") == "9/7/2026"

    labs = {"FPG": "112", "Total Cholesterol": "236", "HDL-Cholesterol": "35", "LDL-Cholesterol": "133"}
    assert match_lab_value("ระดับน้ำตาล (FPG)", "fpg", labs) == "112"
    assert match_lab_value("ระดับไขมัน HDL-Cholesterol", "hdl", labs) == "35"
    assert match_lab_value("ระดับไขมัน LDL-Cholesterol", "ldl", labs) == "133"
    assert match_lab_value("ระดับไขมัน Total Cholesterol", "cholesterol", labs) == "236"

    sample_get = {
        "medicalId": 999,
        "medicalPage": [{
            "records": [
                {"name": "fpg", "title": "เจาะหลอดเลือดดำตรวจระดับน้ำตาล (FPG)", "component": "inputNumber", "mandatory": True},
                {
                    "name": "result",
                    "title": "แปลผล",
                    "component": "radio",
                    "parentKey": "fpg",
                    "typeOption": "CHECK_INPUT_S03",
                    "subComponent": [{"value": "HIGH"}, {"value": "MID"}, {"value": "LOW"}],
                },
            ]
        }],
    }
    data, missing = build_mr_common_data(sample_get, labs)
    assert missing == []
    assert data["fpg"] == 112
    assert data["result"] == "MID"
    assert data["medicalId"] == 999

    _, non_dyn_missing = build_mr_common_data({"medicalPage": []}, labs)
    assert non_dyn_missing

    s04_get = {
        "medicalId": 1001,
        "medicalPage": [{
            "records": [
                {"name": "cholesterol", "title": "Total Cholesterol (mg/dl)", "component": "inputNumber", "mandatory": False},
                {"name": "hdl", "title": "HDL (mg/dl)", "component": "inputNumber", "mandatory": False},
            ]
        }],
    }
    _, s04_missing = build_mr_common_data(s04_get, {"Total Cholesterol": "264"})
    assert any("hdl" in m for m in s04_missing)
    s04_data, s04_ok_missing = build_mr_common_data(s04_get, labs)
    assert s04_ok_missing == []
    assert s04_data["cholesterol"] == 236 and s04_data["hdl"] == 35


def test_bot_logging() -> None:
    row = {
        "_excel_row": 3,
        "vn": "690709000001",
        "cid": "1100000000002",
        "hn": "0012345",
        "ptname": "นายสมมติ ทดสอบ",
        "pttypename": "33:บัตรทอง",
        "hospmain": "11152:โรงพยาบาลเถิน",
        "service_date": "2026-07-09",
        "labname": "Total Cholesterol#264,HDL-Cholesterol#40,FPG#92",
    }
    s1 = {
        "status": "OK",
        "nhso_name": "สมมติ ทดสอบ",
        "mainInscl": "UCS",
        "fiscal_year": "2569",
        "actions": [
            {"subItemNo": "S04", "status": "OK", "health_condition": []},
            {"subItemNo": "S03", "status": "OK", "health_condition": ["ประวัติมีญาติสายตรง พ่อ/แม่"]},
        ],
    }
    s2 = {
        "status": "OK",
        "items": [
            {"subItemNo": "S04", "status": "OK", "answers": {"cholesterol": 264, "hdl": 40, "medicalId": 1}},
            {"subItemNo": "S03", "status": "OK", "answers": {"fpg": 92, "result": "LOW", "medicalId": 2}},
        ],
    }
    log_row = format_log_row(row, s1, s2, commit=True)
    assert log_row["final_status"] == "DONE"
    assert log_row["step1_items"] == "S04,S03"
    assert "ประวัติมีญาติสายตรง พ่อ/แม่" in log_row["step1_answers"]
    assert "264" in log_row["step2_answers"] and "92" in log_row["step2_answers"]
    assert isinstance(load_completed_vns(), set)

    tmp_jsonl = Path(__file__).with_name("_tmp_smoke_audit.jsonl")
    try:
        append_audit({"summary": log_row}, jsonl_path=tmp_jsonl)
        assert "690709000001" in load_completed_vns(csv_path=Path("_nonexistent.csv"), jsonl_path=tmp_jsonl)
    finally:
        tmp_jsonl.unlink(missing_ok=True)


def test_excel_validator() -> None:
    # Real sample workbook should pass validation
    real_res = validate_excel_file(EXCEL_PATH)
    assert real_res["ok"], f"Expected real workbook to pass: {real_res['errors']}"
    assert real_res["sheet_name"] == "ข้อมูลที่คัดกรองแล้ว"
    assert len(real_res["valid_rows"]) > 0

    # Custom sheet name, mixed header casing, native Excel datetime, and invalid row flagging
    tmp_xlsx = Path(__file__).with_name("_tmp_smoke_custom.xlsx")
    tmp_bad_xlsx = Path(__file__).with_name("_tmp_smoke_bad.xlsx")
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CustomSheet"
        ws.append([" VN ", "CID", "hn", "ptname", "vstdate", "labname"])
        ws.append(["6901", "1-2345-67890-12-3", "001", "นายทดสอบ ระบบ", datetime(2569, 7, 10), "FPG#95"])
        ws.append(["6902", "123", "002", "นางบัตรผิด ตัวอย่าง", "10/07/2569", "FPG#110"])
        wb.save(tmp_xlsx)
        wb.close()

        res = validate_excel_file(tmp_xlsx)
        assert res["ok"] is True
        assert res["sheet_name"] == "CustomSheet"
        assert len(res["valid_rows"]) == 1
        assert res["valid_rows"][0]["cid"] == "1234567890123"
        assert res["valid_rows"][0]["service_date"] == "2026-07-10"
        assert len(res["invalid_rows"]) == 1
        assert res["invalid_rows"][0]["excel_row"] == 3

        wb_bad = openpyxl.Workbook()
        ws_bad = wb_bad.active
        ws_bad.append(["vn", "cid", "ptname"])
        ws_bad.append(["6901", "1234567890123", "นายขาดคอลัมน์"])
        wb_bad.save(tmp_bad_xlsx)
        wb_bad.close()

        bad_res = validate_excel_file(tmp_bad_xlsx)
        assert bad_res["ok"] is False
        assert "vstdate" in bad_res["missing_columns"]
    finally:
        tmp_xlsx.unlink(missing_ok=True)
        tmp_bad_xlsx.unlink(missing_ok=True)


def test_web_app_endpoints() -> None:
    from fastapi.testclient import TestClient
    import web_app

    client = TestClient(web_app.app)
    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "KTB Health Claim Console" in r_home.text

    r_status = client.get("/api/status")
    assert r_status.status_code == 200
    assert r_status.json()["running"] is False

    raw_bytes = EXCEL_PATH.read_bytes()
    try:
        r_up = client.post(
            "/api/upload",
            headers={"X-Filename": "sample_upload.xlsx"},
            content=raw_bytes,
        )
        assert r_up.status_code == 200
        up_json = r_up.json()
        assert up_json["validation"]["ok"] is True
        assert up_json["validation"]["file_name"] == "sample_upload.xlsx"
        assert up_json["validation"]["valid_count"] == len(read_excel_rows())

        r_sheet = client.post("/api/select-sheet", json={"sheet_name": "สรุปผลการคัดกรอง"})
        assert r_sheet.status_code == 200
        assert r_sheet.json()["validation"]["ok"] is False

        r_sheet2 = client.post("/api/select-sheet", json={"sheet_name": "ข้อมูลที่คัดกรองแล้ว"})
        assert r_sheet2.status_code == 200
        assert r_sheet2.json()["validation"]["ok"] is True
    finally:
        if web_app.STATE.selected_path:
            web_app.STATE.selected_path.unlink(missing_ok=True)


def test_updater() -> None:
    import hashlib
    import tempfile
    from fastapi.testclient import TestClient
    import updater
    import web_app
    from version import EXE_ASSET_NAME, __version__

    assert updater.is_newer("v1.0.10", "1.0.9")
    assert updater.is_newer("2.0.0", "1.9.9")
    assert not updater.is_newer("v1.0.0", "1.0.0")
    assert not updater.is_newer("0.9", "1.0.0")

    def fake_release(tag: str, with_asset: bool = True) -> dict:
        assets = [{"name": EXE_ASSET_NAME, "size": 3, "digest": "sha256:" + "ab" * 32,
                   "browser_download_url": "https://example.invalid/x.exe"}] if with_asset else []
        return {"tag_name": tag, "body": "notes", "html_url": "https://example.invalid/r", "assets": assets}

    real_get, real_repo = updater._get_json, updater._repo
    updater._repo = lambda: "acme/app"
    try:
        updater._get_json = lambda url: fake_release("v99.0.0")
        info = updater.check_for_update(force=True)
        assert info["available"] and info["latest_version"] == "99.0.0" and info["asset_sha256"] == "ab" * 32

        updater._get_json = lambda url: fake_release(f"v{__version__}")
        assert updater.check_for_update(force=True)["available"] is False

        updater._get_json = lambda url: fake_release("v99.0.0", with_asset=False)
        assert updater.check_for_update(force=True)["available"] is False

        def boom(url):
            raise OSError("offline")
        updater._get_json = boom
        offline = updater.check_for_update(force=True)
        assert offline["available"] is False and "offline" in offline["check_error"]

        # Download + SHA-256 verification (file:// stands in for the release asset)
        payload = b"new-exe-bytes"
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "src.bin"
            src.write_bytes(payload)
            dest = Path(tmp) / "new.exe.new"
            real_new = updater._new_exe_path
            updater._new_exe_path = lambda: dest
            try:
                updater._state["download"] = {"status": "downloading", "downloaded": 0, "total": 0, "error": None}
                updater._download_worker(src.as_uri(), len(payload), hashlib.sha256(payload).hexdigest())
                assert updater.get_state()["download"]["status"] == "ready" and dest.read_bytes() == payload

                updater._state["download"] = {"status": "downloading", "downloaded": 0, "total": 0, "error": None}
                updater._download_worker(src.as_uri(), len(payload), "00" * 32)
                assert updater.get_state()["download"]["status"] == "error" and not dest.exists()
            finally:
                updater._new_exe_path = real_new
                updater._state["download"] = {"status": "idle", "downloaded": 0, "total": 0, "error": None}

        # Endpoints: not running as .exe -> self-update refused; progress/check reachable
        updater._get_json = lambda url: fake_release("v99.0.0")
        client = TestClient(web_app.app)
        r = client.get("/api/update?force=true")
        assert r.status_code == 200 and r.json()["available"] is True
        assert r.json()["current_version"] == __version__
        assert client.post("/api/update/download").status_code == (400 if not updater.FROZEN else 200)
        assert client.post("/api/update/apply").status_code == 400
    finally:
        updater._get_json, updater._repo = real_get, real_repo
        updater._state.update(checked_at=0.0, available=False, latest_version=None)


if __name__ == "__main__":
    test_crypto_roundtrip()
    test_excel_parsing()
    test_step1_rules()
    test_step2_rules()
    test_bot_logging()
    test_excel_validator()
    test_web_app_endpoints()
    test_updater()
    print("All smoke checks passed.")
