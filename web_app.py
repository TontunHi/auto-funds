"""Local FastAPI web console for KTB 2-Step Automation."""

import os
import re
import socket
import threading
import urllib.parse
import webbrowser
from datetime import datetime
from pathlib import Path

import uvicorn
from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

import updater
from app_paths import BUNDLE_DIR, DATA_DIR
from excel_validator import validate_excel_file
from ktb_client import DEFAULT_STATE_PATH
from run_bot import run_batch
from version import __version__

WEB_UI_DIR = BUNDLE_DIR / "web_ui"
UPLOADS_DIR = DATA_DIR / "uploads"
OUTPUTS_DIR = DATA_DIR / "outputs"

app = FastAPI(title="KTB Health Platform Automation Console")
app.mount("/static", StaticFiles(directory=str(WEB_UI_DIR)), name="static")


class SheetRequest(BaseModel):
    sheet_name: str | None = None


class RunRequest(BaseModel):
    commit: bool = False
    resume: bool = True
    headless: bool = False
    start_row: int = 2
    limit: int | None = None


class BotState:
    """Thread-safe shared state between FastAPI handlers and the background bot thread."""

    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.stop_event = threading.Event()
        self.worker: threading.Thread | None = None
        self.reset_run_state()
        self.selected_path: Path | None = None
        self.validation: dict | None = None

    def reset_run_state(self) -> None:
        self.running = False
        self.phase = "idle"
        self.status_text = "พร้อมทำงาน"
        self.user_label = ""
        self.hcode = ""
        self.total = 0
        self.processed = 0
        self.skipped_resume = 0
        self.stopped = False
        self.counts = {"DONE": 0, "SKIP": 0, "PARTIAL": 0, "ERR": 0, "DRY_RUN": 0}
        self.logs: list[dict] = []
        self.csv_out: Path | None = None
        self.error_message: str | None = None

    def to_public_validation(self, val: dict | None) -> dict | None:
        if not val:
            return None
        return {
            "ok": val["ok"],
            "file_name": val["file_name"],
            "sheets": val["sheets"],
            "sheet_name": val["sheet_name"],
            "headers": val["headers"],
            "missing_columns": val["missing_columns"],
            "missing_optional": val["missing_optional"],
            "total_rows": val["total_rows"],
            "valid_count": len(val["valid_rows"]),
            "invalid_count": len(val["invalid_rows"]),
            "preview_rows": [
                {
                    "excel_row": r["_excel_row"],
                    "vn": r["vn"],
                    "cid": r["cid"],
                    "hn": r["hn"],
                    "ptname": r["ptname"],
                    "service_date": r["service_date"],
                    "labs": r["labs"],
                }
                for r in val["valid_rows"][:30]
            ],
            "invalid_rows": val["invalid_rows"][:100],
            "warnings": val["warnings"],
            "errors": val["errors"],
            "stats": val["stats"],
        }

    def snapshot(self) -> dict:
        with self.lock:
            return {
                "running": self.running,
                "phase": self.phase,
                "status_text": self.status_text,
                "user_label": self.user_label,
                "hcode": self.hcode,
                "session_exists": DEFAULT_STATE_PATH.exists(),
                "total": self.total,
                "processed": self.processed,
                "skipped_resume": self.skipped_resume,
                "stopped": self.stopped,
                "counts": dict(self.counts),
                "logs": self.logs[:200],
                "csv_out_name": self.csv_out.name if self.csv_out and self.csv_out.exists() else None,
                "error_message": self.error_message,
                "validation": self.to_public_validation(self.validation),
            }


STATE = BotState()


def _safe_filename(raw_name: str) -> str:
    decoded = urllib.parse.unquote(raw_name or "uploaded.xlsx")
    name = Path(decoded).name
    cleaned = re.sub(r'[<>:"/\\|?*]+', "_", name).strip()
    return cleaned or "uploaded.xlsx"


def _on_bot_event(ev: dict) -> None:
    et = ev.get("type")
    with STATE.lock:
        if et == "start":
            STATE.phase = "running"
            STATE.total = ev.get("total", 0)
            STATE.skipped_resume = ev.get("skipped_resume", 0)
            extra = f" (ข้ามที่เคยทำแล้ว {STATE.skipped_resume} ราย)" if STATE.skipped_resume else ""
            STATE.status_text = f"เตรียมประมวลผล {STATE.total} รายการ{extra}"
        elif et == "login_waiting":
            STATE.phase = "login"
            STATE.status_text = "กำลังตรวจสอบหรือรอสแกน ThaiD QR บนหน้าต่าง Chrome"
        elif et == "login_ok":
            STATE.phase = "running"
            STATE.user_label = ev.get("user") or ""
            STATE.hcode = ev.get("hCode") or ""
            STATE.status_text = f"ล็อกอินสำเร็จ: {STATE.user_label} (หน่วย {STATE.hcode})"
        elif et == "row_start":
            STATE.phase = "running"
            STATE.status_text = f"กำลังทำรายการ {ev['index']}/{ev['total']} — แถว {ev['excel_row']} {ev['ptname']}"
        elif et == "row_done":
            STATE.processed = ev["index"]
            STATE.counts = dict(ev["counts"])
            lr = ev["log_row"]
            STATE.logs.insert(0, {
                "excel_row": lr.get("excel_row"),
                "vn": lr.get("vn"),
                "cid": lr.get("cid"),
                "ptname": lr.get("excel_ptname"),
                "service_date": lr.get("service_date"),
                "step1_status": lr.get("step1_status"),
                "step2_status": lr.get("step2_status"),
                "final_status": lr.get("final_status"),
                "detail": lr.get("reason") or lr.get("step2_answers") or lr.get("step1_answers") or "",
            })
            if len(STATE.logs) > 500:
                STATE.logs = STATE.logs[:500]
        elif et == "finished":
            STATE.running = False
            STATE.stopped = bool(ev.get("stopped"))
            STATE.counts = dict(ev.get("counts") or STATE.counts)
            if STATE.stopped:
                STATE.phase = "stopped"
                STATE.status_text = f"หยุดตามคำขอ (ทำไปแล้ว {ev['processed']}/{ev['total']} ราย)"
            elif ev.get("total", 0) == 0:
                STATE.phase = "done"
                STATE.status_text = "ไม่มีรายการใหม่ที่ต้องทำ (ข้ามครบแล้วในโหมด Resume)"
            else:
                STATE.phase = "done"
                STATE.status_text = f"เสร็จสิ้น ประมวลผลครบ {ev['processed']} รายการ"


@app.get("/")
def index() -> FileResponse:
    return FileResponse(WEB_UI_DIR / "index.html")


@app.get("/api/status")
def get_status() -> JSONResponse:
    return JSONResponse(STATE.snapshot())


@app.get("/api/update")
def get_update(force: bool = False) -> JSONResponse:
    """Latest-release check (cached ~10 min; force=true re-checks now)."""
    return JSONResponse(updater.check_for_update(force=force))


@app.get("/api/update/progress")
def get_update_progress() -> JSONResponse:
    return JSONResponse(updater.get_state())


@app.post("/api/update/download")
def download_update() -> JSONResponse:
    with STATE.lock:
        if STATE.running:
            raise HTTPException(status_code=409, detail="กำลังประมวลผลอยู่ กรุณารอให้เสร็จหรือกดหยุดก่อนอัพเดท")
    try:
        return JSONResponse(updater.start_download())
    except RuntimeError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@app.post("/api/update/apply")
def apply_update() -> JSONResponse:
    with STATE.lock:
        if STATE.running:
            raise HTTPException(status_code=409, detail="กำลังประมวลผลอยู่ กรุณารอให้เสร็จหรือกดหยุดก่อนอัพเดท")
    try:
        updater.apply_and_restart()
    except RuntimeError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    return JSONResponse({"ok": True, "restarting": True})


@app.post("/api/upload")
async def upload_excel(request: Request) -> JSONResponse:
    with STATE.lock:
        if STATE.running:
            raise HTTPException(status_code=409, detail="กำลังประมวลผลอยู่ กรุณารอให้เสร็จหรือกดหยุดก่อน")

    raw_bytes = await request.body()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="ไม่พบข้อมูลไฟล์ที่อัปโหลด")

    orig_name = _safe_filename(request.headers.get("X-Filename", "uploaded.xlsx"))
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest_path = UPLOADS_DIR / f"{stamp}_{orig_name}"
    dest_path.write_bytes(raw_bytes)

    val = validate_excel_file(dest_path)
    val["file_name"] = orig_name
    with STATE.lock:
        STATE.selected_path = dest_path
        STATE.validation = val
        STATE.error_message = None

    return JSONResponse(STATE.snapshot())


@app.post("/api/select-sheet")
def select_sheet(payload: SheetRequest) -> JSONResponse:
    with STATE.lock:
        if STATE.running:
            raise HTTPException(status_code=409, detail="ไม่สามารถเปลี่ยน Sheet ระหว่างกำลังรันได้")
        selected = STATE.selected_path
        prev_name = STATE.validation["file_name"] if STATE.validation else None

    if not selected or not selected.exists():
        raise HTTPException(status_code=400, detail="กรุณาเลือกไฟล์ Excel ก่อน")

    val = validate_excel_file(selected, sheet_name=payload.sheet_name)
    if prev_name:
        val["file_name"] = prev_name
    with STATE.lock:
        STATE.validation = val

    return JSONResponse(STATE.snapshot())


@app.post("/api/run")
def start_run(req: RunRequest) -> JSONResponse:
    if req.start_row < 1:
        raise HTTPException(status_code=400, detail="แถวเริ่มต้นต้องมากกว่าหรือเท่ากับ 1")
    if req.limit is not None and req.limit < 1:
        raise HTTPException(status_code=400, detail="จำนวนจำกัดต้องมากกว่าหรือเท่ากับ 1")

    with STATE.lock:
        if STATE.running:
            raise HTTPException(status_code=409, detail="บอทกำลังทำงานอยู่แล้ว")
        if not STATE.validation or not STATE.validation["ok"] or not STATE.selected_path:
            raise HTTPException(status_code=400, detail="กรุณาเลือกไฟล์ Excel ที่ผ่านการตรวจสอบก่อนเริ่มทำงาน")

        display_name = Path(STATE.validation["file_name"]).stem
        suffix = "results" if req.commit else "dryrun"
        OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
        csv_out = OUTPUTS_DIR / f"{display_name}_{suffix}.csv"
        audit_out = OUTPUTS_DIR / f"{display_name}_{suffix}_audit.jsonl"

        rows_copy = list(STATE.validation["valid_rows"])
        excel_path = STATE.selected_path
        sheet_name = STATE.validation["sheet_name"]

        STATE.reset_run_state()
        STATE.running = True
        STATE.phase = "starting"
        STATE.status_text = "กำลังเตรียมเปิดเบราว์เซอร์ Chrome"
        STATE.csv_out = csv_out
        STATE.stop_event.clear()

    def worker() -> None:
        try:
            run_batch(
                excel_path=excel_path,
                start_row=req.start_row,
                limit=req.limit,
                commit=req.commit,
                resume=req.resume,
                headless=req.headless,
                sheet_name=sheet_name,
                rows_override=rows_copy,
                results_csv=csv_out,
                audit_jsonl=audit_out,
                stop_event=STATE.stop_event,
                on_event=_on_bot_event,
            )
        except Exception as exc:
            with STATE.lock:
                STATE.running = False
                STATE.phase = "error"
                STATE.error_message = str(exc)
                STATE.status_text = f"เกิดข้อผิดพลาด: {exc}"

    t = threading.Thread(target=worker, daemon=True)
    with STATE.lock:
        STATE.worker = t
    t.start()
    return JSONResponse(STATE.snapshot())


@app.post("/api/stop")
def stop_run() -> JSONResponse:
    with STATE.lock:
        if not STATE.running:
            return JSONResponse(STATE.snapshot())
        STATE.stop_event.set()
        STATE.status_text = "กำลังรอจบรายการปัจจุบันแล้วจะหยุด"
    return JSONResponse(STATE.snapshot())


@app.post("/api/session/clear")
def clear_session() -> JSONResponse:
    with STATE.lock:
        if STATE.running:
            raise HTTPException(status_code=409, detail="ไม่สามารถล้าง Session ระหว่างกำลังทำงานได้")
        DEFAULT_STATE_PATH.unlink(missing_ok=True)
        STATE.user_label = ""
        STATE.hcode = ""
    return JSONResponse(STATE.snapshot())


@app.get("/api/download-result")
def download_result() -> FileResponse:
    with STATE.lock:
        csv_path = STATE.csv_out
    if not csv_path or not csv_path.exists():
        raise HTTPException(status_code=404, detail="ยังไม่มีไฟล์ผลลัพธ์")
    return FileResponse(path=csv_path, filename=csv_path.name, media_type="text/csv; charset=utf-8")


@app.post("/api/open-outputs")
def open_outputs_folder() -> JSONResponse:
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    if hasattr(os, "startfile"):
        os.startfile(OUTPUTS_DIR)
    return JSONResponse({"ok": True, "path": str(OUTPUTS_DIR)})


def find_free_port(preferred: int = 8765) -> int:
    for port in range(preferred, preferred + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    return preferred


def main() -> None:
    WEB_UI_DIR.mkdir(parents=True, exist_ok=True)
    port = find_free_port(8765)
    url = f"http://127.0.0.1:{port}"
    print(f"[WEB] เปิดหน้าเว็บที่ {url} (เวอร์ชัน {__version__})")
    threading.Timer(0.9, lambda: webbrowser.open(url)).start()
    uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning")


if __name__ == "__main__":
    main()
