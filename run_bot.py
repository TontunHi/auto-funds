"""Main 2-step KTB automation runner (Step 1 backward booking + Step 2 medical result)."""

import argparse
import csv
import json
import threading
import time
from collections.abc import Callable
from datetime import datetime
from pathlib import Path

from app_paths import DATA_DIR

from ktb_client import KtbSession
from phase1_probe import EXCEL_PATH, read_excel_rows
from step1_booking import check_step1_patient
from step2_medical_result import run_step2_patient, thai_fiscal_year

RESULTS_CSV = DATA_DIR.joinpath("bot_results.csv")
AUDIT_JSONL = DATA_DIR.joinpath("bot_audit.jsonl")

CSV_FIELDS = [
    "excel_row",
    "vn",
    "cid",
    "hn",
    "excel_ptname",
    "nhso_name",
    "pttypename",
    "mainInscl",
    "hospmain",
    "service_date",
    "fiscal_year",
    "labname",
    "step1_status",
    "step1_items",
    "step1_answers",
    "step2_status",
    "step2_items",
    "step2_answers",
    "final_status",
    "reason",
    "updated_at",
]


def load_completed_vns(csv_path: Path = RESULTS_CSV, jsonl_path: Path = AUDIT_JSONL) -> set[str]:
    """Return VN keys already finished (DONE or SKIP) from CSV and JSONL so --resume skips them."""
    done: set[str] = set()
    if csv_path.exists():
        with csv_path.open("r", newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                if row.get("final_status") in ("DONE", "SKIP"):
                    done.add(str(row.get("vn") or ""))
    if jsonl_path.exists():
        with jsonl_path.open("r", encoding="utf-8") as f:
            for line in f:
                if not line.strip():
                    continue
                summary = json.loads(line).get("summary") or {}
                if summary.get("final_status") in ("DONE", "SKIP"):
                    done.add(str(summary.get("vn") or ""))
    return done


def summarize_step1(s1: dict) -> tuple[str, str]:
    actions = s1.get("actions") or []
    items = ",".join(a.get("subItemNo", "") for a in actions)
    answers = " | ".join(
        f"{a.get('subItemNo')}:{' / '.join(a.get('health_condition') or []) or 'ไม่มีเงื่อนไข'}"
        for a in actions
    )
    return items, answers


def summarize_step2(s2: dict | None) -> tuple[str, str]:
    if not s2:
        return "", ""
    items_list = s2.get("items") or []
    items = ",".join(it.get("subItemNo", "") for it in items_list)
    parts = []
    for it in items_list:
        ans = it.get("answers")
        if ans is not None:
            clean_ans = {k: v for k, v in ans.items() if k != "medicalId" and v is not None}
            parts.append(f"{it.get('subItemNo')}:{json.dumps(clean_ans, ensure_ascii=False)}")
        elif it.get("reason"):
            parts.append(f"{it.get('subItemNo')}:SKIP({it.get('reason')})")
    return items, " | ".join(parts)


def format_log_row(row: dict, s1: dict, s2: dict | None, commit: bool) -> dict:
    s1_status = s1.get("status", "ERR")
    s2_status = s2.get("status", "NOT_RUN") if s2 else "NOT_RUN"
    s1_items, s1_answers = summarize_step1(s1)
    s2_items, s2_answers = summarize_step2(s2)

    reasons = [r for r in (s1.get("reason"), s2.get("reason") if s2 else None) if r]
    if s2:
        reasons.extend(
            f"{it.get('subItemNo')}:{it.get('reason')}"
            for it in (s2.get("items") or [])
            if it.get("reason")
        )

    if not commit:
        final_status = "SKIP" if (s1_status == "SKIP" and s2_status in ("SKIP", "NOT_RUN")) else "DRY_RUN"
    elif s1_status == "ERR" or s2_status == "ERR":
        final_status = "ERR"
    elif s2_status == "OK":
        final_status = "DONE"
    elif s2_status == "PARTIAL_OK":
        final_status = "PARTIAL"
    elif s1_status == "SKIP" and s2_status == "SKIP":
        final_status = "SKIP"
    elif s1_status == "OK" and s2_status == "SKIP":
        final_status = "PARTIAL"
    else:
        final_status = "ERR"

    return {
        "excel_row": row.get("_excel_row"),
        "vn": row.get("vn"),
        "cid": str(row.get("cid", "")).replace(" ", "").strip(),
        "hn": row.get("hn"),
        "excel_ptname": row.get("ptname"),
        "nhso_name": s1.get("nhso_name", ""),
        "pttypename": row.get("pttypename"),
        "mainInscl": s1.get("mainInscl", ""),
        "hospmain": row.get("hospmain"),
        "service_date": row.get("service_date"),
        "fiscal_year": s1.get("fiscal_year") or thai_fiscal_year(row["service_date"]),
        "labname": row.get("labname"),
        "step1_status": s1_status,
        "step1_items": s1_items,
        "step1_answers": s1_answers,
        "step2_status": s2_status,
        "step2_items": s2_items,
        "step2_answers": s2_answers,
        "final_status": final_status,
        "reason": " ; ".join(dict.fromkeys(reasons)),
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }


def append_csv_row(log_row: dict, csv_path: Path = RESULTS_CSV) -> None:
    target = csv_path
    try:
        new_file = not target.exists()
        with target.open("a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
            if new_file:
                writer.writeheader()
            writer.writerow(log_row)
    except PermissionError:
        target = csv_path.with_name(f"{csv_path.stem}_fallback.csv")
        print(f"   [LOG] {csv_path.name} ถูกเปิดใช้งานอยู่ (เช่นใน Excel) -> บันทึกสำรองลง {target.name}")
        new_file = not target.exists()
        with target.open("a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
            if new_file:
                writer.writeheader()
            writer.writerow(log_row)


def append_audit(record: dict, jsonl_path: Path = AUDIT_JSONL) -> None:
    with jsonl_path.open("a", encoding="utf-8") as f:
        f.write(json.dumps(record, ensure_ascii=False) + "\n")


_HUD_JS = """(st) => {
  let box = document.getElementById('ktb-bot-hud');
  if (!box) {
    box = document.createElement('div');
    box.id = 'ktb-bot-hud';
    box.style.cssText = 'position:fixed;top:16px;right:16px;width:480px;max-height:90vh;overflow:auto;z-index:999999;background:#0f172a;color:#f8fafc;border:2px solid #38bdf8;border-radius:12px;padding:14px;font-family:sans-serif;font-size:13px;box-shadow:0 12px 32px rgba(0,0,0,.45)';
    document.body.appendChild(box);
  }
  const esc = (s) => String(s ?? '').replace(/[&<>]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
  const rows = (st.recent || []).map(r =>
    `<tr style="border-top:1px solid #334155"><td>${esc(r.row)}</td><td>${esc(r.name)}</td><td><b>${esc(r.status)}</b></td><td style="font-size:11px;color:#cbd5e1">${esc(r.detail)}</td></tr>`
  ).join('');
  box.innerHTML = `
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px">
      <b style="font-size:15px;color:#38bdf8">KTB 2-Step Bot (${esc(st.mode)})</b>
      <span>${esc(st.progress)}</span>
    </div>
    <div style="display:flex;gap:10px;margin-bottom:10px;font-size:12px">
      <span style="color:#4ade80">DONE: ${st.counts.DONE || 0}</span>
      <span style="color:#facc15">SKIP: ${st.counts.SKIP || 0}</span>
      <span style="color:#fb923c">PARTIAL: ${st.counts.PARTIAL || 0}</span>
      <span style="color:#f87171">ERR: ${st.counts.ERR || 0}</span>
    </div>
    <div style="background:#1e293b;padding:8px 10px;border-radius:8px;margin-bottom:10px">
      <div><b>กำลังทำ:</b> ${esc(st.current)}</div>
      <div style="color:#94a3b8;font-size:12px;margin-top:4px">${esc(st.action)}</div>
    </div>
    <table style="width:100%;border-collapse:collapse;font-size:12px">
      <thead><tr style="color:#94a3b8;text-align:left"><th>แถว</th><th>ชื่อ</th><th>ผล</th><th>รายละเอียด</th></tr></thead>
      <tbody>${rows}</tbody>
    </table>`;
}"""


def update_browser_hud(ktb: KtbSession, state: dict) -> None:
    """Render live progress inside the visible Chrome window when running headed."""
    if ktb.headless or not ktb.page:
        return
    try:
        ktb.page.evaluate(_HUD_JS, state)
    except Exception:
        pass


def _emit(on_event: Callable[[dict], None] | None, event_type: str, **data) -> None:
    if on_event:
        on_event({"type": event_type, **data})


def run_batch(
    excel_path: Path = EXCEL_PATH,
    start_row: int = 2,
    limit: int | None = None,
    commit: bool = False,
    resume: bool = False,
    headless: bool = False,
    delay: float = 0.5,
    sheet_name: str | None = None,
    rows_override: list[dict] | None = None,
    results_csv: Path | None = None,
    audit_jsonl: Path | None = None,
    stop_event: threading.Event | None = None,
    on_event: Callable[[dict], None] | None = None,
) -> dict:
    source_rows = rows_override if rows_override is not None else read_excel_rows(excel_path, sheet_name=sheet_name)
    rows = [r for r in source_rows if r["_excel_row"] >= start_row]

    csv_out = results_csv or (RESULTS_CSV if commit else DATA_DIR.joinpath("bot_dryrun.csv"))
    audit_out = audit_jsonl or (AUDIT_JSONL if commit else DATA_DIR.joinpath("bot_dryrun_audit.jsonl"))
    csv_out.parent.mkdir(parents=True, exist_ok=True)
    audit_out.parent.mkdir(parents=True, exist_ok=True)

    skipped_resume = 0
    if resume:
        done_vns = load_completed_vns(csv_path=csv_out, jsonl_path=audit_out)
        if results_csv is not None:
            done_vns |= load_completed_vns(csv_path=RESULTS_CSV, jsonl_path=AUDIT_JSONL)
        before_count = len(rows)
        rows = [r for r in rows if str(r.get("vn") or "") not in done_vns]
        skipped_resume = before_count - len(rows)
    if limit is not None:
        rows = rows[:limit]

    counts = {"DONE": 0, "SKIP": 0, "PARTIAL": 0, "ERR": 0, "DRY_RUN": 0}
    print(f"[BOT] เริ่มทำงาน {len(rows)} รายการ (commit={commit}, headless={headless}, resume={resume})")
    _emit(on_event, "start", total=len(rows), skipped_resume=skipped_resume, csv_out=str(csv_out))
    if not rows:
        summary = {"processed": 0, "total": 0, "skipped_resume": skipped_resume, "counts": counts, "stopped": False, "csv_out": str(csv_out)}
        _emit(on_event, "finished", **summary)
        return summary

    stopped = False
    processed = 0
    with KtbSession(headless=headless) as ktb:
        _emit(on_event, "login_waiting")
        profile = ktb.ensure_login()
        user_label = f"{profile.get('name', '')} {profile.get('lastName', '')}".strip()
        print(f"[BOT] ผู้ใช้งาน: {user_label} (hCode={profile.get('hCode')})")
        _emit(on_event, "login_ok", user=user_label, hCode=profile.get("hCode"))

        recent: list[dict] = []
        mode_label = "COMMIT" if commit else "DRY-RUN"

        for idx, row in enumerate(rows, start=1):
            if stop_event and stop_event.is_set():
                stopped = True
                break

            ktb.heartbeat(interval_sec=120.0)
            cid = str(row["cid"]).replace(" ", "").strip()
            print(f"[{idx}/{len(rows)}] Row {row['_excel_row']} | {row['ptname']} ({cid}) | {row['service_date']} ...", flush=True)
            _emit(
                on_event,
                "row_start",
                index=idx,
                total=len(rows),
                excel_row=row["_excel_row"],
                ptname=row["ptname"],
                cid=cid,
                service_date=row["service_date"],
            )
            update_browser_hud(ktb, {
                "mode": mode_label,
                "progress": f"{idx}/{len(rows)}",
                "counts": counts,
                "current": f"Row {row['_excel_row']} | {row['ptname']} ({cid})",
                "action": f"วันที่ {row['service_date']} | Labs: {row['labname']}",
                "recent": recent,
            })

            s2 = None
            try:
                s1 = check_step1_patient(ktb, profile, row, main_item_no="25", commit=commit)
                # Always check Step 2 if Step 1 succeeded OR if patient already had Step 1 done previously
                if s1.get("status") in ("OK", "SKIP", "DRY_RUN"):
                    s2 = run_step2_patient(ktb, row, commit=commit)
            except Exception as exc:
                s1 = {"status": "ERR", "reason": f"Exception: {exc}"}

            log_row = format_log_row(row, s1, s2, commit=commit)
            append_audit({"summary": log_row, "step1": s1, "step2": s2}, jsonl_path=audit_out)
            append_csv_row(log_row, csv_path=csv_out)
            processed += 1
            print(f"   -> {log_row['final_status']} | S1={log_row['step1_status']}({log_row['step1_items']}) | S2={log_row['step2_status']}({log_row['step2_items']}) | {log_row['reason']}")

            counts[log_row["final_status"]] = counts.get(log_row["final_status"], 0) + 1
            detail = log_row["step2_answers"] or log_row["step1_answers"] or log_row["reason"]
            recent.insert(0, {
                "row": row["_excel_row"],
                "name": row["ptname"],
                "status": log_row["final_status"],
                "detail": detail[:90],
            })
            recent = recent[:8]
            _emit(
                on_event,
                "row_done",
                index=idx,
                total=len(rows),
                counts=dict(counts),
                log_row=log_row,
            )
            update_browser_hud(ktb, {
                "mode": mode_label,
                "progress": f"{idx}/{len(rows)}",
                "counts": counts,
                "current": f"Row {row['_excel_row']} | {row['ptname']} ({cid})",
                "action": f"เสร็จ: {log_row['final_status']} | {detail[:100]}",
                "recent": recent,
            })

            if delay > 0 and idx < len(rows):
                if stop_event and stop_event.wait(delay):
                    stopped = True
                    break

    summary = {
        "processed": processed,
        "total": len(rows),
        "skipped_resume": skipped_resume,
        "counts": counts,
        "stopped": stopped,
        "csv_out": str(csv_out),
    }
    _emit(on_event, "finished", **summary)
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="KTB 2-Step Automation Runner (Step 1 + Step 2)")
    parser.add_argument("--excel", type=Path, default=EXCEL_PATH, help="Path to Excel file")
    parser.add_argument("--start-row", type=int, default=2, help="First Excel row to process (default: 2)")
    parser.add_argument("--limit", type=int, default=None, help="Max patients to process in this run")
    parser.add_argument("--commit", action="store_true", help="Write real changes (omit for dry-run)")
    parser.add_argument("--resume", action="store_true", help="Skip VN already marked DONE/SKIP in bot_results.csv")
    parser.add_argument("--headless", action="store_true", help="Run browser headless (pops up only for ThaiD QR)")
    parser.add_argument("--delay", type=float, default=0.5, help="Delay seconds between patients (default: 0.5)")
    args = parser.parse_args()

    run_batch(
        excel_path=args.excel,
        start_row=args.start_row,
        limit=args.limit,
        commit=args.commit,
        resume=args.resume,
        headless=args.headless,
        delay=args.delay,
    )


if __name__ == "__main__":
    main()
