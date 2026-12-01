"""User-friendly Tkinter Desktop GUI for KTB 2-Step Automation."""

import os
import queue
import threading
import tkinter as tk
from pathlib import Path

from app_paths import BUNDLE_DIR, DATA_DIR
from tkinter import filedialog, messagebox, ttk

from excel_validator import validate_excel_file
from ktb_client import DEFAULT_STATE_PATH
from run_bot import run_batch

OUTPUTS_DIR = DATA_DIR.joinpath("outputs")


class AutoFundsApp:
    """Desktop GUI where the user picks an Excel file, inspects validation, and runs the bot."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("KTB Health Platform - ระบบช่วยบันทึกข้อมูลอัตโนมัติ")
        for icon_base in (BUNDLE_DIR, DATA_DIR):
            icon = icon_base / "assets" / "app.ico"
            if icon.exists():
                self.root.iconbitmap(default=str(icon))
                break
        self.root.geometry("980x760")
        self.root.minsize(880, 680)

        self.validation: dict | None = None
        self.selected_path: Path | None = None
        self.last_csv_out: Path | None = None
        self.worker_thread: threading.Thread | None = None
        self.stop_event = threading.Event()
        self.events: queue.Queue[dict] = queue.Queue()

        self.file_var = tk.StringVar(value="ยังไม่ได้เลือกไฟล์ Excel")
        self.sheet_var = tk.StringVar(value="")
        self.status_banner_var = tk.StringVar(value="กรุณาเลือกไฟล์ Excel (.xlsx) เพื่อเริ่มต้นตรวจสอบข้อมูล")
        self.stats_var = tk.StringVar(value="")
        self.mode_var = tk.StringVar(value="dryrun")
        self.resume_var = tk.BooleanVar(value=True)
        self.headless_var = tk.BooleanVar(value=False)
        self.start_row_var = tk.StringVar(value="2")
        self.limit_var = tk.StringVar(value="")
        self.run_status_var = tk.StringVar(value="พร้อมทำงาน")
        self.counters_var = tk.StringVar(value="DONE: 0  |  SKIP: 0  |  PARTIAL: 0  |  ERR: 0  |  DRY-RUN: 0")

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(120, self._poll_events)

    def _build_ui(self) -> None:
        pad = {"padx": 12, "pady": 6}
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")

        # --- Section 1: Select & Validate Excel ---
        sec1 = ttk.LabelFrame(self.root, text=" 1. เลือกไฟล์ Excel และตรวจสอบความถูกต้อง ", padding=10)
        sec1.pack(fill="x", **pad)

        top_row = ttk.Frame(sec1)
        top_row.pack(fill="x")
        ttk.Button(top_row, text="เลือกไฟล์ Excel (.xlsx)...", command=self._choose_file).pack(side="left")
        ttk.Label(top_row, textvariable=self.file_var, foreground="#0f172a").pack(side="left", padx=(10, 12))

        ttk.Label(top_row, text="Sheet:").pack(side="right", padx=(6, 4))
        self.sheet_combo = ttk.Combobox(top_row, textvariable=self.sheet_var, state="disabled", width=26)
        self.sheet_combo.pack(side="right")
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_sheet_changed)

        self.banner_label = tk.Label(
            sec1,
            textvariable=self.status_banner_var,
            anchor="w",
            justify="left",
            bg="#e2e8f0",
            fg="#1e293b",
            padx=10,
            pady=6,
            font=("Segoe UI", 10, "bold"),
        )
        self.banner_label.pack(fill="x", pady=(8, 4))
        ttk.Label(sec1, textvariable=self.stats_var, foreground="#334155").pack(fill="x")

        # Preview Notebook (Valid sample vs Issues)
        self.preview_tabs = ttk.Notebook(sec1)
        self.preview_tabs.pack(fill="both", expand=True, pady=(6, 0))

        valid_tab = ttk.Frame(self.preview_tabs)
        issue_tab = ttk.Frame(self.preview_tabs)
        self.preview_tabs.add(valid_tab, text="ตัวอย่างข้อมูลที่พร้อมส่ง")
        self.preview_tabs.add(issue_tab, text="ปัญหา / คำเตือนที่พบ")

        self.preview_tree = self._make_tree(
            valid_tab,
            columns=("row", "vn", "cid", "ptname", "date", "labs"),
            headings=("แถว", "VN", "เลขบัตร (CID)", "ชื่อ-สกุล", "วันที่บริการ", "แล็บที่ตรวจพบ"),
            widths=(55, 110, 120, 190, 100, 320),
            height=5,
        )
        self.issue_text = tk.Text(issue_tab, height=6, wrap="word", state="disabled", font=("Segoe UI", 9))
        self.issue_text.pack(fill="both", expand=True)

        # --- Section 2: Settings ---
        sec2 = ttk.LabelFrame(self.root, text=" 2. ตั้งค่าการทำงาน ", padding=10)
        sec2.pack(fill="x", **pad)

        row_mode = ttk.Frame(sec2)
        row_mode.pack(fill="x")
        ttk.Radiobutton(
            row_mode,
            text="โหมดทดสอบ (Dry-Run — ตรวจสิทธิ์/จำลองผล ไม่บันทึกจริง)",
            variable=self.mode_var,
            value="dryrun",
        ).pack(side="left")
        ttk.Radiobutton(
            row_mode,
            text="โหมดส่งข้อมูลจริง (Commit)",
            variable=self.mode_var,
            value="commit",
        ).pack(side="left", padx=(18, 0))

        ttk.Button(row_mode, text="ล้าง Session / เปลี่ยนผู้ใช้ ThaiD", command=self._clear_session).pack(side="right")

        row_opts = ttk.Frame(sec2)
        row_opts.pack(fill="x", pady=(8, 0))
        ttk.Checkbutton(
            row_opts,
            text="ทำต่อจากเดิม (ข้าม VN ที่เคย DONE/SKIP แล้ว)",
            variable=self.resume_var,
        ).pack(side="left")
        ttk.Checkbutton(
            row_opts,
            text="ซ่อนหน้าต่าง Chrome หลังสแกน ThaiD",
            variable=self.headless_var,
        ).pack(side="left", padx=(16, 0))

        ttk.Label(row_opts, text="เริ่มแถวที่:").pack(side="left", padx=(20, 4))
        ttk.Entry(row_opts, textvariable=self.start_row_var, width=6).pack(side="left")
        ttk.Label(row_opts, text="จำกัดจำนวน (ว่าง=ทั้งหมด):").pack(side="left", padx=(12, 4))
        ttk.Entry(row_opts, textvariable=self.limit_var, width=8).pack(side="left")

        # --- Section 3: Run & Live Progress ---
        sec3 = ttk.LabelFrame(self.root, text=" 3. สั่งทำงานและติดตามผล ", padding=10)
        sec3.pack(fill="both", expand=True, **pad)

        btn_row = ttk.Frame(sec3)
        btn_row.pack(fill="x")
        self.start_btn = ttk.Button(btn_row, text="เริ่มทำงาน", command=self._start_run, state="disabled")
        self.start_btn.pack(side="left")
        self.stop_btn = ttk.Button(btn_row, text="หยุดหลังจบรายปัจจุบัน", command=self._stop_run, state="disabled")
        self.stop_btn.pack(side="left", padx=(8, 0))

        self.open_file_btn = ttk.Button(btn_row, text="เปิดไฟล์ผลลัพธ์ (.csv)", command=self._open_result_file, state="disabled")
        self.open_file_btn.pack(side="right")
        ttk.Button(btn_row, text="เปิดโฟลเดอร์ outputs", command=self._open_outputs_dir).pack(side="right", padx=(0, 8))

        self.progress = ttk.Progressbar(sec3, mode="determinate")
        self.progress.pack(fill="x", pady=(8, 4))

        status_line = ttk.Frame(sec3)
        status_line.pack(fill="x")
        ttk.Label(status_line, textvariable=self.run_status_var, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Label(status_line, textvariable=self.counters_var, foreground="#0f172a").pack(side="right")

        self.log_tree = self._make_tree(
            sec3,
            columns=("row", "ptname", "s1", "s2", "final", "detail"),
            headings=("แถว", "ชื่อ-สกุล", "Step 1", "Step 2", "ผลลัพธ์", "รายละเอียด"),
            widths=(55, 180, 90, 90, 80, 390),
            height=8,
        )

    @staticmethod
    def _make_tree(parent: tk.Widget, columns: tuple[str, ...], headings: tuple[str, ...], widths: tuple[int, ...], height: int) -> ttk.Treeview:
        wrap = ttk.Frame(parent)
        wrap.pack(fill="both", expand=True, pady=(4, 0))
        tree = ttk.Treeview(wrap, columns=columns, show="headings", height=height)
        for col, head, w in zip(columns, headings, widths):
            tree.heading(col, text=head)
            tree.column(col, width=w, anchor="w")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        return tree

    def _choose_file(self) -> None:
        chosen = filedialog.askopenfilename(
            title="เลือกไฟล์ Excel ข้อมูลผู้รับบริการ",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not chosen:
            return
        self.selected_path = Path(chosen)
        self.file_var.set(self.selected_path.name)
        self._run_validation(sheet_name=None)

    def _on_sheet_changed(self, _event=None) -> None:
        if self.selected_path:
            self._run_validation(sheet_name=self.sheet_var.get())

    def _run_validation(self, sheet_name: str | None) -> None:
        if not self.selected_path:
            return
        res = validate_excel_file(self.selected_path, sheet_name=sheet_name)
        self.validation = res

        sheets = res.get("sheets") or []
        self.sheet_combo.configure(values=sheets, state="readonly" if sheets else "disabled")
        if res.get("sheet_name"):
            self.sheet_var.set(res["sheet_name"])

        for item in self.preview_tree.get_children():
            self.preview_tree.delete(item)

        if res["ok"]:
            valid_rows = res["valid_rows"]
            invalid_rows = res["invalid_rows"]
            st = res["stats"]
            if res["warnings"]:
                self.banner_label.configure(bg="#fef3c7", fg="#92400e")
                self.status_banner_var.set(f"ผ่านการตรวจสอบ (มีคำเตือน): พร้อมทำงาน {len(valid_rows)} รายการ")
            else:
                self.banner_label.configure(bg="#dcfce7", fg="#166534")
                self.status_banner_var.set(f"ผ่านการตรวจสอบ: พร้อมทำงาน {len(valid_rows)} รายการ")

            self.stats_var.set(
                f"ทั้งหมด {res['total_rows']} แถว | ใช้ได้ {len(valid_rows)} | ข้าม/ไม่สมบูรณ์ {len(invalid_rows)} "
                f"| พบค่า FPG (S03): {st['s03_count']} | พบ Cholesterol+HDL (S04): {st['s04_count']}"
            )
            for row in valid_rows[:20]:
                labs_str = ", ".join(f"{k}={v}" for k, v in row["labs"].items()) or "-"
                self.preview_tree.insert("", "end", values=(
                    row["_excel_row"], row["vn"], row["cid"], row["ptname"], row["service_date"], labs_str
                ))
            self.start_btn.configure(state="normal")
        else:
            self.banner_label.configure(bg="#fee2e2", fg="#991b1b")
            self.status_banner_var.set("ไฟล์ไม่ผ่านการตรวจสอบ — กรุณาแก้ไขหรือเลือกไฟล์ใหม่")
            self.stats_var.set(" | ".join(res["errors"]))
            self.start_btn.configure(state="disabled")

        issue_lines: list[str] = []
        for err in res["errors"]:
            issue_lines.append(f"[ข้อผิดพลาด] {err}")
        for warn in res["warnings"]:
            issue_lines.append(f"[คำเตือน] {warn}")
        for inv in res["invalid_rows"][:50]:
            issue_lines.append(f"  - แถว {inv['excel_row']} ({inv['ptname'] or inv['vn'] or '-'}): {inv['reason']}")
        if len(res["invalid_rows"]) > 50:
            issue_lines.append(f"  ... และอีก {len(res['invalid_rows']) - 50} แถว")
        if not issue_lines:
            issue_lines.append("ไม่พบข้อผิดพลาดหรือคำเตือน ข้อมูลครบถ้วนพร้อมใช้งาน")

        self.issue_text.configure(state="normal")
        self.issue_text.delete("1.0", "end")
        self.issue_text.insert("1.0", "\n".join(issue_lines))
        self.issue_text.configure(state="disabled")
        if not res["ok"]:
            self.preview_tabs.select(1)
        else:
            self.preview_tabs.select(0)

    def _clear_session(self) -> None:
        if DEFAULT_STATE_PATH.exists():
            if not messagebox.askyesno("ยืนยัน", "ต้องการล้างข้อมูลการล็อกอิน ThaiD เดิมเพื่อสแกนใหม่ใช่หรือไม่?"):
                return
            DEFAULT_STATE_PATH.unlink(missing_ok=True)
            messagebox.showinfo("สำเร็จ", "ล้าง Session เรียบร้อย รอบถัดไประบบจะเปิดหน้าสแกน ThaiD ใหม่")
        else:
            messagebox.showinfo("แจ้งเตือน", "ยังไม่มีข้อมูล Session ที่บันทึกไว้")

    def _parse_int(self, raw: str, name: str, default: int | None = None) -> int | None:
        text = raw.strip()
        if not text:
            return default
        val = int(text)
        if val < 1:
            raise ValueError(f"{name} ต้องมากกว่า 0")
        return val

    def _start_run(self) -> None:
        if not self.validation or not self.validation["ok"]:
            return
        if self.worker_thread and self.worker_thread.is_alive():
            return

        try:
            start_row = self._parse_int(self.start_row_var.get(), "เริ่มแถวที่", default=2) or 2
            limit = self._parse_int(self.limit_var.get(), "จำกัดจำนวน", default=None)
        except ValueError as exc:
            messagebox.showerror("ค่าตั้งค่าไม่ถูกต้อง", str(exc))
            return

        commit = self.mode_var.get() == "commit"
        if commit:
            ok = messagebox.askyesno(
                "ยืนยันการส่งข้อมูลจริง",
                f"กำลังจะส่งข้อมูลจริง (Commit) จากไฟล์:\n{self.selected_path.name}\n\nต้องการดำเนินการต่อหรือไม่?",
            )
            if not ok:
                return

        stem = self.selected_path.stem
        suffix = "results" if commit else "dryrun"
        OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
        csv_out = OUTPUTS_DIR / f"{stem}_{suffix}.csv"
        audit_out = OUTPUTS_DIR / f"{stem}_{suffix}_audit.jsonl"
        self.last_csv_out = csv_out

        for item in self.log_tree.get_children():
            self.log_tree.delete(item)
        self.progress.configure(value=0, maximum=1)
        self.counters_var.set("DONE: 0  |  SKIP: 0  |  PARTIAL: 0  |  ERR: 0  |  DRY-RUN: 0")
        self.run_status_var.set("กำลังเตรียมเปิดเบราว์เซอร์...")
        self.stop_event.clear()

        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.open_file_btn.configure(state="disabled")

        rows_copy = list(self.validation["valid_rows"])
        resume = self.resume_var.get()
        headless = self.headless_var.get()
        excel_path = self.selected_path
        sheet_name = self.sheet_var.get() or None

        def worker() -> None:
            try:
                run_batch(
                    excel_path=excel_path,
                    start_row=start_row,
                    limit=limit,
                    commit=commit,
                    resume=resume,
                    headless=headless,
                    sheet_name=sheet_name,
                    rows_override=rows_copy,
                    results_csv=csv_out,
                    audit_jsonl=audit_out,
                    stop_event=self.stop_event,
                    on_event=self.events.put,
                )
            except Exception as exc:
                self.events.put({"type": "error", "message": str(exc)})

        self.worker_thread = threading.Thread(target=worker, daemon=True)
        self.worker_thread.start()

    def _stop_run(self) -> None:
        self.stop_event.set()
        self.stop_btn.configure(state="disabled")
        self.run_status_var.set("กำลังรอจบรายการปัจจุบันแล้วจะหยุด...")

    def _poll_events(self) -> None:
        while True:
            try:
                ev = self.events.get_nowait()
            except queue.Empty:
                break
            self._handle_event(ev)
        self.root.after(120, self._poll_events)

    def _handle_event(self, ev: dict) -> None:
        et = ev.get("type")
        if et == "start":
            total = max(ev.get("total", 0), 1)
            self.progress.configure(maximum=total, value=0)
            skipped = ev.get("skipped_resume", 0)
            extra = f" (ข้ามที่เคยทำแล้ว {skipped} ราย)" if skipped else ""
            self.run_status_var.set(f"เตรียมประมวลผล {ev.get('total', 0)} รายการ{extra}")
        elif et == "login_waiting":
            self.run_status_var.set("กำลังตรวจสอบ/ล็อกอิน KTB (หากขึ้น QR ให้สแกน ThaiD บน Chrome)...")
        elif et == "login_ok":
            self.run_status_var.set(f"ล็อกอินสำเร็จ: {ev.get('user')} (หน่วย {ev.get('hCode')})")
        elif et == "row_start":
            self.run_status_var.set(f"[{ev['index']}/{ev['total']}] แถว {ev['excel_row']}: {ev['ptname']}")
        elif et == "row_done":
            self.progress.configure(value=ev["index"])
            c = ev["counts"]
            self.counters_var.set(
                f"DONE: {c.get('DONE', 0)}  |  SKIP: {c.get('SKIP', 0)}  |  "
                f"PARTIAL: {c.get('PARTIAL', 0)}  |  ERR: {c.get('ERR', 0)}  |  DRY-RUN: {c.get('DRY_RUN', 0)}"
            )
            lr = ev["log_row"]
            detail = lr.get("reason") or lr.get("step2_answers") or lr.get("step1_answers") or ""
            self.log_tree.insert(
                "",
                0,
                values=(
                    lr.get("excel_row"),
                    lr.get("excel_ptname"),
                    lr.get("step1_status"),
                    lr.get("step2_status"),
                    lr.get("final_status"),
                    detail[:120],
                ),
            )
        elif et == "finished":
            self.start_btn.configure(state="normal")
            self.stop_btn.configure(state="disabled")
            if self.last_csv_out and self.last_csv_out.exists():
                self.open_file_btn.configure(state="normal")
            if ev.get("stopped"):
                self.run_status_var.set(f"หยุดตามคำขอ (ทำไปแล้ว {ev['processed']}/{ev['total']} ราย)")
            elif ev.get("total", 0) == 0:
                self.run_status_var.set("ไม่มีรายการใหม่ที่ต้องทำ (อาจทำครบแล้วในโหมด Resume)")
            else:
                self.run_status_var.set(f"เสร็จสิ้น! ประมวลผลครบ {ev['processed']} รายการ")
                messagebox.showinfo("เสร็จสิ้น", f"ทำงานเสร็จแล้ว {ev['processed']} รายการ\nบันทึกผลที่:\n{ev.get('csv_out')}")
        elif et == "error":
            self.start_btn.configure(state="normal")
            self.stop_btn.configure(state="disabled")
            self.run_status_var.set(f"เกิดข้อผิดพลาด: {ev.get('message')}")
            messagebox.showerror("เกิดข้อผิดพลาด", ev.get("message", "Unknown error"))

    def _open_result_file(self) -> None:
        if self.last_csv_out and self.last_csv_out.exists():
            os.startfile(self.last_csv_out)

    def _open_outputs_dir(self) -> None:
        OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
        os.startfile(OUTPUTS_DIR)

    def _on_close(self) -> None:
        if self.worker_thread and self.worker_thread.is_alive():
            if not messagebox.askyesno("กำลังทำงานอยู่", "บอทยังทำงานไม่เสร็จ ต้องการสั่งหยุดและปิดหน้าต่างหรือไม่?"):
                return
            self.stop_event.set()
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    AutoFundsApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
