(() => {
  const $ = (id) => document.getElementById(id);

  let currentMode = "dryrun";
  let lastSnapshot = null;
  let pollTimer = null;
  let modalConfirmHandler = null;

  const els = {
    dropzone: $("dropzone"),
    fileInput: $("fileInput"),
    dropzoneTitle: $("dropzoneTitle"),
    dropzoneHint: $("dropzoneHint"),
    sheetSelect: $("sheetSelect"),
    modeDryrunBtn: $("modeDryrunBtn"),
    modeCommitBtn: $("modeCommitBtn"),
    modeHelp: $("modeHelp"),
    resumeCheck: $("resumeCheck"),
    headlessCheck: $("headlessCheck"),
    startRowInput: $("startRowInput"),
    limitInput: $("limitInput"),
    startBtn: $("startBtn"),
    stopBtn: $("stopBtn"),
    clearSessionBtn: $("clearSessionBtn"),
    openOutputsBtn: $("openOutputsBtn"),
    sessionDot: $("sessionDot"),
    sessionText: $("sessionText"),
    overviewTitle: $("overviewTitle"),
    overviewSubtitle: $("overviewSubtitle"),
    validationBadge: $("validationBadge"),
    statTotal: $("statTotal"),
    statValid: $("statValid"),
    statS03: $("statS03"),
    statS04: $("statS04"),
    covOk: $("covOk"),
    covWarn: $("covWarn"),
    covErr: $("covErr"),
    runDot: $("runDot"),
    runStatusText: $("runStatusText"),
    progressRatio: $("progressRatio"),
    progressFill: $("progressFill"),
    downloadBtn: $("downloadBtn"),
    cntDone: $("cntDone"),
    cntSkip: $("cntSkip"),
    cntPartial: $("cntPartial"),
    cntErr: $("cntErr"),
    cntDryrun: $("cntDryrun"),
    tabCountPreview: $("tabCountPreview"),
    tabCountIssues: $("tabCountIssues"),
    tabCountLogs: $("tabCountLogs"),
    previewBody: $("previewBody"),
    issuesBody: $("issuesBody"),
    alertsBox: $("alertsBox"),
    logsBody: $("logsBody"),
    confirmModal: $("confirmModal"),
    modalTitle: $("modalTitle"),
    modalBody: $("modalBody"),
    modalCancelBtn: $("modalCancelBtn"),
    modalConfirmBtn: $("modalConfirmBtn"),
  };

  function esc(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function openConfirm(title, body, onConfirm) {
    els.modalTitle.textContent = title;
    els.modalBody.textContent = body;
    modalConfirmHandler = onConfirm;
    const isAlert = typeof onConfirm !== "function";
    els.modalCancelBtn.classList.toggle("is-hidden", isAlert);
    els.modalConfirmBtn.textContent = isAlert ? "ตกลง" : "ยืนยัน";
    els.confirmModal.classList.remove("is-hidden");
  }

  function closeConfirm() {
    els.confirmModal.classList.add("is-hidden");
    modalConfirmHandler = null;
  }

  els.modalCancelBtn.addEventListener("click", closeConfirm);
  els.confirmModal.addEventListener("click", (e) => {
    if (e.target === els.confirmModal) closeConfirm();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !els.confirmModal.classList.contains("is-hidden")) {
      closeConfirm();
    }
  });
  els.modalConfirmBtn.addEventListener("click", () => {
    const fn = modalConfirmHandler;
    closeConfirm();
    if (fn) fn();
  });

  // Tabs
  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => activateTab(btn.dataset.tab));
  });

  function activateTab(tabName) {
    document.querySelectorAll(".tab-btn").forEach((b) => {
      b.classList.toggle("is-active", b.dataset.tab === tabName);
    });
    $("panelPreview").classList.toggle("is-active", tabName === "preview");
    $("panelIssues").classList.toggle("is-active", tabName === "issues");
    $("panelLogs").classList.toggle("is-active", tabName === "logs");
  }

  // Mode toggle
  function setMode(mode) {
    currentMode = mode;
    els.modeDryrunBtn.classList.toggle("is-active", mode === "dryrun");
    els.modeCommitBtn.classList.toggle("is-active", mode === "commit");
    els.modeHelp.textContent =
      mode === "commit"
        ? "บันทึกข้อมูลรับบริการและผลตรวจลงระบบ KTB จริง"
        : "ตรวจสอบสิทธิ์และจำลองการบันทึกโดยยังไม่ส่งข้อมูลจริง";
  }

  els.modeDryrunBtn.addEventListener("click", () => setMode("dryrun"));
  els.modeCommitBtn.addEventListener("click", () => setMode("commit"));

  // File Upload & Drag-Drop
  els.fileInput.addEventListener("change", () => {
    if (els.fileInput.files && els.fileInput.files[0]) {
      uploadFile(els.fileInput.files[0]);
      els.fileInput.value = "";
    }
  });

  els.dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.dropzone.classList.add("is-dragover");
  });

  els.dropzone.addEventListener("dragleave", () => {
    els.dropzone.classList.remove("is-dragover");
  });

  els.dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    els.dropzone.classList.remove("is-dragover");
    const file = e.dataTransfer?.files?.[0];
    if (file) uploadFile(file);
  });

  async function uploadFile(file) {
    els.dropzoneTitle.textContent = `กำลังตรวจสอบ ${file.name}...`;
    try {
      const resp = await fetch("/api/upload", {
        method: "POST",
        headers: { "X-Filename": encodeURIComponent(file.name) },
        body: file,
      });
      const data = await resp.json();
      if (!resp.ok) {
        throw new Error(data.detail || "อัปโหลดไฟล์ไม่สำเร็จ");
      }
      renderSnapshot(data);
      if (data.validation && !data.validation.ok) {
        activateTab("issues");
      } else {
        activateTab("preview");
      }
    } catch (err) {
      els.dropzoneTitle.textContent = "คลิกเลือกไฟล์ หรือลากไฟล์ .xlsx มาวาง";
      openConfirm("ไม่สามารถอ่านไฟล์ได้", err.message || String(err), null);
    }
  }

  els.sheetSelect.addEventListener("change", async () => {
    const sheetName = els.sheetSelect.value;
    if (!sheetName) return;
    try {
      const resp = await fetch("/api/select-sheet", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ sheet_name: sheetName }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.detail || "เปลี่ยน Sheet ไม่สำเร็จ");
      renderSnapshot(data);
    } catch (err) {
      openConfirm("เปลี่ยน Sheet ไม่สำเร็จ", err.message || String(err), null);
    }
  });

  els.startBtn.addEventListener("click", () => {
    const val = lastSnapshot?.validation;
    if (!val || !val.ok) return;

    const startRow = parseInt(els.startRowInput.value || "2", 10) || 2;
    const limitRaw = (els.limitInput.value || "").trim();
    const limit = limitRaw ? parseInt(limitRaw, 10) : null;

    const payload = {
      commit: currentMode === "commit",
      resume: els.resumeCheck.checked,
      headless: els.headlessCheck.checked,
      start_row: startRow,
      limit: limit,
    };

    if (payload.commit) {
      openConfirm(
        "ยืนยันการส่งข้อมูลจริง",
        `ต้องการส่งข้อมูลจริง (Commit) จากไฟล์\n${val.file_name} (Sheet: ${val.sheet_name})\nจำนวนผู้ป่วยพร้อมส่ง ${val.valid_count} รายการ ใช่หรือไม่`,
        () => triggerRun(payload)
      );
      return;
    }
    triggerRun(payload);
  });

  async function triggerRun(payload) {
    try {
      const resp = await fetch("/api/run", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.detail || "เริ่มทำงานไม่สำเร็จ");
      activateTab("logs");
      renderSnapshot(data);
      ensurePolling();
    } catch (err) {
      openConfirm("เริ่มทำงานไม่สำเร็จ", err.message || String(err), null);
    }
  }

  els.stopBtn.addEventListener("click", async () => {
    els.stopBtn.disabled = true;
    await fetch("/api/stop", { method: "POST" });
    fetchStatus();
  });

  els.clearSessionBtn.addEventListener("click", () => {
    openConfirm(
      "สลับผู้ใช้งาน ThaiD",
      "ระบบจะล้าง Session เดิม เพื่อให้หน้าต่าง Chrome เปิดสแกน QR Code ThaiD ใหม่ในรอบถัดไป",
      async () => {
        const resp = await fetch("/api/session/clear", { method: "POST" });
        const data = await resp.json();
        if (!resp.ok) {
          openConfirm("ล้าง Session ไม่สำเร็จ", data.detail || "เกิดข้อผิดพลาด", null);
          return;
        }
        renderSnapshot(data);
      }
    );
  });

  els.openOutputsBtn.addEventListener("click", async () => {
    await fetch("/api/open-outputs", { method: "POST" });
  });

  function statusPill(status) {
    const s = String(status || "");
    if (s === "OK" || s === "DONE") return `<span class="pill-tag pill-ok">${esc(s)}</span>`;
    if (s === "SKIP" || s === "PARTIAL" || s === "PARTIAL_OK") return `<span class="pill-tag pill-warn">${esc(s)}</span>`;
    if (s === "ERR") return `<span class="pill-tag pill-err">${esc(s)}</span>`;
    return `<span class="pill-tag pill-neutral">${esc(s || "-")}</span>`;
  }

  function renderValidation(val, running) {
    if (!val) {
      els.dropzoneTitle.textContent = "คลิกเลือกไฟล์ หรือลากไฟล์ .xlsx มาวาง";
      els.dropzoneHint.textContent = "ไม่จำกัดชื่อไฟล์ ระบบจะตรวจสอบหัวตารางและข้อมูลให้ทันที";
      els.sheetSelect.innerHTML = `<option value="">รอเลือกไฟล์</option>`;
      els.sheetSelect.disabled = true;
      els.overviewTitle.textContent = "ยังไม่ได้เลือกไฟล์ Excel";
      els.overviewSubtitle.textContent = "เลือกไฟล์ผู้รับบริการด้านซ้ายเพื่อตรวจสอบคอลัมน์ วันที่ และค่าแล็บก่อนเริ่มทำงาน";
      els.validationBadge.className = "status-badge status-neutral";
      els.validationBadge.textContent = "รอเลือกไฟล์";
      els.statTotal.textContent = "0";
      els.statValid.textContent = "0";
      els.statS03.textContent = "0";
      els.statS04.textContent = "0";
      els.covOk.style.width = "0%";
      els.covWarn.style.width = "0%";
      els.covErr.style.width = "0%";
      els.tabCountPreview.textContent = "0";
      els.tabCountIssues.textContent = "0";
      els.startBtn.disabled = true;
      return;
    }

    els.dropzoneTitle.textContent = val.file_name;
    els.dropzoneHint.textContent = `Sheet: ${val.sheet_name || "-"} · เลือกไฟล์อื่นเพื่อเปลี่ยน`;

    els.sheetSelect.innerHTML = (val.sheets || [])
      .map((s) => `<option value="${esc(s)}" ${s === val.sheet_name ? "selected" : ""}>${esc(s)}</option>`)
      .join("");
    els.sheetSelect.disabled = running || !(val.sheets && val.sheets.length);

    els.overviewTitle.textContent = val.file_name;
    els.overviewSubtitle.textContent = val.ok
      ? `ตรวจสอบ Sheet "${val.sheet_name}" เรียบร้อย พร้อมประมวลผล ${val.valid_count} รายการ`
      : `Sheet "${val.sheet_name || "-"}" ยังไม่พร้อมใช้งาน กรุณาตรวจสอบรายการปัญหาด้านล่าง`;

    if (!val.ok) {
      els.validationBadge.className = "status-badge status-err";
      els.validationBadge.textContent = "ไม่ผ่านการตรวจสอบ";
    } else if (val.warnings.length > 0 || val.invalid_count > 0) {
      els.validationBadge.className = "status-badge status-warn";
      els.validationBadge.textContent = "พร้อมส่ง (มีคำเตือน)";
    } else {
      els.validationBadge.className = "status-badge status-ok";
      els.validationBadge.textContent = "ข้อมูลครบถ้วน";
    }

    const st = val.stats || {};
    els.statTotal.textContent = val.total_rows.toLocaleString("en-US");
    els.statValid.textContent = val.valid_count.toLocaleString("en-US");
    els.statS03.textContent = (st.s03_count || 0).toLocaleString("en-US");
    els.statS04.textContent = (st.s04_count || 0).toLocaleString("en-US");

    const total = Math.max(val.total_rows, 1);
    const noLab = st.no_lab_count || 0;
    const readyWithLab = Math.max(val.valid_count - noLab, 0);
    els.covOk.style.width = `${(readyWithLab / total) * 100}%`;
    els.covWarn.style.width = `${(noLab / total) * 100}%`;
    els.covErr.style.width = `${(val.invalid_count / total) * 100}%`;

    // Preview table
    els.tabCountPreview.textContent = val.valid_count.toLocaleString("en-US");
    if (val.preview_rows.length === 0) {
      els.previewBody.innerHTML = `<tr><td colspan="6" class="empty-cell">ไม่พบแถวที่ผ่านเกณฑ์ใน Sheet นี้</td></tr>`;
    } else {
      els.previewBody.innerHTML = val.preview_rows
        .map((r) => {
          const labsText = Object.entries(r.labs || {})
            .map(([k, v]) => `${k}: ${v}`)
            .join(", ") || "-";
          return `<tr>
            <td class="col-num mono">${esc(r.excel_row)}</td>
            <td class="mono col-nowrap">${esc(r.vn)}</td>
            <td class="mono col-nowrap">${esc(r.cid)}</td>
            <td class="col-nowrap">${esc(r.ptname)}</td>
            <td class="mono col-nowrap">${esc(r.service_date)}</td>
            <td>${esc(labsText)}</td>
          </tr>`;
        })
        .join("");
    }

    // Alerts & invalid rows
    const alertHtml = [];
    for (const err of val.errors || []) {
      alertHtml.push(`<div class="alert-row alert-err">${esc(err)}</div>`);
    }
    for (const warn of val.warnings || []) {
      alertHtml.push(`<div class="alert-row alert-warn">${esc(warn)}</div>`);
    }
    if (alertHtml.length === 0 && val.ok) {
      alertHtml.push(`<div class="alert-row alert-ok">คอลัมน์และข้อมูลทุกแถวผ่านการตรวจสอบครบถ้วน</div>`);
    }
    els.alertsBox.innerHTML = alertHtml.join("");

    const issueTotal = (val.errors?.length || 0) + (val.warnings?.length || 0) + (val.invalid_count || 0);
    els.tabCountIssues.textContent = issueTotal.toLocaleString("en-US");

    if (!val.invalid_rows || val.invalid_rows.length === 0) {
      els.issuesBody.innerHTML = `<tr><td colspan="4" class="empty-cell">ไม่มีแถวที่ข้อมูลผิดพลาด</td></tr>`;
    } else {
      els.issuesBody.innerHTML = val.invalid_rows
        .map((inv) => `<tr>
          <td class="col-num mono">${esc(inv.excel_row)}</td>
          <td class="mono">${esc(inv.vn || "-")}</td>
          <td>${esc(inv.ptname || "-")}</td>
          <td>${esc(inv.reason)}</td>
        </tr>`)
        .join("");
    }

    els.startBtn.disabled = running || !val.ok;
  }

  function renderSnapshot(snap) {
    lastSnapshot = snap;

    // Session status
    if (snap.user_label) {
      els.sessionDot.className = "status-dot is-ok";
      els.sessionText.textContent = `${snap.user_label} (${snap.hcode || "-"})`;
    } else if (snap.session_exists) {
      els.sessionDot.className = "status-dot is-ok";
      els.sessionText.textContent = "พบ Session เดิมพร้อมใช้งาน";
    } else {
      els.sessionDot.className = "status-dot";
      els.sessionText.textContent = "ยังไม่ได้ล็อกอิน ThaiD";
    }

    els.clearSessionBtn.disabled = snap.running;
    renderValidation(snap.validation, snap.running);

    // Run state & controls
    els.startBtn.classList.toggle("is-hidden", snap.running);
    els.stopBtn.classList.toggle("is-hidden", !snap.running);
    els.stopBtn.disabled = false;

    if (snap.running) {
      els.runDot.className = "status-dot is-live";
    } else if (snap.phase === "error") {
      els.runDot.className = "status-dot is-err";
    } else if (snap.phase === "done") {
      els.runDot.className = "status-dot is-ok";
    } else {
      els.runDot.className = "status-dot";
    }

    els.runStatusText.textContent = snap.status_text || "พร้อมทำงาน";

    const total = snap.total || 0;
    const done = snap.processed || 0;
    els.progressRatio.textContent = `${done.toLocaleString("en-US")} / ${total.toLocaleString("en-US")}`;
    els.progressFill.style.width = total > 0 ? `${Math.min((done / total) * 100, 100)}%` : "0%";

    const c = snap.counts || {};
    els.cntDone.textContent = (c.DONE || 0).toLocaleString("en-US");
    els.cntSkip.textContent = (c.SKIP || 0).toLocaleString("en-US");
    els.cntPartial.textContent = (c.PARTIAL || 0).toLocaleString("en-US");
    els.cntErr.textContent = (c.ERR || 0).toLocaleString("en-US");
    els.cntDryrun.textContent = (c.DRY_RUN || 0).toLocaleString("en-US");

    els.downloadBtn.classList.toggle("is-disabled", !snap.csv_out_name);

    const logs = snap.logs || [];
    els.tabCountLogs.textContent = logs.length.toLocaleString("en-US");
    if (logs.length === 0) {
      els.logsBody.innerHTML = `<tr><td colspan="6" class="empty-cell">ยังไม่มีรายการที่ประมวลผลในรอบนี้</td></tr>`;
    } else {
      els.logsBody.innerHTML = logs
        .map((lr) => `<tr>
          <td class="col-num mono">${esc(lr.excel_row)}</td>
          <td>${esc(lr.ptname)}</td>
          <td>${statusPill(lr.step1_status)}</td>
          <td>${statusPill(lr.step2_status)}</td>
          <td>${statusPill(lr.final_status)}</td>
          <td>${esc(lr.detail || "-")}</td>
        </tr>`)
        .join("");
    }

    if (!snap.running && pollTimer) {
      clearInterval(pollTimer);
      pollTimer = null;
    }
  }

  async function fetchStatus() {
    try {
      const resp = await fetch("/api/status");
      if (!resp.ok) return;
      const data = await resp.json();
      renderSnapshot(data);
      if (data.running) ensurePolling();
    } catch {
      // Ignore transient network hiccup while server restarts
    }
  }

  function ensurePolling() {
    if (!pollTimer) {
      pollTimer = setInterval(fetchStatus, 800);
    }
  }

  // ---- Auto-update ----
  const upd = {
    banner: $("updateBanner"),
    title: $("updateTitle"),
    detail: $("updateDetail"),
    btn: $("updateBtn"),
    notes: $("updateNotesLink"),
    progress: $("updateProgress"),
    fill: $("updateProgressFill"),
  };
  let updateBusy = false;

  function showBanner(title, detail, { error = false } = {}) {
    upd.title.textContent = title;
    upd.detail.textContent = detail;
    upd.banner.classList.toggle("is-error", error);
    upd.banner.classList.remove("is-hidden");
  }

  function renderUpdate(info) {
    $("appVersion").textContent = "v" + info.current_version;
    if (updateBusy || !info.available) return;
    showBanner(
      `มีเวอร์ชันใหม่ v${info.latest_version}`,
      `(ตอนนี้ใช้ v${info.current_version}) กด "อัพเดทเลย" ระบบจะดาวน์โหลดและเปิดโปรแกรมใหม่ให้อัตโนมัติ`
    );
    upd.btn.textContent = "อัพเดทเลย";
    upd.btn.disabled = false;
    upd.notes.classList.toggle("is-hidden", !info.release_url);
    if (info.release_url) upd.notes.href = info.release_url;
    upd.btn.onclick = () => {
      if (!info.can_self_update) {
        window.open(info.release_url, "_blank", "noopener");
        return;
      }
      openConfirm(
        "อัพเดทโปรแกรม",
        `ดาวน์โหลด v${info.latest_version} แล้วรีสตาร์ทโปรแกรมทันที ข้อมูล session และไฟล์ผลลัพธ์จะไม่หาย ต้องการอัพเดทตอนนี้หรือไม่?`,
        () => runUpdate(info)
      );
    };
  }

  async function runUpdate(info) {
    updateBusy = true;
    upd.btn.disabled = true;
    upd.progress.classList.remove("is-hidden");
    try {
      let resp = await fetch("/api/update/download", { method: "POST" });
      if (!resp.ok) throw new Error((await resp.json()).detail || "เริ่มดาวน์โหลดไม่สำเร็จ");
      for (;;) {
        await new Promise((r) => setTimeout(r, 500));
        const p = (await (await fetch("/api/update/progress")).json()).download;
        if (p.status === "error") throw new Error(p.error || "ดาวน์โหลดไม่สำเร็จ");
        const pct = p.total ? Math.round((p.downloaded / p.total) * 100) : 0;
        upd.fill.style.width = pct + "%";
        showBanner(`กำลังดาวน์โหลด v${info.latest_version}`, p.total ? `${pct}%` : "");
        if (p.status === "ready") break;
      }
      resp = await fetch("/api/update/apply", { method: "POST" });
      if (!resp.ok) throw new Error((await resp.json()).detail || "ติดตั้งอัพเดทไม่สำเร็จ");
      upd.fill.style.width = "100%";
      showBanner("กำลังรีสตาร์ท…", "โปรแกรมเวอร์ชันใหม่จะเปิดหน้าต่างขึ้นมาเอง สามารถปิดแท็บนี้ได้");
      upd.btn.classList.add("is-hidden");
    } catch (err) {
      updateBusy = false;
      upd.progress.classList.add("is-hidden");
      upd.btn.disabled = false;
      upd.btn.textContent = "ลองอีกครั้ง";
      showBanner("อัพเดทไม่สำเร็จ", String(err.message || err), { error: true });
    }
  }

  async function checkUpdate(force = false) {
    try {
      const resp = await fetch("/api/update" + (force ? "?force=true" : ""));
      if (resp.ok) renderUpdate(await resp.json());
    } catch {
      // offline or server busy: the app stays usable without update info
    }
  }

  checkUpdate();
  setInterval(checkUpdate, 10 * 60 * 1000);

  fetchStatus();
})();
