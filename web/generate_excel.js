(() => {
  "use strict";

  const state = {
    geminiConfigured: false,
    trustedFile: null,
    jobId: "",
    retryingRows: new Set(),
    monthlyIgUrl: "",
    monthlyPhotoUrl: "",
    rows: [],
    filterMode: "all", // "all" | "issues"
    pollTimer: null,
  };

  const els = {
    geminiStatusPill: document.getElementById("geminiStatusPill"),
    geminiStatusText: document.getElementById("geminiStatusText"),
    genForm: document.getElementById("genForm"),
    monthlyIgUrlInput: document.getElementById("monthlyIgUrlInput"),
    trustedDropzone: document.getElementById("trustedDropzone"),
    trustedExcelInput: document.getElementById("trustedExcelInput"),
    trustedDropTitle: document.getElementById("trustedDropTitle"),
    manualUrlsTextarea: document.getElementById("manualUrlsTextarea"),
    manualImagesInput: document.getElementById("manualImagesInput"),
    genFormError: document.getElementById("genFormError"),
    startGenBtn: document.getElementById("startGenBtn"),

    progressSection: document.getElementById("progressSection"),
    genProgressLabel: document.getElementById("genProgressLabel"),
    genProgressCounts: document.getElementById("genProgressCounts"),
    genProgressBar: document.getElementById("genProgressBar"),
    genProgressSub: document.getElementById("genProgressSub"),

    monthlyCoverSection: document.getElementById("monthlyCoverSection"),
    monthlyCoverThumb: document.getElementById("monthlyCoverThumb"),
    monthlyCoverPlaceholder: document.getElementById("monthlyCoverPlaceholder"),
    monthlyCoverLink: document.getElementById("monthlyCoverLink"),

    sumTotalPill: document.getElementById("sumTotalPill"),
    sumOkPill: document.getElementById("sumOkPill"),
    sumWarnPill: document.getElementById("sumWarnPill"),
    sumFailPill: document.getElementById("sumFailPill"),
    filterAllBtn: document.getElementById("filterAllBtn"),
    filterIssuesBtn: document.getElementById("filterIssuesBtn"),

    addRowBtn: document.getElementById("addRowBtn"),
    downloadGeneratedBtn: document.getElementById("downloadGeneratedBtn"),
    sendToPosticBtn: document.getElementById("sendToPosticBtn"),
    genTbody: document.getElementById("genTbody"),

    toast: document.getElementById("toast"),
  };

  function escapeHtml(text) {
    return String(text ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  let toastTimer = null;
  function showToast(msg) {
    els.toast.textContent = msg;
    els.toast.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      els.toast.hidden = true;
    }, 3400);
  }

  async function apiFetch(url, options = {}) {
    const res = await fetch(url, options);
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(data.error || `Request gagal (${res.status})`);
    }
    return data;
  }

  function renderMonthlyCover() {
    if (!state.monthlyIgUrl && !state.monthlyPhotoUrl) {
      els.monthlyCoverSection.hidden = true;
      return;
    }
    els.monthlyCoverSection.hidden = false;
    els.monthlyCoverLink.textContent = state.monthlyIgUrl || "—";
    els.monthlyCoverLink.href = state.monthlyIgUrl || "#";
    if (state.monthlyPhotoUrl && /^https?:\/\//i.test(state.monthlyPhotoUrl)) {
      els.monthlyCoverThumb.src = state.monthlyPhotoUrl;
      els.monthlyCoverThumb.hidden = false;
      els.monthlyCoverPlaceholder.hidden = true;
    } else {
      els.monthlyCoverThumb.hidden = true;
      els.monthlyCoverPlaceholder.hidden = false;
      els.monthlyCoverPlaceholder.textContent = state.monthlyPhotoUrl ? "FILE 1" : "IMG 1";
    }
  }

  function renderSummary() {
    const total = state.rows.length;
    const ok = state.rows.filter((r) => r.status === "ok").length;
    const warn = state.rows.filter((r) => r.status === "warning").length;
    const fail = state.rows.filter((r) => r.status === "failed").length;

    els.sumTotalPill.textContent = `${total} baris`;
    els.sumOkPill.textContent = `${ok} Matched`;
    els.sumWarnPill.textContent = `${warn} Warning`;
    els.sumFailPill.textContent = `${fail} Failed`;

    els.downloadGeneratedBtn.disabled = total === 0;
    els.sendToPosticBtn.disabled = total === 0;
  }

  function renderTable() {
    renderSummary();
    const visible = state.rows
      .map((row, idx) => ({ row, idx }))
      .filter(({ row }) => (state.filterMode === "issues" ? row.status !== "ok" : true));

    if (!state.rows.length) {
      els.genTbody.innerHTML = `<tr><td colspan="7" class="empty-cell">Masukkan <code>Monthly IG URL</code> dan unggah Excel sumber terpercaya, lalu klik <strong>Generate Excel</strong>.</td></tr>`;
      return;
    }
    if (!visible.length) {
      els.genTbody.innerHTML = `<tr><td colspan="7" class="empty-cell">Tidak ada baris dengan status Warning atau Failed.</td></tr>`;
      return;
    }

    els.genTbody.innerHTML = visible
      .map(({ row, idx }) => {
        const isWarn = row.status === "warning";
        const isFail = row.status === "failed";
        const rowClass = isFail ? "row-failed" : isWarn ? "row-warning" : "";

        const hasHttpPhoto = /^https?:\/\//i.test(row.WINNER_PHOTO_URL || "");
        const thumbHtml = hasHttpPhoto
          ? `<img class="slide-thumb" src="${escapeHtml(row.WINNER_PHOTO_URL)}" alt="Slide ${escapeHtml(row.slide_index)}" loading="lazy">`
          : `<div class="slide-thumb-placeholder">IMG ${escapeHtml(row.slide_index || "?")}</div>`;

        let badgeHtml = `<span class="status-pill status-ok">OK</span>`;
        if (isFail) {
          badgeHtml = `<span class="status-pill status-err">FAILED</span>`;
        } else if (isWarn) {
          badgeHtml = `<span class="status-pill status-orange">WARNING</span>`;
        }

        const warnText = row.WARNING || "";
        const warnDetailHtml = warnText
          ? `<span class="warning-detail">${escapeHtml(warnText)}</span>`
          : `<span class="empty-hint">Cocok dgn Excel${row.source_excel_row ? ` (baris ${row.source_excel_row})` : ""}</span>`;

        const isRetrying = state.retryingRows.has(row);
        const canRetry = isFail && Boolean(state.jobId) && (hasHttpPhoto || Boolean(row.slide_index));
        const retryBtnHtml = canRetry
          ? `<button type="button" class="btn-retry-row" data-idx="${idx}" ${isRetrying || Boolean(state.pollTimer) ? "disabled" : ""} title="Ulangi proses AI untuk slide ini"><svg class="${isRetrying ? "spin" : ""}" width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/></svg>${isRetrying ? "Retrying..." : "Retry"}</button>`
          : "";

        return `
          <tr class="${rowClass}" data-idx="${idx}">
            <td class="col-num">${idx + 1}</td>
            <td>
              <div class="gen-slide-cell">
                ${thumbHtml}
                <a class="slide-link" href="${escapeHtml(row.WINNER_IG_URL || "#")}" target="_blank" rel="noopener noreferrer">#${escapeHtml(row.slide_index || "-")}</a>
              </div>
            </td>
            <td><input type="text" class="inline-edit-input" data-idx="${idx}" data-field="WINNER_NAME" value="${escapeHtml(row.WINNER_NAME)}" placeholder="Nama mahasiswa"></td>
            <td><input type="text" class="inline-edit-input inline-edit-program" data-idx="${idx}" data-field="STUDENT_PROGRAM" value="${escapeHtml(row.STUDENT_PROGRAM)}" placeholder="PRODI - YYYY"></td>
            <td><input type="text" class="inline-edit-input inline-edit-achievement" data-idx="${idx}" data-field="ACHIEVEMENT" value="${escapeHtml(row.ACHIEVEMENT)}" placeholder="Judul prestasi"></td>
            <td style="text-align:center;">
              <button type="button" class="icon-btn icon-btn-danger delete-row-btn" data-idx="${idx}" title="Hapus baris" style="width:26px;height:26px;">
                <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
              </button>
            </td>
            <td>
              <div class="warning-cell-box">
                <div class="warning-cell-top">
                  ${badgeHtml}
                  ${retryBtnHtml}
                </div>
                ${warnDetailHtml}
              </div>
            </td>
          </tr>
        `;
      })
      .join("");

    els.genTbody.querySelectorAll(".inline-edit-input").forEach((input) => {
      input.addEventListener("input", (e) => {
        const idx = Number(e.target.dataset.idx);
        const field = e.target.dataset.field;
        if (state.rows[idx]) {
          state.rows[idx][field] = e.target.value;
        }
      });
    });

    els.genTbody.querySelectorAll(".delete-row-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const idx = Number(btn.dataset.idx);
        state.rows.splice(idx, 1);
        renderTable();
      });
    });

    els.genTbody.querySelectorAll(".btn-retry-row").forEach((btn) => {
      btn.addEventListener("click", () => {
        const idx = Number(btn.dataset.idx);
        retryRow(state.rows[idx]);
      });
    });
  }

  async function retryRow(row) {
    if (!row || !state.jobId || state.retryingRows.has(row)) return;
    state.retryingRows.add(row);
    renderTable();

    const slideLabel = row.slide_index ? `#${row.slide_index}` : "tersebut";
    try {
      const data = await apiFetch("/api/generate-excel/retry-row", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          job_id: state.jobId,
          slide_index: row.slide_index,
          winner_ig_url: row.WINNER_IG_URL,
          winner_photo_url: row.WINNER_PHOTO_URL,
          monthly_ig_url: row.MONTHLY_IG_URL || state.monthlyIgUrl,
          monthly_photo_url: row.MONTHLY_PHOTO_URL || state.monthlyPhotoUrl,
        }),
      });
      const currentIdx = state.rows.indexOf(row);
      if (currentIdx !== -1 && Array.isArray(data.rows) && data.rows.length) {
        state.rows.splice(currentIdx, 1, ...data.rows);
      }
      if (data.status === "failed") {
        showToast(`Retry slide ${slideLabel} masih gagal.`);
      } else {
        showToast(`Slide ${slideLabel} berhasil diproses ulang (${data.rows.length} baris).`);
      }
    } catch (err) {
      showToast(err.message);
    } finally {
      state.retryingRows.delete(row);
      renderTable();
    }
  }

  function setTrustedFile(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      showToast("File Excel sumber harus berformat .xlsx");
      return;
    }
    state.trustedFile = file;
    els.trustedDropTitle.innerHTML = `File dipilih: <strong>${escapeHtml(file.name)}</strong>`;
  }

  function showFormError(message, diagnostics = []) {
    const cleanMsg = escapeHtml(message || "Terjadi kesalahan.");
    if (Array.isArray(diagnostics) && diagnostics.length) {
      const items = diagnostics
        .map((line) => `<li>${escapeHtml(line)}</li>`)
        .join("");
      els.genFormError.innerHTML =
        `<div><strong>${cleanMsg}</strong></div>` +
        `<div class="diag-heading">Detail percobaan scraping:</div>` +
        `<ul class="diag-list">${items}</ul>`;
    } else {
      els.genFormError.textContent = message || "Terjadi kesalahan.";
    }
    els.genFormError.hidden = false;
  }

  async function startGenerate(e) {
    e.preventDefault();
    els.genFormError.hidden = true;
    els.genFormError.innerHTML = "";

    const monthlyUrl = els.monthlyIgUrlInput.value.trim();
    if (!monthlyUrl) {
      showFormError("Monthly IG URL wajib diisi.");
      return;
    }
    if (!state.trustedFile) {
      showFormError("Unggah file Excel sumber terpercaya (.xlsx) terlebih dahulu.");
      return;
    }

    const formData = new FormData();
    formData.append("monthly_ig_url", monthlyUrl);
    formData.append("trusted_excel", state.trustedFile);
    formData.append("manual_slide_urls", els.manualUrlsTextarea.value || "");
    for (const img of els.manualImagesInput.files || []) {
      formData.append("manual_slide_images", img);
    }

    els.startGenBtn.disabled = true;
    els.progressSection.hidden = false;
    els.genProgressLabel.textContent = "Membaca carousel Instagram & Excel sumber...";
    els.genProgressCounts.textContent = "0 / 0";
    els.genProgressBar.style.width = "0%";
    els.genProgressSub.textContent = "";
    state.jobId = "";
    state.retryingRows.clear();
    state.rows = [];
    renderTable();

    try {
      const data = await apiFetch("/api/generate-excel/start", {
        method: "POST",
        body: formData,
      });
      state.jobId = data.job_id;
      els.genProgressSub.textContent = `Excel sumber terbaca (${data.trusted_count} baris). Memproses slide dengan Gemini...`;
      pollJob(data.job_id);
    } catch (err) {
      showFormError(err.message);
      els.progressSection.hidden = true;
      els.startGenBtn.disabled = false;
    }
  }

  function pollJob(jobId) {
    clearInterval(state.pollTimer);
    state.pollTimer = setInterval(async () => {
      try {
        const job = await apiFetch(`/api/generate-excel/${jobId}`);
        if (job.status === "done" || job.status === "error") {
          clearInterval(state.pollTimer);
          state.pollTimer = null;
        }
        state.monthlyIgUrl = job.monthly_ig_url || "";
        state.monthlyPhotoUrl = job.monthly_photo_url || "";
        state.rows = job.rows || [];
        renderMonthlyCover();
        renderTable();

        const total = job.total_slides || 0;
        const done = job.completed_slides || 0;
        const pct = total > 0 ? Math.round((done / total) * 100) : 10;
        els.genProgressBar.style.width = `${job.status === "done" ? 100 : pct}%`;
        els.genProgressCounts.textContent = `${done} / ${total}`;

        if (job.status === "running") {
          els.genProgressLabel.textContent = "Memproses slide pemenang...";
          if (job.current_slide_url) {
            els.genProgressSub.textContent = `Terakhir selesai: ${job.current_slide_url}`;
          }
        } else if (job.status === "done") {
          els.startGenBtn.disabled = false;
          els.genProgressLabel.textContent = "Selesai";
          els.genProgressSub.textContent = `${job.summary.slides_count} slide ditemukan · ${job.summary.ok} cocok · ${job.summary.warning} warning · ${job.summary.failed} gagal.`;
          showToast("Generate Excel selesai.");
        } else if (job.status === "error") {
          els.startGenBtn.disabled = false;
          els.genProgressLabel.textContent = "Gagal";
          showFormError(
            job.error || "Terjadi kesalahan saat memproses carousel.",
            job.diagnostics || []
          );
        }
      } catch (err) {
        clearInterval(state.pollTimer);
        state.pollTimer = null;
        els.startGenBtn.disabled = false;
        renderTable();
        showFormError(`Koneksi terputus: ${err.message}`);
      }
    }, 900);
  }

  async function downloadExcel() {
    if (!state.rows.length) return;
    try {
      const res = await fetch("/api/generate-excel/export", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ rows: state.rows }),
      });
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err.error || "Gagal export Excel.");
      }
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "generated_recipients.xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showToast("File generated_recipients.xlsx berhasil diunduh.");
    } catch (err) {
      showToast(err.message);
    }
  }

  async function sendToPostic() {
    if (!state.rows.length) return;
    els.sendToPosticBtn.disabled = true;
    try {
      await apiFetch("/api/generate-excel/send-to-postic", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          rows: state.rows,
          filename: "generated_recipients.xlsx",
        }),
      });
      window.location.href = "/";
    } catch (err) {
      showToast(err.message);
      els.sendToPosticBtn.disabled = false;
    }
  }

  function wireEvents() {
    els.genForm.addEventListener("submit", startGenerate);

    els.trustedDropzone.addEventListener("click", () => els.trustedExcelInput.click());
    els.trustedDropzone.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        els.trustedExcelInput.click();
      }
    });
    els.trustedExcelInput.addEventListener("change", (e) => {
      if (e.target.files?.[0]) {
        setTrustedFile(e.target.files[0]);
      }
    });
    ["dragenter", "dragover"].forEach((evt) => {
      els.trustedDropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        els.trustedDropzone.classList.add("drag-over");
      });
    });
    ["dragleave", "drop"].forEach((evt) => {
      els.trustedDropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        els.trustedDropzone.classList.remove("drag-over");
      });
    });
    els.trustedDropzone.addEventListener("drop", (e) => {
      const file = e.dataTransfer?.files?.[0];
      if (file) setTrustedFile(file);
    });

    els.filterAllBtn.addEventListener("click", () => {
      state.filterMode = "all";
      els.filterAllBtn.classList.add("active");
      els.filterIssuesBtn.classList.remove("active");
      renderTable();
    });
    els.filterIssuesBtn.addEventListener("click", () => {
      state.filterMode = "issues";
      els.filterIssuesBtn.classList.add("active");
      els.filterAllBtn.classList.remove("active");
      renderTable();
    });

    els.addRowBtn.addEventListener("click", () => {
      state.rows.push({
        slide_index: "",
        email: "",
        WINNER_IG_URL: "",
        WINNER_PHOTO_URL: "",
        PARENT_NAME: "",
        WINNER_NAME: "",
        STUDENT_PROGRAM: "",
        ACHIEVEMENT: "",
        MONTHLY_IG_URL: state.monthlyIgUrl,
        MONTHLY_PHOTO_URL: state.monthlyPhotoUrl,
        WARNING: "WARNING: Ditambahkan manual",
        status: "warning",
        source_excel_row: null,
      });
      renderTable();
    });

    els.downloadGeneratedBtn.addEventListener("click", downloadExcel);
    els.sendToPosticBtn.addEventListener("click", sendToPostic);
  }

  async function init() {
    wireEvents();
    try {
      const cfg = await apiFetch("/api/generate-excel/config");
      state.geminiConfigured = Boolean(cfg.gemini_configured);
      els.geminiStatusPill.classList.remove("status-neutral", "status-ok", "status-warn");
      if (state.geminiConfigured) {
        els.geminiStatusPill.classList.add("status-ok");
        els.geminiStatusText.textContent = `Gemini (${cfg.gemini_model})`;
      } else {
        els.geminiStatusPill.classList.add("status-warn");
        els.geminiStatusText.textContent = "GEMINI_API_KEY belum diatur (.env)";
      }
    } catch (err) {
      els.geminiStatusText.textContent = "Gagal cek Gemini";
    }
  }

  init();
})();
