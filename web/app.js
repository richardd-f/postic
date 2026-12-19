(() => {
  "use strict";

  const PLACEHOLDER_RE = /\{\{\s*([A-Za-z0-9_]+)\s*\}\}/g;

  const state = {
    config: null,
    templates: [],
    activeTemplateId: "default",
    excelFilename: "",
    headers: [],
    rows: [],
    placeholders: [],
    validation: null,
    selectedRowNumbers: new Set(),
    previewIndex: -1,
    searchQuery: "",
    viewportMode: "desktop",
    imageMode: "embed",
    uploadTab: "upload",
    selectedTplFile: null,
    pollTimer: null,
  };

  const els = {
    templateSelect: document.getElementById("templateSelect"),
    deleteTemplateBtn: document.getElementById("deleteTemplateBtn"),
    newTemplateBtn: document.getElementById("newTemplateBtn"),
    downloadExcelBtn: document.getElementById("downloadExcelBtn"),
    smtpStatusPill: document.getElementById("smtpStatusPill"),
    smtpStatusText: document.getElementById("smtpStatusText"),
    openLogsBtn: document.getElementById("openLogsBtn"),

    subjectInput: document.getElementById("subjectInput"),
    placeholderCount: document.getElementById("placeholderCount"),
    placeholderBadges: document.getElementById("placeholderBadges"),
    imgModeEmbedBtn: document.getElementById("imgModeEmbedBtn"),
    imgModeUrlBtn: document.getElementById("imgModeUrlBtn"),
    imageModeHint: document.getElementById("imageModeHint"),

    dropzone: document.getElementById("dropzone"),
    excelFileInput: document.getElementById("excelFileInput"),
    dropzoneTitle: document.getElementById("dropzoneTitle"),
    dropzoneSub: document.getElementById("dropzoneSub"),
    loadDefaultExcelBtn: document.getElementById("loadDefaultExcelBtn"),
    validationAlerts: document.getElementById("validationAlerts"),

    recipientStats: document.getElementById("recipientStats"),
    recipientSearch: document.getElementById("recipientSearch"),
    recipientThead: document.getElementById("recipientThead"),
    recipientTbody: document.getElementById("recipientTbody"),
    selectAllCheckbox: document.getElementById("selectAllCheckbox"),

    selectedSummary: document.getElementById("selectedSummary"),
    delaySummary: document.getElementById("delaySummary"),
    sendBtn: document.getElementById("sendBtn"),

    prevRowBtn: document.getElementById("prevRowBtn"),
    nextRowBtn: document.getElementById("nextRowBtn"),
    previewCounter: document.getElementById("previewCounter"),
    previewRecipient: document.getElementById("previewRecipient"),
    viewDesktopBtn: document.getElementById("viewDesktopBtn"),
    viewMobileBtn: document.getElementById("viewMobileBtn"),
    previewSubject: document.getElementById("previewSubject"),
    previewStage: document.getElementById("previewStage"),
    previewScaler: document.getElementById("previewScaler"),
    previewFrame: document.getElementById("previewFrame"),

    templateModal: document.getElementById("templateModal"),
    templateForm: document.getElementById("templateForm"),
    newTemplateName: document.getElementById("newTemplateName"),
    tabUploadBtn: document.getElementById("tabUploadBtn"),
    tabPasteBtn: document.getElementById("tabPasteBtn"),
    tabUploadPanel: document.getElementById("tabUploadPanel"),
    tabPastePanel: document.getElementById("tabPastePanel"),
    tplDropzone: document.getElementById("tplDropzone"),
    tplFileInput: document.getElementById("tplFileInput"),
    tplDropzoneTitle: document.getElementById("tplDropzoneTitle"),
    tplImagesInput: document.getElementById("tplImagesInput"),
    tplHtmlTextarea: document.getElementById("tplHtmlTextarea"),
    detectedTplPlaceholders: document.getElementById("detectedTplPlaceholders"),
    templateFormError: document.getElementById("templateFormError"),
    saveTemplateBtn: document.getElementById("saveTemplateBtn"),

    sendModal: document.getElementById("sendModal"),
    sendModalTitle: document.getElementById("sendModalTitle"),
    sendModalCloseBtn: document.getElementById("sendModalCloseBtn"),
    sendConfirmView: document.getElementById("sendConfirmView"),
    sendProgressView: document.getElementById("sendProgressView"),
    confirmSender: document.getElementById("confirmSender"),
    confirmTemplate: document.getElementById("confirmTemplate"),
    confirmSubject: document.getElementById("confirmSubject"),
    confirmDelay: document.getElementById("confirmDelay"),
    confirmImageMode: document.getElementById("confirmImageMode"),
    confirmCount: document.getElementById("confirmCount"),
    confirmEmailList: document.getElementById("confirmEmailList"),
    confirmWarning: document.getElementById("confirmWarning"),
    confirmSendBtn: document.getElementById("confirmSendBtn"),
    progressStatusLabel: document.getElementById("progressStatusLabel"),
    progressCounts: document.getElementById("progressCounts"),
    progressBar: document.getElementById("progressBar"),
    progressLog: document.getElementById("progressLog"),
    progressDoneBtn: document.getElementById("progressDoneBtn"),

    logsModal: document.getElementById("logsModal"),
    logsTbody: document.getElementById("logsTbody"),
    refreshLogsBtn: document.getElementById("refreshLogsBtn"),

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

  function extractPlaceholders(text) {
    const seen = new Set();
    const out = [];
    if (!text) return out;
    PLACEHOLDER_RE.lastIndex = 0;
    let match;
    while ((match = PLACEHOLDER_RE.exec(text)) !== null) {
      const name = match[1].toUpperCase();
      if (!seen.has(name)) {
        seen.add(name);
        out.push(name);
      }
    }
    return out;
  }

  let toastTimeout = null;
  function showToast(message) {
    els.toast.textContent = message;
    els.toast.hidden = false;
    clearTimeout(toastTimeout);
    toastTimeout = setTimeout(() => {
      els.toast.hidden = true;
    }, 3200);
  }

  function openModal(id) {
    const el = document.getElementById(id);
    if (el) el.hidden = false;
  }

  function closeModal(id) {
    const el = document.getElementById(id);
    if (el) el.hidden = true;
  }

  function getActiveTemplate() {
    return state.templates.find((t) => t.id === state.activeTemplateId) || state.templates[0] || null;
  }

  function getDynamicPreviewHeaders() {
    // Pick up to 2 non-email headers dynamically without hardcoding column names
    return state.headers
      .filter((h) => h.trim().toUpperCase() !== "EMAIL")
      .filter((h) => !/PHOTO|URL|LINK|IMAGE|FOTO/i.test(h))
      .slice(0, 2);
  }

  function updateIframeScale() {
    if (state.viewportMode === "mobile") {
      els.previewScaler.style.transform = "";
      els.previewScaler.style.marginBottom = "";
      return;
    }
    const available = Math.max(320, els.previewStage.clientWidth - 36);
    const scale = Math.min(1, available / 860);
    els.previewScaler.style.transform = `scale(${scale.toFixed(4)})`;
    // Collapse empty vertical space left behind by CSS transform scaling
    const frameHeight = els.previewFrame.offsetHeight || 920;
    const delta = frameHeight * (1 - scale);
    els.previewScaler.style.marginBottom = delta > 0 ? `-${Math.round(delta)}px` : "";
  }

  function resizeIframeToContent() {
    try {
      const doc = els.previewFrame.contentDocument;
      if (!doc || !doc.body) return;
      const h = Math.max(doc.documentElement.scrollHeight, doc.body.scrollHeight, 600);
      els.previewFrame.style.height = `${h + 24}px`;
      updateIframeScale();
    } catch {
      updateIframeScale();
    }
  }

  async function apiFetch(url, options = {}) {
    const res = await fetch(url, options);
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(data.error || `Request gagal (${res.status})`);
    }
    return data;
  }

  function renderSmtpStatus() {
    if (!state.config) return;
    const pill = els.smtpStatusPill;
    pill.classList.remove("status-neutral", "status-ok", "status-warn", "status-err");
    if (state.config.smtp_configured) {
      pill.classList.add("status-ok");
      els.smtpStatusText.textContent = state.config.gmail_user;
      pill.title = "SMTP Gmail siap digunakan";
    } else {
      pill.classList.add("status-warn");
      els.smtpStatusText.textContent = "SMTP belum diatur (.env)";
      pill.title = "Salin .env.example menjadi .env lalu isi GMAIL_USER dan GMAIL_APP_PASSWORD";
    }
    els.delaySummary.textContent = `Jeda ${state.config.send_delay_seconds} detik/email`;
    els.loadDefaultExcelBtn.hidden = !state.config.has_default_excel;
  }

  function renderImageMode() {
    const isEmbed = state.imageMode === "embed";
    els.imgModeEmbedBtn.classList.toggle("active", isEmbed);
    els.imgModeEmbedBtn.setAttribute("aria-pressed", String(isEmbed));
    els.imgModeUrlBtn.classList.toggle("active", !isEmbed);
    els.imgModeUrlBtn.setAttribute("aria-pressed", String(!isEmbed));
    els.imageModeHint.textContent = isEmbed
      ? "Gambar lokal & URL dari Excel diunduh lalu disematkan langsung ke email (CID). Baris gagal jika URL tidak bisa diunduh."
      : "URL gambar dari Excel tetap memakai link eksternal (lebih ringan, bergantung pada server penyedia gambar).";
  }

  function renderTemplateSelect() {
    els.templateSelect.innerHTML = state.templates
      .map((t) => `<option value="${escapeHtml(t.id)}">${escapeHtml(t.name)}</option>`)
      .join("");
    if (state.templates.some((t) => t.id === state.activeTemplateId)) {
      els.templateSelect.value = state.activeTemplateId;
    } else if (state.templates.length) {
      state.activeTemplateId = state.templates[0].id;
      els.templateSelect.value = state.activeTemplateId;
    }
    const active = getActiveTemplate();
    els.deleteTemplateBtn.hidden = !active || active.is_default;
  }

  function getCombinedPlaceholders() {
    const tpl = getActiveTemplate();
    const base = tpl ? tpl.placeholders : [];
    const fromSubject = extractPlaceholders(els.subjectInput.value);
    const seen = new Set();
    const merged = [];
    for (const ph of [...base, ...fromSubject]) {
      const up = ph.toUpperCase();
      if (!seen.has(up)) {
        seen.add(up);
        merged.push(up);
      }
    }
    return merged;
  }

  function renderPlaceholderBadges() {
    const placeholders = getCombinedPlaceholders();
    els.placeholderCount.textContent = `${placeholders.length} variabel`;
    if (!placeholders.length) {
      els.placeholderBadges.innerHTML = `<span class="empty-hint">Tidak ada placeholder <code>{{...}}</code> pada template ini.</span>`;
      return;
    }

    const hasExcel = state.headers.length > 0;
    const upperHeaders = new Set(state.headers.map((h) => h.trim().toUpperCase()));
    els.placeholderBadges.innerHTML = placeholders
      .map((ph) => {
        let cls = "token-badge";
        if (hasExcel) {
          cls += upperHeaders.has(ph) ? " matched" : " missing";
        }
        return `<span class="${cls}">{{${escapeHtml(ph)}}}</span>`;
      })
      .join("");
  }

  function renderValidationAlerts() {
    const stack = els.validationAlerts;
    if (!state.validation) {
      stack.innerHTML = "";
      return;
    }
    const items = [];
    const v = state.validation;

    if (!v.has_email_column) {
      items.push(`<div class="alert alert-error">Kolom wajib <strong>email</strong> tidak ditemukan di file Excel.</div>`);
    }
    if (v.missing_columns.length) {
      const cols = v.missing_columns.map((c) => `<code>${escapeHtml(c)}</code>`).join(", ");
      items.push(`<div class="alert alert-error">Kolom Excel belum tersedia untuk placeholder: ${cols}.</div>`);
    }
    if (!v.has_blocking_errors && v.invalid_count > 0) {
      items.push(`<div class="alert alert-error">${v.invalid_count} baris memiliki email kosong atau tidak valid (otomatis tidak dicentang).</div>`);
    }
    if (!v.has_blocking_errors && v.warning_count > 0) {
      items.push(`<div class="alert alert-warning">${v.warning_count} baris memiliki sel kosong pada sebagian kolom template.</div>`);
    }
    if (!v.has_blocking_errors && v.invalid_count === 0 && v.warning_count === 0 && state.rows.length > 0) {
      items.push(`<div class="alert alert-ok">Pre-flight check lolos. Seluruh ${state.rows.length} baris siap diproses.</div>`);
    }
    stack.innerHTML = items.join("");
  }

  function getFilteredRows() {
    const q = state.searchQuery.trim().toLowerCase();
    if (!q) return state.rows.map((row, idx) => ({ row, idx }));
    return state.rows
      .map((row, idx) => ({ row, idx }))
      .filter(({ row }) => {
        if ((row.email || "").toLowerCase().includes(q)) return true;
        return Object.values(row.values || {}).some((val) => String(val).toLowerCase().includes(q));
      });
  }

  function renderRecipientsTable() {
    const extraHeaders = getDynamicPreviewHeaders();
    const colSpan = 4 + extraHeaders.length;

    els.recipientThead.innerHTML = `
      <tr>
        <th class="col-check"><input id="selectAllCheckbox" type="checkbox" aria-label="Pilih semua penerima valid"></th>
        <th class="col-num">#</th>
        <th>Email</th>
        ${extraHeaders.map((h) => `<th>${escapeHtml(h)}</th>`).join("")}
        <th>Status</th>
      </tr>
    `;

    const selectAll = document.getElementById("selectAllCheckbox");
    const validRows = state.rows.filter((r) => r.validation.status !== "invalid");
    selectAll.disabled = validRows.length === 0 || (state.validation && state.validation.has_blocking_errors);
    const allSelected = validRows.length > 0 && validRows.every((r) => state.selectedRowNumbers.has(r.row_number));
    selectAll.checked = allSelected;
    selectAll.indeterminate = !allSelected && state.selectedRowNumbers.size > 0;
    selectAll.addEventListener("change", (e) => {
      if (e.target.checked) {
        validRows.forEach((r) => state.selectedRowNumbers.add(r.row_number));
      } else {
        state.selectedRowNumbers.clear();
      }
      renderRecipientsTable();
      updateSendBar();
    });

    if (!state.rows.length) {
      els.recipientStats.textContent = "Belum ada data";
      els.recipientTbody.innerHTML = `<tr><td colspan="${colSpan}" class="empty-cell">Unggah file Excel atau klik "Muat data.xlsx" untuk melihat daftar penerima.</td></tr>`;
      return;
    }

    const v = state.validation;
    els.recipientStats.textContent = v
      ? `${state.rows.length} baris · ${v.ready_count} siap · ${v.warning_count} peringatan · ${v.invalid_count} invalid`
      : `${state.rows.length} baris`;

    const filtered = getFilteredRows();
    if (!filtered.length) {
      els.recipientTbody.innerHTML = `<tr><td colspan="${colSpan}" class="empty-cell">Tidak ada baris yang cocok dengan pencarian.</td></tr>`;
      return;
    }

    els.recipientTbody.innerHTML = filtered
      .map(({ row, idx }) => {
        const status = row.validation.status;
        const isInvalid = status === "invalid";
        const isChecked = state.selectedRowNumbers.has(row.row_number);
        const isActive = idx === state.previewIndex;

        let pillHtml = `<span class="status-pill status-ok">Siap</span>`;
        if (status === "warning") {
          const tip = `Sel kosong: ${row.validation.empty_fields.join(", ")}`;
          pillHtml = `<span class="status-pill status-warn" title="${escapeHtml(tip)}">Peringatan</span>`;
        } else if (isInvalid) {
          pillHtml = `<span class="status-pill status-err" title="${escapeHtml(row.validation.error || "")}">Invalid</span>`;
        }

        const extraCells = extraHeaders
          .map((h) => {
            const val = row.raw_values?.[h] || row.values?.[h.toUpperCase()] || "";
            return `<td title="${escapeHtml(val)}">${val ? escapeHtml(val) : '<span class="empty-hint">—</span>'}</td>`;
          })
          .join("");

        return `
          <tr class="row-clickable ${isActive ? "row-active" : ""}" data-row-idx="${idx}">
            <td class="col-check">
              <input type="checkbox" class="row-checkbox" data-row-num="${row.row_number}" ${isChecked ? "checked" : ""} ${isInvalid ? "disabled" : ""} aria-label="Pilih ${escapeHtml(row.email || "baris " + row.row_number)}">
            </td>
            <td class="col-num">${idx + 1}</td>
            <td class="cell-mono" title="${escapeHtml(row.email)}">${row.email ? escapeHtml(row.email) : '<span class="empty-hint">(kosong)</span>'}</td>
            ${extraCells}
            <td>${pillHtml}</td>
          </tr>
        `;
      })
      .join("");

    els.recipientTbody.querySelectorAll(".row-checkbox").forEach((cb) => {
      cb.addEventListener("click", (e) => e.stopPropagation());
      cb.addEventListener("change", (e) => {
        const num = Number(e.target.dataset.rowNum);
        if (e.target.checked) {
          state.selectedRowNumbers.add(num);
        } else {
          state.selectedRowNumbers.delete(num);
        }
        updateSendBar();
        const sa = document.getElementById("selectAllCheckbox");
        if (sa) {
          const all = validRows.length > 0 && validRows.every((r) => state.selectedRowNumbers.has(r.row_number));
          sa.checked = all;
          sa.indeterminate = !all && state.selectedRowNumbers.size > 0;
        }
      });
    });

    els.recipientTbody.querySelectorAll("tr[data-row-idx]").forEach((tr) => {
      tr.addEventListener("click", () => {
        const idx = Number(tr.dataset.rowIdx);
        state.previewIndex = idx;
        renderRecipientsTable();
        refreshPreview();
      });
    });
  }

  function updateSendBar() {
    const count = state.selectedRowNumbers.size;
    const blocking = Boolean(state.validation && state.validation.has_blocking_errors);
    const smtpOk = Boolean(state.config && state.config.smtp_configured);

    els.selectedSummary.textContent = `${count} penerima dipilih`;
    els.sendBtn.innerHTML = `
      <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/></svg>
      Kirim ke ${count} Penerima
    `;
    els.sendBtn.disabled = count === 0 || blocking || !smtpOk;
    if (!smtpOk && count > 0) {
      els.sendBtn.title = "Lengkapi GMAIL_USER dan GMAIL_APP_PASSWORD di .env terlebih dahulu.";
    } else if (blocking) {
      els.sendBtn.title = "Perbaiki error kolom Excel terlebih dahulu.";
    } else {
      els.sendBtn.title = "";
    }
  }

  async function refreshPreview() {
    const active = getActiveTemplate();
    if (!active) return;

    const total = state.rows.length;
    const hasRow = total > 0 && state.previewIndex >= 0 && state.previewIndex < total;
    const row = hasRow ? state.rows[state.previewIndex] : null;

    els.previewCounter.textContent = hasRow ? `${state.previewIndex + 1} / ${total}` : "0 / 0";
    els.prevRowBtn.disabled = !hasRow || state.previewIndex <= 0;
    els.nextRowBtn.disabled = !hasRow || state.previewIndex >= total - 1;
    els.previewRecipient.textContent = row ? (row.email || `Baris ${row.row_number}`) : "Template Preview";

    try {
      const payload = {
        template_id: active.id,
        subject: els.subjectInput.value,
        values: row ? row.values : {},
      };
      const data = await apiFetch("/api/preview", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      els.previewSubject.textContent = data.rendered_subject || "(tanpa subject)";
      els.previewFrame.srcdoc = data.rendered_html;
    } catch (err) {
      showToast(err.message);
    }
  }

  function applyDataset(data) {
    state.excelFilename = data.filename;
    state.headers = data.headers || [];
    state.rows = data.rows || [];
    state.placeholders = data.placeholders || [];
    state.validation = data.validation || null;

    state.selectedRowNumbers = new Set();
    if (state.validation && !state.validation.has_blocking_errors) {
      state.rows.forEach((row) => {
        if (row.validation.status !== "invalid") {
          state.selectedRowNumbers.add(row.row_number);
        }
      });
    }

    state.previewIndex = state.rows.length > 0 ? 0 : -1;

    els.dropzoneTitle.innerHTML = `File aktif: <strong>${escapeHtml(state.excelFilename)}</strong>`;
    els.dropzoneSub.textContent = `${state.rows.length} baris · ${state.headers.length} kolom — seret file lain untuk mengganti.`;

    renderPlaceholderBadges();
    renderValidationAlerts();
    renderRecipientsTable();
    updateSendBar();
    refreshPreview();
  }

  async function uploadExcelFile(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".xlsx")) {
      showToast("Format file harus .xlsx");
      return;
    }
    const formData = new FormData();
    formData.append("file", file);
    formData.append("template_id", state.activeTemplateId);
    formData.append("subject", els.subjectInput.value);

    try {
      const data = await apiFetch("/api/excel/upload", { method: "POST", body: formData });
      applyDataset(data);
      showToast(`Berhasil memuat ${data.filename} (${data.rows.length} baris).`);
    } catch (err) {
      showToast(err.message);
    }
  }

  async function loadDefaultExcel() {
    try {
      const data = await apiFetch("/api/excel/load-default", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          template_id: state.activeTemplateId,
          subject: els.subjectInput.value,
        }),
      });
      applyDataset(data);
      showToast("Berhasil memuat data.xlsx.");
    } catch (err) {
      showToast(err.message);
    }
  }

  async function revalidateCurrentRows() {
    if (!state.rows.length) {
      renderPlaceholderBadges();
      refreshPreview();
      return;
    }
    try {
      const data = await apiFetch("/api/excel/revalidate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          filename: state.excelFilename,
          template_id: state.activeTemplateId,
          subject: els.subjectInput.value,
          headers: state.headers,
          rows: state.rows.map((r) => ({
            row_number: r.row_number,
            email: r.email,
            values: r.values,
            raw_values: r.raw_values,
          })),
        }),
      });
      const prevSelected = new Set(state.selectedRowNumbers);
      state.headers = data.headers;
      state.rows = data.rows;
      state.placeholders = data.placeholders;
      state.validation = data.validation;
      state.selectedRowNumbers = new Set(
        state.rows
          .filter((r) => r.validation.status !== "invalid" && prevSelected.has(r.row_number))
          .map((r) => r.row_number)
      );
      if (state.previewIndex >= state.rows.length) {
        state.previewIndex = state.rows.length - 1;
      }
      renderPlaceholderBadges();
      renderValidationAlerts();
      renderRecipientsTable();
      updateSendBar();
      refreshPreview();
    } catch (err) {
      showToast(err.message);
    }
  }

  // Template Modal Helpers
  function updateDetectedPlaceholders(text) {
    const found = extractPlaceholders(text);
    if (!found.length) {
      els.detectedTplPlaceholders.innerHTML = `<span class="empty-hint">Tidak ada placeholder <code>{{...}}</code> terdeteksi (atau file ZIP akan dipindai di server saat disimpan).</span>`;
      return;
    }
    els.detectedTplPlaceholders.innerHTML = found
      .map((ph) => `<span class="token-badge">{{${escapeHtml(ph)}}}</span>`)
      .join("");
  }

  function switchUploadTab(tab) {
    state.uploadTab = tab;
    const isUpload = tab === "upload";
    els.tabUploadBtn.classList.toggle("active", isUpload);
    els.tabUploadBtn.setAttribute("aria-selected", String(isUpload));
    els.tabPasteBtn.classList.toggle("active", !isUpload);
    els.tabPasteBtn.setAttribute("aria-selected", String(!isUpload));
    els.tabUploadPanel.hidden = !isUpload;
    els.tabPastePanel.hidden = isUpload;
  }

  function handleSelectedTemplateFile(file) {
    if (!file) return;
    state.selectedTplFile = file;
    els.tplDropzoneTitle.innerHTML = `File dipilih: <strong>${escapeHtml(file.name)}</strong>`;
    if (/\.(html?|txt)$/i.test(file.name)) {
      file.text().then((txt) => updateDetectedPlaceholders(txt)).catch(() => {});
    } else if (/\.zip$/i.test(file.name)) {
      els.detectedTplPlaceholders.innerHTML = `<span class="empty-hint">Arsip ZIP siap diekstrak; placeholder akan dipindai otomatis setelah disimpan.</span>`;
    }
  }

  // Send Confirmation & Live Progress
  function openSendConfirmation() {
    const active = getActiveTemplate();
    const selected = state.rows.filter((r) => state.selectedRowNumbers.has(r.row_number));
    if (!selected.length || !active) return;

    els.sendModalTitle.textContent = "Konfirmasi Pengiriman Email";
    els.sendConfirmView.hidden = false;
    els.sendProgressView.hidden = true;
    els.sendModalCloseBtn.disabled = false;

    const sender = state.config.sender_name
      ? `${state.config.sender_name} <${state.config.gmail_user}>`
      : state.config.gmail_user;
    els.confirmSender.textContent = sender;
    els.confirmTemplate.textContent = active.name;
    els.confirmSubject.textContent = els.subjectInput.value || "(tanpa subject)";
    els.confirmDelay.textContent = `${state.config.send_delay_seconds} detik`;
    els.confirmImageMode.textContent =
      state.imageMode === "embed" ? "Embed ke Email (CID)" : "Gunakan URL Langsung";
    els.confirmCount.textContent = String(selected.length);

    els.confirmEmailList.innerHTML = selected
      .map(
        (r, i) => `
          <div class="email-confirm-item">
            <span>${i + 1}. ${escapeHtml(r.email)}</span>
            <span class="${r.validation.status === "warning" ? "log-line-err" : "empty-hint"}">
              ${r.validation.status === "warning" ? "Ada sel kosong" : "Siap"}
            </span>
          </div>
        `
      )
      .join("");

    const warnCount = selected.filter((r) => r.validation.status === "warning").length;
    if (warnCount > 0) {
      els.confirmWarning.textContent = `${warnCount} penerima terpilih memiliki sel kosong pada beberapa kolom. Pastikan Anda sudah memeriksa hasil preview.`;
      els.confirmWarning.hidden = false;
    } else {
      els.confirmWarning.hidden = true;
    }

    openModal("sendModal");
  }

  async function startSending() {
    const active = getActiveTemplate();
    const selected = state.rows.filter((r) => state.selectedRowNumbers.has(r.row_number));
    if (!selected.length || !active) return;

    els.sendModalTitle.textContent = "Mengirim Email";
    els.sendConfirmView.hidden = true;
    els.sendProgressView.hidden = false;
    els.sendModalCloseBtn.disabled = true;
    els.progressDoneBtn.disabled = true;
    els.progressStatusLabel.textContent = "Menghubungkan ke Gmail SMTP...";
    els.progressCounts.textContent = `0 / ${selected.length}`;
    els.progressBar.style.width = "0%";
    els.progressLog.innerHTML = "";

    try {
      const data = await apiFetch("/api/send", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          template_id: active.id,
          subject: els.subjectInput.value,
          delay_seconds: state.config.send_delay_seconds,
          image_mode: state.imageMode,
          rows: selected.map((r) => ({
            row_number: r.row_number,
            email: r.email,
            values: r.values,
          })),
        }),
      });
      pollSendJob(data.job_id);
    } catch (err) {
      els.progressStatusLabel.textContent = "Gagal memulai pengiriman";
      els.progressLog.innerHTML = `<div class="log-line-err">[FAILED] ${escapeHtml(err.message)}</div>`;
      els.sendModalCloseBtn.disabled = false;
      els.progressDoneBtn.disabled = false;
    }
  }

  function pollSendJob(jobId) {
    clearInterval(state.pollTimer);
    state.pollTimer = setInterval(async () => {
      try {
        const job = await apiFetch(`/api/send/${jobId}`);
        const pct = job.total > 0 ? Math.round((job.completed / job.total) * 100) : 0;
        els.progressBar.style.width = `${pct}%`;
        els.progressCounts.textContent = `${job.completed} / ${job.total}`;

        els.progressLog.innerHTML = job.results
          .map((r) => {
            if (r.status === "OK") {
              return `<div class="log-line-ok">[OK] ${escapeHtml(r.email)} — ${escapeHtml(r.subject)}</div>`;
            }
            return `<div class="log-line-err">[FAILED] ${escapeHtml(r.email)} — ${escapeHtml(r.error)}</div>`;
          })
          .join("");
        els.progressLog.scrollTop = els.progressLog.scrollHeight;

        if (job.status === "done" || job.status === "error") {
          clearInterval(state.pollTimer);
          state.pollTimer = null;
          els.sendModalCloseBtn.disabled = false;
          els.progressDoneBtn.disabled = false;
          if (job.status === "error") {
            els.progressStatusLabel.textContent = `Error: ${job.error}`;
          } else {
            els.progressStatusLabel.textContent = `Selesai — ${job.ok_count} terkirim, ${job.failed_count} gagal`;
          }
        } else {
          els.progressStatusLabel.textContent = "Mengirim email...";
        }
      } catch (err) {
        clearInterval(state.pollTimer);
        state.pollTimer = null;
        els.progressStatusLabel.textContent = `Koneksi terputus: ${err.message}`;
        els.sendModalCloseBtn.disabled = false;
        els.progressDoneBtn.disabled = false;
      }
    }, 600);
  }

  async function loadLogs() {
    try {
      const data = await apiFetch("/api/logs");
      const logs = data.logs || [];
      if (!logs.length) {
        els.logsTbody.innerHTML = `<tr><td colspan="5" class="empty-cell">Belum ada riwayat pengiriman.</td></tr>`;
        return;
      }
      els.logsTbody.innerHTML = logs
        .map((row) => {
          const ok = row.status === "OK";
          return `
            <tr>
              <td class="cell-mono">${escapeHtml(row.timestamp)}</td>
              <td class="cell-mono">${escapeHtml(row.email)}</td>
              <td title="${escapeHtml(row.subject)}">${escapeHtml(row.subject)}</td>
              <td><span class="status-pill ${ok ? "status-ok" : "status-err"}">${escapeHtml(row.status)}</span></td>
              <td title="${escapeHtml(row.error || "")}">${row.error ? escapeHtml(row.error) : "—"}</td>
            </tr>
          `;
        })
        .join("");
    } catch (err) {
      showToast(err.message);
    }
  }

  function wireEvents() {
    // Modal close buttons
    document.querySelectorAll("[data-close-modal]").forEach((btn) => {
      btn.addEventListener("click", () => closeModal(btn.dataset.closeModal));
    });

    // Template selector
    els.templateSelect.addEventListener("change", () => {
      state.activeTemplateId = els.templateSelect.value;
      const active = getActiveTemplate();
      els.deleteTemplateBtn.hidden = !active || active.is_default;
      revalidateCurrentRows();
    });

    els.deleteTemplateBtn.addEventListener("click", async () => {
      const active = getActiveTemplate();
      if (!active || active.is_default) return;
      if (!confirm(`Hapus template "${active.name}"?`)) return;
      try {
        await apiFetch(`/api/templates/${encodeURIComponent(active.id)}`, { method: "DELETE" });
        const tplData = await apiFetch("/api/templates");
        state.templates = tplData.templates;
        state.activeTemplateId = state.templates[0]?.id || "default";
        renderTemplateSelect();
        revalidateCurrentRows();
        showToast("Template dihapus.");
      } catch (err) {
        showToast(err.message);
      }
    });

    els.downloadExcelBtn.addEventListener("click", () => {
      const subj = encodeURIComponent(els.subjectInput.value || "");
      window.location.href = `/api/templates/${encodeURIComponent(state.activeTemplateId)}/excel-template?subject=${subj}`;
    });

    // Image mode toggle
    els.imgModeEmbedBtn.addEventListener("click", () => {
      state.imageMode = "embed";
      renderImageMode();
    });
    els.imgModeUrlBtn.addEventListener("click", () => {
      state.imageMode = "url";
      renderImageMode();
    });

    // Subject changes (debounced)
    let subjectTimer = null;
    els.subjectInput.addEventListener("input", () => {
      clearTimeout(subjectTimer);
      subjectTimer = setTimeout(() => {
        revalidateCurrentRows();
      }, 280);
    });

    // Excel dropzone
    els.dropzone.addEventListener("click", () => els.excelFileInput.click());
    els.dropzone.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        els.excelFileInput.click();
      }
    });
    els.excelFileInput.addEventListener("change", (e) => {
      if (e.target.files?.[0]) {
        uploadExcelFile(e.target.files[0]);
        e.target.value = "";
      }
    });

    ["dragenter", "dragover"].forEach((evt) => {
      els.dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        els.dropzone.classList.add("drag-over");
      });
    });
    ["dragleave", "drop"].forEach((evt) => {
      els.dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        els.dropzone.classList.remove("drag-over");
      });
    });
    els.dropzone.addEventListener("drop", (e) => {
      const file = e.dataTransfer?.files?.[0];
      if (file) uploadExcelFile(file);
    });

    els.loadDefaultExcelBtn.addEventListener("click", loadDefaultExcel);

    // Search
    els.recipientSearch.addEventListener("input", (e) => {
      state.searchQuery = e.target.value;
      renderRecipientsTable();
    });

    // Preview navigation & viewport toggle
    els.prevRowBtn.addEventListener("click", () => {
      if (state.previewIndex > 0) {
        state.previewIndex -= 1;
        renderRecipientsTable();
        refreshPreview();
      }
    });
    els.nextRowBtn.addEventListener("click", () => {
      if (state.previewIndex < state.rows.length - 1) {
        state.previewIndex += 1;
        renderRecipientsTable();
        refreshPreview();
      }
    });
    els.viewDesktopBtn.addEventListener("click", () => {
      state.viewportMode = "desktop";
      els.viewDesktopBtn.classList.add("active");
      els.viewMobileBtn.classList.remove("active");
      els.previewScaler.className = "preview-scaler mode-desktop";
      updateIframeScale();
    });
    els.viewMobileBtn.addEventListener("click", () => {
      state.viewportMode = "mobile";
      els.viewMobileBtn.classList.add("active");
      els.viewDesktopBtn.classList.remove("active");
      els.previewScaler.className = "preview-scaler mode-mobile";
      updateIframeScale();
    });

    els.previewFrame.addEventListener("load", resizeIframeToContent);
    window.addEventListener("resize", updateIframeScale);

    // New template modal
    els.newTemplateBtn.addEventListener("click", () => {
      els.templateForm.reset();
      state.selectedTplFile = null;
      els.tplDropzoneTitle.innerHTML = `Seret file <strong>.html</strong> atau <strong>.zip</strong> (export RGE Studio)`;
      els.templateFormError.hidden = true;
      els.detectedTplPlaceholders.innerHTML = `<span class="empty-hint">Belum ada file atau kode HTML.</span>`;
      switchUploadTab("upload");
      openModal("templateModal");
    });

    els.tabUploadBtn.addEventListener("click", () => switchUploadTab("upload"));
    els.tabPasteBtn.addEventListener("click", () => switchUploadTab("paste"));

    els.tplDropzone.addEventListener("click", () => els.tplFileInput.click());
    els.tplFileInput.addEventListener("change", (e) => {
      if (e.target.files?.[0]) handleSelectedTemplateFile(e.target.files[0]);
    });
    ["dragenter", "dragover"].forEach((evt) => {
      els.tplDropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        els.tplDropzone.classList.add("drag-over");
      });
    });
    ["dragleave", "drop"].forEach((evt) => {
      els.tplDropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        els.tplDropzone.classList.remove("drag-over");
      });
    });
    els.tplDropzone.addEventListener("drop", (e) => {
      const file = e.dataTransfer?.files?.[0];
      if (file) handleSelectedTemplateFile(file);
    });

    els.tplHtmlTextarea.addEventListener("input", (e) => {
      updateDetectedPlaceholders(e.target.value);
    });

    els.templateForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      els.templateFormError.hidden = true;
      const name = els.newTemplateName.value.trim();
      if (!name) {
        els.templateFormError.textContent = "Nama template wajib diisi.";
        els.templateFormError.hidden = false;
        return;
      }

      els.saveTemplateBtn.disabled = true;
      try {
        let res;
        if (state.uploadTab === "paste") {
          res = await apiFetch("/api/templates", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ name, html: els.tplHtmlTextarea.value }),
          });
        } else {
          if (!state.selectedTplFile) {
            throw new Error("Pilih file .html atau .zip terlebih dahulu.");
          }
          const formData = new FormData();
          formData.append("name", name);
          formData.append("file", state.selectedTplFile);
          for (const img of els.tplImagesInput.files || []) {
            formData.append("images", img);
          }
          res = await apiFetch("/api/templates", { method: "POST", body: formData });
        }

        const tplData = await apiFetch("/api/templates");
        state.templates = tplData.templates;
        state.activeTemplateId = res.template.id;
        renderTemplateSelect();
        closeModal("templateModal");
        revalidateCurrentRows();
        showToast(`Template "${res.template.name}" berhasil ditambahkan.`);
      } catch (err) {
        els.templateFormError.textContent = err.message;
        els.templateFormError.hidden = false;
      } finally {
        els.saveTemplateBtn.disabled = false;
      }
    });

    // Send & Logs
    els.sendBtn.addEventListener("click", openSendConfirmation);
    els.confirmSendBtn.addEventListener("click", startSending);
    els.openLogsBtn.addEventListener("click", () => {
      openModal("logsModal");
      loadLogs();
    });
    els.refreshLogsBtn.addEventListener("click", loadLogs);
  }

  async function init() {
    wireEvents();
    try {
      const [cfg, tplData] = await Promise.all([
        apiFetch("/api/config"),
        apiFetch("/api/templates"),
      ]);
      state.config = cfg;
      state.templates = tplData.templates || [];
      if (state.templates.length) {
        state.activeTemplateId = state.templates[0].id;
      }
      els.subjectInput.value = cfg.email_subject || "";
      state.imageMode = cfg.image_mode === "url" ? "url" : "embed";
      renderSmtpStatus();
      renderImageMode();
      renderTemplateSelect();
      renderPlaceholderBadges();
      updateSendBar();
      refreshPreview();
    } catch (err) {
      showToast(`Gagal memuat konfigurasi: ${err.message}`);
    }
  }

  init();
})();
