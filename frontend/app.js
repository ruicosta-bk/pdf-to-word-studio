(() => {
  const I18N = {
    en: {
      subtitle: "Hybrid PDF → .docx converter with native Word OMML equations",
      dropTitle: "Drop your PDF here, or click to browse",
      dropHint: (mb, pages) => `Supports standard, LaTeX/STEM, and scanned PDFs (max ${mb} MB, up to ${pages} pages)`,
      modeLabel: "Conversion Mode",
      fastTitle: "Fast Mode (Local)",
      fastDesc: "Instant local conversion via pdf2docx. Best for standard Word-exported PDFs and text tables.",
      aiTitle: "AI Academic Mode",
      aiDesc: "Vision LLM + native editable Word Equations (OMML) + 300 DPI figure cropping. Ideal for LaTeX, STEM reports & scans.",
      aiSettingsTitle: "AI Provider & API Key (BYOK)",
      byokNotice: "Sent only via request header — never logged or stored on server",
      pageBreakLabel: "Preserve PDF page breaks",
      convertBtn: "Convert to Word (.docx)",
      convertingBtn: "Converting...",
      downloadBtn: "Download .docx",
      ready: "Ready",
      offline: "Server unreachable",
      remove: "Remove",
      stats: (s) => {
        const parts = [`${s.pages_converted} page(s)`, `${s.elapsed_seconds}s`];
        if (s.equations_count > 0) parts.push(`${s.equations_count} Word equation(s)`);
        if (s.figures_cropped > 0) parts.push(`${s.figures_cropped} cropped figure(s)`);
        return parts.join(" · ");
      },
    },
    vi: {
      subtitle: "Chuyển đổi PDF → Word (.docx) hỗ trợ công thức OMML gốc của Word",
      dropTitle: "Kéo thả file PDF vào đây, hoặc bấm để chọn file",
      dropHint: (mb, pages) => `Hỗ trợ PDF thường, PDF LaTeX/công thức và PDF scan (tối đa ${mb} MB, ${pages} trang)`,
      modeLabel: "Chế độ chuyển đổi",
      fastTitle: "Chế độ Nhanh (Local)",
      fastDesc: "Chuyển trực tiếp bằng pdf2docx, không cần API key. Phù hợp nhất cho PDF xuất từ Word/tài liệu thường.",
      aiTitle: "Chế độ AI Học thuật",
      aiDesc: "Vision LLM + dựng công thức Equation gốc Word (OMML) + tự cắt đồ thị 300 DPI. Lý tưởng cho báo cáo LaTeX & file scan.",
      aiSettingsTitle: "Cấu hình AI & API Key (BYOK)",
      byokNotice: "Chỉ gửi qua HTTP header — không lưu log hay ổ cứng server",
      pageBreakLabel: "Giữ đúng ngắt trang như PDF gốc",
      convertBtn: "Chuyển sang file Word (.docx)",
      convertingBtn: "Đang chuyển đổi...",
      downloadBtn: "Tải xuống .docx",
      ready: "Sẵn sàng",
      offline: "Không kết nối được server",
      remove: "Xóa",
      stats: (s) => {
        const parts = [`${s.pages_converted} trang`, `${s.elapsed_seconds}s`];
        if (s.equations_count > 0) parts.push(`${s.equations_count} công thức Word`);
        if (s.figures_cropped > 0) parts.push(`${s.figures_cropped} hình/đồ thị`);
        return parts.join(" · ");
      },
    },
  };

  let lang = "en";
  let mode = "fast";
  let selectedFile = null;
  let serverHealth = {
    server_keys: { gemini: false, openai: false },
    limits: { max_file_size_mb: 25, max_pages: 50 },
  };
  let pollTimer = null;

  const $ = (id) => document.getElementById(id);

  const dropZone = $("dropZone");
  const pdfInput = $("pdfInput");
  const fileInfo = $("fileInfo");
  const fileNameEl = $("fileName");
  const fileSizeEl = $("fileSize");
  const clearFileBtn = $("clearFileBtn");
  const modeFastBtn = $("modeFastBtn");
  const modeAiBtn = $("modeAiBtn");
  const aiSettings = $("aiSettings");
  const fontWrapper = $("fontWrapper");
  const pageBreakWrapper = $("pageBreakWrapper");
  const providerSelect = $("providerSelect");
  const modelInput = $("modelInput");
  const apiKeyInput = $("apiKeyInput");
  const serverKeyHint = $("serverKeyHint");
  const baseUrlWrapper = $("baseUrlWrapper");
  const baseUrlInput = $("baseUrlInput");
  const pageRangeInput = $("pageRangeInput");
  const fontSelect = $("fontSelect");
  const pageBreakCheckbox = $("pageBreakCheckbox");
  const convertBtn = $("convertBtn");
  const convertBtnText = $("convertBtnText");
  const statusBox = $("statusBox");
  const statusMessage = $("statusMessage");
  const statusPercent = $("statusPercent");
  const progressBar = $("progressBar");
  const errorText = $("errorText");
  const resultBox = $("resultBox");
  const statsText = $("statsText");
  const downloadLink = $("downloadLink");
  const langToggle = $("langToggle");
  const serverBadgeText = $("serverBadgeText");

  function applyLanguage() {
    const t = I18N[lang];
    $("subtitle").textContent = t.subtitle;
    $("dropTitle").textContent = t.dropTitle;
    $("dropHint").textContent = t.dropHint(
      serverHealth.limits.max_file_size_mb,
      serverHealth.limits.max_pages
    );
    $("modeLabel").textContent = t.modeLabel;
    $("fastTitle").textContent = t.fastTitle;
    $("fastDesc").textContent = t.fastDesc;
    $("aiTitle").textContent = t.aiTitle;
    $("aiDesc").textContent = t.aiDesc;
    $("aiSettingsTitle").textContent = t.aiSettingsTitle;
    $("byokNotice").textContent = t.byokNotice;
    $("pageBreakLabel").textContent = t.pageBreakLabel;
    $("downloadBtnText").textContent = t.downloadBtn;
    clearFileBtn.textContent = t.remove;
    if (!convertBtn.disabled || !selectedFile) {
      convertBtnText.textContent = t.convertBtn;
    }
    serverBadgeText.textContent = t.ready;
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function setFile(file) {
    if (!file) {
      selectedFile = null;
      fileInfo.classList.add("hidden");
      fileInfo.classList.remove("flex");
      convertBtn.disabled = true;
      pdfInput.value = "";
      return;
    }
    if (!file.name.toLowerCase().endsWith(".pdf")) {
      showError("Please choose a .pdf file.");
      return;
    }
    const maxBytes = serverHealth.limits.max_file_size_mb * 1024 * 1024;
    if (file.size > maxBytes) {
      showError(`File exceeds maximum size of ${serverHealth.limits.max_file_size_mb} MB.`);
      return;
    }
    selectedFile = file;
    fileNameEl.textContent = file.name;
    fileSizeEl.textContent = formatBytes(file.size);
    fileInfo.classList.remove("hidden");
    fileInfo.classList.add("flex");
    convertBtn.disabled = false;
    hideStatus();
  }

  function setMode(nextMode) {
    mode = nextMode;
    const isAi = mode === "ai";
    modeFastBtn.className = isAi
      ? "rounded-xl border border-slate-700 bg-slate-950/60 p-4 text-left transition hover:border-slate-500"
      : "rounded-xl border-2 border-indigo-500 bg-indigo-500/10 p-4 text-left transition";
    modeAiBtn.className = isAi
      ? "rounded-xl border-2 border-indigo-500 bg-indigo-500/10 p-4 text-left transition"
      : "rounded-xl border border-slate-700 bg-slate-950/60 p-4 text-left transition hover:border-slate-500";

    aiSettings.classList.toggle("hidden", !isAi);
    fontWrapper.classList.toggle("hidden", !isAi);
    pageBreakWrapper.classList.toggle("hidden", !isAi);
    pageBreakWrapper.classList.toggle("flex", isAi);
    updateProviderUI();
  }

  function updateProviderUI() {
    const prov = providerSelect.value;
    const isOpenAI = prov === "openai";
    baseUrlWrapper.classList.toggle("hidden", !isOpenAI);
    if (prov === "gemini" && (!modelInput.value || modelInput.value.startsWith("gpt-"))) {
      modelInput.value = "gemini-2.5-flash";
    } else if (prov === "openai" && (!modelInput.value || modelInput.value.startsWith("gemini-"))) {
      modelInput.value = "gpt-4o-mini";
    }
    const hasServerKey = Boolean(serverHealth.server_keys && serverHealth.server_keys[prov]);
    serverKeyHint.classList.toggle("hidden", !hasServerKey);
  }

  function hideStatus() {
    statusBox.classList.add("hidden");
    errorText.classList.add("hidden");
    resultBox.classList.add("hidden");
    resultBox.classList.remove("flex");
  }

  function showError(msg) {
    statusBox.classList.remove("hidden");
    statusMessage.textContent = "Error";
    statusPercent.textContent = "—";
    progressBar.style.width = "100%";
    progressBar.className = "h-full rounded-full bg-rose-500 transition-all duration-300";
    errorText.textContent = msg;
    errorText.classList.remove("hidden");
    resultBox.classList.add("hidden");
    resultBox.classList.remove("flex");
  }

  function updateProgress(pct, msg) {
    statusBox.classList.remove("hidden");
    errorText.classList.add("hidden");
    progressBar.className = "h-full rounded-full bg-indigo-500 transition-all duration-300";
    statusPercent.textContent = `${pct}%`;
    progressBar.style.width = `${pct}%`;
    statusMessage.textContent = msg;
  }

  async function pollJob(jobId) {
    try {
      const resp = await fetch(`/api/jobs/${encodeURIComponent(jobId)}`);
      if (!resp.ok) {
        throw new Error(`Status check failed (HTTP ${resp.status})`);
      }
      const data = await resp.json();
      if (data.status === "error") {
        stopPolling();
        convertBtn.disabled = false;
        convertBtnText.textContent = I18N[lang].convertBtn;
        showError(data.error || "Conversion failed.");
        return;
      }
      if (data.status === "done") {
        stopPolling();
        updateProgress(100, data.message || "Ready to download");
        progressBar.className = "h-full rounded-full bg-emerald-500 transition-all duration-300";
        statsText.textContent = I18N[lang].stats(data.stats);
        downloadLink.href = data.download_url;
        downloadLink.setAttribute("download", data.output_filename);
        resultBox.classList.remove("hidden");
        resultBox.classList.add("flex");
        convertBtn.disabled = false;
        convertBtnText.textContent = I18N[lang].convertBtn;
        return;
      }
      updateProgress(data.progress || 10, data.message || "Processing...");
    } catch (err) {
      stopPolling();
      convertBtn.disabled = false;
      convertBtnText.textContent = I18N[lang].convertBtn;
      showError(err.message || "Network error while checking conversion status.");
    }
  }

  function stopPolling() {
    if (pollTimer) {
      clearInterval(pollTimer);
      pollTimer = null;
    }
  }

  async function startConversion() {
    if (!selectedFile) return;
    stopPolling();
    hideStatus();

    const formData = new FormData();
    formData.append("file", selectedFile);
    formData.append("mode", mode);
    if (pageRangeInput.value.trim()) {
      formData.append("page_range", pageRangeInput.value.trim());
    }

    const headers = {};
    if (mode === "ai") {
      formData.append("provider", providerSelect.value);
      if (modelInput.value.trim()) {
        formData.append("model", modelInput.value.trim());
      }
      if (providerSelect.value === "openai" && baseUrlInput.value.trim()) {
        formData.append("base_url", baseUrlInput.value.trim());
      }
      formData.append("font_name", fontSelect.value);
      formData.append("preserve_page_breaks", pageBreakCheckbox.checked ? "true" : "false");
      if (apiKeyInput.value.trim()) {
        headers["X-API-Key"] = apiKeyInput.value.trim();
      }
    }

    convertBtn.disabled = true;
    convertBtnText.textContent = I18N[lang].convertingBtn;
    updateProgress(5, "Uploading PDF...");

    try {
      const resp = await fetch("/api/convert", {
        method: "POST",
        headers,
        body: formData,
      });
      const payload = await resp.json();
      if (!resp.ok) {
        throw new Error(payload.detail || `Upload failed (HTTP ${resp.status})`);
      }
      updateProgress(payload.progress || 10, payload.message || "Queued");
      pollTimer = setInterval(() => pollJob(payload.job_id), 900);
      pollJob(payload.job_id);
    } catch (err) {
      convertBtn.disabled = false;
      convertBtnText.textContent = I18N[lang].convertBtn;
      showError(err.message || "Could not submit conversion job.");
    }
  }

  async function fetchHealth() {
    try {
      const resp = await fetch("/api/health");
      if (!resp.ok) throw new Error("Unhealthy");
      serverHealth = await resp.json();
      applyLanguage();
      updateProviderUI();
    } catch {
      serverBadgeText.textContent = I18N[lang].offline;
    }
  }

  // Event wiring
  pdfInput.addEventListener("change", (e) => setFile(e.target.files[0]));
  clearFileBtn.addEventListener("click", () => setFile(null));

  ["dragenter", "dragover"].forEach((evt) => {
    dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropZone.classList.add("drop-active");
    });
  });
  ["dragleave", "drop"].forEach((evt) => {
    dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropZone.classList.remove("drop-active");
    });
  });
  dropZone.addEventListener("drop", (e) => {
    if (e.dataTransfer && e.dataTransfer.files.length > 0) {
      setFile(e.dataTransfer.files[0]);
    }
  });

  modeFastBtn.addEventListener("click", () => setMode("fast"));
  modeAiBtn.addEventListener("click", () => setMode("ai"));
  providerSelect.addEventListener("change", updateProviderUI);
  convertBtn.addEventListener("click", startConversion);
  langToggle.addEventListener("click", () => {
    lang = lang === "en" ? "vi" : "en";
    applyLanguage();
  });

  setMode("fast");
  fetchHealth();
})();
