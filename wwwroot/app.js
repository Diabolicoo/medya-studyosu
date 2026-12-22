(() => {
  "use strict";

  // -------------------------------------------------------------------------
  // State & Constants
  // -------------------------------------------------------------------------
  const state = {
    activeTab: "image",
    pendingFiles: [],
    jobs: [],
    pollTimer: null,
    sseSource: null,
    sseOpen: false,
    status: null,
    docOp: "convert",
    // Side files (watermark logo / subtitle)
    wmImageFileId: null,
    wmImageName: null,
    subtitleFileId: null,
    subtitleName: null,
    // PDF Editor
    studioMode: "direct",
    pdfSession: null,
    pageOrder: [],
    activePagePos: 0,
    pdfZoom: 1.0,
    pdfTool: "text-edit",
    spanEdits: {},
    annotations: [],
    undo: [],
    redo: [],
    selectedAnnotId: null,
    editingAnnotId: null,
    pendingLatexPos: null,
    edBold: false,
    edItalic: false,
    lastCompiledPdfSessionFile: null,
    draftTimer: null,
    draftQuotaWarned: false,
    // LaTeX
    bibFiles: [],
    texDebounce: null,
    latexDebounce: null,
    texAbort: null,
    texSeq: 0,
    latexAbort: null,
    latexSeq: 0,
  };

  const PRESETS_KEY = "ms.presets.v1";

  const TAB_META = {
    image: {
      title: "Resim & Fotoğraf Sıkıştırma ve Dönüştürme",
      desc: "JPG, PNG, WEBP, AVIF, JXL, BMP, TIFF, GIF, ICO, Favicon paketi veya çoklu resmi tek PDF yapma.",
      accept: "image/*",
    },
    video: {
      title: "Video Sıkıştırma, Kırpma & Hareketli GIF",
      desc: "MP4 (H.264/H.265), WEBM, MKV, MOV, AVI dönüştürme, hedef boyut, GPU hızlandırma, klip birleştirme ve kare çıkarma.",
      accept: "video/*",
    },
    audio: {
      title: "Ses Dönüştürme & Videodan Ses Ayıklama",
      desc: "MP3, M4A/AAC, OPUS, OGG, FLAC, WAV dönüştürme, birleştirme, fade in/out ve sessizlik kırpma.",
      accept: "audio/*,video/*",
    },
    doc: {
      title: "Belge & Office Dönüştürücü",
      desc: "Word (DOCX/DOC/RTF/ODT), Excel (XLSX/XLS/XLSM/XLSB/ODS), PowerPoint (PPTX/PPT/PPSX/ODP), Access, E-posta (EML/MSG), PDF ve veri formatları.",
      accept: ".pdf,.docx,.doc,.docm,.dotx,.dotm,.rtf,.odt,.xlsx,.xls,.xlsm,.xlsb,.xltx,.xltm,.ods,.pptx,.ppt,.pptm,.ppsx,.pps,.ppsm,.potx,.potm,.odp,.accdb,.mdb,.eml,.msg,.md,.markdown,.html,.htm,.txt,.tex,.csv,.tsv,.json,.xml,image/*",
    },
  };

  const DOC_WRAP_VIS = {
    docCompressWrap: ["pdf_compress"],
    docRangeWrap: ["pdf_split", "pdf_to_images", "pdf_stamp", "pdf_ocr"],
    docSplitWrap: ["pdf_split"],
    docDpiWrap: ["pdf_to_images"],
    docPasswordWrap: ["pdf_protect", "pdf_unlock"],
    docOwnerPwWrap: ["pdf_protect"],
    docStampWrap: ["pdf_stamp"],
    docOcrWrap: ["pdf_ocr"],
    docMetaWrap: ["pdf_metadata"],
  };

  const TEX_TEMPLATES = {
    report: `\\documentclass[11pt,a4paper]{article}
\\usepackage[utf8]{inputenc}
\\usepackage[turkish]{babel}
\\usepackage{amsmath,amssymb}

\\title{Mühendislik Raporu Başlığı}
\\author{Ad Soyad}
\\date{\\today}

\\begin{document}
\\maketitle

\\begin{abstract}
Bu belge, çevrimdışı LaTeX stüdyosunda hazırlanmış Türkçe karakter destekli örnek bir rapordur.
\\end{abstract}

\\section{Giriş}
İkinci dereceden denklemin kökleri \\textbf{kuadratik formül} ile bulunur:
\\[
  x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}
\\]

Satır içi matematik örneği: $E = mc^2$ ve $\\alpha + \\beta = \\gamma$.

\\section{Hesaplamalar}
\\begin{equation}
  \\int_{0}^{\\infty} e^{-x^2} \\, dx = \\frac{\\sqrt{\\pi}}{2}
\\end{equation}

\\begin{itemize}
  \\item Birinci ölçüm değeri doğrulandı.
  \\item Türkçe karakterler: ğ, ü, ş, ı, ö, ç, Ğ, Ü, Ş, İ, Ö, Ç.
\\end{itemize}

\\section{Özet Tablo}
\\begin{tabular}{|l|l|l|}
\\hline
Yöntem & Doğruluk & Süre \\\\ \\hline
Model A & \\%94.2 & 12 ms \\\\ \\hline
Model B & \\%97.8 & 18 ms \\\\ \\hline
\\end{tabular}

\\end{document}`,
    math: `\\documentclass[11pt,a4paper]{article}
\\title{Matematik Formül Kağıdı}
\\author{LaTeX Stüdyosu}
\\date{\\today}
\\begin{document}
\\maketitle

\\section{Analiz}
\\[
  \\lim_{x \\to 0} \\frac{\\sin x}{x} = 1
\\]
\\begin{equation}
  \\sum_{k=1}^{n} k^2 = \\frac{n(n+1)(2n+1)}{6}
\\end{equation}

\\section{Lineer Cebir}
\\[
  \\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}
\\]
\\end{document}`,
    empty: `\\documentclass[11pt,a4paper]{article}
\\title{Yeni Belge}
\\author{}
\\date{\\today}
\\begin{document}
\\maketitle

\\section{Başlık}
Buraya yazmaya başlayabilirsiniz. Formül örneği: $f(x) = x^2$.

\\end{document}`,
  };

  // -------------------------------------------------------------------------
  // Helpers
  // -------------------------------------------------------------------------
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.from(document.querySelectorAll(sel));

  function fmtBytes(bytes) {
    if (bytes == null || isNaN(bytes)) return "—";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    if (bytes < 1024 * 1024 * 1024) return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
    return `${(bytes / 1024 / 1024 / 1024).toFixed(2)} GB`;
  }

  function toast(msg, kind = "info") {
    const el = document.createElement("div");
    el.className = `toast ${kind}`;
    el.textContent = msg;
    $("#toastContainer").appendChild(el);
    setTimeout(() => el.remove(), 4200);
  }

  async function apiJson(url, opts = {}) {
    const res = await fetch(url, opts);
    const data = await res.json().catch(() => ({}));
    if (!res.ok) {
      throw new Error(data.error || `İstek hatası (${res.status})`);
    }
    return data;
  }

  function escapeHtml(s) {
    return String(s ?? "").replace(/[&<>"']/g, (m) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
    }[m]));
  }

  function escapeRegExp(s) {
    return String(s).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  function numOrNull(val) {
    if (val === "" || val == null) return null;
    const n = Number(val);
    return Number.isFinite(n) ? n : null;
  }

  // -------------------------------------------------------------------------
  // System Status
  // -------------------------------------------------------------------------
  async function loadSystemStatus() {
    try {
      const s = await apiJson("/api/system/status");
      state.status = s;
      const hwList = Array.isArray(s.hwEncoders) ? s.hwEncoders : [];
      const vendors = [];
      if (hwList.some((e) => e.includes("nvenc"))) vendors.push("nvenc");
      if (hwList.some((e) => e.includes("qsv"))) vendors.push("qsv");
      if (hwList.some((e) => e.includes("amf"))) vendors.push("amf");

      const texKind = s.engineHealth?.texKind || null;
      const hasTess = Boolean(s.engineHealth?.tessdata);
      const ocrLangs = Array.isArray(s.engineHealth?.ocrLanguages) ? s.engineHealth.ocrLanguages : [];
      const ocrLabel = hasTess
        ? (ocrLangs.length ? ocrLangs.map((l) => l.toUpperCase()).join("+") + " Hazır" : "Hazır")
        : "Eksik";

      const officeApps = Array.isArray(s.engineHealth?.officeApps) ? s.engineHealth.officeApps : [];
      const officeNames = { word: "Word", excel: "Excel", powerpoint: "PPT", access: "Access" };
      const officeLabel = officeApps.length
        ? officeApps.filter((a) => a !== "access").map((a) => officeNames[a] || a).join("·") || "Hazır"
        : "Python";

      const pills = $("#statusPills");
      pills.innerHTML = `
        <div class="status-pill ${s.ffmpegAvailable ? "ok" : "err"}">
          <span class="dot"></span>
          <span>FFmpeg: ${s.ffmpegAvailable ? "Hazır" : "Bulunamadı"}</span>
        </div>
        <div class="status-pill ${s.docEngineAvailable ? "ok" : "err"}">
          <span class="dot"></span>
          <span>PDF / LaTeX: ${s.docEngineAvailable ? "Hazır" : "Eksik"}</span>
        </div>
        <div class="status-pill ${officeApps.length ? "ok" : ""}">
          <span class="dot"></span>
          <span>Office: ${escapeHtml(officeLabel)}</span>
        </div>
        <div class="status-pill ${hasTess ? "ok" : ""}">
          <span class="dot"></span>
          <span>OCR: ${escapeHtml(ocrLabel)}</span>
        </div>
        <div class="status-pill ${texKind ? "ok" : ""}">
          <span class="dot"></span>
          <span>TeX: ${texKind ? escapeHtml(texKind) : "Yerleşik"}</span>
        </div>
        <div class="status-pill ${vendors.length ? "ok" : ""}">
          <span class="dot"></span>
          <span>GPU: ${vendors.length ? vendors.map((v) => v.toUpperCase()).join(", ") : "Yok"}</span>
        </div>
      `;

      // Populate GPU encoder options
      const encSel = $("#vidEncoder");
      const prevEnc = encSel.value;
      encSel.innerHTML = `
        <option value="cpu">CPU (En yüksek kalite)</option>
        <option value="auto">Otomatik (GPU varsa)</option>
      `;
      const labels = { nvenc: "NVIDIA NVENC", qsv: "Intel QuickSync (QSV)", amf: "AMD AMF" };
      vendors.forEach((v) => {
        const opt = document.createElement("option");
        opt.value = v;
        opt.textContent = labels[v] || v.toUpperCase();
        encSel.appendChild(opt);
      });
      if (Array.from(encSel.options).some((o) => o.value === prevEnc)) {
        encSel.value = prevEnc;
      }

      $("#docOcrMissingNote").classList.toggle("hidden", hasTess);
    } catch {
      $("#statusPills").innerHTML = `<div class="status-pill err"><span class="dot"></span><span>Sunucu bağlantısı yok</span></div>`;
    }
  }

  // -------------------------------------------------------------------------
  // Navigation & Tabs
  // -------------------------------------------------------------------------
  function switchTab(tab) {
    state.activeTab = tab;
    $$(".nav-item").forEach((b) => b.classList.toggle("active", b.dataset.tab === tab));

    const isPdfLatex = tab === "pdf-latex";
    $("#ws-converter").classList.toggle("active", !isPdfLatex);
    $("#ws-pdf-latex").classList.toggle("active", isPdfLatex);
    $("#btnWatchEnable").disabled = isPdfLatex;

    if (!isPdfLatex) {
      const meta = TAB_META[tab];
      $("#wsTitle").textContent = meta.title;
      $("#wsDesc").textContent = meta.desc;
      $("#fileInput").accept = meta.accept;
      $$(".settings-group[data-settings], .settings-group[data-settings-multi]").forEach((g) => {
        const single = g.dataset.settings;
        const multi = g.dataset.settingsMulti ? g.dataset.settingsMulti.split(/\s+/) : [];
        const show = single === tab || multi.includes(tab);
        g.classList.toggle("hidden", !show);
      });
      $("#smartBanner").classList.add("hidden");
      refreshPresetSelect();
    }
  }

  function updateDocWraps() {
    const op = state.docOp || "convert";
    const isConvertImg = op === "convert" && ["png", "jpg"].includes($("#docFormat").value);
    Object.entries(DOC_WRAP_VIS).forEach(([id, ops]) => {
      const el = document.getElementById(id);
      if (!el) return;
      const show = ops.includes(op) || (isConvertImg && (id === "docDpiWrap" || id === "docRangeWrap"));
      el.classList.toggle("hidden", !show);
    });
  }

  function updateVideoControlVisibility() {
    const op = $("#vidOp").value;
    const fmt = $("#vidFormat").value;
    const isConcat = op === "video_concat";
    $("#vidFormatWrap").classList.toggle("hidden", isConcat);
    $("#vidFrameTimeWrap").classList.toggle("hidden", isConcat || fmt !== "thumb_jpg");
    $("#vidFrameIntervalWrap").classList.toggle("hidden", isConcat || fmt !== "frames_zip");
  }

  // -------------------------------------------------------------------------
  // Saved Presets (localStorage)
  // -------------------------------------------------------------------------
  function loadAllPresets() {
    try {
      return JSON.parse(localStorage.getItem(PRESETS_KEY) || "{}");
    } catch {
      return {};
    }
  }

  function saveAllPresets(obj) {
    try {
      localStorage.setItem(PRESETS_KEY, JSON.stringify(obj));
    } catch {
      toast("Hazır ayarlar kaydedilemedi.", "err");
    }
  }

  function refreshPresetSelect() {
    const sel = $("#presetSelect");
    const all = loadAllPresets();
    const tabMap = all[state.activeTab] || {};
    sel.innerHTML = `<option value="">Hazır ayarlar…</option>`;
    Object.keys(tabMap).sort().forEach((name) => {
      const opt = document.createElement("option");
      opt.value = name;
      opt.textContent = name;
      sel.appendChild(opt);
    });
  }

  function saveCurrentPreset() {
    if (state.activeTab === "pdf-latex") return;
    const name = prompt("Hazır ayar adı:");
    if (!name || !name.trim()) return;
    const values = {};
    $$(".settings-group").forEach((g) => {
      if (g.classList.contains("hidden")) return;
      g.querySelectorAll("input[id], select[id]").forEach((el) => {
        if (el.type === "file" || el.type === "password") return;
        values[el.id] = el.type === "checkbox" ? el.checked : el.value;
      });
    });
    const entry = { values };
    if (state.activeTab === "doc") {
      const cards = $$("#docModeCards .mode-card");
      entry.docCardIndex = cards.findIndex((c) => c.classList.contains("active"));
      entry.docOp = state.docOp || "convert";
    }
    const all = loadAllPresets();
    all[state.activeTab] = all[state.activeTab] || {};
    all[state.activeTab][name.trim()] = entry;
    saveAllPresets(all);
    refreshPresetSelect();
    $("#presetSelect").value = name.trim();
    toast(`Hazır ayar kaydedildi: ${name.trim()}`, "ok");
  }

  function applyPreset(name) {
    if (!name) return;
    const all = loadAllPresets();
    const entry = all[state.activeTab]?.[name];
    if (!entry) return;
    if (state.activeTab === "doc" && typeof entry.docCardIndex === "number" && entry.docCardIndex >= 0) {
      const cards = $$("#docModeCards .mode-card");
      if (cards[entry.docCardIndex]) cards[entry.docCardIndex].click();
    }
    if (state.activeTab === "doc" && entry.docOp) {
      state.docOp = entry.docOp;
    }
    Object.entries(entry.values || {}).forEach(([id, val]) => {
      const el = document.getElementById(id);
      if (!el) return;
      if (el.type === "checkbox") el.checked = Boolean(val);
      else el.value = val;
      el.dispatchEvent(new Event("input", { bubbles: true }));
      el.dispatchEvent(new Event("change", { bubbles: true }));
    });
    if (state.activeTab === "doc") updateDocWraps();
    toast(`Hazır ayar yüklendi: ${name}`, "ok");
  }

  function deleteSelectedPreset() {
    const name = $("#presetSelect").value;
    if (!name) return;
    const all = loadAllPresets();
    if (all[state.activeTab] && all[state.activeTab][name]) {
      delete all[state.activeTab][name];
      saveAllPresets(all);
      refreshPresetSelect();
      toast(`Hazır ayar silindi: ${name}`);
    }
  }

  // -------------------------------------------------------------------------
  // File Upload & Queue
  // -------------------------------------------------------------------------
  async function uploadSideFile(file) {
    const fd = new FormData();
    fd.append("files", file);
    const res = await apiJson("/api/upload", { method: "POST", body: fd });
    return res.files && res.files[0] ? res.files[0] : null;
  }

  async function handleFilesUpload(fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    const wasPendingEmpty = state.pendingFiles.length === 0;

    if (files.length === 1 && /\.(pdf|docx?|docm|dotx|dotm|rtf|odt|xlsx?|xlsm|xlsb|xltx|xltm|ods|pptx?|pptm|ppsx|pps|ppsm|potx|potm|odp|accdb|mdb|eml|msg)$/i.test(files[0].name) && (state.activeTab === "image" || state.activeTab === "video")) {
      const fd = new FormData();
      fd.append("files", files[0]);
      try {
        const res = await apiJson("/api/upload", { method: "POST", body: fd });
        const f = res.files[0];
        state.pendingFiles.push(f);
        renderPending();
        const isPdf = /\.pdf$/i.test(f.originalName);
        const banner = $("#smartBanner");
        banner.classList.remove("hidden");
        banner.innerHTML = `
          <span><strong>${escapeHtml(f.originalName)}</strong> bir ${isPdf ? "PDF" : "Office/Belge"} dosyası. Nereye geçmek istersiniz?</span>
          <div style="display:flex;gap:6px">
            <button class="btn btn-secondary btn-sm" id="sbGoDoc">Belge &amp; Office</button>
            ${isPdf ? `<button class="btn btn-primary btn-sm" id="sbGoEdit">PDF &amp; LaTeX Düzenleyici</button>` : ""}
          </div>`;
        $("#sbGoDoc").onclick = () => {
          switchTab("doc");
          autoSelectDocTarget(f.originalName);
        };
        if (isPdf && $("#sbGoEdit")) {
          $("#sbGoEdit").onclick = () => {
            switchTab("pdf-latex");
            openPdfByFileId(f.fileId);
          };
        }
        return;
      } catch (e) {
        toast(e.message, "err");
        return;
      }
    }

    const fd = new FormData();
    files.forEach((f) => fd.append("files", f));
    toast(`${files.length} dosya yükleniyor…`);
    try {
      const res = await apiJson("/api/upload", { method: "POST", body: fd });
      res.files.forEach((f) => state.pendingFiles.push(f));
      if (state.activeTab === "doc" && wasPendingEmpty && state.docOp === "convert" && res.files.length > 0) {
        autoSelectDocTarget(res.files[0].originalName);
      }
      renderPending();
      toast(`${res.files.length} dosya eklendi.`, "ok");
    } catch (e) {
      toast(e.message, "err");
    }
  }

  function autoSelectDocTarget(fileName) {
    const ext = (fileName.split(".").pop() || "").toLowerCase();
    let fmt = null;
    if (ext === "pdf") fmt = "docx";
    else if (["accdb", "mdb", "csv", "tsv", "json", "xml"].includes(ext)) fmt = "xlsx";
    else if (["docx", "doc", "docm", "dotx", "dotm", "rtf", "odt", "xlsx", "xls", "xlsm", "xlsb", "xltx", "xltm", "ods", "pptx", "ppt", "pptm", "ppsx", "pps", "ppsm", "potx", "potm", "odp", "eml", "msg", "md", "markdown", "html", "htm", "txt", "tex"].includes(ext)) fmt = "pdf";
    if (!fmt) return;
    state.docOp = "convert";
    $("#docFormat").value = fmt;
    $$("#docModeCards .mode-card").forEach((c) => {
      c.classList.toggle("active", c.dataset.docOp === "convert" && c.dataset.docFmt === fmt);
    });
    updateDocWraps();
  }

  function renderPending() {
    const count = state.pendingFiles.length;
    $("#pendingCount").textContent = count;
    $("#pendingPanel").classList.toggle("hidden", count === 0);
    $("#btnStartBatch").disabled = count === 0;

    const list = $("#pendingList");
    list.innerHTML = "";
    state.pendingFiles.forEach((f, idx) => {
      const meta = [];
      meta.push(fmtBytes(f.size));
      if (f.probe?.width && f.probe?.height) meta.push(`${f.probe.width}×${f.probe.height}`);
      if (f.probe?.durationSec) meta.push(`${f.probe.durationSec.toFixed(1)} sn`);
      if (f.probe?.videoCodec) meta.push(f.probe.videoCodec.toUpperCase());

      const hasWave = f.category === "audio" || (f.category === "video" && f.probe?.hasAudio);

      const row = document.createElement("div");
      row.className = "file-row" + (hasWave ? " file-row-col" : "");
      row.innerHTML = `
        <div class="file-row-main">
          <div class="file-meta">
            <div class="file-name">${escapeHtml(f.originalName)}</div>
            <div class="file-sub">${meta.join(" · ")}</div>
          </div>
          <div class="file-actions">
            ${count > 1 ? `<button class="btn btn-ghost btn-sm" data-move="up" data-idx="${idx}" ${idx === 0 ? "disabled" : ""} title="Yukarı taşı">↑</button>` : ""}
            ${count > 1 ? `<button class="btn btn-ghost btn-sm" data-move="down" data-idx="${idx}" ${idx === count - 1 ? "disabled" : ""} title="Aşağı taşı">↓</button>` : ""}
            ${(f.category === "video" || f.category === "audio") ? `<button class="btn btn-secondary btn-sm" data-trim="${f.fileId}">Kırp</button>` : ""}
            ${f.category === "pdf" ? `<button class="btn btn-secondary btn-sm" data-editpdf="${f.fileId}">Düzenle</button>` : ""}
            <button class="btn btn-ghost btn-sm" data-remove="${idx}">✕</button>
          </div>
        </div>
        ${hasWave ? `<img class="file-wave" loading="lazy" src="/api/files/waveform/${f.fileId}" alt="Dalga formu" onerror="this.remove()" />` : ""}
      `;
      list.appendChild(row);
    });

    list.querySelectorAll("[data-move]").forEach((btn) => {
      btn.onclick = () => {
        const i = Number(btn.dataset.idx);
        const dir = btn.dataset.move;
        if (dir === "up" && i > 0) {
          [state.pendingFiles[i - 1], state.pendingFiles[i]] = [state.pendingFiles[i], state.pendingFiles[i - 1]];
        } else if (dir === "down" && i < state.pendingFiles.length - 1) {
          [state.pendingFiles[i + 1], state.pendingFiles[i]] = [state.pendingFiles[i], state.pendingFiles[i + 1]];
        }
        renderPending();
      };
    });
    list.querySelectorAll("[data-remove]").forEach((btn) => {
      btn.onclick = () => {
        state.pendingFiles.splice(Number(btn.dataset.remove), 1);
        renderPending();
      };
    });
    list.querySelectorAll("[data-editpdf]").forEach((btn) => {
      btn.onclick = () => {
        switchTab("pdf-latex");
        openPdfByFileId(btn.dataset.editpdf);
      };
    });
    list.querySelectorAll("[data-trim]").forEach((btn) => {
      btn.onclick = () => {
        const f = state.pendingFiles.find((x) => x.fileId === btn.dataset.trim);
        if (!f) return;
        $("#trimPreviewPanel").classList.remove("hidden");
        $("#trimPreviewTitle").textContent = `Kırpma Önizlemesi — ${f.originalName}`;
        const v = $("#trimVideoEl");
        v.src = f.previewUrl;
      };
    });
  }

  function buildJobPayload() {
    const tab = state.activeTab;
    const base = {
      fileIds: state.pendingFiles.map((f) => f.fileId),
      category: tab,
      renamePattern: $("#renamePattern").value.trim() || null,
    };

    const wmFields = {
      watermarkFileId: state.wmImageFileId || null,
      watermarkText: $("#wmText").value.trim() || null,
      watermarkPosition: $("#wmPosition").value,
      watermarkOpacity: Number($("#wmOpacity").value) / 100,
      watermarkScale: Number($("#wmScale").value) || 15,
    };

    if (tab === "image") {
      return {
        ...base,
        ...wmFields,
        targetFormat: $("#imgFormat").value,
        quality: Number($("#imgQuality").value),
        targetSizeKb: numOrNull($("#imgTargetKb").value),
        scalePercent: Number($("#imgScale").value),
        cropAspect: $("#imgCrop").value,
        maxWidth: numOrNull($("#imgMaxW").value),
        maxHeight: numOrNull($("#imgMaxH").value),
        rotate: Number($("#imgRotate").value),
        stripMetadata: $("#imgStripMeta").checked,
      };
    }

    if (tab === "video") {
      const vidOp = $("#vidOp").value;
      return {
        ...base,
        ...wmFields,
        operation: vidOp === "convert" ? "" : vidOp,
        targetFormat: $("#vidFormat").value,
        encoder: $("#vidEncoder").value,
        crf: Number($("#vidCrf").value),
        targetSizeMb: numOrNull($("#vidTargetMb").value),
        resolution: $("#vidRes").value,
        fps: $("#vidFps").value,
        aspectRatio: $("#vidAspect").value,
        aspectMode: $("#vidAspectMode").value,
        playbackSpeed: Number($("#vidSpeed").value) || 1,
        startTime: numOrNull($("#vidStart").value),
        endTime: numOrNull($("#vidEnd").value),
        subtitleFileId: state.subtitleFileId || null,
        frameTime: numOrNull($("#vidFrameTime").value),
        frameInterval: Number($("#vidFrameInterval").value) || 1,
        mute: $("#vidMute").checked,
        quality: 80,
      };
    }

    if (tab === "audio") {
      const audOp = $("#audOp").value;
      return {
        ...base,
        operation: audOp === "convert" ? "" : audOp,
        targetFormat: $("#audFormat").value,
        audioBitrate: $("#audBitrate").value,
        audioChannels: $("#audChannels").value,
        startTime: numOrNull($("#audStart").value),
        endTime: numOrNull($("#audEnd").value),
        fadeIn: Number($("#audFadeIn").value) || 0,
        fadeOut: Number($("#audFadeOut").value) || 0,
        volumeDb: Number($("#audVolume").value) || 0,
        playbackSpeed: Number($("#audSpeed").value) || 1,
        normalizeAudio: $("#audNormalize").checked,
        trimSilence: $("#audTrimSilence").checked,
      };
    }

    // doc
    return {
      ...base,
      operation: state.docOp === "convert" ? "" : state.docOp,
      targetFormat: $("#docFormat").value,
      compressMode: $("#docCompressMode").value,
      pageRange: $("#docPageRange").value || null,
      splitIndividual: $("#docSplitIndividual").checked,
      dpi: Number($("#docDpi").value),
      password: $("#docPassword").value || null,
      ownerPassword: $("#docOwnerPassword").value || null,
      numberPages: $("#docNumberPages").checked,
      numberFormat: $("#docNumberFormat").value || "{n}",
      numberPosition: $("#docNumberPosition").value || "bc",
      numberStart: Number($("#docNumberStart").value) || 1,
      headerText: $("#docHeaderText").value || null,
      footerText: $("#docFooterText").value || null,
      watermarkText: state.docOp === "pdf_stamp" ? ($("#docWatermarkText").value || null) : null,
      watermarkOpacity: state.docOp === "pdf_stamp" ? (Number($("#docWmOpacity").value) / 100) : 0.15,
      ocrLanguage: $("#docOcrLanguage").value || "tur+eng",
      clearMetadata: $("#docClearMeta").checked,
      metaTitle: $("#docMetaTitle").value || null,
      metaAuthor: $("#docMetaAuthor").value || null,
      metaSubject: $("#docMetaSubject").value || null,
      metaKeywords: $("#docMetaKeywords").value || null,
    };
  }

  async function startBatch() {
    if (!state.pendingFiles.length) return;
    try {
      const payload = buildJobPayload();
      await apiJson("/api/jobs/start", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      state.pendingFiles = [];
      renderPending();
      $("#smartBanner").classList.add("hidden");
      toast("İşlemler başlatıldı!", "ok");
      if (!state.sseOpen) {
        await refreshJobs();
        ensurePolling();
      }
    } catch (e) {
      toast(e.message, "err");
    }
  }

  function connectJobsStream() {
    if (typeof EventSource === "undefined") {
      ensurePolling();
      return;
    }
    try {
      const es = new EventSource("/api/jobs/stream");
      state.sseSource = es;
      es.onopen = () => {
        state.sseOpen = true;
        if (state.pollTimer) {
          clearInterval(state.pollTimer);
          state.pollTimer = null;
        }
      };
      es.onmessage = (ev) => {
        try {
          const data = JSON.parse(ev.data);
          state.jobs = data.jobs || [];
          renderJobs();
        } catch {
          // ignore malformed event
        }
      };
      es.onerror = () => {
        state.sseOpen = false;
        if (es.readyState === 2) {
          ensurePolling();
        }
      };
    } catch {
      ensurePolling();
    }
  }

  function ensurePolling() {
    if (state.pollTimer) return;
    state.pollTimer = setInterval(async () => {
      const hasActive = await refreshJobs();
      if (!hasActive && !state.sseOpen) {
        clearInterval(state.pollTimer);
        state.pollTimer = null;
      }
    }, 1000);
  }

  async function refreshJobs() {
    try {
      const res = await apiJson("/api/jobs");
      state.jobs = res.jobs || [];
      renderJobs();
      return state.jobs.some((j) => j.status === "queued" || j.status === "running");
    } catch {
      return false;
    }
  }

  function renderJobs() {
    const jobs = state.jobs;
    $("#jobsCount").textContent = jobs.length;
    const completedIds = jobs.filter((j) => j.status === "completed").map((j) => j.jobId);
    $("#btnZipAll").disabled = completedIds.length === 0;

    const list = $("#jobsList");
    if (!jobs.length) {
      list.innerHTML = `<div class="empty-state">Henüz başlatılmış bir işlem yok. Dosya ekleyip <strong>Tümünü Başlat</strong> butonuna tıklayın.</div>`;
      return;
    }

    const noCompareExts = [
      "pdf", "ico", "bmp", "tiff", "jxl", "favicon_pack", "thumb_jpg", "sheet_jpg", "frames_zip", "srt", "zip",
      "pptx", "ppt", "odp", "docx", "doc", "rtf", "odt", "xlsx", "xls", "ods",
    ];

    list.innerHTML = "";
    jobs.forEach((j) => {
      const card = document.createElement("div");
      card.className = "job-card";

      let statusBadge = `<span class="badge indigo">Sırada</span>`;
      if (j.status === "running") statusBadge = `<span class="badge amber">%${Math.round(j.progress)} ${j.speed ? "· " + escapeHtml(j.speed) : ""}</span>`;
      else if (j.status === "completed") statusBadge = `<span class="badge green">Tamamlandı</span>`;
      else if (j.status === "failed") statusBadge = `<span class="badge red">Hata</span>`;
      else if (j.status === "cancelled") statusBadge = `<span class="badge">İptal edildi</span>`;

      let savingsHtml = "";
      if (j.status === "completed" && j.savingsPercent != null) {
        if (j.savingsPercent > 0) savingsHtml = `<span class="badge green">-${j.savingsPercent}% küçüldü</span>`;
        else if (j.savingsPercent < 0) savingsHtml = `<span class="badge">+${Math.abs(j.savingsPercent)}%</span>`;
      }

      const canCompare = j.status === "completed" && j.originalPreviewUrl &&
        ["image", "video", "audio"].includes(j.category) &&
        !noCompareExts.includes((j.targetFormat || "").toLowerCase());

      card.innerHTML = `
        <div class="job-top">
          <div class="file-name">${escapeHtml(j.originalName)} → <strong>${escapeHtml((j.targetFormat || "").toUpperCase())}</strong></div>
          <div class="job-badges">${savingsHtml}${statusBadge}</div>
        </div>
        <div class="progress-track">
          <div class="progress-fill ${j.status === "completed" ? "done" : j.status === "failed" ? "err" : ""}" style="width:${j.status === "completed" ? 100 : Math.max(4, j.progress)}%"></div>
        </div>
        <div class="job-bottom">
          <span>${fmtBytes(j.originalSize)} ${j.outputSize != null ? "→ <strong>" + fmtBytes(j.outputSize) + "</strong>" : ""}${j.outputFileName ? " · " + escapeHtml(j.outputFileName) : ""}</span>
          <div class="job-btns">
            ${(j.status === "running" || j.status === "queued") ? `<button class="btn btn-danger btn-sm" data-cancel="${j.jobId}">Durdur</button>` : ""}
            ${canCompare ? `<button class="btn btn-secondary btn-sm" data-compare="${j.jobId}">Karşılaştır</button>` : ""}
            ${j.status === "completed" ? `<button class="btn btn-secondary btn-sm" data-reuse="${j.jobId}">Tekrar İşle</button>` : ""}
            ${j.status === "completed" ? `<a class="btn btn-primary btn-sm" href="${j.downloadUrl}" download>İndir</a>` : ""}
            ${j.status === "completed" ? `<button class="btn btn-ghost btn-sm" data-reveal="${j.jobId}">Klasörde Göster</button>` : ""}
          </div>
        </div>
        ${j.engineNote ? `<div class="job-note">${escapeHtml(j.engineNote)}</div>` : ""}
        ${j.error ? `<div class="job-err">${escapeHtml(j.error)}</div>` : ""}
      `;
      list.appendChild(card);
    });

    list.querySelectorAll("[data-cancel]").forEach((b) => {
      b.onclick = async () => {
        try {
          await apiJson(`/api/jobs/${b.dataset.cancel}/cancel`, { method: "POST" });
          refreshJobs();
        } catch (e) {
          toast(e.message, "err");
        }
      };
    });
    list.querySelectorAll("[data-reuse]").forEach((b) => {
      b.onclick = async () => {
        try {
          const res = await apiJson(`/api/jobs/${b.dataset.reuse}/reuse`, { method: "POST" });
          if (res.file) {
            state.pendingFiles.push(res.file);
            const tabMap = {
              image: "image",
              video: "video",
              audio: "audio",
              pdf: "doc",
              doc: "doc",
              data: "doc",
              latex: "doc",
            };
            const targetTab = tabMap[res.file.category];
            if (targetTab && state.activeTab !== targetTab) {
              switchTab(targetTab);
            }
            if (targetTab === "doc") {
              autoSelectDocTarget(res.file.originalName);
            }
            renderPending();
            toast("Çıktı yeni işlem için listeye eklendi.", "ok");
          }
        } catch (e) {
          toast(e.message, "err");
        }
      };
    });
    list.querySelectorAll("[data-reveal]").forEach((b) => {
      b.onclick = () => openFolder(b.dataset.reveal);
    });
    list.querySelectorAll("[data-compare]").forEach((b) => {
      b.onclick = () => {
        const job = state.jobs.find((x) => x.jobId === b.dataset.compare);
        if (job) openCompareModal(job);
      };
    });
  }

  async function openFolder(jobId = null, target = "outputs") {
    try {
      await apiJson("/api/system/open-folder", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ jobId, target }),
      });
    } catch (e) {
      toast(e.message, "err");
    }
  }

  function downloadAllZip() {
    const jobIds = state.jobs.filter((j) => j.status === "completed").map((j) => j.jobId);
    if (!jobIds.length) return;
    const a = document.createElement("a");
    a.href = "/api/jobs/zip?ids=" + encodeURIComponent(jobIds.join(","));
    a.download = "MedyaStudyosu_Paket.zip";
    a.click();
    toast("ZIP indiriliyor…", "ok");
  }

  // -------------------------------------------------------------------------
  // Watch Folder Modal
  // -------------------------------------------------------------------------
  async function openWatchModal() {
    $("#watchModal").classList.remove("hidden");
    $("#btnWatchEnable").disabled = state.activeTab === "pdf-latex";
    try {
      const res = await apiJson("/api/watch");
      renderWatchStatus(res);
    } catch (e) {
      toast(e.message, "err");
    }
  }

  function renderWatchStatus(res) {
    $("#watchStateLabel").textContent = res.enabled ? "Açık" : "Kapalı";
    $("#watchFolderPath").textContent = res.folder || "—";
    if (res.request) {
      const cat = res.request.category || "";
      const op = res.request.operation || "dönüştür";
      const fmt = res.request.targetFormat || "";
      $("#watchPresetSummary").textContent = `${cat} · ${op} → ${fmt.toUpperCase()}`;
    } else {
      $("#watchPresetSummary").textContent = "Henüz ayarlanmadı";
    }
  }

  async function toggleWatch(enabled) {
    try {
      let body;
      if (enabled) {
        if (state.activeTab === "pdf-latex") {
          toast("Önce bir dönüştürücü sekmesi seçin.", "err");
          return;
        }
        const req = buildJobPayload();
        delete req.fileIds;
        body = { enabled: true, request: req };
      } else {
        body = { enabled: false };
      }
      const res = await apiJson("/api/watch", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(body),
      });
      renderWatchStatus(res);
      toast(enabled ? "İzlenen klasör etkinleştirildi." : "İzlenen klasör durduruldu.", "ok");
    } catch (e) {
      toast(e.message, "err");
    }
  }

  // -------------------------------------------------------------------------
  // Before / After Comparison Modal
  // -------------------------------------------------------------------------
  function openCompareModal(job) {
    $("#compareModal").classList.remove("hidden");
    $("#compareTitle").textContent = `Karşılaştırma — ${job.originalName}`;
    const diffText = job.savingsPercent != null
      ? (job.savingsPercent >= 0 ? `%${job.savingsPercent} tasarruf` : `%${Math.abs(job.savingsPercent)} daha büyük`)
      : "";
    $("#compareStats").textContent = `${fmtBytes(job.originalSize)} → ${fmtBytes(job.outputSize)} ${diffText ? "(" + diffText + ")" : ""}`;

    const body = $("#compareBody");
    if (job.category === "image") {
      body.innerHTML = `
        <div class="img-compare-wrap">
          <div class="img-compare-inner" id="cmpInner">
            <img src="${job.outputPreviewUrl}" alt="İşlenmiş" />
            <div class="img-compare-overlay" id="cmpOverlay" style="clip-path: inset(0 50% 0 0);">
              <img src="${job.originalPreviewUrl}" alt="Orijinal" />
            </div>
            <div class="img-compare-divider" id="cmpDivider" style="left:50%;"></div>
          </div>
        </div>
        <input type="range" class="img-compare-range" id="cmpRange" min="0" max="100" value="50" />
        <div class="compare-labels">
          <span>◀ Orijinal (${fmtBytes(job.originalSize)})</span>
          <span>İşlenmiş / ${escapeHtml((job.targetFormat || "").toUpperCase())} (${fmtBytes(job.outputSize)}) ▶</span>
        </div>
      `;
      const range = $("#cmpRange");
      const update = () => {
        const v = range.value;
        $("#cmpOverlay").style.clipPath = `inset(0 ${100 - v}% 0 0)`;
        $("#cmpDivider").style.left = `${v}%`;
      };
      range.addEventListener("input", update);
    } else if (job.category === "video") {
      const isGifOrWebp = ["gif", "webp_anim", "webp"].includes((job.targetFormat || "").toLowerCase());
      body.innerHTML = `
        <div class="media-compare-grid">
          <div class="media-compare-box">
            <h4>Orijinal (${fmtBytes(job.originalSize)})</h4>
            <video id="cmpVidA" src="${job.originalPreviewUrl}" controls></video>
          </div>
          <div class="media-compare-box">
            <h4>İşlenmiş (${fmtBytes(job.outputSize)})</h4>
            ${isGifOrWebp
              ? `<img src="${job.outputPreviewUrl}" alt="GIF/WebP" />`
              : `<video id="cmpVidB" src="${job.outputPreviewUrl}" controls></video>`}
          </div>
        </div>
        ${!isGifOrWebp ? `<div style="margin-top:10px;text-align:center"><button class="btn btn-primary btn-sm" id="btnPlayBoth">▶ İkisini Eşzamanlı Oynat</button></div>` : ""}
      `;
      const playBoth = $("#btnPlayBoth");
      if (playBoth) {
        playBoth.onclick = () => {
          const a = $("#cmpVidA");
          const b = $("#cmpVidB");
          a.currentTime = 0;
          b.currentTime = 0;
          a.play();
          b.play();
        };
      }
    } else if (job.category === "audio") {
      body.innerHTML = `
        <div class="media-compare-grid">
          <div class="media-compare-box">
            <h4>Orijinal (${fmtBytes(job.originalSize)})</h4>
            <audio src="${job.originalPreviewUrl}" controls></audio>
          </div>
          <div class="media-compare-box">
            <h4>İşlenmiş / ${escapeHtml((job.targetFormat || "").toUpperCase())} (${fmtBytes(job.outputSize)})</h4>
            <audio src="${job.outputPreviewUrl}" controls></audio>
          </div>
        </div>
      `;
    }
  }

  // -------------------------------------------------------------------------
  // Interactive PDF & LaTeX Studio
  // -------------------------------------------------------------------------
  function cloneEditorSnapshot() {
    return structuredClone({
      spanEdits: state.spanEdits,
      annotations: state.annotations,
      pageOrder: state.pageOrder,
    });
  }

  function pushHistory() {
    if (!state.pdfSession) return;
    state.undo.push(cloneEditorSnapshot());
    if (state.undo.length > 100) state.undo.shift();
    state.redo = [];
    scheduleDraftSave();
  }

  function undoEditor() {
    if (!state.pdfSession || !state.undo.length) return;
    state.redo.push(cloneEditorSnapshot());
    const snap = state.undo.pop();
    state.spanEdits = snap.spanEdits;
    state.annotations = snap.annotations;
    state.pageOrder = snap.pageOrder;
    state.activePagePos = Math.min(state.activePagePos, Math.max(0, state.pageOrder.length - 1));
    renderPdfThumbs();
    renderActivePdfPage();
    scheduleDraftSave();
  }

  function redoEditor() {
    if (!state.pdfSession || !state.redo.length) return;
    state.undo.push(cloneEditorSnapshot());
    const snap = state.redo.pop();
    state.spanEdits = snap.spanEdits;
    state.annotations = snap.annotations;
    state.pageOrder = snap.pageOrder;
    state.activePagePos = Math.min(state.activePagePos, Math.max(0, state.pageOrder.length - 1));
    renderPdfThumbs();
    renderActivePdfPage();
    scheduleDraftSave();
  }

  function getDraftKey() {
    if (!state.pdfSession) return null;
    const s = state.pdfSession;
    return `ms.pdfDraft:${s.fileName}:${s.fileSize || 0}:${s.pageCount || 0}`;
  }

  function scheduleDraftSave() {
    if (!state.pdfSession) return;
    clearTimeout(state.draftTimer);
    state.draftTimer = setTimeout(() => {
      const key = getDraftKey();
      if (!key) return;
      try {
        localStorage.setItem(key, JSON.stringify({
          spanEdits: state.spanEdits,
          annotations: state.annotations,
          pageOrder: state.pageOrder,
        }));
      } catch {
        if (!state.draftQuotaWarned) {
          state.draftQuotaWarned = true;
          toast("Taslak çok büyük, otomatik kaydedilemedi", "err");
        }
      }
    }, 800);
  }

  function clearDraft() {
    const key = getDraftKey();
    if (!key) return;
    try { localStorage.removeItem(key); } catch { }
  }

  function setStudioMode(mode) {
    state.studioMode = mode;
    const isDirect = mode === "direct";
    $("#btnModeDirectPdf").classList.toggle("active", isDirect);
    $("#btnModeTexSource").classList.toggle("active", !isDirect);
    $("#directPdfMode").classList.toggle("hidden", !isDirect);
    $("#texSourceMode").classList.toggle("hidden", isDirect);
    $("#pdfStudioActions").classList.toggle("hidden", !isDirect);
    $("#texStudioActions").classList.toggle("hidden", isDirect);

    if (!isDirect && !$("#texSourceInput").value.trim()) {
      $("#texSourceInput").value = TEX_TEMPLATES.report;
      compileTex(true);
    }
  }

  async function openPdfFileInEditor(file) {
    const fd = new FormData();
    fd.append("file", file);
    toast("PDF analiz ediliyor…");
    try {
      const data = await apiJson("/api/pdf-editor/open", { method: "POST", body: fd });
      initPdfEditorSession(data);
    } catch (e) {
      toast(e.message, "err");
    }
  }

  async function openPdfByFileId(fileId) {
    toast("PDF analiz ediliyor…");
    try {
      const data = await apiJson("/api/pdf-editor/open", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ fileId }),
      });
      initPdfEditorSession(data);
    } catch (e) {
      toast(e.message, "err");
    }
  }

  function initPdfEditorSession(data) {
    state.pdfSession = data;
    state.pageOrder = data.pages.map((p) => ({
      originalPageIndex: p.pageIndex,
      rotationDelta: 0,
      deleted: false,
    }));
    state.activePagePos = 0;
    state.spanEdits = {};
    state.annotations = [];
    state.undo = [];
    state.redo = [];
    state.selectedAnnotId = null;
    state.draftQuotaWarned = false;
    state.pdfZoom = 1.0;
    $("#pdfZoomLabel").textContent = "100%";

    // Check draft autosave
    const key = getDraftKey();
    if (key) {
      try {
        const raw = localStorage.getItem(key);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (confirm("Bu PDF için kaydedilmemiş bir taslak bulundu. Geri yüklensin mi?")) {
            if (parsed.spanEdits) state.spanEdits = parsed.spanEdits;
            if (Array.isArray(parsed.annotations)) state.annotations = parsed.annotations;
            if (Array.isArray(parsed.pageOrder) && parsed.pageOrder.length) state.pageOrder = parsed.pageOrder;
          } else {
            localStorage.removeItem(key);
          }
        }
      } catch {
        try { localStorage.removeItem(key); } catch { }
      }
    }

    $("#pdfEmptyHero").classList.add("hidden");
    $("#pdfPageStage").classList.remove("hidden");
    $("#btnPdfToTex").disabled = false;
    $("#btnExportEditedPdf").disabled = false;

    renderPdfThumbs();
    renderActivePdfPage();
    toast(`${data.fileName} (${data.pageCount} sayfa) düzenlemeye hazır.`, "ok");
  }

  function renderPdfThumbs() {
    const rail = $("#pdfThumbs");
    rail.innerHTML = "";
    if (!state.pdfSession) return;
    state.pageOrder.forEach((po, pos) => {
      const card = document.createElement("div");
      card.className = `thumb-card ${pos === state.activePagePos ? "active" : ""} ${po.deleted ? "deleted" : ""}`;
      card.innerHTML = `
        <img src="/api/pdf-editor/${state.pdfSession.sessionId}/page/${po.originalPageIndex}" alt="S${pos + 1}" />
        <div class="thumb-foot">
          <span>S.${pos + 1}</span>
          <span class="thumb-btns">
            <button data-act="rot" title="90° döndür">↻</button>
            <button data-act="up" title="Yukarı">↑</button>
            <button data-act="down" title="Aşağı">↓</button>
            <button data-act="del" title="Sil/Geri Al">${po.deleted ? "↩" : "🗑"}</button>
          </span>
        </div>
      `;
      card.onclick = (e) => {
        const actBtn = e.target.closest("[data-act]");
        if (actBtn) {
          e.stopPropagation();
          const act = actBtn.dataset.act;
          if (act === "rot") {
            pushHistory();
            po.rotationDelta = (po.rotationDelta + 90) % 360;
          } else if (act === "del") {
            pushHistory();
            po.deleted = !po.deleted;
          } else if (act === "up" && pos > 0) {
            pushHistory();
            [state.pageOrder[pos - 1], state.pageOrder[pos]] = [state.pageOrder[pos], state.pageOrder[pos - 1]];
            if (state.activePagePos === pos) state.activePagePos = pos - 1;
          } else if (act === "down" && pos < state.pageOrder.length - 1) {
            pushHistory();
            [state.pageOrder[pos + 1], state.pageOrder[pos]] = [state.pageOrder[pos], state.pageOrder[pos + 1]];
            if (state.activePagePos === pos) state.activePagePos = pos + 1;
          }
          renderPdfThumbs();
          renderActivePdfPage();
          return;
        }
        state.activePagePos = pos;
        renderPdfThumbs();
        renderActivePdfPage();
      };
      rail.appendChild(card);
    });
  }

  function fontCss(fam) {
    if (fam === "mono") return "Consolas, monospace";
    if (fam === "sans") return "Arial, sans-serif";
    return "'Times New Roman', Georgia, serif";
  }

  function renderActivePdfPage() {
    if (!state.pdfSession) return;
    const po = state.pageOrder[state.activePagePos];
    if (!po) return;
    const pageMeta = state.pdfSession.pages.find((p) => p.pageIndex === po.originalPageIndex);
    if (!pageMeta) return;

    const baseWidthPx = Math.min(820, Math.max(540, pageMeta.widthPt * 1.28));
    const renderW = Math.round(baseWidthPx * state.pdfZoom);
    const scale = renderW / pageMeta.widthPt;
    const renderH = Math.round(pageMeta.heightPt * scale);

    const stage = $("#pdfPageStage");
    stage.style.width = `${renderW}px`;
    stage.style.height = `${renderH}px`;
    $("#pdfPageImg").src = `/api/pdf-editor/${state.pdfSession.sessionId}/page/${po.originalPageIndex}`;

    const spansLayer = $("#pdfSpansLayer");
    spansLayer.classList.toggle("edit-mode", state.pdfTool === "text-edit");
    spansLayer.innerHTML = "";
    pageMeta.spans.forEach((sp) => {
      const key = `${po.originalPageIndex}:${sp.id}`;
      const edit = state.spanEdits[key];
      const [x0, y0, x1, y1] = sp.bbox;
      const box = document.createElement("div");
      box.className = "pdf-span-box" + (edit ? " modified" : "");
      box.style.left = `${x0 * scale}px`;
      box.style.top = `${y0 * scale}px`;
      box.style.minWidth = `${Math.max(6, (x1 - x0) * scale)}px`;
      box.style.height = `${Math.max(10, (y1 - y0) * scale)}px`;
      box.title = edit ? `Düzenlendi: ${edit.newText}` : `Düzenlemek için tıklayın: ${sp.text}`;

      if (edit) {
        box.style.background = edit.bgColor || "#ffffff";
        box.style.color = edit.color || "#000000";
        box.style.fontFamily = fontCss(edit.family);
        box.style.fontSize = `${edit.fontSize * scale}px`;
        box.style.fontWeight = edit.bold ? "700" : "400";
        box.style.fontStyle = edit.italic ? "italic" : "normal";
        box.style.paddingRight = "4px";
        box.textContent = edit.newText;
      }

      box.onclick = (e) => {
        if (state.pdfTool !== "text-edit") return;
        e.stopPropagation();
        openInlineSpanEditor(po.originalPageIndex, sp, scale);
      };
      spansLayer.appendChild(box);
    });

    const ovLayer = $("#pdfOverlaysLayer");
    ovLayer.innerHTML = "";
    const pageAnnots = state.annotations.filter((a) => a.pageIndex === po.originalPageIndex);
    pageAnnots.forEach((an) => {
      const el = document.createElement("div");
      el.className = "overlay-item" + (an.id === state.selectedAnnotId ? " selected" : "");
      el.style.left = `${an.x * scale}px`;
      el.style.top = `${an.y * scale}px`;
      el.style.width = `${an.w * scale}px`;
      el.style.height = `${an.h * scale}px`;

      if (an.type === "whiteout") {
        el.style.background = an.fillColor || "#ffffff";
        el.style.border = "1px solid rgba(99,102,241,0.35)";
      } else if (an.type === "highlight") {
        el.style.background = "rgba(253,224,71,0.35)";
      } else if (an.type === "latex") {
        if (an.maskBackground) el.style.background = an.bgColor || "#ffffff";
        if (an.dataUrl) el.innerHTML = `<img src="${an.dataUrl}" alt="LaTeX" />`;
      } else if (an.type === "text") {
        if (an.maskBackground) el.style.background = an.bgColor || "#ffffff";
        el.innerHTML = `<div class="ov-text" style="font-family:${fontCss(an.family)};font-size:${an.fontSize * scale}px;color:${an.color};font-weight:${an.bold ? 700 : 400};font-style:${an.italic ? "italic" : "normal"}">${escapeHtml(an.text)}</div>`;
      } else if (an.type === "image") {
        el.innerHTML = `<img src="${an.dataUrl}" alt="Eklenen görsel" />`;
      }

      const delBtn = document.createElement("button");
      delBtn.className = "ov-del";
      delBtn.textContent = "×";
      delBtn.onclick = (e) => {
        e.stopPropagation();
        pushHistory();
        state.annotations = state.annotations.filter((x) => x.id !== an.id);
        if (state.selectedAnnotId === an.id) state.selectedAnnotId = null;
        renderActivePdfPage();
      };
      el.appendChild(delBtn);

      const resizer = document.createElement("div");
      resizer.className = "overlay-resize";
      el.appendChild(resizer);

      el.ondblclick = (e) => {
        e.stopPropagation();
        if (an.type === "latex") openLatexModal(an);
        else if (an.type === "text") {
          const updated = prompt("Metni düzenle:", an.text);
          if (updated !== null && updated !== an.text) {
            pushHistory();
            an.text = updated;
            renderActivePdfPage();
          }
        }
      };

      enableDragAndResize(el, resizer, an, scale);
      ovLayer.appendChild(el);
    });
  }

  function makeSpanEditObj(origPageIndex, sp, prev, newText) {
    return {
      pageIndex: origPageIndex,
      spanId: sp.id,
      origBbox: sp.bbox,
      origin: sp.origin,
      origText: sp.text,
      newText,
      fontSize: prev?.fontSize || sp.fontSize,
      family: prev?.family || sp.family,
      bold: prev?.bold ?? sp.bold,
      italic: prev?.italic ?? sp.italic,
      color: prev?.color || sp.color || "#000000",
      bgColor: sp.bgColor || "#ffffff",
    };
  }

  function openInlineSpanEditor(origPageIndex, sp, scale) {
    const existing = $("#pdfPageStage .inline-span-input");
    if (existing) existing.remove();

    const key = `${origPageIndex}:${sp.id}`;
    const prev = state.spanEdits[key];
    const [x0, y0, x1, y1] = sp.bbox;
    const inp = document.createElement("input");
    inp.type = "text";
    inp.className = "inline-span-input";
    inp.value = prev ? prev.newText : sp.text;
    inp.style.left = `${x0 * scale}px`;
    inp.style.top = `${y0 * scale}px`;
    inp.style.width = `${Math.max(120, (x1 - x0) * scale + 28)}px`;
    inp.style.height = `${Math.max(20, (y1 - y0) * scale + 4)}px`;
    inp.style.fontFamily = fontCss(prev?.family || sp.family);
    inp.style.fontSize = `${Math.max(11, (prev?.fontSize || sp.fontSize) * scale)}px`;

    const commit = () => {
      const val = inp.value;
      const curText = prev ? prev.newText : sp.text;
      inp.remove();
      if (val === curText) {
        renderActivePdfPage();
        return;
      }
      pushHistory();
      if (val === sp.text) {
        delete state.spanEdits[key];
      } else {
        state.spanEdits[key] = makeSpanEditObj(origPageIndex, sp, prev, val);
      }
      renderActivePdfPage();
    };

    inp.onkeydown = (e) => {
      if (e.key === "Enter") commit();
      else if (e.key === "Escape") inp.remove();
    };
    inp.onblur = commit;
    $("#pdfPageStage").appendChild(inp);
    inp.focus();
    inp.select();
  }

  function replaceAllInPdf() {
    if (!state.pdfSession) return toast("Önce bir PDF açın.", "err");
    const needle = $("#findInput").value;
    if (!needle) return toast("Aranacak metni girin.", "err");
    const replacement = $("#replaceInput").value;
    const flags = $("#findCase").checked ? "g" : "gi";
    const re = new RegExp(escapeRegExp(needle), flags);

    let totalMatches = 0;
    let pushed = false;

    state.pdfSession.pages.forEach((pageMeta) => {
      pageMeta.spans.forEach((sp) => {
        const key = `${pageMeta.pageIndex}:${sp.id}`;
        const prev = state.spanEdits[key];
        const curText = prev ? prev.newText : sp.text;
        const hits = curText.match(re);
        if (!hits || !hits.length) return;
        const updated = curText.replace(re, replacement);
        if (updated === curText) return;
        if (!pushed) {
          pushHistory();
          pushed = true;
        }
        totalMatches += hits.length;
        if (updated === sp.text) {
          delete state.spanEdits[key];
        } else {
          state.spanEdits[key] = makeSpanEditObj(pageMeta.pageIndex, sp, prev, updated);
        }
      });
    });

    if (totalMatches > 0) {
      renderActivePdfPage();
      toast(`${totalMatches} eşleşme değiştirildi.`, "ok");
    } else {
      toast("Eşleşme bulunamadı.");
    }
  }

  function enableDragAndResize(el, resizer, an, scale) {
    el.onpointerdown = (e) => {
      if (e.target.classList.contains("ov-del") || e.target === resizer) return;
      e.stopPropagation();
      pushHistory();
      state.selectedAnnotId = an.id;
      const startX = e.clientX;
      const startY = e.clientY;
      const origX = an.x;
      const origY = an.y;
      el.setPointerCapture(e.pointerId);
      const onMove = (ev) => {
        an.x = Math.max(0, origX + (ev.clientX - startX) / scale);
        an.y = Math.max(0, origY + (ev.clientY - startY) / scale);
        el.style.left = `${an.x * scale}px`;
        el.style.top = `${an.y * scale}px`;
      };
      const onUp = () => {
        el.removeEventListener("pointermove", onMove);
        el.removeEventListener("pointerup", onUp);
        scheduleDraftSave();
      };
      el.addEventListener("pointermove", onMove);
      el.addEventListener("pointerup", onUp);
    };

    resizer.onpointerdown = (e) => {
      e.stopPropagation();
      pushHistory();
      const startX = e.clientX;
      const startY = e.clientY;
      const origW = an.w;
      const origH = an.h;
      resizer.setPointerCapture(e.pointerId);
      const onMove = (ev) => {
        an.w = Math.max(18, origW + (ev.clientX - startX) / scale);
        an.h = Math.max(12, origH + (ev.clientY - startY) / scale);
        el.style.width = `${an.w * scale}px`;
        el.style.height = `${an.h * scale}px`;
      };
      const onUp = () => {
        resizer.removeEventListener("pointermove", onMove);
        resizer.removeEventListener("pointerup", onUp);
        scheduleDraftSave();
      };
      resizer.addEventListener("pointermove", onMove);
      resizer.addEventListener("pointerup", onUp);
    };
  }

  function handleCanvasClick(e) {
    if (!state.pdfSession || e.target.closest(".overlay-item") || e.target.closest(".inline-span-input")) return;
    if (state.pdfTool === "text-edit") return;

    const stage = $("#pdfPageStage");
    const rect = stage.getBoundingClientRect();
    const po = state.pageOrder[state.activePagePos];
    const pageMeta = state.pdfSession.pages.find((p) => p.pageIndex === po.originalPageIndex);
    const scale = rect.width / pageMeta.widthPt;
    const xPt = (e.clientX - rect.left) / scale;
    const yPt = (e.clientY - rect.top) / scale;

    if (state.pdfTool === "latex") {
      state.pendingLatexPos = { pageIndex: po.originalPageIndex, x: xPt, y: yPt };
      openLatexModal(null);
    } else if (state.pdfTool === "new-text") {
      const txt = prompt("Eklenecek metni girin:");
      if (!txt) return;
      pushHistory();
      state.annotations.push({
        id: "an_" + Date.now(),
        pageIndex: po.originalPageIndex,
        type: "text",
        x: xPt, y: yPt, w: Math.max(120, txt.length * 7.2), h: 28,
        text: txt,
        family: $("#edFontFamily").value,
        fontSize: Number($("#edFontSize").value) || 12,
        color: $("#edColor").value,
        bold: state.edBold,
        italic: state.edItalic,
        maskBackground: false,
        bgColor: "#ffffff",
      });
      renderActivePdfPage();
    } else if (state.pdfTool === "whiteout") {
      pushHistory();
      state.annotations.push({
        id: "an_" + Date.now(),
        pageIndex: po.originalPageIndex,
        type: "whiteout",
        x: Math.max(0, xPt - 40), y: Math.max(0, yPt - 10), w: 120, h: 26,
        fillColor: "#ffffff",
      });
      renderActivePdfPage();
    } else if (state.pdfTool === "highlight") {
      pushHistory();
      state.annotations.push({
        id: "an_" + Date.now(),
        pageIndex: po.originalPageIndex,
        type: "highlight",
        x: Math.max(0, xPt - 40), y: Math.max(0, yPt - 8), w: 140, h: 18,
        fillColor: "#fde047",
      });
      renderActivePdfPage();
    }
  }

  // -------------------------------------------------------------------------
  // Signature Drawing Pad
  // -------------------------------------------------------------------------
  function setupSignaturePad() {
    const canvas = $("#sigCanvas");
    const ctx = canvas.getContext("2d");
    let drawing = false;
    let hasInk = false;

    const getPos = (e) => {
      const r = canvas.getBoundingClientRect();
      return {
        x: (e.clientX - r.left) * (canvas.width / r.width),
        y: (e.clientY - r.top) * (canvas.height / r.height),
      };
    };

    const clearCanvas = () => {
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      hasInk = false;
    };

    canvas.onpointerdown = (e) => {
      drawing = true;
      canvas.setPointerCapture(e.pointerId);
      const p = getPos(e);
      ctx.strokeStyle = $("#sigColor").value;
      ctx.lineWidth = Number($("#sigWidth").value) || 3;
      ctx.lineCap = "round";
      ctx.lineJoin = "round";
      ctx.beginPath();
      ctx.moveTo(p.x, p.y);
    };
    canvas.onpointermove = (e) => {
      if (!drawing) return;
      const p = getPos(e);
      ctx.lineTo(p.x, p.y);
      ctx.stroke();
      hasInk = true;
    };
    canvas.onpointerup = () => { drawing = false; };
    canvas.onpointerleave = () => { drawing = false; };

    $("#sigWidth").oninput = (e) => { $("#sigWidthVal").textContent = e.target.value; };
    $("#btnSigClear").onclick = clearCanvas;
    $("#btnCloseSigModal").onclick = () => $("#signatureModal").classList.add("hidden");
    $("#btnSigCancel").onclick = () => $("#signatureModal").classList.add("hidden");
    $("#signatureModal").onclick = (e) => { if (e.target.id === "signatureModal") $("#signatureModal").classList.add("hidden"); };

    $("#btnDrawSignature").onclick = () => {
      if (!state.pdfSession) return toast("Önce bir PDF açın.", "err");
      clearCanvas();
      $("#signatureModal").classList.remove("hidden");
    };

    $("#btnSigApply").onclick = () => {
      if (!hasInk) return toast("Önce imzanızı çizin.", "err");
      const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
      const d = imgData.data;
      let minX = canvas.width, minY = canvas.height, maxX = 0, maxY = 0;
      for (let y = 0; y < canvas.height; y++) {
        for (let x = 0; x < canvas.width; x++) {
          if (d[(y * canvas.width + x) * 4 + 3] > 10) {
            if (x < minX) minX = x;
            if (y < minY) minY = y;
            if (x > maxX) maxX = x;
            if (y > maxY) maxY = y;
          }
        }
      }
      if (maxX <= minX || maxY <= minY) return toast("Önce imzanızı çizin.", "err");
      const pad = 6;
      const sx = Math.max(0, minX - pad);
      const sy = Math.max(0, minY - pad);
      const sw = Math.min(canvas.width - sx, maxX - minX + pad * 2);
      const sh = Math.min(canvas.height - sy, maxY - minY + pad * 2);
      const off = document.createElement("canvas");
      off.width = sw;
      off.height = sh;
      off.getContext("2d").drawImage(canvas, sx, sy, sw, sh, 0, 0, sw, sh);
      const dataUrl = off.toDataURL("image/png");

      const targetW = 160;
      const targetH = Math.max(24, Math.round(targetW * (sh / sw)));
      const po = state.pageOrder[state.activePagePos];
      pushHistory();
      state.annotations.push({
        id: "sig_" + Date.now(),
        pageIndex: po.originalPageIndex,
        type: "image",
        x: 60, y: 60, w: targetW, h: targetH,
        dataUrl,
      });
      $("#signatureModal").classList.add("hidden");
      renderActivePdfPage();
      toast("İmza eklendi.", "ok");
    };
  }

  // -------------------------------------------------------------------------
  // LaTeX Modal & .tex Source Compiler (with AbortController + Seq)
  // -------------------------------------------------------------------------
  function openLatexModal(existingAnnot) {
    state.editingAnnotId = existingAnnot ? existingAnnot.id : null;
    $("#latexFormulaInput").value = existingAnnot ? existingAnnot.latex : "\\int_{0}^{\\infty} e^{-x^2} \\, dx = \\frac{\\sqrt{\pi}}{2}";
    $("#latexFormulaSize").value = existingAnnot ? existingAnnot.fontSize : 18;
    $("#latexFormulaColor").value = existingAnnot ? existingAnnot.color : "#000000";
    $("#latexFormulaBg").value = existingAnnot ? (existingAnnot.bgColor || "#ffffff") : "#ffffff";
    $("#latexFormulaMask").checked = existingAnnot ? !!existingAnnot.maskBackground : true;
    $("#latexModal").classList.remove("hidden");
    refreshLatexFormulaPreview();
  }

  async function refreshLatexFormulaPreview() {
    const expr = $("#latexFormulaInput").value.trim();
    const box = $("#latexPreviewBox");
    if (!expr) {
      box.textContent = "Formül girin…";
      return;
    }
    if (state.latexAbort) state.latexAbort.abort();
    const ac = new AbortController();
    state.latexAbort = ac;
    const seq = ++state.latexSeq;
    try {
      const res = await apiJson("/api/latex/preview", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        signal: ac.signal,
        body: JSON.stringify({
          latex: expr,
          fontSize: Number($("#latexFormulaSize").value) || 18,
          color: $("#latexFormulaColor").value,
        }),
      });
      if (seq !== state.latexSeq) return;
      if (res.ok && res.dataUrl) {
        box.innerHTML = `<img src="${res.dataUrl}" alt="LaTeX önizleme" />`;
        box.dataset.lastUrl = res.dataUrl;
        box.dataset.lastW = res.widthPt || 120;
        box.dataset.lastH = res.heightPt || 38;
      } else {
        box.textContent = res.error || "LaTeX render hatası.";
      }
    } catch (e) {
      if (e.name === "AbortError") return;
      if (seq === state.latexSeq) box.textContent = e.message;
    }
  }

  async function applyLatexModal() {
    await refreshLatexFormulaPreview();
    const box = $("#latexPreviewBox");
    const expr = $("#latexFormulaInput").value.trim();
    if (!expr || !box.dataset.lastUrl) {
      toast("Geçerli bir LaTeX ifadesi girin.", "err");
      return;
    }
    const wPt = Number(box.dataset.lastW) || 120;
    const hPt = Number(box.dataset.lastH) || 40;

    pushHistory();
    if (state.editingAnnotId) {
      const target = state.annotations.find((x) => x.id === state.editingAnnotId);
      if (target) {
        target.latex = expr;
        target.dataUrl = box.dataset.lastUrl;
        target.fontSize = Number($("#latexFormulaSize").value) || 18;
        target.color = $("#latexFormulaColor").value;
        target.bgColor = $("#latexFormulaBg").value;
        target.maskBackground = $("#latexFormulaMask").checked;
        target.w = Math.max(wPt, 36);
        target.h = Math.max(hPt, 20);
      }
    } else if (state.pendingLatexPos) {
      state.annotations.push({
        id: "lx_" + Date.now(),
        pageIndex: state.pendingLatexPos.pageIndex,
        type: "latex",
        x: state.pendingLatexPos.x,
        y: state.pendingLatexPos.y,
        w: Math.max(wPt, 48),
        h: Math.max(hPt, 24),
        latex: expr,
        dataUrl: box.dataset.lastUrl,
        fontSize: Number($("#latexFormulaSize").value) || 18,
        color: $("#latexFormulaColor").value,
        bgColor: $("#latexFormulaBg").value,
        maskBackground: $("#latexFormulaMask").checked,
      });
    }

    $("#latexModal").classList.add("hidden");
    renderActivePdfPage();
  }

  async function exportEditedPdf() {
    if (!state.pdfSession) return;
    toast("Düzenlenmiş vektör PDF oluşturuluyor…");
    try {
      const res = await apiJson(`/api/pdf-editor/${state.pdfSession.sessionId}/export`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          pageOrder: state.pageOrder,
          spanEdits: Object.values(state.spanEdits),
          annotations: state.annotations.map((a) => {
            const copy = { ...a };
            if (copy.type === "latex") delete copy.dataUrl;
            return copy;
          }),
        }),
      });
      clearDraft();
      const a = document.createElement("a");
      a.href = res.downloadUrl;
      a.download = res.outputFileName;
      a.click();
      toast(`Kaydedildi: ${res.outputFileName} (${fmtBytes(res.outputSize)})`, "ok");
      if (!state.sseOpen) refreshJobs();
    } catch (e) {
      toast(e.message, "err");
    }
  }

  async function convertPdfSessionToTex() {
    if (!state.pdfSession) return;
    toast("PDF → LaTeX (.tex) dönüştürülüyor…");
    try {
      const res = await apiJson(`/api/pdf-editor/${state.pdfSession.sessionId}/to-latex`, { method: "POST" });
      $("#texSourceInput").value = res.source;
      setStudioMode("tex");
      compileTex(true);
      toast("LaTeX kaynak kodu oluşturuldu!", "ok");
    } catch (e) {
      toast(e.message, "err");
    }
  }

  function renderTexErrors(compilerNote, texErrors) {
    const panel = $("#texErrorPanel");
    const errs = Array.isArray(texErrors) ? texErrors : [];
    if (!compilerNote && !errs.length) {
      panel.classList.add("hidden");
      panel.innerHTML = "";
      return;
    }
    panel.classList.remove("hidden");
    panel.innerHTML = "";
    if (compilerNote) {
      const note = document.createElement("div");
      note.className = "tex-err-note";
      note.textContent = compilerNote;
      panel.appendChild(note);
    }
    errs.forEach((er) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "tex-err-item";
      const ln = Number(er.line) || 1;
      btn.textContent = `Satır ${ln}: ${er.message || ""}`;
      btn.onclick = () => selectTextareaLine($("#texSourceInput"), ln);
      panel.appendChild(btn);
    });
  }

  function selectTextareaLine(ta, lineNum) {
    const lines = ta.value.split("\n");
    const idx = Math.max(0, Math.min(lines.length - 1, lineNum - 1));
    let start = 0;
    for (let i = 0; i < idx; i++) start += lines[i].length + 1;
    const end = start + lines[idx].length;
    ta.focus();
    ta.setSelectionRange(start, end);
    const cs = window.getComputedStyle(ta);
    const lh = parseFloat(cs.lineHeight) || 20;
    ta.scrollTop = Math.max(0, idx * lh - 40);
  }

  async function compileTex(previewOnly = false) {
    const src = $("#texSourceInput").value;
    if (!src.trim()) return;
    if (!previewOnly) toast("LaTeX PDF olarak derleniyor…");

    if (previewOnly) {
      if (state.texAbort) state.texAbort.abort();
      state.texAbort = new AbortController();
    }
    const signal = previewOnly ? state.texAbort.signal : undefined;
    const seq = ++state.texSeq;

    try {
      const res = await apiJson("/api/latex/compile", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        signal,
        body: JSON.stringify({
          source: src,
          fileName: "latex_belge.tex",
          previewOnly,
          bibFiles: state.bibFiles.length ? state.bibFiles : null,
        }),
      });
      if (previewOnly && seq !== state.texSeq) return;
      const frame = $("#texPreviewFrame");
      frame.srcdoc = res.html || "";
      renderTexErrors(res.compilerNote, res.texErrors);
      if (!previewOnly && res.downloadUrl) {
        const a = document.createElement("a");
        a.href = res.downloadUrl;
        a.download = res.outputFileName;
        a.click();
        state.lastCompiledPdfSessionFile = res.jobId;
        $("#btnOpenCompiledInEditor").classList.remove("hidden");
        const passNote = res.passes && res.passes > 1 ? ` · ${res.passes} geçiş` : "";
        toast(`Derlendi: ${res.outputFileName} (${fmtBytes(res.outputSize)}${passNote})`, "ok");
        if (!state.sseOpen) refreshJobs();
      }
    } catch (e) {
      if (e.name === "AbortError") return;
      if (seq === state.texSeq) toast(e.message, "err");
    }
  }

  function renderBibChip() {
    const chip = $("#bibChip");
    if (!state.bibFiles.length) {
      chip.classList.add("hidden");
      return;
    }
    chip.classList.remove("hidden");
    $("#bibChipName").textContent = `${state.bibFiles.length} .bib`;
  }

  // -------------------------------------------------------------------------
  // Keyboard Shortcuts (PDF & LaTeX Studio)
  // -------------------------------------------------------------------------
  function handleGlobalKeydown(e) {
    if (e.key === "Escape" && !(e.target.classList && e.target.classList.contains("inline-span-input"))) {
      const openModals = $$(".modal-backdrop:not(.hidden)");
      if (openModals.length) {
        e.preventDefault();
        openModals.forEach((m) => m.classList.add("hidden"));
        return;
      }
    }
    if (!$("#ws-pdf-latex").classList.contains("active")) return;
    const tag = (e.target.tagName || "").toLowerCase();
    const isEditable = tag === "input" || tag === "textarea" || e.target.isContentEditable;

    if (state.studioMode === "tex") {
      if (e.ctrlKey && e.key === "Enter") {
        e.preventDefault();
        compileTex(true);
      } else if (e.ctrlKey && e.key.toLowerCase() === "s") {
        e.preventDefault();
        compileTex(false);
      }
      return;
    }

    if (isEditable || !state.pdfSession) return;

    if (e.ctrlKey && !e.shiftKey && e.key.toLowerCase() === "z") {
      e.preventDefault();
      undoEditor();
    } else if (e.ctrlKey && (e.key.toLowerCase() === "y" || (e.shiftKey && e.key.toLowerCase() === "z"))) {
      e.preventDefault();
      redoEditor();
    } else if (e.ctrlKey && e.key.toLowerCase() === "s") {
      e.preventDefault();
      exportEditedPdf();
    } else if (e.ctrlKey && (e.key === "=" || e.key === "+")) {
      e.preventDefault();
      state.pdfZoom = Math.min(2.2, +(state.pdfZoom + 0.15).toFixed(2));
      $("#pdfZoomLabel").textContent = `${Math.round(state.pdfZoom * 100)}%`;
      renderActivePdfPage();
    } else if (e.ctrlKey && e.key === "-") {
      e.preventDefault();
      state.pdfZoom = Math.max(0.5, +(state.pdfZoom - 0.15).toFixed(2));
      $("#pdfZoomLabel").textContent = `${Math.round(state.pdfZoom * 100)}%`;
      renderActivePdfPage();
    } else if ((e.key === "Delete" || e.key === "Backspace") && state.selectedAnnotId) {
      e.preventDefault();
      pushHistory();
      state.annotations = state.annotations.filter((x) => x.id !== state.selectedAnnotId);
      state.selectedAnnotId = null;
      renderActivePdfPage();
    } else if (e.key === "PageUp" && state.activePagePos > 0) {
      e.preventDefault();
      state.activePagePos--;
      renderPdfThumbs();
      renderActivePdfPage();
    } else if (e.key === "PageDown" && state.activePagePos < state.pageOrder.length - 1) {
      e.preventDefault();
      state.activePagePos++;
      renderPdfThumbs();
      renderActivePdfPage();
    }
  }

  // -------------------------------------------------------------------------
  // Event Binding
  // -------------------------------------------------------------------------
  function bindEvents() {
    $$(".nav-item").forEach((b) => (b.onclick = () => switchTab(b.dataset.tab)));
    $("#btnOpenOutputs").onclick = () => openFolder(null, "outputs");
    $("#btnOpenWatch").onclick = openWatchModal;
    $("#btnCloseWatchModal").onclick = () => $("#watchModal").classList.add("hidden");
    $("#watchModal").onclick = (e) => { if (e.target.id === "watchModal") $("#watchModal").classList.add("hidden"); };
    $("#btnWatchEnable").onclick = () => toggleWatch(true);
    $("#btnWatchDisable").onclick = () => toggleWatch(false);
    $("#btnWatchOpenFolder").onclick = () => openFolder(null, "watch");

    $("#btnStartBatch").onclick = startBatch;
    $("#btnZipAll").onclick = downloadAllZip;
    $("#btnClearPending").onclick = () => { state.pendingFiles = []; renderPending(); };
    $("#btnClearHistory").onclick = async () => {
      try {
        await apiJson("/api/jobs/history", { method: "DELETE" });
        refreshJobs();
        toast("Geçmiş temizlendi.", "ok");
      } catch (e) {
        toast(e.message, "err");
      }
    };

    // Presets
    $("#presetSelect").onchange = (e) => applyPreset(e.target.value);
    $("#btnSavePreset").onclick = saveCurrentPreset;
    $("#btnDeletePreset").onclick = deleteSelectedPreset;

    // Dropzone
    const dz = $("#dropzone");
    const fi = $("#fileInput");
    dz.onclick = () => fi.click();
    fi.onchange = () => { handleFilesUpload(fi.files); fi.value = ""; };
    dz.addEventListener("dragover", (e) => { e.preventDefault(); dz.classList.add("drag-over"); });
    dz.addEventListener("dragleave", () => dz.classList.remove("drag-over"));
    dz.addEventListener("drop", (e) => {
      e.preventDefault();
      dz.classList.remove("drag-over");
      handleFilesUpload(e.dataTransfer.files);
    });

    // Image presets
    $("#imgQuality").oninput = (e) => { $("#imgQualityVal").textContent = `${e.target.value}%`; };
    $$("[data-img-preset]").forEach((btn) => {
      btn.onclick = () => {
        $$("[data-img-preset]").forEach((c) => c.classList.remove("active"));
        btn.classList.add("active");
        const map = { max: 55, balanced: 80, high: 94 };
        const p = btn.dataset.imgPreset;
        $("#imgQuality").value = map[p];
        $("#imgQualityVal").textContent = `${map[p]}%`;
      };
    });

    // Watermark side image
    $("#wmOpacity").oninput = (e) => { $("#wmOpacityVal").textContent = `${e.target.value}%`; };
    $("#btnPickWmImg").onclick = () => $("#wmImageInput").click();
    $("#wmImageInput").onchange = async (e) => {
      const f = e.target.files[0];
      e.target.value = "";
      if (!f) return;
      try {
        const up = await uploadSideFile(f);
        if (up) {
          state.wmImageFileId = up.fileId;
          state.wmImageName = up.originalName;
          $("#wmImgChipName").textContent = up.originalName;
          $("#wmImgChip").classList.remove("hidden");
          toast("Filigran logosu yüklendi.", "ok");
        }
      } catch (err) {
        toast(err.message, "err");
      }
    };
    $("#btnClearWmImg").onclick = () => {
      state.wmImageFileId = null;
      state.wmImageName = null;
      $("#wmImgChip").classList.add("hidden");
    };

    // Video controls & presets
    $("#vidOp").onchange = updateVideoControlVisibility;
    $("#vidFormat").onchange = updateVideoControlVisibility;
    $("#vidCrf").oninput = (e) => { $("#vidCrfVal").textContent = e.target.value; };
    $$("[data-vid-preset]").forEach((btn) => {
      btn.onclick = () => {
        $$("[data-vid-preset]").forEach((c) => c.classList.remove("active"));
        btn.classList.add("active");
        const p = btn.dataset.vidPreset;
        if (p === "small") { $("#vidCrf").value = 32; $("#vidRes").value = "480"; }
        else if (p === "balanced") { $("#vidCrf").value = 26; $("#vidRes").value = "original"; }
        else { $("#vidCrf").value = 20; $("#vidRes").value = "original"; }
        $("#vidCrfVal").textContent = $("#vidCrf").value;
      };
    });

    // Subtitle side file
    $("#btnPickSub").onclick = () => $("#subInput").click();
    $("#subInput").onchange = async (e) => {
      const f = e.target.files[0];
      e.target.value = "";
      if (!f) return;
      try {
        const up = await uploadSideFile(f);
        if (up) {
          state.subtitleFileId = up.fileId;
          state.subtitleName = up.originalName;
          $("#subChipName").textContent = up.originalName;
          $("#subChip").classList.remove("hidden");
          toast("Altyazı dosyası yüklendi.", "ok");
        }
      } catch (err) {
        toast(err.message, "err");
      }
    };
    $("#btnClearSub").onclick = () => {
      state.subtitleFileId = null;
      state.subtitleName = null;
      $("#subChip").classList.add("hidden");
    };

    // Trim preview controls
    $("#btnCloseTrimPreview").onclick = () => {
      $("#trimVideoEl").pause();
      $("#trimPreviewPanel").classList.add("hidden");
    };
    $("#btnSetTrimStart").onclick = () => {
      const t = $("#trimVideoEl").currentTime.toFixed(1);
      if (state.activeTab === "audio") $("#audStart").value = t;
      else $("#vidStart").value = t;
      toast(`Başlangıç: ${t} sn`);
    };
    $("#btnSetTrimEnd").onclick = () => {
      const t = $("#trimVideoEl").currentTime.toFixed(1);
      if (state.activeTab === "audio") $("#audEnd").value = t;
      else $("#vidEnd").value = t;
      toast(`Bitiş: ${t} sn`);
    };

    // Doc mode cards & stamp opacity
    $("#docWmOpacity").oninput = (e) => { $("#docWmOpacityVal").textContent = `${e.target.value}%`; };
    $$(".mode-card").forEach((c) => {
      c.onclick = () => {
        $$(".mode-card").forEach((x) => x.classList.remove("active"));
        c.classList.add("active");
        state.docOp = c.dataset.docOp;
        $("#docFormat").value = c.dataset.docFmt;
        updateDocWraps();
      };
    });
    $("#docFormat").addEventListener("change", (e) => {
      if (e.isTrusted || state.docOp === "pdf_to_images") {
        state.docOp = "convert";
      }
      if ((state.docOp || "convert") === "convert") {
        const fmt = $("#docFormat").value;
        $$("#docModeCards .mode-card").forEach((c) => {
          c.classList.toggle("active", c.dataset.docOp === "convert" && c.dataset.docFmt === fmt);
        });
      }
      updateDocWraps();
    });

    // Compare Modal close
    $("#btnCloseCompare").onclick = () => $("#compareModal").classList.add("hidden");
    $("#compareModal").onclick = (e) => { if (e.target.id === "compareModal") $("#compareModal").classList.add("hidden"); };

    // PDF & LaTeX Studio controls
    $("#btnModeDirectPdf").onclick = () => setStudioMode("direct");
    $("#btnModeTexSource").onclick = () => setStudioMode("tex");

    const pdfInp = $("#pdfEditorFileInput");
    $("#btnOpenPdfInEditor").onclick = () => pdfInp.click();
    $("#btnOpenPdfHero").onclick = () => pdfInp.click();
    pdfInp.onchange = () => { if (pdfInp.files[0]) openPdfFileInEditor(pdfInp.files[0]); pdfInp.value = ""; };

    const scroll = $("#pdfCanvasScroll");
    scroll.addEventListener("dragover", (e) => e.preventDefault());
    scroll.addEventListener("drop", (e) => {
      e.preventDefault();
      const f = Array.from(e.dataTransfer.files).find((x) => /\.pdf$/i.test(x.name));
      if (f) openPdfFileInEditor(f);
    });

    $$("[data-tool]").forEach((b) => {
      b.onclick = () => {
        if (b.dataset.tool === "image") {
          if (!state.pdfSession) return toast("Önce bir PDF açın.", "err");
          $("#overlayImageInput").click();
          return;
        }
        state.pdfTool = b.dataset.tool;
        $$("[data-tool]").forEach((x) => x.classList.toggle("active", x === b));
        renderActivePdfPage();
      };
    });

    $("#overlayImageInput").onchange = (e) => {
      const f = e.target.files[0];
      if (!f || !state.pdfSession) return;
      const reader = new FileReader();
      reader.onload = () => {
        pushHistory();
        const po = state.pageOrder[state.activePagePos];
        state.annotations.push({
          id: "img_" + Date.now(),
          pageIndex: po.originalPageIndex,
          type: "image",
          x: 60, y: 60, w: 140, h: 70,
          dataUrl: reader.result,
        });
        renderActivePdfPage();
      };
      reader.readAsDataURL(f);
      e.target.value = "";
    };

    $("#btnEdBold").onclick = () => { state.edBold = !state.edBold; $("#btnEdBold").style.borderColor = state.edBold ? "var(--accent)" : ""; };
    $("#btnEdItalic").onclick = () => { state.edItalic = !state.edItalic; $("#btnEdItalic").style.borderColor = state.edItalic ? "var(--accent)" : ""; };
    $("#btnZoomIn").onclick = () => { state.pdfZoom = Math.min(2.2, +(state.pdfZoom + 0.15).toFixed(2)); $("#pdfZoomLabel").textContent = `${Math.round(state.pdfZoom * 100)}%`; renderActivePdfPage(); };
    $("#btnZoomOut").onclick = () => { state.pdfZoom = Math.max(0.5, +(state.pdfZoom - 0.15).toFixed(2)); $("#pdfZoomLabel").textContent = `${Math.round(state.pdfZoom * 100)}%`; renderActivePdfPage(); };
    $("#btnPdfUndo").onclick = undoEditor;
    $("#btnPdfRedo").onclick = redoEditor;
    $("#btnReplaceAll").onclick = replaceAllInPdf;

    $("#pdfPageStage").addEventListener("click", handleCanvasClick);
    $("#btnExportEditedPdf").onclick = exportEditedPdf;
    $("#btnPdfToTex").onclick = convertPdfSessionToTex;

    setupSignaturePad();

    // LaTeX formula modal
    $("#btnCloseLatexModal").onclick = () => $("#latexModal").classList.add("hidden");
    $("#btnCancelLatex").onclick = () => $("#latexModal").classList.add("hidden");
    $("#latexModal").onclick = (e) => { if (e.target.id === "latexModal") $("#latexModal").classList.add("hidden"); };
    $("#btnApplyLatex").onclick = applyLatexModal;
    $("#latexFormulaInput").oninput = () => {
      clearTimeout(state.latexDebounce);
      state.latexDebounce = setTimeout(refreshLatexFormulaPreview, 220);
    };
    $("#latexFormulaSize").oninput = refreshLatexFormulaPreview;
    $("#latexFormulaColor").oninput = refreshLatexFormulaPreview;
    $$("[data-eq-snip]").forEach((b) => {
      b.onclick = () => {
        const ta = $("#latexFormulaInput");
        const start = ta.selectionStart || ta.value.length;
        ta.value = ta.value.slice(0, start) + b.dataset.eqSnip + ta.value.slice(ta.selectionEnd || start);
        ta.focus();
        refreshLatexFormulaPreview();
      };
    });

    // LaTeX .tex source editor
    $("#texTemplateSelect").onchange = (e) => {
      $("#texSourceInput").value = TEX_TEMPLATES[e.target.value] || TEX_TEMPLATES.empty;
      compileTex(true);
    };
    $("#texSourceInput").oninput = () => {
      clearTimeout(state.texDebounce);
      state.texDebounce = setTimeout(() => compileTex(true), 600);
    };
    $("#texSourceInput").addEventListener("keydown", (e) => {
      if (e.key === "Tab") {
        e.preventDefault();
        const ta = e.target;
        const s = ta.selectionStart;
        ta.value = ta.value.slice(0, s) + "  " + ta.value.slice(ta.selectionEnd);
        ta.selectionStart = ta.selectionEnd = s + 2;
      }
    });
    $$("[data-tex-snip]").forEach((b) => {
      b.onclick = () => {
        const ta = $("#texSourceInput");
        const s = ta.selectionStart || ta.value.length;
        ta.value = ta.value.slice(0, s) + b.dataset.texSnip + ta.value.slice(ta.selectionEnd || s);
        ta.focus();
        compileTex(true);
      };
    });
    $("#btnUploadTex").onclick = () => $("#texFileInput").click();
    $("#texFileInput").onchange = async (e) => {
      const f = e.target.files[0];
      if (!f) return;
      $("#texSourceInput").value = await f.text();
      compileTex(true);
      e.target.value = "";
    };
    $("#btnUploadBib").onclick = () => $("#bibFileInput").click();
    $("#bibFileInput").onchange = async (e) => {
      const files = Array.from(e.target.files || []);
      e.target.value = "";
      for (const f of files) {
        const content = await f.text();
        const existing = state.bibFiles.findIndex((b) => b.name === f.name);
        if (existing >= 0) state.bibFiles[existing].content = content;
        else state.bibFiles.push({ name: f.name, content });
      }
      renderBibChip();
      if (files.length) toast(`${files.length} kaynakça (.bib) eklendi.`, "ok");
    };
    $("#btnClearBib").onclick = () => {
      state.bibFiles = [];
      renderBibChip();
    };
    $("#btnCompileTexPreview").onclick = () => compileTex(true);
    $("#btnCompileTexPdf").onclick = () => compileTex(false);
    $("#btnOpenCompiledInEditor").onclick = async () => {
      if (!state.lastCompiledPdfSessionFile) return;
      const res = await fetch(`/api/files/output/${state.lastCompiledPdfSessionFile}`);
      const blob = await res.blob();
      const file = new File([blob], "latex_derlenen.pdf", { type: "application/pdf" });
      setStudioMode("direct");
      openPdfFileInEditor(file);
    };

    document.addEventListener("keydown", handleGlobalKeydown);
  }

  // Init
  bindEvents();
  refreshPresetSelect();
  updateDocWraps();
  updateVideoControlVisibility();
  loadSystemStatus();
  refreshJobs();
  connectJobsStream();
})();
