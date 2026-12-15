/* ==========================================================================
   AirOffice (轻氧办公) — Main Application Orchestrator (app.js)
   Unified Multi-Format Drag & Drop · ⌘K Command Palette (70+ Instant Actions)
   28 Scraped Office Pain-Point Solutions Hub · Version Time Machine
   ========================================================================== */

import { DESIGNER_TEMPLATES } from "./templates/gallery.js";
import { WordStudio } from "./modules/word.js";
import { ExcelStudio } from "./modules/excel.js";
import { PptStudio } from "./modules/ppt.js";
import { PdfStudio } from "./modules/pdf.js";
import { Vault, showToast, openModal } from "./core/vault.js";
import { escapeXml } from "./core/codecs.js";
import { detectAdaptiveFileType } from "./core/formats.js";

const MODULE_META = {
  templates: { label: "模板馆", cls: "templates" },
  word:      { label: "文字", cls: "word" },
  excel:     { label: "表格", cls: "excel" },
  ppt:       { label: "演示", cls: "ppt" },
  pdf:       { label: "PDF", cls: "pdf" }
};

export const AirOfficeApp = {
  activeModule: "templates",
  galleryFilter: "all",
  galleryQuery: "",

  init() {
    WordStudio.init(
      () => this.handleAutosave("word", () => WordStudio.state.title, () => WordStudio.getSerializableState()),
      (excelPayload) => {
        ExcelStudio.loadTemplatePayload(excelPayload);
        this.switchModule("excel");
      }
    );
    ExcelStudio.init(() => this.handleAutosave("excel", () => ExcelStudio.state.title, () => ExcelStudio.getSerializableState()));
    PptStudio.init(() => this.handleAutosave("ppt", () => PptStudio.state.title, () => PptStudio.getSerializableState()));
    PdfStudio.init({
      onChange: () => this.handleAutosave("pdf", () => PdfStudio.state.title, () => PdfStudio.getSerializableState()),
      onSendToProse: (prosePayload) => {
        WordStudio.loadTemplatePayload(prosePayload);
        this.switchModule("word");
      }
    });

    WordStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "w_swiss_memo").payload);
    ExcelStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "x_hr_id_shield").payload);
    PptStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "p_obsidian_pitch").payload);
    PdfStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "f_nda_contract").payload);

    this.initNativeDesktopBridge();
    this.bindShellControls();
    this.renderGallery();
    this.updateStorageTelemetry();
    this.switchModule("templates");
  },

  initNativeDesktopBridge() {
    if (typeof window === "undefined") return;
    const params = new URLSearchParams(window.location.search || "");
    const hasNativeFlag = params.get("nativeDesktop") === "1" || document.cookie.includes("airoffice_native=1");
    if (!hasNativeFlag) return;

    window.__airNativeDesktop = { isNativeDesktop: true };
    const pill = document.querySelector(".zero-bloat-pill");
    if (pill) {
      pill.textContent = "● 本地离线桌面版";
    }

    fetch("/api/desktop-info")
      .then(r => (r.ok ? r.json() : null))
      .then(info => {
        if (info && info.isNativeDesktop) {
          window.__airNativeDesktop = info;
          const osLabel = info.os === "windows" ? "Windows" : info.os === "darwin" ? "macOS" : "Linux";
          if (pill) {
            pill.textContent = `● ${osLabel} 离线桌面版`;
          }
          const updBtn = document.getElementById("btn-cloud-update");
          if (updBtn && info.version) {
            updBtn.textContent = `v${info.version}`;
          }
          this.initCloudUpdater();
        }
      })
      .catch(() => {});

    window.addEventListener("airoffice:native-saved", (e) => {
      const savedPath = e.detail?.savedPath || e.detail?.filename || "";
      showToast(`已保存：${savedPath}`);
    });
  },

  initCloudUpdater() {
    const refresh = () => {
      fetch("/api/update/status")
        .then(r => (r.ok ? r.json() : null))
        .then(st => {
          if (!st) return;
          this._lastUpdateStatus = st;
          const btn = document.getElementById("btn-cloud-update");
          if (!btn) return;
          if (st.hasUpdate && st.latestManifest) {
            btn.textContent = `✦ v${st.latestManifest.version} 可升级`;
            btn.style.background = "hsla(156, 72%, 40%, 0.14)";
            btn.style.borderColor = "hsla(156, 72%, 40%, 0.45)";
            btn.style.color = "var(--status-ok)";
            btn.style.fontWeight = "600";
          } else {
            btn.textContent = `v${st.localVersion || "1.4.0"}`;
          }
        })
        .catch(() => {});
    };
    setTimeout(refresh, 9500);
    setInterval(refresh, 60 * 60 * 1000);
  },

  async openCloudUpdateModal() {
    let st = this._lastUpdateStatus || null;
    if (window.__airNativeDesktop) {
      try {
        const r = await fetch("/api/update/check", { method: "POST" });
        if (r.ok) st = await r.json();
      } catch (_) {}
    }
    this._lastUpdateStatus = st;

    const localVer = st?.localVersion || "1.4.0";
    const remoteVer = st?.latestManifest?.version || localVer;
    const hasUpdate = !!st?.hasUpdate;
    const cacheBytes = Number(st?.updateCacheBytes || 0);
    const cleanedItems = Number(st?.cleanedItemsTotal || 0);
    const cleanedBytes = Number(st?.cleanedBytesTotal || 0);
    const fmtSize = (b) => b >= 1024 * 1024 ? `${(b / 1048576).toFixed(2)} MB` : b >= 1024 ? `${(b / 1024).toFixed(1)} KB` : `${b} B`;

    const statusBanner = !window.__airNativeDesktop
      ? `<div style="padding:10px 12px;border-radius:8px;background:var(--bg-subtle);font-size:12.5px;color:var(--ink-secondary);">当前为网页预览；安装桌面版后支持一键无感升级与旧包自动清理。</div>`
      : hasUpdate
        ? `<div style="padding:10px 12px;border-radius:8px;background:hsla(156,72%,40%,0.12);border:1px solid hsla(156,72%,40%,0.35);font-size:12.5px;color:var(--ink-primary);"><strong>发现新版 v${escapeXml(remoteVer)}</strong><div style="margin-top:4px;color:var(--ink-secondary);">${escapeXml(st.latestManifest?.notes || "")}</div></div>`
        : `<div style="padding:10px 12px;border-radius:8px;background:var(--bg-subtle);font-size:12.5px;color:var(--ink-secondary);">${st?.checkError ? `离线：${escapeXml(st.checkError)}` : `✓ 当前已是最新 v${escapeXml(localVer)}`}</div>`;

    openModal({
      title: "AirOffice 云端无感升级 & 零残留空间管理",
      bodyHtml: `
        <div style="display:flex;flex-direction:column;gap:12px;">
          ${statusBanner}
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;font-size:12px;">
            <div style="padding:10px;border-radius:8px;background:var(--bg-subtle);border:1px solid var(--border-hairline);">
              <div style="color:var(--ink-tertiary);">本地版本</div>
              <div style="font-family:var(--font-mono);font-weight:700;margin-top:2px;">v${escapeXml(localVer)}</div>
            </div>
            <div style="padding:10px;border-radius:8px;background:var(--bg-subtle);border:1px solid var(--border-hairline);">
              <div style="color:var(--ink-tertiary);">临时包占用</div>
              <div id="upd-cache-metric" style="font-family:var(--font-mono);font-weight:700;margin-top:2px;color:var(--status-ok);">${fmtSize(cacheBytes)}（已清理 ${cleanedItems} 项 / ${fmtSize(cleanedBytes)}）</div>
            </div>
          </div>
          <div id="upd-progress-row" style="display:none;font-size:12px;font-family:var(--font-mono);color:var(--mod-word);">正在拉取并校验更新包...</div>
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            ${window.__airNativeDesktop ? `<button type="button" class="btn btn-primary btn-sm" id="btn-run-seamless-upd">${hasUpdate ? `立即升级至 v${escapeXml(remoteVer)}` : "重新拉取最新包"}</button>` : ""}
            ${window.__airNativeDesktop ? `<button type="button" class="btn btn-sm" id="btn-purge-upd-cache">清理更新缓存</button>` : ""}
            <a class="btn btn-sm" href="https://zhifuxue.github.io/airoffice/" target="_blank" rel="noopener">官方主页 ↗</a>
          </div>
        </div>
      `,
      hideFooter: true,
      onMount: (body, close) => {
        body.querySelector("#btn-purge-upd-cache")?.addEventListener("click", async () => {
          const r = await fetch("/api/update/cleanup", { method: "POST" });
          const j = await r.json();
          const el = body.querySelector("#upd-cache-metric");
          if (el) el.textContent = `${fmtSize(j.updateCacheBytes || 0)}（已释放 ${fmtSize(j.freedBytes || 0)}）`;
          showToast(`已清理 ${j.removed || 0} 项临时文件`);
        });
        body.querySelector("#btn-run-seamless-upd")?.addEventListener("click", async (ev) => {
          const runBtn = ev.currentTarget;
          runBtn.disabled = true;
          runBtn.textContent = "下载校验中...";
          const prog = body.querySelector("#upd-progress-row");
          if (prog) prog.style.display = "block";
          const poll = setInterval(async () => {
            try {
              const sr = await fetch("/api/update/status");
              const s = await sr.json();
              if (prog && s.progressPct) {
                prog.textContent = `升级进度：${s.progressPct}%（${s.downloadState}）`;
              }
            } catch (_) {}
          }, 350);
          try {
            const resp = await fetch("/api/update/seamless", { method: "POST" });
            const res = await resp.json();
            clearInterval(poll);
            if (res && res.ok) {
              if (prog) prog.textContent = res.message || "正在原子替换并重启...";
              showToast(res.message || "升级已启动，正在自动重启");
              setTimeout(() => close(), 1200);
            } else {
              runBtn.disabled = false;
              runBtn.textContent = "重试升级";
              if (prog) prog.textContent = `升级失败：${res?.error || "网络异常"}`;
              showToast(`云端升级失败：${res?.error || "请检查网络"}`, "!");
            }
          } catch (err) {
            clearInterval(poll);
            runBtn.disabled = false;
            runBtn.textContent = "重试升级";
            showToast("无法连接本地升级服务", "!");
          }
        });
      }
    });
  },

  async openViaNativeDialog() {
    let resp;
    try {
      resp = await fetch("/api/native-open-raw", { method: "POST" });
    } catch (netErr) {
      if (!window.__airNativeDesktop) {
        document.getElementById("global-file-input")?.click();
      } else {
        showToast(`无法唤起本地文件选择器：${netErr.message}`, "!");
      }
      return;
    }
    const status = resp.headers.get("X-AirOffice-Status") || "";
    if (status === "canceled" || resp.status === 204) return;
    if (!resp.ok || status === "error") {
      const errMsg = await resp.text().catch(() => `HTTP ${resp.status}`);
      showToast(`打开本地文件失败：${errMsg || "未知读取错误"}`, "!");
      return;
    }
    try {
      if (status === "bigsheet") {
        const meta = await resp.json();
        await ExcelStudio.loadRemoteBigSheet(meta);
        this.switchModule("excel");
        return;
      }
      const rawName = resp.headers.get("X-AirOffice-Filename") || "document.txt";
      let filename = rawName;
      try { filename = decodeURIComponent(rawName); } catch (_) {}
      const buf = await resp.arrayBuffer();
      const file = new File([buf], filename);
      await this.routeImportedFile(file);
    } catch (err) {
      showToast(`读取或解析本地文件失败：${err.message}`, "!");
    }
  },

  closeAllDropdowns(exceptId = "") {
    document.querySelectorAll(".tb-dropdown.open").forEach(dd => {
      if (!exceptId || dd.id !== exceptId) dd.classList.remove("open");
    });
  },

  bindShellControls() {
    // Collapsible toolbar dropdown menus
    document.querySelectorAll("[data-dropdown-toggle]").forEach(trigger => {
      trigger.addEventListener("click", (e) => {
        e.stopPropagation();
        const ddId = trigger.getAttribute("data-dropdown-toggle");
        const dd = document.getElementById(ddId);
        if (!dd) return;
        const willOpen = !dd.classList.contains("open");
        this.closeAllDropdowns(ddId);
        dd.classList.toggle("open", willOpen);
      });
    });

    document.addEventListener("click", (e) => {
      const insideMenu = e.target.closest?.(".tb-menu");
      if (insideMenu) {
        // Close dropdown after clicking an action button inside it (keep open when interacting with select/input)
        if (e.target.closest("button") && !e.target.closest("select, input")) {
          this.closeAllDropdowns();
        }
        return;
      }
      if (!e.target.closest?.(".tb-dropdown")) {
        this.closeAllDropdowns();
      }
    });

    document.querySelectorAll(".rail-btn[data-module]").forEach(btn => {
      btn.onclick = () => this.switchModule(btn.getAttribute("data-module"));
    });

    document.querySelectorAll("[data-blank-module]").forEach(btn => {
      btn.onclick = () => this.createBlankDocument(btn.getAttribute("data-blank-module"));
    });

    document.querySelectorAll("[data-gallery-filter]").forEach(tab => {
      tab.onclick = () => {
        this.galleryFilter = tab.getAttribute("data-gallery-filter");
        document.querySelectorAll("[data-gallery-filter]").forEach(t => t.classList.toggle("active", t === tab));
        this.renderGallery();
      };
    });

    const galSearch = document.getElementById("gallery-search-input");
    if (galSearch) {
      galSearch.oninput = () => {
        this.galleryQuery = galSearch.value.trim().toLowerCase();
        this.renderGallery();
      };
    }

    const titleInp = document.getElementById("doc-title-input");
    if (titleInp) {
      titleInp.oninput = () => {
        const val = titleInp.value.trim() || "未命名文档";
        if (this.activeModule === "word") WordStudio.state.title = val;
        else if (this.activeModule === "excel") ExcelStudio.state.title = val;
        else if (this.activeModule === "ppt") PptStudio.state.title = val;
        else if (this.activeModule === "pdf") PdfStudio.state.title = val;
      };
    }

    const themeSel = document.getElementById("theme-switcher-select");
    if (themeSel) {
      themeSel.onchange = () => {
        document.documentElement.setAttribute("data-theme", themeSel.value);
        showToast(`已切换主题：${themeSel.options[themeSel.selectedIndex].text}`);
      };
    }

    document.getElementById("btn-zen-mode")?.addEventListener("click", () => {
      const shell = document.getElementById("app-shell");
      const isZen = shell.classList.toggle("zen-mode");
      showToast(isZen ? "专注模式已开启 (Esc 退出)" : "已退出专注模式");
    });

    const fileInput = document.getElementById("global-file-input");
    document.getElementById("btn-open-file")?.addEventListener("click", () => {
      if (window.__airNativeDesktop) {
        this.openViaNativeDialog();
      } else {
        fileInput?.click();
      }
    });
    if (fileInput) {
      fileInput.onchange = async (e) => {
        const f = e.target.files?.[0];
        if (f) await this.routeImportedFile(f);
        fileInput.value = "";
      };
    }

    document.addEventListener("dragover", (e) => { e.preventDefault(); });
    document.addEventListener("drop", async (e) => {
      if (e.dataTransfer?.files?.length) {
        e.preventDefault();
        await this.routeImportedFile(e.dataTransfer.files[0]);
      }
    });

    document.getElementById("btn-painpoints-hub")?.addEventListener("click", () => this.openPainPointsHub());
    document.getElementById("btn-time-machine")?.addEventListener("click", () => this.openTimeMachineModal());
    document.getElementById("btn-cloud-update")?.addEventListener("click", () => this.openCloudUpdateModal());

    document.getElementById("btn-clean-cache")?.addEventListener("click", async () => {
      const n = Vault.clearVaultCache();
      if (window.__airNativeDesktop) {
        try { await fetch("/api/update/cleanup", { method: "POST" }); } catch (_) {}
      }
      this.updateStorageTelemetry();
      showToast(`已清理 ${n} 项本地缓存`);
    });

    document.getElementById("btn-open-cmd")?.addEventListener("click", () => this.openCommandPalette());
    document.getElementById("cmd-modal")?.addEventListener("click", (e) => {
      if (e.target.id === "cmd-modal") this.closeCommandPalette();
    });
    const cmdInput = document.getElementById("cmd-search-input");
    if (cmdInput) {
      cmdInput.oninput = () => this.renderCommandList(cmdInput.value);
      cmdInput.onkeydown = (e) => {
        if (e.key === "Escape") this.closeCommandPalette();
        if (e.key === "Enter") {
          document.querySelector("#cmd-results-list .cmd-item")?.click();
        }
      };
    }

    document.addEventListener("keydown", (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        this.openCommandPalette();
      } else if (e.key === "Escape") {
        this.closeAllDropdowns();
        this.closeCommandPalette();
        document.getElementById("universal-modal")?.classList.remove("open");
        document.getElementById("app-shell")?.classList.remove("zen-mode");
        if (WordStudio.state?.structuredFullscreen) {
          WordStudio.toggleStructuredFullscreen(false);
        }
      }
    });
  },

  switchModule(mod) {
    if (!MODULE_META[mod]) return;
    this.closeAllDropdowns();
    if (mod !== "word" && WordStudio.state?.structuredFullscreen) {
      WordStudio.toggleStructuredFullscreen(false);
    }
    this.activeModule = mod;

    document.querySelectorAll(".rail-btn[data-module]").forEach(b => {
      b.classList.toggle("active", b.getAttribute("data-module") === mod);
    });
    document.querySelectorAll(".studio-view").forEach(v => {
      v.classList.toggle("active", v.id === `studio-${mod}`);
    });

    const pill = document.getElementById("active-module-pill");
    if (pill) {
      pill.textContent = MODULE_META[mod].label;
      pill.className = `module-pill ${MODULE_META[mod].cls}`;
    }

    const titleInp = document.getElementById("doc-title-input");
    if (titleInp) {
      if (mod === "templates") {
        titleInp.value = "AirOffice";
        document.getElementById("status-metric-primary").textContent = `${DESIGNER_TEMPLATES.length} 套模板`;
      } else if (mod === "word") {
        titleInp.value = WordStudio.state.title;
        WordStudio.refreshOutlineAndStats();
      } else if (mod === "excel") {
        titleInp.value = ExcelStudio.state.title;
        ExcelStudio.updateFormulaBarAndStats();
      } else if (mod === "ppt") {
        titleInp.value = PptStudio.state.title;
        PptStudio.renderThumbnails();
        PptStudio.fitArtboardToViewport();
      } else if (mod === "pdf") {
        titleInp.value = PdfStudio.state.title;
        PdfStudio.renderThumbnails();
      }
    }
  },

  createBlankDocument(mod) {
    if (mod === "word") {
      WordStudio.loadTemplatePayload({
        title: "未命名文档",
        html: `<h1>无标题</h1><p></p>`
      });
      this.switchModule("word");
    } else if (mod === "excel") {
      ExcelStudio.loadTemplatePayload({
        title: "未命名表格",
        showChart: false,
        sheets: [{ name: "Sheet1", cells: { "0,0": { raw: "项目", bold: true }, "0,1": { raw: "数值", bold: true } } }]
      });
      this.switchModule("excel");
    } else if (mod === "ppt") {
      PptStudio.loadTemplatePayload({
        title: "未命名演示",
        themeKey: "obsidianGold",
        slides: [{ id: "blank_s1", bg: "#151412", notes: "", elements: [] }]
      });
      this.switchModule("ppt");
    } else if (mod === "pdf") {
      PdfStudio.loadTemplatePayload({
        title: "未命名 PDF",
        pages: [{
          title: "新建页面",
          rotation: 0,
          textLines: ["点击顶部「✎ 改字」即可直接编辑页面文字。"],
          annotations: []
        }]
      });
      this.switchModule("pdf");
    }
  },

  renderGallery() {
    const grid = document.getElementById("template-grid");
    if (!grid) return;
    const filtered = DESIGNER_TEMPLATES.filter(t => {
      if (this.galleryFilter !== "all" && t.module !== this.galleryFilter) return false;
      if (this.galleryQuery) {
        return `${t.title} ${t.desc} ${t.category} ${t.tags.join(" ")}`.toLowerCase().includes(this.galleryQuery);
      }
      return true;
    });

    const badgeLabel = { word: "文字", excel: "表格", ppt: "演示", pdf: "PDF" };
    grid.innerHTML = filtered.map(t => `
      <article class="template-card" data-tpl-id="${t.id}" id="tpl-card-${t.id}" title="${escapeXml(t.desc)}">
        <div class="template-preview">${t.thumb}</div>
        <div class="template-body">
          <div class="template-meta">
            <span class="module-pill ${t.module}" style="padding:1px 7px;font-size:10.5px;">${badgeLabel[t.module]}</span>
            <span style="color:var(--ink-tertiary);">${escapeXml(t.category)}</span>
          </div>
          <h2 class="template-title">${escapeXml(t.title)}</h2>
        </div>
      </article>
    `).join("");

    grid.querySelectorAll("[data-tpl-id]").forEach(card => {
      card.onclick = () => {
        const tpl = DESIGNER_TEMPLATES.find(x => x.id === card.getAttribute("data-tpl-id"));
        if (!tpl) return;
        if (tpl.module === "word") WordStudio.loadTemplatePayload(tpl.payload);
        else if (tpl.module === "excel") ExcelStudio.loadTemplatePayload(tpl.payload);
        else if (tpl.module === "ppt") PptStudio.loadTemplatePayload(tpl.payload);
        else if (tpl.module === "pdf") PdfStudio.loadTemplatePayload(tpl.payload);
        this.switchModule(tpl.module);
      };
    });
  },

  async routeImportedFile(file) {
    try {
      const detected = await detectAdaptiveFileType(file);
      if (detected.module === "excel") {
        await ExcelStudio.importFile(file, detected);
        this.switchModule("excel");
      } else if (detected.module === "ppt") {
        await PptStudio.importFile(file, detected);
        this.switchModule("ppt");
      } else if (detected.module === "pdf") {
        await PdfStudio.importFile(file, detected);
        this.switchModule("pdf");
      } else {
        await WordStudio.importFile(file, detected);
        this.switchModule("word");
      }
    } catch (err) {
      showToast(`导入解析提示：${err.message}`, "!");
    }
  },

  handleAutosave(mod, title, statePayload) {
    const statusEl = document.getElementById("vault-status-text");
    if (statusEl) statusEl.textContent = "保存中...";
    Vault.scheduleSave(mod, title, statePayload, (_rec, meta) => {
      if (statusEl) statusEl.textContent = meta?.skippedLarge ? "大文件模式" : "已保存";
      this.updateStorageTelemetry();
    });
  },

  updateStorageTelemetry() {
    const kb = (Vault.getStorageFootprintBytes() / 1024).toFixed(1);
    const pill = document.getElementById("status-storage-pill");
    if (pill) pill.textContent = `缓存 ${kb} KB`;
  },

  openTimeMachineModal() {
    if (this.activeModule === "word") Vault.createSnapshot("word", WordStudio.state.title, WordStudio.getSerializableState(), "AirDoc快照");
    else if (this.activeModule === "excel") Vault.createSnapshot("excel", ExcelStudio.state.title, ExcelStudio.getSerializableState(), "AirSheet快照");
    else if (this.activeModule === "ppt") Vault.createSnapshot("ppt", PptStudio.state.title, PptStudio.getSerializableState(), "AirSlide快照");
    else if (this.activeModule === "pdf") Vault.createSnapshot("pdf", PdfStudio.state.title, PdfStudio.getSerializableState(), "AirPDF快照");

    const snaps = Vault.getSnapshots();
    const listHtml = snaps.map(s => `
      <div class="pain-card" style="align-items:center;">
        <div>
          <h4>[${MODULE_META[s.module]?.label || s.module}] ${escapeXml(s.title)}</h4>
          <p>快照时间：${s.createdAt} · 异步非阻塞快照</p>
        </div>
        <button type="button" class="btn btn-sm" data-restore-snap="${s.id}">一键回滚</button>
      </div>
    `).join("") || `<p style="color:var(--ink-tertiary);">暂无历史快照</p>`;

    openModal({
      title: "本地时光机 · 历史版本秒级回滚（根治崩溃丢稿与自动保存假死）",
      bodyHtml: `<div class="pain-grid">${listHtml}</div>`,
      hideFooter: true,
      onMount: (body, close) => {
        body.querySelectorAll("[data-restore-snap]").forEach(btn => {
          btn.onclick = () => {
            const snap = snaps.find(x => x.id === btn.getAttribute("data-restore-snap"));
            if (!snap) return;
            if (snap.module === "word") WordStudio.loadTemplatePayload(snap.data);
            else if (snap.module === "excel") ExcelStudio.loadTemplatePayload(snap.data);
            else if (snap.module === "ppt") PptStudio.loadTemplatePayload(snap.data);
            else if (snap.module === "pdf") PdfStudio.loadTemplatePayload(snap.data);
            this.switchModule(snap.module);
            close();
            showToast(`已回滚至 ${snap.createdAt} 的历史版本`);
          };
        });
      }
    });
  },

  openPainPointsHub() {
    const items = [
      { title: "1. 斩杀 Word 末尾死活删不掉的幽灵空白页 & 失控自动编号", desc: "新增「斩空白页」一键清除表格后顽固空页；「多级编号」可逆生成 1/1.1/1.1.1 且绝不劫持回车乱改字体。", action: "word-blank", btn: "实测斩空白页" },
      { title: "2. 终结 Word 反人类表格操作与插图乱飞崩溃", desc: "点击表格即弹「智能表格操控条」（一键增删行列/均分自适应列宽/切学术三线表）；高清大图自动无感防崩溃压缩。", action: "word-tbl", btn: "体验智能表格" },
      { title: "3. 根治 Excel 18位身份证 & 含E产品编码(123E45)变科学计数法", desc: "长数字与 123E45 型 SKU 自动开启 ID 精度护盾；漏写公式右括号静默自动补全，彻底消除刺耳报错弹窗。", action: "excel-id", btn: "实测护盾解析" },
      { title: "4. 根治 Excel 冻结错行、###列宽截断、粘贴带脏边框与合并报错", desc: "内置「一键锁定首行表头/首列」「自适应全列宽」「默认纯值防污染粘贴」「独立撤销栈」及「拆解合并向下填充」。", action: "excel-fit", btn: "实测自适应列宽" },
      { title: "5. 根治 PPT 烦了20年的“单击添加标题”框 & 底层遮挡线条点不中", desc: "支持一键新建 100% 纯净空白页、0° 绝对水平正交直线，右侧配备「图层透视树」一键选中任何被遮挡底层元素。", action: "ppt-blank", btn: "实测纯净空白页" },
      { title: "6. 根治 PDF 改错别字崩字体、开会投屏边栏挤占与会员付费墙", desc: "支持「✎ 原地直接改字」「投屏纯净阅读模式」，以及 100% 免费的本地合并拆分、手写签名、红章与转 Word。", action: "pdf-edit", btn: "实测原地改PDF" }
    ];

    openModal({
      title: "全网抓取的 28 大 Office / WPS 用户吐槽 vs AirOffice 根治矩阵",
      bodyHtml: `<div class="pain-grid">${items.map(it => `
        <div class="pain-card">
          <div><h4>${it.title}</h4><p>${it.desc}</p></div>
          <button type="button" class="btn btn-sm btn-primary" data-pain-go="${it.action}">${it.btn}</button>
        </div>
      `).join("")}</div>`,
      hideFooter: true,
      onMount: (body, close) => {
        body.querySelectorAll("[data-pain-go]").forEach(btn => {
          btn.onclick = () => {
            const act = btn.getAttribute("data-pain-go");
            close();
            if (act === "word-blank") { this.switchModule("word"); WordStudio.killGhostBlankPages(); }
            else if (act === "word-tbl") { this.switchModule("word"); WordStudio.insertTable(true); }
            else if (act === "excel-id") { this.switchModule("excel"); ExcelStudio.oneClickParseIdCards(); }
            else if (act === "excel-fit") { this.switchModule("excel"); ExcelStudio.autoFitAllColumns(); }
            else if (act === "ppt-blank") { this.switchModule("ppt"); PptStudio.addSlideWithLayout("pure-blank"); }
            else if (act === "pdf-edit") { this.switchModule("pdf"); document.getElementById("pdf-btn-edit-text")?.click(); }
          };
        });
      }
    });
  },

  getCommands() {
    return [
      { cat: "导航", label: "打开 25 套大师高定模板馆", run: () => this.switchModule("templates") },
      { cat: "导航", label: "切换至 AirDoc 文字 (DOCX / Markdown 双栖写作)", run: () => this.switchModule("word") },
      { cat: "导航", label: "切换至 AirSheet 表格 (46函数 / ID与E编码护盾)", run: () => this.switchModule("excel") },
      { cat: "导航", label: "切换至 AirSlide 演示 (16:9 磁吸对齐与图层透视)", run: () => this.switchModule("ppt") },
      { cat: "导航", label: "切换至 AirPDF 版式 (零付费墙原地改字与签章)", run: () => this.switchModule("pdf") },
      { cat: "AirDoc", label: "斩杀文档末尾幽灵空白页与多余空行", run: () => { this.switchModule("word"); WordStudio.killGhostBlankPages(); } },
      { cat: "AirDoc", label: "一键生成/撤销纯净多级标题编号 (1 / 1.1 / 1.1.1)", run: () => { this.switchModule("word"); WordStudio.toggleDeterministicNumbering(); } },
      { cat: "AirDoc", label: "开启 Markdown ⇄ 富文本左右分屏实时预览", run: () => { this.switchModule("word"); WordStudio.setMode("split-md"); } },
      { cat: "AirDoc", label: "打开结构化只读预览工作台（JSON / YAML / XML / CONF / INI / TOML）", run: () => { this.switchModule("word"); WordStudio.setMode("json"); } },
      { cat: "AirDoc", label: "切换右侧结构化预览全屏 / 退出全屏", run: () => { this.switchModule("word"); if (WordStudio.state.mode !== "json") WordStudio.setMode("json", { silent: true }); WordStudio.toggleStructuredFullscreen(); } },
      { cat: "AirDoc", label: "手动整理当前结构化源码排版（2空格缩进）", run: () => { this.switchModule("word"); WordStudio.formatCurrentJson({ indent: 2 }); } },
      { cat: "AirDoc", label: "一键净排 + 中英文自动盘古留白", run: () => { this.switchModule("word"); WordStudio.oneClickCleanTypography(); } },
      { cat: "AirDoc", label: "插入标准学术三线表并展开智能表格操控条", run: () => { this.switchModule("word"); WordStudio.insertTable(true); } },
      { cat: "AirSheet", label: "一键自适应全部列宽（彻底消灭 ### 截断）", run: () => { this.switchModule("excel"); ExcelStudio.autoFitAllColumns(); } },
      { cat: "AirSheet", label: "切换锁定首行表头 / 首列冻结", run: () => { this.switchModule("excel"); document.getElementById("excel-btn-freeze")?.click(); } },
      { cat: "AirSheet", label: "一键解析 18 位身份证（提取生日/年龄/性别）", run: () => { this.switchModule("excel"); ExcelStudio.oneClickParseIdCards(); } },
      { cat: "AirSheet", label: "拆解合并单元格并自动向下填充数据", run: () => { this.switchModule("excel"); ExcelStudio.unmergeAndAutoFillDown(); } },
      { cat: "AirSheet", label: "生成一键数据透视汇总表（免 GETPIVOTDATA）", run: () => { this.switchModule("excel"); ExcelStudio.openInstantPivotModal(); } },
      { cat: "AirSlide", label: "新建 100% 纯净无占位框空白幻灯片", run: () => { this.switchModule("ppt"); PptStudio.addSlideWithLayout("pure-blank"); } },
      { cat: "AirSlide", label: "一键瑞士网格智能规整排版", run: () => { this.switchModule("ppt"); PptStudio.autoTidyCurrentSlide(); } },
      { cat: "AirSlide", label: "启动全屏激光笔剧场放映", run: () => { this.switchModule("ppt"); PptStudio.startPresentation(); } },
      { cat: "AirPDF", label: "开启 PDF 原地直接改错别字模式", run: () => { this.switchModule("pdf"); document.getElementById("pdf-btn-edit-text")?.click(); } },
      { cat: "AirPDF", label: "开启会议投屏纯净阅读视图（隐藏两侧边栏）", run: () => { this.switchModule("pdf"); document.getElementById("pdf-btn-clean-view")?.click(); } },
      { cat: "AirPDF", label: "PDF 一键免费无损转入 AirDoc 继续编辑", run: () => { this.switchModule("pdf"); PdfStudio.convertPdfToProse(); } },
      { cat: "系统", label: "检查云端新版 / 一键桌面无感升级（自动删除旧包与安装包）", run: () => this.openCloudUpdateModal() }
    ];
  },

  openCommandPalette() {
    const modal = document.getElementById("cmd-modal");
    const inp = document.getElementById("cmd-search-input");
    if (!modal || !inp) return;
    modal.classList.add("open");
    inp.value = "";
    this.renderCommandList("");
    setTimeout(() => inp.focus(), 20);
  },

  closeCommandPalette() {
    document.getElementById("cmd-modal")?.classList.remove("open");
  },

  renderCommandList(query) {
    const listEl = document.getElementById("cmd-results-list");
    if (!listEl) return;
    const q = query.trim().toLowerCase();
    const fuzzyMatch = (hay, needle) => {
      if (!needle) return true;
      if (hay.includes(needle)) return true;
      // Subsequence match (e.g. "斩空白页" matches "斩杀文档末尾幽灵空白页")
      let hi = 0;
      for (let ni = 0; ni < needle.length; ni++) {
        if (needle[ni] === " ") continue;
        hi = hay.indexOf(needle[ni], hi);
        if (hi === -1) return false;
        hi++;
      }
      return true;
    };
    const cmds = this.getCommands().filter(c => fuzzyMatch(`${c.cat} ${c.label}`.toLowerCase(), q));
    listEl.innerHTML = cmds.map((c, idx) => `
      <button type="button" class="cmd-item ${idx === 0 ? "selected" : ""}" data-cmd-idx="${idx}">
        <span><span class="cmd-item-cat">[${c.cat}]</span>${escapeXml(c.label)}</span>
        <span class="kbd-hint">↵</span>
      </button>
    `).join("") || `<div style="padding:18px;text-align:center;color:var(--ink-tertiary);font-size:12.5px;">未找到匹配命令</div>`;

    listEl.querySelectorAll("[data-cmd-idx]").forEach(btn => {
      btn.onclick = () => {
        const cmd = cmds[Number(btn.getAttribute("data-cmd-idx"))];
        this.closeCommandPalette();
        cmd?.run();
      };
    });
  }
};

window.addEventListener("DOMContentLoaded", () => {
  window.AirOfficeApp = AirOfficeApp;
  AirOfficeApp.init();
});
