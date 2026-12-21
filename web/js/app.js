/* ==========================================================================
   AirOffice (轻氧办公) — Main Application Orchestrator (app.js)
   Intuitive Open / Save / Save As · Recent Files · Proactive Update Popup
   Unified Multi-Format Drag & Drop · ⌘K Command Palette · SQL & Big-File Routing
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

const RECENT_FILES_KEY = "airoffice_recent_files_v1";
const SKIPPED_UPDATE_KEY = "airoffice_skipped_update_v1";

const DEFAULT_SQL_STARTER = `-- AirOffice SQL 工作台 · 100% 本地离线解析
CREATE TABLE orders (
  order_id INT PRIMARY KEY,
  region VARCHAR(32) NOT NULL,
  product VARCHAR(64),
  amount DECIMAL(12, 2),
  order_date DATE
);

INSERT INTO orders (order_id, region, product, amount, order_date) VALUES
  (1001, '华东', 'AirOffice Pro', 2980.00, '2026-12-01'),
  (1002, '华北', 'AirSheet 引擎', 4500.00, '2026-12-02'),
  (1003, '华东', 'AirSlide 套件', 1860.00, '2026-12-03'),
  (1004, '华南', 'AirOffice Pro', 3200.00, '2026-12-05');

SELECT region, COUNT(*) AS order_count, SUM(amount) AS total_sales
FROM orders
WHERE amount >= 1000
GROUP BY region
ORDER BY total_sales DESC
LIMIT 20;`;

function formatBytesHuman(bytes) {
  const b = Number(bytes) || 0;
  if (b <= 0) return "";
  if (b >= 1024 * 1024) return `${(b / (1024 * 1024)).toFixed(1)} MB`;
  if (b >= 1024) return `${(b / 1024).toFixed(0)} KB`;
  return `${b} B`;
}

export const AirOfficeApp = {
  activeModule: "templates",
  galleryFilter: "all",
  galleryQuery: "",
  _lastUpdateStatus: null,
  _promptedUpdateKey: null,
  _boundFiles: {
    word:  { path: "", filename: "", format: "", dirty: false },
    excel: { path: "", filename: "", format: "", dirty: false },
    ppt:   { path: "", filename: "", format: "", dirty: false },
    pdf:   { path: "", filename: "", format: "", dirty: false }
  },

  init() {
    WordStudio.init(
      () => this.handleAutosave("word", () => WordStudio.state.title, () => WordStudio.getSerializableState()),
      (excelPayload) => {
        ExcelStudio.loadTemplatePayload(excelPayload);
        this.resetBoundFile("excel");
        this.switchModule("excel");
      }
    );
    ExcelStudio.init(() => this.handleAutosave("excel", () => ExcelStudio.state.title, () => ExcelStudio.getSerializableState()));
    PptStudio.init(() => this.handleAutosave("ppt", () => PptStudio.state.title, () => PptStudio.getSerializableState()));
    PdfStudio.init({
      onChange: () => this.handleAutosave("pdf", () => PdfStudio.state.title, () => PdfStudio.getSerializableState()),
      onSendToProse: (prosePayload) => {
        WordStudio.loadTemplatePayload(prosePayload);
        this.resetBoundFile("word");
        this.switchModule("word");
      }
    });

    WordStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "w_swiss_memo").payload);
    ExcelStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "x_hr_id_shield").payload);
    PptStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "p_obsidian_pitch").payload);
    PdfStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "f_nda_contract").payload);

    this.initNativeDesktopBridge();
    this.bindShellControls();
    this.renderRecentFilesMenu();
    this.renderGallery();
    this.updateStorageTelemetry();
    this.switchModule("templates");
  },

  /* ---------- Bound File State, Dirty Indicator & Recent Files ---------- */
  resetBoundFile(mod, info = {}) {
    if (!this._boundFiles[mod]) return;
    this._boundFiles[mod] = {
      path: info.path || "",
      filename: info.filename || "",
      format: info.format || "",
      dirty: false
    };
    if (this.activeModule === mod) this.syncSaveIndicator();
  },

  setDirty(mod, dirty) {
    if (!this._boundFiles[mod]) return;
    this._boundFiles[mod].dirty = !!dirty;
    if (this.activeModule === mod) this.syncSaveIndicator();
  },

  syncSaveIndicator() {
    const mod = this.activeModule;
    const badge = document.querySelector(".vault-badge");
    const statusEl = document.getElementById("vault-status-text");
    const saveBtn = document.getElementById("btn-save-file");
    if (mod === "templates") {
      badge?.classList.remove("is-dirty");
      saveBtn?.classList.remove("has-dirty");
      if (statusEl) statusEl.textContent = "已就绪";
      return;
    }
    const b = this._boundFiles[mod] || { dirty: false, path: "" };
    badge?.classList.toggle("is-dirty", !!b.dirty);
    saveBtn?.classList.toggle("has-dirty", !!b.dirty);
    if (statusEl) {
      statusEl.textContent = b.dirty ? "未保存" : (b.path ? "已同步磁盘" : "已保存");
    }
    if (saveBtn) {
      saveBtn.title = b.path
        ? `直接保存到 ${b.path} (⌘S)`
        : "保存当前文档 (⌘S)";
    }
  },

  getRecentFiles() {
    try {
      const raw = localStorage.getItem(RECENT_FILES_KEY);
      const arr = raw ? JSON.parse(raw) : [];
      return Array.isArray(arr) ? arr : [];
    } catch (_) {
      return [];
    }
  },

  recordRecentFile({ filename, path = "", module = "word", format = "" }) {
    const cleanName = String(filename || "").trim();
    if (!cleanName) return;
    const list = this.getRecentFiles().filter(x => (path ? x.path !== path : x.filename !== cleanName));
    list.unshift({
      filename: cleanName,
      path,
      module,
      format,
      openedAt: Date.now()
    });
    try {
      localStorage.setItem(RECENT_FILES_KEY, JSON.stringify(list.slice(0, 8)));
    } catch (_) {}
    this.renderRecentFilesMenu();
  },

  renderRecentFilesMenu() {
    const host = document.getElementById("recent-files-list");
    if (!host) return;
    const list = this.getRecentFiles();
    if (list.length === 0) {
      host.innerHTML = `<div style="padding:5px 8px;font-size:11.5px;color:var(--ink-tertiary);">暂无最近打开记录</div>`;
      return;
    }
    host.innerHTML = list.map((item, idx) => `
      <button type="button" class="recent-file-item" data-recent-idx="${idx}" title="${escapeXml(item.path || item.filename)}">
        <span class="recent-file-name">${escapeXml(item.filename)}</span>
        <span class="recent-file-tag">${escapeXml((item.format || MODULE_META[item.module]?.label || "FILE").toUpperCase())}</span>
      </button>
    `).join("");

    host.querySelectorAll("[data-recent-idx]").forEach(btn => {
      btn.onclick = () => {
        const entry = list[Number(btn.getAttribute("data-recent-idx"))];
        this.closeAllDropdowns();
        if (entry) this.openRecentFile(entry);
      };
    });
  },

  async openRecentFile(entry) {
    if (window.__airNativeDesktop && entry.path) {
      try {
        const resp = await fetch("/api/native-open-path", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ path: entry.path })
        });
        if (resp.ok) {
          await this.handleNativeOpenResponse(resp);
          return;
        }
      } catch (_) {}
    }
    if (window.__airNativeDesktop) {
      showToast(`请重新选择「${entry.filename}」以授权访问`, "↗");
      await this.openViaNativeDialog();
    } else {
      showToast(`请在文件选择框中打开「${entry.filename}」`, "↗");
      document.getElementById("global-file-input")?.click();
    }
  },

  /* ---------- Intuitive Save (⌘S) & Save As (⌘⇧S) ---------- */
  getSaveFormatsForModule(mod) {
    if (mod === "word") {
      const isStruct = WordStudio.state?.mode === "json";
      const sKind = WordStudio.state?.structuredKind || "json";
      const list = [];
      if (isStruct) {
        const extMap = { sql: ".sql", json: ".json", yaml: ".yaml", xml: ".xml", conf: ".conf" };
        const descMap = { sql: "SQL 脚本源码", json: "JSON 结构化数据", yaml: "YAML 配置", xml: "XML 文档", conf: "配置文件" };
        list.push({ fmt: sKind, ext: extMap[sKind] || ".txt", label: descMap[sKind] || "当前结构化格式" });
      }
      if (WordStudio.state?.mode === "split-md" || WordStudio.state?.mode === "raw-md") {
        list.push({ fmt: "md", ext: ".md", label: "Markdown 文档" });
        list.push({ fmt: "docx", ext: ".docx", label: "Word 文档" });
      } else {
        list.push({ fmt: "docx", ext: ".docx", label: "Word 标准文档" });
        list.push({ fmt: "md", ext: ".md", label: "Markdown 文档" });
      }
      if (!isStruct || sKind !== "sql") list.push({ fmt: "sql", ext: ".sql", label: "SQL 脚本" });
      list.push({ fmt: "pdf", ext: ".pdf", label: "PDF 版式文档" });
      list.push({ fmt: "rtf", ext: ".rtf", label: "RTF 富文本" });
      list.push({ fmt: "txt", ext: ".txt", label: "纯文本" });
      return list;
    }
    if (mod === "excel") {
      const isBig = !!ExcelStudio.isLargeSheetMode?.();
      return isBig
        ? [
            { fmt: "csv", ext: ".csv", label: "CSV 全量流式导出" },
            { fmt: "xlsx", ext: ".xlsx", label: "Excel 工作簿 (当前页)" },
            { fmt: "json", ext: ".json", label: "JSON 数据表" }
          ]
        : [
            { fmt: "xlsx", ext: ".xlsx", label: "Excel 标准工作簿" },
            { fmt: "csv", ext: ".csv", label: "CSV 逗号分隔" },
            { fmt: "json", ext: ".json", label: "JSON 结构数据" },
            { fmt: "pdf", ext: ".pdf", label: "PDF 表格报告" }
          ];
    }
    if (mod === "ppt") {
      return [
        { fmt: "pptx", ext: ".pptx", label: "PowerPoint 演示" },
        { fmt: "slides-md", ext: ".slides.md", label: "Markdown 演示稿" },
        { fmt: "html", ext: ".html", label: "独立网页演示" },
        { fmt: "pdf", ext: ".pdf", label: "PDF 讲义" }
      ];
    }
    if (mod === "pdf") {
      return [
        { fmt: "pdf", ext: ".pdf", label: "PDF 签章文档" },
        { fmt: "docx", ext: ".docx", label: "转为 Word (.docx)" },
        { fmt: "md", ext: ".md", label: "转为 Markdown (.md)" }
      ];
    }
    return [];
  },

  async saveCurrentDocument({ saveAs = false, format = "", customBaseName = "" } = {}) {
    const mod = this.activeModule;
    if (mod === "templates") {
      showToast("请先从模板馆打开或新建一个文档", "i");
      return;
    }
    if (saveAs && !format && !customBaseName) {
      this.openSaveAsModal();
      return;
    }

    const bound = this._boundFiles[mod] || {};
    const formats = this.getSaveFormatsForModule(mod);
    const chosenFmt = format || (!saveAs && bound.format ? bound.format : formats[0]?.fmt) || "";
    const directPath = (!saveAs && bound.path && (!format || format === bound.format)) ? bound.path : "";

    let res = null;
    if (mod === "word") {
      res = await WordStudio.saveDocument({ format: chosenFmt, baseName: customBaseName, directPath, saveAs });
    } else if (mod === "excel") {
      res = await ExcelStudio.saveDocument({ format: chosenFmt, baseName: customBaseName, directPath, saveAs });
    } else if (mod === "ppt") {
      res = await PptStudio.saveDocument({ format: chosenFmt, baseName: customBaseName, directPath, saveAs });
    } else if (mod === "pdf") {
      res = await PdfStudio.saveDocument({ format: chosenFmt, baseName: customBaseName, directPath, saveAs });
    }

    if (res && res.ok) {
      const savedPath = res.savedPath || bound.path || "";
      const filename = res.filename || bound.filename || "";
      this._boundFiles[mod] = {
        path: savedPath,
        filename,
        format: chosenFmt,
        dirty: false
      };
      if (customBaseName) {
        const titleInp = document.getElementById("doc-title-input");
        if (titleInp) titleInp.value = customBaseName;
      }
      if (filename) {
        this.recordRecentFile({ filename, path: savedPath, module: mod, format: chosenFmt });
      }
      this.syncSaveIndicator();
      if (!window.__airNativeDesktop) {
        showToast(`已保存 ${filename}`);
      }
    }
  },

  openSaveAsModal() {
    const mod = this.activeModule;
    if (mod === "templates") {
      showToast("请先打开或新建文档后再另存为", "i");
      return;
    }
    const formats = this.getSaveFormatsForModule(mod);
    const currentTitle = (document.getElementById("doc-title-input")?.value || "未命名文档")
      .replace(/\.(docx|xlsx|pptx|pdf|md|csv|tsv|json|yaml|yml|xml|conf|sql|rtf|txt|html)$/i, "")
      .trim() || "未命名文档";
    let selectedFmt = this._boundFiles[mod]?.format && formats.some(f => f.fmt === this._boundFiles[mod].format)
      ? this._boundFiles[mod].format
      : formats[0].fmt;

    const cardsHtml = formats.map(f => `
      <button type="button" class="saveas-fmt-card ${f.fmt === selectedFmt ? "selected" : ""}" data-saveas-fmt="${f.fmt}">
        <span class="saveas-fmt-ext">${escapeXml(f.ext)}</span>
        <span class="saveas-fmt-desc">${escapeXml(f.label)}</span>
      </button>
    `).join("");

    openModal({
      title: "另存为",
      confirmText: "保存文件",
      bodyHtml: `
        <div class="dialog-field">
          <label for="saveas-name-input">文件名</label>
          <input type="text" class="dialog-input" id="saveas-name-input" value="${escapeXml(currentTitle)}" placeholder="输入文档名称" />
        </div>
        <div class="dialog-field" style="margin-bottom:0;">
          <label>保存格式</label>
          <div class="saveas-format-grid" id="saveas-format-grid">${cardsHtml}</div>
        </div>
      `,
      onMount: (body) => {
        const inp = body.querySelector("#saveas-name-input");
        setTimeout(() => { inp?.focus(); inp?.select(); }, 25);
        body.querySelectorAll("[data-saveas-fmt]").forEach(card => {
          card.onclick = () => {
            selectedFmt = card.getAttribute("data-saveas-fmt");
            body.querySelectorAll("[data-saveas-fmt]").forEach(c => c.classList.toggle("selected", c === card));
            inp?.focus();
          };
        });
      },
      onConfirm: (body) => {
        const nameVal = (body.querySelector("#saveas-name-input")?.value || "").trim() || currentTitle;
        this.saveCurrentDocument({ saveAs: true, format: selectedFmt, customBaseName: nameVal });
      }
    });
  },

  /* ---------- Native Desktop Bridge & Proactive Cloud Update Popup ---------- */
  initNativeDesktopBridge() {
    if (typeof window === "undefined") return;
    const params = new URLSearchParams(window.location.search || "");
    const hasNativeFlag = params.get("nativeDesktop") === "1" || document.cookie.includes("airoffice_native=1");
    if (!hasNativeFlag) {
      this.initStandaloneVersionChecker();
      return;
    }

    window.__airNativeDesktop = { isNativeDesktop: true };

    fetch("/api/desktop-info")
      .then(r => (r.ok ? r.json() : null))
      .then(info => {
        if (info && info.isNativeDesktop) {
          window.__airNativeDesktop = info;
          const updBtn = document.getElementById("btn-cloud-update");
          if (updBtn && info.version) {
            updBtn.textContent = `v${info.version}`;
          }
          this.initCloudUpdater();
        } else {
          window.__airNativeDesktop = null;
          this.initStandaloneVersionChecker();
        }
      })
      .catch(() => {
        window.__airNativeDesktop = null;
        this.initStandaloneVersionChecker();
      });

    window.addEventListener("airoffice:native-saved", (e) => {
      const savedPath = e.detail?.savedPath || e.detail?.filename || "";
      const prefix = e.detail?.direct ? "已直接保存：" : "已保存：";
      showToast(`${prefix}${savedPath}`);
    });
  },

  compareSemver(remote, local) {
    const a = String(remote || "0").replace(/^v/i, "").split(".").map(n => parseInt(n, 10) || 0);
    const b = String(local || "0").replace(/^v/i, "").split(".").map(n => parseInt(n, 10) || 0);
    for (let i = 0; i < Math.max(a.length, b.length); i++) {
      const d = (a[i] || 0) - (b[i] || 0);
      if (d !== 0) return d;
    }
    return 0;
  },

  async fetchStandaloneUpdateStatus() {
    const rawText = (document.getElementById("btn-cloud-update")?.dataset?.localVersion
      || document.getElementById("btn-cloud-update")?.textContent
      || "1.7.2");
    const verMatch = rawText.match(/(\d+\.\d+\.\d+)/);
    const localVer = verMatch ? verMatch[1] : "1.7.2";
    const mirrors = [
      "https://raw.githubusercontent.com/ZhifuXue/airoffice/main/release-manifest.json",
      "https://zhifuxue.github.io/airoffice/manifest.json",
      "https://evergreen-8b.vercel.app/airoffice/manifest.json"
    ];
    for (const url of mirrors) {
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), 3500);
      try {
        const r = await fetch(url + (url.includes("?") ? "&" : "?") + "t=" + Date.now(), { cache: "no-store", signal: ctrl.signal });
        if (!r.ok) continue;
        const mf = await r.json();
        if (mf && mf.version) {
          const hasUpdate = this.compareSemver(mf.version, localVer) > 0;
          return {
            localVersion: localVer,
            hasUpdate,
            reason: hasUpdate ? "new_version" : "up_to_date",
            latestManifest: mf,
            lastCheckedAt: new Date().toISOString()
          };
        }
      } catch (_) {
      } finally {
        clearTimeout(timer);
      }
    }
    return {
      localVersion: localVer,
      hasUpdate: false,
      checkError: "无法连接更新源，请检查网络或直接访问发布主页"
    };
  },

  initStandaloneVersionChecker() {
    if (this._standaloneUpdInit) return;
    this._standaloneUpdInit = true;
    const updBtn = document.getElementById("btn-cloud-update");
    if (updBtn && !updBtn.dataset.localVersion) {
      const m = (updBtn.textContent || "").match(/(\d+\.\d+\.\d+)/);
      if (m) updBtn.dataset.localVersion = m[1];
    }
    let lastWebCheckMs = Date.now();
    const checkWeb = async () => {
      if (window.__airNativeDesktop) return;
      const st = await this.fetchStandaloneUpdateStatus();
      if (st && st.latestManifest) {
        this.handleUpdateStatus(st, { proactive: true });
      }
    };
    setTimeout(checkWeb, 1800);
    setInterval(() => {
      lastWebCheckMs = Date.now();
      checkWeb();
    }, 30 * 60 * 1000);
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible" && Date.now() - lastWebCheckMs > 15 * 60 * 1000) {
        lastWebCheckMs = Date.now();
        checkWeb();
      }
    });
  },

  initCloudUpdater() {
    if (this._desktopUpdInit) return;
    this._desktopUpdInit = true;
    let lastActiveCheckMs = Date.now();
    // Multi-stage polling handles both fast (~1.5s) and slow/China networks (~15–25s) reliably!
    const retryDelays = [1800, 3800, 6800, 11000, 17000, 26000];
    let stage = 0;

    const pollStatus = async (forceRemoteCheck = false) => {
      try {
        const endpoint = forceRemoteCheck ? "/api/update/check" : "/api/update/status";
        const r = await fetch(endpoint, forceRemoteCheck ? { method: "POST" } : undefined);
        if (!r.ok) return;
        const st = await r.json();
        this.handleUpdateStatus(st, { proactive: true });
        if (st?.hasUpdate) return;
        if ((!st?.lastCheckedAt || st?.checkError) && stage < retryDelays.length) {
          const nextWait = retryDelays[stage++];
          const shouldForce = Boolean(st?.checkError) || stage === 4;
          setTimeout(() => pollStatus(shouldForce), nextWait);
        }
      } catch (_) {}
    };

    setTimeout(() => pollStatus(false), retryDelays[stage++]);
    setInterval(() => {
      lastActiveCheckMs = Date.now();
      pollStatus(true);
    }, 30 * 60 * 1000);

    // Re-check gently when user returns to AirOffice window after >= 15 min
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible" && Date.now() - lastActiveCheckMs > 15 * 60 * 1000) {
        lastActiveCheckMs = Date.now();
        pollStatus(true);
      }
    });
  },

  getUpdateIdentityKey(st) {
    const mf = st?.latestManifest;
    if (!mf) return "";
    return `${mf.version || ""}@${mf.buildTimestamp || 0}`;
  },

  handleUpdateStatus(st, { proactive = true } = {}) {
    if (!st) return;
    this._lastUpdateStatus = st;
    const btn = document.getElementById("btn-cloud-update");
    if (btn) {
      if (st.hasUpdate && st.latestManifest) {
        btn.textContent = `✦ 有新版本 v${st.latestManifest.version}`;
        btn.style.background = "hsla(154, 52%, 34%, 0.14)";
        btn.style.borderColor = "hsla(154, 52%, 34%, 0.42)";
        btn.style.color = "var(--status-ok)";
        btn.style.fontWeight = "600";
      } else {
        btn.textContent = `v${st.localVersion || "1.7.2"}`;
        btn.style.background = "";
        btn.style.borderColor = "";
        btn.style.color = "";
        btn.style.fontWeight = "";
      }
    }

    if (!proactive || !st.hasUpdate || !st.latestManifest) return;
    const key = this.getUpdateIdentityKey(st);
    if (!key) return;
    if (this._promptedUpdateKey === key) return;
    try {
      if (localStorage.getItem(SKIPPED_UPDATE_KEY) === key) return;
    } catch (_) {}

    // If user currently has another dialog or command palette open, wait politely
    const modalOpen = document.getElementById("universal-modal")?.classList.contains("open")
      || document.getElementById("cmd-modal")?.classList.contains("open");
    if (modalOpen) {
      setTimeout(() => this.handleUpdateStatus(st, { proactive: true }), 2000);
      return;
    }

    this._promptedUpdateKey = key;
    this.openCloudUpdateModal({ autoTriggered: true, prefetchedStatus: st });
  },

  async openCloudUpdateModal({ autoTriggered = false, prefetchedStatus = null, _skipBgRefresh = false } = {}) {
    let st = prefetchedStatus || this._lastUpdateStatus || null;
    if (st) {
      this._lastUpdateStatus = st;
      this.handleUpdateStatus(st, { proactive: false });
    }

    // Trigger live background refresh without blocking modal opening
    if (!autoTriggered && !_skipBgRefresh) {
      const prevKey = this.getUpdateIdentityKey(st);
      const prevHas = Boolean(st?.hasUpdate);
      const refreshTask = window.__airNativeDesktop
        ? fetch("/api/update/check", { method: "POST" }).then(r => (r.ok ? r.json() : null)).catch(() => null)
        : this.fetchStandaloneUpdateStatus().catch(() => null);
      refreshTask.then(fresh => {
        if (!fresh) return;
        this._lastUpdateStatus = fresh;
        this.handleUpdateStatus(fresh, { proactive: false });
        const modal = document.getElementById("universal-modal");
        const isUpdateModalOpen = modal?.classList.contains("open") && modal?.querySelector(".modal-update, .upd-hero");
        if (isUpdateModalOpen && (Boolean(fresh.hasUpdate) !== prevHas || this.getUpdateIdentityKey(fresh) !== prevKey)) {
          this.openCloudUpdateModal({ autoTriggered: false, prefetchedStatus: fresh, _skipBgRefresh: true });
        }
      });
    }

    const localVer = st?.localVersion || "1.7.2";
    const mf = st?.latestManifest || null;
    const remoteVer = mf?.version || localVer;
    const hasUpdate = !!st?.hasUpdate && !!mf;
    const updateKey = this.getUpdateIdentityKey(st);
    const recKey = st?.recommendedKey || "";
    const pkg = (recKey && mf?.packages?.[recKey]) ? mf.packages[recKey] : null;
    const sizeText = pkg?.sizeBytes ? formatBytesHuman(pkg.sizeBytes) : "";
    const isReady = st?.downloadState === "ready";
    const isDesktop = !!window.__airNativeDesktop;

    const rawNotes = String(mf?.notes || "").trim();
    const notesLines = rawNotes
      ? rawNotes.split(/\r?\n|；|;/).map(s => s.trim()).filter(Boolean)
      : ["包含性能优化、功能增强与稳定性修复。"];
    const notesHtml = notesLines.map(line => `<div style="margin:2px 0;">• ${escapeXml(line.replace(/^[•\-*]\s*/, ""))}</div>`).join("");

    const heroHtml = hasUpdate
      ? `
        <div class="upd-hero has-update">
          <div>
            <div style="font-size:13.5px;font-weight:600;color:var(--ink-primary);">发现新版本可用</div>
            <div style="font-size:11.5px;color:var(--ink-tertiary);margin-top:2px;">无感增量替换 · 旧包自动清理零残留</div>
          </div>
          <div class="upd-ver-flow">
            <span class="upd-ver-pill">v${escapeXml(localVer)}</span>
            <span style="color:var(--ink-tertiary);">→</span>
            <span class="upd-ver-pill new">v${escapeXml(remoteVer)}</span>
          </div>
        </div>
        <div class="upd-notes-box">
          <div style="font-size:11px;font-weight:600;color:var(--ink-tertiary);margin-bottom:5px;letter-spacing:0.02em;">更新内容</div>
          ${notesHtml}
        </div>
        ${sizeText ? `<div class="upd-meta-row"><span>适配安装包：${escapeXml(pkg?.name || recKey)}</span><span>${escapeXml(sizeText)} · SHA-256 校验</span></div>` : ""}
      `
      : `
        <div class="upd-hero">
          <div>
            <div style="font-size:13.5px;font-weight:600;color:var(--ink-primary);">${st?.checkError ? "当前处于离线状态" : "已是最新版本"}</div>
            <div style="font-size:11.5px;color:var(--ink-tertiary);margin-top:2px;">${st?.checkError ? escapeXml(st.checkError) : "所有本地办公引擎均为最新构建"}</div>
          </div>
          <span class="upd-ver-pill">v${escapeXml(localVer)}</span>
        </div>
      `;

    openModal({
      title: hasUpdate ? `AirOffice v${remoteVer} 更新提示` : "版本更新",
      modalClass: "modal-update",
      hideFooter: true,
      bodyHtml: `
        <div style="display:flex;flex-direction:column;gap:12px;">
          ${heroHtml}
          <div class="upd-prog-wrap" id="upd-prog-wrap">
            <div class="upd-prog-track"><div class="upd-prog-fill" id="upd-prog-fill"></div></div>
            <div class="upd-meta-row">
              <span id="upd-progress-row">正在准备下载...</span>
              <span id="upd-progress-pct">0%</span>
            </div>
          </div>
          <div class="upd-actions-row">
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
              ${isDesktop && hasUpdate
                ? `<button type="button" class="btn btn-primary btn-sm" id="btn-run-seamless-upd">${isReady ? `立即重启升级至 v${escapeXml(remoteVer)}` : `立即升级至 v${escapeXml(remoteVer)}`}</button>`
                : isDesktop
                  ? `<button type="button" class="btn btn-primary btn-sm" id="btn-run-seamless-upd">重新检查并更新</button>`
                  : `<a class="btn btn-primary btn-sm" href="https://zhifuxue.github.io/airoffice/" target="_blank" rel="noopener" style="text-decoration:none;">前往下载新版 ↗</a>`
              }
              <button type="button" class="btn btn-sm" id="btn-upd-later">${hasUpdate ? "稍后提醒" : "关闭"}</button>
            </div>
            <div style="display:flex;gap:6px;align-items:center;">
              ${hasUpdate ? `<button type="button" class="btn btn-sm btn-ghost" id="btn-upd-skip" style="font-size:11.5px;color:var(--ink-tertiary);">忽略此版本</button>` : ""}
              <a class="btn btn-sm btn-ghost" href="https://zhifuxue.github.io/airoffice/" target="_blank" rel="noopener" style="font-size:11.5px;text-decoration:none;">发布主页 ↗</a>
            </div>
          </div>
        </div>
      `,
      onMount: (body, close) => {
        body.querySelector("#btn-upd-later")?.addEventListener("click", () => close());
        body.querySelector("#btn-upd-skip")?.addEventListener("click", () => {
          if (updateKey) {
            try { localStorage.setItem(SKIPPED_UPDATE_KEY, updateKey); } catch (_) {}
          }
          showToast(`已忽略 v${remoteVer} 弹窗提醒，随时可在右下角版本号手动更新`);
          close();
        });
        body.querySelector("#btn-run-seamless-upd")?.addEventListener("click", async (ev) => {
          const runBtn = ev.currentTarget;
          runBtn.disabled = true;
          runBtn.textContent = "下载校验中...";
          const progWrap = body.querySelector("#upd-prog-wrap");
          const progText = body.querySelector("#upd-progress-row");
          const progPct = body.querySelector("#upd-progress-pct");
          const progFill = body.querySelector("#upd-prog-fill");
          progWrap?.classList.add("visible");

          const poll = setInterval(async () => {
            try {
              const sr = await fetch("/api/update/status");
              const s = await sr.json();
              const pct = Math.max(0, Math.min(100, Number(s?.progressPct || 0)));
              if (progFill) progFill.style.width = `${pct}%`;
              if (progPct) progPct.textContent = `${pct}%`;
              if (progText) {
                progText.textContent = pct >= 100 ? "SHA-256 校验通过，正在无感替换..." : "正在下载安装包并校验签名...";
              }
            } catch (_) {}
          }, 320);

          try {
            const resp = await fetch("/api/update/seamless", { method: "POST" });
            const res = await resp.json();
            clearInterval(poll);
            if (res && res.ok) {
              if (progFill) progFill.style.width = "100%";
              if (progPct) progPct.textContent = "100%";
              if (progText) progText.textContent = res.message || "更新已就绪，正在自动重启...";
              showToast(res.message || "更新已启动，即将重启");
              setTimeout(() => close(), 1200);
            } else {
              runBtn.disabled = false;
              runBtn.textContent = "重试升级";
              if (progText) progText.textContent = `更新失败：${res?.error || "网络异常"}`;
              showToast(`更新失败：${res?.error || "请检查网络"}`, "!");
            }
          } catch (_) {
            clearInterval(poll);
            runBtn.disabled = false;
            runBtn.textContent = "重试升级";
            showToast("无法连接本地更新服务", "!");
          }
        });
      }
    });
  },

  async handleNativeOpenResponse(resp) {
    const status = resp.headers.get("X-AirOffice-Status") || "";
    if (status === "canceled" || resp.status === 204) return;
    if (!resp.ok || status === "error") {
      const errMsg = await resp.text().catch(() => `HTTP ${resp.status}`);
      showToast(`打开本地文件失败：${errMsg || "未知读取错误"}`, "!");
      return;
    }
    const rawName = resp.headers.get("X-AirOffice-Filename") || "document.txt";
    const rawPath = resp.headers.get("X-AirOffice-Path") || "";
    let filename = rawName;
    let fullPath = rawPath;
    try { filename = decodeURIComponent(rawName); } catch (_) {}
    try { fullPath = decodeURIComponent(rawPath); } catch (_) {}

    try {
      if (status === "bigsheet") {
        const meta = await resp.json();
        await ExcelStudio.loadRemoteBigSheet(meta);
        this.resetBoundFile("excel", { path: fullPath, filename: meta.filename || filename, format: meta.kind || "csv" });
        this.recordRecentFile({ filename: meta.filename || filename, path: fullPath, module: "excel", format: meta.kind || "csv" });
        this.switchModule("excel");
        return;
      }
      if (status === "bigtext") {
        const meta = await resp.json();
        await WordStudio.loadRemoteBigText(meta);
        this.resetBoundFile("word", { path: fullPath || meta.filePath || "", filename: meta.filename || filename, format: meta.kind || "txt" });
        this.recordRecentFile({ filename: meta.filename || filename, path: fullPath || meta.filePath || "", module: "word", format: meta.kind || "txt" });
        this.switchModule("word");
        return;
      }
      const buf = await resp.arrayBuffer();
      const file = new File([buf], filename);
      await this.routeImportedFile(file, { fullPath });
    } catch (err) {
      showToast(`读取或解析本地文件失败：${err.message}`, "!");
    }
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
    await this.handleNativeOpenResponse(resp);
  },

  triggerOpenFile() {
    if (window.__airNativeDesktop) {
      this.openViaNativeDialog();
    } else {
      document.getElementById("global-file-input")?.click();
    }
  },

  closeAllDropdowns(exceptId = "") {
    document.querySelectorAll(".tb-dropdown.open").forEach(dd => {
      if (!exceptId || dd.id !== exceptId) dd.classList.remove("open");
    });
  },

  bindShellControls() {
    // Collapsible toolbar dropdown menus + viewport edge overflow guard
    document.querySelectorAll("[data-dropdown-toggle]").forEach(trigger => {
      trigger.addEventListener("click", (e) => {
        e.stopPropagation();
        const ddId = trigger.getAttribute("data-dropdown-toggle");
        const dd = document.getElementById(ddId);
        if (!dd) return;
        const willOpen = !dd.classList.contains("open");
        this.closeAllDropdowns(ddId);
        dd.classList.toggle("open", willOpen);
        if (willOpen) {
          const menu = dd.querySelector(":scope > .tb-menu");
          if (menu) {
            const rect = menu.getBoundingClientRect();
            if (rect.right > window.innerWidth - 10) {
              dd.classList.add("align-right");
            }
          }
        }
      });
    });

    document.addEventListener("click", (e) => {
      const insideMenu = e.target.closest?.(".tb-menu");
      if (insideMenu) {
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
        if (this.activeModule !== "templates") this.setDirty(this.activeModule, true);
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

    // Intuitive Open / Save / Save As header bindings
    const fileInput = document.getElementById("global-file-input");
    document.getElementById("btn-open-file")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("btn-menu-open")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("btn-save-file")?.addEventListener("click", () => this.saveCurrentDocument({ saveAs: false }));
    document.getElementById("btn-menu-save")?.addEventListener("click", () => this.saveCurrentDocument({ saveAs: false }));
    document.getElementById("btn-save-as")?.addEventListener("click", () => this.openSaveAsModal());

    if (fileInput) {
      fileInput.onchange = async (e) => {
        const f = e.target.files?.[0];
        if (f) await this.routeImportedFile(f);
        fileInput.value = "";
      };
    }

    // Full-window drag & drop visual feedback overlay
    const dropOverlay = document.getElementById("global-drop-overlay");
    let dragDepth = 0;
    document.addEventListener("dragenter", (e) => {
      if (!e.dataTransfer?.types?.includes("Files")) return;
      e.preventDefault();
      dragDepth++;
      dropOverlay?.classList.add("open");
    });
    document.addEventListener("dragover", (e) => {
      if (e.dataTransfer?.types?.includes("Files")) e.preventDefault();
    });
    document.addEventListener("dragleave", () => {
      if (dragDepth > 0) dragDepth--;
      if (dragDepth === 0) dropOverlay?.classList.remove("open");
    });
    document.addEventListener("drop", async (e) => {
      dragDepth = 0;
      dropOverlay?.classList.remove("open");
      if (e.dataTransfer?.files?.length) {
        e.preventDefault();
        await this.routeImportedFile(e.dataTransfer.files[0]);
      }
    });

    document.getElementById("btn-painpoints-hub")?.addEventListener("click", () => this.openPainPointsHub());
    document.getElementById("btn-time-machine")?.addEventListener("click", () => this.openTimeMachineModal());
    document.getElementById("btn-cloud-update")?.addEventListener("click", () => this.openCloudUpdateModal());
    document.getElementById("btn-menu-update")?.addEventListener("click", () => this.openCloudUpdateModal());

    document.getElementById("status-metric-primary")?.addEventListener("click", () => {
      if (this.activeModule === "word") WordStudio.openWordCountModal?.();
    });

    this.zoomPct = 100;
    document.getElementById("btn-zoom-out")?.addEventListener("click", () => this.setZoom(this.zoomPct - 10));
    document.getElementById("btn-zoom-in")?.addEventListener("click", () => this.setZoom(this.zoomPct + 10));
    document.getElementById("btn-zoom-reset")?.addEventListener("click", () => this.setZoom(100));

    document.getElementById("btn-clean-cache")?.addEventListener("click", async () => {
      const n = Vault.clearVaultCache();
      if (window.__airNativeDesktop) {
        try { await fetch("/api/update/cleanup", { method: "POST" }); } catch (_) {}
      }
      showToast(`已清理 ${n} 项临时数据`);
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
      const key = e.key.toLowerCase();
      if ((e.metaKey || e.ctrlKey) && key === "k") {
        e.preventDefault();
        this.openCommandPalette();
      } else if ((e.metaKey || e.ctrlKey) && key === "o") {
        e.preventDefault();
        this.triggerOpenFile();
      } else if ((e.metaKey || e.ctrlKey) && key === "s") {
        e.preventDefault();
        if (e.shiftKey) {
          this.openSaveAsModal();
        } else {
          this.saveCurrentDocument({ saveAs: false });
        }
      } else if ((e.metaKey || e.ctrlKey) && key === "f") {
        if (this.activeModule === "word") {
          e.preventDefault();
          WordStudio.openFindBar?.({ showReplace: false });
        } else if (this.activeModule === "excel") {
          e.preventDefault();
          ExcelStudio.openFindBar?.({ showReplace: false });
        } else if (this.activeModule === "ppt") {
          e.preventDefault();
          PptStudio.openFindBar?.();
        } else if (this.activeModule === "pdf") {
          e.preventDefault();
          PdfStudio.openFindBar?.();
        }
      } else if ((e.metaKey || e.ctrlKey) && key === "h") {
        if (this.activeModule === "word") {
          e.preventDefault();
          WordStudio.openFindBar?.({ showReplace: true });
        } else if (this.activeModule === "excel") {
          e.preventDefault();
          ExcelStudio.openFindBar?.({ showReplace: true });
        }
      } else if (e.key === "Escape") {
        this.closeAllDropdowns();
        this.closeCommandPalette();
        document.getElementById("universal-modal")?.classList.remove("open");
        document.getElementById("app-shell")?.classList.remove("zen-mode");
        WordStudio.closeFindBar?.();
        ExcelStudio.closeFindBar?.();
        PptStudio.closeFindBar?.();
        PdfStudio.closeFindBar?.();
        if (WordStudio.state?.structuredFullscreen) {
          WordStudio.toggleStructuredFullscreen(false);
        }
      }
    });
  },

  setZoom(pct) {
    const next = Math.max(60, Math.min(180, Math.round(pct / 10) * 10));
    this.zoomPct = next;
    const lbl = document.getElementById("btn-zoom-reset");
    if (lbl) lbl.textContent = `${next}%`;
    const scale = next / 100;
    if (this.activeModule === "word") {
      const paper = document.getElementById("word-paper");
      if (paper) paper.style.zoom = next === 100 ? "" : String(scale);
    } else if (this.activeModule === "excel") {
      const tbl = document.getElementById("excel-grid-table");
      if (tbl) tbl.style.zoom = next === 100 ? "" : String(scale);
    } else if (this.activeModule === "ppt") {
      PptStudio.userZoom = scale;
      PptStudio.fitArtboardToViewport();
    } else if (this.activeModule === "pdf") {
      const vp = document.getElementById("pdf-pages-viewport");
      if (vp) vp.style.zoom = next === 100 ? "" : String(scale);
    }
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

    const zoomWrap = document.getElementById("status-zoom-wrap");
    if (zoomWrap) zoomWrap.style.display = mod === "templates" ? "none" : "inline-flex";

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
    this.syncSaveIndicator();
  },

  createBlankDocument(mod) {
    if (mod === "sql") {
      WordStudio.loadStructuredDocument({
        title: "query.sql",
        kind: "sql",
        rawText: DEFAULT_SQL_STARTER
      });
      this.resetBoundFile("word", { filename: "query.sql", format: "sql" });
      this.switchModule("word");
      showToast("已新建 SQL 工作台脚本");
      return;
    }
    if (mod === "word") {
      WordStudio.loadTemplatePayload({
        title: "未命名文档",
        html: `<h1>无标题</h1><p></p>`
      });
      this.resetBoundFile("word", { format: "docx" });
      this.switchModule("word");
    } else if (mod === "excel") {
      ExcelStudio.loadTemplatePayload({
        title: "未命名表格",
        showChart: false,
        sheets: [{ name: "Sheet1", cells: { "0,0": { raw: "项目", bold: true }, "0,1": { raw: "数值", bold: true } } }]
      });
      this.resetBoundFile("excel", { format: "xlsx" });
      this.switchModule("excel");
    } else if (mod === "ppt") {
      PptStudio.loadTemplatePayload({
        title: "未命名演示",
        themeKey: "obsidianGold",
        slides: [{ id: "blank_s1", bg: "#151412", notes: "", elements: [] }]
      });
      this.resetBoundFile("ppt", { format: "pptx" });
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
      this.resetBoundFile("pdf", { format: "pdf" });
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
        this.resetBoundFile(tpl.module);
        this.switchModule(tpl.module);
      };
    });
  },

  async routeImportedFile(file, opts = {}) {
    try {
      const detected = await detectAdaptiveFileType(file);
      const fullPath = opts.fullPath || "";
      if (detected.module === "excel") {
        await ExcelStudio.importFile(file, detected);
        this.resetBoundFile("excel", { path: fullPath, filename: file.name, format: detected.kind });
        this.recordRecentFile({ filename: file.name, path: fullPath, module: "excel", format: detected.kind });
        this.switchModule("excel");
      } else if (detected.module === "ppt") {
        await PptStudio.importFile(file, detected);
        this.resetBoundFile("ppt", { path: fullPath, filename: file.name, format: detected.kind });
        this.recordRecentFile({ filename: file.name, path: fullPath, module: "ppt", format: detected.kind });
        this.switchModule("ppt");
      } else if (detected.module === "pdf") {
        await PdfStudio.importFile(file, detected);
        this.resetBoundFile("pdf", { path: fullPath, filename: file.name, format: detected.kind });
        this.recordRecentFile({ filename: file.name, path: fullPath, module: "pdf", format: detected.kind });
        this.switchModule("pdf");
      } else {
        await WordStudio.importFile(file, detected);
        this.resetBoundFile("word", { path: fullPath, filename: file.name, format: detected.kind });
        this.recordRecentFile({ filename: file.name, path: fullPath, module: "word", format: detected.kind });
        this.switchModule("word");
      }
    } catch (err) {
      showToast(`导入解析提示：${err.message}`, "!");
    }
  },

  handleAutosave(mod, title, statePayload) {
    this.setDirty(mod, true);
    const statusEl = document.getElementById("vault-status-text");
    if (statusEl) statusEl.textContent = "暂存中...";
    Vault.scheduleSave(mod, title, statePayload, (_rec, meta) => {
      if (statusEl) {
        const b = this._boundFiles[mod];
        if (meta?.skippedLarge) statusEl.textContent = "大文件模式";
        else if (b?.dirty && b?.path) statusEl.textContent = "未保存 (⌘S)";
        else statusEl.textContent = "已暂存";
      }
      this.updateStorageTelemetry();
    });
  },

  updateStorageTelemetry() {},

  openTimeMachineModal() {
    if (this.activeModule === "word") Vault.createSnapshot("word", WordStudio.state.title, WordStudio.getSerializableState(), "文字快照");
    else if (this.activeModule === "excel") Vault.createSnapshot("excel", ExcelStudio.state.title, ExcelStudio.getSerializableState(), "表格快照");
    else if (this.activeModule === "ppt") Vault.createSnapshot("ppt", PptStudio.state.title, PptStudio.getSerializableState(), "演示快照");
    else if (this.activeModule === "pdf") Vault.createSnapshot("pdf", PdfStudio.state.title, PdfStudio.getSerializableState(), "PDF快照");

    const snaps = Vault.getSnapshots();
    const listHtml = snaps.map(s => `
      <div class="pain-card" style="align-items:center;">
        <div>
          <h4>[${MODULE_META[s.module]?.label || s.module}] ${escapeXml(s.title)}</h4>
          <p>${s.createdAt}</p>
        </div>
        <button type="button" class="btn btn-sm" data-restore-snap="${s.id}">恢复</button>
      </div>
    `).join("") || `<p style="color:var(--ink-tertiary);">暂无历史快照</p>`;

    openModal({
      title: "历史版本",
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
            showToast(`已恢复至 ${snap.createdAt}`);
          };
        });
      }
    });
  },

  openPainPointsHub() {
    const items = [
      { title: "1. 本地 SQL 查询台 & SQL 脚本文档", desc: "在表格上直接执行 SELECT / WHERE / GROUP BY / 聚合（支持百万行流式），或在文字中结构化编辑 .sql 文件。", action: "excel-sql", btn: "打开 SQL" },
      { title: "2. 清除 Word 末尾空白页 & 多级标题编号", desc: "一键清除多余空页与可逆多级标题编号（1 / 1.1 / 1.1.1）。", action: "word-blank", btn: "执行" },
      { title: "3. 智能表格操控 & 大图防卡顿压缩", desc: "点击表格弹出快捷增删行列/均分列宽/三线表操控条。", action: "word-tbl", btn: "体验" },
      { title: "4. 18 位身份证 & 含 E 编码精度护盾", desc: "长数字与 123E45 编码原样保留，公式缺括号自动补全。", action: "excel-id", btn: "解析" },
      { title: "5. 纯净空白页 & 图层透视树", desc: "无占位框空白页、0° 水平正交直线与底层元素直接选取。", action: "ppt-blank", btn: "新建" },
      { title: "6. PDF 原地改字 & 签章转 Word", desc: "支持原地编辑文字、纯净视图、手写签名、红章与转 Word。", action: "pdf-edit", btn: "体验" }
    ];

    openModal({
      title: "快捷效率工具",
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
            if (act === "excel-sql") { this.switchModule("excel"); ExcelStudio.toggleSqlPanel(true); }
            else if (act === "word-blank") { this.switchModule("word"); WordStudio.killGhostBlankPages(); }
            else if (act === "word-tbl") { this.switchModule("word"); WordStudio.insertTable(true); }
            else if (act === "excel-id") { this.switchModule("excel"); ExcelStudio.oneClickParseIdCards(); }
            else if (act === "ppt-blank") { this.switchModule("ppt"); PptStudio.addSlideWithLayout("pure-blank"); }
            else if (act === "pdf-edit") { this.switchModule("pdf"); document.getElementById("pdf-btn-edit-text")?.click(); }
          };
        });
      }
    });
  },

  getCommands() {
    return [
      { cat: "文件", label: "打开本地文件 (⌘O)", run: () => this.triggerOpenFile() },
      { cat: "文件", label: "保存当前文档 (⌘S)", run: () => this.saveCurrentDocument({ saveAs: false }) },
      { cat: "文件", label: "另存为... (⌘⇧S)", run: () => this.openSaveAsModal() },
      { cat: "文件", label: "新建 SQL 脚本工作台", run: () => this.createBlankDocument("sql") },
      { cat: "导航", label: "打开模板馆", run: () => this.switchModule("templates") },
      { cat: "导航", label: "切换至文字工作台", run: () => this.switchModule("word") },
      { cat: "导航", label: "切换至表格工作台", run: () => this.switchModule("excel") },
      { cat: "导航", label: "切换至演示工作台", run: () => this.switchModule("ppt") },
      { cat: "导航", label: "切换至 PDF 工作台", run: () => this.switchModule("pdf") },
      { cat: "SQL", label: "打开表格 SQL 查询台 (SELECT / GROUP BY)", run: () => { this.switchModule("excel"); ExcelStudio.toggleSqlPanel(true); } },
      { cat: "SQL", label: "格式化当前 SQL / 结构化源码", run: () => { this.switchModule("word"); WordStudio.formatCurrentJson({ indent: 2 }); } },
      { cat: "文字", label: "查找与替换 (⌘F / ⌘H)", run: () => { this.switchModule("word"); WordStudio.openFindBar({ showReplace: true }); } },
      { cat: "文字", label: "字数与阅读统计详情", run: () => { this.switchModule("word"); WordStudio.openWordCountModal(); } },
      { cat: "文字", label: "页面设置（横向/纵向、页边距）", run: () => { this.switchModule("word"); WordStudio.openPageSetupModal(); } },
      { cat: "文字", label: "大小写 / 全半角转换", run: () => { this.switchModule("word"); WordStudio.openCaseConvertModal(); } },
      { cat: "文字", label: "插入超链接 / 分页符 / 代码块", run: () => { this.switchModule("word"); WordStudio.openLinkModal(); } },
      { cat: "文字", label: "清除空白页", run: () => { this.switchModule("word"); WordStudio.killGhostBlankPages(); } },
      { cat: "文字", label: "切换多级标题编号 (1 / 1.1 / 1.1.1)", run: () => { this.switchModule("word"); WordStudio.toggleDeterministicNumbering(); } },
      { cat: "文字", label: "Markdown ⇄ 富文本分屏预览", run: () => { this.switchModule("word"); WordStudio.setMode("split-md"); } },
      { cat: "文字", label: "结构化预览 (JSON / SQL / YAML / XML / CONF)", run: () => { this.switchModule("word"); WordStudio.setMode("json"); } },
      { cat: "文字", label: "结构化预览全屏切换", run: () => { this.switchModule("word"); if (WordStudio.state.mode !== "json") WordStudio.setMode("json", { silent: true }); WordStudio.toggleStructuredFullscreen(); } },
      { cat: "文字", label: "一键净排 + 中英文留白", run: () => { this.switchModule("word"); WordStudio.oneClickCleanTypography(); } },
      { cat: "文字", label: "插入三线表", run: () => { this.switchModule("word"); WordStudio.insertTable(true); } },
      { cat: "文字", label: "打印当前文档", run: () => { this.switchModule("word"); window.print(); } },
      { cat: "表格", label: "查找与替换单元格 (⌘F / ⌘H)", run: () => { this.switchModule("excel"); ExcelStudio.openFindBar({ showReplace: true }); } },
      { cat: "表格", label: "上方插入行 / 左侧插入列", run: () => { this.switchModule("excel"); ExcelStudio.insertRowAtActive(); } },
      { cat: "表格", label: "数据分列（按分隔符拆分为多列）", run: () => { this.switchModule("excel"); ExcelStudio.openTextToColumnsModal(); } },
      { cat: "表格", label: "行列转置", run: () => { this.switchModule("excel"); ExcelStudio.transposeCurrentSheet(); } },
      { cat: "表格", label: "填充空白单元格", run: () => { this.switchModule("excel"); ExcelStudio.openFillBlanksModal(); } },
      { cat: "表格", label: "自适应全部列宽", run: () => { this.switchModule("excel"); ExcelStudio.autoFitAllColumns(); } },
      { cat: "表格", label: "冻结表头 / 首列", run: () => { this.switchModule("excel"); document.getElementById("excel-btn-freeze")?.click(); } },
      { cat: "表格", label: "解析 18 位身份证", run: () => { this.switchModule("excel"); ExcelStudio.oneClickParseIdCards(); } },
      { cat: "表格", label: "拆解合并单元格并向下填充", run: () => { this.switchModule("excel"); ExcelStudio.unmergeAndAutoFillDown(); } },
      { cat: "表格", label: "数据透视汇总", run: () => { this.switchModule("excel"); ExcelStudio.openInstantPivotModal(); } },
      { cat: "演示", label: "搜索全部幻灯片 (⌘F)", run: () => { this.switchModule("ppt"); PptStudio.openFindBar(); } },
      { cat: "演示", label: "新建空白幻灯片", run: () => { this.switchModule("ppt"); PptStudio.addSlideWithLayout("pure-blank"); } },
      { cat: "演示", label: "水平等距分布元素", run: () => { this.switchModule("ppt"); PptStudio.distributeElementsHorizontally(); } },
      { cat: "演示", label: "智能网格排版", run: () => { this.switchModule("ppt"); PptStudio.autoTidyCurrentSlide(); } },
      { cat: "演示", label: "全屏放映", run: () => { this.switchModule("ppt"); PptStudio.startPresentation(); } },
      { cat: "PDF", label: "查找 PDF 全文 (⌘F)", run: () => { this.switchModule("pdf"); PdfStudio.openFindBar(); } },
      { cat: "PDF", label: "开启 PDF 原地改字", run: () => { this.switchModule("pdf"); document.getElementById("pdf-btn-edit-text")?.click(); } },
      { cat: "PDF", label: "纯净视图", run: () => { this.switchModule("pdf"); document.getElementById("pdf-btn-clean-view")?.click(); } },
      { cat: "PDF", label: "PDF 转入文字编辑", run: () => { this.switchModule("pdf"); PdfStudio.convertPdfToProse(); } },
      { cat: "系统", label: "检查版本更新", run: () => this.openCloudUpdateModal() },
      { cat: "系统", label: "快捷效率工具一览", run: () => this.openPainPointsHub() }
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
