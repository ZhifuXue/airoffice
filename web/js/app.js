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
import { Vault, RecentFileStore, showToast, openModal } from "./core/vault.js";
import { escapeXml } from "./core/codecs.js";
import { detectAdaptiveFileType } from "./core/formats.js";

const MODULE_META = {
  templates: { label: "首页", cls: "templates" },
  word:      { label: "文字", cls: "word" },
  excel:     { label: "表格", cls: "excel" },
  ppt:       { label: "演示", cls: "ppt" },
  pdf:       { label: "PDF", cls: "pdf" }
};

const RECENT_FILES_KEY = "airoffice_recent_files_v1";
const WORKSPACE_STATE_KEY = "airoffice_workspace_state_v1";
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

function formatRelativeTimeZh(ts) {
  const n = Number(ts) || 0;
  if (!n) return "";
  const diff = Math.max(0, Date.now() - n);
  if (diff < 60_000) return "刚刚";
  if (diff < 3600_000) return `${Math.floor(diff / 60_000)} 分钟前`;
  if (diff < 86400_000) return `${Math.floor(diff / 3600_000)} 小时前`;
  const d = new Date(n);
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  return `${mm}-${dd}`;
}

function inferModuleAndFormatFromFilename(filename) {
  const clean = String(filename || "").trim();
  const ext = clean.includes(".") ? clean.slice(clean.lastIndexOf(".") + 1).toLowerCase() : "";
  if (["xlsx", "xls", "csv", "tsv", "ods"].includes(ext)) return { module: "excel", format: ext || "xlsx" };
  if (["pptx", "ppt", "odp"].includes(ext)) return { module: "ppt", format: ext || "pptx" };
  if (ext === "pdf") return { module: "pdf", format: "pdf" };
  return { module: "word", format: ext || "docx" };
}

const TAB_ICON_SVGS = {
  word:  `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round"><path d="M3 4h10M3 8h10M3 12h6.5"/></svg>`,
  md:    `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><path d="M2.5 11.5V4.5l3 3.5 3-3.5v7"/><path d="M12.5 5v6.5m0 0-2-2m2 2 2-2"/></svg>`,
  code:  `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><path d="M5.5 3.5C4.2 3.5 4 4.3 4 5.2v1.3c0 .8-.5 1.3-1.2 1.5.7.2 1.2.7 1.2 1.5v1.3c0 .9.2 1.7 1.5 1.7"/><path d="M10.5 3.5c1.3 0 1.5.8 1.5 1.7v1.3c0 .8.5 1.3 1.2 1.5-.7.2-1.2.7-1.2 1.5v1.3c0 .9-.2 1.7-1.5 1.7"/></svg>`,
  sql:   `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round"><ellipse cx="8" cy="4.2" rx="4.8" ry="1.9"/><path d="M3.2 4.2v7.6c0 1.05 2.15 1.9 4.8 1.9s4.8-.85 4.8-1.9V4.2"/><path d="M3.2 8c0 1.05 2.15 1.9 4.8 1.9s4.8-.85 4.8-1.9"/></svg>`,
  excel: `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round"><rect x="2.2" y="2.8" width="11.6" height="10.4" rx="1.6"/><path d="M2.2 6.6h11.6M2.2 9.9h11.6M6.4 2.8v10.4"/></svg>`,
  ppt:   `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round"><rect x="2.2" y="2.8" width="11.6" height="8.2" rx="1.5"/><path d="M8 11v2.6M5.4 13.6h5.2"/></svg>`,
  pdf:   `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round"><path d="M4 2.2h5.2L12.6 5.6v8.2a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V3.2a1 1 0 0 1 1-1z"/><path d="M9 2.4v3.4h3.4M5.4 9.2h5.2M5.4 11.6h3.4"/></svg>`
};

export const AirOfficeApp = {
  activeModule: "templates",
  galleryFilter: "all",
  galleryQuery: "",
  recentFilter: "all",
  _navHistory: [{ kind: "home" }],
  _navIdx: 0,
  _navWalking: false,
  _lastUpdateStatus: null,
  _promptedUpdateKey: null,
  tabs: [],
  activeTabId: null,
  closedTabs: [],
  _tabSeq: 0,
  _loadedTabByModule: { word: null, excel: null, ppt: null, pdf: null },
  _dragTabId: null,
  _contextTabId: null,
  _restoringTab: false,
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
        this.captureActiveTabState();
        ExcelStudio.loadTemplatePayload(excelPayload);
        const tab = this.registerLoadedDocumentAsTab("excel", {
          bound: { format: "xlsx" },
          title: excelPayload?.title || ExcelStudio.state.title,
          format: "xlsx"
        });
        if (tab) {
          this.recordRecentFile({
            filename: `${tab.title}.xlsx`,
            title: tab.title,
            module: "excel",
            format: "xlsx",
            source: "blank",
            tabId: tab.id,
            snapshot: tab.snapshot
          });
        }
      }
    );
    ExcelStudio.init(() => this.handleAutosave("excel", () => ExcelStudio.state.title, () => ExcelStudio.getSerializableState()));
    PptStudio.init(() => this.handleAutosave("ppt", () => PptStudio.state.title, () => PptStudio.getSerializableState()));
    PdfStudio.init({
      onChange: () => this.handleAutosave("pdf", () => PdfStudio.state.title, () => PdfStudio.getSerializableState()),
      onSendToProse: (prosePayload) => {
        this.captureActiveTabState();
        WordStudio.loadTemplatePayload(prosePayload);
        const tab = this.registerLoadedDocumentAsTab("word", {
          bound: { format: "docx" },
          title: prosePayload?.title || WordStudio.state.title,
          format: "docx"
        });
        if (tab) {
          this.recordRecentFile({
            filename: `${tab.title}.docx`,
            title: tab.title,
            module: "word",
            format: "docx",
            source: "blank",
            tabId: tab.id,
            snapshot: tab.snapshot
          });
        }
      }
    });

    WordStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "w_swiss_memo").payload);
    ExcelStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "x_hr_id_shield").payload);
    PptStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "p_obsidian_pitch").payload);
    PdfStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "f_nda_contract").payload);

    this.initNativeDesktopBridge();
    this.bindShellControls();
    this.bindTabBarControls();
    this.renderRecentFilesMenu();
    this.renderHomeRecentHub();
    this.renderGallery();
    this.updateStorageTelemetry();
    this.applyStudioView("templates");
    this.renderTabBar();
    this.syncNavHistoryButtons();

    const flushOnExit = () => this.flushWorkspaceState({ useBeacon: true });
    window.addEventListener("pagehide", flushOnExit);
    window.addEventListener("beforeunload", flushOnExit);
  },

  /* ---------- Multi-Document Tab Manager ---------- */
  getStudio(mod) {
    if (mod === "word") return WordStudio;
    if (mod === "excel") return ExcelStudio;
    if (mod === "ppt") return PptStudio;
    if (mod === "pdf") return PdfStudio;
    return null;
  },

  getActiveTab() {
    if (!this.activeTabId) return null;
    return this.tabs.find(t => t.id === this.activeTabId) || null;
  },

  findTabByPath(fullPath) {
    const target = String(fullPath || "").trim();
    if (!target) return null;
    return this.tabs.find(t => t.bound?.path && t.bound.path === target) || null;
  },

  inferTabFormat(mod, hint = "") {
    const cleanHint = String(hint || "").toLowerCase().replace(/^\./, "");
    if (mod === "word") {
      if (WordStudio._bigText?.kind) return String(WordStudio._bigText.kind).toLowerCase();
      if (WordStudio.state?.mode === "json") return String(WordStudio.state.structuredKind || cleanHint || "json").toLowerCase();
      if (WordStudio.state?.mode === "split-md" || WordStudio.state?.mode === "raw-md") return "md";
      return cleanHint || "docx";
    }
    if (mod === "excel") return cleanHint || "xlsx";
    if (mod === "ppt") return cleanHint || "pptx";
    if (mod === "pdf") return cleanHint || "pdf";
    return cleanHint || mod;
  },

  getTabVisualMeta(tab) {
    const fmt = String(tab.format || "").toLowerCase();
    if (tab.module === "excel") return { kind: "excel", icon: TAB_ICON_SVGS.excel, badge: (fmt || "xlsx").toUpperCase() };
    if (tab.module === "ppt")   return { kind: "ppt",   icon: TAB_ICON_SVGS.ppt,   badge: (fmt || "pptx").toUpperCase() };
    if (tab.module === "pdf")   return { kind: "pdf",   icon: TAB_ICON_SVGS.pdf,   badge: "PDF" };
    if (fmt === "sql" || fmt === "ddl" || fmt === "dml") return { kind: "sql", icon: TAB_ICON_SVGS.sql, badge: "SQL" };
    if (["json", "jsonc", "jsonl", "yaml", "yml", "xml", "conf", "ini", "toml", "env"].includes(fmt)) {
      return { kind: "code", icon: TAB_ICON_SVGS.code, badge: fmt.toUpperCase() };
    }
    if (fmt === "md" || fmt === "markdown") return { kind: "md", icon: TAB_ICON_SVGS.md, badge: "MD" };
    return { kind: "word", icon: TAB_ICON_SVGS.word, badge: (fmt || "docx").toUpperCase() };
  },

  captureActiveTabState() {
    const tab = this.getActiveTab();
    if (!tab || this.activeModule === "templates") return;
    const studio = this.getStudio(tab.module);
    if (!studio) return;
    if (typeof studio.captureTabState === "function") {
      tab.snapshot = studio.captureTabState();
    }
    tab.title = studio.state?.title || tab.title || "未命名文档";
    tab.format = this.inferTabFormat(tab.module, tab.bound?.format || tab.format);
    tab.zoomPct = this.zoomPct || 100;
    const b = this._boundFiles[tab.module] || {};
    tab.bound = {
      path: b.path || "",
      filename: b.filename || "",
      format: b.format || tab.format,
      dirty: !!b.dirty
    };
    tab.dirty = !!tab.bound.dirty;
  },

  /* ---------- Browser-Grade Back / Forward Page Navigation History ---------- */
  pushNavHistory(entry) {
    if (this._navWalking || !entry) return;
    const cur = this._navHistory[this._navIdx];
    if (cur && cur.kind === entry.kind && (entry.kind === "home" || cur.tabId === entry.tabId)) {
      return;
    }
    this._navHistory = this._navHistory.slice(0, this._navIdx + 1);
    this._navHistory.push(entry);
    if (this._navHistory.length > 50) {
      this._navHistory.shift();
    }
    this._navIdx = this._navHistory.length - 1;
    this.syncNavHistoryButtons();
  },

  _describeNavEntry(entry) {
    if (!entry) return "";
    if (entry.kind === "home") return "首页";
    const t = this.tabs.find(x => x.id === entry.tabId);
    return t ? t.title : (entry.title || "已关闭页面");
  },

  _findReachableNavIndex(step) {
    let i = this._navIdx + step;
    while (i >= 0 && i < this._navHistory.length) {
      const e = this._navHistory[i];
      if (e.kind === "home") return i;
      if (this.tabs.some(t => t.id === e.tabId)) return i;
      i += step;
    }
    return -1;
  },

  syncNavHistoryButtons() {
    const backBtn = document.getElementById("btn-nav-back");
    const fwdBtn = document.getElementById("btn-nav-forward");
    const backIdx = this._findReachableNavIndex(-1);
    const fwdIdx = this._findReachableNavIndex(1);
    if (backBtn) {
      backBtn.disabled = backIdx === -1;
      backBtn.title = backIdx !== -1
        ? `返回：${this._describeNavEntry(this._navHistory[backIdx])} (Alt+←)`
        : "返回上一页 (Alt+←)";
    }
    if (fwdBtn) {
      fwdBtn.disabled = fwdIdx === -1;
      fwdBtn.title = fwdIdx !== -1
        ? `前进：${this._describeNavEntry(this._navHistory[fwdIdx])} (Alt+→)`
        : "前进下一页 (Alt+→)";
    }
  },

  navigateBack() {
    const targetIdx = this._findReachableNavIndex(-1);
    if (targetIdx === -1) return;
    this._applyNavIndex(targetIdx);
  },

  navigateForward() {
    const targetIdx = this._findReachableNavIndex(1);
    if (targetIdx === -1) return;
    this._applyNavIndex(targetIdx);
  },

  _applyNavIndex(idx) {
    const entry = this._navHistory[idx];
    if (!entry) return;
    this._navIdx = idx;
    this._navWalking = true;
    try {
      if (entry.kind === "home") {
        this.captureActiveTabState();
        this.activeTabId = null;
        this.applyStudioView("templates");
        this.renderTabBar();
        this.renderHomeRecentHub();
      } else if (entry.tabId) {
        this.activateTab(entry.tabId);
      }
    } finally {
      this._navWalking = false;
      this.syncNavHistoryButtons();
    }
  },

  registerLoadedDocumentAsTab(mod, { bound = {}, title = "", format = "", activate = true, insertAfterId = null, recentId = "", templateId = "" } = {}) {
    const studio = this.getStudio(mod);
    if (!studio) return null;
    const resolvedFormat = this.inferTabFormat(mod, format || bound.format);
    const resolvedTitle = String(title || studio.state?.title || bound.filename || "未命名文档").trim() || "未命名文档";
    const boundCopy = {
      path: bound.path || "",
      filename: bound.filename || "",
      format: bound.format || resolvedFormat,
      dirty: !!bound.dirty
    };
    const tab = {
      id: `tab_${++this._tabSeq}`,
      module: mod,
      title: resolvedTitle,
      format: resolvedFormat,
      pinned: false,
      dirty: !!boundCopy.dirty,
      userEdited: false,
      zoomPct: 100,
      recentId: recentId || "",
      templateId: templateId || "",
      bound: boundCopy,
      snapshot: typeof studio.captureTabState === "function" ? studio.captureTabState() : null,
      lastActiveAt: Date.now()
    };

    if (insertAfterId) {
      const idx = this.tabs.findIndex(t => t.id === insertAfterId);
      if (idx >= 0) this.tabs.splice(idx + 1, 0, tab);
      else this.tabs.push(tab);
    } else {
      this.tabs.push(tab);
    }

    this._loadedTabByModule[mod] = tab.id;
    this._boundFiles[mod] = { ...boundCopy };

    if (activate) {
      this.activeTabId = tab.id;
      this.applyStudioView(mod);
      this.setZoom(100);
      this.pushNavHistory({ kind: "tab", tabId: tab.id, title: tab.title });
    }
    this.renderTabBar({ scrollToActive: activate });
    this.renderHomeRecentHub();
    this.scheduleWorkspaceSave();
    return tab;
  },

  activateTab(tabId, { pulse = false } = {}) {
    const tab = this.tabs.find(t => t.id === tabId);
    if (!tab) return;
    if (this.activeTabId === tab.id && this.activeModule === tab.module) {
      this.renderTabBar({ scrollToActive: true, pulseTabId: pulse ? tab.id : null });
      return;
    }

    this.captureActiveTabState();
    const studio = this.getStudio(tab.module);
    this._restoringTab = true;
    try {
      if (this._loadedTabByModule[tab.module] !== tab.id && tab.snapshot && studio?.restoreTabState) {
        studio.restoreTabState(tab.snapshot);
        this._loadedTabByModule[tab.module] = tab.id;
      }
      this._boundFiles[tab.module] = {
        path: tab.bound?.path || "",
        filename: tab.bound?.filename || "",
        format: tab.bound?.format || tab.format || "",
        dirty: !!tab.dirty
      };
    } finally {
      this._restoringTab = false;
    }

    this.activeTabId = tab.id;
    tab.lastActiveAt = Date.now();
    this.applyStudioView(tab.module);
    this.setZoom(tab.zoomPct || 100);
    this.pushNavHistory({ kind: "tab", tabId: tab.id, title: tab.title });
    this.renderTabBar({ scrollToActive: true, pulseTabId: pulse ? tab.id : null });
    this.scheduleWorkspaceSave();
  },

  closeTab(tabId, { force = false } = {}) {
    const idx = this.tabs.findIndex(t => t.id === tabId);
    if (idx === -1) return;
    const tab = this.tabs[idx];

    if (!force && tab.dirty && tab.userEdited) {
      openModal({
        title: "关闭未保存的页签",
        hideFooter: true,
        bodyHtml: `
          <p style="margin:0 0 14px;font-size:13px;color:var(--ink-secondary);line-height:1.6;">
            「<strong style="color:var(--ink-primary);">${escapeXml(tab.title)}</strong>」包含尚未保存到磁盘的修改，是否先保存再关闭？
          </p>
          <div style="display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;">
            <button type="button" class="btn btn-sm" id="tab-close-cancel">取消</button>
            <button type="button" class="btn btn-sm" id="tab-close-discard" style="color:var(--status-danger);border-color:var(--status-danger-bg);">不保存直接关闭</button>
            <button type="button" class="btn btn-sm btn-primary" id="tab-close-save">保存并关闭</button>
          </div>
        `,
        onMount: (body, close) => {
          body.querySelector("#tab-close-cancel")?.addEventListener("click", () => close());
          body.querySelector("#tab-close-discard")?.addEventListener("click", () => {
            close();
            this.closeTab(tabId, { force: true });
          });
          body.querySelector("#tab-close-save")?.addEventListener("click", async () => {
            close();
            if (this.activeTabId !== tabId) this.activateTab(tabId);
            await this.saveCurrentDocument({ saveAs: false });
            this.closeTab(tabId, { force: true });
          });
        }
      });
      return;
    }

    if (tabId === this.activeTabId) {
      this.captureActiveTabState();
    }
    if (tab.recentId && tab.snapshot && !tab.bound?.path) {
      this.persistTabSnapshotToRecent(tab);
    }
    this.closedTabs.push({ ...tab, pinned: false, closedAt: Date.now() });
    if (this.closedTabs.length > 12) this.closedTabs.shift();

    this.tabs.splice(idx, 1);
    if (this._loadedTabByModule[tab.module] === tabId) {
      this._loadedTabByModule[tab.module] = null;
    }

    if (this.activeTabId === tabId) {
      if (this.tabs.length > 0) {
        const nextTab = this.tabs[Math.min(idx, this.tabs.length - 1)];
        this.activeTabId = null;
        this.activateTab(nextTab.id);
      } else {
        this.activeTabId = null;
        this.applyStudioView("templates");
        this.pushNavHistory({ kind: "home" });
        this.renderTabBar();
      }
    } else {
      this.renderTabBar();
    }
    this.renderHomeRecentHub();
    this.syncNavHistoryButtons();
    this.scheduleWorkspaceSave();
  },

  reopenClosedTab() {
    const last = this.closedTabs.pop();
    if (!last) {
      showToast("没有可恢复的已关闭页签", "i");
      return;
    }
    this.captureActiveTabState();
    const restored = {
      ...last,
      id: `tab_${++this._tabSeq}`,
      lastActiveAt: Date.now()
    };
    this.tabs.push(restored);
    this.activateTab(restored.id, { pulse: true });
    showToast(`已恢复页签：${restored.title}`);
  },

  duplicateTab(tabId) {
    const src = this.tabs.find(t => t.id === tabId);
    if (!src) return;
    if (src.id === this.activeTabId) this.captureActiveTabState();
    const studio = this.getStudio(src.module);
    if (!studio) return;

    const copyTitle = src.title.endsWith("副本") ? src.title : `${src.title} 副本`;
    let clonedSnap = src.snapshot;
    if (src.snapshot) {
      const hasBig = !!(src.snapshot._bigText || (src.snapshot.state?.sheets || []).some(s => s?.isBig));
      if (!hasBig) {
        try {
          clonedSnap = JSON.parse(JSON.stringify(src.snapshot));
          if (clonedSnap.state) clonedSnap.state.title = copyTitle;
        } catch (_) {
          clonedSnap = { ...src.snapshot, state: { ...src.snapshot.state, title: copyTitle } };
        }
      } else {
        clonedSnap = { ...src.snapshot, state: { ...src.snapshot.state, title: copyTitle } };
      }
    }

    const dup = {
      id: `tab_${++this._tabSeq}`,
      module: src.module,
      title: copyTitle,
      format: src.format,
      pinned: false,
      dirty: false,
      userEdited: false,
      zoomPct: src.zoomPct || 100,
      bound: { path: "", filename: "", format: src.format, dirty: false },
      snapshot: clonedSnap,
      lastActiveAt: Date.now()
    };
    const idx = this.tabs.findIndex(t => t.id === src.id);
    this.tabs.splice(idx + 1, 0, dup);
    this.activateTab(dup.id, { pulse: true });
    showToast(`已复制页签：${copyTitle}`);
  },

  togglePinTab(tabId) {
    const tab = this.tabs.find(t => t.id === tabId);
    if (!tab) return;
    tab.pinned = !tab.pinned;
    // Keep pinned tabs neatly clustered at the left
    const pinnedList = this.tabs.filter(t => t.pinned);
    const unpinnedList = this.tabs.filter(t => !t.pinned);
    this.tabs = [...pinnedList, ...unpinnedList];
    this.renderTabBar({ scrollToActive: true });
    this.scheduleWorkspaceSave();
    showToast(tab.pinned ? `已固定页签：${tab.title}` : `已取消固定：${tab.title}`);
  },

  closeOtherTabs(keepTabId) {
    const keepId = keepTabId || this.activeTabId;
    const toClose = this.tabs.filter(t => t.id !== keepId && !t.pinned).map(t => t.id);
    if (toClose.length === 0) {
      showToast("没有其他可关闭的未固定页签", "i");
      return;
    }
    for (const id of toClose) this.closeTab(id, { force: true });
    if (keepId && this.tabs.some(t => t.id === keepId)) this.activateTab(keepId);
    showToast(`已关闭 ${toClose.length} 个其他页签（可通过 ⌘⇧T 恢复）`);
  },

  closeTabsToRight(tabId) {
    const idx = this.tabs.findIndex(t => t.id === tabId);
    if (idx === -1) return;
    const toClose = this.tabs.slice(idx + 1).filter(t => !t.pinned).map(t => t.id);
    if (toClose.length === 0) {
      showToast("右侧没有可关闭的未固定页签", "i");
      return;
    }
    for (const id of toClose) this.closeTab(id, { force: true });
    showToast(`已关闭右侧 ${toClose.length} 个页签`);
  },

  closeSavedTabs() {
    const toClose = this.tabs.filter(t => !t.pinned && !t.dirty).map(t => t.id);
    if (toClose.length === 0) {
      showToast("没有可关闭的已保存页签", "i");
      return;
    }
    for (const id of toClose) this.closeTab(id, { force: true });
    showToast(`已清理 ${toClose.length} 个已保存页签`);
  },

  reorderTab(dragId, targetId, placeAfter = false) {
    if (!dragId || !targetId || dragId === targetId) return;
    const fromIdx = this.tabs.findIndex(t => t.id === dragId);
    const targetIdx = this.tabs.findIndex(t => t.id === targetId);
    if (fromIdx === -1 || targetIdx === -1) return;
    const dragged = this.tabs[fromIdx];
    const target = this.tabs[targetIdx];
    if (dragged.pinned !== target.pinned) return; // keep pinned zone separated
    this.tabs.splice(fromIdx, 1);
    let insertIdx = this.tabs.findIndex(t => t.id === targetId);
    if (placeAfter) insertIdx += 1;
    this.tabs.splice(insertIdx, 0, dragged);
    this.renderTabBar();
    this.scheduleWorkspaceSave();
  },

  syncActiveTabVisualInPlace() {
    const tab = this.getActiveTab();
    if (!tab) return;
    const el = document.querySelector(`.doc-tab[data-tab-id="${tab.id}"]`);
    if (!el) return;
    const titleEl = el.querySelector(".doc-tab-title");
    if (titleEl) titleEl.textContent = tab.title;
    el.classList.toggle("is-dirty", !!tab.dirty);
    el.title = tab.bound?.path ? `${tab.title}\n${tab.bound.path}` : tab.title;
  },

  updateTabOverflowMasks() {
    const wrap = document.getElementById("doc-tab-scroll-wrap");
    const list = document.getElementById("doc-tab-list");
    if (!wrap || !list) return;
    const hasLeft = list.scrollLeft > 4;
    const hasRight = list.scrollWidth - list.clientWidth - list.scrollLeft > 4;
    wrap.classList.toggle("fade-left", hasLeft);
    wrap.classList.toggle("fade-right", hasRight);
  },

  renderTabBar({ scrollToActive = false, pulseTabId = null } = {}) {
    const bar = document.getElementById("doc-tab-bar");
    const listEl = document.getElementById("doc-tab-list");
    const countEl = document.getElementById("doc-tab-count");
    if (!bar || !listEl) return;

    const hasTabs = this.tabs.length > 0;
    bar.classList.toggle("has-tabs", hasTabs);
    if (countEl) countEl.textContent = String(this.tabs.length);
    const homeTabBtn = document.getElementById("tab-btn-home");
    if (homeTabBtn) {
      homeTabBtn.classList.toggle("active", this.activeModule === "templates");
    }

    if (!hasTabs) {
      listEl.innerHTML = "";
      this.renderTabOverview();
      return;
    }

    listEl.innerHTML = this.tabs.map(tab => {
      const vis = this.getTabVisualMeta(tab);
      const isActive = tab.id === this.activeTabId && this.activeModule !== "templates";
      const cls = [
        "doc-tab",
        isActive ? "active" : "",
        tab.dirty ? "is-dirty" : "",
        tab.pinned ? "pinned" : "",
        pulseTabId === tab.id ? "pulse-locate" : ""
      ].filter(Boolean).join(" ");
      const tooltip = tab.bound?.path ? `${tab.title} — ${tab.bound.path}` : `${tab.title} (${vis.badge})`;
      return `
        <div class="${cls}" role="tab" tabindex="${isActive ? "0" : "-1"}" aria-selected="${isActive ? "true" : "false"}" draggable="true" data-tab-id="${tab.id}" data-tab-kind="${vis.kind}" title="${escapeXml(tooltip)}">
          <span class="doc-tab-icon" aria-hidden="true">${vis.icon}</span>
          <span class="doc-tab-title">${escapeXml(tab.title)}</span>
          ${tab.pinned ? `<span class="doc-tab-pin-glyph" title="已固定页签">📌</span>` : ""}
          <span class="doc-tab-close-slot">
            <span class="doc-tab-dirty-dot" title="有未保存更改"></span>
            <button type="button" class="doc-tab-close" data-tab-close="${tab.id}" aria-label="关闭页签 ${escapeXml(tab.title)}" title="关闭页签 (中键 / Alt+W)">
              <svg viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-linecap="round"><path d="M3 3l6 6M9 3l-6 6"/></svg>
            </button>
          </span>
        </div>
      `;
    }).join("");

    if (scrollToActive && this.activeTabId) {
      const activeEl = listEl.querySelector(`.doc-tab[data-tab-id="${this.activeTabId}"]`);
      activeEl?.scrollIntoView({ behavior: "smooth", inline: "nearest", block: "nearest" });
    }
    requestAnimationFrame(() => this.updateTabOverflowMasks());
    this.renderTabOverview();
  },

  renderTabOverview(query = "") {
    const host = document.getElementById("tab-overview-list");
    if (!host) return;
    const q = String(query || document.getElementById("tab-overview-search")?.value || "").trim().toLowerCase();
    const filtered = this.tabs.filter(t => !q || `${t.title} ${t.format} ${t.bound?.path || ""}`.toLowerCase().includes(q));
    if (filtered.length === 0) {
      host.innerHTML = `<div style="padding:10px 8px;text-align:center;font-size:11.5px;color:var(--ink-tertiary);">${this.tabs.length ? "未找到匹配页签" : "暂无已打开的页签"}</div>`;
    } else {
      host.innerHTML = filtered.map(tab => {
        const vis = this.getTabVisualMeta(tab);
        const isActive = tab.id === this.activeTabId && this.activeModule !== "templates";
        return `
          <div class="tab-overview-item ${isActive ? "active" : ""}" data-overview-tab="${tab.id}" role="button" tabindex="0">
            <span class="tab-menu-dot ${vis.kind === "code" ? "word" : (vis.kind === "md" ? "word" : vis.kind)}"></span>
            <span class="tab-overview-title">${tab.pinned ? "📌 " : ""}${escapeXml(tab.title)}${tab.dirty ? " •" : ""}</span>
            <span class="tab-overview-badge">${escapeXml(vis.badge)}</span>
            ${tab.pinned ? "" : `<button type="button" class="tab-overview-close" data-overview-close="${tab.id}" title="关闭">✕</button>`}
          </div>
        `;
      }).join("");
    }
    const reopenBtn = document.getElementById("tab-action-reopen");
    if (reopenBtn) reopenBtn.disabled = this.closedTabs.length === 0;
  },

  openTabContextMenu(tabId, x, y) {
    const menu = document.getElementById("tab-context-menu");
    const tab = this.tabs.find(t => t.id === tabId);
    if (!menu || !tab) return;
    this._contextTabId = tabId;
    const idx = this.tabs.findIndex(t => t.id === tabId);
    const hasRightUnpinned = this.tabs.slice(idx + 1).some(t => !t.pinned);
    const hasOtherUnpinned = this.tabs.some(t => t.id !== tabId && !t.pinned);

    menu.innerHTML = `
      <button type="button" data-ctx-act="rename"><span>重命名标题</span></button>
      <button type="button" data-ctx-act="pin"><span>${tab.pinned ? "取消固定页签" : "固定页签"}</span></button>
      <button type="button" data-ctx-act="duplicate"><span>复制当前页签</span></button>
      <button type="button" data-ctx-act="save"><span>保存此页签</span><span class="tb-menu-kbd">⌘S</span></button>
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="close" class="danger"><span>关闭页签</span><span class="tb-menu-kbd">Alt+W</span></button>
      <button type="button" data-ctx-act="close-others" ${hasOtherUnpinned ? "" : "disabled"}><span>关闭其他页签</span></button>
      <button type="button" data-ctx-act="close-right" ${hasRightUnpinned ? "" : "disabled"}><span>关闭右侧页签</span></button>
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="reopen" ${this.closedTabs.length ? "" : "disabled"}><span>恢复刚关闭的页签</span><span class="tb-menu-kbd">⌘⇧T</span></button>
    `;

    menu.classList.add("open");
    const mw = menu.offsetWidth || 200;
    const mh = menu.offsetHeight || 240;
    const left = Math.min(window.innerWidth - mw - 10, Math.max(8, x));
    const top = Math.min(window.innerHeight - mh - 10, Math.max(8, y));
    menu.style.left = `${left}px`;
    menu.style.top = `${top}px`;
  },

  closeTabContextMenu() {
    const menu = document.getElementById("tab-context-menu");
    if (menu) menu.classList.remove("open");
    this._contextTabId = null;
  },

  bindTabBarControls() {
    const listEl = document.getElementById("doc-tab-list");
    const ctxMenu = document.getElementById("tab-context-menu");
    const overviewList = document.getElementById("tab-overview-list");
    const overviewSearch = document.getElementById("tab-overview-search");

    if (listEl) {
      // Smooth horizontal scroll via mouse wheel
      listEl.addEventListener("wheel", (e) => {
        if (Math.abs(e.deltaY) > Math.abs(e.deltaX) && listEl.scrollWidth > listEl.clientWidth) {
          e.preventDefault();
          listEl.scrollLeft += e.deltaY;
        }
      }, { passive: false });

      listEl.addEventListener("scroll", () => this.updateTabOverflowMasks(), { passive: true });
      if (typeof ResizeObserver !== "undefined") {
        new ResizeObserver(() => this.updateTabOverflowMasks()).observe(listEl);
      }

      // Click to activate or close
      listEl.addEventListener("click", (e) => {
        const closeBtn = e.target.closest?.("[data-tab-close]");
        if (closeBtn) {
          e.stopPropagation();
          this.closeTab(closeBtn.getAttribute("data-tab-close"));
          return;
        }
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (tabEl) {
          this.activateTab(tabEl.getAttribute("data-tab-id"));
        }
      });

      // Middle-click closes hovered tab immediately
      listEl.addEventListener("auxclick", (e) => {
        if (e.button !== 1) return;
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (tabEl) {
          e.preventDefault();
          this.closeTab(tabEl.getAttribute("data-tab-id"));
        }
      });

      // Double-click empty area of tab strip opens new blank doc of active module (or Word)
      listEl.addEventListener("dblclick", (e) => {
        if (e.target === listEl) {
          const mod = this.activeModule === "templates" ? "word" : this.activeModule;
          this.createBlankDocument(mod);
        }
      });

      // Right-click context menu on tab
      listEl.addEventListener("contextmenu", (e) => {
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        e.preventDefault();
        this.closeAllDropdowns();
        this.openTabContextMenu(tabEl.getAttribute("data-tab-id"), e.clientX, e.clientY);
      });

      // Drag-and-drop tab reordering
      listEl.addEventListener("dragstart", (e) => {
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        this._dragTabId = tabEl.getAttribute("data-tab-id");
        tabEl.classList.add("dragging");
        if (e.dataTransfer) {
          e.dataTransfer.effectAllowed = "move";
          e.dataTransfer.setData("text/plain", this._dragTabId);
        }
      });

      listEl.addEventListener("dragover", (e) => {
        if (!this._dragTabId) return;
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        const targetId = tabEl.getAttribute("data-tab-id");
        if (targetId === this._dragTabId) return;
        e.preventDefault();
        listEl.querySelectorAll(".drop-before, .drop-after").forEach(el => el.classList.remove("drop-before", "drop-after"));
        const rect = tabEl.getBoundingClientRect();
        const after = (e.clientX - rect.left) > rect.width / 2;
        tabEl.classList.add(after ? "drop-after" : "drop-before");
      });

      listEl.addEventListener("dragleave", (e) => {
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        tabEl?.classList.remove("drop-before", "drop-after");
      });

      listEl.addEventListener("drop", (e) => {
        if (!this._dragTabId) return;
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        e.preventDefault();
        e.stopPropagation();
        const targetId = tabEl.getAttribute("data-tab-id");
        const rect = tabEl.getBoundingClientRect();
        const after = (e.clientX - rect.left) > rect.width / 2;
        const dragId = this._dragTabId;
        this._dragTabId = null;
        listEl.querySelectorAll(".dragging, .drop-before, .drop-after").forEach(el => el.classList.remove("dragging", "drop-before", "drop-after"));
        this.reorderTab(dragId, targetId, after);
      });

      listEl.addEventListener("dragend", () => {
        this._dragTabId = null;
        listEl.querySelectorAll(".dragging, .drop-before, .drop-after").forEach(el => el.classList.remove("dragging", "drop-before", "drop-after"));
      });
    }

    if (ctxMenu) {
      ctxMenu.addEventListener("click", async (e) => {
        const btn = e.target.closest?.("[data-ctx-act]");
        if (!btn || btn.disabled) return;
        const act = btn.getAttribute("data-ctx-act");
        const tabId = this._contextTabId;
        this.closeTabContextMenu();
        if (!tabId) return;
        if (act === "rename") {
          this.activateTab(tabId);
          const inp = document.getElementById("doc-title-input");
          inp?.focus();
          inp?.select();
        } else if (act === "pin") {
          this.togglePinTab(tabId);
        } else if (act === "duplicate") {
          this.duplicateTab(tabId);
        } else if (act === "save") {
          this.activateTab(tabId);
          await this.saveCurrentDocument({ saveAs: false });
        } else if (act === "close") {
          this.closeTab(tabId);
        } else if (act === "close-others") {
          this.closeOtherTabs(tabId);
        } else if (act === "close-right") {
          this.closeTabsToRight(tabId);
        } else if (act === "reopen") {
          this.reopenClosedTab();
        }
      });
    }

    document.addEventListener("click", (e) => {
      if (!e.target.closest?.("#tab-context-menu")) this.closeTabContextMenu();
    });

    if (overviewSearch) {
      overviewSearch.addEventListener("input", () => this.renderTabOverview(overviewSearch.value));
    }
    if (overviewList) {
      overviewList.addEventListener("click", (e) => {
        const closeBtn = e.target.closest?.("[data-overview-close]");
        if (closeBtn) {
          e.stopPropagation();
          this.closeTab(closeBtn.getAttribute("data-overview-close"));
          return;
        }
        const item = e.target.closest?.("[data-overview-tab]");
        if (item) {
          const id = item.getAttribute("data-overview-tab");
          this.closeAllDropdowns();
          this.activateTab(id, { pulse: true });
        }
      });
    }

    document.getElementById("tab-menu-open-files")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("tab-menu-gallery")?.addEventListener("click", () => this.switchModule("templates"));
    document.getElementById("tab-action-reopen")?.addEventListener("click", () => this.reopenClosedTab());
    document.getElementById("tab-action-close-others")?.addEventListener("click", () => this.closeOtherTabs(this.activeTabId));
    document.getElementById("tab-action-close-saved")?.addEventListener("click", () => this.closeSavedTabs());
  },

  async openFilesBatch(fileList) {
    const files = Array.from(fileList || []).filter(Boolean);
    if (files.length === 0) return;
    let opened = 0;
    for (const f of files) {
      const ok = await this.routeImportedFile(f, { silentToast: files.length > 1 });
      if (ok) opened++;
    }
    if (files.length > 1 && opened > 0) {
      showToast(`已同时在 ${opened} 个独立页签中打开文件`);
    }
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
    const activeTab = this.getActiveTab();
    if (activeTab && activeTab.module === mod) {
      activeTab.bound = { ...this._boundFiles[mod] };
      activeTab.dirty = false;
      activeTab.userEdited = false;
      this.syncActiveTabVisualInPlace();
    }
    if (this.activeModule === mod) this.syncSaveIndicator();
  },

  setDirty(mod, dirty) {
    if (this._restoringTab) return;
    if (!this._boundFiles[mod]) return;
    this._boundFiles[mod].dirty = !!dirty;
    const activeTab = this.getActiveTab();
    if (activeTab && activeTab.module === mod) {
      activeTab.dirty = !!dirty;
      activeTab.bound.dirty = !!dirty;
      if (dirty) activeTab.userEdited = true;
      this.syncActiveTabVisualInPlace();
    }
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

  _saveRecentFilesList(list) {
    try {
      localStorage.setItem(RECENT_FILES_KEY, JSON.stringify((list || []).slice(0, 24)));
    } catch (_) {}
  },

  findOpenTabForRecent(entry) {
    if (!entry) return null;
    if (entry.path) {
      const byPath = this.tabs.find(t => t.bound?.path && t.bound.path === entry.path);
      if (byPath) return byPath;
    }
    if (entry.id) {
      const byId = this.tabs.find(t => t.recentId && t.recentId === entry.id);
      if (byId) return byId;
    }
    if (entry.filename) {
      const byFile = this.tabs.find(t =>
        t.module === entry.module &&
        ((t.bound?.filename && t.bound.filename === entry.filename) || t.title === (entry.title || entry.filename))
      );
      if (byFile) return byFile;
    }
    return null;
  },

  recordRecentFile({
    filename,
    title = "",
    path = "",
    module = "word",
    format = "",
    source = "",
    templateId = "",
    tabId = "",
    fileBuffer = null,
    snapshot = null
  }) {
    const cleanName = String(filename || title || "").trim();
    if (!cleanName) return null;
    const cleanTitle = String(title || cleanName.replace(/\.[^.]+$/, "") || cleanName).trim();
    const effSource = source || (path ? "disk" : (templateId ? "template" : "file"));

    const existing = this.getRecentFiles();
    const matchEntry = (x) => {
      if (path && x.path) return x.path === path;
      if (templateId && x.templateId) return x.templateId === templateId;
      return x.filename === cleanName && x.module === module && !x.path && !path;
    };
    const prev = existing.find(matchEntry);
    const id = prev?.id || `rec_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    const hasCached = Boolean(prev?.hasCached || fileBuffer || snapshot);

    const record = {
      id,
      filename: cleanName,
      title: cleanTitle,
      path: path || prev?.path || "",
      module,
      format: format || prev?.format || "",
      source: effSource,
      templateId: templateId || prev?.templateId || "",
      hasCached,
      openedAt: Date.now()
    };

    const nextList = [record, ...existing.filter(x => !matchEntry(x) && x.id !== id)].slice(0, 24);
    this._saveRecentFilesList(nextList);

    if (tabId) {
      const t = this.tabs.find(x => x.id === tabId);
      if (t) t.recentId = id;
    }

    if (fileBuffer && fileBuffer.byteLength > 0) {
      RecentFileStore.save(id, {
        kind: "file",
        filename: cleanName,
        title: cleanTitle,
        module,
        format: record.format,
        buffer: fileBuffer
      }).catch(() => {});
    } else if (snapshot && !snapshot.state?.sheets?.some?.(s => s?.isBig)) {
      RecentFileStore.save(id, {
        kind: "snapshot",
        filename: cleanName,
        title: cleanTitle,
        module,
        format: record.format,
        snapshot
      }).catch(() => {});
    }

    this.renderRecentFilesMenu();
    this.renderHomeRecentHub();
    this.scheduleWorkspaceSave();
    return record;
  },

  persistTabSnapshotToRecent(tab) {
    if (!tab || !tab.recentId || !tab.snapshot) return;
    if (tab.module === "excel" && tab.snapshot?.state?.sheets?.some?.(s => s?.isBig)) return;
    if (tab.module === "word" && tab.snapshot?.bigText) return;
    RecentFileStore.save(tab.recentId, {
      kind: "snapshot",
      filename: tab.bound?.filename || tab.title,
      title: tab.title,
      module: tab.module,
      format: tab.format,
      snapshot: tab.snapshot
    }).catch(() => {});
  },

  mergeRecentEntries(primaryList = [], diskPaths = []) {
    const local = this.getRecentFiles();
    const combined = [];
    const keyOf = (item) => {
      if (!item) return "";
      if (item.path) return `path:${item.path}`;
      if (item.templateId) return `tpl:${item.templateId}`;
      if (item.filename) return `file:${item.module || "word"}:${item.filename}`;
      return item.id ? `id:${item.id}` : "";
    };
    const byKey = new Map();
    const ingest = (item) => {
      if (!item) return;
      const k = keyOf(item);
      if (!k) return;
      const prev = byKey.get(k);
      if (!prev) {
        const copy = { ...item };
        byKey.set(k, copy);
        combined.push(copy);
      } else {
        prev.openedAt = Math.max(Number(prev.openedAt) || 0, Number(item.openedAt) || 0);
        prev.hasCached = Boolean(prev.hasCached || item.hasCached);
        if (!prev.path && item.path) prev.path = item.path;
        if (!prev.format && item.format) prev.format = item.format;
        if (!prev.templateId && item.templateId) prev.templateId = item.templateId;
        if ((!prev.title || prev.title === "未命名文档") && item.title) prev.title = item.title;
      }
    };

    for (const item of (Array.isArray(primaryList) ? primaryList : [])) ingest(item);
    for (const item of local) ingest(item);
    for (const d of (Array.isArray(diskPaths) ? diskPaths : [])) {
      if (!d?.path) continue;
      const fname = d.filename || d.path.split(/[\\/]/).pop() || "未命名文件";
      const guessed = inferModuleAndFormatFromFilename(fname);
      ingest({
        id: `rec_disk_${Math.abs(Array.from(d.path).reduce((h, ch) => ((h << 5) - h + ch.charCodeAt(0)) | 0, 0))}`,
        filename: fname,
        title: fname.replace(/\.[^.]+$/, "") || fname,
        path: d.path,
        module: guessed.module,
        format: guessed.format,
        source: "disk",
        hasCached: false,
        openedAt: Number(d.openedAt) || Date.now()
      });
    }

    combined.sort((a, b) => (Number(b.openedAt) || 0) - (Number(a.openedAt) || 0));
    const trimmed = combined.slice(0, 30);
    this._saveRecentFilesList(trimmed);
    this.renderRecentFilesMenu();
    this.renderHomeRecentHub();
    return trimmed;
  },

  async syncNativeRecentFiles() {
    if (!window.__airNativeDesktop) return;
    try {
      const resp = await fetch("/api/native-recent");
      if (!resp.ok) return;
      const data = await resp.json();
      const diskItems = Array.isArray(data?.items) ? data.items : [];
      if (diskItems.length > 0) {
        this.mergeRecentEntries([], diskItems);
      }
    } catch (_) {}
  },

  serializeWorkspaceState({ pendingUpdateTo = "" } = {}) {
    if (!this._restoringWorkspace) {
      this.captureActiveTabState();
    }
    const MAX_SINGLE_SNAP = 2.5 * 1024 * 1024;
    const MAX_TOTAL_SNAP = 9.5 * 1024 * 1024;
    let usedSnapBytes = 0;

    const openTabs = [];
    for (const t of (this.tabs || []).slice(0, 16)) {
      if (!t || !t.module) continue;
      const item = {
        id: t.id,
        module: t.module,
        title: t.title || "未命名文档",
        format: t.format || "",
        pinned: !!t.pinned,
        dirty: !!t.dirty,
        userEdited: !!t.userEdited,
        zoomPct: t.zoomPct || 100,
        recentId: t.recentId || "",
        templateId: t.templateId || "",
        bound: {
          path: t.bound?.path || "",
          filename: t.bound?.filename || "",
          format: t.bound?.format || t.format || "",
          dirty: !!t.dirty
        }
      };

      const isBig = !!(
        t.snapshot?._bigText ||
        t.snapshot?.bigText ||
        t.snapshot?.state?.sheets?.some?.(s => s?.isBig)
      );
      const needsSnapshot = !isBig && t.snapshot && (!item.bound.path || item.dirty || item.userEdited);
      if (needsSnapshot && usedSnapBytes < MAX_TOTAL_SNAP) {
        try {
          const snapStr = JSON.stringify(t.snapshot);
          if (snapStr && snapStr.length <= MAX_SINGLE_SNAP && usedSnapBytes + snapStr.length <= MAX_TOTAL_SNAP) {
            item.draftSnapshot = JSON.parse(snapStr);
            usedSnapBytes += snapStr.length;
          }
        } catch (_) {}
      }
      openTabs.push(item);
    }

    const payload = {
      schemaVersion: 1,
      updatedAt: Date.now(),
      activeModule: this.activeModule || "templates",
      activeTabId: this.activeTabId || "",
      theme: document.documentElement.getAttribute("data-theme") || "ivory",
      recentFiles: this.getRecentFiles().slice(0, 30),
      openTabs
    };
    if (pendingUpdateTo) {
      const localVer = window.__airNativeDesktop?.version || this._lastUpdateStatus?.localVersion || "";
      this._pendingUpdateNotice = {
        fromVersion: localVer,
        toVersion: pendingUpdateTo,
        updatedAt: Date.now()
      };
    }
    if (this._pendingUpdateNotice) {
      payload.postUpdateNotice = this._pendingUpdateNotice;
    }
    return payload;
  },

  scheduleWorkspaceSave() {
    if (this._restoringWorkspace) return;
    clearTimeout(this._wsSaveTimer);
    this._wsSaveTimer = setTimeout(() => {
      this.flushWorkspaceState({ useBeacon: false });
    }, 600);
  },

  async flushWorkspaceState({ pendingUpdateTo = "", useBeacon = false } = {}) {
    if (this._restoringWorkspace && !pendingUpdateTo) return false;
    clearTimeout(this._wsSaveTimer);
    let payload;
    let jsonStr;
    try {
      payload = this.serializeWorkspaceState({ pendingUpdateTo });
      jsonStr = JSON.stringify(payload);
    } catch (_) {
      return false;
    }

    // Keep compact localStorage mirror (without large drafts if quota-tight)
    try {
      if (jsonStr.length <= 1.8 * 1024 * 1024) {
        localStorage.setItem(WORKSPACE_STATE_KEY, jsonStr);
      } else {
        const lite = {
          ...payload,
          openTabs: payload.openTabs.map(({ draftSnapshot, ...rest }) => rest)
        };
        localStorage.setItem(WORKSPACE_STATE_KEY, JSON.stringify(lite));
      }
    } catch (_) {}

    if (!window.__airNativeDesktop?.workspaceApi) return true;

    if (useBeacon && typeof navigator !== "undefined" && typeof navigator.sendBeacon === "function") {
      try {
        navigator.sendBeacon("/api/workspace-state", new Blob([jsonStr], { type: "application/json" }));
        return true;
      } catch (_) {}
    }
    try {
      const resp = await fetch("/api/workspace-state", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: jsonStr,
        keepalive: useBeacon
      });
      return resp.ok;
    } catch (_) {
      return false;
    }
  },

  async restoreWorkspaceState() {
    if (this._workspaceRestored) return;
    this._workspaceRestored = true;
    this._restoringWorkspace = true;

    let savedState = null;
    let diskRecentPaths = [];
    try {
      if (window.__airNativeDesktop?.workspaceApi) {
        try {
          const resp = await fetch("/api/workspace-state");
          if (resp.ok) {
            const data = await resp.json();
            if (data?.state && typeof data.state === "object") {
              savedState = data.state;
            }
            if (Array.isArray(data?.recentDiskPaths)) {
              diskRecentPaths = data.recentDiskPaths;
            }
          }
        } catch (_) {}
      }
      if (!savedState) {
        try {
          const raw = localStorage.getItem(WORKSPACE_STATE_KEY);
          if (raw) savedState = JSON.parse(raw);
        } catch (_) {}
      }

      // 1. Restore saved theme immediately
      if (savedState?.theme && typeof savedState.theme === "string") {
        document.documentElement.setAttribute("data-theme", savedState.theme);
        const themeSel = document.getElementById("theme-switcher-select");
        if (themeSel && Array.from(themeSel.options).some(o => o.value === savedState.theme)) {
          themeSel.value = savedState.theme;
        }
      }

      // 2. Merge & restore ALL recent opened file records (disk + workspace + localStorage — zero loss!)
      const mergedRecent = this.mergeRecentEntries(savedState?.recentFiles || [], diskRecentPaths);

      // 3. Restore previously open tabs in exact order (preserving dirty drafts, pinned status & active tab)
      const savedTabs = Array.isArray(savedState?.openTabs) ? savedState.openTabs : [];
      const idMap = new Map();
      let restoredTabCount = 0;

      if (savedTabs.length > 0 && this.tabs.length === 0) {
        window.__airSilenceToasts = true;
        try {
        for (const st of savedTabs.slice(0, 12)) {
          if (!st || !st.module) continue;
          let restoredTab = null;

          // 3a. Clean disk-backed tab -> reopen fresh from disk silently
          if (window.__airNativeDesktop && st.bound?.path && !st.dirty && !st.draftSnapshot) {
            try {
              const resp = await fetch("/api/native-open-path", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ path: st.bound.path })
              });
              if (resp.ok) {
                const opened = await this.handleNativeOpenResponse(resp, {
                  silentToast: true,
                  activate: false,
                  skipRecentRecord: true
                });
                if (opened && typeof opened === "object") {
                  restoredTab = opened;
                } else {
                  restoredTab = this.findTabByPath(st.bound.path);
                }
              }
            } catch (_) {}
          }

          // 3b. Draft snapshot (unsaved edits, dragged files, blank docs, or modified disk files)
          if (!restoredTab && st.draftSnapshot) {
            const studio = this.getStudio(st.module);
            if (studio && typeof studio.restoreTabState === "function") {
              try {
                this._restoringTab = true;
                try {
                  studio.restoreTabState(st.draftSnapshot);
                } finally {
                  this._restoringTab = false;
                }
                restoredTab = this.registerLoadedDocumentAsTab(st.module, {
                  bound: {
                    path: st.bound?.path || "",
                    filename: st.bound?.filename || "",
                    format: st.bound?.format || st.format || "",
                    dirty: !!st.dirty
                  },
                  title: st.title || studio.state?.title || "未命名文档",
                  format: st.format || "",
                  activate: false,
                  recentId: st.recentId || "",
                  templateId: st.templateId || ""
                });
              } catch (_) {}
            }
          }

          // 3c. Fallback to IndexedDB RecentFileStore cache
          if (!restoredTab && st.recentId) {
            try {
              const cached = await RecentFileStore.get(st.recentId);
              if (cached?.kind === "file" && cached.buffer) {
                const f = new File([cached.buffer], st.bound?.filename || cached.filename || st.title || "document");
                const opened = await this.routeImportedFile(f, {
                  fullPath: st.bound?.path || "",
                  recentId: st.recentId,
                  skipCacheWrite: true,
                  silentToast: true,
                  activate: false,
                  skipRecentRecord: true
                });
                if (opened && typeof opened === "object") restoredTab = opened;
              } else if (cached?.kind === "snapshot" && cached.snapshot) {
                const studio = this.getStudio(st.module);
                if (studio && typeof studio.restoreTabState === "function") {
                  this._restoringTab = true;
                  try { studio.restoreTabState(cached.snapshot); } finally { this._restoringTab = false; }
                  restoredTab = this.registerLoadedDocumentAsTab(st.module, {
                    bound: st.bound || {},
                    title: st.title || cached.title || "未命名文档",
                    format: st.format || cached.format || "",
                    activate: false,
                    recentId: st.recentId,
                    templateId: st.templateId || ""
                  });
                }
              }
            } catch (_) {}
          }

          // 3d. Fallback to template
          if (!restoredTab && st.templateId) {
            const tpl = DESIGNER_TEMPLATES.find(x => x.id === st.templateId);
            const studio = tpl ? this.getStudio(tpl.module) : null;
            if (tpl && studio && typeof studio.loadTemplatePayload === "function") {
              this._restoringTab = true;
              try { studio.loadTemplatePayload(tpl.payload); } finally { this._restoringTab = false; }
              restoredTab = this.registerLoadedDocumentAsTab(tpl.module, {
                bound: { format: st.format || "" },
                title: st.title || tpl.title,
                format: st.format || "",
                activate: false,
                recentId: st.recentId || "",
                templateId: tpl.id
              });
            }
          }

          if (restoredTab) {
            restoredTab.pinned = !!st.pinned;
            restoredTab.dirty = !!st.dirty;
            if (restoredTab.bound) restoredTab.bound.dirty = !!st.dirty;
            restoredTab.userEdited = !!st.userEdited;
            restoredTab.zoomPct = st.zoomPct || 100;
            if (st.recentId) restoredTab.recentId = st.recentId;
            if (st.templateId) restoredTab.templateId = st.templateId;
            if (st.id) idMap.set(st.id, restoredTab.id);
            restoredTabCount++;
          }
        }

        const targetActiveId = (savedState?.activeTabId && idMap.get(savedState.activeTabId)) || "";
        if (savedState?.activeModule && savedState.activeModule !== "templates" && targetActiveId) {
          this.activateTab(targetActiveId);
        } else if (savedState?.activeModule && savedState.activeModule !== "templates" && this.tabs.length > 0) {
          this.activateTab(this.tabs[this.tabs.length - 1].id);
        } else {
          this.activeTabId = null;
          this.applyStudioView("templates");
          this.renderTabBar();
          this.renderHomeRecentHub();
        }
        } finally {
          window.__airSilenceToasts = false;
        }
      }

      // 4. One-shot post-update confirmation toast
      const notice = savedState?.postUpdateNotice;
      if (notice && (notice.toVersion || notice.fromVersion)) {
        const curVer = window.__airNativeDesktop?.version || notice.toVersion || "";
        const msgParts = [];
        if (restoredTabCount > 0) msgParts.push(`${restoredTabCount} 个打开页签`);
        if (mergedRecent.length > 0) msgParts.push(`${mergedRecent.length} 条历史记录`);
        const suffix = msgParts.length > 0 ? `，已完整恢复 ${msgParts.join("与 ")}` : "，历史记录完整保留";
        showToast(`已无感升级至 v${curVer}${suffix}`);
        if (window.__airNativeDesktop?.workspaceApi) {
          fetch("/api/workspace-state/clear-notice", { method: "POST" }).catch(() => {});
        }
        try {
          const cleanCopy = { ...savedState };
          delete cleanCopy.postUpdateNotice;
          localStorage.setItem(WORKSPACE_STATE_KEY, JSON.stringify(cleanCopy));
        } catch (_) {}
      }
    } finally {
      this._restoringWorkspace = false;
      this.renderTabBar();
      this.renderHomeRecentHub();
      this.syncNavHistoryButtons();
    }
  },

  async removeRecentFile(id, path = "") {
    const list = this.getRecentFiles().filter(x => x.id !== id && (!path || x.path !== path));
    this._saveRecentFilesList(list);
    if (id) RecentFileStore.remove(id).catch(() => {});
    if (window.__airNativeDesktop && path) {
      fetch("/api/native-recent/remove", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ path })
      }).catch(() => {});
    }
    this.renderRecentFilesMenu();
    this.renderHomeRecentHub();
    this.scheduleWorkspaceSave();
  },

  async clearRecentFiles() {
    this._saveRecentFilesList([]);
    RecentFileStore.clear().catch(() => {});
    if (window.__airNativeDesktop) {
      fetch("/api/native-recent/remove", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ clearAll: true })
      }).catch(() => {});
    }
    this.renderRecentFilesMenu();
    this.renderHomeRecentHub();
    this.scheduleWorkspaceSave();
    showToast("已清空最近打开记录");
  },

  renderHomeRecentHub() {
    const grid = document.getElementById("home-recent-grid");
    const countEl = document.getElementById("home-recent-count");
    const clearBtn = document.getElementById("btn-clear-recent");
    if (!grid) return;

    const all = this.getRecentFiles();
    if (countEl) countEl.textContent = String(all.length);
    if (clearBtn) clearBtn.style.display = all.length > 0 ? "inline-flex" : "none";

    const filtered = all.filter(item => {
      if (this.recentFilter === "open") return Boolean(this.findOpenTabForRecent(item));
      if (this.recentFilter === "file") return Boolean(item.path || item.source === "disk" || item.source === "file");
      return true;
    });

    if (filtered.length === 0) {
      const msg = all.length === 0
        ? "暂无最近打开记录 — 打开本地文件或从下方模板新建后，会自动收录在这里以便一键直达"
        : (this.recentFilter === "open" ? "当前没有正在打开的文档页签" : "暂无本地文件打开记录");
      grid.innerHTML = `
        <div class="home-recent-empty">
          <span>${escapeXml(msg)}</span>
          <button type="button" class="btn btn-sm" id="home-empty-open-btn">打开本地文件</button>
        </div>
      `;
      grid.querySelector("#home-empty-open-btn")?.addEventListener("click", () => this.triggerOpenFile());
      return;
    }

    grid.innerHTML = filtered.slice(0, 12).map(item => {
      const vis = this.getTabVisualMeta({ module: item.module, format: item.format });
      const openTab = this.findOpenTabForRecent(item);
      const displayTitle = item.filename || item.title || "未命名文档";
      const subLabel = item.path
        ? item.path
        : (openTab ? "当前页签打开中 · 点击直达" : (item.hasCached ? "本地已缓存 · 点击一键打开" : (item.templateId ? "精选模板页面 · 点击重新打开" : "最近访问记录")));
      const relTime = formatRelativeTimeZh(item.openedAt);
      return `
        <div class="home-recent-card ${openTab ? "is-open" : ""}" role="button" tabindex="0" data-home-recent-id="${escapeXml(item.id)}" title="${escapeXml(item.path || displayTitle)}">
          <span class="home-recent-icon ${vis.kind}" aria-hidden="true">${vis.icon}</span>
          <div class="home-recent-body">
            <div class="home-recent-top">
              <span class="home-recent-title">${escapeXml(displayTitle)}</span>
              ${openTab ? `<span class="home-recent-live">打开中</span>` : `<span class="home-recent-badge">${escapeXml(vis.badge)}</span>`}
            </div>
            <div class="home-recent-meta">
              <span class="home-recent-path">${escapeXml(subLabel)}</span>
              ${relTime ? `<span class="home-recent-time">${escapeXml(relTime)}</span>` : ""}
            </div>
          </div>
          <button type="button" class="home-recent-remove" data-remove-recent="${escapeXml(item.id)}" title="从最近记录中移除" aria-label="移除">×</button>
        </div>
      `;
    }).join("");

    grid.querySelectorAll("[data-home-recent-id]").forEach(card => {
      const openEntry = () => {
        const id = card.getAttribute("data-home-recent-id");
        const entry = all.find(x => x.id === id);
        if (entry) this.openRecentFile(entry);
      };
      card.addEventListener("click", (e) => {
        const rem = e.target.closest?.("[data-remove-recent]");
        if (rem) {
          e.stopPropagation();
          const rid = rem.getAttribute("data-remove-recent");
          const entry = all.find(x => x.id === rid);
          this.removeRecentFile(rid, entry?.path || "");
          return;
        }
        openEntry();
      });
      card.addEventListener("keydown", (e) => {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          openEntry();
        }
      });
    });
  },

  renderRecentFilesMenu() {
    const host = document.getElementById("recent-files-list");
    if (!host) return;
    const list = this.getRecentFiles().slice(0, 8);
    if (list.length === 0) {
      host.innerHTML = `<div style="padding:5px 8px;font-size:11.5px;color:var(--ink-tertiary);">暂无最近打开记录</div>`;
      return;
    }
    host.innerHTML = list.map((item, idx) => `
      <button type="button" class="recent-file-item" data-recent-idx="${idx}" title="${escapeXml(item.path || item.filename)}">
        <span class="recent-file-name">${escapeXml(item.filename || item.title)}</span>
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
    if (!entry) return;

    // 1. If already open in a live tab, jump straight to it immediately!
    const liveTab = this.findOpenTabForRecent(entry);
    if (liveTab) {
      this.activateTab(liveTab.id, { pulse: true });
      return;
    }

    // 2. Native desktop disk path (persisted across restarts in ~/.airoffice/recent_paths.json!)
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

    // 3. Cached binary file or document snapshot in IndexedDB (1-click direct reopen without picker!)
    if (entry.id) {
      const cached = await RecentFileStore.get(entry.id);
      if (cached?.kind === "file" && cached.buffer) {
        const file = new File([cached.buffer], entry.filename || cached.filename || "document");
        await this.routeImportedFile(file, { fullPath: entry.path || "", recentId: entry.id, skipCacheWrite: true });
        return;
      }
      if (cached?.kind === "snapshot" && cached.snapshot) {
        const studio = this.getStudio(entry.module);
        if (studio && typeof studio.restoreTabState === "function") {
          this.captureActiveTabState();
          this._restoringTab = true;
          try {
            studio.restoreTabState(cached.snapshot);
          } finally {
            this._restoringTab = false;
          }
          const tab = this.registerLoadedDocumentAsTab(entry.module, {
            bound: { filename: entry.filename || "", format: entry.format || "" },
            title: entry.title || entry.filename || studio.state?.title || "未命名文档",
            format: entry.format || "",
            recentId: entry.id
          });
          if (tab) {
            this.recordRecentFile({
              filename: entry.filename || tab.title,
              title: tab.title,
              module: entry.module,
              format: tab.format,
              source: entry.source || "blank",
              templateId: entry.templateId || "",
              tabId: tab.id
            });
            showToast(`已直接恢复「${tab.title}」`);
          }
          return;
        }
      }
    }

    // 4. Template fallback
    if (entry.templateId) {
      const tpl = DESIGNER_TEMPLATES.find(x => x.id === entry.templateId);
      if (tpl) {
        this.openTemplateById(tpl.id);
        return;
      }
    }

    // 5. Fallback when file was moved/deleted or exceeded cache size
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
      const activeTab = this.getActiveTab();
      if (activeTab && activeTab.module === mod) {
        activeTab.bound = { ...this._boundFiles[mod] };
        activeTab.dirty = false;
        activeTab.userEdited = false;
        if (customBaseName) activeTab.title = customBaseName;
        if (chosenFmt) activeTab.format = chosenFmt;
        this.renderTabBar();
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
      this.restoreWorkspaceState();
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
          this.restoreWorkspaceState();
        } else {
          window.__airNativeDesktop = null;
          this.initStandaloneVersionChecker();
          this.restoreWorkspaceState();
        }
      })
      .catch(() => {
        window.__airNativeDesktop = null;
        this.initStandaloneVersionChecker();
        this.restoreWorkspaceState();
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
      || "1.9.0");
    const verMatch = rawText.match(/(\d+\.\d+\.\d+)/);
    const localVer = verMatch ? verMatch[1] : "1.9.0";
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
        btn.textContent = `v${st.localVersion || "1.9.0"}`;
        btn.style.background = "";
        btn.style.borderColor = "";
        btn.style.color = "";
        btn.style.fontWeight = "";
      }
    }
    const brandBtn = document.getElementById("btn-brand-menu");
    const brandVer = document.getElementById("brand-menu-ver");
    const brandUpdItem = document.getElementById("btn-brand-update");
    const brandUpdPill = document.getElementById("brand-update-pill");
    if (brandVer) brandVer.textContent = `v${st.localVersion || "1.9.0"}`;
    if (brandBtn) brandBtn.classList.toggle("has-update", !!(st.hasUpdate && st.latestManifest));
    if (brandUpdItem) brandUpdItem.classList.toggle("has-update", !!(st.hasUpdate && st.latestManifest));
    if (brandUpdPill) {
      brandUpdPill.textContent = (st.hasUpdate && st.latestManifest) ? `✦ v${st.latestManifest.version}` : "已最新";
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
      const prevReady = st?.downloadState === "ready";
      const prevQuit = Boolean(st?.applyOnQuit);
      const refreshTask = window.__airNativeDesktop
        ? fetch("/api/update/check", { method: "POST" }).then(r => (r.ok ? r.json() : null)).catch(() => null)
        : this.fetchStandaloneUpdateStatus().catch(() => null);
      refreshTask.then(fresh => {
        if (!fresh) return;
        this._lastUpdateStatus = fresh;
        this.handleUpdateStatus(fresh, { proactive: false });
        const modal = document.getElementById("universal-modal");
        const isUpdateModalOpen = modal?.classList.contains("open") && modal?.querySelector(".modal-update, .upd-hero");
        const changed = Boolean(fresh.hasUpdate) !== prevHas
          || this.getUpdateIdentityKey(fresh) !== prevKey
          || (fresh.downloadState === "ready") !== prevReady
          || Boolean(fresh.applyOnQuit) !== prevQuit;
        if (isUpdateModalOpen && changed) {
          this.openCloudUpdateModal({ autoTriggered: false, prefetchedStatus: fresh, _skipBgRefresh: true });
        }
      });
    }

    const localVer = st?.localVersion || "1.9.0";
    const mf = st?.latestManifest || null;
    const remoteVer = mf?.version || localVer;
    const hasUpdate = !!st?.hasUpdate && !!mf;
    const updateKey = this.getUpdateIdentityKey(st);
    const recKey = st?.recommendedKey || "";
    const pkg = (recKey && mf?.packages?.[recKey]) ? mf.packages[recKey] : null;
    const sizeText = pkg?.sizeBytes ? formatBytesHuman(pkg.sizeBytes) : "";
    const isReady = st?.downloadState === "ready";
    const applyOnQuit = !!st?.applyOnQuit;
    const canSilentSwap = st?.canSilentSwap !== false;
    const isDesktop = !!window.__airNativeDesktop;

    const rawNotes = String(mf?.notes || "").trim();
    const notesLines = rawNotes
      ? rawNotes.split(/\r?\n|；|;/).map(s => s.trim()).filter(Boolean)
      : ["包含性能优化、功能增强与稳定性修复。"];
    const notesHtml = notesLines.map(line => `<div style="margin:2px 0;">• ${escapeXml(line.replace(/^[•\-*]\s*/, ""))}</div>`).join("");

    const updSubtitle = isReady && applyOnQuit
      ? "新版已后台预下载就绪 · 退出时自动无感替换，完整保留所有打开记录与当前页签"
      : isReady
        ? "新版已后台预下载就绪 · 立即重启秒级升级，完整保留所有打开记录与当前页签"
        : "无感升级 · 完整保留所有打开记录、页签与草稿，旧包自动清理零残留";

    const heroHtml = hasUpdate
      ? `
        <div class="upd-hero has-update">
          <div>
            <div style="font-size:13.5px;font-weight:600;color:var(--ink-primary);">${isReady ? "新版本已就绪" : "发现新版本可用"}</div>
            <div style="font-size:11.5px;color:var(--ink-tertiary);margin-top:2px;">${updSubtitle}</div>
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
        ${sizeText ? `<div class="upd-meta-row"><span>适配安装包：${escapeXml(pkg?.name || recKey)}</span><span>${escapeXml(sizeText)} · ${isReady ? "已完成校验" : "SHA-256 校验"}</span></div>` : ""}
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
              <span id="upd-progress-row">正在保存当前记录并准备更新...</span>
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
              ${isDesktop && hasUpdate && canSilentSwap
                ? `<button type="button" class="btn btn-sm" id="btn-upd-on-quit">${applyOnQuit ? "✓ 退出时自动升级" : "退出时自动升级"}</button>`
                : ""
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
        body.querySelector("#btn-upd-on-quit")?.addEventListener("click", async () => {
          try {
            await this.flushWorkspaceState();
            const r = await fetch("/api/update/defer-on-quit", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ enabled: true })
            });
            if (r.ok) {
              const updated = await r.json().catch(() => null);
              if (updated) this._lastUpdateStatus = updated;
              showToast(`已设为退出时静默自动升级至 v${remoteVer}，打开记录与页签将完整保留`);
            } else {
              showToast("已开启退出时自动升级");
            }
          } catch (_) {
            showToast("设置退出时自动升级失败，请稍后重试", "!");
          }
          close();
        });
        body.querySelector("#btn-upd-skip")?.addEventListener("click", () => {
          if (updateKey) {
            try { localStorage.setItem(SKIPPED_UPDATE_KEY, updateKey); } catch (_) {}
          }
          if (window.__airNativeDesktop?.workspaceApi) {
            fetch("/api/update/defer-on-quit", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ enabled: false })
            }).catch(() => {});
          }
          showToast(`已忽略 v${remoteVer} 弹窗提醒，随时可在左上角菜单手动更新`);
          close();
        });
        body.querySelector("#btn-run-seamless-upd")?.addEventListener("click", async (ev) => {
          const runBtn = ev.currentTarget;
          runBtn.disabled = true;
          runBtn.textContent = isReady ? "正在无感重启..." : "下载校验中...";
          const progWrap = body.querySelector("#upd-prog-wrap");
          const progText = body.querySelector("#upd-progress-row");
          const progPct = body.querySelector("#upd-progress-pct");
          const progFill = body.querySelector("#upd-prog-fill");
          progWrap?.classList.add("visible");
          if (progText) progText.textContent = "正在安全持久化所有打开记录与页签...";

          // Always flush current workspace state & opened records to ~/.airoffice/workspace_state.json BEFORE swapping!
          await this.flushWorkspaceState({ pendingUpdateTo: remoteVer });

          const poll = setInterval(async () => {
            try {
              const sr = await fetch("/api/update/status");
              const s = await sr.json();
              const pct = Math.max(0, Math.min(100, Number(s?.progressPct || 0)));
              if (progFill) progFill.style.width = `${pct}%`;
              if (progPct) progPct.textContent = `${pct}%`;
              if (progText) {
                progText.textContent = pct >= 100 ? "SHA-256 校验通过，正在无感替换并保留记录..." : "正在下载安装包并校验签名...";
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
              if (progText) progText.textContent = res.message || "更新已就绪，正在自动重启并恢复页签...";
              showToast(res.message || "更新已启动，重启后自动恢复所有记录");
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

  async handleNativeOpenResponse(resp, { silentToast = false, activate = true, skipRecentRecord = false } = {}) {
    const status = resp.headers.get("X-AirOffice-Status") || "";
    if (status === "canceled" || resp.status === 204) return false;
    if (!resp.ok || status === "error") {
      const errMsg = await resp.text().catch(() => `HTTP ${resp.status}`);
      if (!silentToast) showToast(`打开本地文件失败：${errMsg || "未知读取错误"}`, "!");
      return false;
    }
    const rawName = resp.headers.get("X-AirOffice-Filename") || "document.txt";
    const rawPath = resp.headers.get("X-AirOffice-Path") || "";
    let filename = rawName;
    let fullPath = rawPath;
    try { filename = decodeURIComponent(rawName); } catch (_) {}
    try { fullPath = decodeURIComponent(rawPath); } catch (_) {}

    const existing = this.findTabByPath(fullPath);
    if (existing) {
      if (activate) this.activateTab(existing.id, { pulse: true });
      if (!silentToast) showToast(`已切换到已打开的页签：${existing.title}`);
      return existing;
    }

    try {
      if (status === "bigsheet") {
        const meta = await resp.json();
        this.captureActiveTabState();
        await ExcelStudio.loadRemoteBigSheet(meta);
        const bound = { path: fullPath, filename: meta.filename || filename, format: meta.kind || "csv" };
        const tab = this.registerLoadedDocumentAsTab("excel", { bound, title: ExcelStudio.state.title, format: bound.format, activate });
        if (!skipRecentRecord) {
          this.recordRecentFile({ filename: bound.filename, path: fullPath, module: "excel", format: bound.format, tabId: tab?.id || "" });
        }
        return tab || true;
      }
      if (status === "bigtext") {
        const meta = await resp.json();
        this.captureActiveTabState();
        await WordStudio.loadRemoteBigText(meta);
        const p = fullPath || meta.filePath || "";
        const bound = { path: p, filename: meta.filename || filename, format: meta.kind || "txt" };
        const tab = this.registerLoadedDocumentAsTab("word", { bound, title: WordStudio.state.title, format: bound.format, activate });
        if (!skipRecentRecord) {
          this.recordRecentFile({ filename: bound.filename, path: p, module: "word", format: bound.format, tabId: tab?.id || "" });
        }
        return tab || true;
      }
      const buf = await resp.arrayBuffer();
      const file = new File([buf], filename);
      return await this.routeImportedFile(file, { fullPath, silentToast, activate, skipRecentRecord });
    } catch (err) {
      if (!silentToast) showToast(`读取或解析本地文件失败：${err.message}`, "!");
      return false;
    }
  },

  async openViaNativeDialog() {
    // Prefer multi-file native dialog (/api/native-open-multi) so users can open multiple files into tabs at once!
    try {
      const multiResp = await fetch("/api/native-open-multi", { method: "POST" });
      if (multiResp.ok) {
        const data = await multiResp.json();
        if (data?.canceled) return;
        const paths = Array.isArray(data?.paths) ? data.paths.filter(Boolean) : [];
        if (paths.length > 0) {
          let opened = 0;
          for (const p of paths) {
            const existing = this.findTabByPath(p);
            if (existing) {
              this.activateTab(existing.id, { pulse: true });
              opened++;
              continue;
            }
            const r = await fetch("/api/native-open-path", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ path: p })
            });
            const ok = await this.handleNativeOpenResponse(r, { silentToast: paths.length > 1 });
            if (ok) opened++;
          }
          if (paths.length > 1 && opened > 0) {
            showToast(`已同时在 ${opened} 个独立页签中打开文件`);
          }
          return;
        }
      }
    } catch (_) {}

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
        this.closeTabContextMenu();
        dd.classList.toggle("open", willOpen);
        if (willOpen) {
          if (ddId === "dd-tab-list") {
            const search = document.getElementById("tab-overview-search");
            if (search) search.value = "";
            this.renderTabOverview("");
            setTimeout(() => search?.focus(), 20);
          }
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
        if (e.target.closest("button") && !e.target.closest("select, input") && !e.target.closest("[data-overview-close]")) {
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
        const activeTab = this.getActiveTab();
        if (activeTab && activeTab.module === this.activeModule) {
          activeTab.title = val;
          this.syncActiveTabVisualInPlace();
        }
        if (this.activeModule !== "templates") this.setDirty(this.activeModule, true);
      };
    }

    const themeSel = document.getElementById("theme-switcher-select");
    if (themeSel) {
      themeSel.onchange = () => {
        document.documentElement.setAttribute("data-theme", themeSel.value);
        this.scheduleWorkspaceSave();
        showToast(`已切换主题：${themeSel.options[themeSel.selectedIndex].text}`);
      };
    }

    document.getElementById("btn-zen-mode")?.addEventListener("click", () => {
      const shell = document.getElementById("app-shell");
      const isZen = shell.classList.toggle("zen-mode");
      showToast(isZen ? "专注模式已开启 (Esc 退出)" : "已退出专注模式");
    });

    // Intuitive Open / Save / Save As header bindings (multi-file enabled)
    const fileInput = document.getElementById("global-file-input");
    document.getElementById("btn-open-file")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("btn-menu-open")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("btn-save-file")?.addEventListener("click", () => this.saveCurrentDocument({ saveAs: false }));
    document.getElementById("btn-menu-save")?.addEventListener("click", () => this.saveCurrentDocument({ saveAs: false }));
    document.getElementById("btn-save-as")?.addEventListener("click", () => this.openSaveAsModal());

    if (fileInput) {
      fileInput.onchange = async (e) => {
        const files = e.target.files ? Array.from(e.target.files) : [];
        fileInput.value = "";
        if (files.length > 0) await this.openFilesBatch(files);
      };
    }

    // Full-window multi-file drag & drop visual feedback overlay
    const dropOverlay = document.getElementById("global-drop-overlay");
    let dragDepth = 0;
    document.addEventListener("dragenter", (e) => {
      if (this._dragTabId || !e.dataTransfer?.types?.includes("Files")) return;
      e.preventDefault();
      dragDepth++;
      dropOverlay?.classList.add("open");
    });
    document.addEventListener("dragover", (e) => {
      if (!this._dragTabId && e.dataTransfer?.types?.includes("Files")) e.preventDefault();
    });
    document.addEventListener("dragleave", () => {
      if (dragDepth > 0) dragDepth--;
      if (dragDepth === 0) dropOverlay?.classList.remove("open");
    });
    document.addEventListener("drop", async (e) => {
      dragDepth = 0;
      dropOverlay?.classList.remove("open");
      if (!this._dragTabId && e.dataTransfer?.files?.length) {
        e.preventDefault();
        await this.openFilesBatch(e.dataTransfer.files);
      }
    });

    document.getElementById("btn-nav-back")?.addEventListener("click", () => this.navigateBack());
    document.getElementById("btn-nav-forward")?.addEventListener("click", () => this.navigateForward());
    document.getElementById("tab-btn-home")?.addEventListener("click", () => this.switchModule("templates"));
    document.getElementById("home-btn-open-file")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("btn-clear-recent")?.addEventListener("click", () => this.clearRecentFiles());
    document.querySelectorAll("[data-recent-filter]").forEach(chip => {
      chip.addEventListener("click", () => {
        this.recentFilter = chip.getAttribute("data-recent-filter") || "all";
        document.querySelectorAll("[data-recent-filter]").forEach(c => c.classList.toggle("active", c === chip));
        this.renderHomeRecentHub();
      });
    });

    document.getElementById("btn-painpoints-hub")?.addEventListener("click", () => this.openPainPointsHub());
    document.getElementById("btn-time-machine")?.addEventListener("click", () => this.openTimeMachineModal());
    document.getElementById("btn-cloud-update")?.addEventListener("click", () => this.openCloudUpdateModal());
    document.getElementById("btn-menu-update")?.addEventListener("click", () => this.openCloudUpdateModal());
    document.getElementById("btn-brand-update")?.addEventListener("click", () => this.openCloudUpdateModal());
    document.getElementById("btn-brand-about")?.addEventListener("click", () => this.openCloudUpdateModal());
    document.getElementById("btn-brand-home")?.addEventListener("click", () => this.switchModule("templates"));
    document.getElementById("btn-brand-open")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("btn-brand-save")?.addEventListener("click", () => document.getElementById("btn-save-file")?.click());
    document.getElementById("btn-brand-save-as")?.addEventListener("click", () => this.openSaveAsModal());
    document.getElementById("btn-brand-cmd")?.addEventListener("click", () => this.openCommandPalette());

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
      } else if ((e.metaKey || e.ctrlKey) && !e.shiftKey && key === "0") {
        e.preventDefault();
        this.switchModule("templates");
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
      } else if ((e.metaKey || e.ctrlKey) && e.shiftKey && key === "t") {
        e.preventDefault();
        this.reopenClosedTab();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && e.key === "ArrowLeft") {
        e.preventDefault();
        this.navigateBack();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && e.key === "ArrowRight") {
        e.preventDefault();
        this.navigateForward();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && key === "w") {
        if (this.activeTabId) {
          e.preventDefault();
          this.closeTab(this.activeTabId);
        }
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && (key === "[" || key === "]")) {
        if (this.tabs.length > 1) {
          e.preventDefault();
          const curIdx = this.tabs.findIndex(t => t.id === this.activeTabId);
          const delta = key === "]" ? 1 : -1;
          const nextIdx = curIdx === -1 ? 0 : (curIdx + delta + this.tabs.length) % this.tabs.length;
          this.activateTab(this.tabs[nextIdx].id);
        }
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && key >= "1" && key <= "9") {
        if (this.tabs.length > 0) {
          e.preventDefault();
          const n = Number(key);
          const idx = n === 9 ? this.tabs.length - 1 : Math.min(this.tabs.length - 1, n - 1);
          if (this.tabs[idx]) this.activateTab(this.tabs[idx].id);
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
        this.closeTabContextMenu();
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
    const activeTab = this.getActiveTab();
    if (activeTab) activeTab.zoomPct = next;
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

  applyStudioView(mod) {
    if (!MODULE_META[mod]) return;
    this.closeAllDropdowns();
    this.closeTabContextMenu();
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
        const recCnt = this.getRecentFiles().length;
        document.getElementById("status-metric-primary").textContent = recCnt > 0
          ? `${recCnt} 条最近记录 · ${DESIGNER_TEMPLATES.length} 套模板`
          : `${DESIGNER_TEMPLATES.length} 套模板`;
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

  switchModule(mod) {
    if (!MODULE_META[mod]) return;
    if (mod === "templates") {
      this.captureActiveTabState();
      this.activeTabId = null;
      this.applyStudioView("templates");
      this.pushNavHistory({ kind: "home" });
      this.renderTabBar();
      this.renderHomeRecentHub();
      this.scheduleWorkspaceSave();
      return;
    }

    // Activate most recently used open tab of this studio, or wrap starter doc as a new tab
    const candidates = this.tabs
      .filter(t => t.module === mod)
      .sort((a, b) => (b.lastActiveAt || 0) - (a.lastActiveAt || 0));
    if (candidates.length > 0) {
      this.activateTab(candidates[0].id);
      return;
    }

    this.captureActiveTabState();
    const tab = this.registerLoadedDocumentAsTab(mod, { bound: this._boundFiles[mod] || {} });
    if (tab) {
      this.recordRecentFile({
        filename: tab.bound?.filename || tab.title,
        title: tab.title,
        path: tab.bound?.path || "",
        module: mod,
        format: tab.format,
        source: tab.bound?.path ? "disk" : "blank",
        tabId: tab.id,
        snapshot: tab.snapshot
      });
    }
  },

  createBlankDocument(mod) {
    this.captureActiveTabState();
    let tab = null;
    if (mod === "sql") {
      WordStudio.loadStructuredDocument({
        title: "query.sql",
        kind: "sql",
        rawText: DEFAULT_SQL_STARTER
      });
      tab = this.registerLoadedDocumentAsTab("word", {
        bound: { filename: "query.sql", format: "sql" },
        title: "query.sql",
        format: "sql"
      });
      showToast("已新建 SQL 工作台页签");
    } else if (mod === "word") {
      WordStudio.loadTemplatePayload({
        title: "未命名文档",
        html: `<h1>无标题</h1><p></p>`
      });
      tab = this.registerLoadedDocumentAsTab("word", { bound: { format: "docx" }, title: "未命名文档", format: "docx" });
    } else if (mod === "excel") {
      ExcelStudio.loadTemplatePayload({
        title: "未命名表格",
        showChart: false,
        sheets: [{ name: "Sheet1", cells: { "0,0": { raw: "项目", bold: true }, "0,1": { raw: "数值", bold: true } } }]
      });
      tab = this.registerLoadedDocumentAsTab("excel", { bound: { format: "xlsx" }, title: "未命名表格", format: "xlsx" });
    } else if (mod === "ppt") {
      PptStudio.loadTemplatePayload({
        title: "未命名演示",
        themeKey: "obsidianGold",
        slides: [{ id: "blank_s1", bg: "#151412", notes: "", elements: [] }]
      });
      tab = this.registerLoadedDocumentAsTab("ppt", { bound: { format: "pptx" }, title: "未命名演示", format: "pptx" });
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
      tab = this.registerLoadedDocumentAsTab("pdf", { bound: { format: "pdf" }, title: "未命名 PDF", format: "pdf" });
    }
    if (tab) {
      this.recordRecentFile({
        filename: tab.bound?.filename || tab.title,
        title: tab.title,
        module: tab.module,
        format: tab.format,
        source: "blank",
        tabId: tab.id,
        snapshot: tab.snapshot
      });
    }
  },

  openTemplateById(tplId) {
    const tpl = DESIGNER_TEMPLATES.find(x => x.id === tplId);
    if (!tpl) return;
    this.captureActiveTabState();
    if (tpl.module === "word") WordStudio.loadTemplatePayload(tpl.payload);
    else if (tpl.module === "excel") ExcelStudio.loadTemplatePayload(tpl.payload);
    else if (tpl.module === "ppt") PptStudio.loadTemplatePayload(tpl.payload);
    else if (tpl.module === "pdf") PdfStudio.loadTemplatePayload(tpl.payload);
    const title = tpl.payload?.title || tpl.title;
    const tab = this.registerLoadedDocumentAsTab(tpl.module, { title, templateId: tpl.id });
    if (tab) {
      this.recordRecentFile({
        filename: title,
        title,
        module: tpl.module,
        format: tab.format,
        source: "template",
        templateId: tpl.id,
        tabId: tab.id,
        snapshot: tab.snapshot
      });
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
      card.onclick = () => this.openTemplateById(card.getAttribute("data-tpl-id"));
    });
  },

  async routeImportedFile(file, opts = {}) {
    try {
      const shouldActivate = opts.activate !== false;
      const fullPath = opts.fullPath || "";
      const existing = this.findTabByPath(fullPath);
      if (existing) {
        if (shouldActivate) this.activateTab(existing.id, { pulse: true });
        if (!opts.silentToast) showToast(`已切换到已打开的页签：${existing.title}`);
        return existing;
      }

      const detected = await detectAdaptiveFileType(file);
      this.captureActiveTabState();
      const targetMod = ["excel", "ppt", "pdf"].includes(detected.module) ? detected.module : "word";

      if (targetMod === "excel") {
        await ExcelStudio.importFile(file, detected);
      } else if (targetMod === "ppt") {
        await PptStudio.importFile(file, detected);
      } else if (targetMod === "pdf") {
        await PdfStudio.importFile(file, detected);
      } else {
        await WordStudio.importFile(file, detected);
      }

      const bound = { path: fullPath, filename: file.name, format: detected.kind };
      const studio = this.getStudio(targetMod);
      const tab = this.registerLoadedDocumentAsTab(targetMod, {
        bound,
        title: studio?.state?.title || file.name,
        format: detected.kind,
        activate: shouldActivate,
        recentId: opts.recentId || ""
      });
      if (!opts.skipRecentRecord) {
        const rec = this.recordRecentFile({
          filename: file.name,
          title: tab?.title || file.name,
          path: fullPath,
          module: targetMod,
          format: detected.kind,
          source: fullPath ? "disk" : "file",
          tabId: tab?.id || "",
          fileBuffer: (!opts.skipCacheWrite && detected?.buffer && detected.buffer.byteLength <= 12 * 1024 * 1024) ? detected.buffer : null
        });
        // Background-cache text/other <=12MB files into IndexedDB without adding latency to render path
        if (!opts.skipCacheWrite && rec && !(detected?.buffer) && typeof file?.size === "number" && file.size > 0 && file.size <= 12 * 1024 * 1024 && typeof file.arrayBuffer === "function") {
          file.arrayBuffer().then(buf => {
            if (buf && buf.byteLength > 0) {
              RecentFileStore.save(rec.id, {
                kind: "file",
                filename: file.name,
                title: tab?.title || file.name,
                module: targetMod,
                format: detected.kind,
                buffer: buf
              }).then(ok => {
                if (ok) {
                  const list = this.getRecentFiles();
                  const hit = list.find(x => x.id === rec.id);
                  if (hit && !hit.hasCached) {
                    hit.hasCached = true;
                    this._saveRecentFilesList(list);
                  }
                }
              }).catch(() => {});
            }
          }).catch(() => {});
        }
      }
      return tab || true;
    } catch (err) {
      if (!opts.silentToast) showToast(`导入解析提示：${err.message}`, "!");
      return false;
    }
  },

  handleAutosave(mod, title, statePayload) {
    if (this._restoringTab || this._restoringWorkspace) return;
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
      this.scheduleWorkspaceSave();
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
            this.captureActiveTabState();
            if (snap.module === "word") WordStudio.loadTemplatePayload(snap.data);
            else if (snap.module === "excel") ExcelStudio.loadTemplatePayload(snap.data);
            else if (snap.module === "ppt") PptStudio.loadTemplatePayload(snap.data);
            else if (snap.module === "pdf") PdfStudio.loadTemplatePayload(snap.data);
            this.registerLoadedDocumentAsTab(snap.module, { title: snap.title });
            close();
            showToast(`已在新页签中恢复至 ${snap.createdAt}`);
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
    const openTabCmds = this.tabs.map(t => ({
      cat: "页签",
      label: `切换页签：${t.title} (${this.getTabVisualMeta(t).badge})`,
      run: () => this.activateTab(t.id, { pulse: true })
    }));
    const tabActionCmds = [
      { cat: "页签", label: "关闭当前页签 (Alt+W)", run: () => { if (this.activeTabId) this.closeTab(this.activeTabId); } },
      { cat: "页签", label: "恢复刚关闭的页签 (⌘⇧T)", run: () => this.reopenClosedTab() },
      { cat: "页签", label: "固定 / 取消固定当前页签", run: () => { if (this.activeTabId) this.togglePinTab(this.activeTabId); } },
      { cat: "页签", label: "复制当前页签为独立副本", run: () => { if (this.activeTabId) this.duplicateTab(this.activeTabId); } },
      { cat: "页签", label: "关闭其他未固定页签", run: () => this.closeOtherTabs(this.activeTabId) }
    ];
    return [
      ...openTabCmds,
      ...tabActionCmds,
      { cat: "文件", label: "打开本地文件，支持多选 (⌘O)", run: () => this.triggerOpenFile() },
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
      { cat: "文字", label: "段落详细设置（段距 / 缩进 / 行距 / 边框）", run: () => { this.switchModule("word"); WordStudio.openParagraphSetupModal(); } },
      { cat: "文字", label: "一键套用 GB/T 9704 国标公文正文排版", run: () => { this.switchModule("word"); WordStudio.applyStylePreset("gbt9704-body"); } },
      { cat: "文字", label: "插入自定义行列表格", run: () => { this.switchModule("word"); WordStudio.openCustomTableModal(); } },
      { cat: "文字", label: "插入三线表", run: () => { this.switchModule("word"); WordStudio.insertTable(true); } },
      { cat: "文字", label: "插入自动编号脚注 [1]", run: () => { this.switchModule("word"); WordStudio.insertFootnote(); } },
      { cat: "文字", label: "插入特殊符号 / 数学公式符号", run: () => { this.switchModule("word"); WordStudio.openSymbolModal(); } },
      { cat: "文字", label: "开启 / 关闭修订追踪模式 (Track Changes)", run: () => { this.switchModule("word"); WordStudio.toggleTrackChanges(); } },
      { cat: "文字", label: "显示 / 隐藏厘米排版标尺", run: () => { this.switchModule("word"); WordStudio.toggleRuler(); } },
      { cat: "文字", label: "显示 / 隐藏格式标记 ¶", run: () => { this.switchModule("word"); WordStudio.togglePilcrow(); } },
      { cat: "文字", label: "自定义防伪水印", run: () => { this.switchModule("word"); WordStudio.openCustomWatermarkModal(); } },
      { cat: "文字", label: "打印当前文档", run: () => { this.switchModule("word"); window.print(); } },
      { cat: "表格", label: "查找与替换单元格 (⌘F / ⌘H)", run: () => { this.switchModule("excel"); ExcelStudio.openFindBar({ showReplace: true }); } },
      { cat: "表格", label: "插入 Excel 函数库 (fx · 115+ 函数)", run: () => { this.switchModule("excel"); ExcelStudio.openFunctionCatalogModal(); } },
      { cat: "表格", label: "开启 / 关闭列头自动筛选 (AutoFilter)", run: () => { this.switchModule("excel"); ExcelStudio.toggleAutoFilter(); } },
      { cat: "表格", label: "条件格式高亮规则（大于/小于/重复值/高于均值）", run: () => { this.switchModule("excel"); ExcelStudio.openConditionalFormatModal(); } },
      { cat: "表格", label: "数据验证 / 下拉列表", run: () => { this.switchModule("excel"); ExcelStudio.openDataValidationModal(); } },
      { cat: "表格", label: "多列自定义排序", run: () => { this.switchModule("excel"); ExcelStudio.openMultiLevelSortModal(); } },
      { cat: "表格", label: "插入单元格批注", run: () => { this.switchModule("excel"); ExcelStudio.openCellCommentModal(); } },
      { cat: "表格", label: "插入单元格超链接", run: () => { this.switchModule("excel"); ExcelStudio.openCellHyperlinkModal(); } },
      { cat: "表格", label: "切换「显示公式」模式 (Ctrl+`)", run: () => { this.switchModule("excel"); ExcelStudio.toggleShowFormulas(); } },
      { cat: "表格", label: "自定义数字格式代码", run: () => { this.switchModule("excel"); ExcelStudio.openCustomNumFmtModal(); } },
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
