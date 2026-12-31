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
import { Vault, RecentFileStore, showToast, openModal, closeModal } from "./core/vault.js";
import { escapeXml } from "./core/codecs.js";
import { detectAdaptiveFileType } from "./core/formats.js";
import {
  TAB_GROUP_COLORS,
  TAB_PIN_SVG,
  normalizeGroupColor,
  computeTabDisambiguationLabels,
  touchMruTab,
  getTabsInMruOrder,
  normalizeTabOrderWithGroups,
  sortTabsSmart,
  extractTabHoverPreviewData,
  renderSplitPaneContentHtml
} from "./core/tab_manager_helpers.js";

const MODULE_META = {
  templates: { label: "首页", cls: "templates" },
  word:      { label: "文字", cls: "word" },
  md:        { label: "MD", cls: "md" },
  json:      { label: "JSON", cls: "json" },
  excel:     { label: "表格", cls: "excel" },
  ppt:       { label: "演示", cls: "ppt" },
  pdf:       { label: "PDF", cls: "pdf" }
};

const RECENT_FILES_KEY = "airoffice_recent_files_v1";
const WORKSPACE_STATE_KEY = "airoffice_workspace_state_v1";
const SKIPPED_UPDATE_KEY = "airoffice_skipped_update_v1";
const TAB_LAYOUT_KEY = "airoffice_tab_layout_v1";

const DEFAULT_MD_STARTER = `---
title: AirMD 轻氧 Markdown 笔记
author: AirOffice
tags: 创作, 知识库, Markdown
---

# AirMD 独立 Markdown 工作台

> [!TIP]
> 支持 **Typora 风格实时预览**、**Obsidian 提示卡片**、**可点击任务清单**、一键复制富文本与导出独立美观 HTML！

## 今日待办（点击左侧复选框可直接勾选）
- [x] 在左侧边栏一键进入独立 Markdown 创作台
- [ ] 使用顶部快捷栏插入 Callout、表格、代码块或数学公式
- [ ] 点击「聚焦打字机」沉浸写作

## 核心对比表

| 维度 | AirMD 轻氧版 | 传统编辑器 |
| :--- | :--- | :--- |
| 打开速度 | 毫秒级本地启动 | 启动缓慢 |
| 离线隐私 | 100% 本地零上传 | 依赖云端 |
| 导出格式 | MD / HTML / DOCX / PDF | 格式受限 |

\`\`\`javascript
// 代码块高亮展示
const greeting = "Hello, AirOffice AirMD!";
console.log(greeting);
\`\`\`
`;

const DEFAULT_JSON_STARTER = `{
  "service": "AirOffice-Gateway",
  "version": "1.13.4",
  "offline": true,
  "features": [
    { "id": 1, "name": "JSONPath 实时查询", "category": "query", "latencyMs": 0.4 },
    { "id": 2, "name": "JSON 语义对比 Diff", "category": "compare", "latencyMs": 1.2 },
    { "id": 3, "name": "一键转 YAML / XML / TOML", "category": "convert", "latencyMs": 0.8 },
    { "id": 4, "name": "生成 TS / Go / Python 类型", "category": "codegen", "latencyMs": 0.6 }
  ],
  "limits": {
    "maxFileSizeMB": 500,
    "preserveOriginal": true
  }
}`;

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
  if (["xlsx", "xls", "xlsm", "csv", "tsv", "ods"].includes(ext)) return { module: "excel", format: ext || "xlsx" };
  if (["pptx", "ppt", "pptm", "odp"].includes(ext)) return { module: "ppt", format: ext || "pptx" };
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
  tabGroups: [],
  activeTabId: null,
  closedTabs: [],
  mruTabIds: [],
  _tabSeq: 0,
  _groupSeq: 0,
  _loadedTabByModule: { word: null, excel: null, ppt: null, pdf: null },
  _dragTabId: null,
  _contextTabId: null,
  _contextGroupId: null,
  _restoringTab: false,
  tabBarLayout: "horizontal",
  tabVerticalWidth: 232,
  _verticalTabQuery: "",
  _overviewFilter: "all",
  splitTabId: null,
  splitRatio: 46,
  splitSyncScroll: false,
  _splitSheetIdx: null,
  _splitSlideIdx: null,
  _splitSyncLock: false,
  _hoverTimer: null,
  _hoverTabId: null,
  _switcherOpen: false,
  _switcherIdx: 0,
  _switcherItems: [],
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

    try {
      const savedLayout = localStorage.getItem(TAB_LAYOUT_KEY);
      if (savedLayout === "vertical" || savedLayout === "horizontal") {
        this.tabBarLayout = savedLayout;
      }
    } catch (_) {}

    window.__airSyncRailMode = () => this.syncRailVisualForWordMode();

    this.initNativeDesktopBridge();
    this.bindShellControls();
    this.bindTabBarControls();
    this.bindSplitViewControls();
    this.bindTabSwitcherControls();
    this.applyTabBarLayout();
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
    if (["sql", "ddl", "dml", "psql", "mysql"].includes(fmt)) return { kind: "sql", icon: TAB_ICON_SVGS.sql, badge: "SQL" };
    if (["json", "jsonc", "jsonl", "ndjson", "geojson", "yaml", "yml", "xml", "plist", "conf", "cfg", "ini", "toml", "env", "properties", "cnf"].includes(fmt)) {
      return { kind: "code", icon: TAB_ICON_SVGS.code, badge: fmt.toUpperCase() };
    }
    if (fmt === "md" || fmt === "markdown") return { kind: "md", icon: TAB_ICON_SVGS.md, badge: "MD" };
    return { kind: "word", icon: TAB_ICON_SVGS.word, badge: (fmt || "docx").toUpperCase() };
  },

  captureActiveTabState({ passive = false } = {}) {
    const tab = this.getActiveTab();
    if (!tab || this.activeModule === "templates") return;
    const studio = this.getStudio(tab.module);
    if (!studio) return;
    if (typeof studio.captureTabState === "function") {
      tab.snapshot = (passive && tab.module === "word")
        ? studio.captureTabState({ preserveLiveFind: true })
        : studio.captureTabState();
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

  registerLoadedDocumentAsTab(mod, { bound = {}, title = "", format = "", activate = true, insertAfterId = null, recentId = "", templateId = "", groupId = "" } = {}) {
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
    const validGroup = groupId && this.tabGroups.some(g => g.id === groupId) ? groupId : "";
    const tab = {
      id: `tab_${++this._tabSeq}`,
      module: mod,
      title: resolvedTitle,
      format: resolvedFormat,
      pinned: false,
      groupId: validGroup,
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
    this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);

    this._loadedTabByModule[mod] = tab.id;
    this._boundFiles[mod] = { ...boundCopy };

    if (activate) {
      this.activeTabId = tab.id;
      this.mruTabIds = touchMruTab(this.mruTabIds, tab.id, this.tabs.map(t => t.id));
      this.applyStudioView(mod);
      this.setZoom(100);
      this.pushNavHistory({ kind: "tab", tabId: tab.id, title: tab.title });
    } else {
      this.mruTabIds = touchMruTab(this.mruTabIds, this.activeTabId, this.tabs.map(t => t.id));
    }
    this.renderTabBar({ scrollToActive: activate });
    this.renderHomeRecentHub();
    if (this.splitTabId) this.refreshSplitView();
    this.scheduleWorkspaceSave();
    return tab;
  },

  activateTab(tabId, { pulse = false } = {}) {
    const tab = this.tabs.find(t => t.id === tabId);
    if (!tab) return;
    this.hideTabHoverPreview();

    // Auto-expand collapsed group when jumping into one of its tabs
    let expandedGroup = false;
    if (tab.groupId) {
      const grp = this.getTabGroup(tab.groupId);
      if (grp && grp.collapsed) {
        grp.collapsed = false;
        expandedGroup = true;
      }
    }

    if (this.activeTabId === tab.id && this.activeModule === tab.module) {
      if (expandedGroup || pulse) {
        this.renderTabBar({ scrollToActive: true, pulseTabId: pulse ? tab.id : null });
      }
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
    this.mruTabIds = touchMruTab(this.mruTabIds, tab.id, this.tabs.map(t => t.id));
    this.applyStudioView(tab.module);
    this.setZoom(tab.zoomPct || 100);
    this.pushNavHistory({ kind: "tab", tabId: tab.id, title: tab.title });
    this.renderTabBar({ scrollToActive: true, pulseTabId: pulse ? tab.id : null });
    if (this.splitTabId) this.refreshSplitView();
    this.scheduleWorkspaceSave();
  },

  closeTab(tabId, { force = false, silent = false } = {}) {
    const idx = this.tabs.findIndex(t => t.id === tabId);
    if (idx === -1) return;
    const tab = this.tabs[idx];
    this.hideTabHoverPreview();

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
    this.closedTabs.push({ ...tab, pinned: false, groupId: "", closedAt: Date.now() });
    if (this.closedTabs.length > 16) this.closedTabs.shift();

    this.tabs.splice(idx, 1);
    this.mruTabIds = this.mruTabIds.filter(id => id !== tabId);
    if (this._loadedTabByModule[tab.module] === tabId) {
      this._loadedTabByModule[tab.module] = null;
    }
    this.pruneEmptyTabGroups();

    if (this.splitTabId === tabId) {
      const alt = this.tabs.find(t => t.id !== this.activeTabId);
      if (alt) {
        this.splitTabId = alt.id;
        this._splitSheetIdx = null;
        this._splitSlideIdx = null;
      } else {
        this.closeSplitView({ silent: true });
      }
    }

    if (this.activeTabId === tabId) {
      if (this.tabs.length > 0) {
        // Smart MRU-first fallback when switching back, falling back to adjacent tab
        const prevMru = this.mruTabIds.find(id => this.tabs.some(t => t.id === id));
        const nextTab = (prevMru && this.tabs.find(t => t.id === prevMru)) || this.tabs[Math.min(idx, this.tabs.length - 1)];
        this.activeTabId = null;
        this.activateTab(nextTab.id);
      } else {
        this.activeTabId = null;
        this.closeSplitView({ silent: true });
        this.applyStudioView("templates");
        this.pushNavHistory({ kind: "home" });
        this.renderTabBar();
      }
    } else {
      this.renderTabBar();
      if (this.splitTabId) this.refreshSplitView();
    }
    if (!silent) {
      this.renderHomeRecentHub();
      this.syncNavHistoryButtons();
      this.scheduleWorkspaceSave();
    }
  },

  reopenClosedTabAt(closedIdx = -1) {
    if (!this.closedTabs.length) {
      showToast("没有可恢复的已关闭页签", "i");
      return;
    }
    const targetIdx = closedIdx >= 0 && closedIdx < this.closedTabs.length
      ? closedIdx
      : this.closedTabs.length - 1;
    const [picked] = this.closedTabs.splice(targetIdx, 1);
    if (!picked) return;
    this.captureActiveTabState();
    const restored = {
      ...picked,
      id: `tab_${++this._tabSeq}`,
      groupId: "",
      lastActiveAt: Date.now()
    };
    this.tabs.push(restored);
    this.activateTab(restored.id, { pulse: true });
    showToast(`已恢复页签：${restored.title}`);
  },

  reopenClosedTab() {
    this.reopenClosedTabAt(-1);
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
      const hasBig = !!(src.snapshot._bigText || src.snapshot.bigText || (src.snapshot.state?.sheets || []).some(s => s?.isBig));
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
      groupId: src.pinned ? "" : (src.groupId || ""),
      dirty: false,
      userEdited: false,
      zoomPct: src.zoomPct || 100,
      bound: { path: "", filename: "", format: src.format, dirty: false },
      snapshot: clonedSnap,
      lastActiveAt: Date.now()
    };
    const idx = this.tabs.findIndex(t => t.id === src.id);
    this.tabs.splice(idx + 1, 0, dup);
    this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);
    this.activateTab(dup.id, { pulse: true });
    showToast(`已复制页签：${copyTitle}`);
  },

  renameTab(tabId, newTitle) {
    const tab = this.tabs.find(t => t.id === tabId);
    const clean = String(newTitle || "").trim();
    if (!tab || !clean || clean === tab.title) return false;
    tab.title = clean;
    if (tab.snapshot?.state) tab.snapshot.state.title = clean;
    if (this.activeTabId === tab.id) {
      const studio = this.getStudio(tab.module);
      if (studio?.state) studio.state.title = clean;
      const headerInp = document.getElementById("doc-title-input");
      if (headerInp) headerInp.value = clean;
    }
    this.renderTabBar();
    this.renderHomeRecentHub();
    if (this.splitTabId) this.refreshSplitView();
    this.scheduleWorkspaceSave();
    return true;
  },

  startInlineTabRename(tabId) {
    const tab = this.tabs.find(t => t.id === tabId);
    const tabEl = document.querySelector(`.doc-tab[data-tab-id="${tabId}"]`);
    const titleEl = tabEl?.querySelector(".doc-tab-title");
    if (!tab || !titleEl) {
      this.activateTab(tabId);
      const inp = document.getElementById("doc-title-input");
      inp?.focus();
      inp?.select();
      return;
    }
    this.hideTabHoverPreview();
    const prevText = tab.title;
    const input = document.createElement("input");
    input.type = "text";
    input.className = "doc-tab-rename-input";
    input.value = prevText;
    input.setAttribute("aria-label", "重命名页签");
    titleEl.textContent = "";
    titleEl.appendChild(input);
    tabEl.setAttribute("draggable", "false");
    input.focus();
    input.select();

    let done = false;
    const finish = (commit) => {
      if (done) return;
      done = true;
      const val = input.value.trim();
      tabEl.setAttribute("draggable", "true");
      if (commit && val && val !== prevText) {
        this.renameTab(tabId, val);
        showToast(`已重命名页签：${val}`);
      } else {
        this.renderTabBar();
      }
    };
    input.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Enter") { e.preventDefault(); finish(true); }
      else if (e.key === "Escape") { e.preventDefault(); finish(false); }
    });
    input.addEventListener("click", (e) => e.stopPropagation());
    input.addEventListener("blur", () => finish(true));
  },

  togglePinTab(tabId) {
    const tab = this.tabs.find(t => t.id === tabId);
    if (!tab) return;
    tab.pinned = !tab.pinned;
    if (tab.pinned) tab.groupId = "";
    this.pruneEmptyTabGroups();
    this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);
    this.renderTabBar({ scrollToActive: true });
    this.scheduleWorkspaceSave();
    showToast(tab.pinned ? `已固定页签：${tab.title}` : `已取消固定：${tab.title}`);
  },

  /* ---------- Collapsible Color Tab Groups (Chrome / Edge / Brave Pattern) ---------- */
  getTabGroup(groupId) {
    if (!groupId) return null;
    return this.tabGroups.find(g => g.id === groupId) || null;
  },

  pruneEmptyTabGroups() {
    const used = new Set(this.tabs.map(t => t.groupId).filter(Boolean));
    this.tabGroups = this.tabGroups.filter(g => used.has(g.id));
  },

  createTabGroup({ name = "新分组", color = "blue", tabIds = [] } = {}) {
    const cleanName = String(name || "新分组").trim().slice(0, 18) || "新分组";
    const grp = {
      id: `grp_${++this._groupSeq}`,
      name: cleanName,
      color: normalizeGroupColor(color),
      collapsed: false
    };
    this.tabGroups.push(grp);
    for (const id of tabIds) {
      const t = this.tabs.find(x => x.id === id);
      if (t) {
        t.pinned = false;
        t.groupId = grp.id;
      }
    }
    this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);
    this.renderTabBar({ scrollToActive: true });
    this.scheduleWorkspaceSave();
    showToast(`已创建页签分组「${grp.name}」`);
    return grp;
  },

  addTabToGroup(tabId, groupId) {
    const tab = this.tabs.find(t => t.id === tabId);
    if (!tab) return;
    if (!groupId) {
      tab.groupId = "";
      this.pruneEmptyTabGroups();
      this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);
      this.renderTabBar();
      this.scheduleWorkspaceSave();
      showToast(`已将「${tab.title}」移出分组`);
      return;
    }
    const grp = this.getTabGroup(groupId);
    if (!grp) return;
    tab.pinned = false;
    tab.groupId = grp.id;
    grp.collapsed = false;
    this.pruneEmptyTabGroups();
    this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);
    this.renderTabBar({ scrollToActive: true });
    this.scheduleWorkspaceSave();
    showToast(`已加入分组「${grp.name}」`);
  },

  toggleTabGroupCollapsed(groupId) {
    const grp = this.getTabGroup(groupId);
    if (!grp) return;
    grp.collapsed = !grp.collapsed;
    this.hideTabHoverPreview();
    this.renderTabBar();
    this.scheduleWorkspaceSave();
  },

  ungroupTabs(groupId) {
    const grp = this.getTabGroup(groupId);
    if (!grp) return;
    const name = grp.name;
    for (const t of this.tabs) {
      if (t.groupId === groupId) t.groupId = "";
    }
    this.tabGroups = this.tabGroups.filter(g => g.id !== groupId);
    this.renderTabBar();
    this.scheduleWorkspaceSave();
    showToast(`已解散分组「${name}」（保留全部页签）`);
  },

  closeTabGroup(groupId) {
    const grp = this.getTabGroup(groupId);
    if (!grp) return;
    const ids = this.tabs.filter(t => t.groupId === groupId).map(t => t.id);
    this.closeTabsBatch(ids, { label: `分组「${grp.name}」内的 ${ids.length} 个页签` });
  },

  openTabGroupModal({ mode = "create", tabId = null, groupId = null } = {}) {
    const existing = mode === "edit" ? this.getTabGroup(groupId) : null;
    const initName = existing ? existing.name : (this.tabGroups.length === 0 ? "项目文档" : `分组 ${this.tabGroups.length + 1}`);
    let selectedColor = existing ? existing.color : TAB_GROUP_COLORS[this.tabGroups.length % TAB_GROUP_COLORS.length].id;

    openModal({
      title: existing ? "编辑页签分组" : "新建彩色页签分组",
      confirmText: existing ? "保存分组" : "创建并加入",
      bodyHtml: `
        <div class="tab-group-modal-form">
          <label class="tab-group-field">
            <span>分组名称</span>
            <input type="text" id="tab-group-name-input" class="tab-overview-search" maxlength="18" value="${escapeXml(initName)}" placeholder="例如：Q4 财报、合同审阅..." />
          </label>
          <div class="tab-group-field">
            <span>分组色标</span>
            <div class="tab-group-swatches" id="tab-group-swatches">
              ${TAB_GROUP_COLORS.map(c => `
                <button type="button" class="tab-group-swatch ${c.id === selectedColor ? "active" : ""}" data-swatch-color="${c.id}" title="${c.label}" style="--swatch:${c.hex};">
                  <span class="swatch-dot"></span>
                  <span class="swatch-name">${c.label}</span>
                </button>
              `).join("")}
            </div>
          </div>
        </div>
      `,
      onMount: (body) => {
        const nameInp = body.querySelector("#tab-group-name-input");
        setTimeout(() => { nameInp?.focus(); nameInp?.select(); }, 30);
        body.querySelectorAll("[data-swatch-color]").forEach(btn => {
          btn.addEventListener("click", () => {
            selectedColor = btn.getAttribute("data-swatch-color");
            body.querySelectorAll("[data-swatch-color]").forEach(b => b.classList.toggle("active", b === btn));
          });
        });
      },
      onConfirm: (body) => {
        const val = (body.querySelector("#tab-group-name-input")?.value || "").trim() || "新分组";
        if (existing) {
          existing.name = val.slice(0, 18);
          existing.color = normalizeGroupColor(selectedColor);
          this.renderTabBar();
          this.scheduleWorkspaceSave();
          showToast(`已更新分组「${existing.name}」`);
        } else {
          const ids = tabId ? [tabId] : (this.activeTabId ? [this.activeTabId] : []);
          this.createTabGroup({ name: val, color: selectedColor, tabIds: ids });
        }
      }
    });
  },

  /* ---------- Safe Bulk Close & Save All Dirty Tabs ---------- */
  async saveTabsList(tabIds = []) {
    const ids = (tabIds || []).filter(id => this.tabs.some(t => t.id === id));
    if (ids.length === 0) return 0;
    const origActive = this.activeTabId;
    let savedCount = 0;
    for (const id of ids) {
      const t = this.tabs.find(x => x.id === id);
      if (!t) continue;
      if (this.activeTabId !== id) this.activateTab(id);
      try {
        await this.saveCurrentDocument({ saveAs: false });
        savedCount++;
      } catch (_) {}
    }
    if (origActive && this.tabs.some(t => t.id === origActive)) {
      this.activateTab(origActive);
    }
    return savedCount;
  },

  async saveAllDirtyTabs() {
    const dirtyIds = this.tabs.filter(t => t.dirty).map(t => t.id);
    if (dirtyIds.length === 0) {
      showToast("全部页签均为已保存状态", "i");
      return;
    }
    const n = await this.saveTabsList(dirtyIds);
    this.renderTabBar();
    showToast(`已完成保存 ${n} 个未保存页签`);
  },

  closeTabsBatch(tabIds = [], { label = "选中的页签", keepId = null } = {}) {
    const targets = (tabIds || [])
      .map(id => this.tabs.find(t => t.id === id))
      .filter(Boolean);
    if (targets.length === 0) return;

    const dirtyTargets = targets.filter(t => t.dirty && t.userEdited);
    const cleanTargets = targets.filter(t => !(t.dirty && t.userEdited));

    const finishClose = (idsToClose) => {
      for (const id of idsToClose) this.closeTab(id, { force: true, silent: true });
      if (keepId && this.tabs.some(t => t.id === keepId)) this.activateTab(keepId);
      this.renderTabBar();
      this.renderHomeRecentHub();
      this.syncNavHistoryButtons();
      this.scheduleWorkspaceSave();
      showToast(`已关闭 ${idsToClose.length} 个页签（可通过 ⌘⇧T 恢复）`);
    };

    if (dirtyTargets.length === 0) {
      finishClose(targets.map(t => t.id));
      return;
    }

    const previewNames = dirtyTargets.slice(0, 3).map(t => `「${escapeXml(t.title)}」`).join("、");
    const extra = dirtyTargets.length > 3 ? ` 等 ${dirtyTargets.length} 个文件` : "";

    openModal({
      title: `关闭包含未保存修改的页签`,
      hideFooter: true,
      bodyHtml: `
        <p style="margin:0 0 14px;font-size:13px;color:var(--ink-secondary);line-height:1.6;">
          即将关闭${escapeXml(label)}，其中 ${previewNames}${extra} 包含未保存修改：
        </p>
        <div style="display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;">
          <button type="button" class="btn btn-sm" id="batch-close-cancel">取消</button>
          ${cleanTargets.length > 0 ? `<button type="button" class="btn btn-sm" id="batch-close-clean">仅关闭已保存 (${cleanTargets.length})</button>` : ""}
          <button type="button" class="btn btn-sm" id="batch-close-discard" style="color:var(--status-danger);border-color:var(--status-danger-bg);">不保存全部关闭</button>
          <button type="button" class="btn btn-sm btn-primary" id="batch-close-save">全部保存并关闭</button>
        </div>
      `,
      onMount: (body, close) => {
        body.querySelector("#batch-close-cancel")?.addEventListener("click", () => close());
        body.querySelector("#batch-close-clean")?.addEventListener("click", () => {
          close();
          finishClose(cleanTargets.map(t => t.id));
        });
        body.querySelector("#batch-close-discard")?.addEventListener("click", () => {
          close();
          finishClose(targets.map(t => t.id));
        });
        body.querySelector("#batch-close-save")?.addEventListener("click", async () => {
          close();
          await this.saveTabsList(dirtyTargets.map(t => t.id));
          finishClose(targets.map(t => t.id));
        });
      }
    });
  },

  closeOtherTabs(keepTabId) {
    const keepId = keepTabId || this.activeTabId;
    const toClose = this.tabs.filter(t => t.id !== keepId && !t.pinned).map(t => t.id);
    if (toClose.length === 0) {
      showToast("没有其他可关闭的未固定页签", "i");
      return;
    }
    this.closeTabsBatch(toClose, { label: `其他 ${toClose.length} 个页签`, keepId });
  },

  closeTabsToRight(tabId) {
    const idx = this.tabs.findIndex(t => t.id === tabId);
    if (idx === -1) return;
    const toClose = this.tabs.slice(idx + 1).filter(t => !t.pinned).map(t => t.id);
    if (toClose.length === 0) {
      showToast("右侧没有可关闭的未固定页签", "i");
      return;
    }
    this.closeTabsBatch(toClose, { label: `右侧 ${toClose.length} 个页签`, keepId: tabId });
  },

  closeTabsToLeft(tabId) {
    const idx = this.tabs.findIndex(t => t.id === tabId);
    if (idx === -1) return;
    const toClose = this.tabs.slice(0, idx).filter(t => !t.pinned).map(t => t.id);
    if (toClose.length === 0) {
      showToast("左侧没有可关闭的未固定页签", "i");
      return;
    }
    this.closeTabsBatch(toClose, { label: `左侧 ${toClose.length} 个页签`, keepId: tabId });
  },

  closeAllTabs() {
    const toClose = this.tabs.filter(t => !t.pinned).map(t => t.id);
    if (toClose.length === 0) {
      showToast("没有可关闭的未固定页签", "i");
      return;
    }
    this.closeTabsBatch(toClose, { label: `全部 ${toClose.length} 个未固定页签` });
  },

  closeSavedTabs() {
    const toClose = this.tabs.filter(t => !t.pinned && !t.dirty).map(t => t.id);
    if (toClose.length === 0) {
      showToast("没有可关闭的已保存页签", "i");
      return;
    }
    for (const id of toClose) this.closeTab(id, { force: true, silent: true });
    this.renderTabBar();
    this.renderHomeRecentHub();
    this.syncNavHistoryButtons();
    this.scheduleWorkspaceSave();
    showToast(`已清理 ${toClose.length} 个已保存页签`);
  },

  sortTabs(mode = "type") {
    if (this.tabs.length < 2) return;
    this.tabs = sortTabsSmart(this.tabs, this.tabGroups, mode);
    this.renderTabBar({ scrollToActive: true });
    this.scheduleWorkspaceSave();
    const labels = { type: "文档类型", title: "标题名称", recent: "最近使用" };
    showToast(`已按${labels[mode] || "文档类型"}整理全部页签`);
  },

  async copyTabPathOrTitle(tabId) {
    const tab = this.tabs.find(t => t.id === tabId);
    if (!tab) return;
    const text = tab.bound?.path || tab.title;
    try {
      await navigator.clipboard.writeText(text);
      showToast(tab.bound?.path ? `已复制路径：${text}` : `已复制标题：${text}`);
    } catch (_) {
      showToast(`路径：${text}`, "i");
    }
  },

  async revealTabInFolder(tabId) {
    const tab = this.tabs.find(t => t.id === tabId);
    if (!tab?.bound?.path) {
      showToast("该页签尚未保存到本地磁盘，请先保存 (⌘S)", "i");
      return;
    }
    if (!window.__airNativeDesktop) {
      await this.copyTabPathOrTitle(tabId);
      return;
    }
    try {
      const resp = await fetch("/api/native-reveal", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ path: tab.bound.path })
      });
      const data = await resp.json();
      if (data?.ok) {
        showToast("已在系统文件夹中定位该文档");
      } else {
        showToast(data?.error || "无法定位本地文件", "w");
      }
    } catch (_) {
      showToast("定位文件失败，请确认磁盘文件存在", "w");
    }
  },

  reorderTab(dragId, targetId, placeAfter = false) {
    if (!dragId || !targetId || dragId === targetId) return;
    const fromIdx = this.tabs.findIndex(t => t.id === dragId);
    const targetIdx = this.tabs.findIndex(t => t.id === targetId);
    if (fromIdx === -1 || targetIdx === -1) return;
    const dragged = this.tabs[fromIdx];
    const target = this.tabs[targetIdx];
    if (dragged.pinned !== target.pinned) return; // keep pinned zone cleanly separated

    // Adopt target's group membership when dragged onto a grouped/ungrouped neighbor
    if (!dragged.pinned) {
      dragged.groupId = target.groupId || "";
    }

    this.tabs.splice(fromIdx, 1);
    let insertIdx = this.tabs.findIndex(t => t.id === targetId);
    if (placeAfter) insertIdx += 1;
    this.tabs.splice(insertIdx, 0, dragged);
    this.pruneEmptyTabGroups();
    this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);
    this.renderTabBar();
    this.scheduleWorkspaceSave();
  },

  /* ---------- Horizontal Top Strip <-> Vertical Left Rail Toggle (Arc / Edge / VS Code) ---------- */
  applyTabBarLayout() {
    const stage = document.getElementById("workspace-stage");
    const btn = document.getElementById("tab-btn-layout");
    const isVert = this.tabBarLayout === "vertical";
    if (stage) {
      stage.classList.toggle("tabs-vertical", isVert);
      stage.style.setProperty("--vtab-width", `${this.tabVerticalWidth || 232}px`);
    }
    if (btn) {
      btn.classList.toggle("active", isVert);
      btn.title = isVert ? "切回顶部水平页签栏 (Alt+V)" : "切换为左侧垂直页签栏 (Alt+V)";
    }
    requestAnimationFrame(() => this.updateTabOverflowMasks());
  },

  setTabBarLayout(mode) {
    const next = mode === "vertical" ? "vertical" : "horizontal";
    if (this.tabBarLayout === next) return;
    this.tabBarLayout = next;
    this._verticalTabQuery = "";
    const vs = document.getElementById("doc-tab-vertical-search");
    if (vs) vs.value = "";
    try { localStorage.setItem(TAB_LAYOUT_KEY, next); } catch (_) {}
    this.hideTabHoverPreview();
    this.applyTabBarLayout();
    this.renderTabBar({ scrollToActive: true });
    this.scheduleWorkspaceSave();
    showToast(next === "vertical" ? "已切换为左侧垂直页签栏（适合长文件名与多文件）" : "已切换为顶部水平胶囊页签栏");
  },

  toggleTabBarLayout() {
    this.setTabBarLayout(this.tabBarLayout === "vertical" ? "horizontal" : "vertical");
  },

  /* ---------- Rich Live Tab Hover Preview Card (Chrome / Safari / Edge Pattern) ---------- */
  scheduleTabHoverPreview(tabId, anchorEl) {
    clearTimeout(this._hoverTimer);
    if (!tabId || !anchorEl) return;
    const card = document.getElementById("tab-hover-preview");
    const alreadyVisible = card?.classList.contains("open");
    this._hoverTimer = setTimeout(() => {
      this.showTabHoverPreview(tabId, anchorEl);
    }, alreadyVisible ? 60 : 280);
  },

  showTabHoverPreview(tabId, anchorEl) {
    const card = document.getElementById("tab-hover-preview");
    const tab = this.tabs.find(t => t.id === tabId);
    if (!card || !tab || !anchorEl || !document.body.contains(anchorEl)) return;
    if (this._dragTabId || this._switcherOpen) return;

    // Gently refresh snapshot for active tab so live edits reflect in preview without clearing live find marks
    if (tab.id === this.activeTabId && this.activeModule !== "templates") {
      const studio = this.getStudio(tab.module);
      if (studio && typeof studio.captureTabState === "function") {
        try {
          tab.snapshot = tab.module === "word"
            ? studio.captureTabState({ preserveLiveFind: true })
            : studio.captureTabState();
        } catch (_) {}
      }
    }

    this._hoverTabId = tabId;
    const vis = this.getTabVisualMeta(tab);
    const grp = this.getTabGroup(tab.groupId);
    const preview = extractTabHoverPreviewData(tab);
    const tabIdx = this.tabs.findIndex(t => t.id === tabId);
    const shortcutHint = tabIdx >= 0 && tabIdx < 8 ? `Alt+${tabIdx + 1}` : (tabIdx === this.tabs.length - 1 ? "Alt+9" : "");
    const pathText = tab.bound?.path || (tab.templateId ? "模板新建文档" : "本地未保存草稿");
    const relTime = formatRelativeTimeZh(tab.lastActiveAt);

    let snippetHtml = "";
    if (preview.miniTable) {
      const ths = preview.miniTable.headers.map(h => `<th>${escapeXml(h)}</th>`).join("");
      const trs = preview.miniTable.rows.map(row => `<tr>${row.map(v => `<td>${escapeXml(v)}</td>`).join("")}</tr>`).join("");
      snippetHtml = `<table class="thp-mini-table"><thead><tr>${ths}</tr></thead><tbody>${trs}</tbody></table>`;
    } else if (preview.lines.length > 0) {
      snippetHtml = `<div class="thp-lines">${preview.lines.map(l => `<div class="thp-line">${escapeXml(l)}</div>`).join("")}</div>`;
    }

    card.innerHTML = `
      <div class="thp-head">
        <span class="doc-tab-icon" data-tab-kind="${escapeXml(vis.kind)}" style="background:var(--tab-accent-soft,var(--bg-subtle));color:var(--tab-accent,var(--ink-secondary));">${vis.icon}</span>
        <div class="thp-title-wrap">
          <div class="thp-title">${escapeXml(tab.title)}</div>
          <div class="thp-path" title="${escapeXml(pathText)}">${escapeXml(pathText)}</div>
        </div>
        <span class="thp-badge">${escapeXml(vis.badge)}</span>
      </div>
      <div class="thp-meta-row">
        <span class="thp-summary">${escapeXml(preview.summary)}</span>
        ${grp ? `<span class="thp-group-tag" data-group-color="${escapeXml(grp.color)}">${escapeXml(grp.name)}</span>` : ""}
        ${tab.dirty ? `<span class="thp-dirty-tag">未保存</span>` : `<span class="thp-saved-tag">已保存</span>`}
      </div>
      ${snippetHtml ? `<div class="thp-preview-box">${snippetHtml}</div>` : ""}
      <div class="thp-foot">
        <span>${preview.stats ? `${escapeXml(preview.stats)} · ` : ""}${relTime ? `最近访问：${relTime}` : ""}</span>
        ${shortcutHint ? `<kbd>${shortcutHint}</kbd>` : ""}
      </div>
    `;

    card.classList.add("open");
    card.setAttribute("aria-hidden", "false");
    const rect = anchorEl.getBoundingClientRect();
    const cw = card.offsetWidth || 304;
    const ch = card.offsetHeight || 168;
    let left;
    let top;
    if (this.tabBarLayout === "vertical") {
      left = Math.min(window.innerWidth - cw - 10, rect.right + 10);
      top = Math.min(window.innerHeight - ch - 10, Math.max(54, rect.top - 4));
    } else {
      left = Math.min(window.innerWidth - cw - 10, Math.max(10, rect.left));
      top = Math.min(window.innerHeight - ch - 10, rect.bottom + 8);
    }
    card.style.left = `${left}px`;
    card.style.top = `${top}px`;
  },

  hideTabHoverPreview() {
    clearTimeout(this._hoverTimer);
    this._hoverTimer = null;
    this._hoverTabId = null;
    const card = document.getElementById("tab-hover-preview");
    if (card) {
      card.classList.remove("open");
      card.setAttribute("aria-hidden", "true");
    }
  },

  /* ---------- Side-by-Side Split View Comparison (WPS / VS Code / Obsidian) ---------- */
  openSplitView(targetTabId = null) {
    if (this.tabs.length === 0) {
      showToast("请先打开至少一个文档页签再使用分屏对照", "i");
      return;
    }
    this.captureActiveTabState({ passive: true });
    let chosen = targetTabId && this.tabs.find(t => t.id === targetTabId);
    if (!chosen) {
      // Pick most recently used OTHER tab, or same tab for single-doc top/bottom comparison
      const otherMru = this.mruTabIds.find(id => id !== this.activeTabId && this.tabs.some(t => t.id === id));
      chosen = (otherMru && this.tabs.find(t => t.id === otherMru))
        || this.tabs.find(t => t.id !== this.activeTabId)
        || this.tabs[0];
    }
    if (!chosen) return;
    this.splitTabId = chosen.id;
    this._splitSheetIdx = null;
    this._splitSlideIdx = null;
    if (this.activeModule === "templates" && this.tabs.length > 0) {
      const leftTarget = this.tabs.find(t => t.id !== chosen.id) || chosen;
      this.activateTab(leftTarget.id);
    }
    this.refreshSplitView();
    showToast(`已开启分屏对照：${chosen.title}`);
  },

  closeSplitView({ silent = false } = {}) {
    const wasOpen = !!this.splitTabId;
    this.splitTabId = null;
    this._splitSheetIdx = null;
    this._splitSlideIdx = null;
    const body = document.getElementById("workspace-body");
    const btn = document.getElementById("tab-btn-split");
    body?.classList.remove("split-open");
    btn?.classList.remove("active");
    if (wasOpen && !silent) {
      showToast("已关闭分屏对照视图", "i");
    }
  },

  toggleSplitView() {
    if (this.splitTabId) this.closeSplitView();
    else this.openSplitView();
  },

  swapSplitView() {
    if (!this.splitTabId) return;
    const prevLeftId = this.activeTabId;
    const prevRightId = this.splitTabId;
    if (!prevRightId || prevLeftId === prevRightId) return;
    this.captureActiveTabState();
    this.splitTabId = prevLeftId;
    this._splitSheetIdx = null;
    this._splitSlideIdx = null;
    this.activateTab(prevRightId, { pulse: true });
    this.refreshSplitView();
    showToast("已左右交换文档，现在可直接编辑左侧主窗口");
  },

  refreshSplitView() {
    const body = document.getElementById("workspace-body");
    const selectEl = document.getElementById("tab-split-select");
    const contentEl = document.getElementById("tab-split-body");
    const btn = document.getElementById("tab-btn-split");
    const syncBtn = document.getElementById("tab-split-sync-scroll");
    if (!body || !selectEl || !contentEl) return;

    const splitTab = this.splitTabId ? this.tabs.find(t => t.id === this.splitTabId) : null;
    if (!splitTab || this.activeModule === "templates") {
      body.classList.remove("split-open");
      btn?.classList.toggle("active", !!splitTab);
      return;
    }

    if (splitTab.id === this.activeTabId) {
      const studio = this.getStudio(splitTab.module);
      if (studio && typeof studio.captureTabState === "function") {
        try {
          splitTab.snapshot = splitTab.module === "word"
            ? studio.captureTabState({ preserveLiveFind: true })
            : studio.captureTabState();
        } catch (_) {}
      }
    }

    body.style.setProperty("--split-width", `${this.splitRatio || 46}%`);
    body.classList.add("split-open");
    btn?.classList.add("active");
    syncBtn?.classList.toggle("active", !!this.splitSyncScroll);

    selectEl.innerHTML = this.tabs.map(t => {
      const vis = this.getTabVisualMeta(t);
      const suffix = t.id === this.activeTabId ? "（当前同文档）" : "";
      return `<option value="${escapeXml(t.id)}" ${t.id === splitTab.id ? "selected" : ""}>[${escapeXml(vis.badge)}] ${escapeXml(t.title)}${suffix}</option>`;
    }).join("");

    const prevScroll = contentEl.scrollTop;
    contentEl.innerHTML = renderSplitPaneContentHtml(splitTab, {
      sheetIndex: this._splitSheetIdx,
      slideIndex: this._splitSlideIdx
    });
    if (prevScroll > 0) contentEl.scrollTop = prevScroll;
  },

  _getPrimaryScrollContainer() {
    if (this.activeModule === "word") {
      const mode = WordStudio.state?.mode || "wysiwyg";
      if (mode === "json") {
        return WordStudio.state?.structuredFullscreen
          ? document.querySelector("#word-json-panel .json-tree-body, #word-json-panel")
          : document.getElementById("word-md-source");
      }
      if (mode === "raw-md") return document.getElementById("word-md-source");
      return document.querySelector("#studio-word .word-canvas-scroll");
    }
    if (this.activeModule === "excel") return document.getElementById("excel-grid-container");
    if (this.activeModule === "pdf") return document.getElementById("pdf-pages-viewport");
    return null;
  },

  bindSplitViewControls() {
    const selectEl = document.getElementById("tab-split-select");
    const contentEl = document.getElementById("tab-split-body");
    const resizer = document.getElementById("tab-split-resizer");
    const bodyEl = document.getElementById("workspace-body");

    selectEl?.addEventListener("change", () => {
      const nextId = selectEl.value;
      if (nextId && this.tabs.some(t => t.id === nextId)) {
        this.splitTabId = nextId;
        this._splitSheetIdx = null;
        this._splitSlideIdx = null;
        this.refreshSplitView();
      }
    });

    document.getElementById("tab-split-swap")?.addEventListener("click", () => this.swapSplitView());
    document.getElementById("tab-split-close")?.addEventListener("click", () => this.closeSplitView());
    document.getElementById("tab-split-sync-scroll")?.addEventListener("click", () => {
      this.splitSyncScroll = !this.splitSyncScroll;
      document.getElementById("tab-split-sync-scroll")?.classList.toggle("active", this.splitSyncScroll);
      showToast(this.splitSyncScroll ? "已开启左右文档同步滚动" : "已关闭同步滚动", "i");
    });

    // Interactive Excel sheet tabs & PPT slide pager inside the split companion pane
    contentEl?.addEventListener("click", (e) => {
      const shBtn = e.target.closest?.("[data-split-sheet]");
      if (shBtn) {
        this._splitSheetIdx = Number(shBtn.getAttribute("data-split-sheet")) || 0;
        this.refreshSplitView();
        return;
      }
      const slBtn = e.target.closest?.("[data-split-slide]");
      if (slBtn && !slBtn.disabled) {
        this._splitSlideIdx = Number(slBtn.getAttribute("data-split-slide")) || 0;
        this.refreshSplitView();
      }
    });

    // Synchronized scrolling (right -> left)
    contentEl?.addEventListener("scroll", () => {
      if (!this.splitSyncScroll || this._splitSyncLock || !this.splitTabId) return;
      const primary = this._getPrimaryScrollContainer();
      if (!primary) return;
      const maxR = Math.max(1, contentEl.scrollHeight - contentEl.clientHeight);
      const maxL = Math.max(1, primary.scrollHeight - primary.clientHeight);
      this._splitSyncLock = true;
      primary.scrollTop = (contentEl.scrollTop / maxR) * maxL;
      requestAnimationFrame(() => { this._splitSyncLock = false; });
    }, { passive: true });

    // Synchronized scrolling (left -> right) — strictly only for primary document/grid container (never sidebars!)
    document.getElementById("workspace-primary-pane")?.addEventListener("scroll", (e) => {
      if (!this.splitSyncScroll || this._splitSyncLock || !this.splitTabId || !contentEl) return;
      const target = e.target;
      const primary = this._getPrimaryScrollContainer();
      const isSecondaryWordEditor = this.activeModule === "word" && (target?.id === "word-md-source" || target?.classList?.contains("word-canvas-scroll"));
      if (!target || (!isSecondaryWordEditor && target !== primary)) return;
      if (target.scrollHeight <= target.clientHeight + 8) return;
      const maxL = Math.max(1, target.scrollHeight - target.clientHeight);
      const maxR = Math.max(1, contentEl.scrollHeight - contentEl.clientHeight);
      this._splitSyncLock = true;
      contentEl.scrollTop = (target.scrollTop / maxL) * maxR;
      requestAnimationFrame(() => { this._splitSyncLock = false; });
    }, { capture: true, passive: true });

    // Smooth pointer drag resizer for split width
    resizer?.addEventListener("mousedown", (e) => {
      if (!bodyEl || !this.splitTabId) return;
      e.preventDefault();
      resizer.classList.add("dragging");
      const rect = bodyEl.getBoundingClientRect();
      const onMove = (ev) => {
        const rightPx = rect.right - ev.clientX;
        const pct = Math.max(26, Math.min(72, Math.round((rightPx / Math.max(320, rect.width)) * 100)));
        this.splitRatio = pct;
        bodyEl.style.setProperty("--split-width", `${pct}%`);
      };
      const onUp = () => {
        resizer.classList.remove("dragging");
        window.removeEventListener("mousemove", onMove);
        window.removeEventListener("mouseup", onUp);
      };
      window.addEventListener("mousemove", onMove);
      window.addEventListener("mouseup", onUp);
    });
  },

  /* ---------- MRU Quick Tab Switcher HUD (VS Code / JetBrains ⌘E / Alt+`) ---------- */
  switchToPreviousMruTab() {
    const ordered = getTabsInMruOrder(this.tabs, this.mruTabIds);
    const prev = ordered.find(t => t.id !== this.activeTabId);
    if (!prev) {
      showToast("当前仅打开 1 个页签，无上一个页签可切换", "i");
      return;
    }
    this.activateTab(prev.id, { pulse: true });
  },

  openTabSwitcher() {
    const modal = document.getElementById("tab-switcher-modal");
    const inp = document.getElementById("tab-switcher-input");
    if (!modal || !inp) return;
    this.hideTabHoverPreview();
    this.closeAllDropdowns();
    this.closeTabContextMenu();
    this._switcherOpen = true;
    inp.value = "";
    const ordered = getTabsInMruOrder(this.tabs, this.mruTabIds);
    // Pre-highlight the previous MRU tab (index 1) so ⌘E + Enter instantly bounces back!
    this._switcherIdx = ordered.length >= 2 ? 1 : 0;
    this.renderTabSwitcher("");
    modal.classList.add("open");
    inp.focus();
    requestAnimationFrame(() => { if (this._switcherOpen) inp.focus(); });
  },

  closeTabSwitcher() {
    this._switcherOpen = false;
    document.getElementById("tab-switcher-modal")?.classList.remove("open");
  },

  renderTabSwitcher(query = "") {
    const listEl = document.getElementById("tab-switcher-list");
    if (!listEl) return;
    const q = String(query || "").trim().toLowerCase();
    const disambig = computeTabDisambiguationLabels(this.tabs);
    const orderedOpen = getTabsInMruOrder(this.tabs, this.mruTabIds).filter(t => {
      if (!q) return true;
      const grp = this.getTabGroup(t.groupId);
      return `${t.title} ${t.format} ${t.bound?.path || ""} ${grp?.name || ""}`.toLowerCase().includes(q);
    });
    const closedMatches = [...this.closedTabs]
      .map((ct, origIdx) => ({ ct, origIdx }))
      .reverse()
      .filter(({ ct }) => !q || `${ct.title} ${ct.format} ${ct.bound?.path || ""}`.toLowerCase().includes(q))
      .slice(0, 8);

    const items = [];
    for (const t of orderedOpen) items.push({ kind: "open", tab: t });
    for (const entry of closedMatches) items.push({ kind: "closed", tab: entry.ct, closedIdx: entry.origIdx });
    this._switcherItems = items;

    if (items.length === 0) {
      this._switcherIdx = 0;
      listEl.innerHTML = `<div class="tab-switcher-empty">未找到匹配的已打开或最近关闭页签</div>`;
      return;
    }
    this._switcherIdx = Math.max(0, Math.min(items.length - 1, this._switcherIdx));

    let html = "";
    let idx = 0;
    if (orderedOpen.length > 0) {
      html += `<div class="tab-switcher-section">已打开页签 · 按最近使用排序 (${orderedOpen.length})</div>`;
      for (const t of orderedOpen) {
        const vis = this.getTabVisualMeta(t);
        const grp = this.getTabGroup(t.groupId);
        const sub = disambig.get(t.id) || (t.bound?.path ? t.bound.path : "");
        const isCurrent = t.id === this.activeTabId && this.activeModule !== "templates";
        html += `
          <div class="tab-switcher-row ${idx === this._switcherIdx ? "selected" : ""} ${isCurrent ? "is-current" : ""}" data-sw-idx="${idx}" role="option">
            <span class="tab-menu-dot ${vis.kind}"></span>
            <div class="tab-switcher-main">
              <div class="tab-switcher-title">
                ${t.pinned ? `<span class="tab-sw-pin">${TAB_PIN_SVG}</span>` : ""}
                <span>${escapeXml(t.title)}</span>
                ${t.dirty ? `<span class="tab-sw-dirty">• 未保存</span>` : ""}
                ${grp ? `<span class="thp-group-tag" data-group-color="${escapeXml(grp.color)}">${escapeXml(grp.name)}</span>` : ""}
              </div>
              ${sub ? `<div class="tab-switcher-sub">${escapeXml(sub)}</div>` : ""}
            </div>
            <span class="tab-overview-badge">${escapeXml(vis.badge)}</span>
            ${isCurrent ? `<span class="tab-sw-cur-pill">当前</span>` : `<span class="tab-sw-time">${formatRelativeTimeZh(t.lastActiveAt)}</span>`}
            ${t.pinned ? "" : `<button type="button" class="tab-overview-close" data-sw-close="${t.id}" title="关闭此页签">✕</button>`}
          </div>
        `;
        idx++;
      }
    }

    if (closedMatches.length > 0) {
      html += `<div class="tab-switcher-section">最近关闭 · 点击恢复 (${closedMatches.length})</div>`;
      for (const { ct } of closedMatches) {
        const vis = this.getTabVisualMeta(ct);
        html += `
          <div class="tab-switcher-row is-closed ${idx === this._switcherIdx ? "selected" : ""}" data-sw-idx="${idx}" role="option">
            <span class="tab-menu-dot ${vis.kind}" style="opacity:.55;"></span>
            <div class="tab-switcher-main">
              <div class="tab-switcher-title"><span>${escapeXml(ct.title)}</span></div>
              <div class="tab-switcher-sub">关闭于 ${formatRelativeTimeZh(ct.closedAt)} · 点击恢复</div>
            </div>
            <span class="tab-overview-badge">${escapeXml(vis.badge)}</span>
          </div>
        `;
        idx++;
      }
    }

    listEl.innerHTML = html;
    listEl.querySelector(`.tab-switcher-row[data-sw-idx="${this._switcherIdx}"]`)?.scrollIntoView({ block: "nearest" });
  },

  commitTabSwitcherSelection(index) {
    const item = this._switcherItems[index ?? this._switcherIdx];
    this.closeTabSwitcher();
    if (!item) return;
    if (item.kind === "open") {
      this.activateTab(item.tab.id, { pulse: true });
    } else if (item.kind === "closed") {
      this.reopenClosedTabAt(item.closedIdx);
    }
  },

  bindTabSwitcherControls() {
    const modal = document.getElementById("tab-switcher-modal");
    const inp = document.getElementById("tab-switcher-input");
    const listEl = document.getElementById("tab-switcher-list");

    modal?.addEventListener("click", (e) => {
      if (e.target === modal) this.closeTabSwitcher();
    });

    inp?.addEventListener("input", () => {
      this._switcherIdx = 0;
      this.renderTabSwitcher(inp.value);
    });

    document.addEventListener("keydown", (e) => {
      if (!this._switcherOpen) return;
      if (e.key === "ArrowDown") {
        e.preventDefault();
        if (this._switcherItems.length) {
          this._switcherIdx = (this._switcherIdx + 1) % this._switcherItems.length;
          this.renderTabSwitcher(inp?.value || "");
        }
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        if (this._switcherItems.length) {
          this._switcherIdx = (this._switcherIdx - 1 + this._switcherItems.length) % this._switcherItems.length;
          this.renderTabSwitcher(inp?.value || "");
        }
      } else if (e.key === "Enter") {
        e.preventDefault();
        e.stopPropagation();
        this.commitTabSwitcherSelection(this._switcherIdx);
      } else if (e.key === "Escape") {
        e.preventDefault();
        this.closeTabSwitcher();
      }
    }, true);

    listEl?.addEventListener("click", (e) => {
      const closeBtn = e.target.closest?.("[data-sw-close]");
      if (closeBtn) {
        e.stopPropagation();
        this.closeTab(closeBtn.getAttribute("data-sw-close"));
        this.renderTabSwitcher(inp?.value || "");
        return;
      }
      const row = e.target.closest?.("[data-sw-idx]");
      if (row) {
        this.commitTabSwitcherSelection(Number(row.getAttribute("data-sw-idx")));
      }
    });
  },

  syncActiveTabVisualInPlace() {
    const tab = this.getActiveTab();
    if (!tab) return;
    const el = document.querySelector(`.doc-tab[data-tab-id="${tab.id}"]`);
    if (!el) return;
    const titleEl = el.querySelector(".doc-tab-title");
    if (titleEl && !titleEl.querySelector("input")) titleEl.textContent = tab.title;
    el.classList.toggle("is-dirty", !!tab.dirty);
    const disambig = computeTabDisambiguationLabels(this.tabs);
    document.querySelectorAll("#doc-tab-list .doc-tab[data-tab-id]").forEach(node => {
      const tid = node.getAttribute("data-tab-id");
      const group = node.querySelector(".doc-tab-title-group");
      if (!group) return;
      const lbl = disambig.get(tid) || "";
      let span = group.querySelector(".doc-tab-disambig");
      if (lbl) {
        if (!span) {
          span = document.createElement("span");
          span.className = "doc-tab-disambig";
          group.appendChild(span);
        }
        span.textContent = lbl;
      } else if (span) {
        span.remove();
      }
    });
    this._syncTabDirtyBadge();
  },

  _syncTabDirtyBadge() {
    const dirtyCount = this.tabs.filter(t => t.dirty).length;
    const badge = document.getElementById("tab-dirty-badge");
    const saveAllBtn = document.getElementById("tab-action-save-all");
    if (badge) badge.textContent = dirtyCount > 0 ? `${dirtyCount} 个` : "";
    if (saveAllBtn) saveAllBtn.disabled = dirtyCount === 0;
  },

  updateTabOverflowMasks() {
    const wrap = document.getElementById("doc-tab-scroll-wrap");
    const list = document.getElementById("doc-tab-list");
    const leftBtn = document.getElementById("tab-scroll-left");
    const rightBtn = document.getElementById("tab-scroll-right");
    if (!wrap || !list) return;
    if (this.tabBarLayout === "vertical") {
      wrap.classList.remove("fade-left", "fade-right");
      leftBtn?.classList.remove("visible");
      rightBtn?.classList.remove("visible");
      return;
    }
    const overflow = list.scrollWidth - list.clientWidth > 6;
    const hasLeft = overflow && list.scrollLeft > 4;
    const hasRight = overflow && (list.scrollWidth - list.clientWidth - list.scrollLeft > 4);
    wrap.classList.toggle("fade-left", hasLeft);
    wrap.classList.toggle("fade-right", hasRight);
    leftBtn?.classList.toggle("visible", overflow);
    rightBtn?.classList.toggle("visible", overflow);
    if (leftBtn) leftBtn.disabled = !hasLeft;
    if (rightBtn) rightBtn.disabled = !hasRight;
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
      this._syncTabDirtyBadge();
      return;
    }

    const disambig = computeTabDisambiguationLabels(this.tabs);
    const vq = this.tabBarLayout === "vertical" ? String(this._verticalTabQuery || "").trim().toLowerCase() : "";
    const parts = [];
    const renderedGroupHeaders = new Set();
    let pinnedDividerRendered = false;
    const hasPinned = this.tabs.some(t => t.pinned);

    for (const tab of this.tabs) {
      const grp = this.getTabGroup(tab.groupId);
      if (vq) {
        const hay = `${tab.title} ${tab.format} ${tab.bound?.path || ""} ${grp?.name || ""}`.toLowerCase();
        if (!hay.includes(vq)) continue;
      }

      if (hasPinned && !tab.pinned && !pinnedDividerRendered && this.tabBarLayout === "vertical") {
        pinnedDividerRendered = true;
        parts.push(`<div class="doc-tab-v-divider"><span>打开的文档</span></div>`);
      }

      if (grp && !renderedGroupHeaders.has(grp.id)) {
        renderedGroupHeaders.add(grp.id);
        const members = this.tabs.filter(t => t.groupId === grp.id);
        const hasActiveMember = members.some(t => t.id === this.activeTabId);
        const hasDirtyMember = members.some(t => t.dirty);
        parts.push(`
          <button type="button" class="doc-tab-group-pill ${grp.collapsed ? "collapsed" : "expanded"} ${hasActiveMember ? "has-active" : ""}" data-group-id="${escapeXml(grp.id)}" data-group-color="${escapeXml(grp.color)}" title="左键折叠/展开分组「${escapeXml(grp.name)}」 · 右键管理分组">
            <span class="doc-tab-group-dot"></span>
            <span class="doc-tab-group-name">${escapeXml(grp.name)}</span>
            <span class="doc-tab-group-count">${members.length}${hasDirtyMember ? "•" : ""}</span>
            <svg class="doc-tab-group-chev" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"><path d="M3 4.5L6 7.5L9 4.5"/></svg>
          </button>
        `);
      }

      if (grp && grp.collapsed && !vq) continue;

      const vis = this.getTabVisualMeta(tab);
      const isActive = tab.id === this.activeTabId && this.activeModule !== "templates";
      const isSplitTarget = tab.id === this.splitTabId;
      const disambigText = disambig.get(tab.id) || "";
      const cls = [
        "doc-tab",
        isActive ? "active" : "",
        tab.dirty ? "is-dirty" : "",
        tab.pinned ? "pinned" : "",
        grp ? "in-group" : "",
        isSplitTarget ? "is-split-target" : "",
        pulseTabId === tab.id ? "pulse-locate" : ""
      ].filter(Boolean).join(" ");

      parts.push(`
        <div class="${cls}" role="tab" tabindex="${isActive ? "0" : "-1"}" aria-selected="${isActive ? "true" : "false"}" draggable="true" data-tab-id="${escapeXml(tab.id)}" data-tab-kind="${escapeXml(vis.kind)}" ${grp ? `data-group-color="${escapeXml(grp.color)}"` : ""}>
          <span class="doc-tab-icon" aria-hidden="true">${vis.icon}</span>
          <span class="doc-tab-title-group">
            <span class="doc-tab-title">${escapeXml(tab.title)}</span>
            ${disambigText ? `<span class="doc-tab-disambig">${escapeXml(disambigText)}</span>` : ""}
          </span>
          ${isSplitTarget ? `<span class="doc-tab-split-dot" title="当前在右侧分屏对照中">对照</span>` : ""}
          ${tab.pinned ? `<span class="doc-tab-pin-glyph" title="已固定页签">${TAB_PIN_SVG}</span>` : ""}
          <span class="doc-tab-close-slot">
            <span class="doc-tab-dirty-dot" title="有未保存更改"></span>
            <button type="button" class="doc-tab-close" data-tab-close="${escapeXml(tab.id)}" aria-label="关闭页签 ${escapeXml(tab.title)}" title="关闭页签 (中键 / Alt+W)">
              <svg viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-linecap="round"><path d="M3 3l6 6M9 3l-6 6"/></svg>
            </button>
          </span>
        </div>
      `);
    }

    listEl.innerHTML = parts.join("");

    if (scrollToActive && this.activeTabId) {
      const activeEl = listEl.querySelector(`.doc-tab[data-tab-id="${this.activeTabId}"]`);
      activeEl?.scrollIntoView({ behavior: "smooth", inline: "nearest", block: "nearest" });
    }
    requestAnimationFrame(() => this.updateTabOverflowMasks());
    this.renderTabOverview();
    this._syncTabDirtyBadge();
  },

  _matchesOverviewFilter(tab, modFilter) {
    if (!modFilter || modFilter === "all") return true;
    if (modFilter === "md") return this._isMarkdownTab(tab);
    if (modFilter === "json") return this._isStructuredTab(tab);
    if (modFilter === "word") return tab.module === "word" && !this._isMarkdownTab(tab) && !this._isStructuredTab(tab);
    return tab.module === modFilter;
  },

  renderTabOverview(query = "") {
    const host = document.getElementById("tab-overview-list");
    const closedWrap = document.getElementById("tab-overview-closed-wrap");
    const closedList = document.getElementById("tab-overview-closed-list");
    if (!host) return;
    const q = String(query || document.getElementById("tab-overview-search")?.value || "").trim().toLowerCase();
    const modFilter = this._overviewFilter || "all";
    const disambig = computeTabDisambiguationLabels(this.tabs);

    const filtered = this.tabs.filter(t => {
      if (!this._matchesOverviewFilter(t, modFilter)) return false;
      if (!q) return true;
      const grp = this.getTabGroup(t.groupId);
      return `${t.title} ${t.format} ${t.bound?.path || ""} ${grp?.name || ""}`.toLowerCase().includes(q);
    });

    if (filtered.length === 0) {
      host.innerHTML = `<div style="padding:10px 8px;text-align:center;font-size:11.5px;color:var(--ink-tertiary);">${this.tabs.length ? "未找到匹配页签" : "暂无已打开的页签"}</div>`;
    } else {
      host.innerHTML = filtered.map(tab => {
        const vis = this.getTabVisualMeta(tab);
        const grp = this.getTabGroup(tab.groupId);
        const sub = disambig.get(tab.id) || "";
        const isActive = tab.id === this.activeTabId && this.activeModule !== "templates";
        return `
          <div class="tab-overview-item ${isActive ? "active" : ""}" data-overview-tab="${escapeXml(tab.id)}" role="button" tabindex="0">
            <span class="tab-menu-dot ${escapeXml(vis.kind)}"></span>
            <span class="tab-overview-title">
              ${tab.pinned ? `<span class="tab-ov-pin">${TAB_PIN_SVG}</span>` : ""}
              ${escapeXml(tab.title)}${sub ? ` <em class="tab-ov-sub">${escapeXml(sub)}</em>` : ""}${tab.dirty ? " •" : ""}
            </span>
            ${grp ? `<span class="thp-group-tag compact" data-group-color="${escapeXml(grp.color)}">${escapeXml(grp.name)}</span>` : ""}
            <span class="tab-overview-badge">${escapeXml(vis.badge)}</span>
            ${tab.pinned ? "" : `<button type="button" class="tab-overview-close" data-overview-close="${escapeXml(tab.id)}" title="关闭">✕</button>`}
          </div>
        `;
      }).join("");
    }

    // Render Recently Closed tabs section (selective reopen — Chrome Tab Search / Figma Desktop pattern)
    if (closedWrap && closedList) {
      const closedFiltered = [...this.closedTabs]
        .map((ct, origIdx) => ({ ct, origIdx }))
        .reverse()
        .filter(({ ct }) => {
          if (!this._matchesOverviewFilter(ct, modFilter)) return false;
          if (!q) return true;
          return `${ct.title} ${ct.format} ${ct.bound?.path || ""}`.toLowerCase().includes(q);
        })
        .slice(0, 6);
      if (closedFiltered.length > 0) {
        closedWrap.style.display = "block";
        closedList.innerHTML = closedFiltered.map(({ ct, origIdx }) => {
          const vis = this.getTabVisualMeta(ct);
          return `
            <button type="button" class="tab-overview-item is-closed-item" data-overview-reopen-idx="${origIdx}">
              <span class="tab-menu-dot ${escapeXml(vis.kind)}" style="opacity:.55;"></span>
              <span class="tab-overview-title">${escapeXml(ct.title)}</span>
              <span class="tab-ov-time">${formatRelativeTimeZh(ct.closedAt)}</span>
              <span class="tab-overview-badge">${escapeXml(vis.badge)}</span>
            </button>
          `;
        }).join("");
      } else {
        closedWrap.style.display = "none";
        closedList.innerHTML = "";
      }
    }

    const reopenBtn = document.getElementById("tab-action-reopen");
    if (reopenBtn) reopenBtn.disabled = this.closedTabs.length === 0;
    this._syncTabDirtyBadge();
  },

  openTabContextMenu(tabId, x, y) {
    const menu = document.getElementById("tab-context-menu");
    const tab = this.tabs.find(t => t.id === tabId);
    if (!menu || !tab) return;
    this.hideTabHoverPreview();
    this._contextTabId = tabId;
    this._contextGroupId = null;
    const idx = this.tabs.findIndex(t => t.id === tabId);
    const hasLeftUnpinned = this.tabs.slice(0, idx).some(t => !t.pinned);
    const hasRightUnpinned = this.tabs.slice(idx + 1).some(t => !t.pinned);
    const hasOtherUnpinned = this.tabs.some(t => t.id !== tabId && !t.pinned);
    const hasAnyUnpinned = this.tabs.some(t => !t.pinned);
    const hasDirty = this.tabs.some(t => t.dirty);
    const curGrp = this.getTabGroup(tab.groupId);
    const existingGroupBtns = this.tabGroups
      .filter(g => g.id !== tab.groupId)
      .slice(0, 5)
      .map(g => `<button type="button" data-ctx-act="add-to-group" data-ctx-group="${escapeXml(g.id)}"><span class="ctx-grp-row"><span class="ctx-grp-dot" data-group-color="${escapeXml(g.color)}"></span><span>加入「${escapeXml(g.name)}」</span></span></button>`)
      .join("");

    menu.innerHTML = `
      <button type="button" data-ctx-act="rename"><span>重命名页签</span><span class="tb-menu-kbd">双击</span></button>
      <button type="button" data-ctx-act="pin"><span>${tab.pinned ? "取消固定页签" : "固定页签"}</span></button>
      <button type="button" data-ctx-act="split"><span>${this.splitTabId === tabId ? "关闭右侧分屏对照" : "右侧分屏对照打开"}</span><span class="tb-menu-kbd">Alt+\\</span></button>
      <button type="button" data-ctx-act="duplicate"><span>复制页签为副本</span></button>
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="new-group"><span>加入新建彩色分组…</span></button>
      ${existingGroupBtns}
      ${curGrp ? `<button type="button" data-ctx-act="remove-group"><span>移出分组「${escapeXml(curGrp.name)}」</span></button>` : ""}
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="save"><span>保存此页签</span><span class="tb-menu-kbd">⌘S</span></button>
      <button type="button" data-ctx-act="save-all" ${hasDirty ? "" : "disabled"}><span>保存全部未保存页签</span><span class="tb-menu-kbd">⌘⌥S</span></button>
      <button type="button" data-ctx-act="copy-path"><span>${tab.bound?.path ? "复制文件路径" : "复制文档标题"}</span></button>
      ${tab.bound?.path && window.__airNativeDesktop ? `<button type="button" data-ctx-act="reveal"><span>在文件夹中显示</span></button>` : ""}
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="sort-type"><span>按类型整理全部页签</span></button>
      <button type="button" data-ctx-act="sort-title"><span>按标题 A-Z 排序页签</span></button>
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="close" class="danger"><span>关闭页签</span><span class="tb-menu-kbd">Alt+W</span></button>
      <button type="button" data-ctx-act="close-left" ${hasLeftUnpinned ? "" : "disabled"}><span>关闭左侧页签</span></button>
      <button type="button" data-ctx-act="close-right" ${hasRightUnpinned ? "" : "disabled"}><span>关闭右侧页签</span></button>
      <button type="button" data-ctx-act="close-others" ${hasOtherUnpinned ? "" : "disabled"}><span>关闭其他页签</span></button>
      <button type="button" data-ctx-act="close-all" ${hasAnyUnpinned ? "" : "disabled"} class="danger"><span>关闭全部未固定页签</span></button>
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="reopen" ${this.closedTabs.length ? "" : "disabled"}><span>恢复刚关闭的页签</span><span class="tb-menu-kbd">⌘⇧T</span></button>
    `;

    this._positionContextMenu(menu, x, y);
  },

  openGroupContextMenu(groupId, x, y) {
    const menu = document.getElementById("tab-context-menu");
    const grp = this.getTabGroup(groupId);
    if (!menu || !grp) return;
    this.hideTabHoverPreview();
    this._contextTabId = null;
    this._contextGroupId = groupId;
    const members = this.tabs.filter(t => t.groupId === groupId);
    const hasDirty = members.some(t => t.dirty);

    menu.innerHTML = `
      <div class="tb-menu-section-title">分组：${escapeXml(grp.name)} (${members.length})</div>
      <button type="button" data-ctx-act="group-edit"><span>重命名与更换颜色…</span></button>
      <button type="button" data-ctx-act="group-toggle"><span>${grp.collapsed ? "展开组内页签" : "折叠组内页签"}</span></button>
      <button type="button" data-ctx-act="group-new-doc"><span>在组内新建空白文字文档</span></button>
      <button type="button" data-ctx-act="group-save-all" ${hasDirty ? "" : "disabled"}><span>保存组内未保存页签</span></button>
      <div class="tb-menu-sep"></div>
      <button type="button" data-ctx-act="group-ungroup"><span>取消分组（保留页签）</span></button>
      <button type="button" data-ctx-act="group-close" class="danger"><span>关闭整组页签</span></button>
    `;

    this._positionContextMenu(menu, x, y);
  },

  _positionContextMenu(menu, x, y) {
    menu.classList.add("open");
    const mw = menu.offsetWidth || 218;
    const mh = menu.offsetHeight || 320;
    const left = Math.min(window.innerWidth - mw - 10, Math.max(8, x));
    const top = Math.min(window.innerHeight - mh - 10, Math.max(8, y));
    menu.style.left = `${left}px`;
    menu.style.top = `${top}px`;
  },

  closeTabContextMenu() {
    const menu = document.getElementById("tab-context-menu");
    if (menu) menu.classList.remove("open");
    this._contextTabId = null;
    this._contextGroupId = null;
  },

  bindTabBarControls() {
    const listEl = document.getElementById("doc-tab-list");
    const ctxMenu = document.getElementById("tab-context-menu");
    const overviewList = document.getElementById("tab-overview-list");
    const overviewClosedList = document.getElementById("tab-overview-closed-list");
    const overviewSearch = document.getElementById("tab-overview-search");
    const vSearch = document.getElementById("doc-tab-vertical-search");
    const vResizer = document.getElementById("doc-tab-v-resizer");

    if (listEl) {
      // Smooth horizontal scroll via mouse wheel (in horizontal mode)
      listEl.addEventListener("wheel", (e) => {
        this.hideTabHoverPreview();
        if (this.tabBarLayout === "horizontal" && Math.abs(e.deltaY) > Math.abs(e.deltaX) && listEl.scrollWidth > listEl.clientWidth) {
          e.preventDefault();
          listEl.scrollLeft += e.deltaY;
        }
      }, { passive: false });

      listEl.addEventListener("scroll", () => this.updateTabOverflowMasks(), { passive: true });
      if (typeof ResizeObserver !== "undefined") {
        new ResizeObserver(() => this.updateTabOverflowMasks()).observe(listEl);
      }

      // Hover live preview card
      listEl.addEventListener("mouseover", (e) => {
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) {
          this.hideTabHoverPreview();
          return;
        }
        const tabId = tabEl.getAttribute("data-tab-id");
        if (tabId && tabId !== this._hoverTabId) {
          this.scheduleTabHoverPreview(tabId, tabEl);
        }
      });
      listEl.addEventListener("mouseleave", () => this.hideTabHoverPreview());
      listEl.addEventListener("mousedown", () => this.hideTabHoverPreview());

      // Click to toggle group, close tab, or activate tab
      listEl.addEventListener("click", (e) => {
        const groupPill = e.target.closest?.(".doc-tab-group-pill[data-group-id]");
        if (groupPill) {
          e.stopPropagation();
          this.toggleTabGroupCollapsed(groupPill.getAttribute("data-group-id"));
          return;
        }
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

      // Double-click tab title -> inline rename; double-click empty strip -> new blank tab
      listEl.addEventListener("dblclick", (e) => {
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (tabEl && !e.target.closest?.("[data-tab-close]")) {
          e.stopPropagation();
          this.startInlineTabRename(tabEl.getAttribute("data-tab-id"));
          return;
        }
        if (e.target === listEl) {
          const mod = this.activeModule === "templates" ? "word" : this.activeModule;
          this.createBlankDocument(mod);
        }
      });

      // Right-click context menu on tab OR group pill
      listEl.addEventListener("contextmenu", (e) => {
        const groupPill = e.target.closest?.(".doc-tab-group-pill[data-group-id]");
        if (groupPill) {
          e.preventDefault();
          this.closeAllDropdowns();
          this.openGroupContextMenu(groupPill.getAttribute("data-group-id"), e.clientX, e.clientY);
          return;
        }
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        e.preventDefault();
        this.closeAllDropdowns();
        this.openTabContextMenu(tabEl.getAttribute("data-tab-id"), e.clientX, e.clientY);
      });

      // Drag-and-drop tab reordering & dropping onto group pills
      listEl.addEventListener("dragstart", (e) => {
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        this.hideTabHoverPreview();
        this._dragTabId = tabEl.getAttribute("data-tab-id");
        tabEl.classList.add("dragging");
        if (e.dataTransfer) {
          e.dataTransfer.effectAllowed = "move";
          e.dataTransfer.setData("text/plain", this._dragTabId);
        }
      });

      listEl.addEventListener("dragover", (e) => {
        if (!this._dragTabId) return;
        const groupPill = e.target.closest?.(".doc-tab-group-pill[data-group-id]");
        if (groupPill) {
          e.preventDefault();
          listEl.querySelectorAll(".drop-before, .drop-after, .drop-into-group").forEach(el => el.classList.remove("drop-before", "drop-after", "drop-into-group"));
          groupPill.classList.add("drop-into-group");
          return;
        }
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        const targetId = tabEl.getAttribute("data-tab-id");
        if (targetId === this._dragTabId) return;
        e.preventDefault();
        listEl.querySelectorAll(".drop-before, .drop-after, .drop-into-group").forEach(el => el.classList.remove("drop-before", "drop-after", "drop-into-group"));
        const rect = tabEl.getBoundingClientRect();
        const after = this.tabBarLayout === "vertical"
          ? (e.clientY - rect.top) > rect.height / 2
          : (e.clientX - rect.left) > rect.width / 2;
        tabEl.classList.add(after ? "drop-after" : "drop-before");
      });

      listEl.addEventListener("dragleave", (e) => {
        e.target.closest?.(".doc-tab[data-tab-id]")?.classList.remove("drop-before", "drop-after");
        e.target.closest?.(".doc-tab-group-pill[data-group-id]")?.classList.remove("drop-into-group");
      });

      listEl.addEventListener("drop", (e) => {
        if (!this._dragTabId) return;
        const dragId = this._dragTabId;
        this._dragTabId = null;
        listEl.querySelectorAll(".dragging, .drop-before, .drop-after, .drop-into-group").forEach(el => el.classList.remove("dragging", "drop-before", "drop-after", "drop-into-group"));

        const groupPill = e.target.closest?.(".doc-tab-group-pill[data-group-id]");
        if (groupPill) {
          e.preventDefault();
          e.stopPropagation();
          this.addTabToGroup(dragId, groupPill.getAttribute("data-group-id"));
          return;
        }
        const tabEl = e.target.closest?.(".doc-tab[data-tab-id]");
        if (!tabEl) return;
        e.preventDefault();
        e.stopPropagation();
        const targetId = tabEl.getAttribute("data-tab-id");
        const rect = tabEl.getBoundingClientRect();
        const after = this.tabBarLayout === "vertical"
          ? (e.clientY - rect.top) > rect.height / 2
          : (e.clientX - rect.left) > rect.width / 2;
        this.reorderTab(dragId, targetId, after);
      });

      listEl.addEventListener("dragend", () => {
        this._dragTabId = null;
        listEl.querySelectorAll(".dragging, .drop-before, .drop-after, .drop-into-group").forEach(el => el.classList.remove("dragging", "drop-before", "drop-after", "drop-into-group"));
      });
    }

    // Left/Right horizontal overflow scroll arrows
    document.getElementById("tab-scroll-left")?.addEventListener("click", () => {
      listEl?.scrollBy({ left: -240, behavior: "smooth" });
    });
    document.getElementById("tab-scroll-right")?.addEventListener("click", () => {
      listEl?.scrollBy({ left: 240, behavior: "smooth" });
    });

    // Split View & Vertical Layout utility buttons
    document.getElementById("tab-btn-split")?.addEventListener("click", () => this.toggleSplitView());
    document.getElementById("tab-btn-layout")?.addEventListener("click", () => this.toggleTabBarLayout());

    // Vertical sidebar search filter & drag resizer
    vSearch?.addEventListener("input", () => {
      this._verticalTabQuery = vSearch.value || "";
      this.renderTabBar();
    });
    vResizer?.addEventListener("mousedown", (e) => {
      if (this.tabBarLayout !== "vertical") return;
      e.preventDefault();
      vResizer.classList.add("dragging");
      const startX = e.clientX;
      const startW = this.tabVerticalWidth || 232;
      const onMove = (ev) => {
        const nextW = Math.max(180, Math.min(340, startW + (ev.clientX - startX)));
        this.tabVerticalWidth = nextW;
        document.getElementById("workspace-stage")?.style.setProperty("--vtab-width", `${nextW}px`);
      };
      const onUp = () => {
        vResizer.classList.remove("dragging");
        window.removeEventListener("mousemove", onMove);
        window.removeEventListener("mouseup", onUp);
        this.scheduleWorkspaceSave();
      };
      window.addEventListener("mousemove", onMove);
      window.addEventListener("mouseup", onUp);
    });

    // Context menu handler (Tab & Group actions)
    if (ctxMenu) {
      ctxMenu.addEventListener("click", async (e) => {
        const btn = e.target.closest?.("[data-ctx-act]");
        if (!btn || btn.disabled) return;
        const act = btn.getAttribute("data-ctx-act");
        const targetGroup = btn.getAttribute("data-ctx-group") || "";
        const tabId = this._contextTabId;
        const groupId = this._contextGroupId;
        this.closeTabContextMenu();

        if (groupId) {
          if (act === "group-edit") this.openTabGroupModal({ mode: "edit", groupId });
          else if (act === "group-toggle") this.toggleTabGroupCollapsed(groupId);
          else if (act === "group-new-doc") {
            this.createBlankDocument("word");
            if (this.activeTabId) this.addTabToGroup(this.activeTabId, groupId);
          } else if (act === "group-save-all") {
            const ids = this.tabs.filter(t => t.groupId === groupId && t.dirty).map(t => t.id);
            const n = await this.saveTabsList(ids);
            showToast(`已保存组内 ${n} 个未保存页签`);
          } else if (act === "group-ungroup") this.ungroupTabs(groupId);
          else if (act === "group-close") this.closeTabGroup(groupId);
          return;
        }

        if (!tabId) return;
        if (act === "rename") this.startInlineTabRename(tabId);
        else if (act === "pin") this.togglePinTab(tabId);
        else if (act === "split") {
          if (this.splitTabId === tabId) this.closeSplitView();
          else this.openSplitView(tabId);
        } else if (act === "duplicate") this.duplicateTab(tabId);
        else if (act === "new-group") this.openTabGroupModal({ mode: "create", tabId });
        else if (act === "add-to-group" && targetGroup) this.addTabToGroup(tabId, targetGroup);
        else if (act === "remove-group") this.addTabToGroup(tabId, "");
        else if (act === "save") {
          this.activateTab(tabId);
          await this.saveCurrentDocument({ saveAs: false });
        } else if (act === "save-all") await this.saveAllDirtyTabs();
        else if (act === "copy-path") await this.copyTabPathOrTitle(tabId);
        else if (act === "reveal") await this.revealTabInFolder(tabId);
        else if (act === "sort-type") this.sortTabs("type");
        else if (act === "sort-title") this.sortTabs("title");
        else if (act === "close") this.closeTab(tabId);
        else if (act === "close-left") this.closeTabsToLeft(tabId);
        else if (act === "close-right") this.closeTabsToRight(tabId);
        else if (act === "close-others") this.closeOtherTabs(tabId);
        else if (act === "close-all") this.closeAllTabs();
        else if (act === "reopen") this.reopenClosedTab();
      });
    }

    document.addEventListener("click", (e) => {
      if (!e.target.closest?.("#tab-context-menu")) this.closeTabContextMenu();
    });

    if (overviewSearch) {
      overviewSearch.addEventListener("input", () => this.renderTabOverview(overviewSearch.value));
    }
    document.getElementById("tab-overview-filters")?.addEventListener("click", (e) => {
      const pill = e.target.closest?.("[data-ov-filter]");
      if (!pill) return;
      this._overviewFilter = pill.getAttribute("data-ov-filter") || "all";
      document.querySelectorAll("#tab-overview-filters [data-ov-filter]").forEach(el => el.classList.toggle("active", el === pill));
      this.renderTabOverview();
    });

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

    if (overviewClosedList) {
      overviewClosedList.addEventListener("click", (e) => {
        const btn = e.target.closest?.("[data-overview-reopen-idx]");
        if (!btn) return;
        const idx = Number(btn.getAttribute("data-overview-reopen-idx"));
        this.closeAllDropdowns();
        this.reopenClosedTabAt(idx);
      });
    }

    document.getElementById("tab-menu-open-files")?.addEventListener("click", () => this.triggerOpenFile());
    document.getElementById("tab-menu-gallery")?.addEventListener("click", () => this.switchModule("templates"));
    document.getElementById("tab-action-mru")?.addEventListener("click", () => { this.closeAllDropdowns(); this.openTabSwitcher(); });
    document.getElementById("tab-action-save-all")?.addEventListener("click", () => { this.closeAllDropdowns(); this.saveAllDirtyTabs(); });
    document.getElementById("tab-action-sort-type")?.addEventListener("click", () => { this.closeAllDropdowns(); this.sortTabs("type"); });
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
      this.captureActiveTabState({ passive: true });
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
        groupId: t.groupId || "",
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
        t.snapshot?.largeSheet ||
        t.snapshot?.state?.sheets?.some?.(s => s?.isBig)
      );
      const needsSnapshot = !isBig && t.snapshot && (!item.bound.path || item.dirty || item.userEdited);
      if (needsSnapshot && usedSnapBytes < MAX_TOTAL_SNAP) {
        try {
          const { undoStack: _u, redoStack: _r, ...compactSnap } = t.snapshot;
          const snapStr = JSON.stringify(compactSnap);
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
      tabBarLayout: this.tabBarLayout || "horizontal",
      tabVerticalWidth: this.tabVerticalWidth || 232,
      tabGroups: (this.tabGroups || []).map(g => ({
        id: g.id,
        name: g.name,
        color: g.color,
        collapsed: !!g.collapsed
      })),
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

    // Keep compact localStorage mirror (with automatic lite fallback on QuotaExceededError)
    const writeLiteToLocalStorage = () => {
      try {
        const lite = {
          ...payload,
          openTabs: payload.openTabs.map(({ draftSnapshot, ...rest }) => rest)
        };
        localStorage.setItem(WORKSPACE_STATE_KEY, JSON.stringify(lite));
      } catch (_) {}
    };
    try {
      if (jsonStr.length <= 1.8 * 1024 * 1024) {
        localStorage.setItem(WORKSPACE_STATE_KEY, jsonStr);
      } else {
        writeLiteToLocalStorage();
      }
    } catch (_) {
      writeLiteToLocalStorage();
    }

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
            if (st.groupId && !restoredTab.pinned) restoredTab.groupId = st.groupId;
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

        // Restore persisted collapsible color tab groups & vertical layout
        if (Array.isArray(savedState?.tabGroups) && savedState.tabGroups.length > 0) {
          this.tabGroups = savedState.tabGroups
            .filter(g => g && g.id)
            .map(g => ({
              id: String(g.id),
              name: String(g.name || "分组").slice(0, 18),
              color: normalizeGroupColor(g.color),
              collapsed: !!g.collapsed
            }));
          this._groupSeq = Math.max(this._groupSeq, this.tabGroups.length + 1);
          this.pruneEmptyTabGroups();
          this.tabs = normalizeTabOrderWithGroups(this.tabs, this.tabGroups);
        }
        if (savedState?.tabBarLayout === "vertical" || savedState?.tabBarLayout === "horizontal") {
          this.tabBarLayout = savedState.tabBarLayout;
          if (Number(savedState.tabVerticalWidth) >= 180) {
            this.tabVerticalWidth = Math.min(340, Number(savedState.tabVerticalWidth));
          }
          this.applyTabBarLayout();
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
      if (window.__airNativeDesktop) {
        this._pendingDrainAfterRestore = false;
        this.drainPendingExternalFiles();
      }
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
        const extMap = { sql: ".sql", json: ".json", yaml: ".yaml", xml: ".xml", toml: ".toml", conf: ".conf" };
        const descMap = { sql: "SQL 脚本源码", json: "JSON 结构化数据", yaml: "YAML 配置", xml: "XML 文档", toml: "TOML 配置", conf: "配置文件" };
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
    const boundFmt = String(bound.format || "").toLowerCase();
    const READONLY_IMPORT_FMTS = new Set(["doc", "docm", "xls", "xlsm", "ppt", "pptm", "odt", "ods", "odp"]);

    // Never overwrite streaming big files, legacy Office 97-2003 binaries, or VBA macro-enabled OOXML in place!
    if (!saveAs) {
      if (mod === "word" && WordStudio._bigText) {
        showToast("大文件流式预览模式为保护源文件不被截断，请选择另存为", "i");
        this.openSaveAsModal();
        return;
      }
      if (mod === "excel" && ExcelStudio.isLargeSheetMode?.() && bound.path) {
        showToast("百万行流式模式为保护源数据文件，请选择另存为导出路径", "i");
        this.openSaveAsModal();
        return;
      }
      if (READONLY_IMPORT_FMTS.has(boundFmt)) {
        showToast(`为保护原始 .${boundFmt} 旧版/含宏文件不被覆盖，已为您打开另存为标准格式`, "i");
        this.openSaveAsModal();
        return;
      }
    }

    const formats = this.getSaveFormatsForModule(mod);
    const validBoundFmt = boundFmt && formats.some(f => f.fmt === boundFmt) ? boundFmt : "";
    const chosenFmt = format || (!saveAs && validBoundFmt ? validBoundFmt : formats[0]?.fmt) || "";
    const directPath = (!saveAs && bound.path && validBoundFmt && (!format || format === validBoundFmt)) ? bound.path : "";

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
      .replace(/\.(docx|doc|docm|odt|xlsx|xls|xlsm|ods|pptx|ppt|pptm|odp|pdf|md|markdown|csv|tsv|json|jsonc|jsonl|yaml|yml|xml|toml|ini|env|properties|cfg|conf|sql|rtf|txt|html|htm)$/i, "")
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
          if (!this._pendingFileListenersBound) {
            this._pendingFileListenersBound = true;
            let lastCheck = 0;
            const checkPending = () => {
              const now = Date.now();
              if (now - lastCheck < 250) return;
              lastCheck = now;
              this.drainPendingExternalFiles();
            };
            window.addEventListener("focus", checkPending);
            document.addEventListener("visibilitychange", () => {
              if (document.visibilityState === "visible") checkPending();
            });
            if (info.os === "linux") {
              setInterval(() => this.drainPendingExternalFiles(), 1500);
            }
          }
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

  async drainPendingExternalFiles() {
    if (!window.__airNativeDesktop) return 0;
    if (this._restoringWorkspace) {
      this._pendingDrainAfterRestore = true;
      return 0;
    }
    if (this._drainingPendingFiles) {
      this._pendingDrainQueued = true;
      return 0;
    }
    this._drainingPendingFiles = true;
    let openedTotal = 0;
    try {
      do {
        this._pendingDrainQueued = false;
        let paths = [];
        try {
          const resp = await fetch("/api/native-pending-files", { method: "POST" });
          if (resp.ok) {
            const data = await resp.json();
            paths = Array.isArray(data?.paths) ? data.paths.filter(Boolean) : [];
          }
        } catch (_) {
          break;
        }
        if (paths.length === 0) break;
        for (const p of paths) {
          const existing = this.findTabByPath(p);
          if (existing) {
            this.activateTab(existing.id, { pulse: true });
            openedTotal++;
            continue;
          }
          try {
            const r = await fetch("/api/native-open-path", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ path: p })
            });
            const ok = await this.handleNativeOpenResponse(r, {
              silentToast: paths.length > 1,
              activate: true
            });
            if (ok) openedTotal++;
          } catch (_) {}
        }
        if (paths.length > 1 && openedTotal > 0) {
          showToast(`已从系统打开 ${openedTotal} 个本地文档`);
        }
      } while (this._pendingDrainQueued);
    } finally {
      this._drainingPendingFiles = false;
    }
    return openedTotal;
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
      || "1.13.4");
    const verMatch = rawText.match(/(\d+\.\d+\.\d+)/);
    const localVer = verMatch ? verMatch[1] : "1.13.4";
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
    // Multi-stage startup check delays for fast (~1.5s) and slow networks (~25s)
    const startupRetryDelays = [1500, 3200, 5800, 9500, 15000, 24000];
    let startupStage = 0;
    let bgWatchTimer = null;
    let bgErrorRetries = 0;
    let bgPolls = 0;

    const clearBgWatch = () => {
      if (bgWatchTimer) {
        clearTimeout(bgWatchTimer);
        bgWatchTimer = null;
      }
    };

    const scheduleBgWatch = (delayMs, action = "status") => {
      clearBgWatch();
      bgWatchTimer = setTimeout(() => {
        bgWatchTimer = null;
        if (action === "predownload") {
          fetch("/api/update/predownload", { method: "POST" })
            .then(r => (r.ok ? r.json() : null))
            .then(st => {
              if (st) processStatus(st);
              else scheduleBgWatch(2500, "status");
            })
            .catch(() => scheduleBgWatch(5000, "status"));
          return;
        }
        pollStatus(action === "check");
      }, delayMs);
    };

    const processStatus = (st) => {
      if (!st) return;
      const isReady = Boolean(st.hasUpdate && st.latestManifest && st.downloadState === "ready" && st.verifiedSha256);

      if (isReady) {
        clearBgWatch();
        bgErrorRetries = 0;
        bgPolls = 0;
        // Only pop up the restart prompt AFTER the installer is silently downloaded & SHA-256 verified!
        this.handleUpdateStatus(st, { proactive: true });
        return;
      }

      // Never pop up a modal while checking or downloading silently in background
      this.handleUpdateStatus(st, { proactive: false });

      if (st.hasUpdate && st.latestManifest) {
        const key = this.getUpdateIdentityKey(st);
        let skipped = false;
        try { skipped = Boolean(key && localStorage.getItem(SKIPPED_UPDATE_KEY) === key); } catch (_) {}
        if (skipped) {
          clearBgWatch();
          return;
        }
        if (st.downloadState === "downloading" || st.downloadState === "applying") {
          if (bgPolls < 240) {
            bgPolls++;
            scheduleBgWatch(1500, "status");
          }
          return;
        }
        if (st.downloadState === "idle") {
          if (bgPolls < 240) {
            bgPolls++;
            scheduleBgWatch(600, "predownload");
          }
          return;
        }
        if (st.downloadState === "error") {
          if (bgErrorRetries < 2) {
            const backoffMs = bgErrorRetries === 0 ? 20000 : 60000;
            bgErrorRetries++;
            scheduleBgWatch(backoffMs, "predownload");
          }
          return;
        }
      }

      if ((!st.lastCheckedAt || st.checkError) && startupStage < startupRetryDelays.length) {
        const nextWait = startupRetryDelays[startupStage++];
        const shouldForce = Boolean(st.checkError) || startupStage === 4;
        scheduleBgWatch(nextWait, shouldForce ? "check" : "status");
      }
    };

    const pollStatus = async (forceRemoteCheck = false) => {
      try {
        const endpoint = forceRemoteCheck ? "/api/update/check" : "/api/update/status";
        const r = await fetch(endpoint, forceRemoteCheck ? { method: "POST" } : undefined);
        if (!r.ok) return;
        const st = await r.json();
        processStatus(st);
      } catch (_) {}
    };

    this._watchSilentUpdateReady = () => {
      bgErrorRetries = 0;
      bgPolls = 0;
      scheduleBgWatch(1200, "status");
    };

    setTimeout(() => pollStatus(false), startupRetryDelays[startupStage++]);
    setInterval(() => {
      lastActiveCheckMs = Date.now();
      bgErrorRetries = 0;
      bgPolls = 0;
      pollStatus(true);
    }, 30 * 60 * 1000);

    // Re-check gently when user returns to AirOffice window after >= 15 min
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible" && Date.now() - lastActiveCheckMs > 15 * 60 * 1000) {
        lastActiveCheckMs = Date.now();
        bgErrorRetries = 0;
        bgPolls = 0;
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
    const isDesktop = !!window.__airNativeDesktop;
    const hasUpdate = !!(st.hasUpdate && st.latestManifest);
    const isReady = hasUpdate && st.downloadState === "ready" && !!st.verifiedSha256;
    const isDownloading = hasUpdate && st.downloadState === "downloading";
    const pct = Math.max(0, Math.min(100, Number(st.progressPct || 0)));
    const localVer = st.localVersion || "1.13.4";
    const remoteVer = st.latestManifest?.version || localVer;

    const btn = document.getElementById("btn-cloud-update");
    if (btn) {
      if (isReady) {
        btn.textContent = `✦ 重启升级 v${remoteVer}`;
        btn.title = `新版本 v${remoteVer} 已在后台静默下载并校验完成，点击立即重启升级`;
        btn.style.background = "hsla(154, 52%, 34%, 0.14)";
        btn.style.borderColor = "hsla(154, 52%, 34%, 0.42)";
        btn.style.color = "var(--status-ok)";
        btn.style.fontWeight = "600";
      } else if (hasUpdate && !isDesktop) {
        btn.textContent = `✦ 有新版本 v${remoteVer}`;
        btn.title = `发现新版本 v${remoteVer}`;
        btn.style.background = "hsla(154, 52%, 34%, 0.14)";
        btn.style.borderColor = "hsla(154, 52%, 34%, 0.42)";
        btn.style.color = "var(--status-ok)";
        btn.style.fontWeight = "600";
      } else if (isDownloading) {
        // Stay completely quiet & unobtrusive in status bar while silently downloading in background
        btn.textContent = `v${localVer}`;
        btn.title = `后台正在静默拉取新版本 v${remoteVer} (${pct}%)，拉取完成后将提示您重启`;
        btn.style.background = "";
        btn.style.borderColor = "";
        btn.style.color = "";
        btn.style.fontWeight = "";
      } else {
        btn.textContent = `v${localVer}`;
        btn.title = hasUpdate ? `新版本 v${remoteVer} 后台准备中，点击查看详情` : "版本信息与更新";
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
    if (brandVer) brandVer.textContent = `v${localVer}`;
    const showReadyHighlight = isDesktop ? isReady : hasUpdate;
    if (brandBtn) brandBtn.classList.toggle("has-update", showReadyHighlight);
    if (brandUpdItem) brandUpdItem.classList.toggle("has-update", showReadyHighlight);
    if (brandUpdPill) {
      if (isReady) {
        brandUpdPill.textContent = `✦ 重启升级 v${remoteVer}`;
      } else if (isDownloading) {
        brandUpdPill.textContent = `后台拉取 ${pct}%`;
      } else if (hasUpdate) {
        brandUpdPill.textContent = isDesktop ? `准备中 v${remoteVer}` : `✦ v${remoteVer}`;
      } else {
        brandUpdPill.textContent = "已最新";
      }
    }

    if (!proactive || !hasUpdate) return;
    // Strict desktop silent-upgrade gate: NEVER pop up before background download + SHA-256 verification finishes!
    if (isDesktop && !isReady) return;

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

    // Trigger live background refresh without blocking modal opening (also triggers silent predownload if needed)
    if (!autoTriggered && !_skipBgRefresh) {
      const prevKey = this.getUpdateIdentityKey(st);
      const prevHas = Boolean(st?.hasUpdate);
      const prevReady = st?.downloadState === "ready" && !!st?.verifiedSha256;
      const prevState = st?.downloadState || "idle";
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
        const freshReady = fresh.downloadState === "ready" && !!fresh.verifiedSha256;
        const changed = Boolean(fresh.hasUpdate) !== prevHas
          || this.getUpdateIdentityKey(fresh) !== prevKey
          || freshReady !== prevReady
          || (fresh.downloadState || "idle") !== prevState
          || Boolean(fresh.applyOnQuit) !== prevQuit;
        if (isUpdateModalOpen && changed) {
          this.openCloudUpdateModal({ autoTriggered: false, prefetchedStatus: fresh, _skipBgRefresh: true });
        }
      });
    }

    const localVer = st?.localVersion || "1.13.4";
    const mf = st?.latestManifest || null;
    const remoteVer = mf?.version || localVer;
    const hasUpdate = !!st?.hasUpdate && !!mf;
    const updateKey = this.getUpdateIdentityKey(st);
    const recKey = st?.recommendedKey || "";
    const pkg = (recKey && mf?.packages?.[recKey]) ? mf.packages[recKey] : null;
    const sizeText = pkg?.sizeBytes ? formatBytesHuman(pkg.sizeBytes) : "";
    const isDesktop = !!window.__airNativeDesktop;
    const isReady = hasUpdate && st?.downloadState === "ready" && !!st?.verifiedSha256;
    const isDownloading = hasUpdate && st?.downloadState === "downloading";
    const initPct = Math.max(0, Math.min(100, Number(st?.progressPct || (isReady ? 100 : 0))));
    const applyOnQuit = !!st?.applyOnQuit;
    const canSilentSwap = st?.canSilentSwap !== false;

    const rawNotes = String(mf?.notes || "").trim();
    const notesLines = rawNotes
      ? rawNotes.split(/\r?\n|；|;/).map(s => s.trim()).filter(Boolean)
      : ["包含性能优化、功能增强与稳定性修复。"];
    const notesHtml = notesLines.map(line => `<div style="margin:2px 0;">• ${escapeXml(line.replace(/^[•\-*]\s*/, ""))}</div>`).join("");

    const updHeading = isReady
      ? "新版本已在后台下载完成，重启即可生效"
      : isDownloading
        ? `正在后台静默拉取新版本 v${remoteVer}`
        : "发现新版本可用";

    const updSubtitle = isReady
      ? "已完成 SHA-256 完整性校验 · 秒级重启切换，100% 保留所有打开记录、页签与草稿，旧包自动清理"
      : isDownloading
        ? "安装包正在后台静默下载校验，完成后自动提示您一键重启（您也可以继续正常办公）"
        : "后台静默下载并校验安装包，100% 保留所有打开记录与页签，旧包自动清理零残留";

    const heroHtml = hasUpdate
      ? `
        <div class="upd-hero has-update">
          <div>
            <div id="upd-hero-title" style="font-size:13.5px;font-weight:600;color:var(--ink-primary);">${escapeXml(updHeading)}</div>
            <div id="upd-hero-sub" style="font-size:11.5px;color:var(--ink-tertiary);margin-top:2px;">${escapeXml(updSubtitle)}</div>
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
        ${sizeText ? `<div class="upd-meta-row"><span>适配安装包：${escapeXml(pkg?.name || recKey)}</span><span id="upd-meta-status">${escapeXml(sizeText)} · ${isReady ? "✓ 已后台拉取并校验通过" : (isDownloading ? `后台拉取中 ${initPct}%` : "SHA-256 校验")}</span></div>` : ""}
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

    let liveModalPoll = null;
    let applyingNow = false;
    let readyNow = isReady;
    const stopLiveModalPoll = () => {
      if (liveModalPoll) {
        clearInterval(liveModalPoll);
        liveModalPoll = null;
      }
    };

    const modalTitle = hasUpdate
      ? (isReady ? `新版本 v${remoteVer} 已就绪，重启即可升级` : `AirOffice v${remoteVer} 更新`)
      : "版本更新";

    const primaryBtnLabel = isReady
      ? `立即重启升级至 v${escapeXml(remoteVer)}`
      : isDownloading
        ? `拉取完成后立即重启 (${initPct}%)`
        : `立即下载并重启升级`;

    openModal({
      title: modalTitle,
      modalClass: "modal-update",
      hideFooter: true,
      onClose: () => {
        stopLiveModalPoll();
        if (isDesktop && hasUpdate && !readyNow && !applyingNow) {
          this._watchSilentUpdateReady?.();
        }
      },
      bodyHtml: `
        <div style="display:flex;flex-direction:column;gap:12px;">
          ${heroHtml}
          <div class="upd-prog-wrap${isDownloading ? " visible" : ""}" id="upd-prog-wrap">
            <div class="upd-prog-track"><div class="upd-prog-fill" id="upd-prog-fill" style="width:${initPct}%"></div></div>
            <div class="upd-meta-row">
              <span id="upd-progress-row">${isDownloading ? "正在后台静默拉取安装包并校验 SHA-256..." : "正在保存当前记录并准备重启升级..."}</span>
              <span id="upd-progress-pct">${initPct}%</span>
            </div>
          </div>
          <div class="upd-actions-row">
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
              ${isDesktop && hasUpdate
                ? `<button type="button" class="btn btn-primary btn-sm" id="btn-run-seamless-upd">${primaryBtnLabel}</button>`
                : isDesktop
                  ? `<button type="button" class="btn btn-primary btn-sm" id="btn-run-seamless-upd">重新检查更新</button>`
                  : `<a class="btn btn-primary btn-sm" href="https://zhifuxue.github.io/airoffice/" target="_blank" rel="noopener" style="text-decoration:none;">前往下载新版 ↗</a>`
              }
              ${isDesktop && hasUpdate && canSilentSwap
                ? `<button type="button" class="btn btn-sm" id="btn-upd-on-quit">${isReady && applyOnQuit ? "稍后（退出时自动升级）" : "退出时自动升级"}</button>`
                : ""
              }
              ${!(isDesktop && hasUpdate && canSilentSwap && isReady)
                ? `<button type="button" class="btn btn-sm" id="btn-upd-later">${hasUpdate ? "稍后重启" : "关闭"}</button>`
                : ""
              }
            </div>
            <div style="display:flex;gap:6px;align-items:center;">
              ${hasUpdate ? `<button type="button" class="btn btn-sm btn-ghost" id="btn-upd-skip" style="font-size:11.5px;color:var(--ink-tertiary);">忽略此版本</button>` : ""}
              <a class="btn btn-sm btn-ghost" href="https://zhifuxue.github.io/airoffice/" target="_blank" rel="noopener" style="font-size:11.5px;text-decoration:none;">发布主页 ↗</a>
            </div>
          </div>
        </div>
      `,
      onMount: (body, close) => {

        // If user manually opened the modal while background download is still running, stream live progress smoothly!
        if (isDesktop && hasUpdate && !isReady) {
          if (st?.downloadState === "idle") {
            fetch("/api/update/predownload", { method: "POST" }).catch(() => {});
          }
          liveModalPoll = setInterval(async () => {
            if (applyingNow) return;
            try {
              const sr = await fetch("/api/update/status");
              if (!sr.ok) return;
              const s = await sr.json();
              this.handleUpdateStatus(s, { proactive: false });
              const p = Math.max(0, Math.min(100, Number(s?.progressPct || 0)));
              const progWrap = body.querySelector("#upd-prog-wrap");
              const progFill = body.querySelector("#upd-prog-fill");
              const progPct = body.querySelector("#upd-progress-pct");
              const progText = body.querySelector("#upd-progress-row");
              const runBtn = body.querySelector("#btn-run-seamless-upd");
              const metaSt = body.querySelector("#upd-meta-status");
              const heroT = body.querySelector("#upd-hero-title");
              const heroSub = body.querySelector("#upd-hero-sub");
              const modalTitleEl = document.getElementById("universal-modal-title");

              if (s?.downloadState === "downloading") {
                progWrap?.classList.add("visible");
                if (progFill) progFill.style.width = `${p}%`;
                if (progPct) progPct.textContent = `${p}%`;
                if (progText) progText.textContent = "正在后台静默拉取安装包并校验 SHA-256...";
                if (metaSt && sizeText) metaSt.textContent = `${sizeText} · 后台拉取中 ${p}%`;
                if (runBtn && !runBtn.disabled) runBtn.textContent = `拉取完成后立即重启 (${p}%)`;
              } else if (s?.downloadState === "ready" && !!s?.verifiedSha256) {
                readyNow = true;
                stopLiveModalPoll();
                if (progFill) progFill.style.width = "100%";
                if (progPct) progPct.textContent = "100%";
                if (progText) progText.textContent = "✓ 安装包已在后台下载并校验通过，随时可一键重启升级";
                if (metaSt && sizeText) metaSt.textContent = `${sizeText} · ✓ 已后台拉取并校验通过`;
                if (heroT) heroT.textContent = "新版本已在后台下载完成，重启即可生效";
                if (heroSub) heroSub.textContent = "已完成 SHA-256 完整性校验 · 秒级重启切换，100% 保留所有打开记录、页签与草稿，旧包自动清理";
                if (modalTitleEl) modalTitleEl.textContent = `新版本 v${remoteVer} 已就绪，重启即可升级`;
                if (runBtn && !runBtn.disabled) runBtn.textContent = `立即重启升级至 v${remoteVer}`;
              } else if (s?.downloadState === "error") {
                stopLiveModalPoll();
                progWrap?.classList.add("visible");
                if (progText) progText.textContent = `后台拉取暂未成功：${s.downloadError || "网络异常，可点击重试"}`;
                if (runBtn && !runBtn.disabled) runBtn.textContent = `重试拉取并升级`;
              }
            } catch (_) {}
          }, 400);
        }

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
          if (!hasUpdate) {
            runBtn.disabled = true;
            runBtn.textContent = "检查中...";
            try {
              const r = await fetch("/api/update/check", { method: "POST" });
              const fresh = r.ok ? await r.json() : null;
              if (fresh) {
                this._lastUpdateStatus = fresh;
                this.handleUpdateStatus(fresh, { proactive: false });
                if (fresh.hasUpdate) {
                  this.openCloudUpdateModal({ autoTriggered: false, prefetchedStatus: fresh, _skipBgRefresh: true });
                  return;
                }
                showToast("当前已是最新版本");
              }
            } catch (_) {
              showToast("无法连接更新源，请检查网络", "!");
            }
            runBtn.disabled = false;
            runBtn.textContent = "重新检查更新";
            return;
          }

          applyingNow = true;
          stopLiveModalPoll();
          runBtn.disabled = true;
          runBtn.textContent = readyNow ? "正在无感重启..." : "等待下载校验完成...";
          const progWrap = body.querySelector("#upd-prog-wrap");
          const progText = body.querySelector("#upd-progress-row");
          const progPct = body.querySelector("#upd-progress-pct");
          const progFill = body.querySelector("#upd-prog-fill");
          progWrap?.classList.add("visible");
          if (progText) {
            progText.textContent = readyNow
              ? "正在安全持久化所有打开记录与页签，准备秒级重启..."
              : "正在保存当前记录并等待后台安装包校验完成...";
          }
          if (readyNow) {
            if (progFill) progFill.style.width = "100%";
            if (progPct) progPct.textContent = "100%";
          }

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
                progText.textContent = pct >= 100 ? "SHA-256 校验通过，正在无感替换并自动重启..." : "正在拉取安装包并校验签名...";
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
              applyingNow = false;
              runBtn.disabled = false;
              runBtn.textContent = "重试升级";
              if (progText) progText.textContent = `更新失败：${res?.error || "网络异常"}`;
              showToast(`更新失败：${res?.error || "请检查网络"}`, "!");
            }
          } catch (_) {
            clearInterval(poll);
            applyingNow = false;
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
        if (e.target.closest("button") && !e.target.closest("select, input") && !e.target.closest("[data-overview-close], [data-ov-filter], [data-keep-open]")) {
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
    document.getElementById("btn-brand-default-apps")?.addEventListener("click", () => this.setAsDefaultOfficeApps());
    document.getElementById("btn-set-default-apps")?.addEventListener("click", () => this.setAsDefaultOfficeApps());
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
      if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && key === "k") {
        e.preventDefault();
        this.openCommandPalette();
      } else if ((e.metaKey || e.ctrlKey) && !e.shiftKey && key === "p") {
        if (this.activeModule === "word") {
          WordStudio.ensureEditorSyncedFromSource?.();
        }
      } else if ((e.metaKey || e.ctrlKey) && !e.shiftKey && key === "0") {
        e.preventDefault();
        this.switchModule("templates");
      } else if ((e.metaKey || e.ctrlKey) && key === "o") {
        e.preventDefault();
        this.triggerOpenFile();
      } else if ((e.metaKey || e.ctrlKey) && !e.shiftKey && !e.altKey && key === "e") {
        e.preventDefault();
        this.openTabSwitcher();
      } else if ((e.metaKey || e.ctrlKey) && e.altKey && key === "s") {
        e.preventDefault();
        this.saveAllDirtyTabs();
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
      } else if (e.ctrlKey && !e.metaKey && !e.altKey && e.key === "Tab") {
        if (this.tabs.length > 1) {
          e.preventDefault();
          const curIdx = this.tabs.findIndex(t => t.id === this.activeTabId);
          const delta = e.shiftKey ? -1 : 1;
          const nextIdx = curIdx === -1 ? 0 : (curIdx + delta + this.tabs.length) % this.tabs.length;
          this.activateTab(this.tabs[nextIdx].id);
        }
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && e.key === "ArrowLeft") {
        e.preventDefault();
        this.navigateBack();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && e.key === "ArrowRight") {
        e.preventDefault();
        this.navigateForward();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && (key === "`" || e.code === "Backquote")) {
        e.preventDefault();
        this.switchToPreviousMruTab();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && key === "q") {
        e.preventDefault();
        this.openTabSwitcher();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && (key === "\\" || e.code === "Backslash")) {
        e.preventDefault();
        this.toggleSplitView();
      } else if (e.altKey && !e.metaKey && !e.ctrlKey && key === "v") {
        e.preventDefault();
        this.toggleTabBarLayout();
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
        this.hideTabHoverPreview();
        if (document.getElementById("ppt-presenter-overlay")?.classList.contains("open")) {
          return;
        }
        if (document.getElementById("universal-modal")?.classList.contains("open")) {
          e.preventDefault();
          closeModal();
          return;
        }
        if (document.getElementById("cmd-modal")?.classList.contains("open")) {
          e.preventDefault();
          this.closeCommandPalette();
          return;
        }
        if (this._switcherOpen) {
          e.preventDefault();
          this.closeTabSwitcher();
          return;
        }
        const hadMenus = Boolean(
          document.querySelector(".tb-dropdown.open") ||
          document.getElementById("tab-context-menu")?.classList.contains("open") ||
          document.getElementById("ppt-context-menu")?.classList.contains("open") ||
          document.getElementById("word-slash-menu")?.classList.contains("open")
        );
        this.closeAllDropdowns();
        this.closeTabContextMenu();
        document.getElementById("ppt-context-menu")?.classList.remove("open");
        WordStudio.closeSlashMenu?.();
        if (hadMenus) return;

        WordStudio.closeFindBar?.();
        ExcelStudio.closeFindBar?.();
        PptStudio.closeFindBar?.();
        PdfStudio.closeFindBar?.();
        if (WordStudio.state?.structuredFullscreen) {
          WordStudio.toggleStructuredFullscreen(false);
          return;
        }
        document.getElementById("app-shell")?.classList.remove("zen-mode");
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
      PdfStudio.state.zoom = scale;
      const vp = document.getElementById("pdf-pages-viewport");
      if (vp) vp.style.zoom = next === 100 ? "" : String(scale);
    }
  },

  getEffectiveRailModule(mod = this.activeModule) {
    if (mod !== "word") return mod;
    const wm = WordStudio.state?.mode || "wysiwyg";
    if (wm === "json") return "json";
    if (wm === "split-md" || wm === "raw-md") return "md";
    return "word";
  },

  syncRailVisualForWordMode() {
    if (this.activeModule !== "word") return;
    const eff = this.getEffectiveRailModule("word");
    document.querySelectorAll(".rail-btn[data-module]").forEach(b => {
      b.classList.toggle("active", b.getAttribute("data-module") === eff);
    });
    const pill = document.getElementById("active-module-pill");
    if (pill && MODULE_META[eff]) {
      pill.textContent = MODULE_META[eff].label;
      pill.className = `module-pill ${MODULE_META[eff].cls}`;
    }
    const wordSec = document.getElementById("studio-word");
    if (wordSec) {
      wordSec.classList.toggle("studio-mode-md", eff === "md");
      wordSec.classList.toggle("studio-mode-json", eff === "json");
      wordSec.classList.toggle("studio-mode-word", eff === "word");
    }
    const activeTab = this.getActiveTab();
    if (activeTab && activeTab.module === "word") {
      activeTab.format = this.inferTabFormat("word", activeTab.bound?.format || activeTab.format);
      this.renderTabBar();
    }
  },

  applyStudioView(mod) {
    const resolvedMod = (mod === "md" || mod === "json") ? "word" : mod;
    if (!MODULE_META[resolvedMod]) return;
    this.closeAllDropdowns();
    this.closeTabContextMenu();
    this.hideTabHoverPreview();
    WordStudio.closeSlashMenu?.();
    if (resolvedMod !== "word" && WordStudio.state?.structuredFullscreen) {
      WordStudio.toggleStructuredFullscreen(false);
    }
    this.activeModule = resolvedMod;
    const effRail = this.getEffectiveRailModule(resolvedMod);

    document.querySelectorAll(".rail-btn[data-module]").forEach(b => {
      b.classList.toggle("active", b.getAttribute("data-module") === effRail);
    });
    document.querySelectorAll(".studio-view").forEach(v => {
      v.classList.toggle("active", v.id === `studio-${resolvedMod}`);
    });
    const wordSec = document.getElementById("studio-word");
    if (wordSec && resolvedMod === "word") {
      wordSec.classList.toggle("studio-mode-md", effRail === "md");
      wordSec.classList.toggle("studio-mode-json", effRail === "json");
      wordSec.classList.toggle("studio-mode-word", effRail === "word");
    }
    if (this.splitTabId) this.refreshSplitView();

    const zoomWrap = document.getElementById("status-zoom-wrap");
    if (zoomWrap) zoomWrap.style.display = resolvedMod === "templates" ? "none" : "inline-flex";
    const xlSummaryEl = document.getElementById("excel-selection-summary");
    if (xlSummaryEl && resolvedMod !== "excel") xlSummaryEl.style.display = "none";

    const pill = document.getElementById("active-module-pill");
    const pillMeta = MODULE_META[effRail] || MODULE_META[resolvedMod];
    if (pill && pillMeta) {
      pill.textContent = pillMeta.label;
      pill.className = `module-pill ${pillMeta.cls}`;
    }

    const titleInp = document.getElementById("doc-title-input");
    if (titleInp) {
      if (resolvedMod === "templates") {
        titleInp.value = "AirOffice";
        const recCnt = this.getRecentFiles().length;
        document.getElementById("status-metric-primary").textContent = recCnt > 0
          ? `${recCnt} 条最近记录 · ${DESIGNER_TEMPLATES.length} 套模板`
          : `${DESIGNER_TEMPLATES.length} 套模板`;
      } else if (resolvedMod === "word") {
        titleInp.value = WordStudio.state.title;
        WordStudio.refreshOutlineAndStats();
      } else if (resolvedMod === "excel") {
        titleInp.value = ExcelStudio.state.title;
        ExcelStudio.updateFormulaBarAndStats();
      } else if (resolvedMod === "ppt") {
        titleInp.value = PptStudio.state.title;
        PptStudio.renderThumbnails();
        PptStudio.fitArtboardToViewport();
      } else if (resolvedMod === "pdf") {
        titleInp.value = PdfStudio.state.title;
        PdfStudio.renderThumbnails();
      }
    }
    this.syncSaveIndicator();
  },

  _isMarkdownTab(t) {
    if (!t || t.module !== "word") return false;
    const fmt = String(t.format || "").toLowerCase();
    const sm = t.snapshot?.state?.mode || "";
    return fmt === "md" || fmt === "markdown" || sm === "split-md" || sm === "raw-md";
  },

  _isStructuredTab(t) {
    if (!t || t.module !== "word") return false;
    const fmt = String(t.format || "").toLowerCase();
    const sm = t.snapshot?.state?.mode || "";
    return sm === "json" || ["json", "jsonc", "jsonl", "ndjson", "geojson", "yaml", "yml", "xml", "plist", "conf", "cfg", "ini", "toml", "env", "properties", "cnf", "sql", "ddl", "dml", "psql", "mysql"].includes(fmt);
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

    if (mod === "md") {
      const mdTabs = this.tabs
        .filter(t => this._isMarkdownTab(t))
        .sort((a, b) => (b.lastActiveAt || 0) - (a.lastActiveAt || 0));
      if (mdTabs.length > 0) {
        this.activateTab(mdTabs[0].id);
        if (WordStudio.state.mode !== "split-md" && WordStudio.state.mode !== "raw-md") {
          WordStudio.setMode("split-md", { silent: true, skipRender: !!WordStudio._largeDocState });
        }
        return;
      }
      this.createBlankDocument("md");
      return;
    }

    if (mod === "json") {
      const jsonTabs = this.tabs
        .filter(t => this._isStructuredTab(t))
        .sort((a, b) => (b.lastActiveAt || 0) - (a.lastActiveAt || 0));
      if (jsonTabs.length > 0) {
        this.activateTab(jsonTabs[0].id);
        if (WordStudio.state.mode !== "json") {
          WordStudio.setMode("json", { silent: true });
        }
        return;
      }
      this.createBlankDocument("json");
      return;
    }

    // Activate most recently used open tab of this studio (excluding MD/JSON when clicking Word!)
    const candidates = this.tabs
      .filter(t => {
        if (t.module !== mod) return false;
        if (mod === "word") return !this._isMarkdownTab(t) && !this._isStructuredTab(t);
        return true;
      })
      .sort((a, b) => (b.lastActiveAt || 0) - (a.lastActiveAt || 0));
    if (candidates.length > 0) {
      this.activateTab(candidates[0].id);
      return;
    }

    this.captureActiveTabState();
    if (mod === "word" && WordStudio.state.mode !== "wysiwyg") {
      WordStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "w_swiss_memo").payload);
    }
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
    if (mod === "md") {
      WordStudio.loadMarkdownDocument({
        title: "笔记.md",
        markdown: DEFAULT_MD_STARTER
      });
      tab = this.registerLoadedDocumentAsTab("word", {
        bound: { filename: "笔记.md", format: "md" },
        title: "笔记.md",
        format: "md"
      });
      showToast("已打开独立 Markdown 工作台");
    } else if (mod === "json") {
      WordStudio.loadStructuredDocument({
        title: "config.json",
        kind: "json",
        rawText: DEFAULT_JSON_STARTER
      });
      tab = this.registerLoadedDocumentAsTab("word", {
        bound: { filename: "config.json", format: "json" },
        title: "config.json",
        format: "json"
      });
      showToast("已打开独立 JSON 结构化工作台");
    } else if (mod === "sql") {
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
      if (this.splitTabId && this.splitTabId === this.activeTabId) {
        this.refreshSplitView();
      }
    });
  },

  updateStorageTelemetry() {},

  _createCurrentStudioVaultSnapshot(label = "手动快照") {
    const mod = this.activeModule;
    const studio = this.getStudio(mod);
    if (!studio || mod === "templates") return null;
    const title = studio.state?.title || "未命名文档";
    const tabSnap = typeof studio.captureTabState === "function" ? studio.captureTabState() : null;
    if (tabSnap) {
      delete tabSnap.undoStack;
      delete tabSnap.redoStack;
    }
    const legacyData = typeof studio.getSerializableState === "function" ? studio.getSerializableState() : {};
    return Vault.createSnapshot(mod, title, {
      __tabSnapshot: !!tabSnap,
      tabSnap,
      ...legacyData
    }, label);
  },

  openTimeMachineModal() {
    const existingForMod = Vault.getSnapshots().filter(s => s.module === this.activeModule);
    if (this.activeModule !== "templates" && existingForMod.length === 0) {
      this._createCurrentStudioVaultSnapshot("自动基准快照");
    }

    const buildBodyHtml = () => {
      const snaps = Vault.getSnapshots();
      const topBar = this.activeModule !== "templates"
        ? `<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
             <span style="font-size:12px;color:var(--ink-secondary);">随时保存版本节点，一键无损回溯任意历史时刻</span>
             <button type="button" class="btn btn-sm btn-primary" id="tm-btn-create-now">＋ 创建当前版本快照</button>
           </div>`
        : "";
      const listHtml = snaps.map(s => {
        const tag = s.reason || s.label || "";
        return `
        <div class="pain-card" style="align-items:center;">
          <div>
            <h4>[${escapeXml(MODULE_META[s.module]?.label || s.module)}] ${escapeXml(s.title)}${tag ? ` <span style="font-weight:400;font-size:11px;color:var(--ink-tertiary);">· ${escapeXml(tag)}</span>` : ""}</h4>
            <p>${escapeXml(s.createdAt)}</p>
          </div>
          <button type="button" class="btn btn-sm" data-restore-snap="${escapeXml(s.id)}">恢复</button>
        </div>
      `;
      }).join("") || `<p style="color:var(--ink-tertiary);">暂无历史快照</p>`;
      return `${topBar}<div class="pain-grid">${listHtml}</div>`;
    };

    openModal({
      title: "历史版本",
      bodyHtml: buildBodyHtml(),
      hideFooter: true,
      onMount: (body, close) => {
        const bindActions = () => {
          body.querySelector("#tm-btn-create-now")?.addEventListener("click", () => {
            this._createCurrentStudioVaultSnapshot("手动版本节点");
            body.innerHTML = buildBodyHtml();
            bindActions();
            showToast("已保存当前文档版本快照");
          });
          body.querySelectorAll("[data-restore-snap]").forEach(btn => {
            btn.onclick = () => {
              const snaps = Vault.getSnapshots();
              const snap = snaps.find(x => x.id === btn.getAttribute("data-restore-snap"));
              if (!snap) return;
              const studio = this.getStudio(snap.module);
              if (!studio) return;
              this.captureActiveTabState();
              this._restoringTab = true;
              try {
                if (snap.data?.__tabSnapshot && snap.data.tabSnap && typeof studio.restoreTabState === "function") {
                  studio.restoreTabState(snap.data.tabSnap);
                } else if (typeof studio.loadTemplatePayload === "function") {
                  studio.loadTemplatePayload(snap.data);
                }
              } finally {
                this._restoringTab = false;
              }
              this.registerLoadedDocumentAsTab(snap.module, { title: snap.title });
              close();
              showToast(`已在新页签中无损恢复至 ${snap.createdAt}`);
            };
          });
        };
        bindActions();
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
      { cat: "页签", label: "快速切换页签 MRU 面板 (⌘E / Alt+Q)", run: () => this.openTabSwitcher() },
      { cat: "页签", label: "秒切回上一个使用页签 (Alt+`)", run: () => this.switchToPreviousMruTab() },
      { cat: "页签", label: "开启 / 关闭双文档左右分屏对照 (Alt+\\)", run: () => this.toggleSplitView() },
      { cat: "页签", label: "交换分屏左右文档并编辑", run: () => this.swapSplitView() },
      { cat: "页签", label: "切换左侧垂直页签栏 / 顶部水平页签栏 (Alt+V)", run: () => this.toggleTabBarLayout() },
      { cat: "页签", label: "将当前页签加入新建彩色分组…", run: () => { if (this.activeTabId) this.openTabGroupModal({ mode: "create", tabId: this.activeTabId }); } },
      { cat: "页签", label: "原地重命名当前页签", run: () => { if (this.activeTabId) this.startInlineTabRename(this.activeTabId); } },
      { cat: "页签", label: "保存全部未保存页签 (⌘⌥S)", run: () => this.saveAllDirtyTabs() },
      { cat: "页签", label: "按文档类型整理全部页签", run: () => this.sortTabs("type") },
      { cat: "页签", label: "按标题 A-Z 排序全部页签", run: () => this.sortTabs("title") },
      { cat: "页签", label: "关闭当前页签 (Alt+W)", run: () => { if (this.activeTabId) this.closeTab(this.activeTabId); } },
      { cat: "页签", label: "恢复刚关闭的页签 (⌘⇧T)", run: () => this.reopenClosedTab() },
      { cat: "页签", label: "固定 / 取消固定当前页签", run: () => { if (this.activeTabId) this.togglePinTab(this.activeTabId); } },
      { cat: "页签", label: "复制当前页签为独立副本", run: () => { if (this.activeTabId) this.duplicateTab(this.activeTabId); } },
      { cat: "页签", label: "关闭左侧未固定页签", run: () => { if (this.activeTabId) this.closeTabsToLeft(this.activeTabId); } },
      { cat: "页签", label: "关闭右侧未固定页签", run: () => { if (this.activeTabId) this.closeTabsToRight(this.activeTabId); } },
      { cat: "页签", label: "关闭其他未固定页签", run: () => this.closeOtherTabs(this.activeTabId) },
      { cat: "页签", label: "关闭全部未固定页签", run: () => this.closeAllTabs() }
    ];
    return [
      ...openTabCmds,
      ...tabActionCmds,
      { cat: "文件", label: "打开本地文件，支持多选 (⌘O)", run: () => this.triggerOpenFile() },
      { cat: "文件", label: "保存当前文档 (⌘S)", run: () => this.saveCurrentDocument({ saveAs: false }) },
      { cat: "文件", label: "另存为... (⌘⇧S)", run: () => this.openSaveAsModal() },
      { cat: "文件", label: "新建 Markdown 笔记工作台", run: () => this.createBlankDocument("md") },
      { cat: "文件", label: "新建 JSON 结构化工作台", run: () => this.createBlankDocument("json") },
      { cat: "文件", label: "新建 SQL 脚本工作台", run: () => this.createBlankDocument("sql") },
      { cat: "导航", label: "打开模板馆", run: () => this.switchModule("templates") },
      { cat: "导航", label: "切换至文字工作台 (AirDoc)", run: () => this.switchModule("word") },
      { cat: "导航", label: "切换至独立 Markdown 工作台 (AirMD)", run: () => this.switchModule("md") },
      { cat: "导航", label: "切换至独立 JSON 工作台 (AirJSON)", run: () => this.switchModule("json") },
      { cat: "导航", label: "切换至表格工作台 (AirSheet)", run: () => this.switchModule("excel") },
      { cat: "导航", label: "切换至演示工作台 (AirSlide)", run: () => this.switchModule("ppt") },
      { cat: "导航", label: "切换至 PDF 工作台 (AirPDF)", run: () => this.switchModule("pdf") },
      { cat: "MD", label: "插入 Obsidian / GitHub 提示框 Callout", run: () => { this.switchModule("md"); WordStudio.insertMarkdownSnippet("callout"); } },
      { cat: "MD", label: "可视化 Markdown 表格构建器", run: () => { this.switchModule("md"); WordStudio.openMdTableBuilderModal(); } },
      { cat: "MD", label: "一键对齐全部 Markdown 管道表格", run: () => { this.switchModule("md"); WordStudio.formatAllMarkdownTables(); } },
      { cat: "MD", label: "自动生成 Markdown 目录 (TOC)", run: () => { this.switchModule("md"); WordStudio.insertMarkdownToc(); } },
      { cat: "MD", label: "打开标签与双向链接索引 (# / [[]])", run: () => { this.switchModule("md"); WordStudio.openMdTagsAndLinksModal(); } },
      { cat: "MD", label: "开启 / 关闭 Typora 专注段落聚焦模式", run: () => { this.switchModule("md"); WordStudio.toggleFocusParagraphMode(); } },
      { cat: "MD", label: "一键复制 Markdown 富文本（适配公众号/飞书）", run: () => { this.switchModule("md"); WordStudio.copyMarkdownAsRichHtml(); } },
      { cat: "MD", label: "导出独立美化网页 HTML", run: () => { this.switchModule("md"); WordStudio.exportStandaloneHtml(); } },
      { cat: "JSON", label: "切换 JSON Crack 可视化节点关系图视图", run: () => { this.switchModule("json"); WordStudio.setStructuredView("graph"); } },
      { cat: "JSON", label: "切换 JSON 可搜索/排序数据表格视图", run: () => { this.switchModule("json"); WordStudio.setStructuredView("table"); } },
      { cat: "JSON", label: "JSON Schema 规则校验器", run: () => { this.switchModule("json"); WordStudio.openJsonSchemaValidatorModal(); } },
      { cat: "JSON", label: "JSON 结构统计仪表盘", run: () => { this.switchModule("json"); WordStudio.openJsonStatsModal(); } },
      { cat: "JSON", label: "JSON 扁平化 (Flatten) / 反扁平化", run: () => { this.switchModule("json"); WordStudio.transformCurrentJson("flatten"); } },
      { cat: "JSON", label: "清理 JSON 中的 null 与空对象", run: () => { this.switchModule("json"); WordStudio.transformCurrentJson("clean-nulls"); } },
      { cat: "JSON", label: "解码 JWT Token 为结构化 JSON", run: () => { this.switchModule("json"); WordStudio.convertCurrentJsonTo("from-jwt"); } },
      { cat: "JSON", label: "智能修复残缺 JSON（尾逗号/单引号/注释）", run: () => { this.switchModule("json"); WordStudio.repairCurrentJsonSource(); } },
      { cat: "JSON", label: "JSON 语义结构对比 Diff", run: () => { this.switchModule("json"); WordStudio.openJsonDiffModal(); } },
      { cat: "JSON", label: "从 JSON 一键生成 TypeScript / Go / Python / Schema", run: () => { this.switchModule("json"); WordStudio.openJsonCodeGenModal(); } },
      { cat: "JSON", label: "JSON 一键转换为 YAML / XML / TOML", run: () => { this.switchModule("json"); WordStudio.convertCurrentJsonTo("yaml"); } },
      { cat: "SQL", label: "打开表格 SQL 查询台 (SELECT / GROUP BY)", run: () => { this.switchModule("excel"); ExcelStudio.toggleSqlPanel(true); } },
      { cat: "SQL", label: "格式化当前 SQL / 结构化源码", run: () => { this.switchModule("json"); WordStudio.formatCurrentJson({ indent: 2 }); } },
      { cat: "文字", label: "查找与替换 (⌘F / ⌘H)", run: () => { this.switchModule("word"); WordStudio.openFindBar({ showReplace: true }); } },
      { cat: "文字", label: "文档版本红线对比 (Compare)", run: () => { this.switchModule("word"); WordStudio.openWordCompareModal(); } },
      { cat: "文字", label: "邮件合并 / 模板变量批量填充", run: () => { this.switchModule("word"); WordStudio.openMailMergeModal(); } },
      { cat: "文字", label: "插入 Notion 折叠详情块 (Toggle)", run: () => { this.switchModule("word"); WordStudio.insertWordToggleBlock(); } },
      { cat: "文字", label: "插入多栏内容卡片 (2/3 栏)", run: () => { this.switchModule("word"); WordStudio.openWordColCardsModal(); } },
      { cat: "文字", label: "插入交互式状态徽章胶囊", run: () => { this.switchModule("word"); WordStudio.insertWordStatusPill(); } },
      { cat: "文字", label: "智能段落工具（排序 / 去重 / 中文引号）", run: () => { this.switchModule("word"); WordStudio.openWordTextToolsModal(); } },
      { cat: "文字", label: "插入 Notion 风格高亮提示框 Callout", run: () => { this.switchModule("word"); WordStudio.insertWordCallout(); } },
      { cat: "文字", label: "开启 / 关闭专注段落写作模式", run: () => { this.switchModule("word"); WordStudio.toggleFocusParagraphMode(); } },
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
      { cat: "表格", label: "Airtable 看板视图 (Kanban)", run: () => { this.switchModule("excel"); ExcelStudio.setAltView("kanban"); } },
      { cat: "表格", label: "卡片画廊视图 (Gallery)", run: () => { this.switchModule("excel"); ExcelStudio.setAltView("gallery"); } },
      { cat: "表格", label: "单变量求解器 (Goal Seek)", run: () => { this.switchModule("excel"); ExcelStudio.openGoalSeekModal(); } },
      { cat: "表格", label: "描述性统计分析报告（均值/中位数/标准差/分位数）", run: () => { this.switchModule("excel"); ExcelStudio.openDescriptiveStatsModal(); } },
      { cat: "表格", label: "智能列批量变换 (Flash Fill)", run: () => { this.switchModule("excel"); ExcelStudio.openFlashFillModal(); } },
      { cat: "表格", label: "插入迷你图公式 (=SPARKLINE)", run: () => { this.switchModule("excel"); ExcelStudio.openSparklineModal(); } },
      { cat: "表格", label: "名称管理器 (Named Ranges)", run: () => { this.switchModule("excel"); ExcelStudio.openNamedRangesModal(); } },
      { cat: "表格", label: "公式追踪审计（高亮引用来源与从属）", run: () => { this.switchModule("excel"); ExcelStudio.toggleFormulaAudit(); } },
      { cat: "表格", label: "保护 / 解锁当前工作表（防误改只读锁）", run: () => { this.switchModule("excel"); ExcelStudio.toggleSheetProtection(); } },
      { cat: "表格", label: "冻结至当前单元格", run: () => { this.switchModule("excel"); ExcelStudio.freezeToActiveCell(); } },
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
      { cat: "表格", label: "一键清理空白行", run: () => { this.switchModule("excel"); ExcelStudio.dropEmptyRows(); } },
      { cat: "表格", label: "复制选区为 Markdown 表格", run: () => { this.switchModule("excel"); ExcelStudio.copySelectionAsMarkdownTable(); } },
      { cat: "表格", label: "自适应全部列宽", run: () => { this.switchModule("excel"); ExcelStudio.autoFitAllColumns(); } },
      { cat: "表格", label: "冻结表头 / 首列", run: () => { this.switchModule("excel"); document.getElementById("excel-btn-freeze")?.click(); } },
      { cat: "表格", label: "解析 18 位身份证", run: () => { this.switchModule("excel"); ExcelStudio.oneClickParseIdCards(); } },
      { cat: "表格", label: "拆解合并单元格并向下填充", run: () => { this.switchModule("excel"); ExcelStudio.unmergeAndAutoFillDown(); } },
      { cat: "表格", label: "数据透视汇总", run: () => { this.switchModule("excel"); ExcelStudio.openInstantPivotModal(); } },
      { cat: "演示", label: "打开幻灯片母版设置（全局页脚/页码/饰条）", run: () => { this.switchModule("ppt"); PptStudio.openMasterModal?.(); } },
      { cat: "演示", label: "打开幻灯片网格总览 (Figma / Keynote)", run: () => { this.switchModule("ppt"); PptStudio.openSlideGridModal?.(); } },
      { cat: "演示", label: "插入 SWOT 2×2 战略矩阵", run: () => { this.switchModule("ppt"); PptStudio.insertElement?.("swot"); } },
      { cat: "演示", label: "插入转化漏斗图示 (Funnel)", run: () => { this.switchModule("ppt"); PptStudio.insertElement?.("funnel"); } },
      { cat: "演示", label: "插入 macOS 高亮代码卡片", run: () => { this.switchModule("ppt"); PptStudio.insertElement?.("codecard"); } },
      { cat: "演示", label: "插入智能时间轴图示 (Gamma)", run: () => { this.switchModule("ppt"); PptStudio.insertElement?.("timeline"); } },
      { cat: "演示", label: "插入三步流程图示 (Pitch)", run: () => { this.switchModule("ppt"); PptStudio.insertElement?.("steps"); } },
      { cat: "演示", label: "插入双栏对比卡", run: () => { this.switchModule("ppt"); PptStudio.insertElement?.("compare"); } },
      { cat: "演示", label: "导出当前页 2× 高清 PNG", run: () => { this.switchModule("ppt"); PptStudio.exportCurrentSlidePng?.(); } },
      { cat: "演示", label: "搜索全部幻灯片 (⌘F)", run: () => { this.switchModule("ppt"); PptStudio.openFindBar(); } },
      { cat: "演示", label: "新建空白幻灯片", run: () => { this.switchModule("ppt"); PptStudio.addSlideWithLayout("pure-blank"); } },
      { cat: "演示", label: "水平等距分布元素", run: () => { this.switchModule("ppt"); PptStudio.distributeElementsHorizontally(); } },
      { cat: "演示", label: "智能网格排版", run: () => { this.switchModule("ppt"); PptStudio.autoTidyCurrentSlide(); } },
      { cat: "演示", label: "全屏演讲者控制台放映 (逐击动画/红笔涂鸦/计时器)", run: () => { this.switchModule("ppt"); PptStudio.startPresentation(); } },
      { cat: "PDF", label: "开启 / 关闭自由手绘墨水批注", run: () => { this.switchModule("pdf"); PdfStudio.toggleInkDrawMode?.(); } },
      { cat: "PDF", label: "设置贝茨编号 (Bates Numbering)", run: () => { this.switchModule("pdf"); PdfStudio.openBatesModal?.(); } },
      { cat: "PDF", label: "编辑 PDF 文档元数据 (Metadata)", run: () => { this.switchModule("pdf"); PdfStudio.openMetadataModal?.(); } },
      { cat: "PDF", label: "PDF 合同文本红线对比", run: () => { this.switchModule("pdf"); PdfStudio.openPdfCompareModal?.(); } },
      { cat: "PDF", label: "导出当前页高清 PNG", run: () => { this.switchModule("pdf"); PdfStudio.exportCurrentPagePng?.(); } },
      { cat: "PDF", label: "打开可视化页面整理网格", run: () => { this.switchModule("pdf"); PdfStudio.openPageOrganizerModal?.(); } },
      { cat: "PDF", label: "切换夜间反色护眼模式 (UPDF)", run: () => { this.switchModule("pdf"); PdfStudio.setReadingMode?.("night"); } },
      { cat: "PDF", label: "切换羊皮暖纸护眼模式", run: () => { this.switchModule("pdf"); PdfStudio.setReadingMode?.("sepia"); } },
      { cat: "PDF", label: "切换双页并排摊开视图", run: () => { this.switchModule("pdf"); PdfStudio.toggleTwoPageSpread?.(); } },
      { cat: "PDF", label: "加盖「已审阅 APPROVED」商务印章", run: () => { this.switchModule("pdf"); PdfStudio.addPresetStamp?.("approved"); } },
      { cat: "PDF", label: "查找 PDF 全文 (⌘F)", run: () => { this.switchModule("pdf"); PdfStudio.openFindBar(); } },
      { cat: "PDF", label: "开启 PDF 原地改字", run: () => { this.switchModule("pdf"); document.getElementById("pdf-btn-edit-text")?.click(); } },
      { cat: "PDF", label: "纯净视图", run: () => { this.switchModule("pdf"); document.getElementById("pdf-btn-clean-view")?.click(); } },
      { cat: "PDF", label: "PDF 转入文字编辑", run: () => { this.switchModule("pdf"); PdfStudio.convertPdfToProse(); } },
      { cat: "系统", label: "将 AirOffice 设为默认办公软件（接管 Word/Excel/PPT/PDF/MD/JSON）", run: () => this.setAsDefaultOfficeApps() },
      { cat: "系统", label: "检查版本更新", run: () => this.openCloudUpdateModal() },
      { cat: "系统", label: "快捷效率工具一览", run: () => this.openPainPointsHub() }
    ];
  },

  async setAsDefaultOfficeApps() {
    document.querySelectorAll(".tb-dropdown.open").forEach(el => el.classList.remove("open"));
    if (!window.__airNativeDesktop) {
      showToast("请在本地桌面版客户端中设置系统默认打开方式");
      return;
    }
    try {
      const resp = await fetch("/api/native-set-default-apps", { method: "POST" });
      const data = await resp.json().catch(() => ({}));
      if (resp.ok && data.ok) {
        showToast(data.message || "已将 AirOffice 设为系统默认办公软件");
      } else {
        showToast(`设置默认打开方式失败：${data.error || resp.status}`, "error");
      }
    } catch (err) {
      showToast(`设置默认打开方式失败：${err?.message || err}`, "error");
    }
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
