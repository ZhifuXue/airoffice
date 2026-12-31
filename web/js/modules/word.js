/* ==========================================================================
   AirOffice (轻氧办公) — AirDoc: Editorial Word & Live Split-Markdown Studio
   Solves: Ghost blank pages, uncontrollable auto-numbering, awful Word tables,
           high-res image paste freezes, image jumping, paste format pollution,
           cover page numbering hell + Native GFM Split-Screen Live Preview!
   ========================================================================== */

import {
  exportDocxFromBlocks,
  extractRichBlocksFromEditor,
  importDocxBuffer,
  importDocxWithMeta,
  buildPdfBinary,
  buildRasterizedTextPages,
  indexLargeTextFile,
  readLargeTextPage,
  triggerDownload,
  saveFileSmart,
  escapeXml
} from "../core/codecs.js";
import {
  markdownToHtml,
  htmlToMarkdown,
  parseRtfToHtml,
  exportRtfFromText,
  importOdtBuffer,
  analyzeStructuredText,
  hydrateLazyTreeEntry,
  jsonToSheetCells
} from "../core/formats.js";
import { highlightSqlToHtml, sqlToSheetCells } from "../core/sql.js";
import {
  resolveOfficeFontCss,
  lookupOfficeFont,
  buildOfficeFontOptionsHtml,
  buildOfficeFontSizeOptionsHtml,
  ensureFontOptionInSelect,
  extractPrimaryFontName,
  normalizeOoxmlImagesInBlocks
} from "../core/ooxml_common.js";
import { showToast, openModal } from "../core/vault.js";
import {
  repairBrokenJson,
  evaluateJsonPath,
  computeJsonSemanticDiff,
  jsonToYaml,
  jsonToXml,
  jsonToToml,
  generateCodeFromJson,
  escapeJsonAsString,
  unescapeJsonString,
  toggleNthMarkdownCheckbox,
  buildStandaloneMarkdownHtml
} from "../core/office_power_tools.js";
import {
  formatMarkdownPipeTables,
  shiftMarkdownHeadings,
  generateMarkdownToc,
  extractMarkdownTagsAndLinks,
  enhanceMarkdownProHtml,
  validateJsonAgainstSchema,
  flattenJsonObject,
  unflattenJsonObject,
  cleanJsonNullsAndEmpty,
  computeJsonStats,
  parseYamlToJson,
  parseTomlToJson,
  parseXmlToJson,
  parseQueryStringToJson,
  decodeJwtToken,
  buildJsonGraphLayout,
  extractJsonTableData,
  computeTextWordDiff,
  extractTemplateVariables,
  applyMailMergeVariables
} from "../core/studio_pro_engines.js";

export const WordStudio = {
  state: {
    title: "未命名轻氧文档",
    mode: "wysiwyg", // 'wysiwyg' | 'split-md' | 'raw-md' | 'json' (structured JSON/SQL/YAML/XML/CONF)
    fluidLayout: false,
    indent2em: false,
    coverSkipPageNum: false,
    includePageNumberField: true,
    autoNumbered: false,
    lockedFont: "DengXian",
    watermark: "",
    watermarkStyle: { color: "#64748b", opacity: 0.08, angle: -28, fontSize: 28 },
    headerLeft: "AIROFFICE · AIRDOC",
    headerRight: "2027 EDITION",
    footerLeft: "",
    comments: [],
    painterStyle: null,
    painterLocked: false,
    jsonSource: "",
    structuredKind: "json", // 'json' | 'sql' | 'yaml' | 'xml' | 'conf'
    structuredExt: ".json",
    structuredView: "tree", // 'tree' | 'pretty' | 'graph' | 'table'
    structuredFullscreen: false,
    originalSource: "",
    sourceDirty: false,
    splitWidthPx: 0,
    pageSize: "A4",
    pageOrientation: "portrait",
    pageMargin: "standard",
    pageColumns: 1,
    pageBgColor: "",
    showRuler: false,
    showPilcrow: false,
    trackChanges: false,
    focusParagraph: false,
    mdSyncScroll: true,
    jsonGraphZoom: 1,
    jsonTableSearch: "",
    jsonTableSortCol: -1,
    jsonTableSortAsc: true
  },

  findState: {
    query: "",
    caseSensitive: false,
    wholeWord: false,
    useRegex: false,
    matches: [],
    sourceMatches: [],
    activeIdx: -1
  },
  _findTimer: null,
  activeTableEl: null,
  activeCellEl: null,
  _activeImgEl: null,
  _savedRange: null,
  undoStack: [],
  redoStack: [],
  _lastTypingSnapAt: 0,
  _isComposing: false,
  _bound: false,
  _rawMdPrintRestore: false,
  onChangeCallback: null,
  onSendToExcelCallback: null,
  _lazyStore: [],
  _prettyLimit: 120_000,
  _parsedCache: null,
  _sourceVersion: 0,
  _lastStructuredSig: "",
  _lastStructuredStatusText: "",
  _mdInputTimer: null,
  _wysiwygInputTimer: null,
  _largeDocState: null,
  _bigText: null, // { mode: 'remote'|'blob', sessionId?, file?, index?, filename, kind, totalLines, fileSize, startLine, pageSize, query, matchedTotal, truncated }
  _bigTextPageCache: new Map(),
  _bigTextReqSeq: 0,
  _bigTextScrubRaf: 0,
  _slashOpen: false,
  _slashIdx: 0,
  _slashItems: [],

  init(onChange, onSendToExcel = null) {
    this.onChangeCallback = onChange;
    this.onSendToExcelCallback = onSendToExcel;
    if (this._bound) return;
    this._bound = true;

    this.editor = document.getElementById("word-editor");
    this.mdTextarea = document.getElementById("word-md-source");
    this.mdSplitPane = document.getElementById("word-md-pane");
    this.splitResizer = document.getElementById("word-split-resizer");
    this.outlineEl = document.getElementById("word-outline-list");
    this.commentsEl = document.getElementById("word-comments-list");
    this.paperEl = document.getElementById("word-paper");
    this.watermarkEl = document.getElementById("word-watermark-layer");
    this.floatingPill = document.getElementById("word-floating-pill");
    this.imgQuickBarEl = document.getElementById("word-img-quickbar");
    this.tableBarEl = document.getElementById("word-table-quickbar");
    this.mdBarEl = document.getElementById("word-md-quickbar");
    this.jsonBarEl = document.getElementById("word-json-quickbar");
    this.bigTextBarEl = document.getElementById("word-bigtext-bar");
    this.rulerEl = document.getElementById("word-ruler-bar");
    this.ctxMenuEl = document.getElementById("word-context-menu");
    this.slashMenuEl = document.getElementById("word-slash-menu");

    this.bindToolbar();
    this.bindEditorEvents();
    this.bindPowerTools();
    this.initSplitResizer();
    this.refreshOutlineAndStats();
  },

  saveEditorSelection() {
    if (this._savedRange && (!this.editor || !this.editor.contains(this._savedRange.startContainer) || !this.editor.contains(this._savedRange.endContainer))) {
      this._savedRange = null;
    }
    if (!this.editor || this.state.mode !== "wysiwyg" || this._bigText) return;
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const r = sel.getRangeAt(0);
    if (!this.editor.contains(r.commonAncestorContainer)) return;
    this._savedRange = r.cloneRange();
  },

  restoreEditorSelection({ requireNonCollapsed = false } = {}) {
    if (!this.editor || !this._savedRange) return false;
    const sc = this._savedRange.startContainer;
    const ec = this._savedRange.endContainer;
    if (!this.editor.contains(sc) || !this.editor.contains(ec)) {
      this._savedRange = null;
      return false;
    }
    if (requireNonCollapsed && this._savedRange.collapsed) return false;
    const sel = window.getSelection();
    if (!sel) return false;
    this.editor.focus({ preventScroll: true });
    sel.removeAllRanges();
    sel.addRange(this._savedRange.cloneRange());
    return true;
  },

  _buildUndoSnapshot() {
    if (this._bigText || this._largeDocState) return null;
    const isSource = this.state.mode === "json" || this.state.mode === "raw-md" || this.state.mode === "split-md";
    const mdVal = isSource && this.mdTextarea ? this.mdTextarea.value : "";
    if (mdVal.length > 800_000) return null;
    const rawHtml = (!isSource || this.state.mode === "split-md") && this.editor
      ? this.editor.innerHTML.replace(/<mark class="air-find-hit(?:\s+active)?">([\s\S]*?)<\/mark>/gi, "$1")
      : "";
    if (rawHtml.length > 1_200_000) return null;
    return {
      mode: this.state.mode,
      html: rawHtml,
      mdValue: mdVal,
      structuredKind: this.state.structuredKind,
      structuredExt: this.state.structuredExt,
      sourceDirty: this.state.sourceDirty,
      autoNumbered: this.state.autoNumbered,
      indent2em: this.state.indent2em,
      pageColumns: this.state.pageColumns,
      pageBgColor: this.state.pageBgColor,
      headerLeft: this.state.headerLeft,
      headerRight: this.state.headerRight,
      footerLeft: this.state.footerLeft
    };
  },

  pushUndoSnapshot() {
    const snap = this._buildUndoSnapshot();
    if (!snap) return;
    const top = this.undoStack[this.undoStack.length - 1];
    if (top && top.mode === snap.mode && top.html === snap.html && top.mdValue === snap.mdValue && top.pageBgColor === snap.pageBgColor && top.pageColumns === snap.pageColumns) {
      return;
    }
    this.undoStack.push(snap);
    if (this.undoStack.length > 60) this.undoStack.shift();
    this.redoStack = [];
  },

  _applyUndoSnapshot(snap) {
    if (!snap) return;
    this.clearFindHighlights();
    this.hideImgQuickBar();
    this.state.autoNumbered = !!snap.autoNumbered;
    this.state.indent2em = !!snap.indent2em;
    this.state.headerLeft = snap.headerLeft ?? this.state.headerLeft;
    this.state.headerRight = snap.headerRight ?? this.state.headerRight;
    this.state.footerLeft = snap.footerLeft ?? this.state.footerLeft;
    const hl = document.getElementById("word-header-left");
    const hr = document.getElementById("word-header-right");
    const fl = document.getElementById("word-footer-left");
    if (hl) hl.textContent = this.state.headerLeft || "";
    if (hr) hr.textContent = this.state.headerRight || "";
    if (fl) fl.textContent = this.state.footerLeft || "";
    this.editor?.classList.toggle("indent-2em", this.state.indent2em);
    document.getElementById("word-btn-indent2em")?.classList.toggle("active", this.state.indent2em);
    document.getElementById("word-btn-auto-number")?.classList.toggle("active", this.state.autoNumbered);
    this.setColumns(snap.pageColumns || 1, { silent: true });
    this.setPageBgColor(snap.pageBgColor || "", { silent: true });

    if (snap.mode === "json") {
      this.state.structuredKind = snap.structuredKind || this.state.structuredKind;
      this.state.structuredExt = snap.structuredExt || this.state.structuredExt;
      this.state.jsonSource = snap.mdValue;
      this.state.sourceDirty = snap.mdValue !== this.state.originalSource;
      if (this.state.mode !== "json") this.setMode("json", { silent: true, skipRender: true, allowEmpty: true });
      if (this.mdTextarea) this.mdTextarea.value = snap.mdValue;
      this._sourceVersion++;
      this._parsedCache = null;
      this.renderStructuredPreview(snap.mdValue, { applyToTextarea: false });
    } else if (snap.mode === "split-md" || snap.mode === "raw-md") {
      if (this.mdTextarea) this.mdTextarea.value = snap.mdValue;
      if (this.editor) {
        this.editor.innerHTML = snap.html || enhanceMarkdownProHtml(markdownToHtml(snap.mdValue), snap.mdValue);
        this.repairBrokenImages();
      }
      if (this.state.mode !== snap.mode) this.setMode(snap.mode, { silent: true, skipRender: true });
      this.refreshOutlineAndStats();
    } else {
      if (this.state.mode !== "wysiwyg") this.setMode("wysiwyg", { silent: true, skipRender: true });
      if (this.editor) {
        this.editor.innerHTML = snap.html || "<p></p>";
        this.repairBrokenImages();
      }
      this.refreshOutlineAndStats();
    }
    this.notifyChanged();
  },

  undo() {
    if (this._bigText) return;
    if (this.undoStack.length > 0) {
      const cur = this._buildUndoSnapshot();
      const prev = this.undoStack.pop();
      if (cur && (cur.html !== prev.html || cur.mdValue !== prev.mdValue || cur.mode !== prev.mode)) {
        this.redoStack.push(cur);
        if (this.redoStack.length > 60) this.redoStack.shift();
        this._applyUndoSnapshot(prev);
        return;
      }
      if (this.undoStack.length > 0) {
        if (cur) this.redoStack.push(cur);
        this._applyUndoSnapshot(this.undoStack.pop());
        return;
      }
      this._applyUndoSnapshot(prev);
      return;
    }
    if (this.state.mode === "wysiwyg") {
      this.editor?.focus();
      try { document.execCommand("undo", false, null); } catch (_) {}
      this.syncFromWysiwyg();
    }
  },

  redo() {
    if (this._bigText) return;
    if (this.redoStack.length > 0) {
      const cur = this._buildUndoSnapshot();
      if (cur) this.undoStack.push(cur);
      const next = this.redoStack.pop();
      this._applyUndoSnapshot(next);
      return;
    }
    if (this.state.mode === "wysiwyg") {
      this.editor?.focus();
      try { document.execCommand("redo", false, null); } catch (_) {}
      this.syncFromWysiwyg();
    }
  },

  hideImgQuickBar() {
    if (this._activeImgEl) {
      this._activeImgEl.classList.remove("word-img-selected");
      this._activeImgEl = null;
    }
    this.imgQuickBarEl?.classList.remove("visible");
  },

  sanitizeImportedRichHtml(rawHtml) {
    let cleaned = String(rawHtml || "")
      .replace(/<!--\[if[\s\S]*?<!\[endif\]-->/gi, "")
      .replace(/<!--[\s\S]*?-->/g, "")
      .replace(/<\/?(?:o|w|v|m|st1):[^>]*>/gi, "");
    const bodyMatch = cleaned.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
    if (bodyMatch) cleaned = bodyMatch[1];

    const tpl = document.createElement("template");
    tpl.innerHTML = cleaned;
    const blockedTags = new Set(["SCRIPT", "STYLE", "META", "LINK", "TITLE", "HEAD", "BASE", "IFRAME", "FRAME", "FRAMESET", "OBJECT", "EMBED", "APPLET", "XML", "NOSCRIPT", "FORM"]);
    const walk = (root) => {
      for (const el of Array.from(root.children || [])) {
        if (blockedTags.has(el.tagName)) {
          el.remove();
          continue;
        }
        for (const attr of Array.from(el.attributes || [])) {
          const an = attr.name.toLowerCase();
          const av = String(attr.value || "").trim();
          if (an.startsWith("on") || an === "srcdoc") {
            el.removeAttribute(attr.name);
            continue;
          }
          if ((an === "href" || an === "src" || an === "xlink:href" || an === "action") && /^(?:javascript|vbscript|data:text\/html)/i.test(av)) {
            el.removeAttribute(attr.name);
            continue;
          }
          if (an === "class") {
            const kept = av.split(/\s+/).filter(c => c && !/^Mso/i.test(c));
            if (kept.length) el.setAttribute("class", kept.join(" "));
            else el.removeAttribute("class");
          } else if (an === "style") {
            const rules = av.split(";")
              .map(r => r.trim())
              .filter(r => r && !/^mso-/i.test(r) && !/expression\s*\(|javascript:/i.test(r) && !/^tab-stops:/i.test(r));
            if (rules.length) el.setAttribute("style", rules.join("; "));
            else el.removeAttribute("style");
          }
        }
        walk(el);
      }
    };
    walk(tpl.content);
    return tpl.innerHTML;
  },

  ensureEditorSyncedFromSource() {
    if (this._mdInputTimer) {
      clearTimeout(this._mdInputTimer);
      this._mdInputTimer = null;
    }
    if ((this.state.mode === "raw-md" || this.state.mode === "split-md") && this.mdTextarea && this.editor) {
      const mdVal = this.mdTextarea.value || "";
      if (mdVal.length > 250_000) {
        this.renderLargeDocumentChunked("md", mdVal, 120_000);
      } else {
        this._largeDocState = null;
        this.editor.innerHTML = enhanceMarkdownProHtml(markdownToHtml(mdVal), mdVal);
        this.repairBrokenImages();
      }
    }
  },

  bindToolbar() {
    const blockSel = document.getElementById("word-block-select");
    if (blockSel) {
      blockSel.addEventListener("mousedown", () => this.saveEditorSelection());
      blockSel.onchange = () => {
        const val = blockSel.value;
        this.pushUndoSnapshot();
        if (!this.restoreEditorSelection()) this.editor.focus();
        document.execCommand("formatBlock", false, val === "blockquote" ? "BLOCKQUOTE" : val.toUpperCase());
        this.syncFromWysiwyg();
      };
    }

    // Full MS Office / WPS Font Picker & Font Lock (applies to selection if any, or locks global doc font!)
    const fontSel = document.getElementById("word-font-select");
    if (fontSel) {
      fontSel.innerHTML = buildOfficeFontOptionsHtml(this.state.lockedFont || "DengXian");
      fontSel.addEventListener("mousedown", () => this.saveEditorSelection());
      fontSel.onchange = () => {
        const val = fontSel.value;
        const cssStack = resolveOfficeFontCss(val);
        const entry = lookupOfficeFont(val);
        const dispName = entry ? entry.label.split(" ")[0] : val;
        this.restoreEditorSelection({ requireNonCollapsed: true });
        const sel = window.getSelection();
        const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && this.editor.contains(sel.getRangeAt(0).commonAncestorContainer);
        this.pushUndoSnapshot();
        if (hasSelection) {
          this.applyInlineStyle("fontFamily", cssStack);
          showToast(`已将选中文字设为 Office 字体「${dispName}」`);
        } else {
          this.state.lockedFont = val;
          this.paperEl.style.fontFamily = cssStack;
          this.editor.style.fontFamily = cssStack;
          this.notifyChanged();
          showToast(`已全局锁定 Office 字体「${dispName}」：回车换行与导出 DOCX/PDF 100% 保持一致`);
        }
      };
    }

    const sizeSel = document.getElementById("word-fontsize-select");
    if (sizeSel) {
      sizeSel.innerHTML = buildOfficeFontSizeOptionsHtml(10.5, "pt", true);
      sizeSel.addEventListener("mousedown", () => this.saveEditorSelection());
      sizeSel.onchange = () => {
        this.restoreEditorSelection({ requireNonCollapsed: true });
        const sel = window.getSelection();
        const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && this.editor.contains(sel.getRangeAt(0).commonAncestorContainer);
        this.pushUndoSnapshot();
        if (hasSelection) {
          this.applyInlineStyle("fontSize", sizeSel.value);
        } else {
          this.editor.style.fontSize = sizeSel.value;
          this.notifyChanged();
          showToast(`正文默认字号已设为 ${sizeSel.options[sizeSel.selectedIndex]?.text || sizeSel.value}`);
        }
      };
    }

    const lhSel = document.getElementById("word-lineheight-select");
    if (lhSel) {
      lhSel.onchange = () => {
        this.editor.style.lineHeight = lhSel.value;
        this.notifyChanged();
        showToast(`行距已调整为 ${lhSel.value === "28pt" ? "公文固定值 28磅" : `${lhSel.value} 倍`}`);
      };
    }

    document.getElementById("word-btn-font-inc")?.addEventListener("click", () => {
      this.restoreEditorSelection({ requireNonCollapsed: true });
      this.stepSelectionFontSize(1);
    });
    document.getElementById("word-btn-font-dec")?.addEventListener("click", () => {
      this.restoreEditorSelection({ requireNonCollapsed: true });
      this.stepSelectionFontSize(-1);
    });

    const stylePresetSel = document.getElementById("word-style-preset-select");
    if (stylePresetSel) {
      stylePresetSel.addEventListener("mousedown", () => this.saveEditorSelection());
      stylePresetSel.onchange = () => {
        if (!stylePresetSel.value) return;
        this.restoreEditorSelection();
        this.pushUndoSnapshot();
        this.applyStylePreset(stylePresetSel.value);
        stylePresetSel.value = "";
      };
    }

    document.getElementById("word-btn-indent-inc")?.addEventListener("click", () => { this.pushUndoSnapshot(); this.adjustParagraphIndent(1); });
    document.getElementById("word-btn-indent-dec")?.addEventListener("click", () => { this.pushUndoSnapshot(); this.adjustParagraphIndent(-1); });
    document.getElementById("word-btn-double-u")?.addEventListener("click", () => {
      this.restoreEditorSelection({ requireNonCollapsed: true });
      this.pushUndoSnapshot();
      this.applyInlineStyleObj({ textDecoration: "underline double" });
      showToast("已应用双下划线（支持 DOCX 导出）");
    });
    document.getElementById("word-btn-smallcaps")?.addEventListener("click", () => {
      this.restoreEditorSelection({ requireNonCollapsed: true });
      this.pushUndoSnapshot();
      this.applyInlineStyleObj({ fontVariant: "small-caps" });
      showToast("已应用小型大写字母（支持 DOCX 导出）");
    });

    const colSel = document.getElementById("word-columns-select");
    if (colSel) {
      colSel.onchange = () => { this.pushUndoSnapshot(); this.setColumns(Number(colSel.value) || 1); };
    }
    const pageBgInp = document.getElementById("word-page-bg-color");
    pageBgInp?.addEventListener("mousedown", () => this.pushUndoSnapshot());
    pageBgInp?.addEventListener("input", (e) => this.setPageBgColor(e.target.value));
    document.getElementById("word-btn-para-setup")?.addEventListener("click", () => this.openParagraphSetupModal());
    document.getElementById("word-btn-header-footer")?.addEventListener("click", () => this.openHeaderFooterModal());
    document.getElementById("word-btn-ruler")?.addEventListener("click", () => this.toggleRuler());
    document.getElementById("word-btn-pilcrow")?.addEventListener("click", () => this.togglePilcrow());

    document.querySelectorAll("[data-word-cmd]").forEach(btn => {
      btn.addEventListener("mousedown", (e) => {
        // Keep selection intact when clicking toolbar / floating pill buttons
        if (this.state.mode === "wysiwyg") {
          this.saveEditorSelection();
          e.preventDefault();
        }
      });
      btn.onclick = () => {
        const cmd = btn.getAttribute("data-word-cmd");
        if (cmd === "undo") { this.undo(); return; }
        if (cmd === "redo") { this.redo(); return; }
        this.pushUndoSnapshot();
        if (!this.restoreEditorSelection()) this.editor.focus();
        document.execCommand(cmd, false, null);
        this.saveEditorSelection();
        this.syncFromWysiwyg();
        this.syncToolbarToCursor();
      };
    });

    const foreColorInp = document.getElementById("word-forecolor");
    foreColorInp?.addEventListener("mousedown", () => { this.saveEditorSelection(); this.pushUndoSnapshot(); });
    foreColorInp?.addEventListener("input", (e) => {
      if (!this.restoreEditorSelection()) this.editor.focus();
      document.execCommand("foreColor", false, e.target.value);
      this.saveEditorSelection();
      this.syncFromWysiwyg();
    });
    const hiliteColorInp = document.getElementById("word-hilitecolor");
    hiliteColorInp?.addEventListener("mousedown", () => { this.saveEditorSelection(); this.pushUndoSnapshot(); });
    hiliteColorInp?.addEventListener("input", (e) => {
      if (!this.restoreEditorSelection()) this.editor.focus();
      document.execCommand("hiliteColor", false, e.target.value);
      this.saveEditorSelection();
      this.syncFromWysiwyg();
    });

    // Live sync paper header/footer contenteditable spans into WordStudio.state
    document.getElementById("word-header-left")?.addEventListener("input", (e) => {
      this.state.headerLeft = (e.currentTarget.textContent || "").trim();
      this.notifyChanged();
    });
    document.getElementById("word-header-right")?.addEventListener("input", (e) => {
      this.state.headerRight = (e.currentTarget.textContent || "").trim();
      this.notifyChanged();
    });
    document.getElementById("word-footer-left")?.addEventListener("input", (e) => {
      this.state.footerLeft = (e.currentTarget.textContent || "").trim();
      this.notifyChanged();
    });

    // Floating Image Quickbar buttons (resize 25%/50%/75%/100%, align left/center/right, wrap into Smart Figure Card)
    this.imgQuickBarEl?.addEventListener("mousedown", (e) => e.preventDefault());
    this.imgQuickBarEl?.addEventListener("click", (e) => {
      const img = this._activeImgEl;
      if (!img || !this.editor.contains(img)) { this.hideImgQuickBar(); return; }
      const wAttr = e.target.closest("[data-wimg-w]")?.getAttribute("data-wimg-w");
      const alignAttr = e.target.closest("[data-wimg-align]")?.getAttribute("data-wimg-align");
      const toCard = e.target.closest("[data-wimg-card]");
      this.pushUndoSnapshot();
      if (wAttr) {
        img.style.width = wAttr;
        img.style.maxWidth = "100%";
        img.style.height = "auto";
        showToast(`图片宽度已调整为 ${wAttr}`);
      } else if (alignAttr) {
        img.style.display = "block";
        if (alignAttr === "center") { img.style.marginLeft = "auto"; img.style.marginRight = "auto"; }
        else if (alignAttr === "right") { img.style.marginLeft = "auto"; img.style.marginRight = "0"; }
        else { img.style.marginLeft = "0"; img.style.marginRight = "auto"; }
        showToast(`图片对齐已设为${alignAttr === "center" ? "居中" : alignAttr === "right" ? "右对齐" : "左对齐"}`);
      } else if (toCard) {
        const src = img.getAttribute("src") || "";
        const alt = img.getAttribute("alt") || "插图说明";
        const fig = document.createElement("figure");
        fig.className = "smart-figure";
        fig.setAttribute("data-layout", "center");
        fig.style.width = "82%";
        fig.setAttribute("contenteditable", "false");
        fig.innerHTML = `<div class="smart-figure-bar"><span>智能防乱跑图卡</span><span><button type="button" data-fig-layout="center">居中</button><button type="button" data-fig-layout="left">左环绕</button><button type="button" data-fig-layout="right">右环绕</button><button type="button" data-fig-layout="full">通栏</button><button type="button" data-fig-w="50%">50%</button><button type="button" data-fig-w="80%">80%</button><button type="button" data-fig-w="100%">100%</button></span></div><img src="${escapeXml(src)}" alt="${escapeXml(alt)}"/><figcaption contenteditable="true">${escapeXml(alt)}</figcaption>`;
        img.replaceWith(fig);
        this.hideImgQuickBar();
        showToast("已升级为智能防乱跑图卡");
      }
      this.syncFromWysiwyg();
    });

    // Clean print lifecycle (clear find marks, hide floating bars, and ensure raw-md renders cleanly for print!)
    window.addEventListener("beforeprint", () => {
      if (!document.getElementById("studio-word")?.classList.contains("active")) return;
      this.clearFindHighlights();
      this.hideImgQuickBar();
      this.floatingPill?.classList.remove("visible");
      if (this.state.mode === "raw-md") {
        this.ensureEditorSyncedFromSource();
        if (this.paperEl?.parentElement) {
          this.paperEl.parentElement.style.display = "block";
          this._rawMdPrintRestore = true;
        }
      }
    });
    window.addEventListener("afterprint", () => {
      if (this._rawMdPrintRestore) {
        this._rawMdPrintRestore = false;
        if (this.state.mode === "raw-md" && this.paperEl?.parentElement) {
          this.paperEl.parentElement.style.display = "none";
        }
      }
    });

    // Format Painter (格式刷 — click once for single use, double-click for continuous lock!)
    const painterBtn = document.getElementById("word-btn-painter");
    if (painterBtn) {
      const samplePainter = (locked = false) => {
        if (this.state.painterStyle && !locked) {
          this.state.painterStyle = null;
          this.state.painterLocked = false;
          painterBtn.classList.remove("active");
          showToast("已退出格式刷");
          return;
        }
        const sel = window.getSelection();
        const node = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement) : null;
        if (node && this.editor.contains(node)) {
          const cs = window.getComputedStyle(node);
          this.state.painterStyle = {
            fontFamily: cs.fontFamily,
            fontWeight: cs.fontWeight,
            fontStyle: cs.fontStyle,
            color: cs.color,
            backgroundColor: cs.backgroundColor,
            fontSize: cs.fontSize,
            textDecoration: cs.textDecorationLine
          };
          this.state.painterLocked = locked;
          painterBtn.classList.add("active");
          showToast(locked ? "格式刷已锁定（连续刷取，按 Esc 退出）" : "格式刷已取样（含字体/字号/颜色）：框选目标文字即可刷入样式");
        } else {
          this.state.painterStyle = { fontWeight: "700", color: "#1f4b8f" };
          this.state.painterLocked = locked;
          painterBtn.classList.add("active");
          showToast("格式刷已就绪：框选文字即可应用重点样式");
        }
      };
      painterBtn.onclick = () => samplePainter(false);
      painterBtn.ondblclick = () => samplePainter(true);
    }

    document.querySelectorAll("[data-word-mode]").forEach(btn => {
      btn.onclick = () => this.setMode(btn.getAttribute("data-word-mode"));
    });

    // Smart Non-Jumping Image Card + High-Res Offscreen Canvas Auto-Compressor (never freezes!)
    document.getElementById("word-btn-smart-img")?.addEventListener("click", () => this.insertSmartImageCard());
    const imgFile = document.getElementById("word-img-upload");
    if (imgFile) {
      imgFile.onchange = (e) => {
        const f = e.target.files?.[0];
        if (!f) return;
        this.optimizeAndInsertImageFile(f);
        imgFile.value = "";
      };
    }

    // Tables & Full Contextual Word Table Quick-Bar
    document.getElementById("word-btn-table")?.addEventListener("click", () => this.insertTable(false));
    document.getElementById("word-btn-threeline-table")?.addEventListener("click", () => this.insertTable(true));
    document.getElementById("word-btn-custom-table")?.addEventListener("click", () => this.openCustomTableModal());
    document.getElementById("word-tbl-add-row-above")?.addEventListener("click", () => this.modifyActiveTable("add-row-above"));
    document.getElementById("word-tbl-add-row")?.addEventListener("click", () => this.modifyActiveTable("add-row"));
    document.getElementById("word-tbl-add-col-left")?.addEventListener("click", () => this.modifyActiveTable("add-col-left"));
    document.getElementById("word-tbl-add-col")?.addEventListener("click", () => this.modifyActiveTable("add-col"));
    document.getElementById("word-tbl-del-row")?.addEventListener("click", () => this.modifyActiveTable("del-row"));
    document.getElementById("word-tbl-del-col")?.addEventListener("click", () => this.modifyActiveTable("del-col"));
    document.getElementById("word-tbl-merge")?.addEventListener("click", () => this.modifyActiveTable("merge"));
    document.getElementById("word-tbl-split")?.addEventListener("click", () => this.modifyActiveTable("split"));
    document.getElementById("word-tbl-bg")?.addEventListener("input", (e) => this.modifyActiveTable("cell-bg", e.target.value));
    document.getElementById("word-tbl-align")?.addEventListener("click", () => this.modifyActiveTable("cell-align"));
    document.getElementById("word-tbl-autofit")?.addEventListener("click", () => this.modifyActiveTable("autofit"));
    document.getElementById("word-tbl-style")?.addEventListener("click", () => this.modifyActiveTable("toggle-style"));
    document.getElementById("word-tbl-del-tbl")?.addEventListener("click", () => this.modifyActiveTable("del-table"));
    document.getElementById("word-tbl-close")?.addEventListener("click", () => this.tableBarEl?.classList.remove("open"));

    document.getElementById("word-btn-checklist")?.addEventListener("click", () => {
      this.insertHtmlAtEndOrSelection(`<ul style="list-style:none;padding-left:6px;"><li><input type="checkbox" style="margin-right:8px;"/>待办事项 1：点击复选框即时完成</li><li><input type="checkbox" checked style="margin-right:8px;"/>已完成事项 2</li></ul>`);
    });

    document.getElementById("word-btn-insert-toc")?.addEventListener("click", () => this.insertOrUpdatePrintableToc(true));

    // Clean Typography & Pangu Spacing
    document.getElementById("word-btn-clean-format")?.addEventListener("click", () => this.oneClickCleanTypography());

    // NEW Pain-Point Killer: 1-Click Ghost Blank-Page & Trailing Empty-Paragraph Killer!
    document.getElementById("word-btn-kill-blanks")?.addEventListener("click", () => this.killGhostBlankPages());

    // NEW Pain-Point Killer: 1-Click Deterministic Reversible Multi-Level Section Numbering (1 / 1.1 / 1.1.1)!
    document.getElementById("word-btn-auto-number")?.addEventListener("click", () => this.toggleDeterministicNumbering());

    // First-line 2em indent
    const indentBtn = document.getElementById("word-btn-indent2em");
    if (indentBtn) {
      indentBtn.onclick = () => {
        this.state.indent2em = !this.state.indent2em;
        this.editor.classList.toggle("indent-2em", this.state.indent2em);
        indentBtn.classList.toggle("active", this.state.indent2em);
        showToast(this.state.indent2em ? "已开启正文首行缩进 2 字符" : "已关闭首行缩进");
        this.notifyChanged();
      };
    }

    // Cover Page Skip Page Numbering
    const coverSkipBtn = document.getElementById("word-btn-cover-skip");
    if (coverSkipBtn) {
      coverSkipBtn.onclick = () => {
        this.state.coverSkipPageNum = !this.state.coverSkipPageNum;
        coverSkipBtn.classList.toggle("active", this.state.coverSkipPageNum);
        this.updatePageFooterNumbering();
        showToast(this.state.coverSkipPageNum ? "已启用「封面不计页码，正文从第 1 页起算」（免分节符！）" : "已恢复常规连续页码");
        this.notifyChanged();
      };
    }

    document.getElementById("word-btn-watermark")?.addEventListener("click", () => {
      if (this.state.watermark) {
        this.setWatermark("");
        showToast("已一键清除文档水印");
      } else {
        this.setWatermark("AIROFFICE · 内部机密");
        showToast("已添加防伪斜向水印（再次点击可一键清除）");
      }
    });

    document.getElementById("word-btn-comment")?.addEventListener("click", () => {
      const selText = window.getSelection()?.toString().trim() || "当前段落重点";
      openModal({
        title: "添加审阅批注",
        bodyHtml: `<div class="dialog-field"><label>关联原文片段</label><div style="padding:6px 10px;background:var(--bg-subtle);border-radius:6px;font-size:12px;">“${escapeXml(selText.slice(0, 60))}”</div></div>
          <div class="dialog-field"><label>批注意见</label><input id="word-cmt-input" class="dialog-input" value="建议此处补充 2027 Q1 量化数据佐证。"/></div>`,
        confirmText: "添加批注",
        onConfirm: () => {
          const val = document.getElementById("word-cmt-input")?.value.trim();
          if (val) {
            this.state.comments.unshift({
              id: `c_${Date.now()}`,
              quote: selText.slice(0, 42),
              text: val,
              time: new Date().toLocaleTimeString("zh-CN", { hour12: false })
            });
            this.renderComments();
            document.getElementById("word-right-pane")?.classList.remove("collapsed");
            showToast("已添加文档审阅批注");
            this.notifyChanged();
          }
        }
      });
    });

    document.getElementById("word-btn-find")?.addEventListener("click", () => {
      const bar = document.getElementById("word-find-bar");
      if (bar?.classList.contains("open")) this.closeFindBar();
      else this.openFindBar({ showReplace: false });
    });
    document.getElementById("word-find-toggle-replace")?.addEventListener("click", () => {
      const bar = document.getElementById("word-find-bar");
      if (!bar) return;
      const expanded = bar.classList.toggle("show-replace");
      const btn = document.getElementById("word-find-toggle-replace");
      if (btn) btn.textContent = expanded ? "▾ 替换" : "▸ 替换";
      if (expanded) document.getElementById("word-replace-input")?.focus();
    });
    const wordFindInp = document.getElementById("word-find-input");
    if (wordFindInp) {
      wordFindInp.addEventListener("input", () => {
        if (this._findTimer) clearTimeout(this._findTimer);
        this._findTimer = setTimeout(() => this.runFind({ scroll: true }), 80);
      });
      wordFindInp.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          this.navigateFind(e.shiftKey ? -1 : 1);
        } else if (e.key === "Escape") {
          e.preventDefault();
          this.closeFindBar();
        }
      });
    }
    document.getElementById("word-replace-input")?.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        this.executeReplaceOne();
      } else if (e.key === "Escape") {
        e.preventDefault();
        this.closeFindBar();
      }
    });
    document.getElementById("word-find-prev")?.addEventListener("click", () => this.navigateFind(-1));
    document.getElementById("word-find-next")?.addEventListener("click", () => this.navigateFind(1));
    document.getElementById("word-find-case")?.addEventListener("click", (e) => {
      this.findState.caseSensitive = !this.findState.caseSensitive;
      e.currentTarget.classList.toggle("active", this.findState.caseSensitive);
      this.runFind({ scroll: true });
    });
    document.getElementById("word-find-whole")?.addEventListener("click", (e) => {
      this.findState.wholeWord = !this.findState.wholeWord;
      e.currentTarget.classList.toggle("active", this.findState.wholeWord);
      this.runFind({ scroll: true });
    });
    document.getElementById("word-find-regex")?.addEventListener("click", (e) => {
      this.findState.useRegex = !this.findState.useRegex;
      e.currentTarget.classList.toggle("active", this.findState.useRegex);
      this.runFind({ scroll: true });
    });
    document.getElementById("word-replace-one")?.addEventListener("click", () => this.executeReplaceOne());
    document.getElementById("word-replace-exec")?.addEventListener("click", () => this.executeReplaceAll());
    document.getElementById("word-find-close")?.addEventListener("click", () => this.closeFindBar());

    // New practical Office insert & tools actions
    document.getElementById("word-btn-page-setup")?.addEventListener("click", () => this.openPageSetupModal());
    document.getElementById("word-btn-link")?.addEventListener("click", () => this.openLinkModal());
    document.getElementById("word-btn-textbox")?.addEventListener("click", () => this.insertTextBox());
    document.getElementById("word-btn-symbol")?.addEventListener("click", () => this.openSymbolModal());
    document.getElementById("word-btn-footnote")?.addEventListener("click", () => this.insertFootnote());
    document.getElementById("word-btn-bookmark")?.addEventListener("click", () => this.insertBookmark());
    document.getElementById("word-btn-watermark-custom")?.addEventListener("click", () => this.openCustomWatermarkModal());
    document.getElementById("word-btn-track-changes")?.addEventListener("click", () => this.toggleTrackChanges());
    document.getElementById("word-btn-accept-all")?.addEventListener("click", () => this.acceptAllRevisions());
    document.getElementById("word-btn-reject-all")?.addEventListener("click", () => this.rejectAllRevisions());
    document.getElementById("word-btn-codeblock")?.addEventListener("click", () => {
      this.insertHtmlAtEndOrSelection(`<pre class="word-code-block"><code>// 代码示例\nconsole.log("AirOffice");</code></pre><p></p>`);
    });
    document.getElementById("word-btn-hr")?.addEventListener("click", () => {
      this.insertHtmlAtEndOrSelection(`<hr style="border:none;border-top:1px solid var(--border-strong);margin:18px 0;"/><p></p>`);
    });
    document.getElementById("word-btn-pagebreak")?.addEventListener("click", () => {
      this.insertHtmlAtEndOrSelection(`<div class="word-page-break" contenteditable="false"></div><p></p>`);
      showToast("已插入分页符");
    });
    document.getElementById("word-btn-datetime")?.addEventListener("click", () => {
      const now = new Date();
      const pad = (n) => String(n).padStart(2, "0");
      const str = `${now.getFullYear()}年${pad(now.getMonth() + 1)}月${pad(now.getDate())}日 ${pad(now.getHours())}:${pad(now.getMinutes())}`;
      this.insertHtmlAtEndOrSelection(`<span>${str}</span>`);
    });
    document.getElementById("word-btn-wordcount")?.addEventListener("click", () => this.openWordCountModal());
    document.getElementById("word-btn-case-convert")?.addEventListener("click", () => this.openCaseConvertModal());
    document.getElementById("word-btn-print")?.addEventListener("click", () => {
      this.clearFindHighlights();
      window.print();
    });

    const layoutBtn = document.getElementById("word-btn-fluid");
    if (layoutBtn) {
      layoutBtn.onclick = () => {
        this.state.fluidLayout = !this.state.fluidLayout;
        this.paperEl.classList.toggle("fluid-mode", this.state.fluidLayout);
        layoutBtn.classList.toggle("active", this.state.fluidLayout);
        showToast(this.state.fluidLayout ? "已切换宽幅视图" : "已恢复 A4 视图");
      };
    }

    const toggleOutline = (forceCollapsed = null) => {
      const pane = document.getElementById("word-left-pane");
      if (!pane) return;
      const collapsed = forceCollapsed === null ? pane.classList.toggle("collapsed") : (pane.classList.toggle("collapsed", forceCollapsed), forceCollapsed);
      document.getElementById("word-btn-toggle-outline")?.classList.toggle("active", !collapsed);
    };
    document.getElementById("word-btn-toggle-outline")?.addEventListener("click", () => toggleOutline());
    document.getElementById("word-outline-close")?.addEventListener("click", () => toggleOutline(true));

    document.getElementById("word-export-docx")?.addEventListener("click", () => this.exportDocx());
    document.getElementById("word-export-md")?.addEventListener("click", () => this.exportMarkdown());
    document.getElementById("word-export-json")?.addEventListener("click", () => this.exportJson());
    document.getElementById("word-export-pdf")?.addEventListener("click", () => this.exportPdf());
    document.getElementById("word-export-rtf")?.addEventListener("click", () => this.exportRtf());

    // Structured Config / Data / SQL Preview Quick-Bar Controls (JSON / SQL / YAML / XML / CONF)
    const kindSel = document.getElementById("struct-kind-select");
    if (kindSel) {
      kindSel.onchange = () => {
        const nextKind = kindSel.value;
        const extMap = { json: ".json", sql: ".sql", yaml: ".yaml", xml: ".xml", conf: ".conf" };
        const hdrMap = { json: "JSON 源码", sql: "SQL 源码", yaml: "YAML 源码", xml: "XML 源码", conf: "CONF 源码" };
        this.state.structuredKind = nextKind;
        if (!this.state.originalSource) this.state.structuredExt = extMap[nextKind] || ".txt";
        const hdr = this.mdSplitPane?.querySelector(".pane-header span:first-child");
        if (hdr) hdr.textContent = hdrMap[nextKind] || "源码";
        this.renderStructuredPreview(this.mdTextarea.value, { applyToTextarea: false });
        showToast(`已切换结构化解析器为 ${nextKind.toUpperCase()}（原文保持未改动）`);
      };
    }
    document.getElementById("json-btn-fullscreen")?.addEventListener("click", () => this.toggleStructuredFullscreen());
    document.getElementById("struct-btn-view-tree")?.addEventListener("click", () => this.setStructuredView("tree"));
    document.getElementById("struct-btn-view-pretty")?.addEventListener("click", () => this.setStructuredView("pretty"));
    document.getElementById("struct-btn-view-graph")?.addEventListener("click", () => this.setStructuredView("graph"));
    document.getElementById("struct-btn-view-table")?.addEventListener("click", () => this.setStructuredView("table"));
    document.getElementById("json-btn-pretty2")?.addEventListener("click", () => this.formatCurrentJson({ indent: 2 }));
    document.getElementById("json-btn-pretty4")?.addEventListener("click", () => this.formatCurrentJson({ indent: 4 }));
    document.getElementById("json-btn-minify")?.addEventListener("click", () => this.formatCurrentJson({ minify: true }));
    document.getElementById("json-btn-sort-keys")?.addEventListener("click", () => this.formatCurrentJson({ indent: 2, sortKeys: true }));
    document.getElementById("json-btn-restore-orig")?.addEventListener("click", () => this.restoreOriginalSource());
    document.getElementById("json-btn-export")?.addEventListener("click", () => this.exportJson());
    document.getElementById("json-btn-copy")?.addEventListener("click", async () => {
      const txt = this.state.mode === "json" ? this.mdTextarea.value : (this.state.jsonSource || this.editor.innerText);
      try {
        await navigator.clipboard.writeText(txt);
        showToast(`已复制当前 ${this.state.structuredKind.toUpperCase()} 文本到剪贴板`);
      } catch (_) {
        showToast("已选中源码文本，请按 ⌘C / Ctrl+C 复制");
      }
    });
    document.getElementById("json-btn-to-excel")?.addEventListener("click", () => this.sendJsonToExcel());
  },

  initSplitResizer() {
    const resizer = this.splitResizer;
    const mdPane = this.mdSplitPane;
    const studioBody = document.getElementById("word-studio-body");
    if (!resizer || !mdPane || !studioBody) return;

    let dragging = false;

    const applyClientX = (clientX) => {
      const mdRect = mdPane.getBoundingClientRect();
      const bodyRect = studioBody.getBoundingClientRect();
      const rightPane = document.getElementById("word-right-pane");
      const rightW = (rightPane && !rightPane.classList.contains("collapsed") && window.getComputedStyle(rightPane).display !== "none")
        ? rightPane.getBoundingClientRect().width
        : 0;
      const minW = 200;
      const maxW = Math.max(minW + 40, bodyRect.right - rightW - mdRect.left - 220);
      const nextW = Math.round(Math.min(maxW, Math.max(minW, clientX - mdRect.left)));
      mdPane.style.width = `${nextW}px`;
      mdPane.style.flex = "0 0 auto";
      this.state.splitWidthPx = nextW;
    };

    const startDrag = (e) => {
      if (dragging) return;
      if (e.button !== undefined && e.button !== 0) return;
      dragging = true;
      e.preventDefault();
      resizer.classList.add("dragging");
      document.body.classList.add("resizing-split");
      if (e.pointerId !== undefined && resizer.setPointerCapture) {
        try { resizer.setPointerCapture(e.pointerId); } catch (_) {}
      }
    };

    const onMove = (e) => {
      if (!dragging) return;
      applyClientX(e.clientX);
    };

    const stopDrag = () => {
      if (!dragging) return;
      dragging = false;
      resizer.classList.remove("dragging");
      document.body.classList.remove("resizing-split");
    };

    resizer.addEventListener("pointerdown", startDrag);
    resizer.addEventListener("mousedown", startDrag);
    window.addEventListener("pointermove", onMove);
    window.addEventListener("mousemove", onMove);
    window.addEventListener("pointerup", stopDrag);
    window.addEventListener("mouseup", stopDrag);
    resizer.addEventListener("dblclick", () => {
      this.state.splitWidthPx = 0;
      mdPane.style.width = "46%";
      mdPane.style.flex = "0 0 auto";
      showToast("已恢复左右默认分屏比例 (46% / 54%)");
    });
  },

  bindEditorEvents() {
    const scheduleWysiwygSync = () => {
      const approxNodes = this.editor.childElementCount || 0;
      const delay = approxNodes < 80 && this.state.mode !== "split-md" ? 0 : approxNodes < 500 ? 110 : 260;
      if (this._wysiwygInputTimer) clearTimeout(this._wysiwygInputTimer);
      if (delay === 0) {
        this.syncFromWysiwyg();
      } else {
        this._wysiwygInputTimer = setTimeout(() => {
          this._wysiwygInputTimer = null;
          this.syncFromWysiwyg();
        }, delay);
      }
    };

    this.editor.addEventListener("compositionstart", () => {
      this._isComposing = true;
      if (Date.now() - this._lastTypingSnapAt > 750) {
        this._lastTypingSnapAt = Date.now();
        this.pushUndoSnapshot();
      }
    });

    this.editor.addEventListener("compositionend", (e) => {
      this._isComposing = false;
      if (this.state.trackChanges && this.state.mode === "wysiwyg" && !this._bigText && e.data) {
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0) {
          const r = sel.getRangeAt(0);
          const anchorEl = r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement;
          if (!anchorEl?.closest?.("ins.word-rev-ins") && r.startContainer.nodeType === 3 && r.startOffset >= e.data.length) {
            const txtNode = r.startContainer;
            const endOff = r.startOffset;
            const startOff = endOff - e.data.length;
            if (txtNode.nodeValue.slice(startOff, endOff) === e.data) {
              const wrapRange = document.createRange();
              wrapRange.setStart(txtNode, startOff);
              wrapRange.setEnd(txtNode, endOff);
              const ins = document.createElement("ins");
              ins.className = "word-rev-ins";
              ins.setAttribute("data-author", "AirOffice");
              ins.setAttribute("data-date", new Date().toISOString().slice(0, 19) + "Z");
              wrapRange.deleteContents();
              ins.textContent = e.data;
              wrapRange.insertNode(ins);
              const after = document.createRange();
              after.setStart(ins.firstChild, ins.textContent.length);
              after.collapse(true);
              sel.removeAllRanges();
              sel.addRange(after);
            }
          }
        }
      }
      this.saveEditorSelection();
      scheduleWysiwygSync();
    });

    this.editor.addEventListener("input", (e) => {
      if (this._isComposing || e.isComposing) return;
      scheduleWysiwygSync();
    });

    const flushMdSourceChange = () => {
      const val = this.mdTextarea.value;
      if (this.state.mode === "json") {
        this.state.jsonSource = val;
        this.state.sourceDirty = val !== this.state.originalSource;
        this.renderStructuredPreview(val, { applyToTextarea: false });
        this.notifyChanged();
        return;
      }
      if (this.state.mode === "raw-md") {
        this._largeDocState = val.length > 250_000 ? { kind: "md", fullText: val, renderedChars: 0 } : null;
        this.refreshOutlineAndStats();
        this.notifyChanged();
        return;
      }
      if (val.length > 250_000) {
        this.renderLargeDocumentChunked("md", val, 120_000);
      } else {
        this._largeDocState = null;
        this.editor.innerHTML = enhanceMarkdownProHtml(markdownToHtml(val), val);
        this.repairBrokenImages();
      }
      this.refreshOutlineAndStats();
      this.notifyChanged();
    };

    this.mdTextarea.addEventListener("beforeinput", (e) => {
      if (e.isComposing) return;
      if (Date.now() - this._lastTypingSnapAt > 750) {
        this._lastTypingSnapAt = Date.now();
        this.pushUndoSnapshot();
      }
    });

    this.mdTextarea.addEventListener("compositionstart", () => {
      if (Date.now() - this._lastTypingSnapAt > 750) {
        this._lastTypingSnapAt = Date.now();
        this.pushUndoSnapshot();
      }
    });

    this.mdTextarea.addEventListener("compositionend", () => {
      this._sourceVersion++;
      this._parsedCache = null;
      flushMdSourceChange();
    });

    this.mdTextarea.addEventListener("input", (e) => {
      if (e.isComposing) return;
      this._sourceVersion++;
      this._parsedCache = null;
      this._prettyLimit = 120_000;
      const len = this.mdTextarea.value.length;
      const delay = len < 8_000 ? 0 : len < 100_000 ? 120 : 280;
      if (this._mdInputTimer) clearTimeout(this._mdInputTimer);
      if (delay === 0) {
        flushMdSourceChange();
      } else {
        const badge = document.getElementById("json-status-badge");
        if (this.state.mode === "json" && badge) {
          badge.style.color = "var(--ink-secondary)";
          badge.textContent = `⚡ 大文本极速同步中（${(len / 1024).toFixed(0)} KB）...`;
        }
        this._mdInputTimer = setTimeout(() => {
          this._mdInputTimer = null;
          flushMdSourceChange();
        }, delay);
      }
    });

    // Large paste into textarea: avoid blocking paste commit frame!
    this.mdTextarea.addEventListener("paste", (e) => {
      this.pushUndoSnapshot();
      const txt = e.clipboardData?.getData("text/plain") || "";
      if (txt.length > 50_000) {
        const badge = document.getElementById("json-status-badge");
        if (this.state.mode === "json" && badge) {
          badge.style.color = "var(--ink-secondary)";
          badge.textContent = `⚡ 正在极速载入 ${(txt.length / 1024).toFixed(0)} KB 粘贴内容...`;
        }
      }
    });

    // True on-demand hydration when user expands a deferred <details class="st-node st-lazy">
    this.editor.addEventListener("toggle", (e) => {
      const details = e.target;
      if (!details || details.tagName !== "DETAILS" || !details.open) return;
      const lazyAttr = details.getAttribute("data-st-lazy");
      if (lazyAttr === null) return;
      const id = Number(lazyAttr);
      details.removeAttribute("data-st-lazy");
      details.classList.remove("st-lazy");
      details.querySelector(":scope > summary > .st-lazy-hint")?.remove();
      const container = details.querySelector(":scope > .st-children");
      if (container) {
        container.innerHTML = hydrateLazyTreeEntry(this._lazyStore, id);
      }
    }, true);

    // Detect table click, Smart Figure, Raw Image, Mermaid toggle, Lazy Tree Load-More, and Structured Preview header actions
    this.editor.addEventListener("click", (e) => {
      const moreBtn = e.target.closest("[data-st-more]");
      if (moreBtn) {
        const id = Number(moreBtn.getAttribute("data-st-more"));
        const html = hydrateLazyTreeEntry(this._lazyStore, id);
        const holder = moreBtn.closest(".st-leaf") || moreBtn;
        holder.insertAdjacentHTML("beforebegin", html);
        holder.remove();
        return;
      }
      const prettyMoreBtn = e.target.closest("[data-pretty-more]");
      if (prettyMoreBtn) {
        const action = prettyMoreBtn.getAttribute("data-pretty-more");
        this._prettyLimit = action === "all" ? Infinity : (this._prettyLimit + 250_000);
        this.renderStructuredPreview(this.mdTextarea.value, { applyToTextarea: false });
        return;
      }
      const largeDocBtn = e.target.closest("[data-large-doc-more]");
      if (largeDocBtn && this._largeDocState) {
        const action = largeDocBtn.getAttribute("data-large-doc-more");
        const nextChars = action === "all" ? this._largeDocState.fullText.length : (this._largeDocState.renderedChars + 250_000);
        this.renderLargeDocumentChunked(this._largeDocState.kind, this._largeDocState.fullText, nextChars);
        this.refreshOutlineAndStats();
        return;
      }

      const structFsBtn = e.target.closest("[data-toggle-struct-fs]");
      if (structFsBtn) {
        this.toggleStructuredFullscreen();
        return;
      }
      const structViewBtn = e.target.closest("[data-struct-view]");
      if (structViewBtn) {
        this.setStructuredView(structViewBtn.getAttribute("data-struct-view"));
        return;
      }
      const treeExpBtn = e.target.closest("[data-tree-expand]");
      if (treeExpBtn) {
        const expand = treeExpBtn.getAttribute("data-tree-expand") === "all";
        if (expand) {
          // Budgeted expand so massive multi-MB trees never freeze the browser
          const lazyNodes = Array.from(this.editor.querySelectorAll("details.st-lazy"));
          let hydrated = 0;
          for (const d of lazyNodes) {
            if (hydrated >= 120) break;
            const id = Number(d.getAttribute("data-st-lazy"));
            d.removeAttribute("data-st-lazy");
            d.classList.remove("st-lazy");
            d.querySelector(":scope > summary > .st-lazy-hint")?.remove();
            const container = d.querySelector(":scope > .st-children");
            if (container) container.innerHTML = hydrateLazyTreeEntry(this._lazyStore, id, { maxTotalNodes: 60 });
            hydrated++;
          }
          this.editor.querySelectorAll("details.st-node").forEach(d => { d.open = true; });
          if (lazyNodes.length > 120) {
            showToast(`大文件已安全展开当前层（共 ${lazyNodes.length} 个深层分支，其余节点点击即可瞬时展开）`);
          }
        } else {
          this.editor.querySelectorAll("details.st-node").forEach(d => { d.open = false; });
        }
        return;
      }

      const mermaidToggle = e.target.closest("[data-toggle-mermaid-src]");
      if (mermaidToggle) {
        const card = mermaidToggle.closest(".mermaid-diagram-card");
        if (card) {
          const showingSrc = card.classList.toggle("show-src");
          mermaidToggle.textContent = showingSrc ? "渲染流程图" : "查看源码";
        }
        return;
      }

      // AirMD: Obsidian [[WikiLink]] jump to matching heading
      const wikiBtn = e.target.closest(".md-wikilink-pill[data-md-wikilink]");
      if (wikiBtn) {
        e.preventDefault();
        const target = (wikiBtn.getAttribute("data-md-wikilink") || "").trim().toLowerCase();
        const headings = Array.from(this.editor.querySelectorAll("h1, h2, h3, h4"));
        const match = headings.find(h => (h.textContent || "").trim().toLowerCase().includes(target));
        if (match) {
          match.scrollIntoView({ behavior: "smooth", block: "center" });
          match.classList.add("md-jump-flash");
          setTimeout(() => match.classList.remove("md-jump-flash"), 1200);
          showToast(`已通过双向链接跳转至「${match.textContent.trim()}」`);
        } else {
          showToast(`未在当前文档找到匹配章节「${wikiBtn.getAttribute("data-md-wikilink")}」，可新增同名标题建立锚点`, "i");
        }
        return;
      }

      // AirMD: Bear / Obsidian #Tag pill click -> open Tags & Links inspector
      const tagPill = e.target.closest(".md-tag-pill[data-md-tag]");
      if (tagPill) {
        e.preventDefault();
        this.openMdTagsAndLinksModal(tagPill.getAttribute("data-md-tag") || "");
        return;
      }

      // AirDoc: Notion-style clickable Status Pill cycling
      const statusPill = e.target.closest(".word-status-pill");
      if (statusPill) {
        e.preventDefault();
        this.pushUndoSnapshot();
        const cycle = [
          { state: "progress", text: "进行中" },
          { state: "done", text: "已完成" },
          { state: "review", text: "待评审" },
          { state: "risk", text: "高风险" }
        ];
        const cur = statusPill.getAttribute("data-status") || "progress";
        const next = cycle[(cycle.findIndex(c => c.state === cur) + 1) % cycle.length];
        statusPill.setAttribute("data-status", next.state);
        statusPill.textContent = next.text;
        this.syncFromWysiwyg();
        return;
      }

      // AirJSON: JSON Crack Graph node click -> copy JSONPath
      const graphNode = e.target.closest(".json-graph-node[data-json-path]");
      if (graphNode) {
        const jpath = graphNode.getAttribute("data-json-path") || "$";
        this.editor.querySelectorAll(".json-graph-node.selected").forEach(n => n.classList.remove("selected"));
        graphNode.classList.add("selected");
        try { navigator.clipboard?.writeText(jpath); } catch (_) {}
        const qInp = document.getElementById("json-query-input");
        if (qInp) { qInp.value = jpath; this.runJsonPathQuery(jpath); }
        showToast(`已选中节点并复制 JSONPath：${jpath}`);
        return;
      }

      // AirJSON: Graph zoom controls
      const graphZoomBtn = e.target.closest("[data-json-graph-zoom]");
      if (graphZoomBtn) {
        const act = graphZoomBtn.getAttribute("data-json-graph-zoom");
        if (act === "in") this.state.jsonGraphZoom = Math.min(1.8, +(this.state.jsonGraphZoom + 0.15).toFixed(2));
        else if (act === "out") this.state.jsonGraphZoom = Math.max(0.45, +(this.state.jsonGraphZoom - 0.15).toFixed(2));
        else this.state.jsonGraphZoom = 1;
        const stage = this.editor.querySelector(".json-graph-stage");
        if (stage) stage.style.transform = `scale(${this.state.jsonGraphZoom})`;
        const pct = this.editor.querySelector("#json-graph-zoom-pct");
        if (pct) pct.textContent = `${Math.round(this.state.jsonGraphZoom * 100)}%`;
        return;
      }

      // AirJSON: Table view sort column / send to Excel
      const jTblSort = e.target.closest("th[data-json-table-sort]");
      if (jTblSort) {
        const col = Number(jTblSort.getAttribute("data-json-table-sort"));
        if (this.state.jsonTableSortCol === col) this.state.jsonTableSortAsc = !this.state.jsonTableSortAsc;
        else { this.state.jsonTableSortCol = col; this.state.jsonTableSortAsc = true; }
        this.renderStructuredPreview(this.mdTextarea.value, { applyToTextarea: false });
        return;
      }
      if (e.target.closest("[data-json-table-excel]")) {
        this.sendJsonToExcel();
        return;
      }

      // AirJSON: Click any key in Tree View to copy its exact JSONPath
      if (this.state.mode === "json" && this.state.structuredView === "tree") {
        const keyEl = e.target.closest(".st-tree .json-key, .structured-tree .json-key");
        if (keyEl) {
          const segs = [];
          const cleanKey = (t) => String(t || "").trim().replace(/^"|"$/g, "").replace(/:$/, "");
          const ownKey = cleanKey(keyEl.textContent);
          if (ownKey) segs.unshift(ownKey);
          let cur = keyEl.closest("details.st-node");
          if (cur && keyEl.closest("summary") && keyEl.closest("summary").parentElement === cur) {
            cur = cur.parentElement?.closest("details.st-node");
          }
          while (cur) {
            const sumKey = cur.querySelector(":scope > summary .json-key");
            if (sumKey) {
              const sk = cleanKey(sumKey.textContent);
              if (sk && sk !== "Root") segs.unshift(sk);
            }
            cur = cur.parentElement?.closest("details.st-node");
          }
          const pathStr = "$" + segs.map(s => /^\[\d+\]$/.test(s) ? s : (/^[A-Za-z_$][\w$]*$/.test(s) ? `.${s}` : `["${s}"]`)).join("");
          try { navigator.clipboard?.writeText(pathStr); } catch (_) {}
          showToast(`已复制节点 JSONPath：${pathStr}`);
          return;
        }
      }

      const fnLink = e.target.closest(".word-fn-ref a");
      if (fnLink) {
        e.preventDefault();
        const targetId = (fnLink.getAttribute("href") || "").replace(/^#/, "");
        const targetEl = targetId ? document.getElementById(targetId) : null;
        targetEl?.scrollIntoView({ behavior: "smooth", block: "center" });
        return;
      }

      // Direct click on any <img> inside WYSIWYG editor -> show floating image resize & align quickbar
      const clickedImg = e.target.closest("img");
      if (clickedImg && this.editor.contains(clickedImg) && this.state.mode === "wysiwyg" && !this._bigText && !clickedImg.closest(".smart-figure")) {
        if (this._activeImgEl && this._activeImgEl !== clickedImg) {
          this._activeImgEl.classList.remove("word-img-selected");
        }
        this._activeImgEl = clickedImg;
        clickedImg.classList.add("word-img-selected");
        if (this.imgQuickBarEl) {
          const rect = clickedImg.getBoundingClientRect();
          this.imgQuickBarEl.style.top = `${Math.max(58, rect.top - 42)}px`;
          this.imgQuickBarEl.style.left = `${Math.min(window.innerWidth - 360, Math.max(72, rect.left))}px`;
          this.imgQuickBarEl.classList.add("visible");
        }
      } else {
        this.hideImgQuickBar();
      }

      const cell = e.target.closest("td, th");
      const tbl = e.target.closest("table");
      if (tbl && !tbl.classList.contains("bigtext-viewer-table") && !tbl.classList.contains("json-data-table")) {
        this.activeTableEl = tbl;
        this.activeCellEl = cell;
        this.tableBarEl?.classList.add("open");
      } else {
        this.tableBarEl?.classList.remove("open");
      }

      const layoutAttr = e.target.getAttribute("data-fig-layout");
      const widthAttr = e.target.getAttribute("data-fig-w");
      const fig = e.target.closest(".smart-figure");
      if (fig && layoutAttr) {
        this.pushUndoSnapshot();
        fig.setAttribute("data-layout", layoutAttr);
        if (layoutAttr === "left" || layoutAttr === "right") fig.style.width = "46%";
        else if (layoutAttr === "center") fig.style.width = "82%";
        else if (layoutAttr === "full") fig.style.width = "100%";
        showToast(`图卡已锁定为「${layoutAttr}」确定性布局，周围文字绝不崩坏`);
        this.notifyChanged();
      } else if (fig && widthAttr) {
        this.pushUndoSnapshot();
        fig.style.width = widthAttr;
        showToast(`图卡宽度已精确设为 ${widthAttr}`);
        this.notifyChanged();
      }
      this.saveEditorSelection();
      this.syncToolbarToCursor();
    });

    // Live toolbar sync & selection bookmarking on selectionchange / keyup
    let selSyncRaf = 0;
    const scheduleToolbarSync = () => {
      if (document.getElementById("studio-word")?.classList.contains("active")) {
        this.saveEditorSelection();
      }
      if (selSyncRaf) return;
      selSyncRaf = requestAnimationFrame(() => {
        selSyncRaf = 0;
        if (document.getElementById("studio-word")?.classList.contains("active")) {
          this.syncToolbarToCursor();
        }
      });
    };
    document.addEventListener("selectionchange", scheduleToolbarSync);
    this.editor.addEventListener("keyup", scheduleToolbarSync);

    // Close Word right-click context menu & image quickbar on outside mousedown
    document.addEventListener("mousedown", (e) => {
      if (this.ctxMenuEl && this.ctxMenuEl.style.display !== "none" && !this.ctxMenuEl.contains(e.target)) {
        this.ctxMenuEl.style.display = "none";
      }
      if (this._activeImgEl && e.target !== this._activeImgEl && !this.imgQuickBarEl?.contains(e.target)) {
        this.hideImgQuickBar();
      }
    });

    // Word Right-Click Context Menu (text formatting, tables, revisions)
    this.editor.addEventListener("contextmenu", (e) => {
      if (this.state.mode === "json" || this._bigText) return;
      this.saveEditorSelection();
      e.preventDefault();
      this.openWordContextMenu(e.clientX, e.clientY, e.target);
    });

    // Burst undo snapshotting + Track Changes Revision Mode (IME-safe + cross-node Backspace/Delete!)
    this.editor.addEventListener("beforeinput", (e) => {
      if (this.state.mode === "json" || this._bigText) return;
      if (!this._isComposing && !e.isComposing && e.inputType !== "historyUndo" && e.inputType !== "historyRedo") {
        if (Date.now() - this._lastTypingSnapAt > 750) {
          this._lastTypingSnapAt = Date.now();
          this.pushUndoSnapshot();
        }
      }
      if (!this.state.trackChanges) return;
      if (this._isComposing || e.isComposing || e.inputType === "insertCompositionText") return;

      const sel = window.getSelection();
      if (!sel || !sel.rangeCount) return;
      const nowIso = new Date().toISOString().slice(0, 19) + "Z";

      if (e.inputType === "insertText" && e.data) {
        const range = sel.getRangeAt(0);
        const anchorEl = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement;
        if (anchorEl?.closest?.("ins.word-rev-ins") && range.collapsed) return;
        e.preventDefault();
        if (!range.collapsed) {
          const del = document.createElement("del");
          del.className = "word-rev-del";
          del.setAttribute("data-author", "AirOffice");
          del.setAttribute("data-date", nowIso);
          del.appendChild(range.extractContents());
          range.insertNode(del);
          range.setStartAfter(del);
          range.collapse(true);
        }
        const ins = document.createElement("ins");
        ins.className = "word-rev-ins";
        ins.setAttribute("data-author", "AirOffice");
        ins.setAttribute("data-date", nowIso);
        ins.textContent = e.data;
        range.insertNode(ins);
        range.setStart(ins.firstChild, ins.textContent.length);
        range.collapse(true);
        sel.removeAllRanges();
        sel.addRange(range);
        this.saveEditorSelection();
        this.syncFromWysiwyg();
        return;
      }

      if (e.inputType === "deleteContentBackward" || e.inputType === "deleteContentForward" || e.inputType === "deleteByCut") {
        const range = sel.getRangeAt(0).cloneRange();
        const anchorEl = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement;
        if (range.collapsed && anchorEl?.closest?.("ins.word-rev-ins")) return; // deleting own uncommitted insertion normally
        if (range.collapsed && anchorEl?.closest?.("del.word-rev-del")) { e.preventDefault(); return; }

        let targetRange = null;
        const isBackward = e.inputType !== "deleteContentForward";

        if (!range.collapsed) {
          targetRange = range;
        } else if (range.startContainer.nodeType === 3) {
          const tn = range.startContainer;
          const off = range.startOffset;
          if (isBackward && off > 0) {
            targetRange = document.createRange();
            targetRange.setStart(tn, off - 1);
            targetRange.setEnd(tn, off);
          } else if (!isBackward && off < tn.length) {
            targetRange = document.createRange();
            targetRange.setStart(tn, off);
            targetRange.setEnd(tn, off + 1);
          }
        }

        // Cross-node fallback when caret sits at text node boundary (offset 0 or end) or inside an element node
        if (!targetRange && range.collapsed) {
          const walker = document.createTreeWalker(this.editor, NodeFilter.SHOW_TEXT, {
            acceptNode: (n) => {
              if (!n.nodeValue || n.nodeValue.length === 0) return NodeFilter.FILTER_REJECT;
              if (n.parentElement?.closest("del.word-rev-del, .smart-figure-bar, .word-toc-box")) return NodeFilter.FILTER_REJECT;
              return NodeFilter.FILTER_ACCEPT;
            }
          });
          const allText = [];
          while (walker.nextNode()) allText.push(walker.currentNode);
          for (let i = 0; i < allText.length; i++) {
            const tn = allText[i];
            const probe = document.createRange();
            probe.selectNodeContents(tn);
            if (isBackward) {
              if (range.compareBoundaryPoints(Range.START_TO_END, probe) <= 0) {
                const prevTn = allText[i - 1];
                if (prevTn) {
                  if (prevTn.parentElement?.closest("ins.word-rev-ins")) return; // let browser delete uncommitted <ins>
                  targetRange = document.createRange();
                  targetRange.setStart(prevTn, prevTn.length - 1);
                  targetRange.setEnd(prevTn, prevTn.length);
                }
                break;
              }
              if (i === allText.length - 1) {
                if (tn.parentElement?.closest("ins.word-rev-ins")) return;
                targetRange = document.createRange();
                targetRange.setStart(tn, tn.length - 1);
                targetRange.setEnd(tn, tn.length);
              }
            } else {
              if (range.compareBoundaryPoints(Range.START_TO_START, probe) <= 0) {
                if (tn.parentElement?.closest("ins.word-rev-ins")) return;
                targetRange = document.createRange();
                targetRange.setStart(tn, 0);
                targetRange.setEnd(tn, 1);
                break;
              }
            }
          }
        }

        if (!targetRange || targetRange.collapsed) return;
        e.preventDefault();
        const del = document.createElement("del");
        del.className = "word-rev-del";
        del.setAttribute("data-author", "AirOffice");
        del.setAttribute("data-date", nowIso);
        del.appendChild(targetRange.extractContents());
        targetRange.insertNode(del);
        if (isBackward) targetRange.setStartBefore(del);
        else targetRange.setStartAfter(del);
        targetRange.collapse(true);
        sel.removeAllRanges();
        sel.addRange(targetRange);
        this.saveEditorSelection();
        this.syncFromWysiwyg();
      }
    });

    // Undo/Redo + Escape + Tab/Shift+Tab inside editor
    this.editor.addEventListener("keydown", (e) => {
      if (e.isComposing || this._isComposing) return;
      if ((e.metaKey || e.ctrlKey) && !e.altKey) {
        const k = e.key.toLowerCase();
        if (k === "z" && !e.shiftKey && this.undoStack.length > 0) {
          e.preventDefault();
          e.stopPropagation();
          this.undo();
          return;
        }
        if (((k === "z" && e.shiftKey) || k === "y") && this.redoStack.length > 0) {
          e.preventDefault();
          e.stopPropagation();
          this.redo();
          return;
        }
      }
      if (e.key === "Escape") {
        if (this._activeImgEl) this.hideImgQuickBar();
        if (this.ctxMenuEl) this.ctxMenuEl.style.display = "none";
        if (this.state.painterStyle) {
          this.state.painterStyle = null;
          this.state.painterLocked = false;
          document.getElementById("word-btn-painter")?.classList.remove("active");
          showToast("已退出格式刷");
        }
        return;
      }
      if (e.key !== "Tab" || this.state.mode === "json" || this._bigText) return;
      e.preventDefault();
      const sel = window.getSelection();
      const anchorEl = sel?.anchorNode ? (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement) : null;
      const cell = anchorEl?.closest?.("td, th");
      const tbl = cell?.closest?.("table");
      if (cell && tbl && this.editor.contains(tbl)) {
        const allCells = Array.from(tbl.querySelectorAll("th, td"));
        const idx = allCells.indexOf(cell);
        const nextIdx = e.shiftKey ? idx - 1 : idx + 1;
        let target = allCells[nextIdx];
        if (!target && !e.shiftKey && nextIdx === allCells.length) {
          this.activeTableEl = tbl;
          this.activeCellEl = cell;
          this.modifyActiveTable("add-row");
          const updatedCells = Array.from(tbl.querySelectorAll("th, td"));
          target = updatedCells[idx + 1];
        }
        if (target) {
          this.activeCellEl = target;
          const range = document.createRange();
          range.selectNodeContents(target);
          range.collapse(false);
          sel.removeAllRanges();
          sel.addRange(range);
        }
        return;
      }
      if (anchorEl?.closest?.("li")) {
        document.execCommand(e.shiftKey ? "outdent" : "indent", false, null);
        this.syncFromWysiwyg();
        return;
      }
      if (e.shiftKey) {
        this.adjustParagraphIndent(-1);
        return;
      }
      document.execCommand("insertText", false, "  ");
    });

    // AirMD / AirJSON Source Textarea: Undo/Redo + Tab indent + Typora shortcuts (⌘B/I/E/⇧K with stopPropagation!) + Smart Enter list continuation
    this.mdTextarea.addEventListener("keydown", (e) => {
      if (e.isComposing) return;
      if ((e.metaKey || e.ctrlKey) && !e.altKey) {
        const k = e.key.toLowerCase();
        if (k === "z" && !e.shiftKey && this.undoStack.length > 0) {
          e.preventDefault();
          e.stopPropagation();
          this.undo();
          return;
        }
        if (((k === "z" && e.shiftKey) || k === "y") && this.redoStack.length > 0) {
          e.preventDefault();
          e.stopPropagation();
          this.redo();
          return;
        }
      }
      if (e.key === "Tab") {
        e.preventDefault();
        const start = this.mdTextarea.selectionStart;
        const end = this.mdTextarea.selectionEnd;
        const val = this.mdTextarea.value;
        this.mdTextarea.value = val.slice(0, start) + "  " + val.slice(end);
        this.mdTextarea.selectionStart = this.mdTextarea.selectionEnd = start + 2;
        this.mdTextarea.dispatchEvent(new Event("input", { bubbles: true }));
        return;
      }
      if (this.state.mode === "split-md" || this.state.mode === "raw-md") {
        if ((e.metaKey || e.ctrlKey) && !e.altKey) {
          const k = e.key.toLowerCase();
          if (k === "b") { e.preventDefault(); e.stopPropagation(); this.wrapMarkdownSelection("bold"); return; }
          if (k === "i") { e.preventDefault(); e.stopPropagation(); this.wrapMarkdownSelection("italic"); return; }
          if (k === "e") { e.preventDefault(); e.stopPropagation(); this.wrapMarkdownSelection("code"); return; }
          if (k === "k" && e.shiftKey) { e.preventDefault(); e.stopPropagation(); this.wrapMarkdownSelection("link"); return; }
        }
        if (e.key === "Enter" && !e.shiftKey && !e.isComposing) {
          const pos = this.mdTextarea.selectionStart;
          if (pos === this.mdTextarea.selectionEnd) {
            const val = this.mdTextarea.value;
            const lineStart = val.lastIndexOf("\n", pos - 1) + 1;
            const curLine = val.slice(lineStart, pos);
            const taskM = /^(\s*)([-*+])\s+\[[ xX]\]\s+(.*)$/.exec(curLine);
            const ulM = !taskM ? /^(\s*)([-*+])\s+(.*)$/.exec(curLine) : null;
            const olM = !taskM && !ulM ? /^(\s*)(\d+)\.\s+(.*)$/.exec(curLine) : null;
            if (taskM || ulM || olM) {
              e.preventDefault();
              const content = (taskM ? taskM[3] : ulM ? ulM[3] : olM[3]).trim();
              if (!content) {
                this.mdTextarea.value = val.slice(0, lineStart) + val.slice(pos);
                this.mdTextarea.selectionStart = this.mdTextarea.selectionEnd = lineStart;
              } else {
                const nextPrefix = taskM
                  ? `\n${taskM[1]}${taskM[2]} [ ] `
                  : ulM
                    ? `\n${ulM[1]}${ulM[2]} `
                    : `\n${olM[1]}${Number(olM[2]) + 1}. `;
                this.mdTextarea.value = val.slice(0, pos) + nextPrefix + val.slice(pos);
                this.mdTextarea.selectionStart = this.mdTextarea.selectionEnd = pos + nextPrefix.length;
              }
              this.mdTextarea.dispatchEvent(new Event("input", { bubbles: true }));
            }
          }
        }
      }
    });

    // Bidirectional Sync Scroll between Markdown Source and Live Preview Canvas
    let syncScrollLock = false;
    const previewScrollEl = this.paperEl?.parentElement;
    if (this.mdTextarea && previewScrollEl) {
      this.mdTextarea.addEventListener("scroll", () => {
        if (!this.state.mdSyncScroll || this.state.mode !== "split-md" || syncScrollLock) return;
        const maxSrc = this.mdTextarea.scrollHeight - this.mdTextarea.clientHeight;
        const maxPrev = previewScrollEl.scrollHeight - previewScrollEl.clientHeight;
        if (maxSrc <= 0 || maxPrev <= 0) return;
        syncScrollLock = true;
        previewScrollEl.scrollTop = Math.round((this.mdTextarea.scrollTop / maxSrc) * maxPrev);
        requestAnimationFrame(() => { syncScrollLock = false; });
      }, { passive: true });
      previewScrollEl.addEventListener("scroll", () => {
        if (!this.state.mdSyncScroll || this.state.mode !== "split-md" || syncScrollLock) return;
        const maxSrc = this.mdTextarea.scrollHeight - this.mdTextarea.clientHeight;
        const maxPrev = previewScrollEl.scrollHeight - previewScrollEl.clientHeight;
        if (maxSrc <= 0 || maxPrev <= 0) return;
        syncScrollLock = true;
        this.mdTextarea.scrollTop = Math.round((previewScrollEl.scrollTop / maxPrev) * maxSrc);
        requestAnimationFrame(() => { syncScrollLock = false; });
      }, { passive: true });
    }

    // Smooth PageDown / PageUp keyboard paging in BigText million-line mode
    document.addEventListener("keydown", (e) => {
      if (!this._bigText || !document.getElementById("studio-word")?.classList.contains("active")) return;
      if (["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement?.tagName)) return;
      if (e.key === "PageDown") {
        e.preventDefault();
        this.stepBigTextPage(1);
      } else if (e.key === "PageUp") {
        e.preventDefault();
        this.stepBigTextPage(-1);
      }
    });

    document.addEventListener("mouseup", () => {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && this.editor?.contains(sel.anchorNode)) {
        this.saveEditorSelection();
      }
      if (!sel || sel.isCollapsed || !this.editor?.contains(sel.anchorNode) || this.state.mode !== "wysiwyg") {
        this.floatingPill?.classList.remove("visible");
        return;
      }

      if (this.state.painterStyle) {
        this.pushUndoSnapshot();
        this.applyInlineStyleObj(this.state.painterStyle);
        if (!this.state.painterLocked) {
          this.state.painterStyle = null;
          document.getElementById("word-btn-painter")?.classList.remove("active");
        }
        showToast("格式刷样式已精准应用");
        return;
      }

      const rect = sel.getRangeAt(0).getBoundingClientRect();
      if (rect.width > 4 && this.floatingPill) {
        this.floatingPill.style.top = `${Math.max(58, rect.top - 42)}px`;
        this.floatingPill.style.left = `${Math.min(window.innerWidth - 240, Math.max(72, rect.left))}px`;
        this.floatingPill.classList.add("visible");
      }
    });

    // Smart Clean & Zero-Freeze Paste (Clipboard image/* screenshots, sanitized MS Word/WPS HTML, GFM Markdown, & huge plain text!)
    this.editor.addEventListener("paste", (e) => {
      if (this.state.mode !== "wysiwyg" || this._bigText) return;
      this.pushUndoSnapshot();

      const items = Array.from(e.clipboardData?.items || []);
      const imgItem = items.find(it => it.kind === "file" && /^image\//i.test(it.type));
      const text = e.clipboardData?.getData("text/plain") || "";
      const html = e.clipboardData?.getData("text/html") || "";

      // 1. Direct clipboard screenshot / image file paste -> auto-compressed Smart Figure Card
      if (imgItem && (!text.trim() || !html.trim())) {
        const imgFile = imgItem.getAsFile();
        if (imgFile) {
          e.preventDefault();
          this.saveEditorSelection();
          this.optimizeAndInsertImageFile(imgFile);
          return;
        }
      }

      // 2. Markdown auto-render on moderate plain-text pastes
      if (text && !html && text.length <= 250_000 && (text.includes("# ") || text.includes("```")) && (text.includes("\n## ") || text.includes("| --- |") || text.includes("```"))) {
        e.preventDefault();
        this.insertHtmlAtEndOrSelection(enhanceMarkdownProHtml(markdownToHtml(text), text));
        showToast("检测到 Markdown 语法，已自动渲染为高定排版");
        return;
      }

      // 3. Very large plain-text paste (> 80KB without HTML tables/images) or huge HTML (> 250KB): fast chunked path
      const hasRichStruct = /<(?:table|img|ul|ol|h[1-6]|blockquote)\b/i.test(html);
      if ((text.length > 80_000 && !hasRichStruct) || html.length > 250_000 || (text.length > 25_000 && !html)) {
        e.preventDefault();
        if (text.length > 250_000 && (this.editor.textContent || "").trim().length < 200) {
          this.renderLargeDocumentChunked("txt", text, 120_000);
          this.refreshOutlineAndStats();
          this.notifyChanged();
          showToast(`⚡ 已极速分段粘贴 ${(text.length / 1024).toFixed(0)} KB 大文本（零卡顿，导出保留 100% 完整内容）`);
          return;
        }
        this.insertLargePlainTextFast(text);
        showToast(`⚡ 已极速无损粘贴 ${(text.length / 1024).toFixed(1)} KB 大文本`);
        return;
      }

      // 4. Rich HTML paste (MS Word / WPS / Excel / Web): strip mso-* & unsafe tags/events while preserving tables, colors & fonts!
      if (html && html.trim()) {
        e.preventDefault();
        const sanitized = this.sanitizeImportedRichHtml(html);
        if (sanitized.trim()) {
          this.insertHtmlAtEndOrSelection(sanitized);
          this.repairBrokenImages();
        } else if (text) {
          document.execCommand("insertText", false, text);
          this.syncFromWysiwyg();
        }
      }
    });
  },

  insertLargePlainTextFast(text) {
    const lines = String(text ?? "").replace(/\r\n/g, "\n").split(/\n+/);
    const frag = document.createDocumentFragment();
    // Group into clean lightweight <p> blocks (max 4000 nodes per paste; merge excess cleanly if needed)
    const MAX_PARAS = 3500;
    const limit = Math.min(lines.length, MAX_PARAS);
    for (let i = 0; i < limit; i++) {
      const line = lines[i];
      if (!line) continue;
      const p = document.createElement("p");
      p.textContent = line;
      frag.appendChild(p);
    }
    if (lines.length > MAX_PARAS) {
      const tailPre = document.createElement("pre");
      tailPre.style.cssText = "white-space:pre-wrap;font-family:inherit;margin:0 0 12px;";
      tailPre.textContent = lines.slice(MAX_PARAS).join("\n");
      frag.appendChild(tailPre);
    }
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && this.editor.contains(sel.anchorNode)) {
      const range = sel.getRangeAt(0);
      range.deleteContents();
      range.insertNode(frag);
      range.collapse(false);
    } else {
      this.editor.appendChild(frag);
    }
    if (this._wysiwygInputTimer) clearTimeout(this._wysiwygInputTimer);
    this._wysiwygInputTimer = setTimeout(() => {
      this._wysiwygInputTimer = null;
      this.syncFromWysiwyg();
    }, 180);
  },

  renderLargeDocumentChunked(kind, fullText, limitChars = 120_000) {
    const safeLimit = Math.min(fullText.length, Math.max(40_000, limitChars));
    let cut = safeLimit;
    if (cut < fullText.length) {
      const nl = fullText.indexOf("\n", cut);
      if (nl !== -1 && nl < cut + 4000) cut = nl;
    }
    const slice = fullText.slice(0, cut);
    const hasMore = cut < fullText.length;
    this._largeDocState = hasMore ? { kind, fullText, renderedChars: cut } : null;

    let bodyHtml;
    if (kind === "md") {
      bodyHtml = markdownToHtml(slice);
    } else {
      const lines = slice.replace(/\r\n/g, "\n").split(/\n+/).filter(Boolean);
      const parts = [];
      for (let i = 0; i < lines.length; i++) {
        parts.push(`<p>${escapeXml(lines[i])}</p>`);
      }
      bodyHtml = parts.join("");
    }
    const banner = hasMore
      ? `<div class="large-chunk-banner" contenteditable="false">
          <span>⚡ 大文档极速分段渲染：已加载前 ${cut.toLocaleString()} / ${fullText.length.toLocaleString()} 字符（导出完整保留 100% 原文）</span>
          <span>
            <button type="button" class="struct-pill-btn active" data-large-doc-more="chunk">继续加载 +250 KB</button>
            <button type="button" class="struct-pill-btn" data-large-doc-more="all">全部展开</button>
          </span>
        </div>`
      : "";
    this.editor.innerHTML = bodyHtml + banner;
    if (kind === "md") this.repairBrokenImages();
  },

  /* Solves Rant: High-res image paste causing Word to hang & crash! */
  optimizeAndInsertImageFile(file) {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const MAX_W = 1600;
        if (img.width > MAX_W) {
          const scale = MAX_W / img.width;
          const cvs = document.createElement("canvas");
          cvs.width = MAX_W;
          cvs.height = Math.round(img.height * scale);
          cvs.getContext("2d").drawImage(img, 0, 0, cvs.width, cvs.height);
          this.insertSmartImageCard(cvs.toDataURL("image/jpeg", 0.88), file.name);
          showToast("已无感智能压缩超高清大图并置入防乱跑图卡（彻底杜绝大图卡死崩溃！）");
        } else {
          this.insertSmartImageCard(reader.result, file.name);
        }
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  },

  /* Solves Rant #17: Ghost trailing blank page after tables & redundant empty lines! */
  killGhostBlankPages() {
    this.pushUndoSnapshot();
    let removed = 0;
    const children = Array.from(this.editor.children);
    // 1. Remove trailing empty paragraphs / divs / orphan page breaks
    for (let i = children.length - 1; i >= 1; i--) {
      const el = children[i];
      const hasMedia = el.querySelector("img, svg, table, input, hr");
      if (!hasMedia && (el.textContent || "").trim() === "") {
        el.remove();
        removed++;
      } else {
        break;
      }
    }
    // 2. Collapse consecutive interior empty paragraphs into zero extra bloat
    let prevWasEmpty = false;
    for (const el of Array.from(this.editor.children)) {
      const hasMedia = el.querySelector("img, svg, table, input, hr");
      const isEmpty = !hasMedia && (el.textContent || "").trim() === "";
      if (isEmpty && prevWasEmpty) {
        el.remove();
        removed++;
      }
      prevWasEmpty = isEmpty;
    }
    // 3. Remove excess <br><br> at end of blocks
    this.editor.querySelectorAll("p, div").forEach(p => {
      const cleaned = p.innerHTML.replace(/(?:<br\s*\/?>\s*){2,}$/gi, "");
      if (cleaned !== p.innerHTML) { p.innerHTML = cleaned; removed++; }
    });

    this.syncFromWysiwyg();
    showToast(removed > 0
      ? `已一键斩杀 ${removed} 处末尾幽灵空白页与冗余空行（表格末尾不再多出一页空白！）`
      : "检测完毕：文档干干净净，无末尾幽灵空白页或多余空段落");
  },

  /* Solves Rant #18: Predictable, reversible multi-level section numbering (1 / 1.1 / 1.1.1)!
     Smartly strips existing Chinese/numeric prefixes (e.g. 一、 / 1、 / 6.1 / 第1章) so it NEVER produces
     doubled headings like "1 一、" or "6.1 6.1", and restores exact original text when toggled off. */
  toggleDeterministicNumbering() {
    const headings = Array.from(this.editor.querySelectorAll("h1, h2, h3"));
    if (headings.length === 0) {
      showToast("正文中暂无 H1~H3 标题可编号", "i");
      return;
    }

    this.pushUndoSnapshot();
    this.state.autoNumbered = !this.state.autoNumbered;
    document.getElementById("word-btn-auto-number")?.classList.toggle("active", this.state.autoNumbered);

    let c1 = 0, c2 = 0, c3 = 0;
    const prefixRe = /^\s*(?:第[一二三四五六七八九十百千万0-9]+[章节条部分篇]\s*|[（(][一二三四五六七八九十0-9]+[）)]\s*|[一二三四五六七八九十]+[、.．]\s*|\d+(?:\.\d+)*[、.．)）]\s*|\d+(?:\.\d+)*\s+)/;
    const stripExistingPrefix = (txt) => {
      let cur = String(txt || "").trim();
      for (let k = 0; k < 2; k++) {
        const next = cur.replace(prefixRe, "").trim();
        if (!next || next === cur) break;
        cur = next;
      }
      return cur;
    };

    for (const h of headings) {
      if (h.closest(".red-header-banner")) continue;
      if (!this.state.autoNumbered) {
        if (h.dataset.origHeading !== undefined) {
          h.textContent = h.dataset.origHeading;
          delete h.dataset.origHeading;
        } else {
          h.textContent = stripExistingPrefix(h.textContent || "");
        }
      } else {
        if (h.dataset.origHeading === undefined) {
          h.dataset.origHeading = (h.textContent || "").trim();
        }
        const base = stripExistingPrefix(h.dataset.origHeading);
        const tag = h.tagName.toLowerCase();
        if (tag === "h1") { c1++; c2 = 0; c3 = 0; h.textContent = `${c1} ${base}`; }
        else if (tag === "h2") { if (c1 === 0) c1 = 1; c2++; c3 = 0; h.textContent = `${c1}.${c2} ${base}`; }
        else if (tag === "h3") { if (c1 === 0) c1 = 1; if (c2 === 0) c2 = 1; c3++; h.textContent = `${c1}.${c2}.${c3} ${base}`; }
      }
    }

    this.syncFromWysiwyg();
    showToast(this.state.autoNumbered
      ? "已一键生成纯净多级标题编号（自动去重原有序号），再次点击可 100% 原样还原"
      : "已无损还原原始标题文字");
  },

  /* Full Microsoft Word Table Manipulation: Row/Col Above/Below/Left/Right, Merge/Split, Shading, Align, AutoFit, Style Cycle */
  modifyActiveTable(action, extraVal = "") {
    const tbl = (this.activeTableEl && this.editor.contains(this.activeTableEl))
      ? this.activeTableEl
      : this.editor.querySelector("table");
    if (!tbl) {
      showToast("当前文档暂无表格，请先插入表格", "i");
      return;
    }
    this.pushUndoSnapshot();
    this.activeTableEl = tbl;
    const firstRow = tbl.querySelector("tr");
    const colCount = firstRow ? Array.from(firstRow.children).reduce((s, c) => s + (parseInt(c.getAttribute("colspan") || "1", 10) || 1), 0) : 3;
    const cell = (this.activeCellEl && tbl.contains(this.activeCellEl)) ? this.activeCellEl : tbl.querySelector("td, th");

    if (action === "add-row" || action === "add-row-above") {
      const tbody = tbl.querySelector("tbody") || tbl;
      const tr = document.createElement("tr");
      for (let i = 0; i < colCount; i++) {
        const td = document.createElement("td");
        td.textContent = `新增单元格 ${i + 1}`;
        tr.appendChild(td);
      }
      const refRow = cell?.closest("tr");
      if (refRow && refRow.parentElement === tbody) {
        refRow.insertAdjacentElement(action === "add-row-above" ? "beforebegin" : "afterend", tr);
      } else if (action === "add-row-above" && tbody.firstElementChild) {
        tbody.firstElementChild.insertAdjacentElement("beforebegin", tr);
      } else {
        tbody.appendChild(tr);
      }
      showToast(action === "add-row-above" ? "已在上方插入新行" : "已在下方插入新行");
    } else if (action === "add-col" || action === "add-col-left") {
      const targetIdx = cell ? Array.from(cell.parentElement.children).indexOf(cell) : colCount - 1;
      tbl.querySelectorAll("tr").forEach((tr, rIdx) => {
        const isHdr = tr.parentElement?.tagName === "THEAD" || (rIdx === 0 && tr.querySelector("th"));
        const newCell = document.createElement(isHdr ? "th" : "td");
        newCell.textContent = isHdr ? "新增列" : "—";
        const ref = tr.children[Math.max(0, Math.min(targetIdx, tr.children.length - 1))];
        if (ref) ref.insertAdjacentElement(action === "add-col-left" ? "beforebegin" : "afterend", newCell);
        else tr.appendChild(newCell);
      });
      showToast(action === "add-col-left" ? "已在左侧插入新列" : "已在右侧插入新列");
    } else if (action === "del-row") {
      const bodyRows = tbl.querySelectorAll("tbody tr");
      const allRows = bodyRows.length > 0 ? bodyRows : tbl.querySelectorAll("tr");
      if (allRows.length <= 1) {
        showToast("至少保留一行数据行", "i");
        return;
      }
      const targetTr = (cell?.closest("tbody tr")) || cell?.closest("tr") || allRows[allRows.length - 1];
      targetTr.remove();
      showToast("已删除当前行");
    } else if (action === "del-col") {
      if (colCount <= 1) {
        showToast("至少保留一列", "i");
        return;
      }
      const targetIdx = cell ? Array.from(cell.parentElement.children).indexOf(cell) : colCount - 1;
      tbl.querySelectorAll("tr").forEach(tr => {
        const ref = tr.children[Math.max(0, Math.min(targetIdx, tr.children.length - 1))];
        if (ref && tr.children.length > 1) ref.remove();
      });
      showToast("已删除当前列");
    } else if (action === "merge") {
      if (!cell) return;
      const nextSib = cell.nextElementSibling;
      if (nextSib && (nextSib.tagName === "TD" || nextSib.tagName === "TH")) {
        const cs1 = parseInt(cell.getAttribute("colspan") || "1", 10) || 1;
        const cs2 = parseInt(nextSib.getAttribute("colspan") || "1", 10) || 1;
        const extraTxt = (nextSib.textContent || "").trim();
        if (extraTxt && extraTxt !== "—") cell.textContent = `${(cell.textContent || "").trim()} ${extraTxt}`.trim();
        cell.setAttribute("colspan", String(cs1 + cs2));
        nextSib.remove();
        showToast("已与右侧单元格横向合并");
      } else {
        // Try merging downward with cell in same position on next row
        const tr = cell.closest("tr");
        const nextTr = tr?.nextElementSibling;
        const idx = Array.from(tr?.children || []).indexOf(cell);
        const below = nextTr?.children?.[idx];
        if (below && (below.tagName === "TD" || below.tagName === "TH")) {
          const rs1 = parseInt(cell.getAttribute("rowspan") || "1", 10) || 1;
          const rs2 = parseInt(below.getAttribute("rowspan") || "1", 10) || 1;
          const extraTxt = (below.textContent || "").trim();
          if (extraTxt && extraTxt !== "—") cell.textContent = `${(cell.textContent || "").trim()} ${extraTxt}`.trim();
          cell.setAttribute("rowspan", String(rs1 + rs2));
          below.remove();
          showToast("已与下方单元格纵向合并");
        } else {
          showToast("右侧与下方均无可合并的相邻单元格", "i");
          return;
        }
      }
    } else if (action === "split") {
      if (!cell) return;
      const cs = parseInt(cell.getAttribute("colspan") || "1", 10) || 1;
      const rs = parseInt(cell.getAttribute("rowspan") || "1", 10) || 1;
      if (cs <= 1 && rs <= 1) {
        showToast("当前单元格未合并，无需拆分", "i");
        return;
      }
      cell.removeAttribute("colspan");
      cell.removeAttribute("rowspan");
      for (let i = 1; i < cs; i++) {
        const nc = document.createElement(cell.tagName);
        nc.textContent = "";
        cell.insertAdjacentElement("afterend", nc);
      }
      if (rs > 1) {
        let curTr = cell.closest("tr")?.nextElementSibling;
        for (let r = 1; r < rs && curTr; r++) {
          for (let c = 0; c < cs; c++) {
            const nc = document.createElement("td");
            nc.textContent = "";
            curTr.appendChild(nc);
          }
          curTr = curTr.nextElementSibling;
        }
      }
      showToast("已拆分合并单元格");
    } else if (action === "cell-bg") {
      if (cell && extraVal) {
        cell.style.backgroundColor = extraVal;
        showToast("已设置当前单元格底纹");
      }
    } else if (action === "cell-align") {
      if (cell) {
        const cur = cell.style.textAlign || "left";
        const next = cur === "left" ? "center" : (cur === "center" ? "right" : "left");
        cell.style.textAlign = next;
        showToast(`单元格对齐已切换为：${next === "center" ? "居中" : next === "right" ? "右对齐" : "左对齐"}`);
      }
    } else if (action === "del-table") {
      tbl.remove();
      this.activeTableEl = null;
      this.activeCellEl = null;
      this.tableBarEl?.classList.remove("open");
      showToast("已删除整个表格");
    } else if (action === "autofit") {
      const pct = (100 / Math.max(1, colCount)).toFixed(2) + "%";
      tbl.style.tableLayout = "fixed";
      tbl.style.width = "100%";
      tbl.querySelectorAll("th, td").forEach(c => {
        c.style.width = pct;
        c.style.overflowWrap = "anywhere";
      });
      showToast("已一键均分自适应列宽（长文本与网址自动折行，绝不撑爆页边距！）");
    } else if (action === "toggle-style") {
      if (tbl.classList.contains("three-line-table")) {
        tbl.classList.remove("three-line-table", "executive-table", "borderless-table");
        tbl.classList.add("zebra-table");
        showToast("已切换为「斑马纹现代商业表」");
      } else if (tbl.classList.contains("zebra-table")) {
        tbl.classList.remove("zebra-table", "three-line-table", "borderless-table");
        tbl.classList.add("executive-table");
        showToast("已切换为「深蓝高管报告表」");
      } else if (tbl.classList.contains("executive-table")) {
        tbl.classList.remove("executive-table", "zebra-table", "three-line-table");
        tbl.classList.add("borderless-table");
        showToast("已切换为「极简无框排列表」");
      } else {
        tbl.classList.remove("zebra-table", "executive-table", "borderless-table");
        tbl.classList.add("three-line-table");
        showToast("已切换为「国标学术三线表」（跨页打印自动重复表头）");
      }
    }
    if (this.activeCellEl && (!this.editor || !this.editor.contains(this.activeCellEl))) {
      this.activeCellEl = (this.activeTableEl && this.editor.contains(this.activeTableEl))
        ? this.activeTableEl.querySelector("td, th")
        : null;
    }
    if (this._savedRange && (!this.editor || !this.editor.contains(this._savedRange.startContainer) || !this.editor.contains(this._savedRange.endContainer))) {
      this._savedRange = null;
    }
    this.syncFromWysiwyg();
  },

  setMode(mode, { silent = false, skipRender = false, allowEmpty = false } = {}) {
    this.clearFindHighlights();
    this.hideImgQuickBar();
    this.floatingPill?.classList.remove("visible");
    const prevMode = this.state.mode;
    this.state.mode = mode;
    const studioEl = document.getElementById("studio-word");
    studioEl?.classList.toggle("split-md-active", mode === "split-md");
    studioEl?.classList.toggle("structured-active", mode === "json");
    if (mode !== "json" && this.state.structuredFullscreen) {
      this.toggleStructuredFullscreen(false);
    }
    this.editor?.setAttribute("contenteditable", (mode === "wysiwyg" && !this._bigText) ? "true" : "false");

    const modeLabels = { wysiwyg: "富文本", "split-md": "MD分屏", "raw-md": "MD源码", json: "结构化" };
    const modeLblEl = document.getElementById("word-mode-label");
    if (modeLblEl) modeLblEl.textContent = modeLabels[mode] || "富文本";

    document.querySelectorAll("[data-word-mode]").forEach(b => {
      b.classList.toggle("active", b.getAttribute("data-word-mode") === mode);
    });
    const isMdMode = mode === "split-md" || mode === "raw-md";
    this.mdBarEl?.classList.toggle("open", isMdMode);
    document.getElementById("md-btn-mode-split")?.classList.toggle("active", mode === "split-md");
    document.getElementById("md-btn-mode-raw")?.classList.toggle("active", mode === "raw-md");
    this.jsonBarEl?.classList.toggle("open", mode === "json");
    if (mode !== "json") {
      const qBar = document.getElementById("json-query-result-bar");
      if (qBar) qBar.style.display = "none";
    }
    if (mode === "json" || isMdMode) this.tableBarEl?.classList.remove("open");
    this.splitResizer?.classList.toggle("active", mode === "split-md" || mode === "json");

    const paneHeaderTitle = this.mdSplitPane?.querySelector(".pane-header span:first-child");

    if (mode === "json") {
      const kindLabels = {
        json: "JSON 源码",
        sql:  "SQL 源码",
        yaml: "YAML 源码",
        xml:  "XML 源码",
        conf: "CONF 源码"
      };
      if (paneHeaderTitle) paneHeaderTitle.textContent = kindLabels[this.state.structuredKind] || "JSON 源码";
      const seed = (allowEmpty || (this.state.jsonSource && this.state.jsonSource.length > 0))
        ? (this.state.jsonSource ?? "")
        : (prevMode === "wysiwyg" && /^\s*[\[{]/.test(this.editor.innerText || "") ? this.editor.innerText.trim() : JSON.stringify({
            app: "AirOffice",
            version: "1.12.0",
            formats: ["JSON / JSONC / JSONL", "SQL / DDL / DML", "YAML / YML", "XML / PLIST / SVG", "CONF / INI / TOML / ENV"]
          }, null, 2));
      this.mdTextarea.value = seed;
      this.state.jsonSource = seed;
      if (!allowEmpty && !this.state.originalSource) {
        this.state.originalSource = seed;
        this.state.sourceDirty = false;
      }
      this.mdSplitPane.style.display = "flex";
      this.mdSplitPane.style.flex = "0 0 auto";
      this.mdSplitPane.style.width = this.state.splitWidthPx > 0 ? `${this.state.splitWidthPx}px` : "46%";
      this.paperEl.parentElement.style.display = "block";
      const kindSel = document.getElementById("struct-kind-select");
      if (kindSel) kindSel.value = this.state.structuredKind;
      // CRITICAL: NEVER auto-overwrite original text when entering structured preview!
      if (!skipRender) {
        this.renderStructuredPreview(seed, { applyToTextarea: false });
      }
      if (!silent) showToast("已切换结构化预览");
    } else if (mode === "split-md") {
      if (paneHeaderTitle) paneHeaderTitle.textContent = "Markdown 源码";
      if (prevMode !== "json" && !skipRender) {
        this.mdTextarea.value = this._largeDocState?.fullText ?? htmlToMarkdown(this.editor);
      }
      if (!skipRender && this.mdTextarea.value.length <= 250_000) {
        this.editor.innerHTML = enhanceMarkdownProHtml(markdownToHtml(this.mdTextarea.value), this.mdTextarea.value);
        this.repairBrokenImages();
      }
      this.mdSplitPane.style.display = "flex";
      this.mdSplitPane.style.flex = "0 0 auto";
      this.mdSplitPane.style.width = this.state.splitWidthPx > 0 ? `${this.state.splitWidthPx}px` : "46%";
      this.paperEl.parentElement.style.display = "block";
      if (!silent) showToast("已开启 Markdown 分屏");
    } else if (mode === "raw-md") {
      if (paneHeaderTitle) paneHeaderTitle.textContent = "Markdown 源码";
      if (prevMode !== "json" && !skipRender) {
        this.mdTextarea.value = this._largeDocState?.fullText ?? htmlToMarkdown(this.editor);
      }
      this.mdSplitPane.style.display = "flex";
      this.mdSplitPane.style.flex = "1 1 auto";
      this.mdSplitPane.style.width = "";
      this.paperEl.parentElement.style.display = "none";
      if (!silent) showToast("已切换 Markdown 源码");
    } else {
      if (!skipRender && (prevMode === "split-md" || prevMode === "raw-md")) {
        const mdVal = this.mdTextarea.value;
        if (mdVal.length > 250_000) {
          this.renderLargeDocumentChunked("md", mdVal, 120_000);
        } else {
          this._largeDocState = null;
          this.editor.innerHTML = enhanceMarkdownProHtml(markdownToHtml(mdVal), mdVal);
          this.repairBrokenImages();
        }
      }
      this.mdSplitPane.style.display = "none";
      this.mdSplitPane.style.flex = "0 0 auto";
      this.paperEl.parentElement.style.display = "block";
    }
    if (mode !== "json") this.refreshOutlineAndStats();
    if (document.getElementById("word-find-bar")?.classList.contains("open")) {
      this.runFind({ scroll: false });
    }
    if (typeof window.__airSyncRailMode === "function") {
      window.__airSyncRailMode();
    }
  },

  toggleStructuredFullscreen(force = null) {
    const next = force === null ? !this.state.structuredFullscreen : Boolean(force);
    this.state.structuredFullscreen = next;
    document.getElementById("app-shell")?.classList.toggle("struct-fs-active", next);
    document.getElementById("studio-word")?.classList.toggle("struct-preview-fullscreen", next);
    const fsBtn = document.getElementById("json-btn-fullscreen");
    if (fsBtn) {
      fsBtn.textContent = next ? "⤢ 退出全屏" : "⛶ 全屏";
    }
    this.editor?.querySelectorAll("[data-toggle-struct-fs]").forEach(b => {
      b.textContent = next ? "⤢ 退出全屏" : "⛶ 全屏预览";
    });
    if (force === null) {
      showToast(next ? "已进入右侧结构化全屏视图（按 Esc 或点击「退出全屏」返回分屏）" : "已退出全屏，恢复左右可拖拽分屏视图");
    }
  },

  setStructuredView(view) {
    if (!["tree", "pretty", "graph", "table"].includes(view)) return;
    this.state.structuredView = view;
    this.renderStructuredPreview(this.mdTextarea.value, { applyToTextarea: false });
  },

  restoreOriginalSource() {
    if (!this.state.originalSource && this.state.originalSource !== "") return;
    this.pushUndoSnapshot();
    this._sourceVersion++;
    this._parsedCache = null;
    this._prettyLimit = 120_000;
    this.mdTextarea.value = this.state.originalSource;
    this.state.jsonSource = this.state.originalSource;
    this.state.sourceDirty = false;
    this.renderStructuredPreview(this.state.originalSource, { applyToTextarea: false });
    this.notifyChanged();
    showToast("已 100% 还原打开时的原始文件内容（零改动）");
  },

  updateStructuredDirtyIndicators() {
    const dirtyBadge = document.getElementById("struct-dirty-badge");
    const restoreBtn = document.getElementById("json-btn-restore-orig");
    const exportBtn = document.getElementById("json-btn-export");
    const treeBtn = document.getElementById("struct-btn-view-tree");
    const prettyBtn = document.getElementById("struct-btn-view-pretty");
    const graphBtn = document.getElementById("struct-btn-view-graph");
    const tableBtn = document.getElementById("struct-btn-view-table");
    const minifyBtn = document.getElementById("json-btn-minify");

    if (dirtyBadge) {
      if (this.state.sourceDirty) {
        dirtyBadge.textContent = "✎ 已手动编辑";
        dirtyBadge.style.background = "hsla(36, 92%, 50%, 0.16)";
        dirtyBadge.style.color = "#b45309";
      } else {
        dirtyBadge.textContent = "🔒 原文未改动";
        dirtyBadge.style.background = "hsla(156, 72%, 40%, 0.12)";
        dirtyBadge.style.color = "var(--status-ok)";
      }
    }
    if (restoreBtn) restoreBtn.style.display = this.state.sourceDirty ? "" : "none";
    if (exportBtn) exportBtn.textContent = `⬇ 导出 ${this.state.structuredExt || ".json"}`;
    treeBtn?.classList.toggle("btn-primary", this.state.structuredView === "tree");
    prettyBtn?.classList.toggle("btn-primary", this.state.structuredView === "pretty");
    graphBtn?.classList.toggle("btn-primary", this.state.structuredView === "graph");
    tableBtn?.classList.toggle("btn-primary", this.state.structuredView === "table");
    if (minifyBtn) {
      const canMinify = ["json", "xml", "sql"].includes(this.state.structuredKind);
      minifyBtn.style.display = canMinify ? "" : "none";
    }
  },

  renderStructuredPreview(rawText, { indent = 2, sortKeys = false, minify = false, applyToTextarea = false } = {}) {
    const badge = document.getElementById("json-status-badge");
    const statEl = document.getElementById("status-metric-primary");
    const kind = this.state.structuredKind || "json";
    const kindSel = document.getElementById("struct-kind-select");
    if (kindSel && kindSel.value !== kind) kindSel.value = kind;

    const view = this.state.structuredView || "tree";
    const isTree = view === "tree";
    const isGraph = view === "graph";
    const isTable = view === "table";
    const lazyStore = isTree ? [] : null;
    const canReuseCache = this._parsedCache
      && this._parsedCache.kind === kind
      && this._parsedCache.sourceVersion === this._sourceVersion
      && !sortKeys && !minify && !applyToTextarea;

    const res = analyzeStructuredText(rawText, kind, {
      indent,
      sortKeys,
      minify,
      view: isTree ? "tree" : "pretty",
      needPrettyText: applyToTextarea,
      maxHighlightChars: this._prettyLimit,
      lazyStore,
      preParsed: canReuseCache ? this._parsedCache.parsed : null
    });

    if (res.ok) {
      this._lazyStore = lazyStore || [];
      if (applyToTextarea) {
        this._sourceVersion++;
        this._prettyLimit = 120_000;
        this.mdTextarea.value = res.prettyText;
        this.state.jsonSource = res.prettyText;
        this.state.sourceDirty = res.prettyText !== this.state.originalSource;
      }
      // Cache parsed AST/value so toggling Tree <-> Pretty <-> Graph <-> Table is instant (<15ms)!
      this._parsedCache = {
        kind,
        sourceVersion: this._sourceVersion,
        parsed: kind === "xml"
          ? { kind: "xml", xmlAst: res.xmlAst }
          : kind === "sql"
            ? { kind: "sql", sqlAst: res.sqlAst }
            : kind === "conf"
              ? { kind: "conf", value: res.value, dialect: res.subKind }
              : { kind, value: res.value, repaired: res.repaired, subKind: res.subKind }
      };

      const { keys, maxDepth, outline } = res.stats;
      const fsLabel = this.state.structuredFullscreen ? "⤢ 退出全屏" : "⛶ 全屏预览";
      const treeControls = isTree
        ? `<button type="button" class="struct-pill-btn" data-tree-expand="all">展开全部</button><button type="button" class="struct-pill-btn" data-tree-expand="none">全部折叠</button><input type="search" id="json-tree-filter" class="json-tree-filter-input" placeholder="过滤节点键/值..." title="实时过滤结构树节点" />`
        : "";
      const headerHtml = `<div class="struct-preview-header" contenteditable="false">
        <div class="struct-preview-header-group">
          <strong style="color:var(--mod-word);">${escapeXml(res.subKind.toUpperCase())}</strong>
          <button type="button" class="struct-pill-btn ${isTree ? "active" : ""}" data-struct-view="tree">结构树</button>
          <button type="button" class="struct-pill-btn ${view === "pretty" ? "active" : ""}" data-struct-view="pretty">高亮</button>
          <button type="button" class="struct-pill-btn ${isGraph ? "active" : ""}" data-struct-view="graph">关系图</button>
          <button type="button" class="struct-pill-btn ${isTable ? "active" : ""}" data-struct-view="table">表格</button>
          ${treeControls}
        </div>
        <div class="struct-preview-header-group">
          <span style="color:var(--ink-tertiary);font-size:11px;">${isTree ? "点击任意键名可复制 JSONPath" : (this.state.sourceDirty ? "已实时同步" : "🔒 只读预览 · 原文未改动")}</span>
          <button type="button" class="struct-pill-btn active" data-toggle-struct-fs="1">${fsLabel}</button>
        </div>
      </div>`;

      const prettyMoreBar = view === "pretty" && res.highlightTruncated
        ? `<div class="large-chunk-banner" contenteditable="false">
            <span>⚡ 大文件极速高亮：当前显示前 ${res.highlightedChars.toLocaleString()} / ${res.totalHighlightChars.toLocaleString()} 字符（左侧原文 100% 完整）</span>
            <span>
              <button type="button" class="struct-pill-btn active" data-pretty-more="chunk">继续加载 +250 KB</button>
              <button type="button" class="struct-pill-btn" data-pretty-more="all">加载全部高亮</button>
            </span>
          </div>`
        : "";

      let bodyHtml;
      const structData = res.value !== undefined ? res.value : (kind === "xml" ? parseXmlToJson(rawText) : res.sqlAst || {});
      if (isGraph) {
        bodyHtml = this.renderJsonGraphView(structData, res.subKind);
      } else if (isTable) {
        bodyHtml = this.renderJsonTableView(structData, res.subKind);
      } else if (isTree) {
        bodyHtml = res.treeHtml;
      } else {
        bodyHtml = `<pre class="json-pretty-pre" contenteditable="false">${res.highlightedHtml}</pre>${prettyMoreBar}`;
      }
      this.editor.innerHTML = headerHtml + bodyHtml;

      // Live Tree Filter binding
      if (isTree) {
        const tf = this.editor.querySelector("#json-tree-filter");
        if (tf) {
          tf.addEventListener("input", () => {
            const q = tf.value.trim().toLowerCase();
            this.editor.querySelectorAll(".st-tree .st-leaf, .structured-tree .st-leaf, .st-tree details.st-node, .structured-tree details.st-node").forEach(el => {
              if (!q) { el.style.display = ""; return; }
              const hit = (el.textContent || "").toLowerCase().includes(q);
              el.style.display = hit ? "" : "none";
              if (hit && el.tagName === "DETAILS") el.open = true;
            });
          });
        }
      }
      // Live JSON Table Search binding
      if (isTable) {
        const tblSearch = this.editor.querySelector("#json-table-search");
        if (tblSearch) {
          tblSearch.value = this.state.jsonTableSearch || "";
          tblSearch.addEventListener("input", () => {
            this.state.jsonTableSearch = tblSearch.value;
            const q = tblSearch.value.trim().toLowerCase();
            this.editor.querySelectorAll(".json-data-table tbody tr").forEach(tr => {
              tr.style.display = !q || (tr.textContent || "").toLowerCase().includes(q) ? "" : "none";
            });
          });
        }
      }

      const lazyNote = isTree && this._lazyStore.length > 0 ? " · ⚡ 按需懒加载" : "";
      if (badge) {
        badge.style.color = "var(--status-ok)";
        badge.textContent = kind === "sql"
          ? `✓ SQL 有效 · ${keys} 条语句 · ${res.stats.tables || 0} 张表`
          : `✓ ${res.subKind.toUpperCase()} 有效${res.repaired ? "（预览已容错解析注释/尾逗号）" : ""} · ${keys} 个节点 · 深度 ${maxDepth} 层${lazyNote}`;
      }
      const kb = (rawText.length / 1024).toFixed(1);
      this._lastStructuredStatusText = kind === "sql"
        ? `SQL 脚本  ·  ${keys} 条语句  ·  ${res.stats.tables || 0} 张表  ·  ${kb} KB`
        : `${res.subKind.toUpperCase()} 结构化预览  ·  ${keys} 节点  ·  深度 ${maxDepth} 层  ·  原文件 ${kb} KB${this.state.sourceDirty ? " (已修改)" : " (原文未改动)"}`;
      this._lastStructuredSig = `${this._sourceVersion}|${kind}|${this.state.structuredView}|${this._prettyLimit}|${this.state.sourceDirty}`;
      if (statEl && document.getElementById("studio-word")?.classList.contains("active")) {
        statEl.textContent = this._lastStructuredStatusText;
      }
      if (this.outlineEl) {
        this.outlineEl.innerHTML = outline.length === 0
          ? `<div style="font-size:12px;color:var(--ink-tertiary);padding:6px;">空结构文档</div>`
          : outline.map(item => `<button type="button" class="word-outline-item lvl-${item.level}" data-json-key="${escapeXml(item.key)}">${escapeXml(item.label)}</button>`).join("");
        this.outlineEl.querySelectorAll("[data-json-key]").forEach(btn => {
          btn.onclick = () => {
            const k = btn.getAttribute("data-json-key");
            if (!k) return;
            if (!this.state.structuredFullscreen) {
              const needles = [`"${k}"`, `<${k}`, `[${k}]`, `${k}:`, `${k} =`, `${k}=`, k];
              let idx = -1;
              for (const needle of needles) {
                idx = this.mdTextarea.value.indexOf(needle);
                if (idx >= 0) break;
              }
              if (idx >= 0) {
                this.mdTextarea.focus();
                this.mdTextarea.setSelectionRange(idx, idx + k.length + 2);
              }
            }
            const targetKeyEl = Array.from(this.editor.querySelectorAll(".json-key")).find(el => el.textContent.replace(/^"|"$/g, "") === k);
            targetKeyEl?.scrollIntoView({ behavior: "smooth", block: "center" });
          };
        });
      }
      this.updateStructuredDirtyIndicators();
      return { ok: true, formatted: res.prettyText, value: res.value, repaired: res.repaired, subKind: res.subKind };
    }

    this._lazyStore = [];
    this._lastStructuredSig = "";
    if (badge) {
      badge.style.color = "var(--status-danger)";
      badge.textContent = `✕ ${kind.toUpperCase()} 语法提示：${res.error.message}`;
    }
    const errPreview = rawText.length > 120_000 ? `${rawText.slice(0, 120_000)}\n\n…（其余 ${(rawText.length - 120_000).toLocaleString()} 字符已省略预览，左侧源码保持完整）` : rawText;
    this.editor.innerHTML = `<div class="struct-preview-header" contenteditable="false"><strong style="color:var(--status-danger);">✕ ${escapeXml(kind.toUpperCase())} 语法待检查：${escapeXml(res.error.message)}</strong><button type="button" class="struct-pill-btn active" data-toggle-struct-fs="1">${this.state.structuredFullscreen ? "⤢ 退出全屏" : "⛶ 全屏预览"}</button></div><pre class="json-pretty-pre" contenteditable="false">${escapeXml(errPreview)}</pre>`;
    this.updateStructuredDirtyIndicators();
    return { ok: false, error: res.error };
  },

  // Backward-compatible alias
  renderJsonPreview(rawText, opts = {}) {
    return this.renderStructuredPreview(rawText, {
      ...opts,
      applyToTextarea: Boolean(opts.applyToTextarea ?? opts.autoFormatTextarea)
    });
  },

  formatCurrentJson({ indent = 2, sortKeys = false, minify = false } = {}) {
    if (this.state.mode !== "json") this.setMode("json", { silent: true });
    this.pushUndoSnapshot();
    const res = this.renderStructuredPreview(this.mdTextarea.value, { indent, sortKeys, minify, applyToTextarea: true });
    if (res.ok) {
      this.notifyChanged();
      const label = (this.state.structuredKind || "json").toUpperCase();
      showToast(
        minify ? `已按你的操作压缩为单行紧凑 ${label}（可随时点击「还原原文」）`
          : sortKeys ? `已按你的操作将 ${label} 键名 A→Z 排序并整理排版`
          : `已按你的操作将 ${label} 整理为 ${indent} 空格排版（可随时「还原原文」）`
      );
    } else {
      showToast(`${(this.state.structuredKind || "json").toUpperCase()} 整理失败：${res.error.message}`, "!");
    }
  },

  sendJsonToExcel() {
    try {
      const src = this.state.mode === "json" ? this.mdTextarea.value : (this.state.jsonSource || this.editor.textContent || "");
      const kind = this.state.structuredKind || "json";
      let cells;
      let sheetName = "结构化数据表";
      if (kind === "sql") {
        const sqlSheet = sqlToSheetCells(src);
        cells = sqlSheet.cells;
        sheetName = sqlSheet.name || "SQL数据表";
      } else {
        const res = analyzeStructuredText(src, kind, { view: "tree", needPrettyText: true });
        if (!res.ok) throw res.error;
        cells = jsonToSheetCells(res.value);
      }
      if (this.onSendToExcelCallback) {
        if (this.state.structuredFullscreen) this.toggleStructuredFullscreen(false);
        this.onSendToExcelCallback({
          title: `${this.state.title} (${kind.toUpperCase()} 数据表)`,
          showChart: false,
          sheets: [{ name: sheetName, cells }]
        });
        showToast(`已一键将 ${kind.toUpperCase()} 转换为 AirSheet 电子表格！`);
      }
    } catch (err) {
      showToast(`转换表格失败：${err.message}`, "!");
    }
  },

  exportJson() {
    const ext = this.state.mode === "json" ? (this.state.structuredExt || ".json") : ".json";
    const mimeMap = {
      ".json": "application/json;charset=utf-8",
      ".sql":  "application/sql;charset=utf-8",
      ".yaml": "application/yaml;charset=utf-8",
      ".yml":  "application/yaml;charset=utf-8",
      ".xml":  "application/xml;charset=utf-8",
      ".conf": "text/plain;charset=utf-8",
      ".toml": "text/plain;charset=utf-8"
    };
    let out;
    if (this.state.mode === "json") {
      out = this.state.sourceDirty ? this.mdTextarea.value : this.state.originalSource;
    } else {
      out = this.state.jsonSource || JSON.stringify({ title: this.state.title, blocks: this.extractBlocksForExport() }, null, 2);
    }
    triggerDownload(`${this.state.title}${ext}`, out, mimeMap[ext] || "text/plain;charset=utf-8");
    showToast(this.state.sourceDirty
      ? `已导出你编辑后的文件 (${this.state.title}${ext})`
      : `已原样无损导出原始文件 (${this.state.title}${ext}，未做任何改动)`);
  },

  loadStructuredDocument({ title = "query.sql", kind = "sql", rawText = "" } = {}) {
    const extMap = { json: ".json", sql: ".sql", yaml: ".yaml", xml: ".xml", conf: ".conf" };
    const cleanTitle = title.replace(/\.[^.]+$/, "") || "未命名脚本";
    this.exitBigTextMode();
    this.importStructuredText(rawText, cleanTitle, kind, extMap[kind] || ".txt");
    if (kind === "sql") {
      this.setStructuredView("pretty");
    }
  },

  importStructuredText(rawText, title = "未命名配置", kind = "json", ext = null, preParsedMeta = null) {
    if (this._wysiwygInputTimer) { clearTimeout(this._wysiwygInputTimer); this._wysiwygInputTimer = null; }
    if (this._mdInputTimer) { clearTimeout(this._mdInputTimer); this._mdInputTimer = null; }
    this.undoStack = [];
    this.redoStack = [];
    this._savedRange = null;
    this.exitBigTextMode();
    const qInp = document.getElementById("json-query-input");
    if (qInp) qInp.value = "";
    this.runJsonPathQuery("");

    const defaultExtMap = { json: ".json", sql: ".sql", yaml: ".yaml", xml: ".xml", conf: ".conf" };
    const safeText = typeof rawText === "string" ? rawText : "";
    this._sourceVersion++;
    this._prettyLimit = 120_000;
    this._largeDocState = null;
    this._lastStructuredSig = "";
    this.state.title = title;
    this.state.structuredKind = ["json", "sql", "yaml", "xml", "conf"].includes(kind) ? kind : "json";
    this.state.structuredExt = ext || defaultExtMap[this.state.structuredKind] || ".json";
    this.state.originalSource = safeText;
    this.state.jsonSource = safeText;
    this.state.sourceDirty = false;
    this._parsedCache = (preParsedMeta && this.state.structuredKind === "json")
      ? {
          kind: "json",
          sourceVersion: this._sourceVersion,
          parsed: { kind: "json", value: preParsedMeta.value, repaired: preParsedMeta.repaired, subKind: preParsedMeta.kind }
        }
      : null;
    this.setMode("json", { silent: true, skipRender: true, allowEmpty: true });
    this.mdTextarea.value = safeText;
    const res = this.renderStructuredPreview(safeText, { applyToTextarea: false });
    const kindName = this.state.structuredKind.toUpperCase();
    const kbLabel = safeText.length > 200_000 ? `（${(safeText.length / 1024).toFixed(0)} KB 极速懒加载）` : "";
    showToast(res.ok
      ? `已自适应识别为 ${kindName} 并开启只读结构化预览${kbLabel}（原文件内容 100% 未改动）`
      : `已打开 ${kindName} 文件（${res.error?.message || "检测到语法提示"}，原文未改动）`, res.ok ? "✓" : "!");
  },

  importJsonText(rawText, title = "未命名JSON") {
    this.importStructuredText(rawText, title, "json", ".json");
  },

  syncFromWysiwyg() {
    if (this.state.mode === "split-md") {
      this.mdTextarea.value = htmlToMarkdown(this.editor);
    }
    this.insertOrUpdatePrintableToc(false);
    this.refreshOutlineAndStats();
    this.notifyChanged();
  },

  applyInlineStyle(prop, val) {
    this.applyInlineStyleObj({ [prop]: val });
  },

  applyInlineStyleObj(styleObj) {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) return;
    const range = sel.getRangeAt(0);
    if (!this.editor.contains(range.commonAncestorContainer)) return;
    const span = document.createElement("span");
    Object.assign(span.style, styleObj);
    try {
      range.surroundContents(span);
    } catch (_) {
      const frag = range.extractContents();
      span.appendChild(frag);
      range.insertNode(span);
    }
    this.saveEditorSelection();
    this.syncFromWysiwyg();
  },

  insertHtmlAtEndOrSelection(html) {
    if (!this.editor) return;
    this.pushUndoSnapshot();
    const tpl = document.createElement("template");
    tpl.innerHTML = String(html ?? "");
    const frag = tpl.content;
    if (!frag.firstChild) return;

    const BLOCK_TAGS = new Set(["DIV", "TABLE", "FIGURE", "PRE", "HR", "UL", "OL", "BLOCKQUOTE", "SECTION", "DETAILS", "H1", "H2", "H3", "H4", "H5", "H6", "P"]);
    const hasBlock = Array.from(frag.children).some(ch => BLOCK_TAGS.has(ch.tagName));

    const sel = window.getSelection();
    const activeInside = sel && sel.rangeCount > 0 && this.editor.contains(sel.anchorNode);
    if (!activeInside) {
      this.restoreEditorSelection();
    } else {
      this.editor.focus({ preventScroll: true });
    }

    const curSel = window.getSelection();
    let range = (curSel && curSel.rangeCount > 0) ? curSel.getRangeAt(0) : null;
    const fnSec = this.editor.querySelector("section.word-footnotes");
    if (range) {
      const anc = range.commonAncestorContainer;
      const ancEl = anc.nodeType === 1 ? anc : anc.parentElement;
      const inNonEditable = ancEl && ancEl !== this.editor && ancEl.closest('[contenteditable="false"]') && this.editor.contains(ancEl.closest('[contenteditable="false"]'));
      if (!this.editor.contains(anc) || (fnSec && fnSec.contains(anc)) || inNonEditable) {
        range = null;
      }
    }

    const lastInserted = frag.lastChild;
    if (range) {
      if (hasBlock) {
        let topChild = range.startContainer;
        while (topChild && topChild.parentNode !== this.editor) topChild = topChild.parentNode;
        if (topChild && topChild.parentNode === this.editor && topChild.tagName === "P" && !topChild.textContent.trim() && !topChild.querySelector("img,svg,hr,input,table")) {
          this.editor.insertBefore(frag, topChild);
          topChild.remove();
        } else if (topChild && topChild.parentNode === this.editor && (topChild.tagName === "P" || /^H[1-6]$/.test(topChild.tagName) || topChild.tagName === "PRE" || topChild.tagName === "TABLE" || topChild.tagName === "FIGURE")) {
          this.editor.insertBefore(frag, topChild.nextSibling);
        } else {
          range.deleteContents();
          range.insertNode(frag);
        }
      } else {
        range.deleteContents();
        range.insertNode(frag);
      }
    } else {
      const beforeNode = (fnSec && fnSec.parentNode === this.editor) ? fnSec : null;
      if (!hasBlock) {
        const prevEl = beforeNode ? beforeNode.previousElementSibling : this.editor.lastElementChild;
        if (prevEl && prevEl.tagName === "P" && prevEl.getAttribute("contenteditable") !== "false") {
          prevEl.appendChild(frag);
        } else if (beforeNode) {
          this.editor.insertBefore(frag, beforeNode);
        } else {
          this.editor.appendChild(frag);
        }
      } else if (beforeNode) {
        this.editor.insertBefore(frag, beforeNode);
      } else {
        this.editor.appendChild(frag);
      }
    }

    if (lastInserted && this.editor.contains(lastInserted)) {
      try {
        const afterRange = document.createRange();
        if (lastInserted.nodeType === 1 && lastInserted.tagName === "P" && !lastInserted.firstChild) {
          afterRange.setStart(lastInserted, 0);
        } else {
          afterRange.setStartAfter(lastInserted);
        }
        afterRange.collapse(true);
        if (curSel) {
          this.editor.focus({ preventScroll: true });
          curSel.removeAllRanges();
          curSel.addRange(afterRange);
        }
        this._savedRange = afterRange.cloneRange();
      } catch (_) {}
    }
    this.syncFromWysiwyg();
  },

  insertSmartImageCard(dataUrl = null, caption = "架构视觉插图（点击上方按钮一键切换环绕与尺寸，绝不乱跑）") {
    const mediaHtml = dataUrl
      ? `<img src="${dataUrl}" alt="${escapeXml(caption)}"/>`
      : `<svg viewBox="0 0 560 180" xmlns="http://www.w3.org/2000/svg">
          <rect width="560" height="180" rx="8" fill="#181715"/>
          <circle cx="116" cy="90" r="44" fill="#d4a86a" fill-opacity="0.2" stroke="#d4a86a" stroke-width="1.5"/>
          <circle cx="144" cy="90" r="44" fill="none" stroke="#f5f1e8" stroke-opacity="0.4" stroke-width="1.5"/>
          <text x="230" y="78" fill="#f5f1e8" font-size="17" font-weight="700">AirDoc Deterministic Figure</text>
          <text x="230" y="106" fill="#a8a29e" font-size="12.5">彻底根治传统 Word 图片一拖就飞、文字行距崩塌顽疾</text>
        </svg>`;

    const figHtml = `<figure class="smart-figure" data-layout="center" style="width:82%;" contenteditable="false">
      <div class="smart-figure-bar">
        <span>智能防乱跑图卡</span>
        <span>
          <button type="button" data-fig-layout="center">居中</button>
          <button type="button" data-fig-layout="left">左环绕</button>
          <button type="button" data-fig-layout="right">右环绕</button>
          <button type="button" data-fig-layout="full">通栏</button>
          <button type="button" data-fig-w="50%">50%</button>
          <button type="button" data-fig-w="80%">80%</button>
          <button type="button" data-fig-w="100%">100%</button>
        </span>
      </div>
      ${mediaHtml}
      <figcaption contenteditable="true">${escapeXml(caption)}</figcaption>
    </figure><p></p>`;

    this.insertHtmlAtEndOrSelection(figHtml);
    showToast("已插入智能确定性图卡（一键切换环绕，永不破坏排版）");
  },

  insertTable(threeLine = false) {
    const cls = threeLine ? ' class="three-line-table"' : ' class="zebra-table"';
    const label = threeLine ? "标准学术三线表" : "斑马纹现代商业表";
    const html = `<table${cls}>
      <thead><tr><th>指标维度</th><th>传统 Office 基线</th><th>AirOffice 表现</th><th>优化幅度</th></tr></thead>
      <tbody>
        <tr><td>启动响应耗时</td><td>2,400 ms</td><td>58 ms</td><td>+4,037%</td></tr>
        <tr><td>安装包体积</td><td>4,120 MB</td><td>2.9 MB</td><td>-99.9%</td></tr>
        <tr><td>排版稳定性</td><td>改图易崩</td><td>100% 确定性</td><td>零返工</td></tr>
      </tbody>
    </table><p></p>`;
    this.insertHtmlAtEndOrSelection(html);
    this.activeTableEl = this.editor.querySelector("table:last-of-type");
    this.tableBarEl?.classList.add("open");
    showToast(`已插入${label}（顶部已展开智能表格操控条：可一键增删行列与自适应列宽）`);
  },

  insertOrUpdatePrintableToc(insertIfMissing = true) {
    const headings = Array.from(this.editor.querySelectorAll("h1, h2, h3"));
    let tocBox = this.editor.querySelector(".word-toc-box");
    if (!tocBox && !insertIfMissing) return;

    const itemsHtml = headings.length === 0
      ? `<div style="font-size:12.5px;color:var(--ink-tertiary);">（在正文中输入 H1 / H2 / H3 标题，此处将实时自动同步目录）</div>`
      : headings.map((h, idx) => {
          const lvl = Number(h.tagName.slice(1));
          const pad = (lvl - 1) * 18;
          const approxPage = Math.max(1, Math.ceil((idx + 1) / 4));
          return `<div style="display:flex;justify-content:space-between;padding:3px 0 3px ${pad}px;font-size:${lvl === 1 ? "13.5px;font-weight:600" : "12.5px"};">
            <span>${escapeXml(h.textContent.trim())}</span>
            <span style="font-family:var(--font-mono);color:var(--ink-tertiary);">${approxPage}</span>
          </div>`;
        }).join("");

    const inner = `<div class="word-toc-title">目 录（实时自动同步 · 免手动更新域）</div>${itemsHtml}`;
    if (tocBox) {
      tocBox.innerHTML = inner;
    } else if (insertIfMissing) {
      this.pushUndoSnapshot();
      this.editor.insertAdjacentHTML("afterbegin", `<div class="word-toc-box" contenteditable="false">${inner}</div>`);
      showToast("已插入实时自动同步目录（修改正文标题将自动更新，永不脱节）");
    }
  },

  oneClickCleanTypography() {
    this.pushUndoSnapshot();
    this.editor.querySelectorAll("*").forEach(el => {
      if (el.closest(".smart-figure") || el.closest(".word-toc-box") || el.classList.contains("red-header-banner") || el.classList.contains("red-header-rule")) {
        return;
      }
      el.removeAttribute("face");
      if (el.tagName !== "PRE" && el.tagName !== "CODE" && el.tagName !== "UL") {
        el.style.backgroundColor = "";
        el.style.fontFamily = "";
        el.style.lineHeight = "";
      }
    });

    const walker = document.createTreeWalker(this.editor, NodeFilter.SHOW_TEXT, null);
    const textNodes = [];
    while (walker.nextNode()) textNodes.push(walker.currentNode);
    for (const tn of textNodes) {
      if (tn.parentElement?.closest("pre, code, .smart-figure-bar")) continue;
      let v = tn.nodeValue;
      v = v.replace(/([\u4e00-\u9fa5])([A-Za-z0-9])/g, "$1 $2");
      v = v.replace(/([A-Za-z0-9%])([\u4e00-\u9fa5])/g, "$1 $2");
      tn.nodeValue = v;
    }

    this.syncFromWysiwyg();
    showToast("已完成「一键净排 + 中英文盘古自动留白」：杂乱粘贴格式已彻底洗净");
  },

  /* ---------- Full Find & Replace Engine (WYSIWYG / Markdown / Structured) ---------- */
  openFindBar({ showReplace = false } = {}) {
    const bar = document.getElementById("word-find-bar");
    const inp = document.getElementById("word-find-input");
    const toggleBtn = document.getElementById("word-find-toggle-replace");
    if (!bar || !inp) return;
    bar.classList.add("open");
    bar.classList.toggle("show-replace", !!showReplace);
    if (toggleBtn) toggleBtn.textContent = showReplace ? "▾ 替换" : "▸ 替换";
    document.getElementById("word-btn-find")?.classList.add("active");

    // Pre-fill from current short single-line selection if available
    let selText = "";
    if (this.state.mode === "raw-md" || this.state.mode === "split-md" || this.state.mode === "json") {
      const ta = this.mdTextarea;
      if (ta && ta.selectionEnd > ta.selectionStart) {
        selText = ta.value.slice(ta.selectionStart, ta.selectionEnd);
      }
    }
    if (!selText) selText = window.getSelection()?.toString() || "";
    if (selText && selText.length <= 80 && !selText.includes("\n")) {
      inp.value = selText;
    }

    inp.focus();
    inp.select();
    if (inp.value) this.runFind({ scroll: true });
  },

  closeFindBar() {
    const bar = document.getElementById("word-find-bar");
    if (!bar) return;
    bar.classList.remove("open", "show-replace");
    const toggleBtn = document.getElementById("word-find-toggle-replace");
    if (toggleBtn) toggleBtn.textContent = "▸ 替换";
    document.getElementById("word-btn-find")?.classList.remove("active");
    this.clearFindHighlights();
    this.findState.matches = [];
    this.findState.sourceMatches = [];
    this.findState.activeIdx = -1;
    const countEl = document.getElementById("word-find-count");
    if (countEl) { countEl.textContent = ""; countEl.classList.remove("no-match"); }
  },

  clearFindHighlights() {
    if (!this.editor) return;
    const marks = this.editor.querySelectorAll("mark.air-find-hit");
    if (marks.length === 0) return;
    const touchedParents = new Set();
    for (let i = 0; i < marks.length; i++) {
      const m = marks[i];
      const p = m.parentNode;
      if (!p) continue;
      p.replaceChild(document.createTextNode(m.textContent || ""), m);
      touchedParents.add(p);
    }
    touchedParents.forEach(p => p.normalize());
  },

  buildFindRegex(query) {
    if (!query) return { regex: null, error: null };
    const flags = this.findState.caseSensitive ? "g" : "gi";
    try {
      let pat = this.findState.useRegex ? query : query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      if (this.findState.wholeWord) {
        pat = `(?:^|(?<=[^\\w\\u4e00-\\u9fa5]))(?:${pat})(?=$|[^\\w\\u4e00-\\u9fa5])`;
      }
      const rx = new RegExp(pat, flags);
      return { regex: rx, error: null };
    } catch (err) {
      return { regex: null, error: err.message };
    }
  },

  highlightEditorMatches(regex, maxMarks = 1500) {
    const hits = [];
    if (!this.editor || !regex) return hits;
    const walker = document.createTreeWalker(this.editor, NodeFilter.SHOW_TEXT, {
      acceptNode: (node) => {
        if (!node.nodeValue) return NodeFilter.FILTER_REJECT;
        const p = node.parentElement;
        if (!p || p.closest(".large-chunk-banner, script, style, .word-page-break")) return NodeFilter.FILTER_REJECT;
        return NodeFilter.FILTER_ACCEPT;
      }
    });
    const textNodes = [];
    while (walker.nextNode()) textNodes.push(walker.currentNode);

    for (let i = 0; i < textNodes.length && hits.length < maxMarks; i++) {
      const tn = textNodes[i];
      const text = tn.nodeValue;
      regex.lastIndex = 0;
      let m;
      let lastIdx = 0;
      let frag = null;
      while ((m = regex.exec(text)) !== null && hits.length < maxMarks) {
        if (m[0].length === 0) { regex.lastIndex++; continue; }
        if (!frag) frag = document.createDocumentFragment();
        if (m.index > lastIdx) frag.appendChild(document.createTextNode(text.slice(lastIdx, m.index)));
        const mark = document.createElement("mark");
        mark.className = "air-find-hit";
        mark.textContent = m[0];
        frag.appendChild(mark);
        hits.push(mark);
        lastIdx = m.index + m[0].length;
      }
      if (frag) {
        if (lastIdx < text.length) frag.appendChild(document.createTextNode(text.slice(lastIdx)));
        tn.parentNode?.replaceChild(frag, tn);
      }
    }
    return hits;
  },

  updateFindCountBadge(activeIdx, total, errorMsg = "") {
    const countEl = document.getElementById("word-find-count");
    if (!countEl) return;
    if (errorMsg) {
      countEl.textContent = "正则无效";
      countEl.classList.add("no-match");
      return;
    }
    const q = document.getElementById("word-find-input")?.value || "";
    if (!q) {
      countEl.textContent = "";
      countEl.classList.remove("no-match");
      return;
    }
    if (total <= 0) {
      countEl.textContent = "无结果";
      countEl.classList.add("no-match");
    } else {
      countEl.textContent = `${activeIdx + 1} / ${total}`;
      countEl.classList.remove("no-match");
    }
  },

  runFind({ scroll = true, keepIdx = 0 } = {}) {
    this.clearFindHighlights();
    const query = document.getElementById("word-find-input")?.value || "";
    this.findState.query = query;
    this.findState.matches = [];
    this.findState.sourceMatches = [];
    this.findState.activeIdx = -1;

    if (!query) {
      this.updateFindCountBadge(-1, 0);
      return;
    }
    const { regex, error } = this.buildFindRegex(query);
    if (error || !regex) {
      this.updateFindCountBadge(-1, 0, error || "invalid");
      return;
    }

    const isSourceMode = this.state.mode === "raw-md" || this.state.mode === "split-md" || this.state.mode === "json";
    if (isSourceMode && this.mdTextarea) {
      const src = this.mdTextarea.value || "";
      const sHits = [];
      let m;
      regex.lastIndex = 0;
      while ((m = regex.exec(src)) !== null && sHits.length < 10_000) {
        if (m[0].length === 0) { regex.lastIndex++; continue; }
        sHits.push({ start: m.index, end: m.index + m[0].length });
      }
      this.findState.sourceMatches = sHits;
      // Also highlight preview pane when split or structured preview is visible
      if (this.state.mode === "split-md" || this.state.mode === "json") {
        this.findState.matches = this.highlightEditorMatches(new RegExp(regex.source, regex.flags), 500);
      }
      if (sHits.length > 0) {
        this.findState.activeIdx = Math.max(0, Math.min(keepIdx, sHits.length - 1));
        this.focusActiveFindMatch(scroll);
      }
      this.updateFindCountBadge(this.findState.activeIdx, sHits.length);
      return;
    }

    const hits = this.highlightEditorMatches(regex, 1500);
    this.findState.matches = hits;
    if (hits.length > 0) {
      this.findState.activeIdx = Math.max(0, Math.min(keepIdx, hits.length - 1));
      this.focusActiveFindMatch(scroll);
    }
    this.updateFindCountBadge(this.findState.activeIdx, hits.length);
  },

  focusActiveFindMatch(scroll = true) {
    const isSourceMode = this.state.mode === "raw-md" || this.state.mode === "split-md" || this.state.mode === "json";
    if (isSourceMode && this.mdTextarea) {
      const list = this.findState.sourceMatches;
      const idx = this.findState.activeIdx;
      if (idx < 0 || idx >= list.length) return;
      const hit = list[idx];
      if (scroll) {
        const linesBefore = (this.mdTextarea.value.slice(0, hit.start).match(/\n/g) || []).length;
        const lineHeightPx = 22.6;
        this.mdTextarea.scrollTop = Math.max(0, linesBefore * lineHeightPx - this.mdTextarea.clientHeight * 0.35);
        this.mdTextarea.setSelectionRange(hit.start, hit.end);
      }
      if (this.findState.matches.length > 0) {
        this.findState.matches.forEach((m, i) => m.classList.toggle("active", i === (idx % this.findState.matches.length)));
        if (scroll) this.findState.matches[idx % this.findState.matches.length]?.scrollIntoView({ behavior: "smooth", block: "center" });
      }
      this.updateFindCountBadge(idx, list.length);
      return;
    }

    const hits = this.findState.matches;
    const idx = this.findState.activeIdx;
    if (idx < 0 || idx >= hits.length) return;
    hits.forEach((m, i) => m.classList.toggle("active", i === idx));
    if (scroll) hits[idx].scrollIntoView({ behavior: "smooth", block: "center" });
    this.updateFindCountBadge(idx, hits.length);
  },

  navigateFind(delta) {
    const query = document.getElementById("word-find-input")?.value || "";
    if (!query) return;
    const isSourceMode = this.state.mode === "raw-md" || this.state.mode === "split-md" || this.state.mode === "json";
    const total = isSourceMode ? this.findState.sourceMatches.length : this.findState.matches.length;
    if (total === 0) {
      this.runFind({ scroll: true });
      return;
    }
    this.findState.activeIdx = (this.findState.activeIdx + delta + total) % total;
    this.focusActiveFindMatch(true);
  },

  executeReplaceOne() {
    const findVal = document.getElementById("word-find-input")?.value || "";
    const repVal = document.getElementById("word-replace-input")?.value || "";
    if (!findVal) {
      showToast("请输入要查找的内容", "!");
      document.getElementById("word-find-input")?.focus();
      return;
    }
    this.pushUndoSnapshot();
    const isSourceMode = this.state.mode === "raw-md" || this.state.mode === "split-md" || this.state.mode === "json";
    if (isSourceMode && this.mdTextarea) {
      if (this.findState.sourceMatches.length === 0) this.runFind({ scroll: false });
      const idx = this.findState.activeIdx;
      const hit = this.findState.sourceMatches[idx];
      if (!hit) { showToast(`未找到“${findVal}”`); return; }
      const src = this.mdTextarea.value;
      const matchedStr = src.slice(hit.start, hit.end);
      const { regex } = this.buildFindRegex(findVal);
      const singleRx = regex ? new RegExp(regex.source, regex.flags.replace("g", "")) : null;
      const replaced = (this.findState.useRegex && singleRx) ? matchedStr.replace(singleRx, repVal) : repVal;
      this.mdTextarea.value = src.slice(0, hit.start) + replaced + src.slice(hit.end);
      this.mdTextarea.dispatchEvent(new Event("input", { bubbles: true }));
      this.runFind({ scroll: true, keepIdx: idx });
      showToast("已替换当前匹配项");
      return;
    }

    if (this.findState.matches.length === 0) this.runFind({ scroll: false });
    const idx = this.findState.activeIdx;
    const mark = this.findState.matches[idx];
    if (!mark || !mark.parentNode) { showToast(`未找到“${findVal}”`); return; }
    const { regex } = this.buildFindRegex(findVal);
    const singleRx = regex ? new RegExp(regex.source, regex.flags.replace("g", "")) : null;
    const replaced = (this.findState.useRegex && singleRx) ? (mark.textContent || "").replace(singleRx, repVal) : repVal;
    const p = mark.parentNode;
    p.replaceChild(document.createTextNode(replaced), mark);
    p.normalize();
    this.clearFindHighlights();
    this.syncFromWysiwyg();
    this.runFind({ scroll: true, keepIdx: idx });
    showToast("已替换当前匹配项");
  },

  executeReplaceAll() {
    const findInput = document.getElementById("word-find-input");
    const findVal = findInput?.value || "";
    const repVal = document.getElementById("word-replace-input")?.value || "";
    if (!findVal) {
      showToast("请输入要查找的关键词", "!");
      findInput?.focus();
      return;
    }
    const { regex, error } = this.buildFindRegex(findVal);
    if (error || !regex) {
      showToast("正则表达式语法有误", "!");
      return;
    }
    this.pushUndoSnapshot();

    const isSourceMode = this.state.mode === "raw-md" || this.state.mode === "split-md" || this.state.mode === "json";
    if (isSourceMode && this.mdTextarea) {
      let count = 0;
      const nextVal = this.mdTextarea.value.replace(regex, (...args) => {
        count++;
        if (this.findState.useRegex) {
          return String(args[0]).replace(new RegExp(regex.source, regex.flags.replace("g", "")), repVal);
        }
        return repVal;
      });
      if (count > 0) {
        this.mdTextarea.value = nextVal;
        this.mdTextarea.dispatchEvent(new Event("input", { bubbles: true }));
      }
      this.runFind({ scroll: false });
      findInput?.focus();
      showToast(count > 0 ? `已全部替换 ${count} 处` : `未找到“${findVal}”`);
      return;
    }

    this.clearFindHighlights();
    let count = 0;
    const walker = document.createTreeWalker(this.editor, NodeFilter.SHOW_TEXT, null);
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);
    for (const n of nodes) {
      if (n.parentElement?.closest(".large-chunk-banner, script, style")) continue;
      regex.lastIndex = 0;
      if (regex.test(n.nodeValue)) {
        regex.lastIndex = 0;
        n.nodeValue = n.nodeValue.replace(regex, (m0) => {
          count++;
          if (this.findState.useRegex) {
            return m0.replace(new RegExp(regex.source, regex.flags.replace("g", "")), repVal);
          }
          return repVal;
        });
      }
    }
    this.syncFromWysiwyg();
    this.runFind({ scroll: false });
    findInput?.focus();
    showToast(count > 0 ? `已全部替换 ${count} 处` : `未找到“${findVal}”`);
  },

  /* ---------- Practical Office Word Tools: Page Setup, Header/Footer, Hyperlink, Word Count, Case Convert ---------- */
  openPageSetupModal() {
    const curSize = String(this.state.pageSize || "A4").toUpperCase() === "LETTER" ? "Letter" : String(this.state.pageSize || "A4").toUpperCase();
    openModal({
      title: "页面设置（纸型 / 方向 / 页边距 / 分栏）",
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field">
            <label>纸张规格</label>
            <select id="ps-size" class="dialog-input">
              <option value="A4" ${curSize === "A4" ? "selected" : ""}>A4 (210 × 297 mm)</option>
              <option value="Letter" ${curSize === "Letter" ? "selected" : ""}>Letter (8.5 × 11 in)</option>
              <option value="A3" ${curSize === "A3" ? "selected" : ""}>A3 (297 × 420 mm)</option>
              <option value="B5" ${curSize === "B5" ? "selected" : ""}>B5 (176 × 250 mm)</option>
            </select>
          </div>
          <div class="dialog-field">
            <label>纸张方向</label>
            <select id="ps-orient" class="dialog-input">
              <option value="portrait" ${this.state.pageOrientation === "portrait" ? "selected" : ""}>纵向（标准文档）</option>
              <option value="landscape" ${this.state.pageOrientation === "landscape" ? "selected" : ""}>横向（宽表格 / 报表）</option>
            </select>
          </div>
        </div>
        <div class="dialog-row">
          <div class="dialog-field">
            <label>页边距</label>
            <select id="ps-margin" class="dialog-input">
              <option value="standard" ${this.state.pageMargin === "standard" || this.state.pageMargin === "normal" ? "selected" : ""}>标准边距 (上下2.54cm / 左右3.18cm)</option>
              <option value="narrow" ${this.state.pageMargin === "narrow" ? "selected" : ""}>窄边距 (1.27cm，容纳更多内容)</option>
              <option value="wide" ${this.state.pageMargin === "wide" ? "selected" : ""}>宽边距 (阅读 / 批注友好)</option>
              <option value="gbt9704" ${this.state.pageMargin === "gbt9704" ? "selected" : ""}>国标公文边距 GB/T 9704 (上37/下35/左28/右26mm)</option>
            </select>
          </div>
          <div class="dialog-field">
            <label>正文分栏</label>
            <select id="ps-cols" class="dialog-input">
              <option value="1" ${(this.state.pageColumns || 1) === 1 ? "selected" : ""}>单栏</option>
              <option value="2" ${this.state.pageColumns === 2 ? "selected" : ""}>两栏</option>
              <option value="3" ${this.state.pageColumns === 3 ? "selected" : ""}>三栏</option>
            </select>
          </div>
        </div>
        <div class="dialog-field">
          <label>纸张背景色（支持护眼纸色）</label>
          <div style="display:flex;gap:8px;align-items:center;">
            <input type="color" id="ps-bg" value="${escapeXml(this.state.pageBgColor || "#ffffff")}" style="width:38px;height:30px;border:1px solid var(--border-subtle);border-radius:6px;cursor:pointer;" />
            <button type="button" class="btn btn-sm ps-bg-chip" data-bg="#ffffff">纯白</button>
            <button type="button" class="btn btn-sm ps-bg-chip" data-bg="#faf6ec">羊皮纸</button>
            <button type="button" class="btn btn-sm ps-bg-chip" data-bg="#eef7f1">护眼豆沙绿</button>
            <button type="button" class="btn btn-sm ps-bg-chip" data-bg="#f1f5f9">冷灰蓝</button>
          </div>
        </div>
      `,
      confirmText: "应用设置",
      onMount: (body) => {
        const bgInp = body.querySelector("#ps-bg");
        body.querySelectorAll(".ps-bg-chip").forEach(btn => {
          btn.onclick = () => { bgInp.value = btn.getAttribute("data-bg"); };
        });
      },
      onConfirm: () => {
        this.pushUndoSnapshot();
        const size = document.getElementById("ps-size")?.value || "A4";
        const orient = document.getElementById("ps-orient")?.value || "portrait";
        const margin = document.getElementById("ps-margin")?.value || "standard";
        const cols = Number(document.getElementById("ps-cols")?.value || "1") || 1;
        const bg = document.getElementById("ps-bg")?.value || "#ffffff";
        this.state.pageSize = size;
        this.state.pageOrientation = orient;
        this.state.pageMargin = margin;
        this.paperEl.classList.toggle("page-landscape", orient === "landscape");
        this.paperEl.classList.toggle("margin-narrow", margin === "narrow");
        this.paperEl.classList.toggle("margin-wide", margin === "wide");
        this.paperEl.classList.toggle("margin-gbt9704", margin === "gbt9704");
        this.setColumns(cols, { silent: true });
        this.setPageBgColor(bg === "#ffffff" ? "" : bg, { silent: true });
        if (this.state.showRuler) this.renderRuler();
        const mLabel = margin === "narrow" ? "窄边距" : margin === "wide" ? "宽边距" : margin === "gbt9704" ? "国标公文边距" : "标准边距";
        showToast(`页面已设为：${size} ${orient === "landscape" ? "横向" : "纵向"} · ${mLabel}${cols > 1 ? ` · ${cols}栏` : ""}`);
        this.notifyChanged();
      }
    });
  },

  openHeaderFooterModal() {
    openModal({
      title: "页眉与页脚设置（支持 DOCX 动态页码双向兼容）",
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field">
            <label>页眉左侧文字</label>
            <input type="text" id="whf-hl" class="dialog-input" value="${escapeXml(this.state.headerLeft || "")}" placeholder="如：公司名称 / 报告标题" />
          </div>
          <div class="dialog-field">
            <label>页眉右侧文字</label>
            <input type="text" id="whf-hr" class="dialog-input" value="${escapeXml(this.state.headerRight || "")}" placeholder="如：内部资料 · 2027" />
          </div>
        </div>
        <div class="dialog-field">
          <label>页脚说明文字（右侧将自动附带 PAGE / NUMPAGES 动态页码域）</label>
          <input type="text" id="whf-fl" class="dialog-input" value="${escapeXml(this.state.footerLeft || "")}" placeholder="如：保密等级：公开 · 版权所有" />
        </div>
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;margin-top:6px;cursor:pointer;">
          <input type="checkbox" id="whf-page-num" ${this.state.includePageNumberField !== false ? "checked" : ""} />
          <span>页脚自动附带动态页码域（PAGE / NUMPAGES）</span>
        </label>
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;margin-top:6px;cursor:pointer;">
          <input type="checkbox" id="whf-skip-cover" ${this.state.coverSkipPageNum ? "checked" : ""} />
          <span>首页不同（封面页不显示页眉与页码，对应 Word &lt;w:titlePg/&gt;）</span>
        </label>
      `,
      confirmText: "保存页眉页脚",
      onConfirm: (body) => {
        this.pushUndoSnapshot();
        this.state.headerLeft = (body.querySelector("#whf-hl")?.value || "").trim();
        this.state.headerRight = (body.querySelector("#whf-hr")?.value || "").trim();
        this.state.footerLeft = (body.querySelector("#whf-fl")?.value || "").trim();
        this.state.includePageNumberField = !!body.querySelector("#whf-page-num")?.checked;
        this.state.coverSkipPageNum = !!body.querySelector("#whf-skip-cover")?.checked;
        this.editor?.querySelectorAll(".docx-running-header, .docx-running-footer")?.forEach(n => n.remove());
        const hl = document.getElementById("word-header-left");
        const hr = document.getElementById("word-header-right");
        const fl = document.getElementById("word-footer-left");
        if (hl) hl.textContent = this.state.headerLeft;
        if (hr) hr.textContent = this.state.headerRight;
        if (fl) fl.textContent = this.state.footerLeft;
        const headerBand = hl?.closest(".word-header-zone");
        if (headerBand) headerBand.style.display = "";
        document.getElementById("word-btn-cover-skip")?.classList.toggle("active", this.state.coverSkipPageNum);
        this.updatePageFooterNumbering();
        this.notifyChanged();
        showToast("已更新页眉与页脚设置（导出 DOCX 自动写入页眉/页脚与动态页码域）");
      }
    });
  },

  openLinkModal() {
    this.saveEditorSelection();
    const selText = (this._savedRange && !this._savedRange.collapsed)
      ? this._savedRange.toString().trim()
      : (window.getSelection()?.toString().trim() || "");
    openModal({
      title: "插入超链接（支持网页 URL 或文档内 #书签锚点）",
      bodyHtml: `
        <div class="dialog-field"><label>显示文字</label><input id="word-link-text" class="dialog-input" value="${escapeXml(selText || "参考链接")}"/></div>
        <div class="dialog-field"><label>链接地址 (URL 或 #书签名)</label><input id="word-link-url" class="dialog-input" placeholder="https://example.com 或 #关键结论" value="https://"/></div>
      `,
      confirmText: "插入",
      onConfirm: () => {
        const text = document.getElementById("word-link-text")?.value.trim() || "链接";
        const url = document.getElementById("word-link-url")?.value.trim() || "";
        if (!url || url === "https://" || /^(?:javascript|vbscript|data:text\/html)/i.test(url)) {
          showToast("请输入有效链接地址", "!");
          return false;
        }
        this.restoreEditorSelection();
        const isAnchor = url.startsWith("#");
        const targetAttrs = isAnchor ? "" : ' target="_blank" rel="noopener"';
        this.insertHtmlAtEndOrSelection(`<a href="${escapeXml(url)}"${targetAttrs} style="color:var(--mod-word);text-decoration:underline;">${escapeXml(text)}</a>`);
        showToast("已插入超链接");
      }
    });
  },

  openWordCountModal() {
    const raw = this._largeDocState?.fullText ?? (this.state.mode === "raw-md" || this.state.mode === "json" ? this.mdTextarea.value : (this.editor?.textContent || ""));
    let charsWithSpace = raw.length;
    let charsNoSpace = 0;
    let cjk = 0;
    let latinWords = 0;
    let inLatin = false;
    for (let i = 0; i < raw.length; i++) {
      const code = raw.charCodeAt(i);
      const ws = code <= 32 || code === 160 || code === 0x3000;
      if (ws) { inLatin = false; continue; }
      charsNoSpace++;
      if (code >= 0x4e00 && code <= 0x9fa5) { cjk++; inLatin = false; }
      else if (!inLatin) { latinWords++; inLatin = true; }
    }
    const words = cjk + latinWords;
    const paras = this.editor ? this.editor.querySelectorAll("p, li, blockquote").length : 0;
    const headings = this.editor ? this.editor.querySelectorAll("h1, h2, h3, h4").length : 0;
    const tables = this.editor ? this.editor.querySelectorAll("table").length : 0;
    const readMin = Math.max(1, Math.ceil(words / 350));

    openModal({
      title: "字数与文档统计",
      bodyHtml: `
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;font-size:13px;">
          <div style="padding:10px 12px;border-radius:8px;background:var(--bg-subtle);border:1px solid var(--border-hairline);"><div style="font-size:11px;color:var(--ink-tertiary);">总字数（中文+英文词）</div><div style="font-size:18px;font-weight:700;font-family:var(--font-mono);margin-top:2px;">${words.toLocaleString()}</div></div>
          <div style="padding:10px 12px;border-radius:8px;background:var(--bg-subtle);border:1px solid var(--border-hairline);"><div style="font-size:11px;color:var(--ink-tertiary);">预计阅读时长</div><div style="font-size:18px;font-weight:700;font-family:var(--font-mono);margin-top:2px;">约 ${readMin} 分钟</div></div>
          <div style="padding:8px 12px;border-radius:8px;background:var(--bg-subtle);">字符数（不含空格）：<strong>${charsNoSpace.toLocaleString()}</strong></div>
          <div style="padding:8px 12px;border-radius:8px;background:var(--bg-subtle);">字符数（含空格）：<strong>${charsWithSpace.toLocaleString()}</strong></div>
          <div style="padding:8px 12px;border-radius:8px;background:var(--bg-subtle);">中文汉字：<strong>${cjk.toLocaleString()}</strong> · 英文词：<strong>${latinWords.toLocaleString()}</strong></div>
          <div style="padding:8px 12px;border-radius:8px;background:var(--bg-subtle);">段落 <strong>${paras}</strong> · 标题 <strong>${headings}</strong> · 表格 <strong>${tables}</strong></div>
        </div>
      `,
      hideFooter: true
    });
  },

  openCaseConvertModal() {
    this.saveEditorSelection();
    const transformText = (txt, mode) => {
      if (mode === "upper") return txt.toUpperCase();
      if (mode === "lower") return txt.toLowerCase();
      if (mode === "title") return txt.replace(/\b([a-zA-Z])([a-zA-Z]*)/g, (_, a, b) => a.toUpperCase() + b.toLowerCase());
      if (mode === "halfwidth") {
        return txt.replace(/[\uFF01-\uFF5E]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0)).replace(/\u3000/g, " ");
      }
      if (mode === "cn-punct") {
        return txt.replace(/([\u4e00-\u9fa5]),/g, "$1，").replace(/([\u4e00-\u9fa5]);/g, "$1；").replace(/([\u4e00-\u9fa5]):/g, "$1：").replace(/([\u4e00-\u9fa5])\?/g, "$1？").replace(/([\u4e00-\u9fa5])!/g, "$1！");
      }
      return txt;
    };

    openModal({
      title: "大小写与标点/全半角转换",
      bodyHtml: `
        <div style="display:flex;flex-direction:column;gap:8px;">
          <button type="button" class="btn" data-case-op="upper">全部大写 (UPPERCASE)</button>
          <button type="button" class="btn" data-case-op="lower">全部小写 (lowercase)</button>
          <button type="button" class="btn" data-case-op="title">英文词首大写 (Title Case)</button>
          <button type="button" class="btn" data-case-op="halfwidth">全角数字字母转半角 (１２３ → 123)</button>
          <button type="button" class="btn" data-case-op="cn-punct">中文后半角标点规范为全角 (,;:?! → ，；：？！)</button>
        </div>
      `,
      hideFooter: true,
      onMount: (body, close) => {
        body.querySelectorAll("[data-case-op]").forEach(btn => {
          btn.onclick = () => {
            const op = btn.getAttribute("data-case-op");
            this.clearFindHighlights();
            this.pushUndoSnapshot();
            this.restoreEditorSelection({ requireNonCollapsed: true });
            const sel = window.getSelection();
            if (sel && !sel.isCollapsed && this.editor.contains(sel.anchorNode)) {
              const converted = transformText(sel.toString(), op);
              document.execCommand("insertText", false, converted);
            } else {
              const walker = document.createTreeWalker(this.editor, NodeFilter.SHOW_TEXT, null);
              const nodes = [];
              while (walker.nextNode()) nodes.push(walker.currentNode);
              for (const n of nodes) {
                if (n.parentElement?.closest("pre, code, script, style")) continue;
                n.nodeValue = transformText(n.nodeValue, op);
              }
            }
            this.syncFromWysiwyg();
            close();
            showToast("文本转换完成");
          };
        });
      }
    });
  },

  setWatermark(text, styleOpts = null) {
    this.state.watermark = text;
    if (styleOpts) this.state.watermarkStyle = { ...(this.state.watermarkStyle || {}), ...styleOpts };
    if (!this.watermarkEl) return;
    const st = this.state.watermarkStyle || { color: "#64748b", opacity: 0.08, angle: -28, fontSize: 28 };
    const spanStyle = `color:${escapeXml(st.color || "#64748b")};opacity:${st.opacity ?? 0.08};transform:rotate(${st.angle ?? -28}deg);font-size:${st.fontSize || 28}px;`;
    this.watermarkEl.innerHTML = text ? Array(12).fill(`<span style="${spanStyle}">${escapeXml(text)}</span>`).join("") : "";
    this.notifyChanged();
  },

  updatePageFooterNumbering() {
    const footerRight = document.getElementById("word-footer-pagenum");
    if (!footerRight) return;
    footerRight.textContent = this.state.coverSkipPageNum ? "封面" : "1 / 1";
  },

  renderComments() {
    if (!this.commentsEl) return;
    if (this.state.comments.length === 0) {
      this.commentsEl.innerHTML = `<div style="font-size:12px;color:var(--ink-tertiary);padding:8px 0;">暂无批注</div>`;
      return;
    }
    this.commentsEl.innerHTML = this.state.comments.map(c => `
      <div class="word-comment-card" data-cmt-id="${escapeXml(c.id)}">
        <div style="display:flex;justify-content:space-between;color:var(--ink-tertiary);margin-bottom:4px;">
          <span>${escapeXml(c.author ? `${c.author} · ${c.time || ""}` : (c.time || ""))}</span>
          <button type="button" data-resolve-cmt="${escapeXml(c.id)}" style="color:var(--status-ok);font-weight:600;font-size:11px;">✓ 解决</button>
        </div>
        <div style="font-size:11px;color:var(--ink-tertiary);margin-bottom:4px;border-left:2px solid var(--accent-gold);padding-left:6px;">“${escapeXml(c.quote || "")}”</div>
        <div style="color:var(--ink-primary);font-weight:500;">${escapeXml(c.text || "")}</div>
      </div>
    `).join("");

    this.commentsEl.querySelectorAll("[data-resolve-cmt]").forEach(btn => {
      btn.onclick = () => {
        const id = btn.getAttribute("data-resolve-cmt");
        this.state.comments = this.state.comments.filter(x => x.id !== id);
        this.renderComments();
        this.notifyChanged();
        showToast("批注已解决");
      };
    });
  },

  refreshOutlineAndStats() {
    if (!this.editor) return;
    if (this.state.mode === "json") {
      const expectedSig = `${this._sourceVersion}|${this.state.structuredKind || "json"}|${this.state.structuredView}|${this._prettyLimit}|${this.state.sourceDirty}`;
      if (this._lastStructuredSig === expectedSig && this._lastStructuredStatusText) {
        const statEl = document.getElementById("status-metric-primary");
        if (statEl && document.getElementById("studio-word")?.classList.contains("active")) {
          statEl.textContent = this._lastStructuredStatusText;
        }
        return;
      }
      this.renderJsonPreview(this.mdTextarea?.value ?? this.state.jsonSource ?? "", { autoFormatTextarea: false });
      return;
    }
    const headings = Array.from(this.editor.querySelectorAll("h1, h2, h3"));
    if (this.outlineEl) {
      if (headings.length === 0) {
        this.outlineEl.innerHTML = `<div style="font-size:12px;color:var(--ink-tertiary);padding:6px;">暂无标题</div>`;
      } else {
        const shownHeadings = headings.slice(0, 200);
        this.outlineEl.innerHTML = shownHeadings.map((h, i) => {
          const lvl = h.tagName.slice(1);
          h.id = `word-h-${i}`;
          return `<button type="button" class="word-outline-item lvl-${lvl}" data-goto-h="word-h-${i}">${escapeXml(h.textContent.trim() || "未命名标题")}</button>`;
        }).join("");
        this.outlineEl.querySelectorAll("[data-goto-h]").forEach(btn => {
          btn.onclick = () => {
            document.getElementById(btn.getAttribute("data-goto-h"))?.scrollIntoView({ behavior: "smooth", block: "center" });
          };
        });
      }
    }

    // Use textContent (zero synchronous layout reflow!) and O(N) single-pass counter (zero giant regex match arrays!)
    const rawText = this._largeDocState?.fullText ?? (this.state.mode === "raw-md" ? this.mdTextarea.value : (this.editor.textContent || ""));
    let charsNoSpace = 0;
    let cjkChars = 0;
    let latinWords = 0;
    let inLatinWord = false;
    for (let i = 0; i < rawText.length; i++) {
      const code = rawText.charCodeAt(i);
      const isWs = code <= 32 || code === 160 || code === 0x3000;
      if (isWs) {
        inLatinWord = false;
        continue;
      }
      charsNoSpace++;
      if (code >= 0x4e00 && code <= 0x9fa5) {
        cjkChars++;
        inLatinWord = false;
      } else {
        if (!inLatinWord) {
          latinWords++;
          inLatinWord = true;
        }
      }
    }
    const wordCount = cjkChars + latinWords;
    const readMin = Math.max(1, Math.ceil(wordCount / 350));

    const statEl = document.getElementById("status-metric-primary");
    if (statEl && document.getElementById("studio-word")?.classList.contains("active")) {
      statEl.textContent = `${wordCount.toLocaleString()} 字 · ${headings.length} 标题 · 约 ${readMin} 分钟`;
    }
    const mdBadge = document.getElementById("md-read-badge");
    if (mdBadge) {
      mdBadge.textContent = `${wordCount.toLocaleString()} 字 · 阅读 ${readMin} 分钟`;
    }
  },

  repairBrokenImages() {
    if (!this.editor) return;
    const replaceWithFallback = (img) => {
      if (!img || !img.parentNode) return;
      const alt = (img.getAttribute("alt") || "").trim();
      const parentText = (img.parentNode.textContent || "").trim();
      const isInlineIcon = parentText.length > 0 || (img.width > 0 && img.width <= 36) || /icon|doc|file|link/i.test(img.getAttribute("src") || alt);
      const chip = document.createElement("span");
      chip.className = "inline-doc-chip";
      chip.title = alt || "关联文档";
      chip.textContent = "📄";
      if (isInlineIcon) {
        img.replaceWith(chip);
      } else {
        const note = document.createElement("span");
        note.style.cssText = "display:inline-block;padding:4px 10px;border-radius:6px;background:var(--bg-subtle);color:var(--ink-tertiary);font-size:12px;";
        note.textContent = `[外部图片离线不可访问${alt ? `：${alt}` : ""}]`;
        img.replaceWith(note);
      }
    };

    this.editor.querySelectorAll("img").forEach(img => {
      const src = (img.getAttribute("src") || "").trim();
      if (!src || (!src.startsWith("data:") && !src.startsWith("http://") && !src.startsWith("https://") && !src.startsWith("blob:"))) {
        replaceWithFallback(img);
        return;
      }
      if (img.complete && img.naturalWidth === 0) {
        replaceWithFallback(img);
      } else {
        img.addEventListener("error", () => replaceWithFallback(img), { once: true });
      }
    });
  },

  exitBigTextMode() {
    if (!this._bigText) return;
    this._bigText = null;
    this._bigTextPageCache.clear();
    if (this.bigTextBarEl) {
      this.bigTextBarEl.classList.remove("open");
      this.bigTextBarEl.innerHTML = "";
    }
    this.editor?.setAttribute("contenteditable", this.state.mode === "wysiwyg" ? "true" : "false");
    document.getElementById("studio-word")?.classList.remove("structured-active");
  },

  async loadRemoteBigText(meta) {
    this.closeFindBar();
    this.exitBigTextMode();
    if (this.state.mode !== "wysiwyg") this.setMode("wysiwyg", { silent: true, skipRender: true });
    this._largeDocState = null;
    this.state.title = (meta.filename || "超大文本").replace(/\.[^.]+$/, "");
    this._bigText = {
      mode: "remote",
      sessionId: meta.sessionId,
      filename: meta.filename || "file.txt",
      kind: meta.kind || "txt",
      totalLines: Number(meta.totalLines) || 0,
      fileSize: Number(meta.fileSize) || 0,
      startLine: 0,
      pageSize: 200,
      query: "",
      matchedTotal: Number(meta.totalLines) || 0,
      truncated: false
    };
    this._bigTextPageCache.clear();
    document.getElementById("studio-word")?.classList.add("structured-active");
    this.editor?.setAttribute("contenteditable", "false");
    await this.fetchAndRenderBigTextPage();
    showToast(`⚡ 流式分页已就绪：${meta.filename}（${(meta.totalLines || 0).toLocaleString()} 行）`);
  },

  async loadBlobBigText(file, kind = "txt") {
    this.closeFindBar();
    this.exitBigTextMode();
    if (this.state.mode !== "wysiwyg") this.setMode("wysiwyg", { silent: true, skipRender: true });
    this._largeDocState = null;
    this.state.title = (file.name || "超大文本").replace(/\.[^.]+$/, "");
    const idx = await indexLargeTextFile(file);
    this._bigText = {
      mode: "blob",
      file,
      index: idx,
      filename: file.name,
      kind,
      totalLines: idx.totalLines,
      fileSize: idx.fileSize,
      startLine: 0,
      pageSize: 200,
      query: "",
      matchedTotal: idx.totalLines,
      truncated: false
    };
    this._bigTextPageCache.clear();
    document.getElementById("studio-word")?.classList.add("structured-active");
    this.editor?.setAttribute("contenteditable", "false");
    await this.fetchAndRenderBigTextPage();
    showToast(`⚡ 流式分页已就绪：${file.name}（${idx.totalLines.toLocaleString()} 行）`);
  },

  async fetchBigTextPageRaw(bt, startLine, limit, query) {
    const cacheKey = `${bt.sessionId || bt.filename}|${startLine}|${limit}|${query}`;
    if (this._bigTextPageCache.has(cacheKey)) {
      const hit = this._bigTextPageCache.get(cacheKey);
      this._bigTextPageCache.delete(cacheKey);
      this._bigTextPageCache.set(cacheKey, hit);
      return hit;
    }
    let data;
    if (bt.mode === "remote") {
      const qs = new URLSearchParams({
        session: bt.sessionId,
        start: String(startLine),
        limit: String(limit),
        q: query
      });
      const resp = await fetch(`/api/bigtext/page?${qs.toString()}`);
      data = await resp.json();
      if (!data || !data.ok) throw new Error(data?.error || "大文本分页读取失败");
    } else {
      data = await readLargeTextPage(bt.file, bt.index, startLine, limit, query);
    }
    this._bigTextPageCache.set(cacheKey, data);
    if (this._bigTextPageCache.size > 12) {
      const oldest = this._bigTextPageCache.keys().next().value;
      this._bigTextPageCache.delete(oldest);
    }
    return data;
  },

  prefetchBigTextNeighbors() {
    const bt = this._bigText;
    if (!bt || bt.query) return;
    const total = bt.totalLines || 0;
    const step = bt.pageSize || 200;
    const candidates = [bt.startLine + step, bt.startLine - step].filter(s => s >= 0 && s < total);
    for (const s of candidates) {
      const k = `${bt.sessionId || bt.filename}|${s}|${step}|`;
      if (!this._bigTextPageCache.has(k)) {
        this.fetchBigTextPageRaw(bt, s, step, "").catch(() => {});
      }
    }
  },

  stepBigTextPage(delta) {
    const bt = this._bigText;
    if (!bt) return;
    const total = bt.query ? bt.matchedTotal : bt.totalLines;
    const maxStart = Math.max(0, Math.floor((Math.max(1, total) - 1) / bt.pageSize) * bt.pageSize);
    const next = Math.max(0, Math.min(maxStart, bt.startLine + delta * bt.pageSize));
    if (next !== bt.startLine) {
      bt.startLine = next;
      this.fetchAndRenderBigTextPage();
    }
  },

  async fetchAndRenderBigTextPage() {
    const bt = this._bigText;
    if (!bt) return;
    const reqId = ++this._bigTextReqSeq;
    try {
      const data = await this.fetchBigTextPageRaw(bt, bt.startLine, bt.pageSize, bt.query);
      if (reqId !== this._bigTextReqSeq || !this._bigText) return;
      bt.matchedTotal = bt.query ? (data.matchedTotal ?? data.lines.length) : (data.totalLines ?? bt.totalLines);
      bt.truncated = !!data.truncated;

      const isSql = bt.kind === "sql";
      const rowsHtml = (data.lines || []).map(item => {
        const rendered = isSql ? highlightSqlToHtml(item.text) : escapeXml(item.text);
        return `<tr><td class="bt-ln">${(item.l + 1).toLocaleString()}</td><td class="bt-code">${rendered || "&nbsp;"}</td></tr>`;
      }).join("") || `<tr><td class="bt-ln">—</td><td class="bt-code" style="color:var(--ink-tertiary);">无匹配内容</td></tr>`;

      this.editor.innerHTML = `<table class="bigtext-viewer-table"><tbody>${rowsHtml}</tbody></table>`;
      this.paperEl?.parentElement?.scrollTo({ top: 0 });
      this.renderBigTextPagerBar();

      const statEl = document.getElementById("status-metric-primary");
      if (statEl && document.getElementById("studio-word")?.classList.contains("active")) {
        const mb = (bt.fileSize / (1024 * 1024)).toFixed(1);
        statEl.textContent = `${bt.kind.toUpperCase()} 流式阅读 · ${bt.totalLines.toLocaleString()} 行 · ${mb} MB`;
      }
      this.prefetchBigTextNeighbors();
    } catch (err) {
      if (reqId !== this._bigTextReqSeq) return;
      showToast(`大文本翻页失败：${err.message}`, "!");
    }
  },

  renderBigTextPagerBar() {
    const bt = this._bigText;
    const bar = this.bigTextBarEl;
    if (!bt || !bar) return;
    const total = Math.max(0, bt.query ? bt.matchedTotal : bt.totalLines);
    const totalPages = Math.max(1, Math.ceil(Math.max(1, total) / bt.pageSize));
    const curPage = Math.min(totalPages, Math.floor(bt.startLine / bt.pageSize) + 1);
    const startDisp = total === 0 ? 0 : bt.startLine + 1;
    const endDisp = Math.min(total, bt.startLine + bt.pageSize);
    const truncTag = bt.truncated ? "+" : "";

    bar.classList.add("open");
    bar.innerHTML = `
      <span><strong>${escapeXml(bt.filename)}</strong> · 第 <strong>${startDisp.toLocaleString()}–${endDisp.toLocaleString()}</strong> / ${total.toLocaleString()}${truncTag} 行</span>
      <div class="pager-scrub-wrap" title="拖动滑块极速定位任意行">
        <input type="range" class="pager-scrub-slider" id="word-bigtext-slider" min="1" max="${totalPages}" value="${curPage}" />
      </div>
      <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
        <input type="search" id="word-bigtext-search" class="tool-select" value="${escapeXml(bt.query)}" placeholder="流式搜索全文..." style="width:140px;height:24px;font-size:11.5px;" />
        <input type="number" id="word-bigtext-jump" class="tool-select" min="1" max="${Math.max(1, total)}" placeholder="跳至行" style="width:82px;height:24px;font-size:11.5px;" />
        <button type="button" class="btn btn-sm" id="word-bt-prev" style="height:24px;" ${curPage <= 1 ? "disabled" : ""}>上一页</button>
        <span style="font-family:var(--font-mono);font-size:11.5px;font-weight:600;">${curPage.toLocaleString()} / ${totalPages.toLocaleString()}</span>
        <button type="button" class="btn btn-sm" id="word-bt-next" style="height:24px;" ${curPage >= totalPages ? "disabled" : ""}>下一页</button>
      </div>
    `;

    const slider = document.getElementById("word-bigtext-slider");
    slider?.addEventListener("input", () => {
      const p = Math.max(1, Math.min(totalPages, parseInt(slider.value, 10) || 1));
      if (this._bigTextScrubRaf) cancelAnimationFrame(this._bigTextScrubRaf);
      this._bigTextScrubRaf = requestAnimationFrame(() => {
        bt.startLine = (p - 1) * bt.pageSize;
        this.fetchAndRenderBigTextPage();
      });
    });

    const searchInp = document.getElementById("word-bigtext-search");
    searchInp?.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        bt.query = searchInp.value.trim();
        bt.startLine = 0;
        this.fetchAndRenderBigTextPage();
      }
    });
    searchInp?.addEventListener("search", () => {
      if (searchInp.value.trim() !== bt.query) {
        bt.query = searchInp.value.trim();
        bt.startLine = 0;
        this.fetchAndRenderBigTextPage();
      }
    });

    const jumpInp = document.getElementById("word-bigtext-jump");
    jumpInp?.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        const ln = Math.max(1, Math.min(Math.max(1, total), parseInt(jumpInp.value, 10) || 1));
        bt.startLine = Math.floor((ln - 1) / bt.pageSize) * bt.pageSize;
        this.fetchAndRenderBigTextPage();
      }
    });

    document.getElementById("word-bt-prev")?.addEventListener("click", () => this.stepBigTextPage(-1));
    document.getElementById("word-bt-next")?.addEventListener("click", () => this.stepBigTextPage(1));
  },

  loadTemplatePayload(payload) {
    if (this._wysiwygInputTimer) { clearTimeout(this._wysiwygInputTimer); this._wysiwygInputTimer = null; }
    if (this._mdInputTimer) { clearTimeout(this._mdInputTimer); this._mdInputTimer = null; }
    this.undoStack = [];
    this.redoStack = [];
    this._savedRange = null;
    this.hideImgQuickBar();
    this.exitBigTextMode();
    if (this.state.mode !== "wysiwyg") this.setMode("wysiwyg", { silent: true, skipRender: true });
    this._largeDocState = null;
    this._lastStructuredSig = "";
    this.state.title = payload.title || "未命名文档";
    this.state.coverSkipPageNum = !!payload.coverSkipPageNum;
    this.state.includePageNumberField = payload.includePageNumberField !== false;
    this.state.indent2em = !!payload.indent2em;
    this.state.autoNumbered = false;
    this.state.trackChanges = false;
    this.state.focusParagraph = false;
    this.state.fluidLayout = false;
    this.state.pageSize = payload.pageSize || "A4";
    this.state.pageOrientation = payload.pageOrientation || "portrait";
    this.state.pageMargin = payload.pageMargin || "standard";
    this.state.pageColumns = payload.pageColumns || 1;
    this.state.comments = Array.isArray(payload.comments) ? payload.comments.map(c => ({ ...c })) : [];
    this.state.headerLeft = payload.headerLeft ?? "AIROFFICE · AIRDOC";
    this.state.headerRight = payload.headerRight ?? "2027";
    this.state.footerLeft = payload.footerLeft ?? "";
    this.state.lockedFont = payload.lockedFont || "DengXian";

    if (this.paperEl) {
      this.paperEl.style.fontFamily = "";
      this.paperEl.classList.remove("page-landscape", "margin-narrow", "margin-wide", "margin-gbt9704", "fluid-mode", "focus-para-mode");
      if (this.state.pageOrientation === "landscape") this.paperEl.classList.add("page-landscape");
      if (this.state.pageMargin === "narrow") this.paperEl.classList.add("margin-narrow");
      else if (this.state.pageMargin === "wide") this.paperEl.classList.add("margin-wide");
      else if (this.state.pageMargin === "gbt9704") this.paperEl.classList.add("margin-gbt9704");
    }
    if (this.editor) {
      this.editor.style.fontFamily = "";
      this.editor.style.fontSize = "";
      this.editor.style.lineHeight = "";
      this.editor.classList.remove("track-changes-active");
    }
    this.setColumns(this.state.pageColumns, { silent: true });
    this.setPageBgColor(payload.pageBgColor || "", { silent: true });

    this.editor.innerHTML = payload.html || "<p></p>";
    this.repairBrokenImages();
    this.editor.classList.toggle("indent-2em", this.state.indent2em);
    document.getElementById("word-btn-indent2em")?.classList.toggle("active", this.state.indent2em);
    document.getElementById("word-btn-cover-skip")?.classList.toggle("active", this.state.coverSkipPageNum);
    document.getElementById("word-btn-auto-number")?.classList.remove("active");
    document.getElementById("word-btn-fluid")?.classList.remove("active");
    document.getElementById("word-btn-focus-para")?.classList.remove("active");
    document.getElementById("md-btn-focus")?.classList.remove("active");
    const tcBtn = document.getElementById("word-btn-track-changes");
    if (tcBtn) { tcBtn.classList.remove("active"); tcBtn.textContent = "修订追踪模式 (关)"; }

    const hl = document.getElementById("word-header-left");
    const hr = document.getElementById("word-header-right");
    const fl = document.getElementById("word-footer-left");
    if (hl) hl.textContent = this.state.headerLeft;
    if (hr) hr.textContent = this.state.headerRight;
    if (fl) fl.textContent = this.state.footerLeft;
    const headerBand = hl?.closest(".word-header-zone");
    if (headerBand) headerBand.style.display = "";
    this.setWatermark(payload.watermark || "");
    this.updatePageFooterNumbering();
    if (this.state.mode !== "wysiwyg") {
      this.mdTextarea.value = htmlToMarkdown(this.editor);
    }
    this.refreshOutlineAndStats();
    this.renderComments();
  },

  extractBlocksForExport() {
    this.ensureEditorSyncedFromSource();
    if (this._largeDocState?.fullText) {
      return this._largeDocState.fullText.replace(/\r\n/g, "\n").split(/\n+/).filter(Boolean).map(t => ({ type: "p", text: t }));
    }
    return extractRichBlocksFromEditor(this.editor);
  },

  getDocxExportOptions(titleOverride = "") {
    const paper = document.getElementById("word-paper");
    const orientation = paper?.classList?.contains("page-landscape") ? "landscape" : "portrait";
    const margin = paper?.classList?.contains("margin-gbt9704")
      ? "gbt9704"
      : (paper?.classList?.contains("margin-narrow")
        ? "narrow"
        : (paper?.classList?.contains("margin-wide") ? "wide" : "normal"));
    const hdrEl = this.editor?.querySelector(".docx-running-header");
    const ftrEl = this.editor?.querySelector(".docx-running-footer");
    const hlDom = (document.getElementById("word-header-left")?.textContent || "").trim();
    const hrDom = (document.getElementById("word-header-right")?.textContent || "").trim();
    const flDom = (document.getElementById("word-footer-left")?.textContent || "").trim();
    const stateHeader = [hlDom || this.state.headerLeft, hrDom || this.state.headerRight].filter(Boolean).join("  ·  ").trim();
    const headerText = (stateHeader || hdrEl?.textContent || "").trim();
    const stateFooter = (flDom || this.state.footerLeft || "").trim();
    const footerText = (stateFooter || ftrEl?.textContent || "").trim();
    return {
      title: titleOverride || this.state.title || "未命名文档",
      defaultFont: this.state.lockedFont || "DengXian",
      pageSetup: {
        paperSize: this.state.pageSize || "A4",
        orientation,
        margin,
        columns: this.state.pageColumns || 1
      },
      pageBgColor: this.state.pageBgColor || "",
      comments: Array.isArray(this.state.comments) ? this.state.comments : [],
      headerText,
      footerText,
      includePageNumberField: this.state.includePageNumberField !== false,
      coverSkipPageNum: !!this.state.coverSkipPageNum
    };
  },

  async saveDocument({ format = "docx", baseName = "", directPath = "", saveAs = false } = {}) {
    this.clearFindHighlights();
    const title = (baseName || this.state.title || "未命名文档").trim();
    if (baseName) this.state.title = title;
    const opts = { directPath, saveAs };

    if (["json", "sql", "yaml", "xml", "conf"].includes(format)) {
      const extMap = { json: ".json", sql: ".sql", yaml: ".yaml", xml: ".xml", conf: ".conf" };
      const mimeMap = {
        json: "application/json;charset=utf-8",
        sql: "application/sql;charset=utf-8",
        yaml: "application/yaml;charset=utf-8",
        xml: "application/xml;charset=utf-8",
        conf: "text/plain;charset=utf-8"
      };
      const ext = (this.state.mode === "json" && format === this.state.structuredKind && this.state.structuredExt)
        ? this.state.structuredExt
        : (extMap[format] || ".txt");
      const content = this.state.mode === "json"
        ? (this.state.sourceDirty ? this.mdTextarea.value : this.state.originalSource)
        : (this.state.jsonSource || this.editor.innerText || "");
      return saveFileSmart(`${title}${ext}`, content, mimeMap[format] || "text/plain;charset=utf-8", opts);
    }
    if (format === "md") {
      const md = this._largeDocState?.fullText ?? (this.state.mode === "wysiwyg" ? htmlToMarkdown(this.editor) : this.mdTextarea.value);
      return saveFileSmart(`${title}.md`, md, "text/markdown;charset=utf-8", opts);
    }
    if (format === "rtf") {
      const blocks = this.extractBlocksForExport();
      return saveFileSmart(`${title}.rtf`, exportRtfFromText(blocks), "application/rtf", opts);
    }
    if (format === "pdf") {
      const lines = this.extractBlocksForExport().flatMap(b => b.richTable ? b.richTable.rows.map(r => r.cells.map(c => c.text).join("  |  ")) : (b.rows ? b.rows.map(r => r.join("  |  ")) : [b.text || ""])).filter(Boolean);
      const docxOpts = this.getDocxExportOptions(title);
      const pdfBytes = buildPdfBinary(
        buildRasterizedTextPages([{ title, textLines: lines }], {
          landscape: docxOpts.pageSetup?.orientation === "landscape",
          watermark: this.state.watermark || ""
        }),
        title
      );
      return saveFileSmart(`${title}.pdf`, pdfBytes, "application/pdf", opts);
    }
    if (format === "txt") {
      const txt = this._largeDocState?.fullText ?? (this.state.mode === "wysiwyg" ? (this.editor.innerText || "") : this.mdTextarea.value);
      return saveFileSmart(`${title}.txt`, txt, "text/plain;charset=utf-8", opts);
    }
    const blocks = await normalizeOoxmlImagesInBlocks(this.extractBlocksForExport());
    const bytes = exportDocxFromBlocks(blocks, this.getDocxExportOptions(title));
    return saveFileSmart(`${title}.docx`, bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", opts);
  },

  async exportDocx() {
    this.clearFindHighlights();
    const blocks = await normalizeOoxmlImagesInBlocks(this.extractBlocksForExport());
    const bytes = exportDocxFromBlocks(blocks, this.getDocxExportOptions(this.state.title));
    triggerDownload(`${this.state.title}.docx`, bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    showToast(`已导出标准 Word 文档 (${this.state.title}.docx)`);
  },

  exportMarkdown() {
    this.clearFindHighlights();
    const md = this._largeDocState?.fullText ?? (this.state.mode === "wysiwyg" ? htmlToMarkdown(this.editor) : this.mdTextarea.value);
    triggerDownload(`${this.state.title}.md`, md, "text/markdown;charset=utf-8");
    showToast(`已导出 Markdown 文档 (${this.state.title}.md)`);
  },

  exportRtf() {
    this.clearFindHighlights();
    const blocks = this.extractBlocksForExport();
    triggerDownload(`${this.state.title}.rtf`, exportRtfFromText(blocks), "application/rtf");
    showToast(`已导出富文本 (${this.state.title}.rtf)`);
  },

  exportPdf() {
    this.clearFindHighlights();
    const lines = this.extractBlocksForExport().flatMap(b => b.richTable ? b.richTable.rows.map(r => r.cells.map(c => c.text).join("  |  ")) : (b.rows ? b.rows.map(r => r.join("  |  ")) : [b.text || ""])).filter(Boolean);
    const docxOpts = this.getDocxExportOptions(this.state.title);
    const pdfBytes = buildPdfBinary(
      buildRasterizedTextPages([{ title: this.state.title, textLines: lines }], {
        landscape: docxOpts.pageSetup?.orientation === "landscape",
        watermark: this.state.watermark || ""
      }),
      this.state.title
    );
    triggerDownload(`${this.state.title}.pdf`, pdfBytes, "application/pdf");
    showToast(`已导出 PDF (${this.state.title}.pdf)`);
  },

  async importFile(file, detected = null) {
    if (this._wysiwygInputTimer) { clearTimeout(this._wysiwygInputTimer); this._wysiwygInputTimer = null; }
    if (this._mdInputTimer) { clearTimeout(this._mdInputTimer); this._mdInputTimer = null; }
    this.undoStack = [];
    this.redoStack = [];
    this._savedRange = null;
    this.hideImgQuickBar();
    this.closeFindBar();
    this.exitBigTextMode();
    const name = file.name.toLowerCase();
    const kind = detected?.kind || "";
    const rawExt = name.includes(".") ? name.slice(name.lastIndexOf(".")) : "";
    const baseTitle = file.name.replace(/\.[^.]+$/, "") || "未命名文档";

    // Million-line text / SQL / log / JSONL streaming fast-path (zero OOM!)
    if (detected?.isLargeText) {
      await this.loadBlobBigText(file, kind || "txt");
      return;
    }

    const extKindMap = {
      ".json": "json", ".jsonc": "json", ".jsonl": "json", ".ndjson": "json", ".geojson": "json",
      ".sql": "sql", ".ddl": "sql", ".dml": "sql", ".psql": "sql", ".mysql": "sql",
      ".yml": "yaml", ".yaml": "yaml",
      ".xml": "xml", ".plist": "xml", ".xhtml": "xml", ".xaml": "xml", ".csproj": "xml", ".pom": "xml", ".svg": "xml",
      ".conf": "conf", ".cfg": "conf", ".ini": "conf", ".toml": "conf", ".env": "conf", ".properties": "conf", ".cnf": "conf"
    };
    const structuredKind = ["json", "sql", "yaml", "xml", "conf"].includes(kind)
      ? kind
      : (extKindMap[rawExt] || (name === ".env" || name.startsWith(".env.") ? "conf" : ""));

    if (structuredKind) {
      const txt = detected?.text ?? await file.text();
      const defaultExt = { json: ".json", sql: ".sql", yaml: ".yaml", xml: ".xml", conf: ".conf" }[structuredKind];
      const exportExt = extKindMap[rawExt] ? rawExt : defaultExt;
      this.importStructuredText(txt, baseTitle, structuredKind, exportExt, detected?.parsedMeta || null);
      return;
    }

    if (this.state.mode !== "wysiwyg") this.setMode("wysiwyg", { silent: true, skipRender: true });
    this._largeDocState = null;
    this.state.autoNumbered = false;
    this.state.indent2em = false;
    this.state.coverSkipPageNum = false;
    this.state.includePageNumberField = false;
    this.state.trackChanges = false;
    this.state.focusParagraph = false;
    this.state.headerLeft = "";
    this.state.headerRight = "";
    this.state.footerLeft = "";
    this.state.comments = [];
    this.setWatermark("");
    this.setPageBgColor("", { silent: true });
    document.getElementById("word-btn-auto-number")?.classList.remove("active");
    document.getElementById("word-btn-indent2em")?.classList.remove("active");
    document.getElementById("word-btn-cover-skip")?.classList.remove("active");
    document.getElementById("word-btn-focus-para")?.classList.remove("active");
    document.getElementById("md-btn-focus")?.classList.remove("active");
    const tcBtn = document.getElementById("word-btn-track-changes");
    if (tcBtn) { tcBtn.classList.remove("active"); tcBtn.textContent = "修订追踪模式 (关)"; }

    const hlEl = document.getElementById("word-header-left");
    const hrEl = document.getElementById("word-header-right");
    const flEl = document.getElementById("word-footer-left");
    if (hlEl) hlEl.textContent = "";
    if (hrEl) hrEl.textContent = "";
    if (flEl) flEl.textContent = "";
    const headerBandEl = hlEl?.closest(".word-header-zone");
    if (headerBandEl) headerBandEl.style.display = "";
    const paperEl = document.getElementById("word-paper");
    if (paperEl) {
      paperEl.style.fontFamily = "";
      paperEl.classList.remove("page-landscape", "margin-narrow", "margin-wide", "margin-gbt9704", "focus-para-mode");
    }
    if (this.editor) {
      this.editor.style.fontFamily = "";
      this.editor.style.fontSize = "";
      this.editor.style.lineHeight = "";
      this.editor.classList.remove("indent-2em", "track-changes-active");
    }
    this.setColumns(1, { silent: true });

    if (detected?.isLegacyCfb || kind === "doc-cfb") {
      const paras = Array.isArray(detected?.cfbParagraphs) ? detected.cfbParagraphs : [];
      if (paras.length > 0) {
        this.editor.innerHTML = `<div class="md-callout md-callout-note"><div class="md-callout-head">旧版 Word 97–2003 (.doc) 兼容导入</div><div class="md-callout-body"><p>已离线提取文档正文内容，点击「另存为 .docx」即可升级为现代标准 Word 格式。</p></div></div>`
          + paras.map(p => `<p>${escapeXml(p)}</p>`).join("");
      } else {
        this.editor.innerHTML = `<div class="md-callout md-callout-warning"><div class="md-callout-head">检测到旧版二进制 Word 97–2003 (.doc) 容器</div><div class="md-callout-body"><p>该文件使用早期加密或专用 OLE2 流封装，建议在原软件中另存为标准 <code>.docx</code> 或 <code>.rtf</code> 后打开以保留 100% 版式。</p></div></div><p></p>`;
      }
      this.state.title = baseTitle;
      this.renderComments();
      this.updatePageFooterNumbering();
      this.refreshOutlineAndStats();
      showToast(`已提取旧版 Word 97–2003 (.doc)：${file.name}`);
      return;
    }

    if (kind === "docx" || name.endsWith(".docx") || name.endsWith(".docm")) {
      const docxRes = await importDocxWithMeta(detected?.buffer ?? await file.arrayBuffer());
      this.editor.innerHTML = docxRes.html;
      if (paperEl && docxRes.pageSetup) {
        this.state.pageSize = docxRes.pageSetup.paperSize || "A4";
        this.state.pageOrientation = docxRes.pageSetup.orientation || "portrait";
        this.state.pageMargin = docxRes.pageSetup.margin || "standard";
        paperEl.classList.toggle("page-landscape", docxRes.pageSetup.orientation === "landscape");
        if (docxRes.pageSetup.margin === "narrow") paperEl.classList.add("margin-narrow");
        else if (docxRes.pageSetup.margin === "wide") paperEl.classList.add("margin-wide");
        else if (docxRes.pageSetup.margin === "gbt9704") paperEl.classList.add("margin-gbt9704");
        if (docxRes.pageSetup.columns > 1) this.setColumns(docxRes.pageSetup.columns, { silent: true });
      }
      if (docxRes.pageBgColor) {
        this.setPageBgColor(docxRes.pageBgColor, { silent: true });
      }
      if (docxRes.coverSkipPageNum) {
        this.state.coverSkipPageNum = true;
        document.getElementById("word-btn-cover-skip")?.classList.add("active");
      }
      this.state.includePageNumberField = !!docxRes.hasPageNumberField;
      if (docxRes.headerText) {
        this.state.headerLeft = docxRes.headerText;
        if (hlEl) hlEl.textContent = docxRes.headerText;
      }
      if (docxRes.footerText) {
        this.state.footerLeft = docxRes.footerText;
        if (flEl) flEl.textContent = docxRes.footerText;
      }
      if (Array.isArray(docxRes.comments) && docxRes.comments.length > 0) {
        this.state.comments = docxRes.comments.map(c => ({ ...c }));
      }
      if (docxRes.defaultFont) {
        this.state.lockedFont = docxRes.defaultFont;
        const cssStack = resolveOfficeFontCss(docxRes.defaultFont);
        if (paperEl) paperEl.style.fontFamily = cssStack;
        if (this.editor) this.editor.style.fontFamily = cssStack;
        const fontSel = document.getElementById("word-font-select");
        if (fontSel) ensureFontOptionInSelect(fontSel, docxRes.defaultFont);
      }
    } else if (kind === "odt" || name.endsWith(".odt")) {
      this.editor.innerHTML = await importOdtBuffer(detected?.buffer ?? await file.arrayBuffer());
    } else if (kind === "rtf" || name.endsWith(".rtf")) {
      this.editor.innerHTML = parseRtfToHtml(detected?.text ?? await file.text());
    } else if (kind === "md" || name.endsWith(".md") || name.endsWith(".markdown")) {
      const md = detected?.text ?? await file.text();
      this.mdTextarea.value = md;
      if (md.length > 250_000) {
        this.renderLargeDocumentChunked("md", md, 120_000);
      } else {
        this.editor.innerHTML = enhanceMarkdownProHtml(markdownToHtml(md), md);
      }
      this.repairBrokenImages();
      this.state.title = baseTitle;
      this.setMode("split-md", { silent: true, skipRender: true });
      this.renderComments();
      this.updatePageFooterNumbering();
      this.refreshOutlineAndStats();
      showToast(`已打开${detected?.label ? `（${detected.label}）` : ""}：${file.name}`);
      return;
    } else if (kind === "html" || name.endsWith(".html") || name.endsWith(".htm")) {
      const raw = detected?.text ?? await file.text();
      this.editor.innerHTML = this.sanitizeImportedRichHtml(raw) || "<p></p>";
    } else {
      const txt = detected?.text ?? await file.text();
      if (txt.length > 250_000) {
        this.renderLargeDocumentChunked("txt", txt, 120_000);
      } else {
        this.editor.innerHTML = txt.split(/\n+/).filter(Boolean).map(p => `<p>${escapeXml(p)}</p>`).join("");
      }
    }
    this.repairBrokenImages();
    this.state.title = baseTitle;
    this.renderComments();
    this.updatePageFooterNumbering();
    if (this.state.mode !== "wysiwyg" && !this._largeDocState) this.mdTextarea.value = htmlToMarkdown(this.editor);
    this.refreshOutlineAndStats();
    showToast(`已打开${detected?.label ? `（${detected.label}）` : ""}：${file.name}${detected?.macroEnabled ? "（含宏文档，另存为将导出纯净 .docx）" : ""}`);
  },

  getSerializableState() {
    if (this.state.mode === "json") {
      // Never dump bloated generated syntax-highlight/tree DOM or duplicate originalSource into localStorage!
      const { originalSource, ...rest } = this.state;
      return { ...rest, html: "" };
    }
    if (this.state.mode === "raw-md" || this.state.mode === "split-md") {
      const mdVal = this.mdTextarea ? this.mdTextarea.value : "";
      if (mdVal.length > 500_000) return { ...this.state, html: "", mdValue: "" };
      const cleanHtml = this.editor ? this.editor.innerHTML.replace(/<mark class="air-find-hit(?:\s+active)?">([\s\S]*?)<\/mark>/gi, "$1") : "";
      return { ...this.state, html: cleanHtml, mdValue: mdVal };
    }
    if (this._largeDocState?.fullText && this._largeDocState.fullText.length > 500_000) {
      // Skip serializing huge DOM into localStorage on autosave (Vault also caps >1.8MB)
      return { ...this.state, html: "" };
    }
    const cleanHtml = this.editor ? this.editor.innerHTML.replace(/<mark class="air-find-hit(?:\s+active)?">([\s\S]*?)<\/mark>/gi, "$1") : "";
    return { ...this.state, html: cleanHtml };
  },

  captureTabState({ preserveLiveFind = false } = {}) {
    if (this._wysiwygInputTimer) {
      clearTimeout(this._wysiwygInputTimer);
      this._wysiwygInputTimer = null;
      this.syncFromWysiwyg();
    }
    if (this._mdInputTimer) {
      clearTimeout(this._mdInputTimer);
      this._mdInputTimer = null;
      if (this.state.mode === "json" && this.mdTextarea) {
        this.state.jsonSource = this.mdTextarea.value;
        this.state.sourceDirty = this.mdTextarea.value !== this.state.originalSource;
      } else {
        this.ensureEditorSyncedFromSource();
      }
    }
    if (!preserveLiveFind) {
      this.clearFindHighlights?.();
    }
    const isStruct = this.state.mode === "json";
    const isBig = !!this._bigText;
    const rawHtml = (isStruct || isBig)
      ? ""
      : (this.editor
        ? (preserveLiveFind
          ? this.editor.innerHTML.replace(/<mark class="air-find-hit(?:\s+active)?">([\s\S]*?)<\/mark>/gi, "$1")
          : this.editor.innerHTML)
        : "");
    return {
      state: {
        ...this.state,
        comments: Array.isArray(this.state.comments) ? this.state.comments.map(c => ({ ...c })) : [],
        painterStyle: this.state.painterStyle ? { ...this.state.painterStyle } : null,
        watermarkStyle: this.state.watermarkStyle ? { ...this.state.watermarkStyle } : null
      },
      html: rawHtml,
      mdValue: this.mdTextarea ? this.mdTextarea.value : "",
      editorFontFamily: this.editor?.style?.fontFamily || "",
      editorFontSize: this.editor?.style?.fontSize || "",
      editorLineHeight: this.editor?.style?.lineHeight || "",
      paperFontFamily: this.paperEl?.style?.fontFamily || "",
      paperLandscape: this.paperEl?.classList?.contains("page-landscape") || false,
      paperMarginNarrow: this.paperEl?.classList?.contains("margin-narrow") || false,
      paperMarginWide: this.paperEl?.classList?.contains("margin-wide") || false,
      paperMarginGbt: this.paperEl?.classList?.contains("margin-gbt9704") || false,
      undoStack: Array.isArray(this.undoStack) ? [...this.undoStack] : [],
      redoStack: Array.isArray(this.redoStack) ? [...this.redoStack] : [],
      _largeDocState: this._largeDocState || null,
      _bigText: this._bigText ? { ...this._bigText } : null,
      _bigTextPageCache: this._bigText ? new Map(this._bigTextPageCache) : null,
      scrollTop: this.paperEl?.parentElement?.scrollTop || 0,
      mdScrollTop: this.mdTextarea?.scrollTop || 0
    };
  },

  restoreTabState(snap) {
    if (!snap || !snap.state) return;
    if (this._wysiwygInputTimer) { clearTimeout(this._wysiwygInputTimer); this._wysiwygInputTimer = null; }
    if (this._mdInputTimer) { clearTimeout(this._mdInputTimer); this._mdInputTimer = null; }
    this.hideImgQuickBar();
    this._savedRange = null;
    this.closeFindBar?.();
    if (this.state.structuredFullscreen) this.toggleStructuredFullscreen(false);
    this.exitBigTextMode();
    this._parsedCache = null;
    this._lastStructuredSig = "";
    this._largeDocState = snap._largeDocState || null;
    this.undoStack = Array.isArray(snap.undoStack) ? [...snap.undoStack] : [];
    this.redoStack = Array.isArray(snap.redoStack) ? [...snap.redoStack] : [];

    // Reset JSON query bar so previous tab's query never leaks
    const qInp = document.getElementById("json-query-input");
    if (qInp) qInp.value = "";
    this.runJsonPathQuery("");

    this.state = {
      ...this.state,
      ...snap.state,
      footerLeft: snap.state.footerLeft ?? "",
      comments: Array.isArray(snap.state.comments) ? snap.state.comments.map(c => ({ ...c })) : [],
      painterStyle: snap.state.painterStyle ? { ...snap.state.painterStyle } : null,
      watermarkStyle: snap.state.watermarkStyle ? { ...snap.state.watermarkStyle } : { color: "#64748b", opacity: 0.08, angle: -28, fontSize: 28 },
      structuredFullscreen: false
    };

    if (this.paperEl) {
      this.paperEl.style.fontFamily = snap.paperFontFamily || "";
      this.paperEl.classList.toggle("page-landscape", !!snap.paperLandscape);
      this.paperEl.classList.toggle("margin-narrow", !!snap.paperMarginNarrow);
      this.paperEl.classList.toggle("margin-wide", !!snap.paperMarginWide);
      this.paperEl.classList.toggle("margin-gbt9704", !!snap.paperMarginGbt);
      this.paperEl.classList.toggle("fluid-mode", !!this.state.fluidLayout);
      this.paperEl.classList.toggle("focus-para-mode", !!this.state.focusParagraph);
    }
    if (this.editor) {
      this.editor.style.fontFamily = snap.editorFontFamily || "";
      this.editor.style.fontSize = snap.editorFontSize || "";
      this.editor.style.lineHeight = snap.editorLineHeight || "";
      this.editor.classList.toggle("indent-2em", !!this.state.indent2em);
      this.editor.classList.toggle("show-pilcrow", !!this.state.showPilcrow);
      this.editor.classList.toggle("track-changes-active", !!this.state.trackChanges);
    }
    const lhSel = document.getElementById("word-lineheight-select");
    if (lhSel && (snap.editorLineHeight || "1.5")) {
      const lhVal = snap.editorLineHeight || "1.5";
      if ([...lhSel.options].some(o => o.value === lhVal)) lhSel.value = lhVal;
    }
    this.setColumns(this.state.pageColumns || 1, { silent: true });
    this.setPageBgColor(this.state.pageBgColor || "", { silent: true });

    const fontSel = document.getElementById("word-font-select");
    if (fontSel && this.state.lockedFont) {
      ensureFontOptionInSelect(fontSel, this.state.lockedFont);
    }
    document.getElementById("word-btn-fluid")?.classList.toggle("active", !!this.state.fluidLayout);
    document.getElementById("word-btn-indent2em")?.classList.toggle("active", !!this.state.indent2em);
    document.getElementById("word-btn-cover-skip")?.classList.toggle("active", !!this.state.coverSkipPageNum);
    document.getElementById("word-btn-auto-number")?.classList.toggle("active", !!this.state.autoNumbered);
    document.getElementById("word-btn-pilcrow")?.classList.toggle("active", !!this.state.showPilcrow);
    document.getElementById("word-btn-ruler")?.classList.toggle("active", !!this.state.showRuler);
    document.getElementById("word-btn-focus-para")?.classList.toggle("active", !!this.state.focusParagraph);
    document.getElementById("md-btn-focus")?.classList.toggle("active", !!this.state.focusParagraph);
    const syncBtn = document.getElementById("md-btn-sync-scroll");
    if (syncBtn) {
      syncBtn.classList.toggle("active", !!this.state.mdSyncScroll);
      syncBtn.textContent = this.state.mdSyncScroll ? "✓ 双向同步滚动 (开)" : "双向同步滚动 (关)";
    }
    const tcBtn = document.getElementById("word-btn-track-changes");
    if (tcBtn) {
      tcBtn.classList.toggle("active", !!this.state.trackChanges);
      tcBtn.textContent = this.state.trackChanges ? "修订追踪模式 (开 ●)" : "修订追踪模式 (关)";
    }
    if (this.rulerEl) {
      this.rulerEl.style.display = this.state.showRuler ? "flex" : "none";
      if (this.state.showRuler) this.renderRuler();
    }
    const hl = document.getElementById("word-header-left");
    const hr = document.getElementById("word-header-right");
    const fl = document.getElementById("word-footer-left");
    if (hl) hl.textContent = this.state.headerLeft || "";
    if (hr) hr.textContent = this.state.headerRight || "";
    if (fl) fl.textContent = this.state.footerLeft || "";
    const headerBand = hl?.closest(".word-header-zone");
    if (headerBand) headerBand.style.display = "";
    this.setWatermark(this.state.watermark || "", this.state.watermarkStyle);
    this.updatePageFooterNumbering();
    this.renderComments();

    if (snap._bigText) {
      this.state.mode = "wysiwyg";
      this.setMode("wysiwyg", { silent: true, skipRender: true });
      this._bigText = { ...snap._bigText };
      this._bigTextPageCache = new Map(snap._bigTextPageCache || []);
      document.getElementById("studio-word")?.classList.add("structured-active");
      this.editor?.setAttribute("contenteditable", "false");
      this.fetchAndRenderBigTextPage();
    } else if (this.state.mode === "json") {
      this.state.mode = "wysiwyg"; // ensure setMode transitions cleanly into json UI
      this.setMode("json", { silent: true, allowEmpty: true, skipRender: true });
      const src = snap.mdValue ?? this.state.jsonSource ?? "";
      if (this.mdTextarea) this.mdTextarea.value = src;
      this.state.jsonSource = src;
      this.renderStructuredPreview(src, { applyToTextarea: false });
      this.updateStructuredDirtyIndicators?.();
    } else {
      const targetMode = this.state.mode || "wysiwyg";
      this.state.mode = "wysiwyg";
      if ((targetMode === "split-md" || targetMode === "raw-md") && this.mdTextarea) {
        const mdSrc = (snap.mdValue !== undefined && snap.mdValue !== "")
          ? snap.mdValue
          : (snap.state?.mdValue || htmlToMarkdown(snap.html || ""));
        this.mdTextarea.value = mdSrc;
        if (this.editor) {
          this.editor.innerHTML = snap.html || enhanceMarkdownProHtml(markdownToHtml(mdSrc), mdSrc);
          this.repairBrokenImages();
        }
        this.setMode(targetMode, { silent: true, skipRender: true });
      } else {
        if (this.editor) {
          this.editor.innerHTML = snap.html || "<p></p>";
          this.repairBrokenImages();
        }
        this.setMode(targetMode, { silent: true, skipRender: true });
      }
      this.refreshOutlineAndStats();
    }

    requestAnimationFrame(() => {
      if (this.paperEl?.parentElement) this.paperEl.parentElement.scrollTop = snap.scrollTop || 0;
      if (this.mdTextarea) this.mdTextarea.scrollTop = snap.mdScrollTop || 0;
    });
  },

  /* ---------- Word v1.9.0 Full Core Capabilities ---------- */
  _getActiveBlockElement() {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !this.editor) return null;
    let node = sel.anchorNode;
    if (!node || !this.editor.contains(node)) return null;
    let el = node.nodeType === 1 ? node : node.parentElement;
    while (el && el !== this.editor) {
      if (/^(P|H1|H2|H3|H4|H5|H6|BLOCKQUOTE|LI|DIV|TD|TH)$/.test(el.tagName)) return el;
      el = el.parentElement;
    }
    return this.editor.querySelector("p, h1, h2, h3, div") || null;
  },

  syncToolbarToCursor() {
    if (!this.editor || this.state.mode === "json" || this._bigText) return;
    const sel = window.getSelection();
    if (!sel || !sel.anchorNode || !this.editor.contains(sel.anchorNode)) return;
    const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
    if (!el) return;
    const cs = window.getComputedStyle(el);

    const fontSel = document.getElementById("word-font-select");
    if (fontSel && document.activeElement !== fontSel) {
      const primary = extractPrimaryFontName(el.style?.fontFamily || cs.fontFamily || this.state.lockedFont || "DengXian");
      ensureFontOptionInSelect(fontSel, primary);
    }

    const sizeSel = document.getElementById("word-fontsize-select");
    if (sizeSel && document.activeElement !== sizeSel) {
      const px = parseFloat(cs.fontSize || "14");
      const pt = Math.round((px * 0.75) * 2) / 2; // round to nearest 0.5pt
      const ptVal = `${pt}pt`;
      if ([...sizeSel.options].some(o => o.value === ptVal)) {
        sizeSel.value = ptVal;
      } else {
        let bestOpt = null, bestDiff = Infinity;
        for (const o of sizeSel.options) {
          const ov = parseFloat(o.value);
          if (Number.isFinite(ov) && Math.abs(ov - pt) < bestDiff) {
            bestDiff = Math.abs(ov - pt);
            bestOpt = o;
          }
        }
        if (bestOpt && bestDiff <= 0.6) sizeSel.value = bestOpt.value;
      }
    }

    const blockSel = document.getElementById("word-block-select");
    const blk = this._getActiveBlockElement();
    if (blockSel && blk && document.activeElement !== blockSel) {
      const tag = blk.tagName.toLowerCase();
      if ([...blockSel.options].some(o => o.value === tag)) blockSel.value = tag;
      else blockSel.value = "p";
    }

    const safeState = (cmd) => { try { return document.queryCommandState(cmd); } catch { return false; } };
    document.getElementById("word-cmd-bold")?.classList.toggle("active", safeState("bold") || parseInt(cs.fontWeight, 10) >= 600);
    document.getElementById("word-cmd-italic")?.classList.toggle("active", safeState("italic") || cs.fontStyle === "italic");
    document.getElementById("word-cmd-underline")?.classList.toggle("active", safeState("underline") || cs.textDecorationLine.includes("underline"));
    document.getElementById("word-cmd-strike")?.classList.toggle("active", safeState("strikeThrough") || cs.textDecorationLine.includes("line-through"));
    document.getElementById("word-cmd-sup")?.classList.toggle("active", safeState("superscript"));
    document.getElementById("word-cmd-sub")?.classList.toggle("active", safeState("subscript"));

    const ta = cs.textAlign || "left";
    document.getElementById("word-align-left")?.classList.toggle("active", ta === "left" || ta === "start");
    document.getElementById("word-align-center")?.classList.toggle("active", ta === "center");
    document.getElementById("word-align-right")?.classList.toggle("active", ta === "right" || ta === "end");
    document.getElementById("word-align-full")?.classList.toggle("active", ta === "justify");
  },

  stepSelectionFontSize(delta) {
    const scale = [8, 9, 10, 10.5, 11, 12, 14, 15, 16, 18, 20, 22, 24, 26, 28, 36, 42, 48, 72];
    const sel = window.getSelection();
    const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && this.editor.contains(sel.getRangeAt(0).commonAncestorContainer);
    const refEl = hasSelection
      ? (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement)
      : this.editor;
    const curPx = parseFloat(window.getComputedStyle(refEl).fontSize || "14");
    const curPt = curPx * 0.75;
    let idx = scale.findIndex(v => v >= curPt - 0.3);
    if (idx < 0) idx = scale.length - 1;
    const nextIdx = Math.max(0, Math.min(scale.length - 1, idx + delta));
    const nextPt = `${scale[nextIdx]}pt`;
    if (hasSelection) this.applyInlineStyle("fontSize", nextPt);
    else this.editor.style.fontSize = nextPt;
    const sizeSel = document.getElementById("word-fontsize-select");
    if (sizeSel && [...sizeSel.options].some(o => o.value === nextPt)) sizeSel.value = nextPt;
    this.syncFromWysiwyg();
    showToast(`字号已调整为 ${nextPt}`);
  },

  applyStylePreset(preset) {
    this.editor.focus();
    const blk = this._getActiveBlockElement();
    if (preset === "body") {
      document.execCommand("formatBlock", false, "P");
      const target = this._getActiveBlockElement();
      if (target) {
        target.style.fontFamily = resolveOfficeFontCss("DengXian");
        target.style.fontSize = "10.5pt";
        target.style.lineHeight = "1.5";
        target.style.color = "";
        target.style.textAlign = "left";
      }
      showToast("已应用「标准正文」样式");
    } else if (preset === "h1" || preset === "h2" || preset === "h3") {
      document.execCommand("formatBlock", false, preset.toUpperCase());
      showToast(`已应用「标题 ${preset.slice(1)}」样式`);
    } else if (preset === "subtitle") {
      document.execCommand("formatBlock", false, "P");
      const target = this._getActiveBlockElement();
      if (target) {
        target.style.fontSize = "14pt";
        target.style.color = "#475569";
        target.style.letterSpacing = "0.6px";
        target.style.marginBottom = "14pt";
      }
      showToast("已应用「优雅副标题」样式");
    } else if (preset === "quote") {
      document.execCommand("formatBlock", false, "BLOCKQUOTE");
      showToast("已应用「现代引文块」样式");
    } else if (preset === "callout") {
      const selTxt = window.getSelection()?.toString().trim() || "核心要点：在此输入需要重点强调的结论、风险提示或行动摘要。";
      this.insertHtmlAtEndOrSelection(`<div class="word-callout-box" style="padding:12px 16px;border-left:4px solid var(--mod-word);background:var(--bg-subtle);border-radius:0 8px 8px 0;margin:12px 0;">${escapeXml(selTxt)}</div><p></p>`);
      showToast("已插入重点提示卡片");
    } else if (preset === "gbt9704-title") {
      const txt = window.getSelection()?.toString().trim() || (blk?.textContent?.trim()) || "关于全面推进数字化办公提质增效的通知";
      const html = `<h1 style="text-align:center;color:#c81e1e;font-family:${resolveOfficeFontCss("方正小标宋简体")};font-size:22pt;font-weight:700;line-height:1.4;margin-bottom:10pt;">${escapeXml(txt)}</h1><hr style="border:none;border-top:2px solid #c81e1e;margin:6px 0 18px;"/><p></p>`;
      this.insertHtmlAtEndOrSelection(html);
      showToast("已插入「国标红头公文标题」(方正小标宋 22pt + 红线)");
    } else if (preset === "gbt9704-body") {
      this.state.lockedFont = "仿宋_GB2312";
      this.state.pageMargin = "gbt9704";
      this.state.indent2em = true;
      const fsCss = resolveOfficeFontCss("仿宋_GB2312");
      this.paperEl.style.fontFamily = fsCss;
      this.editor.style.fontFamily = fsCss;
      this.editor.style.fontSize = "16pt";
      this.editor.style.lineHeight = "28pt";
      this.editor.classList.add("indent-2em");
      this.paperEl.classList.remove("margin-narrow", "margin-wide");
      this.paperEl.classList.add("margin-gbt9704");
      const fontSel = document.getElementById("word-font-select");
      if (fontSel) ensureFontOptionInSelect(fontSel, "仿宋_GB2312");
      const szSel = document.getElementById("word-fontsize-select");
      if (szSel && [...szSel.options].some(o => o.value === "16pt")) szSel.value = "16pt";
      const lhSel = document.getElementById("word-lineheight-select");
      if (lhSel) lhSel.value = "28pt";
      showToast("已一键套用 GB/T 9704 国标公文排版（仿宋三号 16pt · 固定行距 28pt · 国标页边距）");
    }
    this.syncFromWysiwyg();
    this.syncToolbarToCursor();
  },

  adjustParagraphIndent(delta) {
    this.editor.focus();
    const sel = window.getSelection();
    const anchorEl = sel?.anchorNode ? (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement) : null;
    if (anchorEl?.closest?.("li")) {
      document.execCommand(delta > 0 ? "indent" : "outdent", false, null);
      this.syncFromWysiwyg();
      return;
    }
    const blk = this._getActiveBlockElement();
    if (!blk) return;
    const curPx = parseFloat(blk.style.marginLeft || "0") || 0;
    const nextPx = Math.max(0, Math.min(240, curPx + delta * 28));
    blk.style.marginLeft = nextPx > 0 ? `${nextPx}px` : "";
    this.syncFromWysiwyg();
    showToast(delta > 0 ? "已增加段落左缩进" : "已减少段落左缩进");
  },

  setColumns(n, { silent = false } = {}) {
    const cols = Math.max(1, Math.min(3, Number(n) || 1));
    this.state.pageColumns = cols;
    if (this.editor) {
      this.editor.classList.toggle("word-columns-2", cols === 2);
      this.editor.classList.toggle("word-columns-3", cols === 3);
    }
    const colSel = document.getElementById("word-columns-select");
    if (colSel) colSel.value = String(cols);
    if (!silent) {
      showToast(cols === 1 ? "已切换为单栏排版" : `已切换为 ${cols} 栏排版（支持 DOCX 导出）`);
      this.notifyChanged();
    }
  },

  setPageBgColor(color, { silent = false } = {}) {
    this.state.pageBgColor = color || "";
    if (this.paperEl) {
      this.paperEl.style.background = color || "";
    }
    const inp = document.getElementById("word-page-bg-color");
    if (inp) inp.value = color || "#ffffff";
    if (!silent) this.notifyChanged();
  },

  toggleRuler() {
    this.state.showRuler = !this.state.showRuler;
    document.getElementById("word-btn-ruler")?.classList.toggle("active", this.state.showRuler);
    if (this.rulerEl) {
      this.rulerEl.style.display = this.state.showRuler ? "flex" : "none";
      if (this.state.showRuler) this.renderRuler();
    }
    showToast(this.state.showRuler ? "已显示厘米排版标尺" : "已隐藏排版标尺");
  },

  renderRuler() {
    if (!this.rulerEl) return;
    const isLand = this.paperEl?.classList?.contains("page-landscape");
    const totalCm = isLand ? 29 : 21;
    let ticks = "";
    for (let cm = 0; cm <= totalCm; cm++) {
      ticks += `<div class="ruler-cm"><span>${cm > 0 && cm < totalCm ? cm : ""}</span></div>`;
    }
    this.rulerEl.innerHTML = `<div class="ruler-track">${ticks}</div>`;
  },

  togglePilcrow() {
    this.state.showPilcrow = !this.state.showPilcrow;
    this.editor?.classList.toggle("show-pilcrow", this.state.showPilcrow);
    document.getElementById("word-btn-pilcrow")?.classList.toggle("active", this.state.showPilcrow);
    showToast(this.state.showPilcrow ? "已显示段落格式标记 (¶)" : "已隐藏格式标记");
  },

  openParagraphSetupModal() {
    this.saveEditorSelection();
    const blk = this._getActiveBlockElement() || this.editor.querySelector("p");
    const cs = blk ? window.getComputedStyle(blk) : null;
    const curAlign = blk?.style?.textAlign || cs?.textAlign || "left";
    const curBefore = Math.round((parseFloat(blk?.style?.marginTop || "0") || 0) * 0.75);
    const curAfter = Math.round((parseFloat(blk?.style?.marginBottom || "10") || 0) * 0.75);
    const curLeft = Math.round((parseFloat(blk?.style?.marginLeft || "0") || 0) * 0.75);
    const curIndent = blk?.style?.textIndent || "0";
    const curLh = blk?.style?.lineHeight || this.editor?.style?.lineHeight || "1.5";
    const curLs = parseFloat(blk?.style?.letterSpacing || "0") || 0;

    openModal({
      title: "段落详细设置（对齐 / 缩进 / 段距 / 边框底纹）",
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field">
            <label>对齐方式</label>
            <select class="dialog-input" id="para-align">
              <option value="left" ${curAlign === "left" || curAlign === "start" ? "selected" : ""}>左对齐</option>
              <option value="center" ${curAlign === "center" ? "selected" : ""}>居中对齐</option>
              <option value="right" ${curAlign === "right" ? "selected" : ""}>右对齐</option>
              <option value="justify" ${curAlign === "justify" ? "selected" : ""}>两端对齐</option>
            </select>
          </div>
          <div class="dialog-field">
            <label>首行 / 悬挂缩进</label>
            <select class="dialog-input" id="para-special-indent">
              <option value="none" ${curIndent === "0" || !curIndent ? "selected" : ""}>无特殊缩进</option>
              <option value="first2em" ${curIndent === "2em" ? "selected" : ""}>首行缩进 2 字符</option>
              <option value="hanging" ${curIndent.startsWith("-") ? "selected" : ""}>悬挂缩进 2 字符</option>
            </select>
          </div>
        </div>
        <div class="dialog-row">
          <div class="dialog-field"><label>段前间距 (pt)</label><input type="number" class="dialog-input" id="para-before" min="0" max="120" value="${curBefore}" /></div>
          <div class="dialog-field"><label>段后间距 (pt)</label><input type="number" class="dialog-input" id="para-after" min="0" max="120" value="${curAfter}" /></div>
          <div class="dialog-field"><label>左缩进 (pt)</label><input type="number" class="dialog-input" id="para-left" min="0" max="200" value="${curLeft}" /></div>
        </div>
        <div class="dialog-row">
          <div class="dialog-field">
            <label>行距</label>
            <select class="dialog-input" id="para-lh">
              <option value="1.0" ${curLh === "1.0" ? "selected" : ""}>单倍 (1.0x)</option>
              <option value="1.15" ${curLh === "1.15" ? "selected" : ""}>Office 默认 (1.15x)</option>
              <option value="1.5" ${curLh === "1.5" ? "selected" : ""}>1.5 倍行距</option>
              <option value="2.0" ${curLh === "2.0" ? "selected" : ""}>2.0 倍行距</option>
              <option value="28pt" ${curLh === "28pt" ? "selected" : ""}>固定值 28 磅 (公文)</option>
            </select>
          </div>
          <div class="dialog-field"><label>字间距 (px)</label><input type="number" class="dialog-input" id="para-ls" min="-2" max="20" step="0.5" value="${curLs}" /></div>
          <div class="dialog-field">
            <label>段落边框</label>
            <select class="dialog-input" id="para-border">
              <option value="none">无边框</option>
              <option value="bottom">底部横线</option>
              <option value="left">左侧强调竖线</option>
              <option value="box">四周方框</option>
            </select>
          </div>
        </div>
      `,
      confirmText: "应用到当前段落",
      onConfirm: (body) => {
        if (!blk) return;
        this.pushUndoSnapshot();
        blk.style.textAlign = body.querySelector("#para-align").value;
        blk.style.marginTop = `${Number(body.querySelector("#para-before").value || 0)}pt`;
        blk.style.marginBottom = `${Number(body.querySelector("#para-after").value || 0)}pt`;
        const leftPt = Number(body.querySelector("#para-left").value || 0);
        blk.style.marginLeft = leftPt > 0 ? `${leftPt}pt` : "";
        const sp = body.querySelector("#para-special-indent").value;
        if (sp === "first2em") {
          blk.style.textIndent = "2em";
          blk.style.paddingLeft = "";
        } else if (sp === "hanging") {
          blk.style.paddingLeft = "2em";
          blk.style.textIndent = "-2em";
        } else {
          blk.style.textIndent = "";
          blk.style.paddingLeft = "";
        }
        blk.style.lineHeight = body.querySelector("#para-lh").value;
        const ls = Number(body.querySelector("#para-ls").value || 0);
        blk.style.letterSpacing = ls !== 0 ? `${ls}px` : "";
        const bdr = body.querySelector("#para-border").value;
        blk.style.border = "";
        blk.style.borderBottom = "";
        blk.style.borderLeft = "";
        if (bdr === "bottom") blk.style.borderBottom = "1.5px solid #334155";
        else if (bdr === "left") { blk.style.borderLeft = "3px solid var(--mod-word)"; blk.style.paddingLeft = "12px"; }
        else if (bdr === "box") { blk.style.border = "1px solid #94a3b8"; blk.style.padding = "8px 12px"; }
        this.restoreEditorSelection();
        this.syncFromWysiwyg();
        showToast("已更新当前段落排版属性（支持 DOCX 导出）");
      }
    });
  },

  openCustomTableModal() {
    this.saveEditorSelection();
    openModal({
      title: "插入自定义行列表格",
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field"><label>行数 (含表头)</label><input type="number" class="dialog-input" id="ctbl-rows" min="1" max="20" value="4" /></div>
          <div class="dialog-field"><label>列数</label><input type="number" class="dialog-input" id="ctbl-cols" min="1" max="10" value="4" /></div>
        </div>
        <div class="dialog-field">
          <label>表格视觉风格</label>
          <select class="dialog-input" id="ctbl-style">
            <option value="zebra-table">斑马纹现代商业表</option>
            <option value="three-line-table">国标学术三线表</option>
            <option value="executive-table">深蓝高管报告表</option>
            <option value="borderless-table">极简无框排列表</option>
          </select>
        </div>
      `,
      confirmText: "插入表格",
      onConfirm: (body) => {
        const rows = Math.max(1, Math.min(20, Number(body.querySelector("#ctbl-rows").value) || 4));
        const cols = Math.max(1, Math.min(10, Number(body.querySelector("#ctbl-cols").value) || 4));
        const cls = body.querySelector("#ctbl-style").value || "zebra-table";
        const ths = Array.from({ length: cols }, (_, c) => `<th>列标题 ${c + 1}</th>`).join("");
        const trs = Array.from({ length: Math.max(1, rows - 1) }, (_, r) =>
          `<tr>${Array.from({ length: cols }, (_, c) => `<td>单元格 ${r + 1}-${c + 1}</td>`).join("")}</tr>`
        ).join("");
        this.restoreEditorSelection();
        this.insertHtmlAtEndOrSelection(`<table class="${cls}"><thead><tr>${ths}</tr></thead><tbody>${trs}</tbody></table><p></p>`);
        const tables = this.editor.querySelectorAll("table");
        this.activeTableEl = tables[tables.length - 1] || null;
        this.activeCellEl = this.activeTableEl?.querySelector("td, th") || null;
        if (this.activeTableEl) this.tableBarEl?.classList.add("open");
        showToast(`已插入 ${rows} 行 × ${cols} 列精美表格`);
      }
    });
  },

  openCustomWatermarkModal() {
    const st = this.state.watermarkStyle || { color: "#64748b", opacity: 0.08, angle: -28, fontSize: 28 };
    openModal({
      title: "自定义防伪水印",
      bodyHtml: `
        <div class="dialog-field"><label>水印文字（留空将移除水印）</label><input type="text" class="dialog-input" id="wm-text" value="${escapeXml(this.state.watermark || "AIROFFICE · 内部机密")}" /></div>
        <div class="dialog-row">
          <div class="dialog-field"><label>文字颜色</label><input type="color" class="dialog-input" id="wm-color" value="${escapeXml(st.color || "#64748b")}" style="height:36px;padding:2px;" /></div>
          <div class="dialog-field"><label>不透明度 (0.04–0.30)</label><input type="number" class="dialog-input" id="wm-opacity" min="0.03" max="0.35" step="0.02" value="${st.opacity ?? 0.08}" /></div>
        </div>
        <div class="dialog-row">
          <div class="dialog-field"><label>旋转角度 (°)</label><input type="number" class="dialog-input" id="wm-angle" min="-60" max="60" value="${st.angle ?? -28}" /></div>
          <div class="dialog-field"><label>字号 (px)</label><input type="number" class="dialog-input" id="wm-size" min="16" max="64" value="${st.fontSize || 28}" /></div>
        </div>
      `,
      confirmText: "应用水印",
      onConfirm: (body) => {
        const txt = (body.querySelector("#wm-text")?.value || "").trim();
        this.setWatermark(txt, {
          color: body.querySelector("#wm-color").value || "#64748b",
          opacity: Math.max(0.03, Math.min(0.35, Number(body.querySelector("#wm-opacity").value) || 0.08)),
          angle: Number(body.querySelector("#wm-angle").value) || -28,
          fontSize: Math.max(16, Math.min(64, Number(body.querySelector("#wm-size").value) || 28))
        });
        showToast(txt ? `已应用自定义水印「${txt}」` : "已移除文档水印");
      }
    });
  },

  insertFootnote() {
    this.saveEditorSelection();
    openModal({
      title: "插入自动编号脚注",
      bodyHtml: `<div class="dialog-field"><label>脚注注释内容（自动编号并支持 DOCX 导出）</label><textarea class="dialog-input" id="fn-text-inp" rows="3" placeholder="输入引文来源、术语说明或数据注脚..."></textarea></div>`,
      confirmText: "插入脚注",
      onMount: (body) => setTimeout(() => body.querySelector("#fn-text-inp")?.focus(), 20),
      onConfirm: (body) => {
        const noteText = (body.querySelector("#fn-text-inp")?.value || "").trim();
        if (!noteText) return false;
        this.restoreEditorSelection();
        const existingCount = this.editor.querySelectorAll(".word-fn-ref").length;
        const id = existingCount + 1;
        this.insertHtmlAtEndOrSelection(`<sup class="word-fn-ref" data-fn-id="${id}"><a href="#word-fn-${id}" title="${escapeXml(noteText)}">[${id}]</a></sup>`);
        let fnSec = this.editor.querySelector("section.word-footnotes");
        if (!fnSec) {
          fnSec = document.createElement("section");
          fnSec.className = "word-footnotes";
          fnSec.innerHTML = `<hr class="word-fn-sep"/><ol class="word-fn-list"></ol>`;
          this.editor.appendChild(fnSec);
        }
        const ol = fnSec.querySelector("ol.word-fn-list") || fnSec;
        const li = document.createElement("li");
        li.id = `word-fn-${id}`;
        li.setAttribute("data-fn-id", String(id));
        li.textContent = noteText;
        ol.appendChild(li);
        this.renumberFootnotes();
        this.syncFromWysiwyg();
        showToast(`已插入脚注 [${id}]（点击角标可直接跳转文末注脚）`);
      }
    });
  },

  renumberFootnotes() {
    if (!this.editor) return;
    const refs = Array.from(this.editor.querySelectorAll(".word-fn-ref"));
    refs.forEach((ref, i) => {
      const n = i + 1;
      const oldId = ref.getAttribute("data-fn-id");
      ref.setAttribute("data-fn-id", String(n));
      const a = ref.querySelector("a");
      if (a) { a.setAttribute("href", `#word-fn-${n}`); a.textContent = `[${n}]`; }
      if (oldId && oldId !== String(n)) {
        const li = this.editor.querySelector(`#word-fn-${oldId}`);
        if (li) { li.id = `word-fn-${n}`; li.setAttribute("data-fn-id", String(n)); }
      }
    });
  },

  insertBookmark() {
    this.saveEditorSelection();
    openModal({
      title: "插入文档书签锚点",
      bodyHtml: `<div class="dialog-field"><label>书签名称</label><input type="text" class="dialog-input" id="bm-name-inp" placeholder="如：关键结论、财务附录" /></div>`,
      confirmText: "插入书签",
      onMount: (body) => setTimeout(() => body.querySelector("#bm-name-inp")?.focus(), 20),
      onConfirm: (body) => {
        const name = (body.querySelector("#bm-name-inp")?.value || "").trim();
        if (!name) return false;
        this.restoreEditorSelection();
        const safeId = `bm-${name.replace(/[^\w\u4e00-\u9fa5-]/g, "_")}`;
        this.insertHtmlAtEndOrSelection(`<span class="word-bookmark" id="${escapeXml(safeId)}" data-bookmark="${escapeXml(name)}" title="书签：${escapeXml(name)}">🔖${escapeXml(name)}</span> `);
        this.syncFromWysiwyg();
        showToast(`已插入书签「${name}」`);
      }
    });
  },

  openSymbolModal() {
    this.saveEditorSelection();
    const groups = [
      { name: "常用标点与序号", chars: ["①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧", "⑨", "⑩", "「", "」", "『", "』", "【", "】", "§", "※", "℃", "‰", "—", "…", "•", "·"] },
      { name: "数学与公式符号", chars: ["±", "×", "÷", "≠", "≈", "≤", "≥", "∞", "∑", "∏", "√", "∫", "∂", "∆", "π", "α", "β", "γ", "δ", "λ", "μ", "σ", "ω", "∈", "∉", "⊂", "∪", "∩", "∀", "∃"] },
      { name: "箭头与标记", chars: ["→", "←", "↑", "↓", "↔", "⇒", "⇐", "⇔", "✓", "✗", "★", "☆", "●", "○", "■", "□", "▲", "△", "◆", "◇"] },
      { name: "商业与货币", chars: ["¥", "€", "£", "$", "©", "®", "™", "№", "℗", "℠"] }
    ];
    openModal({
      title: "插入特殊符号与数学公式",
      bodyHtml: groups.map(g => `
        <div style="margin-bottom:10px;">
          <div style="font-size:11.5px;font-weight:600;color:var(--ink-tertiary);margin-bottom:6px;">${escapeXml(g.name)}</div>
          <div style="display:flex;flex-wrap:wrap;gap:5px;">
            ${g.chars.map(ch => `<button type="button" class="btn btn-sm sym-pick-btn" data-sym="${escapeXml(ch)}" style="min-width:32px;height:30px;padding:0;font-size:14px;">${escapeXml(ch)}</button>`).join("")}
          </div>
        </div>
      `).join(""),
      hideFooter: true,
      onMount: (body, close) => {
        body.querySelectorAll(".sym-pick-btn").forEach(btn => {
          btn.onclick = () => {
            const sym = btn.getAttribute("data-sym");
            this.restoreEditorSelection();
            this.insertHtmlAtEndOrSelection(escapeXml(sym));
            close();
            showToast(`已插入符号 ${sym}`);
          };
        });
      }
    });
  },

  insertTextBox() {
    this.insertHtmlAtEndOrSelection(`<div class="word-textbox" style="border:1.5px solid var(--border-strong);border-radius:8px;padding:12px 16px;margin:12px 0;background:var(--bg-subtle);"><p style="margin:0;font-weight:600;">文本框标题</p><p style="margin:6px 0 0;">在此输入独立文本框正文内容，可自由编辑样式与字体。</p></div><p></p>`);
    showToast("已插入独立文本框");
  },

  toggleTrackChanges() {
    this.state.trackChanges = !this.state.trackChanges;
    const btn = document.getElementById("word-btn-track-changes");
    if (btn) {
      btn.classList.toggle("active", this.state.trackChanges);
      btn.textContent = this.state.trackChanges ? "修订追踪模式 (开 ●)" : "修订追踪模式 (关)";
    }
    this.editor?.classList.toggle("track-changes-active", this.state.trackChanges);
    showToast(this.state.trackChanges
      ? "已开启「修订追踪模式」：新增标红下划线、删除标删除线（支持 DOCX 双向修订）"
      : "已关闭修订追踪模式");
    this.notifyChanged();
  },

  acceptAllRevisions() {
    if (!this.editor) return;
    const revs = this.editor.querySelectorAll("ins.word-rev-ins, ins, del.word-rev-del, del");
    if (!revs.length) { showToast("当前文档暂无待处理修订"); return; }
    this.pushUndoSnapshot();
    let count = 0;
    this.editor.querySelectorAll("ins.word-rev-ins, ins").forEach(el => {
      const parent = el.parentNode;
      while (el.firstChild) parent.insertBefore(el.firstChild, el);
      el.remove();
      count++;
    });
    this.editor.querySelectorAll("del.word-rev-del, del").forEach(el => {
      el.remove();
      count++;
    });
    this.syncFromWysiwyg();
    showToast(`已接受全部 ${count} 处文档修订`);
  },

  rejectAllRevisions() {
    if (!this.editor) return;
    const revs = this.editor.querySelectorAll("ins.word-rev-ins, ins, del.word-rev-del, del");
    if (!revs.length) { showToast("当前文档暂无待处理修订"); return; }
    this.pushUndoSnapshot();
    let count = 0;
    this.editor.querySelectorAll("ins.word-rev-ins, ins").forEach(el => {
      el.remove();
      count++;
    });
    this.editor.querySelectorAll("del.word-rev-del, del").forEach(el => {
      const parent = el.parentNode;
      while (el.firstChild) parent.insertBefore(el.firstChild, el);
      el.remove();
      count++;
    });
    this.syncFromWysiwyg();
    showToast(`已拒绝全部 ${count} 处文档修订`);
  },

  openWordContextMenu(x, y, targetEl) {
    this.saveEditorSelection();
    const menu = this.ctxMenuEl;
    if (!menu) return;
    const revEl = targetEl?.closest?.("ins, del");
    const tbl = targetEl?.closest?.("table");
    const cell = targetEl?.closest?.("td, th");
    if (tbl) { this.activeTableEl = tbl; this.activeCellEl = cell; }

    const items = [];
    if (revEl) {
      items.push(
        {
          label: "✓ 接受此项修订",
          act: () => {
            this.pushUndoSnapshot();
            if (revEl.tagName === "INS") {
              while (revEl.firstChild) revEl.parentNode.insertBefore(revEl.firstChild, revEl);
            }
            revEl.remove();
            this.syncFromWysiwyg();
            showToast("已接受此项修订");
          }
        },
        {
          label: "✕ 拒绝此项修订",
          act: () => {
            this.pushUndoSnapshot();
            if (revEl.tagName === "DEL") {
              while (revEl.firstChild) revEl.parentNode.insertBefore(revEl.firstChild, revEl);
            }
            revEl.remove();
            this.syncFromWysiwyg();
            showToast("已拒绝此项修订");
          }
        },
        { sep: true }
      );
    }

    items.push(
      { label: "加粗 / 取消加粗 (⌘B)", act: () => { this.restoreEditorSelection(); this.pushUndoSnapshot(); document.execCommand("bold"); this.syncFromWysiwyg(); this.syncToolbarToCursor(); } },
      { label: "斜体 / 取消斜体 (⌘I)", act: () => { this.restoreEditorSelection(); this.pushUndoSnapshot(); document.execCommand("italic"); this.syncFromWysiwyg(); this.syncToolbarToCursor(); } },
      { label: "清除选中格式", act: () => { this.restoreEditorSelection(); this.pushUndoSnapshot(); document.execCommand("removeFormat"); this.syncFromWysiwyg(); this.syncToolbarToCursor(); } },
      { sep: true },
      { label: "段落详细设置...", act: () => this.openParagraphSetupModal() },
      { label: "页眉与页脚设置...", act: () => this.openHeaderFooterModal() },
      { label: "插入超链接...", act: () => this.openLinkModal() },
      { label: "插入批注...", act: () => document.getElementById("word-btn-comment")?.click() },
      { label: "插入脚注 [1]...", act: () => this.insertFootnote() }
    );

    if (tbl && !tbl.classList.contains("bigtext-viewer-table")) {
      items.push(
        { sep: true },
        { label: "表格：在上方插入行", act: () => this.modifyActiveTable("add-row-above") },
        { label: "表格：在下方插入行", act: () => this.modifyActiveTable("add-row") },
        { label: "表格：在右侧插入列", act: () => this.modifyActiveTable("add-col") },
        { label: "表格：合并相邻单元格", act: () => this.modifyActiveTable("merge") },
        { label: "表格：拆分合并单元格", act: () => this.modifyActiveTable("split") },
        { label: "表格：删除当前行", act: () => this.modifyActiveTable("del-row") },
        { label: "表格：删除整个表格", act: () => this.modifyActiveTable("del-table") }
      );
    }

    menu.innerHTML = items.map((it, i) => it.sep
      ? `<div class="air-ctx-sep"></div>`
      : `<button type="button" class="air-ctx-item" data-wctx-idx="${i}">${escapeXml(it.label)}</button>`
    ).join("");
    menu.style.display = "block";
    const mw = menu.offsetWidth || 200;
    const mh = menu.offsetHeight || 280;
    menu.style.left = `${Math.min(window.innerWidth - mw - 10, Math.max(8, x))}px`;
    menu.style.top = `${Math.min(window.innerHeight - mh - 10, Math.max(8, y))}px`;
    menu.querySelectorAll("[data-wctx-idx]").forEach(btn => {
      btn.onclick = () => {
        menu.style.display = "none";
        const item = items[Number(btn.getAttribute("data-wctx-idx"))];
        if (item?.act) item.act();
      };
    });
  },

  /* ========================================================================
     v1.11.0 AirMD (Typora/Obsidian/Notion) · AirJSON (JSON Crack/Insomnia)
     & AirDoc Notion-Style / Slash Command Palette
     ======================================================================== */
  loadMarkdownDocument({ title = "笔记.md", markdown = "" } = {}) {
    if (this._wysiwygInputTimer) { clearTimeout(this._wysiwygInputTimer); this._wysiwygInputTimer = null; }
    if (this._mdInputTimer) { clearTimeout(this._mdInputTimer); this._mdInputTimer = null; }
    this.undoStack = [];
    this.redoStack = [];
    this._savedRange = null;
    this.exitBigTextMode();
    const cleanTitle = String(title || "笔记").replace(/\.[^.]+$/, "") || "笔记";
    this.state.title = cleanTitle;
    this._largeDocState = null;
    this.mdTextarea.value = String(markdown || "");
    this.editor.innerHTML = enhanceMarkdownProHtml(markdownToHtml(this.mdTextarea.value), this.mdTextarea.value);
    this.repairBrokenImages();
    this.setMode("split-md", { silent: true, skipRender: true });
    this.refreshOutlineAndStats();
  },

  bindPowerTools() {
    // 1. AirMD Quick-Bar (Typora / Obsidian / Bear / Notion Complete Toolkit)
    document.getElementById("md-btn-mode-split")?.addEventListener("click", () => this.setMode("split-md"));
    document.getElementById("md-btn-mode-raw")?.addEventListener("click", () => this.setMode("raw-md"));
    document.getElementById("md-btn-focus")?.addEventListener("click", () => this.toggleFocusParagraphMode());
    document.getElementById("word-btn-focus-para")?.addEventListener("click", () => this.toggleFocusParagraphMode());
    document.getElementById("md-btn-copy-rich")?.addEventListener("click", () => this.copyMarkdownAsRichHtml());
    document.getElementById("md-btn-export-html")?.addEventListener("click", () => this.exportStandaloneHtml());
    document.getElementById("word-export-html")?.addEventListener("click", () => this.exportStandaloneHtml());
    document.getElementById("word-btn-callout")?.addEventListener("click", () => this.insertWordCallout("note"));

    document.querySelectorAll("[data-md-wrap]").forEach(btn => {
      btn.addEventListener("click", () => this.wrapMarkdownSelection(btn.getAttribute("data-md-wrap")));
    });
    document.querySelectorAll("[data-md-snippet]").forEach(btn => {
      btn.addEventListener("click", () => this.insertMarkdownSnippet(btn.getAttribute("data-md-snippet")));
    });
    document.getElementById("md-btn-table-builder")?.addEventListener("click", () => this.openMdTableBuilderModal());
    document.getElementById("md-btn-insert-toc")?.addEventListener("click", () => this.insertMarkdownToc());
    document.getElementById("md-btn-format-tables")?.addEventListener("click", () => this.formatAllMarkdownTables());
    document.getElementById("md-btn-promote-h")?.addEventListener("click", () => this.shiftAllMarkdownHeadings(-1));
    document.getElementById("md-btn-demote-h")?.addEventListener("click", () => this.shiftAllMarkdownHeadings(1));
    document.getElementById("md-btn-sync-scroll")?.addEventListener("click", () => this.toggleMdSyncScroll());
    document.getElementById("md-btn-tags-panel")?.addEventListener("click", () => this.openMdTagsAndLinksModal(""));

    // Interactive GFM checkboxes in preview -> live sync back to Markdown source
    this.editor?.addEventListener("change", (e) => {
      const cb = e.target?.closest?.("input.md-task-checkbox[data-md-task-idx]");
      if (!cb) return;
      const idx = Number(cb.getAttribute("data-md-task-idx"));
      if (this.state.mode === "split-md" || this.state.mode === "raw-md") {
        this.pushUndoSnapshot();
        this.mdTextarea.value = toggleNthMarkdownCheckbox(this.mdTextarea.value, idx, cb.checked);
        this.notifyChanged();
      }
    });

    // Typora ⌘/ / Ctrl+/ shortcut to flip split-md <-> raw-md
    document.addEventListener("keydown", (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key === "/" && document.getElementById("studio-word")?.classList.contains("active")) {
        if (this.state.mode === "split-md" || this.state.mode === "raw-md") {
          e.preventDefault();
          this.setMode(this.state.mode === "split-md" ? "raw-md" : "split-md");
        }
      }
    });

    // 2. AirJSON Power Controls (Graph, Table, JSONPath, Repair, Schema, Stats, Transform, Convert, CodeGen)
    const qInput = document.getElementById("json-query-input");
    if (qInput) {
      qInput.addEventListener("input", () => this.runJsonPathQuery(qInput.value));
      qInput.addEventListener("keydown", (e) => {
        if (e.key === "Escape") {
          qInput.value = "";
          this.runJsonPathQuery("");
        }
      });
    }
    document.getElementById("json-query-close")?.addEventListener("click", () => {
      if (qInput) qInput.value = "";
      this.runJsonPathQuery("");
    });
    document.getElementById("json-query-copy")?.addEventListener("click", async () => {
      const txt = document.getElementById("json-query-result-pre")?.textContent || "";
      if (!txt) return;
      try { await navigator.clipboard.writeText(txt); showToast("已复制 JSONPath 查询结果"); } catch (_) {}
    });
    document.getElementById("json-btn-repair")?.addEventListener("click", () => this.repairCurrentJsonSource());
    document.getElementById("json-btn-diff")?.addEventListener("click", () => this.openJsonDiffModal());
    document.getElementById("json-btn-validate")?.addEventListener("click", () => this.openJsonSchemaValidatorModal());
    document.getElementById("json-btn-stats")?.addEventListener("click", () => this.openJsonStatsModal());
    document.getElementById("json-btn-flatten")?.addEventListener("click", () => this.transformCurrentJson("flatten"));
    document.getElementById("json-btn-unflatten")?.addEventListener("click", () => this.transformCurrentJson("unflatten"));
    document.getElementById("json-btn-clean-nulls")?.addEventListener("click", () => this.transformCurrentJson("clean-nulls"));
    document.getElementById("json-btn-dedup-array")?.addEventListener("click", () => this.transformCurrentJson("dedup-array"));
    document.querySelectorAll("[data-json-convert]").forEach(btn => {
      btn.addEventListener("click", () => this.convertCurrentJsonTo(btn.getAttribute("data-json-convert")));
    });
    document.querySelectorAll("[data-json-codegen]").forEach(btn => {
      btn.addEventListener("click", () => this.openJsonCodeGenModal(btn.getAttribute("data-json-codegen")));
    });

    // 3. AirDoc v1.12.0 Pro Controls (Compare, Mail Merge, Toggle, Multi-Col Cards, Status Pill, Text Tools)
    document.getElementById("word-btn-toggle-block")?.addEventListener("click", () => this.insertWordToggleBlock());
    document.getElementById("word-btn-col-cards")?.addEventListener("click", () => this.openWordColCardsModal());
    document.getElementById("word-btn-status-pill")?.addEventListener("click", () => this.insertWordStatusPill());
    document.getElementById("word-btn-insert-var")?.addEventListener("click", () => this.insertTemplateVariable());
    document.getElementById("word-btn-text-tools")?.addEventListener("click", () => this.openWordTextToolsModal());
    document.getElementById("word-btn-compare")?.addEventListener("click", () => this.openWordCompareModal());
    document.getElementById("word-btn-mail-merge")?.addEventListener("click", () => this.openMailMergeModal());

    // 4. Notion-Style / Slash Command Floating Menu inside Word Editor
    this.editor?.addEventListener("keyup", (e) => {
      if (this.state.mode !== "wysiwyg") return;
      if (["ArrowDown", "ArrowUp", "Enter", "Escape"].includes(e.key)) return;
      this._detectSlashTrigger();
    });
    this.editor?.addEventListener("keydown", (e) => {
      if (!this._slashOpen) return;
      if (e.key === "ArrowDown") {
        e.preventDefault();
        if (this._slashItems.length) {
          this._slashIdx = (this._slashIdx + 1) % this._slashItems.length;
          this._renderSlashMenuList();
        }
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        if (this._slashItems.length) {
          this._slashIdx = (this._slashIdx - 1 + this._slashItems.length) % this._slashItems.length;
          this._renderSlashMenuList();
        }
      } else if (e.key === "Enter") {
        e.preventDefault();
        const picked = this._slashItems[this._slashIdx];
        if (picked) this.executeSlashCommand(picked.id);
      } else if (e.key === "Escape") {
        e.preventDefault();
        this.closeSlashMenu();
      }
    });
    this.slashMenuEl?.addEventListener("mousedown", (e) => {
      e.preventDefault(); // preserve editor caret
      const item = e.target.closest?.("[data-slash-cmd]");
      if (item) this.executeSlashCommand(item.getAttribute("data-slash-cmd"));
    });
    document.addEventListener("click", (e) => {
      if (this._slashOpen && !e.target.closest?.("#word-slash-menu") && !e.target.closest?.("#word-editor")) {
        this.closeSlashMenu();
      }
    });
    document.addEventListener("selectionchange", () => {
      if (this.state.focusParagraph) this.updateActiveFocusParagraph();
    });
  },

  /* ---------- AirMD Complete Toolkit (Typora / Obsidian / Bear) ---------- */
  wrapMarkdownSelection(kind) {
    const ta = this.mdTextarea;
    if (!ta) return;
    if (this.state.mode !== "split-md" && this.state.mode !== "raw-md") {
      this.setMode("split-md", { silent: true });
    }
    this.pushUndoSnapshot();
    const start = ta.selectionStart ?? ta.value.length;
    const end = ta.selectionEnd ?? ta.value.length;
    const selected = ta.value.slice(start, end);
    let rep = selected;
    let selOffA = 0, selOffB = 0;
    if (kind === "bold") {
      const inner = selected || "加粗文字";
      rep = `**${inner}**`;
      selOffA = 2; selOffB = 2 + inner.length;
    } else if (kind === "italic") {
      const inner = selected || "斜体文字";
      rep = `*${inner}*`;
      selOffA = 1; selOffB = 1 + inner.length;
    } else if (kind === "code") {
      const inner = selected || "code";
      rep = `\`${inner}\``;
      selOffA = 1; selOffB = 1 + inner.length;
    } else if (kind === "link") {
      const label = selected || "链接说明";
      rep = `[${label}](https://example.com)`;
      selOffA = label.length + 3; selOffB = rep.length - 1;
    }
    ta.value = ta.value.slice(0, start) + rep + ta.value.slice(end);
    ta.selectionStart = start + selOffA;
    ta.selectionEnd = start + selOffB;
    ta.focus();
    ta.dispatchEvent(new Event("input", { bubbles: true }));
  },

  insertMarkdownSnippet(kind) {
    if (!this.mdTextarea) return;
    if (this.state.mode !== "split-md" && this.state.mode !== "raw-md") {
      this.setMode("split-md", { silent: true });
    }
    const snippets = {
      h2: "\n## 新章节标题\n\n",
      task: "\n- [ ] 待办事项 1\n- [ ] 待办事项 2\n",
      callout: "\n> [!TIP]\n> 在此处输入重点提示或最佳实践建议。\n\n",
      table: "\n| 列 1 | 列 2 | 列 3 |\n| :--- | :---: | ---: |\n| 数据 A | 说明 | 100 |\n| 数据 B | 说明 | 200 |\n\n",
      code: "\n```javascript\nfunction hello(name) {\n  return `Hello, ${name}`;\n}\n```\n\n",
      math: "\n$$\n\\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}\n$$\n\n",
      mermaid: "\n```mermaid\nflowchart LR\n  A[需求调研] --> B[设计实现] --> C[测试发布]\n```\n\n",
      details: "\n<details class=\"word-toggle-block\" open>\n<summary>点击展开详细说明</summary>\n\n在此填写可折叠的补充细节或技术参数。\n\n</details>\n\n",
      wikilink: " [[核心架构]] ",
      footnote: "[^1]\n\n[^1]: 在此处填写学术参考文献或补充脚注说明。\n",
      frontmatter: "---\ntitle: 新文档\nauthor: AirOffice\ndate: " + new Date().toISOString().slice(0, 10) + "\ntags: [效率, 知识库]\n---\n\n"
    };
    const text = snippets[kind];
    if (!text) return;
    this.pushUndoSnapshot();
    const ta = this.mdTextarea;
    if (kind === "frontmatter") {
      ta.value = text + ta.value.replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n?/, "");
    } else {
      const start = ta.selectionStart ?? ta.value.length;
      const end = ta.selectionEnd ?? ta.value.length;
      ta.value = ta.value.slice(0, start) + text + ta.value.slice(end);
      ta.selectionStart = ta.selectionEnd = start + text.length;
    }
    ta.focus();
    ta.dispatchEvent(new Event("input", { bubbles: true }));
  },

  openMdTableBuilderModal() {
    openModal({
      title: "Markdown 可视化表格构建器",
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field"><label>列数 (2~8)</label><input id="mdtb-cols" type="number" class="dialog-input" min="2" max="8" value="4"/></div>
          <div class="dialog-field"><label>数据行数 (1~15)</label><input id="mdtb-rows" type="number" class="dialog-input" min="1" max="15" value="3"/></div>
          <div class="dialog-field"><label>列对齐</label>
            <select id="mdtb-align" class="dialog-input">
              <option value="left">左对齐 (:---)</option>
              <option value="center">居中 (:---:)</option>
              <option value="right">右对齐 (---:)</option>
            </select>
          </div>
        </div>
      `,
      confirmText: "生成并插入表格",
      onConfirm: () => {
        this.pushUndoSnapshot();
        const cols = Math.max(2, Math.min(8, Number(document.getElementById("mdtb-cols")?.value) || 4));
        const rows = Math.max(1, Math.min(15, Number(document.getElementById("mdtb-rows")?.value) || 3));
        const align = document.getElementById("mdtb-align")?.value || "left";
        const sepCell = align === "center" ? ":---:" : (align === "right" ? "---:" : ":---");
        const hdr = "| " + Array.from({ length: cols }, (_, i) => `列 ${i + 1}`).join(" | ") + " |";
        const sep = "| " + Array.from({ length: cols }, () => sepCell).join(" | ") + " |";
        const body = Array.from({ length: rows }, (_, r) =>
          "| " + Array.from({ length: cols }, (_, c) => `单元格 ${r + 1}-${c + 1}`).join(" | ") + " |"
        ).join("\n");
        const rawTbl = formatMarkdownPipeTables(`${hdr}\n${sep}\n${body}`);
        const ta = this.mdTextarea;
        const pos = ta.selectionStart ?? ta.value.length;
        ta.value = ta.value.slice(0, pos) + `\n${rawTbl}\n\n` + ta.value.slice(pos);
        ta.focus();
        ta.dispatchEvent(new Event("input", { bubbles: true }));
        showToast(`已生成并自动对齐 ${rows}×${cols} Markdown 表格`);
      }
    });
  },

  insertMarkdownToc() {
    const ta = this.mdTextarea;
    if (!ta) return;
    const toc = generateMarkdownToc(ta.value);
    if (!toc) {
      showToast("文档中暂无 # 标题，无法生成目录", "i");
      return;
    }
    this.pushUndoSnapshot();
    const fmMatch = /^---\r?\n[\s\S]*?\r?\n---\r?\n?/.exec(ta.value);
    const insertAt = fmMatch ? fmMatch[0].length : 0;
    ta.value = ta.value.slice(0, insertAt) + toc + "\n" + ta.value.slice(insertAt);
    ta.dispatchEvent(new Event("input", { bubbles: true }));
    showToast("已自动生成 Markdown 多级目录 (TOC)");
  },

  formatAllMarkdownTables() {
    const ta = this.mdTextarea;
    if (!ta) return;
    const next = formatMarkdownPipeTables(ta.value);
    if (next === ta.value) {
      showToast("所有 Markdown 管道表格已对齐工整", "i");
      return;
    }
    this.pushUndoSnapshot();
    ta.value = next;
    ta.dispatchEvent(new Event("input", { bubbles: true }));
    showToast("已一键自动对齐全文所有 Markdown 管道表格");
  },

  shiftAllMarkdownHeadings(delta = 1) {
    const ta = this.mdTextarea;
    if (!ta) return;
    this.pushUndoSnapshot();
    ta.value = shiftMarkdownHeadings(ta.value, delta);
    ta.dispatchEvent(new Event("input", { bubbles: true }));
    showToast(delta < 0 ? "已将全文 Markdown 标题整体升级 (H2 → H1)" : "已将全文 Markdown 标题整体降级 (H1 → H2)");
  },

  toggleMdSyncScroll() {
    this.state.mdSyncScroll = !this.state.mdSyncScroll;
    const btn = document.getElementById("md-btn-sync-scroll");
    if (btn) {
      btn.classList.toggle("active", this.state.mdSyncScroll);
      btn.textContent = this.state.mdSyncScroll ? "✓ 双向同步滚动 (开)" : "双向同步滚动 (关)";
    }
    showToast(this.state.mdSyncScroll ? "已开启源码与预览双向同步滚动" : "已关闭同步滚动", "i");
  },

  openMdTagsAndLinksModal(highlightTag = "") {
    const src = this.mdTextarea?.value || "";
    const { tags, wikiLinks } = extractMarkdownTagsAndLinks(src);
    const tagsHtml = tags.length
      ? tags.map(t => `<button type="button" class="md-tag-pill ${t === highlightTag ? "active" : ""}" data-modal-find="#${escapeXml(t)}">#${escapeXml(t)}</button>`).join("")
      : `<span style="color:var(--ink-tertiary);font-size:12px;">暂无 #标签（在正文中输入 #效率 或 #周报 即可自动索引）</span>`;
    const linksHtml = wikiLinks.length
      ? wikiLinks.map(l => `<button type="button" class="md-wikilink-pill" data-modal-jump="${escapeXml(l)}">[[${escapeXml(l)}]]</button>`).join("")
      : `<span style="color:var(--ink-tertiary);font-size:12px;">暂无 [[双向链接]]（输入 [[章节名]] 可点击直达对应标题）</span>`;

    openModal({
      title: "Obsidian / Bear 标签与双向链接索引",
      hideFooter: true,
      bodyHtml: `
        <div class="md-index-modal">
          <div class="md-index-section">
            <div class="md-index-title"># 标签索引（共 ${tags.length} 个 · 点击在文档中定位）</div>
            <div class="md-index-pills">${tagsHtml}</div>
          </div>
          <div class="md-index-section">
            <div class="md-index-title">[[ ]] 双向链接（共 ${wikiLinks.length} 个 · 点击跳转到章节）</div>
            <div class="md-index-pills">${linksHtml}</div>
          </div>
        </div>
      `,
      onMount: (body, closeModal) => {
        body.querySelectorAll("[data-modal-find]").forEach(btn => {
          btn.addEventListener("click", () => {
            const needle = btn.getAttribute("data-modal-find") || "";
            closeModal();
            this.openFindBar({ showReplace: false });
            const inp = document.getElementById("word-find-input");
            if (inp) { inp.value = needle; this.runFind({ scroll: true }); }
          });
        });
        body.querySelectorAll("[data-modal-jump]").forEach(btn => {
          btn.addEventListener("click", () => {
            const target = (btn.getAttribute("data-modal-jump") || "").toLowerCase();
            closeModal();
            this.ensureEditorSyncedFromSource();
            const h = Array.from(this.editor.querySelectorAll("h1, h2, h3, h4")).find(el => (el.textContent || "").toLowerCase().includes(target));
            if (h) { h.scrollIntoView({ behavior: "smooth", block: "center" }); showToast(`已跳转至「${h.textContent.trim()}」`); }
            else showToast(`当前文档暂无匹配章节「${btn.getAttribute("data-modal-jump")}」`, "i");
          });
        });
      }
    });
  },

  async copyMarkdownAsRichHtml() {
    this.ensureEditorSyncedFromSource();
    const html = this.editor?.innerHTML || "";
    const plain = this.editor?.innerText || "";
    try {
      if (navigator.clipboard && window.ClipboardItem) {
        const item = new window.ClipboardItem({
          "text/html": new Blob([html], { type: "text/html" }),
          "text/plain": new Blob([plain], { type: "text/plain" })
        });
        await navigator.clipboard.write([item]);
        showToast("已复制带样式富文本（可直接粘贴至公众号 / 飞书 / Notion / Word）");
        return;
      }
      await navigator.clipboard.writeText(plain);
      showToast("已复制排版文本到剪贴板");
    } catch (_) {
      showToast("复制失败，请手动选中预览区按 ⌘C", "i");
    }
  },

  exportStandaloneHtml() {
    this.ensureEditorSyncedFromSource();
    const bodyHtml = this.state.mode === "split-md" || this.state.mode === "raw-md"
      ? enhanceMarkdownProHtml(markdownToHtml(this.mdTextarea?.value || ""), this.mdTextarea?.value || "")
      : (this.editor?.innerHTML || "");
    const htmlDoc = buildStandaloneMarkdownHtml(this.state.title, bodyHtml);
    triggerDownload(`${this.state.title || "document"}.html`, htmlDoc, "text/html;charset=utf-8");
    showToast(`已导出独立精排网页：${this.state.title || "document"}.html`);
  },

  toggleFocusParagraphMode() {
    this.state.focusParagraph = !this.state.focusParagraph;
    this.paperEl?.classList.toggle("focus-para-mode", this.state.focusParagraph);
    document.getElementById("md-btn-focus")?.classList.toggle("active", this.state.focusParagraph);
    document.getElementById("word-btn-focus-para")?.classList.toggle("active", this.state.focusParagraph);
    if (this.state.focusParagraph) this.updateActiveFocusParagraph();
    else this.editor?.querySelectorAll(".para-focused").forEach(el => el.classList.remove("para-focused"));
    showToast(this.state.focusParagraph ? "已开启 Typora 段落聚焦模式（非当前段自动淡化）" : "已关闭段落聚焦模式", "i");
  },

  updateActiveFocusParagraph() {
    if (!this.editor || !this.state.focusParagraph) return;
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    let node = sel.anchorNode;
    if (!node || !this.editor.contains(node)) return;
    while (node && node.parentNode !== this.editor) node = node.parentNode;
    this.editor.querySelectorAll(".para-focused").forEach(el => el.classList.remove("para-focused"));
    if (node && node.nodeType === 1) node.classList.add("para-focused");
  },

  /* ---------- AirDoc Complete Toolkit (Notion / Craft / MS Word) ---------- */
  insertWordCallout(kind = "note") {
    const labels = {
      note: { cls: "note", title: "说明 · NOTE", text: "在此输入背景信息或核心说明。" },
      tip: { cls: "tip", title: "要点 · TIP", text: "在此输入最佳实践或执行建议。" },
      warning: { cls: "warning", title: "提醒 · WARNING", text: "在此输入风险提示或关键注意事项。" }
    };
    const meta = labels[kind] || labels.note;
    const html = `<div class="md-callout md-callout-${meta.cls}"><div class="md-callout-head">${meta.title}</div><div class="md-callout-body"><p>${meta.text}</p></div></div><p></p>`;
    this.insertHtmlAtEndOrSelection(html);
    this.syncFromWysiwyg();
    showToast("已插入提示卡片 (Callout)");
  },

  insertWordToggleBlock() {
    const html = `<details class="word-toggle-block" open><summary>点击折叠 / 展开详情标题</summary><div class="word-toggle-body"><p>在此输入可折叠收纳的补充说明、技术架构细节或会议纪要。</p></div></details><p></p>`;
    this.insertHtmlAtEndOrSelection(html);
    showToast("已插入 Notion 折叠详情块 (Toggle)");
  },

  insertWordColumnCards(cols = 2) {
    const n = cols === 3 ? 3 : 2;
    const cards = Array.from({ length: n }, (_, i) => `
      <div class="word-col-card">
        <div class="word-col-card-title">模块 ${i + 1} · 核心要点</div>
        <p>在此填写第 ${i + 1} 栏的对比信息、关键指标或执行计划。</p>
      </div>
    `).join("");
    this.insertHtmlAtEndOrSelection(`<div class="word-cols-block cols-${n}">${cards}</div><p></p>`);
    showToast(`已插入 ${n} 栏并排内容卡片`);
  },

  openWordColCardsModal() {
    this.saveEditorSelection();
    openModal({
      title: "插入多栏内容卡片",
      hideFooter: true,
      bodyHtml: `
        <div style="display:flex;gap:10px;">
          <button type="button" class="btn btn-primary" id="wcol-pick-2" style="flex:1;height:48px;">双栏内容卡片 (2 Columns)</button>
          <button type="button" class="btn" id="wcol-pick-3" style="flex:1;height:48px;">三栏内容卡片 (3 Columns)</button>
        </div>
      `,
      onMount: (body, closeModal) => {
        body.querySelector("#wcol-pick-2")?.addEventListener("click", () => { closeModal(); this.restoreEditorSelection(); this.insertWordColumnCards(2); });
        body.querySelector("#wcol-pick-3")?.addEventListener("click", () => { closeModal(); this.restoreEditorSelection(); this.insertWordColumnCards(3); });
      }
    });
  },

  insertWordStatusPill(initialState = "progress", initialText = "进行中") {
    this.insertHtmlAtEndOrSelection(`&nbsp;<span class="word-status-pill" data-status="${initialState}" contenteditable="false" title="点击切换状态">${initialText}</span>&nbsp;`);
    showToast("已插入交互式状态徽章（点击可循环切换：进行中 / 已完成 / 待评审 / 高风险）");
  },

  insertTemplateVariable() {
    this.saveEditorSelection();
    openModal({
      title: "插入模板变量（供邮件合并 / 批量替换）",
      bodyHtml: `<div class="dialog-field"><label>变量名称（将插入为 {{变量名}}）</label><input id="wvar-name" class="dialog-input" value="客户姓名" placeholder="例如：客户姓名、公司名、签约日期"/></div>`,
      confirmText: "插入变量",
      onConfirm: () => {
        const name = (document.getElementById("wvar-name")?.value || "").trim().replace(/[{}]/g, "");
        if (!name) return;
        this.restoreEditorSelection();
        this.insertHtmlAtEndOrSelection(`<span class="word-tpl-var">{{${escapeXml(name)}}}</span>`);
        showToast(`已插入模板变量 {{${name}}}，可在「审阅 → 邮件合并」中一键批量填充`);
      }
    });
  },

  openWordTextToolsModal() {
    openModal({
      title: "智能段落整理工具",
      hideFooter: true,
      bodyHtml: `
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
          <button type="button" class="btn" id="wtxt-sort-asc">段落升序排列 (A → Z)</button>
          <button type="button" class="btn" id="wtxt-sort-desc">段落降序排列 (Z → A)</button>
          <button type="button" class="btn" id="wtxt-dedup">去除重复段落</button>
          <button type="button" class="btn" id="wtxt-quotes">直引号转为中文弯引号 “”</button>
        </div>
      `,
      onMount: (body, closeModal) => {
        const sortParas = (asc) => {
          const ps = Array.from(this.editor.children).filter(el => el.tagName === "P" && el.textContent.trim());
          if (ps.length < 2) { showToast("正文段落不足 2 段，无需排序", "i"); return; }
          this.pushUndoSnapshot();
          const sorted = [...ps].sort((a, b) => asc ? a.textContent.localeCompare(b.textContent, "zh-CN") : b.textContent.localeCompare(a.textContent, "zh-CN"));
          const parent = ps[0].parentNode;
          const anchor = ps[0];
          sorted.forEach(p => parent.insertBefore(p, anchor));
          this.syncFromWysiwyg();
          closeModal();
          showToast(asc ? `已将 ${ps.length} 个正文段落按升序排列` : `已将 ${ps.length} 个正文段落按降序排列`);
        };
        body.querySelector("#wtxt-sort-asc")?.addEventListener("click", () => sortParas(true));
        body.querySelector("#wtxt-sort-desc")?.addEventListener("click", () => sortParas(false));
        body.querySelector("#wtxt-dedup")?.addEventListener("click", () => {
          this.pushUndoSnapshot();
          const seen = new Set();
          let removed = 0;
          Array.from(this.editor.querySelectorAll("p")).forEach(p => {
            const key = p.textContent.trim();
            if (!key) return;
            if (seen.has(key)) { p.remove(); removed++; }
            else seen.add(key);
          });
          this.syncFromWysiwyg();
          closeModal();
          showToast(removed > 0 ? `已智能清理 ${removed} 个重复段落` : "未检测到重复段落");
        });
        body.querySelector("#wtxt-quotes")?.addEventListener("click", () => {
          this.pushUndoSnapshot();
          const walker = document.createTreeWalker(this.editor, NodeFilter.SHOW_TEXT, null);
          let count = 0;
          while (walker.nextNode()) {
            const tn = walker.currentNode;
            if (tn.parentElement?.closest("pre, code")) continue;
            const next = tn.nodeValue.replace(/"([^"\n]+)"/g, (_, inner) => { count++; return `“${inner}”`; });
            if (next !== tn.nodeValue) tn.nodeValue = next;
          }
          this.syncFromWysiwyg();
          closeModal();
          showToast(count > 0 ? `已将 ${count} 处直引号替换为中文排版弯引号 “”` : "未检测到需替换的直引号");
        });
      }
    });
  },

  openWordCompareModal() {
    this.ensureEditorSyncedFromSource();
    const currentText = (this.editor?.innerText || "").trim();
    openModal({
      title: "文档版本红线对比（MS Word Compare）",
      hideFooter: true,
      bodyHtml: `
        <div class="json-diff-modal">
          <div class="json-diff-inputs">
            <div>
              <label class="tab-group-field"><span>原版本（当前文档纯文本）</span>
                <textarea id="wcmp-left" class="json-diff-ta" spellcheck="false">${escapeXml(currentText)}</textarea>
              </label>
            </div>
            <div>
              <label class="tab-group-field"><span>新版本（粘贴修订后内容进行对比）</span>
                <textarea id="wcmp-right" class="json-diff-ta" spellcheck="false" placeholder="在此粘贴修改后的新版本文本...">${escapeXml(currentText)}</textarea>
              </label>
            </div>
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;margin:10px 0;">
            <span id="wcmp-summary" style="font-size:12px;color:var(--ink-secondary);">点击「生成红线对比」高亮所有新增与删改段落</span>
            <div style="display:flex;gap:6px;">
              <button type="button" class="btn btn-sm btn-primary" id="wcmp-run">生成红线对比</button>
              <button type="button" class="btn btn-sm" id="wcmp-apply-rev" style="display:none;">以修订标记导入正文</button>
            </div>
          </div>
          <div class="word-compare-preview" id="wcmp-results"></div>
        </div>
      `,
      onMount: (body, closeModal) => {
        let lastDiffHtml = "";
        const applyBtn = body.querySelector("#wcmp-apply-rev");
        body.querySelector("#wcmp-run")?.addEventListener("click", () => {
          const left = body.querySelector("#wcmp-left").value;
          const right = body.querySelector("#wcmp-right").value;
          const res = computeTextWordDiff(left, right);
          lastDiffHtml = res.html;
          body.querySelector("#wcmp-summary").textContent = res.summary.totalChanges === 0
            ? "✓ 两份文档内容完全一致（0 处差异）"
            : `共检出 ${res.summary.totalChanges} 处变更：+${res.summary.added} 段新增 · -${res.summary.removed} 段删除 · ${res.summary.unchanged} 段未变`;
          body.querySelector("#wcmp-results").innerHTML = res.html || `<div style="color:var(--ink-tertiary);font-size:12px;">空内容</div>`;
          if (applyBtn) applyBtn.style.display = res.summary.totalChanges > 0 ? "" : "none";
        });
        applyBtn?.addEventListener("click", () => {
          if (!lastDiffHtml) return;
          this.pushUndoSnapshot();
          this.editor.innerHTML = lastDiffHtml;
          this.syncFromWysiwyg();
          closeModal();
          showToast("已将红线差异以标准修订标记（<ins>/<del>）导入正文，可在「审阅」中逐条接受或拒绝");
        });
      }
    });
  },

  openMailMergeModal() {
    this.saveEditorSelection();
    this.ensureEditorSyncedFromSource();
    const html = this.editor?.innerHTML || "";
    const vars = extractTemplateVariables(html);
    if (vars.length === 0) {
      openModal({
        title: "邮件合并 / 模板变量批量填充",
        bodyHtml: `<p style="font-size:13px;color:var(--ink-secondary);line-height:1.6;">当前文档尚未包含 <code>{{变量名}}</code> 占位符。<br/>点击下方按钮立即插入示例变量（如 <code>{{客户姓名}}</code>、<code>{{公司名称}}</code>、<code>{{签约金额}}</code>），随后即可一键批量替换生成定制文档！</p>`,
        confirmText: "插入示例模板变量",
        onConfirm: () => {
          this.restoreEditorSelection();
          this.insertHtmlAtEndOrSelection(`<p>致 <span class="word-tpl-var">{{客户姓名}}</span>（<span class="word-tpl-var">{{公司名称}}</span>）：感谢贵司确认本项目合作，本次签约总金额为 <span class="word-tpl-var">{{签约金额}}</span>。</p>`);
          setTimeout(() => this.openMailMergeModal(), 60);
        }
      });
      return;
    }
    const fieldsHtml = vars.map((v, i) => `
      <div class="dialog-field">
        <label>{{${escapeXml(v)}}}</label>
        <input type="text" class="dialog-input wmm-val-input" data-wmm-var="${escapeXml(v)}" id="wmm-in-${i}" placeholder="输入 ${escapeXml(v)} 的实际填充值..." />
      </div>
    `).join("");

    openModal({
      title: `邮件合并 · 检测到 ${vars.length} 个模板变量`,
      bodyHtml: `<div class="wmm-fields">${fieldsHtml}</div>`,
      confirmText: "一键批量填充到正文",
      onConfirm: () => {
        this.pushUndoSnapshot();
        const map = {};
        document.querySelectorAll(".wmm-val-input").forEach(inp => {
          map[inp.getAttribute("data-wmm-var")] = inp.value;
        });
        const filled = applyMailMergeVariables(this.editor.innerHTML, map);
        this.editor.innerHTML = filled;
        this.editor.querySelectorAll(".word-tpl-var").forEach(sp => {
          if (!/\{\{.*\}\}/.test(sp.textContent || "")) sp.classList.remove("word-tpl-var");
        });
        this.syncFromWysiwyg();
        showToast(`已完成 ${vars.length} 个模板变量的邮件合并批量填充`);
      }
    });
  },

  /* ---------- AirJSON Complete Toolkit (JSON Crack Graph, Table, Schema, DevTools) ---------- */
  renderJsonGraphView(data, subKind = "json") {
    const layout = buildJsonGraphLayout(data, { maxNodes: 64 });
    const nodeMap = new Map(layout.nodes.map(n => [n.id, n]));
    const edgesSvg = layout.edges.map(e => {
      const a = nodeMap.get(e.from);
      const b = nodeMap.get(e.to);
      if (!a || !b) return "";
      const x1 = a.x + a.w;
      const y1 = a.y + Math.min(26, a.h / 2);
      const x2 = b.x;
      const y2 = b.y + Math.min(26, b.h / 2);
      const cx = Math.round((x1 + x2) / 2);
      return `<path d="M ${x1} ${y1} C ${cx} ${y1}, ${cx} ${y2}, ${x2} ${y2}" fill="none" stroke="var(--border-strong)" stroke-width="1.6"/>`;
    }).join("");

    const nodesHtml = layout.nodes.map(n => {
      const rowsHtml = n.rows.map(r => `
        <div class="jg-row">
          <span class="jg-k">${escapeXml(r.k)}</span>
          <span class="jg-v ${r.isRef ? "is-ref" : ""}">${escapeXml(String(r.v).slice(0, 36))}</span>
        </div>
      `).join("");
      return `<div class="json-graph-node kind-${n.kind}" data-json-path="${escapeXml(n.path)}" style="left:${n.x}px;top:${n.y}px;width:${n.w}px;" title="点击复制 JSONPath: ${escapeXml(n.path)}">
        <div class="jg-head">
          <span class="jg-title">${escapeXml(n.label)}</span>
          <span class="jg-kind">${n.kind === "array" ? "[]" : n.kind === "object" ? "{}" : "val"}</span>
        </div>
        <div class="jg-body">${rowsHtml}</div>
      </div>`;
    }).join("");

    const pct = Math.round((this.state.jsonGraphZoom || 1) * 100);
    return `<div class="json-graph-wrap" contenteditable="false">
      <div class="json-graph-toolbar">
        <span style="font-size:11.5px;color:var(--ink-secondary);">节点关系图 · ${layout.nodes.length} 节点${layout.truncated ? "（大文件显示前 64 个核心节点）" : ""} · 点击任意卡片即复制 JSONPath</span>
        <div style="display:flex;align-items:center;gap:4px;">
          <button type="button" class="struct-pill-btn" data-json-graph-zoom="out">−</button>
          <span id="json-graph-zoom-pct" style="font-family:var(--font-mono);font-size:11px;min-width:38px;text-align:center;">${pct}%</span>
          <button type="button" class="struct-pill-btn" data-json-graph-zoom="in">+</button>
          <button type="button" class="struct-pill-btn" data-json-graph-zoom="reset">重置</button>
        </div>
      </div>
      <div class="json-graph-viewport">
        <div class="json-graph-stage" style="width:${layout.width}px;height:${layout.height}px;transform:scale(${this.state.jsonGraphZoom || 1});">
          <svg class="json-graph-svg" width="${layout.width}" height="${layout.height}">${edgesSvg}</svg>
          ${nodesHtml}
        </div>
      </div>
    </div>`;
  },

  renderJsonTableView(data) {
    const tbl = extractJsonTableData(data);
    let rows = [...tbl.rows];
    const col = this.state.jsonTableSortCol;
    if (col >= 0 && col < tbl.columns.length) {
      const asc = this.state.jsonTableSortAsc ? 1 : -1;
      rows.sort((a, b) => {
        const va = a[col], vb = b[col];
        const na = Number(va), nb = Number(vb);
        if (Number.isFinite(na) && Number.isFinite(nb) && String(va) !== "" && String(vb) !== "") return (na - nb) * asc;
        return String(va ?? "").localeCompare(String(vb ?? ""), "zh-CN") * asc;
      });
    }
    const q = (this.state.jsonTableSearch || "").trim().toLowerCase();
    const theadHtml = tbl.columns.map((c, idx) => {
      const arrow = col === idx ? (this.state.jsonTableSortAsc ? " ▲" : " ▼") : "";
      return `<th data-json-table-sort="${idx}" title="点击按此列排序">${escapeXml(c)}${arrow}</th>`;
    }).join("");
    const tbodyHtml = rows.map(r => {
      const textJoin = r.join(" ").toLowerCase();
      const hidden = q && !textJoin.includes(q) ? ' style="display:none;"' : "";
      return `<tr${hidden}>${r.map(v => `<td>${escapeXml(String(v ?? ""))}</td>`).join("")}</tr>`;
    }).join("");

    return `<div class="json-table-wrap" contenteditable="false">
      <div class="json-table-toolbar">
        <span style="font-size:11.5px;color:var(--ink-secondary);">数据源 <code>${escapeXml(tbl.sourcePath)}</code> · ${rows.length} 行 × ${tbl.columns.length} 列</span>
        <input type="search" id="json-table-search" class="json-tree-filter-input" placeholder="筛选表格行..." value="${escapeXml(this.state.jsonTableSearch || "")}" />
        <button type="button" class="struct-pill-btn active" data-json-table-excel="1">导入 AirSheet 编辑</button>
      </div>
      <div class="json-table-scroll">
        <table class="json-data-table">
          <thead><tr>${theadHtml}</tr></thead>
          <tbody>${tbodyHtml}</tbody>
        </table>
      </div>
    </div>`;
  },

  _parseCurrentJsonForTools() {
    const raw = this.state.mode === "json" ? (this.mdTextarea?.value || "") : (this.state.jsonSource || "");
    const kind = this.state.structuredKind || "json";
    if (kind === "yaml") {
      try { return parseYamlToJson(raw); } catch (_) {}
    } else if (kind === "xml") {
      try { return parseXmlToJson(raw); } catch (_) {}
    } else if (kind === "conf") {
      try {
        const res = analyzeStructuredText(raw, "conf");
        if (res && res.ok && res.value !== undefined) return res.value;
      } catch (_) {}
      try { return parseTomlToJson(raw); } catch (_) {}
    }
    try {
      return JSON.parse(raw);
    } catch (_) {
      return repairBrokenJson(raw).value;
    }
  },

  _applyTransformedJsonText(nextText, nextKind = "json", toastMsg = "", nextExt = "") {
    this.pushUndoSnapshot();
    const extByKind = { json: ".json", yaml: ".yaml", xml: ".xml", conf: ".toml", sql: ".sql" };
    const titleByKind = { json: "JSON 源码", yaml: "YAML 源码", xml: "XML 源码", conf: "CONF 源码", sql: "SQL 源码" };
    this.mdTextarea.value = nextText;
    this.state.jsonSource = nextText;
    this.state.structuredKind = nextKind;
    this.state.structuredExt = nextExt || extByKind[nextKind] || this.state.structuredExt || ".json";
    this.state.sourceDirty = nextText !== this.state.originalSource;
    const kindSel = document.getElementById("struct-kind-select");
    if (kindSel) kindSel.value = nextKind;
    const hdrTitle = this.mdSplitPane?.querySelector?.(".md-pane-header > span");
    if (hdrTitle && titleByKind[nextKind]) hdrTitle.textContent = titleByKind[nextKind];
    this._sourceVersion++;
    this._parsedCache = null;
    this.renderStructuredPreview(nextText, { applyToTextarea: false });
    this.notifyChanged();
    if (toastMsg) showToast(toastMsg);
  },

  runJsonPathQuery(queryStr) {
    const q = String(queryStr || "").trim();
    const pill = document.getElementById("json-query-pill");
    const bar = document.getElementById("json-query-result-bar");
    const pre = document.getElementById("json-query-result-pre");
    if (!q) {
      if (pill) pill.textContent = "";
      if (bar) bar.style.display = "none";
      return;
    }
    try {
      const data = this._parseCurrentJsonForTools();
      const res = evaluateJsonPath(data, q);
      if (pill) {
        pill.textContent = `${res.matches.length} 项`;
        pill.classList.remove("is-err");
      }
      if (bar && pre) {
        const displayVal = res.matches.length === 1 ? res.matches[0] : res.matches;
        pre.textContent = JSON.stringify(displayVal, null, 2);
        bar.style.display = "flex";
      }
    } catch (err) {
      if (pill) {
        pill.textContent = "语法提示";
        pill.classList.add("is-err");
      }
      if (bar && pre) {
        pre.textContent = `JSONPath 查询提示：${err.message}`;
        bar.style.display = "flex";
      }
    }
  },

  repairCurrentJsonSource() {
    const raw = this.mdTextarea?.value || "";
    try {
      const { formatted, repaired } = repairBrokenJson(raw);
      this._applyTransformedJsonText(formatted, "json", repaired ? "已智能修复残缺 JSON 并完成 2 空格整理" : "JSON 语法已完全合法，已完成格式化", ".json");
    } catch (err) {
      showToast(`无法自动修复该 JSON：${err.message}`, "!");
    }
  },

  convertCurrentJsonTo(target) {
    const raw = this.mdTextarea?.value || "";
    try {
      let out = "";
      let nextKind = this.state.structuredKind;
      let nextExt = "";
      let label = "";
      if (target === "escape") {
        out = escapeJsonAsString(raw);
        nextKind = "json";
        nextExt = ".json";
        label = "已转义为 JSON 字符串";
      } else if (target === "unescape") {
        out = unescapeJsonString(raw);
        nextKind = "json";
        nextExt = ".json";
        label = "已反转义并还原为标准 JSON";
      } else if (target === "from-yaml") {
        out = JSON.stringify(parseYamlToJson(raw), null, 2);
        nextKind = "json";
        nextExt = ".json";
        label = "已将 YAML 解析转换为标准 JSON";
      } else if (target === "from-xml") {
        out = JSON.stringify(parseXmlToJson(raw), null, 2);
        nextKind = "json";
        nextExt = ".json";
        label = "已将 XML 解析转换为标准 JSON";
      } else if (target === "from-toml") {
        out = JSON.stringify(parseTomlToJson(raw), null, 2);
        nextKind = "json";
        nextExt = ".json";
        label = "已将 TOML/INI 解析转换为标准 JSON";
      } else if (target === "from-query") {
        out = JSON.stringify(parseQueryStringToJson(raw), null, 2);
        nextKind = "json";
        nextExt = ".json";
        label = "已将 URL Query 参数解析为 JSON";
      } else if (target === "from-jwt") {
        out = JSON.stringify(decodeJwtToken(raw), null, 2);
        nextKind = "json";
        nextExt = ".json";
        label = "已离线解码 JWT Header / Payload（零上传）";
      } else {
        const data = this._parseCurrentJsonForTools();
        if (target === "yaml") { out = jsonToYaml(data); nextKind = "yaml"; nextExt = ".yaml"; label = "已转换为 YAML 格式"; }
        else if (target === "xml") { out = jsonToXml(data, "root"); nextKind = "xml"; nextExt = ".xml"; label = "已转换为标准 XML 格式"; }
        else if (target === "toml") { out = jsonToToml(data); nextKind = "conf"; nextExt = ".toml"; label = "已转换为 TOML 配置格式"; }
      }
      if (!out) return;
      this._applyTransformedJsonText(out, nextKind, label, nextExt);
    } catch (err) {
      showToast(`格式转换失败：${err.message}`, "!");
    }
  },

  transformCurrentJson(action) {
    try {
      const data = this._parseCurrentJsonForTools();
      let next = data;
      let msg = "";
      if (action === "flatten") {
        next = flattenJsonObject(data);
        msg = "已将嵌套 JSON 扁平化为单层点分键（可随时「反扁平化」或「还原原文」）";
      } else if (action === "unflatten") {
        next = unflattenJsonObject(data);
        msg = "已将扁平键值对还原为嵌套 JSON 结构";
      } else if (action === "clean-nulls") {
        next = cleanJsonNullsAndEmpty(data);
        msg = "已一键清理所有 null、空字符串与空对象字段";
      } else if (action === "dedup-array") {
        const dedup = (v) => {
          if (Array.isArray(v)) {
            const seen = new Set();
            return v.map(dedup).filter(item => {
              const sig = JSON.stringify(item);
              if (seen.has(sig)) return false;
              seen.add(sig);
              return true;
            });
          }
          if (v && typeof v === "object") {
            const o = {};
            for (const [k, val] of Object.entries(v)) o[k] = dedup(val);
            return o;
          }
          return v;
        };
        next = dedup(data);
        msg = "已对 JSON 中所有数组执行深度去重";
      }
      this._applyTransformedJsonText(JSON.stringify(next, null, 2), "json", msg, ".json");
    } catch (err) {
      showToast(`JSON 转换失败：${err.message}`, "!");
    }
  },

  openJsonSchemaValidatorModal() {
    let draftSchema = "";
    try {
      draftSchema = generateCodeFromJson(this._parseCurrentJsonForTools(), "schema", this.state.title || "RootData");
    } catch (_) {
      draftSchema = JSON.stringify({ type: "object", required: [], properties: {} }, null, 2);
    }
    openModal({
      title: "JSON Schema 实时校验器",
      hideFooter: true,
      bodyHtml: `
        <div class="json-diff-modal">
          <label class="tab-group-field"><span>JSON Schema 规则（已基于当前数据自动推导模板，可直接编辑或粘贴自定义 Schema）</span>
            <textarea id="jval-schema" class="json-diff-ta" style="height:200px;" spellcheck="false">${escapeXml(draftSchema)}</textarea>
          </label>
          <div style="display:flex;align-items:center;justify-content:space-between;margin:10px 0;">
            <span id="jval-summary" style="font-size:12px;color:var(--ink-secondary);">点击「立即校验」检查当前 JSON 是否符合 Schema 约束</span>
            <button type="button" class="btn btn-sm btn-primary" id="jval-run">立即校验</button>
          </div>
          <div class="json-diff-results" id="jval-results"></div>
        </div>
      `,
      onMount: (body) => {
        const runValidate = () => {
          const sumEl = body.querySelector("#jval-summary");
          const resEl = body.querySelector("#jval-results");
          try {
            const data = this._parseCurrentJsonForTools();
            const schema = JSON.parse(body.querySelector("#jval-schema").value);
            const { valid, errors } = validateJsonAgainstSchema(data, schema);
            if (valid) {
              sumEl.textContent = "✓ 校验通过：当前 JSON 完全符合 Schema 定义（0 处错误）";
              resEl.innerHTML = `<div class="jdiff-zero">✓ Schema 校验 100% 通过</div>`;
            } else {
              sumEl.textContent = `✕ 检出 ${errors.length} 处 Schema 不匹配项`;
              resEl.innerHTML = errors.map(e => `
                <div class="jdiff-row is-removed"><span class="jdiff-badge">✕ 错误</span><span class="jdiff-path">${escapeXml(e.path)}</span><span class="jdiff-val">${escapeXml(e.message)}</span></div>
              `).join("");
            }
          } catch (err) {
            sumEl.textContent = `解析错误：${err.message}`;
            resEl.innerHTML = "";
          }
        };
        body.querySelector("#jval-run")?.addEventListener("click", runValidate);
        runValidate();
      }
    });
  },

  openJsonStatsModal() {
    try {
      const data = this._parseCurrentJsonForTools();
      const s = computeJsonStats(data);
      const kb = (s.byteSize / 1024).toFixed(2);
      openModal({
        title: "JSON 结构统计分析",
        hideFooter: true,
        bodyHtml: `
          <div class="stats-kpi-grid">
            <div class="stats-kpi-card"><div class="stats-kpi-v">${s.totalKeys.toLocaleString()}</div><div class="stats-kpi-l">总字段键数</div></div>
            <div class="stats-kpi-card"><div class="stats-kpi-v">${s.maxDepth}</div><div class="stats-kpi-l">最大嵌套深度</div></div>
            <div class="stats-kpi-card"><div class="stats-kpi-v">${s.objects}</div><div class="stats-kpi-l">对象数 {}</div></div>
            <div class="stats-kpi-card"><div class="stats-kpi-v">${s.arrays}</div><div class="stats-kpi-l">数组数 []</div></div>
            <div class="stats-kpi-card"><div class="stats-kpi-v">${s.primitives}</div><div class="stats-kpi-l">基础值数量</div></div>
            <div class="stats-kpi-card"><div class="stats-kpi-v">${s.nulls}</div><div class="stats-kpi-l">Null 空值数</div></div>
            <div class="stats-kpi-card"><div class="stats-kpi-v">${kb} KB</div><div class="stats-kpi-l">压缩体积 (UTF-8)</div></div>
          </div>
        `
      });
    } catch (err) {
      showToast(`无法统计（请先修复 JSON 语法）：${err.message}`, "!");
    }
  },

  openJsonCodeGenModal(target = "ts") {
    let code = "";
    const titles = {
      ts: "TypeScript Interface 生成器",
      go: "Go Struct (json tags) 生成器",
      python: "Python @dataclass 生成器",
      schema: "JSON Schema (Draft 2020-12) 生成器"
    };
    try {
      const data = this._parseCurrentJsonForTools();
      code = generateCodeFromJson(data, target, this.state.title || "RootData");
    } catch (err) {
      showToast(`生成代码失败（请先修复 JSON 语法）：${err.message}`, "!");
      return;
    }

    openModal({
      title: titles[target] || "代码生成器",
      hideFooter: true,
      bodyHtml: `
        <div class="codegen-modal-wrap">
          <div class="codegen-lang-tabs">
            <button type="button" class="btn btn-sm ${target === "ts" ? "btn-primary" : ""}" data-cg-lang="ts">TypeScript</button>
            <button type="button" class="btn btn-sm ${target === "go" ? "btn-primary" : ""}" data-cg-lang="go">Go Struct</button>
            <button type="button" class="btn btn-sm ${target === "python" ? "btn-primary" : ""}" data-cg-lang="python">Python</button>
            <button type="button" class="btn btn-sm ${target === "schema" ? "btn-primary" : ""}" data-cg-lang="schema">JSON Schema</button>
            <button type="button" class="btn btn-sm btn-primary" id="cg-copy-btn" style="margin-left:auto;">复制代码</button>
          </div>
          <pre class="codegen-pre" id="cg-code-pre">${escapeXml(code)}</pre>
        </div>
      `,
      onMount: (body) => {
        const pre = body.querySelector("#cg-code-pre");
        body.querySelectorAll("[data-cg-lang]").forEach(btn => {
          btn.addEventListener("click", () => {
            const lang = btn.getAttribute("data-cg-lang");
            body.querySelectorAll("[data-cg-lang]").forEach(b => b.classList.toggle("btn-primary", b === btn));
            try {
              pre.textContent = generateCodeFromJson(this._parseCurrentJsonForTools(), lang, this.state.title || "RootData");
            } catch (_) {}
          });
        });
        body.querySelector("#cg-copy-btn")?.addEventListener("click", async () => {
          try {
            await navigator.clipboard.writeText(pre.textContent || "");
            showToast("已复制生成的代码到剪贴板");
          } catch (_) {}
        });
      }
    });
  },

  openJsonDiffModal() {
    let leftJson = "";
    try {
      leftJson = JSON.stringify(this._parseCurrentJsonForTools(), null, 2);
    } catch (_) {
      leftJson = this.mdTextarea?.value || "{}";
    }

    openModal({
      title: "JSON 语义差异对比（Semantic Diff）",
      hideFooter: true,
      bodyHtml: `
        <div class="json-diff-modal">
          <div class="json-diff-inputs">
            <div>
              <label class="tab-group-field"><span>基准 JSON（当前文档）</span>
                <textarea id="jdiff-left" class="json-diff-ta" spellcheck="false">${escapeXml(leftJson)}</textarea>
              </label>
            </div>
            <div>
              <label class="tab-group-field"><span>对比 JSON（粘贴新版本数据）</span>
                <textarea id="jdiff-right" class="json-diff-ta" spellcheck="false" placeholder="在此粘贴待对比的 JSON...">${escapeXml(leftJson)}</textarea>
              </label>
            </div>
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;margin:10px 0;">
            <span id="jdiff-summary" style="font-size:12px;color:var(--ink-secondary);">点击「开始对比」自动高亮新增 / 删除 / 变更字段</span>
            <button type="button" class="btn btn-sm btn-primary" id="jdiff-run-btn">开始语义对比</button>
          </div>
          <div class="json-diff-results" id="jdiff-results"></div>
        </div>
      `,
      onMount: (body) => {
        const runDiff = () => {
          const sumEl = body.querySelector("#jdiff-summary");
          const resEl = body.querySelector("#jdiff-results");
          try {
            const a = repairBrokenJson(body.querySelector("#jdiff-left").value).value;
            const b = repairBrokenJson(body.querySelector("#jdiff-right").value).value;
            const { diffs, summary } = computeJsonSemanticDiff(a, b);
            if (summary.total === 0) {
              sumEl.textContent = "✓ 两份 JSON 结构与数值完全一致（0 处差异）";
              resEl.innerHTML = `<div class="jdiff-zero">完全一致</div>`;
              return;
            }
            sumEl.textContent = `共发现 ${summary.total} 处差异：+${summary.added} 新增 · -${summary.removed} 删除 · ~${summary.changed} 修改`;
            resEl.innerHTML = diffs.slice(0, 200).map(d => {
              const badge = d.type === "added" ? "+ 新增" : (d.type === "removed" ? "- 删除" : "~ 修改");
              const detail = d.type === "added"
                ? `<code>${escapeXml(JSON.stringify(d.after))}</code>`
                : d.type === "removed"
                  ? `<del>${escapeXml(JSON.stringify(d.before))}</del>`
                  : `<del>${escapeXml(JSON.stringify(d.before))}</del> → <code>${escapeXml(JSON.stringify(d.after))}</code>`;
              return `<div class="jdiff-row is-${d.type}"><span class="jdiff-badge">${badge}</span><span class="jdiff-path">${escapeXml(d.path)}</span><span class="jdiff-val">${detail}</span></div>`;
            }).join("");
          } catch (err) {
            sumEl.textContent = `解析失败：${err.message}`;
            resEl.innerHTML = "";
          }
        };
        body.querySelector("#jdiff-run-btn")?.addEventListener("click", runDiff);
      }
    });
  },

  /* ---------- Notion-Style / Slash Command Palette in Word ---------- */
  _getSlashCatalog() {
    return [
      { id: "h1", label: "大标题 (H1)", kw: "h1 heading title 标题", badge: "H1" },
      { id: "h2", label: "章节标题 (H2)", kw: "h2 heading 章节 标题", badge: "H2" },
      { id: "h3", label: "小节标题 (H3)", kw: "h3 heading 小节 标题", badge: "H3" },
      { id: "callout-note", label: "蓝色信息提示卡片 (Callout)", kw: "callout note card 提示 卡片", badge: "💡" },
      { id: "callout-tip", label: "翡翠要点提示卡片 (Tip)", kw: "callout tip 技巧 卡片", badge: "✓" },
      { id: "callout-warn", label: "琥珀风险提醒卡片 (Warning)", kw: "callout warn warning 提醒 警示", badge: "!" },
      { id: "toggle", label: "折叠详情块 (Notion Toggle)", kw: "toggle details collapse 折叠 展开", badge: "▸" },
      { id: "cols2", label: "双栏内容卡片 (2 Columns)", kw: "columns cols 2栏 双栏 卡片", badge: "▯▯" },
      { id: "cols3", label: "三栏内容卡片 (3 Columns)", kw: "columns cols 3栏 三栏 卡片", badge: "▯▯▯" },
      { id: "status", label: "可点击状态徽章胶囊", kw: "status pill badge 状态 标签", badge: "●" },
      { id: "table", label: "插入商业表格", kw: "table tbl 表格", badge: "⊞" },
      { id: "threeline", label: "插入学术三线表", kw: "threeline table 三线表", badge: "≡" },
      { id: "checklist", label: "插入待办清单 (Checklist)", kw: "todo check list 待办 清单", badge: "☑" },
      { id: "toc", label: "插入自动同步目录 (TOC)", kw: "toc outline 目录", badge: "§" },
      { id: "var", label: "插入模板变量 {{变量}}", kw: "var merge template 变量 邮件合并", badge: "{}" },
      { id: "code", label: "插入代码块", kw: "code 代码", badge: "</>" },
      { id: "quote", label: "插入引文块", kw: "quote blockquote 引文", badge: "❝" },
      { id: "hr", label: "插入水平分隔线", kw: "hr divider line 分隔线", badge: "—" },
      { id: "footnote", label: "插入自动编号脚注 [1]", kw: "footnote 脚注", badge: "[1]" },
      { id: "date", label: "插入今日日期", kw: "date time today 日期", badge: "📅" }
    ];
  },

  _detectSlashTrigger() {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) { this.closeSlashMenu(); return; }
    const range = sel.getRangeAt(0);
    const node = range.startContainer;
    if (!node || node.nodeType !== 3 || !this.editor.contains(node)) { this.closeSlashMenu(); return; }
    const before = node.textContent.slice(0, range.startOffset);
    const m = /(?:^|\s)\/([a-zA-Z0-9\u4e00-\u9fa5_-]{0,16})$/.exec(before);
    if (!m) { this.closeSlashMenu(); return; }
    const query = (m[1] || "").toLowerCase();
    const all = this._getSlashCatalog();
    this._slashItems = all.filter(it => !query || `${it.label} ${it.kw}`.toLowerCase().includes(query));
    if (!this._slashItems.length) { this.closeSlashMenu(); return; }
    this._slashIdx = 0;
    this._slashOpen = true;
    this._slashMatchLen = m[1].length + 1; // "/" + query
    this._renderSlashMenuList();

    const rect = range.getBoundingClientRect();
    const menu = this.slashMenuEl;
    if (menu) {
      menu.classList.add("open");
      const left = Math.min(window.innerWidth - 260, Math.max(12, rect.left || 240));
      const top = Math.min(window.innerHeight - 280, Math.max(80, (rect.bottom || 220) + 6));
      menu.style.left = `${left}px`;
      menu.style.top = `${top}px`;
    }
  },

  _renderSlashMenuList() {
    if (!this.slashMenuEl) return;
    this.slashMenuEl.innerHTML = `<div class="slash-head">快捷插入块（↑↓ 选择 · Enter 确认）</div>` +
      this._slashItems.map((it, i) => `
        <button type="button" class="slash-item ${i === this._slashIdx ? "selected" : ""}" data-slash-cmd="${it.id}">
          <span class="slash-badge">${escapeXml(it.badge)}</span>
          <span class="slash-label">${escapeXml(it.label)}</span>
        </button>
      `).join("");
  },

  closeSlashMenu() {
    this._slashOpen = false;
    this.slashMenuEl?.classList.remove("open");
  },

  executeSlashCommand(cmdId) {
    // Delete the typed "/query" trigger text cleanly first
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && this._slashMatchLen > 0) {
      const r = sel.getRangeAt(0);
      if (r.startContainer?.nodeType === 3 && r.startOffset >= this._slashMatchLen) {
        const del = document.createRange();
        del.setStart(r.startContainer, r.startOffset - this._slashMatchLen);
        del.setEnd(r.startContainer, r.startOffset);
        del.deleteContents();
      }
    }
    this.closeSlashMenu();
    this.editor?.focus();
    if (cmdId === "h1") document.execCommand("formatBlock", false, "H1");
    else if (cmdId === "h2") document.execCommand("formatBlock", false, "H2");
    else if (cmdId === "h3") document.execCommand("formatBlock", false, "H3");
    else if (cmdId === "quote") document.execCommand("formatBlock", false, "BLOCKQUOTE");
    else if (cmdId === "callout-note") this.insertWordCallout("note");
    else if (cmdId === "callout-tip") this.insertWordCallout("tip");
    else if (cmdId === "callout-warn") this.insertWordCallout("warning");
    else if (cmdId === "toggle") this.insertWordToggleBlock();
    else if (cmdId === "cols2") this.insertWordColumnCards(2);
    else if (cmdId === "cols3") this.insertWordColumnCards(3);
    else if (cmdId === "status") this.insertWordStatusPill();
    else if (cmdId === "toc") this.insertOrUpdatePrintableToc(true);
    else if (cmdId === "var") this.insertTemplateVariable();
    else if (cmdId === "table") this.insertTable(false);
    else if (cmdId === "threeline") this.insertTable(true);
    else if (cmdId === "checklist") document.getElementById("word-btn-checklist")?.click();
    else if (cmdId === "code") document.getElementById("word-btn-codeblock")?.click();
    else if (cmdId === "hr") document.getElementById("word-btn-hr")?.click();
    else if (cmdId === "footnote") this.insertFootnote();
    else if (cmdId === "date") document.getElementById("word-btn-datetime")?.click();
    this.syncFromWysiwyg();
  },

  notifyChanged() {
    if (this.onChangeCallback) this.onChangeCallback();
  }
};
