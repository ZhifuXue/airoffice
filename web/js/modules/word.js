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
  buildOfficeFontSizeOptionsHtml
} from "../core/ooxml_common.js";
import { showToast, openModal } from "../core/vault.js";

export const WordStudio = {
  state: {
    title: "未命名轻氧文档",
    mode: "wysiwyg", // 'wysiwyg' | 'split-md' | 'raw-md' | 'json' (structured JSON/SQL/YAML/XML/CONF)
    fluidLayout: false,
    indent2em: false,
    coverSkipPageNum: false,
    autoNumbered: false,
    lockedFont: "sans",
    watermark: "",
    headerLeft: "AIROFFICE · AIRDOC",
    headerRight: "2027 EDITION",
    comments: [],
    painterStyle: null,
    jsonSource: "",
    structuredKind: "json", // 'json' | 'sql' | 'yaml' | 'xml' | 'conf'
    structuredExt: ".json",
    structuredView: "tree", // 'tree' | 'pretty'
    structuredFullscreen: false,
    originalSource: "",
    sourceDirty: false,
    splitWidthPx: 0,
    pageOrientation: "portrait",
    pageMargin: "standard"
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

  init(onChange, onSendToExcel = null) {
    this.onChangeCallback = onChange;
    this.onSendToExcelCallback = onSendToExcel;
    this.editor = document.getElementById("word-editor");
    this.mdTextarea = document.getElementById("word-md-source");
    this.mdSplitPane = document.getElementById("word-md-pane");
    this.splitResizer = document.getElementById("word-split-resizer");
    this.outlineEl = document.getElementById("word-outline-list");
    this.commentsEl = document.getElementById("word-comments-list");
    this.paperEl = document.getElementById("word-paper");
    this.watermarkEl = document.getElementById("word-watermark-layer");
    this.floatingPill = document.getElementById("word-floating-pill");
    this.tableBarEl = document.getElementById("word-table-quickbar");
    this.jsonBarEl = document.getElementById("word-json-quickbar");
    this.bigTextBarEl = document.getElementById("word-bigtext-bar");

    this.bindToolbar();
    this.bindEditorEvents();
    this.initSplitResizer();
    this.refreshOutlineAndStats();
  },

  bindToolbar() {
    const blockSel = document.getElementById("word-block-select");
    if (blockSel) {
      blockSel.onchange = () => {
        const val = blockSel.value;
        this.editor.focus();
        document.execCommand("formatBlock", false, val === "blockquote" ? "BLOCKQUOTE" : val.toUpperCase());
        this.syncFromWysiwyg();
      };
    }

    // Full MS Office / WPS Font Picker & Font Lock (applies to selection if any, or locks global doc font!)
    const fontSel = document.getElementById("word-font-select");
    if (fontSel) {
      fontSel.innerHTML = buildOfficeFontOptionsHtml(this.state.lockedFont || "DengXian");
      fontSel.onchange = () => {
        const val = fontSel.value;
        const cssStack = resolveOfficeFontCss(val);
        const entry = lookupOfficeFont(val);
        const dispName = entry ? entry.label.split(" ")[0] : val;
        const sel = window.getSelection();
        const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && this.editor.contains(sel.getRangeAt(0).commonAncestorContainer);
        if (hasSelection) {
          this.applyInlineStyle("fontFamily", cssStack);
          showToast(`已将选中文字设为 Office 字体「${dispName}」`);
        } else {
          this.state.lockedFont = val;
          this.paperEl.style.fontFamily = cssStack;
          this.editor.style.fontFamily = cssStack;
          showToast(`已全局锁定 Office 字体「${dispName}」：回车换行与导出 DOCX/PDF 100% 保持一致`);
        }
      };
    }

    const sizeSel = document.getElementById("word-fontsize-select");
    if (sizeSel) {
      sizeSel.innerHTML = buildOfficeFontSizeOptionsHtml(10.5, "pt", true);
      sizeSel.onchange = () => {
        const sel = window.getSelection();
        const hasSelection = sel && sel.rangeCount > 0 && !sel.isCollapsed && this.editor.contains(sel.getRangeAt(0).commonAncestorContainer);
        if (hasSelection) {
          this.applyInlineStyle("fontSize", sizeSel.value);
        } else {
          this.editor.style.fontSize = sizeSel.value;
          showToast(`正文默认字号已设为 ${sizeSel.options[sizeSel.selectedIndex]?.text || sizeSel.value}`);
        }
      };
    }

    const lhSel = document.getElementById("word-lineheight-select");
    if (lhSel) {
      lhSel.onchange = () => {
        this.editor.style.lineHeight = lhSel.value;
        showToast(`行距已调整为 ${lhSel.value} 倍`);
      };
    }

    document.querySelectorAll("[data-word-cmd]").forEach(btn => {
      btn.onclick = () => {
        const cmd = btn.getAttribute("data-word-cmd");
        this.editor.focus();
        document.execCommand(cmd, false, null);
        this.syncFromWysiwyg();
      };
    });

    document.getElementById("word-forecolor")?.addEventListener("input", (e) => {
      this.editor.focus();
      document.execCommand("foreColor", false, e.target.value);
      this.syncFromWysiwyg();
    });
    document.getElementById("word-hilitecolor")?.addEventListener("input", (e) => {
      this.editor.focus();
      document.execCommand("hiliteColor", false, e.target.value);
      this.syncFromWysiwyg();
    });

    // Format Painter (格式刷 — copies exact Office fontFamily too!)
    const painterBtn = document.getElementById("word-btn-painter");
    if (painterBtn) {
      painterBtn.onclick = () => {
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
          painterBtn.classList.add("active");
          showToast("格式刷已取样（含字体/字号/颜色）：框选目标文字即可刷入样式");
        } else {
          this.state.painterStyle = { fontWeight: "700", color: "#1f4b8f" };
          painterBtn.classList.add("active");
          showToast("格式刷已就绪：框选文字即可应用重点样式");
        }
      };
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

    // Tables & Contextual Smart Table Quick-Bar (Solves Rant: "Tables in Word are awful!")
    document.getElementById("word-btn-table")?.addEventListener("click", () => this.insertTable(false));
    document.getElementById("word-btn-threeline-table")?.addEventListener("click", () => this.insertTable(true));
    document.getElementById("word-tbl-add-row")?.addEventListener("click", () => this.modifyActiveTable("add-row"));
    document.getElementById("word-tbl-add-col")?.addEventListener("click", () => this.modifyActiveTable("add-col"));
    document.getElementById("word-tbl-del-row")?.addEventListener("click", () => this.modifyActiveTable("del-row"));
    document.getElementById("word-tbl-autofit")?.addEventListener("click", () => this.modifyActiveTable("autofit"));
    document.getElementById("word-tbl-style")?.addEventListener("click", () => this.modifyActiveTable("toggle-style"));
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
    this.editor.addEventListener("input", () => {
      const approxNodes = this.editor.childElementCount || 0;
      const delay = approxNodes < 120 ? 0 : approxNodes < 600 ? 140 : 280;
      if (this._wysiwygInputTimer) clearTimeout(this._wysiwygInputTimer);
      if (delay === 0) {
        this.syncFromWysiwyg();
      } else {
        this._wysiwygInputTimer = setTimeout(() => {
          this._wysiwygInputTimer = null;
          this.syncFromWysiwyg();
        }, delay);
      }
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
        this.editor.innerHTML = markdownToHtml(val);
        this.repairBrokenImages();
      }
      this.refreshOutlineAndStats();
      this.notifyChanged();
    };

    this.mdTextarea.addEventListener("input", () => {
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

    // Detect table click, Smart Figure, Mermaid toggle, Lazy Tree Load-More, and Structured Preview header actions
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

      const cell = e.target.closest("td, th");
      const tbl = e.target.closest("table");
      if (tbl && !tbl.classList.contains("bigtext-viewer-table")) {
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
        fig.setAttribute("data-layout", layoutAttr);
        if (layoutAttr === "left" || layoutAttr === "right") fig.style.width = "46%";
        else if (layoutAttr === "center") fig.style.width = "82%";
        showToast(`图卡已锁定为「${layoutAttr}」确定性布局，周围文字绝不崩坏`);
        this.notifyChanged();
      } else if (fig && widthAttr) {
        fig.style.width = widthAttr;
        showToast(`图卡宽度已精确设为 ${widthAttr}`);
        this.notifyChanged();
      }
    });

    // Fix UX loophole: Tab/Shift+Tab inside editor navigates table cells or inserts clean 2-space indent instead of jumping focus away
    this.editor.addEventListener("keydown", (e) => {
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
      document.execCommand("insertText", false, "  ");
    });

    // Fix UX loophole: Tab inside Markdown / JSON / SQL source textarea inserts 2 spaces cleanly
    this.mdTextarea.addEventListener("keydown", (e) => {
      if (e.key !== "Tab") return;
      e.preventDefault();
      const start = this.mdTextarea.selectionStart;
      const end = this.mdTextarea.selectionEnd;
      const val = this.mdTextarea.value;
      this.mdTextarea.value = val.slice(0, start) + "  " + val.slice(end);
      this.mdTextarea.selectionStart = this.mdTextarea.selectionEnd = start + 2;
      this.mdTextarea.dispatchEvent(new Event("input", { bubbles: true }));
    });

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
      if (!sel || sel.isCollapsed || !this.editor.contains(sel.anchorNode)) {
        this.floatingPill?.classList.remove("visible");
        return;
      }

      if (this.state.painterStyle) {
        this.applyInlineStyleObj(this.state.painterStyle);
        this.state.painterStyle = null;
        document.getElementById("word-btn-painter")?.classList.remove("active");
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

    // Smart Clean & Zero-Freeze Large Paste (handles huge plain text, bloated Word/Web HTML & Markdown!)
    this.editor.addEventListener("paste", (e) => {
      if (this.state.mode === "json") return;
      const text = e.clipboardData?.getData("text/plain") || "";
      const html = e.clipboardData?.getData("text/html") || "";
      const hasInlineImg = /<img\b/i.test(html);

      // 1. Markdown auto-render on moderate pastes
      if (text && text.length <= 250_000 && text.includes("# ") && (text.includes("\n## ") || text.includes("| --- |"))) {
        e.preventDefault();
        this.insertHtmlAtEndOrSelection(markdownToHtml(text));
        showToast("检测到 Markdown 语法，已自动渲染为高定排版");
        return;
      }

      // 2. Large paste fast-path (> 12KB plain text or > 40KB dirty HTML without images): bypass slow contenteditable parser!
      if (text.length > 12_000 || (html.length > 40_000 && !hasInlineImg && text.length > 0)) {
        e.preventDefault();
        if (text.length > 250_000 && (this.editor.textContent || "").trim().length < 200) {
          this.renderLargeDocumentChunked("txt", text, 120_000);
          this.refreshOutlineAndStats();
          this.notifyChanged();
          showToast(`⚡ 已极速分段粘贴 ${(text.length / 1024).toFixed(0)} KB 大文本（零卡顿，导出保留 100% 完整内容）`);
          return;
        }
        this.insertLargePlainTextFast(text);
        showToast(`⚡ 已极速无损粘贴 ${(text.length / 1024).toFixed(1)} KB 大文本（已自动清除冗余富文本垃圾标签）`);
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

  /* Solves Rant #19: Effortless 1-click Table Row/Col/AutoFit/Style manipulation! */
  modifyActiveTable(action) {
    const tbl = (this.activeTableEl && this.editor.contains(this.activeTableEl))
      ? this.activeTableEl
      : this.editor.querySelector("table");
    if (!tbl) {
      showToast("当前文档暂无表格，请先点击「商业表」或「学术三线表」插入", "i");
      return;
    }
    this.activeTableEl = tbl;
    const firstRow = tbl.querySelector("tr");
    const colCount = firstRow ? firstRow.children.length : 3;

    if (action === "add-row") {
      const tbody = tbl.querySelector("tbody") || tbl;
      const tr = document.createElement("tr");
      for (let i = 0; i < colCount; i++) {
        const td = document.createElement("td");
        td.textContent = `新增单元格 ${i + 1}`;
        tr.appendChild(td);
      }
      const refRow = this.activeCellEl?.closest("tr");
      if (refRow && refRow.parentElement === tbody) refRow.insertAdjacentElement("afterend", tr);
      else tbody.appendChild(tr);
      showToast("已在下方插入新行");
    } else if (action === "add-col") {
      const targetIdx = this.activeCellEl ? Array.from(this.activeCellEl.parentElement.children).indexOf(this.activeCellEl) : colCount - 1;
      tbl.querySelectorAll("tr").forEach((tr, rIdx) => {
        const isHdr = tr.parentElement?.tagName === "THEAD" || (rIdx === 0 && tr.querySelector("th"));
        const cell = document.createElement(isHdr ? "th" : "td");
        cell.textContent = isHdr ? "新增列" : "—";
        const ref = tr.children[Math.max(0, targetIdx)];
        if (ref) ref.insertAdjacentElement("afterend", cell);
        else tr.appendChild(cell);
      });
      showToast("已在右侧插入新列");
    } else if (action === "del-row") {
      const bodyRows = tbl.querySelectorAll("tbody tr");
      if (bodyRows.length <= 1) {
        showToast("至少保留一行数据行", "i");
        return;
      }
      const targetTr = (this.activeCellEl?.closest("tbody tr")) || bodyRows[bodyRows.length - 1];
      targetTr.remove();
      showToast("已删除当前数据行");
    } else if (action === "autofit") {
      const pct = (100 / Math.max(1, tbl.querySelector("tr")?.children.length || 1)).toFixed(2) + "%";
      tbl.style.tableLayout = "fixed";
      tbl.style.width = "100%";
      tbl.querySelectorAll("th, td").forEach(c => {
        c.style.width = pct;
        c.style.overflowWrap = "anywhere";
      });
      showToast("已一键均分自适应列宽（长文本与网址自动折行，绝不撑爆页边距！）");
    } else if (action === "toggle-style") {
      if (tbl.classList.contains("three-line-table")) {
        tbl.classList.remove("three-line-table");
        tbl.classList.add("zebra-table");
        showToast("已切换为「斑马纹现代商业表」");
      } else {
        tbl.classList.remove("zebra-table");
        tbl.classList.add("three-line-table");
        showToast("已切换为「国标学术三线表」（跨页打印自动重复表头）");
      }
    }
    this.syncFromWysiwyg();
  },

  setMode(mode, { silent = false, skipRender = false, allowEmpty = false } = {}) {
    this.clearFindHighlights();
    const prevMode = this.state.mode;
    this.state.mode = mode;
    const studioEl = document.getElementById("studio-word");
    studioEl?.classList.toggle("split-md-active", mode === "split-md");
    studioEl?.classList.toggle("structured-active", mode === "json");
    if (mode !== "json" && this.state.structuredFullscreen) {
      this.toggleStructuredFullscreen(false);
    }

    const modeLabels = { wysiwyg: "富文本", "split-md": "MD分屏", "raw-md": "MD源码", json: "结构化" };
    const modeLblEl = document.getElementById("word-mode-label");
    if (modeLblEl) modeLblEl.textContent = modeLabels[mode] || "富文本";

    document.querySelectorAll("[data-word-mode]").forEach(b => {
      b.classList.toggle("active", b.getAttribute("data-word-mode") === mode);
    });
    this.jsonBarEl?.classList.toggle("open", mode === "json");
    if (mode === "json") this.tableBarEl?.classList.remove("open");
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
            version: "1.6.0",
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
      if (prevMode !== "json") {
        this.mdTextarea.value = this._largeDocState?.fullText ?? htmlToMarkdown(this.editor);
      }
      this.mdSplitPane.style.display = "flex";
      this.mdSplitPane.style.flex = "0 0 auto";
      this.mdSplitPane.style.width = this.state.splitWidthPx > 0 ? `${this.state.splitWidthPx}px` : "46%";
      this.paperEl.parentElement.style.display = "block";
      if (!silent) showToast("已开启 Markdown 分屏");
    } else if (mode === "raw-md") {
      if (paneHeaderTitle) paneHeaderTitle.textContent = "Markdown 源码";
      if (prevMode !== "json") {
        this.mdTextarea.value = this._largeDocState?.fullText ?? htmlToMarkdown(this.editor);
      }
      this.mdSplitPane.style.display = "flex";
      this.mdSplitPane.style.flex = "1 1 auto";
      this.mdSplitPane.style.width = "";
      this.paperEl.parentElement.style.display = "none";
      if (!silent) showToast("已切换 Markdown 源码");
    } else {
      if (prevMode === "split-md" || prevMode === "raw-md") {
        const mdVal = this.mdTextarea.value;
        if (mdVal.length > 250_000) {
          this.renderLargeDocumentChunked("md", mdVal, 120_000);
        } else {
          this._largeDocState = null;
          this.editor.innerHTML = markdownToHtml(mdVal);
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
    if (view !== "tree" && view !== "pretty") return;
    this.state.structuredView = view;
    this.renderStructuredPreview(this.mdTextarea.value, { applyToTextarea: false });
  },

  restoreOriginalSource() {
    if (!this.state.originalSource && this.state.originalSource !== "") return;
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

    const isTree = this.state.structuredView === "tree";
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
      // Cache parsed AST/value so toggling Tree <-> Pretty or clicking Load More is instant (<15ms)!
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
        ? `<button type="button" class="struct-pill-btn" data-tree-expand="all">展开全部</button><button type="button" class="struct-pill-btn" data-tree-expand="none">全部折叠</button>`
        : "";
      const headerHtml = `<div class="struct-preview-header" contenteditable="false">
        <div class="struct-preview-header-group">
          <strong style="color:var(--mod-word);">${escapeXml(res.subKind.toUpperCase())} 结构化预览</strong>
          <button type="button" class="struct-pill-btn ${isTree ? "active" : ""}" data-struct-view="tree">🌳 折叠结构树</button>
          <button type="button" class="struct-pill-btn ${!isTree ? "active" : ""}" data-struct-view="pretty">🎨 语法高亮</button>
          ${treeControls}
        </div>
        <div class="struct-preview-header-group">
          <span style="color:var(--ink-tertiary);font-size:11px;">${this.state.sourceDirty ? "已按用户编辑实时同步" : "🔒 只读结构化展示 · 原文件零改动"}</span>
          <button type="button" class="struct-pill-btn active" data-toggle-struct-fs="1">${fsLabel}</button>
        </div>
      </div>`;

      const prettyMoreBar = !isTree && res.highlightTruncated
        ? `<div class="large-chunk-banner" contenteditable="false">
            <span>⚡ 大文件极速高亮：当前显示前 ${res.highlightedChars.toLocaleString()} / ${res.totalHighlightChars.toLocaleString()} 字符（左侧原文 100% 完整）</span>
            <span>
              <button type="button" class="struct-pill-btn active" data-pretty-more="chunk">继续加载 +250 KB</button>
              <button type="button" class="struct-pill-btn" data-pretty-more="all">加载全部高亮</button>
            </span>
          </div>`
        : "";

      const bodyHtml = isTree
        ? res.treeHtml
        : `<pre class="json-pretty-pre" contenteditable="false">${res.highlightedHtml}</pre>${prettyMoreBar}`;
      this.editor.innerHTML = headerHtml + bodyHtml;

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
      ".conf": "text/plain;charset=utf-8"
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
    this.exitBigTextMode();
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
    this.syncFromWysiwyg();
  },

  insertHtmlAtEndOrSelection(html) {
    this.editor.focus();
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && this.editor.contains(sel.anchorNode)) {
      document.execCommand("insertHTML", false, html);
    } else {
      this.editor.insertAdjacentHTML("beforeend", html);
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
      this.editor.insertAdjacentHTML("afterbegin", `<div class="word-toc-box" contenteditable="false">${inner}</div>`);
      showToast("已插入实时自动同步目录（修改正文标题将自动更新，永不脱节）");
    }
  },

  oneClickCleanTypography() {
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

  /* ---------- Practical Office Word Tools: Page Setup, Hyperlink, Word Count, Case Convert ---------- */
  openPageSetupModal() {
    openModal({
      title: "页面设置",
      bodyHtml: `
        <div class="dialog-field">
          <label>纸张方向</label>
          <select id="ps-orient" class="dialog-input">
            <option value="portrait" ${this.state.pageOrientation === "portrait" ? "selected" : ""}>A4 纵向（标准文档）</option>
            <option value="landscape" ${this.state.pageOrientation === "landscape" ? "selected" : ""}>A4 横向（宽表格 / 报表）</option>
          </select>
        </div>
        <div class="dialog-field">
          <label>页边距</label>
          <select id="ps-margin" class="dialog-input">
            <option value="standard" ${this.state.pageMargin === "standard" ? "selected" : ""}>标准边距</option>
            <option value="narrow" ${this.state.pageMargin === "narrow" ? "selected" : ""}>窄边距（容纳更多内容）</option>
            <option value="wide" ${this.state.pageMargin === "wide" ? "selected" : ""}>宽边距（阅读 / 批注友好）</option>
          </select>
        </div>
      `,
      confirmText: "应用设置",
      onConfirm: () => {
        const orient = document.getElementById("ps-orient")?.value || "portrait";
        const margin = document.getElementById("ps-margin")?.value || "standard";
        this.state.pageOrientation = orient;
        this.state.pageMargin = margin;
        this.paperEl.classList.toggle("page-landscape", orient === "landscape");
        this.paperEl.classList.toggle("margin-narrow", margin === "narrow");
        this.paperEl.classList.toggle("margin-wide", margin === "wide");
        showToast(`页面已设为：${orient === "landscape" ? "横向" : "纵向"} · ${margin === "narrow" ? "窄边距" : margin === "wide" ? "宽边距" : "标准边距"}`);
        this.notifyChanged();
      }
    });
  },

  openLinkModal() {
    const selText = window.getSelection()?.toString().trim() || "";
    openModal({
      title: "插入超链接",
      bodyHtml: `
        <div class="dialog-field"><label>显示文字</label><input id="word-link-text" class="dialog-input" value="${escapeXml(selText || "参考链接")}"/></div>
        <div class="dialog-field"><label>链接地址 (URL)</label><input id="word-link-url" class="dialog-input" placeholder="https://example.com" value="https://"/></div>
      `,
      confirmText: "插入",
      onConfirm: () => {
        const text = document.getElementById("word-link-text")?.value.trim() || "链接";
        const url = document.getElementById("word-link-url")?.value.trim() || "";
        if (!url || url === "https://") { showToast("请输入有效链接地址", "!"); return; }
        this.insertHtmlAtEndOrSelection(`<a href="${escapeXml(url)}" target="_blank" rel="noopener" style="color:var(--mod-word);text-decoration:underline;">${escapeXml(text)}</a>`);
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
    const headings = this.editor ? this.editor.querySelectorAll("h1, h2, h3").length : 0;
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

  setWatermark(text) {
    this.state.watermark = text;
    if (!this.watermarkEl) return;
    this.watermarkEl.innerHTML = text ? Array(12).fill(`<span>${escapeXml(text)}</span>`).join("") : "";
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
      <div class="word-comment-card" data-cmt-id="${c.id}">
        <div style="display:flex;justify-content:space-between;color:var(--ink-tertiary);margin-bottom:4px;">
          <span>${c.time}</span>
          <button type="button" data-resolve-cmt="${c.id}" style="color:var(--status-ok);font-weight:600;font-size:11px;">✓ 解决</button>
        </div>
        <div style="font-size:11px;color:var(--ink-tertiary);margin-bottom:4px;border-left:2px solid var(--accent-gold);padding-left:6px;">“${escapeXml(c.quote)}”</div>
        <div style="color:var(--ink-primary);font-weight:500;">${escapeXml(c.text)}</div>
      </div>
    `).join("");

    this.commentsEl.querySelectorAll("[data-resolve-cmt]").forEach(btn => {
      btn.onclick = () => {
        const id = btn.getAttribute("data-resolve-cmt");
        this.state.comments = this.state.comments.filter(x => x.id !== id);
        this.renderComments();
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
    this.editor?.setAttribute("contenteditable", "true");
    document.getElementById("studio-word")?.classList.remove("structured-active");
  },

  async loadRemoteBigText(meta) {
    this.closeFindBar();
    this.exitBigTextMode();
    if (this.state.mode === "json") this.setMode("wysiwyg", { silent: true });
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
    if (this.state.mode === "json") this.setMode("wysiwyg", { silent: true });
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
    this.exitBigTextMode();
    if (this.state.mode === "json") this.setMode("wysiwyg", { silent: true });
    this._largeDocState = null;
    this._lastStructuredSig = "";
    this.state.title = payload.title || "未命名文档";
    this.state.coverSkipPageNum = !!payload.coverSkipPageNum;
    this.state.indent2em = !!payload.indent2em;
    this.state.autoNumbered = false;
    this.state.headerLeft = payload.headerLeft || "AIROFFICE · AIRDOC";
    this.state.headerRight = payload.headerRight || "2027";
    this.editor.innerHTML = payload.html || "<p></p>";
    this.repairBrokenImages();
    this.editor.classList.toggle("indent-2em", this.state.indent2em);
    document.getElementById("word-btn-indent2em")?.classList.toggle("active", this.state.indent2em);
    document.getElementById("word-btn-cover-skip")?.classList.toggle("active", this.state.coverSkipPageNum);
    document.getElementById("word-btn-auto-number")?.classList.remove("active");
    const hl = document.getElementById("word-header-left");
    const hr = document.getElementById("word-header-right");
    if (hl) hl.textContent = this.state.headerLeft;
    if (hr) hr.textContent = this.state.headerRight;
    const headerBand = hl?.closest(".word-paper-header");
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
    if (this._largeDocState?.fullText) {
      return this._largeDocState.fullText.replace(/\r\n/g, "\n").split(/\n+/).filter(Boolean).map(t => ({ type: "p", text: t }));
    }
    return extractRichBlocksFromEditor(this.editor);
  },

  getDocxExportOptions(titleOverride = "") {
    const paper = document.getElementById("word-paper");
    const orientation = paper?.classList?.contains("page-landscape") ? "landscape" : "portrait";
    const margin = paper?.classList?.contains("margin-narrow")
      ? "narrow"
      : (paper?.classList?.contains("margin-wide") ? "wide" : "normal");
    const hdrEl = this.editor?.querySelector(".docx-running-header");
    const ftrEl = this.editor?.querySelector(".docx-running-footer");
    const headerText = (hdrEl?.textContent || [this.state.headerLeft, this.state.headerRight].filter(Boolean).join("  ·  ") || "").trim();
    const footerText = (ftrEl?.textContent || "").trim();
    return {
      title: titleOverride || this.state.title || "未命名文档",
      defaultFont: this.state.lockedFont || "DengXian",
      pageSetup: { orientation, margin },
      headerText,
      footerText,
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
      const paras = this.extractBlocksForExport().map(b => b.text || (b.richTable ? b.richTable.rows.map(r => r.cells.map(c => c.text).join(" | ")).join("\n") : (b.rows ? b.rows.map(r => r.join(" | ")).join("\n") : ""))).filter(Boolean);
      return saveFileSmart(`${title}.rtf`, exportRtfFromText(paras), "application/rtf", opts);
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
    const bytes = exportDocxFromBlocks(this.extractBlocksForExport(), this.getDocxExportOptions(title));
    return saveFileSmart(`${title}.docx`, bytes, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", opts);
  },

  exportDocx() {
    this.clearFindHighlights();
    const bytes = exportDocxFromBlocks(this.extractBlocksForExport(), this.getDocxExportOptions(this.state.title));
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
    const paras = this.extractBlocksForExport().map(b => b.text || (b.richTable ? b.richTable.rows.map(r => r.cells.map(c => c.text).join(" | ")).join("\n") : (b.rows ? b.rows.map(r => r.join(" | ")).join("\n") : ""))).filter(Boolean);
    triggerDownload(`${this.state.title}.rtf`, exportRtfFromText(paras), "application/rtf");
    showToast(`已导出富文本 (${this.state.title}.rtf)`);
  },

  exportPdf() {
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

    if (this.state.mode === "json") this.setMode("wysiwyg", { silent: true });
    this._largeDocState = null;
    this.state.autoNumbered = false;
    document.getElementById("word-btn-auto-number")?.classList.remove("active");

    if (kind === "docx" || name.endsWith(".docx")) {
      const docxRes = await importDocxWithMeta(detected?.buffer ?? await file.arrayBuffer());
      this.editor.innerHTML = docxRes.html;
      this.state.headerLeft = docxRes.headerHtml ? "" : baseTitle;
      this.state.headerRight = "";
      const hl = document.getElementById("word-header-left");
      const hr = document.getElementById("word-header-right");
      if (hl) hl.textContent = this.state.headerLeft;
      if (hr) hr.textContent = "";
      const headerBand = hl?.closest(".word-paper-header");
      if (headerBand) headerBand.style.display = docxRes.headerHtml ? "none" : "";
      const paper = document.getElementById("word-paper");
      if (paper && docxRes.pageSetup) {
        paper.classList.toggle("page-landscape", docxRes.pageSetup.orientation === "landscape");
        paper.classList.remove("margin-narrow", "margin-wide");
        if (docxRes.pageSetup.margin === "narrow") paper.classList.add("margin-narrow");
        else if (docxRes.pageSetup.margin === "wide") paper.classList.add("margin-wide");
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
        this.editor.innerHTML = markdownToHtml(md);
      }
    } else if (kind === "html" || name.endsWith(".html") || name.endsWith(".htm")) {
      const raw = detected?.text ?? await file.text();
      const bodyMatch = raw.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
      this.editor.innerHTML = bodyMatch ? bodyMatch[1] : raw;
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
    if (this.state.mode !== "wysiwyg" && !this._largeDocState) this.mdTextarea.value = htmlToMarkdown(this.editor);
    this.refreshOutlineAndStats();
    showToast(`已打开${detected?.label ? `（${detected.label}）` : ""}：${file.name}`);
  },

  getSerializableState() {
    if (this.state.mode === "json") {
      // Never dump bloated generated syntax-highlight/tree DOM or duplicate originalSource into localStorage!
      const { originalSource, ...rest } = this.state;
      return { ...rest, html: "" };
    }
    if (this._largeDocState?.fullText && this._largeDocState.fullText.length > 500_000) {
      // Skip serializing huge DOM into localStorage on autosave (Vault also caps >1.8MB)
      return { ...this.state, html: "" };
    }
    const cleanHtml = this.editor ? this.editor.innerHTML.replace(/<mark class="air-find-hit(?:\s+active)?">([\s\S]*?)<\/mark>/gi, "$1") : "";
    return { ...this.state, html: cleanHtml };
  },

  captureTabState() {
    this.clearFindHighlights?.();
    const isStruct = this.state.mode === "json";
    const isBig = !!this._bigText;
    return {
      state: {
        ...this.state,
        comments: Array.isArray(this.state.comments) ? this.state.comments.map(c => ({ ...c })) : [],
        painterStyle: this.state.painterStyle ? { ...this.state.painterStyle } : null
      },
      html: (isStruct || isBig) ? "" : (this.editor ? this.editor.innerHTML : ""),
      mdValue: this.mdTextarea ? this.mdTextarea.value : "",
      editorFontFamily: this.editor?.style?.fontFamily || "",
      editorFontSize: this.editor?.style?.fontSize || "",
      paperLandscape: this.paperEl?.classList?.contains("page-landscape") || false,
      paperMarginNarrow: this.paperEl?.classList?.contains("margin-narrow") || false,
      paperMarginWide: this.paperEl?.classList?.contains("margin-wide") || false,
      _largeDocState: this._largeDocState || null,
      _bigText: this._bigText ? { ...this._bigText } : null,
      _bigTextPageCache: this._bigText ? new Map(this._bigTextPageCache) : null,
      scrollTop: this.paperEl?.parentElement?.scrollTop || 0,
      mdScrollTop: this.mdTextarea?.scrollTop || 0
    };
  },

  restoreTabState(snap) {
    if (!snap || !snap.state) return;
    this.closeFindBar?.();
    if (this.state.structuredFullscreen) this.toggleStructuredFullscreen(false);
    this.exitBigTextMode();
    this._parsedCache = null;
    this._lastStructuredSig = "";
    this._largeDocState = snap._largeDocState || null;

    this.state = {
      ...this.state,
      ...snap.state,
      comments: Array.isArray(snap.state.comments) ? snap.state.comments.map(c => ({ ...c })) : [],
      painterStyle: snap.state.painterStyle ? { ...snap.state.painterStyle } : null,
      structuredFullscreen: false
    };

    if (this.paperEl) {
      this.paperEl.classList.toggle("page-landscape", !!snap.paperLandscape);
      this.paperEl.classList.toggle("margin-narrow", !!snap.paperMarginNarrow);
      this.paperEl.classList.toggle("margin-wide", !!snap.paperMarginWide);
      this.paperEl.classList.toggle("fluid-layout", !!this.state.fluidLayout);
    }
    if (this.editor) {
      this.editor.style.fontFamily = snap.editorFontFamily || "";
      this.editor.style.fontSize = snap.editorFontSize || "";
      this.editor.classList.toggle("indent-2em", !!this.state.indent2em);
    }

    const fontSel = document.getElementById("word-font-select");
    if (fontSel && this.state.lockedFont && Array.from(fontSel.options).some(o => o.value === this.state.lockedFont)) {
      fontSel.value = this.state.lockedFont;
    }
    document.getElementById("word-btn-indent2em")?.classList.toggle("active", !!this.state.indent2em);
    document.getElementById("word-btn-cover-skip")?.classList.toggle("active", !!this.state.coverSkipPageNum);
    document.getElementById("word-btn-auto-number")?.classList.toggle("active", !!this.state.autoNumbered);
    const hl = document.getElementById("word-header-left");
    const hr = document.getElementById("word-header-right");
    if (hl) hl.textContent = this.state.headerLeft || "";
    if (hr) hr.textContent = this.state.headerRight || "";
    this.setWatermark(this.state.watermark || "");
    this.updatePageFooterNumbering();
    this.renderComments();

    if (snap._bigText) {
      this.state.mode = "wysiwyg";
      this.setMode("wysiwyg", { silent: true });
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
      if (this.editor) this.editor.innerHTML = snap.html || "<p></p>";
      this.setMode(targetMode, { silent: true });
      if ((targetMode === "split-md" || targetMode === "raw-md") && this.mdTextarea) {
        this.mdTextarea.value = snap.mdValue ?? htmlToMarkdown(this.editor);
      }
      this.refreshOutlineAndStats();
    }

    requestAnimationFrame(() => {
      if (this.paperEl?.parentElement) this.paperEl.parentElement.scrollTop = snap.scrollTop || 0;
      if (this.mdTextarea) this.mdTextarea.scrollTop = snap.mdScrollTop || 0;
    });
  },

  notifyChanged() {
    if (this.onChangeCallback) this.onChangeCallback();
  }
};
