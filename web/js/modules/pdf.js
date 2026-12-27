/* ==========================================================================
   AirOffice (轻氧办公) — AirPDF: 100% Free Local Zero-Paywall PDF Studio
   Solves: Direct In-Place PDF Text Typo Editing (no font corruption!),
           1-Click Clean Screen-Share Meeting View (hides cluttered sidebars!),
           Merge, Split/Extract, E-Signature, Red Seal, Redaction & PDF->Word!
   ========================================================================== */

import {
  buildPdfBinary,
  buildRasterizedTextPagesAsync,
  paintPdfPageToCanvas,
  preloadPdfAnnotationImages,
  parsePdfBuffer,
  parsePdfBufferAsync,
  exportDocxFromBlocks,
  triggerDownload,
  saveFileSmart,
  escapeXml
} from "../core/codecs.js";
import { parsePageRanges, formatBatesNumber, computeTextWordDiff } from "../core/studio_pro_engines.js";
import { showToast, openModal } from "../core/vault.js";

export const PdfStudio = {
  state: {
    title: "未命名 PDF",
    activePageIdx: 0,
    zoom: 1,
    inlineEditMode: false,
    cleanMeetingView: false,
    readingMode: "normal",
    twoPageSpread: false,
    showPageNumbers: true,
    watermark: "",
    drawTool: "none", // 'none' | 'ink'
    leftTab: "pages", // 'pages' | 'bookmarks'
    bookmarks: [], // { id, pageIdx, label }
    bates: { enabled: false, prefix: "CONF-", start: 1, pad: 4, headerText: "" },
    meta: { author: "AirOffice", subject: "", keywords: "" },
    pages: []
  },

  _bound: false,
  undoStack: [],
  redoStack: [],
  findState: { query: "", matches: [], activeIdx: -1 },
  onSendToProse: null,
  onChangeCallback: null,

  init({ onChange, onSendToProse }) {
    this.onChangeCallback = onChange;
    this.onSendToProse = onSendToProse;
    this.thumbListEl = document.getElementById("pdf-thumb-list");
    this.viewportEl = document.getElementById("pdf-pages-viewport");
    this.inspectorEl = document.getElementById("pdf-inspector-content");
    if (!this._bound) {
      this._bound = true;
      this.bindToolbar();
      this.bindKeyboardShortcuts();
    }
    this.syncUndoRedoButtons();
  },

  currentPage() {
    return this.state.pages[this.state.activePageIdx] || this.state.pages[0];
  },

  _cloneCoreState() {
    return JSON.parse(JSON.stringify({
      title: this.state.title,
      activePageIdx: this.state.activePageIdx,
      showPageNumbers: !!this.state.showPageNumbers,
      watermark: this.state.watermark || "",
      bookmarks: this.state.bookmarks || [],
      bates: this.state.bates || { enabled: false, prefix: "CONF-", start: 1, pad: 4, headerText: "" },
      meta: this.state.meta || { author: "AirOffice", subject: "", keywords: "" },
      pages: this.state.pages || []
    }));
  },

  _applyCoreState(snap) {
    if (!snap) return;
    this.state.title = snap.title || "未命名 PDF";
    this.state.showPageNumbers = typeof snap.showPageNumbers === "boolean" ? snap.showPageNumbers : true;
    this.state.watermark = snap.watermark || "";
    this.state.bookmarks = JSON.parse(JSON.stringify(snap.bookmarks || []));
    this.state.bates = JSON.parse(JSON.stringify(snap.bates || { enabled: false, prefix: "CONF-", start: 1, pad: 4, headerText: "" }));
    this.state.meta = JSON.parse(JSON.stringify(snap.meta || { author: "AirOffice", subject: "", keywords: "" }));
    this.state.pages = JSON.parse(JSON.stringify(snap.pages || []));
    this.state.activePageIdx = Math.max(0, Math.min(Number(snap.activePageIdx) || 0, Math.max(0, this.state.pages.length - 1)));
    const titleInp = document.getElementById("doc-title-input");
    if (titleInp && document.getElementById("studio-pdf")?.classList.contains("active")) {
      titleInp.value = this.state.title;
    }
  },

  pushUndoSnapshot() {
    const snap = this._cloneCoreState();
    const prev = this.undoStack[this.undoStack.length - 1];
    if (prev && JSON.stringify(prev) === JSON.stringify(snap)) return;
    this.undoStack.push(snap);
    if (this.undoStack.length > 60) this.undoStack.shift();
    this.redoStack = [];
    this.syncUndoRedoButtons();
  },

  undo() {
    if (this.undoStack.length === 0) {
      showToast("没有可撤销的 PDF 操作", "i");
      return;
    }
    this.redoStack.push(this._cloneCoreState());
    const prev = this.undoStack.pop();
    this._applyCoreState(prev);
    this.renderAll();
    this.syncUndoRedoButtons();
    this.notifyChanged();
    showToast("已撤销 PDF 操作");
  },

  redo() {
    if (this.redoStack.length === 0) {
      showToast("没有可重做的 PDF 操作", "i");
      return;
    }
    this.undoStack.push(this._cloneCoreState());
    const next = this.redoStack.pop();
    this._applyCoreState(next);
    this.renderAll();
    this.syncUndoRedoButtons();
    this.notifyChanged();
    showToast("已重做 PDF 操作");
  },

  syncUndoRedoButtons() {
    const uBtn = document.getElementById("pdf-btn-undo");
    const rBtn = document.getElementById("pdf-btn-redo");
    if (uBtn) uBtn.disabled = this.undoStack.length === 0;
    if (rBtn) rBtn.disabled = this.redoStack.length === 0;
  },

  _syncStudioUiState() {
    document.getElementById("pdf-btn-edit-text")?.classList.toggle("active", !!this.state.inlineEditMode);
    document.getElementById("pdf-btn-clean-view")?.classList.toggle("active", !!this.state.cleanMeetingView);
    const inkBtn = document.getElementById("pdf-btn-ink");
    if (inkBtn) {
      const isInk = this.state.drawTool === "ink";
      inkBtn.classList.toggle("active", isInk);
      inkBtn.textContent = isInk ? "✎ 自由画笔批注 (绘制中 · 点击退出)" : "✎ 自由画笔批注 (开/关)";
    }
    this.viewportEl?.classList.toggle("pdf-ink-active", this.state.drawTool === "ink");
    const sec = document.getElementById("studio-pdf");
    if (sec) {
      sec.classList.toggle("clean-meeting-view", !!this.state.cleanMeetingView);
      sec.classList.toggle("pdf-read-night", this.state.readingMode === "night");
      sec.classList.toggle("pdf-read-sepia", this.state.readingMode === "sepia");
    }
    document.querySelectorAll("[data-pdf-readmode]").forEach(btn => {
      btn.classList.toggle("active", btn.getAttribute("data-pdf-readmode") === (this.state.readingMode || "normal"));
    });
    document.getElementById("pdf-pages-viewport")?.classList.toggle("pdf-two-page", !!this.state.twoPageSpread);
    document.getElementById("pdf-btn-two-page")?.classList.toggle("active", !!this.state.twoPageSpread);
    document.getElementById("pdf-tab-pages")?.classList.toggle("active", (this.state.leftTab || "pages") === "pages");
    document.getElementById("pdf-tab-bookmarks")?.classList.toggle("active", this.state.leftTab === "bookmarks");
    this.syncUndoRedoButtons();
  },

  _remapBookmarksAfterInsert(insertIdx, count = 1) {
    if (!Array.isArray(this.state.bookmarks)) return;
    this.state.bookmarks.forEach(bm => {
      if (bm && bm.pageIdx >= insertIdx) bm.pageIdx += count;
    });
  },

  _remapBookmarksAfterDelete(delIdx) {
    if (!Array.isArray(this.state.bookmarks)) return;
    this.state.bookmarks = this.state.bookmarks
      .filter(bm => bm && bm.pageIdx !== delIdx)
      .map(bm => ({ ...bm, pageIdx: bm.pageIdx > delIdx ? bm.pageIdx - 1 : bm.pageIdx }));
  },

  _remapBookmarksAfterMove(fromIdx, toIdx) {
    if (!Array.isArray(this.state.bookmarks) || fromIdx === toIdx) return;
    this.state.bookmarks.forEach(bm => {
      if (!bm) return;
      if (bm.pageIdx === fromIdx) bm.pageIdx = toIdx;
      else if (fromIdx < toIdx && bm.pageIdx > fromIdx && bm.pageIdx <= toIdx) bm.pageIdx--;
      else if (fromIdx > toIdx && bm.pageIdx >= toIdx && bm.pageIdx < fromIdx) bm.pageIdx++;
    });
  },

  _getScrubbedPageLines(pg) {
    const rawLines = Array.isArray(pg?.textLines) ? [...pg.textLines] : [];
    const redacts = (pg?.annotations || []).filter(a => a && a.type === "redact");
    if (redacts.length === 0) return rawLines;
    for (const r of redacts) {
      if (typeof r.lineIdx === "number" && r.lineIdx >= 0 && r.lineIdx < rawLines.length) {
        rawLines[r.lineIdx] = "[████████ 已脱敏]";
      } else if (Number.isFinite(Number(r.y))) {
        const ry1 = Number(r.y);
        const ry2 = ry1 + (Number(r.h) || 32);
        for (let i = 0; i < rawLines.length; i++) {
          const ly = 132 + i * 38;
          if (ly + 18 >= ry1 && ly - 14 <= ry2) rawLines[i] = "[████████ 已脱敏]";
        }
      }
    }
    return rawLines;
  },

  async _buildFullPdfBytesAsync(pagesSubset, docTitle, { bookmarks = null } = {}) {
    const exportOpts = {
      watermark: this.state.watermark || "",
      showPageNumbers: !!this.state.showPageNumbers,
      bates: this.state.bates || null,
      meta: this.state.meta || null,
      bookmarks: Array.isArray(bookmarks) ? bookmarks : []
    };
    const rasterPages = await buildRasterizedTextPagesAsync(pagesSubset, exportOpts);
    return buildPdfBinary(rasterPages, docTitle, exportOpts);
  },

  bindKeyboardShortcuts() {
    window.addEventListener("keydown", (e) => {
      if (!document.getElementById("studio-pdf")?.classList.contains("active")) return;
      if (document.querySelector(".modal-backdrop.open")) return;
      const tag = e.target?.tagName;
      if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
      const mod = e.metaKey || e.ctrlKey;
      if (mod && !e.altKey && e.key.toLowerCase() === "z") {
        e.preventDefault();
        if (e.shiftKey) this.redo();
        else this.undo();
      } else if (mod && !e.altKey && !e.shiftKey && e.key.toLowerCase() === "y") {
        e.preventDefault();
        this.redo();
      }
    });
  },

  bindToolbar() {
    document.getElementById("pdf-btn-undo")?.addEventListener("click", () => this.undo());
    document.getElementById("pdf-btn-redo")?.addEventListener("click", () => this.redo());

    const editBtn = document.getElementById("pdf-btn-edit-text");
    if (editBtn) {
      editBtn.onclick = () => {
        this.state.inlineEditMode = !this.state.inlineEditMode;
        if (this.state.inlineEditMode && this.state.drawTool !== "none") this.toggleInkDrawMode(false);
        editBtn.classList.toggle("active", this.state.inlineEditMode);
        this.renderViewport();
        showToast(this.state.inlineEditMode ? "已开启原地改字模式" : "已锁定正文");
      };
    }

    const cleanViewBtn = document.getElementById("pdf-btn-clean-view");
    if (cleanViewBtn) {
      cleanViewBtn.onclick = () => {
        this.state.cleanMeetingView = !this.state.cleanMeetingView;
        document.getElementById("studio-pdf")?.classList.toggle("clean-meeting-view", this.state.cleanMeetingView);
        cleanViewBtn.classList.toggle("active", this.state.cleanMeetingView);
        showToast(this.state.cleanMeetingView ? "已进入纯净视图" : "已恢复编辑视图");
      };
    }

    // Eye-Care Reading Modes (UPDF Night Dark Invert / Sepia Warm Paper / Normal) & Two-Page Spread
    document.querySelectorAll("[data-pdf-readmode]").forEach(btn => {
      btn.addEventListener("click", () => {
        this.setReadingMode(btn.getAttribute("data-pdf-readmode") || "normal");
      });
    });
    document.getElementById("pdf-btn-two-page")?.addEventListener("click", () => this.toggleTwoPageSpread());

    // Visual Page Organizer Grid (PDF Expert / Apple Preview pattern)
    document.getElementById("pdf-btn-organizer")?.addEventListener("click", () => this.openPageOrganizerModal());

    // Left Sidebar Pages | Bookmarks switcher
    document.getElementById("pdf-tab-pages")?.addEventListener("click", () => this.setLeftTab("pages"));
    document.getElementById("pdf-tab-bookmarks")?.addEventListener("click", () => this.setLeftTab("bookmarks"));
    document.getElementById("pdf-btn-add-bookmark")?.addEventListener("click", () => this.addBookmarkForCurrentPage());

    // Ink Freehand, Vector Shapes & Form Fill Quick Marks
    document.getElementById("pdf-btn-ink")?.addEventListener("click", () => this.toggleInkDrawMode());
    document.getElementById("pdf-btn-rect")?.addEventListener("click", () => this.addVectorShape("rect"));
    document.getElementById("pdf-btn-arrow")?.addEventListener("click", () => this.addVectorShape("arrow"));
    document.querySelectorAll("[data-pdf-formfill]").forEach(btn => {
      btn.addEventListener("click", () => this.addFormFillMark(btn.getAttribute("data-pdf-formfill") || "check"));
    });

    // Bates Numbering, Metadata, Rotate All, PDF Compare
    document.getElementById("pdf-btn-rotate-all")?.addEventListener("click", () => {
      this.pushUndoSnapshot();
      this.state.pages.forEach(p => { p.rotation = ((p.rotation || 0) + 90) % 360; });
      this.renderAll();
      this.notifyChanged();
      showToast(`已将全部 ${this.state.pages.length} 页顺时针旋转 90°`);
    });
    document.getElementById("pdf-btn-bates")?.addEventListener("click", () => this.openBatesModal());
    document.getElementById("pdf-btn-meta")?.addEventListener("click", () => this.openMetadataModal());
    document.getElementById("pdf-btn-compare")?.addEventListener("click", () => this.openPdfCompareModal());

    // Executive Preset Business Stamps (Auto-Dated)
    document.querySelectorAll("[data-pdf-stamp]").forEach(btn => {
      btn.addEventListener("click", () => {
        this.addPresetStamp(btn.getAttribute("data-pdf-stamp") || "approved");
      });
    });

    document.getElementById("pdf-btn-toggle-inspector")?.addEventListener("click", (e) => {
      const pane = document.getElementById("pdf-right-pane");
      if (!pane) return;
      const collapsed = pane.classList.toggle("collapsed");
      e.currentTarget.classList.toggle("active", !collapsed);
    });

    // PDF Full-Text Find Bar
    document.getElementById("pdf-btn-find")?.addEventListener("click", () => {
      const bar = document.getElementById("pdf-find-bar");
      if (bar?.classList.contains("open")) this.closeFindBar();
      else this.openFindBar();
    });
    const pdfFindInp = document.getElementById("pdf-find-input");
    if (pdfFindInp) {
      pdfFindInp.addEventListener("input", () => this.runFind({ jump: true }));
      pdfFindInp.addEventListener("keydown", (e) => {
        if (e.key === "Enter") { e.preventDefault(); this.navigateFind(e.shiftKey ? -1 : 1); }
        else if (e.key === "Escape") { e.preventDefault(); this.closeFindBar(); }
      });
    }
    document.getElementById("pdf-find-prev")?.addEventListener("click", () => this.navigateFind(-1));
    document.getElementById("pdf-find-next")?.addEventListener("click", () => this.navigateFind(1));
    document.getElementById("pdf-find-close")?.addEventListener("click", () => this.closeFindBar());

    document.getElementById("pdf-btn-add-page")?.addEventListener("click", () => {
      this.pushUndoSnapshot();
      const insertAt = this.state.activePageIdx + 1;
      this.state.pages.splice(insertAt, 0, {
        title: `新建页面（第 ${insertAt + 1} 页）`,
        rotation: 0,
        textLines: ["点击顶部「✎ 改字」即可直接输入或修改内容。"],
        annotations: [],
        inkStrokes: []
      });
      this._remapBookmarksAfterInsert(insertAt, 1);
      this.state.activePageIdx = insertAt;
      this.renderAll();
      showToast("已新增空白页");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-move-up")?.addEventListener("click", () => this.movePage(-1));
    document.getElementById("pdf-btn-move-down")?.addEventListener("click", () => this.movePage(1));

    document.getElementById("pdf-btn-rotate")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      this.pushUndoSnapshot();
      pg.rotation = ((pg.rotation || 0) + 90) % 360;
      this.renderAll();
      showToast(`第 ${this.state.activePageIdx + 1} 页已旋转至 ${pg.rotation}°`);
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-extract")?.addEventListener("click", async () => {
      const pg = this.currentPage();
      if (!pg) return;
      const num = this.state.activePageIdx + 1;
      const subBms = (this.state.bookmarks || [])
        .filter(b => b && b.pageIdx === this.state.activePageIdx)
        .map(b => ({ ...b, pageIdx: 0 }));
      const bytes = await this._buildFullPdfBytesAsync([pg], `${this.state.title}_第${num}页`, { bookmarks: subBms });
      triggerDownload(`${this.state.title}_提取第${num}页.pdf`, bytes, "application/pdf");
      showToast(`已提取第 ${num} 页（含签章与批注）`);
    });

    document.getElementById("pdf-btn-delete-page")?.addEventListener("click", () => {
      if (this.state.pages.length <= 1) {
        showToast("PDF 至少需保留 1 页", "i");
        return;
      }
      this.pushUndoSnapshot();
      const delIdx = this.state.activePageIdx;
      this.state.pages.splice(delIdx, 1);
      this._remapBookmarksAfterDelete(delIdx);
      this.state.activePageIdx = Math.max(0, Math.min(delIdx, this.state.pages.length - 1));
      this.renderAll();
      showToast("已移除选中页");
      this.notifyChanged();
    });

    const mergeInput = document.getElementById("pdf-merge-input");
    document.getElementById("pdf-btn-merge")?.addEventListener("click", () => {
      openModal({
        title: "合并 PDF",
        bodyHtml: `<p style="font-size:12.5px;color:var(--ink-secondary);margin-top:0;">选择另一份本地 <code>.pdf</code> 文件合并至当前文档末尾，或追加标准签署附件页：</p>
          <div style="display:flex;gap:10px;margin-top:12px;">
            <button type="button" class="btn" id="pdf-modal-pick-file">选择本地 PDF 文件...</button>
            <button type="button" class="btn btn-primary" id="pdf-modal-append-addendum">追加签署附件页</button>
          </div>`,
        hideFooter: true,
        onMount: (body, close) => {
          body.querySelector("#pdf-modal-pick-file").onclick = () => { close(); mergeInput?.click(); };
          body.querySelector("#pdf-modal-append-addendum").onclick = () => {
            this.pushUndoSnapshot();
            this.state.pages.push({
              title: `补充协议附件页（第 ${this.state.pages.length + 1} 页）`,
              rotation: 0,
              textLines: [
                "附件一：补充确认事项",
                "1. 本附件为原合同有效组成部分，具有同等效力。",
                "2. 合并时间：" + new Date().toISOString().slice(0, 10),
                "签署确认栏：________________________"
              ],
              annotations: [],
              inkStrokes: []
            });
            this.state.activePageIdx = this.state.pages.length - 1;
            this.renderAll();
            close();
            showToast(`已合并新页面（共 ${this.state.pages.length} 页）`);
            this.notifyChanged();
          };
        }
      });
    });

    if (mergeInput) {
      mergeInput.onchange = async (e) => {
        const f = e.target.files?.[0];
        if (!f) return;
        try {
          const buf = await f.arrayBuffer();
          const parsed = await parsePdfBufferAsync(buf);
          this.pushUndoSnapshot();
          for (const p of (parsed.pages || [])) {
            this.state.pages.push({
              ...p,
              rotation: p.rotation || 0,
              highlightedIdx: typeof p.highlightedIdx === "number" ? p.highlightedIdx : -1,
              annotations: Array.isArray(p.annotations) ? p.annotations : [],
              inkStrokes: Array.isArray(p.inkStrokes) ? p.inkStrokes : []
            });
          }
          this.renderAll();
          showToast(`已合并 ${f.name}（新增 ${parsed.pages.length} 页）`);
          this.notifyChanged();
        } catch (err) {
          showToast(`合并 PDF 失败：${err?.message || "不是有效的 PDF 文件"}`, "!");
        } finally {
          mergeInput.value = "";
        }
      };
    }

    document.getElementById("pdf-btn-highlight")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      this.pushUndoSnapshot();
      pg.highlightedIdx = ((pg.highlightedIdx ?? -1) + 1) % Math.max(1, (pg.textLines || []).length);
      this.renderAll();
      showToast("已添加高亮标记");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-sticky")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      this.pushUndoSnapshot();
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `st_${Date.now()}`,
        type: "sticky",
        x: 440,
        y: 110 + (pg.annotations.length * 36) % 240,
        w: 210,
        text: "审阅批注：条款已核对无误。"
      });
      this.renderAll();
      showToast("已添加便签批注");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-freetext")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      this.pushUndoSnapshot();
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `tx_${Date.now()}`,
        type: "text",
        x: 96,
        y: 490,
        text: "补充文字（点击直接编辑 · 拖拽移位）"
      });
      this.renderAll();
      showToast("已添加自由文本框");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-redact")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      this.pushUndoSnapshot();
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `rd_${Date.now()}`,
        type: "redact",
        x: 60,
        y: 130 + ((pg.annotations.filter(a => a.type === "redact").length * 38) % 220),
        w: 240,
        h: 32,
        text: "████████████ [已脱敏]"
      });
      this.renderAll();
      showToast("已插入黑条脱敏遮罩（导出时将彻底擦除底层文字）");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-sign")?.addEventListener("click", () => this.openSignaturePadModal());

    document.getElementById("pdf-btn-seal")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      this.pushUndoSnapshot();
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `sl_${Date.now()}`,
        type: "seal",
        x: 490,
        y: 410,
        w: 96,
        h: 96,
        text: "电子核准章"
      });
      this.renderAll();
      showToast("已加盖电子印章");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-watermark")?.addEventListener("click", () => {
      this.pushUndoSnapshot();
      this.state.watermark = this.state.watermark ? "" : "AIROFFICE · 内部资料";
      this.renderAll();
      showToast(this.state.watermark ? "已添加水印" : "已清除水印");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-page-numbers")?.addEventListener("click", () => {
      this.pushUndoSnapshot();
      this.state.showPageNumbers = !this.state.showPageNumbers;
      this.renderViewport();
      this.notifyChanged();
      showToast(this.state.showPageNumbers ? "已显示页码" : "已隐藏页码");
    });

    document.getElementById("pdf-btn-to-word")?.addEventListener("click", () => this.convertPdfToProse());
    document.getElementById("pdf-export-docx")?.addEventListener("click", () => this.exportPdfAsDocx());
    document.getElementById("pdf-export-md")?.addEventListener("click", () => this.exportPdfAsMarkdown());
    document.getElementById("pdf-export-png")?.addEventListener("click", () => this.exportCurrentPagePng());
    document.getElementById("pdf-btn-print")?.addEventListener("click", () => window.print());
    document.getElementById("pdf-export-pdf")?.addEventListener("click", () => this.exportStandardPdf());
  },

  movePage(delta) {
    const idx = this.state.activePageIdx;
    const next = idx + delta;
    if (next < 0 || next >= this.state.pages.length) {
      showToast(delta < 0 ? "已在第一页" : "已在最后一页", "i");
      return;
    }
    this.pushUndoSnapshot();
    const [pg] = this.state.pages.splice(idx, 1);
    this.state.pages.splice(next, 0, pg);
    this._remapBookmarksAfterMove(idx, next);
    this.state.activePageIdx = next;
    this.renderAll();
    showToast(`已移至第 ${next + 1} 页`);
    this.notifyChanged();
  },

  setReadingMode(mode = "normal") {
    const valid = ["normal", "night", "sepia"].includes(mode) ? mode : "normal";
    this.state.readingMode = valid;
    const sec = document.getElementById("studio-pdf");
    if (sec) {
      sec.classList.toggle("pdf-read-night", valid === "night");
      sec.classList.toggle("pdf-read-sepia", valid === "sepia");
    }
    document.querySelectorAll("[data-pdf-readmode]").forEach(btn => {
      btn.classList.toggle("active", btn.getAttribute("data-pdf-readmode") === valid);
    });
    const labels = { normal: "标准白纸模式", night: "夜间反色护眼模式 (UPDF)", sepia: "羊皮暖纸护眼模式" };
    showToast(`PDF 阅读模式：${labels[valid]}`);
  },

  toggleTwoPageSpread(force = null) {
    this.state.twoPageSpread = typeof force === "boolean" ? force : !this.state.twoPageSpread;
    document.getElementById("pdf-pages-viewport")?.classList.toggle("pdf-two-page", this.state.twoPageSpread);
    document.getElementById("pdf-btn-two-page")?.classList.toggle("active", this.state.twoPageSpread);
    showToast(this.state.twoPageSpread ? "已切换为双页并排摊开视图" : "已恢复单页垂直滚动视图");
  },

  addPresetStamp(kind = "approved") {
    const pg = this.currentPage();
    if (!pg) return;
    this.pushUndoSnapshot();
    const presets = {
      approved:     { title: "已审阅", sub: "APPROVED", icon: "✓", color: "#15803d" },
      confidential: { title: "机密文件", sub: "CONFIDENTIAL", icon: "🔒", color: "#b91c1c" },
      draft:        { title: "草稿", sub: "DRAFT", icon: "📝", color: "#475569" },
      urgent:       { title: "加急处理", sub: "URGENT", icon: "⚡", color: "#c2410c" }
    };
    const meta = presets[kind] || presets.approved;
    const dateStr = new Date().toISOString().slice(0, 10);
    pg.annotations = pg.annotations || [];
    pg.annotations.push({
      id: `stp_${Date.now()}`,
      type: "stamp",
      stampKind: kind,
      x: 420,
      y: 120 + (pg.annotations.length * 42) % 260,
      w: 184,
      h: 56,
      title: meta.title,
      sub: meta.sub,
      icon: meta.icon,
      color: meta.color,
      date: dateStr,
      text: `${meta.title} (${meta.sub}) ${dateStr}`
    });
    this.renderAll();
    showToast(`已加盖「${meta.title} · ${dateStr}」商务印章（可拖拽调整位置与尺寸）`);
    this.notifyChanged();
  },

  openPageOrganizerModal() {
    openModal({
      title: `可视化页面整理网格（共 ${this.state.pages.length} 页）`,
      bodyHtml: `
        <div class="pdf-org-toolbar">
          <div style="font-size:12px;color:var(--ink-secondary);">支持单页旋转/移动/复制/删除，以及按 <code>1-3, 5</code> / <code>odd</code>（奇数页）/ <code>even</code>（偶数页）/ <code>reverse</code>（倒序）批量提取</div>
          <div class="pdf-org-range-row">
            <input type="text" id="pdf-org-range-input" class="dialog-input" placeholder="如 1-2 或 odd / even / reverse" style="width:196px;height:30px;font-size:12px;" />
            <button type="button" class="btn btn-sm" data-org-preset="odd">奇数页</button>
            <button type="button" class="btn btn-sm" data-org-preset="even">偶数页</button>
            <button type="button" class="btn btn-sm" data-org-preset="reverse">倒序</button>
            <button type="button" class="btn btn-sm btn-primary" id="pdf-org-extract-range">批量提取 PDF</button>
          </div>
        </div>
        <div class="pdf-org-grid" id="pdf-org-grid"></div>
      `,
      hideFooter: true,
      onMount: (body, close) => {
        const grid = body.querySelector("#pdf-org-grid");
        const rangeInput = body.querySelector("#pdf-org-range-input");
        body.querySelectorAll("[data-org-preset]").forEach(btn => {
          btn.addEventListener("click", () => {
            if (rangeInput) rangeInput.value = btn.getAttribute("data-org-preset") || "";
          });
        });
        const renderGrid = () => {
          grid.innerHTML = this.state.pages.map((pg, idx) => `
            <div class="pdf-org-card ${idx === this.state.activePageIdx ? "active" : ""}" data-org-idx="${idx}">
              <div class="pdf-org-preview" data-org-jump="${idx}">
                <div class="pdf-org-page-sheet" style="transform:rotate(${pg.rotation || 0}deg);">
                  <div class="pdf-org-page-title">${escapeXml((pg.title || `第 ${idx + 1} 页`).slice(0, 26))}</div>
                  <div class="pdf-org-page-lines">${escapeXml((pg.textLines || []).slice(0, 3).join(" ").slice(0, 72))}</div>
                </div>
                <span class="pdf-org-badge">P${idx + 1}${pg.rotation ? ` · ${pg.rotation}°` : ""}</span>
                ${((pg.annotations?.length || 0) + (pg.inkStrokes?.length || 0)) > 0 ? `<span class="pdf-org-annot-pill">批注 ${(pg.annotations?.length || 0) + (pg.inkStrokes?.length || 0)}</span>` : ""}
              </div>
              <div class="pdf-org-actions">
                <button type="button" class="btn btn-sm" data-org-act="left" data-idx="${idx}" title="前移" ${idx === 0 ? "disabled" : ""}>←</button>
                <button type="button" class="btn btn-sm" data-org-act="right" data-idx="${idx}" title="后移" ${idx === this.state.pages.length - 1 ? "disabled" : ""}>→</button>
                <button type="button" class="btn btn-sm" data-org-act="rotate" data-idx="${idx}" title="顺时针旋转 90°">↻</button>
                <button type="button" class="btn btn-sm" data-org-act="dup" data-idx="${idx}" title="复制此页">⧉</button>
                <button type="button" class="btn btn-sm" data-org-act="extract" data-idx="${idx}" title="提取单页">↗</button>
                <button type="button" class="btn btn-sm" data-org-act="del" data-idx="${idx}" title="删除此页" style="color:var(--status-danger);" ${this.state.pages.length <= 1 ? "disabled" : ""}>✕</button>
              </div>
            </div>
          `).join("");

          grid.querySelectorAll("[data-org-jump]").forEach(el => {
            el.onclick = () => {
              this.state.activePageIdx = Number(el.getAttribute("data-org-jump")) || 0;
              this.renderAll();
              close();
              document.getElementById(`pdf-page-dom-${this.state.activePageIdx}`)?.scrollIntoView({ behavior: "smooth", block: "start" });
            };
          });

          grid.querySelectorAll("[data-org-act]").forEach(btn => {
            btn.onclick = async (e) => {
              e.stopPropagation();
              const act = btn.getAttribute("data-org-act");
              const idx = Number(btn.getAttribute("data-idx"));
              const pg = this.state.pages[idx];
              if (!pg) return;
              if (act === "extract") {
                const subBms = (this.state.bookmarks || [])
                  .filter(b => b && b.pageIdx === idx)
                  .map(b => ({ ...b, pageIdx: 0 }));
                const bytes = await this._buildFullPdfBytesAsync([pg], `${this.state.title}_第${idx + 1}页`, { bookmarks: subBms });
                triggerDownload(`${this.state.title}_第${idx + 1}页.pdf`, bytes, "application/pdf");
                showToast(`已提取第 ${idx + 1} 页`);
                return;
              }
              this.pushUndoSnapshot();
              if (act === "left" && idx > 0) {
                [this.state.pages[idx - 1], this.state.pages[idx]] = [this.state.pages[idx], this.state.pages[idx - 1]];
                this._remapBookmarksAfterMove(idx, idx - 1);
                this.state.activePageIdx = idx - 1;
              } else if (act === "right" && idx < this.state.pages.length - 1) {
                [this.state.pages[idx + 1], this.state.pages[idx]] = [this.state.pages[idx], this.state.pages[idx + 1]];
                this._remapBookmarksAfterMove(idx, idx + 1);
                this.state.activePageIdx = idx + 1;
              } else if (act === "rotate") {
                pg.rotation = ((pg.rotation || 0) + 90) % 360;
              } else if (act === "dup") {
                const copy = JSON.parse(JSON.stringify(pg));
                copy.title = `${pg.title || `第 ${idx + 1} 页`} (副本)`;
                this.state.pages.splice(idx + 1, 0, copy);
                this._remapBookmarksAfterInsert(idx + 1, 1);
                this.state.activePageIdx = idx + 1;
                showToast(`已复制第 ${idx + 1} 页`);
              } else if (act === "del" && this.state.pages.length > 1) {
                this.state.pages.splice(idx, 1);
                this._remapBookmarksAfterDelete(idx);
                this.state.activePageIdx = Math.max(0, Math.min(this.state.activePageIdx, this.state.pages.length - 1));
                showToast(`已删除第 ${idx + 1} 页`);
              }
              this.renderAll();
              this.notifyChanged();
              renderGrid();
            };
          });
        };

        body.querySelector("#pdf-org-extract-range")?.addEventListener("click", async () => {
          const raw = (rangeInput?.value || "").trim();
          if (!raw) {
            showToast("请输入要提取的页码范围（例如 1-2、odd、even 或 reverse）", "i");
            return;
          }
          const indices = parsePageRanges(raw, this.state.pages.length);
          if (indices.length === 0) {
            showToast(`页码范围无效（当前共 ${this.state.pages.length} 页）`, "!");
            return;
          }
          const subset = indices.map(i => this.state.pages[i]);
          const subBms = [];
          indices.forEach((srcIdx, outIdx) => {
            (this.state.bookmarks || []).forEach(b => {
              if (b && b.pageIdx === srcIdx) subBms.push({ ...b, pageIdx: outIdx });
            });
          });
          const bytes = await this._buildFullPdfBytesAsync(subset, `${this.state.title}_提取${indices.length}页`, { bookmarks: subBms });
          triggerDownload(`${this.state.title}_提取${indices.length}页.pdf`, bytes, "application/pdf");
          showToast(`已按规则「${raw}」批量提取 ${indices.length} 页 PDF`);
        });

        renderGrid();
      }
    });
  },

  openFindBar() {
    const bar = document.getElementById("pdf-find-bar");
    const inp = document.getElementById("pdf-find-input");
    if (!bar || !inp) return;
    bar.classList.add("open");
    document.getElementById("pdf-btn-find")?.classList.add("active");
    inp.focus();
    inp.select();
    if (inp.value) this.runFind({ jump: true });
  },

  closeFindBar() {
    const bar = document.getElementById("pdf-find-bar");
    if (!bar) return;
    bar.classList.remove("open");
    document.getElementById("pdf-btn-find")?.classList.remove("active");
    this.findState = { query: "", matches: [], activeIdx: -1 };
    const countEl = document.getElementById("pdf-find-count");
    if (countEl) { countEl.textContent = ""; countEl.classList.remove("no-match"); }
    this.renderViewport();
  },

  runFind({ jump = true } = {}) {
    const q = (document.getElementById("pdf-find-input")?.value || "").trim();
    this.findState.query = q;
    this.findState.matches = [];
    this.findState.activeIdx = -1;
    this.renderViewport();
    const countEl = document.getElementById("pdf-find-count");
    if (!q) {
      if (countEl) { countEl.textContent = ""; countEl.classList.remove("no-match"); }
      return;
    }
    const marks = Array.from(this.viewportEl?.querySelectorAll("mark.pdf-find-hit") || []);
    this.findState.matches = marks;
    if (marks.length === 0) {
      if (countEl) { countEl.textContent = "无结果"; countEl.classList.add("no-match"); }
      return;
    }
    this.findState.activeIdx = 0;
    this.focusPdfFindMatch(jump);
  },

  focusPdfFindMatch(scroll = true) {
    const marks = this.findState.matches;
    const idx = this.findState.activeIdx;
    if (idx < 0 || idx >= marks.length) return;
    marks.forEach((m, i) => m.classList.toggle("active", i === idx));
    if (scroll) marks[idx].scrollIntoView({ behavior: "smooth", block: "center" });
    const countEl = document.getElementById("pdf-find-count");
    if (countEl) { countEl.textContent = `${idx + 1} / ${marks.length}`; countEl.classList.remove("no-match"); }
  },

  navigateFind(delta) {
    const total = this.findState.matches.length;
    if (total === 0) { this.runFind({ jump: true }); return; }
    this.findState.activeIdx = (this.findState.activeIdx + delta + total) % total;
    this.focusPdfFindMatch(true);
  },

  openSignaturePadModal() {
    let hasInk = false;
    let onWinMouseUp = null;
    openModal({
      title: "本地手写电子签名板（零上传隐私保护）",
      bodyHtml: `
        <div style="font-size:12px;color:var(--ink-secondary);margin-bottom:8px;">在下方画板按住鼠标手写签名，或点击「一键生成艺术手写签名」：</div>
        <canvas id="pdf-sig-canvas" width="540" height="160" style="width:100%;height:160px;background:#fbfaf7;border:1px dashed var(--border-strong);border-radius:8px;cursor:crosshair;"></canvas>
        <div style="display:flex;justify-content:space-between;margin-top:8px;">
          <button type="button" class="btn btn-sm" id="pdf-sig-clear">清空重签</button>
          <button type="button" class="btn btn-sm" id="pdf-sig-auto">✒ 一键生成艺术手写签名</button>
        </div>
      `,
      confirmText: "置入当前 PDF 页面",
      onMount: (body) => {
        const cvs = body.querySelector("#pdf-sig-canvas");
        const ctx = cvs.getContext("2d");
        ctx.strokeStyle = "#181715";
        ctx.lineWidth = 2.6;
        ctx.lineCap = "round";
        let drawing = false;

        const drawAutoSig = () => {
          ctx.clearRect(0, 0, cvs.width, cvs.height);
          ctx.save();
          ctx.strokeStyle = "#14213d";
          ctx.lineWidth = 2.8;
          ctx.beginPath();
          ctx.moveTo(95, 108);
          ctx.bezierCurveTo(135, 38, 175, 132, 220, 72);
          ctx.bezierCurveTo(255, 30, 270, 118, 325, 86);
          ctx.bezierCurveTo(368, 62, 412, 98, 455, 76);
          ctx.stroke();
          ctx.font = "italic 600 22px Georgia, serif";
          ctx.fillStyle = "#14213d";
          ctx.fillText("Z. Xue · Approved", 172, 134);
          ctx.restore();
          hasInk = true;
        };
        drawAutoSig();

        const getPos = (e) => {
          const r = cvs.getBoundingClientRect();
          return {
            x: (e.clientX - r.left) * (cvs.width / Math.max(1, r.width)),
            y: (e.clientY - r.top) * (cvs.height / Math.max(1, r.height))
          };
        };
        cvs.onmousedown = (e) => {
          if (!hasInk) ctx.clearRect(0, 0, cvs.width, cvs.height);
          drawing = true;
          hasInk = true;
          const p = getPos(e);
          ctx.beginPath();
          ctx.moveTo(p.x, p.y);
        };
        cvs.onmousemove = (e) => {
          if (!drawing) return;
          const p = getPos(e);
          ctx.lineTo(p.x, p.y);
          ctx.stroke();
        };
        onWinMouseUp = () => { drawing = false; };
        window.addEventListener("mouseup", onWinMouseUp);

        body.querySelector("#pdf-sig-clear").onclick = () => {
          ctx.clearRect(0, 0, cvs.width, cvs.height);
          hasInk = false;
        };
        body.querySelector("#pdf-sig-auto").onclick = drawAutoSig;
      },
      onClose: () => {
        if (onWinMouseUp) {
          window.removeEventListener("mouseup", onWinMouseUp);
          onWinMouseUp = null;
        }
      },
      onConfirm: (body) => {
        if (!hasInk) {
          showToast("签名画板为空，请先手写签名或点击一键生成", "!");
          return false;
        }
        const cvs = body.querySelector("#pdf-sig-canvas");
        const pg = this.currentPage();
        if (pg && cvs) {
          this.pushUndoSnapshot();
          pg.annotations = pg.annotations || [];
          pg.annotations.push({
            id: `sig_${Date.now()}`,
            type: "signature",
            x: 240,
            y: 440,
            w: 190,
            h: 56,
            imgUrl: cvs.toDataURL("image/png")
          });
          this.renderAll();
          showToast("手写电子签名已置入 PDF 页面");
          this.notifyChanged();
        }
      }
    });
  },

  convertPdfToProse() {
    const htmlParts = [];
    this.state.pages.forEach((pg, idx) => {
      htmlParts.push(`<h2>${escapeXml(pg.title || `第 ${idx + 1} 页`)}</h2>`);
      this._getScrubbedPageLines(pg).forEach(line => htmlParts.push(`<p>${escapeXml(line)}</p>`));
    });
    if (this.onSendToProse) {
      this.onSendToProse({ title: `${this.state.title}（PDF无损转Word）`, html: htmlParts.join("\n"), watermark: this.state.watermark || "" });
      showToast("已零会员墙一键将 PDF 完整转入「AirDoc 轻氧文字」继续深度编辑！");
    }
  },

  exportPdfAsDocx() {
    const blocks = [];
    this.state.pages.forEach((pg, idx) => {
      blocks.push({ type: "h2", text: pg.title || `第 ${idx + 1} 页`, bold: true });
      this._getScrubbedPageLines(pg).forEach(l => blocks.push({ type: "p", text: l }));
    });
    triggerDownload(`${this.state.title}_转换版.docx`, exportDocxFromBlocks(blocks, this.state.title), "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    showToast(`已免费将 PDF 转换为 Word 文档 (${this.state.title}_转换版.docx)`);
  },

  exportPdfAsMarkdown() {
    const md = this.state.pages.map((pg, idx) => `## ${pg.title || `Page ${idx + 1}`}\n\n${this._getScrubbedPageLines(pg).join("\n\n")}`).join("\n\n---\n\n");
    triggerDownload(`${this.state.title}.md`, md, "text/markdown;charset=utf-8");
    showToast(`已免费提取 PDF 全文为 Markdown (${this.state.title}.md)`);
  },

  async exportStandardPdf() {
    const pdfBytes = await this._buildFullPdfBytesAsync(this.state.pages, this.state.title, {
      bookmarks: this.state.bookmarks || []
    });
    triggerDownload(`${this.state.title}.pdf`, pdfBytes, "application/pdf");
    showToast(`已导出含原地改字、全量签章批注与书签大纲的标准 PDF (${this.state.title}.pdf)`);
  },

  async saveDocument({ format = "pdf", baseName = "", directPath = "", saveAs = false } = {}) {
    const title = (baseName || this.state.title || "未命名PDF").trim();
    if (baseName) this.state.title = title;
    const opts = { directPath, saveAs };
    if (format === "docx") {
      const blocks = [];
      this.state.pages.forEach((pg, idx) => {
        blocks.push({ type: "h2", text: pg.title || `第 ${idx + 1} 页`, bold: true });
        this._getScrubbedPageLines(pg).forEach(l => blocks.push({ type: "p", text: l }));
      });
      return saveFileSmart(`${title}.docx`, exportDocxFromBlocks(blocks, title), "application/vnd.openxmlformats-officedocument.wordprocessingml.document", opts);
    }
    if (format === "md") {
      const md = this.state.pages.map((pg, idx) => `## ${pg.title || `Page ${idx + 1}`}\n\n${this._getScrubbedPageLines(pg).join("\n\n")}`).join("\n\n---\n\n");
      return saveFileSmart(`${title}.md`, md, "text/markdown;charset=utf-8", opts);
    }
    const pdfBytes = await this._buildFullPdfBytesAsync(this.state.pages, title, {
      bookmarks: this.state.bookmarks || []
    });
    return saveFileSmart(`${title}.pdf`, pdfBytes, "application/pdf", opts);
  },

  renderAll() {
    this.renderThumbnails();
    this.renderViewport();
    this.renderInspector();
    this.syncUndoRedoButtons();
  },

  /* ---------- v1.12.0–v1.13.0 AirPDF Pro Toolkit ---------- */
  _mapScreenDeltaToPage(dxScreen, dyScreen, rotation = 0, zoom = 1) {
    const z = Number(zoom) > 0 ? Number(zoom) : 1;
    const dx = dxScreen / z;
    const dy = dyScreen / z;
    const rot = ((Number(rotation) || 0) % 360 + 360) % 360;
    if (rot === 90) return { dx: dy, dy: -dx };
    if (rot === 180) return { dx: -dx, dy: -dy };
    if (rot === 270) return { dx: -dy, dy: dx };
    return { dx, dy };
  },

  setLeftTab(tab = "pages") {
    this.state.leftTab = tab === "bookmarks" ? "bookmarks" : "pages";
    document.getElementById("pdf-tab-pages")?.classList.toggle("active", this.state.leftTab === "pages");
    document.getElementById("pdf-tab-bookmarks")?.classList.toggle("active", this.state.leftTab === "bookmarks");
    this.renderThumbnails();
  },

  addBookmarkForCurrentPage() {
    const pg = this.currentPage();
    if (!pg) return;
    const pIdx = this.state.activePageIdx;
    const defLabel = (pg.title || `第 ${pIdx + 1} 页`).slice(0, 28);
    openModal({
      title: `添加书签（第 ${pIdx + 1} 页）`,
      bodyHtml: `<div class="dialog-field"><label>书签名称</label><input id="pdf-bm-label" class="dialog-input" value="${escapeXml(defLabel)}"/></div>`,
      confirmText: "添加书签",
      onConfirm: () => {
        const label = (document.getElementById("pdf-bm-label")?.value || "").trim() || defLabel;
        this.pushUndoSnapshot();
        this.state.bookmarks = this.state.bookmarks || [];
        this.state.bookmarks.push({ id: `bm_${Date.now()}`, pageIdx: pIdx, label });
        this.setLeftTab("bookmarks");
        this.notifyChanged();
        showToast(`已为第 ${pIdx + 1} 页添加书签「${label}」`);
      }
    });
  },

  toggleInkDrawMode(force = null) {
    const next = typeof force === "boolean" ? (force ? "ink" : "none") : (this.state.drawTool === "ink" ? "none" : "ink");
    this.state.drawTool = next;
    if (next === "ink" && this.state.inlineEditMode) {
      this.state.inlineEditMode = false;
      document.getElementById("pdf-btn-edit-text")?.classList.remove("active");
    }
    const btn = document.getElementById("pdf-btn-ink");
    if (btn) {
      btn.classList.toggle("active", next === "ink");
      btn.textContent = next === "ink" ? "✎ 自由画笔批注 (绘制中 · 点击退出)" : "✎ 自由画笔批注 (开/关)";
    }
    this.viewportEl?.classList.toggle("pdf-ink-active", next === "ink");
    this.renderViewport();
    showToast(next === "ink" ? "自由画笔已开启：直接在任意 PDF 页面按住鼠标手绘批注" : "已退出自由画笔模式", "i");
  },

  addVectorShape(kind = "rect") {
    const pg = this.currentPage();
    if (!pg) return;
    this.pushUndoSnapshot();
    pg.annotations = pg.annotations || [];
    pg.annotations.push({
      id: `shp_${Date.now()}`,
      type: kind === "arrow" ? "arrow" : "rect",
      x: 130 + (pg.annotations.length * 24) % 180,
      y: 180 + (pg.annotations.length * 28) % 240,
      w: kind === "arrow" ? 130 : 210,
      h: kind === "arrow" ? 44 : 88,
      color: "#dc2626",
      text: kind === "arrow" ? "指示箭头" : "红框重点标注"
    });
    this.renderAll();
    this.notifyChanged();
    showToast(kind === "arrow" ? "已插入矢量指示箭头（可拖拽移位与缩放）" : "已插入矢量矩形高亮框（可拖拽移位与缩放）");
  },

  addFormFillMark(kind = "check") {
    const pg = this.currentPage();
    if (!pg) return;
    this.pushUndoSnapshot();
    const map = {
      check: { label: "✓", color: "#15803d", size: 24, name: "勾选 ✓" },
      cross: { label: "✗", color: "#dc2626", size: 24, name: "叉号 ✗" },
      dot:   { label: "●", color: "#181715", size: 18, name: "圆点 ●" },
      date:  { label: new Date().toISOString().slice(0, 10), color: "#1d4ed8", size: 14, name: "今日日期" }
    };
    const m = map[kind] || map.check;
    pg.annotations = pg.annotations || [];
    pg.annotations.push({
      id: `ff_${Date.now()}`,
      type: "formfill",
      x: 190 + (pg.annotations.length * 22) % 200,
      y: 260 + (pg.annotations.length * 26) % 220,
      color: m.color,
      fontSize: m.size,
      text: m.label
    });
    this.renderAll();
    this.notifyChanged();
    showToast(`已插入填表符号「${m.name}」（拖拽至表格任意位置）`);
  },

  openBatesModal() {
    const b = this.state.bates || { enabled: false, prefix: "CONF-", start: 1, pad: 4, headerText: "" };
    openModal({
      title: "贝茨编号（Bates Numbering）与页眉页脚",
      bodyHtml: `
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;margin-bottom:10px;">
          <input type="checkbox" id="pdf-bates-en" ${b.enabled ? "checked" : ""}/> 启用自动连续贝茨编号（适用于法务合同 / 审计底稿）
        </label>
        <div class="dialog-row">
          <div class="dialog-field"><label>编号前缀</label><input id="pdf-bates-pre" class="dialog-input" value="${escapeXml(b.prefix || "CONF-")}"/></div>
          <div class="dialog-field"><label>起始序号</label><input id="pdf-bates-start" type="number" class="dialog-input" value="${b.start || 1}"/></div>
          <div class="dialog-field"><label>补零位数</label><input id="pdf-bates-pad" type="number" min="2" max="8" class="dialog-input" value="${b.pad || 4}"/></div>
        </div>
        <div class="dialog-field"><label>全局顶部页眉文案（可选）</label><input id="pdf-bates-hdr" class="dialog-input" value="${escapeXml(b.headerText || "")}" placeholder="如：绝密商业协议 · 仅供内部审阅"/></div>
      `,
      confirmText: "应用到全部页面",
      onConfirm: () => {
        this.pushUndoSnapshot();
        this.state.bates = {
          enabled: !!document.getElementById("pdf-bates-en")?.checked,
          prefix: document.getElementById("pdf-bates-pre")?.value || "CONF-",
          start: Math.max(0, Number(document.getElementById("pdf-bates-start")?.value) || 1),
          pad: Math.max(2, Math.min(8, Number(document.getElementById("pdf-bates-pad")?.value) || 4)),
          headerText: (document.getElementById("pdf-bates-hdr")?.value || "").trim()
        };
        this.renderAll();
        this.notifyChanged();
        const sample = formatBatesNumber(this.state.bates.prefix, this.state.bates.start, this.state.bates.pad, 0);
        showToast(this.state.bates.enabled ? `已启用贝茨编号（首页编号：${sample}）` : "已更新页眉设置并关闭贝茨编号");
      }
    });
  },

  openMetadataModal() {
    const m = this.state.meta || { author: "AirOffice", subject: "", keywords: "" };
    openModal({
      title: "PDF 文档元数据与属性编辑",
      bodyHtml: `
        <div class="dialog-field"><label>文档标题 (Title)</label><input id="pdf-meta-title" class="dialog-input" value="${escapeXml(this.state.title || "")}"/></div>
        <div class="dialog-field"><label>作者 (Author)</label><input id="pdf-meta-author" class="dialog-input" value="${escapeXml(m.author || "")}"/></div>
        <div class="dialog-field"><label>主题摘要 (Subject)</label><input id="pdf-meta-subj" class="dialog-input" value="${escapeXml(m.subject || "")}"/></div>
        <div class="dialog-field"><label>关键词 (Keywords，逗号分隔)</label><input id="pdf-meta-kw" class="dialog-input" value="${escapeXml(m.keywords || "")}"/></div>
      `,
      confirmText: "保存元数据",
      onConfirm: () => {
        this.pushUndoSnapshot();
        const nextTitle = (document.getElementById("pdf-meta-title")?.value || "").trim();
        if (nextTitle) {
          this.state.title = nextTitle;
          const docTitleInp = document.getElementById("doc-title-input");
          if (docTitleInp && document.getElementById("studio-pdf")?.classList.contains("active")) {
            docTitleInp.value = nextTitle;
          }
        }
        this.state.meta = {
          author: (document.getElementById("pdf-meta-author")?.value || "").trim(),
          subject: (document.getElementById("pdf-meta-subj")?.value || "").trim(),
          keywords: (document.getElementById("pdf-meta-kw")?.value || "").trim()
        };
        this.renderInspector();
        this.notifyChanged();
        showToast("PDF 文档元数据已更新");
      }
    });
  },

  openPdfCompareModal() {
    const fullText = this.state.pages.map(p => [p.title, ...(p.textLines || [])].filter(Boolean).join("\n")).join("\n");
    openModal({
      title: "PDF 文本版本差异对比（Redline Diff）",
      hideFooter: true,
      bodyHtml: `
        <div class="json-diff-modal">
          <div class="json-diff-inputs">
            <div>
              <label class="tab-group-field"><span>当前 PDF 全文</span>
                <textarea id="pdf-cmp-left" class="json-diff-ta" spellcheck="false">${escapeXml(fullText)}</textarea>
              </label>
            </div>
            <div>
              <label class="tab-group-field"><span>对照版本（粘贴另一份 PDF 或合同文本）</span>
                <textarea id="pdf-cmp-right" class="json-diff-ta" spellcheck="false">${escapeXml(fullText)}</textarea>
              </label>
            </div>
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;margin:10px 0;">
            <span id="pdf-cmp-sum" style="font-size:12px;color:var(--ink-secondary);">点击「开始对比」自动标红删改与新增条款</span>
            <button type="button" class="btn btn-sm btn-primary" id="pdf-cmp-run">开始对比</button>
          </div>
          <div class="word-compare-preview" id="pdf-cmp-res"></div>
        </div>
      `,
      onMount: (body) => {
        body.querySelector("#pdf-cmp-run")?.addEventListener("click", () => {
          const res = computeTextWordDiff(body.querySelector("#pdf-cmp-left").value, body.querySelector("#pdf-cmp-right").value);
          body.querySelector("#pdf-cmp-sum").textContent = res.summary.totalChanges === 0
            ? "✓ 两份文档正文完全一致（0 处差异）"
            : `共发现 ${res.summary.totalChanges} 处差异：+${res.summary.added} 新增 · -${res.summary.removed} 删除`;
          body.querySelector("#pdf-cmp-res").innerHTML = res.html;
        });
      }
    });
  },

  async exportCurrentPagePng() {
    const pg = this.currentPage();
    if (!pg) return;
    const pIdx = this.state.activePageIdx;
    await preloadPdfAnnotationImages([pg]);

    const baseW = 760, baseH = 1040;
    const pxW = baseW * 2, pxH = baseH * 2;
    const srcCvs = document.createElement("canvas");
    srcCvs.width = pxW;
    srcCvs.height = pxH;
    const srcCtx = srcCvs.getContext("2d");
    paintPdfPageToCanvas(srcCtx, pg, pIdx, this.state.pages.length, pxW, pxH, {
      watermark: this.state.watermark || "",
      showPageNumbers: !!this.state.showPageNumbers,
      bates: this.state.bates || null,
      frameWidth: baseW,
      frameHeight: baseH
    });

    const rot = ((Number(pg.rotation) || 0) % 360 + 360) % 360;
    let outCvs = srcCvs;
    if (rot !== 0) {
      outCvs = document.createElement("canvas");
      const swapped = rot === 90 || rot === 270;
      outCvs.width = swapped ? pxH : pxW;
      outCvs.height = swapped ? pxW : pxH;
      const rCtx = outCvs.getContext("2d");
      rCtx.translate(outCvs.width / 2, outCvs.height / 2);
      rCtx.rotate((rot * Math.PI) / 180);
      rCtx.drawImage(srcCvs, -pxW / 2, -pxH / 2);
    }

    const fname = `${this.state.title || "document"}-P${pIdx + 1}.png`;
    outCvs.toBlob((blob) => {
      if (blob) {
        triggerDownload(fname, blob, "image/png");
        showToast(`已导出第 ${pIdx + 1} 页高清 PNG（含全量签章与批注：${fname}）`);
      }
    }, "image/png");
  },

  renderThumbnails() {
    if (!this.thumbListEl) return;
    if (this.state.leftTab === "bookmarks") {
      const custom = this.state.bookmarks || [];
      const customHtml = custom.length > 0
        ? `<div class="pdf-bm-section-title">自定义书签 (${custom.length})</div>` + custom.map(bm => `
            <div class="pdf-bm-row" data-bm-jump="${bm.pageIdx}">
              <span class="pdf-bm-pg">P${bm.pageIdx + 1}</span>
              <span class="pdf-bm-txt">${escapeXml(bm.label)}</span>
              <button type="button" class="pdf-bm-del" data-del-bm="${escapeXml(bm.id)}" title="删除书签">×</button>
            </div>
          `).join("")
        : `<div style="font-size:11.5px;color:var(--ink-tertiary);padding:6px 4px 10px;">点击右上角「+ 书签」标记重点页</div>`;
      const autoHtml = `<div class="pdf-bm-section-title">文档目录大纲</div>` + this.state.pages.map((pg, idx) => `
        <div class="pdf-bm-row ${idx === this.state.activePageIdx ? "active" : ""}" data-bm-jump="${idx}">
          <span class="pdf-bm-pg">P${idx + 1}</span>
          <span class="pdf-bm-txt">${escapeXml(pg.title || `第 ${idx + 1} 页`)}</span>
        </div>
      `).join("");
      this.thumbListEl.innerHTML = customHtml + autoHtml;
      this.thumbListEl.querySelectorAll("[data-bm-jump]").forEach(row => {
        row.onclick = (e) => {
          if (e.target.closest("[data-del-bm]")) return;
          this.state.activePageIdx = Math.max(0, Math.min(Number(row.getAttribute("data-bm-jump")) || 0, this.state.pages.length - 1));
          this.renderAll();
          document.getElementById(`pdf-page-dom-${this.state.activePageIdx}`)?.scrollIntoView({ behavior: "smooth", block: "start" });
        };
      });
      this.thumbListEl.querySelectorAll("[data-del-bm]").forEach(btn => {
        btn.onclick = (e) => {
          e.stopPropagation();
          const id = btn.getAttribute("data-del-bm");
          this.pushUndoSnapshot();
          this.state.bookmarks = (this.state.bookmarks || []).filter(b => b.id !== id);
          this.renderThumbnails();
          this.notifyChanged();
        };
      });
    } else {
      this.thumbListEl.innerHTML = this.state.pages.map((pg, idx) => `
        <div class="pdf-thumb-card ${idx === this.state.activePageIdx ? "active" : ""}" data-pdf-page="${idx}">
          <div style="display:flex;justify-content:space-between;font-size:11px;font-weight:600;margin-bottom:4px;">
            <span>第 ${idx + 1} 页</span>
            <span style="color:var(--ink-tertiary);">${pg.rotation ? `${pg.rotation}°` : "A4"}</span>
          </div>
          <div style="font-size:11.5px;color:var(--ink-secondary);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeXml(pg.title || "")}</div>
        </div>
      `).join("");

      this.thumbListEl.querySelectorAll("[data-pdf-page]").forEach(card => {
        card.onclick = () => {
          this.state.activePageIdx = Number(card.getAttribute("data-pdf-page"));
          this.renderAll();
          document.getElementById(`pdf-page-dom-${this.state.activePageIdx}`)?.scrollIntoView({ behavior: "smooth", block: "start" });
        };
      });
    }

    const statEl = document.getElementById("status-metric-primary");
    if (statEl && document.getElementById("studio-pdf")?.classList.contains("active")) {
      const annotCount = this.state.pages.reduce((s, p) => s + (p.annotations?.length || 0) + (p.inkStrokes?.length || 0), 0);
      statEl.textContent = `${this.state.pages.length} 页 · 批注 ${annotCount}`;
    }
  },

  renderViewport() {
    if (!this.viewportEl) return;
    const editableAttr = this.state.inlineEditMode ? 'contenteditable="true"' : 'contenteditable="false"';
    const q = (this.findState?.query || "").trim();
    const qRx = q ? new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi") : null;
    const highlightText = (raw) => {
      const escaped = escapeXml(raw || "");
      if (!qRx || this.state.inlineEditMode) return escaped;
      qRx.lastIndex = 0;
      return escaped.replace(qRx, (m) => `<mark class="pdf-find-hit">${m}</mark>`);
    };
    const bates = this.state.bates || {};
    const resizableTypes = new Set(["sticky", "redact", "seal", "rect", "arrow", "stamp", "signature"]);

    this.viewportEl.innerHTML = this.state.pages.map((pg, pIdx) => {
      const wmHtml = this.state.watermark
        ? `<div class="word-Watermark-layer">${Array(8).fill(`<span>${escapeXml(this.state.watermark)}</span>`).join("")}</div>`
        : "";

      const linesHtml = (pg.textLines || []).map((line, lIdx) => {
        const isHl = pg.highlightedIdx === lIdx;
        const hlStyle = isHl ? "background:#fef08a;padding:2px 4px;border-radius:3px;" : "";
        return `<p class="pdf-editable-line" ${editableAttr} data-pdf-pidx="${pIdx}" data-pdf-lidx="${lIdx}" style="margin:0 0 14px;font-size:14.5px;line-height:1.75;color:#23211e;"><span style="${hlStyle}">${highlightText(line)}</span></p>`;
      }).join("");

      const annotsHtml = (pg.annotations || []).map(a => {
        let inner = "";
        if (a.type === "sticky") {
          const wStyle = a.w ? `width:${a.w}px;max-width:none;` : "";
          const hStyle = a.h ? `min-height:${a.h}px;` : "";
          inner = `<div class="pdf-sticky-note" data-annot-edit="1" contenteditable="true" style="${wStyle}${hStyle}">${escapeXml(a.text)}</div>`;
        } else if (a.type === "redact") {
          const wStyle = a.w ? `width:${a.w}px;` : "";
          const hStyle = a.h ? `height:${a.h}px;display:flex;align-items:center;overflow:hidden;` : "";
          inner = `<div class="pdf-redaction-box" style="${wStyle}${hStyle}" title="隐私脱敏遮罩（导出时彻底擦除底层文字）">${escapeXml(a.text)}</div>`;
        } else if (a.type === "seal") {
          const sz = a.w || 96;
          inner = `<div class="pdf-seal-stamp" style="width:${sz}px;height:${sz}px;" title="双击可编辑印章文字">★<br/>${escapeXml(a.text).replace(/\n/g, "<br/>")}</div>`;
        } else if (a.type === "rect") {
          inner = `<div class="pdf-shape-rect" style="width:${a.w || 210}px;height:${a.h || 88}px;border-color:${escapeXml(a.color || "#dc2626")};"></div>`;
        } else if (a.type === "arrow") {
          inner = `<svg class="pdf-shape-arrow" width="${a.w || 130}" height="${a.h || 44}" viewBox="0 0 130 44" preserveAspectRatio="none"><line x1="6" y1="36" x2="116" y2="10" stroke="${escapeXml(a.color || "#dc2626")}" stroke-width="3" stroke-linecap="round"/><polyline points="102,4 120,9 109,24" fill="none" stroke="${escapeXml(a.color || "#dc2626")}" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
        } else if (a.type === "formfill") {
          inner = `<div class="pdf-formfill-mark" data-annot-edit="1" style="color:${escapeXml(a.color || "#15803d")};font-size:${a.fontSize || 22}px;" contenteditable="true">${escapeXml(a.text)}</div>`;
        } else if (a.type === "stamp") {
          const wStyle = a.w ? `width:${a.w}px;` : "";
          const hStyle = a.h ? `min-height:${a.h}px;` : "";
          inner = `<div class="pdf-preset-stamp stamp-${escapeXml(a.stampKind || "approved")}" style="border-color:${escapeXml(a.color || "#15803d")};color:${escapeXml(a.color || "#15803d")};${wStyle}${hStyle}" title="双击可自定义印章标题">
            <div class="pdf-stamp-main">${escapeXml(a.icon || "✓")} ${escapeXml(a.title || "已审阅")}</div>
            <div class="pdf-stamp-sub">${escapeXml(a.sub || "APPROVED")} · ${escapeXml(a.date || "")}</div>
          </div>`;
        } else if (a.type === "signature") {
          const wPx = a.w || 190;
          const hRule = a.h ? `height:${a.h}px;` : "height:auto;";
          inner = `<img class="pdf-sig-img" src="${a.imgUrl}" alt="Signature" style="width:${wPx}px;${hRule}pointer-events:none;display:block;"/>`;
        } else {
          inner = `<div data-annot-edit="1" style="padding:4px 8px;border:1px dashed #dc2626;background:rgba(255,255,255,0.92);font-size:13px;font-weight:600;color:#991b1b;min-width:60px;" contenteditable="true">${escapeXml(a.text)}</div>`;
        }
        const resizeHtml = resizableTypes.has(a.type)
          ? `<span class="pdf-annot-resize" data-rsz-pidx="${pIdx}" data-rsz-aid="${a.id}" title="拖拽调整大小"></span>`
          : "";
        return `<div class="pdf-annot-item" data-pidx="${pIdx}" data-aid="${a.id}" style="left:${a.x}px;top:${a.y}px;">${inner}${resizeHtml}<button type="button" class="pdf-annot-del" data-del-pidx="${pIdx}" data-del-aid="${a.id}" title="删除此批注" aria-label="删除此批注">×</button></div>`;
      }).join("");

      const inkPathsHtml = (pg.inkStrokes || []).map(st =>
        `<path d="${escapeXml(st.d)}" fill="none" stroke="${escapeXml(st.color || "#dc2626")}" stroke-width="${st.width || 2.8}" stroke-linecap="round" stroke-linejoin="round"/>`
      ).join("");
      const batesBadge = bates.enabled
        ? `<div class="pdf-bates-stamp">${escapeXml(formatBatesNumber(bates.prefix, bates.start, bates.pad, pIdx))}</div>`
        : "";
      const topHeaderLeft = bates.headerText ? escapeXml(bates.headerText) : "";

      return `
        <div class="pdf-page-frame" id="pdf-page-dom-${pIdx}" data-pdf-frame-idx="${pIdx}" style="transform:rotate(${pg.rotation || 0}deg);">
          ${wmHtml}
          ${(this.state.showPageNumbers || topHeaderLeft) ? `<div style="display:flex;justify-content:space-between;font-size:11px;color:#78716c;border-bottom:1px solid #e7e5e4;padding-bottom:10px;margin-bottom:24px;"><span>${topHeaderLeft}</span><span>${this.state.showPageNumbers ? `${pIdx + 1} / ${this.state.pages.length}` : ""}</span></div>` : ""}
          <h2 class="pdf-editable-line" ${editableAttr} data-pdf-title-pidx="${pIdx}" style="margin:0 0 20px;font-size:21px;color:#181715;font-family:var(--font-serif);">${highlightText(pg.title || "")}</h2>
          <div>${linesHtml}</div>
          <svg class="pdf-ink-svg ${this.state.drawTool === "ink" ? "drawing" : ""}" data-ink-pidx="${pIdx}">${inkPathsHtml}</svg>
          <div class="pdf-annotation-layer">${annotsHtml}</div>
          ${batesBadge}
        </div>
      `;
    }).join("");

    // Bind Freehand SVG Ink Drawing when drawTool === "ink"
    if (this.state.drawTool === "ink") {
      this.viewportEl.querySelectorAll(".pdf-ink-svg").forEach(svgEl => {
        const pIdx = Number(svgEl.getAttribute("data-ink-pidx"));
        let activePath = null;
        let pts = [];
        const toLocalPt = (e) => {
          const rect = svgEl.getBoundingClientRect();
          const pg = this.state.pages[pIdx];
          const rot = ((Number(pg?.rotation) || 0) % 360 + 360) % 360;
          const w = svgEl.clientWidth || 760;
          const h = svgEl.clientHeight || 1040;
          const rx = (e.clientX - rect.left) / Math.max(1, rect.width);
          const ry = (e.clientY - rect.top) / Math.max(1, rect.height);
          if (rot === 90) return { x: Math.round(ry * w), y: Math.round((1 - rx) * h) };
          if (rot === 180) return { x: Math.round((1 - rx) * w), y: Math.round((1 - ry) * h) };
          if (rot === 270) return { x: Math.round((1 - ry) * w), y: Math.round(rx * h) };
          return { x: Math.round(rx * w), y: Math.round(ry * h) };
        };
        svgEl.addEventListener("pointerdown", (e) => {
          e.preventDefault();
          const { x, y } = toLocalPt(e);
          pts = [`M ${x} ${y}`];
          activePath = document.createElementNS("http://www.w3.org/2000/svg", "path");
          activePath.setAttribute("fill", "none");
          activePath.setAttribute("stroke", "#dc2626");
          activePath.setAttribute("stroke-width", "2.8");
          activePath.setAttribute("stroke-linecap", "round");
          activePath.setAttribute("stroke-linejoin", "round");
          activePath.setAttribute("d", pts[0]);
          svgEl.appendChild(activePath);
          svgEl.setPointerCapture?.(e.pointerId);
        });
        svgEl.addEventListener("pointermove", (e) => {
          if (!activePath) return;
          const { x, y } = toLocalPt(e);
          pts.push(`L ${x} ${y}`);
          activePath.setAttribute("d", pts.join(" "));
        });
        const finishInk = () => {
          if (!activePath) return;
          const d = pts.join(" ");
          const pg = this.state.pages[pIdx];
          if (pg && pts.length > 1) {
            this.pushUndoSnapshot();
            pg.inkStrokes = pg.inkStrokes || [];
            pg.inkStrokes.push({ id: `ink_${Date.now()}`, d, color: "#dc2626", width: 2.8 });
            this.state.activePageIdx = pIdx;
            this.renderThumbnails();
            this.renderInspector();
            this.notifyChanged();
          }
          activePath = null;
          pts = [];
        };
        svgEl.addEventListener("pointerup", finishInk);
        svgEl.addEventListener("pointercancel", finishInk);
      });
    }

    // Bind Direct In-Place PDF Text Editing listeners!
    this.viewportEl.querySelectorAll("[data-pdf-lidx]").forEach(pNode => {
      pNode.addEventListener("focusin", () => {
        if (this.state.inlineEditMode) this.pushUndoSnapshot();
      });
      pNode.addEventListener("input", () => {
        const pIdx = Number(pNode.getAttribute("data-pdf-pidx"));
        const lIdx = Number(pNode.getAttribute("data-pdf-lidx"));
        if (this.state.pages[pIdx]?.textLines) {
          this.state.pages[pIdx].textLines[lIdx] = pNode.innerText;
          this.notifyChanged();
        }
      });
    });
    this.viewportEl.querySelectorAll("[data-pdf-title-pidx]").forEach(hNode => {
      hNode.addEventListener("focusin", () => {
        if (this.state.inlineEditMode) this.pushUndoSnapshot();
      });
      hNode.addEventListener("input", () => {
        const pIdx = Number(hNode.getAttribute("data-pdf-title-pidx"));
        if (this.state.pages[pIdx]) {
          this.state.pages[pIdx].title = hNode.innerText;
          this.renderThumbnails();
          this.notifyChanged();
        }
      });
    });

    // Persist contenteditable annotation edits (sticky, formfill, text)!
    this.viewportEl.querySelectorAll("[data-annot-edit]").forEach(editEl => {
      const wrap = editEl.closest(".pdf-annot-item");
      if (!wrap) return;
      const pIdx = Number(wrap.getAttribute("data-pidx"));
      const aid = wrap.getAttribute("data-aid");
      editEl.addEventListener("focusin", () => {
        this.state.activePageIdx = pIdx;
        this.pushUndoSnapshot();
      });
      editEl.addEventListener("input", () => {
        const annot = this.state.pages[pIdx]?.annotations?.find(x => x.id === aid);
        if (annot) {
          annot.text = editEl.innerText;
          this.notifyChanged();
        }
      });
      editEl.addEventListener("blur", () => {
        this.renderInspector();
      });
    });

    this.viewportEl.querySelectorAll(".pdf-annot-del").forEach(delBtn => {
      delBtn.addEventListener("mousedown", (e) => e.stopPropagation());
      delBtn.addEventListener("click", (e) => {
        e.stopPropagation();
        const pIdx = Number(delBtn.getAttribute("data-del-pidx"));
        const aid = delBtn.getAttribute("data-del-aid");
        const pg = this.state.pages[pIdx];
        if (pg && Array.isArray(pg.annotations)) {
          this.pushUndoSnapshot();
          pg.annotations = pg.annotations.filter(x => x.id !== aid);
          this.renderAll();
          this.notifyChanged();
          showToast("已删除该条批注");
        }
      });
    });

    // Corner resize handle on annotations
    this.viewportEl.querySelectorAll(".pdf-annot-resize").forEach(rszEl => {
      rszEl.addEventListener("mousedown", (e) => {
        e.preventDefault();
        e.stopPropagation();
        const pIdx = Number(rszEl.getAttribute("data-rsz-pidx"));
        const aid = rszEl.getAttribute("data-rsz-aid");
        const pg = this.state.pages[pIdx];
        const annot = pg?.annotations?.find(x => x.id === aid);
        const node = rszEl.closest(".pdf-annot-item");
        if (!annot || !node) return;
        this.state.activePageIdx = pIdx;
        const sx = e.clientX, sy = e.clientY;
        const startW = Number(annot.w) || node.offsetWidth || 160;
        const startH = Number(annot.h) || node.offsetHeight || 56;
        let resized = false;

        const onMove = (ev) => {
          if (!resized && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 2) return;
          if (!resized) {
            resized = true;
            this.pushUndoSnapshot();
          }
          const d = this._mapScreenDeltaToPage(ev.clientX - sx, ev.clientY - sy, pg.rotation || 0, this.state.zoom || 1);
          if (annot.type === "seal") {
            const sz = Math.round(Math.max(56, Math.min(240, startW + Math.max(d.dx, d.dy))));
            annot.w = sz;
            annot.h = sz;
            const inner = node.querySelector(".pdf-seal-stamp");
            if (inner) { inner.style.width = `${sz}px`; inner.style.height = `${sz}px`; }
          } else {
            const nw = Math.round(Math.max(48, Math.min(640, startW + d.dx)));
            const nh = Math.round(Math.max(24, Math.min(720, startH + d.dy)));
            annot.w = nw;
            annot.h = nh;
            const target = node.firstElementChild;
            if (target) {
              if (target.tagName === "SVG") {
                target.setAttribute("width", String(nw));
                target.setAttribute("height", String(nh));
              } else {
                target.style.width = `${nw}px`;
                if (annot.type === "sticky" || annot.type === "stamp") target.style.minHeight = `${nh}px`;
                else target.style.height = `${nh}px`;
              }
            }
          }
        };
        const onUp = () => {
          window.removeEventListener("mousemove", onMove);
          window.removeEventListener("mouseup", onUp);
          if (resized) {
            this.renderInspector();
            this.notifyChanged();
          }
        };
        window.addEventListener("mousemove", onMove);
        window.addEventListener("mouseup", onUp);
      });
    });

    // Double-click seal or preset stamp to customize text
    this.viewportEl.querySelectorAll(".pdf-annot-item").forEach(node => {
      node.addEventListener("dblclick", (e) => {
        if (e.target.closest(".pdf-annot-del") || e.target.closest(".pdf-annot-resize")) return;
        const pIdx = Number(node.getAttribute("data-pidx"));
        const aid = node.getAttribute("data-aid");
        const annot = this.state.pages[pIdx]?.annotations?.find(x => x.id === aid);
        if (!annot || (annot.type !== "seal" && annot.type !== "stamp")) return;
        e.stopPropagation();
        const curVal = annot.type === "seal" ? (annot.text || "电子核准章") : (annot.title || "已审阅");
        openModal({
          title: annot.type === "seal" ? "编辑电子红章文字" : "编辑商务印章标题",
          bodyHtml: `<div class="dialog-field"><label>印章文字</label><input id="pdf-stamp-edit-inp" class="dialog-input" value="${escapeXml(curVal)}"/></div>`,
          confirmText: "应用",
          onConfirm: () => {
            const val = (document.getElementById("pdf-stamp-edit-inp")?.value || "").trim();
            if (!val) return;
            this.pushUndoSnapshot();
            if (annot.type === "seal") annot.text = val;
            else {
              annot.title = val;
              annot.text = `${val} (${annot.sub || "APPROVED"}) ${annot.date || ""}`;
            }
            this.renderAll();
            this.notifyChanged();
          }
        });
      });

      node.onmousedown = (e) => {
        if (e.button !== 0) return;
        if (e.target.closest(".pdf-annot-del") || e.target.closest(".pdf-annot-resize")) return;
        const pIdx = Number(node.getAttribute("data-pidx"));
        const aid = node.getAttribute("data-aid");
        this.state.activePageIdx = pIdx;
        const pg = this.state.pages[pIdx];
        const annot = pg?.annotations?.find(x => x.id === aid);
        if (!annot) return;
        const frame = node.closest(".pdf-page-frame");
        const sx = e.clientX, sy = e.clientY, ox = annot.x, oy = annot.y;
        let moved = false;
        const onMove = (ev) => {
          if (!moved && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 4) return;
          if (!moved) {
            moved = true;
            this.pushUndoSnapshot();
          }
          const d = this._mapScreenDeltaToPage(ev.clientX - sx, ev.clientY - sy, pg.rotation || 0, this.state.zoom || 1);
          const maxW = Math.max(80, (frame?.offsetWidth || 760) - Math.min(260, node.offsetWidth || 64) - 8);
          const maxH = Math.max(80, (frame?.offsetHeight || 1040) - Math.min(180, node.offsetHeight || 32) - 8);
          annot.x = Math.round(Math.max(8, Math.min(maxW, ox + d.dx)));
          annot.y = Math.round(Math.max(8, Math.min(maxH, oy + d.dy)));
          node.style.left = `${annot.x}px`;
          node.style.top = `${annot.y}px`;
        };
        const onUp = () => {
          window.removeEventListener("mousemove", onMove);
          window.removeEventListener("mouseup", onUp);
          if (moved) this.notifyChanged();
        };
        window.addEventListener("mousemove", onMove);
        window.addEventListener("mouseup", onUp);
      };
    });
  },

  renderInspector() {
    if (!this.inspectorEl) return;
    const pg = this.currentPage();
    const typeLabel = { sticky: "便签", redact: "脱敏", seal: "红章", stamp: "印章", signature: "签名", text: "文字", rect: "矩形", arrow: "箭头", formfill: "填表" };
    const allAnnots = [];
    this.state.pages.forEach((page, pIdx) => {
      (page.annotations || []).forEach(a => {
        allAnnots.push({
          pIdx,
          id: a.id,
          kind: typeLabel[a.type] || "批注",
          preview: String(a.title || a.text || "电子手写签名").replace(/\n/g, " ").slice(0, 22)
        });
      });
    });
    const annotSummaryHtml = allAnnots.length > 0
      ? allAnnots.map(item => `
          <button type="button" class="pdf-annot-jump" data-jump-pidx="${item.pIdx}" data-jump-aid="${escapeXml(item.id)}">
            <span class="pdf-annot-jump-pg">P${item.pIdx + 1} · ${item.kind}</span>
            <span class="pdf-annot-jump-txt">${escapeXml(item.preview)}</span>
          </button>
        `).join("")
      : `<div style="font-size:11.5px;color:var(--ink-tertiary);">暂无全文批注或签章</div>`;

    const inkCount = pg?.inkStrokes?.length || 0;
    const meta = this.state.meta || {};
    this.inspectorEl.innerHTML = `
      <div class="inspector-group">
        <h4>第 ${this.state.activePageIdx + 1} / ${this.state.pages.length} 页</h4>
        <div class="inspector-row"><span>旋转</span><span>${pg?.rotation || 0}°</span></div>
        <div class="inspector-row"><span>作者</span><span>${escapeXml(meta.author || "AirOffice")}</span></div>
        <div class="inspector-row"><span>贝茨编号</span><span>${this.state.bates?.enabled ? escapeXml(formatBatesNumber(this.state.bates.prefix, this.state.bates.start, this.state.bates.pad, this.state.activePageIdx)) : "未开启"}</span></div>
        <div class="inspector-row"><span>本页笔迹</span><span>${inkCount} 笔</span></div>
      </div>
      <div class="inspector-group">
        <h4>全文批注速览（${allAnnots.length}）</h4>
        <div class="pdf-annot-summary-list">${annotSummaryHtml}</div>
      </div>
      <div style="display:flex;flex-direction:column;gap:6px;">
        ${inkCount > 0 ? `<button type="button" class="btn btn-sm" id="pdf-undo-ink" style="width:100%;">撤销上一笔手绘</button>` : ""}
        <button type="button" class="btn btn-sm" id="pdf-clear-annots" style="width:100%;">清空本页批注与笔迹</button>
      </div>
    `;
    document.getElementById("pdf-undo-ink")?.addEventListener("click", () => {
      if (pg?.inkStrokes?.length) {
        this.pushUndoSnapshot();
        pg.inkStrokes.pop();
        this.renderAll();
        this.notifyChanged();
        showToast("已撤销上一笔手绘笔迹");
      }
    });
    document.getElementById("pdf-clear-annots")?.addEventListener("click", () => {
      if (pg && ((pg.annotations?.length || 0) > 0 || (pg.inkStrokes?.length || 0) > 0 || (pg.highlightedIdx ?? -1) >= 0)) {
        this.pushUndoSnapshot();
        pg.annotations = [];
        pg.inkStrokes = [];
        pg.highlightedIdx = -1;
        this.renderAll();
        this.notifyChanged();
        showToast("已清空本页批注与手绘笔迹");
      }
    });
    this.inspectorEl.querySelectorAll("[data-jump-pidx]").forEach(btn => {
      btn.onclick = () => {
        const pIdx = Number(btn.getAttribute("data-jump-pidx")) || 0;
        const aid = btn.getAttribute("data-jump-aid");
        this.state.activePageIdx = pIdx;
        this.renderThumbnails();
        const pageDom = document.getElementById(`pdf-page-dom-${pIdx}`);
        pageDom?.scrollIntoView({ behavior: "smooth", block: "start" });
        const annotDom = this.viewportEl?.querySelector(`.pdf-annot-item[data-aid="${aid}"]`);
        if (annotDom) {
          annotDom.classList.add("pulse-focus");
          setTimeout(() => annotDom.classList.remove("pulse-focus"), 1100);
        }
      };
    });
  },

  loadTemplatePayload(payload) {
    this.undoStack = [];
    this.redoStack = [];
    this.state.title = payload.title || "未命名 PDF";
    this.state.watermark = payload.watermark || "";
    this.state.showPageNumbers = typeof payload.showPageNumbers === "boolean" ? payload.showPageNumbers : true;
    this.state.inlineEditMode = false;
    this.state.drawTool = "none";
    this.state.activePageIdx = 0;
    this.state.bookmarks = JSON.parse(JSON.stringify(payload.bookmarks || []));
    this.state.bates = JSON.parse(JSON.stringify(payload.bates || { enabled: false, prefix: "CONF-", start: 1, pad: 4, headerText: "" }));
    this.state.meta = JSON.parse(JSON.stringify(payload.meta || { author: "AirOffice", subject: "", keywords: "" }));
    this.state.pages = JSON.parse(JSON.stringify(payload.pages || []));
    this._syncStudioUiState();
    this.renderAll();
  },

  async importFile(file, detected = null) {
    let parsed;
    try {
      const buf = detected?.buffer ?? await file.arrayBuffer();
      parsed = await parsePdfBufferAsync(buf);
    } catch (err) {
      try {
        const fallbackBuf = detected?.buffer ?? await file.arrayBuffer();
        parsed = parsePdfBuffer(fallbackBuf);
      } catch (err2) {
        showToast(`打开 PDF 失败：${err2?.message || err?.message || "文件格式损坏"}`, "!");
        throw err2;
      }
    }
    this.undoStack = [];
    this.redoStack = [];
    this.state.title = file.name.replace(/\.pdf$/i, "") || parsed.title || "未命名 PDF";
    this.state.watermark = parsed.watermark || "";
    this.state.showPageNumbers = typeof parsed.showPageNumbers === "boolean" ? parsed.showPageNumbers : true;
    this.state.meta = {
      author: parsed.meta?.author || "AirOffice",
      subject: parsed.meta?.subject || "",
      keywords: parsed.meta?.keywords || ""
    };
    this.state.bates = parsed.bates
      ? { enabled: false, prefix: "CONF-", start: 1, pad: 4, headerText: "", ...parsed.bates }
      : { enabled: false, prefix: "CONF-", start: 1, pad: 4, headerText: "" };
    this.state.bookmarks = Array.isArray(parsed.bookmarks) ? JSON.parse(JSON.stringify(parsed.bookmarks)) : [];
    this.state.inlineEditMode = false;
    this.state.cleanMeetingView = false;
    this.state.drawTool = "none";
    this.state.twoPageSpread = false;
    this.state.leftTab = "pages";
    this.state.zoom = 1;
    this.state.activePageIdx = 0;
    this.state.pages = (parsed.pages || []).map(p => ({
      ...p,
      rotation: p.rotation || 0,
      highlightedIdx: typeof p.highlightedIdx === "number" ? p.highlightedIdx : -1,
      annotations: Array.isArray(p.annotations) ? p.annotations : [],
      inkStrokes: Array.isArray(p.inkStrokes) ? p.inkStrokes : []
    }));
    this._syncStudioUiState();
    this.renderAll();
    showToast(`已自适应识别并在本地安全打开 PDF：${file.name}（共 ${this.state.pages.length} 页）`);
  },

  getSerializableState() {
    return JSON.parse(JSON.stringify(this.state));
  },

  captureTabState() {
    return {
      state: JSON.parse(JSON.stringify(this.state)),
      undoStack: JSON.parse(JSON.stringify(this.undoStack.slice(-25))),
      redoStack: JSON.parse(JSON.stringify(this.redoStack.slice(-25))),
      scrollTop: this.viewportEl?.scrollTop || 0
    };
  },

  restoreTabState(snap) {
    if (!snap || !snap.state) return;
    this.closeFindBar?.();
    this.state = JSON.parse(JSON.stringify(snap.state));
    this.undoStack = Array.isArray(snap.undoStack) ? JSON.parse(JSON.stringify(snap.undoStack)) : [];
    this.redoStack = Array.isArray(snap.redoStack) ? JSON.parse(JSON.stringify(snap.redoStack)) : [];
    if (this.viewportEl) {
      this.viewportEl.style.zoom = String(this.state.zoom || 1);
    }
    this._syncStudioUiState();
    this.renderAll();
    requestAnimationFrame(() => {
      if (this.viewportEl) this.viewportEl.scrollTop = snap.scrollTop || 0;
    });
  },

  notifyChanged() {
    if (this.onChangeCallback) this.onChangeCallback();
  }
};
