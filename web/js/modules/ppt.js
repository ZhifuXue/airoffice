/* ==========================================================================
   AirOffice (轻氧办公) — AirSlide: Architectural Presentation Studio (ppt.js)
   Solves: Annoying "Click to add title" placeholder boxes (1-Click Pure Blank!),
           impossible-to-select overlapped background lines/shapes (Direct Layer
           Stack Picker!), non-straight lines, tedious alignment & ugly themes!
   ========================================================================== */

import { exportPptx, importPptxBuffer, buildPdfBinary, buildRasterizedTextPages, triggerDownload, saveFileSmart, escapeXml } from "../core/codecs.js";
import { importOdpBuffer, markdownSlidesToDeck, deckToMarkdownSlides, extractLegacyCfbParagraphs } from "../core/formats.js";
import { resolveOfficeFontCss, buildOfficeFontOptionsHtml, normalizeOoxmlImagesInSlides } from "../core/ooxml_common.js";
import { showToast, openModal } from "../core/vault.js";

export const STAGE_THEMES = {
  obsidianGold: { name: "曜石黑金", bg: "#151412", cardBg: "#1f1d1a", fg: "#f5f1e8", sub: "#a8a29e", accent: "#d4a86a" },
  nordicLinen:  { name: "北欧亚麻", bg: "#f5f1e9", cardBg: "#ffffff", fg: "#1c1a17", sub: "#57534e", accent: "#9a5b3c" },
  executiveNavy:{ name: "麦肯锡深蓝", bg: "#ffffff", cardBg: "#f8fafc", fg: "#0f2942", sub: "#475569", accent: "#0f2942" },
  crispSlate:   { name: "极简白灰", bg: "#ffffff", cardBg: "#f4f4f5", fg: "#18181b", sub: "#52525b", accent: "#2563eb" },
  academicInk:  { name: "学术墨韵", bg: "#fbf9f5", cardBg: "#f1ede4", fg: "#1c1917", sub: "#57534e", accent: "#7c2d12" },
  carbonIce:    { name: "科技冰青", bg: "#0b0f17", cardBg: "#111827", fg: "#f8fafc", sub: "#94a3b8", accent: "#38bdf8" },
  kyotoStone:   { name: "京都暖石", bg: "#eae6df", cardBg: "#f6f4ef", fg: "#23211e", sub: "#6b6358", accent: "#575046" },
  emeraldForest:{ name: "松石翠影", bg: "#10261e", cardBg: "#17352a", fg: "#f1f7f4", sub: "#a7f3d0", accent: "#6ee7b7" }
};

export const PptStudio = {
  _bound: false,
  _elClipboard: null,
  _nudgeUndoTs: 0,
  state: {
    title: "未命名轻氧演示",
    themeKey: "obsidianGold",
    transition: "fade",
    activeSlideIdx: 0,
    selectedElId: null,
    selectedIds: [],
    isLegacyCfb: false,
    macroEnabled: false,
    master: {
      footerText: "",
      showSlideNum: false,
      skipCover: true,
      accentStripe: false
    },
    laserActive: false,
    penActive: false,
    presenting: false,
    presenterNotesOpen: false,
    presenterBlackout: false,
    slides: []
  },

  dragCtx: null,
  artboardScale: 1,
  userZoom: 1,
  undoStack: [],
  redoStack: [],
  _presentTimerId: null,
  _presentStartMs: 0,
  _presentBuildStep: 0,
  _penDrawing: false,
  findState: { query: "", matches: [], activeIdx: -1 },
  onChangeCallback: null,

  init(onChange) {
    this.onChangeCallback = onChange;
    this.thumbListEl = document.getElementById("ppt-thumb-list");
    this.artboardEl = document.getElementById("ppt-artboard");
    this.notesInput = document.getElementById("ppt-notes-input");
    this.guideV = document.getElementById("ppt-guide-v");
    this.guideH = document.getElementById("ppt-guide-h");
    this.inspectorEl = document.getElementById("ppt-inspector-content");
    this.presenterOverlay = document.getElementById("ppt-presenter-overlay");
    this.presenterStage = document.getElementById("ppt-presenter-stage");
    this.penCanvas = document.getElementById("ppt-present-pen-canvas");
    this.laserDot = document.getElementById("ppt-laser-dot");
    this.ctxMenuEl = document.getElementById("ppt-context-menu");

    if (!this._bound) {
      this._bound = true;
      this.bindToolbar();
      this.bindCanvasDragAndPresent();
      this.initPresenterPenCanvas();

      const vp = this.artboardEl?.parentElement;
      if (vp && typeof ResizeObserver !== "undefined") {
        const ro = new ResizeObserver(() => this.fitArtboardToViewport());
        ro.observe(vp);
      }
    }
  },

  closePptContextMenu() {
    if (this.ctxMenuEl) this.ctxMenuEl.style.display = "none";
  },

  getSlideSize(slide = null) {
    const s = slide || this.currentSlide();
    return { w: s?.slideW || 960, h: s?.slideH || 540 };
  },

  fitArtboardToViewport() {
    const vp = this.artboardEl?.parentElement;
    if (!vp || !this.artboardEl || vp.clientWidth < 100) return;
    const { w, h } = this.getSlideSize();
    this.artboardEl.style.width = `${w}px`;
    this.artboardEl.style.height = `${h}px`;
    const base = Math.min(1, (vp.clientWidth - 36) / w, (vp.clientHeight - 36) / h);
    this.artboardScale = Math.max(0.32, base * (this.userZoom || 1));
    this.artboardEl.style.transform = `scale(${this.artboardScale.toFixed(3)})`;
  },

  _serializeUndoPayload() {
    return JSON.stringify({
      slides: this.state.slides,
      activeSlideIdx: this.state.activeSlideIdx,
      themeKey: this.state.themeKey,
      transition: this.state.transition,
      master: this.state.master
    });
  },

  pushUndoSnapshot(preSerialized = null) {
    const snap = preSerialized || this._serializeUndoPayload();
    if (this.undoStack[this.undoStack.length - 1] !== snap) {
      this.undoStack.push(snap);
      if (this.undoStack.length > 35) this.undoStack.shift();
      this.redoStack = [];
    }
  },

  _applyUndoPayload(payload) {
    this.state.slides = payload.slides || [];
    this.state.activeSlideIdx = Math.min(payload.activeSlideIdx || 0, Math.max(0, this.state.slides.length - 1));
    if (payload.themeKey) this.state.themeKey = payload.themeKey;
    if (payload.transition) this.state.transition = payload.transition;
    if (payload.master) this.state.master = payload.master;
    this.state.selectedElId = null;
    this.state.selectedIds = [];
    const themeSel = document.getElementById("ppt-theme-select");
    if (themeSel && STAGE_THEMES[this.state.themeKey]) themeSel.value = this.state.themeKey;
    const transSel = document.getElementById("ppt-transition-select");
    if (transSel) transSel.value = this.state.transition || "fade";
    this.renderAll();
  },

  undo() {
    if (this.undoStack.length === 0) { showToast("已回到最早步骤", "i"); return; }
    this.redoStack.push(this._serializeUndoPayload());
    const prev = JSON.parse(this.undoStack.pop());
    this._applyUndoPayload(prev);
    showToast("已撤销上一步");
    this.notifyChanged();
  },

  redo() {
    if (this.redoStack.length === 0) { showToast("没有可重做的步骤", "i"); return; }
    this.undoStack.push(this._serializeUndoPayload());
    const next = JSON.parse(this.redoStack.pop());
    this._applyUndoPayload(next);
    showToast("已重做");
    this.notifyChanged();
  },

  currentSlide() {
    return this.state.slides[this.state.activeSlideIdx] || this.state.slides[0];
  },

  currentTheme() {
    return STAGE_THEMES[this.state.themeKey] || STAGE_THEMES.obsidianGold;
  },

  duplicateSlideAt(idx) {
    const cur = this.state.slides[idx];
    if (!cur) return;
    this.pushUndoSnapshot();
    const copy = JSON.parse(JSON.stringify(cur));
    copy.id = `s_${Date.now()}`;
    (copy.elements || []).forEach((e, i) => { e.id = `el_${Date.now()}_${i}`; });
    this.state.slides.splice(idx + 1, 0, copy);
    this.state.activeSlideIdx = idx + 1;
    this.state.selectedElId = null;
    this.state.selectedIds = [];
    this.renderAll();
    showToast("已复制幻灯片");
    this.notifyChanged();
  },

  deleteSlideAt(idx) {
    if (this.state.slides.length <= 1) {
      showToast("至少保留 1 页幻灯片", "i");
      return;
    }
    this.pushUndoSnapshot();
    this.state.slides.splice(idx, 1);
    if (idx < this.state.activeSlideIdx) {
      this.state.activeSlideIdx = Math.max(0, this.state.activeSlideIdx - 1);
    } else {
      this.state.activeSlideIdx = Math.max(0, Math.min(this.state.activeSlideIdx, this.state.slides.length - 1));
    }
    this.state.selectedElId = null;
    this.state.selectedIds = [];
    this.renderAll();
    showToast("已删除该页");
    this.notifyChanged();
  },

  copySelectedElements(isCut = false) {
    const sel = this.getSelectedElements();
    if (sel.length === 0) {
      showToast(isCut ? "请先选中元素再剪切" : "请先选中元素再复制", "i");
      return;
    }
    this._elClipboard = {
      sourceSlideIdx: this.state.activeSlideIdx,
      pasteCount: 0,
      items: JSON.parse(JSON.stringify(sel))
    };
    if (isCut) {
      this.deleteSelectedElement();
      showToast(`已剪切 ${sel.length} 个元素`);
    } else {
      showToast(`已复制 ${sel.length} 个元素（可跨幻灯片 ⌘V 粘贴）`);
    }
  },

  pasteClipboardElements() {
    const slide = this.currentSlide();
    if (!slide || !this._elClipboard || !Array.isArray(this._elClipboard.items) || this._elClipboard.items.length === 0) {
      showToast("剪贴板暂无可粘贴的幻灯片元素", "i");
      return;
    }
    this.pushUndoSnapshot();
    const { w: sW, h: sH } = this.getSlideSize(slide);
    const sameSlide = this._elClipboard.sourceSlideIdx === this.state.activeSlideIdx;
    this._elClipboard.pasteCount = (this._elClipboard.pasteCount || 0) + 1;
    const offset = sameSlide ? Math.min(120, this._elClipboard.pasteCount * 22) : 0;
    const base = Date.now();
    const newIds = [];
    this._elClipboard.items.forEach((orig, idx) => {
      const copy = JSON.parse(JSON.stringify(orig));
      copy.id = `el_${base}_${idx}`;
      copy.x = Math.max(0, Math.min(sW - 40, (copy.x || 0) + offset));
      copy.y = Math.max(0, Math.min(sH - 30, (copy.y || 0) + offset));
      copy.locked = false;
      slide.elements.push(copy);
      newIds.push(copy.id);
    });
    this.state.selectedIds = newIds;
    this.state.selectedElId = newIds[0] || null;
    this.renderAll();
    showToast(`已粘贴 ${newIds.length} 个元素`);
    this.notifyChanged();
  },

  shiftElementLayer(elId, mode) {
    const slide = this.currentSlide();
    if (!slide || !Array.isArray(slide.elements)) return;
    const idx = slide.elements.findIndex(x => x.id === elId);
    if (idx < 0) return;
    if ((mode === "back" || mode === "backward") && idx === 0) return;
    if ((mode === "front" || mode === "forward") && idx === slide.elements.length - 1) return;
    this.pushUndoSnapshot();
    const [el] = slide.elements.splice(idx, 1);
    if (mode === "front") slide.elements.push(el);
    else if (mode === "back") slide.elements.unshift(el);
    else if (mode === "forward") slide.elements.splice(Math.min(slide.elements.length, idx + 1), 0, el);
    else if (mode === "backward") slide.elements.splice(Math.max(0, idx - 1), 0, el);
    this.renderAll();
    this.notifyChanged();
  },

  bindToolbar() {
    document.addEventListener("mousedown", (e) => {
      if (this.ctxMenuEl && this.ctxMenuEl.style.display !== "none" && !this.ctxMenuEl.contains(e.target)) {
        this.ctxMenuEl.style.display = "none";
      }
    });

    document.getElementById("ppt-btn-undo")?.addEventListener("click", () => this.undo());
    document.getElementById("ppt-btn-redo")?.addEventListener("click", () => this.redo());

    document.getElementById("ppt-btn-add-slide")?.addEventListener("click", () => {
      const layoutSel = document.getElementById("ppt-layout-select");
      this.addSlideWithLayout(layoutSel ? layoutSel.value : "cards");
    });

    document.getElementById("ppt-btn-pure-blank")?.addEventListener("click", () => {
      this.addSlideWithLayout("pure-blank");
    });

    document.getElementById("ppt-btn-dup-slide")?.addEventListener("click", () => {
      this.duplicateSlideAt(this.state.activeSlideIdx);
    });

    document.getElementById("ppt-btn-move-up")?.addEventListener("click", () => this.moveSlide(-1));
    document.getElementById("ppt-btn-move-down")?.addEventListener("click", () => this.moveSlide(1));

    document.getElementById("ppt-btn-del-slide")?.addEventListener("click", () => {
      this.deleteSlideAt(this.state.activeSlideIdx);
    });

    const transSel = document.getElementById("ppt-transition-select");
    if (transSel) {
      transSel.onchange = () => {
        this.pushUndoSnapshot();
        this.state.transition = transSel.value || "fade";
        const labels = { none: "无动画", fade: "柔光淡入", slide: "平滑推入", zoom: "缩放浮现" };
        showToast(`幻灯片切换动画已设为：${labels[this.state.transition] || this.state.transition}`);
        this.notifyChanged();
      };
    }

    document.getElementById("ppt-btn-grid")?.addEventListener("click", () => this.openSlideGridModal());
    document.getElementById("ppt-btn-master")?.addEventListener("click", () => this.openMasterModal());

    document.querySelectorAll("[data-ppt-insert]").forEach(btn => {
      btn.onclick = () => this.insertElement(btn.getAttribute("data-ppt-insert"));
    });

    const pptImgInp = document.getElementById("ppt-img-upload");
    document.getElementById("ppt-btn-insert-img")?.addEventListener("click", () => pptImgInp?.click());
    if (pptImgInp) {
      pptImgInp.onchange = (e) => {
        const f = e.target.files?.[0];
        if (!f) return;
        const reader = new FileReader();
        reader.onload = () => {
          this.insertElement("image", { imgUrl: reader.result, title: f.name });
        };
        reader.readAsDataURL(f);
        pptImgInp.value = "";
      };
    }

    document.querySelectorAll("[data-ppt-align]").forEach(btn => {
      btn.onclick = () => this.alignElement(btn.getAttribute("data-ppt-align"));
    });
    document.getElementById("ppt-btn-dist-h")?.addEventListener("click", () => this.distributeElementsHorizontally());
    document.getElementById("ppt-btn-dist-v")?.addEventListener("click", () => this.distributeElementsVertically());
    document.getElementById("ppt-btn-equal-w")?.addEventListener("click", () => this.equalizeSelectedSize("w"));
    document.getElementById("ppt-btn-equal-h")?.addEventListener("click", () => this.equalizeSelectedSize("h"));
    document.getElementById("ppt-btn-dup-el")?.addEventListener("click", () => this.duplicateSelectedElements());
    document.getElementById("ppt-btn-autotidy")?.addEventListener("click", () => this.autoTidyCurrentSlide());

    const themeSel = document.getElementById("ppt-theme-select");
    if (themeSel) themeSel.onchange = () => this.applyGlobalTheme(themeSel.value);

    document.getElementById("ppt-btn-toggle-inspector")?.addEventListener("click", (e) => {
      const pane = document.getElementById("ppt-right-pane");
      if (!pane) return;
      const collapsed = pane.classList.toggle("collapsed");
      e.currentTarget.classList.toggle("active", !collapsed);
      this.fitArtboardToViewport();
    });

    // PPT Deck Find Bar
    document.getElementById("ppt-btn-find")?.addEventListener("click", () => {
      const bar = document.getElementById("ppt-find-bar");
      if (bar?.classList.contains("open")) this.closeFindBar();
      else this.openFindBar();
    });
    const pptFindInp = document.getElementById("ppt-find-input");
    if (pptFindInp) {
      pptFindInp.addEventListener("input", () => this.runFind({ jump: true }));
      pptFindInp.addEventListener("keydown", (e) => {
        if (e.key === "Enter") { e.preventDefault(); this.navigateFind(e.shiftKey ? -1 : 1); }
        else if (e.key === "Escape") { e.preventDefault(); this.closeFindBar(); }
      });
    }
    document.getElementById("ppt-find-prev")?.addEventListener("click", () => this.navigateFind(-1));
    document.getElementById("ppt-find-next")?.addEventListener("click", () => this.navigateFind(1));
    document.getElementById("ppt-find-close")?.addEventListener("click", () => this.closeFindBar());

    if (this.notesInput) {
      let notesPreSnap = null;
      this.notesInput.addEventListener("focus", () => {
        notesPreSnap = this._serializeUndoPayload();
      });
      this.notesInput.oninput = () => {
        const s = this.currentSlide();
        if (s) {
          if (notesPreSnap) {
            this.pushUndoSnapshot(notesPreSnap);
            notesPreSnap = null;
          }
          s.notes = this.notesInput.value;
          this.notifyChanged();
        }
      };
    }

    document.getElementById("ppt-btn-toggle-notes")?.addEventListener("click", () => {
      const drawer = document.getElementById("ppt-notes-drawer");
      const caret = document.getElementById("ppt-notes-caret");
      if (!drawer) return;
      const open = drawer.classList.toggle("open");
      if (caret) caret.textContent = open ? "▾" : "▸";
      this.fitArtboardToViewport();
    });

    document.getElementById("ppt-btn-present")?.addEventListener("click", () => this.startPresentation());
    document.getElementById("ppt-present-prev")?.addEventListener("click", () => this.stepPresentation(-1));
    document.getElementById("ppt-present-next")?.addEventListener("click", () => this.stepPresentation(1));
    document.getElementById("ppt-present-notes-btn")?.addEventListener("click", () => this.togglePresenterNotes());
    document.getElementById("ppt-present-blackout-btn")?.addEventListener("click", () => this.togglePresenterBlackout());
    document.getElementById("ppt-present-pen-btn")?.addEventListener("click", () => this.togglePresenterPen());
    document.getElementById("ppt-present-pen-clear")?.addEventListener("click", () => this.clearPresenterPen());
    document.getElementById("ppt-present-timer")?.addEventListener("click", () => {
      this._presentStartMs = Date.now();
      this._updatePresenterTimer();
      showToast("演讲计时器已归零");
    });
    document.getElementById("ppt-present-laser")?.addEventListener("click", () => this.toggleLaser());
    document.getElementById("ppt-present-exit")?.addEventListener("click", () => this.stopPresentation());

    document.getElementById("ppt-export-pptx")?.addEventListener("click", () => this.exportAsPptx());
    document.getElementById("ppt-export-png")?.addEventListener("click", () => this.exportCurrentSlidePng());
    document.getElementById("ppt-export-md")?.addEventListener("click", () => this.exportAsMarkdownSlides());
    document.getElementById("ppt-export-pdf")?.addEventListener("click", () => this.exportAsPdf());
    document.getElementById("ppt-export-html")?.addEventListener("click", () => this.exportStandaloneHtmlDeck());

    document.addEventListener("keydown", (e) => {
      if (!document.getElementById("studio-ppt")?.classList.contains("active")) return;
      if (this.state.presenting || document.querySelector(".modal-backdrop.open")) return;
      if (["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement?.tagName) || document.activeElement?.isContentEditable) return;
      const k = e.key.toLowerCase();
      if ((e.metaKey || e.ctrlKey) && k === "z" && !e.shiftKey) {
        e.preventDefault(); this.undo();
      } else if ((e.metaKey || e.ctrlKey) && (k === "y" || (e.shiftKey && k === "z"))) {
        e.preventDefault(); this.redo();
      } else if ((e.metaKey || e.ctrlKey) && k === "d") {
        e.preventDefault(); this.duplicateSelectedElements();
      } else if ((e.metaKey || e.ctrlKey) && k === "c") {
        e.preventDefault(); this.copySelectedElements(false);
      } else if ((e.metaKey || e.ctrlKey) && k === "x") {
        e.preventDefault(); this.copySelectedElements(true);
      } else if ((e.metaKey || e.ctrlKey) && k === "v") {
        e.preventDefault(); this.pasteClipboardElements();
      } else if ((e.metaKey || e.ctrlKey) && k === "a") {
        e.preventDefault();
        const slide = this.currentSlide();
        if (slide && slide.elements.length > 0) {
          this.state.selectedIds = slide.elements.map(x => x.id);
          this.state.selectedElId = slide.elements[0].id;
          this.renderArtboard();
          this.renderInspector();
          showToast(`已全选当前页 ${slide.elements.length} 个元素（可整体拖拽或批量对齐）`);
        }
      }
    });
  },

  bindCanvasDragAndPresent() {
    document.addEventListener("mousemove", (e) => {
      if (this.state.presenting && this.state.laserActive && this.laserDot) {
        this.laserDot.style.left = `${e.clientX}px`;
        this.laserDot.style.top = `${e.clientY}px`;
      }
      if (!this.dragCtx) return;
      const rawPxDist = Math.hypot(e.clientX - this.dragCtx.startX, e.clientY - this.dragCtx.startY);
      if (!this.dragCtx.moved && rawPxDist < 3) return;
      if (!this.dragCtx.moved) {
        this.dragCtx.moved = true;
        if (this.dragCtx.preSnap) {
          this.pushUndoSnapshot(this.dragCtx.preSnap);
          this.dragCtx.preSnap = null;
        }
      }

      const sc = this.artboardScale || 1;
      const dx = (e.clientX - this.dragCtx.startX) / sc;
      const dy = (e.clientY - this.dragCtx.startY) / sc;
      const el = this.dragCtx.elObj;
      const { w: sW, h: sH } = this.getSlideSize();
      const midX = Math.round(sW / 2);
      const midY = Math.round(sH / 2);

      if (this.dragCtx.mode === "resize") {
        el.w = Math.max(40, Math.round(this.dragCtx.origW + dx));
        el.h = Math.max(2, Math.round(this.dragCtx.origH + dy));
      } else {
        let nx = Math.round(this.dragCtx.origX + dx);
        let ny = Math.round(this.dragCtx.origY + dy);

        let showV = null, showH = null;
        if (Math.abs((nx + el.w / 2) - midX) < 8) { nx = Math.round(midX - el.w / 2); showV = midX; }
        else if (Math.abs(nx - 72) < 8) { nx = 72; showV = 72; }

        if (Math.abs((ny + el.h / 2) - midY) < 8) { ny = Math.round(midY - el.h / 2); showH = midY; }
        else if (Math.abs(ny - 64) < 8) { ny = 64; showH = 64; }

        if (this.guideV) {
          this.guideV.style.display = showV !== null ? "block" : "none";
          if (showV !== null) this.guideV.style.left = `${showV}px`;
        }
        if (this.guideH) {
          this.guideH.style.display = showH !== null ? "block" : "none";
          if (showH !== null) this.guideH.style.top = `${showH}px`;
        }

        const snappedDx = nx - this.dragCtx.origX;
        const snappedDy = ny - this.dragCtx.origY;
        if (Array.isArray(this.dragCtx.multiOrig) && this.dragCtx.multiOrig.length > 1) {
          for (const m of this.dragCtx.multiOrig) {
            if (m.el.locked) continue;
            m.el.x = m.origX + snappedDx;
            m.el.y = m.origY + snappedDy;
          }
        } else {
          el.x = nx;
          el.y = ny;
        }
      }
      this.renderArtboard();
      this.renderInspector();
    });

    document.addEventListener("mouseup", () => {
      if (this.dragCtx) {
        const didMove = this.dragCtx.moved;
        this.dragCtx = null;
        if (this.guideV) this.guideV.style.display = "none";
        if (this.guideH) this.guideH.style.display = "none";
        if (didMove) {
          this.renderThumbnails();
          this.notifyChanged();
        }
      }
    });

    const deselectActive = () => {
      if (!this.state.selectedElId && (!this.state.selectedIds || this.state.selectedIds.length === 0)) return;
      this.state.selectedElId = null;
      this.state.selectedIds = [];
      this.renderArtboard();
      this.renderInspector();
    };
    this.artboardEl?.addEventListener("mousedown", (e) => {
      if (e.button === 2) return;
      if (e.target === this.artboardEl) deselectActive();
    });
    this.artboardEl?.addEventListener("contextmenu", (e) => {
      if (e.target === this.artboardEl) {
        e.preventDefault();
        this.openPptContextMenu(e.clientX, e.clientY, "canvas", null);
      }
    });
    this.artboardEl?.parentElement?.addEventListener("mousedown", (e) => {
      if (e.button === 2) return;
      if (e.target === this.artboardEl.parentElement) deselectActive();
    });

    document.addEventListener("keydown", (e) => {
      if (this.state.presenting) {
        const k = e.key.toLowerCase();
        if (e.key === "ArrowRight" || e.key === " " || e.key === "PageDown") { e.preventDefault(); this.stepPresentation(1); }
        else if (e.key === "ArrowLeft" || e.key === "PageUp") { e.preventDefault(); this.stepPresentation(-1); }
        else if (k === "n") { e.preventDefault(); this.togglePresenterNotes(); }
        else if (k === "b") { e.preventDefault(); this.togglePresenterBlackout(); }
        else if (k === "p") { e.preventDefault(); this.togglePresenterPen(); }
        else if (k === "l") { e.preventDefault(); this.toggleLaser(); }
        else if (e.key === "Escape") { e.preventDefault(); this.stopPresentation(); }
        return;
      }
      if (!document.getElementById("studio-ppt")?.classList.contains("active")) return;
      if (document.querySelector(".modal-backdrop.open")) return;
      if (["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement?.tagName) || document.activeElement?.isContentEditable) return;
      const selEls = this.getSelectedElements();
      if ((e.key === "Delete" || e.key === "Backspace") && selEls.length > 0) {
        e.preventDefault();
        this.deleteSelectedElement();
        return;
      }
      if (selEls.length > 0 && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(e.key)) {
        e.preventDefault();
        const now = Date.now();
        if (now - this._nudgeUndoTs > 600) {
          this.pushUndoSnapshot();
        }
        this._nudgeUndoTs = now;
        const step = e.shiftKey ? 10 : 1;
        const dx = e.key === "ArrowLeft" ? -step : (e.key === "ArrowRight" ? step : 0);
        const dy = e.key === "ArrowUp" ? -step : (e.key === "ArrowDown" ? step : 0);
        let moved = false;
        for (const el of selEls) {
          if (el.locked) continue;
          el.x += dx;
          el.y += dy;
          moved = true;
        }
        if (moved) {
          this.renderArtboard();
          this.renderInspector();
          this.renderThumbnails();
          this.notifyChanged();
        }
      }
    });
  },

  addSlideWithLayout(layout) {
    this.pushUndoSnapshot();
    const t = this.currentTheme();
    const { w: curW, h: curH } = this.getSlideSize();
    const idBase = Date.now();
    let elements = [];
    if (layout === "pure-blank") {
      elements = [];
    } else if (layout === "cover") {
      elements = [
        { id: `e_${idBase}_1`, type: "badge", x: 76, y: 112, w: 200, h: 28, text: "AIRSLIDE · 2027", bg: "rgba(212,168,106,0.16)", color: t.accent, fontSize: 11 },
        { id: `e_${idBase}_2`, type: "heading", x: 76, y: 164, w: 800, h: 116, text: "输入极具穿透力的核心观点标题", color: t.fg, fontSize: 44, fontWeight: 700 },
        { id: `e_${idBase}_3`, type: "text", x: 76, y: 304, w: 620, h: 52, text: "副标题或演讲者信息 · 以极简秩序传递高密度思想", color: t.sub, fontSize: 18 }
      ];
    } else if (layout === "metrics") {
      elements = [
        { id: `e_${idBase}_1`, type: "heading", x: 72, y: 64, w: 816, h: 52, text: "核心经营与增长北极星指标", color: t.fg, fontSize: 32, fontWeight: 700 },
        { id: `e_${idBase}_2`, type: "metric", x: 72, y: 164, w: 256, h: 180, value: "98.6%", label: "客户年度留存率", bg: t.cardBg, color: t.accent, subColor: t.sub },
        { id: `e_${idBase}_3`, type: "metric", x: 352, y: 164, w: 256, h: 180, value: "4.2×", label: "交付效率提升倍数", bg: t.cardBg, color: t.fg, subColor: t.sub },
        { id: `e_${idBase}_4`, type: "metric", x: 632, y: 164, w: 256, h: 180, value: "58 ms", label: "端到端响应延迟", bg: t.cardBg, color: t.accent, subColor: t.sub }
      ];
    } else if (layout === "chart") {
      elements = [
        { id: `e_${idBase}_1`, type: "heading", x: 72, y: 56, w: 816, h: 52, text: "季度核心指标持续强劲增长", color: t.fg, fontSize: 30, fontWeight: 700 },
        { id: `e_${idBase}_2`, type: "chart", x: 72, y: 138, w: 520, h: 326, chartTitle: "各季度营收增长趋势", labels: ["Q1", "Q2", "Q3", "Q4"], values: [42, 64, 89, 128], accent: t.accent, bg: t.cardBg, fg: t.fg },
        { id: `e_${idBase}_3`, type: "card", x: 614, y: 138, w: 274, h: 326, title: "关键数据洞察", text: "• Q4 环比增速突破 43.8%\n• 核心增长来自企业口碑自然裂变\n• 边际交付成本持续下降", bg: t.cardBg, color: t.fg, accent: t.accent }
      ];
    } else {
      elements = [
        { id: `e_${idBase}_1`, type: "heading", x: 72, y: 58, w: 816, h: 52, text: "三大核心战略支柱（结论先行）", color: t.fg, fontSize: 30, fontWeight: 700 },
        { id: `e_${idBase}_2`, type: "card", x: 72, y: 148, w: 256, h: 300, title: "01 · 极致轻量化", text: "剥离一切历史冗余与后台驻留，让每一次点击都轻盈瞬发。", bg: t.cardBg, color: t.fg, accent: t.accent },
        { id: `e_${idBase}_3`, type: "card", x: 352, y: 148, w: 256, h: 300, title: "02 · 建筑级排版", text: "遵循瑞士现代网格系统与黄金字号阶梯，告别杂乱堆砌。", bg: t.cardBg, color: t.fg, accent: t.accent },
        { id: `e_${idBase}_4`, type: "card", x: 632, y: 148, w: 256, h: 300, title: "03 · 全格式自由", text: "原生兼容主流文档、表格、演示、PDF 与 Markdown，无任何付费围墙。", bg: t.cardBg, color: t.fg, accent: t.accent }
      ];
    }

    this.state.slides.splice(this.state.activeSlideIdx + 1, 0, {
      id: `slide_${idBase}`,
      slideW: curW,
      slideH: curH,
      bg: t.bg,
      notes: "",
      elements
    });
    this.state.activeSlideIdx++;
    this.state.selectedElId = null;
    this.state.selectedIds = [];
    this.renderAll();
    showToast(layout === "pure-blank"
      ? "已新建 100% 纯净空白画布（彻底告别烦人的“单击此处添加标题”虚线框！）"
      : "已新建高定版式幻灯片");
    this.notifyChanged();
  },

  moveSlide(delta) {
    const idx = this.state.activeSlideIdx;
    const next = idx + delta;
    if (next < 0 || next >= this.state.slides.length) {
      showToast(delta < 0 ? "已在第一页" : "已在最后一页", "i");
      return;
    }
    this.pushUndoSnapshot();
    const [s] = this.state.slides.splice(idx, 1);
    this.state.slides.splice(next, 0, s);
    this.state.activeSlideIdx = next;
    this.renderAll();
    showToast(`已移至第 ${next + 1} 页`);
    this.notifyChanged();
  },

  insertElement(kind, extra = {}) {
    const slide = this.currentSlide();
    if (!slide) return;
    this.pushUndoSnapshot();
    const t = this.currentTheme();
    const id = `el_${Date.now()}`;
    let el;
    if (kind === "heading") {
      el = { id, type: "heading", x: 96, y: 96, w: 560, h: 60, text: "双击编辑大标题内容", color: t.fg, fontSize: 32, fontWeight: 700 };
    } else if (kind === "card") {
      el = { id, type: "card", x: 120, y: 170, w: 280, h: 210, title: "洞察卡片标题", text: "双击此处编辑要点描述，支持自由拖拽对齐。", bg: t.cardBg, color: t.fg, accent: t.accent };
    } else if (kind === "metric") {
      el = { id, type: "metric", x: 160, y: 180, w: 250, h: 160, value: "+128%", label: "关键增长指标", bg: t.cardBg, color: t.accent, subColor: t.sub };
    } else if (kind === "chart") {
      el = { id, type: "chart", x: 140, y: 140, w: 460, h: 280, chartTitle: "数据对比图", chartType: "bar", labels: ["A组", "B组", "C组", "D组"], values: [35, 58, 74, 96], accent: t.accent, bg: t.cardBg, fg: t.fg };
    } else if (kind === "table") {
      el = { id, type: "table", x: 120, y: 160, w: 540, h: 190, bg: t.cardBg, color: t.fg, rows: [["项目", "Q1 实际", "Q2 目标"], ["华东大区", "¥ 420万", "¥ 510万"], ["华南大区", "¥ 360万", "¥ 440万"]] };
    } else if (kind === "shape") {
      el = { id, type: "callout", x: 160, y: 160, w: 240, h: 64, text: "关键结论标签", bg: t.accent, color: "#ffffff", fontSize: 16 };
    } else if (kind === "image" && extra.imgUrl) {
      el = { id, type: "image", x: 180, y: 120, w: 420, h: 260, imgUrl: extra.imgUrl, title: extra.title || "图片" };
    } else if (kind === "line") {
      el = { id, type: "shape", x: 72, y: 138, w: 816, h: 2, bg: t.accent };
    } else if (kind === "timeline") {
      el = {
        id, type: "diagram", diagramKind: "timeline",
        x: 72, y: 156, w: 816, h: 224,
        bg: t.cardBg, color: t.fg, accent: t.accent, subColor: t.sub,
        title: "项目里程碑时间轴",
        items: [
          { tag: "Q1", title: "架构立项", desc: "完成核心引擎设计" },
          { tag: "Q2", title: "内测打磨", desc: "百人灰度零故障验证" },
          { tag: "Q3", title: "全平台发布", desc: "覆盖 Win / Mac / Linux" },
          { tag: "Q4", title: "生态规模化", desc: "企业团队全面落地" }
        ],
        text: "项目里程碑时间轴：Q1 架构立项 → Q2 内测打磨 → Q3 全平台发布 → Q4 生态规模化"
      };
    } else if (kind === "steps") {
      el = {
        id, type: "diagram", diagramKind: "steps",
        x: 72, y: 152, w: 816, h: 236,
        bg: t.cardBg, color: t.fg, accent: t.accent, subColor: t.sub,
        title: "三步闭环执行流程",
        items: [
          { tag: "01", title: "发现瓶颈", desc: "聚焦用户高频卡点与格式损失" },
          { tag: "02", title: "原生重构", desc: "本地轻量引擎实现毫秒级响应" },
          { tag: "03", title: "持续演进", desc: "云端无感更新与跨端格式对齐" }
        ],
        text: "三步闭环执行流程：01 发现瓶颈 → 02 原生重构 → 03 持续演进"
      };
    } else if (kind === "compare") {
      el = {
        id, type: "diagram", diagramKind: "compare",
        x: 72, y: 148, w: 816, h: 256,
        bg: t.cardBg, color: t.fg, accent: t.accent, subColor: t.sub,
        title: "双栏核心优势对比",
        leftTitle: "传统笨重办公套件",
        leftText: "• 安装包动辄数 GB，冷启动缓慢\n• 后台驻留服务与广告弹窗干扰\n• 会员墙层层收费限制基础转换",
        rightTitle: "AirOffice 轻氧办公",
        rightText: "• 极致轻量化单包，点击即开零等待\n• 100% 本地离线，隐私零上传\n• Word / MD / JSON / Excel / PPT / PDF 全免费",
        text: "双栏核心优势对比：传统笨重办公套件 vs AirOffice 轻氧办公"
      };
    } else if (kind === "swot") {
      el = {
        id, type: "diagram", diagramKind: "swot",
        x: 72, y: 124, w: 816, h: 316,
        bg: t.cardBg, color: t.fg, accent: t.accent, subColor: t.sub,
        title: "SWOT 战略矩阵分析",
        items: [
          { tag: "S · 优势", title: "极致轻量本地架构", desc: "零广告零驻留，冷启动毫秒响应，完全隐私安全。" },
          { tag: "W · 劣势", title: "新品牌认知积累期", desc: "需持续通过口碑传播与高频更新扩大企业影响力。" },
          { tag: "O · 机会", title: "全格式融合趋势", desc: "Word / MD / JSON / Excel / PPT / PDF 一站打通。" },
          { tag: "T · 威胁", title: "传统巨头生态绑定", desc: "持续强化 OOXML 100% 无损互转消除迁移顾虑。" }
        ],
        text: "SWOT 战略矩阵分析：S 优势 / W 劣势 / O 机会 / T 威胁"
      };
    } else if (kind === "funnel") {
      el = {
        id, type: "diagram", diagramKind: "funnel",
        x: 112, y: 132, w: 736, h: 300,
        bg: t.cardBg, color: t.fg, accent: t.accent, subColor: t.sub,
        title: "核心增长转化漏斗",
        items: [
          { tag: "100%", title: "访问官网与下载体验", desc: "10,000 用户" },
          { tag: "68%", title: "首日打开本地办公文档", desc: "6,800 活跃" },
          { tag: "45%", title: "连续 7 日高频创作", desc: "4,500 留存" },
          { tag: "26%", title: "团队口碑推荐传播", desc: "2,600 推荐" }
        ],
        text: "核心增长转化漏斗：100% → 68% → 45% → 26%"
      };
    } else if (kind === "codecard") {
      el = {
        id, type: "diagram", diagramKind: "codecard",
        x: 112, y: 142, w: 736, h: 276,
        bg: "#111827", color: "#e5e7eb", accent: t.accent, subColor: "#94a3b8",
        title: "airoffice-engine.ts",
        code: `export async function openDocument(path: string) {\n  const format = detectAdaptiveFormat(path);\n  const doc = await parseLocalZeroLatency(path, format);\n  return { status: "ready", elapsedMs: 18, doc };\n}`,
        text: "airoffice-engine.ts 代码展示卡"
      };
    } else {
      el = { id, type: "text", x: 110, y: 150, w: 460, h: 48, text: "双击编辑正文段落", color: t.sub, fontSize: 18 };
    }
    slide.elements.push(el);
    this.state.selectedElId = id;
    this.state.selectedIds = [id];
    this.renderAll();
    const toastLabels = {
      line: "已插入水平正交直线",
      timeline: "已插入 Gamma 智能时间轴",
      steps: "已插入 Pitch 三步流程图",
      compare: "已插入双栏对比卡",
      swot: "已插入 SWOT 2×2 战略矩阵",
      funnel: "已插入转化漏斗图",
      codecard: "已插入 macOS 代码展示卡"
    };
    showToast(toastLabels[kind] || "已插入元素");
    this.notifyChanged();
  },

  getSelectedElements() {
    const slide = this.currentSlide();
    if (!slide) return [];
    const ids = new Set(Array.isArray(this.state.selectedIds) ? this.state.selectedIds : []);
    if (this.state.selectedElId) ids.add(this.state.selectedElId);
    return (slide.elements || []).filter(e => ids.has(e.id));
  },

  alignElement(dir) {
    const slide = this.currentSlide();
    const { w: sW, h: sH } = this.getSlideSize(slide);
    let targets = this.getSelectedElements().filter(e => !e.locked);
    if (targets.length === 0) {
      const first = slide?.elements?.[0];
      if (!first) return;
      if (first.locked) { showToast("该元素已锁定，请先在右侧属性栏解锁", "i"); return; }
      targets = [first];
    }
    this.pushUndoSnapshot();
    if (targets.length > 1) {
      const minX = Math.min(...targets.map(e => e.x));
      const maxX = Math.max(...targets.map(e => e.x + e.w));
      const minY = Math.min(...targets.map(e => e.y));
      const maxY = Math.max(...targets.map(e => e.y + e.h));
      const midX = (minX + maxX) / 2;
      const midY = (minY + maxY) / 2;
      for (const el of targets) {
        if (dir === "left") el.x = minX;
        else if (dir === "center") el.x = Math.round(midX - el.w / 2);
        else if (dir === "right") el.x = maxX - el.w;
        else if (dir === "top") el.y = minY;
        else if (dir === "middle") el.y = Math.round(midY - el.h / 2);
        else if (dir === "bottom") el.y = maxY - el.h;
      }
    } else {
      const el = targets[0];
      if (dir === "left") el.x = 72;
      else if (dir === "center") el.x = Math.round((sW - el.w) / 2);
      else if (dir === "right") el.x = sW - 72 - el.w;
      else if (dir === "top") el.y = 56;
      else if (dir === "middle") el.y = Math.round((sH - el.h) / 2);
      else if (dir === "bottom") el.y = sH - 48 - el.h;
    }
    this.renderAll();
    showToast(targets.length > 1 ? `已对齐 ${targets.length} 个选中元素` : "已完成对齐");
    this.notifyChanged();
  },

  distributeElementsHorizontally() {
    const slide = this.currentSlide();
    const { w: sW } = this.getSlideSize(slide);
    const multi = this.getSelectedElements().filter(e => !e.locked);
    const els = multi.length >= 2 ? multi : (slide?.elements || []).filter(e => e.w < sW - 220 && e.type !== "shape" && !e.locked);
    if (els.length < 2) { showToast("当前页需至少 2 个独立元素才能水平等距分布", "i"); return; }
    this.pushUndoSnapshot();
    const sorted = els.slice().sort((a, b) => a.x - b.x);
    const totalW = sW - 144;
    const sumW = sorted.reduce((s, e) => s + e.w, 0);
    const gap = Math.max(12, Math.floor((totalW - sumW) / Math.max(1, sorted.length - 1)));
    let curX = 72;
    for (const e of sorted) {
      e.x = Math.min(sW - 48 - e.w, curX);
      curX += e.w + gap;
    }
    this.renderAll();
    showToast("已完成水平等距分布");
    this.notifyChanged();
  },

  distributeElementsVertically() {
    const slide = this.currentSlide();
    const { h: sH } = this.getSlideSize(slide);
    const multi = this.getSelectedElements().filter(e => !e.locked);
    const els = multi.length >= 2 ? multi : (slide?.elements || []).filter(e => e.h < sH - 180 && e.type !== "shape" && !e.locked);
    if (els.length < 2) { showToast("当前页需至少 2 个独立元素才能垂直等距分布", "i"); return; }
    this.pushUndoSnapshot();
    const sorted = els.slice().sort((a, b) => a.y - b.y);
    const topY = sorted[0].y;
    const bottomY = Math.max(sH - 80, sorted[sorted.length - 1].y + sorted[sorted.length - 1].h);
    const sumH = sorted.reduce((s, e) => s + e.h, 0);
    const gap = Math.max(10, Math.floor((bottomY - topY - sumH) / Math.max(1, sorted.length - 1)));
    let curY = topY;
    for (const e of sorted) {
      e.y = Math.min(sH - 24 - e.h, curY);
      curY += e.h + gap;
    }
    this.renderAll();
    showToast("已完成垂直等距分布");
    this.notifyChanged();
  },

  equalizeSelectedSize(dim = "w") {
    const slide = this.currentSlide();
    const multi = this.getSelectedElements().filter(e => !e.locked);
    const targets = multi.length >= 2 ? multi : (slide?.elements || []).filter(e => ["card", "metric"].includes(e.type) && !e.locked);
    if (targets.length < 2) {
      showToast("请按住 Shift 多选至少 2 个元素后再执行等宽/等高对齐", "i");
      return;
    }
    this.pushUndoSnapshot();
    const refVal = targets[0][dim];
    targets.forEach(e => { e[dim] = refVal; });
    this.renderAll();
    showToast(`已将 ${targets.length} 个元素统一设为${dim === "w" ? `等宽 (${refVal}px)` : `等高 (${refVal}px)`}`);
    this.notifyChanged();
  },

  duplicateSelectedElements() {
    const slide = this.currentSlide();
    const sel = this.getSelectedElements();
    if (!slide || sel.length === 0) {
      showToast("请先选中一个或多个元素再复制 (⌘D)", "i");
      return;
    }
    const { w: sW, h: sH } = this.getSlideSize(slide);
    this.pushUndoSnapshot();
    const newIds = [];
    const base = Date.now();
    sel.forEach((orig, idx) => {
      const copy = JSON.parse(JSON.stringify(orig));
      copy.id = `el_${base}_${idx}`;
      copy.x = Math.min(sW - 60, (copy.x || 0) + 24);
      copy.y = Math.min(sH - 50, (copy.y || 0) + 24);
      copy.locked = false;
      slide.elements.push(copy);
      newIds.push(copy.id);
    });
    this.state.selectedIds = newIds;
    this.state.selectedElId = newIds[0];
    this.renderAll();
    showToast(`已复制 ${newIds.length} 个元素 (⌘D)`);
    this.notifyChanged();
  },

  openFindBar() {
    const bar = document.getElementById("ppt-find-bar");
    const inp = document.getElementById("ppt-find-input");
    if (!bar || !inp) return;
    bar.classList.add("open");
    document.getElementById("ppt-btn-find")?.classList.add("active");
    inp.focus();
    inp.select();
    if (inp.value) this.runFind({ jump: true });
  },

  closeFindBar() {
    const bar = document.getElementById("ppt-find-bar");
    if (!bar) return;
    bar.classList.remove("open");
    document.getElementById("ppt-btn-find")?.classList.remove("active");
    this.findState = { query: "", matches: [], activeIdx: -1 };
    const countEl = document.getElementById("ppt-find-count");
    if (countEl) { countEl.textContent = ""; countEl.classList.remove("no-match"); }
    this.artboardEl?.querySelectorAll(".ppt-find-hit").forEach(n => n.classList.remove("ppt-find-hit"));
  },

  runFind({ jump = true } = {}) {
    const q = (document.getElementById("ppt-find-input")?.value || "").trim().toLowerCase();
    this.findState.query = q;
    this.findState.matches = [];
    this.findState.activeIdx = -1;
    const countEl = document.getElementById("ppt-find-count");
    if (!q) {
      if (countEl) { countEl.textContent = ""; countEl.classList.remove("no-match"); }
      this.artboardEl?.querySelectorAll(".ppt-find-hit").forEach(n => n.classList.remove("ppt-find-hit"));
      return;
    }
    const hits = [];
    this.state.slides.forEach((s, sIdx) => {
      for (const el of (s.elements || [])) {
        const diagTxt = Array.isArray(el.items) ? el.items.map(it => `${it.tag} ${it.title} ${it.desc}`).join(" ") : "";
        const tblTxt = Array.isArray(el.richRows)
          ? el.richRows.map(rr => (rr.cells || []).map(c => c.text || "").join(" ")).join(" ")
          : (el.rows ? el.rows.flat().join(" ") : "");
        const hay = [el.text, el.title, el.value, el.label, el.chartTitle, el.leftTitle, el.leftText, el.rightTitle, el.rightText, el.code, diagTxt, tblTxt].filter(Boolean).join(" ").toLowerCase();
        if (hay.includes(q)) hits.push({ slideIdx: sIdx, elId: el.id });
      }
      if ((s.notes || "").toLowerCase().includes(q)) hits.push({ slideIdx: sIdx, elId: null });
    });
    this.findState.matches = hits;
    if (hits.length === 0) {
      if (countEl) { countEl.textContent = "无结果"; countEl.classList.add("no-match"); }
      this.artboardEl?.querySelectorAll(".ppt-find-hit").forEach(n => n.classList.remove("ppt-find-hit"));
      return;
    }
    this.findState.activeIdx = 0;
    if (jump) this.jumpToPptMatch(0);
  },

  jumpToPptMatch(idx) {
    const hit = this.findState.matches[idx];
    if (!hit) return;
    this.state.activeSlideIdx = hit.slideIdx;
    this.state.selectedElId = hit.elId || null;
    this.state.selectedIds = hit.elId ? [hit.elId] : [];
    this.renderAll();
    if (hit.elId) {
      this.artboardEl?.querySelector(`.ppt-el[data-el-id="${hit.elId}"]`)?.classList.add("ppt-find-hit");
    }
    const countEl = document.getElementById("ppt-find-count");
    if (countEl) { countEl.textContent = `${idx + 1} / ${this.findState.matches.length}`; countEl.classList.remove("no-match"); }
  },

  navigateFind(delta) {
    const total = this.findState.matches.length;
    if (total === 0) { this.runFind({ jump: true }); return; }
    this.findState.activeIdx = (this.findState.activeIdx + delta + total) % total;
    this.jumpToPptMatch(this.findState.activeIdx);
  },

  autoTidyCurrentSlide() {
    const slide = this.currentSlide();
    if (!slide || !slide.elements.length) return;
    const { w: sW, h: sH } = this.getSlideSize(slide);
    this.pushUndoSnapshot();
    const eyebrows = slide.elements.filter(e => e.type === "badge" || (e.type === "text" && e.y < 80 && (e.fontSize || 18) <= 14));
    const headings = slide.elements.filter(e => e.type === "heading");
    const blocks = slide.elements.filter(e => e.type === "card" || e.type === "metric" || e.type === "chart" || e.type === "table" || e.type === "diagram");
    const texts = slide.elements.filter(e => e.type === "text" && !eyebrows.includes(e));

    const contentW = sW - 144;
    let curY = 48;
    eyebrows.forEach(eb => { eb.x = 72; eb.y = curY; curY += (eb.h || 26) + 10; });
    headings.forEach(h => { h.x = 72; h.y = curY; h.w = contentW; curY += (h.h || 54) + 18; });

    if (blocks.length > 0) {
      const gap = 24;
      const colW = Math.floor((contentW - gap * (blocks.length - 1)) / blocks.length);
      const blockY = Math.max(154, curY + 6);
      blocks.forEach((b, i) => {
        b.x = 72 + i * (colW + gap);
        b.y = blockY;
        b.w = colW;
        b.h = Math.min(300, sH - 64 - blockY);
      });
      curY = blockY + blocks[0].h + 18;
    }

    texts.forEach(t => { t.x = 72; t.y = Math.min(sH - 58, curY); t.w = contentW; curY += (t.h || 40) + 10; });
    this.renderAll();
    showToast("已完成智能网格排版");
    this.notifyChanged();
  },

  applyGlobalTheme(themeKey) {
    const t = STAGE_THEMES[themeKey];
    if (!t) return;
    this.pushUndoSnapshot();
    this.state.themeKey = themeKey;
    for (const slide of this.state.slides) {
      slide.bg = t.bg;
      for (const el of slide.elements) {
        if (el.type === "heading") el.color = t.fg;
        else if (el.type === "text") el.color = t.sub;
        else if (el.type === "badge") { el.color = t.accent; el.bg = `${t.accent}22`; }
        else if (el.type === "card") { el.bg = t.cardBg; el.color = t.fg; el.accent = t.accent; }
        else if (el.type === "diagram") { el.bg = el.diagramKind === "codecard" ? "#0f172a" : t.cardBg; el.color = el.diagramKind === "codecard" ? "#e2e8f0" : t.fg; el.accent = t.accent; el.subColor = t.sub; }
        else if (el.type === "metric") { el.bg = t.cardBg; el.color = t.accent; el.subColor = t.sub; }
        else if (el.type === "chart") { el.bg = t.cardBg; el.fg = t.fg; el.accent = t.accent; }
        else if (el.type === "table") { el.bg = t.cardBg; el.color = t.fg; }
        else if (el.type === "shape" || el.type === "callout") { el.bg = t.accent; }
      }
    }
    this.renderAll();
    showToast(`已切换配色：${t.name}`);
    this.notifyChanged();
  },

  deleteSelectedElement() {
    const slide = this.currentSlide();
    const sel = this.getSelectedElements();
    if (!slide || sel.length === 0) return;
    const removableIds = new Set(sel.filter(e => !e.locked).map(e => e.id));
    if (removableIds.size === 0) {
      showToast("选中的元素已锁定，请先在右侧属性栏解锁后再删除", "i");
      return;
    }
    this.pushUndoSnapshot();
    slide.elements = slide.elements.filter(e => !removableIds.has(e.id));
    this.state.selectedElId = null;
    this.state.selectedIds = [];
    this.renderAll();
    showToast(removableIds.size > 1 ? `已移除 ${removableIds.size} 个选中元素` : "已移除选中元素");
    this.notifyChanged();
  },

  renderSvgPresetShape(prstGeom, bgCss, borderColor, borderWidth, borderDash) {
    const stroke = borderColor && borderWidth > 0 ? borderColor : "none";
    const sw = borderWidth || 0;
    const dashAttr = borderDash === "dashed" ? ' stroke-dasharray="6 4"' : (borderDash === "dotted" ? ' stroke-dasharray="2 3"' : "");
    const fill = bgCss && bgCss !== "transparent" && !bgCss.includes("gradient") ? bgCss : "none";
    const common = `fill="${fill}" stroke="${stroke}" stroke-width="${sw}"${dashAttr} vector-effect="non-scaling-stroke"`;
    const p = String(prstGeom || "rect");
    let body = "";
    if (p === "ellipse" || p === "oval") body = `<ellipse cx="50" cy="50" rx="48" ry="48" ${common}/>`;
    else if (p === "triangle") body = `<polygon points="50,3 97,97 3,97" ${common}/>`;
    else if (p === "rtTriangle") body = `<polygon points="3,3 97,97 3,97" ${common}/>`;
    else if (p === "diamond") body = `<polygon points="50,3 97,50 50,97 3,50" ${common}/>`;
    else if (p === "pentagon" || p === "homePlate") body = `<polygon points="3,3 76,3 97,50 76,97 3,97" ${common}/>`;
    else if (p === "hexagon") body = `<polygon points="22,3 78,3 97,50 78,97 22,97 3,50" ${common}/>`;
    else if (p === "rightArrow") body = `<polygon points="3,28 62,28 62,8 97,50 62,92 62,72 3,72" ${common}/>`;
    else if (p === "leftArrow") body = `<polygon points="97,28 38,28 38,8 3,50 38,92 38,72 97,72" ${common}/>`;
    else if (p === "upArrow") body = `<polygon points="28,97 28,38 8,38 50,3 92,38 72,38 72,97" ${common}/>`;
    else if (p === "downArrow") body = `<polygon points="28,3 28,62 8,62 50,97 92,62 72,62 72,3" ${common}/>`;
    else if (p === "chevron") body = `<polygon points="3,3 75,3 97,50 75,97 3,97 25,50" ${common}/>`;
    else if (p === "parallelogram") body = `<polygon points="18,3 97,3 82,97 3,97" ${common}/>`;
    else if (p === "trapezoid") body = `<polygon points="18,3 82,3 97,97 3,97" ${common}/>`;
    else if (p === "star5") body = `<polygon points="50,3 62,36 97,36 69,57 79,92 50,71 21,92 31,57 3,36 38,36" ${common}/>`;
    else if (p === "wedgeRectCallout" || p === "wedgeRoundRectCallout") {
      body = `<polygon points="3,3 97,3 97,76 38,76 22,97 24,76 3,76" ${common}/>`;
    } else if (p === "line" || p === "straightConnector1") {
      body = `<line x1="0" y1="50" x2="100" y2="50" stroke="${borderColor || fill || "#64748b"}" stroke-width="${Math.max(2, sw)}"${dashAttr} vector-effect="non-scaling-stroke"/>`;
    }
    if (!body) return "";
    return `<svg viewBox="0 0 100 100" preserveAspectRatio="none" style="position:absolute;inset:0;width:100%;height:100%;pointer-events:none;">${body}</svg>`;
  },

  renderElementInnerHtml(el, editable = true) {
    if (el.type === "diagram") {
      const accent = el.accent || "#d4a86a";
      const bg = el.bg || "#1f1d1a";
      const fg = el.color || "#f5f1e8";
      const sub = el.subColor || "#a8a29e";
      const ed = editable ? 'contenteditable="true"' : "";
      if (el.diagramKind === "compare") {
        return `<div class="ppt-diagram ppt-diagram-compare" style="width:100%;height:100%;background:${bg};color:${fg};border-radius:12px;padding:18px 20px;border:1px solid rgba(128,128,128,0.18);display:flex;flex-direction:column;gap:12px;">
          <div style="font-size:15px;font-weight:700;color:${accent};" ${ed} data-edit-field="title">${escapeXml(el.title || "对比卡片")}</div>
          <div style="flex:1;display:grid;grid-template-columns:1fr 1fr;gap:14px;">
            <div style="background:rgba(128,128,128,0.08);border-radius:9px;padding:14px;border-top:3px solid rgba(148,163,184,0.55);display:flex;flex-direction:column;gap:8px;">
              <div style="font-size:14.5px;font-weight:700;" ${ed} data-edit-field="leftTitle">${escapeXml(el.leftTitle || "方案 A")}</div>
              <div style="font-size:12.5px;line-height:1.65;color:${sub};white-space:pre-line;" ${ed} data-edit-field="leftText">${escapeXml(el.leftText || "")}</div>
            </div>
            <div style="background:rgba(128,128,128,0.08);border-radius:9px;padding:14px;border-top:3px solid ${accent};display:flex;flex-direction:column;gap:8px;">
              <div style="font-size:14.5px;font-weight:700;color:${accent};" ${ed} data-edit-field="rightTitle">${escapeXml(el.rightTitle || "方案 B")}</div>
              <div style="font-size:12.5px;line-height:1.65;color:${fg};opacity:0.9;white-space:pre-line;" ${ed} data-edit-field="rightText">${escapeXml(el.rightText || "")}</div>
            </div>
          </div>
        </div>`;
      }
      if (el.diagramKind === "codecard") {
        return `<div class="ppt-diagram ppt-diagram-codecard" style="width:100%;height:100%;background:#0f172a;color:#e2e8f0;border-radius:12px;border:1px solid rgba(148,163,184,0.24);display:flex;flex-direction:column;overflow:hidden;">
          <div style="display:flex;align-items:center;gap:7px;padding:10px 14px;background:rgba(255,255,255,0.04);border-bottom:1px solid rgba(148,163,184,0.14);">
            <span style="width:10px;height:10px;border-radius:50%;background:#ef4444;"></span>
            <span style="width:10px;height:10px;border-radius:50%;background:#f59e0b;"></span>
            <span style="width:10px;height:10px;border-radius:50%;background:#10b981;"></span>
            <span style="margin-left:8px;font-size:12px;font-family:var(--font-mono);color:#94a3b8;" ${ed} data-edit-field="title">${escapeXml(el.title || "code.ts")}</span>
          </div>
          <pre style="flex:1;margin:0;padding:16px 18px;font-family:var(--font-mono);font-size:13px;line-height:1.68;color:#e2e8f0;white-space:pre-wrap;overflow:auto;outline:none;" ${ed} data-edit-field="code">${escapeXml(el.code || "")}</pre>
        </div>`;
      }
      const items = Array.isArray(el.items) ? el.items : [];
      if (el.diagramKind === "swot") {
        const colors = ["#10b981", "#f59e0b", "#3b82f6", "#ef4444"];
        const cells = items.slice(0, 4).map((it, i) => `
          <div style="background:rgba(128,128,128,0.08);border-radius:9px;padding:12px 14px;border-left:3.5px solid ${colors[i % 4]};display:flex;flex-direction:column;gap:4px;">
            <span style="font-size:11px;font-weight:800;color:${colors[i % 4]};letter-spacing:0.05em;">${escapeXml(it.tag || "")}</span>
            <div style="font-size:14px;font-weight:700;" ${ed} data-edit-item="${i}:title">${escapeXml(it.title || "")}</div>
            <div style="font-size:12px;line-height:1.5;color:${sub};" ${ed} data-edit-item="${i}:desc">${escapeXml(it.desc || "")}</div>
          </div>
        `).join("");
        return `<div class="ppt-diagram ppt-diagram-swot" style="width:100%;height:100%;background:${bg};color:${fg};border-radius:12px;padding:16px 18px;border:1px solid rgba(128,128,128,0.18);display:flex;flex-direction:column;gap:10px;">
          <div style="font-size:15px;font-weight:700;color:${accent};" ${ed} data-edit-field="title">${escapeXml(el.title || "SWOT 矩阵")}</div>
          <div style="flex:1;display:grid;grid-template-columns:1fr 1fr;grid-template-rows:1fr 1fr;gap:10px;">${cells}</div>
        </div>`;
      }
      if (el.diagramKind === "funnel") {
        const widths = [100, 82, 66, 52];
        const bars = items.slice(0, 4).map((it, i) => `
          <div style="display:flex;align-items:center;justify-content:center;width:100%;">
            <div style="width:${widths[i] || 48}%;padding:10px 16px;border-radius:9px;background:${accent};opacity:${(1 - i * 0.14).toFixed(2)};color:#111;display:flex;align-items:center;justify-content:space-between;gap:10px;">
              <strong style="font-size:13px;font-family:var(--font-mono);">${escapeXml(it.tag || "")}</strong>
              <span style="font-size:13.5px;font-weight:700;flex:1;text-align:center;" ${ed} data-edit-item="${i}:title">${escapeXml(it.title || "")}</span>
              <span style="font-size:12px;font-weight:600;opacity:0.85;" ${ed} data-edit-item="${i}:desc">${escapeXml(it.desc || "")}</span>
            </div>
          </div>
        `).join("");
        return `<div class="ppt-diagram ppt-diagram-funnel" style="width:100%;height:100%;background:${bg};color:${fg};border-radius:12px;padding:16px 18px;border:1px solid rgba(128,128,128,0.18);display:flex;flex-direction:column;gap:10px;">
          <div style="font-size:15px;font-weight:700;color:${accent};" ${ed} data-edit-field="title">${escapeXml(el.title || "转化漏斗")}</div>
          <div style="flex:1;display:flex;flex-direction:column;justify-content:center;gap:9px;">${bars}</div>
        </div>`;
      }
      if (el.diagramKind === "steps") {
        const cols = items.map((it, i) => `
          <div style="flex:1;background:rgba(128,128,128,0.09);border-radius:10px;padding:14px;border:1px solid rgba(128,128,128,0.16);display:flex;flex-direction:column;gap:6px;position:relative;">
            <span style="display:inline-flex;align-items:center;justify-content:center;width:28px;height:28px;border-radius:8px;background:${accent};color:#111;font-size:12px;font-weight:800;">${escapeXml(it.tag || String(i + 1))}</span>
            <div style="font-size:15px;font-weight:700;" ${ed} data-edit-item="${i}:title">${escapeXml(it.title || "")}</div>
            <div style="font-size:12.5px;line-height:1.55;color:${sub};" ${ed} data-edit-item="${i}:desc">${escapeXml(it.desc || "")}</div>
          </div>
        `).join(`<div style="display:flex;align-items:center;color:${accent};font-weight:700;font-size:18px;">→</div>`);
        return `<div class="ppt-diagram ppt-diagram-steps" style="width:100%;height:100%;background:${bg};color:${fg};border-radius:12px;padding:18px 20px;border:1px solid rgba(128,128,128,0.18);display:flex;flex-direction:column;gap:12px;">
          <div style="font-size:15px;font-weight:700;color:${accent};" ${ed} data-edit-field="title">${escapeXml(el.title || "三步流程")}</div>
          <div style="flex:1;display:flex;gap:10px;align-items:stretch;">${cols}</div>
        </div>`;
      }
      // Default: Gamma Horizontal Smart Timeline
      const nodes = items.map((it, i) => `
        <div style="flex:1;display:flex;flex-direction:column;align-items:flex-start;gap:6px;position:relative;z-index:1;">
          <span style="padding:2px 9px;border-radius:999px;background:${accent};color:#111;font-size:11px;font-weight:800;">${escapeXml(it.tag || `M${i + 1}`)}</span>
          <div style="width:12px;height:12px;border-radius:50%;background:${accent};box-shadow:0 0 0 4px rgba(212,168,106,0.22);margin:2px 0;"></div>
          <div style="font-size:14.5px;font-weight:700;" ${ed} data-edit-item="${i}:title">${escapeXml(it.title || "")}</div>
          <div style="font-size:12px;line-height:1.5;color:${sub};" ${ed} data-edit-item="${i}:desc">${escapeXml(it.desc || "")}</div>
        </div>
      `).join("");
      return `<div class="ppt-diagram ppt-diagram-timeline" style="width:100%;height:100%;background:${bg};color:${fg};border-radius:12px;padding:18px 20px;border:1px solid rgba(128,128,128,0.18);display:flex;flex-direction:column;gap:12px;">
        <div style="font-size:15px;font-weight:700;color:${accent};" ${ed} data-edit-field="title">${escapeXml(el.title || "时间轴")}</div>
        <div style="flex:1;display:flex;gap:14px;position:relative;padding-top:6px;">
          <div style="position:absolute;left:6px;right:12px;top:37px;height:2px;background:${accent};opacity:0.4;"></div>
          ${nodes}
        </div>
      </div>`;
    }
    if (el.type === "badge") {
      return `<div style="width:100%;height:100%;display:flex;align-items:center;justify-content:center;border-radius:99px;background:${el.bg || "rgba(212,168,106,0.16)"};color:${el.color || "#d4a86a"};font-size:${el.fontSize || 11}px;font-weight:700;letter-spacing:0.12em;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="text">${escapeXml(el.text)}</div>`;
    }
    if (el.type === "callout") {
      return `<div style="width:100%;height:100%;display:flex;align-items:center;justify-content:center;border-radius:10px;background:${el.bg || "#d4a86a"};color:${el.color || "#ffffff"};font-size:${el.fontSize || 16}px;font-weight:650;padding:8px 14px;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="text">${escapeXml(el.text || "")}</div>`;
    }
    if (el.type === "connector") {
      const col = el.color || "#64748b";
      const sw = Math.max(1.5, el.borderWidth || 2);
      const dash = el.borderDash === "dashed" ? ' stroke-dasharray="6 4"' : (el.borderDash === "dotted" ? ' stroke-dasharray="2 3"' : "");
      const mId = `arr_${el.id || "c"}`;
      const hasTail = el.tailType && el.tailType !== "none";
      const hasHead = el.headType && el.headType !== "none";
      const isHoriz = (el.h || 2) <= 10;
      const isVert = (el.w || 2) <= 10;
      const x1 = isVert ? "50%" : "0", y1 = isHoriz ? "50%" : "0";
      const x2 = isVert ? "50%" : "100%", y2 = isHoriz ? "50%" : "100%";
      return `<svg width="100%" height="100%" style="overflow:visible;pointer-events:none;">
        <defs>
          <marker id="${mId}" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto">
            <path d="M0,1 L7,4 L0,7 z" fill="${col}"/>
          </marker>
        </defs>
        <line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="${col}" stroke-width="${sw}"${dash}${hasTail ? ` marker-end="url(#${mId})"` : ""}${hasHead ? ` marker-start="url(#${mId})"` : ""}/>
      </svg>`;
    }
    if (el.type === "image") {
      const radius = el.prstGeom === "ellipse" || el.prstGeom === "oval" ? "50%" : (el.prstGeom === "roundRect" ? "12px" : "4px");
      const bdr = el.borderColor && el.borderWidth ? `border:${el.borderWidth}px solid ${el.borderColor};` : "";
      return `<img class="ppt-img-el" src="${el.imgUrl || ""}" alt="${escapeXml(el.title || "图片")}" style="width:100%;height:100%;object-fit:contain;border-radius:${radius};${bdr}pointer-events:none;"/>`;
    }
    if (el.type === "table") {
      if (Array.isArray(el.richRows) && el.richRows.length > 0) {
        const colgroup = Array.isArray(el.colWidthsPct) && el.colWidthsPct.length > 0
          ? `<colgroup>${el.colWidthsPct.map(p => `<col style="width:${p}%;"/>`).join("")}</colgroup>`
          : "";
        const rowsHtml = el.richRows.map((row, ri) => {
          const hStyle = row.heightPx ? ` style="height:${row.heightPx}px;"` : "";
          const cellsHtml = (row.cells || []).map((c, ci) => {
            const tag = ri === 0 ? "th" : "td";
            const attrs = [`data-tbl-r="${ri}"`, `data-tbl-c="${ci}"`];
            if (c.colspan > 1) attrs.push(`colspan="${c.colspan}"`);
            if (c.rowspan > 1) attrs.push(`rowspan="${c.rowspan}"`);
            const st = [`vertical-align:${c.vAlign || "middle"}`];
            if (c.align) st.push(`text-align:${c.align}`);
            if (c.bg) st.push(`background:${c.bg}`);
            if (c.color) st.push(`color:${c.color}`);
            if (c.bold) st.push("font-weight:700");
            if (c.borders) {
              for (const side of ["top", "right", "bottom", "left"]) {
                if (c.borders[side]) st.push(`border-${side}:${c.borders[side]}`);
              }
            }
            return `<${tag} ${attrs.join(" ")} style="${st.join(";")};" ${editable ? 'contenteditable="true"' : ""}>${c.richHtml || escapeXml(c.text || "")}</${tag}>`;
          }).join("");
          return `<tr${hStyle}>${cellsHtml}</tr>`;
        }).join("");
        return `<div class="ppt-office-table-wrap"><table class="ppt-office-table">${colgroup}<tbody>${rowsHtml}</tbody></table></div>`;
      }
      const rows = el.rows || [["列1", "列2"], ["数据1", "数据2"]];
      const rowsHtml = rows.map((r, ri) =>
        `<tr>${r.map((c, ci) => ri === 0
          ? `<th data-tbl-r="${ri}" data-tbl-c="${ci}" ${editable ? 'contenteditable="true"' : ""}>${escapeXml(c)}</th>`
          : `<td data-tbl-r="${ri}" data-tbl-c="${ci}" ${editable ? 'contenteditable="true"' : ""}>${escapeXml(c)}</td>`).join("")}</tr>`
      ).join("");
      return `<div style="width:100%;height:100%;background:${el.bg || "#1f1d1a"};color:${el.color || "#f5f1e8"};border-radius:10px;padding:12px;overflow:auto;"><table class="ppt-mini-table">${rowsHtml}</table></div>`;
    }
    if (el.type === "shape") {
      const svgShape = el.prstGeom && el.prstGeom !== "rect" && el.prstGeom !== "roundRect"
        ? this.renderSvgPresetShape(el.prstGeom, el.bg, el.borderColor, el.borderWidth, el.borderDash)
        : "";
      const radius = el.prstGeom === "roundRect" ? "10px" : (el.prstGeom === "ellipse" ? "50%" : "2px");
      const bgStyle = svgShape ? "transparent" : (el.bg || "#d4a86a");
      const bdrStyle = !svgShape && el.borderColor && el.borderWidth
        ? `border:${el.borderWidth}px ${el.borderDash || "solid"} ${el.borderColor};`
        : "";
      const hasTxt = Boolean(el.richHtml || el.text);
      const shpFontCss = el.fontFamily ? `font-family:${resolveOfficeFontCss(el.fontFamily)};` : "";
      const innerTxt = hasTxt
        ? `<div style="position:relative;z-index:1;width:100%;height:100%;display:flex;flex-direction:column;justify-content:${el.vAlign || "center"};padding:${el.paddingCss || "6px 10px"};color:${el.color || "#181715"};${shpFontCss}font-size:${el.fontSize || 16}px;font-weight:${el.fontWeight || 400};text-align:${el.align || "center"};line-height:1.3;outline:none;overflow:hidden;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="text">${el.richHtml || escapeXml(el.text || "")}</div>`
        : "";
      return `<div style="position:relative;width:100%;height:100%;background:${bgStyle};border-radius:${radius};${bdrStyle}">${svgShape}${innerTxt}</div>`;
    }
    if (el.type === "card") {
      const cardFontCss = el.fontFamily ? `font-family:${resolveOfficeFontCss(el.fontFamily)};` : "";
      return `<div style="width:100%;height:100%;background:${el.bg || "#1f1d1a"};color:${el.color || "#f5f1e8"};${cardFontCss}border-radius:12px;padding:22px;border-top:3px solid ${el.accent || "#d4a86a"};display:flex;flex-direction:column;gap:10px;box-shadow:0 6px 20px rgba(0,0,0,0.08);">
        <div style="font-size:18px;font-weight:700;line-height:1.3;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="title">${escapeXml(el.title || "")}</div>
        <div style="font-size:13.5px;line-height:1.65;opacity:0.84;white-space:pre-line;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="text">${escapeXml(el.text || "")}</div>
      </div>`;
    }
    if (el.type === "metric") {
      const mFontCss = el.fontFamily ? `font-family:${resolveOfficeFontCss(el.fontFamily)};` : "";
      return `<div style="width:100%;height:100%;background:${el.bg || "#1f1d1a"};${mFontCss}border-radius:12px;padding:22px;display:flex;flex-direction:column;justify-content:center;gap:8px;border:1px solid rgba(128,128,128,0.15);">
        <div style="font-size:46px;font-weight:800;letter-spacing:-0.03em;color:${el.color || "#d4a86a"};line-height:1.05;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="value">${escapeXml(el.value || "")}</div>
        <div style="font-size:13.5px;font-weight:500;color:${el.subColor || "#a8a29e"};" ${editable ? 'contenteditable="true"' : ""} data-edit-field="label">${escapeXml(el.label || "")}</div>
      </div>`;
    }
    if (el.type === "chart") {
      const vals = el.values || [30, 50, 80], labels = el.labels || ["A", "B", "C"];
      const maxV = Math.max(...vals, 1), W = 440, H = 210, step = (W - 40) / Math.max(1, vals.length), bw = Math.min(44, Math.max(10, step - 14));
      let chartBody = "";
      if (el.chartType === "pie") {
        const sum = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
        const palette = [el.accent || "#4F81BD", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646"];
        let startAng = -Math.PI / 2;
        const cx = 140, cy = 105, r = 78;
        const slices = vals.map((v, i) => {
          const frac = Math.max(0, v) / sum;
          const endAng = startAng + frac * Math.PI * 2;
          const x1 = cx + r * Math.cos(startAng), y1 = cy + r * Math.sin(startAng);
          const x2 = cx + r * Math.cos(endAng), y2 = cy + r * Math.sin(endAng);
          const large = frac > 0.5 ? 1 : 0;
          const path = `<path d="M${cx},${cy} L${x1.toFixed(1)},${y1.toFixed(1)} A${r},${r} 0 ${large},1 ${x2.toFixed(1)},${y2.toFixed(1)} Z" fill="${palette[i % palette.length]}"/>`;
          startAng = endAng;
          return path;
        }).join("");
        const legend = labels.slice(0, 6).map((lb, i) =>
          `<rect x="246" y="${26 + i * 26}" width="10" height="10" rx="2" fill="${palette[i % palette.length]}"/>
           <text x="262" y="${35 + i * 26}" fill="${el.fg || "#181715"}" font-size="11">${escapeXml(String(lb).slice(0, 12))} (${vals[i]})</text>`
        ).join("");
        chartBody = `${slices}${legend}`;
      } else if (el.chartType === "line") {
        const pts = vals.map((v, i) => {
          const x = 28 + i * step + step / 2;
          const y = 172 - Math.max(4, (v / maxV) * 140);
          return { x, y, v, lb: labels[i] || "" };
        });
        const poly = pts.map(p => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
        const dots = pts.map(p =>
          `<circle cx="${p.x.toFixed(1)}" cy="${p.y.toFixed(1)}" r="4" fill="${el.accent || "#4F81BD"}"/>
           <text x="${p.x.toFixed(1)}" y="${(p.y - 8).toFixed(1)}" text-anchor="middle" fill="${el.fg || "#181715"}" font-size="10.5" font-weight="600">${p.v}</text>
           <text x="${p.x.toFixed(1)}" y="196" text-anchor="middle" fill="${el.fg || "#181715"}" fill-opacity="0.72" font-size="10.5">${escapeXml(String(p.lb).slice(0, 8))}</text>`
        ).join("");
        chartBody = `<line x1="18" y1="176" x2="${W - 14}" y2="176" stroke="${el.fg || "#888"}" stroke-opacity="0.22"/><polyline fill="none" stroke="${el.accent || "#4F81BD"}" stroke-width="2.5" points="${poly}"/>${dots}`;
      } else {
        const bars = vals.map((v, i) => {
          const h = Math.max(6, (v / maxV) * 145), x = 24 + i * step + (step - bw) / 2, y = 176 - h;
          return `<rect x="${x}" y="${y}" width="${bw}" height="${h}" rx="4" fill="${el.accent || "#d4a86a"}"/>
                  <text x="${x + bw / 2}" y="${y - 6}" text-anchor="middle" fill="${el.fg || "#f5f1e8"}" font-size="11" font-weight="700">${v}</text>
                  <text x="${x + bw / 2}" y="196" text-anchor="middle" fill="${el.fg || "#f5f1e8"}" fill-opacity="0.72" font-size="11">${escapeXml(String(labels[i] || "").slice(0, 8))}</text>`;
        }).join("");
        chartBody = `<line x1="18" y1="176" x2="${W - 14}" y2="176" stroke="${el.fg || "#fff"}" stroke-opacity="0.2"/>${bars}`;
      }
      return `<div style="width:100%;height:100%;background:${el.bg || "#1f1d1a"};color:${el.fg || "#f5f1e8"};border-radius:12px;padding:14px 16px;display:flex;flex-direction:column;justify-content:space-between;border:1px solid rgba(128,128,128,0.16);" title="${editable ? "双击编辑图表数据与类型" : ""}">
        <div style="font-size:13.5px;font-weight:650;" ${editable ? 'contenteditable="true" data-edit-field="chartTitle"' : ""}>${escapeXml(el.chartTitle || "数据图表")}</div>
        <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" style="width:100%;height:84%;">${chartBody}</svg>
      </div>`;
    }
    const align = el.align || "left";
    const bgCss = el.bg && el.bg !== "transparent" ? `background:${el.bg};` : "";
    const bdrCss = el.borderColor && el.borderWidth ? `border:${el.borderWidth}px ${el.borderDash || "solid"} ${el.borderColor};` : "";
    const radiusCss = el.prstGeom === "roundRect" ? "border-radius:10px;" : "";
    const txtFontCss = el.fontFamily ? `font-family:${resolveOfficeFontCss(el.fontFamily)};` : "";
    if (el.richHtml) {
      return `<div style="width:100%;height:100%;display:flex;flex-direction:column;justify-content:${el.vAlign || "flex-start"};padding:${el.paddingCss || "2px 4px"};${bgCss}${bdrCss}${radiusCss}color:${el.color || "#181715"};${txtFontCss}font-size:${el.fontSize || 18}px;font-weight:${el.fontWeight || 400};line-height:1.28;text-align:${align};outline:none;overflow:visible;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="text">${el.richHtml}</div>`;
    }
    return `<div style="width:100%;height:100%;${bgCss}${bdrCss}${radiusCss}color:${el.color || "#f5f1e8"};${txtFontCss}font-size:${el.fontSize || 20}px;font-weight:${el.fontWeight || 400};line-height:1.28;text-align:${align};white-space:pre-line;outline:none;" ${editable ? 'contenteditable="true"' : ""} data-edit-field="text">${escapeXml(el.text || "")}</div>`;
  },

  buildElTransformCss(el) {
    const ops = [];
    if (el.rotation) ops.push(`rotate(${el.rotation}deg)`);
    if (el.flipH) ops.push("scaleX(-1)");
    if (el.flipV) ops.push("scaleY(-1)");
    return ops.length ? `transform:${ops.join(" ")};transform-origin:center center;` : "";
  },

  renderMasterOverlayHtml(slide, slideIdx) {
    const m = this.state.master || {};
    if (!m.footerText && !m.showSlideNum && !m.accentStripe) return "";
    if (m.skipCover && slideIdx === 0) return "";
    const t = this.currentTheme();
    const total = this.state.slides.length || 1;
    const stripeHtml = m.accentStripe
      ? `<div class="ppt-master-stripe" style="position:absolute;left:0;top:0;right:0;height:4px;background:${t.accent};pointer-events:none;"></div>`
      : "";
    const footerHtml = (m.footerText || m.showSlideNum)
      ? `<div class="ppt-master-footer" style="position:absolute;left:48px;right:48px;bottom:14px;display:flex;justify-content:space-between;font-size:11px;color:${t.sub};pointer-events:none;">
          <span>${escapeXml(m.footerText || "")}</span>
          <span>${m.showSlideNum ? `${String(slideIdx + 1).padStart(2, "0")} / ${String(total).padStart(2, "0")}` : ""}</span>
        </div>`
      : "";
    return stripeHtml + footerHtml;
  },

  renderArtboard() {
    if (!this.artboardEl) return;
    const slide = this.currentSlide();
    if (!slide) return;
    const { w: sw, h: sh } = this.getSlideSize(slide);
    this.artboardEl.style.width = `${sw}px`;
    this.artboardEl.style.height = `${sh}px`;
    this.artboardEl.style.background = slide.bg || "#151412";

    const selSet = new Set(Array.isArray(this.state.selectedIds) ? this.state.selectedIds : []);
    if (this.state.selectedElId) selSet.add(this.state.selectedElId);

    const elementsHtml = (slide.elements || []).map(el => `
      <div class="ppt-el ${selSet.has(el.id) ? "selected" : ""} ${el.locked ? "locked" : ""}" data-el-id="${el.id}" style="left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;${this.buildElTransformCss(el)}">
        ${this.renderElementInnerHtml(el, !el.locked)}
        ${el.animStep > 0 ? `<span class="ppt-anim-badge" title="放映第 ${el.animStep} 击入场动画">✦${el.animStep}</span>` : ""}
        ${el.locked ? `<span class="ppt-lock-badge" title="元素位置已锁定">🔒</span>` : `<div class="ppt-resize-handle" data-resize-id="${el.id}"></div>`}
      </div>
    `).join("");

    this.artboardEl.innerHTML = `
      <div class="ppt-guide-line vertical" id="ppt-guide-v"></div>
      <div class="ppt-guide-line horizontal" id="ppt-guide-h"></div>
      ${this.renderMasterOverlayHtml(slide, this.state.activeSlideIdx)}
      ${elementsHtml}
    `;
    this.guideV = document.getElementById("ppt-guide-v");
    this.guideH = document.getElementById("ppt-guide-h");

    this.artboardEl.querySelectorAll(".ppt-el").forEach(domEl => {
      const id = domEl.getAttribute("data-el-id");
      const elObj = slide.elements.find(x => x.id === id);
      if (!elObj) return;

      domEl.addEventListener("contextmenu", (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (!this.state.selectedIds?.includes(id)) {
          this.state.selectedElId = id;
          this.state.selectedIds = [id];
          this.artboardEl.querySelectorAll(".ppt-el").forEach(n => n.classList.toggle("selected", n.getAttribute("data-el-id") === id));
          this.renderInspector();
        }
        this.openPptContextMenu(e.clientX, e.clientY, "element", elObj);
      });

      if (elObj.type === "chart") {
        domEl.addEventListener("dblclick", (e) => {
          if (e.target.closest("[data-edit-field]")) return;
          e.stopPropagation();
          this.openChartDataEditorModal(elObj);
        });
      }

      domEl.addEventListener("mousedown", (e) => {
        if (e.button === 2) return;
        this.closePptContextMenu();
        e.stopPropagation();
        const isResize = e.target.hasAttribute("data-resize-id");
        if (e.shiftKey && !isResize) {
          const ids = new Set(Array.isArray(this.state.selectedIds) ? this.state.selectedIds : []);
          if (this.state.selectedElId) ids.add(this.state.selectedElId);
          if (ids.has(id) && ids.size > 1) ids.delete(id);
          else ids.add(id);
          this.state.selectedIds = Array.from(ids);
          this.state.selectedElId = this.state.selectedIds[this.state.selectedIds.length - 1] || null;
          this.artboardEl.querySelectorAll(".ppt-el").forEach(n => n.classList.toggle("selected", ids.has(n.getAttribute("data-el-id"))));
          this.renderInspector();
        } else {
          const curIds = new Set(Array.isArray(this.state.selectedIds) ? this.state.selectedIds : []);
          if (!curIds.has(id) || isResize) {
            this.state.selectedElId = id;
            this.state.selectedIds = [id];
            this.artboardEl.querySelectorAll(".ppt-el").forEach(n => n.classList.toggle("selected", n.getAttribute("data-el-id") === id));
            this.renderInspector();
          } else {
            this.state.selectedElId = id;
          }
        }
        if (elObj.locked) return;
        if (!isResize && (e.target.isContentEditable || (document.activeElement && domEl.contains(document.activeElement) && document.activeElement.isContentEditable))) return;
        const selectedForDrag = this.getSelectedElements();
        this.dragCtx = {
          mode: isResize ? "resize" : "move",
          elObj,
          moved: false,
          preSnap: this._serializeUndoPayload(),
          startX: e.clientX,
          startY: e.clientY,
          origX: elObj.x,
          origY: elObj.y,
          origW: elObj.w,
          origH: elObj.h,
          multiOrig: !isResize && selectedForDrag.length > 1
            ? selectedForDrag.map(m => ({ el: m, origX: m.x, origY: m.y }))
            : null
        };
      });

      domEl.querySelectorAll("[data-edit-field]").forEach(editableNode => {
        let editPreSnap = null;
        editableNode.addEventListener("focus", () => {
          editPreSnap = this._serializeUndoPayload();
        });
        editableNode.addEventListener("input", () => {
          if (editPreSnap) {
            this.pushUndoSnapshot(editPreSnap);
            editPreSnap = null;
          }
          const field = editableNode.getAttribute("data-edit-field");
          elObj[field] = editableNode.innerText;
          if (field === "text" && elObj.richHtml) elObj.richHtml = editableNode.innerHTML;
          if (elObj.type === "diagram") {
            elObj.text = elObj.diagramKind === "compare"
              ? `${elObj.title || ""}：${elObj.leftTitle || ""} vs ${elObj.rightTitle || ""}`
              : `${elObj.title || ""}：${(elObj.items || []).map(x => `${x.tag} ${x.title}`).join(" → ")}`;
          }
          this.renderThumbnails();
          this.notifyChanged();
        });
      });

      domEl.querySelectorAll("[data-edit-item]").forEach(editableNode => {
        let itemPreSnap = null;
        editableNode.addEventListener("focus", () => {
          itemPreSnap = this._serializeUndoPayload();
        });
        editableNode.addEventListener("input", () => {
          if (itemPreSnap) {
            this.pushUndoSnapshot(itemPreSnap);
            itemPreSnap = null;
          }
          const [idxStr, key] = (editableNode.getAttribute("data-edit-item") || "").split(":");
          const i = Number(idxStr);
          if (Array.isArray(elObj.items) && elObj.items[i] && key) {
            elObj.items[i][key] = editableNode.innerText;
            elObj.text = `${elObj.title || ""}：${elObj.items.map(x => `${x.tag} ${x.title}`).join(" → ")}`;
            this.renderThumbnails();
            this.notifyChanged();
          }
        });
      });

      // Persist Slide Table Cell Edits (both el.rows and imported OOXML el.richRows!)
      domEl.querySelectorAll("[data-tbl-r]").forEach(cellNode => {
        let tblPreSnap = null;
        cellNode.addEventListener("focus", () => {
          tblPreSnap = this._serializeUndoPayload();
        });
        cellNode.addEventListener("input", () => {
          if (tblPreSnap) {
            this.pushUndoSnapshot(tblPreSnap);
            tblPreSnap = null;
          }
          const rIdx = Number(cellNode.getAttribute("data-tbl-r"));
          const cIdx = Number(cellNode.getAttribute("data-tbl-c"));
          const nextTxt = cellNode.innerText;
          if (Array.isArray(elObj.richRows) && elObj.richRows[rIdx]?.cells?.[cIdx]) {
            elObj.richRows[rIdx].cells[cIdx].text = nextTxt;
            elObj.richRows[rIdx].cells[cIdx].richHtml = cellNode.innerHTML;
          }
          if (!Array.isArray(elObj.rows)) elObj.rows = [];
          while (elObj.rows.length <= rIdx) elObj.rows.push([]);
          if (!Array.isArray(elObj.rows[rIdx])) elObj.rows[rIdx] = [];
          elObj.rows[rIdx][cIdx] = nextTxt;
          this.renderThumbnails();
          this.notifyChanged();
        });
      });
    });

    if (this.notesInput && document.activeElement !== this.notesInput) {
      this.notesInput.value = slide.notes || "";
    }
  },

  renderThumbnails() {
    if (!this.thumbListEl) return;
    this.thumbListEl.innerHTML = this.state.slides.map((s, idx) => {
      const { w: sW, h: sH } = this.getSlideSize(s);
      const miniEls = (s.elements || []).map(el => {
        const sx = (el.x / sW) * 100, sy = (el.y / sH) * 100, sw = (el.w / sW) * 100, sh = (el.h / sH) * 100;
        const label = el.text || el.title || el.value || el.chartTitle || "";
        const bg = el.type === "card" || el.type === "metric" || el.type === "chart" || el.type === "shape" || el.type === "diagram"
          ? (el.bg || "rgba(128,128,128,0.15)")
          : "transparent";
        return `<div style="position:absolute;left:${sx}%;top:${sy}%;width:${sw}%;height:${sh}%;background:${bg};color:${el.color || el.fg || "#fff"};font-size:5px;overflow:hidden;border-radius:2px;padding:1px;">${escapeXml(label.slice(0, 26))}</div>`;
      }).join("");
      return `<div class="slide-thumb-card ${idx === this.state.activeSlideIdx ? "active" : ""}" data-slide-idx="${idx}" draggable="true" title="点击切换 · 拖拽排序 · 右键更多操作">
        <span class="slide-thumb-num">${String(idx + 1).padStart(2, "0")}</span>
        <div class="slide-thumb-preview" style="background:${s.bg || "#151412"};aspect-ratio:${sW}/${sH};">${miniEls}</div>
      </div>`;
    }).join("");

    let dragSrcIdx = -1;
    this.thumbListEl.querySelectorAll("[data-slide-idx]").forEach(card => {
      const idx = Number(card.getAttribute("data-slide-idx"));
      card.onclick = () => {
        this.state.activeSlideIdx = idx;
        this.state.selectedElId = null;
        this.state.selectedIds = [];
        this.renderAll();
      };
      card.addEventListener("contextmenu", (e) => {
        e.preventDefault();
        e.stopPropagation();
        this.openPptContextMenu(e.clientX, e.clientY, "slide", idx);
      });
      card.addEventListener("dragstart", (e) => {
        dragSrcIdx = idx;
        e.dataTransfer?.setData("text/plain", String(idx));
      });
      card.addEventListener("dragover", (e) => {
        e.preventDefault();
        card.classList.add("drag-over");
      });
      card.addEventListener("dragleave", () => card.classList.remove("drag-over"));
      card.addEventListener("drop", (e) => {
        e.preventDefault();
        card.classList.remove("drag-over");
        const fromIdx = dragSrcIdx >= 0 ? dragSrcIdx : Number(e.dataTransfer?.getData("text/plain"));
        if (!Number.isInteger(fromIdx) || fromIdx < 0 || fromIdx === idx || fromIdx >= this.state.slides.length) return;
        this.pushUndoSnapshot();
        const [moved] = this.state.slides.splice(fromIdx, 1);
        this.state.slides.splice(idx, 0, moved);
        this.state.activeSlideIdx = idx;
        this.renderAll();
        this.notifyChanged();
        showToast(`已将幻灯片移动至第 ${idx + 1} 页`);
      });
    });

    const statEl = document.getElementById("status-metric-primary");
    if (statEl && document.getElementById("studio-ppt")?.classList.contains("active")) {
      const { w: cw, h: ch } = this.getSlideSize();
      const ratioLabel = Math.abs(cw / ch - 4 / 3) < 0.08 ? "4:3" : (Math.abs(cw / ch - 16 / 9) < 0.08 ? "16:9" : `${cw}×${ch}`);
      statEl.textContent = `第 ${this.state.activeSlideIdx + 1} / ${this.state.slides.length} 页 · ${ratioLabel}`;
    }
  },

  openPptContextMenu(x, y, kind, target) {
    const menu = this.ctxMenuEl;
    if (!menu) return;
    let items = [];
    if (kind === "slide") {
      const idx = Number(target) || 0;
      items = [
        { label: "+ 在下方新建版式页", act: () => { this.state.activeSlideIdx = idx; this.addSlideWithLayout("cards"); } },
        { label: "+ 在下方新建空白页", act: () => { this.state.activeSlideIdx = idx; this.addSlideWithLayout("pure-blank"); } },
        { label: "复制此页", act: () => this.duplicateSlideAt(idx) },
        { sep: true },
        { label: "↑ 上移一页", act: () => { this.state.activeSlideIdx = idx; this.moveSlide(-1); }, disabled: idx <= 0 },
        { label: "↓ 下移一页", act: () => { this.state.activeSlideIdx = idx; this.moveSlide(1); }, disabled: idx >= this.state.slides.length - 1 },
        { sep: true },
        { label: "删除此页", act: () => this.deleteSlideAt(idx), disabled: this.state.slides.length <= 1 }
      ];
    } else if (kind === "element" && target) {
      const el = target;
      items = [
        { label: "复制元素 (⌘C)", act: () => this.copySelectedElements(false) },
        { label: "剪切元素 (⌘X)", act: () => this.copySelectedElements(true), disabled: !!el.locked },
        { label: "快速复制副本 (⌘D)", act: () => this.duplicateSelectedElements() },
        ...(el.type === "chart" ? [{ sep: true }, { label: "✎ 编辑图表数据与类型...", act: () => this.openChartDataEditorModal(el) }] : []),
        ...(el.type === "table" ? [
          { sep: true },
          { label: "+ 表格末尾加一行", act: () => this.mutateTableRowsCols(el, "add-row") },
          { label: "+ 表格右侧加一列", act: () => this.mutateTableRowsCols(el, "add-col") }
        ] : []),
        { sep: true },
        { label: "置于顶层", act: () => this.shiftElementLayer(el.id, "front") },
        { label: "上移一层", act: () => this.shiftElementLayer(el.id, "forward") },
        { label: "下移一层", act: () => this.shiftElementLayer(el.id, "backward") },
        { label: "置于底层", act: () => this.shiftElementLayer(el.id, "back") },
        { sep: true },
        { label: el.locked ? "🔓 解锁元素" : "🔒 锁定元素位置", act: () => { this.pushUndoSnapshot(); el.locked = !el.locked; this.renderArtboard(); this.renderInspector(); this.notifyChanged(); } },
        { label: "删除元素 (Delete)", act: () => this.deleteSelectedElement(), disabled: !!el.locked }
      ];
    } else {
      items = [
        { label: "粘贴元素 (⌘V)", act: () => this.pasteClipboardElements(), disabled: !this._elClipboard },
        { sep: true },
        { label: "+ 插入大标题", act: () => this.insertElement("heading") },
        { label: "+ 插入洞察卡片", act: () => this.insertElement("card") },
        { label: "+ 插入数据图表", act: () => this.insertElement("chart") },
        { label: "+ 插入数据表格", act: () => this.insertElement("table") },
        { sep: true },
        { label: "智能网格排版当前页", act: () => this.autoTidyCurrentSlide() }
      ];
    }
    menu.innerHTML = items.map((it, i) => it.sep
      ? `<div class="air-ctx-sep"></div>`
      : `<button type="button" class="air-ctx-item" data-ppt-ctx="${i}" ${it.disabled ? "disabled" : ""}>${escapeXml(it.label)}</button>`
    ).join("");
    menu.style.display = "block";
    const mw = menu.offsetWidth || 190;
    const mh = menu.offsetHeight || 260;
    menu.style.left = `${Math.min(window.innerWidth - mw - 10, Math.max(8, x))}px`;
    menu.style.top = `${Math.min(window.innerHeight - mh - 10, Math.max(8, y))}px`;
    menu.querySelectorAll("[data-ppt-ctx]").forEach(btn => {
      btn.onclick = () => {
        menu.style.display = "none";
        const it = items[Number(btn.getAttribute("data-ppt-ctx"))];
        if (it && !it.disabled && it.act) it.act();
      };
    });
  },

  openChartDataEditorModal(el) {
    if (!el || el.type !== "chart") return;
    const initLabels = (el.labels || ["Q1", "Q2", "Q3", "Q4"]).join(", ");
    const initVals = (el.values || [42, 64, 89, 128]).join(", ");
    openModal({
      title: "编辑幻灯片图表数据（双向兼容 PowerPoint 原生图表）",
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field"><label>图表标题</label><input id="ppt-ch-title" class="dialog-input" value="${escapeXml(el.chartTitle || "数据图表")}"/></div>
          <div class="dialog-field"><label>图表类型</label>
            <select id="ppt-ch-type" class="dialog-input">
              <option value="bar" ${(!el.chartType || el.chartType === "bar") ? "selected" : ""}>柱状图 (Bar)</option>
              <option value="line" ${el.chartType === "line" ? "selected" : ""}>折线趋势图 (Line)</option>
              <option value="pie" ${el.chartType === "pie" ? "selected" : ""}>饼图 (Pie)</option>
            </select>
          </div>
        </div>
        <div class="dialog-field"><label>横轴分类标签（逗号分隔）</label><input id="ppt-ch-labels" class="dialog-input" value="${escapeXml(initLabels)}" placeholder="如：Q1, Q2, Q3, Q4"/></div>
        <div class="dialog-field"><label>数据序列数值（逗号分隔）</label><input id="ppt-ch-values" class="dialog-input" value="${escapeXml(initVals)}" placeholder="如：42, 64, 89, 128"/></div>
      `,
      confirmText: "更新图表",
      onConfirm: (body) => {
        const title = (body.querySelector("#ppt-ch-title")?.value || "").trim() || "数据图表";
        const chartType = body.querySelector("#ppt-ch-type")?.value || "bar";
        const labels = (body.querySelector("#ppt-ch-labels")?.value || "").split(/[,，]/).map(s => s.trim()).filter(Boolean);
        const values = (body.querySelector("#ppt-ch-values")?.value || "").split(/[,，]/).map(s => Number(s.trim())).filter(n => Number.isFinite(n));
        if (labels.length === 0 || values.length === 0) {
          showToast("请输入至少 1 个分类标签与有效数值", "!");
          return false;
        }
        this.pushUndoSnapshot();
        el.chartTitle = title;
        el.chartType = chartType;
        el.labels = labels.slice(0, values.length);
        while (el.labels.length < values.length) el.labels.push(`项${el.labels.length + 1}`);
        el.values = values;
        this.renderAll();
        this.notifyChanged();
        showToast("图表数据与样式已实时更新");
      }
    });
  },

  mutateTableRowsCols(el, action) {
    if (!el || el.type !== "table") return;
    this.pushUndoSnapshot();
    if (Array.isArray(el.richRows) && el.richRows.length > 0) {
      const colCount = Math.max(1, el.richRows[0]?.cells?.length || 2);
      if (action === "add-row") {
        const tplCell = el.richRows[el.richRows.length - 1]?.cells?.[0] || {};
        el.richRows.push({
          heightPx: 32,
          cells: Array.from({ length: colCount }, (_, i) => ({
            text: `新行${i + 1}`,
            colspan: 1,
            rowspan: 1,
            bg: tplCell.bg || "",
            color: tplCell.color || el.color || "#181715",
            align: "left"
          }))
        });
      } else if (action === "del-row" && el.richRows.length > 1) {
        el.richRows.pop();
      } else if (action === "add-col") {
        el.richRows.forEach((row, ri) => {
          const tpl = row.cells?.[row.cells.length - 1] || {};
          row.cells = row.cells || [];
          row.cells.push({
            text: ri === 0 ? `新列${row.cells.length + 1}` : "—",
            colspan: 1,
            rowspan: 1,
            bg: tpl.bg || "",
            color: tpl.color || el.color || "#181715",
            bold: ri === 0,
            align: tpl.align || "left"
          });
        });
        delete el.colWidthsPct;
      } else if (action === "del-col" && colCount > 1) {
        el.richRows.forEach(row => { if (row.cells?.length > 1) row.cells.pop(); });
        delete el.colWidthsPct;
      }
      el.rows = el.richRows.map(rr => (rr.cells || []).map(c => c.text || ""));
    } else {
      el.rows = Array.isArray(el.rows) && el.rows.length > 0 ? el.rows : [["列1", "列2"], ["数据1", "数据2"]];
      const cols = Math.max(1, el.rows[0]?.length || 2);
      if (action === "add-row") el.rows.push(Array.from({ length: cols }, () => "—"));
      else if (action === "del-row" && el.rows.length > 1) el.rows.pop();
      else if (action === "add-col") el.rows.forEach((r, ri) => r.push(ri === 0 ? `列${r.length + 1}` : "—"));
      else if (action === "del-col" && cols > 1) el.rows.forEach(r => { if (r.length > 1) r.pop(); });
    }
    this.renderAll();
    this.notifyChanged();
  },

  /* Figma Slides / Keynote Visual Slide Sorter Grid Overview */
  openSlideGridModal() {
    openModal({
      title: `幻灯片网格总览（共 ${this.state.slides.length} 页 · Figma / Keynote 模式）`,
      bodyHtml: `
        <div class="ppt-grid-bar">
          <span style="font-size:12px;color:var(--ink-secondary);">点击任意幻灯片快速跳转编辑，或直接拖拽式排序 / 复制 / 增删页面</span>
          <button type="button" class="btn btn-sm btn-primary" id="ppt-grid-add-blank">+ 新增空白页</button>
        </div>
        <div class="ppt-sorter-grid" id="ppt-sorter-grid"></div>
      `,
      hideFooter: true,
      onMount: (body, close) => {
        const grid = body.querySelector("#ppt-sorter-grid");
        const renderGrid = () => {
          grid.innerHTML = this.state.slides.map((s, idx) => {
            const { w: sW, h: sH } = this.getSlideSize(s);
            const miniEls = (s.elements || []).map(el => {
              const sx = (el.x / sW) * 100, sy = (el.y / sH) * 100, sw = (el.w / sW) * 100, sh = (el.h / sH) * 100;
              const label = el.title || el.text || el.value || el.chartTitle || "";
              const bg = ["card", "metric", "chart", "shape", "diagram"].includes(el.type) ? (el.bg || "rgba(128,128,128,0.16)") : "transparent";
              return `<div style="position:absolute;left:${sx}%;top:${sy}%;width:${sw}%;height:${sh}%;background:${bg};color:${el.color || el.fg || "#fff"};font-size:6px;overflow:hidden;border-radius:2px;padding:1px;">${escapeXml(label.slice(0, 28))}</div>`;
            }).join("");
            const titleHint = (s.elements || []).find(e => e.type === "heading" || e.title || e.text);
            const caption = (titleHint?.text || titleHint?.title || `第 ${idx + 1} 页`).slice(0, 18);
            return `
              <div class="ppt-sorter-card ${idx === this.state.activeSlideIdx ? "active" : ""}" data-sg-idx="${idx}">
                <div class="ppt-sorter-thumb" data-sg-jump="${idx}" style="background:${s.bg || "#151412"};aspect-ratio:${sW}/${sH};">
                  ${miniEls}
                  <span class="ppt-sorter-num">${String(idx + 1).padStart(2, "0")}</span>
                </div>
                <div class="ppt-sorter-foot">
                  <span class="ppt-sorter-cap" title="${escapeXml(caption)}">${escapeXml(caption)}</span>
                  <div class="ppt-sorter-acts">
                    <button type="button" class="btn btn-sm" data-sg-act="left" data-idx="${idx}" title="前移" ${idx === 0 ? "disabled" : ""}>←</button>
                    <button type="button" class="btn btn-sm" data-sg-act="right" data-idx="${idx}" title="后移" ${idx === this.state.slides.length - 1 ? "disabled" : ""}>→</button>
                    <button type="button" class="btn btn-sm" data-sg-act="dup" data-idx="${idx}" title="复制">⧉</button>
                    <button type="button" class="btn btn-sm" data-sg-act="del" data-idx="${idx}" title="删除" style="color:var(--status-danger);" ${this.state.slides.length <= 1 ? "disabled" : ""}>✕</button>
                  </div>
                </div>
              </div>
            `;
          }).join("");

          grid.querySelectorAll("[data-sg-jump]").forEach(el => {
            el.onclick = () => {
              this.state.activeSlideIdx = Number(el.getAttribute("data-sg-jump")) || 0;
              this.state.selectedElId = null;
              this.state.selectedIds = [];
              this.renderAll();
              close();
            };
          });
          grid.querySelectorAll("[data-sg-act]").forEach(btn => {
            btn.onclick = (e) => {
              e.stopPropagation();
              const act = btn.getAttribute("data-sg-act");
              const idx = Number(btn.getAttribute("data-idx"));
              this.pushUndoSnapshot();
              if (act === "left" && idx > 0) {
                [this.state.slides[idx - 1], this.state.slides[idx]] = [this.state.slides[idx], this.state.slides[idx - 1]];
                this.state.activeSlideIdx = idx - 1;
              } else if (act === "right" && idx < this.state.slides.length - 1) {
                [this.state.slides[idx + 1], this.state.slides[idx]] = [this.state.slides[idx], this.state.slides[idx + 1]];
                this.state.activeSlideIdx = idx + 1;
              } else if (act === "dup") {
                const copy = JSON.parse(JSON.stringify(this.state.slides[idx]));
                copy.id = `s_${Date.now()}`;
                (copy.elements || []).forEach((it, i) => { it.id = `el_${Date.now()}_${i}`; });
                this.state.slides.splice(idx + 1, 0, copy);
                this.state.activeSlideIdx = idx + 1;
              } else if (act === "del" && this.state.slides.length > 1) {
                this.state.slides.splice(idx, 1);
                this.state.activeSlideIdx = Math.max(0, Math.min(this.state.activeSlideIdx, this.state.slides.length - 1));
              }
              this.renderAll();
              this.notifyChanged();
              renderGrid();
            };
          });
        };

        body.querySelector("#ppt-grid-add-blank")?.addEventListener("click", () => {
          this.addSlideWithLayout("pure-blank");
          renderGrid();
        });
        renderGrid();
      }
    });
  },

  /* Includes Interactive Layer Tree so covered lines/shapes behind cards are 1-click selectable! */
  renderInspector() {
    if (!this.inspectorEl) return;
    const slide = this.currentSlide();
    const el = slide?.elements.find(x => x.id === this.state.selectedElId);

    const typeNames = { heading: "标题", text: "正文", badge: "微标", card: "卡片", metric: "KPI", chart: "图表", shape: "形状", connector: "连接线", image: "图片", table: "表格", diagram: "图示", callout: "标签" };
    const layerTreeHtml = (slide?.elements || []).map((item, idx) => {
      const preview = (item.title || item.text || item.value || item.chartTitle || (item.type === "table" ? "数据表格" : "图形元素")).slice(0, 12);
      return `<button type="button" class="ppt-layer-pill ${item.id === this.state.selectedElId ? "active" : ""}" data-pick-layer="${item.id}">
        <span>${idx + 1}. [${typeNames[item.type] || item.type}] ${escapeXml(preview)}</span>
        <span style="color:var(--ink-tertiary);font-size:10px;">${item.locked ? "🔒" : "点选"}</span>
      </button>`;
    }).join("") || `<div style="font-size:11.5px;color:var(--ink-tertiary);">纯净空白页</div>`;

    const bindLayerPicks = () => {
      this.inspectorEl.querySelectorAll("[data-pick-layer]").forEach(btn => {
        btn.onclick = () => {
          const pickedId = btn.getAttribute("data-pick-layer");
          this.state.selectedElId = pickedId;
          this.state.selectedIds = pickedId ? [pickedId] : [];
          this.renderArtboard();
          this.renderInspector();
        };
      });
    };

    if (!el) {
      const slideHex = (slide?.bgColor && slide.bgColor.startsWith("#")) ? slide.bgColor : ((slide?.bg && slide.bg.startsWith("#")) ? slide.bg : "#151412");
      this.inspectorEl.innerHTML = `
        <div class="inspector-group">
          <h4>当前画布背景</h4>
          <div class="inspector-row"><span>背景色</span><input type="color" id="ppt-insp-slidebg" value="${slideHex}" class="color-swatch-input"/></div>
        </div>
        <div class="inspector-group">
          <h4>图层透视树</h4>
          ${layerTreeHtml}
        </div>
      `;
      const bgInp = document.getElementById("ppt-insp-slidebg");
      let bgPreSnap = null;
      bgInp?.addEventListener("mousedown", () => { bgPreSnap = this._serializeUndoPayload(); });
      bgInp?.addEventListener("input", (e) => {
        if (slide) {
          if (bgPreSnap) { this.pushUndoSnapshot(bgPreSnap); bgPreSnap = null; }
          slide.bg = e.target.value;
          slide.bgColor = e.target.value;
          this.renderAll();
          this.notifyChanged();
        }
      });
      bindLayerPicks();
      return;
    }

    const specialToolsHtml = el.type === "chart"
      ? `<div style="margin-top:8px;"><button type="button" class="btn btn-sm btn-primary" id="ppt-insp-edit-chart" style="width:100%;">✎ 编辑图表数据与类型...</button></div>`
      : (el.type === "table"
        ? `<div style="display:grid;grid-template-columns:1fr 1fr;gap:5px;margin-top:8px;">
            <button type="button" class="btn btn-sm" id="ppt-tbl-add-r">+ 加一行</button>
            <button type="button" class="btn btn-sm" id="ppt-tbl-del-r">- 删末行</button>
            <button type="button" class="btn btn-sm" id="ppt-tbl-add-c">+ 加一列</button>
            <button type="button" class="btn btn-sm" id="ppt-tbl-del-c">- 删末列</button>
          </div>`
        : "");

    this.inspectorEl.innerHTML = `
      <div class="inspector-group">
        <h4>几何坐标与尺寸 (px)</h4>
        <div class="inspector-row"><span>X 坐标</span><input type="number" id="ppt-insp-x" class="inspector-input" value="${el.x}" ${el.locked ? "disabled" : ""}/></div>
        <div class="inspector-row"><span>Y 坐标</span><input type="number" id="ppt-insp-y" class="inspector-input" value="${el.y}" ${el.locked ? "disabled" : ""}/></div>
        <div class="inspector-row"><span>宽 W</span><input type="number" id="ppt-insp-w" class="inspector-input" value="${el.w}" ${el.locked ? "disabled" : ""}/></div>
        <div class="inspector-row"><span>高 H</span><input type="number" id="ppt-insp-h" class="inspector-input" value="${el.h}" ${el.locked ? "disabled" : ""}/></div>
        <div class="inspector-row"><span>旋转°</span><input type="number" id="ppt-insp-rot" class="inspector-input" value="${el.rotation || 0}" ${el.locked ? "disabled" : ""}/></div>
      </div>
      <div class="inspector-group">
        <h4>视觉与出场动画</h4>
        <div class="inspector-row"><span>字体</span><select id="ppt-insp-font" class="inspector-input" style="max-width:132px;">${buildOfficeFontOptionsHtml(el.fontFamily || "Microsoft YaHei", true)}</select></div>
        <div class="inspector-row"><span>字号</span><input type="number" id="ppt-insp-fs" class="inspector-input" value="${el.fontSize || 20}"/></div>
        <div class="inspector-row"><span>主色</span><input type="color" id="ppt-insp-color" class="color-swatch-input" value="${(el.color && el.color.startsWith("#")) ? el.color : "#d4a86a"}"/></div>
        <div class="inspector-row"><span>出场</span>
          <select id="ppt-insp-anim-step" class="inspector-input" style="max-width:132px;">
            <option value="0" ${!(el.animStep > 0) ? "selected" : ""}>立即显示</option>
            <option value="1" ${el.animStep === 1 ? "selected" : ""}>第 1 击出现</option>
            <option value="2" ${el.animStep === 2 ? "selected" : ""}>第 2 击出现</option>
            <option value="3" ${el.animStep === 3 ? "selected" : ""}>第 3 击出现</option>
          </select>
        </div>
        <div class="inspector-row"><span>动效</span>
          <select id="ppt-insp-anim-type" class="inspector-input" style="max-width:132px;">
            <option value="fade" ${(el.animType || "fade") === "fade" ? "selected" : ""}>柔光淡入</option>
            <option value="fly" ${el.animType === "fly" ? "selected" : ""}>向上浮现</option>
            <option value="zoom" ${el.animType === "zoom" ? "selected" : ""}>缩放弹入</option>
          </select>
        </div>
        ${specialToolsHtml}
        <div style="display:flex;gap:4px;margin-top:8px;">
          <button type="button" class="btn btn-sm" id="ppt-insp-back" style="flex:1;" title="置于底层">置底</button>
          <button type="button" class="btn btn-sm" id="ppt-insp-backward" style="flex:1;" title="下移一层">下移</button>
          <button type="button" class="btn btn-sm" id="ppt-insp-forward" style="flex:1;" title="上移一层">上移</button>
          <button type="button" class="btn btn-sm" id="ppt-insp-front" style="flex:1;" title="置于顶层">置顶</button>
        </div>
        <div style="display:flex;gap:5px;margin-top:6px;">
          <button type="button" class="btn btn-sm ${el.locked ? "btn-primary" : ""}" id="ppt-insp-lock" style="flex:1.2;">${el.locked ? "🔒 已锁定" : "🔓 锁定"}</button>
          <button type="button" class="btn btn-sm" id="ppt-insp-del" style="flex:1;color:var(--status-danger);">删除</button>
        </div>
      </div>
      <div class="inspector-group" style="border-bottom:none;">
        <h4>图层透视树</h4>
        ${layerTreeHtml}
      </div>
    `;

    const bindNum = (id, prop, minVal = -2000) => {
      document.getElementById(id)?.addEventListener("change", (e) => {
        this.pushUndoSnapshot();
        const raw = Number(e.target.value);
        el[prop] = Number.isFinite(raw) ? Math.max(minVal, raw) : 0;
        this.renderAll();
        this.notifyChanged();
      });
    };
    bindNum("ppt-insp-x", "x", -1000);
    bindNum("ppt-insp-y", "y", -1000);
    bindNum("ppt-insp-w", "w", 10);
    bindNum("ppt-insp-h", "h", 2);
    bindNum("ppt-insp-rot", "rotation", -360);
    bindNum("ppt-insp-fs", "fontSize", 8);

    document.getElementById("ppt-insp-edit-chart")?.addEventListener("click", () => this.openChartDataEditorModal(el));
    document.getElementById("ppt-tbl-add-r")?.addEventListener("click", () => this.mutateTableRowsCols(el, "add-row"));
    document.getElementById("ppt-tbl-del-r")?.addEventListener("click", () => this.mutateTableRowsCols(el, "del-row"));
    document.getElementById("ppt-tbl-add-c")?.addEventListener("click", () => this.mutateTableRowsCols(el, "add-col"));
    document.getElementById("ppt-tbl-del-c")?.addEventListener("click", () => this.mutateTableRowsCols(el, "del-col"));

    document.getElementById("ppt-insp-anim-step")?.addEventListener("change", (e) => {
      this.pushUndoSnapshot();
      el.animStep = Number(e.target.value) || 0;
      this.renderArtboard();
      this.notifyChanged();
      showToast(el.animStep > 0 ? `已设为放映第 ${el.animStep} 击逐击入场` : "已恢复立即显示");
    });
    document.getElementById("ppt-insp-anim-type")?.addEventListener("change", (e) => {
      this.pushUndoSnapshot();
      el.animType = e.target.value || "fade";
      this.notifyChanged();
    });

    document.getElementById("ppt-insp-lock")?.addEventListener("click", () => {
      this.pushUndoSnapshot();
      el.locked = !el.locked;
      this.renderArtboard();
      this.renderInspector();
      this.notifyChanged();
      showToast(el.locked ? "已锁定该元素位置与尺寸（防误拖）" : "已解锁该元素");
    });

    document.getElementById("ppt-insp-font")?.addEventListener("change", (e) => {
      this.pushUndoSnapshot();
      el.fontFamily = e.target.value || "";
      this.renderAll();
      this.notifyChanged();
    });

    const colInp = document.getElementById("ppt-insp-color");
    let colPreSnap = null;
    colInp?.addEventListener("mousedown", () => { colPreSnap = this._serializeUndoPayload(); });
    colInp?.addEventListener("input", (e) => {
      if (colPreSnap) { this.pushUndoSnapshot(colPreSnap); colPreSnap = null; }
      el.color = e.target.value;
      if (el.type === "chart" || el.type === "diagram") el.accent = e.target.value;
      if (el.type === "shape") el.bg = e.target.value;
      this.renderAll();
      this.notifyChanged();
    });
    document.getElementById("ppt-insp-front")?.addEventListener("click", () => this.shiftElementLayer(el.id, "front"));
    document.getElementById("ppt-insp-forward")?.addEventListener("click", () => this.shiftElementLayer(el.id, "forward"));
    document.getElementById("ppt-insp-backward")?.addEventListener("click", () => this.shiftElementLayer(el.id, "backward"));
    document.getElementById("ppt-insp-back")?.addEventListener("click", () => this.shiftElementLayer(el.id, "back"));
    document.getElementById("ppt-insp-del")?.addEventListener("click", () => this.deleteSelectedElement());
    bindLayerPicks();
  },

  renderAll() {
    this.renderThumbnails();
    this.renderArtboard();
    this.renderInspector();
    this.fitArtboardToViewport();
  },

  /* ---------- Slide Master Modal (Global Footer / Auto Slide Numbers / Accent Stripe) ---------- */
  openMasterModal() {
    const m = this.state.master || { footerText: "", showSlideNum: false, skipCover: true, accentStripe: false };
    openModal({
      title: "幻灯片母版与全局页脚 / 自动页码",
      bodyHtml: `
        <div class="dialog-field">
          <label>全局底部页脚文案（如公司名 / 演讲主题 / 机密声明）</label>
          <input id="ppt-m-footer" class="dialog-input" value="${escapeXml(m.footerText || "")}" placeholder="例如：AirOffice 2027 · 战略产品发布会"/>
        </div>
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;margin:8px 0;">
          <input type="checkbox" id="ppt-m-num" ${m.showSlideNum ? "checked" : ""}/> 自动显示页码（如 02 / 06）
        </label>
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;margin:8px 0;">
          <input type="checkbox" id="ppt-m-skipcover" ${m.skipCover !== false ? "checked" : ""}/> 封面第 1 页隐藏页脚与页码
        </label>
        <label style="display:flex;align-items:center;gap:8px;font-size:13px;margin:8px 0;">
          <input type="checkbox" id="ppt-m-stripe" ${m.accentStripe ? "checked" : ""}/> 在顶部显示品牌强调装饰细线
        </label>
      `,
      confirmText: "应用到全部幻灯片",
      onConfirm: () => {
        this.pushUndoSnapshot();
        this.state.master = {
          footerText: (document.getElementById("ppt-m-footer")?.value || "").trim(),
          showSlideNum: !!document.getElementById("ppt-m-num")?.checked,
          skipCover: !!document.getElementById("ppt-m-skipcover")?.checked,
          accentStripe: !!document.getElementById("ppt-m-stripe")?.checked
        };
        this.renderAll();
        this.notifyChanged();
        showToast("母版设置已同步应用至全部幻灯片（放映与 .pptx 导出自动生效）");
      }
    });
  },

  /* ---------- Presenter Live Pen Canvas & Step-by-Step Build Animations ---------- */
  initPresenterPenCanvas() {
    const cvs = this.penCanvas;
    if (!cvs) return;
    let lastPt = null;
    const getPt = (e) => ({ x: e.clientX, y: e.clientY });
    cvs.addEventListener("pointerdown", (e) => {
      if (!this.state.penActive) return;
      this._penDrawing = true;
      lastPt = getPt(e);
      cvs.setPointerCapture?.(e.pointerId);
    });
    cvs.addEventListener("pointermove", (e) => {
      if (!this._penDrawing || !this.state.penActive || !lastPt) return;
      const ctx = cvs.getContext("2d");
      const pt = getPt(e);
      ctx.strokeStyle = "#ef4444";
      ctx.lineWidth = 3.5;
      ctx.lineCap = "round";
      ctx.lineJoin = "round";
      ctx.beginPath();
      ctx.moveTo(lastPt.x, lastPt.y);
      ctx.lineTo(pt.x, pt.y);
      ctx.stroke();
      lastPt = pt;
    });
    const endDraw = () => { this._penDrawing = false; lastPt = null; };
    cvs.addEventListener("pointerup", endDraw);
    cvs.addEventListener("pointercancel", endDraw);
  },

  togglePresenterPen(force = null) {
    this.state.penActive = typeof force === "boolean" ? force : !this.state.penActive;
    const cvs = this.penCanvas;
    const btn = document.getElementById("ppt-present-pen-btn");
    const clr = document.getElementById("ppt-present-pen-clear");
    if (cvs) {
      if (this.state.penActive) {
        cvs.width = window.innerWidth;
        cvs.height = window.innerHeight;
        cvs.style.display = "block";
      } else {
        cvs.style.display = "none";
      }
    }
    btn?.classList.toggle("active", this.state.penActive);
    if (clr) clr.style.display = this.state.penActive ? "" : "none";
  },

  clearPresenterPen() {
    if (!this.penCanvas) return;
    const ctx = this.penCanvas.getContext("2d");
    ctx?.clearRect(0, 0, this.penCanvas.width, this.penCanvas.height);
  },

  _updatePresenterTimer() {
    const el = document.getElementById("ppt-present-timer");
    if (!el) return;
    const sec = Math.max(0, Math.floor((Date.now() - (this._presentStartMs || Date.now())) / 1000));
    const mm = String(Math.floor(sec / 60)).padStart(2, "0");
    const ss = String(sec % 60).padStart(2, "0");
    el.textContent = `${mm}:${ss}`;
  },

  togglePresenterNotes(force = null) {
    this.state.presenterNotesOpen = typeof force === "boolean" ? force : !this.state.presenterNotesOpen;
    const pop = document.getElementById("ppt-presenter-notes-pop");
    const btn = document.getElementById("ppt-present-notes-btn");
    if (pop) pop.style.display = this.state.presenterNotesOpen ? "flex" : "none";
    if (btn) btn.classList.toggle("active", this.state.presenterNotesOpen);
    this._syncPresenterNotesContent();
  },

  togglePresenterBlackout(force = null) {
    this.state.presenterBlackout = typeof force === "boolean" ? force : !this.state.presenterBlackout;
    const blk = document.getElementById("ppt-presenter-blackout");
    const btn = document.getElementById("ppt-present-blackout-btn");
    if (blk) blk.style.display = this.state.presenterBlackout ? "flex" : "none";
    if (btn) btn.classList.toggle("active", this.state.presenterBlackout);
  },

  _syncPresenterNotesContent() {
    const slide = this.currentSlide();
    const body = document.getElementById("ppt-presenter-notes-body");
    const hint = document.getElementById("ppt-present-next-hint");
    if (body) {
      body.textContent = (slide?.notes || "").trim() || "本页暂无演讲者备注（可在编辑界面底部「演讲备注」填写）";
    }
    if (hint) {
      const nextSlide = this.state.slides[this.state.activeSlideIdx + 1];
      if (!nextSlide) {
        hint.textContent = "已是最后一页";
      } else {
        const nextTitleEl = (nextSlide.elements || []).find(e => e.type === "heading" || e.title || e.text);
        const label = (nextTitleEl?.text || nextTitleEl?.title || `第 ${this.state.activeSlideIdx + 2} 页`).slice(0, 22);
        hint.textContent = `下一页：${label}`;
      }
    }
  },

  startPresentation() {
    this.state.presenting = true;
    this.state.presenterBlackout = false;
    this._presentBuildStep = 0;
    this._presentStartMs = Date.now();
    this._updatePresenterTimer();
    if (this._presentTimerId) clearInterval(this._presentTimerId);
    this._presentTimerId = setInterval(() => this._updatePresenterTimer(), 1000);
    this.togglePresenterBlackout(false);
    this.togglePresenterPen(false);
    this.togglePresenterNotes(this.state.presenterNotesOpen);
    this.presenterOverlay?.classList.add("active");
    this.renderPresenterSlide();
  },

  stopPresentation() {
    this.state.presenting = false;
    this.state.laserActive = false;
    this.state.presenterBlackout = false;
    this.togglePresenterPen(false);
    if (this._presentTimerId) {
      clearInterval(this._presentTimerId);
      this._presentTimerId = null;
    }
    this.togglePresenterBlackout(false);
    const pop = document.getElementById("ppt-presenter-notes-pop");
    if (pop) pop.style.display = "none";
    if (this.laserDot) this.laserDot.style.display = "none";
    this.presenterOverlay?.classList.remove("active");
  },

  toggleLaser() {
    this.state.laserActive = !this.state.laserActive;
    if (this.laserDot) this.laserDot.style.display = this.state.laserActive ? "block" : "none";
    document.getElementById("ppt-present-laser")?.classList.toggle("active", this.state.laserActive);
  },

  stepPresentation(delta) {
    const slide = this.currentSlide();
    const maxBuild = Math.max(0, ...(slide?.elements || []).map(e => Number(e.animStep) || 0));
    if (delta > 0 && this._presentBuildStep < maxBuild) {
      this._presentBuildStep++;
      this._applyPresenterBuildVisibility();
      return;
    }
    if (delta < 0 && this._presentBuildStep > 0) {
      this._presentBuildStep--;
      this._applyPresenterBuildVisibility();
      return;
    }
    const nextIdx = Math.max(0, Math.min(this.state.slides.length - 1, this.state.activeSlideIdx + delta));
    if (nextIdx !== this.state.activeSlideIdx) {
      this.state.activeSlideIdx = nextIdx;
      const targetSlide = this.currentSlide();
      const targetMax = Math.max(0, ...(targetSlide?.elements || []).map(e => Number(e.animStep) || 0));
      this._presentBuildStep = delta < 0 ? targetMax : 0;
      this.clearPresenterPen();
      this.renderPresenterSlide();
      this.renderAll();
    }
  },

  _applyPresenterBuildVisibility() {
    if (!this.presenterStage) return;
    this.presenterStage.querySelectorAll("[data-build-step]").forEach(node => {
      const step = Number(node.getAttribute("data-build-step")) || 0;
      const visible = step <= this._presentBuildStep;
      node.classList.toggle("ppt-build-hidden", !visible);
      node.classList.toggle("ppt-build-revealed", visible && step > 0);
    });
  },

  renderPresenterSlide() {
    const slide = this.currentSlide();
    if (!slide || !this.presenterStage) return;
    const { w: sW, h: sH } = this.getSlideSize(slide);
    const scale = Math.min((window.innerWidth - 60) / sW, (window.innerHeight - 100) / sH);
    const elsHtml = (slide.elements || []).map(el => {
      const step = Number(el.animStep) || 0;
      const hiddenCls = step > this._presentBuildStep ? "ppt-build-hidden" : "";
      const animCls = step > 0 ? `ppt-build-${el.animType || "fade"}` : "";
      return `<div class="ppt-present-el ${animCls} ${hiddenCls}" data-build-step="${step}" style="position:absolute;left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;${this.buildElTransformCss(el)}">${this.renderElementInnerHtml(el, false)}</div>`;
    }).join("");
    const transCls = this.state.transition && this.state.transition !== "none" ? `ppt-trans-${this.state.transition}` : "";
    this.presenterStage.innerHTML = `<div class="ppt-present-canvas ${transCls}" style="--present-scale:${scale.toFixed(3)};width:${sW}px;height:${sH}px;position:relative;background:${slide.bg};border-radius:8px;overflow:hidden;transform:scale(${scale.toFixed(3)});transform-origin:center center;box-shadow:0 30px 90px rgba(0,0,0,0.8);">${this.renderMasterOverlayHtml(slide, this.state.activeSlideIdx)}${elsHtml}</div>`;
    const counter = document.getElementById("ppt-present-counter");
    if (counter) counter.textContent = `${this.state.activeSlideIdx + 1} / ${this.state.slides.length}`;
    this._syncPresenterNotesContent();
  },

  exportCurrentSlidePng() {
    const slide = this.currentSlide();
    if (!slide) return;
    const { w: sW, h: sH } = this.getSlideSize(slide);
    const scale = 2;
    const cvs = document.createElement("canvas");
    cvs.width = sW * scale;
    cvs.height = sH * scale;
    const ctx = cvs.getContext("2d");
    const inlineSafeHtml = (html) => String(html || "")
      .replace(/var\(--font-mono\)/g, "'JetBrains Mono',ui-monospace,monospace")
      .replace(/<svg(?!\s[^>]*xmlns=)/g, '<svg xmlns="http://www.w3.org/2000/svg"')
      .replace(/<br>/gi, "<br/>")
      .replace(/<img([^>]*?)(?<!\/)>/gi, "<img$1/>")
      .replace(/<col([^>]*?)(?<!\/)>/gi, "<col$1/>");
    const slideMarkup = `
      <div xmlns="http://www.w3.org/1999/xhtml" style="width:${sW}px;height:${sH}px;position:relative;background:${slide.bg || "#151412"};box-sizing:border-box;font-family:-apple-system,BlinkMacSystemFont,'Microsoft YaHei','PingFang SC',sans-serif;overflow:hidden;">
        <style>
          * { box-sizing: border-box; }
          .ppt-mini-table, .ppt-office-table { width: 100%; border-collapse: collapse; font-size: 13px; }
          .ppt-mini-table th, .ppt-mini-table td, .ppt-office-table th, .ppt-office-table td { border: 1px solid rgba(148,163,184,0.45); padding: 6px 8px; text-align: left; }
        </style>
        ${inlineSafeHtml(this.renderMasterOverlayHtml(slide, this.state.activeSlideIdx))}
        ${(slide.elements || []).map(el => `<div style="position:absolute;left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;${this.buildElTransformCss(el)}">${inlineSafeHtml(this.renderElementInnerHtml(el, false))}</div>`).join("")}
      </div>
    `;
    const svgXml = `<svg xmlns="http://www.w3.org/2000/svg" width="${sW}" height="${sH}"><foreignObject width="100%" height="100%">${slideMarkup}</foreignObject></svg>`;
    const fname = `${this.state.title || "slide"}-P${this.state.activeSlideIdx + 1}.png`;
    const img = new Image();
    img.onload = () => {
      try {
        ctx.scale(scale, scale);
        ctx.drawImage(img, 0, 0, sW, sH);
        cvs.toBlob((blob) => {
          if (blob) {
            triggerDownload(fname, blob, "image/png");
            showToast(`已导出当前页 2× 高清图 (${fname})`);
          } else {
            this._fallbackRasterPng(slide, sW, sH, fname);
          }
        }, "image/png");
      } catch (_) {
        this._fallbackRasterPng(slide, sW, sH, fname);
      }
    };
    img.onerror = () => this._fallbackRasterPng(slide, sW, sH, fname);
    img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgXml)}`;
  },

  _fallbackRasterPng(slide, sW, sH, fname) {
    const cvs = document.createElement("canvas");
    cvs.width = sW * 2;
    cvs.height = sH * 2;
    const ctx = cvs.getContext("2d");
    ctx.scale(2, 2);
    const fontStack = '"Microsoft YaHei", "PingFang SC", sans-serif';
    ctx.fillStyle = slide.bgColor || (slide.bg && !String(slide.bg).includes("gradient") ? slide.bg : "#151412");
    ctx.fillRect(0, 0, sW, sH);

    const drawWrapped = (text, x, y, maxW, lineH, maxLines = 8) => {
      let curY = y;
      let drawn = 0;
      for (const para of String(text || "").split("\n")) {
        let line = "";
        for (const ch of para) {
          if (ctx.measureText(line + ch).width > maxW && line) {
            ctx.fillText(line, x, curY);
            curY += lineH;
            drawn++;
            line = ch;
            if (drawn >= maxLines) return curY;
          } else {
            line += ch;
          }
        }
        if (line && drawn < maxLines) {
          ctx.fillText(line, x, curY);
          curY += lineH;
          drawn++;
        }
      }
      return curY;
    };

    for (const el of (slide.elements || [])) {
      ctx.save();
      if (el.bg && el.bg !== "transparent" && !String(el.bg).includes("gradient")) {
        ctx.fillStyle = el.bg;
        ctx.beginPath();
        if (ctx.roundRect) ctx.roundRect(el.x, el.y, el.w, el.h, el.type === "badge" ? 20 : 8);
        else ctx.rect(el.x, el.y, el.w, el.h);
        ctx.fill();
      }
      if (el.type === "card") {
        ctx.fillStyle = el.accent || "#d4a86a";
        ctx.fillRect(el.x, el.y, el.w, 3);
        ctx.fillStyle = el.color || "#f5f1e8";
        ctx.font = `700 18px ${fontStack}`;
        ctx.fillText(String(el.title || ""), el.x + 20, el.y + 38);
        ctx.font = `400 13.5px ${fontStack}`;
        drawWrapped(el.text || "", el.x + 20, el.y + 66, Math.max(40, el.w - 40), 21, 10);
      } else if (el.type === "metric") {
        ctx.fillStyle = el.color || "#d4a86a";
        ctx.font = `800 44px ${fontStack}`;
        ctx.fillText(String(el.value || ""), el.x + 20, el.y + Math.round(el.h * 0.52));
        ctx.fillStyle = el.subColor || "#a8a29e";
        ctx.font = `500 13.5px ${fontStack}`;
        ctx.fillText(String(el.label || ""), el.x + 20, el.y + Math.round(el.h * 0.74));
      } else if (el.type === "chart") {
        ctx.fillStyle = el.fg || "#f5f1e8";
        ctx.font = `700 14px ${fontStack}`;
        ctx.fillText(String(el.chartTitle || "数据图表"), el.x + 16, el.y + 28);
        const vals = el.values || [30, 50, 80];
        const labels = el.labels || ["A", "B", "C"];
        const maxV = Math.max(...vals, 1);
        const plotW = Math.max(80, el.w - 36);
        const plotH = Math.max(60, el.h - 68);
        const step = plotW / Math.max(1, vals.length);
        const bw = Math.min(38, Math.max(10, step - 12));
        vals.forEach((v, idx) => {
          const bh = Math.max(4, (v / maxV) * (plotH - 22));
          const bx = el.x + 18 + idx * step + (step - bw) / 2;
          const by = el.y + 44 + (plotH - bh);
          ctx.fillStyle = el.accent || "#d4a86a";
          ctx.fillRect(bx, by, bw, bh);
          ctx.fillStyle = el.fg || "#f5f1e8";
          ctx.font = `600 10.5px ${fontStack}`;
          ctx.fillText(String(v), bx + 2, by - 4);
          ctx.fillText(String(labels[idx] || "").slice(0, 6), bx, el.y + 44 + plotH + 14);
        });
      } else if (el.type === "table") {
        const rows = Array.isArray(el.richRows) && el.richRows.length > 0
          ? el.richRows.map(rr => (rr.cells || []).map(c => c.text || ""))
          : (el.rows || []);
        const rCnt = Math.max(1, rows.length);
        const cCnt = Math.max(1, rows[0]?.length || 1);
        const cw = el.w / cCnt;
        const rh = el.h / rCnt;
        rows.forEach((row, ri) => {
          row.forEach((cellTxt, ci) => {
            const cx = el.x + ci * cw, cy = el.y + ri * rh;
            ctx.strokeStyle = "rgba(148,163,184,0.45)";
            ctx.strokeRect(cx, cy, cw, rh);
            ctx.fillStyle = el.color || "#f5f1e8";
            ctx.font = `${ri === 0 ? 700 : 400} 12.5px ${fontStack}`;
            ctx.fillText(String(cellTxt ?? "").slice(0, 18), cx + 6, cy + Math.min(rh - 6, 20));
          });
        });
      } else {
        const txt = el.text || el.title || el.code || "";
        if (txt) {
          ctx.fillStyle = el.color || el.fg || "#f5f1e8";
          const fs = el.fontSize || 20;
          ctx.font = `${el.fontWeight || 600} ${fs}px ${fontStack}`;
          drawWrapped(txt, el.x + 8, el.y + fs + 4, Math.max(40, el.w - 16), Math.round(fs * 1.32), 12);
        }
      }
      ctx.restore();
    }
    cvs.toBlob((blob) => {
      if (blob) {
        triggerDownload(fname, blob, "image/png");
        showToast(`已导出当前页高清图 (${fname})`);
      }
    }, "image/png");
  },

  loadTemplatePayload(payload) {
    this.undoStack = [];
    this.redoStack = [];
    this.closeFindBar?.();
    this.closePptContextMenu();
    this.state.isLegacyCfb = false;
    this.state.macroEnabled = false;
    this.state.title = payload.title || "未命名演示";
    this.state.themeKey = payload.themeKey || "obsidianGold";
    this.state.transition = payload.transition || "fade";
    this.state.activeSlideIdx = 0;
    this.state.selectedElId = null;
    this.state.selectedIds = [];
    this.state.slides = JSON.parse(JSON.stringify(payload.slides || []));
    const sel = document.getElementById("ppt-theme-select");
    if (sel && STAGE_THEMES[this.state.themeKey]) sel.value = this.state.themeKey;
    const transSel = document.getElementById("ppt-transition-select");
    if (transSel) transSel.value = this.state.transition;
    this.renderAll();
  },

  _buildPptxBytes() {
    return exportPptx(this.state.slides, {
      master: this.state.master,
      transition: this.state.transition
    });
  },

  async exportAsPptx() {
    await normalizeOoxmlImagesInSlides(this.state.slides);
    triggerDownload(`${this.state.title}.pptx`, this._buildPptxBytes(), "application/vnd.openxmlformats-officedocument.presentationml.presentation");
    showToast(`已导出标准演示文稿 (${this.state.title}.pptx)`);
  },

  exportAsMarkdownSlides() {
    triggerDownload(`${this.state.title}.slides.md`, deckToMarkdownSlides(this.state.slides), "text/markdown;charset=utf-8");
    showToast(`已导出 Markdown 幻灯片源码 (${this.state.title}.slides.md)`);
  },

  buildPdfSlidePages() {
    return this.state.slides.map((s, idx) => {
      const lines = [];
      for (const e of (s.elements || [])) {
        if (e.type === "table") {
          const rows = Array.isArray(e.richRows) && e.richRows.length > 0
            ? e.richRows.map(rr => (rr.cells || []).map(c => c.text || ""))
            : (e.rows || []);
          for (const row of rows) {
            if (!Array.isArray(row)) continue;
            const rowTxt = row.map(c => (c && typeof c === "object") ? String(c.text ?? "") : String(c ?? "")).join("  |  ").trim();
            if (rowTxt) lines.push(rowTxt);
          }
        } else if (e.type === "chart") {
          const pairs = Array.isArray(e.labels) && Array.isArray(e.values)
            ? e.labels.map((lb, ci) => `${lb}: ${e.values[ci] ?? ""}`)
            : (e.data || []).map(d => `${d.label || ""}: ${d.value ?? ""}`);
          const summary = pairs.join("，");
          lines.push(`${e.chartTitle || "数据图表"}${summary ? ` — ${summary}` : ""}`);
        } else if (e.text) {
          lines.push(e.text);
        } else if (e.title) {
          lines.push(e.title);
        } else if (e.value) {
          lines.push(`${e.value} - ${e.label || ""}`);
        }
      }
      if (s.notes && String(s.notes).trim()) {
        lines.push(`【演讲者备注】${String(s.notes).trim()}`);
      }
      return {
        title: `Slide ${idx + 1}`,
        textLines: lines.filter(Boolean)
      };
    });
  },

  exportAsPdf() {
    const pages = this.buildPdfSlidePages();
    triggerDownload(`${this.state.title}.pdf`, buildPdfBinary(buildRasterizedTextPages(pages, { landscape: true }), this.state.title), "application/pdf");
    showToast(`已导出多页讲义 PDF (${this.state.title}.pdf)`);
  },

  exportStandaloneHtmlDeck() {
    const slidesHtml = this.state.slides.map((s, idx) => {
      const { w: sW, h: sH } = this.getSlideSize(s);
      return `
      <section style="width:${sW}px;height:${sH}px;margin:32px auto;position:relative;background:${s.bg};border-radius:10px;overflow:hidden;box-shadow:0 16px 48px rgba(0,0,0,0.22);font-family:'Calibri','Microsoft YaHei','DengXian','PingFang SC',sans-serif;">
        ${this.renderMasterOverlayHtml(s, idx)}
        ${(s.elements || []).map(el => `<div style="position:absolute;left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;${this.buildElTransformCss(el)}">${this.renderElementInnerHtml(el, false)}</div>`).join("")}
      </section>`;
    }).join("\n");
    const doc = `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"/><title>${escapeXml(this.state.title)}</title></head><body style="background:#1c1b19;margin:0;padding:24px;">${slidesHtml}</body></html>`;
    triggerDownload(`${this.state.title}.deck.html`, doc, "text/html;charset=utf-8");
    showToast(`已导出免软件独立网页演示包 (${this.state.title}.deck.html)`);
  },

  async saveDocument({ format = "pptx", baseName = "", directPath = "", saveAs = false } = {}) {
    const title = (baseName || this.state.title || "未命名演示").trim();
    if (baseName) this.state.title = title;
    const opts = { directPath, saveAs };
    if (format === "slides-md" || format === "md") {
      return saveFileSmart(`${title}.slides.md`, deckToMarkdownSlides(this.state.slides), "text/markdown;charset=utf-8", opts);
    }
    if (format === "html") {
      const slidesHtml = this.state.slides.map((s, idx) => {
        const { w: sW, h: sH } = this.getSlideSize(s);
        return `
        <section style="width:${sW}px;height:${sH}px;margin:32px auto;position:relative;background:${s.bg};border-radius:10px;overflow:hidden;box-shadow:0 16px 48px rgba(0,0,0,0.22);font-family:'Calibri','Microsoft YaHei','DengXian','PingFang SC',sans-serif;">
          ${this.renderMasterOverlayHtml(s, idx)}
          ${(s.elements || []).map(el => `<div style="position:absolute;left:${el.x}px;top:${el.y}px;width:${el.w}px;height:${el.h}px;${this.buildElTransformCss(el)}">${this.renderElementInnerHtml(el, false)}</div>`).join("")}
        </section>`;
      }).join("\n");
      const doc = `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"/><title>${escapeXml(title)}</title></head><body style="background:#1c1b19;margin:0;padding:24px;">${slidesHtml}</body></html>`;
      return saveFileSmart(`${title}.deck.html`, doc, "text/html;charset=utf-8", opts);
    }
    if (format === "pdf") {
      const pages = this.buildPdfSlidePages();
      return saveFileSmart(`${title}.pdf`, buildPdfBinary(buildRasterizedTextPages(pages, { landscape: true }), title), "application/pdf", opts);
    }
    await normalizeOoxmlImagesInSlides(this.state.slides);
    return saveFileSmart(`${title}.pptx`, this._buildPptxBytes(), "application/vnd.openxmlformats-officedocument.presentationml.presentation", opts);
  },

  async importFile(file, detected = null) {
    const name = file.name.toLowerCase();
    const kind = detected?.kind || "";
    this.undoStack = [];
    this.redoStack = [];
    this.closeFindBar?.();
    this.closePptContextMenu();
    this.state.isLegacyCfb = !!(detected?.isLegacyCfb || kind === "legacy-ppt" || name.endsWith(".ppt"));
    this.state.macroEnabled = !!(detected?.macroEnabled || name.endsWith(".pptm"));

    if (detected?.isLegacyCfb || kind === "legacy-ppt" || name.endsWith(".ppt")) {
      const lines = Array.isArray(detected?.recoveredLines)
        ? detected.recoveredLines
        : extractLegacyCfbParagraphs(new Uint8Array(detected?.buffer ?? await file.arrayBuffer()));
      const t = this.currentTheme();
      const chunks = [];
      for (let i = 0; i < Math.max(1, lines.length); i += 5) {
        chunks.push(lines.slice(i, i + 5));
      }
      this.state.slides = chunks.map((grp, sIdx) => ({
        id: `legacy_ppt_${Date.now()}_${sIdx}`,
        bg: t.bg,
        notes: sIdx === 0 ? "兼容提取自 PowerPoint 97-2003 (.ppt)，保存时将另存为标准 .pptx" : "",
        elements: [
          {
            id: `lp_h_${sIdx}`,
            type: "heading",
            x: 72, y: 58, w: 816, h: 52,
            text: grp[0] || `${file.name.replace(/\.[^.]+$/, "")}（第 ${sIdx + 1} 页）`,
            color: t.fg, fontSize: 28, fontWeight: 700
          },
          ...(grp.length > 1 ? [{
            id: `lp_b_${sIdx}`,
            type: "text",
            x: 72, y: 142, w: 816, h: 320,
            text: grp.slice(1).map(l => `• ${l}`).join("\n"),
            color: t.sub, fontSize: 18
          }] : [])
        ]
      }));
      this.state.isLegacyCfb = true;
    } else if (kind === "pptx" || name.endsWith(".pptx") || name.endsWith(".pptm")) {
      const imported = await importPptxBuffer(detected?.buffer ?? await file.arrayBuffer());
      this.state.slides = imported;
      const firstTrans = imported.find(s => s?.transition)?.transition;
      if (firstTrans) {
        const mappedTrans = firstTrans === "push" ? "slide" : firstTrans;
        if (["none", "fade", "slide", "zoom"].includes(mappedTrans)) {
          this.state.transition = mappedTrans;
          const transSel = document.getElementById("ppt-transition-select");
          if (transSel) transSel.value = mappedTrans;
        }
      }
    } else if (kind === "odp" || name.endsWith(".odp")) {
      this.state.slides = await importOdpBuffer(detected?.buffer ?? await file.arrayBuffer());
    } else if (kind === "slides-md" || name.endsWith(".md") || name.endsWith(".markdown")) {
      const slides = markdownSlidesToDeck(detected?.text ?? await file.text());
      if (slides.length) this.state.slides = slides;
    } else if (kind === "ppt-json" || name.endsWith(".json")) {
      const parsed = detected?.parsed ?? JSON.parse(detected?.text ?? await file.text());
      if (Array.isArray(parsed.slides)) this.state.slides = parsed.slides;
    }
    this.state.activeSlideIdx = 0;
    this.state.selectedElId = null;
    this.state.selectedIds = [];
    this.state.title = file.name.replace(/\.[^.]+$/, "") || "导入演示文稿";
    this.renderAll();
    showToast(this.state.isLegacyCfb
      ? `已兼容提取旧版演示文稿 (${file.name})，保存时将另存为 .pptx`
      : `已自适应识别并载入${detected?.label ? `（${detected.label}）` : "演示文稿"}：${file.name}`);
  },

  getSerializableState() {
    const copy = JSON.parse(JSON.stringify(this.state));
    copy.presenting = false;
    copy.laserActive = false;
    copy.penActive = false;
    copy.selectedElId = null;
    copy.selectedIds = [];
    return copy;
  },

  captureTabState() {
    return {
      state: JSON.parse(JSON.stringify(this.state)),
      undoStack: [...(this.undoStack || [])],
      redoStack: [...(this.redoStack || [])],
      userZoom: this.userZoom || 1
    };
  },

  restoreTabState(snap) {
    if (!snap || !snap.state) return;
    this.closeFindBar?.();
    this.closePptContextMenu();
    if (this.state.presenting) this.stopPresentation();
    this.state = JSON.parse(JSON.stringify(snap.state));
    this.state.presenting = false;
    this.undoStack = [...(snap.undoStack || [])];
    this.redoStack = [...(snap.redoStack || [])];
    this.userZoom = snap.userZoom || 1;
    const sel = document.getElementById("ppt-theme-select");
    if (sel && STAGE_THEMES[this.state.themeKey]) sel.value = this.state.themeKey;
    const transSel = document.getElementById("ppt-transition-select");
    if (transSel) transSel.value = this.state.transition || "fade";
    this.renderAll();
    this.fitArtboardToViewport();
  },

  notifyChanged() {
    if (this.onChangeCallback) this.onChangeCallback();
  }
};
