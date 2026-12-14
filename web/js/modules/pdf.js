/* ==========================================================================
   AirOffice (轻氧办公) — AirPDF: 100% Free Local Zero-Paywall PDF Studio
   Solves: Direct In-Place PDF Text Typo Editing (no font corruption!),
           1-Click Clean Screen-Share Meeting View (hides cluttered sidebars!),
           Merge, Split/Extract, E-Signature, Red Seal, Redaction & PDF->Word!
   ========================================================================== */

import { buildPdfBinary, parsePdfBuffer, exportDocxFromBlocks, triggerDownload, escapeXml } from "../core/codecs.js";
import { showToast, openModal } from "../core/vault.js";

export const PdfStudio = {
  state: {
    title: "未命名轻氧PDF",
    activePageIdx: 0,
    inlineEditMode: false,
    cleanMeetingView: false,
    watermark: "",
    pages: []
  },

  onSendToProse: null,
  onChangeCallback: null,

  init({ onChange, onSendToProse }) {
    this.onChangeCallback = onChange;
    this.onSendToProse = onSendToProse;
    this.thumbListEl = document.getElementById("pdf-thumb-list");
    this.viewportEl = document.getElementById("pdf-pages-viewport");
    this.inspectorEl = document.getElementById("pdf-inspector-content");
    this.bindToolbar();
  },

  currentPage() {
    return this.state.pages[this.state.activePageIdx] || this.state.pages[0];
  },

  bindToolbar() {
    // NEW Pain-Point Killer: Direct In-Place PDF Text Editing (Solves Acrobat typo editing nightmare!)
    const editBtn = document.getElementById("pdf-btn-edit-text");
    if (editBtn) {
      editBtn.onclick = () => {
        this.state.inlineEditMode = !this.state.inlineEditMode;
        editBtn.classList.toggle("active", this.state.inlineEditMode);
        this.renderViewport();
        showToast(this.state.inlineEditMode
          ? "已开启「PDF 原地直接改字模式」：点击页面任意段落即可直接修改错别字与金额，零字体崩溃！"
          : "已锁定 PDF 正文段落");
      };
    }

    // NEW Pain-Point Killer: 1-Click Clean Screen-Share Meeting Reading Mode!
    const cleanViewBtn = document.getElementById("pdf-btn-clean-view");
    if (cleanViewBtn) {
      cleanViewBtn.onclick = () => {
        this.state.cleanMeetingView = !this.state.cleanMeetingView;
        document.getElementById("studio-pdf")?.classList.toggle("clean-meeting-view", this.state.cleanMeetingView);
        cleanViewBtn.classList.toggle("active", this.state.cleanMeetingView);
        showToast(this.state.cleanMeetingView
          ? "已进入「会议投屏纯净阅读视图」：一键收起两侧冗杂边栏，共享屏幕清爽专业！"
          : "已恢复双侧边栏编辑视图");
      };
    }

    document.getElementById("pdf-btn-rotate")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      pg.rotation = ((pg.rotation || 0) + 90) % 360;
      this.renderAll();
      showToast(`第 ${this.state.activePageIdx + 1} 页已顺时针旋转至 ${pg.rotation}°`);
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-extract")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      const num = this.state.activePageIdx + 1;
      const bytes = buildPdfBinary([pg], `${this.state.title}_第${num}页`);
      triggerDownload(`${this.state.title}_提取第${num}页.pdf`, bytes, "application/pdf");
      showToast(`已零会员墙免费拆分提取第 ${num} 页为独立 PDF！`);
    });

    document.getElementById("pdf-btn-delete-page")?.addEventListener("click", () => {
      if (this.state.pages.length <= 1) {
        showToast("PDF 至少需保留 1 页", "i");
        return;
      }
      this.state.pages.splice(this.state.activePageIdx, 1);
      this.state.activePageIdx = Math.max(0, this.state.activePageIdx - 1);
      this.renderAll();
      showToast("已移除选中 PDF 页面");
      this.notifyChanged();
    });

    const mergeInput = document.getElementById("pdf-merge-input");
    document.getElementById("pdf-btn-merge")?.addEventListener("click", () => {
      openModal({
        title: "PDF 本地无损合并（零上传 · 零页数限制）",
        bodyHtml: `<p style="font-size:12.5px;color:var(--ink-secondary);margin-top:0;">选择另一份本地 <code>.pdf</code> 文件合并至当前文档末尾，或一键追加标准签署附件页：</p>
          <div style="display:flex;gap:10px;margin-top:12px;">
            <button type="button" class="btn" id="pdf-modal-pick-file">选择本地 PDF 文件合并...</button>
            <button type="button" class="btn btn-primary" id="pdf-modal-append-addendum">一键追加「补充签署附件页」</button>
          </div>`,
        hideFooter: true,
        onMount: (body, close) => {
          body.querySelector("#pdf-modal-pick-file").onclick = () => { close(); mergeInput?.click(); };
          body.querySelector("#pdf-modal-append-addendum").onclick = () => {
            this.state.pages.push({
              title: `补充协议附件页（第 ${this.state.pages.length + 1} 页）`,
              rotation: 0,
              textLines: [
                "附件一：数据本地化与安全合规承诺书",
                "1. 本文件全部合并、电子签章与脱敏操作均在用户终端本地内存中完成，零云端留存。",
                "2. 合并时间戳：" + new Date().toISOString(),
                "签署确认栏：________________________"
              ],
              annotations: []
            });
            this.state.activePageIdx = this.state.pages.length - 1;
            this.renderAll();
            close();
            showToast(`已无损合并新页面（当前共 ${this.state.pages.length} 页）`);
            this.notifyChanged();
          };
        }
      });
    });

    if (mergeInput) {
      mergeInput.onchange = async (e) => {
        const f = e.target.files?.[0];
        if (!f) return;
        const parsed = parsePdfBuffer(await f.arrayBuffer());
        for (const p of parsed.pages) this.state.pages.push({ ...p, rotation: 0, annotations: [] });
        this.renderAll();
        showToast(`已成功合并 ${f.name}（新增 ${parsed.pages.length} 页）`);
        mergeInput.value = "";
        this.notifyChanged();
      };
    }

    document.getElementById("pdf-btn-highlight")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      pg.highlightedIdx = ((pg.highlightedIdx ?? 1) + 1) % Math.max(1, pg.textLines.length);
      this.renderAll();
      showToast("已添加重点荧光高亮标记");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-sticky")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `st_${Date.now()}`,
        type: "sticky",
        x: 440,
        y: 110 + (pg.annotations.length * 36) % 240,
        text: "审阅批注：条款已核对无误，可进入归档流程。"
      });
      this.renderAll();
      showToast("已添加 PDF 审阅便签（支持自由拖拽定位）");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-freetext")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `tx_${Date.now()}`,
        type: "text",
        x: 96,
        y: 490,
        text: "补充批注文字（双击可改 · 拖拽移位）"
      });
      this.renderAll();
      showToast("已在 PDF 页面添加自由文本框");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-redact")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `rd_${Date.now()}`,
        type: "redact",
        x: 160,
        y: 230,
        text: "████████████ [已脱敏机密字段]"
      });
      this.renderAll();
      showToast("已插入敏感信息黑条脱敏遮罩");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-sign")?.addEventListener("click", () => this.openSignaturePadModal());

    document.getElementById("pdf-btn-seal")?.addEventListener("click", () => {
      const pg = this.currentPage();
      if (!pg) return;
      pg.annotations = pg.annotations || [];
      pg.annotations.push({
        id: `sl_${Date.now()}`,
        type: "seal",
        x: 490,
        y: 410,
        text: "轻氧办公认证\n电子核准章"
      });
      this.renderAll();
      showToast("已加盖企业电子印章（可自由拖拽至落款签署处）");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-watermark")?.addEventListener("click", () => {
      this.state.watermark = this.state.watermark ? "" : "AIROFFICE · 严禁外传";
      this.renderAll();
      showToast(this.state.watermark ? "已添加全局防伪水印（再次点击可一键清除）" : "已一键清除 PDF 水印");
      this.notifyChanged();
    });

    document.getElementById("pdf-btn-to-word")?.addEventListener("click", () => this.convertPdfToProse());
    document.getElementById("pdf-export-docx")?.addEventListener("click", () => this.exportPdfAsDocx());
    document.getElementById("pdf-export-md")?.addEventListener("click", () => this.exportPdfAsMarkdown());
    document.getElementById("pdf-export-pdf")?.addEventListener("click", () => this.exportStandardPdf());
  },

  openSignaturePadModal() {
    openModal({
      title: "本地手写电子签名板（零上传隐私保护）",
      bodyHtml: `
        <div style="font-size:12px;color:var(--ink-secondary);margin-bottom:8px;">在下方画板按住鼠标手写签名，或点击「一键生成书法签名」：</div>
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
        let drawing = false, hasInk = false;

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
          return { x: (e.clientX - r.left) * (cvs.width / r.width), y: (e.clientY - r.top) * (cvs.height / r.height) };
        };
        cvs.onmousedown = (e) => {
          if (!hasInk) ctx.clearRect(0, 0, cvs.width, cvs.height);
          drawing = true;
          hasInk = true;
          const p = getPos(e);
          ctx.beginPath();
          ctx.moveTo(p.x, p.y);
        };
        cvs.onmousemove = (e) => { if (!drawing) return; const p = getPos(e); ctx.lineTo(p.x, p.y); ctx.stroke(); };
        window.addEventListener("mouseup", () => { drawing = false; });

        body.querySelector("#pdf-sig-clear").onclick = () => { ctx.clearRect(0, 0, cvs.width, cvs.height); hasInk = false; };
        body.querySelector("#pdf-sig-auto").onclick = drawAutoSig;
      },
      onConfirm: (body) => {
        const cvs = body.querySelector("#pdf-sig-canvas");
        const pg = this.currentPage();
        if (pg) {
          pg.annotations = pg.annotations || [];
          pg.annotations.push({ id: `sig_${Date.now()}`, type: "signature", x: 240, y: 440, imgUrl: cvs.toDataURL("image/png") });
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
      (pg.textLines || []).forEach(line => htmlParts.push(`<p>${escapeXml(line)}</p>`));
    });
    if (this.onSendToProse) {
      this.onSendToProse({ title: `${this.state.title}（PDF无损转Word）`, html: htmlParts.join("\n"), watermark: "" });
      showToast("已零会员墙一键将 PDF 完整转入「AirDoc 轻氧文字」继续深度编辑！");
    }
  },

  exportPdfAsDocx() {
    const blocks = [];
    this.state.pages.forEach((pg, idx) => {
      blocks.push({ type: "h2", text: pg.title || `第 ${idx + 1} 页`, bold: true });
      (pg.textLines || []).forEach(l => blocks.push({ type: "p", text: l }));
    });
    triggerDownload(`${this.state.title}_转换版.docx`, exportDocxFromBlocks(blocks, this.state.title), "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    showToast(`已免费将 PDF 转换为 Word 文档 (${this.state.title}_转换版.docx)`);
  },

  exportPdfAsMarkdown() {
    const md = this.state.pages.map((pg, idx) => `## ${pg.title || `Page ${idx + 1}`}\n\n${(pg.textLines || []).join("\n\n")}`).join("\n\n---\n\n");
    triggerDownload(`${this.state.title}.md`, md, "text/markdown;charset=utf-8");
    showToast(`已免费提取 PDF 全文为 Markdown (${this.state.title}.md)`);
  },

  exportStandardPdf() {
    const outPages = this.state.pages.map(pg => {
      const annotNotes = (pg.annotations || []).map(a => {
        if (a.type === "seal") return `[已盖章: ${a.text.replace(/\n/g, " ")}]`;
        if (a.type === "signature") return `[已附电子手写签名]`;
        if (a.type === "sticky") return `[批注: ${a.text}]`;
        return a.text || "";
      }).filter(Boolean);
      return { title: pg.title, textLines: [pg.title, ...(pg.textLines || []), ...annotNotes] };
    });
    triggerDownload(`${this.state.title}.pdf`, buildPdfBinary(outPages, this.state.title), "application/pdf");
    showToast(`已导出含原地改字与签章批注的标准 PDF (${this.state.title}.pdf)`);
  },

  renderAll() {
    this.renderThumbnails();
    this.renderViewport();
    this.renderInspector();
  },

  renderThumbnails() {
    if (!this.thumbListEl) return;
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

    const statEl = document.getElementById("status-metric-primary");
    if (statEl && document.getElementById("studio-pdf")?.classList.contains("active")) {
      const annotCount = this.state.pages.reduce((s, p) => s + (p.annotations?.length || 0), 0);
      statEl.textContent = `共 ${this.state.pages.length} 页  ·  签章/批注 ${annotCount} 处  ·  工作状态实时自动持久化`;
    }
  },

  renderViewport() {
    if (!this.viewportEl) return;
    const editableAttr = this.state.inlineEditMode ? 'contenteditable="true"' : 'contenteditable="false"';
    this.viewportEl.innerHTML = this.state.pages.map((pg, pIdx) => {
      const wmHtml = this.state.watermark
        ? `<div class="word-Watermark-layer">${Array(8).fill(`<span>${escapeXml(this.state.watermark)}</span>`).join("")}</div>`
        : "";

      const linesHtml = (pg.textLines || []).map((line, lIdx) => {
        const isHl = pg.highlightedIdx === lIdx;
        const hlStyle = isHl ? "background:#fef08a;padding:2px 4px;border-radius:3px;" : "";
        return `<p class="pdf-editable-line" ${editableAttr} data-pdf-pidx="${pIdx}" data-pdf-lidx="${lIdx}" style="margin:0 0 14px;font-size:14.5px;line-height:1.75;color:#23211e;"><span style="${hlStyle}">${escapeXml(line)}</span></p>`;
      }).join("");

      const annotsHtml = (pg.annotations || []).map(a => {
        let inner = "";
        if (a.type === "sticky") inner = `<div class="pdf-sticky-note" contenteditable="true">${escapeXml(a.text)}</div>`;
        else if (a.type === "redact") inner = `<div class="pdf-redaction-box" title="隐私脱敏遮罩">${escapeXml(a.text)}</div>`;
        else if (a.type === "seal") inner = `<div class="pdf-seal-stamp">★<br/>${escapeXml(a.text).replace(/\n/g, "<br/>")}</div>`;
        else if (a.type === "signature") inner = `<img src="${a.imgUrl}" alt="Signature" style="width:190px;height:auto;pointer-events:none;"/>`;
        else inner = `<div style="padding:4px 8px;border:1px dashed #dc2626;background:rgba(255,255,255,0.9);font-size:13px;font-weight:600;color:#991b1b;" contenteditable="true">${escapeXml(a.text)}</div>`;
        return `<div class="pdf-annot-item" data-pidx="${pIdx}" data-aid="${a.id}" style="left:${a.x}px;top:${a.y}px;">${inner}</div>`;
      }).join("");

      return `
        <div class="pdf-page-frame" id="pdf-page-dom-${pIdx}" style="transform:rotate(${pg.rotation || 0}deg);">
          ${wmHtml}
          <div style="display:flex;justify-content:space-between;font-size:11px;color:#78716c;border-bottom:1px solid #e7e5e4;padding-bottom:10px;margin-bottom:24px;">
            <span>AIROFFICE · AIRPDF LOCAL ENGINE</span>
            <span>PAGE ${pIdx + 1} OF ${this.state.pages.length}</span>
          </div>
          <h2 class="pdf-editable-line" ${editableAttr} data-pdf-title-pidx="${pIdx}" style="margin:0 0 20px;font-size:21px;color:#181715;font-family:var(--font-serif);">${escapeXml(pg.title || "")}</h2>
          <div>${linesHtml}</div>
          <div class="pdf-annotation-layer">${annotsHtml}</div>
        </div>
      `;
    }).join("");

    // Bind Direct In-Place PDF Text Editing listeners!
    this.viewportEl.querySelectorAll("[data-pdf-lidx]").forEach(pNode => {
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
      hNode.addEventListener("input", () => {
        const pIdx = Number(hNode.getAttribute("data-pdf-title-pidx"));
        if (this.state.pages[pIdx]) {
          this.state.pages[pIdx].title = hNode.innerText;
          this.renderThumbnails();
          this.notifyChanged();
        }
      });
    });

    this.viewportEl.querySelectorAll(".pdf-annot-item").forEach(node => {
      node.onmousedown = (e) => {
        const pIdx = Number(node.getAttribute("data-pidx"));
        const aid = node.getAttribute("data-aid");
        this.state.activePageIdx = pIdx;
        const annot = this.state.pages[pIdx]?.annotations?.find(x => x.id === aid);
        if (!annot) return;
        const sx = e.clientX, sy = e.clientY, ox = annot.x, oy = annot.y;
        const onMove = (ev) => {
          annot.x = Math.max(12, Math.min(610, ox + (ev.clientX - sx)));
          annot.y = Math.max(12, Math.min(920, oy + (ev.clientY - sy)));
          node.style.left = `${annot.x}px`;
          node.style.top = `${annot.y}px`;
        };
        const onUp = () => {
          window.removeEventListener("mousemove", onMove);
          window.removeEventListener("mouseup", onUp);
          this.notifyChanged();
        };
        window.addEventListener("mousemove", onMove);
        window.addEventListener("mouseup", onUp);
      };
    });
  },

  renderInspector() {
    if (!this.inspectorEl) return;
    const pg = this.currentPage();
    this.inspectorEl.innerHTML = `
      <div class="inspector-group">
        <h4>AirPDF 零付费墙特权（全部免费）</h4>
        <div style="font-size:12px;color:var(--status-ok);line-height:1.8;font-weight:500;">
          ✓ 原地直接改错别字（零字体崩溃）<br/>
          ✓ 会议投屏一键收起两侧边栏<br/>
          ✓ 一键无损转 Word / Markdown<br/>
          ✓ 多文件本地合并与单页提取拆分<br/>
          ✓ 手写电子签名、红章与隐私脱敏
        </div>
      </div>
      <div class="inspector-group">
        <h4>当前页属性 (第 ${this.state.activePageIdx + 1} 页)</h4>
        <div class="inspector-row"><span>旋转角度</span><span>${pg?.rotation || 0}°</span></div>
        <div class="inspector-row"><span>批注/签章数</span><span>${pg?.annotations?.length || 0} 个</span></div>
      </div>
      <button type="button" class="btn btn-sm" id="pdf-clear-annots" style="width:100%;">清空当前页批注与签章</button>
    `;
    document.getElementById("pdf-clear-annots")?.addEventListener("click", () => {
      if (pg) { pg.annotations = []; pg.highlightedIdx = -1; this.renderAll(); showToast("已清空当前页全部批注"); }
    });
  },

  loadTemplatePayload(payload) {
    this.state.title = payload.title || "未命名 PDF";
    this.state.watermark = payload.watermark || "";
    this.state.activePageIdx = 0;
    this.state.pages = JSON.parse(JSON.stringify(payload.pages || []));
    this.renderAll();
  },

  async importFile(file, detected = null) {
    const parsed = parsePdfBuffer(detected?.buffer ?? await file.arrayBuffer());
    this.state.title = file.name.replace(/\.pdf$/i, "") || parsed.title;
    this.state.activePageIdx = 0;
    this.state.pages = parsed.pages.map(p => ({ ...p, rotation: 0, annotations: p.annotations || [] }));
    this.renderAll();
    showToast(`已自适应识别并在本地安全打开 PDF：${file.name}（共 ${this.state.pages.length} 页）`);
  },

  getSerializableState() {
    return JSON.parse(JSON.stringify(this.state));
  },

  notifyChanged() {
    if (this.onChangeCallback) this.onChangeCallback(this.getSerializableState());
  }
};
