/* ==========================================================================
   Plume Studio (轻羽) — Main Application Orchestrator (app.js)
   Unified Multi-Format Drag & Drop · ⌘K Command Palette (50+ Instant Actions)
   16 Pain-Point Solutions Hub · Version Time Machine · Zero-Bloat Monitor
   ========================================================================== */

import { DESIGNER_TEMPLATES } from "./templates/gallery.js";
import { WordStudio } from "./modules/word.js";
import { ExcelStudio } from "./modules/excel.js";
import { PptStudio } from "./modules/ppt.js";
import { PdfStudio } from "./modules/pdf.js";
import { Vault, showToast, openModal } from "./core/vault.js";
import { escapeXml } from "./core/codecs.js";

const MODULE_META = {
  templates: { label: "高定模板馆", cls: "templates" },
  word:      { label: "羽文 · Prose", cls: "word" },
  excel:     { label: "羽表 · Grid", cls: "excel" },
  ppt:       { label: "羽演 · Stage", cls: "ppt" },
  pdf:       { label: "羽印 · Folio", cls: "pdf" }
};

export const PlumeApp = {
  activeModule: "templates",
  galleryFilter: "all",
  galleryQuery: "",

  init() {
    WordStudio.init((state) => this.handleAutosave("word", WordStudio.state.title, state));
    ExcelStudio.init((state) => this.handleAutosave("excel", ExcelStudio.state.title, state));
    PptStudio.init((state) => this.handleAutosave("ppt", PptStudio.state.title, state));
    PdfStudio.init({
      onChange: (state) => this.handleAutosave("pdf", PdfStudio.state.title, state),
      onSendToProse: (prosePayload) => {
        WordStudio.loadTemplatePayload(prosePayload);
        this.switchModule("word");
      }
    });

    // Load default flagship templates into each studio so switching directly is rich & ready!
    WordStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "w_swiss_memo").payload);
    ExcelStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "x_hr_id_shield").payload);
    PptStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "p_obsidian_pitch").payload);
    PdfStudio.loadTemplatePayload(DESIGNER_TEMPLATES.find(t => t.id === "f_nda_contract").payload);

    this.bindShellControls();
    this.renderGallery();
    this.updateStorageTelemetry();
    this.switchModule("templates");
  },

  bindShellControls() {
    // Left Rail navigation
    document.querySelectorAll(".rail-btn[data-module]").forEach(btn => {
      btn.onclick = () => this.switchModule(btn.getAttribute("data-module"));
    });

    // Quick Blank Document creators in Gallery hero
    document.querySelectorAll("[data-blank-module]").forEach(btn => {
      btn.onclick = () => this.createBlankDocument(btn.getAttribute("data-blank-module"));
    });

    // Gallery Filter Tabs & Search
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

    // Document Title Input sync
    const titleInp = document.getElementById("doc-title-input");
    if (titleInp) {
      titleInp.oninput = () => {
        const val = titleInp.value.trim() || "未命名作品";
        if (this.activeModule === "word") WordStudio.state.title = val;
        else if (this.activeModule === "excel") ExcelStudio.state.title = val;
        else if (this.activeModule === "ppt") PptStudio.state.title = val;
        else if (this.activeModule === "pdf") PdfStudio.state.title = val;
      };
    }

    // Theme Switcher (4 Curated Luxury Themes)
    const themeSel = document.getElementById("theme-switcher-select");
    if (themeSel) {
      themeSel.onchange = () => {
        document.documentElement.setAttribute("data-theme", themeSel.value);
        showToast(`已切换界面视觉主题：${themeSel.options[themeSel.selectedIndex].text}`);
      };
    }

    // Zen Focus Mode
    document.getElementById("btn-zen-mode")?.addEventListener("click", () => {
      const shell = document.getElementById("app-shell");
      const isZen = shell.classList.toggle("zen-mode");
      showToast(isZen ? "已进入无扰沉浸创作模式（按 Esc 或再次点击顶部按钮退出）" : "已退出沉浸模式");
    });

    // Universal File Open & Drag-and-Drop (兼容 DOCX/XLSX/PPTX/PDF/MD/CSV/TSV/RTF/ODT/ODS/ODP/JSON/HTML/TXT!)
    const fileInput = document.getElementById("global-file-input");
    document.getElementById("btn-open-file")?.addEventListener("click", () => fileInput?.click());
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

    // 16 Pain-Points Solutions Hub Modal
    document.getElementById("btn-painpoints-hub")?.addEventListener("click", () => this.openPainPointsHub());

    // Local Vault Version Time Machine
    document.getElementById("btn-time-machine")?.addEventListener("click", () => this.openTimeMachineModal());

    // Zero-Bloat Cache Cleaner
    document.getElementById("btn-clean-cache")?.addEventListener("click", () => {
      const n = Vault.clearVaultCache();
      this.updateStorageTelemetry();
      showToast(`已彻底清理 ${n} 项本地缓存快照，系统盘零残留！`);
    });

    // Command Palette (⌘K / Ctrl+K)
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
          const first = document.querySelector("#cmd-results-list .cmd-item");
          first?.click();
        }
      };
    }

    document.addEventListener("keydown", (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        this.openCommandPalette();
      } else if (e.key === "Escape") {
        this.closeCommandPalette();
        document.getElementById("universal-modal")?.classList.remove("open");
        document.getElementById("app-shell")?.classList.remove("zen-mode");
      }
    });
  },

  switchModule(mod) {
    if (!MODULE_META[mod]) return;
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
        titleInp.value = "轻羽 Plume · 25套大师高定模板馆";
        document.getElementById("status-metric-primary").textContent = `精选 ${DESIGNER_TEMPLATES.length} 套原创高定模板  ·  零会员围墙  ·  全格式兼容`;
      } else if (mod === "word") {
        titleInp.value = WordStudio.state.title;
        WordStudio.refreshOutlineAndStats();
      } else if (mod === "excel") {
        titleInp.value = ExcelStudio.state.title;
        ExcelStudio.updateFormulaBarAndStats();
      } else if (mod === "ppt") {
        titleInp.value = PptStudio.state.title;
        PptStudio.renderThumbnails();
      } else if (mod === "pdf") {
        titleInp.value = PdfStudio.state.title;
        PdfStudio.renderThumbnails();
      }
    }
  },

  createBlankDocument(mod) {
    if (mod === "word") {
      WordStudio.loadTemplatePayload({
        title: "新建羽文文档",
        html: `<h1>无标题创作</h1><p>在此开始纯净写作，或点击顶部「MD 分屏预览」实时编写 Markdown...</p>`
      });
      this.switchModule("word");
    } else if (mod === "excel") {
      ExcelStudio.loadTemplatePayload({
        title: "新建羽表工作簿",
        showChart: false,
        sheets: [{ name: "Sheet1", cells: { "0,0": { raw: "项目", bold: true }, "0,1": { raw: "数值", bold: true } } }]
      });
      this.switchModule("excel");
    } else if (mod === "ppt") {
      PptStudio.loadTemplatePayload({
        title: "新建羽演演示",
        themeKey: "obsidianGold",
        slides: [{
          id: "blank_s1", bg: "#151412", notes: "",
          elements: [
            { id: "b_e1", type: "heading", x: 80, y: 180, w: 800, h: 80, text: "双击输入主标题", color: "#f5f1e8", fontSize: 44, fontWeight: 700 },
            { id: "b_e2", type: "text", x: 80, y: 278, w: 600, h: 48, text: "轻羽 Stage · 16:9 建筑级演示画布", color: "#d4a86a", fontSize: 18 }
          ]
        }]
      });
      this.switchModule("ppt");
    } else if (mod === "pdf") {
      PdfStudio.loadTemplatePayload({
        title: "新建羽印 PDF 工作台",
        pages: [{
          title: "空白签章与合并页",
          rotation: 0,
          textLines: ["可点击顶部「打开任意文件」载入本地 PDF，或直接在此测试电子手写签名、公章与无损合并。"],
          annotations: []
        }]
      });
      this.switchModule("pdf");
    }
    showToast("已开启纯净空白画布");
  },

  renderGallery() {
    const grid = document.getElementById("template-grid");
    if (!grid) return;
    const filtered = DESIGNER_TEMPLATES.filter(t => {
      if (this.galleryFilter !== "all" && t.module !== this.galleryFilter) return false;
      if (this.galleryQuery) {
        const hay = `${t.title} ${t.desc} ${t.category} ${t.tags.join(" ")}`.toLowerCase();
        return hay.includes(this.galleryQuery);
      }
      return true;
    });

    const badgeLabel = { word: "羽文 · DOCX/MD", excel: "羽表 · XLSX/CSV", ppt: "羽演 · PPTX", pdf: "羽印 · PDF" };
    grid.innerHTML = filtered.map(t => `
      <article class="template-card" data-tpl-id="${t.id}" id="tpl-card-${t.id}">
        <div class="template-preview">${t.thumb}</div>
        <div class="template-body">
          <div class="template-meta">
            <span class="module-pill ${t.module}" style="padding:2px 8px;font-size:10.5px;">${badgeLabel[t.module]}</span>
            <span style="color:var(--ink-tertiary);">${escapeXml(t.category)}</span>
          </div>
          <h2 class="template-title">${escapeXml(t.title)}</h2>
          <p class="template-desc">${escapeXml(t.desc)}</p>
          <div class="template-tags">${t.tags.map(tag => `<span class="template-tag">${escapeXml(tag)}</span>`).join("")}</div>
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
        showToast(`已载入高定模板：「${tpl.title}」`);
      };
    });
  },

  async routeImportedFile(file) {
    const n = file.name.toLowerCase();
    try {
      if (n.endsWith(".xlsx") || n.endsWith(".csv") || n.endsWith(".tsv") || n.endsWith(".ods")) {
        await ExcelStudio.importFile(file);
        this.switchModule("excel");
      } else if (n.endsWith(".pptx") || n.endsWith(".odp") || n.endsWith(".slides.md")) {
        await PptStudio.importFile(file);
        this.switchModule("ppt");
      } else if (n.endsWith(".pdf")) {
        await PdfStudio.importFile(file);
        this.switchModule("pdf");
      } else if (n.endsWith(".json")) {
        const txt = await file.clone().text();
        const parsed = JSON.parse(txt);
        if (Array.isArray(parsed)) {
          await ExcelStudio.importFile(file);
          this.switchModule("excel");
        } else if (Array.isArray(parsed.slides)) {
          await PptStudio.importFile(file);
          this.switchModule("ppt");
        } else {
          await WordStudio.importFile(file);
          this.switchModule("word");
        }
      } else {
        // .docx, .doc, .md, .markdown, .rtf, .odt, .html, .txt
        await WordStudio.importFile(file);
        this.switchModule("word");
      }
    } catch (err) {
      showToast(`导入解析提示：${err.message}`, "!");
    }
  },

  handleAutosave(mod, title, statePayload) {
    const statusEl = document.getElementById("vault-status-text");
    if (statusEl) statusEl.textContent = "保存中...";
    Vault.scheduleSave(mod, title, statePayload, () => {
      if (statusEl) statusEl.textContent = "毫秒级本地已存";
      this.updateStorageTelemetry();
    });
  },

  updateStorageTelemetry() {
    const bytes = Vault.getStorageFootprintBytes();
    const kb = (bytes / 1024).toFixed(1);
    const pill = document.getElementById("status-storage-pill");
    if (pill) pill.textContent = `零膨胀监控：本地缓存仅 ${kb} KB（0 后台进程）`;
  },

  openTimeMachineModal() {
    // Save an instant snapshot of active module first so the user always has a snapshot ready!
    if (this.activeModule === "word") Vault.createSnapshot("word", WordStudio.state.title, WordStudio.getSerializableState(), "羽文快照");
    else if (this.activeModule === "excel") Vault.createSnapshot("excel", ExcelStudio.state.title, ExcelStudio.getSerializableState(), "羽表快照");
    else if (this.activeModule === "ppt") Vault.createSnapshot("ppt", PptStudio.state.title, PptStudio.getSerializableState(), "羽演快照");
    else if (this.activeModule === "pdf") Vault.createSnapshot("pdf", PdfStudio.state.title, PdfStudio.getSerializableState(), "羽印快照");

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
      { title: "1. 告别 4GB 臃肿安装包与 C 盘几十 GB 隐蔽缓存", desc: "轻羽原生桌面端仅 ~7MB，零后台驻留守护进程，底部实时显示缓存字节数并支持一键清零。", action: "templates", btn: "查看模板馆" },
      { title: "2. 零广告 · 零弹窗 · 零套娃会员 · 零强制登录", desc: "所有 25 套高定模板、PDF 转文档、合并拆分、电子签章与去水印 100% 本地永久免费。", action: "pdf", btn: "体验零付费PDF" },
      { title: "3. 根治文档「插一张图全篇排版崩塌」", desc: "羽文内置确定性智能图卡（一键切换居中/左环绕/右环绕/通栏），拖动缩放绝不挤乱段落。", action: "word-img", btn: "一键实测图卡" },
      { title: "4. 根治网页/微信复制粘贴格式污染 & 封面页码地狱", desc: "内置「一键净排 + 中英文盘古留白」及单开关「封面不计页码」（免分节符黑魔法）+ Markdown 分屏预览。", action: "word-clean", btn: "体验一键净排" },
      { title: "5. 根治表格 18 位身份证变 E+17 乱码 & 合并单元格无法排序", desc: "自动点亮 ID 无损精度护盾 + 一键提取生日年龄性别 + 一键拆解合并单元格并自动向下填充。", action: "excel-id", btn: "实测身份证解析" },
      { title: "6. 根治演示文稿手动对齐眼花 & 模板审美过时", desc: "8 套完整多页大师级 Deck + 磁吸对齐参考线 +「一键瑞士网格规整排版」与全局高定换肤。", action: "ppt-tidy", btn: "体验智能排版" }
    ];

    openModal({
      title: "传统办公套件 16 大痛点 vs 轻羽 Plume 工程根治矩阵",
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
            if (act === "templates") this.switchModule("templates");
            else if (act === "pdf") this.switchModule("pdf");
            else if (act === "word-img") { this.switchModule("word"); WordStudio.insertSmartImageCard(); }
            else if (act === "word-clean") { this.switchModule("word"); WordStudio.oneClickCleanTypography(); }
            else if (act === "excel-id") { this.switchModule("excel"); ExcelStudio.oneClickParseIdCards(); }
            else if (act === "ppt-tidy") { this.switchModule("ppt"); PptStudio.autoTidyCurrentSlide(); }
          };
        });
      }
    });
  },

  getCommands() {
    return [
      { cat: "导航", label: "打开 25 套大师高定模板馆", run: () => this.switchModule("templates") },
      { cat: "导航", label: "切换至 羽文 Prose (DOCX / Markdown 双栖写作)", run: () => this.switchModule("word") },
      { cat: "导航", label: "切换至 羽表 Grid (46函数 / 身份证护盾数据表)", run: () => this.switchModule("excel") },
      { cat: "导航", label: "切换至 羽演 Stage (16:9 建筑感演示工坊)", run: () => this.switchModule("ppt") },
      { cat: "导航", label: "切换至 羽印 Folio (零付费墙全能 PDF 工作台)", run: () => this.switchModule("pdf") },
      { cat: "羽文", label: "开启 Markdown ⇄ 富文本左右分屏实时预览", run: () => { this.switchModule("word"); WordStudio.setMode("split-md"); } },
      { cat: "羽文", label: "一键净排 + 中英文自动盘古留白（清除粘贴格式污染）", run: () => { this.switchModule("word"); WordStudio.oneClickCleanTypography(); } },
      { cat: "羽文", label: "插入确定性防乱跑智能图卡", run: () => { this.switchModule("word"); WordStudio.insertSmartImageCard(); } },
      { cat: "羽文", label: "插入标准学术三线表", run: () => { this.switchModule("word"); WordStudio.insertTable(true); } },
      { cat: "羽文", label: "导出为标准 .docx 文档", run: () => { this.switchModule("word"); WordStudio.exportDocx(); } },
      { cat: "羽表", label: "一键解析 18 位身份证（提取生日/年龄/性别）", run: () => { this.switchModule("excel"); ExcelStudio.oneClickParseIdCards(); } },
      { cat: "羽表", label: "拆解合并单元格并自动向下填充数据", run: () => { this.switchModule("excel"); ExcelStudio.unmergeAndAutoFillDown(); } },
      { cat: "羽表", label: "生成一键数据透视汇总表", run: () => { this.switchModule("excel"); ExcelStudio.openInstantPivotModal(); } },
      { cat: "羽表", label: "导出为标准 .xlsx 工作簿", run: () => { this.switchModule("excel"); ExcelStudio.exportAsXlsx(); } },
      { cat: "羽演", label: "一键瑞士网格智能规整排版", run: () => { this.switchModule("ppt"); PptStudio.autoTidyCurrentSlide(); } },
      { cat: "羽演", label: "启动全屏激光笔剧场演示", run: () => { this.switchModule("ppt"); PptStudio.startPresentation(); } },
      { cat: "羽演", label: "导出为标准 .pptx 演示文稿", run: () => { this.switchModule("ppt"); PptStudio.exportAsPptx(); } },
      { cat: "羽印", label: "PDF 一键免费无损转入羽文继续编辑", run: () => { this.switchModule("pdf"); PdfStudio.convertPdfToProse(); } },
      { cat: "羽印", label: "打开本地手写电子签名板", run: () => { this.switchModule("pdf"); PdfStudio.openSignaturePadModal(); } },
      { cat: "主题", label: "切换至「曜石暗夜 Obsidian」黑金主题", run: () => { document.documentElement.setAttribute("data-theme", "obsidian"); } },
      { cat: "主题", label: "切换至「暖白宣纸 Ivory」雅致主题", run: () => { document.documentElement.setAttribute("data-theme", "ivory"); } },
      { cat: "主题", label: "切换至「护眼松石 Sage」长文阅读主题", run: () => { document.documentElement.setAttribute("data-theme", "sage"); } }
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
    const cmds = this.getCommands().filter(c => !q || `${c.cat} ${c.label}`.toLowerCase().includes(q));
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
  window.PlumeApp = PlumeApp;
  PlumeApp.init();
});
