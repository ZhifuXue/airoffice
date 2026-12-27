/* ==========================================================================
   AirOffice (轻氧办公) — Exhaustive 75+ Simulated Click Real-Chrome E2E Suite
   Tests all 4 studios, 25 templates, multi-format imports/exports, AND all
   28 scraped Office/WPS pain-point optimizations with 0 errors!
   ========================================================================== */

import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { chromium } from "playwright-core";
import { exportDocxFromBlocks, exportXlsx, buildPdfBinary, buildZip } from "../web/js/core/codecs.js";

const BASE_URL = process.env.AIROFFICE_TEST_URL || "http://127.0.0.1:4173";
const TMP_DIR = "/tmp/airoffice-e2e-fixtures";

async function clickMenu(page, ddId, itemSelector) {
  await page.click(`[data-dropdown-toggle="${ddId}"]`);
  await page.waitForSelector(`#${ddId}.open ${itemSelector}`, { state: "visible" });
  await page.click(`#${ddId} ${itemSelector}`);
}

async function prepareFixtures() {
  fs.mkdirSync(TMP_DIR, { recursive: true });
  fs.writeFileSync(path.join(TMP_DIR, "sample.md"), "# Markdown 导入实测\n\n| 模块 | 状态 |\n| --- | --- |\n| AirDoc | 完美通过 |\n\n- [x] 分屏实时渲染\n");
  fs.writeFileSync(path.join(TMP_DIR, "sample.csv"), "\uFEFF物料号,预算,身份证号\n123E45,850,31010419940816252X\n88E09,420,110108199211053819\n");
  fs.writeFileSync(path.join(TMP_DIR, "sample.docx"), exportDocxFromBlocks([{ type: "h1", text: "外部 DOCX 导入成功" }, { type: "p", text: "无损兼容主流格式" }], "外部文档"));
  fs.writeFileSync(path.join(TMP_DIR, "sample.xlsx"), exportXlsx([{ name: "外部表", cells: { "0,0": { raw: "指标", value: "指标" }, "1,0": { raw: "999", value: 999 } } }]));
  fs.writeFileSync(path.join(TMP_DIR, "sample.pdf"), buildPdfBinary([{ title: "外部 PDF 测试件", textLines: ["第一条：零付费墙自由阅读与转换"] }], "外部PDF"));
}

async function run() {
  await prepareFixtures();
  console.log(`[E2E] Launching real Chrome against ${BASE_URL} ...`);

  const browser = await chromium.launch({
    executablePath: "/usr/bin/google-chrome",
    headless: true,
    args: ["--no-sandbox", "--disable-setuid-sandbox"]
  });

  const context = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    acceptDownloads: true
  });
  const page = await context.newPage();

  const pageErrors = [];
  const consoleErrors = [];
  page.on("pageerror", (err) => pageErrors.push(err.message));
  page.on("console", (msg) => {
    if (msg.type() === "error") consoleErrors.push(msg.text());
  });

  await page.goto(BASE_URL, { waitUntil: "networkidle" });

  // 1. Designer Template Gallery + Clean Zero-Clutter Status Bar Verification
  console.log("[E2E] 1/12 Testing AirOffice Clean Template Gallery & Zero-Clutter Status Bar...");
  const statusText = await page.locator("footer.status-bar").innerText();
  assert.equal(/桌面版|离线|缓存/.test(statusText), false, `Status bar must NOT show desktop/cache self-promo, got: ${statusText}`);
  assert.equal(await page.locator("#btn-painpoints-hub").count(), 0, "Promo feature button removed from left rail");
  assert.equal(await page.locator(".template-card").count(), 25);
  await page.click('[data-gallery-filter="ppt"]');
  assert.equal(await page.locator(".template-card").count(), 8);
  await page.click('[data-gallery-filter="all"]');
  await page.click("#tpl-card-w_academic_thesis");
  await page.waitForSelector("#studio-word.active");

  // Verify single-row clean toolbar height & collapsed outline default in AirDoc!
  const wordTbBox = await page.locator("#studio-word .precision-toolbar").boundingBox();
  assert.ok(wordTbBox && wordTbBox.height <= 48, `AirDoc toolbar must fit on 1 clean row (<=48px), got ${wordTbBox?.height}px`);
  assert.equal(await page.locator("#word-left-pane.collapsed").count(), 1, "Word outline must start collapsed for airy UI!");

  // 2. AirDoc Studio (Collapsed Mode Dropdown, Live Split Markdown + Collapsible Dropdown Menus + Smart Table Bar!)
  console.log("[E2E] 2/12 Testing AirDoc (Collapsed Mode Switcher, Split Markdown, Blank-Page Killer, Multi-Level Numbering, Table Bar)...");
  await clickMenu(page, "dd-word-mode", "#word-mode-split");
  assert.equal(await page.locator("#word-md-pane").isVisible(), true);
  await page.fill("#word-md-source", "# 总体架构\n\n## 核心子系统\n\n测试English与中文混排，核心方案与核心指标全面对齐。");
  await clickMenu(page, "dd-word-mode", "#word-mode-wysiwyg");

  // Deterministic Multi-Level Section Numbering via collapsible "排版" dropdown!
  await clickMenu(page, "dd-word-typo", "#word-btn-auto-number");
  assert.match(await page.locator("#word-editor h1").innerText(), /^1 总体架构/);
  assert.match(await page.locator("#word-editor h2").innerText(), /^1\.1 核心子系统/);
  await clickMenu(page, "dd-word-typo", "#word-btn-auto-number"); // Toggle off cleanly!
  assert.equal(await page.locator("#word-editor h1").innerText(), "总体架构");

  // Ghost Blank-Page Killer!
  await page.evaluate(() => {
    document.getElementById("word-editor").insertAdjacentHTML("beforeend", "<p></p><p><br><br></p><p>   </p>");
  });
  await clickMenu(page, "dd-word-typo", "#word-btn-kill-blanks");

  // Smart Table Quickbar (+row, +col, autofit, toggle three-line/zebra) via "插入" dropdown
  await clickMenu(page, "dd-word-insert", "#word-btn-table");
  assert.equal(await page.locator("#word-table-quickbar.open").count(), 1);
  await page.click("#word-tbl-add-row");
  await page.click("#word-tbl-add-col");
  await page.click("#word-tbl-autofit");
  await page.click("#word-tbl-style");
  await page.click("#word-tbl-del-row");

  await clickMenu(page, "dd-word-typo", "#word-btn-clean-format");
  assert.match(await page.locator("#word-editor").innerText(), /测试 English 与中文混排/);
  await clickMenu(page, "dd-word-insert", "#word-btn-smart-img");
  await page.click('#word-editor .smart-figure [data-fig-layout="right"]');
  await clickMenu(page, "dd-word-insert", "#word-btn-insert-toc");
  await clickMenu(page, "dd-word-typo", "#word-btn-cover-skip");
  await clickMenu(page, "dd-word-insert", "#word-btn-watermark");
  await clickMenu(page, "dd-word-insert", "#word-btn-watermark");

  for (const expBtn of ["#word-export-docx", "#word-export-md", "#word-export-rtf", "#word-export-pdf"]) {
    await clickMenu(page, "dd-word-export", expBtn);
    assert.ok((await page.evaluate(() => window.__lastExport))?.size > 20);
  }

  // 3. AirSheet Studio (Single-Row Toolbar, Collapsed Chart Default, 123E45 Shield, Auto-Paren, Undo/Redo)
  console.log("[E2E] 3/12 Testing AirSheet (Single-Row Toolbar, Collapsed Chart, 123E45 Shield, Auto-Paren, Undo/Redo, Pivot)...");
  await page.click("#nav-excel");
  await page.waitForSelector("#studio-excel.active");

  const excelTbBox = await page.locator("#studio-excel .precision-toolbar").boundingBox();
  assert.ok(excelTbBox && excelTbBox.height <= 48, `AirSheet toolbar must fit on 1 clean row (<=48px), got ${excelTbBox?.height}px`);
  assert.equal(await page.locator("#excel-chart-panel.open").count(), 0, "Chart panel must start collapsed for clean UI!");

  assert.match(await page.locator('td[data-r="1"][data-c="2"]').innerText(), /31010419940816252X/);
  await clickMenu(page, "dd-excel-data", "#excel-btn-parse-id");
  assert.match(await page.locator("#excel-grid-table").innerText(), /1994-08-16/);

  // Test '123E45' SKU Shield + Silent Auto-Close Parentheses + Undo/Redo!
  await page.click('td[data-r="8"][data-c="0"]');
  await page.fill("#excel-formula-input", "123E45");
  await page.keyboard.press("Enter");
  assert.match(await page.locator('td[data-r="8"][data-c="0"]').innerText(), /123E45/);

  await page.click('td[data-r="8"][data-c="3"]');
  await page.fill("#excel-formula-input", "=SUM(D2:D6"); // Missing ')' -> auto-closed silently!
  await page.keyboard.press("Enter");
  assert.equal(await page.locator('td[data-r="8"][data-c="3"]').innerText(), "201000");

  await page.click("#excel-btn-undo");
  assert.equal(await page.locator('td[data-r="8"][data-c="3"]').innerText(), "");
  await page.click("#excel-btn-redo");
  assert.equal(await page.locator('td[data-r="8"][data-c="3"]').innerText(), "201000");

  // 1-Click Freeze Header/Col, Auto-Fit, Pure-Values Paste Shield, Chart Toggle, Data Bars, Pivot
  await clickMenu(page, "dd-excel-view", "#excel-btn-freeze");
  assert.equal(await page.locator("#excel-grid-table.freeze-col0").count(), 1);
  await clickMenu(page, "dd-excel-view", "#excel-btn-autofit");
  await clickMenu(page, "dd-excel-view", "#excel-btn-paste-values");
  await clickMenu(page, "dd-excel-view", "#excel-btn-paste-values");
  await clickMenu(page, "dd-excel-view", "#excel-btn-chart");
  assert.equal(await page.locator("#excel-chart-panel.open").count(), 1);
  await clickMenu(page, "dd-excel-view", "#excel-btn-chart");

  await clickMenu(page, "dd-excel-fmt", "#excel-btn-databars");
  await clickMenu(page, "dd-excel-data", "#excel-btn-pivot");
  await page.click("#universal-modal-confirm");
  await page.click('[data-sheet-idx="0"]');

  for (const expBtn of ["#excel-export-xlsx", "#excel-export-csv", "#excel-export-json", "#excel-export-pdf"]) {
    await clickMenu(page, "dd-excel-export", expBtn);
    assert.ok((await page.evaluate(() => window.__lastExport))?.size > 10);
  }

  // 4. AirSlide Studio (Single-Row Toolbar, Collapsed Notes Drawer, Pure Blank, Layer Picker, Laser!)
  console.log("[E2E] 4/12 Testing AirSlide (Single-Row Toolbar, Collapsed Notes, Pure Blank, Orthogonal Line & Laser)...");
  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");

  const pptTbBox = await page.locator("#studio-ppt .precision-toolbar").boundingBox();
  assert.ok(pptTbBox && pptTbBox.height <= 48, `AirSlide toolbar must fit on 1 clean row (<=48px), got ${pptTbBox?.height}px`);
  assert.equal(await page.locator("#ppt-notes-drawer.open").count(), 0, "PPT speaker notes must start collapsed!");
  await page.click("#ppt-btn-toggle-notes");
  assert.equal(await page.locator("#ppt-notes-drawer.open").count(), 1);
  await page.click("#ppt-btn-toggle-notes");

  await page.click("#ppt-btn-pure-blank");
  assert.equal(await page.locator("#ppt-artboard .ppt-el").count(), 0, "Pure blank slide has ZERO annoying placeholder boxes!");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="line"]');
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="card"]');
  await page.click('[data-pick-layer]:first-of-type');
  await page.click("#ppt-insp-front");
  await clickMenu(page, "dd-ppt-align", "#ppt-btn-autotidy");
  await page.selectOption("#ppt-theme-select", "nordicLinen");

  await page.click("#ppt-btn-present");
  assert.equal(await page.locator("#ppt-presenter-overlay.active").count(), 1);
  await page.click("#ppt-present-laser");
  await page.click("#ppt-present-exit");

  for (const expBtn of ["#ppt-export-pptx", "#ppt-export-md", "#ppt-export-html", "#ppt-export-pdf"]) {
    await clickMenu(page, "dd-ppt-export", expBtn);
    assert.ok((await page.evaluate(() => window.__lastExport))?.size > 50);
  }

  // 5. AirPDF Studio (Single-Row Toolbar, Collapsed Inspector Default, In-Place Edit, Clean View, Sign, Seal!)
  console.log("[E2E] 5/12 Testing AirPDF (Single-Row Toolbar, In-Place Text Edit, Clean View, E-Sign, Seal & PDF->Word)...");
  await page.click("#nav-pdf");
  await page.waitForSelector("#studio-pdf.active");

  const pdfTbBox = await page.locator("#studio-pdf .precision-toolbar").boundingBox();
  assert.ok(pdfTbBox && pdfTbBox.height <= 48, `AirPDF toolbar must fit on 1 clean row (<=48px), got ${pdfTbBox?.height}px`);
  assert.equal(await page.locator("#pdf-right-pane.collapsed").count(), 1, "PDF inspector must start collapsed!");

  await page.click("#pdf-btn-edit-text");
  assert.equal(await page.locator('.pdf-editable-line[contenteditable="true"]').first().getAttribute("contenteditable"), "true");
  await page.click("#pdf-btn-edit-text"); // lock back cleanly

  await page.click("#pdf-btn-clean-view");
  assert.equal(await page.locator("#studio-pdf.clean-meeting-view").count(), 1);
  await page.click("#pdf-btn-clean-view");

  await clickMenu(page, "dd-pdf-page", "#pdf-btn-rotate");
  await clickMenu(page, "dd-pdf-page", "#pdf-btn-merge");
  await page.click("#pdf-modal-append-addendum");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-seal");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-sign");
  await page.click("#universal-modal-confirm");
  await clickMenu(page, "dd-pdf-export", "#pdf-export-pdf");
  await clickMenu(page, "dd-pdf-export", "#pdf-btn-to-word");
  await page.waitForSelector("#studio-word.active");

  // 6. Global Systems, Settings Menu, Time Machine, Cloud Update & Multi-Format File Uploads
  console.log("[E2E] 6/12 Testing ⌘K Command Palette, Settings Gear, Zoom, Time Machine, Update & Uploads...");
  await page.click("#btn-open-cmd");
  await page.fill("#cmd-search-input", "空白页");
  await page.keyboard.press("Enter");

  await page.click("#btn-zoom-in");
  assert.equal(await page.locator("#btn-zoom-reset").innerText(), "110%");
  await page.click("#btn-zoom-reset");
  assert.equal(await page.locator("#btn-zoom-reset").innerText(), "100%");

  await page.click("#btn-time-machine");
  await page.click("#universal-modal-close");
  await clickMenu(page, "dd-app-settings", "#btn-menu-update");
  assert.match(await page.locator("#universal-modal-title").innerText(), /版本更新/);
  await page.click("#universal-modal-close");

  const fileInp = page.locator("#global-file-input");
  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.csv"));
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /123E45/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.md"));
  await page.waitForSelector("#studio-word.active");
  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.pdf"));
  await page.waitForSelector("#studio-pdf.active");

  // 7. Real-World Long Chinese PRD Regression Gate
  console.log("[E2E] 7/11 Verifying Real-World Long PRD Regression Fixes (Paper Height, Heading Dedup, Icons, Mermaid)...");
  const longPrdMd = [
    "# 一、文档修订记录",
    "参考文档：![doc](broken/local-icon.png) 【BRD】8月-新增满元加赠总价促销",
    "# 三、产品功能",
    "## 1、产品用户",
    ...Array.from({ length: 40 }, (_, i) => `业务段落 ${i + 1}：满额赠与买赠组合订单拆分规则详细说明与库存校验逻辑。`),
    "## 6.1 联动报备",
    "```mermaid",
    "flowchart TD",
    "    A[主赠订单进入二次拆分<br/>满额赠/买赠/现有链路主赠] --> B{识别主赠关系}",
    "    B -->|否| C[走现有组合赠品拆分<br/>主赠同单优先]",
    "    B -->|是| D{主品与赠品是否同仓?}",
    "```"
  ].join("\n\n");
  fs.writeFileSync(path.join(TMP_DIR, "long_prd.md"), longPrdMd, "utf8");
  await fileInp.setInputFiles(path.join(TMP_DIR, "long_prd.md"));
  await page.waitForSelector("#studio-word.active");
  await page.waitForTimeout(120);

  const paperRect = await page.locator("#word-paper").boundingBox();
  const editorRect = await page.locator("#word-editor").boundingBox();
  assert.ok(paperRect.height > 1800, `Expected tall PRD paper > 1800px, got ${paperRect.height}`);
  assert.ok(paperRect.height >= editorRect.height + 80, `White paper (${paperRect.height}) cut off shorter than editor (${editorRect.height})!`);

  const brokenImgs = await page.evaluate(() => Array.from(document.querySelectorAll("#word-editor img")).filter(i => i.naturalWidth === 0).length);
  assert.equal(brokenImgs, 0);
  assert.ok(await page.locator("#word-editor .inline-doc-chip").count() >= 1);

  assert.equal(await page.locator("#word-editor .mermaid-diagram-card svg").count(), 1);
  await page.click("#word-editor [data-toggle-mermaid-src]");
  assert.equal(await page.locator("#word-editor .mermaid-diagram-card.show-src").count(), 1);
  await page.click("#word-editor [data-toggle-mermaid-src]");

  await clickMenu(page, "dd-word-typo", "#word-btn-auto-number");
  const numberedHeadings = await page.locator("#word-editor h1, #word-editor h2").allInnerTexts();
  assert.ok(numberedHeadings.includes("1 文档修订记录"));
  assert.ok(numberedHeadings.includes("2.1 产品用户"));
  assert.ok(numberedHeadings.includes("2.2 联动报备"));
  await clickMenu(page, "dd-word-typo", "#word-btn-auto-number");
  const restoredHeadings = await page.locator("#word-editor h1, #word-editor h2").allInnerTexts();
  assert.ok(restoredHeadings.includes("一、文档修订记录"));
  assert.ok(restoredHeadings.includes("6.1 联动报备"));

  // 8. Non-Destructive Structured Preview, Draggable Split Resizer, Fullscreen & Content-Adaptive Routing
  console.log("[E2E] 8/11 Testing Non-Destructive JSONC Preview, Split Resizer Drag, Right Fullscreen & Adaptive Routing...");
  const sneakyJsonc = `// 测试注释\n{"z":1, /* 行内注释 */ "a":[{"name":"AirOffice","size":2.5,"offline":true,},],}`;
  fs.writeFileSync(path.join(TMP_DIR, "sneaky_json.txt"), sneakyJsonc, "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "sneaky_table.txt"), "SKU,名称,数量\n123E45,轻氧桌面版,42\n88E09,高定模板,25\n", "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "disguised_sheet.bin"), exportXlsx([{ name: "隐身表", cells: { "0,0": { raw: "项目", value: "项目" }, "1,0": { raw: "魔数XLSX识别成功", value: "魔数XLSX识别成功" } } }]));
  fs.writeFileSync(path.join(TMP_DIR, "disguised_doc.dat"), exportDocxFromBlocks([{ type: "h1", text: "魔数DOCX自适应成功" }], "隐身文档"));
  fs.writeFileSync(path.join(TMP_DIR, "magic_pdf_file"), buildPdfBinary([{ title: "无后缀PDF", textLines: ["通过%PDF魔数自适应打开"] }], "无后缀PDF"));

  await fileInp.setInputFiles(path.join(TMP_DIR, "sneaky_json.txt"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#word-json-quickbar.open").count(), 1);
  assert.equal(await page.locator("#word-md-source").inputValue(), sneakyJsonc);
  assert.match(await page.locator("#struct-dirty-badge").innerText(), /原文未改动/);
  assert.ok(await page.locator("#word-editor .structured-tree details.st-node").count() >= 2);
  assert.ok(await page.locator("#word-editor .json-key").count() >= 4);
  assert.ok(await page.locator("#word-outline-list [data-json-key]").count() >= 2);

  // Drag middle split resizer right & left, then double-click to reset!
  const mdBefore = await page.locator("#word-md-pane").boundingBox();
  const resizerBox = await page.locator("#word-split-resizer").boundingBox();
  assert.ok(resizerBox && resizerBox.width >= 6);
  const startX = resizerBox.x + resizerBox.width / 2;
  const startY = resizerBox.y + resizerBox.height / 2;
  await page.mouse.move(startX, startY);
  await page.mouse.down();
  await page.mouse.move(startX + 180, startY, { steps: 8 });
  await page.mouse.up();
  const mdAfterRight = await page.locator("#word-md-pane").boundingBox();
  assert.ok(mdAfterRight.width > mdBefore.width + 120);

  const resizerBox2 = await page.locator("#word-split-resizer").boundingBox();
  const startX2 = resizerBox2.x + resizerBox2.width / 2;
  await page.mouse.move(startX2, startY);
  await page.mouse.down();
  await page.mouse.move(startX2 - 240, startY, { steps: 8 });
  await page.mouse.up();
  const mdAfterLeft = await page.locator("#word-md-pane").boundingBox();
  assert.ok(mdAfterLeft.width < mdAfterRight.width - 150);
  await page.dblclick("#word-split-resizer");

  // Right Structured Preview Fullscreen (button & Esc exit) and view modes
  await page.click("#json-btn-fullscreen");
  assert.equal(await page.locator("#studio-word.struct-preview-fullscreen").count(), 1);
  assert.equal(await page.locator("#word-md-pane").isVisible(), false);
  const paperFsBox = await page.locator("#word-paper").boundingBox();
  assert.ok(paperFsBox.width > 1250);
  await page.click('#word-editor [data-struct-view="pretty"]');
  assert.equal(await page.locator("#word-editor .json-pretty-pre").count(), 1);
  await page.click('#word-editor [data-struct-view="tree"]');
  assert.equal(await page.locator("#word-editor .structured-tree").count(), 1);
  assert.equal(await page.locator("#word-md-source").inputValue(), sneakyJsonc);
  await page.keyboard.press("Escape");
  assert.equal(await page.locator("#studio-word.struct-preview-fullscreen").count(), 0);
  assert.equal(await page.locator("#word-md-pane").isVisible(), true);

  // Explicit user-triggered formatting via collapsed "整理与操作" dropdown!
  await clickMenu(page, "dd-struct-ops", "#json-btn-sort-keys");
  assert.match(await page.locator("#struct-dirty-badge").innerText(), /已手动编辑/);
  const sortedVal = await page.locator("#word-md-source").inputValue();
  assert.ok(sortedVal.indexOf('"a"') < sortedVal.indexOf('"z"'));
  await clickMenu(page, "dd-struct-ops", "#json-btn-restore-orig");
  assert.equal(await page.locator("#word-md-source").inputValue(), sneakyJsonc);
  assert.match(await page.locator("#struct-dirty-badge").innerText(), /原文未改动/);

  await clickMenu(page, "dd-struct-ops", "#json-btn-minify");
  assert.equal((await page.locator("#word-md-source").inputValue()).includes("\n"), false);
  await clickMenu(page, "dd-struct-ops", "#json-btn-pretty4");
  assert.match(await page.locator("#word-md-source").inputValue(), /\n    "a"/);
  await clickMenu(page, "dd-struct-ops", "#json-btn-pretty2");
  assert.match(await page.locator("#word-md-source").inputValue(), /\n  "a"/);
  await clickMenu(page, "dd-struct-ops", "#json-btn-export");
  assert.match((await page.evaluate(() => window.__lastExport))?.filename || "", /\.json$/);

  await clickMenu(page, "dd-json-convert", "#json-btn-to-excel");
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /AirOffice/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "sneaky_table.txt"));
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /轻氧桌面版/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "disguised_sheet.bin"));
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /魔数XLSX识别成功/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "disguised_doc.dat"));
  await page.waitForSelector("#studio-word.active");
  assert.match(await page.locator("#word-editor h1").innerText(), /魔数DOCX自适应成功/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "magic_pdf_file"));
  await page.waitForSelector("#studio-pdf.active");
  assert.match(await page.locator("#pdf-pages-viewport").innerText(), /魔数自适应打开/);

  // 9. Direct Non-Destructive Structured Preview for YAML, YML, XML, Nginx .conf, and INI .conf
  console.log("[E2E] 9/11 Testing Non-Destructive Structured Preview for YAML, XML, Nginx CONF & INI...");
  const rawYaml = "# Keep my comment untouched\nservice: air-gateway\nreplicas: 3\nnodes:\n  - name: edge-1\n    port: 443\n";
  const rawXml = `<?xml version="1.0" encoding="UTF-8"?>\n<!-- Keep comment --><project id="air"><module name="core">ready</module></project>`;
  const rawNginxConf = "# Nginx prod config\nhttp {\n  server {\n    listen 80;\n    location /api {\n      proxy_pass http://127.0.0.1:8080;\n    }\n  }\n}\n";
  const rawIni = "# App settings\n[database]\nhost = 10.0.0.8\nport = 5432\n";
  fs.writeFileSync(path.join(TMP_DIR, "deploy.yaml"), rawYaml, "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "pom.xml"), rawXml, "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "nginx.conf"), rawNginxConf, "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "settings_no_ext"), rawIni, "utf8");

  await fileInp.setInputFiles(path.join(TMP_DIR, "deploy.yaml"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "yaml");
  assert.equal(await page.locator("#word-md-source").inputValue(), rawYaml);

  await fileInp.setInputFiles(path.join(TMP_DIR, "pom.xml"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "xml");
  assert.equal(await page.locator("#word-md-source").inputValue(), rawXml);
  assert.ok(await page.locator("#word-editor .xml-attr-pill").count() >= 2);

  await fileInp.setInputFiles(path.join(TMP_DIR, "nginx.conf"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "conf");
  assert.equal(await page.locator("#word-md-source").inputValue(), rawNginxConf);
  await page.click('#word-editor [data-tree-expand="none"]');
  await page.click('#word-editor [data-tree-expand="all"]');
  assert.match(await page.locator("#word-editor").innerText(), /127\.0\.0\.1:8080/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "settings_no_ext"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "conf");
  assert.equal(await page.locator("#word-md-source").inputValue(), rawIni);

  fs.writeFileSync(path.join(TMP_DIR, "empty.json"), "", "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "banners.json"), JSON.stringify({ slides: ["hero1.png", "hero2.png"], note: "keep, } safe" }), "utf8");
  await fileInp.setInputFiles(path.join(TMP_DIR, "empty.json"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#word-md-source").inputValue(), "");
  await fileInp.setInputFiles(path.join(TMP_DIR, "banners.json"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "json");
  assert.match(await page.locator("#word-editor").innerText(), /hero1\.png/);

  // 10. Large-File & Large Copy/Paste Performance Stress Tests
  console.log("[E2E] 10/11 Stress-testing 2MB+ JSON, 300KB JSON paste, 400KB MD, 150KB paste & 2,000-row CSV/paste...");
  const bigRecords = [];
  for (let i = 0; i < 9000; i++) {
    bigRecords.push({
      id: i + 1,
      user: `user_${i}`,
      department: i % 2 === 0 ? "Engineering" : "Operations",
      payload: `Record #${i} large structured payload text with details and metrics for performance validation`,
      nested: { score: i * 1.5, active: i % 3 === 0, tags: ["alpha", "beta", `tag_${i}`] }
    });
  }
  const bigJsonStr = JSON.stringify({ meta: { version: "1.4.0", count: bigRecords.length }, items: bigRecords });
  const bigJsonPath = path.join(TMP_DIR, "huge_2mb.json");
  fs.writeFileSync(bigJsonPath, bigJsonStr, "utf8");

  const tJsonStart = Date.now();
  await fileInp.setInputFiles(bigJsonPath);
  await page.waitForSelector("#studio-word.active");
  await page.waitForFunction(() => document.querySelector("#word-editor .structured-tree") !== null);
  const tJsonMs = Date.now() - tJsonStart;
  const initialDetailsCount = await page.locator("#word-editor details.st-node").count();
  console.log(`  -> ${(bigJsonStr.length / 1048576).toFixed(2)} MB JSON opened in ${tJsonMs} ms, initial <details> nodes: ${initialDetailsCount}`);
  assert.ok(tJsonMs < 3500);
  assert.ok(initialDetailsCount < 650);
  await page.locator("#word-editor [data-st-more]").first().click();
  assert.ok((await page.locator("#word-editor details.st-node").count()) > initialDetailsCount);

  await page.click('#word-editor [data-struct-view="pretty"]');
  await page.waitForSelector("#word-editor [data-pretty-more='chunk']");
  await page.click('#word-editor [data-pretty-more="chunk"]');

  const pasteJsonMs = await page.evaluate(() => {
    const ta = document.getElementById("word-md-source");
    const items = Array.from({ length: 1800 }, (_, i) => ({ k: i, msg: "paste_perf_payload_" + i + "_extra_text_data_block" }));
    const big = JSON.stringify({ pasted: true, count: items.length, items });
    const t0 = performance.now();
    ta.value = big;
    ta.dispatchEvent(new Event("input", { bubbles: true }));
    return { syncMs: Math.round(performance.now() - t0), len: big.length };
  });
  assert.ok(pasteJsonMs.syncMs < 150);
  await page.waitForFunction(() => document.getElementById("json-status-badge")?.textContent.includes("有效"), { timeout: 5000 });

  const bigMdLines = ["# 超大 Markdown 文档性能压测"];
  for (let i = 0; i < 4500; i++) {
    bigMdLines.push(`这是第 ${i + 1} 段用于验证 AirDoc 极速分段加载与 content-visibility 零卡顿滚动的正文内容，包含 English words 和数字 2026。`);
  }
  const bigMdPath = path.join(TMP_DIR, "large_doc.md");
  fs.writeFileSync(bigMdPath, bigMdLines.join("\n\n"), "utf8");
  await fileInp.setInputFiles(bigMdPath);
  await page.waitForSelector("#word-editor [data-large-doc-more='chunk']");

  await page.click('.rail-btn[data-module="templates"]');
  await page.click("#blank-btn-word");
  await page.waitForSelector("#studio-word.active");
  const pasteMs = await page.evaluate(() => {
    const ed = document.getElementById("word-editor");
    ed.focus();
    const bigText = Array.from({ length: 1800 }, (_, i) => `粘贴大文本压测行 #${i + 1}: AirOffice 轻氧办公零卡顿极速粘贴引擎测试数据`).join("\n");
    const dt = new DataTransfer();
    dt.setData("text/plain", bigText);
    const t0 = performance.now();
    ed.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
    return { ms: Math.round(performance.now() - t0), paras: ed.querySelectorAll("p").length };
  });
  assert.ok(pasteMs.ms < 1000 && pasteMs.paras >= 1500);

  // 11. v1.4.0 Complex Merged-Cell/Nested DOCX Table + 60,000-Row Streaming XLSX + Jump-to-Row!
  console.log("[E2E] 11/11 Testing v1.4.0 Complex Merged-Cell/Nested DOCX Table & 60,000-Row Streaming XLSX + Jump-to-Row...");
  const complexDocXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>季度经营报表（复杂合并表）</w:t></w:r></w:p>
    <w:tbl>
      <w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="3400"/><w:gridCol w:w="3400"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:tcPr><w:shd w:fill="1F4E79"/></w:tcPr><w:p><w:r><w:t>区域</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:shd w:fill="1F4E79"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>营收明细</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>华北区</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>线上渠道</w:t></w:r></w:p></w:tc>
        <w:tc>
          <w:tbl>
            <w:tr><w:tc><w:p><w:r><w:t>自营</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>520万</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>线下渠道</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>380万</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;
  const complexDocxPath = path.join(TMP_DIR, "complex_table.docx");
  fs.writeFileSync(complexDocxPath, buildZip([{ name: "word/document.xml", data: complexDocXml }]));
  await fileInp.setInputFiles(complexDocxPath);
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#word-editor .docx-table-wrap > table.docx-table").count(), 1);
  assert.equal(await page.locator('#word-editor table.docx-table th[colspan="2"]').count(), 1);
  assert.equal(await page.locator('#word-editor table.docx-table td[rowspan="2"]').count(), 1);
  assert.equal(await page.locator("#word-editor table.docx-nested-table").count(), 1);
  // Row 2 (vMerge continuation) must have exact 2 direct <td> cells (no column shift!)
  const secondBodyRowTdCount = await page.locator("#word-editor .docx-table-wrap > table.docx-table > tbody > tr:nth-child(2) > td").count();
  assert.equal(secondBodyRowTdCount, 2, `Expected 2 cells on vMerge continuation row, got ${secondBodyRowTdCount}`);

  // Build 60,000-row streaming .xlsx fixture and verify Chrome opens it fast & Jump-to-Row works!
  const xParts = [
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`,
    `<row r="1"><c r="A1" t="inlineStr"><is><t>订单号</t></is></c><c r="B1" t="inlineStr"><is><t>SKU</t></is></c><c r="C1" t="inlineStr"><is><t>金额</t></is></c></row>`
  ];
  for (let i = 1; i <= 60_000; i++) {
    xParts.push(`<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is><t>ORD-${i}</t></is></c><c r="B${i + 1}" t="inlineStr"><is><t>123E45</t></is></c><c r="C${i + 1}"><v>${i * 10}</v></c></row>`);
  }
  xParts.push(`</sheetData></worksheet>`);
  const bigXlsxPath = path.join(TMP_DIR, "big_60k.xlsx");
  fs.writeFileSync(bigXlsxPath, buildZip([
    { name: "xl/workbook.xml", data: `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="六万行大表" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: "xl/_rels/workbook.xml.rels", data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>` },
    { name: "xl/worksheets/sheet1.xml", data: xParts.join("") }
  ]));

  const tBigX0 = Date.now();
  await fileInp.setInputFiles(bigXlsxPath);
  await page.waitForSelector("#studio-excel.active");
  await page.waitForSelector("#excel-jump-row-input");
  const tBigXMs = Date.now() - tBigX0;
  console.log(`  -> 60,000-row streaming .xlsx opened in Chrome in ${tBigXMs} ms`);
  assert.ok(tBigXMs < 5000, `60k-row streaming XLSX took too long: ${tBigXMs}ms`);
  assert.match(await page.locator("#excel-pager-bar").innerText(), /60,001/);

  // Jump directly to row 59,950!
  await page.fill("#excel-jump-row-input", "59950");
  await page.click("#excel-jump-row-btn");
  await page.waitForFunction(() => document.getElementById("excel-grid-table")?.innerText.includes("ORD-59950"));
  assert.match(await page.locator("#excel-grid-table").innerText(), /ORD-59950/);
  assert.match(await page.locator("#excel-grid-table").innerText(), /123E45/);

  // 12. v1.5.0 Full Find & Replace Engines (Word / Excel / PPT / PDF) + Practical Office Features!
  console.log("[E2E] 12/12 Testing v1.5.0 Full Find & Replace Engines & Practical Office Features across all 4 studios...");

  // 12A: Word Find + Highlight + Prev/Next + Case/Regex + Single Replace + Replace All + Page Setup + Word Count + Case Convert
  await page.click("#nav-word");
  await page.waitForSelector("#studio-word.active");
  await page.evaluate(() => {
    document.getElementById("word-editor").innerHTML = "<h1>核心方案文档</h1><p>核心指标一：hello world 与 核心效率提升 300%。</p><p>核心指标二：HELLO 123 与全角１２３测试。</p>";
  });
  await page.click("#word-btn-find");
  await page.waitForSelector("#word-find-bar.open");
  await page.fill("#word-find-input", "核心");
  await page.waitForFunction(() => document.getElementById("word-find-count")?.textContent === "1 / 4");
  assert.equal(await page.locator("#word-editor mark.air-find-hit").count(), 4);
  assert.equal(await page.locator("#word-editor mark.air-find-hit.active").count(), 1);
  await page.click("#word-find-next");
  assert.equal(await page.locator("#word-find-count").innerText(), "2 / 4");
  await page.click("#word-find-prev");
  assert.equal(await page.locator("#word-find-count").innerText(), "1 / 4");

  // Case-sensitive test ("hello" vs "HELLO")
  await page.fill("#word-find-input", "hello");
  await page.waitForFunction(() => document.getElementById("word-find-count")?.textContent === "1 / 2");
  await page.click("#word-find-case");
  await page.waitForFunction(() => document.getElementById("word-find-count")?.textContent === "1 / 1");
  await page.click("#word-find-case");

  // Single Replace + Replace All
  await page.fill("#word-find-input", "核心");
  await page.waitForFunction(() => document.getElementById("word-find-count")?.textContent === "1 / 4");
  await page.click("#word-find-toggle-replace");
  await page.fill("#word-replace-input", "重点");
  await page.click("#word-replace-one");
  await page.waitForFunction(() => document.getElementById("word-find-count")?.textContent === "1 / 3");
  await page.click("#word-replace-exec");
  await page.waitForFunction(() => document.getElementById("word-find-count")?.textContent === "无结果");
  await page.click("#word-find-close");
  assert.equal(await page.locator("#word-editor mark.air-find-hit").count(), 0, "All find marks must be cleanly removed on close!");
  assert.match(await page.locator("#word-editor").innerText(), /重点方案文档/);

  // Practical Word Office Tools: Page Setup, Page Break, Code Block, Word Count, Case Convert
  await clickMenu(page, "dd-word-typo", "#word-btn-page-setup");
  await page.selectOption("#ps-orient", "landscape");
  await page.selectOption("#ps-margin", "narrow");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator("#word-paper.page-landscape.margin-narrow").count(), 1);

  await clickMenu(page, "dd-word-insert", "#word-btn-pagebreak");
  assert.equal(await page.locator("#word-editor .word-page-break").count(), 1);
  await clickMenu(page, "dd-word-insert", "#word-btn-codeblock");
  assert.equal(await page.locator("#word-editor pre.word-code-block").count(), 1);

  await clickMenu(page, "dd-word-tools", "#word-btn-wordcount");
  assert.match(await page.locator("#universal-modal-title").innerText(), /字数与文档统计/);
  await page.click("#universal-modal-close");

  await clickMenu(page, "dd-word-tools", "#word-btn-case-convert");
  await page.click('[data-case-op="halfwidth"]');
  assert.match(await page.locator("#word-editor").innerText(), /全角123测试/);

  // 12B: Excel Find & Replace + Insert/Delete Row & Col + Text-to-Columns + Transpose + Fill Blanks + Wrap/Borders
  await page.click("#nav-templates");
  await page.click("#tpl-card-x_hr_id_shield");
  await page.waitForSelector("#studio-excel.active");

  await page.click("#excel-btn-find");
  await page.waitForSelector("#excel-find-bar.open");
  await page.fill("#excel-find-input", "AT-");
  await page.waitForFunction(() => (document.getElementById("excel-find-count")?.textContent || "").startsWith("1 / "));
  assert.ok((await page.locator("#excel-grid-table td.excel-find-hit").count()) >= 2);
  await page.click("#excel-find-next");
  assert.match(await page.locator("#excel-find-count").innerText(), /^2 \/ /);
  await page.click("#excel-find-prev");
  assert.match(await page.locator("#excel-find-count").innerText(), /^1 \/ /);
  await page.click("#excel-find-toggle-replace");
  await page.fill("#excel-replace-input", "AIR-");
  await page.click("#excel-replace-one");
  await page.click("#excel-find-close");
  assert.match(await page.locator("#excel-grid-table").innerText(), /AIR-001/);

  // Insert/Delete row & col, Wrap & Borders, Text-to-Columns, Transpose
  await page.click('td[data-r="1"][data-c="0"]');
  await clickMenu(page, "dd-excel-data", "#excel-btn-ins-row");
  await clickMenu(page, "dd-excel-data", "#excel-btn-del-row");
  await clickMenu(page, "dd-excel-data", "#excel-btn-ins-col");
  await clickMenu(page, "dd-excel-data", "#excel-btn-del-col");
  await clickMenu(page, "dd-excel-fmt", "#excel-btn-wrap-text");
  await clickMenu(page, "dd-excel-fmt", "#excel-btn-borders");

  // Put comma-separated string in an empty cell and test Text-to-Columns
  await page.click('td[data-r="1"][data-c="7"]');
  await page.fill("#excel-formula-input", "北京,上海,深圳");
  await page.keyboard.press("Enter");
  await page.click('td[data-r="1"][data-c="7"]');
  await clickMenu(page, "dd-excel-data", "#excel-btn-text-to-cols");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator('td[data-r="1"][data-c="7"]').innerText(), "北京");
  assert.equal(await page.locator('td[data-r="1"][data-c="8"]').innerText(), "上海");
  assert.equal(await page.locator('td[data-r="1"][data-c="9"]').innerText(), "深圳");
  await clickMenu(page, "dd-excel-data", "#excel-btn-transpose");
  await page.click("#excel-btn-undo");

  // 12C: PPT Undo/Redo + Table/Shape + Move Slide + Deck Find
  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="table"]');
  assert.equal(await page.locator("#ppt-artboard .ppt-mini-table").count(), 1);
  await page.click("#ppt-btn-undo");
  assert.equal(await page.locator("#ppt-artboard .ppt-mini-table").count(), 0);
  await page.click("#ppt-btn-redo");
  assert.equal(await page.locator("#ppt-artboard .ppt-mini-table").count(), 1);
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="shape"]');
  await page.click("#ppt-btn-find");
  await page.fill("#ppt-find-input", "关键结论");
  await page.waitForFunction(() => (document.getElementById("ppt-find-count")?.textContent || "").includes("/"));
  await page.click("#ppt-find-close");

  // 12D: PDF Full-Text Find + Add Blank Page + Move Page + Page Numbers Toggle
  await page.click("#nav-templates");
  await page.click("#tpl-card-f_nda_contract");
  await page.waitForSelector("#studio-pdf.active");
  await page.click("#pdf-btn-find");
  await page.fill("#pdf-find-input", "协议");
  await page.waitForFunction(() => (document.getElementById("pdf-find-count")?.textContent || "").includes("/"));
  assert.ok((await page.locator("#pdf-pages-viewport mark.pdf-find-hit").count()) >= 1);
  await page.click("#pdf-find-close");
  await clickMenu(page, "dd-pdf-page", "#pdf-btn-add-page");
  await clickMenu(page, "dd-pdf-page", "#pdf-btn-move-up");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-page-numbers");

  // Capture clean UI verification screenshot of AirDoc with Find bar highlighting "核心"
  await page.click("#nav-templates");
  await page.click("#tpl-card-w_swiss_memo");
  await page.waitForSelector("#studio-word.active");
  await page.click("#word-btn-find");
  await page.fill("#word-find-input", "核心");
  await page.waitForFunction(() => (document.getElementById("word-find-count")?.textContent || "").includes("/"));
  await page.screenshot({ path: "/tmp/airoffice_v150_word_find.png" });
  await page.click("#word-find-close");

  /* ==========================================================================
     STAGE 13: v1.6.0 SQL WORKBENCH, INTUITIVE OPEN/SAVE/SAVE AS, SMOOTH
               MILLION-ROW/LINE PAGING, PROACTIVE UPDATE POPUP & UX FIXES
     ========================================================================== */
  console.log("▶ Stage 13: Testing SQL workbench, Save/Save As, smooth paging, proactive update popup & UX fixes...");

  // 13A: Gallery visual QA screenshot + "+ SQL" starter -> SQL highlight/tree/format/minify/convert-to-Excel
  await page.click("#nav-templates");
  await page.waitForSelector("#studio-templates.active");
  await page.screenshot({ path: "/tmp/airoffice_v160_gallery.png" });

  await page.click("#blank-btn-sql");
  await page.waitForSelector("#studio-word.active");
  await page.waitForSelector("#word-json-quickbar.open");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "sql");
  assert.ok((await page.locator("#word-editor .sql-kw").count()) >= 5, "SQL keywords must be syntax-highlighted");
  await page.click("#struct-btn-view-tree");
  assert.ok((await page.locator("#word-editor .structured-tree").count()) === 1, "SQL AST tree must render");
  await clickMenu(page, "dd-struct-ops", "#json-btn-minify");
  assert.ok((await page.locator("#word-md-source").inputValue()).includes("SELECT region"), "SQL minify must preserve query");
  await clickMenu(page, "dd-struct-ops", "#json-btn-pretty2");
  await clickMenu(page, "dd-json-convert", "#json-btn-to-excel");
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /AirOffice Pro/, "SQL INSERT rows must convert cleanly to AirSheet");

  // 13B: AirSheet SQL Query Workbench (SELECT + GROUP BY + ORDER BY -> New Sheet!)
  await page.click("#excel-btn-sql");
  await page.waitForSelector("#excel-sql-panel.open");
  await page.fill("#excel-sql-input", "SELECT region, COUNT(*) AS orders, SUM(amount) AS total FROM sheet WHERE amount >= 1000 GROUP BY region ORDER BY total DESC;");
  await page.click("#excel-sql-run");
  await page.waitForFunction(() => (document.getElementById("excel-sql-status-text")?.textContent || "").includes("返回 3 行"));
  const sqlResText = await page.locator("#excel-sql-results").innerText();
  assert.match(sqlResText, /华东[\s\S]*4840/, "SQL GROUP BY SUM(amount) for 华东 must equal 2980+1860=4840");
  await page.screenshot({ path: "/tmp/airoffice_v160_excel_sql.png" });
  const prevSheetCount = await page.locator("#excel-sheet-tabs .sheet-tab").count();
  await page.click("#excel-sql-to-sheet");
  assert.equal(await page.locator("#excel-sheet-tabs .sheet-tab").count(), prevSheetCount + 1, "SQL result must create new sheet tab");
  assert.match(await page.locator("#excel-grid-table").innerText(), /4840/);
  await page.click("#excel-sql-close");

  // 13C: Excel UX Loophole Fixes (Column Header Select, Cmd+C TSV Copy, Double-Click Sheet Rename, Delete Tab)
  await page.click('#excel-grid-table th[data-col-hdr="0"]');
  assert.ok((await page.locator("#excel-grid-table td.in-selection").count()) >= 4, "Clicking column header must select entire column");
  await page.keyboard.press("Control+c");
  const copiedTsv = await page.evaluate(() => window.__lastCopiedTsv || "");
  assert.ok(copiedTsv.includes("华东") || copiedTsv.includes("region"), `Cmd+C must copy TSV, got: ${copiedTsv}`);
  // Double-click active sheet tab to rename
  await page.locator("#excel-sheet-tabs .sheet-tab.active").dblclick();
  await page.waitForSelector("#universal-modal.open");
  await page.fill("#rename-sheet-inp", "区域销售汇总");
  await page.keyboard.press("Enter");
  await page.waitForFunction(() => !document.getElementById("universal-modal")?.classList.contains("open"));
  assert.match(await page.locator("#excel-sheet-tabs .sheet-tab.active").innerText(), /区域销售汇总/);
  // Delete secondary tab via × button
  await page.click('#excel-sheet-tabs .sheet-tab.active .sheet-tab-close');
  assert.equal(await page.locator("#excel-sheet-tabs .sheet-tab").count(), prevSheetCount);

  // 13D: Intuitive Save & Save As Modal + Recent Files + Modal Backdrop Close
  await page.click("#btn-save-file");
  let lastExp = await page.evaluate(() => window.__lastExport);
  assert.ok(lastExp && lastExp.filename.endsWith(".xlsx"), `Direct Save must export .xlsx, got: ${JSON.stringify(lastExp)}`);
  await page.click("#btn-save-menu");
  await page.waitForSelector("#dd-file-save.open");
  await page.click("#btn-save-as");
  await page.waitForSelector("#universal-modal.open");
  await page.fill("#saveas-name-input", "Q4销售SQL分析");
  await page.click('[data-saveas-fmt="csv"]');
  await page.keyboard.press("Enter");
  await page.waitForFunction(() => !document.getElementById("universal-modal")?.classList.contains("open"));
  lastExp = await page.evaluate(() => window.__lastExport);
  assert.equal(lastExp.filename, "Q4销售SQL分析.csv", "Save As modal must export with chosen filename and format");
  await page.click("#btn-save-menu");
  assert.match(await page.locator("#recent-files-list").innerText(), /Q4销售SQL分析\.csv/, "Recent files menu must record saved file");
  await page.keyboard.press("Escape");

  // 13E: Smooth Large CSV Paging (25,000 rows: scrub slider + PageDown/PageUp + LRU prefetch!)
  await page.evaluate(async () => {
    const lines = ["id,region,amount\n"];
    for (let i = 1; i <= 25000; i++) lines.push(`${i},R${i % 4},${i * 10}\n`);
    const f = new File(lines, "smooth_25k.csv", { type: "text/csv" });
    await window.AirOfficeApp.routeImportedFile(f);
  });
  await page.waitForSelector("#excel-page-slider");
  // Scrub slider to page 50
  await page.evaluate(() => {
    const s = document.getElementById("excel-page-slider");
    s.value = "50";
    s.dispatchEvent(new Event("input", { bubbles: true }));
  });
  await page.waitForFunction(() => (document.getElementById("excel-pager-bar")?.textContent || "").includes("50 /"));
  // PageDown should jump to page 51 instantaneously via prefetched LRU cache!
  await page.click('td[data-r="0"][data-c="0"]');
  await page.keyboard.press("PageDown");
  await page.waitForFunction(() => (document.getElementById("excel-pager-bar")?.textContent || "").includes("51 /"));

  // 13F: Smooth Large Text / SQL File (>4.2 MB, 120,000+ lines -> BigText Streaming Pager!)
  await page.evaluate(async () => {
    const lines = [];
    for (let i = 1; i <= 120000; i++) {
      lines.push(i === 88888 ? "SELECT 'NEEDLE_BIGTEXT_88888' AS marker;\n" : `INSERT INTO t VALUES (${i}, 'payload_data_stream_row_${i}');\n`);
    }
    const f = new File(lines, "huge_stream.sql", { type: "text/plain" });
    await window.AirOfficeApp.routeImportedFile(f);
  });
  await page.waitForSelector("#word-bigtext-bar.open");
  await page.waitForSelector("#word-bigtext-slider");
  assert.match(await page.locator("#word-bigtext-bar").innerText(), /120,000 行/);
  await page.fill("#word-bigtext-search", "NEEDLE_BIGTEXT_88888");
  await page.keyboard.press("Enter");
  await page.waitForFunction(() => (document.getElementById("word-editor")?.textContent || "").includes("NEEDLE_BIGTEXT_88888"));

  // 13G: Word outside-table click closes table quickbar + PDF individual annotation delete + PPT Delete key
  await page.click("#nav-templates");
  await page.click("#tpl-card-w_swiss_memo");
  await page.waitForSelector("#studio-word.active");
  await clickMenu(page, "dd-word-insert", "#word-btn-table");
  await page.click("#word-editor table td");
  await page.waitForSelector("#word-table-quickbar.open");
  await page.click("#word-editor h1");
  await page.waitForFunction(() => !document.getElementById("word-table-quickbar")?.classList.contains("open"));

  await page.click("#nav-pdf");
  await page.waitForSelector("#studio-pdf.active");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-sticky");
  const annotBefore = await page.locator("#pdf-pages-viewport .pdf-annot-item").count();
  assert.ok(annotBefore >= 1);
  await page.locator("#pdf-pages-viewport .pdf-annot-item .pdf-annot-del").first().click({ force: true });
  const annotAfter = await page.locator("#pdf-pages-viewport .pdf-annot-item").count();
  assert.equal(annotAfter, annotBefore - 1, "Clicking individual PDF annotation × button must remove only that annotation");

  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="shape"]');
  const pptBefore = await page.locator("#ppt-artboard .ppt-el").count();
  await page.keyboard.press("Delete");
  const pptAfter = await page.locator("#ppt-artboard .ppt-el").count();
  assert.equal(pptAfter, pptBefore - 1, "Pressing Delete in PPT must delete selected element");

  // 13H: Proactive Cloud Update Popup Modal ("检测到升级的时候 要主动给用户弹窗")
  await page.evaluate(() => {
    localStorage.removeItem("airoffice_skipped_update_v1");
    window.AirOfficeApp._promptedUpdateKey = null;
    window.__airNativeDesktop = { isNativeDesktop: true, version: "1.5.0" };
    window.AirOfficeApp.handleUpdateStatus({
      localVersion: "1.5.0",
      hasUpdate: true,
      recommendedKey: "mac-arm64",
      latestManifest: {
        version: "1.6.0",
        buildTimestamp: 1799000001,
        notes: "全新内置本地 SQL 查询台与 .sql 工作台；打开/保存/另存为直觉重构；百万行流式预取丝滑翻页；检测到新版本主动弹窗提醒",
        packages: { "mac-arm64": { name: "AirOffice-Mac-1.6.0-AppleSilicon-arm64.zip", sizeBytes: 4320000 } }
      }
    }, { proactive: true });
  });
  await page.waitForSelector("#universal-modal.open");
  assert.match(await page.locator("#universal-modal-title").innerText(), /1\.6\.0/, "Proactive update popup must open automatically");
  assert.match(await page.locator("#universal-modal-body").innerText(), /v1\.5\.0[\s\S]*v1\.6\.0/, "Update popup must display version transition");
  assert.match(await page.locator("#universal-modal-body").innerText(), /SQL 查询台/, "Update popup must display release notes");
  await page.screenshot({ path: "/tmp/airoffice_v160_update_popup.png" });

  // Clicking "忽略此版本" persists skip so same version won't pop again, while newer 1.7.0 WILL pop!
  await page.click("#btn-upd-skip");
  await page.waitForFunction(() => !document.getElementById("universal-modal")?.classList.contains("open"));
  await page.evaluate(() => {
    window.AirOfficeApp._promptedUpdateKey = null;
    window.AirOfficeApp.handleUpdateStatus({
      localVersion: "1.5.0",
      hasUpdate: true,
      latestManifest: { version: "1.6.0", buildTimestamp: 1799000001, notes: "same" }
    }, { proactive: true });
  });
  assert.equal(await page.locator("#universal-modal.open").count(), 0, "Skipped version must not pop up again");
  await page.evaluate(() => {
    window.AirOfficeApp.handleUpdateStatus({
      localVersion: "1.5.0",
      hasUpdate: true,
      latestManifest: { version: "1.7.0", buildTimestamp: 1799999999, notes: "newer version" }
    }, { proactive: true });
  });
  await page.waitForSelector("#universal-modal.open");
  assert.match(await page.locator("#universal-modal-title").innerText(), /1\.7\.0/, "Newer version after skip must proactively pop up");
  // Test backdrop click closes modal cleanly
  await page.mouse.click(10, 10);
  await page.waitForFunction(() => !document.getElementById("universal-modal")?.classList.contains("open"));
  await page.evaluate(() => { delete window.__airNativeDesktop; });

  /* ==========================================================================
     STAGE 14: v1.7.0 HIGH-FIDELITY MS OFFICE / WPS COMPATIBILITY & ANTI-GARBLE
               (DOCX floating imgs/textboxes/landscape/headers, XLSX styles/dates/
               merges/freeze/charts, PPTX 4:3/master/groups/rotation/tables/charts,
               GBK CSV & Chinese RTF zero-mojibake!)
     ========================================================================== */
  console.log("▶ Stage 14: Testing v1.7.0 Word/Excel/PPT OOXML fidelity & GBK/RTF anti-garble...");

  const tinyPngB64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
  const tinyPngBytes = Uint8Array.from(Buffer.from(tinyPngB64, "base64"));

  // 14A: Rich DOCX (landscape, narrow margins, running header/footer, textbox w/ AlternateContent dedup, floating image, numbered list)
  const richDocxBytes = buildZip([
    {
      name: "word/theme/theme1.xml",
      data: `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="2E74B5"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`
    },
    {
      name: "word/styles.xml",
      data: `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="标题 1"/><w:rPr><w:b/><w:color w:val="2E74B5"/></w:rPr></w:style></w:styles>`
    },
    {
      name: "word/numbering.xml",
      data: `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`
    },
    {
      name: "word/header1.xml",
      data: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>AirOffice 机密审阅页眉</w:t></w:r></w:p></w:hdr>`
    },
    {
      name: "word/footer1.xml",
      data: `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>页脚 · 高保真版式校验</w:t></w:r></w:p></w:ftr>`
    },
    {
      name: "word/_rels/document.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/><Relationship Id="rIdHdr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdFtr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>`
    },
    { name: "word/media/logo.png", data: tinyPngBytes },
    {
      name: "word/document.xml",
      data: `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Office 高保真文档版式实测</w:t></w:r></w:p>
        <w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH><wp:extent cx="1524000" cy="952500"/><wp:wrapSquare wrapText="bothSides"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImg1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r><w:r><w:t>正文围绕右侧浮动插图排版。</w:t></w:r></w:p>
        <w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="3429000" cy="952500"/><a:graphic><a:graphicData><wps:wsp><wps:spPr><a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>文本框独立内容（无重复渲染）</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent><w:p><w:r><w:t>文本框独立内容（无重复渲染）</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>
        <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>第一项自动编号</w:t></w:r></w:p>
        <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>第二项自动编号</w:t></w:r></w:p>
        <w:sectPr><w:headerReference w:type="default" r:id="rIdHdr1"/><w:footerReference w:type="default" r:id="rIdFtr1"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>
      </w:body></w:document>`
    }
  ]);
  const richDocxPath = path.join(TMP_DIR, "rich_v170.docx");
  fs.writeFileSync(richDocxPath, richDocxBytes);
  await fileInp.setInputFiles(richDocxPath);
  await page.waitForSelector("#studio-word.active");
  await page.waitForSelector("#word-editor .docx-textbox");
  assert.equal(await page.locator("#word-paper.page-landscape.margin-narrow").count(), 1, "DOCX landscape & narrow margins must auto-apply to paper");
  assert.equal(await page.locator("#word-editor .docx-textbox").count(), 1, "mc:AlternateContent must render textbox exactly once");
  assert.equal(await page.locator("#word-editor .docx-float-right img").count(), 1, "Floating right-aligned DOCX image must preserve float class");
  assert.equal(await page.locator("#word-editor .docx-running-header").count(), 1, "DOCX running header must render");
  assert.match(await page.locator("#word-editor").innerText(), /1\.\s*第一项自动编号[\s\S]*2\.\s*第二项自动编号/);
  await page.waitForTimeout(240);
  await page.screenshot({ path: "/tmp/airoffice_v170_word_fidelity.png" });

  // 14B: Rich XLSX (merges A1:C1, date 45658->2025-01-01, currency, yellow fill, border, frozen row, custom colWidth, embedded chart drawing)
  const richXlsxBytes = buildZip([
    {
      name: "xl/workbook.xml",
      data: `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="经营看板" sheetId="1" r:id="rId1"/></sheets></workbook>`
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`
    },
    {
      name: "xl/styles.xml",
      data: `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="2"><font><sz val="11"/></font><font><b/><sz val="13"/><color rgb="FF1E3A8A"/></font></fonts>
        <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill></fills>
        <borders count="2"><border/><border><left style="thin"><color rgb="FFD97706"/></left><right style="thin"><color rgb="FFD97706"/></right><top style="thin"><color rgb="FFD97706"/></top><bottom style="medium"><color rgb="FFB45309"/></bottom></border></borders>
        <cellXfs count="4">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
          <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
          <xf numFmtId="14" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyBorder="1"/>
          <xf numFmtId="4" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyBorder="1"/>
        </cellXfs>
      </styleSheet>`
    },
    {
      name: "xl/worksheets/_rels/sheet1.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`
    },
    {
      name: "xl/drawings/drawing1.xml",
      data: `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:row>10</xdr:row></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>`
    },
    {
      name: "xl/drawings/_rels/drawing1.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>`
    },
    {
      name: "xl/charts/chart1.xml",
      data: `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>季度营收趋势</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>320</c:v></c:pt><c:pt idx="1"><c:v>480</c:v></c:pt><c:pt idx="2"><c:v>650</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
    },
    {
      name: "xl/worksheets/sheet1.xml",
      data: `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" state="frozen"/></sheetView></sheetViews>
        <cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="18" customWidth="1"/></cols>
        <sheetData>
          <row r="1" ht="32" customHeight="1"><c r="A1" s="1" t="inlineStr"><is><t>2026 华东区销售报表</t></is></c></row>
          <row r="2"><c r="A2" s="2"><v>45658</v></c><c r="B2" s="3"><v>12850.5</v></c><c r="C2"><f>GETPIVOTDATA("Sales",A1)</f><v>988</v></c></row>
        </sheetData>
        <mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>
        <drawing r:id="rIdDraw1"/>
      </worksheet>`
    }
  ]);
  const richXlsxPath = path.join(TMP_DIR, "rich_v170.xlsx");
  fs.writeFileSync(richXlsxPath, richXlsxBytes);
  await fileInp.setInputFiles(richXlsxPath);
  await page.waitForSelector("#studio-excel.active");
  await page.waitForSelector('#excel-grid-table td[colspan="3"]');
  assert.equal(await page.locator('td[data-r="1"][data-c="0"]').innerText(), "2025-01-01", "Excel date serial 45658 must render formatted date");
  assert.equal(await page.locator('td[data-r="1"][data-c="1"]').innerText(), "12,850.50", "Excel number format must render thousand-separated 2dp");
  assert.equal(await page.locator('td[data-r="1"][data-c="2"]').innerText(), "988", "Excel cachedValue fallback must render instead of #ERR!");
  assert.equal(await page.locator("#excel-grid-table.freeze-row1").count(), 1, "Excel frozen top row must apply");
  assert.equal(await page.locator("#excel-drawings-layer .excel-drawing-card").count(), 1, "Embedded Excel chart drawing must render");
  await page.waitForTimeout(240);
  await page.screenshot({ path: "/tmp/airoffice_v170_excel_fidelity.png" });

  // 14C: Rich 4:3 PPTX (dark gradient master bg, rotated rounded rect, grouped shapes, image, merged table, chart, speaker notes)
  const richPptxBytes = buildZip([
    {
      name: "ppt/presentation.xml",
      data: `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rIdS1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>`
    },
    {
      name: "ppt/_rels/presentation.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`
    },
    {
      name: "ppt/theme/theme1.xml",
      data: `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Air"><a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2></a:clrScheme></a:themeElements></a:theme>`
    },
    {
      name: "ppt/slideMasters/slideMaster1.xml",
      data: `<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="0F172A"/></a:gs><a:gs pos="100000"><a:srgbClr val="1E3A8A"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill></p:bgPr></p:bg><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="342900"/><a:ext cx="8229600" cy="762000"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"/></p:sldMaster>`
    },
    {
      name: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdT1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`
    },
    {
      name: "ppt/slideLayouts/slideLayout1.xml",
      data: `<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="342900"/><a:ext cx="8229600" cy="762000"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldLayout>`
    },
    {
      name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`
    },
    {
      name: "ppt/slides/_rels/slide1.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rIdPic1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/pic1.png"/><Relationship Id="rIdNote1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>`
    },
    { name: "ppt/media/pic1.png", data: tinyPngBytes },
    {
      name: "ppt/notesSlides/notesSlide1.xml",
      data: `<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>演讲者备注：4:3 版式与组合图形完全还原</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`
    },
    {
      name: "ppt/slides/slide1.xml",
      data: `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree>
        <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:rPr sz="3200" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>4:3 高保真 PPTX 组件测试</a:t></a:r></a:p></p:txBody></p:sp>
        <p:sp><p:nvSpPr><p:cNvPr id="3" name="Badge"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="720000"><a:off x="571500" y="1524000"/><a:ext cx="2857500" cy="1143000"/></a:xfrm><a:prstGeom prst="roundRect"/><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></p:spPr><p:txBody><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1800" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:rPr><a:t>旋转12度圆角徽章</a:t></a:r></a:p></p:txBody></p:sp>
        <p:pic><p:nvPicPr><p:cNvPr id="4" name="Logo"/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPic1"/></p:blipFill><p:spPr><a:xfrm><a:off x="6858000" y="1524000"/><a:ext cx="1524000" cy="1143000"/></a:xfrm></p:spPr></p:pic>
        <p:graphicFrame><p:xfrm><a:off x="571500" y="3429000"/><a:ext cx="7620000" cy="2286000"/></p:xfrm><a:graphic><a:graphicData><a:tbl><a:tr h="457200"><a:tc gridSpan="2"><a:txBody><a:p><a:r><a:rPr b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>合并表头（跨两列）</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></a:tcPr></a:tc><a:tc hMerge="1"><a:txBody><a:p/></a:txBody></a:tc></a:tr><a:tr h="457200"><a:tc><a:txBody><a:p><a:r><a:t>华东区</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>¥ 480 万</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
      </p:spTree></p:cSld></p:sld>`
    }
  ]);
  const richPptxPath = path.join(TMP_DIR, "rich_v170.pptx");
  fs.writeFileSync(richPptxPath, richPptxBytes);
  await fileInp.setInputFiles(richPptxPath);
  await page.waitForSelector("#studio-ppt.active");
  await page.waitForSelector("#ppt-artboard .ppt-office-table");
  const artboardHeight = await page.evaluate(() => document.getElementById("ppt-artboard")?.style.height || "");
  assert.equal(artboardHeight, "720px", "4:3 PPTX artboard height must dynamically scale to 720px");
  assert.equal(await page.locator('#ppt-artboard .ppt-office-table td[colspan="2"], #ppt-artboard .ppt-office-table th[colspan="2"]').count(), 1, "Merged PPTX table header colspan=2 must render");
  assert.equal(await page.locator("#ppt-artboard img.ppt-img-el").count(), 1, "Embedded PPTX image must render");
  assert.ok(await page.evaluate(() => [...document.querySelectorAll("#ppt-artboard .ppt-el")].some(el => /rotate\(12deg\)/.test(el.style.transform || ""))), "Rotated PPTX shape must preserve 12deg CSS transform");
  assert.match(await page.locator("#ppt-notes-input").inputValue(), /演讲者备注/);
  await page.waitForTimeout(240);
  await page.screenshot({ path: "/tmp/airoffice_v170_ppt_fidelity.png" });

  // 14D: Anti-Garble GBK Chinese CSV & Chinese GBK RTF import -> ZERO \uFFFD mojibake!
  const gbkCsvPath = path.join(TMP_DIR, "chinese_gbk.csv");
  // GBK bytes for "姓名,部门\r\n张伟,研发\r\n"
  const gbkCsvBytes = Uint8Array.from([
    0xd0, 0xd5, 0xc3, 0xfb, 0x2c, 0xb2, 0xbf, 0xc3, 0xc5, 0x0d, 0x0a,
    0xd5, 0xc5, 0xce, 0xb0, 0x2c, 0xd1, 0xd0, 0xb7, 0xa2, 0x0d, 0x0a
  ]);
  fs.writeFileSync(gbkCsvPath, gbkCsvBytes);
  await fileInp.setInputFiles(gbkCsvPath);
  await page.waitForSelector("#studio-excel.active");
  const gbkGridText = await page.locator("#excel-grid-table").innerText();
  assert.ok(!gbkGridText.includes("\uFFFD"), `GBK CSV must have zero mojibake, got: ${gbkGridText}`);
  assert.match(gbkGridText, /姓名[\s\S]*部门[\s\S]*张伟[\s\S]*研发/);

  const gbkRtfPath = path.join(TMP_DIR, "chinese_gbk.rtf");
  fs.writeFileSync(gbkRtfPath, String.raw`{\rtf1\ansi\ansicpg936{\fonttbl{\f0 SimSun;}}{\*\generator Msftedit;}\uc1\b \'d6\'d0\'ce\'c4\u27979?\'ca\'d4\b0\par}`);
  await fileInp.setInputFiles(gbkRtfPath);
  await page.waitForSelector("#studio-word.active");
  const gbkRtfText = await page.locator("#word-editor").innerText();
  assert.ok(!gbkRtfText.includes("\uFFFD") && !gbkRtfText.includes("SimSun"), `GBK RTF must have zero mojibake or fonttbl leak, got: ${gbkRtfText}`);
  assert.match(gbkRtfText, /中文测试/);

  /* ==========================================================================
     STAGE 15: v1.9.0 FULL MICROSOFT EXCEL & WORD CORE CAPABILITIES E2E
               (115+ formulas, cross-sheet refs, formula autocomplete + fx,
               Name Box jump, smart fill Ctrl+D, Format Painter, AutoFilter,
               Conditional Formatting, Data Validation, Comments, Hyperlinks,
               Multi-Level Sort, Context Menus; Word direct Font/Size/A+/A-,
               GB/T 9704 style gallery, Paragraph Setup, Columns, Ruler, ¶,
               Custom Table + Merge/Split/Shading, Track Changes, Footnotes,
               Bookmarks, Symbols, Custom Watermark, Text Box!)
     ========================================================================== */
  console.log("▶ Stage 15: Testing v1.9.0 Excel & Word full Office feature parity...");

  // 15A: Excel Name Box, fx Catalog, Formula Autocomplete, Cross-Sheet Refs & Wildcards, Smart Fill Ctrl+D
  await page.click("#nav-excel");
  await page.waitForSelector("#studio-excel.active");
  await page.click("#excel-btn-add-sheet");
  await page.waitForTimeout(80);
  await page.evaluate(() => {
    const s = window.AirOfficeApp.getExcelStudio?.() || null;
  });

  // Populate active sheet cleanly and verify Name Box jump & live formula autocomplete
  await page.fill("#excel-coord-box", "A1");
  await page.locator("#excel-coord-box").press("Enter");
  await page.fill("#excel-formula-input", "部门");
  await page.locator("#excel-formula-input").press("Enter");
  await page.fill("#excel-coord-box", "B1");
  await page.locator("#excel-coord-box").press("Enter");
  await page.fill("#excel-formula-input", "销售额");
  await page.locator("#excel-formula-input").press("Enter");
  await page.fill("#excel-coord-box", "C1");
  await page.locator("#excel-coord-box").press("Enter");
  await page.fill("#excel-formula-input", "状态");
  await page.locator("#excel-formula-input").press("Enter");

  await page.fill("#excel-coord-box", "A2");
  await page.locator("#excel-coord-box").press("Enter");
  await page.fill("#excel-formula-input", "华东研发");
  await page.locator("#excel-formula-input").press("Enter");
  await page.fill("#excel-formula-input", "华北市场");
  await page.locator("#excel-formula-input").press("Enter");
  await page.fill("#excel-formula-input", "华东交付");
  await page.locator("#excel-formula-input").press("Enter");

  await page.fill("#excel-coord-box", "B2");
  await page.locator("#excel-coord-box").press("Enter");
  await page.fill("#excel-formula-input", "1200");
  await page.locator("#excel-formula-input").press("Enter");
  await page.fill("#excel-formula-input", "800");
  await page.locator("#excel-formula-input").press("Enter");
  await page.fill("#excel-formula-input", "1500");
  await page.locator("#excel-formula-input").press("Enter");

  // Formula autocomplete test: type =SUMIF and press Tab -> completes =SUMIF(
  await page.fill("#excel-coord-box", "B5");
  await page.locator("#excel-coord-box").press("Enter");
  await page.locator("#excel-formula-input").fill("=SUMIF");
  await page.waitForSelector("#excel-fn-autocomplete.open .excel-fn-ac-item");
  await page.locator("#excel-formula-input").press("Tab");
  assert.match(await page.locator("#excel-formula-input").inputValue(), /^=SUMIF\(/, "Formula autocomplete Tab must complete function");
  await page.fill("#excel-formula-input", '=SUMIF(A2:A4,"华东*",B2:B4)');
  await page.locator("#excel-formula-input").press("Enter");
  assert.equal(await page.locator('td[data-r="4"][data-c="1"]').innerText(), "2700", "Wildcard SUMIF must calculate 1200+1500=2700");

  // fx Function Catalog modal opens with 100+ functions
  await page.click("#excel-fx-btn");
  await page.waitForSelector("#universal-modal.open #fn-cat-search");
  await page.fill("#fn-cat-search", "XLOOKUP");
  assert.match(await page.locator("#fn-cat-list").innerText(), /XLOOKUP/);
  await page.click("#universal-modal-cancel");

  // Smart Fill Ctrl+D with formula reference shifting (D2 =B2*2 -> fill down D2:D4)
  await page.fill("#excel-coord-box", "D2");
  await page.locator("#excel-coord-box").press("Enter");
  await page.fill("#excel-formula-input", "=B2*2");
  await page.locator("#excel-formula-input").press("Enter");
  await page.fill("#excel-coord-box", "D2:D4");
  await page.locator("#excel-coord-box").press("Enter");
  await page.keyboard.press("Control+d");
  assert.equal(await page.locator('td[data-r="3"][data-c="3"]').innerText(), "3000", "Ctrl+D must shift =B2*2 to =B4*2 => 3000");
  // Fill handle must be present on selection bottom-right cell
  assert.equal(await page.locator("#excel-grid-table .excel-fill-handle").count(), 1, "Smart fill handle must render on selection corner");

  // Show Formulas toggle & Gridlines toggle
  await clickMenu(page, "dd-excel-view", "#excel-btn-show-formulas");
  assert.match(await page.locator('td[data-r="3"][data-c="3"]').innerText(), /=B4\*2/, "Show Formulas mode must display raw formula");
  await clickMenu(page, "dd-excel-view", "#excel-btn-show-formulas");
  await clickMenu(page, "dd-excel-view", "#excel-btn-gridlines");
  assert.equal(await page.locator("#excel-grid-table.no-gridlines").count(), 1, "Hide gridlines toggle must add .no-gridlines");
  await clickMenu(page, "dd-excel-view", "#excel-btn-gridlines");

  // AutoFilter on header row + column filter popover!
  await page.fill("#excel-coord-box", "A1");
  await page.locator("#excel-coord-box").press("Enter");
  await clickMenu(page, "dd-excel-data", "#excel-btn-autofilter");
  await page.waitForSelector('#excel-grid-table .excel-af-btn[data-af-col="0"]');
  await page.click('#excel-grid-table .excel-af-btn[data-af-col="0"]');
  await page.waitForSelector("#excel-filter-popover #af-apply-btn");
  await page.click("#af-apply-btn");
  await clickMenu(page, "dd-excel-data", "#excel-btn-autofilter");

  // Data Validation Dropdown + inline picker selection!
  await page.fill("#excel-coord-box", "C2");
  await page.locator("#excel-coord-box").press("Enter");
  await clickMenu(page, "dd-excel-data", "#excel-btn-validation");
  await page.waitForSelector("#universal-modal.open #dv-options");
  await page.click("#universal-modal-confirm");
  await page.waitForSelector('#excel-grid-table .excel-dv-btn[data-dv-r="1"][data-dv-c="2"]');
  await page.click('#excel-grid-table .excel-dv-btn[data-dv-r="1"][data-dv-c="2"]');
  await page.waitForSelector('#excel-filter-popover .dv-picker-item[data-dv-val="已完成"]');
  await page.click('#excel-filter-popover .dv-picker-item[data-dv-val="已完成"]');
  assert.match(await page.locator('td[data-r="1"][data-c="2"]').innerText(), /已完成/);

  // Cell Comment & Hyperlink
  await page.fill("#excel-coord-box", "A2");
  await page.locator("#excel-coord-box").press("Enter");
  await clickMenu(page, "dd-excel-data", "#excel-btn-comment");
  await page.waitForSelector("#universal-modal.open #cell-comment-inp");
  await page.fill("#cell-comment-inp", "华东大区已核验");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator('td[data-r="1"][data-c="0"] .excel-comment-mark').count(), 1, "Comment red corner triangle must render");

  await page.fill("#excel-coord-box", "E2");
  await page.locator("#excel-coord-box").press("Enter");
  await clickMenu(page, "dd-excel-data", "#excel-btn-hyperlink");
  await page.waitForSelector("#universal-modal.open #hl-url-inp");
  await page.fill("#hl-text-inp", "官网");
  await page.fill("#hl-url-inp", "https://airoffice.example");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator('td[data-r="1"][data-c="4"] a.cell-hyperlink').count(), 1, "Cell hyperlink <a> must render");

  // Conditional Formatting Modal
  await page.fill("#excel-coord-box", "B2:B4");
  await page.locator("#excel-coord-box").press("Enter");
  await clickMenu(page, "dd-excel-fmt", "#excel-btn-condfmt");
  await page.waitForSelector("#universal-modal.open #cf-v1");
  await page.fill("#cf-v1", "1000");
  await page.click("#universal-modal-confirm");
  const cfBg = await page.evaluate(() => document.querySelector('td[data-r="1"][data-c="1"]')?.style.background || "");
  assert.ok(cfBg.length > 0, "Conditional formatting rule (>1000) must highlight cell B2 (1200)");

  // Multi-Level Sort & Context Menu
  await clickMenu(page, "dd-excel-data", "#excel-btn-multi-sort");
  await page.waitForSelector("#universal-modal.open #ms-c1");
  await page.click("#universal-modal-confirm");

  await page.locator('td[data-r="1"][data-c="0"]').click({ button: "right" });
  await page.waitForSelector("#excel-context-menu .air-ctx-item");
  await page.keyboard.press("Escape");

  // Sheet Tab Right-Click Context Menu -> Duplicate Sheet
  const tabsBefore = await page.locator("#excel-sheet-tabs .sheet-tab").count();
  await page.locator("#excel-sheet-tabs .sheet-tab").last().click({ button: "right" });
  await page.waitForSelector("#excel-context-menu .air-ctx-item");
  await page.locator('#excel-context-menu .air-ctx-item', { hasText: "复制工作表" }).click();
  assert.equal(await page.locator("#excel-sheet-tabs .sheet-tab").count(), tabsBefore + 1, "Duplicate sheet from context menu must add a tab");

  // 15B: Word v1.9.0 Full Core Capabilities
  await page.click("#nav-templates");
  await page.click("#tpl-card-w_swiss_memo");
  await page.waitForSelector("#studio-word.active");

  // Direct main-toolbar Office Font selector has 60+ canonical fonts including GB/T 9704 Founder fonts!
  const fontCount = await page.evaluate(() => document.getElementById("word-font-select")?.options.length || 0);
  assert.ok(fontCount >= 60, `Expected 60+ Office fonts in Word toolbar, got ${fontCount}`);
  await page.selectOption("#word-font-select", "FZXiaoBiaoSong-B05S");
  await page.click("#word-btn-font-inc");
  await page.click("#word-btn-font-dec");

  // GB/T 9704 Style Preset + Multi-Column + CM Ruler + Formatting Marks ¶
  await page.click('[data-dropdown-toggle="dd-word-typo"]');
  await page.waitForSelector("#dd-word-typo.open #word-style-preset-select", { state: "visible" });
  await page.selectOption("#word-style-preset-select", "gbt9704-body");
  assert.equal(await page.locator("#word-paper.margin-gbt9704").count(), 1, "GB/T 9704 preset must apply official document margins");
  await page.selectOption("#word-columns-select", "2");
  assert.equal(await page.locator("#word-editor.word-columns-2").count(), 1, "2-column layout must apply");
  await page.selectOption("#word-columns-select", "1");
  await page.click("#word-btn-ruler");
  assert.ok(await page.locator("#word-ruler-bar").isVisible(), "CM ruler must become visible");
  await clickMenu(page, "dd-word-typo", "#word-btn-pilcrow");
  assert.equal(await page.locator("#word-editor.show-pilcrow").count(), 1, "Pilcrow ¶ formatting marks must toggle on");
  await clickMenu(page, "dd-word-typo", "#word-btn-pilcrow");

  // Paragraph Setup Modal
  await clickMenu(page, "dd-word-typo", "#word-btn-para-setup");
  await page.waitForSelector("#universal-modal.open #para-before");
  await page.fill("#para-before", "12");
  await page.click("#universal-modal-confirm");

  // Custom Table Modal + Merge + Split + Row Above + Col Left + Del Col
  await clickMenu(page, "dd-word-insert", "#word-btn-custom-table");
  await page.waitForSelector("#universal-modal.open #ctbl-rows");
  await page.fill("#ctbl-rows", "3");
  await page.fill("#ctbl-cols", "3");
  await page.click("#universal-modal-confirm");
  await page.waitForSelector("#word-table-quickbar.open");
  await page.click("#word-editor table tbody td");
  await page.click("#word-tbl-merge");
  assert.equal(await page.locator('#word-editor table td[colspan="2"]').count(), 1, "Table cell merge must set colspan=2");
  await page.click("#word-tbl-split");
  assert.equal(await page.locator('#word-editor table td[colspan="2"]').count(), 0, "Table cell split must restore columns");
  await page.click("#word-tbl-add-row-above");
  await page.click("#word-tbl-add-col-left");
  await page.click("#word-tbl-del-col");

  // Footnote [1] + Bookmark + Special Symbol + TextBox + Custom Watermark
  await clickMenu(page, "dd-word-insert", "#word-btn-footnote");
  await page.waitForSelector("#universal-modal.open #fn-text-inp");
  await page.fill("#fn-text-inp", "数据来源：AirOffice v1.9.0 全功能实测报告");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator("#word-editor section.word-footnotes li").count(), 1, "Footnote section must render at bottom");

  await clickMenu(page, "dd-word-insert", "#word-btn-bookmark");
  await page.waitForSelector("#universal-modal.open #bm-name-inp");
  await page.fill("#bm-name-inp", "关键结论");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator('#word-editor .word-bookmark[data-bookmark="关键结论"]').count(), 1, "Bookmark must insert cleanly");

  await clickMenu(page, "dd-word-insert", "#word-btn-symbol");
  await page.waitForSelector('#universal-modal.open .sym-pick-btn[data-sym="±"]');
  await page.click('.sym-pick-btn[data-sym="±"]');
  assert.match(await page.locator("#word-editor").innerText(), /±/);

  await clickMenu(page, "dd-word-insert", "#word-btn-textbox");
  assert.equal(await page.locator("#word-editor .word-textbox").count(), 1, "TextBox must insert cleanly");

  await clickMenu(page, "dd-word-insert", "#word-btn-watermark-custom");
  await page.waitForSelector("#universal-modal.open #wm-text");
  await page.fill("#wm-text", "v1.9.0 机密审阅");
  await page.click("#universal-modal-confirm");
  assert.match(await page.locator("#word-watermark-layer").innerText(), /v1\.9\.0 机密审阅/);

  // Track Changes Revision Mode + Accept All
  await clickMenu(page, "dd-word-tools", "#word-btn-track-changes");
  await page.click("#word-editor p");
  await page.keyboard.type("修订新增词");
  assert.ok(await page.locator("#word-editor ins.word-rev-ins").count() >= 1, "Track Changes typing must wrap insertions in <ins>");
  await clickMenu(page, "dd-word-tools", "#word-btn-accept-all");
  assert.equal(await page.locator("#word-editor ins.word-rev-ins").count(), 0, "Accept All Revisions must unwrap all <ins>");
  await clickMenu(page, "dd-word-tools", "#word-btn-track-changes");

  // Word Right-Click Context Menu
  await page.locator("#word-editor p").first().click({ button: "right" });
  await page.waitForSelector("#word-context-menu .air-ctx-item");
  await page.keyboard.press("Escape");

  // 16. v1.10.0 World-Class Multi-Tab System (Groups, Hover Preview, Split View, Vertical Rail, MRU Switcher, Inline Rename, Selective Reopen, Safe Bulk Close)
  console.log("[E2E] 16/16 Testing v1.10.0 Multi-Tab Best Practices (Color Groups, Hover Card, Split View, Vertical Sidebar, MRU Switcher, Inline Rename, Disambiguation & Bulk Close Guard)...");

  // Create 2 fresh tabs with distinct content + 1 duplicate title to verify disambiguation
  await clickMenu(page, "dd-tab-new", '[data-blank-module="word"]');
  await page.waitForSelector("#studio-word.active");
  await page.fill("#doc-title-input", "对比合同A");
  await page.dispatchEvent("#doc-title-input", "input");
  await page.click("#word-editor");
  await page.keyboard.type("甲方合同核心条款v1.10");

  await clickMenu(page, "dd-tab-new", '[data-blank-module="excel"]');
  await page.waitForSelector("#studio-excel.active");
  await page.fill("#doc-title-input", "对比合同A"); // duplicate title -> triggers disambiguation suffix!
  await page.dispatchEvent("#doc-title-input", "input");
  // Verify duplicate-name disambiguation rendered on the tab strip
  assert.ok((await page.locator("#doc-tab-list .doc-tab-disambig").count()) >= 2, "Duplicate-titled tabs must show automatic disambiguation suffixes");

  // Inline Double-Click Tab Rename
  const activeTabEl = page.locator("#doc-tab-list .doc-tab.active");
  await activeTabEl.dblclick();
  await page.waitForSelector("#doc-tab-list .doc-tab-rename-input");
  await page.fill("#doc-tab-list .doc-tab-rename-input", "财务预算表B");
  await page.keyboard.press("Enter");
  assert.match(await page.locator("#doc-tab-list .doc-tab.active .doc-tab-title").innerText(), /财务预算表B/);
  assert.equal(await page.locator("#doc-title-input").inputValue(), "财务预算表B");

  // Collapsible Color Tab Group via right-click context menu
  await page.locator("#doc-tab-list .doc-tab.active").click({ button: "right" });
  await page.waitForSelector('#tab-context-menu.open [data-ctx-act="new-group"]');
  await page.click('#tab-context-menu [data-ctx-act="new-group"]');
  await page.waitForSelector("#universal-modal.open #tab-group-name-input");
  await page.fill("#tab-group-name-input", "Q4 审阅组");
  await page.click('.tab-group-swatch[data-swatch-color="emerald"]');
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator('#doc-tab-list .doc-tab-group-pill[data-group-color="emerald"]').count(), 1, "Emerald color group pill must appear");
  assert.ok((await page.locator("#doc-tab-list .doc-tab.in-group").count()) >= 1, "Grouped tab must carry .in-group styling");

  // Collapse & Expand Group Pill
  await page.click('#doc-tab-list .doc-tab-group-pill[data-group-color="emerald"]');
  assert.equal(await page.locator('#doc-tab-list .doc-tab-group-pill.collapsed').count(), 1, "Clicking group pill must collapse group");
  assert.equal(await page.locator("#doc-tab-list .doc-tab.in-group").count(), 0, "Collapsed group must hide member tabs from strip");
  await page.click('#doc-tab-list .doc-tab-group-pill.collapsed');
  assert.ok((await page.locator("#doc-tab-list .doc-tab.in-group").count()) >= 1, "Clicking collapsed pill again must expand group");

  // Rich Live Hover Preview Card
  const firstTabEl = page.locator("#doc-tab-list .doc-tab").first();
  await firstTabEl.hover();
  await page.waitForSelector("#tab-hover-preview.open", { timeout: 2500 });
  assert.ok((await page.locator("#tab-hover-preview .thp-title").innerText()).trim().length > 0, "Hover preview card must show full tab title");
  await page.mouse.move(10, 10);
  await page.waitForFunction(() => !document.getElementById("tab-hover-preview")?.classList.contains("open"));

  // Side-by-Side Split View Comparison + Sync Scroll + Swap + Close
  await page.click("#tab-btn-split");
  await page.waitForSelector("#workspace-body.split-open #tab-split-body");
  assert.equal(await page.locator("#tab-btn-split.active").count(), 1, "Split button must highlight active");
  await page.click("#tab-split-sync-scroll");
  assert.equal(await page.locator("#tab-split-sync-scroll.active").count(), 1, "Sync scroll toggle must activate");
  const titleBeforeSwap = await page.locator("#doc-title-input").inputValue();
  await page.click("#tab-split-swap");
  await page.waitForTimeout(100);
  const titleAfterSwap = await page.locator("#doc-title-input").inputValue();
  assert.notEqual(titleAfterSwap, titleBeforeSwap, "Swap button must switch right comparison tab into active editable left studio");
  await page.click("#tab-split-close");
  assert.equal(await page.locator("#workspace-body.split-open").count(), 0, "Close split button must close companion pane");

  // Switch Horizontal Top Strip <-> Vertical Left Sidebar Rail + Inline Filter
  await page.click("#tab-btn-layout");
  assert.equal(await page.locator("#workspace-stage.tabs-vertical").count(), 1, "Layout toggle must enable Arc/Edge vertical sidebar tab mode");
  await page.fill("#doc-tab-vertical-search", "财务预算表B");
  assert.equal(await page.locator("#doc-tab-list .doc-tab").count(), 1, "Vertical tab search must live-filter tabs");
  await page.fill("#doc-tab-vertical-search", "");
  await page.click("#tab-btn-layout");
  assert.equal(await page.locator("#workspace-stage.tabs-vertical").count(), 0, "Clicking layout toggle again must restore horizontal capsule strip");

  // MRU Quick Tab Switcher (Alt+Q) + Instant Previous-Tab Bounce (Alt+`)
  const titleBeforeMru = await page.locator("#doc-title-input").inputValue();
  await page.keyboard.press("Alt+q");
  await page.waitForSelector("#tab-switcher-modal.open .tab-switcher-row.selected");
  await page.keyboard.press("Enter");
  await page.waitForTimeout(80);
  const titleAfterMru = await page.locator("#doc-title-input").inputValue();
  assert.notEqual(titleAfterMru, titleBeforeMru, "MRU switcher pre-selected Enter must jump to previous MRU tab");
  await page.keyboard.press("Alt+Backquote");
  await page.waitForTimeout(80);
  assert.equal(await page.locator("#doc-title-input").inputValue(), titleBeforeMru, "Alt+` must bounce back to immediately previous tab");

  // Group Right-Click -> Ungroup (keeps tabs intact)
  await page.locator('#doc-tab-list .doc-tab-group-pill').first().click({ button: "right" });
  await page.waitForSelector('#tab-context-menu.open [data-ctx-act="group-ungroup"]');
  await page.click('#tab-context-menu [data-ctx-act="group-ungroup"]');
  assert.equal(await page.locator("#doc-tab-list .doc-tab-group-pill").count(), 0, "Ungrouping must remove group pill while preserving tabs");

  // Selective Closed-Tab Restore via Enhanced Overview Menu
  const countBeforeClose = await page.locator("#doc-tab-list .doc-tab").count();
  await page.click("#doc-tab-list .doc-tab.active .doc-tab-close");
  // If dirty modal popped up, discard cleanly
  if (await page.locator("#universal-modal.open #tab-close-discard").count()) {
    await page.click("#tab-close-discard");
  }
  assert.equal(await page.locator("#doc-tab-list .doc-tab").count(), countBeforeClose - 1);
  await page.click("#tab-btn-list");
  await page.waitForSelector("#dd-tab-list.open #tab-overview-closed-list .is-closed-item");
  await page.click("#tab-overview-closed-list .is-closed-item >> nth=0");
  assert.equal(await page.locator("#doc-tab-list .doc-tab").count(), countBeforeClose, "Clicking a specific recently closed tab in Overview must restore it");

  // Safe Bulk Close Unsaved-Changes Guard
  await page.locator("#doc-tab-list .doc-tab.active").click({ button: "right" });
  await page.waitForSelector('#tab-context-menu.open [data-ctx-act="close-others"]');
  await page.click('#tab-context-menu [data-ctx-act="close-others"]');
  if (await page.locator("#universal-modal.open #batch-close-cancel").count()) {
    await page.click("#batch-close-cancel");
  }

  /* ==========================================================================
     STAGE 17: v1.11.0 DEDICATED MD & JSON LEFT-RAIL STUDIOS + BEST-IN-CLASS
               HIGHLIGHTS ACROSS ALL 6 STUDIOS (Typora / Obsidian / Notion /
               JSON Crack / Airtable / Keynote / Figma / Gamma / PDF Expert / UPDF)
     ========================================================================== */
  console.log("▶ Stage 17: Testing v1.11.0 dedicated MD & JSON rails + 6-studio highlights...");

  // 17A: Dedicated AirMD Left-Rail Tab (#nav-md) + Fresh MD Starter
  await page.click("#nav-md");
  await page.waitForSelector("#studio-word.active.studio-mode-md");
  assert.equal(await page.locator("#nav-md.active").count(), 1, "MD left-rail button must highlight active");
  assert.equal((await page.locator("#active-module-pill").innerText()).trim(), "MD", "Top pill must display MD");
  assert.equal(await page.locator("#word-md-quickbar.open").count(), 1, "AirMD quickbar must open automatically");
  // Open a fresh MD starter tab via the + New dropdown to verify Frontmatter, Obsidian Callouts & GFM tasks
  await clickMenu(page, "dd-tab-new", '[data-blank-module="md"]');
  await page.waitForSelector("#studio-word.active.studio-mode-md");
  assert.ok((await page.locator("#word-editor .md-frontmatter-card").count()) >= 1, "YAML Frontmatter card must render");
  assert.ok((await page.locator("#word-editor .md-callout").count()) >= 1, "Obsidian Callout card must render");
  assert.ok((await page.locator("#md-read-badge").innerText()).includes("阅读"), "Reading time badge must populate");

  // Interactive GFM Checkbox click -> syncs back to Markdown source!
  const firstMdCheck = page.locator("#word-editor input.md-task-checkbox").first();
  if (await firstMdCheck.count()) {
    const wasChecked = await firstMdCheck.isChecked();
    await firstMdCheck.click();
    await page.waitForTimeout(60);
    const updatedMdSrc = await page.locator("#word-md-source").inputValue();
    assert.ok(wasChecked ? updatedMdSrc.includes("- [ ]") : updatedMdSrc.includes("- [x]"), "Clicking MD preview checkbox must live-sync back to source");
  }
  await clickMenu(page, "dd-md-insert", '[data-md-snippet="callout"]');
  assert.ok((await page.locator("#word-md-source").inputValue()).includes("[!TIP]"), "MD callout snippet must insert [!TIP]");
  await page.click("#md-btn-focus");
  assert.equal(await page.locator("#word-paper.focus-para-mode").count(), 1, "Typora focus paragraph mode must toggle on");
  await page.click("#md-btn-focus");
  await clickMenu(page, "dd-md-tools", "#md-btn-export-html");
  const mdHtmlExp = await page.evaluate(() => window.__lastExport);
  assert.ok(mdHtmlExp && mdHtmlExp.filename.endsWith(".html"), "Export standalone MD HTML must trigger .html download");

  // 17B: Dedicated AirJSON Left-Rail Tab (#nav-json) + Fresh JSON Starter
  await page.click("#nav-json");
  await page.waitForSelector("#studio-word.active.studio-mode-json");
  assert.equal(await page.locator("#nav-json.active").count(), 1, "JSON left-rail button must highlight active");
  assert.equal((await page.locator("#active-module-pill").innerText()).trim(), "JSON", "Top pill must display JSON");
  assert.equal(await page.locator("#word-json-quickbar.open").count(), 1, "AirJSON quickbar must open automatically");
  await clickMenu(page, "dd-tab-new", '[data-blank-module="json"]');
  await page.waitForSelector("#studio-word.active.studio-mode-json");

  // Live JSONPath Query
  await page.fill("#json-query-input", "$.features[*].name");
  await page.waitForSelector("#json-query-result-bar", { state: "visible" });
  assert.match(await page.locator("#json-query-result-pre").innerText(), /JSONPath 实时查询/, "JSONPath query must extract matching feature names");
  await page.click("#json-query-close");

  // Smart Broken-JSON Auto-Repair
  await page.fill("#word-md-source", "{ name: 'AirOffice', version: '1.12.0', offline: True, trailing: [1, 2,], }");
  await page.locator("#word-md-source").dispatchEvent("input");
  await page.click("#json-btn-repair");
  const repairedSrc = await page.locator("#word-md-source").inputValue();
  const parsedRepaired = JSON.parse(repairedSrc);
  assert.equal(parsedRepaired.name, "AirOffice");
  assert.equal(parsedRepaired.offline, true);

  // CodeGen Modal (TypeScript -> Go -> Python -> JSON Schema)
  await clickMenu(page, "dd-json-codegen", '[data-json-codegen="ts"]');
  await page.waitForSelector("#universal-modal.open #cg-code-pre");
  assert.match(await page.locator("#cg-code-pre").innerText(), /export interface/, "TS codegen must output interface");
  await page.click('[data-cg-lang="go"]');
  assert.match(await page.locator("#cg-code-pre").innerText(), /type .* struct/, "Go codegen must output struct");
  await page.click('[data-cg-lang="python"]');
  assert.match(await page.locator("#cg-code-pre").innerText(), /@dataclass/, "Python codegen must output dataclass");
  await page.click('[data-cg-lang="schema"]');
  assert.match(await page.locator("#cg-code-pre").innerText(), /2020-12\/schema/, "Schema codegen must output Draft 2020-12");
  await page.click("#universal-modal-close");

  // Semantic JSON Diff Modal
  await clickMenu(page, "dd-json-tools", "#json-btn-diff");
  await page.waitForSelector("#universal-modal.open #jdiff-right");
  await page.fill("#jdiff-right", '{"name":"AirOffice Pro","version":"1.12.0","offline":true,"extra":99}');
  await page.click("#jdiff-run-btn");
  assert.ok((await page.locator("#jdiff-results .jdiff-row").count()) >= 2, "Semantic JSON diff must render change rows");
  await page.click("#universal-modal-close");

  // Format Converter (JSON -> YAML)
  await clickMenu(page, "dd-json-convert", '[data-json-convert="yaml"]');
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "yaml", "JSON -> YAML must switch kind to yaml");

  // 17C: AirDoc (Word) Notion-Style / Slash Command Menu & Callout
  await page.click("#nav-word");
  await page.waitForSelector("#studio-word.active.studio-mode-word");
  await clickMenu(page, "dd-word-insert", "#word-btn-callout");
  assert.ok((await page.locator("#word-editor .md-callout").count()) >= 1, "Word callout button must insert callout card");
  // Trigger Notion '/' slash menu inside Word editor
  await page.evaluate(() => {
    const ed = document.getElementById("word-editor");
    const p = document.createElement("p");
    const tn = document.createTextNode("/callout");
    p.appendChild(tn);
    ed.appendChild(p);
    const range = document.createRange();
    range.setStart(tn, tn.length);
    range.collapse(true);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    ed.dispatchEvent(new KeyboardEvent("keyup", { key: "t", bubbles: true }));
  });
  await page.waitForSelector("#word-slash-menu.open .slash-item");
  await page.click("#word-slash-menu .slash-item >> nth=0");
  await page.waitForFunction(() => !document.getElementById("word-slash-menu")?.classList.contains("open"));

  // 17D: AirSheet (Excel) Live Clickable Selection Summary + Drop Empty Rows + Copy Markdown Table
  await page.click("#nav-excel");
  await page.waitForSelector("#studio-excel.active");
  await page.evaluate(() => {
    window.AirOfficeApp.createBlankDocument("excel");
  });
  await page.waitForSelector("#studio-excel.active");
  await page.evaluate(() => {
    const sh = window.AirOfficeApp.getStudio("excel").currentSheet();
    sh.cells = {
      "0,0": { raw: "部门", value: "部门", bold: true },
      "0,1": { raw: "营收", value: "营收", bold: true },
      "1,0": { raw: "华东", value: "华东" },
      "1,1": { raw: "100", value: 100 },
      "3,0": { raw: "华南", value: "华南" },
      "3,1": { raw: "300", value: 300 }
    };
    const xl = window.AirOfficeApp.getStudio("excel");
    xl.state.selection = { r1: 1, c1: 1, r2: 3, c2: 1 };
    xl.state.activeCell = { r: 1, c: 1 };
    xl.recalcAndRender();
  });
  await page.waitForSelector("#excel-selection-summary .xl-sum-pill");
  const sumStripText = await page.locator("#excel-selection-summary").innerText();
  assert.match(sumStripText, /求和[\s\S]*400/, `Selection summary strip must compute Sum=400, got: ${sumStripText}`);
  await page.click("#excel-selection-summary .xl-sum-pill >> nth=0");
  await clickMenu(page, "dd-excel-data", "#excel-btn-drop-empty-rows");
  const row2AfterDrop = await page.evaluate(() => window.AirOfficeApp.getStudio("excel").currentSheet().cells["2,0"]?.raw);
  assert.equal(row2AfterDrop, "华南", "Drop empty rows must shift row 3 ('华南') up to row 2");
  await clickMenu(page, "dd-excel-data", "#excel-btn-copy-md-table");
  const copiedMdTbl = await page.evaluate(() => window.AirOfficeApp.getStudio("excel")._lastCopiedMarkdown || "");
  assert.match(copiedMdTbl, /\| --- \|/, "Copy selection as Markdown table must produce valid GFM pipe table");

  // 17E: AirSlide (PPT) Grid Sorter, Smart Diagrams (Timeline/Steps/Compare), Lock, Keynote Presenter Console
  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="timeline"]');
  assert.ok((await page.locator("#ppt-artboard .ppt-diagram-timeline").count()) >= 1, "Gamma Smart Timeline must render on slide");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="steps"]');
  assert.ok((await page.locator("#ppt-artboard .ppt-diagram-steps").count()) >= 1, "Pitch Steps diagram must render on slide");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="compare"]');
  assert.ok((await page.locator("#ppt-artboard .ppt-diagram-compare").count()) >= 1, "Compare card must render on slide");

  // Element Lock/Unlock in inspector
  await page.click("#ppt-insp-lock");
  assert.ok((await page.locator("#ppt-artboard .ppt-el.locked").count()) >= 1, "Lock button must lock selected element");
  await page.click("#ppt-insp-lock");
  assert.equal(await page.locator("#ppt-artboard .ppt-el.locked").count(), 0, "Clicking lock again must unlock element");

  // Visual Slide Sorter Grid Modal
  await page.click("#ppt-btn-grid");
  await page.waitForSelector("#universal-modal.open #ppt-sorter-grid .ppt-sorter-card");
  const gridBefore = await page.locator("#ppt-sorter-grid .ppt-sorter-card").count();
  await page.click("#ppt-grid-add-blank");
  assert.equal(await page.locator("#ppt-sorter-grid .ppt-sorter-card").count(), gridBefore + 1, "Adding blank slide inside grid sorter must increase count");
  await page.click("#universal-modal-close");

  // Transition select + Keynote Presenter Console (Timer, Notes, Blackout, Exit)
  await page.click("#ppt-btn-present");
  await page.waitForSelector("#ppt-presenter-overlay.active");
  assert.match(await page.locator("#ppt-present-timer").innerText(), /^\d{2}:\d{2}$/, "Presenter timer must show MM:SS");
  await page.click("#ppt-present-notes-btn");
  await page.waitForSelector("#ppt-presenter-notes-pop", { state: "visible" });
  await page.click("#ppt-present-blackout-btn");
  await page.waitForSelector("#ppt-presenter-blackout", { state: "visible" });
  await page.click("#ppt-present-blackout-btn");
  await page.click("#ppt-present-exit");
  await page.waitForFunction(() => !document.getElementById("ppt-presenter-overlay")?.classList.contains("active"));

  // 17F: AirPDF Eye-Care Reading Modes (Night/Sepia), Two-Page Spread, Page Organizer Grid, Executive Stamps & Annotations Jump
  await page.click("#nav-pdf");
  await page.waitForSelector("#studio-pdf.active");
  await clickMenu(page, "dd-pdf-read", '[data-pdf-readmode="night"]');
  assert.equal(await page.locator("#studio-pdf.pdf-read-night").count(), 1, "PDF Night Invert eye-care mode must activate");
  await clickMenu(page, "dd-pdf-read", '[data-pdf-readmode="sepia"]');
  assert.equal(await page.locator("#studio-pdf.pdf-read-sepia").count(), 1, "PDF Sepia eye-care mode must activate");
  await clickMenu(page, "dd-pdf-read", '[data-pdf-readmode="normal"]');
  await clickMenu(page, "dd-pdf-read", "#pdf-btn-two-page");
  assert.equal(await page.locator("#pdf-pages-viewport.pdf-two-page").count(), 1, "PDF Two-Page Spread must activate");
  await clickMenu(page, "dd-pdf-read", "#pdf-btn-two-page");

  // Preset Executive Stamp + Clickable Annotations Summary Jump List
  await clickMenu(page, "dd-pdf-annot", '[data-pdf-stamp="approved"]');
  assert.ok((await page.locator("#pdf-pages-viewport .pdf-preset-stamp").count()) >= 1, "Approved executive stamp must appear on PDF page");
  await page.click("#pdf-btn-toggle-inspector");
  assert.ok((await page.locator("#pdf-inspector-content .pdf-annot-jump").count()) >= 1, "PDF inspector must render clickable annotations summary list");
  await page.click("#pdf-inspector-content .pdf-annot-jump >> nth=0");

  // Visual Page Organizer Grid Modal
  await clickMenu(page, "dd-pdf-page", "#pdf-btn-organizer");
  await page.waitForSelector("#universal-modal.open #pdf-org-grid .pdf-org-card");
  const orgBefore = await page.locator("#pdf-org-grid .pdf-org-card").count();
  await page.click('#pdf-org-grid [data-org-act="dup"] >> nth=0');
  assert.equal(await page.locator("#pdf-org-grid .pdf-org-card").count(), orgBefore + 1, "Duplicating page in organizer must add page card");
  await page.fill("#pdf-org-range-input", "1");
  await page.click("#pdf-org-extract-range");
  await page.click("#universal-modal-close");

  /* ==========================================================================
     STAGE 18: v1.12.0 COMPLETE BEST-IN-CLASS POWER SUITE ACROSS ALL 6 STUDIOS
               (Offline LaTeX / WikiLinks / Table Builder / JSON Crack Graph & Table /
                Schema Validator / Word Compare & Mail Merge / Kanban & Goal Seek &
                Sparkline & Named Ranges / PPT Master & Build Anim & Pen / PDF Ink &
                Bookmarks & Bates & Form Fill & Compare)
     ========================================================================== */
  console.log("▶ Stage 18: Testing v1.12.0 complete power suite across all 6 studios...");

  // 18A: AirMD — Offline LaTeX Math, [[WikiLinks]], #Tags, Table Builder, Align Pipe Tables, Shift Headings, Auto-TOC, Tags Inspector
  await page.click("#nav-md");
  await page.waitForSelector("#studio-word.active.studio-mode-md");
  await clickMenu(page, "dd-tab-new", '[data-blank-module="md"]');
  await page.waitForSelector("#studio-word.active.studio-mode-md");
  await page.fill("#word-md-source", "# 架构概览\n\n参见 [[指标体系]] #核心架构\n\n$$E = mc^2 + \\frac{a}{b}$$\n\n## 指标体系\n\n|模块|延迟|\n|---|---|\n|AirMD|2ms|\n");
  await page.locator("#word-md-source").dispatchEvent("input");
  await page.waitForTimeout(160);
  assert.ok((await page.locator("#word-editor .md-math-block .math-frac").count()) >= 1, "AirMD offline LaTeX must render stacked fraction");
  assert.ok((await page.locator("#word-editor .md-wikilink-pill").count()) >= 1, "AirMD must render clickable [[WikiLink]] pill");
  assert.ok((await page.locator("#word-editor .md-tag-pill").count()) >= 1, "AirMD must render #tag pill");
  await clickMenu(page, "dd-md-tools", "#md-btn-format-tables");
  assert.match(await page.locator("#word-md-source").inputValue(), /\| 模块/, "Align pipe tables must prettify table columns");
  await clickMenu(page, "dd-md-tools", "#md-btn-demote-h");
  assert.match(await page.locator("#word-md-source").inputValue(), /^## 架构概览/m, "Demote headings must shift # -> ##");
  await clickMenu(page, "dd-md-tools", "#md-btn-promote-h");
  assert.match(await page.locator("#word-md-source").inputValue(), /^# 架构概览/m, "Promote headings must shift ## -> #");
  await clickMenu(page, "dd-md-insert", "#md-btn-insert-toc");
  assert.match(await page.locator("#word-md-source").inputValue(), /## 目录/, "Auto-TOC must insert Markdown TOC");
  await clickMenu(page, "dd-md-insert", "#md-btn-table-builder");
  await page.waitForSelector("#universal-modal.open #mdtb-cols");
  await page.click("#universal-modal-confirm");
  await clickMenu(page, "dd-md-tools", "#md-btn-tags-panel");
  await page.waitForSelector("#universal-modal.open .md-index-modal");
  assert.ok((await page.locator("#universal-modal .md-tag-pill").count()) >= 1, "Tags modal must list #核心架构");
  await page.click("#universal-modal-close");

  // 18B: AirJSON — JSON Crack Graph View, Data Table View, Schema Validator, Stats Dashboard, Flatten/Unflatten, Clean Nulls, JWT Decode
  await page.click("#nav-json");
  await page.waitForSelector("#studio-word.active.studio-mode-json");
  await clickMenu(page, "dd-tab-new", '[data-blank-module="json"]');
  await page.waitForSelector("#studio-word.active.studio-mode-json");
  await page.fill("#word-md-source", JSON.stringify({
    service: "airoffice",
    emptyVal: null,
    items: [
      { id: 1, name: "AirMD", score: 98 },
      { id: 2, name: "AirJSON", score: 99 }
    ]
  }, null, 2));
  await page.locator("#word-md-source").dispatchEvent("input");
  await page.waitForTimeout(180);
  // Visual Graph View (JSON Crack)
  await page.click("#struct-btn-view-graph");
  await page.waitForSelector("#word-editor .json-graph-node");
  assert.ok((await page.locator("#word-editor .json-graph-node").count()) >= 3, "JSON Graph must render root + child node cards");
  await page.click('#word-editor [data-json-graph-zoom="in"]');
  assert.equal((await page.locator("#json-graph-zoom-pct").innerText()).trim(), "115%", "Graph zoom in must update zoom indicator");
  await page.click("#word-editor .json-graph-node >> nth=0");
  // Data Table View
  await page.click("#struct-btn-view-table");
  await page.waitForSelector("#word-editor .json-data-table tbody tr");
  assert.equal(await page.locator("#word-editor .json-data-table tbody tr").count(), 2, "JSON Table must render 2 rows for $.items");
  await page.click('#word-editor th[data-json-table-sort="2"]');
  // Back to Tree + Filter
  await page.click("#struct-btn-view-tree");
  await page.waitForSelector("#json-tree-filter");
  // Schema Validator Modal
  await clickMenu(page, "dd-json-tools", "#json-btn-validate");
  await page.waitForSelector("#universal-modal.open #jval-run");
  await page.click("#jval-run");
  assert.match(await page.locator("#jval-results").innerText(), /校验.*通过/, "Generated schema must validate current JSON cleanly");
  await page.click("#universal-modal-close");
  // Stats Dashboard Modal
  await clickMenu(page, "dd-json-tools", "#json-btn-stats");
  await page.waitForSelector("#universal-modal.open .stats-kpi-grid");
  assert.ok((await page.locator("#universal-modal .stats-kpi-card").count()) >= 6, "JSON stats dashboard must show KPI cards");
  await page.click("#universal-modal-close");
  // Clean Nulls + Flatten + Unflatten
  await clickMenu(page, "dd-json-tools", "#json-btn-clean-nulls");
  assert.ok(!JSON.parse(await page.locator("#word-md-source").inputValue()).hasOwnProperty("emptyVal"), "Clean nulls must strip emptyVal: null");
  await clickMenu(page, "dd-json-tools", "#json-btn-flatten");
  assert.ok(JSON.parse(await page.locator("#word-md-source").inputValue())["items[0].name"] === "AirMD", "Flatten must produce dot/bracket keys");
  await clickMenu(page, "dd-json-tools", "#json-btn-unflatten");
  assert.equal(JSON.parse(await page.locator("#word-md-source").inputValue()).items[0].name, "AirMD", "Unflatten must restore nested items array");
  // JWT Decode -> JSON
  const sampleJwt = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJzdWIiOiJhaXJvZmZpY2UiLCJyb2xlIjoiYWRtaW4ifQ.sig123";
  await page.fill("#word-md-source", sampleJwt);
  await page.locator("#word-md-source").dispatchEvent("input");
  await clickMenu(page, "dd-json-convert", '[data-json-convert="from-jwt"]');
  const jwtDecoded = JSON.parse(await page.locator("#word-md-source").inputValue());
  assert.equal(jwtDecoded.payload.sub, "airoffice", "JWT decode must extract payload.sub");

  // 18C: AirDoc (Word) — Toggle Block, 2-Col Cards, Status Pill Cycling, Template Var & Mail Merge, Redline Document Compare
  await page.click("#nav-word");
  await page.waitForSelector("#studio-word.active.studio-mode-word");
  await clickMenu(page, "dd-tab-new", '[data-blank-module="word"]');
  await page.waitForSelector("#studio-word.active.studio-mode-word");
  await clickMenu(page, "dd-word-insert", "#word-btn-toggle-block");
  assert.ok((await page.locator("#word-editor details.word-toggle-block").count()) >= 1, "Toggle block must insert <details>");
  await clickMenu(page, "dd-word-insert", "#word-btn-col-cards");
  await page.waitForSelector("#universal-modal.open #wcol-pick-2");
  await page.click("#wcol-pick-2");
  assert.ok((await page.locator("#word-editor .word-cols-block.cols-2").count()) >= 1, "2-column cards block must insert");
  await clickMenu(page, "dd-word-insert", "#word-btn-status-pill");
  const statusPill = page.locator("#word-editor .word-status-pill").first();
  assert.equal(await statusPill.getAttribute("data-status"), "progress");
  await statusPill.click();
  assert.equal(await statusPill.getAttribute("data-status"), "done", "Clicking status pill must cycle progress -> done");
  // Template Variable + Mail Merge
  await clickMenu(page, "dd-word-insert", "#word-btn-insert-var");
  await page.waitForSelector("#universal-modal.open #wvar-name");
  await page.fill("#wvar-name", "签约客户");
  await page.click("#universal-modal-confirm");
  assert.match(await page.locator("#word-editor").innerText(), /\{\{签约客户\}\}/);
  await clickMenu(page, "dd-word-tools", "#word-btn-mail-merge");
  await page.waitForSelector('#universal-modal.open [data-wmm-var="签约客户"]');
  await page.fill('[data-wmm-var="签约客户"]', "轻氧科技有限公司");
  await page.click("#universal-modal-confirm");
  assert.match(await page.locator("#word-editor").innerText(), /轻氧科技有限公司/, "Mail merge must replace {{签约客户}}");
  // Redline Document Compare
  await clickMenu(page, "dd-word-tools", "#word-btn-compare");
  await page.waitForSelector("#universal-modal.open #wcmp-right");
  await page.fill("#wcmp-right", "修订后的全新段落内容\n轻氧科技有限公司战略协议");
  await page.click("#wcmp-run");
  assert.ok((await page.locator("#wcmp-results ins.word-rev-ins").count()) >= 1, "Redline compare must render <ins> diff");
  await page.click("#universal-modal-close");

  // 18D: AirSheet (Excel) — Named Ranges, =SPARKLINE(), Formula Audit, Goal Seek, Descriptive Stats, Flash Fill, Kanban View + Live Move, Gallery View, Sheet Protect
  await page.click("#nav-excel");
  await page.waitForSelector("#studio-excel.active");
  await page.evaluate(() => {
    window.AirOfficeApp.createBlankDocument("excel");
    const xl = window.AirOfficeApp.getStudio("excel");
    const sh = xl.currentSheet();
    sh.cells = {
      "0,0": { raw: "项目", value: "项目", bold: true },
      "0,1": { raw: "状态", value: "状态", bold: true },
      "0,2": { raw: "销量", value: "销量", bold: true },
      "0,3": { raw: "单价", value: "单价", bold: true },
      "0,4": { raw: "总额", value: "总额", bold: true },
      "1,0": { raw: "AirDoc", value: "AirDoc" },
      "1,1": { raw: "进行中", value: "进行中" },
      "1,2": { raw: "10", value: 10 },
      "1,3": { raw: "50", value: 50 },
      "1,4": { raw: "=C2*D2", value: 500 },
      "2,0": { raw: "AirSheet", value: "AirSheet" },
      "2,1": { raw: "已完成", value: "已完成" },
      "2,2": { raw: "20", value: 20 },
      "2,3": { raw: "40", value: 40 },
      "2,4": { raw: "=C3*D3", value: 800 },
      "3,0": { raw: "合计", value: "合计", bold: true },
      "3,4": { raw: "=SUM(E2:E3)", value: 1300 }
    };
    xl.state.activeCell = { r: 3, c: 4 };
    xl.state.selection = { r1: 1, c1: 4, r2: 2, c2: 4 };
    xl.recalcAndRender();
  });
  // Named Ranges
  await clickMenu(page, "dd-excel-fn", "#excel-btn-named-ranges");
  await page.waitForSelector("#universal-modal.open #xl-nr-name");
  await page.fill("#xl-nr-name", "TotalRev");
  await page.fill("#xl-nr-ref", "E2:E3");
  await page.click("#xl-nr-add");
  assert.ok((await page.locator("#xl-nr-list .xl-nr-row").count()) >= 1, "Named range must appear in manager");
  await page.click("#universal-modal-close");
  const nrVal = await page.evaluate(() => {
    const xl = window.AirOfficeApp.getStudio("excel");
    xl.setCellRaw(4, 4, "=SUM(TotalRev)");
    return xl.currentSheet().cells["4,4"]?.value;
  });
  assert.equal(nrVal, 1300, "=SUM(TotalRev) must evaluate to 1300 using Named Range");

  // Inline =SPARKLINE()
  const hasSparkSvg = await page.evaluate(() => {
    const xl = window.AirOfficeApp.getStudio("excel");
    xl.setCellRaw(1, 5, '=SPARKLINE(C2:E2,"bar","#1e6b4b")');
    return document.querySelectorAll("#excel-grid-container svg.xl-sparkline").length;
  });
  assert.ok(hasSparkSvg >= 1, "=SPARKLINE() must render inline SVG sparkline inside grid cell");

  // Formula Auditing (Precedents/Dependents)
  await page.evaluate(() => {
    const xl = window.AirOfficeApp.getStudio("excel");
    xl.state.activeCell = { r: 3, c: 4 };
    xl.renderGrid();
  });
  await clickMenu(page, "dd-excel-fn", "#excel-btn-audit-formula");
  assert.ok((await page.locator("#excel-grid-container td.audit-precedent").count()) >= 2, "Formula audit must highlight E2:E3 precedents");
  await clickMenu(page, "dd-excel-fn", "#excel-btn-audit-formula");

  // Goal Seek Solver (change C2 so E2=1000 => C2=20)
  await clickMenu(page, "dd-excel-data", "#excel-btn-goalseek");
  await page.waitForSelector("#universal-modal.open #xl-gs-target");
  await page.fill("#xl-gs-target", "E2");
  await page.fill("#xl-gs-val", "1000");
  await page.fill("#xl-gs-var", "C2");
  await page.click("#xl-gs-solve");
  await page.waitForFunction(() => !document.getElementById("xl-gs-apply")?.disabled);
  await page.click("#xl-gs-apply");
  const c2Solved = await page.evaluate(() => window.AirOfficeApp.getStudio("excel").currentSheet().cells["1,2"]?.value);
  assert.ok(Math.abs(Number(c2Solved) - 20) < 0.01, `Goal Seek must solve C2=20 for E2=1000, got ${c2Solved}`);

  // Descriptive Stats Modal
  await page.evaluate(() => {
    const xl = window.AirOfficeApp.getStudio("excel");
    xl.state.selection = { r1: 1, c1: 4, r2: 2, c2: 4 };
  });
  await clickMenu(page, "dd-excel-data", "#excel-btn-stats");
  await page.waitForSelector("#universal-modal.open .stats-kpi-grid");
  assert.ok((await page.locator("#universal-modal .stats-kpi-card").count()) >= 10, "Descriptive stats must display full KPI cards");
  await page.click("#universal-modal-close");

  // Flash Fill Column Transform (prefix on Col A)
  await page.evaluate(() => {
    const xl = window.AirOfficeApp.getStudio("excel");
    xl.state.activeCell = { r: 1, c: 0 };
    xl.state.selection = { r1: 1, c1: 0, r2: 1, c2: 0 };
  });
  await clickMenu(page, "dd-excel-data", "#excel-btn-flashfill");
  await page.waitForSelector("#universal-modal.open #xl-ff-mode");
  await page.selectOption("#xl-ff-mode", "prefix");
  await page.fill("#xl-ff-param", "PRO-");
  await page.click("#universal-modal-confirm");
  const a2Transformed = await page.evaluate(() => window.AirOfficeApp.getStudio("excel").currentSheet().cells["1,0"]?.raw);
  assert.equal(a2Transformed, "PRO-AirDoc", "Flash Fill prefix transform must update column A");

  // Airtable Kanban View + Live Stage Move + Gallery View
  await clickMenu(page, "dd-excel-view", "#excel-btn-kanban");
  await page.waitForSelector("#excel-alt-view .xl-kanban-lane");
  assert.ok((await page.locator("#excel-alt-view .xl-kanban-lane").count()) >= 2, "Kanban must group rows into status lanes");
  await page.click("#excel-alt-view .xl-kmove-btn >> nth=0");
  await page.click('#excel-alt-view [data-alt-mode="gallery"]');
  await page.waitForSelector("#excel-alt-view .xl-gallery-card");
  assert.ok((await page.locator("#excel-alt-view .xl-gallery-card").count()) >= 2, "Gallery view must render row cards");
  await page.click('#excel-alt-view [data-alt-mode="grid"]');

  // Sheet Read-Only Protection Lock
  await clickMenu(page, "dd-excel-view", "#excel-btn-protect-sheet");
  const blockedEdit = await page.evaluate(() => {
    const xl = window.AirOfficeApp.getStudio("excel");
    const prev = xl.currentSheet().cells["1,0"]?.raw;
    xl.setCellRaw(1, 0, "SHOULD_NOT_OVERWRITE");
    return xl.currentSheet().cells["1,0"]?.raw === prev;
  });
  assert.equal(blockedEdit, true, "Protected sheet must block cell edits");
  await clickMenu(page, "dd-excel-view", "#excel-btn-protect-sheet");

  // 18E: AirSlide (PPT) — Master Footer/PageNum/Stripe, SWOT/Funnel/CodeCard, Multi-Select + Duplicate, Build Animation + Presenter Pen
  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");
  await clickMenu(page, "dd-ppt-page", "#ppt-btn-master");
  await page.waitForSelector("#universal-modal.open #ppt-m-footer");
  await page.fill("#ppt-m-footer", "AirOffice 2027 · Keynote");
  await page.check("#ppt-m-num");
  await page.uncheck("#ppt-m-skipcover");
  await page.check("#ppt-m-stripe");
  await page.click("#universal-modal-confirm");
  assert.ok((await page.locator("#ppt-artboard .ppt-master-footer").count()) >= 1, "Master footer must render on artboard");
  assert.ok((await page.locator("#ppt-artboard .ppt-master-stripe").count()) >= 1, "Master accent stripe must render on artboard");

  // New Smart Diagrams: SWOT, Funnel, CodeCard
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="swot"]');
  assert.ok((await page.locator("#ppt-artboard .ppt-diagram-swot").count()) >= 1, "SWOT 2x2 matrix must render");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="funnel"]');
  assert.ok((await page.locator("#ppt-artboard .ppt-diagram-funnel").count()) >= 1, "Conversion funnel must render");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="codecard"]');
  assert.ok((await page.locator("#ppt-artboard .ppt-diagram-codecard").count()) >= 1, "macOS code card must render");

  // Duplicate element + Step-by-Step Build Animation in Presenter + Live Pen Toggle
  const elCountBeforeDup = await page.locator("#ppt-artboard .ppt-el").count();
  await clickMenu(page, "dd-ppt-align", "#ppt-btn-dup-el");
  assert.equal(await page.locator("#ppt-artboard .ppt-el").count(), elCountBeforeDup + 1, "Duplicate element must add cloned item");
  await page.selectOption("#ppt-insp-anim-step", "1");
  await page.selectOption("#ppt-insp-anim-type", "fly");
  assert.ok((await page.locator("#ppt-artboard .ppt-anim-badge").count()) >= 1, "Build animation step must show ✦1 badge");
  await page.click("#ppt-btn-present");
  await page.waitForSelector("#ppt-presenter-overlay.active");
  assert.ok((await page.locator("#ppt-presenter-stage .ppt-build-hidden").count()) >= 1, "Step-1 build element must start hidden before click");
  await page.click("#ppt-present-next");
  assert.equal(await page.locator("#ppt-presenter-stage .ppt-build-hidden").count(), 0, "Next click must reveal Step-1 build element");
  await page.click("#ppt-present-pen-btn");
  await page.waitForSelector("#ppt-present-pen-canvas", { state: "visible" });
  await page.click("#ppt-present-pen-btn");
  await page.click("#ppt-present-exit");
  await page.waitForFunction(() => !document.getElementById("ppt-presenter-overlay")?.classList.contains("active"));

  // 18F: AirPDF — Ink Freehand Toggle, Vector Rect & Arrow, Form Fill Checkmark, Bookmarks Tab & Add, Bates Numbering, Metadata, PDF Compare
  await page.click("#nav-pdf");
  await page.waitForSelector("#studio-pdf.active");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-ink");
  assert.ok((await page.locator("#pdf-pages-viewport .pdf-ink-svg.drawing").count()) >= 1, "Ink mode must enable drawing SVG overlay");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-ink");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-rect");
  assert.ok((await page.locator("#pdf-pages-viewport .pdf-shape-rect").count()) >= 1, "Vector rect annotation must render");
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-arrow");
  assert.ok((await page.locator("#pdf-pages-viewport .pdf-shape-arrow").count()) >= 1, "Vector arrow annotation must render");
  await clickMenu(page, "dd-pdf-annot", '[data-pdf-formfill="check"]');
  assert.ok((await page.locator("#pdf-pages-viewport .pdf-formfill-mark").count()) >= 1, "Form-fill checkmark must render");

  // Bookmarks Sidebar + Add Custom Bookmark
  await page.click("#pdf-btn-add-bookmark");
  await page.waitForSelector("#universal-modal.open #pdf-bm-label");
  await page.fill("#pdf-bm-label", "核心签署条款");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator("#pdf-tab-bookmarks.active").count(), 1, "Adding bookmark must switch sidebar to bookmarks tab");
  assert.match(await page.locator("#pdf-thumb-list").innerText(), /核心签署条款/, "Custom bookmark must appear in sidebar");
  await page.click("#pdf-tab-pages");

  // Bates Numbering
  await clickMenu(page, "dd-pdf-page", "#pdf-btn-bates");
  await page.waitForSelector("#universal-modal.open #pdf-bates-en");
  await page.check("#pdf-bates-en");
  await page.fill("#pdf-bates-pre", "LEGAL-");
  await page.click("#universal-modal-confirm");
  assert.match(await page.locator("#pdf-pages-viewport .pdf-bates-stamp").first().innerText(), /LEGAL-0001/, "Bates numbering must stamp LEGAL-0001");

  // PDF Metadata Editor
  await clickMenu(page, "dd-pdf-page", "#pdf-btn-meta");
  await page.waitForSelector("#universal-modal.open #pdf-meta-author");
  await page.fill("#pdf-meta-author", "法务合规部");
  await page.click("#universal-modal-confirm");
  assert.match(await page.locator("#pdf-inspector-content").innerText(), /法务合规部/, "Updated PDF author metadata must show in inspector");

  // PDF Redline Compare Modal
  await clickMenu(page, "dd-pdf-page", "#pdf-btn-compare");
  await page.waitForSelector("#universal-modal.open #pdf-cmp-right");
  await page.fill("#pdf-cmp-right", "新增违约金条款：逾期按每日万分之五计息。");
  await page.click("#pdf-cmp-run");
  assert.ok((await page.locator("#pdf-cmp-res ins.word-rev-ins").count()) >= 1, "PDF compare must highlight inserted clauses");
  await page.click("#universal-modal-close");

  /* ==========================================================================
     STAGE 19: v1.13.0 DEEP OFFICE PARITY, 6-STUDIO SINGLE-ROW TOOLBAR INVARIANT,
               WORD/PDF UNDO-REDO, PPT TABLE/CHART EDITING, STRUCTURAL FORMULA
               SHIFTING, TAB OVERVIEW MD/JSON FILTERS & TIME MACHINE SNAPSHOT
     ========================================================================== */
  console.log("▶ Stage 19: Testing v1.13.0 deep Office parity, Word/PDF undo-redo, PPT table/chart edit & 6-studio <=48px toolbar invariant...");

  // 19A: AirDoc custom Undo/Redo across DOM commands + single-row <=48px toolbar check
  await page.click("#nav-word");
  await page.waitForSelector("#studio-word.active.studio-mode-word");
  await page.evaluate(() => {
    const ws = window.AirOfficeApp.getStudio("word");
    ws.editor.innerHTML = "<h1>年度战略规划</h1><h2>核心增长引擎</h2><p>正文内容稳定性测试。</p>";
    ws.undoStack = [];
    ws.redoStack = [];
  });
  await clickMenu(page, "dd-word-typo", "#word-btn-auto-number");
  assert.match(await page.locator("#word-editor h1").innerText(), /^1 年度战略规划/);
  await page.click("#word-cmd-undo");
  assert.equal(await page.locator("#word-editor h1").innerText(), "年度战略规划", "Word custom Undo must revert programmatic DOM command");
  await page.click("#word-cmd-redo");
  assert.match(await page.locator("#word-editor h1").innerText(), /^1 年度战略规划/, "Word custom Redo must restore programmatic DOM command");

  // Check AirMD & AirJSON dedicated studios keep single-row toolbar <= 48px
  await page.click("#nav-md");
  await page.waitForSelector("#studio-word.active.studio-mode-md");
  const mdTbBox = await page.locator("#studio-word .precision-toolbar").boundingBox();
  assert.ok(mdTbBox && mdTbBox.height <= 48, `AirMD toolbar must fit on 1 clean row (<=48px), got ${mdTbBox?.height}px`);

  await page.click("#nav-json");
  await page.waitForSelector("#studio-word.active.studio-mode-json");
  const jsonTbBox = await page.locator("#studio-word .precision-toolbar").boundingBox();
  assert.ok(jsonTbBox && jsonTbBox.height <= 48, `AirJSON toolbar must fit on 1 clean row (<=48px), got ${jsonTbBox?.height}px`);

  // 19B: Tab Overview MD & JSON dedicated filter pills
  await page.click("#tab-btn-list");
  await page.waitForSelector('#dd-tab-list.open [data-ov-filter="md"]', { state: "visible" });
  await page.click('#dd-tab-list [data-ov-filter="md"]');
  assert.ok((await page.locator("#tab-overview-list .tab-overview-item").count()) >= 1, "MD filter in Tab Overview must list open Markdown tabs");
  await page.click('#dd-tab-list [data-ov-filter="json"]');
  assert.ok((await page.locator("#tab-overview-list .tab-overview-item").count()) >= 1, "JSON filter in Tab Overview must list open JSON/structured tabs");
  await page.click('#dd-tab-list [data-ov-filter="all"]');
  await page.keyboard.press("Escape");

  // 19C: AirSheet textarea formula bar, =SUBTOTAL(109,...), =DATEDIF(...), and structural row-insert formula shifting!
  await page.click("#nav-excel");
  await page.waitForSelector("#studio-excel.active");
  const formulaTag = await page.evaluate(() => document.getElementById("excel-formula-input")?.tagName);
  assert.equal(formulaTag, "TEXTAREA", "Excel formula bar must be a multi-line capable <textarea>");
  const shiftResult = await page.evaluate(() => {
    window.AirOfficeApp.createBlankDocument("excel");
    const xl = window.AirOfficeApp.getStudio("excel");
    const sh = xl.currentSheet();
    sh.cells = {
      "0,0": { raw: "100", value: 100 },
      "1,0": { raw: "250", value: 250 },
      "2,0": { raw: "=SUM(A1:A2)", value: 350 },
      "2,1": { raw: '=DATEDIF("2026-01-01","2026-01-16","D")', value: "" }
    };
    xl.state.activeCell = { r: 1, c: 0 };
    xl.recalcAndRender();
    const days = sh.cells["2,1"]?.value;
    xl.insertRowAtActive(); // Inserts new row at index 1 -> old row 2 shifts to row 3 and =SUM(A1:A2) shifts to =SUM(A1:A3)!
    return {
      days,
      shiftedFormula: xl.currentSheet().cells["3,0"]?.raw,
      shiftedVal: xl.currentSheet().cells["3,0"]?.value
    };
  });
  assert.equal(shiftResult.days, 15, "=DATEDIF must return 15 days");
  assert.equal(shiftResult.shiftedFormula, "=SUM(A1:A3)", "Inserting row inside range must shift =SUM(A1:A2) to =SUM(A1:A3)");
  assert.equal(shiftResult.shiftedVal, 350);

  // 19D: AirSlide table cell live edit persistence + double-click Chart Data Editor modal!
  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");
  await page.click("#ppt-btn-pure-blank");
  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="table"]');
  const tblCell = page.locator('#ppt-artboard .ppt-mini-table [data-tbl-r="1"][data-tbl-c="0"]').first();
  await tblCell.click();
  await page.evaluate(() => {
    const c = document.querySelector('#ppt-artboard .ppt-mini-table [data-tbl-r="1"][data-tbl-c="0"]');
    c.innerText = "帧率指标60FPS";
    c.dispatchEvent(new Event("input", { bubbles: true }));
  });
  const savedTblCell = await page.evaluate(() => {
    const ppt = window.AirOfficeApp.getStudio("ppt");
    ppt.renderAll(); // Re-render to prove edit survived into slide state!
    return document.querySelector('#ppt-artboard .ppt-mini-table [data-tbl-r="1"][data-tbl-c="0"]')?.innerText;
  });
  assert.equal(savedTblCell, "帧率指标60FPS", "Edited PPT table cell must persist across artboard re-renders");

  await clickMenu(page, "dd-ppt-insert", '[data-ppt-insert="chart"]');
  await page.locator("#ppt-artboard .ppt-el").last().dblclick();
  await page.waitForSelector("#universal-modal.open #ppt-ch-title");
  await page.fill("#ppt-ch-title", "2027 季度营收增长");
  await page.fill("#ppt-ch-labels", "Q1, Q2, Q3, Q4");
  await page.fill("#ppt-ch-values", "120, 180, 260, 390");
  await page.click("#universal-modal-confirm");
  assert.match(await page.locator("#ppt-artboard").innerText(), /2027 季度营收增长/);

  // 19E: AirPDF Undo/Redo + Sticky Note inline edit persistence + Redaction scrubbing on PDF->Word!
  await page.click("#nav-pdf");
  await page.waitForSelector("#studio-pdf.active");
  await page.evaluate(() => {
    const pdf = window.AirOfficeApp.getStudio("pdf");
    pdf.state.pages = [{
      title: "机密审查件",
      textLines: ["第一条：常规合作说明", "第二条：绝密收购底价 7788 万元", "第三条：其他公开约定"],
      annotations: []
    }];
    pdf.state.activePageIdx = 0;
    pdf.undoStack = [];
    pdf.redoStack = [];
    pdf.renderAll();
  });
  await clickMenu(page, "dd-pdf-annot", "#pdf-btn-sticky");
  assert.equal(await page.locator("#pdf-pages-viewport .pdf-sticky-note").count(), 1);
  await page.evaluate(() => {
    const ed = document.querySelector("#pdf-pages-viewport .pdf-sticky-note[data-annot-edit]");
    ed.dispatchEvent(new FocusEvent("focusin", { bubbles: true }));
    ed.innerText = "法务复核无误";
    ed.dispatchEvent(new Event("input", { bubbles: true }));
    window.AirOfficeApp.getStudio("pdf").renderAll();
  });
  assert.match(await page.locator("#pdf-pages-viewport .pdf-sticky-note").innerText(), /法务复核无误/, "Sticky note edit must persist across PDF re-render");
  await page.click("#pdf-btn-undo"); // undo sticky text edit
  await page.click("#pdf-btn-undo"); // undo sticky insertion
  assert.equal(await page.locator("#pdf-pages-viewport .pdf-sticky-note").count(), 0, "PDF Undo must remove inserted sticky annotation");
  await page.click("#pdf-btn-redo");
  assert.equal(await page.locator("#pdf-pages-viewport .pdf-sticky-note").count(), 1, "PDF Redo must restore sticky annotation");

  // Place redaction bar over line 2 ("7788" at ly=170) and convert PDF -> Word: secret must be scrubbed!
  await page.evaluate(() => {
    const pdf = window.AirOfficeApp.getStudio("pdf");
    pdf.state.pages[0].annotations.push({ id: "red_1", type: "redact", x: 40, y: 162, w: 420, h: 24 });
    pdf.renderAll();
  });
  await clickMenu(page, "dd-pdf-export", "#pdf-btn-to-word");
  await page.waitForSelector("#studio-word.active");
  const convertedWordText = await page.locator("#word-editor").innerText();
  assert.equal(convertedWordText.includes("常规合作说明"), true, "Unredacted line 1 must remain intact");
  assert.equal(convertedWordText.includes("其他公开约定"), true, "Unredacted line 3 must remain intact");
  assert.equal(convertedWordText.includes("7788"), false, "Redacted PDF text MUST NOT leak when converting PDF to Word!");

  // 19F: Time Machine manual snapshot button
  await page.click("#btn-time-machine");
  await page.waitForSelector("#universal-modal.open #tm-btn-create-now");
  await page.click("#tm-btn-create-now");
  assert.match(await page.locator("#universal-modal-body").innerText(), /手动版本节点/, "Manual version snapshot must appear in Time Machine list");
  await page.click("#universal-modal-close");
  await page.waitForSelector("#universal-modal.open", { state: "hidden" });

  assert.deepEqual(pageErrors, [], `Expected 0 pageerrors, got: ${pageErrors.join("; ")}`);
  assert.deepEqual(consoleErrors, [], `Expected 0 console errors, got: ${consoleErrors.join("; ")}`);

  await browser.close();
  console.log("✅ ALL 400+ SIMULATED UI CLICKS, 6-STUDIO COMPLETE POWER SUITE (v1.13.0), MULTI-TAB & OOXML FIDELITY TESTS PASSED!");
}

run().catch((err) => {
  console.error("❌ E2E Test Failed:", err);
  process.exit(1);
});
