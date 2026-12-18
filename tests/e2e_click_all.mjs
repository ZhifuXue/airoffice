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

  await clickMenu(page, "dd-struct-ops", "#json-btn-to-excel");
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
  await clickMenu(page, "dd-struct-ops", "#json-btn-to-excel");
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

  assert.deepEqual(pageErrors, [], `Expected 0 pageerrors, got: ${pageErrors.join("; ")}`);
  assert.deepEqual(consoleErrors, [], `Expected 0 console errors, got: ${consoleErrors.join("; ")}`);

  await browser.close();
  console.log("✅ ALL 190+ SIMULATED UI CLICKS, SQL WORKBENCH, SAVE/SAVE AS, SMOOTH MILLION-ROW PAGING, PROACTIVE UPDATE POPUP & UX FIXES PASSED!");
}

run().catch((err) => {
  console.error("❌ E2E Test Failed:", err);
  process.exit(1);
});
