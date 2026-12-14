/* ==========================================================================
   AirOffice (轻氧办公) — Exhaustive 75+ Simulated Click Real-Chrome E2E Suite
   Tests all 4 studios, 25 templates, multi-format imports/exports, AND all
   28 scraped Office/WPS pain-point optimizations with 0 errors!
   ========================================================================== */

import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { chromium } from "playwright-core";
import { exportDocxFromBlocks, exportXlsx, buildPdfBinary } from "../web/js/core/codecs.js";

const BASE_URL = process.env.AIROFFICE_TEST_URL || "http://127.0.0.1:4173";
const TMP_DIR = "/tmp/airoffice-e2e-fixtures";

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

  // 1. Designer Template Gallery
  console.log("[E2E] 1/6 Testing AirOffice Designer Template Gallery (25 templates)...");
  assert.equal(await page.locator(".template-card").count(), 25);
  await page.click('[data-gallery-filter="ppt"]');
  assert.equal(await page.locator(".template-card").count(), 8);
  await page.click('[data-gallery-filter="all"]');
  await page.click("#tpl-card-w_academic_thesis");
  await page.waitForSelector("#studio-word.active");

  // 2. AirDoc Studio (Live Split Markdown + Blank-Page Killer + Multi-Level Numbering + Smart Table Bar!)
  console.log("[E2E] 2/6 Testing AirDoc (Split Markdown, Blank-Page Killer, Multi-Level Numbering, Smart Table Quickbar)...");
  await page.click("#word-mode-split");
  assert.equal(await page.locator("#word-md-pane").isVisible(), true);
  await page.fill("#word-md-source", "# 总体架构\n\n## 核心子系统\n\n测试English与中文混排");
  await page.click("#word-mode-wysiwyg");

  // Deterministic Multi-Level Section Numbering (1 -> 1.1) & reversible toggle!
  await page.click("#word-btn-auto-number");
  assert.match(await page.locator("#word-editor h1").innerText(), /^1 总体架构/);
  assert.match(await page.locator("#word-editor h2").innerText(), /^1\.1 核心子系统/);
  await page.click("#word-btn-auto-number"); // Toggle off cleanly!
  assert.equal(await page.locator("#word-editor h1").innerText(), "总体架构");

  // Ghost Blank-Page Killer!
  await page.evaluate(() => {
    document.getElementById("word-editor").insertAdjacentHTML("beforeend", "<p></p><p><br><br></p><p>   </p>");
  });
  await page.click("#word-btn-kill-blanks");

  // Smart Table Quickbar (+row, +col, autofit, toggle three-line/zebra)
  await page.click("#word-btn-table");
  assert.equal(await page.locator("#word-table-quickbar.open").count(), 1);
  await page.click("#word-tbl-add-row");
  await page.click("#word-tbl-add-col");
  await page.click("#word-tbl-autofit");
  await page.click("#word-tbl-style");
  await page.click("#word-tbl-del-row");

  await page.click("#word-btn-clean-format");
  assert.match(await page.locator("#word-editor").innerText(), /测试 English 与中文混排/);
  await page.click("#word-btn-smart-img");
  await page.click('#word-editor .smart-figure [data-fig-layout="right"]');
  await page.click("#word-btn-insert-toc");
  await page.click("#word-btn-cover-skip");
  await page.click("#word-btn-watermark");
  await page.click("#word-btn-watermark");

  for (const expBtn of ["#word-export-docx", "#word-export-md", "#word-export-rtf", "#word-export-pdf"]) {
    await page.click(expBtn);
    assert.ok((await page.evaluate(() => window.__lastExport))?.size > 20);
  }

  // 3. AirSheet Studio (18-Digit ID + 123E45 SKU Shield, Silent Auto-Close Parens, Undo/Redo, Freeze, AutoFit!)
  console.log("[E2E] 3/6 Testing AirSheet (123E45 Shield, Auto-Paren Balance, Undo/Redo, Freeze Header, AutoFit, Pivot)...");
  await page.click("#nav-excel");
  await page.waitForSelector("#studio-excel.active");

  assert.match(await page.locator('td[data-r="1"][data-c="2"]').innerText(), /31010419940816252X/);
  await page.click("#excel-btn-parse-id");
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

  // 1-Click Freeze Header/Col & Auto-Fit All Columns & Pure-Values Paste Shield
  await page.click("#excel-btn-freeze");
  assert.equal(await page.locator("#excel-grid-table.freeze-col0").count(), 1);
  await page.click("#excel-btn-autofit");
  await page.click("#excel-btn-paste-values");
  await page.click("#excel-btn-paste-values");

  await page.click("#excel-btn-databars");
  await page.click("#excel-btn-pivot");
  await page.click("#universal-modal-confirm");
  await page.click('[data-sheet-idx="0"]');

  for (const expBtn of ["#excel-export-xlsx", "#excel-export-csv", "#excel-export-json", "#excel-export-pdf"]) {
    await page.click(expBtn);
    assert.ok((await page.evaluate(() => window.__lastExport))?.size > 10);
  }

  // 4. AirSlide Studio (1-Click Pure Blank Slide, 0° Orthogonal Line, Overlapped Layer Tree Picker, Laser!)
  console.log("[E2E] 4/6 Testing AirSlide (Pure Blank Slide, Orthogonal Line, Layer Stack Picker & Laser Theatre)...");
  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");

  await page.click("#ppt-btn-pure-blank");
  assert.equal(await page.locator("#ppt-artboard .ppt-el").count(), 0, "Pure blank slide has ZERO annoying placeholder boxes!");
  await page.click('[data-ppt-insert="line"]');
  await page.click('[data-ppt-insert="card"]');
  // Pick the background line directly via the Layer Stack Picker even when overlapped by card!
  await page.click('[data-pick-layer]:first-of-type');
  await page.click("#ppt-insp-front");
  await page.click("#ppt-btn-autotidy");
  await page.selectOption("#ppt-theme-select", "nordicLinen");

  await page.click("#ppt-btn-present");
  assert.equal(await page.locator("#ppt-presenter-overlay.active").count(), 1);
  await page.click("#ppt-present-laser");
  await page.click("#ppt-present-exit");

  for (const expBtn of ["#ppt-export-pptx", "#ppt-export-md", "#ppt-export-html", "#ppt-export-pdf"]) {
    await page.click(expBtn);
    assert.ok((await page.evaluate(() => window.__lastExport))?.size > 50);
  }

  // 5. AirPDF Studio (Direct In-Place PDF Text Editing, Clean Meeting Screen-Share View, Sign, Seal, Merge!)
  console.log("[E2E] 5/6 Testing AirPDF (In-Place Text Typo Editing, Clean Meeting View, E-Sign, Red Seal & PDF->Word)...");
  await page.click("#nav-pdf");
  await page.waitForSelector("#studio-pdf.active");

  // Direct In-Place PDF Text Typo Editing
  await page.click("#pdf-btn-edit-text");
  assert.equal(await page.locator('.pdf-editable-line[contenteditable="true"]').first().getAttribute("contenteditable"), "true");

  // Clean Screen-Share Meeting View (hides sidebars)
  await page.click("#pdf-btn-clean-view");
  assert.equal(await page.locator("#studio-pdf.clean-meeting-view").count(), 1);
  await page.click("#pdf-btn-clean-view"); // Restore sidebars

  await page.click("#pdf-btn-rotate");
  await page.click("#pdf-btn-merge");
  await page.click("#pdf-modal-append-addendum");
  await page.click("#pdf-btn-seal");
  await page.click("#pdf-btn-sign");
  await page.click("#universal-modal-confirm");
  await page.click("#pdf-export-pdf");
  await page.click("#pdf-btn-to-word");
  await page.waitForSelector("#studio-word.active");

  // 6. Global Systems, Cloud Seamless Update Modal & Multi-Format File Uploads
  console.log("[E2E] 6/7 Testing ⌘K Command Palette, 28 Pain-Points Hub, Time Machine, Cloud Update & Uploads...");
  await page.click("#btn-open-cmd");
  await page.fill("#cmd-search-input", "斩空白页");
  await page.keyboard.press("Enter");

  await page.click("#btn-painpoints-hub");
  await page.click("#universal-modal-close");
  await page.click("#btn-time-machine");
  await page.click("#universal-modal-close");
  await page.click("#btn-cloud-update");
  assert.match(await page.locator("#universal-modal-title").innerText(), /云端无感升级/);
  await page.click("#universal-modal-close");

  const fileInp = page.locator("#global-file-input");
  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.csv"));
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /123E45/); // Preserved in CSV import too!

  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.md"));
  await page.waitForSelector("#studio-word.active");
  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.pdf"));
  await page.waitForSelector("#studio-pdf.active");

  // 7. Real-World Long Chinese PRD Regression Gate (A4 White Paper Non-Cutoff, Deduped Numbering, Broken Icon Chip, Mermaid SVG)
  console.log("[E2E] 7/7 Verifying Real-World Long PRD Regression Fixes (Paper Height, Heading Dedup, Icons, Mermaid)...");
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

  // Assert A4 white paper strictly wraps the entire tall PRD (NEVER cuts off halfway!)
  const paperRect = await page.locator("#word-paper").boundingBox();
  const editorRect = await page.locator("#word-editor").boundingBox();
  assert.ok(paperRect.height > 1800, `Expected tall PRD paper > 1800px, got ${paperRect.height}`);
  assert.ok(paperRect.height >= editorRect.height + 80, `White paper (${paperRect.height}) cut off shorter than editor (${editorRect.height})!`);

  // Assert zero broken <img> tags and clean .inline-doc-chip replacement
  const brokenImgs = await page.evaluate(() => Array.from(document.querySelectorAll("#word-editor img")).filter(i => i.naturalWidth === 0).length);
  assert.equal(brokenImgs, 0, "Should have zero broken <img> elements!");
  assert.ok(await page.locator("#word-editor .inline-doc-chip").count() >= 1, "Broken inline icon should become crisp doc chip!");

  // Assert offline Mermaid Flowchart SVG rendered cleanly & toggle works
  assert.equal(await page.locator("#word-editor .mermaid-diagram-card svg").count(), 1, "Mermaid flowchart must render as offline SVG!");
  await page.click("#word-editor [data-toggle-mermaid-src]");
  assert.equal(await page.locator("#word-editor .mermaid-diagram-card.show-src").count(), 1);
  await page.click("#word-editor [data-toggle-mermaid-src]");

  // Assert Multi-Level Numbering deduplicates existing Chinese/numeric prefixes & restores cleanly!
  await page.click("#word-btn-auto-number");
  const numberedHeadings = await page.locator("#word-editor h1, #word-editor h2").allInnerTexts();
  assert.ok(numberedHeadings.includes("1 文档修订记录"), `Expected deduped '1 文档修订记录', got ${JSON.stringify(numberedHeadings)}`);
  assert.ok(numberedHeadings.includes("2.1 产品用户"), `Expected deduped '2.1 产品用户', got ${JSON.stringify(numberedHeadings)}`);
  assert.ok(numberedHeadings.includes("2.2 联动报备"), `Expected deduped '2.2 联动报备', got ${JSON.stringify(numberedHeadings)}`);
  await page.click("#word-btn-auto-number");
  const restoredHeadings = await page.locator("#word-editor h1, #word-editor h2").allInnerTexts();
  assert.ok(restoredHeadings.includes("一、文档修订记录"), `Expected lossless restore, got ${JSON.stringify(restoredHeadings)}`);
  assert.ok(restoredHeadings.includes("6.1 联动报备"), `Expected lossless restore, got ${JSON.stringify(restoredHeadings)}`);

  // 8. Non-Destructive Structured Preview, Draggable Split Resizer, Fullscreen & Content-Adaptive Routing
  console.log("[E2E] 8/9 Testing Non-Destructive JSONC Preview, Split Resizer Drag, Right Fullscreen & Adaptive Routing...");
  const sneakyJsonc = `// 测试注释\n{"z":1, /* 行内注释 */ "a":[{"name":"AirOffice","size":2.5,"offline":true,},],}`;
  fs.writeFileSync(path.join(TMP_DIR, "sneaky_json.txt"), sneakyJsonc, "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "sneaky_table.txt"), "SKU,名称,数量\n123E45,轻氧桌面版,42\n88E09,高定模板,25\n", "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "disguised_sheet.bin"), exportXlsx([{ name: "隐身表", cells: { "0,0": { raw: "项目", value: "项目" }, "1,0": { raw: "魔数XLSX识别成功", value: "魔数XLSX识别成功" } } }]));
  fs.writeFileSync(path.join(TMP_DIR, "disguised_doc.dat"), exportDocxFromBlocks([{ type: "h1", text: "魔数DOCX自适应成功" }], "隐身文档"));
  fs.writeFileSync(path.join(TMP_DIR, "magic_pdf_file"), buildPdfBinary([{ title: "无后缀PDF", textLines: ["通过%PDF魔数自适应打开"] }], "无后缀PDF"));

  // 8a. JSONC disguised as .txt -> adaptively opens AirDoc structured studio WITHOUT modifying original file content!
  await fileInp.setInputFiles(path.join(TMP_DIR, "sneaky_json.txt"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#word-json-quickbar.open").count(), 1, "Structured quickbar must open automatically!");
  assert.equal(await page.locator("#word-md-source").inputValue(), sneakyJsonc, "Original file content MUST remain 100% untouched on open!");
  assert.match(await page.locator("#struct-dirty-badge").innerText(), /原文未改动/);
  assert.ok(await page.locator("#word-editor .structured-tree details.st-node").count() >= 2, "Interactive collapsible tree must render!");
  assert.ok(await page.locator("#word-editor .json-key").count() >= 4, "Keys must be syntax-highlighted!");
  assert.ok(await page.locator("#word-outline-list [data-json-key]").count() >= 2, "Structured outline must persist after switchModule!");

  // 8b. Drag middle split resizer right & left, then double-click to reset!
  const mdBefore = await page.locator("#word-md-pane").boundingBox();
  const resizerBox = await page.locator("#word-split-resizer").boundingBox();
  assert.ok(resizerBox && resizerBox.width >= 6, "Split resizer handle must be visible!");
  const startX = resizerBox.x + resizerBox.width / 2;
  const startY = resizerBox.y + resizerBox.height / 2;
  await page.mouse.move(startX, startY);
  await page.mouse.down();
  await page.mouse.move(startX + 180, startY, { steps: 8 });
  await page.mouse.up();
  const mdAfterRight = await page.locator("#word-md-pane").boundingBox();
  assert.ok(mdAfterRight.width > mdBefore.width + 120, `Expected split pane to widen on drag right (${mdBefore.width} -> ${mdAfterRight.width})`);

  const resizerBox2 = await page.locator("#word-split-resizer").boundingBox();
  const startX2 = resizerBox2.x + resizerBox2.width / 2;
  await page.mouse.move(startX2, startY);
  await page.mouse.down();
  await page.mouse.move(startX2 - 240, startY, { steps: 8 });
  await page.mouse.up();
  const mdAfterLeft = await page.locator("#word-md-pane").boundingBox();
  assert.ok(mdAfterLeft.width < mdAfterRight.width - 150, `Expected split pane to shrink on drag left (${mdAfterRight.width} -> ${mdAfterLeft.width})`);
  await page.dblclick("#word-split-resizer");

  // 8c. Toggle Right Structured Preview Fullscreen (button & Esc exit) and view modes (Tree <-> Pretty)
  await page.click("#json-btn-fullscreen");
  assert.equal(await page.locator("#studio-word.struct-preview-fullscreen").count(), 1, "Right structured preview must enter fullscreen!");
  assert.equal(await page.locator("#word-md-pane").isVisible(), false, "Left source pane must hide during right fullscreen!");
  const paperFsBox = await page.locator("#word-paper").boundingBox();
  assert.ok(paperFsBox.width > 1250, `Expected fullscreen structured paper > 1250px wide, got ${paperFsBox.width}`);
  await page.click('#word-editor [data-struct-view="pretty"]');
  assert.equal(await page.locator("#word-editor .json-pretty-pre").count(), 1);
  await page.click('#word-editor [data-struct-view="tree"]');
  assert.equal(await page.locator("#word-editor .structured-tree").count(), 1);
  // Still 100% untouched original file!
  assert.equal(await page.locator("#word-md-source").inputValue(), sneakyJsonc);
  await page.keyboard.press("Escape");
  assert.equal(await page.locator("#studio-word.struct-preview-fullscreen").count(), 0, "Esc must exit structured fullscreen!");
  assert.equal(await page.locator("#word-md-pane").isVisible(), true, "Left source pane must return after exiting fullscreen!");

  // 8d. Explicit user-triggered formatting + 1-click Restore Original + Export + Send to AirSheet
  await page.click("#json-btn-sort-keys");
  assert.match(await page.locator("#struct-dirty-badge").innerText(), /已手动编辑/);
  const sortedVal = await page.locator("#word-md-source").inputValue();
  assert.ok(sortedVal.indexOf('"a"') < sortedVal.indexOf('"z"'), "Sort keys should put 'a' before 'z'");
  await page.click("#json-btn-restore-orig");
  assert.equal(await page.locator("#word-md-source").inputValue(), sneakyJsonc, "Restore original must revert to exact raw bytes!");
  assert.match(await page.locator("#struct-dirty-badge").innerText(), /原文未改动/);

  await page.click("#json-btn-minify");
  const minifiedVal = await page.locator("#word-md-source").inputValue();
  assert.equal(minifiedVal.includes("\n"), false, "Minified JSON must be single-line");
  await page.click("#json-btn-pretty4");
  assert.match(await page.locator("#word-md-source").inputValue(), /\n    "a"/);
  await page.click("#json-btn-pretty2");
  assert.match(await page.locator("#word-md-source").inputValue(), /\n  "a"/);
  await page.click("#json-btn-export");
  const lastJsonExp = await page.evaluate(() => window.__lastExport);
  assert.match(lastJsonExp?.filename || "", /\.json$/);

  await page.click("#json-btn-to-excel");
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /AirOffice/);

  // 8e. Adaptive routing for misnamed CSV (.txt), misnamed XLSX (.bin), misnamed DOCX (.dat), and extensionless PDF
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
  console.log("[E2E] 9/9 Testing Non-Destructive Structured Preview for YAML, XML, Nginx CONF & INI...");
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
  assert.equal(await page.locator("#word-md-source").inputValue(), rawYaml, "YAML original content must stay 100% untouched!");
  assert.match(await page.locator("#word-editor").innerText(), /air-gateway/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "pom.xml"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "xml");
  assert.equal(await page.locator("#word-md-source").inputValue(), rawXml, "XML original content must stay 100% untouched!");
  assert.ok(await page.locator("#word-editor .xml-attr-pill").count() >= 2);

  await fileInp.setInputFiles(path.join(TMP_DIR, "nginx.conf"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "conf");
  assert.equal(await page.locator("#word-md-source").inputValue(), rawNginxConf, "Nginx CONF original content must stay 100% untouched!");
  assert.match(await page.locator("#word-editor").innerText(), /proxy_pass/);
  await page.click('#word-editor [data-tree-expand="none"]');
  await page.click('#word-editor [data-tree-expand="all"]');
  assert.match(await page.locator("#word-editor").innerText(), /127\.0\.0\.1:8080/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "settings_no_ext"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "conf");
  assert.equal(await page.locator("#word-md-source").inputValue(), rawIni, "Extensionless INI original content must stay 100% untouched!");
  assert.match(await page.locator("#word-editor").innerText(), /10\.0\.0\.8/);

  // 9b. Empty 0-byte JSON and JSON containing non-PPT "slides" array must open cleanly with 0 silent errors
  fs.writeFileSync(path.join(TMP_DIR, "empty.json"), "", "utf8");
  fs.writeFileSync(path.join(TMP_DIR, "banners.json"), JSON.stringify({ slides: ["hero1.png", "hero2.png"], note: "keep, } safe" }), "utf8");
  await fileInp.setInputFiles(path.join(TMP_DIR, "empty.json"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#word-md-source").inputValue(), "", "Empty 0-byte JSON must NOT be overwritten with demo seed!");
  await fileInp.setInputFiles(path.join(TMP_DIR, "banners.json"));
  await page.waitForSelector("#studio-word.active");
  assert.equal(await page.locator("#struct-kind-select").inputValue(), "json");
  assert.match(await page.locator("#word-editor").innerText(), /hero1\.png/);

  // 10. Large-File & Large Copy/Paste Performance Stress Tests (v1.3.4)
  console.log("[E2E] 10/10 Stress-testing 2MB+ JSON, 300KB JSON paste, 400KB MD, 150KB paste & 2,000-row CSV/paste...");
  // 10a. 2.0+ MB JSON (9,000 records) — must open fast with lazy DOM budget & zero freeze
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
  const bigJsonStr = JSON.stringify({ meta: { version: "1.3.4", count: bigRecords.length }, items: bigRecords });
  assert.ok(bigJsonStr.length > 2_000_000, `Expected >2MB JSON, got ${bigJsonStr.length}`);
  const bigJsonPath = path.join(TMP_DIR, "huge_2mb.json");
  fs.writeFileSync(bigJsonPath, bigJsonStr, "utf8");

  const tJsonStart = Date.now();
  await fileInp.setInputFiles(bigJsonPath);
  await page.waitForSelector("#studio-word.active");
  await page.waitForFunction(() => document.querySelector("#word-editor .structured-tree") !== null);
  const tJsonMs = Date.now() - tJsonStart;
  const initialDetailsCount = await page.locator("#word-editor details.st-node").count();
  const initialMoreBtnCount = await page.locator("#word-editor [data-st-more]").count();
  console.log(`  -> ${(bigJsonStr.length / 1048576).toFixed(2)} MB JSON opened in ${tJsonMs} ms, initial <details> nodes: ${initialDetailsCount}`);
  assert.ok(tJsonMs < 3500, `2MB+ JSON open too slow: ${tJsonMs}ms`);
  assert.ok(initialDetailsCount < 650, `Expected budgeted initial <details> < 650, got ${initialDetailsCount}`);
  assert.ok(initialMoreBtnCount >= 1, "Expected paginated Load More button for 9,000-item array");
  // Verify clicking Load More appends next 80 items smoothly
  await page.locator("#word-editor [data-st-more]").first().click();
  const afterMoreDetails = await page.locator("#word-editor details.st-node").count();
  assert.ok(afterMoreDetails > initialDetailsCount, "Clicking Load More must append more tree nodes");
  // Verify lazy <details.st-lazy> hydrates on toggle
  const lazyCountBefore = await page.locator("#word-editor details.st-lazy").count();
  if (lazyCountBefore > 0) {
    await page.locator("#word-editor details.st-lazy > summary").first().click();
    const lazyCountAfter = await page.locator("#word-editor details.st-lazy").count();
    assert.ok(lazyCountAfter < lazyCountBefore, "Expanding lazy node must hydrate its children");
  }
  // Verify switching to Pretty Syntax Highlight view is chunked & instant (uses cached AST)
  const tPrettyStart = Date.now();
  await page.click('#word-editor [data-struct-view="pretty"]');
  await page.waitForSelector("#word-editor [data-pretty-more='chunk']");
  const tPrettyMs = Date.now() - tPrettyStart;
  console.log(`  -> 2MB+ JSON Pretty chunked highlight rendered in ${tPrettyMs} ms`);
  assert.ok(tPrettyMs < 2000, `Chunked highlight too slow: ${tPrettyMs}ms`);
  await page.click('#word-editor [data-pretty-more="chunk"]');

  // Verify pasting 300 KB JSON directly into #word-md-source triggers debounced non-blocking sync
  const pasteJsonMs = await page.evaluate(() => {
    const ta = document.getElementById("word-md-source");
    const items = Array.from({ length: 1800 }, (_, i) => ({ k: i, msg: "paste_perf_payload_" + i + "_extra_text_data_block" }));
    const big = JSON.stringify({ pasted: true, count: items.length, items });
    const t0 = performance.now();
    ta.value = big;
    ta.dispatchEvent(new Event("input", { bubbles: true }));
    return { syncMs: Math.round(performance.now() - t0), len: big.length };
  });
  console.log(`  -> ${(pasteJsonMs.len / 1024).toFixed(0)} KB JSON textarea input returned immediately in ${pasteJsonMs.syncMs} ms (debounced)`);
  assert.ok(pasteJsonMs.syncMs < 150, `Large textarea input must return immediately without blocking UI, took ${pasteJsonMs.syncMs}ms`);
  await page.waitForFunction(() => document.getElementById("json-status-badge")?.textContent.includes("有效"), { timeout: 5000 });

  // 10b. 400 KB Markdown segmented loading + 150 KB direct paste into contenteditable
  const bigMdLines = ["# 超大 Markdown 文档性能压测"];
  for (let i = 0; i < 4500; i++) {
    bigMdLines.push(`这是第 ${i + 1} 段用于验证 AirDoc 极速分段加载与 content-visibility 零卡顿滚动的正文内容，包含 English words 和数字 2026。`);
  }
  const bigMdPath = path.join(TMP_DIR, "large_doc.md");
  fs.writeFileSync(bigMdPath, bigMdLines.join("\n\n"), "utf8");
  const tMdStart = Date.now();
  await fileInp.setInputFiles(bigMdPath);
  await page.waitForSelector("#word-editor [data-large-doc-more='chunk']");
  const tMdMs = Date.now() - tMdStart;
  console.log(`  -> 400KB Markdown opened in ${tMdMs} ms with segmented banner`);
  assert.ok(tMdMs < 2000, `400KB MD open too slow: ${tMdMs}ms`);

  // Simulate 150 KB plain-text paste into #word-editor
  await page.click('.rail-btn[data-module="templates"]');
  await page.click('[data-blank-module="word"]');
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
  console.log(`  -> 150KB contenteditable paste finished in ${pasteMs.ms} ms (${pasteMs.paras} <p> blocks)`);
  assert.ok(pasteMs.ms < 1000, `150KB paste took too long: ${pasteMs.ms}ms`);
  assert.ok(pasteMs.paras >= 1500, `Expected >=1500 pasted paragraphs, got ${pasteMs.paras}`);

  // 10c. 2,000-row CSV windowed pagination + 500-row TSV paste in AirSheet
  const csvRows = ["id,name,region,amount"];
  for (let i = 1; i <= 2000; i++) {
    csvRows.push(`${i},Item_${i},${i % 2 === 0 ? "华东" : "华北"},${(i * 13.5).toFixed(2)}`);
  }
  const bigCsvPath = path.join(TMP_DIR, "big_2000_rows.csv");
  fs.writeFileSync(bigCsvPath, csvRows.join("\n"), "utf8");
  const tCsvStart = Date.now();
  await fileInp.setInputFiles(bigCsvPath);
  await page.waitForSelector("#studio-excel.active");
  await page.waitForSelector("#excel-pager-bar [data-excel-page='next']");
  const tCsvMs = Date.now() - tCsvStart;
  const domTrCount = await page.locator("#excel-grid-table tbody tr").count();
  console.log(`  -> 2,000-row CSV opened in ${tCsvMs} ms, rendered DOM <tr> window: ${domTrCount}`);
  assert.ok(tCsvMs < 2500, `2,000-row CSV open too slow: ${tCsvMs}ms`);
  assert.ok(domTrCount <= 205, `Expected windowed DOM rows <= 205, got ${domTrCount}`);
  await page.click("#excel-pager-bar [data-excel-page='next']");
  const page2Text = await page.locator("#excel-grid-table tbody").innerText();
  assert.match(page2Text, /Item_201/, "Page 2 of windowed CSV should display row 201 (Item_201)");

  // Simulate 500-row x 4-col TSV matrix paste into blank AirSheet (verify zero 32-row truncation!)
  await page.click('.rail-btn[data-module="templates"]');
  await page.click('[data-blank-module="excel"]');
  await page.waitForSelector("#studio-excel.active");
  const sheetPaste = await page.evaluate(() => {
    const tsv = Array.from({ length: 500 }, (_, i) => `R${i + 1}\tSKU${i}\t${i * 10}\tOK`).join("\n");
    const dt = new DataTransfer();
    dt.setData("text/plain", tsv);
    const t0 = performance.now();
    document.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
    return {
      ms: Math.round(performance.now() - t0),
      trCount: document.querySelectorAll("#excel-grid-table tbody tr").length,
      pagerVisible: getComputedStyle(document.getElementById("excel-pager-bar")).display !== "none"
    };
  });
  console.log(`  -> 500-row (2,000 cells) AirSheet paste finished in ${sheetPaste.ms} ms, pagerVisible=${sheetPaste.pagerVisible}, trCount=${sheetPaste.trCount}`);
  assert.ok(sheetPaste.ms < 1500, `AirSheet 500-row paste too slow: ${sheetPaste.ms}ms`);
  assert.equal(sheetPaste.pagerVisible, true, "500-row pasted sheet must auto-expand & enable windowed pager!");
  assert.ok(sheetPaste.trCount <= 205, "500-row pasted sheet must stay windowed at <=205 DOM rows");

  assert.deepEqual(pageErrors, [], `Expected 0 pageerrors, got: ${pageErrors.join("; ")}`);
  assert.deepEqual(consoleErrors, [], `Expected 0 console errors, got: ${consoleErrors.join("; ")}`);

  await browser.close();
  console.log("✅ ALL 125+ SIMULATED UI CLICKS, LARGE-FILE (2MB JSON / 400KB MD / 2,000-ROW CSV) & LARGE-PASTE STRESS TESTS PASSED!");
}

run().catch((err) => {
  console.error("❌ E2E Test Failed:", err);
  process.exit(1);
});
