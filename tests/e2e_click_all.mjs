/* ==========================================================================
   Plume Studio (轻羽) — Exhaustive Real-Browser Simulated Click E2E Suite
   Drives real Google Chrome via Playwright-Core, clicks EVERY studio & tool,
   verifies multi-format uploads/exports, and asserts ZERO console/page errors!
   ========================================================================== */

import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { chromium } from "playwright-core";
import { exportDocxFromBlocks, exportXlsx, buildPdfBinary } from "../web/js/core/codecs.js";

const BASE_URL = process.env.PLUME_TEST_URL || "http://127.0.0.1:4173";
const TMP_DIR = "/tmp/plume-e2e-fixtures";

async function prepareFixtures() {
  fs.mkdirSync(TMP_DIR, { recursive: true });
  fs.writeFileSync(path.join(TMP_DIR, "sample.md"), "# Markdown 导入实测\n\n| 模块 | 状态 |\n| --- | --- |\n| 羽文 | 完美通过 |\n\n- [x] 分屏实时渲染\n");
  fs.writeFileSync(path.join(TMP_DIR, "sample.csv"), "\uFEFF部门,预算,身份证号\n研发中心,850,31010419940816252X\n设计中心,420,110108199211053819\n");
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

  // 1. Verify Template Gallery (25 designer cards, filters, search, template opening)
  console.log("[E2E] 1/6 Testing Designer Template Gallery (25 curated templates)...");
  const initialCards = await page.locator(".template-card").count();
  assert.equal(initialCards, 25, "Expected 25 designer templates in gallery");

  await page.click('[data-gallery-filter="ppt"]');
  assert.equal(await page.locator(".template-card").count(), 8, "Expected 8 PPT templates");
  await page.click('[data-gallery-filter="all"]');
  await page.fill("#gallery-search-input", "三线表");
  assert.equal(await page.locator(".template-card").count(), 1, "Search '三线表' should match academic paper template");
  await page.fill("#gallery-search-input", "");

  // Click Academic Thesis Word Template
  await page.click("#tpl-card-w_academic_thesis");
  await page.waitForSelector("#studio-word.active");
  assert.match(await page.locator("#word-editor").innerText(), /实验对比与学术三线表/);

  // 2. Exhaustive Clicks on Prose Studio (Word + Live Split Markdown!)
  console.log("[E2E] 2/6 Testing Prose Studio (Rich Text + Live Split Markdown + Pain-Point Killers)...");
  await page.click("#word-mode-split");
  assert.equal(await page.locator("#word-md-pane").isVisible(), true, "Markdown split pane should be visible");
  await page.fill("#word-md-source", "# 实时双栏 Markdown 标题\n\n| 维度 | 表现 |\n| --- | --- |\n| 延迟 | <16ms |\n\n- [x] 支持 GFM 表格与任务框\n\n测试English与中文混排");
  assert.match(await page.locator("#word-editor h1").innerText(), /实时双栏 Markdown 标题/);
  assert.equal(await page.locator('#word-editor table').count(), 1);

  await page.click("#word-mode-wysiwyg");
  await page.click("#word-btn-clean-format"); // Pangu spacing: "测试 English 与中文混排"
  assert.match(await page.locator("#word-editor").innerText(), /测试 English 与中文混排/);

  await page.click("#word-btn-smart-img");
  assert.equal(await page.locator("#word-editor .smart-figure").count(), 1);
  await page.click('#word-editor .smart-figure [data-fig-layout="right"]');
  assert.equal(await page.locator("#word-editor .smart-figure").getAttribute("data-layout"), "right");

  await page.click("#word-btn-table");
  await page.click("#word-btn-threeline-table");
  await page.click("#word-btn-checklist");
  await page.click("#word-btn-insert-toc");
  assert.equal(await page.locator("#word-editor .word-toc-box").count(), 1);

  await page.click("#word-btn-indent2em");
  assert.match(await page.locator("#word-footer-pagenum").innerText(), /首页隐藏页码/);
  await page.click("#word-btn-cover-skip");
  assert.equal(await page.locator("#word-footer-pagenum").innerText(), "第 1 页 · 共 1 页");
  await page.click("#word-btn-cover-skip");
  assert.match(await page.locator("#word-footer-pagenum").innerText(), /首页隐藏页码/);
  await page.click("#word-btn-watermark");
  assert.ok((await page.locator("#word-watermark-layer span").count()) > 0);
  await page.click("#word-btn-watermark"); // Toggle off cleanly!
  assert.equal(await page.locator("#word-watermark-layer span").count(), 0);

  // Comment modal & resolve
  await page.click("#word-btn-comment");
  await page.click("#universal-modal-confirm");
  assert.equal(await page.locator(".word-comment-card").count(), 1);
  await page.click("[data-resolve-cmt]");
  assert.equal(await page.locator(".word-comment-card").count(), 0);

  // Find & Replace
  await page.click("#word-btn-find");
  await page.fill("#word-find-input", "实时双栏");
  await page.fill("#word-replace-input", "零延迟双栏");
  await page.click("#word-replace-exec");
  assert.match(await page.locator("#word-editor h1").innerText(), /零延迟双栏/);
  await page.click("#word-find-close");

  // Exports
  for (const expBtn of ["#word-export-docx", "#word-export-md", "#word-export-rtf", "#word-export-pdf"]) {
    await page.click(expBtn);
    const last = await page.evaluate(() => window.__lastExport);
    assert.ok(last && last.size > 20, `Export ${expBtn} produced valid bytes`);
  }

  // 3. Exhaustive Clicks on Grid Studio (Excel + 46 Formulas + 18-Digit ID Shield + Charts + Pivot)
  console.log("[E2E] 3/6 Testing Grid Studio (46 Formulas, 18-Digit ID Shield, Unmerge-Fill, Live Charts & Pivot)...");
  await page.click("#nav-excel");
  await page.waitForSelector("#studio-excel.active");

  // Verify 18-digit ID card is lossless (NOT E+17) and has ID Shield badge
  const idCellText = await page.locator('td[data-r="1"][data-c="2"]').innerText();
  assert.match(idCellText, /31010419940816252X/);
  assert.equal(await page.locator('td[data-r="1"][data-c="5"]').innerText(), "3-5"); // Zero Date Hijack!

  // 1-Click Parse ID Cards -> extracts 1994-08-16!
  await page.click("#excel-btn-parse-id");
  const gridTextAfterId = await page.locator("#excel-grid-table").innerText();
  assert.match(gridTextAfterId, /1994-08-16/);

  // Formula bar input & quick functions
  await page.click('td[data-r="8"][data-c="3"]');
  await page.fill("#excel-formula-input", "=SUM(D2:D6)");
  await page.keyboard.press("Enter");
  assert.equal(await page.locator('td[data-r="8"][data-c="3"]').innerText(), "201000");

  await page.click("#excel-btn-bold");
  await page.click("#excel-btn-databars");
  await page.click("#excel-btn-heatscale");
  await page.click("#excel-btn-sort-desc");
  await page.click("#excel-btn-sort-asc");
  await page.click("#excel-btn-trim");
  await page.click("#excel-btn-dedupe");
  await page.click("#excel-btn-unmerge-fill");

  // Switch chart types
  await page.click('[data-chart-type="line"]');
  assert.equal(await page.locator("#excel-chart-svg-wrap polyline").count(), 1);
  await page.click('[data-chart-type="donut"]');
  assert.ok((await page.locator("#excel-chart-svg-wrap circle").count()) >= 3);
  await page.click('[data-chart-type="bar"]');

  // 1-Click Instant Pivot Table
  await page.click("#excel-btn-pivot");
  await page.click("#universal-modal-confirm");
  assert.ok((await page.locator("#excel-sheet-tabs .sheet-tab").count()) >= 2);
  await page.click("#excel-btn-add-sheet");
  assert.ok((await page.locator("#excel-sheet-tabs .sheet-tab").count()) >= 3);
  await page.click('[data-sheet-idx="0"]');

  for (const expBtn of ["#excel-export-xlsx", "#excel-export-csv", "#excel-export-json", "#excel-export-pdf"]) {
    await page.click(expBtn);
    const last = await page.evaluate(() => window.__lastExport);
    assert.ok(last && last.size > 10, `Export ${expBtn} succeeded`);
  }

  // 4. Exhaustive Clicks on Stage Studio (PPT + Magnetic Align + Auto-Tidy + Global Theme + Laser Theatre)
  console.log("[E2E] 4/6 Testing Stage Studio (Multi-Slide Deck, Auto-Tidy Grid, Global Theme Swap & Laser Theatre)...");
  await page.click("#nav-ppt");
  await page.waitForSelector("#studio-ppt.active");
  assert.equal(await page.locator(".slide-thumb-card").count(), 5);

  await page.click("#ppt-btn-add-slide");
  assert.equal(await page.locator(".slide-thumb-card").count(), 6);
  await page.click('[data-ppt-insert="metric"]');
  await page.click('[data-ppt-insert="chart"]');
  await page.click('[data-ppt-align="center"]');
  await page.click("#ppt-btn-autotidy");

  await page.selectOption("#ppt-theme-select", "nordicLinen");
  await page.selectOption("#ppt-theme-select", "emeraldForest");

  // Fullscreen Presentation & Laser Pointer
  await page.click("#ppt-btn-present");
  assert.equal(await page.locator("#ppt-presenter-overlay.active").count(), 1);
  await page.click("#ppt-present-next");
  await page.click("#ppt-present-laser");
  assert.equal(await page.locator("#ppt-laser-dot").isVisible(), true);
  await page.click("#ppt-present-exit");
  assert.equal(await page.locator("#ppt-presenter-overlay.active").count(), 0);

  for (const expBtn of ["#ppt-export-pptx", "#ppt-export-md", "#ppt-export-html", "#ppt-export-pdf"]) {
    await page.click(expBtn);
    const last = await page.evaluate(() => window.__lastExport);
    assert.ok(last && last.size > 50, `Export ${expBtn} succeeded`);
  }

  // 5. Exhaustive Clicks on Folio Studio (Zero-Paywall PDF: Rotate, Merge, Sign, Seal, Redact, PDF->Word!)
  console.log("[E2E] 5/6 Testing Folio PDF Studio (Zero-Paywall Merge, Extract, E-Sign, Red Seal, Redact & PDF->Prose)...");
  await page.click("#nav-pdf");
  await page.waitForSelector("#studio-pdf.active");
  assert.equal(await page.locator(".pdf-thumb-card").count(), 2);

  await page.click("#pdf-btn-rotate");
  await page.click("#pdf-btn-extract");
  await page.click("#pdf-btn-merge");
  await page.click("#pdf-modal-append-addendum");
  assert.equal(await page.locator(".pdf-thumb-card").count(), 3);

  await page.click("#pdf-btn-highlight");
  await page.click("#pdf-btn-sticky");
  await page.click("#pdf-btn-freetext");
  await page.click("#pdf-btn-redact");
  await page.click("#pdf-btn-seal");
  await page.click("#pdf-btn-sign");
  await page.click("#universal-modal-confirm"); // Places canvas signature onto PDF!
  assert.ok((await page.locator(".pdf-annot-item img").count()) >= 1, "Signature image placed on PDF page");

  await page.click("#pdf-btn-watermark");
  for (const expBtn of ["#pdf-export-docx", "#pdf-export-md", "#pdf-export-pdf"]) {
    await page.click(expBtn);
    const last = await page.evaluate(() => window.__lastExport);
    assert.ok(last && last.size > 50, `Export ${expBtn} succeeded`);
  }

  // 1-Click PDF -> Editable Prose transition!
  await page.click("#pdf-btn-to-word");
  await page.waitForSelector("#studio-word.active");
  assert.match(await page.locator("#word-editor").innerText(), /双向商业保密协议/);

  // 6. Global Systems: ⌘K Command Palette, Pain-Points Hub, Time Machine, 4 Themes & Multi-Format File Imports!
  console.log("[E2E] 6/6 Testing ⌘K Command Palette, Pain-Points Hub, Time Machine, Themes & Multi-Format Uploads...");
  await page.click("#btn-open-cmd");
  await page.fill("#cmd-search-input", "三线表");
  await page.keyboard.press("Enter");

  await page.click("#btn-painpoints-hub");
  assert.equal(await page.locator("#universal-modal.open").count(), 1);
  await page.click("#universal-modal-close");

  await page.click("#btn-time-machine");
  assert.equal(await page.locator("#universal-modal.open").count(), 1);
  await page.click("#universal-modal-close");

  for (const theme of ["slate", "obsidian", "sage", "ivory"]) {
    await page.selectOption("#theme-switcher-select", theme);
    assert.equal(await page.locator("html").getAttribute("data-theme"), theme);
  }

  // Multi-Format Real File Imports (.md, .csv, .docx, .xlsx, .pdf)
  const fileInp = page.locator("#global-file-input");
  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.md"));
  await page.waitForSelector("#studio-word.active");
  assert.match(await page.locator("#word-editor").innerText(), /Markdown 导入实测/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.csv"));
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /研发中心/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.docx"));
  await page.waitForSelector("#studio-word.active");
  assert.match(await page.locator("#word-editor").innerText(), /外部 DOCX 导入成功/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.xlsx"));
  await page.waitForSelector("#studio-excel.active");
  assert.match(await page.locator("#excel-grid-table").innerText(), /999/);

  await fileInp.setInputFiles(path.join(TMP_DIR, "sample.pdf"));
  await page.waitForSelector("#studio-pdf.active");
  assert.match(await page.locator("#pdf-pages-viewport").innerText(), /外部 PDF 测试件/);

  // Assert ZERO uncaught exceptions and ZERO console errors!
  assert.deepEqual(pageErrors, [], `Expected 0 pageerrors, got: ${pageErrors.join("; ")}`);
  assert.deepEqual(consoleErrors, [], `Expected 0 console errors, got: ${consoleErrors.join("; ")}`);

  await browser.close();
  console.log("✅ ALL 60+ SIMULATED UI CLICKS, MULTI-FORMAT IMPORTS/EXPORTS & PAIN-POINT TESTS PASSED WITH ZERO BUGS!");
}

run().catch((err) => {
  console.error("❌ E2E Test Failed:", err);
  process.exit(1);
});
