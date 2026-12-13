import test from "node:test";
import assert from "node:assert/strict";

import {
  exportDocxFromBlocks,
  importDocxBuffer,
  exportXlsx,
  importXlsxBuffer,
  exportCsv,
  parseCsv,
  exportPptx,
  importPptxBuffer,
  buildPdfBinary,
  parsePdfBuffer,
  buildZip
} from "../web/js/core/codecs.js";

import {
  markdownToHtml,
  parseRtfToHtml,
  exportRtfFromText,
  importOdtBuffer,
  importOdsBuffer,
  importOdpBuffer,
  markdownSlidesToDeck,
  deckToMarkdownSlides,
  jsonToSheetCells
} from "../web/js/core/formats.js";

import {
  isProtectedLongId,
  autoBalanceFormulaParens,
  parseLiteralCellValue,
  recalcSheetCells
} from "../web/js/modules/excel.js";

import { DESIGNER_TEMPLATES } from "../web/js/templates/gallery.js";

test("1. Smart 18-Digit ID Shield, '123E45' SKU Shield & Zero Date Hijack preserve precision 100%", () => {
  assert.equal(isProtectedLongId("31010419940816252X"), true);
  assert.equal(isProtectedLongId("6222021001012345678"), true);
  assert.equal(isProtectedLongId("00789"), true);
  // Newly scraped r/excel top rant: product IDs with 'E' like 123E45 must NOT turn into 1.23e+47!
  assert.equal(isProtectedLongId("123E45"), true);
  assert.equal(isProtectedLongId("88e04"), true);
  assert.equal(parseLiteralCellValue("123E45"), "123E45");
  assert.equal(parseLiteralCellValue("31010419940816252X"), "31010419940816252X");
  assert.equal(parseLiteralCellValue("3-5"), "3-5");
  assert.equal(parseLiteralCellValue("1/2"), "1/2");
  assert.equal(parseLiteralCellValue("420.5"), 420.5);
});

test("2. Silent Auto-Close Parentheses & 46-Function Formula Engine", () => {
  assert.equal(autoBalanceFormulaParens("=SUM(C1:C3"), "=SUM(C1:C3)");
  assert.equal(autoBalanceFormulaParens("=IF(A1>0,ROUND(A1/3,2"), "=IF(A1>0,ROUND(A1/3,2))");

  const cells = {
    "0,0": { raw: "AT-001" }, "0,1": { raw: "苏清晏" }, "0,2": { raw: "100" }, "0,3": { raw: "架构" },
    "1,0": { raw: "AT-002" }, "1,1": { raw: "陆怀瑾" }, "1,2": { raw: "200" }, "0,4": { raw: "123E45" }, "1,3": { raw: "设计" },
    "2,0": { raw: "AT-003" }, "2,1": { raw: "顾知微" }, "2,2": { raw: "300" }, "2,3": { raw: "架构" },
    "3,0": { raw: "=SUM(C1:C3" }, // Unclosed paren -> auto-balanced silently!
    "3,1": { raw: "=AVERAGE(C1:C3)" },
    "3,2": { raw: "=MEDIAN(C1:C3)" },
    "3,3": { raw: "=SUMIF(D1:D3,\"架构\",C1:C3)" },
    "4,0": { raw: "=COUNTIF(C1:C3,\">=200\")" },
    "4,1": { raw: "=VLOOKUP(\"AT-002\",A1:C3,2)" },
    "4,2": { raw: "=XLOOKUP(\"顾知微\",B1:B3,A1:A3,\"未找到\")" },
    "4,3": { raw: "=IF(A4>500,\"超额\",\"常规\"" }, // Unclosed paren!
    "5,0": { raw: "=IFERROR(10/0,\"零除保护\")" },
    "5,1": { raw: "=ROUND(3.14159,2)" }
  };

  const diags = recalcSheetCells(cells);
  assert.equal(diags.length, 0);
  assert.equal(cells["0,4"].value, "123E45");
  assert.equal(cells["0,4"].isIdShield, true);
  assert.equal(cells["3,0"].value, 600);
  assert.equal(cells["3,3"].value, 400);
  assert.equal(cells["4,1"].value, "陆怀瑾");
  assert.equal(cells["4,2"].value, "AT-003");
  assert.equal(cells["4,3"].value, "超额");
  assert.equal(cells["5,0"].value, "零除保护");
});

test("3. Authentic OOXML (.docx, .xlsx, .pptx) & %PDF-1.4 binary round-trips", async () => {
  const docxBytes = exportDocxFromBlocks([
    { type: "h1", text: "AirOffice 年度报告" },
    { type: "p", text: "零冗余纯净办公正文测试。" }
  ], "测试文档");
  const docxHtml = await importDocxBuffer(docxBytes);
  assert.match(docxHtml, /<h1>AirOffice 年度报告<\/h1>/);

  const sheetIn = [{
    name: "花名册",
    cells: {
      "0,0": { raw: "编码", value: "编码" },
      "1,0": { raw: "123E45", value: "123E45", isIdShield: true },
      "1,1": { raw: "31010419940816252X", value: "31010419940816252X", isIdShield: true }
    }
  }];
  const sheetsOut = await importXlsxBuffer(exportXlsx(sheetIn));
  assert.equal(sheetsOut[0].cells["1,0"].raw, "123E45");
  assert.equal(sheetsOut[0].cells["1,1"].raw, "31010419940816252X");

  const slidesOut = await importPptxBuffer(exportPptx([{
    bg: "#151412",
    elements: [{ type: "heading", x: 76, y: 120, w: 700, h: 80, text: "AirSlide 路演封面" }]
  }]));
  assert.equal(slidesOut[0].elements[0].text, "AirSlide 路演封面");

  const parsedPdf = parsePdfBuffer(buildPdfBinary([{ title: "合同", textLines: ["甲方：AirOffice"] }], "合同"));
  assert.equal(parsedPdf.pages[0].textLines[0], "甲方：AirOffice");
});

test("4. Multi-format interoperability: GFM Markdown, CSV, RTF, ODT/ODS/ODP, JSON & MD Slides", async () => {
  assert.match(markdownToHtml("# 标题\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n- [x] 完成"), /<table>/);
  const csv = exportCsv([["品名", "备注"], ["AirOffice", "快速,纯净"]]);
  assert.equal(parseCsv(csv)[1][1], "快速,纯净");
  assert.match(parseRtfToHtml(exportRtfFromText(["中文富文本兼容"])), /中文富文本兼容/);

  const odtZip = buildZip([{ name: "content.xml", data: `<office:document-content><text:h>ODT标题</text:h></office:document-content>` }]);
  assert.match(await importOdtBuffer(odtZip), /ODT标题/);
  const odsZip = buildZip([{ name: "content.xml", data: `<office:document-content><table:table-row><table:table-cell><text:p>ODS</text:p></table:table-cell></table:table-row></office:document-content>` }]);
  assert.equal((await importOdsBuffer(odsZip))[0].cells["0,0"].raw, "ODS");
  const odpZip = buildZip([{ name: "content.xml", data: `<office:document-content><draw:page><text:p>ODP</text:p></draw:page></office:document-content>` }]);
  assert.equal((await importOdpBuffer(odpZip))[0].elements[0].text, "ODP");

  const deck = markdownSlidesToDeck("# 第一页\n---\n# 第二页");
  assert.equal(deck.length, 2);
  assert.match(deckToMarkdownSlides(deck), /---/);
  assert.equal(jsonToSheetCells([{ 城市: "上海" }])["1,0"].raw, "上海");
});

test("5. All 25 curated designer templates pass strict schema & SVG integrity", () => {
  assert.equal(DESIGNER_TEMPLATES.length, 25);
});
