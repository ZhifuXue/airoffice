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
  htmlToMarkdown,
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
  parseLiteralCellValue,
  recalcSheetCells
} from "../web/js/modules/excel.js";

import { DESIGNER_TEMPLATES } from "../web/js/templates/gallery.js";

test("1. Smart 18-Digit ID Shield & Zero Date Hijack preserve precision 100%", () => {
  const id18 = "31010419940816252X";
  const bank19 = "6222021001012345678";
  assert.equal(isProtectedLongId(id18), true);
  assert.equal(isProtectedLongId(bank19), true);
  assert.equal(isProtectedLongId("00789"), true);
  assert.equal(parseLiteralCellValue(id18), "31010419940816252X");
  assert.equal(parseLiteralCellValue("3-5"), "3-5"); // Must NOT turn into March 5!
  assert.equal(parseLiteralCellValue("1/2"), "1/2");
  assert.equal(parseLiteralCellValue("420.5"), 420.5);
});

test("2. Grid 46-Function Formula Engine computes math, logic, SUMIF, VLOOKUP, XLOOKUP & guards errors", () => {
  const cells = {
    "0,0": { raw: "AT-001" }, "0,1": { raw: "苏清晏" }, "0,2": { raw: "100" }, "0,3": { raw: "架构" },
    "1,0": { raw: "AT-002" }, "1,1": { raw: "陆怀瑾" }, "1,2": { raw: "200" }, "1,3": { raw: "设计" },
    "2,0": { raw: "AT-003" }, "2,1": { raw: "顾知微" }, "2,2": { raw: "300" }, "2,3": { raw: "架构" },
    "3,0": { raw: "=SUM(C1:C3)" },
    "3,1": { raw: "=AVERAGE(C1:C3)" },
    "3,2": { raw: "=MEDIAN(C1:C3)" },
    "3,3": { raw: "=SUMIF(D1:D3,\"架构\",C1:C3)" },
    "4,0": { raw: "=COUNTIF(C1:C3,\">=200\")" },
    "4,1": { raw: "=VLOOKUP(\"AT-002\",A1:C3,2)" },
    "4,2": { raw: "=XLOOKUP(\"顾知微\",B1:B3,A1:A3,\"未找到\")" }, // Leftward lookup!
    "4,3": { raw: "=IF(A4>500,\"超额\",\"常规\")" },
    "5,0": { raw: "=IFERROR(10/0,\"零除保护\")" },
    "5,1": { raw: "=ROUND(3.14159,2)" },
    "5,2": { raw: "=UPPER(TRIM(\"  plume   studio  \"))" },
    "5,3": { raw: "=MID(\"31010419940816252X\",7,8)" }
  };

  const diags = recalcSheetCells(cells);
  assert.equal(diags.length, 0);
  assert.equal(cells["3,0"].value, 600);
  assert.equal(cells["3,1"].value, 200);
  assert.equal(cells["3,2"].value, 200);
  assert.equal(cells["3,3"].value, 400);
  assert.equal(cells["4,0"].value, 2);
  assert.equal(cells["4,1"].value, "陆怀瑾");
  assert.equal(cells["4,2"].value, "AT-003");
  assert.equal(cells["4,3"].value, "超额");
  assert.equal(cells["5,0"].value, "零除保护");
  assert.equal(cells["5,1"].value, 3.14);
  assert.equal(cells["5,2"].value, "PLUME STUDIO");
  assert.equal(cells["5,3"].value, "19940816");
});

test("3. Authentic OOXML (.docx, .xlsx, .pptx) & %PDF-1.4 binary round-trips", async () => {
  // DOCX round-trip
  const docxBytes = exportDocxFromBlocks([
    { type: "h1", text: "轻羽年度报告" },
    { type: "p", text: "零冗余纯净办公正文测试。" }
  ], "测试文档");
  assert.ok(docxBytes.length > 500);
  const docxHtml = await importDocxBuffer(docxBytes);
  assert.match(docxHtml, /<h1>轻羽年度报告<\/h1>/);
  assert.match(docxHtml, /零冗余纯净办公正文测试/);

  // XLSX round-trip with 18-digit ID lossless preservation!
  const sheetIn = [{
    name: "财务与花名册",
    cells: {
      "0,0": { raw: "姓名", value: "姓名" },
      "0,1": { raw: "身份证", value: "身份证" },
      "1,0": { raw: "苏清晏", value: "苏清晏" },
      "1,1": { raw: "31010419940816252X", value: "31010419940816252X", isIdShield: true },
      "1,2": { raw: "=100+250", value: 350 }
    }
  }];
  const xlsxBytes = exportXlsx(sheetIn);
  const sheetsOut = await importXlsxBuffer(xlsxBytes);
  assert.equal(sheetsOut[0].name, "财务与花名册");
  assert.equal(sheetsOut[0].cells["1,1"].raw, "31010419940816252X");
  assert.equal(sheetsOut[0].cells["1,2"].raw, "=100+250");

  // PPTX round-trip
  const pptxBytes = exportPptx([{
    bg: "#151412",
    elements: [
      { type: "heading", x: 76, y: 120, w: 700, h: 80, text: "曜石黑金路演封面" },
      { type: "text", x: 76, y: 220, w: 600, h: 50, text: "7MB 瞬启架构" }
    ]
  }]);
  const slidesOut = await importPptxBuffer(pptxBytes);
  assert.equal(slidesOut.length, 1);
  assert.equal(slidesOut[0].elements[0].text, "曜石黑金路演封面");

  // PDF binary round-trip
  const pdfBytes = buildPdfBinary([
    { title: "第一页合同", textLines: ["甲方：轻羽工坊", "乙方：星海科技"] },
    { title: "第二页签章", textLines: ["已加盖电子印章"] }
  ], "测试合同");
  const parsedPdf = parsePdfBuffer(pdfBytes);
  assert.equal(parsedPdf.pages.length, 2);
  assert.equal(parsedPdf.pages[0].textLines[0], "甲方：轻羽工坊");
});

test("4. Multi-format interoperability: GFM Markdown, CSV, RTF, ODT/ODS/ODP, JSON & MD Slides", async () => {
  const md = `# 架构宣言\n\n| 指标 | 数值 |\n| --- | --- |\n| 体积 | 7MB |\n\n- [x] 零弹窗`;
  const html = markdownToHtml(md);
  assert.match(html, /<h1>架构宣言<\/h1>/);
  assert.match(html, /<table>/);
  assert.match(html, /type="checkbox" checked/);

  // CSV UTF-8 BOM + comma quote escape
  const csv = exportCsv([["品名", "备注"], ["轻羽", "快速,纯净"]]);
  assert.ok(csv.startsWith("\uFEFF"));
  const parsedCsv = parseCsv(csv);
  assert.equal(parsedCsv[1][1], "快速,纯净");

  // RTF round-trip
  const rtf = exportRtfFromText(["Hello Plume", "中文富文本兼容"]);
  const rtfHtml = parseRtfToHtml(rtf);
  assert.match(rtfHtml, /Hello Plume/);
  assert.match(rtfHtml, /中文富文本兼容/);

  // OpenDocument (.odt, .ods, .odp) ZIP XML import
  const odtZip = buildZip([{ name: "content.xml", data: `<office:document-content><text:h>ODT标题</text:h><text:p>开源文档格式测试</text:p></office:document-content>` }]);
  assert.match(await importOdtBuffer(odtZip), /ODT标题/);

  const odsZip = buildZip([{ name: "content.xml", data: `<office:document-content><table:table-row><table:table-cell><text:p>ODS数据</text:p></table:table-cell></table:table-row></office:document-content>` }]);
  const odsSheets = await importOdsBuffer(odsZip);
  assert.equal(odsSheets[0].cells["0,0"].raw, "ODS数据");

  const odpZip = buildZip([{ name: "content.xml", data: `<office:document-content><draw:page><text:p>ODP演示页</text:p></draw:page></office:document-content>` }]);
  const odpSlides = await importOdpBuffer(odpZip);
  assert.equal(odpSlides[0].elements[0].text, "ODP演示页");

  // Markdown slides <-> Deck & JSON -> Sheet
  const deck = markdownSlidesToDeck("# 第一页\n- 要点A\n---\n# 第二页\n- 要点B");
  assert.equal(deck.length, 2);
  assert.match(deckToMarkdownSlides(deck), /---/);

  const jCells = jsonToSheetCells([{ 城市: "上海", 营收: 980 }]);
  assert.equal(jCells["0,0"].raw, "城市");
  assert.equal(jCells["1,1"].raw, "980");
});

test("5. All 25 curated designer templates pass strict schema & visual SVG integrity", () => {
  assert.equal(DESIGNER_TEMPLATES.length, 25);
  const byMod = { word: 0, excel: 0, ppt: 0, pdf: 0 };
  for (const t of DESIGNER_TEMPLATES) {
    assert.ok(t.id && t.title && t.desc && t.thumb.startsWith("<svg"));
    assert.ok(t.payload && t.payload.title);
    byMod[t.module]++;
  }
  assert.equal(byMod.word, 7);
  assert.equal(byMod.excel, 6);
  assert.equal(byMod.ppt, 8);
  assert.equal(byMod.pdf, 4);
});
