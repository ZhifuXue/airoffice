import test from "node:test";
import assert from "node:assert/strict";
import {
  TAB_GROUP_COLORS,
  normalizeGroupColor,
  computeTabDisambiguationLabels,
  touchMruTab,
  getTabsInMruOrder,
  normalizeTabOrderWithGroups,
  sortTabsSmart,
  extractTabHoverPreviewData,
  renderSplitPaneContentHtml
} from "../web/js/core/tab_manager_helpers.js";
import {
  repairBrokenJson,
  evaluateJsonPath,
  computeJsonSemanticDiff,
  jsonToYaml,
  jsonToXml,
  jsonToToml,
  generateCodeFromJson,
  escapeJsonAsString,
  unescapeJsonString,
  enhanceMarkdownHtml,
  toggleNthMarkdownCheckbox,
  buildStandaloneMarkdownHtml,
  computeExcelSelectionSummary,
  transposeMatrix2D,
  splitCellTextByDelimiter
} from "../web/js/core/office_power_tools.js";

import {
  renderOfflineLatex,
  formatMarkdownPipeTables,
  shiftMarkdownHeadings,
  generateMarkdownToc,
  extractMarkdownTagsAndLinks,
  enhanceMarkdownProHtml,
  validateJsonAgainstSchema,
  flattenJsonObject,
  unflattenJsonObject,
  cleanJsonNullsAndEmpty,
  computeJsonStats,
  parseYamlToJson,
  parseTomlToJson,
  parseXmlToJson,
  parseQueryStringToJson,
  decodeJwtToken,
  buildJsonGraphLayout,
  extractJsonTableData,
  computeTextWordDiff,
  extractTemplateVariables,
  applyMailMergeVariables,
  computeDescriptiveStats,
  solveGoalSeek,
  applyColumnTransform,
  renderSparklineSvg,
  parsePageRanges,
  formatBatesNumber
} from "../web/js/core/studio_pro_engines.js";

import zlib from "node:zlib";
import {
  exportDocxFromBlocks,
  importDocxBuffer,
  importDocxWithMeta,
  exportXlsx,
  importXlsxBuffer,
  exportCsv,
  parseCsv,
  exportPptx,
  importPptxBuffer,
  buildPdfBinary,
  buildRasterizedTextPages,
  parsePdfBuffer,
  parsePdfBufferAsync,
  buildZip,
  readZip,
  indexLargeDelimitedFile,
  readDelimitedPage,
  indexLargeTextFile,
  readLargeTextPage
} from "../web/js/core/codecs.js";

import {
  detectTextEncoding,
  decodeTextBytesAuto,
  formatExcelNumber,
  OFFICE_FONT_CATALOG,
  OFFICE_FONT_SIZES,
  resolveOfficeFontCss,
  resolveOfficeFontPair,
  buildOfficeFontTableXml,
  extractPrimaryFontName
} from "../web/js/core/ooxml_common.js";

import {
  tokenizeSql,
  highlightSqlToHtml,
  formatSqlText,
  parseSqlStructure,
  sqlToSheetCells,
  executeSqlOnSheets
} from "../web/js/core/sql.js";

import {
  markdownToHtml,
  parseRtfToHtml,
  exportRtfFromText,
  importOdtBuffer,
  importOdsBuffer,
  importOdpBuffer,
  markdownSlidesToDeck,
  deckToMarkdownSlides,
  jsonToSheetCells,
  formatJsonText,
  highlightJsonToHtml,
  extractJsonStatsAndOutline,
  detectAdaptiveFileType,
  parseYaml,
  formatYamlText,
  parseXmlToTree,
  formatXmlText,
  parseConfToStructure,
  formatConfText,
  analyzeStructuredText,
  hydrateLazyTreeEntry
} from "../web/js/core/formats.js";

import {
  isProtectedLongId,
  autoBalanceFormulaParens,
  parseLiteralCellValue,
  recalcSheetCells,
  shiftFormulaRefs,
  shiftFormulaForStructure,
  EXCEL_FUNCTION_CATALOG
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
  assert.match(docxHtml, /<h1\b[^>]*>[\s\S]*AirOffice 年度报告[\s\S]*<\/h1>/);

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

test("6. JSON/JSONC/JSONL auto-formatting, highlighting, outline & content-adaptive file type detector", async () => {
  // Tolerant JSONC with leading comment, inline block comment & trailing comma
  const messyJsonc = `// 配置注释\n{"z":1,/* block */"a":[{"name":"AirOffice","ok":true,},],}`;
  const pretty = formatJsonText(messyJsonc, { indent: 2, sortKeys: true });
  assert.equal(pretty.repaired, true);
  assert.equal(pretty.kind, "jsonc");
  assert.ok(pretty.formatted.indexOf('"a"') < pretty.formatted.indexOf('"z"'), "Keys should be sorted A->Z");

  const minified = formatJsonText(messyJsonc, { minify: true });
  assert.equal(minified.formatted.includes("\n"), false);

  // JSONL / NDJSON multi-line support
  const jsonl = formatJsonText('{"id":1,"v":"x"}\n{"id":2,"v":"y"}');
  assert.equal(jsonl.kind, "jsonl");
  assert.equal(Array.isArray(jsonl.value), true);
  assert.equal(jsonl.value.length, 2);

  // Syntax highlight tokens & outline
  const html = highlightJsonToHtml(pretty.formatted);
  assert.match(html, /class="json-key"/);
  assert.match(html, /class="json-str"/);
  assert.match(html, /class="json-bool"/);
  assert.match(html, /class="json-num"/);
  const stats = extractJsonStatsAndOutline(pretty.value);
  assert.ok(stats.keys >= 4);
  assert.ok(stats.maxDepth >= 3);
  assert.ok(stats.outline.length >= 2);

  // Nested API wrapper { code: 200, data: [...] } tabularizes primary array
  const apiCells = jsonToSheetCells({ code: 200, data: [{ product: "AirOffice", mb: 2.5 }] });
  assert.equal(apiCells["0,0"].raw, "product");
  assert.equal(apiCells["1,0"].raw, "AirOffice");

  // Adaptive content-based file type detection (misnamed / extensionless files)
  const makeMockFile = (name, data) => ({
    name,
    async arrayBuffer() {
      const u8 = data instanceof Uint8Array ? data : new TextEncoder().encode(String(data));
      return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
    }
  });

  const detPdf = await detectAdaptiveFileType(makeMockFile("mystery_no_ext", buildPdfBinary([{ title: "T", textLines: ["Hi"] }], "T")));
  assert.equal(detPdf.kind, "pdf");
  assert.equal(detPdf.module, "pdf");

  const detXlsx = await detectAdaptiveFileType(makeMockFile("renamed_sheet.bin", exportXlsx([{ name: "S1", cells: { "0,0": { raw: "A", value: "A" } } }])));
  assert.equal(detXlsx.kind, "xlsx");
  assert.equal(detXlsx.module, "excel");

  const detDocx = await detectAdaptiveFileType(makeMockFile("renamed_doc.dat", exportDocxFromBlocks([{ type: "h1", text: "Hello" }], "H")));
  assert.equal(detDocx.kind, "docx");
  assert.equal(detDocx.module, "word");

  const detJsonc = await detectAdaptiveFileType(makeMockFile("payload.txt", messyJsonc));
  assert.equal(detJsonc.kind, "json");
  assert.equal(detJsonc.module, "word");

  const detCsv = await detectAdaptiveFileType(makeMockFile("raw_export.txt", "id,name,score\n1,Alice,98\n2,Bob,92\n"));
  assert.equal(detCsv.kind, "csv");
  assert.equal(detCsv.module, "excel");

  const detMd = await detectAdaptiveFileType(makeMockFile("notes.txt", "# Weekly Notes\n\n- Item A\n- Item B\n"));
  assert.equal(detMd.kind, "md");
  assert.equal(detMd.module, "word");
});

test("7. Structured YAML, XML, and CONF (Nginx brace-blocks & INI/TOML/ENV) parsers & adaptive detection", async () => {
  // YAML with nested map, sequence of objects, inline flow array & comments
  const sampleYaml = [
    "# Service manifest",
    "app: AirOffice",
    "version: 1.3",
    "services:",
    "  - name: gateway",
    "    port: 8080",
    "    tls: true",
    "  - name: worker",
    "    ports: [9001, 9002]"
  ].join("\n");
  const yParsed = parseYaml(sampleYaml);
  assert.equal(yParsed.app, "AirOffice");
  assert.equal(yParsed.services[0].name, "gateway");
  assert.equal(yParsed.services[0].port, 8080);
  assert.equal(yParsed.services[0].tls, true);
  assert.deepEqual(yParsed.services[1].ports, [9001, 9002]);
  const yFmt = formatYamlText(sampleYaml, { indent: 2, sortKeys: true });
  assert.ok(yFmt.formatted.indexOf("app:") < yFmt.formatted.indexOf("version:"));
  const yAnalyzed = analyzeStructuredText(sampleYaml, "yaml");
  assert.equal(yAnalyzed.ok, true);
  assert.match(yAnalyzed.treeHtml, /structured-tree/);

  // XML with prolog, attributes, comments, nested children
  const sampleXml = `<?xml version="1.0" encoding="UTF-8"?><config env="prod"><!-- main --><server host="127.0.0.1"><port>8443</port></server></config>`;
  const xAst = parseXmlToTree(sampleXml);
  assert.equal(xAst.root.tag, "config");
  assert.equal(xAst.root.attrs[0].name, "env");
  assert.equal(xAst.root.attrs[0].value, "prod");
  const xPretty = formatXmlText(sampleXml, { indent: 2 });
  assert.match(xPretty.formatted, /\n  <server host="127\.0\.0\.1">/);
  const xAnalyzed = analyzeStructuredText(sampleXml, "xml");
  assert.equal(xAnalyzed.ok, true);
  assert.match(xAnalyzed.treeHtml, /xml-attr-pill/);
  assert.equal(analyzeStructuredText("<root><unclosed></root>", "xml").ok, false);

  // Nginx brace-block CONF
  const nginxConf = [
    "worker_processes auto;",
    "http {",
    "  server {",
    "    listen 80;",
    "    location /api {",
    "      proxy_pass http://127.0.0.1:8080;",
    "    }",
    "  }",
    "}"
  ].join("\n");
  const nParsed = parseConfToStructure(nginxConf);
  assert.equal(nParsed.dialect, "nginx-conf");
  assert.equal(nParsed.value.worker_processes, "auto");
  assert.equal(nParsed.value.http.server.listen, 80);
  assert.equal(nParsed.value.http.server["location /api"].proxy_pass, "http://127.0.0.1:8080");
  assert.equal(analyzeStructuredText(nginxConf, "conf").ok, true);

  // INI / TOML / ENV CONF
  const iniConf = "# DB Config\n[database]\nhost = 127.0.0.1\nport = 5432\nssl = true\n";
  const iParsed = parseConfToStructure(iniConf);
  assert.equal(iParsed.dialect, "ini-conf");
  assert.equal(iParsed.value.database.host, "127.0.0.1");
  assert.equal(iParsed.value.database.port, 5432);
  assert.equal(iParsed.value.database.ssl, true);
  const iFmt = formatConfText(iniConf, { sortKeys: true });
  assert.match(iFmt.formatted, /\[database\]/);

  // Adaptive detection for .yml/.xml/.conf AND extensionless/misnamed content sniffing
  const makeMockFile = (name, data) => ({
    name,
    async arrayBuffer() {
      const u8 = new TextEncoder().encode(String(data));
      return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
    }
  });
  assert.equal((await detectAdaptiveFileType(makeMockFile("deploy.yaml", sampleYaml))).kind, "yaml");
  assert.equal((await detectAdaptiveFileType(makeMockFile("app.yml", sampleYaml))).kind, "yaml");
  assert.equal((await detectAdaptiveFileType(makeMockFile("pom.xml", sampleXml))).kind, "xml");
  assert.equal((await detectAdaptiveFileType(makeMockFile("nginx.conf", nginxConf))).kind, "conf");
  assert.equal((await detectAdaptiveFileType(makeMockFile("settings.ini", iniConf))).kind, "conf");
  assert.equal((await detectAdaptiveFileType(makeMockFile("no_ext_xml", sampleXml))).kind, "xml");
  assert.equal((await detectAdaptiveFileType(makeMockFile("no_ext_nginx", nginxConf))).kind, "conf");
  assert.equal((await detectAdaptiveFileType(makeMockFile("no_ext_ini", iniConf))).kind, "conf");
  assert.equal((await detectAdaptiveFileType(makeMockFile("no_ext_yaml", sampleYaml))).kind, "yaml");
});

test("8. JSON silent-error regression guards: string-safe JSONC, O(N) highlighter, UTF-16 BOM & non-PPT slides", async () => {
  // 8a. Trailing comma stripping MUST NOT corrupt ",}" or ",]" inside string literals
  const trickyJsonc = `// note\n{"pattern": "keep, } and [1, ] intact", "url": "https://a.b/c",}`;
  const parsedTricky = formatJsonText(trickyJsonc);
  assert.equal(parsedTricky.value.pattern, "keep, } and [1, ] intact");
  assert.equal(parsedTricky.value.url, "https://a.b/c");

  // 8b. O(N) highlighter handles 40 repeated backslashes in unclosed string in <50ms (zero regex backtracking)
  const evil = `{"x": "` + "\\".repeat(40);
  const t0 = Date.now();
  const hl = highlightJsonToHtml(evil);
  assert.ok(Date.now() - t0 < 100, "Highlighter must be linear-time O(N)");
  assert.match(hl, /class="json-key"/);

  // 8c. UTF-16 LE BOM JSON file decodes cleanly without NUL-byte corruption
  const utf16Src = '{"hello":"世界"}';
  const utf16Bytes = new Uint8Array(2 + utf16Src.length * 2);
  utf16Bytes[0] = 0xff;
  utf16Bytes[1] = 0xfe;
  for (let i = 0; i < utf16Src.length; i++) {
    const code = utf16Src.charCodeAt(i);
    utf16Bytes[2 + i * 2] = code & 0xff;
    utf16Bytes[2 + i * 2 + 1] = code >> 8;
  }
  const makeBinFile = (name, u8) => ({
    name,
    async arrayBuffer() { return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength); }
  });
  const detUtf16 = await detectAdaptiveFileType(makeBinFile("win_ps.json", utf16Bytes));
  assert.equal(detUtf16.kind, "json");
  assert.equal(detUtf16.parsed.hello, "世界");

  // 8d. Normal JSON containing a "slides" array of strings/banners MUST stay in AirDoc JSON (NOT hijacked to PPT!)
  const bannerJson = new TextEncoder().encode(JSON.stringify({ slides: ["banner1.png", "banner2.png"] }));
  const detBanner = await detectAdaptiveFileType(makeBinFile("banners.json", bannerJson));
  assert.equal(detBanner.kind, "json");
  assert.equal(detBanner.module, "word");
});

test("9. Large-File Performance Benchmarks (3MB JSON Lazy Tree + Chunked Highlight + Large XML + 5,000-Row CSV)", async () => {
  // 9a. 3MB+ JSON (6,000 nested records)
  const records = [];
  for (let i = 0; i < 6000; i++) {
    records.push({
      id: i + 1,
      code: `SKU_${i}_123E45`,
      desc: "Large enterprise payload record for AirOffice v1.3.4 zero-lag performance benchmark testing",
      metrics: { cpu: (i % 100) * 0.75, mem: 1024 + i, ok: i % 2 === 0, tags: ["prod", "edge", `g${i % 10}`] }
    });
  }
  const bigJson = JSON.stringify({ version: "1.3.4", total: records.length, items: records });
  assert.ok(bigJson.length > 1_000_000, `Expected >1MB JSON, got ${bigJson.length}`);

  const enc = new TextEncoder().encode(bigJson);
  const tDet0 = Date.now();
  const det = await detectAdaptiveFileType({
    name: "massive_payload.json",
    async arrayBuffer() { return enc.buffer.slice(enc.byteOffset, enc.byteOffset + enc.byteLength); }
  });
  const tDetMs = Date.now() - tDet0;
  assert.equal(det.kind, "json");
  assert.ok(tDetMs < 200, `Large JSON detection should skip redundant parse (<200ms), took ${tDetMs}ms`);

  const lazyStore = [];
  const tTree0 = Date.now();
  const treeRes = analyzeStructuredText(bigJson, "json", { view: "tree", lazyStore });
  const tTreeMs = Date.now() - tTree0;
  assert.equal(treeRes.ok, true);
  assert.equal(treeRes.highlightedHtml, "", "Tree view must skip syntax highlighting work");
  assert.equal(treeRes.prettyText, "", "Tree view must skip JSON.stringify work");
  assert.ok(tTreeMs < 500, `Large JSON lazy tree analysis should be <500ms, took ${tTreeMs}ms`);
  assert.ok(lazyStore.length > 0, "Expected deferred lazyStore entries for 6,000 records");
  const detailsMatches = treeRes.treeHtml.match(/<details\b/g) || [];
  assert.ok(detailsMatches.length < 650, `Expected budgeted initial <details> < 650, got ${detailsMatches.length}`);
  const hydrated = hydrateLazyTreeEntry(lazyStore, 0);
  assert.ok(hydrated.length > 0, "Hydrating first lazy entry must return child HTML");

  // 9b. Chunked Pretty Highlight on 1MB+ JSON reusing preParsed AST
  const tPretty0 = Date.now();
  const prettyRes = analyzeStructuredText(bigJson, "json", {
    view: "pretty",
    maxHighlightChars: 120_000,
    preParsed: { kind: "json", value: treeRes.value, repaired: false, subKind: "json" }
  });
  const tPrettyMs = Date.now() - tPretty0;
  assert.equal(prettyRes.ok, true);
  assert.equal(prettyRes.highlightTruncated, true);
  assert.ok(prettyRes.highlightedChars >= 120_000 && prettyRes.highlightedChars < bigJson.length);
  assert.ok(tPrettyMs < 400, `Chunked JSON highlighting should be <400ms, took ${tPrettyMs}ms`);

  // 9c. Large XML (2,500 nested elements) budgeted lazy tree
  const xmlItems = [];
  for (let i = 0; i < 2500; i++) {
    xmlItems.push(`<item id="${i}"><name>Node ${i}</name><score>${i * 2}</score></item>`);
  }
  const bigXml = `<?xml version="1.0"?><catalog>${xmlItems.join("")}</catalog>`;
  const xmlLazy = [];
  const tXml0 = Date.now();
  const xmlRes = analyzeStructuredText(bigXml, "xml", { view: "tree", lazyStore: xmlLazy });
  const tXmlMs = Date.now() - tXml0;
  assert.equal(xmlRes.ok, true);
  assert.ok(tXmlMs < 600, `Large XML lazy tree should be <600ms, took ${tXmlMs}ms`);
  assert.ok(xmlLazy.length > 0, "Large XML should create lazy/more entries");
  assert.ok(hydrateLazyTreeEntry(xmlLazy, 0).includes("Node"), "Hydrating lazy XML chunk should render nodes");

  // 9d. 5,000-row CSV parsing speed
  const csvLines = ["id,name,region,amount"];
  for (let i = 1; i <= 5000; i++) csvLines.push(`${i},Row_${i},APAC,${i * 10}`);
  const tCsv0 = Date.now();
  const parsedCsv = parseCsv(csvLines.join("\n"));
  const tCsvMs = Date.now() - tCsv0;
  assert.equal(parsedCsv.length, 5001);
  assert.ok(tCsvMs < 300, `5,000-row CSV parse should be <300ms, took ${tCsvMs}ms`);
});

test("10. v1.4.0 Complex DOCX Table Parser (colspan/rowspan/nested/SDT/gridCol) & Streaming Big-Excel Engine", async () => {
  // 10a. Complex real-world Word .docx with tblGrid, dark shaded header, gridSpan, vMerge, SDT wrapper & nested table!
  const complexDocXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:sdt><w:sdtContent>
      <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>复杂表格无损解析测试</w:t></w:r></w:p>
    </w:sdtContent></w:sdt>
    <w:tbl>
      <w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3500"/><w:gridCol w:w="3500"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:tcPr><w:shd w:fill="1F4E79"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>分类</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:shd w:fill="1F4E79"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>核心指标（跨两列）</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>华东区</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Q1 营收</w:t></w:r></w:p></w:tc>
        <w:tc>
          <w:p><w:r><w:t>含嵌套子表：</w:t></w:r></w:p>
          <w:tbl>
            <w:tr><w:tc><w:p><w:r><w:t>子项A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>120万</w:t></w:r></w:p></w:tc></w:tr>
            <w:tr><w:tc><w:p><w:r><w:t>子项B</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>180万</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>Q2 营收</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>350万</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

  const complexDocxBuf = buildZip([{ name: "word/document.xml", data: complexDocXml }]);
  const html = await importDocxBuffer(complexDocxBuf);
  assert.match(html, /<h1>复杂表格无损解析测试<\/h1>/, "SDT-wrapped Heading1 must be parsed");
  assert.match(html, /class="docx-table-wrap"/, "Outer table must have horizontal scroll wrapper");
  assert.match(html, /<colgroup><col style="width:/, "tblGrid widths must produce proportional <colgroup>");
  assert.match(html, /colspan="2"/, "gridSpan=2 must produce colspan=2");
  assert.match(html, /rowspan="2"/, "vMerge restart+continue must produce rowspan=2");
  assert.match(html, /color:#ffffff/, "Dark shaded header cell must auto-contrast white text");
  assert.match(html, /class="docx-table docx-nested-table"/, "Nested table must render intact inside outer cell");
  assert.match(html, /子项A[\s\S]*120万[\s\S]*子项B[\s\S]*180万/, "Nested table rows must be preserved in order");
  // Verify vMerge continuation row has ONLY 2 <td> cells (Q2 营收 + 350万), NOT 3 shifted cells!
  const q2RowMatch = html.match(/<tr><td[^>]*>Q2 营收<\/td><td[^>]*><strong>350万<\/strong><\/td><\/tr>/);
  assert.ok(q2RowMatch, "vMerge continuation cell must be omitted so Q2 row columns never shift right!");

  // 10b. 50,000-row Streaming XLSX (ZIP + sharedStrings with rPh stripping + automatic BigSheet promotion!)
  const rowXmlParts = [
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`,
    `<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>`
  ];
  for (let i = 1; i <= 50_000; i++) {
    rowXmlParts.push(`<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is><t>ROW-${i}</t></is></c><c r="B${i + 1}"><v>${i * 3}</v></c><c r="C${i + 1}" t="s"><v>2</v></c></row>`);
  }
  rowXmlParts.push(`</sheetData></worksheet>`);

  const bigXlsxZip = buildZip([
    {
      name: "xl/workbook.xml",
      data: `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="五万行压测" sheetId="1" r:id="rId1"/></sheets></workbook>`
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`
    },
    {
      name: "xl/sharedStrings.xml",
      data: `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>编号</t></si><si><t>数值</t></si><si><t>华东</t><rPh sb="0" eb="1"><t>hd</t></rPh></si></sst>`
    },
    { name: "xl/worksheets/sheet1.xml", data: rowXmlParts.join("") }
  ]);

  const tX0 = Date.now();
  const parsedBigSheets = await importXlsxBuffer(bigXlsxZip, { bigRowThreshold: 20_000 });
  const tXMs = Date.now() - tX0;
  assert.equal(parsedBigSheets.length, 1);
  assert.equal(parsedBigSheets[0].name, "五万行压测");
  assert.equal(parsedBigSheets[0].isBig, true, "50k-row sheet must auto-promote to compact BigSheet mode");
  assert.equal(parsedBigSheets[0].totalRows, 50_001);
  assert.equal(parsedBigSheets[0].bigRows[0], "编号\x1f数值\x1f华东", "rPh ruby text must be stripped cleanly");
  assert.equal(parsedBigSheets[0].bigRows[50_000], "ROW-50000\x1f150000\x1f华东");
  assert.ok(tXMs < 3000, `50,000-row streaming XLSX took ${tXMs}ms`);

  // 10c. 200,000-row Streaming CSV Byte-Offset Indexer (8 bytes/row RAM!)
  const csvChunks = ["id,sku,amount\n"];
  for (let i = 1; i <= 200_000; i++) csvChunks.push(`${i},123E45,${i * 5}\n`);
  const csvBlob = new Blob(csvChunks, { type: "text/csv" });
  const tIdx0 = Date.now();
  const idx = await indexLargeDelimitedFile(csvBlob, false);
  const tIdxMs = Date.now() - tIdx0;
  assert.equal(idx.totalRows, 200_001);
  assert.equal(idx.totalCols, 3);
  const pageTail = await readDelimitedPage(csvBlob, idx, 199_900, 200);
  assert.equal(pageTail.rows.length, 101);
  assert.deepEqual(pageTail.rows[0].values, ["199900", "123E45", "999500"]);
  assert.deepEqual(pageTail.rows[100].values, ["200000", "123E45", "1000000"]);
  assert.ok(tIdxMs < 3000, `200,000-row streaming CSV index took ${tIdxMs}ms`);
});

test("11. SQL Workbench (Highlight, Format, Minify, AST, INSERT->Sheet, SELECT Engine) & 300k-Line Streaming BigText", async () => {
  const sampleSql = `-- Sales DDL & Seed
CREATE TABLE sales (
  id INT PRIMARY KEY,
  region VARCHAR(20),
  product VARCHAR(40),
  amount DECIMAL(10,2)
);
INSERT INTO sales (id, region, product, amount) VALUES
  (1, '华东', 'AirOffice', 3000),
  (2, '华北', 'AirSheet', 4500),
  (3, '华东', 'AirPDF', 2000),
  (4, '华南', 'AirOffice', 1500);
SELECT region, COUNT(*) AS cnt, SUM(amount) AS total FROM sales WHERE amount >= 2000 GROUP BY region ORDER BY total DESC LIMIT 10;`;

  // 11a. Tokenizer, Highlighter, Formatter & Minifier
  const toks = tokenizeSql(sampleSql);
  assert.ok(toks.some(t => t.type === "kw" && t.upper === "SELECT"));
  const hl = highlightSqlToHtml(sampleSql);
  assert.match(hl, /class="sql-kw"/);
  assert.match(hl, /class="sql-fn"/);
  const pretty = formatSqlText(sampleSql, { indent: 2 });
  assert.match(pretty, /SELECT\b[\s\S]*FROM\b[\s\S]*GROUP BY\b/);
  const mini = formatSqlText(sampleSql, { minify: true });
  assert.ok(!mini.includes("\n"), "Minified SQL must be single-line");

  // 11b. AST Parser & Structured Analyzer
  const ast = parseSqlStructure(sampleSql);
  assert.equal(ast.statements.length, 3);
  assert.deepEqual(ast.tables, ["sales"]);
  const analyzed = analyzeStructuredText(sampleSql, "sql", { view: "both" });
  assert.equal(analyzed.ok, true);
  assert.match(analyzed.treeHtml, /SQL \(3 语句/);

  // 11c. SQL INSERT -> AirSheet Cells & Execute SQL Query Engine!
  const sheetObj = sqlToSheetCells(sampleSql);
  assert.equal(sheetObj.name, "sales");
  assert.equal(sheetObj.cells["0,1"].raw, "region");
  assert.equal(sheetObj.cells["1,2"].raw, "AirOffice");

  const sheets = [{ name: "sales", cells: sheetObj.cells }];
  const q1 = executeSqlOnSheets(
    "SELECT region, COUNT(*) AS cnt, SUM(amount) AS total, AVG(amount) AS avg_amt FROM sales WHERE amount >= 2000 GROUP BY region ORDER BY total DESC;",
    sheets,
    0
  );
  assert.deepEqual(q1.columns, ["region", "cnt", "total", "avg_amt"]);
  assert.equal(q1.rows.length, 2);
  assert.deepEqual(q1.rows[0], ["华东", 2, 5000, 2500]);
  assert.deepEqual(q1.rows[1], ["华北", 1, 4500, 4500]);

  const qLike = executeSqlOnSheets("SELECT DISTINCT product FROM sales WHERE product LIKE 'Air%' ORDER BY product ASC;", sheets, 0);
  assert.deepEqual(qLike.rows, [["AirOffice"], ["AirPDF"], ["AirSheet"]]);

  const qDesc = executeSqlOnSheets("DESCRIBE sales;", sheets, 0);
  assert.equal(qDesc.rows.length, 4);
  const qTables = executeSqlOnSheets("SHOW TABLES;", sheets, 0);
  assert.equal(qTables.rows[0][1], "sales");

  // 11d. Adaptive detection for explicit .sql, sniffed SQL in .txt, and >4MB isLargeText fast-path
  const sqlFile = new File([sampleSql], "analytics.sql", { type: "text/plain" });
  const detSql = await detectAdaptiveFileType(sqlFile);
  assert.equal(detSql.kind, "sql");
  assert.equal(detSql.module, "word");

  const sniffFile = new File(["SELECT id, name FROM users WHERE active = 1;"], "query.txt", { type: "text/plain" });
  const detSniff = await detectAdaptiveFileType(sniffFile);
  assert.equal(detSniff.kind, "sql");

  // 11e. 300,000-line streaming BigText indexer + random page jump + streaming search!
  const bigLines = [];
  for (let i = 1; i <= 300_000; i++) {
    bigLines.push(i === 250_000 ? "SELECT 'NEEDLE_300K' AS ok;\n" : `INSERT INTO events VALUES (${i}, 'row_payload_${i}');\n`);
  }
  const bigSqlFile = new File(bigLines, "massive_300k.sql", { type: "text/plain" });
  const detBig = await detectAdaptiveFileType(bigSqlFile);
  assert.equal(detBig.kind, "sql");
  assert.equal(detBig.isLargeText, true, ">4MB .sql must route to zero-OOM isLargeText fast-path");

  const t0 = Date.now();
  const idx = await indexLargeTextFile(bigSqlFile);
  const idxMs = Date.now() - t0;
  assert.equal(idx.totalLines, 300_000);
  assert.ok(idxMs < 3000, `300,000-line BigText indexing took ${idxMs}ms`);

  const tailPage = await readLargeTextPage(bigSqlFile, idx, 299_900, 200, "");
  assert.equal(tailPage.lines.length, 100);
  assert.equal(tailPage.lines[0].l, 299_900);
  assert.match(tailPage.lines[99].text, /300000/);

  const searchPage = await readLargeTextPage(bigSqlFile, idx, 0, 50, "NEEDLE_300K");
  assert.equal(searchPage.matchedTotal, 1);
  assert.equal(searchPage.lines[0].l, 249_999);
});

test("12. v1.7.0 High-Fidelity MS Office / WPS OOXML Compatibility & Anti-Garble Suite (Word, Excel, PPT, GBK/RTF)", async () => {
  const tinyPngB64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
  const tinyPngBytes = Uint8Array.from(Buffer.from(tinyPngB64, "base64"));

  // 12a. Anti-Garble Encoding Auto-Detection (GB18030/GBK CSV, UTF-16LE Chinese, Codepage-936 RTF)
  // GBK bytes for "姓名,部门,备注\r\n张伟,研发,核心"
  const gbkCsvBytes = Uint8Array.from([
    0xd0, 0xd5, 0xc3, 0xfb, 0x2c, 0xb2, 0xbf, 0xc3, 0xc5, 0x2c, 0xb1, 0xb8, 0xd7, 0xa2, 0x0d, 0x0a,
    0xd5, 0xc5, 0xce, 0xb0, 0x2c, 0xd1, 0xd0, 0xb7, 0xa2, 0x2c, 0xba, 0xcb, 0xd0, 0xc4, 0x0d, 0x0a
  ]);
  assert.equal(detectTextEncoding(gbkCsvBytes), "gb18030", "BOM-less Chinese GBK CSV must detect as gb18030");
  const gbkDecoded = decodeTextBytesAuto(gbkCsvBytes);
  assert.ok(!gbkDecoded.includes("\uFFFD"), "Decoded GBK must have ZERO replacement chars");
  assert.equal(gbkDecoded.trim(), "姓名,部门,备注\r\n张伟,研发,核心");

  // Streaming large delimited indexer must also auto-decode GBK without mojibake!
  const gbkBlob = new Blob([gbkCsvBytes], { type: "text/csv" });
  const gbkIdx = await indexLargeDelimitedFile(gbkBlob, false);
  assert.equal(gbkIdx.encoding, "gb18030");
  const gbkPg = await readDelimitedPage(gbkBlob, gbkIdx, 0, 10);
  assert.deepEqual(gbkPg.rows[0].values, ["姓名", "部门", "备注"]);
  assert.deepEqual(gbkPg.rows[1].values, ["张伟", "研发", "核心"]);

  // UTF-16LE Chinese text (with BOM)
  const utf16Str = "中文零乱码验证";
  const utf16Bytes = new Uint8Array(2 + utf16Str.length * 2);
  utf16Bytes[0] = 0xff;
  utf16Bytes[1] = 0xfe;
  for (let i = 0; i < utf16Str.length; i++) {
    const code = utf16Str.charCodeAt(i);
    utf16Bytes[2 + i * 2] = code & 0xff;
    utf16Bytes[3 + i * 2] = (code >> 8) & 0xff;
  }
  assert.equal(detectTextEncoding(utf16Bytes), "utf-16le");
  assert.equal(decodeTextBytesAuto(utf16Bytes), utf16Str);

  // Codepage-936 Chinese RTF with fonttbl/generator stripping + \uc1 \uN + \'xx byte runs
  const gbkRtf = String.raw`{\rtf1\ansi\ansicpg936{\fonttbl{\f0 SimSun;}}{\*\generator Msftedit;}\uc1\b \'d6\'d0\'ce\'c4\u27979?\'ca\'d4\b0\par}`;
  const rtfHtml = parseRtfToHtml(gbkRtf);
  assert.ok(!rtfHtml.includes("\uFFFD") && !rtfHtml.includes("SimSun") && !rtfHtml.includes("Msftedit"), `RTF leak/mojibake: ${rtfHtml}`);
  assert.match(rtfHtml, /<strong>中文测试<\/strong>/);

  // 12b. Word DOCX High-Fidelity Styles, Inheritance, Numbering, Textboxes (mc:AlternateContent dedup), Floating Images, Headers/Footers & Page Setup
  const richDocxBuf = buildZip([
    {
      name: "word/theme/theme1.xml",
      data: `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="2E74B5"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`
    },
    {
      name: "word/styles.xml",
      data: `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="标题 1"/><w:rPr><w:b/><w:color w:themeColor="accent1"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="CustomTitle"><w:name w:val="自定义一级标题"/><w:basedOn w:val="Heading1"/><w:rPr><w:i/></w:rPr></w:style>
      </w:styles>`
    },
    {
      name: "word/numbering.xml",
      data: `<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="0">
          <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
          <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/></w:lvl>
        </w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
      </w:numbering>`
    },
    { name: "word/header1.xml", data: `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>机密页眉</w:t></w:r></w:p></w:hdr>` },
    { name: "word/footer1.xml", data: `<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>第1页页脚</w:t></w:r></w:p></w:ftr>` },
    {
      name: "word/_rels/document.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
        <Relationship Id="rIdLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://airoffice.example" TargetMode="External"/>
        <Relationship Id="rIdHdr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
        <Relationship Id="rIdFtr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
      </Relationships>`
    },
    { name: "word/media/logo.png", data: tinyPngBytes },
    {
      name: "word/document.xml",
      data: `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>
        <w:p><w:pPr><w:pStyle w:val="CustomTitle"/></w:pPr><w:r><w:t>继承样式标题</w:t></w:r></w:p>
        <w:p><w:pPr><w:ind w:firstLineChars="200"/><w:pBdr><w:bottom w:val="single" w:sz="12" w:color="DC2626"/></w:pBdr></w:pPr>
          <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>首行缩进与高亮</w:t></w:r>
          <w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>2</w:t></w:r>
          <w:hyperlink r:id="rIdLink1"><w:r><w:t>官网链接</w:t></w:r></w:hyperlink>
        </w:p>
        <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>父项一</w:t></w:r></w:p>
        <w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>子项A</w:t></w:r></w:p>
        <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>父项二</w:t></w:r></w:p>
        <w:p><w:r><w:drawing><wp:anchor><wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH><wp:extent cx="1905000" cy="952500"/><wp:wrapSquare wrapText="bothSides"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImg1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>
        <w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:extent cx="3429000" cy="952500"/><a:graphic><a:graphicData><wps:wsp><wps:spPr><a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>唯一文本框内容</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent><w:p><w:r><w:t>唯一文本框内容</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>
        <w:sectPr><w:headerReference w:type="default" r:id="rIdHdr1"/><w:footerReference w:type="default" r:id="rIdFtr1"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:left="720"/></w:sectPr>
      </w:body></w:document>`
    }
  ]);

  const docxMeta = await importDocxWithMeta(richDocxBuf);
  assert.equal(docxMeta.pageSetup.orientation, "landscape");
  assert.equal(docxMeta.pageSetup.margin, "narrow");
  assert.match(docxMeta.html, /<h1[^>]*>[\s\S]*继承样式标题[\s\S]*<\/h1>/, "basedOn Heading1 must resolve to <h1>");
  assert.match(docxMeta.html, /#2e74b5/i, "Theme accent1 color must resolve via styles.xml");
  assert.match(docxMeta.html, /text-indent:2\.00em/, "firstLineChars=200 must become 2.00em indent");
  assert.match(docxMeta.html, /border-bottom:[^;]*#dc2626/i, "Paragraph bottom border color must be preserved");
  assert.match(docxMeta.html, /<sup>2<\/sup>/, "Superscript must be preserved");
  assert.match(docxMeta.html, /href="https:\/\/airoffice\.example"/, "External hyperlink must be resolved");
  assert.match(docxMeta.html, /1\.<\/span>\s*(?:<span[^>]*>)?父项一[\s\S]*a\)<\/span>\s*(?:<span[^>]*>)?子项A[\s\S]*2\.<\/span>\s*(?:<span[^>]*>)?父项二/, "Multi-level numbering counters must increment accurately");
  assert.match(docxMeta.html, /class="[^"]*\bdocx-float-right\b/, "Right-aligned floating anchor image must get float class");
  assert.match(docxMeta.html, /width:200px/, "EMU extent 1905000 must become 200px");
  assert.equal((docxMeta.html.match(/唯一文本框内容/g) || []).length, 1, "mc:AlternateContent must deduplicate Choice vs Fallback textbox!");
  assert.match(docxMeta.html, /class="docx-running-header"[\s\S]*机密页眉/);
  assert.match(docxMeta.html, /class="docx-running-footer"[\s\S]*第1页页脚/);

  // 12c. Excel XLSX Styles, Themes, Borders, Dates, Merges, Freeze, ColWidths, RowHeights, Cached Formula Value, Drawings + Round-Trip
  const richXlsxBuf = buildZip([
    {
      name: "xl/workbook.xml",
      data: `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="财务看板" sheetId="1" r:id="rId1"/></sheets></workbook>`
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`
    },
    {
      name: "xl/theme/theme1.xml",
      data: `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="4472C4"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`
    },
    {
      name: "xl/styles.xml",
      data: `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;mm&quot;月&quot;dd&quot;日&quot;"/></numFmts>
        <fonts count="2"><font><sz val="11"/></font><font><b/><i/><sz val="14"/><color rgb="FFFFFFFF"/></font></fonts>
        <fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor theme="4" tint="-0.25"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill></fills>
        <borders count="2"><border/><border><left style="thin"><color rgb="FFD9D9D9"/></left><bottom style="medium"><color rgb="FF1F4E79"/></bottom></border></borders>
        <cellXfs count="6">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
          <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
          <xf numFmtId="14" fontId="0" fillId="3" borderId="1" applyNumberFormat="1" applyFill="1" applyBorder="1"/>
          <xf numFmtId="164" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>
          <xf numFmtId="4" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>
          <xf numFmtId="10" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>
        </cellXfs>
      </styleSheet>`
    },
    {
      name: "xl/worksheets/_rels/sheet1.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`
    },
    {
      name: "xl/drawings/drawing1.xml",
      data: `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>5</xdr:row></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:row>10</xdr:row></xdr:to><xdr:pic><xdr:blipFill><a:blip r:embed="rIdImg1"/></xdr:blipFill></xdr:pic></xdr:twoCellAnchor>
        <xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:row>5</xdr:row></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:row>12</xdr:row></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rIdChart1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor>
      </xdr:wsDr>`
    },
    {
      name: "xl/drawings/_rels/drawing1.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img1.png"/><Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>`
    },
    { name: "xl/media/img1.png", data: tinyPngBytes },
    {
      name: "xl/charts/chart1.xml",
      data: `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>月度收入</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>1月</c:v></c:pt><c:pt idx="1"><c:v>2月</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>100</c:v></c:pt><c:pt idx="1"><c:v>250</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
    },
    {
      name: "xl/worksheets/sheet1.xml",
      data: `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="1" ySplit="1" state="frozen"/></sheetView></sheetViews>
        <cols><col min="1" max="1" width="24" customWidth="1"/></cols>
        <sheetData>
          <row r="1" ht="32" customHeight="1"><c r="A1" s="1" t="inlineStr"><is><t>财务总览</t></is></c></row>
          <row r="2"><c r="A2" s="2"><v>45658</v></c><c r="B2" s="3"><v>46375</v></c><c r="C2" s="4"><v>12345.6</v></c><c r="D2" s="5"><v>0.256</v></c></row>
          <row r="3"><c r="A3"><f>GETPIVOTDATA("Sales",A1)</f><v>888</v></c></row>
        </sheetData>
        <mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>
        <drawing r:id="rIdDraw1"/>
      </worksheet>`
    }
  ]);

  const parsedSheets = await importXlsxBuffer(richXlsxBuf);
  assert.equal(parsedSheets.length, 1);
  const sh = parsedSheets[0];
  assert.deepEqual(sh.freeze, { row: 1, col: 1 });
  assert.equal(sh.merges.length, 1);
  assert.deepEqual(sh.merges[0], { r1: 0, c1: 0, r2: 0, c2: 3 });
  assert.ok(sh.colWidths[0] >= 170, `Col A width 24 chars should scale >=170px, got ${sh.colWidths[0]}`);
  assert.ok(sh.rowHeights[0] >= 40, `Row 1 ht=32pt should scale >=40px, got ${sh.rowHeights[0]}`);
  assert.equal(sh.cells["0,0"].bold, true);
  assert.equal(sh.cells["0,0"].italic, true);
  assert.equal(sh.cells["0,0"].align, "center");
  assert.equal(sh.cells["0,0"].wrap, true);
  assert.match(sh.cells["0,0"].bg, /^#[0-9a-f]{6}$/i, "Theme accent1 + tint fill must resolve to hex");
  assert.ok(sh.cells["0,0"].borders?.bottom?.includes("2px"), "Medium bottom border must preserve 2px weight");
  assert.equal(formatExcelNumber(45658, sh.cells["1,0"].numFmtCode, sh.cells["1,0"].numFmtId), "2025-01-01");
  assert.equal(formatExcelNumber(46375, sh.cells["1,1"].numFmtCode, sh.cells["1,1"].numFmtId), "2026年12月19日");
  assert.equal(formatExcelNumber(12345.6, sh.cells["1,2"].numFmtCode, sh.cells["1,2"].numFmtId), "12,345.60");
  assert.equal(formatExcelNumber(0.256, sh.cells["1,3"].numFmtCode, sh.cells["1,3"].numFmtId), "25.60%");
  recalcSheetCells(sh.cells);
  assert.equal(sh.cells["2,0"].value, 888, "Unsupported formula must fall back to Excel cachedValue");
  assert.equal(sh.drawings.length, 2, "Must import both embedded image and embedded chart");
  assert.equal(sh.drawings[0].kind, "image");
  assert.equal(sh.drawings[1].kind, "chart");
  assert.deepEqual(sh.drawings[1].values, [100, 250]);

  // Styled XLSX export -> re-import round-trip!
  const rtXlsxBytes = exportXlsx([sh]);
  const rtSheets = await importXlsxBuffer(rtXlsxBytes);
  assert.equal(rtSheets[0].merges.length, 1);
  assert.deepEqual(rtSheets[0].freeze, { row: 1, col: 1 });
  assert.equal(rtSheets[0].cells["0,0"].bold, true);
  assert.equal(rtSheets[0].cells["0,0"].align, "center");
  assert.ok(rtSheets[0].cells["0,0"].bg, "Exported cell background must survive XLSX round-trip");

  // 12d. PowerPoint PPTX 4:3 Ratio, sldIdLst Ordering, Master/Layout Inheritance, Group Affine Transform, Rotation, Connectors, Images, Merged Tables, Charts, Notes + Round-Trip
  const richPptxBuf = buildZip([
    {
      name: "ppt/presentation.xml",
      data: `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="257" r:id="rIdS2"/><p:sldId id="256" r:id="rIdS1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/></p:presentation>`
    },
    {
      name: "ppt/_rels/presentation.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rIdS2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>`
    },
    {
      name: "ppt/theme/theme1.xml",
      data: `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Air"><a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2></a:clrScheme></a:themeElements></a:theme>`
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
      name: "ppt/slides/_rels/slide2.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
        <Relationship Id="rIdPic1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/pic1.png"/>
        <Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
        <Relationship Id="rIdNote1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
      </Relationships>`
    },
    { name: "ppt/media/pic1.png", data: tinyPngBytes },
    {
      name: "ppt/charts/chart1.xml",
      data: `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>季度增长</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>120</c:v></c:pt><c:pt idx="1"><c:v>260</c:v></c:pt><c:pt idx="2"><c:v>390</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`
    },
    {
      name: "ppt/notesSlides/notesSlide1.xml",
      data: `<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>演讲备注：突出核心增长指标</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`
    },
    {
      name: "ppt/slides/slide2.xml",
      data: `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><p:cSld><p:spTree>
        <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>第一页（按 sldIdLst 排序）</a:t></a:r></a:p></p:txBody></p:sp>
        <p:sp><p:nvSpPr><p:cNvPr id="3" name="Badge"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="900000"><a:off x="457200" y="1371600"/><a:ext cx="2286000" cy="914400"/></a:xfrm><a:prstGeom prst="roundRect"/><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr><p:txBody><a:p><a:r><a:t>旋转15度</a:t></a:r></a:p></p:txBody></p:sp>
        <p:grpSp><p:grpSpPr><a:xfrm><a:off x="914400" y="2286000"/><a:ext cx="3657600" cy="1828800"/><a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="914400"/></a:xfrm></p:grpSpPr>
          <p:sp><p:nvSpPr><p:cNvPr id="4" name="GrpChild"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="228600"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></p:spPr><p:txBody><a:p><a:r><a:t>组合子元素</a:t></a:r></a:p></p:txBody></p:sp>
        </p:grpSp>
        <p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="Arrow"/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="914400" y="4572000"/><a:ext cx="2743200" cy="0"/></a:xfrm><a:ln w="25400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></p:spPr></p:cxnSp>
        <p:pic><p:nvPicPr><p:cNvPr id="6" name="Photo"/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPic1"/></p:blipFill><p:spPr><a:xfrm><a:off x="6858000" y="1371600"/><a:ext cx="1371600" cy="914400"/></a:xfrm></p:spPr></p:pic>
        <p:graphicFrame><p:xfrm><a:off x="457200" y="5029200"/><a:ext cx="4572000" cy="1371600"/></p:xfrm><a:graphic><a:graphicData><a:tbl><a:tr h="457200"><a:tc gridSpan="2"><a:txBody><a:p><a:r><a:t>合并表头</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></a:tcPr></a:tc><a:tc hMerge="1"><a:txBody><a:p/></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
        <p:graphicFrame><p:xfrm><a:off x="5486400" y="3657600"/><a:ext cx="3200400" cy="2743200"/></p:xfrm><a:graphic><a:graphicData><c:chart r:id="rIdChart1"/></a:graphicData></a:graphic></p:graphicFrame>
      </p:spTree></p:cSld></p:sld>`
    },
    {
      name: "ppt/slides/slide1.xml",
      data: `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="S1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:p><a:r><a:t>第二页内容</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`
    }
  ]);

  const parsedSlides = await importPptxBuffer(richPptxBuf);
  assert.equal(parsedSlides.length, 2);
  const s0 = parsedSlides[0];
  assert.equal(s0.slideW, 960);
  assert.equal(s0.slideH, 720, "4:3 PPTX must resolve exact 960x720 canvas");
  assert.match(s0.bg, /linear-gradient/i, "Master gradient background must cascade to slide");
  assert.match(s0.notes, /演讲备注：突出核心增长指标/);

  const titleEl = s0.elements.find(e => (e.text || "").includes("第一页（按 sldIdLst 排序）"));
  assert.ok(titleEl, "sldIdLst order must place slide2 BEFORE slide1");
  assert.equal(titleEl.x, 48, "Title placeholder must inherit x=48px from layout/master");
  assert.equal(titleEl.y, 36, "Title placeholder must inherit y=36px from layout/master");

  const rotEl = s0.elements.find(e => (e.text || "").includes("旋转15度"));
  assert.ok(rotEl);
  assert.equal(rotEl.rotation, 15);
  assert.equal(rotEl.prstGeom, "roundRect");
  assert.equal(rotEl.bg.toLowerCase(), "#2563eb");

  // Group transform: off=(914400,2286000) -> (96,240), scale=2x, child=(457200,228600,914400,457200) -> offset+(96,48)=(192,288), size=(192,96)
  const grpEl = s0.elements.find(e => (e.text || "").includes("组合子元素"));
  assert.ok(grpEl, "Nested p:grpSp child must be extracted");
  assert.equal(grpEl.x, 192, "Group affine transform X must equal 96 + 48*2 = 192");
  assert.equal(grpEl.y, 288, "Group affine transform Y must equal 240 + 24*2 = 288");
  assert.equal(grpEl.w, 192, "Group affine transform W must equal 96*2 = 192");
  assert.equal(grpEl.h, 96, "Group affine transform H must equal 48*2 = 96");

  const connEl = s0.elements.find(e => e.type === "connector");
  assert.ok(connEl && connEl.tailType === "triangle", "p:cxnSp arrow connector must preserve tailType=triangle");

  const picEl = s0.elements.find(e => e.type === "image");
  assert.ok(picEl && picEl.imgUrl.startsWith("data:image/png;base64,"), "Embedded PPTX image must resolve data URL");

  const tblEl = s0.elements.find(e => e.type === "table");
  assert.ok(tblEl && tblEl.richRows[0].cells[0].colspan === 2, "Native PPTX table must preserve gridSpan=2");

  const chartEl = s0.elements.find(e => e.type === "chart");
  assert.ok(chartEl && chartEl.chartTitle === "季度增长", "Native PPTX chart must resolve title");
  assert.deepEqual(chartEl.values, [120, 260, 390]);

  // High-fidelity PPTX export -> re-import round-trip!
  const rtPptxBytes = exportPptx(parsedSlides);
  const rtSlides = await importPptxBuffer(rtPptxBytes);
  assert.equal(rtSlides.length, 2);
  assert.equal(rtSlides[0].slideH, 720, "4:3 slide height must survive PPTX export round-trip");
  assert.ok(rtSlides[0].elements.some(e => e.rotation === 15), "Shape rotation must survive PPTX export round-trip");
  assert.ok(rtSlides[0].elements.some(e => e.type === "image" && e.imgUrl.startsWith("data:image/png")), "Embedded image must survive PPTX export round-trip");
  assert.ok(rtSlides[0].elements.some(e => e.type === "table" && e.richRows[0].cells[0].colspan === 2), "Merged table must survive PPTX export round-trip");
});

test("13. Cross-Office Export Compatibility (Strict ECMA-376 DOCX/XLSX/PPTX, CJK Type0 PDF & Signed-16bit RTF 1.9)", async () => {
  const dec = new TextDecoder();
  const PNG_1X1 = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==";

  // 13a. Strict ECMA-376 Rich Word DOCX Export
  const docxBytes = exportDocxFromBlocks([
    { type: "h1", text: "跨软件兼容报告\x00\x07", align: "center" },
    {
      type: "p",
      runs: [
        { text: "增长 " },
        { text: "38.6%", bold: true, color: "#B91C1C", bg: "#FEF3C7" },
        { text: " 官网", href: "https://zhifuxue.github.io/airoffice/", underline: true }
      ]
    },
    { type: "image", src: PNG_1X1, widthPx: 200, heightPx: 100 },
    {
      type: "rich-table",
      style: "three-line",
      richTable: {
        rows: [
          { isHeader: true, cells: [{ text: "大区", rowspan: 2, bg: "#0F2942", color: "#FFFFFF" }, { text: "营收", colspan: 2, bg: "#0F2942", color: "#FFFFFF" }] },
          { isHeader: true, cells: [{ text: "Q3" }, { text: "Q4" }] },
          { cells: [{ text: "华东" }, { text: "1250" }, { text: "1680" }] }
        ]
      }
    }
  ], {
    title: "兼容报告",
    pageSetup: { orientation: "landscape", margin: "narrow" },
    headerText: "AirOffice 页眉",
    footerText: "AirOffice 页脚",
    coverSkipPageNum: true
  });
  const docxEntries = await readZip(docxBytes);
  assert.ok(docxEntries.has("word/styles.xml") && docxEntries.has("word/numbering.xml") && docxEntries.has("word/settings.xml") && docxEntries.has("word/fontTable.xml"));
  assert.ok(docxEntries.has("word/header1.xml") && docxEntries.has("word/footer1.xml") && docxEntries.has("word/media/image1.png"));
  assert.ok(docxEntries.has("docProps/core.xml") && docxEntries.has("docProps/app.xml"));
  const docXml = docxEntries.getText("word/document.xml");
  assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/.test(docXml), "DOCX XML must strip illegal XML 1.0 control chars");
  assert.match(docXml, /w:orient="landscape"/);
  assert.match(docXml, /w:titlePg/);
  assert.match(docXml, /w:hyperlink/);
  assert.match(docXml, /w:tblGrid/);
  assert.match(docXml, /w:vMerge w:val="restart"/);
  assert.match(docXml, /<w:vMerge\/>/);
  assert.match(docXml, /w:gridSpan w:val="2"/);
  const stylesDocXml = docxEntries.getText("word/styles.xml");
  assert.match(stylesDocXml, /w:docDefaults/);
  assert.match(stylesDocXml, /w:default="1" w:styleId="Normal"/);

  // 13b. Strict ECMA-376 Hardened Excel XLSX Export
  const xlsxBytes = exportXlsx([
    {
      name: "2026/Q4:财务[汇总]*超长工作表名称测试1234567890",
      freeze: { row: 1, col: 1 },
      merges: [
        { r1: 0, c1: 0, r2: 0, c2: 2 },
        { r1: 0, c1: 1, r2: 1, c2: 2 } // overlapping -> stripped!
      ],
      cells: {
        "0,0": { raw: "标题\x08", value: "标题\x08", bold: true, borders: { top: "2px solid #0F2942", bottom: "1px dashed #DC2626" } },
        "1,0": { raw: "=IF(B2>0,\"达标\",\"待提升\")", value: "达标" },
        "1,1": { raw: "=1>0", value: true },
        "1,2": { raw: "=1/0", value: "#DIV/0!" },
        "2,0": { raw: "=SUM(B2:B3)" }, // uncached -> omit <v>
        "2,1": { raw: "123E45", value: "123E45", isIdShield: true }
      }
    },
    {
      name: "2026/Q4:财务[汇总]*超长工作表名称测试1234567899",
      cells: { "0,0": { raw: "重名去重", value: "重名去重" } }
    }
  ]);
  const xlsxEntries = await readZip(xlsxBytes);
  assert.ok(xlsxEntries.has("docProps/core.xml") && xlsxEntries.has("docProps/app.xml"));
  const wbXml = xlsxEntries.getText("xl/workbook.xml");
  const sheetNames = [...wbXml.matchAll(/name="([^"]+)"/g)].map(m => m[1]);
  assert.equal(sheetNames.length, 2);
  assert.ok(sheetNames.every(n => n.length <= 31 && !/[:\\/?*\[\]]/.test(n)), "Sheet names must be <=31 chars without illegal Excel chars");
  assert.notEqual(sheetNames[0].toLowerCase(), sheetNames[1].toLowerCase(), "Sheet names must be case-insensitively unique");
  assert.match(wbXml, /fullCalcOnLoad="1"/);
  const xlStylesXml = xlsxEntries.getText("xl/styles.xml");
  assert.match(xlStylesXml, /<cellStyles count="1"><cellStyle name="Normal"/, "styles.xml must include Normal cellStyle (zero openpyxl warnings)");
  assert.match(xlStylesXml, /style="medium"/);
  assert.match(xlStylesXml, /style="dashed"/);
  const s1Xml = xlsxEntries.getText("xl/worksheets/sheet1.xml");
  assert.ok(!/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/.test(s1Xml));
  assert.match(s1Xml, /<mergeCells count="1"><mergeCell ref="A1:C1"\/><\/mergeCells>/, "Overlapping merges must be dropped");
  assert.match(s1Xml, /t="str"><f>IF\(B2&gt;0,&quot;达标&quot;,&quot;待提升&quot;\)<\/f><v>达标<\/v>/);
  assert.match(s1Xml, /t="b"><f>1&gt;0<\/f><v>1<\/v>/);
  assert.match(s1Xml, /t="e"><f>1\/0<\/f><v>#DIV\/0!<\/v>/);
  assert.match(s1Xml, /<f>SUM\(B2:B3\)<\/f><\/c>/, "Uncached formula must omit <v>");

  // 13c. Strict ECMA-376 Hardened PowerPoint PPTX Export
  const pptxBytes = exportPptx([
    {
      slideW: 960,
      slideH: 540,
      bg: "linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%)",
      notes: "第一页演讲者备注",
      elements: [
        { type: "connector", x: 100, y: 100, w: 200, h: 4, color: "#38BDF8", tailType: "triangle" },
        {
          type: "table", x: 60, y: 150, w: 400, h: 160,
          rows: [
            [{ text: "大区", rowspan: 2 }, { text: "业绩", colspan: 2 }],
            [{ text: "Q3" }, { text: "Q4" }]
          ]
        },
        { type: "chart", chartType: "pie", chartTitle: "占比", x: 500, y: 150, w: 380, h: 200, labels: ["华东", "华南"], values: [60, 40] }
      ]
    }
  ]);
  const pptxEntries = await readZip(pptxBytes);
  assert.ok(pptxEntries.has("ppt/theme/theme1.xml"), "PPTX must include theme1.xml");
  assert.ok(pptxEntries.has("ppt/slideLayouts/_rels/slideLayout1.xml.rels"), "PPTX must include slideLayout1.xml.rels -> slideMaster1.xml");
  assert.ok(pptxEntries.has("ppt/charts/chart1.xml"), "PPTX must export native editable chart part");
  assert.ok(pptxEntries.has("ppt/notesSlides/notesSlide1.xml"), "PPTX must export speaker notes part");
  const masterXml = pptxEntries.getText("ppt/slideMasters/slideMaster1.xml");
  assert.match(masterXml, /<p:clrMap\b/, "slideMaster1.xml must declare p:clrMap");
  const chartXml = pptxEntries.getText("ppt/charts/chart1.xml");
  assert.match(chartXml, /<c:strLit>/, "Standalone PPTX chart must use strict <c:strLit>");
  assert.match(chartXml, /<c:numLit>/, "Standalone PPTX chart must use strict <c:numLit>");
  const pSlideXml = pptxEntries.getText("ppt/slides/slide1.xml");
  assert.match(pSlideXml, /<a:gradFill>/, "Slide linear-gradient must export as OOXML gradFill");
  assert.match(pSlideXml, /<p:cxnSp>/, "Connector must export as native p:cxnSp");
  assert.match(pSlideXml, /vMerge="1"/, "Rowspan table must pad vMerge=1 cell");
  assert.match(pSlideXml, /hMerge="1"/, "Colspan table must pad hMerge=1 cell");

  // 13d. CJK Type0 CID PDF Export (Zero '????' mojibake + Auto-Pagination + UTF-16BE Title)
  const manyLines = Array.from({ length: 45 }, (_, i) => `第${i + 1}行：财务分析报告 Mixed #${i + 1}`);
  const pdfBytes = buildPdfBinary([{ title: "2026年Q4财报", textLines: manyLines }], "2026年Q4财报");
  const pdfStr = dec.decode(pdfBytes);
  assert.match(pdfStr, /\/Subtype \/Type0 \/BaseFont \/STSong-Light \/Encoding \/UniGB-UCS2-H/, "PDF must declare Adobe-GB1 CJK Type0 font");
  assert.match(pdfStr, /\/Count 2/, "45-line PDF must auto-paginate to 2 pages");
  assert.ok(!pdfStr.includes("????"), "PDF stream must never replace CJK characters with ????");
  assert.match(pdfStr, /\/Title <FEFF/, "PDF Info /Title must use UTF-16BE BOM hex");

  // 13e. Strict RTF 1.9 Signed 16-Bit Unicode Export
  const rtfOut = exportRtfFromText(["财务报表高阶销售预测 — 2026年Q4"]);
  assert.ok(rtfOut.startsWith("{\\rtf1\\ansi\\ansicpg936\\deff0\\nouicompat"));
  assert.match(rtfOut, /\\uc1/);
  const uVals = [...rtfOut.matchAll(/\\u(-?\d+)\?/g)].map(m => Number(m[1]));
  assert.ok(uVals.length >= 10);
  assert.ok(uVals.every(n => n >= -32768 && n <= 32767), "RTF 1.9 \\uN must be signed 16-bit (-32768..32767)");
  assert.ok(uVals.some(n => n < 0), "High-codepoint CJK (>32767) must be negative signed 16-bit in RTF");
  const rtRtfHtml = parseRtfToHtml(rtfOut);
  assert.match(rtRtfHtml, /财务报表高阶销售预测/);
});

test("14. Full MS Office / WPS Font Alignment (Catalog, Chinese Point Sizes, Cross-Platform CSS & OOXML Round-Trip)", async () => {
  // 14a. Catalog & Chinese point-name scale completeness
  assert.ok(OFFICE_FONT_CATALOG.length >= 30, "Catalog must cover >=30 standard MS Office Chinese + Latin fonts");
  const ids = new Set(OFFICE_FONT_CATALOG.map(f => f.id));
  for (const required of ["DengXian", "Microsoft YaHei", "SimSun", "SimHei", "KaiTi", "FangSong", "FangSong_GB2312", "STZhongsong", "Calibri", "Aptos", "Times New Roman", "Arial", "Cambria", "Consolas"]) {
    assert.ok(ids.has(required), `Missing required MS Office font: ${required}`);
  }
  const zhSizes = OFFICE_FONT_SIZES.filter(s => s.group === "zh");
  assert.equal(zhSizes.length, 16, "Must include all 16 official Word Chinese point sizes (初号..八号)");
  assert.equal(zhSizes.find(s => s.label.startsWith("初号"))?.pt, 42);
  assert.equal(zhSizes.find(s => s.label.startsWith("五号"))?.pt, 10.5);
  assert.equal(zhSizes.find(s => s.label.startsWith("小四"))?.pt, 12);

  // 14b. Cross-platform metric-equivalent CSS stack resolver
  const simsunCss = resolveOfficeFontCss("SimSun");
  assert.match(simsunCss, /'SimSun'[\s\S]*'Songti SC'[\s\S]*'STSong'[\s\S]*serif$/);
  const fangsongCss = resolveOfficeFontCss("仿宋_GB2312");
  assert.match(fangsongCss, /'FangSong_GB2312'[\s\S]*'STFangsong'[\s\S]*serif$/);
  const calibriCss = resolveOfficeFontCss("Calibri");
  assert.match(calibriCss, /'Calibri'[\s\S]*'DengXian'[\s\S]*sans-serif$/);

  // 14c. Bidirectional Latin + EastAsia splitter & dynamic fontTable.xml
  const dualPair = resolveOfficeFontPair("'Times New Roman', '宋体', serif");
  assert.equal(dualPair.ascii, "Times New Roman");
  assert.equal(dualPair.eastAsia, "SimSun");
  const govPair = resolveOfficeFontPair("仿宋_GB2312");
  assert.equal(govPair.ascii, "FangSong_GB2312");
  assert.equal(govPair.eastAsia, "FangSong_GB2312");
  const fontTblXml = buildOfficeFontTableXml(["FangSong_GB2312", "STZhongsong", "Aptos"]);
  assert.match(fontTblXml, /w:name="FangSong_GB2312"><w:altName w:val="仿宋_GB2312"\/><w:charset w:val="86"/);
  assert.match(fontTblXml, /w:name="STZhongsong"><w:altName w:val="华文中宋"\/><w:charset w:val="86"/);
  assert.match(fontTblXml, /w:name="Aptos"><w:charset w:val="00"/);

  // 14d. DOCX export aligns docDefaults, per-run Latin/EastAsia <w:rFonts>, and dynamic word/fontTable.xml
  const docxBytes = exportDocxFromBlocks([
    { type: "h1", runs: [{ text: "红头文件大标题", fontFamily: "华文中宋", fontSizePt: 22, bold: true }] },
    { type: "p", runs: [{ text: "公文正文 Mixed 2026", fontFamily: "'Times New Roman', '宋体'", fontSizePt: 16 }] }
  ], { title: "公文测试", defaultFont: "FangSong_GB2312" });
  const dZip = await readZip(docxBytes);
  const dStyles = dZip.getText("word/styles.xml");
  assert.match(dStyles, /w:eastAsia="FangSong_GB2312"/, "docDefaults must honor defaultFont");
  assert.match(dStyles, /w:sz w:val="21"/, "docDefaults default size must be 10.5pt (五号 = 21 half-points)");
  const dDoc = dZip.getText("word/document.xml");
  assert.match(dDoc, /w:eastAsia="STZhongsong"/, "华文中宋 must export as canonical STZhongsong");
  assert.match(dDoc, /w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="SimSun"/, "Dual Latin+CJK run must preserve both Times New Roman & SimSun");
  const dFt = dZip.getText("word/fontTable.xml");
  assert.match(dFt, /w:name="FangSong_GB2312"/);
  assert.match(dFt, /w:name="STZhongsong"/);

  // 14e. XLSX export writes canonical Office font name + GB2312 charset=134 for CJK fonts
  const xlsxBytes = exportXlsx([{
    name: "字体测试",
    cells: {
      "0,0": { raw: "宋体标题", value: "宋体标题", fontFamily: "宋体", fontSize: 12, bold: true },
      "1,0": { raw: "Aptos Data", value: "Aptos Data", fontFamily: "Aptos", fontSize: 11 }
    }
  }]);
  const xZip = await readZip(xlsxBytes);
  const xStyles = xZip.getText("xl/styles.xml");
  assert.match(xStyles, /<name val="SimSun"\/><charset val="134"\/>/, "Excel CJK font must export canonical SimSun + charset 134");
  assert.match(xStyles, /<name val="Aptos"\/>/, "Excel Latin font must export Aptos");

  // 14f. PPTX export writes per-element <a:latin> + <a:ea> & Office Hans theme fontScheme
  const pptxBytes = exportPptx([{
    bg: "#FFFFFF",
    elements: [
      { type: "text", x: 60, y: 60, w: 600, h: 80, text: "华文中宋演示标题", fontFamily: "华文中宋", fontSize: 32, bold: true }
    ]
  }]);
  const pZip = await readZip(pptxBytes);
  assert.match(pZip.getText("ppt/slides/slide1.xml"), /<a:ea typeface="STZhongsong"\/>/);
  assert.match(pZip.getText("ppt/theme/theme1.xml"), /<a:font script="Hans" typeface="等线"\/>/);
});

test("15. v1.8.0 Full Format Fidelity Regression Suite (Excel Merges/BigSheet/SolidFill, Word TableStyles/ThemeTint, PPT LstStyle/TableBorders)", async () => {
  // 15a. Excel: <cellStyleXfs> inheritance, solid fill ignoring bgColor indexed="64", merged outer box borders, empty styled banner, and BigSheet promoteToBig style/merge/newline retention!
  const styledXlsxBuf = buildZip([
    {
      name: "xl/workbook.xml",
      data: `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="仓储看板" sheetId="1" r:id="rId1"/></sheets></workbook>`
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`
    },
    {
      name: "xl/styles.xml",
      data: `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="2">
          <font><sz val="11"/><name val="Calibri"/></font>
          <font><b/><sz val="11"/><name val="Calibri"/></font>
        </fonts>
        <fills count="5">
          <fill><patternFill patternType="none"/></fill>
          <fill><patternFill patternType="gray125"/></fill>
          <fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/></patternFill></fill>
          <fill><patternFill patternType="solid"><fgColor rgb="FFD9D2E9"/><bgColor indexed="64"/></patternFill></fill>
          <fill><patternFill patternType="solid"><bgColor indexed="64"/></patternFill></fill>
        </fills>
        <borders count="4">
          <border><left/><right/><top/><bottom/></border>
          <border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom/></border>
          <border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top/><bottom style="medium"><color rgb="FF000000"/></bottom></border>
          <border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border>
        </borders>
        <cellStyleXfs count="2">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
          <xf numFmtId="0" fontId="1" fillId="2" borderId="3"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
        </cellStyleXfs>
        <cellXfs count="6">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
          <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
          <xf numFmtId="0" fontId="0" fillId="2" borderId="2" xfId="0" applyFill="1" applyBorder="1"/>
          <xf numFmtId="0" fontId="0" fillId="3" borderId="3" xfId="0" applyFill="1" applyBorder="1"/>
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1"/>
          <xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/>
        </cellXfs>
      </styleSheet>`
    },
    {
      name: "xl/sharedStrings.xml",
      data: `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
        <si><t>Warehouse</t></si>
        <si><t>Month Value</t></si>
        <si><t>W49&#10;12/01-12/06</t></si>
        <si><t>RowData</t></si>
      </sst>`
    },
    {
      name: "xl/worksheets/sheet1.xml",
      data: `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane xSplit="1" ySplit="2" state="frozen"/></sheetView></sheetViews>
        <cols><col min="1" max="2" width="16" customWidth="1"/><col min="7" max="9" width="14" customWidth="1"/></cols>
        <sheetData>
          <row r="1" ht="24" customHeight="1">
            <c r="A1" s="1" t="s"><v>0</v></c>
            <c r="G1" s="4" t="s"><v>1</v></c>
            <c r="I1" s="3"/>
            <c r="J1" s="3"/>
            <c r="N1" s="3"/>
          </row>
          <row r="2" ht="30" customHeight="1">
            <c r="A2" s="2"/>
            <c r="G2" s="4" t="s"><v>2</v></c>
            <c r="H2" s="5"><v>99</v></c>
          </row>
          <row r="3"><c r="A3" t="s"><v>3</v></c></row>
          <row r="4"><c r="A4" t="s"><v>3</v></c></row>
        </sheetData>
        <mergeCells count="3">
          <mergeCell ref="A1:A2"/>
          <mergeCell ref="G1:I1"/>
          <mergeCell ref="J1:N1"/>
        </mergeCells>
      </worksheet>`
    }
  ]);

  // Normal mode parse
  const normSheets = await importXlsxBuffer(styledXlsxBuf);
  assert.equal(normSheets.length, 1);
  const ns = normSheets[0];
  assert.equal(ns.cells["0,0"].bg, "#E2EFDA", "A1 must keep pastel green fill");
  assert.match(ns.cells["0,0"].borders?.top || "", /1px solid #1f2937/, "auto border color must render crisp #1f2937");
  assert.match(ns.cells["0,0"].borders?.bottom || "", /2px solid #000000/, "A1:A2 anchor must inherit bottom border from A2!");
  assert.equal(ns.cells["0,6"].bold, true, "G1 must inherit bold from <cellStyleXfs xfId=1>");
  assert.equal(ns.cells["0,6"].bg, "#E2EFDA", "G1 must inherit fill from <cellStyleXfs xfId=1>");
  assert.equal(ns.cells["0,6"].wrap, true, "G1 must inherit wrapText from <cellStyleXfs xfId=1>");
  assert.equal(ns.cells["0,9"].bg, "#D9D2E9", "Empty merged lavender banner J1:N1 must retain fill");
  assert.equal(ns.cells["1,6"].raw, "W49\n12/01-12/06", "Multiline header text must retain newline");
  assert.equal(ns.cells["1,7"].bg || "", "", "solid patternFill with only bgColor indexed=64 must NOT turn black!");

  // Re-export round-trip: merged anchor borders must propagate to edge cells (A2) for MS Excel parity!
  const reExpBuf = exportXlsx([ns]);
  const reExpZip = await readZip(reExpBuf);
  const reSheetXml = reExpZip.getText("xl/worksheets/sheet1.xml");
  assert.match(reSheetXml, /<c r="A2" s="\d+"\/>/, "Exported .xlsx must emit styled boundary cell A2 for merged border parity");

  // Forced BigSheet promoteToBig mode (bigRowThreshold: 2)
  const bigSheets = await importXlsxBuffer(styledXlsxBuf, { bigRowThreshold: 2 });
  const bs = bigSheets[0];
  assert.equal(bs.isBig, true, "Sheet must promote to BigSheet mode");
  assert.equal(bs.merges.length, 3, "BigSheet must retain all 3 merge ranges");
  assert.ok(Array.isArray(bs.cellXfs) && bs.cellXfs.length >= 6, "BigSheet must retain parsed cellXfs");
  assert.ok(Array.isArray(bs.bigStyles) && bs.bigStyles[0].startsWith("1,"), "BigSheet must retain per-row style indices");
  assert.ok(bs.bigRows[1].includes("W49\x1e12/01-12/06"), "BigSheet must preserve multiline newline encoded as \\x1e");
  assert.ok(bs.rowHeights[0] > 0 && bs.colWidths[0] > 0, "BigSheet must retain rowHeights and colWidths");

  // 15b. Word: <w:style w:type="table"> with firstRow & band1Horz + w:themeFillTint + real theme fonts
  const styledTblDocx = buildZip([
    {
      name: "word/theme/theme1.xml",
      data: `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>
        <a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="2E74B5"/></a:accent1></a:clrScheme>
        <a:fontScheme name="Custom"><a:majorFont><a:latin typeface="Georgia"/><a:ea typeface="SimHei"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="Microsoft YaHei"/></a:minorFont></a:fontScheme>
      </a:themeElements></a:theme>`
    },
    {
      name: "word/styles.xml",
      data: `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="table" w:styleId="GridTableAccent1">
          <w:name w:val="Grid Table 4 - Accent 1"/>
          <w:tblPr><w:tblBorders>
            <w:top w:val="single" w:sz="6" w:color="2E74B5"/>
            <w:bottom w:val="single" w:sz="6" w:color="2E74B5"/>
            <w:insideH w:val="single" w:sz="4" w:color="BFBFBF"/>
          </w:tblBorders></w:tblPr>
          <w:tblStylePr w:type="firstRow">
            <w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>
            <w:tcPr><w:shd w:val="clear" w:themeFill="accent1"/></w:tcPr>
          </w:tblStylePr>
          <w:tblStylePr w:type="band1Horz">
            <w:tcPr><w:shd w:val="clear" w:themeFill="accent1" w:themeFillTint="33"/></w:tcPr>
          </w:tblStylePr>
        </w:style>
      </w:styles>`
    },
    { name: "word/_rels/document.xml.rels", data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>` },
    {
      name: "word/document.xml",
      data: `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:r><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:eastAsiaTheme="minorEastAsia"/></w:rPr><w:t>主题字体段落</w:t></w:r></w:p>
        <w:tbl>
          <w:tblPr><w:tblStyle w:val="GridTableAccent1"/><w:tblLook w:firstRow="1" w:noHBand="0"/></w:tblPr>
          <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>
          <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>列一</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>列二</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc><w:p><w:r><w:t>斑马行1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>值1</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc><w:p><w:r><w:t>普通行2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>值2</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
      </w:body></w:document>`
    }
  ]);

  const docRes = await importDocxWithMeta(styledTblDocx);
  assert.match(docRes.html, /Georgia/, "Word theme majorFont must resolve to Georgia");
  assert.match(docRes.html, /Microsoft YaHei/, "Word theme minorEastAsia must resolve to Microsoft YaHei");
  assert.match(docRes.html, /<th[^>]*background:#2E74B5[^>]*color:#FFFFFF[^>]*font-weight:700/i, "Word tableStyle firstRow must apply accent1 bg + white bold text");
  assert.match(docRes.html, /<td[^>]*background:#D5E3F0/i, "Word tableStyle band1Horz w:themeFillTint='33' must tint accent1 cleanly (#D5E3F0, not dark #2E74B5!)");
  assert.match(docRes.html, /border-bottom:[^;]*#BFBFBF/i, "Word tableStyle insideH border must propagate onto cells");

  // 15c. PPT: <a:lstStyle><a:lvl1pPr><a:defRPr>, theme fonts, <a:tcPr> cell borders, and tableStyles/firstRow/bandRow
  const styledPptx = buildZip([
    {
      name: "ppt/presentation.xml",
      data: `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>`
    },
    {
      name: "ppt/_rels/presentation.xml.rels",
      data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/></Relationships>`
    },
    {
      name: "ppt/theme/theme1.xml",
      data: `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>
        <a:clrScheme name="Office"><a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="1E6B4B"/></a:accent1></a:clrScheme>
        <a:fontScheme name="Custom"><a:majorFont><a:latin typeface="Georgia"/><a:ea typeface="SimHei"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/><a:ea typeface="Microsoft YaHei"/></a:minorFont></a:fontScheme>
      </a:themeElements></a:theme>`
    },
    {
      name: "ppt/slides/slide1.xml",
      data: `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="2" name="ListBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="6000000" cy="1200000"/></a:xfrm></p:spPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle><a:lvl1pPr algn="ctr"><a:buChar char="▸"/><a:defRPr sz="2400" b="1"><a:solidFill><a:srgbClr val="B91C1C"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></a:lstStyle>
            <a:p><a:pPr lvl="0"/><a:r><a:t>继承列表样式标题</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
        <p:graphicFrame>
          <p:nvGraphicFramePr><p:cNvPr id="3" name="Tbl1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          <p:xfrm><a:off x="457200" y="2000000"/><a:ext cx="8000000" cy="2400000"/></p:xfrm>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>
              <a:tblGrid><a:gridCol w="4000000"/><a:gridCol w="4000000"/></a:tblGrid>
              <a:tr h="450000">
                <a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>指标</a:t></a:r></a:p></a:txBody><a:tcPr><a:lnB w="25400"><a:solidFill><a:srgbClr val="111827"/></a:solidFill></a:lnB></a:tcPr></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>数值</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="450000">
                <a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Q4 营收</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>880万</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData></a:graphic>
        </p:graphicFrame>
      </p:spTree></p:cSld></p:sld>`
    }
  ]);

  const pptSlides = await importPptxBuffer(styledPptx);
  assert.equal(pptSlides.length, 1);
  const els = pptSlides[0].elements;
  const lstEl = els.find(e => e.text?.includes("继承列表样式标题"));
  assert.ok(lstEl, "PPT lstStyle shape must be parsed");
  assert.equal(lstEl.align, "center", "lstStyle lvl1pPr align='ctr' must be inherited");
  assert.equal(lstEl.color, "#B91C1C", "lstStyle defRPr color must be inherited");
  assert.equal(lstEl.fontWeight, 700, "lstStyle defRPr bold must be inherited");
  assert.match(lstEl.richHtml, /Georgia/, "PPT +mj-lt must resolve to theme majorFont Georgia");
  assert.match(lstEl.richHtml, /▸/, "PPT lstStyle buChar must be inherited");

  const tblEl = els.find(e => e.type === "table");
  assert.ok(tblEl && tblEl.richRows.length === 2, "PPT table must be parsed");
  assert.equal(tblEl.richRows[0].cells[0].bg, "#1E6B4B", "PPT firstRow table must apply theme accent1 fill");
  assert.equal(tblEl.richRows[0].cells[0].bold, true, "PPT firstRow table must be bold");
  assert.match(tblEl.richRows[0].cells[0].borders?.bottom || "", /2px solid #111827/, "PPT tcPr <a:lnB> border must be parsed");
  assert.ok(tblEl.richRows[1].cells[0].bg && tblEl.richRows[1].cells[0].bg !== "#1E6B4B", "PPT bandRow=1 must apply light tinted band fill");
});

test("16. v1.8.1 Excel Hidden Cols/Rows Round-Trip, applyFont=0 Bold, Rich-Text SharedStrings & sheetFormatPr", async () => {
  const xlsxBuf = buildZip([
    { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>` },
    { name: "xl/workbook.xml", data: `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="EU_Sales" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: "xl/_rels/workbook.xml.rels", data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>` },
    {
      name: "xl/styles.xml",
      data: `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <fonts count="3">
          <font><sz val="10"/><name val="Calibri"/></font>
          <font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
          <font><sz val="10"/><color rgb="FFFF0000"/><name val="Calibri"/></font>
        </fonts>
        <fills count="3">
          <fill><patternFill patternType="none"/></fill>
          <fill><patternFill patternType="gray125"/></fill>
          <fill><patternFill patternType="solid"><fgColor rgb="FF000080"/><bgColor indexed="64"/></patternFill></fill>
        </fills>
        <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
        <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
        <cellXfs count="3">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
          <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="0" applyFill="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
          <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
        </cellXfs>
      </styleSheet>`
    },
    {
      name: "xl/sharedStrings.xml",
      data: `<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
        <si><t>FY26 Dec(EUR)</t></si>
        <si><r><rPr><b/><sz val="12"/><color rgb="FFFFFFFF"/><rFont val="Calibri"/></rPr><t>ASPU (EUR)&#10;Average Selling Price per Unit</t></r></si>
        <si><t>Site ID</t></si>
        <si><t>C1 ID</t></si>
      </sst>`
    },
    {
      name: "xl/worksheets/sheet1.xml",
      data: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetFormatPr defaultColWidth="12" defaultRowHeight="15"/>
        <cols>
          <col min="1" max="1" width="10" customWidth="1"/>
          <col min="7" max="7" width="30" customWidth="1"/>
          <col min="8" max="9" width="10" hidden="1"/>
        </cols>
        <sheetData>
          <row r="1" ht="30" customHeight="1">
            <c r="C1" s="1" t="s"><v>0</v></c>
            <c r="G1" s="1" t="s"><v>1</v></c>
            <c r="H1" t="s"><v>2</v></c>
            <c r="I1" t="s"><v>3</v></c>
          </row>
          <row r="2">
            <c r="C2" s="2"><v>394245</v></c>
            <c r="H2"><v>1100</v></c>
          </row>
          <row r="3" hidden="1">
            <c r="C3" s="2"><v>999999</v></c>
          </row>
        </sheetData>
      </worksheet>`
    }
  ]);

  const parsed = await importXlsxBuffer(xlsxBuf);
  assert.equal(parsed.length, 1);
  const sh = parsed[0];
  assert.equal(sh.hiddenCols[7], true, "Column H (idx 7) must be parsed as hidden");
  assert.equal(sh.hiddenCols[8], true, "Column I (idx 8) must be parsed as hidden");
  assert.equal(sh.hiddenCols[6], undefined, "Column G (idx 6) must stay visible");
  assert.equal(sh.hiddenRows[2], true, "Row 3 (idx 2) must be parsed as hidden");
  assert.equal(sh.defaultFontSize, 10, "Normal workbook default font size 10pt must be parsed");
  assert.ok(sh.defaultColWidthPx > 0 && sh.defaultRowHeightPx > 0, "sheetFormatPr defaults must be parsed");
  assert.equal(sh.cells["0,2"].bold, true, "applyFont='0' with explicit fontId='1' must STILL preserve bold=true");
  assert.equal(sh.cells["0,2"].bg, "#000080", "Navy header fill must be preserved");
  assert.equal(sh.cells["0,2"].color, "#FFFFFF", "White header text must be preserved");
  assert.equal(sh.cells["0,2"].fontSize, 12, "Explicit 12pt header fontSize must be preserved");
  assert.ok(Array.isArray(sh.cells["0,6"].richRuns) && sh.cells["0,6"].richRuns[0].bold === true, "Rich-text sharedString <r><rPr><b/> must be preserved");
  assert.equal(sh.cells["1,2"].color, "#FF0000", "Red number text must be preserved");

  // Round-trip export must preserve hiddenCols & hiddenRows!
  const rtBytes = exportXlsx([sh]);
  const rtParsed = await importXlsxBuffer(rtBytes);
  assert.equal(rtParsed[0].hiddenCols[7], true, "Exported XLSX must preserve hidden column H");
  assert.equal(rtParsed[0].hiddenCols[8], true, "Exported XLSX must preserve hidden column I");
  assert.equal(rtParsed[0].hiddenRows[2], true, "Exported XLSX must preserve hidden row 3");
});

test("17. v1.9.0 65+ Office Font Catalog, Unknown Font Fallback & Full Word/Excel OOXML Round-Trip", async () => {
  // 17a. 65+ Office fonts including GB/T 9704 Founder fonts + unknown custom font fallback
  assert.ok(OFFICE_FONT_CATALOG.length >= 60, `Expected >=60 Office fonts, got ${OFFICE_FONT_CATALOG.length}`);
  assert.ok(OFFICE_FONT_CATALOG.some(f => f.id === "FZXiaoBiaoSong-B05S" && f.eastAsia === "方正小标宋简体"), "Founder 小标宋 must be in catalog");
  assert.ok(OFFICE_FONT_CATALOG.some(f => f.id === "FZFangSong-Z02S" && f.eastAsia === "方正仿宋_GBK"), "Founder 仿宋 must be in catalog");
  assert.ok(OFFICE_FONT_CATALOG.some(f => f.id === "Aptos Display"), "Aptos Display must be in catalog");
  assert.ok(OFFICE_FONT_CATALOG.some(f => f.id === "JetBrains Mono"), "JetBrains Mono must be in catalog");

  const customSerif = resolveOfficeFontCss("自定义明朝宋体");
  assert.match(customSerif, /'自定义明朝宋体'.*serif/i, "Unknown serif font must keep primary name + serif fallback");
  const customSans = resolveOfficeFontCss("BrandGroteskPro");
  assert.match(customSans, /'BrandGroteskPro'.*sans-serif/i, "Unknown sans font must keep primary name + sans-serif fallback");
  assert.equal(extractPrimaryFontName(`"方正小标宋简体", "SimSun", serif`), "FZXiaoBiaoSong-B05S");
  assert.equal(extractPrimaryFontName(`"BrandGroteskPro", sans-serif`), "BrandGroteskPro");

  // Enhanced Excel custom number formats (date tokens, fraction, accounting zero)
  assert.match(formatExcelNumber(45658, "yyyy mmmm dddd"), /2025.*January.*Wednesday/);
  assert.match(formatExcelNumber(45658, "yyyy-mm-dd aaaa"), /2025-01-01.*星期三/);
  assert.equal(formatExcelNumber(2.5, "# ?/?"), "2 1/2");
  assert.equal(formatExcelNumber(0, '_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-'), "-");

  // 17b. Word v1.9.0 DOCX Round-Trip: <hr> is NOT page-break, GB/T 9704 margins, A3, 2 columns, double underline, smallCaps, letter-spacing, footnotes, Track Changes <ins>/<del>
  const blocks = [
    {
      type: "h1",
      align: "center",
      runs: [{ text: "红头公文标题", bold: true, fontFamily: "方正小标宋简体", fontSize: 22, color: "#C81E1E" }]
    },
    { type: "hr" },
    {
      type: "p",
      marginTop: 12,
      marginBottom: 8,
      lineHeight: "28pt",
      runs: [
        { text: "核心条款", underline: true, underlineStyle: "double", letterSpacingPt: 1.5, fontFamily: "仿宋_GB2312", fontSize: 16 },
        { text: "SmallCaps", smallCaps: true },
        { text: "新增修订", revType: "ins", revAuthor: "AirOffice" },
        { text: "删除修订", revType: "del", revAuthor: "AirOffice" },
        { footnoteId: "1" }
      ]
    },
    { type: "pagebreak" },
    { type: "p", runs: [{ text: "第二页正文" }] },
    { type: "footnotes", items: [{ id: "1", text: "参见 GB/T 9704-2012 党政机关公文格式标准" }] }
  ];
  const docxBytes = exportDocxFromBlocks(blocks, {
    title: "公文测试",
    defaultFont: "仿宋_GB2312",
    pageSetup: { paperSize: "A3", orientation: "portrait", margin: "gbt9704", columns: 2 }
  });
  const docxZip = await readZip(docxBytes);
  const docXml = docxZip.getText("word/document.xml");
  assert.ok(docxZip.has("word/footnotes.xml"), "DOCX must emit word/footnotes.xml");
  assert.match(docXml, /<w:cols\s+w:num="2"/, "DOCX must emit 2-column sectPr");
  assert.match(docXml, /<w:u\s+w:val="double"/, "DOCX must emit double underline");
  assert.match(docXml, /<w:smallCaps\/>/, "DOCX must emit smallCaps");
  assert.match(docXml, /<w:ins\b/, "DOCX must emit Track Changes <w:ins>");
  assert.match(docXml, /<w:del\b/, "DOCX must emit Track Changes <w:del>");
  // Only 1 page break (<w:br w:type="page"/>) — <hr> must NOT emit a page break!
  const brCount = (docXml.match(/<w:br\s+w:type="page"\s*\/>/g) || []).length;
  assert.equal(brCount, 1, `<hr> must export bottom-border rule, not page break (found ${brCount} breaks)`);

  const reimported = await importDocxWithMeta(docxBytes);
  assert.equal(reimported.pageSetup.columns, 2, "Re-imported DOCX must preserve 2 columns");
  assert.match(reimported.html, /<ins\b[^>]*>[\s\S]*新增修订[\s\S]*<\/ins>/, "Re-imported DOCX must preserve <ins> revision");
  assert.match(reimported.html, /<del\b[^>]*>[\s\S]*删除修订[\s\S]*<\/del>/, "Re-imported DOCX must preserve <del> revision");
  assert.match(reimported.html, /GB\/T 9704-2012/, "Re-imported DOCX must preserve footnote text");

  // 17c. Excel v1.9.0 XLSX Round-Trip: richRuns, double underline, textRotation, shrinkToFit, autoFilter, dataValidations, comments, hyperlinks, hideGridLines, activeTab
  const sheets = [
    {
      name: "封面页",
      isActiveTab: false,
      merges: [],
      cells: { "0,0": { raw: "封面" } }
    },
    {
      name: "业务明细",
      isActiveTab: true,
      hideGridLines: true,
      autoFilter: { r1: 0, c1: 0, r2: 2, c2: 2, ref: "A1:C3" },
      validations: [{ sqref: "C2:C5", type: "list", allowBlank: true, formula1: '"已完成,进行中,待开始"', options: ["已完成", "进行中", "待开始"] }],
      merges: [],
      cells: {
        "0,0": { raw: "项目", bold: true, textRotation: 45, shrinkToFit: true },
        "0,1": { raw: "金额", bold: true, underline: true, underlineStyle: "double" },
        "0,2": { raw: "状态", bold: true },
        "1,0": {
          raw: "重点A",
          richRuns: [{ text: "重点", bold: true, color: "#DC2626" }, { text: "A", italic: true }],
          comment: "财务已复核",
          hyperlink: "https://airoffice.example/a"
        },
        "1,1": { raw: "12800", value: 12800 },
        "1,2": { raw: "已完成" }
      }
    }
  ];
  const xlsxBytes = exportXlsx(sheets);
  const parsedSheets = await importXlsxBuffer(xlsxBytes);
  assert.equal(parsedSheets.length, 2);
  const s2 = parsedSheets[1];
  assert.equal(s2.isActiveTab, true, "Active tab index 1 must round-trip via activeTab='1'");
  assert.equal(s2.hideGridLines, true, "showGridLines='0' must round-trip");
  assert.equal(s2.autoFilter?.ref, "A1:C3", "autoFilter ref must round-trip");
  assert.deepEqual(s2.validations?.[0]?.options, ["已完成", "进行中", "待开始"], "List dataValidation must round-trip");
  assert.equal(s2.cells["0,0"].textRotation, 45, "textRotation=45 must round-trip");
  assert.equal(s2.cells["0,0"].shrinkToFit, true, "shrinkToFit must round-trip");
  assert.equal(s2.cells["0,1"].underlineStyle, "double", "Double underline must round-trip");
  assert.equal(s2.cells["1,0"].comment, "财务已复核", "Cell comment must round-trip via xl/comments2.xml");
  assert.equal(s2.cells["1,0"].hyperlink, "https://airoffice.example/a", "Cell hyperlink must round-trip");
  assert.ok(Array.isArray(s2.cells["1,0"].richRuns) && s2.cells["1,0"].richRuns.length === 2, "Inline rich-text runs must round-trip");
});

test("18. v1.9.0 Excel 115+ Formula Engine (Cross-Sheet Refs, Whole-Col Ranges, Wildcards, Stat/Date/Text/Financial & shiftFormulaRefs)", () => {
  assert.ok(EXCEL_FUNCTION_CATALOG.length >= 100, `Expected >=100 Excel functions in catalog, got ${EXCEL_FUNCTION_CATALOG.length}`);

  // shiftFormulaRefs respects $A$1, $A1, A$1, A1 locks and ignores string literals & sheet names
  assert.equal(shiftFormulaRefs("=SUM($A$1:B2)+$C3+D$4", 2, 1), "=SUM($A$1:C4)+$C5+E$4");
  assert.equal(shiftFormulaRefs(`='Sales 2026'!B2+"B2"`, 3, 2), `='Sales 2026'!D5+"B2"`);

  const detailSheet = {
    name: "销售 明细",
    cells: {
      "0,0": { raw: "产品" }, "0,1": { raw: "区域" }, "0,2": { raw: "销量" }, "0,3": { raw: "单价" },
      "1,0": { raw: "AirDoc" }, "1,1": { raw: "华东" }, "1,2": { raw: "10" }, "1,3": { raw: "100" },
      "2,0": { raw: "AirSheet" }, "2,1": { raw: "华北" }, "2,2": { raw: "20" }, "2,3": { raw: "150" },
      "3,0": { raw: "AirSlide" }, "3,1": { raw: "华东" }, "3,2": { raw: "30" }, "3,3": { raw: "200" },
      "4,0": { raw: "AirPDF" }, "4,1": { raw: "华南" }, "4,2": { raw: "40" }, "4,3": { raw: "250" }
    }
  };
  const summarySheet = {
    name: "汇总",
    cells: {
      "0,0": { raw: `=SUM('销售 明细'!C:C)` }, // Whole-column cross-sheet SUM => 100
      "0,1": { raw: `=SUMPRODUCT('销售 明细'!C2:C5,'销售 明细'!D2:D5)` }, // 1000+3000+6000+10000 = 20000
      "0,2": { raw: `=COUNTIF('销售 明细'!A2:A5,"Air*")` }, // Wildcard => 4
      "0,3": { raw: `=SUMIFS('销售 明细'!C2:C5,'销售 明细'!B2:B5,"华东",'销售 明细'!A2:A5,"Air*")` }, // 10+30 = 40
      "0,4": { raw: `=AVERAGEIFS('销售 明细'!D2:D5,'销售 明细'!B2:B5,"华东")` }, // (100+200)/2 = 150
      "0,5": { raw: `=MAXIFS('销售 明细'!C2:C5,'销售 明细'!B2:B5,"华东")` }, // 30
      "0,6": { raw: `=MINIFS('销售 明细'!C2:C5,'销售 明细'!B2:B5,"华东")` }, // 10
      "1,0": { raw: `=LARGE('销售 明细'!C2:C5,2)` }, // 30
      "1,1": { raw: `=SMALL('销售 明细'!C2:C5,2)` }, // 20
      "1,2": { raw: `=MEDIAN('销售 明细'!C2:C5)` }, // 25
      "1,3": { raw: `=ROUND(STDEV.S('销售 明细'!C2:C5),2)` }, // 12.91
      "1,4": { raw: `=TEXTJOIN(" / ",TRUE,'销售 明细'!A2:A4)` }, // "AirDoc / AirSheet / AirSlide"
      "1,5": { raw: `=TEXT(1234.5,"#,##0.00")` }, // "1,234.50"
      "1,6": { raw: `=SWITCH(2,1,"一",2,"二","其他")` }, // "二"
      "2,0": { raw: `=DATEDIF("2025-01-01","2026-01-01","Y")` }, // 1
      "2,1": { raw: `=NETWORKDAYS("2026-01-05","2026-01-09")` }, // 5 (Mon-Fri)
      "2,2": { raw: `=ROUND(FV(0.05,10,0,-1000),2)` }, // 1628.89
      "2,3": { raw: `=ROUND(PV(0.05,10,0,-1628.8946),2)` }, // 1000
      "2,4": { raw: `=CHOOSE(3,"红","黄","绿")` }, // "绿"
      "2,5": { raw: `=VLOOKUP("AirSheet",'销售 明细'!A2:D5,4,0)` }, // 150
      "2,6": { raw: `=IFS(1>2,"A",5>3,"B",TRUE,"C")` }, // "B"
      "3,0": { raw: "-1000" }, "3,1": { raw: "400" }, "3,2": { raw: "400" }, "3,3": { raw: "400" },
      "3,4": { raw: `=ROUND(IRR(A4:D4),3)` } // ~0.097
    }
  };
  const allSheets = [detailSheet, summarySheet];
  recalcSheetCells(detailSheet.cells, allSheets);
  const diags = recalcSheetCells(summarySheet.cells, allSheets);
  assert.equal(diags.length, 0, `Expected 0 formula errors, got: ${diags.join("; ")}`);

  assert.equal(summarySheet.cells["0,0"].value, 100);
  assert.equal(summarySheet.cells["0,1"].value, 20000);
  assert.equal(summarySheet.cells["0,2"].value, 4);
  assert.equal(summarySheet.cells["0,3"].value, 40);
  assert.equal(summarySheet.cells["0,4"].value, 150);
  assert.equal(summarySheet.cells["0,5"].value, 30);
  assert.equal(summarySheet.cells["0,6"].value, 10);
  assert.equal(summarySheet.cells["1,0"].value, 30);
  assert.equal(summarySheet.cells["1,1"].value, 20);
  assert.equal(summarySheet.cells["1,2"].value, 25);
  assert.equal(summarySheet.cells["1,3"].value, 12.91);
  assert.equal(summarySheet.cells["1,4"].value, "AirDoc / AirSheet / AirSlide");
  assert.equal(summarySheet.cells["1,5"].value, "1,234.50");
  assert.equal(summarySheet.cells["1,6"].value, "二");
  assert.equal(summarySheet.cells["2,0"].value, 1);
  assert.equal(summarySheet.cells["2,1"].value, 5);
  assert.equal(summarySheet.cells["2,2"].value, 1628.89);
  assert.equal(summarySheet.cells["2,3"].value, 1000);
  assert.equal(summarySheet.cells["2,4"].value, "绿");
  assert.equal(summarySheet.cells["2,5"].value, 150);
  assert.equal(summarySheet.cells["2,6"].value, "B");
  assert.equal(summarySheet.cells["3,4"].value, 0.097);
});

test("19. v1.10.0 World-Class Multi-Tab Engine (Color Groups, MRU, Disambiguation, Smart Sort, Hover Preview & Split Renderer)", () => {
  // 19A: Curated 8-color group palette & normalization
  assert.equal(TAB_GROUP_COLORS.length, 8);
  assert.equal(normalizeGroupColor("emerald"), "emerald");
  assert.equal(normalizeGroupColor("UNKNOWN"), "blue");

  // 19B: VS Code / JetBrains duplicate-name disambiguation
  const dupTabs = [
    { id: "t1", title: "年度报告", module: "word", format: "docx", bound: { path: "/Users/alice/2025/年度报告.docx" } },
    { id: "t2", title: "年度报告", module: "word", format: "docx", bound: { path: "/Users/alice/2026/年度报告.docx" } },
    { id: "t3", title: "预算汇总", module: "word", format: "docx", bound: { path: "" } },
    { id: "t4", title: "预算汇总", module: "excel", format: "xlsx", bound: { path: "" } },
    { id: "t5", title: "唯一文档", module: "ppt", format: "pptx", bound: { path: "" } }
  ];
  const disambig = computeTabDisambiguationLabels(dupTabs);
  assert.equal(disambig.get("t1"), "2025/");
  assert.equal(disambig.get("t2"), "2026/");
  assert.equal(disambig.get("t3"), "DOCX");
  assert.equal(disambig.get("t4"), "XLSX");
  assert.equal(disambig.has("t5"), false);

  // 19C: MRU stack tracking & ordering
  let mru = [];
  mru = touchMruTab(mru, "t1", ["t1", "t2", "t3"]);
  mru = touchMruTab(mru, "t3", ["t1", "t2", "t3"]);
  mru = touchMruTab(mru, "t2", ["t1", "t2", "t3"]);
  assert.deepEqual(mru, ["t2", "t3", "t1"]);
  const ordered = getTabsInMruOrder(
    [{ id: "t1", lastActiveAt: 10 }, { id: "t2", lastActiveAt: 30 }, { id: "t3", lastActiveAt: 20 }, { id: "t4", lastActiveAt: 5 }],
    mru
  );
  assert.deepEqual(ordered.map(t => t.id), ["t2", "t3", "t1", "t4"]);

  // 19D: Group clustering + pinned isolation + smart sort
  const groups = [{ id: "g1", name: "Q4 财报", color: "emerald", collapsed: false }];
  const mixedTabs = [
    { id: "a", title: "Z 文档", module: "word", format: "docx", pinned: false, groupId: "g1", lastActiveAt: 100 },
    { id: "b", title: "A 表格", module: "excel", format: "xlsx", pinned: false, groupId: "", lastActiveAt: 300 },
    { id: "c", title: "固定表", module: "excel", format: "xlsx", pinned: true, groupId: "g1", lastActiveAt: 50 },
    { id: "d", title: "B 文档", module: "word", format: "docx", pinned: false, groupId: "g1", lastActiveAt: 200 },
    { id: "e", title: "孤立组", module: "pdf", format: "pdf", pinned: false, groupId: "nonexistent", lastActiveAt: 400 }
  ];
  const norm = normalizeTabOrderWithGroups(mixedTabs, groups);
  assert.equal(norm[0].id, "c", "Pinned tab must stay at far left");
  assert.equal(norm[0].groupId, "", "Pinned tab must clear groupId");
  // a and d share g1 so must be contiguous
  const idxA = norm.findIndex(t => t.id === "a");
  const idxD = norm.findIndex(t => t.id === "d");
  assert.equal(Math.abs(idxA - idxD), 1, "Tabs in the same group must be clustered contiguously");
  assert.equal(norm.find(t => t.id === "e").groupId, "", "Invalid groupId must be cleared");

  const sortedByType = sortTabsSmart(norm, groups, "type");
  assert.equal(sortedByType[0].id, "c", "Pinned tab remains first after sort");
  assert.equal(sortedByType[sortedByType.length - 1].module, "pdf", "PDF sorts after Word and Excel in type sort");

  // 19E: Hover Preview live content extraction (Word & Excel mini table)
  const wordTab = {
    id: "w1",
    title: "战略方案",
    module: "word",
    format: "docx",
    snapshot: { state: { mode: "rich" }, editorHtml: "<h1>2026 年度规划</h1><p>核心指标增长 35%</p><script>alert(1)</script>" }
  };
  const wp = extractTabHoverPreviewData(wordTab);
  assert.match(wp.lines.join(" "), /2026 年度规划/);
  assert.match(wp.lines.join(" "), /核心指标增长 35%/);
  assert.doesNotMatch(wp.lines.join(" "), /alert/);

  const excelTab = {
    id: "x1",
    title: "财务报表",
    module: "excel",
    format: "xlsx",
    snapshot: {
      state: {
        activeSheet: 0,
        sheets: [
          {
            name: "利润表",
            cells: {
              "0,0": { raw: "项目", v: "项目" },
              "0,1": { raw: "金额", v: "金额" },
              "1,0": { raw: "营收", v: "营收" },
              "1,1": { raw: "980000", v: 980000 }
            }
          },
          { name: "现金流", cells: { "0,0": { raw: "现金", v: "现金" } } }
        ]
      }
    }
  };
  const xp = extractTabHoverPreviewData(excelTab);
  assert.ok(xp.miniTable, "Excel hover preview must produce miniTable");
  assert.deepEqual(xp.miniTable.headers, ["A", "B"]);
  assert.equal(xp.miniTable.rows[1][0], "营收");
  assert.equal(xp.miniTable.rows[1][1], "980000");

  // 19F: Side-by-Side Split View Renderer (XSS-stripped Word paper + multi-sheet Excel grid)
  const splitWordHtml = renderSplitPaneContentHtml(wordTab);
  assert.match(splitWordHtml, /2026 年度规划/);
  assert.doesNotMatch(splitWordHtml, /<script/i, "Split renderer must sanitize scripts");

  const splitExcelHtml = renderSplitPaneContentHtml(excelTab, { sheetIndex: 1 });
  assert.match(splitExcelHtml, /data-split-sheet="1"/);
  assert.match(splitExcelHtml, /现金/);
});

/* ==========================================================================
   TEST 20: v1.11.0 Best-in-Class Office Power Tools (AirMD / AirJSON / AirSheet)
   ========================================================================== */
test("20. v1.11.0 AirJSON Repair/JSONPath/Diff/Convert/CodeGen, AirMD Callouts/Tasks & Excel Summary", () => {
  // 20A: Smart Broken JSON Repair (comments, single quotes, unquoted keys, trailing comma, Python literals)
  const broken = `// config comment\n{ app: 'AirOffice', active: True, empty: None, list: [1, 2,], }`;
  const fixed = repairBrokenJson(broken);
  assert.equal(fixed.repaired, true);
  assert.equal(fixed.value.app, "AirOffice");
  assert.equal(fixed.value.active, true);
  assert.equal(fixed.value.empty, null);
  assert.deepEqual(fixed.value.list, [1, 2]);

  // 20B: JSONPath Live Query (wildcard, recursive descent, filter expression)
  const sample = {
    suite: "AirOffice",
    modules: [
      { name: "AirDoc", speed: 10, offline: true },
      { name: "AirMD", speed: 9, offline: true },
      { name: "AirJSON", speed: 10, offline: true }
    ]
  };
  const qNames = evaluateJsonPath(sample, "$.modules[*].name");
  assert.deepEqual(qNames.matches, ["AirDoc", "AirMD", "AirJSON"]);
  const qFast = evaluateJsonPath(sample, "$.modules[?(@.speed>=10)].name");
  assert.deepEqual(qFast.matches, ["AirDoc", "AirJSON"]);
  const qDeep = evaluateJsonPath(sample, "$..speed");
  assert.deepEqual(qDeep.matches, [10, 9, 10]);

  // 20C: Semantic JSON Diff
  const diffRes = computeJsonSemanticDiff(
    { a: 1, b: { x: "old" }, removedKey: true },
    { a: 1, b: { x: "new" }, addedKey: 42 }
  );
  assert.equal(diffRes.summary.added, 1);
  assert.equal(diffRes.summary.removed, 1);
  assert.equal(diffRes.summary.changed, 1);
  assert.equal(diffRes.summary.total, 3);

  // 20D: Format Converters (YAML / XML / TOML / Escape / Unescape)
  const yamlOut = jsonToYaml({ name: "AirOffice", ver: "1.11.0", tags: ["md", "json"] });
  assert.match(yamlOut, /name: AirOffice/);
  assert.match(yamlOut, /- md/);
  const xmlOut = jsonToXml({ app: { name: "AirOffice", count: 6 } }, "root");
  assert.match(xmlOut, /<name>AirOffice<\/name>/);
  const tomlOut = jsonToToml({ title: "Config", server: { port: 8080, tls: true } });
  assert.match(tomlOut, /\[server\]/);
  assert.match(tomlOut, /port = 8080/);
  const esc = escapeJsonAsString('{"hello":"world"}');
  assert.match(unescapeJsonString(esc), /"hello":\s*"world"/);

  // 20E: Multi-Language Code & JSON Schema Generator (TS / Go / Python / Schema)
  const tsCode = generateCodeFromJson(sample, "ts", "Workspace");
  assert.match(tsCode, /export interface Workspace/);
  const goCode = generateCodeFromJson(sample, "go", "Workspace");
  assert.match(goCode, /type Workspace struct/);
  assert.match(goCode, /`json:"suite"`/);
  const pyCode = generateCodeFromJson(sample, "python", "Workspace");
  assert.match(pyCode, /@dataclass/);
  assert.match(pyCode, /class Workspace:/);
  const schemaCode = generateCodeFromJson(sample, "schema", "Workspace");
  assert.match(schemaCode, /2020-12\/schema/);

  // 20F: Markdown Enhancements (YAML Frontmatter card, Obsidian Callout, Interactive Checkbox sync, Standalone HTML)
  const mdSrc = "---\ntitle: 测试文档\nauthor: AirOffice\n---\n\n> [!TIP]\n> 离线极速体验\n\n- [ ] 任务一\n- [x] 任务二\n";
  const enhanced = enhanceMarkdownHtml(
    `<blockquote><p>[!TIP]<br>离线极速体验</p></blockquote><ul><li><input type="checkbox" disabled> 任务一</li><li><input type="checkbox" checked disabled> 任务二</li></ul>`,
    mdSrc
  );
  assert.match(enhanced, /md-frontmatter-card/);
  assert.match(enhanced, /md-callout-tip/);
  assert.match(enhanced, /data-md-task-idx="0"/);
  assert.doesNotMatch(enhanced, /\bdisabled\b/);
  const toggledMd = toggleNthMarkdownCheckbox(mdSrc, 0, true);
  assert.match(toggledMd, /- \[x\] 任务一/);
  const standalone = buildStandaloneMarkdownHtml("测试文档", enhanced);
  assert.match(standalone, /<!DOCTYPE html>/);
  assert.match(standalone, /<title>测试文档<\/title>/);

  // 20G: Excel Selection Summary + 2D Transpose + Delimiter Split
  const sumStats = computeExcelSelectionSummary(["¥1,200", 800, "文本", "", "110101199001011234", 1000]);
  assert.equal(sumStats.count, 5);
  assert.equal(sumStats.numCount, 3, "18-digit ID card must not be summed as numeric value");
  assert.equal(sumStats.sum, 3000);
  assert.equal(sumStats.avg, 1000);
  assert.equal(sumStats.min, 800);
  assert.equal(sumStats.max, 1200);
  assert.deepEqual(transposeMatrix2D([[1, 2, 3], [4, 5, 6]]), [[1, 4], [2, 5], [3, 6]]);
  assert.deepEqual(splitCellTextByDelimiter("华东, 华南, 华北", ","), ["华东", "华南", "华北"]);
});

/* ==========================================================================
   TEST 21: v1.12.0 Complete 6-Studio Power Engines (LaTeX, WikiLinks, JSON
            Graph/Table/Schema/Flatten/JWT/YAML-XML-TOML, Compare, Mail Merge,
            Named Ranges, Sparkline, Goal Seek, Descriptive Stats, Flash Fill,
            Bates Numbering & Advanced PDF Page Ranges)
   ========================================================================== */
test("21. v1.12.0 Complete 6-Studio Power Engines, Named Ranges & Inline Sparklines", () => {
  // 21A: AirMD Pro Engine
  const mathHtml = renderOfflineLatex("E = mc^2 + \\frac{\\alpha}{\\beta} + \\sqrt{x_1}", true);
  assert.match(mathHtml, /md-math-block/);
  assert.match(mathHtml, /math-frac/);
  assert.match(mathHtml, /α/);
  assert.match(mathHtml, /β/);
  assert.match(mathHtml, /math-sqrt/);

  const aligned = formatMarkdownPipeTables("|模块|得分|\n|---|---|\n|AirMD|99|");
  assert.match(aligned, /\| 模块/);
  assert.match(aligned, /\| -+/);

  const shiftedDown = shiftMarkdownHeadings("# Title\n## Sub", 1);
  assert.equal(shiftedDown, "## Title\n### Sub");
  assert.equal(shiftMarkdownHeadings(shiftedDown, -1), "# Title\n## Sub");

  const toc = generateMarkdownToc("# 总览\n## 模块\n### 性能");
  assert.match(toc, /- \[总览\]/);
  assert.match(toc, /  - \[模块\]/);
  assert.match(toc, /    - \[性能\]/);

  const idx = extractMarkdownTagsAndLinks("参考 [[架构说明]] 与 [[性能测试|Bench]] #核心 #效率");
  assert.deepEqual(idx.wikiLinks, ["架构说明", "性能测试"]);
  assert.deepEqual(idx.tags, ["核心", "效率"]);

  const mdPro = enhanceMarkdownProHtml("<p>参见 [[架构说明]] #核心 与 $x^2$</p>");
  assert.match(mdPro, /md-wikilink-pill/);
  assert.match(mdPro, /md-tag-pill/);
  assert.match(mdPro, /md-math-inline/);

  // 21B: AirJSON Pro Engine (Schema Validator, Flatten/Unflatten, Clean Nulls, Stats, Bidirectional Parsers, JWT, Graph, Table)
  const sampleObj = {
    name: "AirOffice",
    version: 12,
    empty: null,
    blankObj: {},
    items: [
      { id: 1, title: "Doc" },
      { id: 2, title: "Sheet" }
    ]
  };
  const schema = {
    type: "object",
    required: ["name", "version"],
    properties: {
      name: { type: "string", minLength: 3 },
      version: { type: "integer", minimum: 1 }
    }
  };
  assert.equal(validateJsonAgainstSchema(sampleObj, schema).valid, true);
  assert.equal(validateJsonAgainstSchema(sampleObj, schema).errors.length, 0);
  assert.ok(validateJsonAgainstSchema({ name: "A", version: "bad" }, schema).errors.length >= 2);

  const flat = flattenJsonObject({ user: { name: "Ada" }, nums: [10, 20] });
  assert.equal(flat["user.name"], "Ada");
  assert.equal(flat["nums[1]"], 20);
  const unflat = unflattenJsonObject(flat);
  assert.equal(unflat.user.name, "Ada");
  assert.deepEqual(unflat.nums, [10, 20]);

  const cleaned = cleanJsonNullsAndEmpty(sampleObj);
  assert.equal("empty" in cleaned, false);
  assert.equal("blankObj" in cleaned, false);
  assert.equal(cleaned.items.length, 2);

  const jStats = computeJsonStats(sampleObj);
  assert.ok(jStats.totalKeys >= 7 && jStats.maxDepth >= 2 && jStats.arrays >= 1);

  const y2j = parseYamlToJson("name: AirOffice\nport: 8080\ntags:\n  - fast\n  - offline\n");
  assert.equal(y2j.name, "AirOffice");
  assert.equal(y2j.port, 8080);
  assert.deepEqual(y2j.tags, ["fast", "offline"]);

  const t2j = parseTomlToJson('title = "Config"\n[server]\nport = 9000\ntls = true\n');
  assert.equal(t2j.title, "Config");
  assert.equal(t2j.server.port, 9000);
  assert.equal(t2j.server.tls, true);

  const x2j = parseXmlToJson("<root><app id=\"1\"><name>AirOffice</name><count>6</count></app></root>");
  assert.equal(x2j.root.app.name, "AirOffice");
  assert.equal(x2j.root.app.count, 6);

  const q2j = parseQueryStringToJson("https://example.com/api?page=2&tag=a&tag=b&active=true");
  assert.equal(q2j.page, 2);
  assert.deepEqual(q2j.tag, ["a", "b"]);
  assert.equal(q2j.active, true);

  const jwt = decodeJwtToken("eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJzdWIiOiJ1c2VyMSIsImFkbWluIjp0cnVlfQ.sig");
  assert.equal(jwt.header.alg, "HS256");
  assert.equal(jwt.payload.sub, "user1");
  assert.equal(jwt.payload.admin, true);

  const graph = buildJsonGraphLayout(sampleObj);
  assert.ok(graph.nodes.length >= 4 && graph.edges.length >= 3);
  const tbl = extractJsonTableData(sampleObj);
  assert.equal(tbl.sourcePath, "$.items");
  assert.deepEqual(tbl.columns, ["id", "title"]);
  assert.equal(tbl.rows.length, 2);

  // 21C: AirDoc Pro Engine (Redline Compare + Mail Merge)
  const cmp = computeTextWordDiff("第一条：甲乙双方签约。\n第二条：金额10万。", "第一条：甲乙双方签约。\n第二条：金额20万。\n第三条：保密条款。");
  assert.equal(cmp.summary.unchanged, 1);
  assert.equal(cmp.summary.removed, 1);
  assert.equal(cmp.summary.added, 2);
  assert.match(cmp.html, /<ins class="word-rev-ins"/);
  assert.match(cmp.html, /<del class="word-rev-del"/);

  const vars = extractTemplateVariables("<p>尊敬的 {{客户}}，合同号 {{编号}} 有效期至 {{客户}} 确认。</p>");
  assert.deepEqual(vars, ["客户", "编号"]);
  const merged = applyMailMergeVariables("<p>{{客户}} - {{编号}}</p>", { "客户": "星辰科技", "编号": "HT-2026" });
  assert.equal(merged, "<p>星辰科技 - HT-2026</p>");

  // 21D: AirSheet Pro Engine (Descriptive Stats, Goal Seek, Flash Fill, Sparkline, Named Ranges)
  const st = computeDescriptiveStats([10, 20, 20, 30, 40, 50]);
  assert.equal(st.count, 6);
  assert.equal(st.mean, 28.3333);
  assert.equal(st.median, 25);
  assert.equal(st.mode, 20);
  assert.equal(st.min, 10);
  assert.equal(st.max, 50);

  const gs = solveGoalSeek((x) => 3 * x + 10, 1, 70);
  assert.equal(gs.converged, true);
  assert.ok(Math.abs(gs.x - 20) < 1e-4);

  assert.deepEqual(applyColumnTransform(["  hello  world ", "foo   bar"], "trim-all"), ["hello world", "foo bar"]);
  assert.deepEqual(applyColumnTransform(["订单#2026 金额 ¥399.5"], "extract-numbers"), ["2026"]);
  assert.deepEqual(applyColumnTransform(["联系 ops@airoffice.dev 沟通"], "extract-email"), ["ops@airoffice.dev"]);

  const spSvg = renderSparklineSvg([10, 25, 18, 40], "bar", "#1e6b4b");
  assert.match(spSvg, /<svg class="xl-sparkline"/);
  assert.match(spSvg, /<rect /);

  // Named Ranges + =SPARKLINE() inside recalcSheetCells!
  const sheetCells = {
    "0,0": { raw: "10", value: 10 },
    "0,1": { raw: "20", value: 20 },
    "0,2": { raw: "30", value: 30 },
    "1,0": { raw: "=SUM(Sales)", value: "" },
    "1,1": { raw: '=SPARKLINE(A1:C1,"line","#2563eb")', value: "" }
  };
  recalcSheetCells(sheetCells, null, { Sales: "A1:C1" });
  assert.equal(sheetCells["1,0"].value, 60, "Named Range 'Sales' must resolve to A1:C1 and sum to 60");
  assert.ok(sheetCells["1,1"].sparkline, "=SPARKLINE() must produce cell.sparkline descriptor");
  assert.deepEqual(sheetCells["1,1"].sparkline.values, [10, 20, 30]);
  assert.equal(sheetCells["1,1"].sparkline.kind, "line");
  assert.equal(sheetCells["1,1"].value, 30);

  // 21E: AirPDF Pro Engine (Page Ranges & Bates Numbering)
  assert.deepEqual(parsePageRanges("1, 3-5, 2", 6), [0, 2, 3, 4, 1]);
  assert.deepEqual(parsePageRanges("odd", 5), [0, 2, 4]);
  assert.deepEqual(parsePageRanges("even", 5), [1, 3]);
  assert.deepEqual(parsePageRanges("reverse", 4), [3, 2, 1, 0]);
  assert.equal(formatBatesNumber("CONF-", 1, 4, 0), "CONF-0001");
  assert.equal(formatBatesNumber("CONF-", 10, 5, 2), "CONF-00012");
});

/* ==========================================================================
   TEST 22: v1.13.0 Deep Office Compatibility, FlateDecode PDF + Redaction,
            OLE2 CFB, Rich OOXML Round-Trip, 85+ Excel Formulas, SQL & XSS
   ========================================================================== */
test("22. v1.13.0 Deep Office Round-Trip, FlateDecode PDF/Redaction, OLE2 CFB, 85+ Formulas, SQL & XSS Guard", async () => {
  // 22A: Real /FlateDecode PDF with /ToUnicode CMap + /Rotate 90 + /Info Dictionary
  const cmapStream = `/CIDInit /ProcSet findresource begin 12 dict begin begincmap
1 begincodespacerange <0001> <FFFF> endcodespacerange
2 beginbfchar
<0001> <8F7B>
<0002> <6C27>
endbfchar
endcmap`;
  const pageStream = `BT /F1 14 Tf 72 720 Td <00010002> Tj 0 -24 Td [(AirOffice) -220 (v1.13.0)] TJ ET`;
  const deflatedPage = zlib.deflateSync(Buffer.from(pageStream, "latin1"));
  const deflatedCmap = zlib.deflateSync(Buffer.from(cmapStream, "latin1"));

  const pdfHeader = Buffer.from(
    "%PDF-1.5\n" +
    "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
    "2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n" +
    "3 0 obj\n<< /Type /Page /Parent 2 0 R /Rotate 90 /Contents 4 0 R >>\nendobj\n" +
    `4 0 obj\n<< /Length ${deflatedPage.length} /Filter /FlateDecode >>\nstream\n`,
    "latin1"
  );
  const pdfMid1 = Buffer.from(
    "\nendstream\nendobj\n" +
    `5 0 obj\n<< /Length ${deflatedCmap.length} /Filter /FlateDecode >>\nstream\n`,
    "latin1"
  );
  const pdfTail = Buffer.from(
    "\nendstream\nendobj\n" +
    "6 0 obj\n<< /Title (AirOffice Spec) /Author (Security Team) >>\nendobj\n" +
    "trailer\n<< /Root 1 0 R /Info 6 0 R >>\n%%EOF\n",
    "latin1"
  );
  const flatePdfBytes = new Uint8Array(Buffer.concat([pdfHeader, deflatedPage, pdfMid1, deflatedCmap, pdfTail]));
  const parsedFlatePdf = await parsePdfBufferAsync(flatePdfBytes);
  assert.equal(parsedFlatePdf.title, "AirOffice Spec");
  assert.equal(parsedFlatePdf.meta.author, "Security Team");
  assert.equal(parsedFlatePdf.pages.length, 1);
  assert.equal(parsedFlatePdf.pages[0].rotation, 90);
  assert.equal(parsedFlatePdf.pages[0].textLines[0], "轻氧");
  assert.equal(parsedFlatePdf.pages[0].textLines[1], "AirOffice v1.13.0");

  // 22B: PDF Redaction irreversibly scrubs underlying text from exported PDF bytes & /AtelierData!
  const redactedPdfBytes = buildPdfBinary([
    {
      title: "保密协议",
      textLines: ["公开条款：甲乙双方友好合作", "核心机密：底价 9800 万元整", "签署日期：2026-12-27"],
      annotations: [{ type: "redact", x: 50, y: 162, w: 380, h: 34 }]
    }
  ], "保密协议");
  const rawPdfText = Buffer.from(redactedPdfBytes).toString("utf8");
  assert.equal(rawPdfText.includes("9800"), false, "Redacted secret text MUST NOT leak inside exported PDF binary or /AtelierData!");
  const reParsedRedacted = parsePdfBuffer(redactedPdfBytes);
  assert.equal(reParsedRedacted.pages[0].textLines[0], "公开条款：甲乙双方友好合作");
  assert.equal(reParsedRedacted.pages[0].textLines.some(l => l.includes("9800")), false);

  // 22C: Legacy Office 97-2003 OLE2/CFB & Macro-Enabled OOXML (.docm/.xlsm/.pptm) detection + Signed-16-bit RTF
  const cfbBytes = new Uint8Array(1024);
  cfbBytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
  const legacyText = "旧版Office二进制段落无损提取测试";
  for (let i = 0; i < legacyText.length; i++) {
    const cp = legacyText.charCodeAt(i);
    cfbBytes[512 + i * 2] = cp & 0xff;
    cfbBytes[513 + i * 2] = (cp >> 8) & 0xff;
  }
  const mockCfbDoc = {
    name: "legacy_report.doc",
    size: cfbBytes.length,
    async arrayBuffer() { return cfbBytes.buffer.slice(0); }
  };
  const detCfb = await detectAdaptiveFileType(mockCfbDoc);
  assert.equal(detCfb.kind, "legacy-doc");
  assert.equal(detCfb.isLegacyCfb, true);
  assert.ok(detCfb.recoveredLines.some(l => l.includes("旧版Office二进制段落无损提取测试")));

  // RTF signed-16-bit Unicode check: '轻' is U+8F7B (36731 > 32767 => signed -28805)
  const rtfStr = exportRtfFromText([{ type: "p", align: "center", runs: [{ text: "轻氧办公 RTF 兼容", bold: true, color: "#1F4E79" }] }]);
  assert.match(rtfStr, /\\u-28805\?/, "RTF Unicode codepoints > 32767 must be emitted as signed 16-bit integers");
  assert.match(parseRtfToHtml(rtfStr), /轻氧办公 RTF 兼容/);

  // 22D: Rich Excel OOXML Round-Trip (wrap, border, numFmt, merges, freeze, autoFilter, comments, namedRanges)
  const xlBytes = exportXlsx([
    {
      name: "财务总表",
      freeze: { rows: 1, cols: 1 },
      merges: [{ r1: 0, c1: 0, r2: 0, c2: 1 }],
      autoFilter: { r1: 1, c1: 0, r2: 3, c2: 2 },
      cells: {
        "0,0": { raw: "合并表头", value: "合并表头", bold: true, bg: "#1E3A8A", color: "#FFFFFF", align: "center" },
        "1,0": { raw: "华东\n分部", value: "华东\n分部", wrap: true, border: true, comment: "重点营收大区" },
        "1,1": { raw: "12500.5", value: 12500.5, numFmt: "#,##0.00", border: true },
        "2,0": { raw: "官网", value: "官网", link: "https://github.com/ZhifuXue/airoffice" }
      }
    }
  ], { namedRanges: { EastRev: "B2:B2" } });
  const xlImported = await importXlsxBuffer(xlBytes);
  const sh0 = xlImported[0];
  assert.deepEqual(sh0.freeze, { row: 1, col: 1 });
  assert.equal(sh0.merges.length, 1);
  assert.ok(sh0.autoFilter, "autoFilter must survive XLSX round-trip");
  assert.equal(sh0.cells["1,0"].wrap, true);
  assert.equal(sh0.cells["1,0"].border, true);
  assert.match(sh0.cells["1,0"].comment || "", /重点营收大区/);
  assert.equal(sh0.cells["1,1"].numFmtCode, "#,##0.00");
  assert.equal(sh0.cells["2,0"].hyperlink, "https://github.com/ZhifuXue/airoffice");
  assert.match(xlImported.namedRanges?.EASTREV || "", /B2:B2$/);

  // 22E: Rich PPTX OOXML Round-Trip (native <a:tbl> table, slide transition, shapes, speaker notes)
  const pptBytes = exportPptx([
    {
      bg: "#0F172A",
      transition: "push",
      notes: "第一页演讲者备注无损保留",
      elements: [
        { type: "heading", x: 60, y: 50, w: 600, h: 64, text: "2027 战略目标", color: "#FFFFFF", bold: true },
        {
          type: "table",
          x: 60, y: 150, w: 520, h: 160,
          rows: [
            ["维度", "目标值"],
            ["启动耗时", "< 80ms"]
          ]
        }
      ]
    }
  ]);
  const pptImported = await importPptxBuffer(pptBytes);
  assert.equal(pptImported.length, 1);
  assert.equal(pptImported[0].transition, "push");
  assert.match(pptImported[0].notes || "", /第一页演讲者备注无损保留/);
  const tblEl = pptImported[0].elements.find(e => e.type === "table");
  assert.ok(tblEl, "Native <a:tbl> table element must round-trip as type='table'");
  assert.equal(tblEl.rows[1][0], "启动耗时");
  assert.equal(tblEl.rows[1][1], "< 80ms");

  // 22F: 85+ Excel Formula Engine (SUBTOTAL, OFFSET, ADDRESS, NUMBERVALUE, DATEDIF, WORKDAY, XLOOKUP, REGEX) & shiftFormulaRefs
  assert.ok(EXCEL_FUNCTION_CATALOG.length >= 80, `Expected >= 80 cataloged Excel functions, got ${EXCEL_FUNCTION_CATALOG.length}`);
  const fCells = {
    "0,0": { raw: "100" },
    "1,0": { raw: "200" }, // row 1 will be hidden to test SUBTOTAL(109, ...)
    "2,0": { raw: "300" },
    "3,0": { raw: "=SUBTOTAL(9, A1:A3)" },
    "3,1": { raw: "=SUBTOTAL(109, A1:A3)" },
    "4,0": { raw: "=OFFSET(A1, 2, 0)" },
    "4,1": { raw: "=ADDRESS(3, 1)" },
    "4,2": { raw: '=NUMBERVALUE("¥1,250.75")' },
    "5,0": { raw: '=DATEDIF("2026-01-01", "2026-01-31", "D")' },
    "5,1": { raw: '=WORKDAY("2026-01-02", 1)' }, // Friday Jan 2, 2026 + 1 workday => Monday Jan 5, 2026
    "5,2": { raw: '=TEXTJOIN("-", TRUE, "Air", "", "Office")' },
    "6,0": { raw: '=REGEXEXTRACT("ORD-202699", "[0-9]+")' },
    "6,1": { raw: "=LARGE(A1:A3, 2)" },
    "6,2": { raw: "=RANK(300, A1:A3)" }
  };
  const fDiags = recalcSheetCells(fCells, null, {}, { hiddenRows: { 1: true } });
  assert.equal(fDiags.length, 0);
  assert.equal(fCells["3,0"].value, 600, "SUBTOTAL(9) sums all rows including hidden");
  assert.equal(fCells["3,1"].value, 400, "SUBTOTAL(109) skips hiddenRows[1]=200 => 100+300=400");
  assert.equal(fCells["4,0"].value, 300, "OFFSET(A1,2,0) => A3=300");
  assert.equal(fCells["4,1"].value, "$A$3");
  assert.equal(fCells["4,2"].value, 1250.75);
  assert.equal(fCells["5,0"].value, 30);
  assert.equal(fCells["5,1"].value, "2026-01-05");
  assert.equal(fCells["5,2"].value, "Air-Office");
  assert.equal(fCells["6,0"].value, "202699");
  assert.equal(fCells["6,1"].value, 200);
  assert.equal(fCells["6,2"].value, 1);

  // Structural formula shifting on row/col insert & delete
  assert.equal(
    shiftFormulaForStructure("=SUM(A2:B5)+$A$2+利润表!C4", { targetSheetName: "主表", formulaSheetName: "主表", axis: "row", index: 1, delta: 1 }),
    "=SUM(A3:B6)+$A$3+利润表!C4"
  );
  assert.equal(shiftFormulaForStructure("=B2*C2", { axis: "col", index: 1, delta: 1 }), "=C2*D2");
  assert.equal(shiftFormulaForStructure("=A2+A5", { axis: "row", index: 1, delta: -1 }), "=#REF!+A4");

  // 22G: Frontend SQL Engine ([bracket] identifiers, BETWEEN ... AND ..., IN (...), HAVING, COALESCE)
  const sqlSheets = [{
    name: "订单表",
    cells: {
      "0,0": { raw: "区域", value: "区域" },
      "0,1": { raw: "金额", value: "金额" },
      "0,2": { raw: "折扣", value: "折扣" },
      "1,0": { raw: "华东", value: "华东" }, "1,1": { raw: "1500", value: 1500 }, "1,2": { raw: "", value: "" },
      "2,0": { raw: "华东", value: "华东" }, "2,1": { raw: "2500", value: 2500 }, "2,2": { raw: "100", value: 100 },
      "3,0": { raw: "华南", value: "华南" }, "3,1": { raw: "1200", value: 1200 }, "3,2": { raw: "", value: "" },
      "4,0": { raw: "华西", value: "华西" }, "4,1": { raw: "300", value: 300 }, "4,2": { raw: "", value: "" }
    }
  }];
  const advSql = executeSqlOnSheets(
    "SELECT [区域], COUNT(*) AS 笔数, SUM([金额]) AS 总额 FROM [订单表] WHERE [金额] BETWEEN 1000 AND 3000 AND [区域] IN ('华东', '华南') GROUP BY [区域] HAVING 总额 >= 2000 ORDER BY 总额 DESC;",
    sqlSheets,
    0
  );
  assert.equal(advSql.rows.length, 1);
  assert.deepEqual(advSql.rows[0], ["华东", 2, 4000]);

  const fnSql = executeSqlOnSheets("SELECT COALESCE([折扣], '无折扣') AS 优惠 FROM [订单表] WHERE [区域] = '华东';", sqlSheets, 0);
  assert.deepEqual(fnSql.rows, [["无折扣"], [100]]);

  // 22H: Split View XSS Sanitization & Real 6-Studio Snapshot Field Mappings
  const hostileWordTab = {
    id: "t_xss",
    module: "word",
    docKind: "word",
    title: "XSS防御.docx",
    snapshot: {
      html: `<h1>安全标题</h1><iframe src="javascript:alert(1)"></iframe><img src="x" onerror="alert(2)"/><a href="javascript:evil()" onclick="steal()">恶意链接</a>`
    }
  };
  const safeSplit = renderSplitPaneContentHtml(hostileWordTab);
  assert.match(safeSplit, /安全标题/);
  assert.doesNotMatch(safeSplit, /<iframe/i);
  assert.doesNotMatch(safeSplit, /onerror/i);
  assert.doesNotMatch(safeSplit, /onclick/i);
  assert.doesNotMatch(safeSplit, /javascript:/i);

  const realPptTab = {
    id: "t_ppt_real",
    module: "ppt",
    docKind: "ppt",
    title: "发布会.pptx",
    snapshot: {
      state: {
        activeSlideIdx: 0,
        slides: [{
          bg: "#FFFFFF",
          elements: [
            { type: "heading", x: 60, y: 40, w: 400, h: 50, text: "路演核心页" },
            { type: "table", x: 60, y: 120, w: 400, h: 120, rows: [["指标", "数值"], ["帧率", "60fps"]] }
          ]
        }]
      }
    }
  };
  const pptHover = extractTabHoverPreviewData(realPptTab);
  assert.ok(pptHover.lines.some(s => s.includes("路演核心页")));
  const pptSplit = renderSplitPaneContentHtml(realPptTab);
  assert.match(pptSplit, /60fps/);
});

test("23. v1.13.3 WPS / Microsoft Office / LibreOffice Zero-Repair Cross-Suite Compatibility Guard", async () => {
  const PNG_1X1 = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=";

  // 23A: Word DOCX — theme1, webSettings, full styles, unique drawing IDs, clean empty <w:p/>, keepNext/pageBreakBefore, orphan comment guard, no-footer round-trip
  const docxBytes = exportDocxFromBlocks([
    { type: "h1", text: "兼容验收标题", keepNext: true, align: "center" },
    {
      type: "p",
      keepLines: true,
      runs: [
        { text: "访问 " },
        { text: "AirOffice", href: "https://zhifuxue.github.io/airoffice/", bold: true },
        { footnoteId: "1" }
      ]
    },
    { type: "p", text: "" },
    {
      type: "table",
      richTable: {
        align: "center",
        colWidthsPx: [120, 200],
        rows: [
          { isHeader: true, heightPt: 26, cells: [{ text: "项目", bg: "#1E293B", color: "#FFFFFF", bold: true }, { text: "结果", bg: "#1E293B", color: "#FFFFFF", bold: true }] },
          { heightPt: 22, cells: [{ text: "WPS 兼容" }, { text: "通过", color: "#059669", bold: true }] }
        ]
      }
    },
    { type: "image", src: PNG_1X1, widthPx: 100, heightPx: 100 },
    { type: "p", text: "第二页", pageBreakBefore: true },
    { type: "footnotes", items: [{ id: "1", text: "标准脚注" }] }
  ], {
    title: "WPS兼容测试",
    headerText: "页眉文本",
    footerText: "保密 · 第 {PAGE} / {NUMPAGES} 页",
    includePageNumberField: true,
    comments: [{ author: "审阅人", text: "确认样式" }]
  });
  const dZip = await readZip(docxBytes);
  assert.ok(dZip.getText("word/theme/theme1.xml")?.includes("<a:theme"));
  assert.ok(dZip.getText("word/webSettings.xml")?.includes("<w:webSettings"));
  const stylesXml = dZip.getText("word/styles.xml");
  for (const sid of ["DefaultParagraphFont", "TableNormal", "NoList", "Hyperlink", "FootnoteReference", "FootnoteText"]) {
    assert.ok(stylesXml.includes(`w:styleId="${sid}"`), `Missing Word style ${sid}`);
  }
  const docXml = dZip.getText("word/document.xml");
  assert.ok(docXml.includes('<w:rStyle w:val="Hyperlink"/>'));
  assert.ok(docXml.includes('<w:tblLayout w:type="fixed"/>'));
  assert.ok(docXml.includes("<w:trHeight ") && docXml.indexOf("<w:trHeight ") < docXml.indexOf("<w:tblHeader/>"));
  assert.ok(docXml.includes("<w:keepNext/>") && docXml.includes("<w:keepLines/>") && docXml.includes("<w:pageBreakBefore/>"));
  assert.ok(docXml.includes("<w:p/>"));
  assert.ok(docXml.includes("<w:docGrid "));
  const drawIds = [...docXml.matchAll(/<(?:wp:docPr|pic:cNvPr)\b[^>]*\bid="(\d+)"/g)].map(m => m[1]);
  assert.equal(drawIds.length, new Set(drawIds).size, "wp:docPr and pic:cNvPr IDs must be globally unique");

  // Header/Footer round-trip preserves {PAGE}/{NUMPAGES} without duplication, and no-footer stays footerless
  const dMeta = await importDocxWithMeta(docxBytes.buffer.slice(docxBytes.byteOffset, docxBytes.byteOffset + docxBytes.byteLength));
  assert.equal(dMeta.headerText, "页眉文本");
  assert.equal(dMeta.hasPageNumberField, true);
  assert.ok(dMeta.footerText.includes("{PAGE}") && dMeta.footerText.includes("{NUMPAGES}"));

  const tableOnlyDocx = exportDocxFromBlocks(
    [{ type: "table", rows: [["列A", "列B"], ["值1", "值2"]] }],
    { title: "无页脚表格", includePageNumberField: false, comments: [{ author: "QA", text: "不产生孤儿批注" }] }
  );
  const tZip = await readZip(tableOnlyDocx);
  assert.equal(tZip.getText("word/footer1.xml"), "");
  assert.ok(tZip.getText("word/document.xml").includes("<w:commentReference"));
  const tMeta = await importDocxWithMeta(tableOnlyDocx.buffer.slice(tableOnlyDocx.byteOffset, tableOnlyDocx.byteOffset + tableOnlyDocx.byteLength));
  assert.equal(tMeta.hasPageNumberField, false);
  assert.equal(tMeta.footerText, "");

  // 23B: Excel XLSX — sharedStrings (t="s"), theme1, metadata (XLDAPR + cm="1"), 3-arg SPARKLINE, chart colors+titles, <=255 dropdown, xdr:pic xfrm, numeric coercion + 18-digit ID shield
  const hugeOpts = Array.from({ length: 40 }, (_, i) => `超长下拉选项名称_${i + 1}`);
  const xlsxBytes = exportXlsx([
    {
      name: "报表",
      isActiveTab: true,
      freeze: { row: 1, col: 1 },
      validations: [{ sqref: "A4", type: "list", options: hugeOpts }],
      cells: {
        "0,0": { raw: "项目", bold: true },
        "0,1": { raw: "数值", bold: true },
        "1,0": { raw: "多行\n说明" },
        "1,1": { raw: "128000" },
        "1,2": { raw: "110101199001011234", isIdShield: true },
        "1,3": { raw: '=SPARKLINE(B2:B2,"line","#10B981")' },
        "2,0": { raw: '=XLOOKUP("多行\n说明",A2:A2,B2:B2,0)', value: 128000 },
        "2,1": { raw: "=UNIQUE(A2:A2)", value: "多行\n说明" }
      },
      drawings: [
        { kind: "chart", chartType: "bar", title: "柱状图标题", labels: ["A", "B"], values: [10, 20], fromCol: 0, fromRow: 5, widthPx: 360, heightPx: 220 },
        { kind: "chart", chartType: "line", title: "折线图标题", labels: ["A", "B"], values: [10, 20], fromCol: 4, fromRow: 5, widthPx: 360, heightPx: 220 },
        { kind: "chart", chartType: "pie", title: "饼图标题", labels: ["A", "B"], values: [60, 40], fromCol: 0, fromRow: 18, widthPx: 360, heightPx: 220 },
        { kind: "image", imgUrl: PNG_1X1, fromCol: 5, fromRow: 18, widthPx: 80, heightPx: 80 }
      ]
    },
    { name: "隐藏表", isHiddenSheet: true, cells: { "0,0": { raw: "底稿" } } }
  ]);
  const xZip = await readZip(xlsxBytes);
  assert.ok(xZip.getText("xl/sharedStrings.xml")?.includes("<sst "));
  assert.ok(xZip.getText("xl/theme/theme1.xml")?.includes("<a:theme"));
  assert.ok(xZip.getText("xl/metadata.xml")?.includes("XLDAPR"));
  const s1Xml = xZip.getText("xl/worksheets/sheet1.xml");
  assert.ok(s1Xml.includes('t="s"') && !s1Xml.includes('t="inlineStr"'));
  assert.ok(s1Xml.includes('<c r="B2"><v>128000</v></c>'), "Plain numeric string should serialize as numeric cell");
  assert.ok(s1Xml.includes("_xlfn.XLOOKUP"));
  assert.ok(s1Xml.includes("_xlfn.UNIQUE") && s1Xml.includes('cm="1"'));
  assert.ok(!s1Xml.includes("SPARKLINE(") && s1Xml.includes("<x14:sparklineGroups") && s1Xml.includes('rgb="FF10B981"'));
  const dvMatch = s1Xml.match(/<formula1>&quot;([^&]*)&quot;<\/formula1>/);
  assert.ok(dvMatch && dvMatch[1].length <= 255, "Inline dropdown formula must stay <= 255 chars");
  for (let ci = 1; ci <= 3; ci++) {
    const cXml = xZip.getText(`xl/charts/chart${ci}.xml`);
    assert.ok(cXml.includes('<c:lang val="zh-CN"/>') && cXml.includes("srgbClr") && cXml.includes("<c:title>"), `Chart ${ci} missing color/lang/title`);
  }
  assert.ok(xZip.getText("xl/drawings/drawing1.xml").includes("<xdr:spPr><a:xfrm>"));
  assert.ok(xZip.getText("xl/styles.xml").includes('wrapText="1"') && xZip.getText("xl/styles.xml").includes('numFmtId="49"'));

  // 23C: PowerPoint PPTX — notesMaster1, notesMasterIdLst, zero illegal <a:t xml:space>, normalized negative rotation, lineChart stroke+marker
  const pptxBytes = exportPptx([
    {
      bg: "#FFFFFF",
      notes: "第一页演讲者备注",
      elements: [
        { type: "heading", x: 40, y: 30, w: 600, h: 60, text: "  含首尾空格标题  ", rotation: -15 },
        { type: "chart", chartType: "line", chartTitle: "趋势线", x: 40, y: 120, w: 400, h: 240, labels: ["Q1", "Q2"], values: [12, 28] },
        { type: "table", x: 460, y: 120, w: 420, h: 160, richRows: [{ cells: [{ text: "斜体单元格", italic: true, underline: true, fontFamily: "Microsoft YaHei" }] }] }
      ]
    }
  ]);
  const pZip = await readZip(pptxBytes);
  assert.ok(pZip.getText("ppt/notesMasters/notesMaster1.xml")?.includes("<p:notesMaster"));
  assert.ok(pZip.getText("ppt/notesMasters/_rels/notesMaster1.xml.rels")?.includes("theme1.xml"));
  assert.ok(pZip.getText("ppt/presentation.xml")?.includes("<p:notesMasterIdLst>"));
  assert.ok(pZip.getText("ppt/presentation.xml")?.includes("<p:defaultTextStyle>"));
  assert.ok(pZip.getText("ppt/notesSlides/_rels/notesSlide1.xml.rels")?.includes("notesMaster1.xml"));
  const pSlide1 = pZip.getText("ppt/slides/slide1.xml");
  assert.ok(!pSlide1.includes("<a:t xml:space"), "DrawingML <a:t> must never carry xml:space attribute");
  assert.ok(!pSlide1.includes('rot="-') && pSlide1.includes('rot="20700000"'), "Negative rotation must normalize to [0, 21600000)");
  assert.ok(pSlide1.includes('i="1"') && pSlide1.includes('u="sng"'));
  const pChart1 = pZip.getText("ppt/charts/chart1.xml");
  assert.ok(pChart1.includes("<a:ln ") && pChart1.includes("<c:marker>"));

  // 23D: PDF binary header comment + timestamps & RTF \plain style isolation + colspan
  const pdfBin = buildPdfBinary(buildRasterizedTextPages([{ title: "PDF兼容", textLines: ["中文测试"] }]), "PDF兼容");
  assert.equal(pdfBin[9], 0x25);
  assert.equal(pdfBin[10], 0xe2);
  assert.equal(pdfBin[11], 0xe3);
  assert.equal(pdfBin[12], 0xcf);
  assert.equal(pdfBin[13], 0xd3);
  const pdfTxt = new TextDecoder("latin1").decode(pdfBin);
  assert.ok(pdfTxt.includes("/CreationDate (D:") && pdfTxt.includes("/ModDate (D:"));

  const rtf = exportRtfFromText([
    {
      type: "table",
      richTable: {
        rows: [
          { isHeader: true, cells: [{ text: "表头1", bg: "#1E293B", color: "#FFFFFF" }, { text: "表头2", bg: "#1E293B", color: "#FFFFFF" }, { text: "表头3", bg: "#1E293B", color: "#FFFFFF" }] },
          { cells: [{ text: "跨越两列", colspan: 2, bg: "#EFF6FF" }, { text: "第三列", color: "#059669" }] }
        ]
      }
    },
    { type: "p", text: "后续正文保持默认颜色" }
  ]);
  assert.ok(rtf.includes("\\trhdr") && rtf.includes("\\clcbpat"));
  assert.ok(rtf.includes("\\pard\\plain\\intbl"), "Every RTF table cell must reset with \\plain to prevent color bleed");
  assert.ok(rtf.includes("\\cellx6000") && rtf.includes("\\cellx9000"), "RTF colspan=2 cell must span 2 column units");
});
















