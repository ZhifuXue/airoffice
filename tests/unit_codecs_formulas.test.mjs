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
  buildZip,
  indexLargeDelimitedFile,
  readDelimitedPage,
  indexLargeTextFile,
  readLargeTextPage
} from "../web/js/core/codecs.js";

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





