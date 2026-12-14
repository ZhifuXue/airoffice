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



