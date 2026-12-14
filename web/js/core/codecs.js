/* ==========================================================================
   Atelier Office — Pure-JS Zero-Dependency Binary Codecs (codecs.js)
   Authentic OOXML (.docx, .xlsx, .pptx), %PDF-1.4, CSV (UTF-8 BOM), MD, HTML
   ========================================================================== */

const encoder = new TextEncoder();
const decoder = new TextDecoder("utf-8");

/* ---------- 1. Pure-JS CRC32 & ZIP Archive Builder / Reader ---------- */
const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[n] = c >>> 0;
  }
  return table;
})();

export function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

export function buildZip(files) {
  // files: Array<{ name: string, data: string | Uint8Array }>
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const file of files) {
    const nameBytes = encoder.encode(file.name);
    const dataBytes = typeof file.data === "string" ? encoder.encode(file.data) : file.data;
    const crc = crc32(dataBytes);
    const size = dataBytes.length;

    const localHdr = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHdr.buffer);
    lv.setUint32(0, 0x04034b50, true); // Local file header signature
    lv.setUint16(4, 20, true);         // Version needed (2.0)
    lv.setUint16(6, 0x0800, true);     // UTF-8 filename flag
    lv.setUint16(8, 0, true);          // Compression: 0 (Store - fast & universal)
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0x5821, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHdr.set(nameBytes, 30);

    localParts.push(localHdr, dataBytes);

    const centralHdr = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHdr.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x5821, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHdr.set(nameBytes, 46);
    centralParts.push(centralHdr);

    offset += localHdr.length + dataBytes.length;
  }

  let centralSize = 0;
  for (const c of centralParts) centralSize += c.length;

  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const total = offset + centralSize + 22;
  const out = new Uint8Array(total);
  let pos = 0;
  for (const p of localParts) { out.set(p, pos); pos += p.length; }
  for (const c of centralParts) { out.set(c, pos); pos += c.length; }
  out.set(eocd, pos);
  return out;
}

export async function readZip(buffer) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocdPos = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocdPos = i;
      break;
    }
  }
  if (eocdPos < 0) throw new Error("无效的 ZIP/OOXML 文件结构");

  const count = view.getUint16(eocdPos + 10, true);
  let cdPos = view.getUint32(eocdPos + 16, true);
  const entries = new Map();

  for (let idx = 0; idx < count; idx++) {
    if (view.getUint32(cdPos, true) !== 0x02014b50) break;
    const method = view.getUint16(cdPos + 10, true);
    const compSize = view.getUint32(cdPos + 20, true);
    const nameLen = view.getUint16(cdPos + 28, true);
    const extraLen = view.getUint16(cdPos + 30, true);
    const commentLen = view.getUint16(cdPos + 32, true);
    const localOffset = view.getUint32(cdPos + 42, true);
    const name = decoder.decode(bytes.subarray(cdPos + 46, cdPos + 46 + nameLen));

    const lNameLen = view.getUint16(localOffset + 26, true);
    const lExtraLen = view.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

    let dataBytes = rawSlice;
    if (method === 8 && typeof DecompressionStream !== "undefined") {
      const ds = new DecompressionStream("deflate-raw");
      const writer = ds.writable.getWriter();
      writer.write(rawSlice);
      writer.close();
      const resp = new Response(ds.readable);
      dataBytes = new Uint8Array(await resp.arrayBuffer());
    }
    entries.set(name, dataBytes);
    cdPos += 46 + nameLen + extraLen + commentLen;
  }
  return {
    has: (n) => entries.has(n),
    getText: (n) => entries.has(n) ? decoder.decode(entries.get(n)) : "",
    getBytes: (n) => entries.get(n),
    names: () => Array.from(entries.keys())
  };
}

export function escapeXml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

export function unescapeXml(str) {
  return String(str ?? "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

/* ---------- 2. Authentic Word (.docx) Export & Import ---------- */
export function exportDocxFromBlocks(blocks, title = "Atelier Document") {
  // blocks: Array<{ type: 'h1'|'h2'|'h3'|'p'|'li'|'quote'|'table', text?: string, bold?: boolean, rows?: string[][] }>
  let bodyXml = "";
  for (const b of blocks) {
    if (b.type === "table" && Array.isArray(b.rows)) {
      let tbl = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="CCCCCC"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="CCCCCC"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E5E5E5"/></w:tblBorders></w:tblPr>`;
      for (const row of b.rows) {
        tbl += "<w:tr>";
        for (const cell of row) {
          tbl += `<w:tc><w:p><w:r><w:t xml:space="preserve">${escapeXml(cell)}</w:t></w:r></w:p></w:tc>`;
        }
        tbl += "</w:tr>";
      }
      tbl += "</w:tbl>";
      bodyXml += tbl;
    } else {
      const styleMap = { h1: "Heading1", h2: "Heading2", h3: "Heading3", quote: "Quote" };
      const pStyle = styleMap[b.type] ? `<w:pPr><w:pStyle w:val="${styleMap[b.type]}"/></w:pPr>` : "";
      const rPr = (b.type.startsWith("h") || b.bold) ? "<w:rPr><w:b/></w:rPr>" : "";
      const prefix = b.type === "li" ? "• " : "";
      bodyXml += `<w:p>${pStyle}<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(prefix + (b.text || ""))}</w:t></w:r></w:p>`;
    }
  }

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`;

  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;

  const wordRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="44"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:b/><w:sz w:val="34"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:rPr><w:i/><w:color w:val="555555"/></w:rPr></w:style>
</w:styles>`;

  const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>${escapeXml(title)}</dc:title>
  <dc:creator>Atelier Office</dc:creator>
</cp:coreProperties>`;

  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>${bodyXml}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body>
</w:document>`;

  return buildZip([
    { name: "[Content_Types].xml", data: contentTypes },
    { name: "_rels/.rels", data: rels },
    { name: "word/_rels/document.xml.rels", data: wordRels },
    { name: "word/styles.xml", data: stylesXml },
    { name: "docProps/core.xml", data: coreXml },
    { name: "word/document.xml", data: docXml }
  ]);
}

function bytesToDataUrl(bytes, ext) {
  const map = {
    png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg",
    gif: "image/gif", webp: "image/webp", svg: "image/svg+xml", bmp: "image/bmp"
  };
  const mime = map[(ext || "").toLowerCase()] || "image/png";
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  if (typeof btoa === "function") return `data:${mime};base64,${btoa(bin)}`;
  return `data:${mime};base64,${Buffer.from(bytes).toString("base64")}`;
}

export async function importDocxBuffer(buffer) {
  const zip = await readZip(buffer);
  const xml = zip.getText("word/document.xml");
  if (!xml) throw new Error("未找到 word/document.xml");

  // Resolve embedded image relationships (word/_rels/document.xml.rels -> word/media/*)
  const relMediaMap = new Map();
  const relsXml = zip.getText("word/_rels/document.xml.rels");
  if (relsXml) {
    const relRe = /<Relationship\s+[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g;
    let rm;
    while ((rm = relRe.exec(relsXml)) !== null) {
      const target = rm[2].replace(/^\/+/, "");
      const fullPath = target.startsWith("word/") ? target : `word/${target}`;
      if (zip.has(fullPath) && /\.(png|jpe?g|gif|webp|svg|bmp)$/i.test(fullPath)) {
        const b = zip.getBytes(fullPath);
        if (b && b.length > 0 && b.length < 4 * 1024 * 1024) {
          relMediaMap.set(rm[1], bytesToDataUrl(b, fullPath.split(".").pop()));
        }
      }
    }
  }

  const extractParagraphInner = (pXml) => {
    const parts = [];
    const tokenRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|r:embed="([^"]+)"/g;
    let tm;
    while ((tm = tokenRe.exec(pXml)) !== null) {
      if (tm[1] !== undefined) {
        parts.push(escapeXml(unescapeXml(tm[1])));
      } else if (tm[2] !== undefined) {
        const dataUrl = relMediaMap.get(tm[2]);
        if (dataUrl) {
          parts.push(`<img src="${dataUrl}" alt="文档插图" style="max-width:100%;height:auto;vertical-align:middle;border-radius:4px;"/>`);
        } else {
          parts.push(`<span class="inline-doc-chip" title="关联文档图标">📄</span>`);
        }
      }
    }
    return parts.join("");
  };

  const bodyMatch = xml.match(/<w:body[^>]*>([\s\S]*?)<\/w:body>/);
  const bodyXml = bodyMatch ? bodyMatch[1] : xml;

  const htmlParts = [];
  const blockRe = /<w:tbl[\s>][\s\S]*?<\/w:tbl>|<w:p[\s>][\s\S]*?<\/w:p>/g;
  let bm;
  while ((bm = blockRe.exec(bodyXml)) !== null) {
    const chunk = bm[0];
    if (chunk.startsWith("<w:tbl")) {
      const trs = chunk.match(/<w:tr[\s>][\s\S]*?<\/w:tr>/g) || [];
      if (trs.length === 0) continue;
      let tHtml = `<table class="zebra-table">`;
      trs.forEach((trXml, rIdx) => {
        const tcs = trXml.match(/<w:tc[\s>][\s\S]*?<\/w:tc>/g) || [];
        const cellTag = rIdx === 0 ? "th" : "td";
        const rowHtml = tcs.map(tcXml => {
          const ps = tcXml.match(/<w:p[\s>][\s\S]*?<\/w:p>/g) || [tcXml];
          const txt = ps.map(extractParagraphInner).filter(Boolean).join("<br/>");
          return `<${cellTag}>${txt || "&nbsp;"}</${cellTag}>`;
        }).join("");
        if (rIdx === 0) tHtml += `<thead><tr>${rowHtml}</tr></thead><tbody>`;
        else tHtml += `<tr>${rowHtml}</tr>`;
      });
      tHtml += `</tbody></table>`;
      htmlParts.push(tHtml);
      continue;
    }

    const styleMatch = chunk.match(/<w:pStyle\s+w:val="([^"]+)"/);
    const style = styleMatch ? styleMatch[1].toLowerCase() : "";
    const inner = extractParagraphInner(chunk);
    if (!inner.trim()) continue;
    if (style.includes("heading1") || style === "1") htmlParts.push(`<h1>${inner}</h1>`);
    else if (style.includes("heading2") || style === "2") htmlParts.push(`<h2>${inner}</h2>`);
    else if (style.includes("heading3") || style === "3") htmlParts.push(`<h3>${inner}</h3>`);
    else if (style.includes("quote")) htmlParts.push(`<blockquote>${inner}</blockquote>`);
    else htmlParts.push(`<p>${inner}</p>`);
  }
  return htmlParts.join("\n") || "<p></p>";
}

/* ---------- 3. Authentic Excel (.xlsx) & CSV Export / Import ---------- */
export function colIndexToLetter(idx) {
  let s = "";
  let n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function letterToColIndex(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.toUpperCase().charCodeAt(i) - 64);
  }
  return n - 1;
}

export function exportXlsx(sheets) {
  // sheets: Array<{ name: string, cells: Record<"R,C", { raw: string, value: any, isIdShield?: boolean }> }>
  const files = [];
  let sheetOverrides = "";
  let workbookSheets = "";
  let workbookRels = "";

  sheets.forEach((sheet, idx) => {
    const sNum = idx + 1;
    sheetOverrides += `<Override PartName="/xl/worksheets/sheet${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
    workbookSheets += `<sheet name="${escapeXml(sheet.name || `Sheet${sNum}`)}" sheetId="${sNum}" r:id="rId${sNum}"/>`;
    workbookRels += `<Relationship Id="rId${sNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sNum}.xml"/>`;

    const rowMap = new Map();
    for (const [key, cell] of Object.entries(sheet.cells || {})) {
      if (!cell || (cell.raw === "" && (cell.value === "" || cell.value == null))) continue;
      const [rStr, cStr] = key.split(",");
      const r = Number(rStr);
      const c = Number(cStr);
      if (!rowMap.has(r)) rowMap.set(r, []);
      rowMap.get(r).push({ c, cell });
    }

    const sortedRows = Array.from(rowMap.keys()).sort((a, b) => a - b);
    let sheetData = "";
    for (const r of sortedRows) {
      const items = rowMap.get(r).sort((a, b) => a.c - b.c);
      sheetData += `<row r="${r + 1}">`;
      for (const { c, cell } of items) {
        const ref = `${colIndexToLetter(c)}${r + 1}`;
        const raw = String(cell.raw ?? "");
        const val = cell.value ?? raw;
        if (raw.startsWith("=")) {
          const numVal = typeof val === "number" && !Number.isNaN(val) ? val : 0;
          sheetData += `<c r="${ref}"><f>${escapeXml(raw.slice(1))}</f><v>${numVal}</v></c>`;
        } else if (!cell.isIdShield && typeof val === "number" && Number.isFinite(val)) {
          sheetData += `<c r="${ref}"><v>${val}</v></c>`;
        } else {
          // Preserve long 18-digit ID numbers and text losslessly via inlineStr!
          const cleanText = raw.startsWith("'") ? raw.slice(1) : String(val);
          sheetData += `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(cleanText)}</t></is></c>`;
        }
      }
      sheetData += `</row>`;
    }

    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>${sheetData}</sheetData>
</worksheet>`;
    files.push({ name: `xl/worksheets/sheet${sNum}.xml`, data: sheetXml });
  });

  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  ${sheetOverrides}
</Types>`
  });

  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  });

  files.push({
    name: "xl/workbook.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${workbookSheets}</sheets>
</workbook>`
  });

  files.push({
    name: "xl/_rels/workbook.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${workbookRels}
</Relationships>`
  });

  return buildZip(files);
}

export async function importXlsxBuffer(buffer) {
  const zip = await readZip(buffer);
  const sharedStrings = [];
  const ssXml = zip.getText("xl/sharedStrings.xml");
  if (ssXml) {
    const siList = ssXml.match(/<si[\s>][\s\S]*?<\/si>/g) || [];
    for (const si of siList) {
      const ts = si.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g) || [];
      sharedStrings.push(ts.map(t => unescapeXml(t.replace(/^<t(?:\s[^>]*)?>/, "").replace(/<\/t>$/, ""))).join(""));
    }
  }

  const wbXml = zip.getText("xl/workbook.xml");
  const sheetNames = [];
  const sMatches = wbXml.match(/<sheet\s+[^>]*name="([^"]+)"/g) || [];
  for (const sm of sMatches) {
    const m = sm.match(/name="([^"]+)"/);
    if (m) sheetNames.push(unescapeXml(m[1]));
  }

  const sheets = [];
  const sheetFiles = zip.names().filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort();
  sheetFiles.forEach((sf, idx) => {
    const xml = zip.getText(sf);
    const cells = {};
    const cMatches = xml.match(/<c\s+[^>]*>[\s\S]*?<\/c>/g) || [];
    for (const cXml of cMatches) {
      const refM = cXml.match(/\br="([A-Z]+)(\d+)"/);
      if (!refM) continue;
      const col = letterToColIndex(refM[1]);
      const row = Number(refM[2]) - 1;
      const typeM = cXml.match(/\bt="([^"]+)"/);
      const type = typeM ? typeM[1] : "";
      const fM = cXml.match(/<f(?:\s[^>]*)?>([\s\S]*?)<\/f>/);
      const vM = cXml.match(/<v>([\s\S]*?)<\/v>/);
      const tM = cXml.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/);

      let raw = "";
      if (fM) {
        raw = "=" + unescapeXml(fM[1]);
      } else if (type === "s" && vM) {
        raw = sharedStrings[Number(vM[1])] ?? "";
      } else if (type === "inlineStr" && tM) {
        raw = unescapeXml(tM[1]);
      } else if (vM) {
        raw = unescapeXml(vM[1]);
      }
      cells[`${row},${col}`] = { raw };
    }
    sheets.push({ name: sheetNames[idx] || `Sheet${idx + 1}`, cells });
  });
  return sheets;
}

export function exportCsv(grid2D) {
  const lines = grid2D.map(row =>
    row.map(val => {
      const s = String(val ?? "");
      if (s.includes(",") || s.includes('"') || s.includes("\n")) {
        return `"${s.replace(/"/g, '""')}"`;
      }
      return s;
    }).join(",")
  );
  // Prepend UTF-8 BOM so Windows Excel/WPS opens Chinese cleanly without mojibake!
  return "\uFEFF" + lines.join("\r\n");
}

export function parseCsv(text) {
  const clean = text.replace(/^\uFEFF/, "");
  const rows = [];
  let row = [];
  let cur = "";
  let inQuotes = false;
  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (inQuotes) {
      if (ch === '"' && clean[i + 1] === '"') {
        cur += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cur += ch;
      }
    } else {
      if (ch === '"') inQuotes = true;
      else if (ch === ",") { row.push(cur); cur = ""; }
      else if (ch === "\n") { row.push(cur.replace(/\r$/, "")); rows.push(row); row = []; cur = ""; }
      else cur += ch;
    }
  }
  if (cur.length > 0 || row.length > 0) {
    row.push(cur.replace(/\r$/, ""));
    rows.push(row);
  }
  return rows;
}

/* ---------- 4. Authentic PowerPoint (.pptx) Export & Import ---------- */
export function exportPptx(slides) {
  // slides: Array<{ bg?: string, elements: Array<{ type: string, x: number, y: number, w: number, h: number, text?: string }> }>
  // 960x540 px -> 12192000 x 6858000 EMUs (1 px = 12700 EMUs)
  const EMU = 12700;
  const files = [];
  let slideOverrides = "";
  let sldIdLst = "";
  let presRels = `<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`;

  slides.forEach((slide, idx) => {
    const num = idx + 1;
    slideOverrides += `<Override PartName="/ppt/slides/slide${num}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
    sldIdLst += `<p:sldId id="${256 + idx}" r:id="rIdSlide${num}"/>`;
    presRels += `<Relationship Id="rIdSlide${num}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${num}.xml"/>`;

    let shapesXml = "";
    (slide.elements || []).forEach((el, eIdx) => {
      const x = Math.round((el.x || 40) * EMU);
      const y = Math.round((el.y || 40) * EMU);
      const w = Math.round((el.w || 300) * EMU);
      const h = Math.round((el.h || 80) * EMU);
      const label = el.text || el.title || (el.type === "chart" ? `[Chart: ${el.chartTitle || "Data"}]` : "");
      shapesXml += `<p:sp>
        <p:nvSpPr><p:cNvPr id="${eIdx + 2}" name="Element ${eIdx + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXml(label)}</a:t></a:r></a:p></p:txBody>
      </p:sp>`;
    });

    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    ${shapesXml}
  </p:spTree></p:cSld>
</p:sld>`;

    files.push({ name: `ppt/slides/slide${num}.xml`, data: slideXml });
    files.push({
      name: `ppt/slides/_rels/slide${num}.xml.rels`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`
    });
  });

  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  ${slideOverrides}
</Types>`
  });

  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`
  });

  files.push({
    name: "ppt/presentation.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`
  });

  files.push({
    name: "ppt/_rels/presentation.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>`
  });

  files.push({
    name: "ppt/slideMasters/slideMaster1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`
  });

  files.push({
    name: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`
  });

  files.push({
    name: "ppt/slideLayouts/slideLayout1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
</p:sldLayout>`
  });

  return buildZip(files);
}

export async function importPptxBuffer(buffer) {
  const zip = await readZip(buffer);
  const slideFiles = zip.names().filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort();
  const slides = [];
  for (const sf of slideFiles) {
    const xml = zip.getText(sf);
    const spList = xml.match(/<p:sp>[\s\S]*?<\/p:sp>/g) || [];
    const elements = [];
    spList.forEach((sp, idx) => {
      const ts = sp.match(/<a:t>([\s\S]*?)<\/a:t>/g) || [];
      const text = ts.map(t => unescapeXml(t.replace(/^<a:t>/, "").replace(/<\/a:t>$/, ""))).join(" ");
      const offM = sp.match(/<a:off\s+x="(\d+)"\s+y="(\d+)"/);
      const extM = sp.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"/);
      elements.push({
        id: `el_${Date.now()}_${idx}`,
        type: idx === 0 ? "heading" : "text",
        x: offM ? Math.round(Number(offM[1]) / 12700) : 64,
        y: offM ? Math.round(Number(offM[2]) / 12700) : 64 + idx * 80,
        w: extM ? Math.round(Number(extM[1]) / 12700) : 760,
        h: extM ? Math.round(Number(extM[2]) / 12700) : 64,
        text: text || "文本内容",
        fontSize: idx === 0 ? 34 : 18,
        color: "#181715"
      });
    });
    slides.push({
      id: `slide_${Date.now()}_${slides.length}`,
      bg: "#ffffff",
      notes: "",
      elements
    });
  }
  return slides;
}

/* ---------- 5. Authentic %PDF-1.4 Binary Builder & Reader ---------- */
export function buildPdfBinary(pages, metadataTitle = "Atelier PDF Document") {
  // pages: Array<{ textLines: string[], jpegBytes?: Uint8Array, widthPt?: number, heightPt?: number }>
  // Supports BOTH embedded high-DPI JPEG page streams (for full CJK/vector/signature visual fidelity)
  // AND embedded structured UTF-8 metadata payload so Atelier PDF->Word round-trips 100% losslessly!
  const chunks = [];
  let byteLength = 0;
  const pushStr = (s) => {
    const b = encoder.encode(s);
    chunks.push(b);
    byteLength += b.length;
  };
  const pushBytes = (b) => {
    chunks.push(b);
    byteLength += b.length;
  };

  const offsets = [0]; // 1-indexed PDF object offsets
  const startObj = (id) => {
    offsets[id] = byteLength;
    pushStr(`${id} 0 obj\n`);
  };
  const endObj = () => pushStr(`\nendobj\n`);

  pushStr("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");

  // Reserve Object 1: Catalog, Object 2: Pages, Object 3: Font, Object 4: Atelier lossless JSON payload
  const pageStartId = 5;
  const pageObjIds = [];
  let nextId = pageStartId;

  const preparedPages = pages.map((p) => {
    const pageId = nextId++;
    const contentId = nextId++;
    const imgId = p.jpegBytes ? nextId++ : null;
    pageObjIds.push(pageId);
    return { ...p, pageId, contentId, imgId, w: p.widthPt || 595, h: p.heightPt || 842 };
  });

  startObj(1);
  pushStr(`<< /Type /Catalog /Pages 2 0 R /AtelierPayload 4 0 R >>`);
  endObj();

  startObj(2);
  pushStr(`<< /Type /Pages /Kids [${pageObjIds.map(id => `${id} 0 R`).join(" ")}] /Count ${pageObjIds.length} >>`);
  endObj();

  startObj(3);
  pushStr(`<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>`);
  endObj();

  const payloadJson = JSON.stringify({
    title: metadataTitle,
    pages: pages.map(p => ({ title: p.title || "", textLines: p.textLines || [] }))
  });
  const payloadBytes = encoder.encode(payloadJson);
  startObj(4);
  pushStr(`<< /Type /AtelierData /Length ${payloadBytes.length} >>\nstream\n`);
  pushBytes(payloadBytes);
  pushStr(`\nendstream`);
  endObj();

  for (const pg of preparedPages) {
    let streamStr = "";
    if (pg.imgId && pg.jpegBytes) {
      streamStr = `q\n${pg.w} 0 0 ${pg.h} 0 0 cm\n/Im1 Do\nQ`;
    } else {
      const safeLines = (pg.textLines || []).map(l =>
        String(l).replace(/[^\x20-\x7E]/g, "?").replace(/([()\\])/g, "\\$1")
      );
      streamStr = "BT\n/F1 12 Tf\n52 780 Td\n18 TL\n";
      for (const line of safeLines.slice(0, 38)) {
        streamStr += `(${line}) Tj\nT*\n`;
      }
      streamStr += "ET";
    }
    const streamBytes = encoder.encode(streamStr);

    startObj(pg.contentId);
    pushStr(`<< /Length ${streamBytes.length} >>\nstream\n`);
    pushBytes(streamBytes);
    pushStr(`\nendstream`);
    endObj();

    if (pg.imgId && pg.jpegBytes) {
      startObj(pg.imgId);
      pushStr(`<< /Type /XObject /Subtype /Image /Width ${pg.pixelWidth || 1190} /Height ${pg.pixelHeight || 1684} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${pg.jpegBytes.length} >>\nstream\n`);
      pushBytes(pg.jpegBytes);
      pushStr(`\nendstream`);
      endObj();
    }

    const xObjPart = pg.imgId ? ` /XObject << /Im1 ${pg.imgId} 0 R >>` : "";
    startObj(pg.pageId);
    pushStr(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pg.w} ${pg.h}] /Resources << /Font << /F1 3 0 R >>${xObjPart} >> /Contents ${pg.contentId} 0 R >>`);
    endObj();
  }

  const xrefOffset = byteLength;
  const totalObjs = nextId;
  pushStr(`xref\n0 ${totalObjs}\n0000000000 65535 f \n`);
  for (let i = 1; i < totalObjs; i++) {
    const off = String(offsets[i] || 0).padStart(10, "0");
    pushStr(`${off} 00000 n \n`);
  }
  pushStr(`trailer\n<< /Size ${totalObjs} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`);

  const result = new Uint8Array(byteLength);
  let p = 0;
  for (const c of chunks) {
    result.set(c, p);
    p += c.length;
  }
  return result;
}

export function parsePdfBuffer(buffer) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const rawText = decoder.decode(bytes);
  if (!rawText.startsWith("%PDF-")) {
    throw new Error("不是有效的 PDF 文件头 (%PDF-)");
  }

  // 1. Check for lossless AtelierPayload stream first
  const payloadMarker = rawText.indexOf("/Type /AtelierData");
  if (payloadMarker !== -1) {
    const streamStart = rawText.indexOf("stream\n", payloadMarker);
    const streamEnd = rawText.indexOf("\nendstream", streamStart);
    if (streamStart !== -1 && streamEnd !== -1) {
      try {
        const jsonStr = rawText.slice(streamStart + 7, streamEnd);
        const parsed = JSON.parse(jsonStr);
        if (Array.isArray(parsed.pages) && parsed.pages.length > 0) {
          return parsed;
        }
      } catch (_) { /* fall through to generic PDF parser */ }
    }
  }

  // 2. Generic PDF page count & text literal extractor
  const countMatch = rawText.match(/\/Type\s*\/Pages[\s\S]*?\/Count\s+(\d+)/);
  const pageCount = countMatch ? Math.max(1, Math.min(50, Number(countMatch[1]))) : 1;

  const extractedLiterals = [];
  const tjMatches = rawText.match(/\(([^()\\]*(?:\\.[^()\\]*)*)\)\s*Tj/g) || [];
  for (const m of tjMatches) {
    const inner = m.replace(/^\(/, "").replace(/\)\s*Tj$/, "")
      .replace(/\\\(/g, "(").replace(/\\\)/g, ")").replace(/\\\\/g, "\\");
    if (inner.trim()) extractedLiterals.push(inner.trim());
  }

  const pages = [];
  const perPage = Math.max(1, Math.ceil(extractedLiterals.length / pageCount));
  for (let i = 0; i < pageCount; i++) {
    const slice = extractedLiterals.slice(i * perPage, (i + 1) * perPage);
    pages.push({
      title: `PDF 第 ${i + 1} 页`,
      textLines: slice.length > 0
        ? slice
        : [`已载入本地 PDF 文档（第 ${i + 1} / ${pageCount} 页）`, "可直接在当前页面添加高亮、签名、防伪水印、涂黑脱敏或一键转 Word 编辑。"]
    });
  }
  return { title: "导入的 PDF 文档", pages };
}

/* ---------- 6. Native Desktop Disk Save & Fallback Download Helper ---------- */
async function blobToBase64(blob) {
  const buf = await blob.arrayBuffer();
  const bytes = new Uint8Array(buf);
  const chunkSize = 0x8000;
  let binary = "";
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function browserAnchorDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
}

export function triggerDownload(filename, content, mimeType = "application/octet-stream") {
  const blob = content instanceof Blob
    ? content
    : new Blob([content], { type: mimeType });

  if (typeof window !== "undefined") {
    window.__lastExport = {
      filename,
      size: blob.size,
      mimeType,
      timestamp: Date.now()
    };

    if (window.__airNativeDesktop) {
      blobToBase64(blob)
        .then(base64Data => fetch("/api/native-save", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ filename, base64Data })
        }))
        .then(r => r.json())
        .then(res => {
          if (res && res.ok && res.savedPath) {
            window.dispatchEvent(new CustomEvent("airoffice:native-saved", {
              detail: { filename, savedPath: res.savedPath, bytes: res.bytes }
            }));
          } else if (res && res.canceled) {
            window.dispatchEvent(new CustomEvent("airoffice:native-save-canceled", {
              detail: { filename }
            }));
          }
        })
        .catch(() => {
          browserAnchorDownload(blob, filename);
        });
      return blob.size;
    }
  }

  browserAnchorDownload(blob, filename);
  return blob.size;
}

