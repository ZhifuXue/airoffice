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

function readUint64LE(view, offset) {
  const lo = view.getUint32(offset, true);
  const hi = view.getUint32(offset + 4, true);
  return hi * 4294967296 + lo;
}

function parseZipExtra64(view, extraStart, extraLen, compSize, uncompSize, localOffset) {
  let pos = extraStart;
  const end = extraStart + extraLen;
  while (pos + 4 <= end) {
    const headerId = view.getUint16(pos, true);
    const dataSize = view.getUint16(pos + 2, true);
    let p = pos + 4;
    if (headerId === 0x0001) {
      if (uncompSize === 0xffffffff && p + 8 <= pos + 4 + dataSize) {
        uncompSize = readUint64LE(view, p);
        p += 8;
      }
      if (compSize === 0xffffffff && p + 8 <= pos + 4 + dataSize) {
        compSize = readUint64LE(view, p);
        p += 8;
      }
      if (localOffset === 0xffffffff && p + 8 <= pos + 4 + dataSize) {
        localOffset = readUint64LE(view, p);
        p += 8;
      }
      break;
    }
    pos += 4 + dataSize;
  }
  return { compSize, uncompSize, localOffset };
}

function createSliceReadableStream(bytes, chunkSize = 262144) {
  let offset = 0;
  return new ReadableStream({
    pull(controller) {
      if (offset >= bytes.length) {
        controller.close();
        return;
      }
      const end = Math.min(bytes.length, offset + chunkSize);
      controller.enqueue(bytes.subarray(offset, end));
      offset = end;
    }
  });
}

async function decompressBytes(rawSlice, method) {
  if (method === 0) return rawSlice;
  if (method === 8 && typeof DecompressionStream !== "undefined") {
    const stream = createSliceReadableStream(rawSlice).pipeThrough(new DecompressionStream("deflate-raw"));
    const resp = new Response(stream);
    return new Uint8Array(await resp.arrayBuffer());
  }
  return rawSlice;
}

export async function readZip(buffer, options = {}) {
  const lazy = !!options.lazy;
  const isBlob = typeof Blob !== "undefined" && buffer instanceof Blob;

  if (isBlob) {
    return readZipFromBlob(buffer, { lazy: options.lazy !== false });
  }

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

  let count = view.getUint16(eocdPos + 10, true);
  let cdPos = view.getUint32(eocdPos + 16, true);

  // Full ZIP64 End of Central Directory support (for >4GB or >65535-entry archives)
  if ((count === 0xffff || cdPos === 0xffffffff) && eocdPos >= 20) {
    const locPos = eocdPos - 20;
    if (view.getUint32(locPos, true) === 0x07064b50) {
      const z64Pos = readUint64LE(view, locPos + 8);
      if (z64Pos >= 0 && z64Pos + 56 <= bytes.length && view.getUint32(z64Pos, true) === 0x06064b50) {
        count = readUint64LE(view, z64Pos + 32);
        cdPos = readUint64LE(view, z64Pos + 48);
      }
    }
  }

  const metaMap = new Map();
  const entries = new Map();

  for (let idx = 0; idx < count; idx++) {
    if (cdPos + 46 > bytes.length || view.getUint32(cdPos, true) !== 0x02014b50) break;
    const method = view.getUint16(cdPos + 10, true);
    let compSize = view.getUint32(cdPos + 20, true);
    let uncompSize = view.getUint32(cdPos + 24, true);
    const nameLen = view.getUint16(cdPos + 28, true);
    const extraLen = view.getUint16(cdPos + 30, true);
    const commentLen = view.getUint16(cdPos + 32, true);
    let localOffset = view.getUint32(cdPos + 42, true);
    const name = decoder.decode(bytes.subarray(cdPos + 46, cdPos + 46 + nameLen));

    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOffset === 0xffffffff) {
      const ext64 = parseZipExtra64(view, cdPos + 46 + nameLen, extraLen, compSize, uncompSize, localOffset);
      compSize = ext64.compSize;
      uncompSize = ext64.uncompSize;
      localOffset = ext64.localOffset;
    }

    const lNameLen = view.getUint16(localOffset + 26, true);
    const lExtraLen = view.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    metaMap.set(name, { method, compSize, uncompSize, dataStart });

    if (!lazy) {
      const rawSlice = bytes.subarray(dataStart, dataStart + compSize);
      const dataBytes = await decompressBytes(rawSlice, method);
      entries.set(name, dataBytes);
    }
    cdPos += 46 + nameLen + extraLen + commentLen;
  }

  const getBytesAsync = async (n) => {
    if (entries.has(n)) return entries.get(n);
    const m = metaMap.get(n);
    if (!m) return undefined;
    const rawSlice = bytes.subarray(m.dataStart, m.dataStart + m.compSize);
    const out = await decompressBytes(rawSlice, m.method);
    if (out.length < 8 * 1024 * 1024) entries.set(n, out);
    return out;
  };

  const getStream = (n) => {
    const m = metaMap.get(n);
    if (!m) return null;
    const rawSlice = bytes.subarray(m.dataStart, m.dataStart + m.compSize);
    const baseStream = createSliceReadableStream(rawSlice);
    if (m.method === 8 && typeof DecompressionStream !== "undefined") {
      return baseStream.pipeThrough(new DecompressionStream("deflate-raw"));
    }
    return baseStream;
  };

  return {
    has: (n) => metaMap.has(n),
    getText: (n) => entries.has(n) ? decoder.decode(entries.get(n)) : "",
    getBytes: (n) => entries.get(n),
    getTextAsync: async (n) => {
      const b = await getBytesAsync(n);
      return b ? decoder.decode(b) : "";
    },
    getBytesAsync,
    getStream,
    getEntryMeta: (n) => metaMap.get(n),
    names: () => Array.from(metaMap.keys())
  };
}

export async function readZipFromBlob(blob, options = {}) {
  const lazy = options.lazy !== false;
  const totalSize = blob.size;
  const tailLen = Math.min(totalSize, 65557);
  const tailOffset = totalSize - tailLen;
  const tailBuf = await blob.slice(tailOffset, totalSize).arrayBuffer();
  const tailBytes = new Uint8Array(tailBuf);
  const tailView = new DataView(tailBuf);

  let eocdLocal = -1;
  for (let i = tailBytes.length - 22; i >= 0; i--) {
    if (tailView.getUint32(i, true) === 0x06054b50) {
      eocdLocal = i;
      break;
    }
  }
  if (eocdLocal < 0) throw new Error("无效的 ZIP/OOXML 文件结构");

  let count = tailView.getUint16(eocdLocal + 10, true);
  let cdSize = tailView.getUint32(eocdLocal + 12, true);
  let cdPos = tailView.getUint32(eocdLocal + 16, true);

  if ((count === 0xffff || cdPos === 0xffffffff || cdSize === 0xffffffff) && eocdLocal >= 20) {
    const locLocal = eocdLocal - 20;
    if (tailView.getUint32(locLocal, true) === 0x07064b50) {
      const z64Abs = readUint64LE(tailView, locLocal + 8);
      if (z64Abs >= 0 && z64Abs + 56 <= totalSize) {
        const z64Buf = await blob.slice(z64Abs, z64Abs + 56).arrayBuffer();
        const z64View = new DataView(z64Buf);
        if (z64View.getUint32(0, true) === 0x06064b50) {
          count = readUint64LE(z64View, 32);
          cdSize = readUint64LE(z64View, 40);
          cdPos = readUint64LE(z64View, 48);
        }
      }
    }
  }

  const cdBuf = await blob.slice(cdPos, Math.min(totalSize, cdPos + cdSize)).arrayBuffer();
  const cdBytes = new Uint8Array(cdBuf);
  const cdView = new DataView(cdBuf);

  const metaMap = new Map();
  let p = 0;
  for (let idx = 0; idx < count; idx++) {
    if (p + 46 > cdBytes.length || cdView.getUint32(p, true) !== 0x02014b50) break;
    const method = cdView.getUint16(p + 10, true);
    let compSize = cdView.getUint32(p + 20, true);
    let uncompSize = cdView.getUint32(p + 24, true);
    const nameLen = cdView.getUint16(p + 28, true);
    const extraLen = cdView.getUint16(p + 30, true);
    const commentLen = cdView.getUint16(p + 32, true);
    let localOffset = cdView.getUint32(p + 42, true);
    const name = decoder.decode(cdBytes.subarray(p + 46, p + 46 + nameLen));

    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOffset === 0xffffffff) {
      const ext64 = parseZipExtra64(cdView, p + 46 + nameLen, extraLen, compSize, uncompSize, localOffset);
      compSize = ext64.compSize;
      uncompSize = ext64.uncompSize;
      localOffset = ext64.localOffset;
    }

    metaMap.set(name, { method, compSize, uncompSize, localOffset, dataStart: -1 });
    p += 46 + nameLen + extraLen + commentLen;
  }

  const resolveDataStart = async (m) => {
    if (m.dataStart >= 0) return m.dataStart;
    const lhdrBuf = await blob.slice(m.localOffset, m.localOffset + 30).arrayBuffer();
    const lv = new DataView(lhdrBuf);
    const lNameLen = lv.getUint16(26, true);
    const lExtraLen = lv.getUint16(28, true);
    m.dataStart = m.localOffset + 30 + lNameLen + lExtraLen;
    return m.dataStart;
  };

  const getStreamAsync = async (n) => {
    const m = metaMap.get(n);
    if (!m) return null;
    const ds = await resolveDataStart(m);
    const sliceBlob = blob.slice(ds, ds + m.compSize);
    const baseStream = typeof sliceBlob.stream === "function"
      ? sliceBlob.stream()
      : createSliceReadableStream(new Uint8Array(await sliceBlob.arrayBuffer()));
    if (m.method === 8 && typeof DecompressionStream !== "undefined") {
      return baseStream.pipeThrough(new DecompressionStream("deflate-raw"));
    }
    return baseStream;
  };

  const getBytesAsync = async (n) => {
    const stream = await getStreamAsync(n);
    if (!stream) return undefined;
    const resp = new Response(stream);
    return new Uint8Array(await resp.arrayBuffer());
  };

  const entries = new Map();
  if (!lazy) {
    for (const name of metaMap.keys()) {
      entries.set(name, await getBytesAsync(name));
    }
  }

  return {
    has: (n) => metaMap.has(n),
    getText: (n) => entries.has(n) ? decoder.decode(entries.get(n)) : "",
    getBytes: (n) => entries.get(n),
    getTextAsync: async (n) => {
      const b = await getBytesAsync(n);
      return b ? decoder.decode(b) : "";
    },
    getBytesAsync,
    getStreamAsync,
    getStream: (n) => null,
    getEntryMeta: (n) => metaMap.get(n),
    names: () => Array.from(metaMap.keys())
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
  const s = String(str ?? "");
  if (!s.includes("&")) return s;
  return s
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      const cp = parseInt(hex, 16);
      return cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      const cp = parseInt(dec, 10);
      return cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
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
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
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

/* --- Tag-Depth-Aware Linear-Time OOXML Scanner (handles nested tables, SDTs, tracked changes) --- */
function findXmlTagEnd(xml, startIdx) {
  let quote = "";
  for (let i = startIdx + 1; i < xml.length; i++) {
    const ch = xml[i];
    if (quote) {
      if (ch === quote) quote = "";
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ">") {
      let prev = i - 1;
      while (prev > startIdx && /\s/.test(xml[prev])) prev--;
      return { endIdx: i, selfClosing: xml[prev] === "/" };
    }
  }
  return { endIdx: xml.length - 1, selfClosing: true };
}

function findMatchingXmlClose(xml, tagName, searchStart) {
  let depth = 1;
  let pos = searchStart;
  const openPrefix = `<${tagName}`;
  const closePrefix = `</${tagName}`;
  const len = xml.length;

  while (pos < len) {
    const lt = xml.indexOf("<", pos);
    if (lt === -1) return { innerEnd: len, outerEnd: len };

    if (xml.startsWith("<!--", lt)) {
      const cEnd = xml.indexOf("-->", lt + 4);
      pos = cEnd === -1 ? len : cEnd + 3;
      continue;
    }
    if (xml.startsWith("<![CDATA[", lt)) {
      const cdEnd = xml.indexOf("]]>", lt + 9);
      pos = cdEnd === -1 ? len : cdEnd + 3;
      continue;
    }

    if (xml.startsWith(closePrefix, lt)) {
      const after = xml[lt + closePrefix.length];
      if (after === ">" || after === " " || after === "\t" || after === "\r" || after === "\n") {
        const gt = xml.indexOf(">", lt + closePrefix.length);
        depth--;
        if (depth === 0) {
          return { innerEnd: lt, outerEnd: gt === -1 ? len : gt + 1 };
        }
        pos = gt === -1 ? len : gt + 1;
        continue;
      }
    } else if (xml.startsWith(openPrefix, lt)) {
      const after = xml[lt + openPrefix.length];
      if (after === ">" || after === "/" || after === " " || after === "\t" || after === "\r" || after === "\n") {
        const { endIdx, selfClosing } = findXmlTagEnd(xml, lt);
        if (!selfClosing) depth++;
        pos = endIdx + 1;
        continue;
      }
    }
    pos = lt + 1;
  }
  return { innerEnd: len, outerEnd: len };
}

const DOCX_UNWRAP_TAGS = new Set([
  "w:sdt", "w:sdtContent", "w:ins", "w:smartTag", "w:customXml",
  "w:hyperlink", "mc:AlternateContent", "mc:Choice"
]);

function iterDirectXmlElements(xml, wantedSet, unwrapSet = DOCX_UNWRAP_TAGS) {
  const results = [];
  const scan = (src) => {
    let pos = 0;
    const len = src.length;
    while (pos < len) {
      const lt = src.indexOf("<", pos);
      if (lt === -1) break;
      if (src.startsWith("<!--", lt)) {
        const cEnd = src.indexOf("-->", lt + 4);
        pos = cEnd === -1 ? len : cEnd + 3;
        continue;
      }
      if (src.startsWith("<![CDATA[", lt)) {
        const cdEnd = src.indexOf("]]>", lt + 9);
        pos = cdEnd === -1 ? len : cdEnd + 3;
        continue;
      }
      if (src[lt + 1] === "?" || src[lt + 1] === "!" || src[lt + 1] === "/") {
        const gt = src.indexOf(">", lt + 2);
        pos = gt === -1 ? len : gt + 1;
        continue;
      }

      let nameEnd = lt + 1;
      while (nameEnd < len && !/[\s/>]/.test(src[nameEnd])) nameEnd++;
      const tagName = src.slice(lt + 1, nameEnd);
      const { endIdx, selfClosing } = findXmlTagEnd(src, lt);
      const openTag = src.slice(lt, endIdx + 1);

      let inner = "";
      let nextPos = endIdx + 1;
      if (!selfClosing) {
        const closeInfo = findMatchingXmlClose(src, tagName, endIdx + 1);
        inner = src.slice(endIdx + 1, closeInfo.innerEnd);
        nextPos = closeInfo.outerEnd;
      }

      if (wantedSet.has(tagName)) {
        results.push({ tag: tagName, openTag, inner, selfClosing });
      } else if (unwrapSet.has(tagName) && inner) {
        scan(inner);
      }
      pos = nextPos;
    }
  };
  scan(xml);
  return results;
}

function getDirectChildXml(xml, tagName) {
  const found = iterDirectXmlElements(xml, new Set([tagName]), new Set());
  return found.length > 0 ? found[0] : null;
}

function hexLuminance(hex6) {
  const r = parseInt(hex6.slice(0, 2), 16);
  const g = parseInt(hex6.slice(2, 4), 16);
  const b = parseInt(hex6.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b;
}

function mapDocxAlign(jcVal) {
  if (!jcVal) return "";
  const v = jcVal.toLowerCase();
  if (v === "center") return "center";
  if (v === "right" || v === "end") return "right";
  if (v === "both" || v === "distribute") return "justify";
  if (v === "left" || v === "start") return "left";
  return "";
}

function isDocxToggleOn(rPr, tagName) {
  const re = new RegExp(`<${tagName}\\b([^>]*)>`, "i");
  const m = rPr.match(re);
  if (!m) return false;
  const attrs = m[1] || "";
  if (/w:val="(?:0|false|off|none)"/i.test(attrs)) return false;
  return true;
}

function extractDocxRunHtml(runInner, relMediaMap, skipBold = false) {
  const rPrEl = getDirectChildXml(runInner, "w:rPr");
  const rPr = rPrEl ? rPrEl.inner : "";
  const isBold = !skipBold && isDocxToggleOn(rPr, "w:b");
  const isItalic = isDocxToggleOn(rPr, "w:i");
  const isUnderline = isDocxToggleOn(rPr, "w:u");
  const isStrike = isDocxToggleOn(rPr, "w:strike");
  const colorM = rPr.match(/<w:color\s+[^>]*w:val="([0-9A-Fa-f]{6})"/i);
  const colorHex = colorM && !/^(?:000000|auto)$/i.test(colorM[1]) ? `#${colorM[1]}` : "";

  const parts = [];
  const children = iterDirectXmlElements(
    runInner,
    new Set(["w:t", "w:br", "w:cr", "w:tab", "w:drawing", "w:pict", "w:object"]),
    new Set(["mc:AlternateContent", "mc:Choice"])
  );

  for (const ch of children) {
    if (ch.tag === "w:t") {
      parts.push(escapeXml(unescapeXml(ch.inner)));
    } else if (ch.tag === "w:br" || ch.tag === "w:cr") {
      parts.push("<br/>");
    } else if (ch.tag === "w:tab") {
      parts.push("&emsp;");
    } else {
      const embedM = ch.inner.match(/r:embed="([^"]+)"/) || ch.inner.match(/r:id="([^"]+)"/);
      if (embedM) {
        const dataUrl = relMediaMap.get(embedM[1]);
        if (dataUrl) {
          parts.push(`<img src="${dataUrl}" alt="文档插图" style="max-width:100%;height:auto;vertical-align:middle;border-radius:4px;"/>`);
        }
      }
    }
  }

  let out = parts.join("");
  if (!out) return "";
  if (isBold) out = `<strong>${out}</strong>`;
  if (isItalic) out = `<em>${out}</em>`;
  if (isUnderline) out = `<u>${out}</u>`;
  if (isStrike) out = `<del>${out}</del>`;
  if (colorHex) out = `<span style="color:${colorHex};">${out}</span>`;
  return out;
}

function parseDocxParagraph(pInner, relMediaMap) {
  const pPrEl = getDirectChildXml(pInner, "w:pPr");
  const pPr = pPrEl ? pPrEl.inner : "";
  const styleM = pPr.match(/<w:pStyle\s+[^>]*w:val="([^"]+)"/i);
  const style = styleM ? styleM[1].toLowerCase() : "";
  const jcM = pPr.match(/<w:jc\s+[^>]*w:val="([^"]+)"/i);
  const align = mapDocxAlign(jcM ? jcM[1] : "");
  const hasListNum = /<w:numPr[\s>]/.test(pPr);
  const isHeading = style.includes("heading") || style === "1" || style === "2" || style === "3" || style === "title" || style === "subtitle";

  const pieces = [];
  const items = iterDirectXmlElements(pInner, new Set(["w:r", "w:t"]), DOCX_UNWRAP_TAGS);
  for (const it of items) {
    if (it.tag === "w:r") {
      const h = extractDocxRunHtml(it.inner, relMediaMap, isHeading);
      if (h) pieces.push(h);
    } else if (it.tag === "w:t") {
      pieces.push(escapeXml(unescapeXml(it.inner)));
    }
  }
  const html = pieces.join("");
  const plainText = html.replace(/<[^>]+>/g, "").trim();
  return { html, plainText, style, align, hasListNum };
}

function parseDocxTable(tblInner, relMediaMap, isNested = false) {
  const tblPrEl = getDirectChildXml(tblInner, "w:tblPr");
  const tblPr = tblPrEl ? tblPrEl.inner : "";
  const tblGridEl = getDirectChildXml(tblInner, "w:tblGrid");
  const gridCols = [];
  if (tblGridEl) {
    const colRe = /<w:gridCol\s+[^>]*w:w="(\d+)"/gi;
    let cm;
    while ((cm = colRe.exec(tblGridEl.inner)) !== null) {
      gridCols.push(Number(cm[1]) || 0);
    }
  }

  const isThreeLineHint = /<w:insideV\s+[^>]*w:val="(?:none|nil)"/i.test(tblPr)
    && !/<w:top\s+[^>]*w:val="(?:none|nil)"/i.test(tblPr);

  const trEls = iterDirectXmlElements(tblInner, new Set(["w:tr"]), DOCX_UNWRAP_TAGS);
  if (trEls.length === 0) return "";

  const activeVMerge = [];
  const rowModels = [];
  let maxCols = gridCols.length;
  const fallbackColW = [];

  for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
    const trInner = trEls[rIdx].inner;
    const trPrEl = getDirectChildXml(trInner, "w:trPr");
    const trPr = trPrEl ? trPrEl.inner : "";
    const isTblHeader = isDocxToggleOn(trPr, "w:tblHeader");
    const gridBeforeM = trPr.match(/<w:gridBefore\s+[^>]*w:val="(\d+)"/i);
    const gridBefore = gridBeforeM ? Math.max(0, Number(gridBeforeM[1])) : 0;

    const tcEls = iterDirectXmlElements(trInner, new Set(["w:tc"]), DOCX_UNWRAP_TAGS);
    const cells = [];
    let colIdx = 0;

    if (gridBefore > 0) {
      cells.push({
        colStart: 0,
        colspan: gridBefore,
        rowspan: 1,
        html: "&nbsp;",
        align: "",
        vAlign: "middle",
        bg: "",
        darkBg: false,
        hasNestedTable: false,
        skip: false
      });
      for (let c = 0; c < gridBefore; c++) activeVMerge[c] = null;
      colIdx += gridBefore;
    }

    for (const tcEl of tcEls) {
      const tcInner = tcEl.inner;
      const tcPrEl = getDirectChildXml(tcInner, "w:tcPr");
      const tcPr = tcPrEl ? tcPrEl.inner : "";

      const spanM = tcPr.match(/<w:gridSpan\s+[^>]*w:val="(\d+)"/i);
      const colspan = spanM ? Math.max(1, Number(spanM[1])) : 1;

      const vMergeM = tcPr.match(/<w:vMerge\b([^>]*)>/i);
      let vMergeMode = "none";
      if (vMergeM) {
        vMergeMode = /w:val="restart"/i.test(vMergeM[1] || "") ? "restart" : "continue";
      }

      if (vMergeMode === "continue") {
        const anchor = activeVMerge[colIdx];
        if (anchor && anchor._lastMergedRow !== rIdx) {
          anchor.rowspan += 1;
          anchor._lastMergedRow = rIdx;
        }
        colIdx += colspan;
        continue;
      }

      if (colspan === 1 && !fallbackColW[colIdx]) {
        const tcWM = tcPr.match(/<w:tcW\s+[^>]*w:w="(\d+)"[^>]*w:type="dxa"/i);
        if (tcWM) fallbackColW[colIdx] = Number(tcWM[1]) || 0;
      }

      const shdM = tcPr.match(/<w:shd\s+[^>]*w:fill="([0-9A-Fa-f]{6})"/i);
      const rawFill = shdM ? shdM[1].toUpperCase() : "";
      const bg = rawFill && rawFill !== "FFFFFF" && rawFill !== "AUTO" ? `#${rawFill}` : "";
      const darkBg = !!rawFill && rawFill !== "FFFFFF" && hexLuminance(rawFill) < 130;

      const vAlignM = tcPr.match(/<w:vAlign\s+[^>]*w:val="(top|center|bottom)"/i);
      const vAlign = vAlignM ? (vAlignM[1].toLowerCase() === "center" ? "middle" : vAlignM[1].toLowerCase()) : "middle";

      const cellBlocks = iterDirectXmlElements(tcInner, new Set(["w:p", "w:tbl"]), DOCX_UNWRAP_TAGS);
      const renderedBlocks = [];
      let cellAlign = "";
      let hasNestedTable = false;

      for (const cb of cellBlocks) {
        if (cb.tag === "w:tbl") {
          hasNestedTable = true;
          const nestedHtml = parseDocxTable(cb.inner, relMediaMap, true);
          if (nestedHtml) renderedBlocks.push({ type: "tbl", html: nestedHtml });
        } else {
          const parsedP = parseDocxParagraph(cb.inner, relMediaMap);
          if (!cellAlign && parsedP.align) cellAlign = parsedP.align;
          if (parsedP.html.trim()) {
            renderedBlocks.push({ type: "p", html: parsedP.html, align: parsedP.align });
          }
        }
      }

      let cellHtml = "&nbsp;";
      if (renderedBlocks.length === 1 && renderedBlocks[0].type === "p") {
        cellHtml = renderedBlocks[0].html;
      } else if (renderedBlocks.length > 0) {
        cellHtml = renderedBlocks.map(b => {
          if (b.type === "tbl") return b.html;
          const aStyle = b.align && b.align !== cellAlign ? ` style="text-align:${b.align};"` : "";
          return `<div class="tc-p"${aStyle}>${b.html}</div>`;
        }).join("");
      }

      const cellObj = {
        colStart: colIdx,
        colspan,
        rowspan: 1,
        _lastMergedRow: rIdx,
        html: cellHtml,
        align: cellAlign,
        vAlign,
        bg,
        darkBg,
        hasNestedTable
      };
      cells.push(cellObj);

      for (let c = colIdx; c < colIdx + colspan; c++) {
        activeVMerge[c] = vMergeMode === "restart" ? cellObj : null;
      }
      colIdx += colspan;
    }

    if (colIdx > maxCols) maxCols = colIdx;
    rowModels.push({ isTblHeader, cells, colCount: colIdx });
  }

  // Compute proportional column widths from <w:tblGrid> or fallback <w:tcW>
  const effectiveWidths = gridCols.length === maxCols && gridCols.every(w => w > 0)
    ? gridCols
    : (fallbackColW.length === maxCols && fallbackColW.every(w => w > 0) ? fallbackColW : null);

  let colgroupHtml = "";
  if (effectiveWidths && effectiveWidths.length > 0) {
    const sumW = effectiveWidths.reduce((a, b) => a + b, 0);
    if (sumW > 0) {
      const minPct = Math.min(8, 100 / Math.max(effectiveWidths.length * 2, 1));
      const rawPcts = effectiveWidths.map(w => Math.max(minPct, (w / sumW) * 100));
      const normSum = rawPcts.reduce((a, b) => a + b, 0);
      colgroupHtml = `<colgroup>${rawPcts.map(p => `<col style="width:${((p / normSum) * 100).toFixed(2)}%;"/>`).join("")}</colgroup>`;
    }
  }

  // Determine safe <thead> row boundary so rowspan NEVER crosses <thead> into <tbody>!
  let headerRows = 0;
  while (headerRows < rowModels.length && rowModels[headerRows].isTblHeader) headerRows++;
  if (headerRows === 0 && rowModels.length >= 2) {
    const r0 = rowModels[0];
    const hasCrossSpan = r0.cells.some(c => c.rowspan > 1);
    const hasNested = r0.cells.some(c => c.hasNestedTable);
    if (!hasCrossSpan && !hasNested) {
      headerRows = 1;
    }
  }
  if (headerRows > 0) {
    let maxHeaderReach = headerRows;
    for (let r = 0; r < maxHeaderReach && r < rowModels.length; r++) {
      for (const c of rowModels[r].cells) {
        if (r + c.rowspan > maxHeaderReach) maxHeaderReach = r + c.rowspan;
      }
    }
    if (maxHeaderReach > headerRows) {
      headerRows = maxHeaderReach < rowModels.length ? maxHeaderReach : 0;
    }
  }

  const renderRow = (row, isHeaderRow) => {
    const tag = isHeaderRow ? "th" : "td";
    const tds = row.cells.map(c => {
      const attrs = [];
      if (c.colspan > 1) attrs.push(`colspan="${c.colspan}"`);
      if (c.rowspan > 1) attrs.push(`rowspan="${c.rowspan}"`);
      const styles = [];
      if (c.align) styles.push(`text-align:${c.align}`);
      if (c.vAlign && c.vAlign !== "middle") styles.push(`vertical-align:${c.vAlign}`);
      if (c.bg) styles.push(`background:${c.bg}`);
      if (c.darkBg) styles.push(`color:#ffffff`);
      if (styles.length) attrs.push(`style="${styles.join(";")};"`);
      const attrStr = attrs.length ? " " + attrs.join(" ") : "";
      return `<${tag}${attrStr}>${c.html}</${tag}>`;
    }).join("");
    return `<tr>${tds}</tr>`;
  };

  const cls = ["docx-table"];
  if (isThreeLineHint) cls.push("three-line-table");
  if (isNested) cls.push("docx-nested-table");
  if (!isNested && maxCols >= 7) cls.push("docx-wide-table");
  if (colgroupHtml) cls.push("docx-has-colgroup");

  let tableHtml = `<table class="${cls.join(" ")}" data-cols="${maxCols}">${colgroupHtml}`;
  if (headerRows > 0) {
    tableHtml += `<thead>${rowModels.slice(0, headerRows).map(r => renderRow(r, true)).join("")}</thead>`;
    tableHtml += `<tbody>${rowModels.slice(headerRows).map(r => renderRow(r, false)).join("")}</tbody>`;
  } else {
    tableHtml += `<tbody>${rowModels.map(r => renderRow(r, false)).join("")}</tbody>`;
  }
  tableHtml += `</table>`;

  return isNested ? tableHtml : `<div class="docx-table-wrap">${tableHtml}</div>`;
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

  const bodyEl = getDirectChildXml(xml.replace(/^[\s\S]*?<w:document[^>]*>/, ""), "w:body");
  const bodyXml = bodyEl ? bodyEl.inner : xml;
  const blocks = iterDirectXmlElements(bodyXml, new Set(["w:p", "w:tbl"]), DOCX_UNWRAP_TAGS);

  const htmlParts = [];
  for (const blk of blocks) {
    if (blk.tag === "w:tbl") {
      const tblHtml = parseDocxTable(blk.inner, relMediaMap, false);
      if (tblHtml) htmlParts.push(tblHtml);
      continue;
    }

    const p = parseDocxParagraph(blk.inner, relMediaMap);
    if (!p.html.trim()) continue;
    const alignAttr = p.align && p.align !== "left" ? ` style="text-align:${p.align};"` : "";
    const content = p.hasListNum && !p.style.includes("heading") ? `• ${p.html}` : p.html;

    if (p.style.includes("heading1") || p.style === "1" || p.style === "title") {
      htmlParts.push(`<h1${alignAttr}>${content}</h1>`);
    } else if (p.style.includes("heading2") || p.style === "2" || p.style === "subtitle") {
      htmlParts.push(`<h2${alignAttr}>${content}</h2>`);
    } else if (p.style.includes("heading3") || p.style === "3") {
      htmlParts.push(`<h3${alignAttr}>${content}</h3>`);
    } else if (p.style.includes("quote")) {
      htmlParts.push(`<blockquote${alignAttr}>${content}</blockquote>`);
    } else {
      htmlParts.push(`<p${alignAttr}>${content}</p>`);
    }
  }
  return htmlParts.join("\n") || "<p></p>";
}

/* ---------- 3. Authentic Excel (.xlsx) & Streaming Multi-Million-Row Engine ---------- */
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

async function streamXmlElements(readableStream, closeTag, onElement, onYield = null) {
  const reader = readableStream.getReader();
  const td = new TextDecoder("utf-8");
  let buf = "";
  const closeLen = closeTag.length;
  let elemCount = 0;

  try {
    while (true) {
      const { value, done } = await reader.read();
      if (value) buf += td.decode(value, { stream: true });
      if (done) buf += td.decode();

      let searchFrom = 0;
      while (true) {
        const endIdx = buf.indexOf(closeTag, searchFrom);
        if (endIdx === -1) break;
        const segment = buf.slice(searchFrom, endIdx + closeLen);
        onElement(segment);
        searchFrom = endIdx + closeLen;
        elemCount++;
        if (elemCount % 25000 === 0) {
          if (onYield) onYield(elemCount);
          await new Promise(resolve => setTimeout(resolve, 0));
        }
      }

      if (searchFrom > 0) {
        buf = buf.slice(searchFrom);
      } else if (buf.length > 4 * 1024 * 1024) {
        const openTag = "<" + closeTag.slice(2, -1);
        const lastOpen = buf.lastIndexOf(openTag);
        buf = lastOpen >= 0 ? buf.slice(lastOpen) : buf.slice(-262144);
      }

      if (done) break;
    }
  } finally {
    reader.releaseLock();
  }
}

function parseSharedStringItem(siXml) {
  const cleaned = siXml.includes("<rPh") ? siXml.replace(/<rPh[\s>][\s\S]*?<\/rPh>/g, "") : siXml;
  let out = "";
  let pos = 0;
  while (true) {
    const tIdx = cleaned.indexOf("<t", pos);
    if (tIdx === -1) break;
    const ch = cleaned[tIdx + 2];
    if (ch !== ">" && ch !== " " && ch !== "/") {
      pos = tIdx + 2;
      continue;
    }
    const gt = cleaned.indexOf(">", tIdx + 2);
    if (gt === -1) break;
    if (cleaned[gt - 1] === "/") {
      pos = gt + 1;
      continue;
    }
    const closeT = cleaned.indexOf("</t>", gt + 1);
    if (closeT === -1) break;
    out += unescapeXml(cleaned.slice(gt + 1, closeT));
    pos = closeT + 4;
  }
  return out;
}

function extractXmlAttr(tagStr, attrName) {
  const needle = ` ${attrName}="`;
  const idx = tagStr.indexOf(needle);
  if (idx === -1) return "";
  const valStart = idx + needle.length;
  const valEnd = tagStr.indexOf('"', valStart);
  return valEnd === -1 ? "" : tagStr.slice(valStart, valEnd);
}

function extractSimpleTagText(xml, tagName) {
  const open = `<${tagName}`;
  const close = `</${tagName}>`;
  let pos = 0;
  while (true) {
    const idx = xml.indexOf(open, pos);
    if (idx === -1) return null;
    const after = xml[idx + open.length];
    if (after !== ">" && after !== " " && after !== "/") {
      pos = idx + open.length;
      continue;
    }
    const gt = xml.indexOf(">", idx + open.length);
    if (gt === -1) return null;
    if (xml[gt - 1] === "/") return "";
    const end = xml.indexOf(close, gt + 1);
    if (end === -1) return null;
    return xml.slice(gt + 1, end);
  }
}

function parseCellCoordFast(refStr) {
  let c = 0;
  let i = 0;
  while (i < refStr.length) {
    const code = refStr.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      c = c * 26 + (code - 64);
      i++;
    } else if (code >= 97 && code <= 122) {
      c = c * 26 + (code - 96);
      i++;
    } else {
      break;
    }
  }
  if (i === 0 || i >= refStr.length) return null;
  const r = parseInt(refStr.slice(i), 10) - 1;
  if (!Number.isFinite(r) || r < 0) return null;
  return { r, c: c - 1 };
}

export async function importXlsxBuffer(input, options = {}) {
  const onProgress = typeof options.onProgress === "function" ? options.onProgress : null;
  const bigRowThreshold = options.bigRowThreshold ?? 20_000;
  const zip = await readZip(input, { lazy: true });

  const getEntryStream = async (name) => {
    if (typeof zip.getStreamAsync === "function") return await zip.getStreamAsync(name);
    return zip.getStream(name);
  };

  // 1. Stream xl/sharedStrings.xml without allocating giant full XML string
  const sharedStrings = [];
  if (zip.has("xl/sharedStrings.xml")) {
    const ssStream = await getEntryStream("xl/sharedStrings.xml");
    if (ssStream) {
      await streamXmlElements(ssStream, "</si>", (seg) => {
        const start = seg.lastIndexOf("<si");
        if (start !== -1) sharedStrings.push(parseSharedStringItem(seg.slice(start)));
      });
    }
  }

  // 2. Resolve exact worksheet paths & names from xl/workbook.xml + xl/_rels/workbook.xml.rels
  const wbXml = await zip.getTextAsync("xl/workbook.xml");
  const relsXml = await zip.getTextAsync("xl/_rels/workbook.xml.rels");
  const relTargetMap = new Map();
  if (relsXml) {
    const relRe = /<Relationship\s+([^>]+?)\/?>/g;
    let rm;
    while ((rm = relRe.exec(relsXml)) !== null) {
      const attrs = " " + rm[1];
      const id = extractXmlAttr(attrs, "Id");
      const target = extractXmlAttr(attrs, "Target");
      if (id && target) {
        const clean = target.replace(/^\/+/, "").replace(/^\.\.\//, "");
        const full = clean.startsWith("xl/") ? clean : `xl/${clean}`;
        relTargetMap.set(id, full);
      }
    }
  }

  const sheetSpecs = [];
  if (wbXml) {
    const sheetRe = /<sheet\s+([^>]+?)\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml)) !== null) {
      const attrs = " " + sm[1];
      const name = unescapeXml(extractXmlAttr(attrs, "name") || `Sheet${sheetSpecs.length + 1}`);
      const rId = extractXmlAttr(attrs, "r:id");
      const targetPath = rId ? relTargetMap.get(rId) : "";
      if (targetPath && zip.has(targetPath)) {
        sheetSpecs.push({ name, path: targetPath });
      } else {
        sheetSpecs.push({ name, path: "" });
      }
    }
  }

  const fallbackFiles = zip.names()
    .filter(n => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n))
    .sort((a, b) => {
      const na = parseInt(a.match(/sheet(\d+)\.xml/i)?.[1] || "0", 10);
      const nb = parseInt(b.match(/sheet(\d+)\.xml/i)?.[1] || "0", 10);
      return na - nb;
    });

  if (sheetSpecs.length === 0) {
    fallbackFiles.forEach((p, idx) => sheetSpecs.push({ name: `Sheet${idx + 1}`, path: p }));
  } else {
    sheetSpecs.forEach((sp, idx) => {
      if (!sp.path && fallbackFiles[idx]) sp.path = fallbackFiles[idx];
    });
  }

  const sheets = [];
  for (let sIdx = 0; sIdx < sheetSpecs.length; sIdx++) {
    const spec = sheetSpecs[sIdx];
    if (!spec.path || !zip.has(spec.path)) continue;

    const sheetStream = await getEntryStream(spec.path);
    if (!sheetStream) continue;

    let isBig = false;
    let cells = {};
    let cellCount = 0;
    let bigRows = null;
    let maxRow = -1;
    let maxCol = 0;
    let lastRowIdx = -1;
    let parsedRowCounter = 0;

    const promoteToBig = () => {
      if (isBig) return;
      isBig = true;
      bigRows = [];
      const rowBuckets = new Map();
      for (const [k, cell] of Object.entries(cells)) {
        const comma = k.indexOf(",");
        const r = Number(k.slice(0, comma));
        const c = Number(k.slice(comma + 1));
        let arr = rowBuckets.get(r);
        if (!arr) { arr = []; rowBuckets.set(r, arr); }
        arr[c] = cell.raw ?? "";
      }
      for (const [r, arr] of rowBuckets.entries()) {
        while (bigRows.length < r) bigRows.push("");
        for (let i = 0; i < arr.length; i++) if (arr[i] === undefined) arr[i] = "";
        bigRows[r] = arr.join("\x1f");
      }
      cells = {};
    };

    await streamXmlElements(sheetStream, "</row>", (seg) => {
      const rowOpenIdx = seg.lastIndexOf("<row");
      if (rowOpenIdx === -1) return;
      const rowXml = seg.slice(rowOpenIdx);
      const rowTagEnd = rowXml.indexOf(">");
      if (rowTagEnd === -1) return;
      const rowHeader = rowXml.slice(0, rowTagEnd + 1);
      const rAttr = extractXmlAttr(rowHeader, "r");
      const rowIdx = rAttr ? (parseInt(rAttr, 10) - 1) : (lastRowIdx + 1);
      if (!Number.isFinite(rowIdx) || rowIdx < 0) return;
      lastRowIdx = rowIdx;
      if (rowIdx > maxRow) maxRow = rowIdx;

      if (!isBig && (rowIdx >= bigRowThreshold || cellCount >= 100_000)) {
        promoteToBig();
      }

      let rowArr = isBig ? [] : null;
      let pos = rowTagEnd + 1;
      let lastCol = -1;

      while (true) {
        const cStart = rowXml.indexOf("<c", pos);
        if (cStart === -1) break;
        const afterC = rowXml[cStart + 2];
        if (afterC !== " " && afterC !== ">" && afterC !== "/") {
          pos = cStart + 2;
          continue;
        }
        const cTagEnd = rowXml.indexOf(">", cStart + 2);
        if (cTagEnd === -1) break;
        const selfClose = rowXml[cTagEnd - 1] === "/";
        const cOpen = rowXml.slice(cStart, cTagEnd + 1);

        let cInner = "";
        if (selfClose) {
          pos = cTagEnd + 1;
          // Still advance column counter if r omitted
          const refStr = extractXmlAttr(cOpen, "r");
          const coord = refStr ? parseCellCoordFast(refStr) : null;
          lastCol = coord ? coord.c : (lastCol + 1);
          continue;
        }
        const cClose = rowXml.indexOf("</c>", cTagEnd + 1);
        if (cClose === -1) break;
        cInner = rowXml.slice(cTagEnd + 1, cClose);
        pos = cClose + 4;

        const refStr = extractXmlAttr(cOpen, "r");
        const coord = refStr ? parseCellCoordFast(refStr) : null;
        const colIdx = coord ? coord.c : (lastCol + 1);
        const actualRow = coord ? coord.r : rowIdx;
        lastCol = colIdx;
        if (colIdx > maxCol) maxCol = colIdx;

        const type = extractXmlAttr(cOpen, "t");
        const fTxt = !isBig ? extractSimpleTagText(cInner, "f") : null;
        const vTxt = extractSimpleTagText(cInner, "v");

        let raw = "";
        if (fTxt !== null && fTxt !== "") {
          raw = "=" + unescapeXml(fTxt);
        } else if (type === "s" && vTxt !== null) {
          raw = sharedStrings[parseInt(vTxt, 10)] ?? "";
        } else if (type === "inlineStr") {
          raw = parseSharedStringItem(cInner);
        } else if (type === "b" && vTxt !== null) {
          raw = vTxt === "1" ? "TRUE" : "FALSE";
        } else if (vTxt !== null) {
          raw = unescapeXml(vTxt);
        }

        if (raw === "") continue;

        if (isBig) {
          rowArr[colIdx] = raw;
        } else {
          cells[`${actualRow},${colIdx}`] = { raw };
          cellCount++;
        }
      }

      if (isBig) {
        while (bigRows.length < rowIdx) bigRows.push("");
        for (let i = 0; i < rowArr.length; i++) if (rowArr[i] === undefined) rowArr[i] = "";
        bigRows[rowIdx] = rowArr.join("\x1f");
      }

      parsedRowCounter++;
    }, () => {
      if (onProgress) onProgress({ sheetName: spec.name, rowsParsed: parsedRowCounter, isBig });
    });

    if (isBig) {
      sheets.push({
        name: spec.name,
        merges: [],
        cells: {},
        isBig: true,
        bigRows,
        totalRows: Math.max(bigRows.length, maxRow + 1),
        totalCols: Math.max(1, maxCol + 1),
        edits: {}
      });
    } else {
      sheets.push({ name: spec.name, merges: [], cells });
    }
  }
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

/* --- Streaming Byte-Offset Indexer for Multi-Million-Row CSV / TSV Files (8 bytes/row RAM!) --- */
export async function indexLargeDelimitedFile(file, isTsv = false, onProgress = null) {
  const fileSize = file.size || 0;
  let cap = 65536;
  let offsets = new Float64Array(cap);
  let rowCount = 0;
  let inQuotes = false;

  const pushOffset = (off) => {
    if (rowCount >= cap) {
      cap *= 2;
      const next = new Float64Array(cap);
      next.set(offsets);
      offsets = next;
    }
    offsets[rowCount++] = off;
  };

  const CHUNK_SIZE = 2 * 1024 * 1024;
  let chunkStart = 0;
  let chunkNum = 0;

  while (chunkStart < fileSize) {
    const chunkEnd = Math.min(fileSize, chunkStart + CHUNK_SIZE);
    const buf = await file.slice(chunkStart, chunkEnd).arrayBuffer();
    const bytes = new Uint8Array(buf);
    let i = 0;

    if (chunkStart === 0) {
      if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
        i = 3;
      }
      if (i < bytes.length) pushOffset(i);
    }

    // Fast SIMD memchr path whenever current chunk has no unclosed or embedded double-quotes!
    if (isTsv || (!inQuotes && bytes.indexOf(34, i) === -1)) {
      let nl = bytes.indexOf(10, i);
      while (nl !== -1) {
        const nextRowPos = chunkStart + nl + 1;
        if (nextRowPos < fileSize) pushOffset(nextRowPos);
        nl = bytes.indexOf(10, nl + 1);
      }
    } else {
      for (; i < bytes.length; i++) {
        const b = bytes[i];
        if (b === 34) {
          inQuotes = !inQuotes;
        } else if (b === 10 && !inQuotes) {
          const nextRowPos = chunkStart + i + 1;
          if (nextRowPos < fileSize) pushOffset(nextRowPos);
        }
      }
    }

    chunkStart = chunkEnd;
    chunkNum++;
    if (onProgress && chunkNum % 4 === 0) {
      onProgress({ rowsIndexed: rowCount, bytesRead: chunkStart, totalBytes: fileSize });
      await new Promise(r => setTimeout(r, 0));
    }
  }

  const finalOffsets = offsets.subarray(0, rowCount);
  const sample = await readDelimitedPage(file, { offsets: finalOffsets, isTsv, fileSize }, 0, 20);
  let maxCols = 1;
  for (const r of sample.rows) {
    if (r.values.length > maxCols) maxCols = r.values.length;
  }

  return {
    offsets: finalOffsets,
    totalRows: rowCount,
    totalCols: maxCols,
    isTsv,
    fileSize,
    headerValues: sample.rows[0]?.values || []
  };
}

export async function readDelimitedPage(file, index, startRow, limit = 200) {
  const { offsets, isTsv, fileSize } = index;
  const total = offsets.length;
  if (total === 0 || startRow >= total) return { rows: [], totalRows: total };
  const safeStart = Math.max(0, Math.min(startRow, total - 1));
  const endRow = Math.min(total, safeStart + limit);
  const startByte = offsets[safeStart];
  const endByte = endRow < total ? offsets[endRow] : fileSize;

  const buf = await file.slice(startByte, endByte).arrayBuffer();
  const text = decoder.decode(buf).replace(/\r?\n$/, "");
  const parsed = isTsv
    ? text.replace(/\r\n/g, "\n").split("\n").map(l => l.split("\t"))
    : parseCsv(text);

  const rows = [];
  for (let i = 0; i < parsed.length && safeStart + i < endRow; i++) {
    rows.push({ r: safeStart + i, values: parsed[i] });
  }
  return { rows, totalRows: total };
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

/* ---------- 6. Streaming Multi-Million-Line Text / SQL / Log Indexer ---------- */
export async function indexLargeTextFile(file, onProgress) {
  const fileSize = typeof file?.size === "number" ? file.size : 0;
  const chunkSize = 2 * 1024 * 1024;
  let cap = 65536;
  let offsets = new Float64Array(cap);
  let count = 0;

  const pushOffset = (off) => {
    if (count >= cap) {
      cap = Math.min(cap * 2, cap + 1_000_000);
      const next = new Float64Array(cap);
      next.set(offsets);
      offsets = next;
    }
    offsets[count++] = off;
  };

  let pos = 0;
  let sampleText = "";
  let firstChunk = true;

  while (pos < fileSize) {
    const end = Math.min(fileSize, pos + chunkSize);
    const buf = await file.slice(pos, end).arrayBuffer();
    const bytes = new Uint8Array(buf);
    let idx = 0;
    if (firstChunk) {
      firstChunk = false;
      if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
        idx = 3;
      }
      if (idx < fileSize) pushOffset(idx);
      sampleText = decoder.decode(bytes.subarray(idx, Math.min(bytes.length, idx + 8192)));
    }
    while (idx < bytes.length) {
      const nl = bytes.indexOf(10, idx);
      if (nl === -1) break;
      const nextOff = pos + nl + 1;
      if (nextOff < fileSize) pushOffset(nextOff);
      idx = nl + 1;
    }
    pos = end;
    if (typeof onProgress === "function") {
      onProgress(Math.min(100, Math.round((pos / Math.max(1, fileSize)) * 100)), count);
    }
  }

  return {
    offsets: offsets.subarray(0, count),
    totalLines: count,
    fileSize,
    sampleText
  };
}

export async function readLargeTextPage(file, index, startLine = 0, limit = 200, query = "") {
  const offsets = index?.offsets;
  const totalLines = index?.totalLines || 0;
  const fileSize = index?.fileSize || file?.size || 0;
  const start = Math.max(0, startLine | 0);
  const lim = Math.max(1, Math.min(1000, limit | 0));
  const q = String(query || "").trim().toLowerCase();

  if (!offsets || totalLines === 0) {
    return { ok: true, startLine: start, totalLines: 0, matchedTotal: 0, truncated: false, lines: [] };
  }

  const decodeLinesSlice = async (lo, hi) => {
    if (lo >= totalLines) return [];
    const clampedHi = Math.min(totalLines, hi);
    const startByte = offsets[lo];
    const endByte = clampedHi < totalLines ? offsets[clampedHi] : fileSize;
    const span = Math.min(16 * 1024 * 1024, Math.max(0, endByte - startByte));
    if (span <= 0) return [];
    const buf = await file.slice(startByte, startByte + span).arrayBuffer();
    const bytes = new Uint8Array(buf);
    const out = [];
    for (let i = lo; i < clampedHi; i++) {
      const relStart = offsets[i] - startByte;
      const relEnd = (i + 1 < clampedHi) ? (offsets[i + 1] - startByte) : bytes.length;
      if (relStart < 0 || relStart > bytes.length) continue;
      let segEnd = Math.min(bytes.length, relEnd);
      while (segEnd > relStart && (bytes[segEnd - 1] === 10 || bytes[segEnd - 1] === 13)) segEnd--;
      out.push({ l: i, text: decoder.decode(bytes.subarray(relStart, segEnd)) });
    }
    return out;
  };

  if (!q) {
    const lines = await decodeLinesSlice(start, start + lim);
    return { ok: true, startLine: start, totalLines, matchedTotal: totalLines, truncated: false, lines };
  }

  // Streaming search across millions of lines in 4000-line batches (constant bounded RAM)
  const batchLines = 4000;
  const maxMatches = 50000;
  let matchedTotal = 0;
  let truncated = false;
  const resultLines = [];

  for (let i = 0; i < totalLines; i += batchLines) {
    const batch = await decodeLinesSlice(i, i + batchLines);
    for (const item of batch) {
      if (item.text.toLowerCase().includes(q)) {
        if (matchedTotal >= start && resultLines.length < lim) {
          resultLines.push(item);
        }
        matchedTotal++;
        if (matchedTotal >= maxMatches) {
          truncated = true;
          break;
        }
      }
    }
    if (truncated) break;
  }

  return { ok: true, startLine: start, totalLines, matchedTotal, truncated, lines: resultLines };
}

/* ---------- 7. Native Desktop Disk Save & Fallback Download Helper ---------- */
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

export async function saveFileSmart(filename, content, mimeType = "application/octet-stream", opts = {}) {
  const blob = content instanceof Blob
    ? content
    : new Blob([content], { type: mimeType });

  if (typeof window !== "undefined") {
    window.__lastExport = {
      filename,
      size: blob.size,
      mimeType,
      directPath: opts.directPath || null,
      saveAs: !!opts.saveAs,
      timestamp: Date.now()
    };

    if (window.__airNativeDesktop) {
      try {
        const base64Data = await blobToBase64(blob);
        if (opts.directPath && !opts.saveAs) {
          const directResp = await fetch("/api/native-save-direct", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ path: opts.directPath, filename, base64Data })
          });
          const directRes = await directResp.json();
          if (directRes && directRes.ok) {
            window.dispatchEvent(new CustomEvent("airoffice:native-saved", {
              detail: { filename, savedPath: directRes.savedPath, bytes: directRes.bytes, direct: true }
            }));
            return { ok: true, savedPath: directRes.savedPath, bytes: directRes.bytes, filename, direct: true };
          }
          if (!directRes?.needsDialog) {
            return { ok: false, error: directRes?.error || "保存失败", filename };
          }
        }
        const resp = await fetch("/api/native-save", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ filename, base64Data })
        });
        const res = await resp.json();
        if (res && res.ok && res.savedPath) {
          window.dispatchEvent(new CustomEvent("airoffice:native-saved", {
            detail: { filename, savedPath: res.savedPath, bytes: res.bytes, direct: false }
          }));
          return { ok: true, savedPath: res.savedPath, bytes: res.bytes, filename, direct: false };
        }
        if (res && res.canceled) {
          window.dispatchEvent(new CustomEvent("airoffice:native-save-canceled", {
            detail: { filename }
          }));
          return { ok: false, canceled: true, filename };
        }
        return { ok: false, error: res?.error || "保存失败", filename };
      } catch (_) {
        browserAnchorDownload(blob, filename);
        return { ok: true, filename, bytes: blob.size, fallback: true };
      }
    }
  }

  browserAnchorDownload(blob, filename);
  return { ok: true, filename, bytes: blob.size };
}

export function triggerDownload(filename, content, mimeType = "application/octet-stream", opts = {}) {
  const blob = content instanceof Blob
    ? content
    : new Blob([content], { type: mimeType });
  saveFileSmart(filename, blob, mimeType, opts);
  return blob.size;
}

