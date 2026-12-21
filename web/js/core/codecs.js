/* ==========================================================================
   Atelier Office — Pure-JS Zero-Dependency Binary Codecs (codecs.js)
   Authentic OOXML (.docx, .xlsx, .pptx), %PDF-1.4, CSV (UTF-8 BOM), MD, HTML
   ========================================================================== */

import { detectTextEncoding, decodeTextBytesAuto } from "./ooxml_common.js";
import { importDocxRich, buildRichDocxFiles, extractRichBlocksFromEditor } from "./ooxml_word.js";
import { importXlsxRich, buildStyledXlsxFiles } from "./ooxml_excel.js";
import { importPptxRich, buildRichPptxFiles } from "./ooxml_ppt.js";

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
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, "")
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
export function exportDocxFromBlocks(blocks, titleOrOptions = "AirOffice Document") {
  return buildZip(buildRichDocxFiles(blocks, titleOrOptions));
}

export { extractRichBlocksFromEditor };

export async function importDocxWithMeta(buffer) {
  const zip = await readZip(buffer);
  return importDocxRich(zip);
}

export async function importDocxBuffer(buffer) {
  const res = await importDocxWithMeta(buffer);
  return res.html;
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
  return buildZip(buildStyledXlsxFiles(sheets, colIndexToLetter));
}

export async function importXlsxBuffer(input, options = {}) {
  const zip = await readZip(input, { lazy: true });
  return importXlsxRich(zip, options);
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
  let detectedEncoding = "utf-8";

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
      detectedEncoding = detectTextEncoding(bytes);
      if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
        i = 3;
      } else if (bytes.length >= 2 && ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff))) {
        i = 2;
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
  const sample = await readDelimitedPage(file, { offsets: finalOffsets, isTsv, fileSize, encoding: detectedEncoding }, 0, 20);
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
    encoding: detectedEncoding,
    headerValues: sample.rows[0]?.values || []
  };
}

export async function readDelimitedPage(file, index, startRow, limit = 200) {
  const { offsets, isTsv, fileSize, encoding } = index;
  const total = offsets.length;
  if (total === 0 || startRow >= total) return { rows: [], totalRows: total };
  const safeStart = Math.max(0, Math.min(startRow, total - 1));
  const endRow = Math.min(total, safeStart + limit);
  const startByte = offsets[safeStart];
  const endByte = endRow < total ? offsets[endRow] : fileSize;

  const buf = await file.slice(startByte, endByte).arrayBuffer();
  const text = decodeTextBytesAuto(new Uint8Array(buf), encoding || "utf-8").replace(/\r?\n$/, "");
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
  return buildZip(buildRichPptxFiles(slides));
}

export async function importPptxBuffer(buffer) {
  const zip = await readZip(buffer);
  return importPptxRich(zip);
}

/* ---------- 5. Authentic %PDF-1.4 Binary Builder & Reader (Full CJK Unicode + Searchable Dual-Layer) ---------- */
function pdfStrToUtf16BeHex(str, withBom = false) {
  let hex = withBom ? "FEFF" : "";
  const s = String(str ?? "");
  for (let i = 0; i < s.length; i++) {
    hex += s.charCodeAt(i).toString(16).toUpperCase().padStart(4, "0");
  }
  return hex;
}

function pdfBuildMixedLineOps(line, fontSize = 11) {
  const s = String(line ?? "").replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, "");
  if (!s) return "";
  let out = "";
  let i = 0;
  while (i < s.length) {
    const isAscii = s.charCodeAt(i) >= 0x20 && s.charCodeAt(i) <= 0x7e;
    let j = i + 1;
    while (j < s.length && ((s.charCodeAt(j) >= 0x20 && s.charCodeAt(j) <= 0x7e) === isAscii)) j++;
    const seg = s.slice(i, j);
    if (isAscii) {
      const esc = seg.replace(/([()\\])/g, "\\$1");
      out += `/F1 ${fontSize} Tf (${esc}) Tj\n`;
    } else {
      out += `/F2 ${fontSize} Tf <${pdfStrToUtf16BeHex(seg, false)}> Tj\n`;
    }
    i = j;
  }
  return out;
}

function pdfWrapLine(line, maxUnits = 64) {
  const s = String(line ?? "");
  if (!s) return [""];
  const out = [];
  let cur = "";
  let units = 0;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    const u = s.charCodeAt(i) > 0x7f ? 2 : 1;
    if (units + u > maxUnits && cur.length > 0) {
      out.push(cur);
      cur = ch;
      units = u;
    } else {
      cur += ch;
      units += u;
    }
  }
  if (cur || out.length === 0) out.push(cur);
  return out;
}

export function buildRasterizedTextPages(pages, opts = {}) {
  const srcPages = Array.isArray(pages) && pages.length > 0 ? pages : [{ title: "AirOffice", textLines: [] }];
  if (typeof document === "undefined") return srcPages;

  const isLandscape = !!opts.landscape;
  const widthPt = opts.widthPt || (isLandscape ? 842 : 595);
  const heightPt = opts.heightPt || (isLandscape ? 595 : 842);
  const pxW = isLandscape ? 1684 : 1190;
  const pxH = isLandscape ? 1190 : 1684;
  const watermark = String(opts.watermark || "").trim();
  const out = [];

  for (const pg of srcPages) {
    if (pg.jpegBytes) {
      out.push(pg);
      continue;
    }
    try {
      const canvas = document.createElement("canvas");
      canvas.width = pxW;
      canvas.height = pxH;
      const ctx = canvas.getContext("2d");
      if (!ctx) {
        out.push(pg);
        continue;
      }

      const fontStack = '"Calibri", "DengXian", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", sans-serif';
      const padX = 96;
      const maxTextW = pxW - padX * 2;

      const wrapCanvasLines = (text, fontStr) => {
        ctx.font = fontStr;
        const result = [];
        for (const raw of String(text ?? "").split("\n")) {
          if (!raw) { result.push(""); continue; }
          let cur = "";
          for (const ch of raw) {
            if (ctx.measureText(cur + ch).width > maxTextW && cur) {
              result.push(cur);
              cur = ch;
            } else {
              cur += ch;
            }
          }
          if (cur) result.push(cur);
        }
        return result;
      };

      const bodyFont = `24px ${fontStack}`;
      const allWrapped = [];
      for (const line of (pg.textLines || [])) {
        allWrapped.push(...wrapCanvasLines(line, bodyFont));
      }
      const linesPerPage = isLandscape ? 23 : 36;
      const pageSlices = [];
      for (let i = 0; i < Math.max(1, allWrapped.length); i += linesPerPage) {
        pageSlices.push(allWrapped.slice(i, i + linesPerPage));
      }

      pageSlices.forEach((sliceLines, sliceIdx) => {
        ctx.fillStyle = "#FFFFFF";
        ctx.fillRect(0, 0, pxW, pxH);

        if (watermark) {
          ctx.save();
          ctx.translate(pxW / 2, pxH / 2);
          ctx.rotate(-Math.PI / 6);
          ctx.font = `600 68px ${fontStack}`;
          ctx.fillStyle = "rgba(148, 163, 184, 0.16)";
          ctx.textAlign = "center";
          ctx.fillText(watermark, 0, 0);
          ctx.restore();
        }

        let y = 104;
        if (pg.title && sliceIdx === 0) {
          ctx.font = `700 34px ${fontStack}`;
          ctx.fillStyle = "#181715";
          const titleLines = wrapCanvasLines(pg.title, `700 34px ${fontStack}`).slice(0, 2);
          for (const tl of titleLines) {
            ctx.fillText(tl, padX, y);
            y += 46;
          }
          ctx.strokeStyle = "#E5E7EB";
          ctx.lineWidth = 2;
          ctx.beginPath();
          ctx.moveTo(padX, y - 16);
          ctx.lineTo(pxW - padX, y - 16);
          ctx.stroke();
          y += 22;
        }

        ctx.font = bodyFont;
        ctx.fillStyle = "#262626";
        for (const l of sliceLines) {
          ctx.fillText(l, padX, y);
          y += 38;
        }

        // Paint PDF annotations (red seal, sticky note, redaction) on first slice if provided
        if (sliceIdx === 0 && Array.isArray(pg.annotations)) {
          const sx = pxW / 680;
          const sy = pxH / 960;
          for (const a of pg.annotations) {
            const ax = (Number(a.x) || 80) * sx;
            const ay = (Number(a.y) || 200) * sy;
            if (a.type === "seal") {
              ctx.save();
              ctx.strokeStyle = "#DC2626";
              ctx.lineWidth = 4;
              ctx.beginPath();
              ctx.arc(ax + 70, ay + 70, 64, 0, Math.PI * 2);
              ctx.stroke();
              ctx.fillStyle = "#DC2626";
              ctx.font = `700 18px ${fontStack}`;
              ctx.textAlign = "center";
              const sLines = String(a.text || "已审核").split("\n").slice(0, 3);
              sLines.forEach((sl, si) => ctx.fillText(sl, ax + 70, ay + 56 + si * 22));
              ctx.restore();
            } else if (a.type === "sticky") {
              ctx.save();
              ctx.fillStyle = "#FEF3C7";
              ctx.strokeStyle = "#F59E0B";
              ctx.lineWidth = 2;
              ctx.fillRect(ax, ay, 280, 74);
              ctx.strokeRect(ax, ay, 280, 74);
              ctx.fillStyle = "#78350F";
              ctx.font = `20px ${fontStack}`;
              ctx.fillText(String(a.text || "").slice(0, 26), ax + 14, ay + 42);
              ctx.restore();
            } else if (a.type === "redact") {
              ctx.fillStyle = "#0F172A";
              ctx.fillRect(ax, ay, 240, 36);
            }
          }
        }

        const dataUrl = canvas.toDataURL("image/jpeg", 0.90);
        const b64 = dataUrl.split(",")[1] || "";
        const bin = atob(b64);
        const jpegBytes = new Uint8Array(bin.length);
        for (let k = 0; k < bin.length; k++) jpegBytes[k] = bin.charCodeAt(k);
        out.push({
          title: sliceIdx === 0 ? (pg.title || "") : `${pg.title || ""} (${sliceIdx + 1})`,
          textLines: sliceLines,
          jpegBytes,
          pixelWidth: pxW,
          pixelHeight: pxH,
          widthPt,
          heightPt
        });
      });
    } catch (_) {
      out.push(pg);
    }
  }
  return out;
}

export function buildPdfBinary(pages, metadataTitle = "AirOffice PDF Document") {
  // pages: Array<{ title?: string, textLines: string[], jpegBytes?: Uint8Array, widthPt?: number, heightPt?: number }>
  // Supports BOTH:
  // 1) Native Adobe-GB1 Type0 CID CJK fonts (UTF-16BE) + Helvetica ASCII so Chinese text NEVER turns into '????' in Acrobat/Preview/WPS/Poppler!
  // 2) Dual-layer high-DPI Canvas JPEG + invisible searchable CJK text layer when jpegBytes is supplied!
  // 3) Embedded lossless JSON payload so AirOffice PDF->Word round-trips 100% faithfully!
  const srcPages = Array.isArray(pages) && pages.length > 0 ? pages : [{ title: metadataTitle, textLines: [] }];

  // Auto-paginate long text-only pages so content beyond line 38 is never truncated
  const expandedPages = [];
  for (const p of srcPages) {
    if (p.jpegBytes) {
      expandedPages.push(p);
      continue;
    }
    const wrapped = [];
    for (const raw of (p.textLines || [])) {
      for (const sub of String(raw ?? "").split("\n")) {
        wrapped.push(...pdfWrapLine(sub, 66));
      }
    }
    if (wrapped.length <= 38) {
      expandedPages.push({ ...p, textLines: wrapped });
    } else {
      for (let i = 0; i < wrapped.length; i += 38) {
        expandedPages.push({
          ...p,
          title: i === 0 ? (p.title || "") : "",
          textLines: wrapped.slice(i, i + 38)
        });
      }
    }
  }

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

  // Fixed Objects:
  // 1: Catalog, 2: Pages, 3: Helvetica (ASCII /F1), 4: Atelier lossless payload,
  // 5: Info dictionary (UTF-16BE Title), 6: Type0 CID CJK Font (/F2), 7: CIDFontType0 Descendant
  const pageStartId = 8;
  const pageObjIds = [];
  let nextId = pageStartId;

  const preparedPages = expandedPages.map((p) => {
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
  pushStr(`<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>`);
  endObj();

  const payloadJson = JSON.stringify({
    title: metadataTitle,
    pages: srcPages.map(p => ({ title: p.title || "", textLines: p.textLines || [] }))
  });
  const payloadBytes = encoder.encode(payloadJson);
  startObj(4);
  pushStr(`<< /Type /AtelierData /Length ${payloadBytes.length} >>\nstream\n`);
  pushBytes(payloadBytes);
  pushStr(`\nendstream`);
  endObj();

  startObj(5);
  pushStr(`<< /Title <${pdfStrToUtf16BeHex(metadataTitle, true)}> /Producer (AirOffice) /Creator (AirOffice) >>`);
  endObj();

  startObj(6);
  pushStr(`<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UCS2-H /DescendantFonts [7 0 R] >>`);
  endObj();

  startObj(7);
  pushStr(`<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 2 >> /DW 1000 /W [ 1 95 500 ] /FontDescriptor << /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [-250 -250 1000 1000] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >> >>`);
  endObj();

  for (const pg of preparedPages) {
    let streamStr = "";
    if (pg.imgId && pg.jpegBytes) {
      // Visual 150-DPI JPEG layer + invisible (3 Tr) searchable CJK text layer for Ctrl+F / copy!
      streamStr = `q\n${pg.w} 0 0 ${pg.h} 0 0 cm\n/Im1 Do\nQ\n`;
      const searchLines = [pg.title, ...(pg.textLines || [])].filter(Boolean).slice(0, 42);
      if (searchLines.length > 0) {
        streamStr += `BT\n3 Tr\n52 ${Math.max(100, pg.h - 60)} Td\n16 TL\n`;
        for (const line of searchLines) {
          streamStr += `${pdfBuildMixedLineOps(line, 10)}T*\n`;
        }
        streamStr += "0 Tr\nET";
      }
    } else {
      streamStr = `BT\n52 ${Math.max(120, pg.h - 60)} Td\n19 TL\n`;
      if (pg.title) {
        streamStr += `${pdfBuildMixedLineOps(pg.title, 15)}T*\nT*\n`;
      }
      for (const line of (pg.textLines || []).slice(0, 40)) {
        streamStr += `${pdfBuildMixedLineOps(line, 11)}T*\n`;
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
    pushStr(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pg.w} ${pg.h}] /Resources << /Font << /F1 3 0 R /F2 6 0 R >>${xObjPart} >> /Contents ${pg.contentId} 0 R >>`);
    endObj();
  }

  const xrefOffset = byteLength;
  const totalObjs = nextId;
  pushStr(`xref\n0 ${totalObjs}\n0000000000 65535 f \n`);
  for (let i = 1; i < totalObjs; i++) {
    const off = String(offsets[i] || 0).padStart(10, "0");
    pushStr(`${off} 00000 n \n`);
  }
  pushStr(`trailer\n<< /Size ${totalObjs} /Root 1 0 R /Info 5 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`);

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
  let detectedEncoding = "utf-8";
  let firstChunk = true;

  while (pos < fileSize) {
    const end = Math.min(fileSize, pos + chunkSize);
    const buf = await file.slice(pos, end).arrayBuffer();
    const bytes = new Uint8Array(buf);
    let idx = 0;
    if (firstChunk) {
      firstChunk = false;
      detectedEncoding = detectTextEncoding(bytes);
      if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
        idx = 3;
      } else if (bytes.length >= 2 && ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff))) {
        idx = 2;
      }
      if (idx < fileSize) pushOffset(idx);
      sampleText = decodeTextBytesAuto(bytes.subarray(idx, Math.min(bytes.length, idx + 8192)), detectedEncoding);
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
    encoding: detectedEncoding,
    sampleText
  };
}

export async function readLargeTextPage(file, index, startLine = 0, limit = 200, query = "") {
  const offsets = index?.offsets;
  const totalLines = index?.totalLines || 0;
  const fileSize = index?.fileSize || file?.size || 0;
  const enc = index?.encoding || "utf-8";
  const lineDec = enc === "utf-8" ? decoder : new TextDecoder(enc, { fatal: false });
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
      out.push({ l: i, text: lineDec.decode(bytes.subarray(relStart, segEnd)) });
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

