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
  // Normalize separators, strip leading '/', and deduplicate by name (last entry wins)
  // so MS Office / WPS / LibreOffice never flag duplicate or absolute archive paths.
  const dedupMap = new Map();
  const orderedNames = [];
  for (const file of (files || [])) {
    if (!file || !file.name) continue;
    const normName = String(file.name).replace(/\\/g, "/").replace(/^\/+/, "");
    if (!normName) continue;
    if (!dedupMap.has(normName)) orderedNames.push(normName);
    dedupMap.set(normName, { name: normName, data: file.data });
  }
  const cleanFiles = orderedNames.map(n => dedupMap.get(n));

  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const file of cleanFiles) {
    const nameBytes = encoder.encode(file.name);
    const dataBytes = typeof file.data === "string" ? encoder.encode(file.data) : (file.data || new Uint8Array(0));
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
  ev.setUint16(8, cleanFiles.length, true);
  ev.setUint16(10, cleanFiles.length, true);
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
  if (method !== 8) {
    throw new Error(`不支持的 ZIP 压缩算法 (method=${method}，如 Deflate64 / BZip2 / 加密归档)`);
  }
  if (typeof DecompressionStream !== "undefined") {
    const stream = createSliceReadableStream(rawSlice).pipeThrough(new DecompressionStream("deflate-raw"));
    const resp = new Response(stream);
    return new Uint8Array(await resp.arrayBuffer());
  }
  throw new Error("当前运行环境缺少 DecompressionStream，无法解压 Deflate 数据");
}

export async function readZip(buffer, options = {}) {
  const lazy = !!options.lazy;
  const maxEagerEntryBytes = Number(options.maxEagerEntryBytes) || 0;
  const skipEagerExts = options.skipEagerExts instanceof RegExp ? options.skipEagerExts : null;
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
    const nameEnd = Math.min(bytes.length, cdPos + 46 + nameLen);
    const name = decoder.decode(bytes.subarray(cdPos + 46, nameEnd));

    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOffset === 0xffffffff) {
      const ext64 = parseZipExtra64(view, cdPos + 46 + nameLen, extraLen, compSize, uncompSize, localOffset);
      compSize = ext64.compSize;
      uncompSize = ext64.uncompSize;
      localOffset = ext64.localOffset;
    }

    cdPos += 46 + nameLen + extraLen + commentLen;

    if (localOffset < 0 || localOffset + 30 > bytes.length) continue;
    if (view.getUint32(localOffset, true) !== 0x04034b50) continue;
    if (method !== 0 && method !== 8) {
      throw new Error(`文件 "${name}" 使用了不支持的 ZIP 压缩算法 (method=${method})`);
    }

    const lNameLen = view.getUint16(localOffset + 26, true);
    const lExtraLen = view.getUint16(localOffset + 28, true);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    if (dataStart < 0 || dataStart > bytes.length) continue;
    const safeCompSize = Math.max(0, Math.min(compSize, bytes.length - dataStart));
    metaMap.set(name, { method, compSize: safeCompSize, uncompSize, dataStart });

    const skipEager =
      lazy ||
      (maxEagerEntryBytes > 0 && uncompSize > maxEagerEntryBytes) ||
      (skipEagerExts !== null && skipEagerExts.test(name));

    if (!skipEager) {
      const rawSlice = bytes.subarray(dataStart, dataStart + safeCompSize);
      const dataBytes = await decompressBytes(rawSlice, method);
      entries.set(name, dataBytes);
    }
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
    if (m.method !== 0 && m.method !== 8) {
      throw new Error(`不支持的 ZIP 压缩算法 (method=${m.method})`);
    }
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
    const name = decoder.decode(cdBytes.subarray(p + 46, Math.min(cdBytes.length, p + 46 + nameLen)));

    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOffset === 0xffffffff) {
      const ext64 = parseZipExtra64(cdView, p + 46 + nameLen, extraLen, compSize, uncompSize, localOffset);
      compSize = ext64.compSize;
      uncompSize = ext64.uncompSize;
      localOffset = ext64.localOffset;
    }

    p += 46 + nameLen + extraLen + commentLen;
    if (localOffset < 0 || localOffset + 30 > totalSize) continue;
    if (method !== 0 && method !== 8) {
      throw new Error(`文件 "${name}" 使用了不支持的 ZIP 压缩算法 (method=${method})`);
    }
    metaMap.set(name, { method, compSize, uncompSize, localOffset, dataStart: -1 });
  }

  const resolveDataStart = async (m) => {
    if (m.dataStart >= 0) return m.dataStart;
    if (m.localOffset < 0 || m.localOffset + 30 > totalSize) {
      throw new Error("无效的本地 ZIP 文件头偏移");
    }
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
    if (m.method !== 0 && m.method !== 8) {
      throw new Error(`不支持的 ZIP 压缩算法 (method=${m.method})`);
    }
    const ds = await resolveDataStart(m);
    const sliceBlob = blob.slice(ds, Math.min(totalSize, ds + m.compSize));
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
    getStream: () => null,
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
const SKIP_OVERSIZED_MEDIA_EXTS = /\.(mp4|mov|avi|wmv|mkv|wav|mp3|m4v|webm|flac|bin)$/i;

export function exportDocxFromBlocks(blocks, titleOrOptions = "AirOffice Document") {
  return buildZip(buildRichDocxFiles(blocks, titleOrOptions));
}

export { extractRichBlocksFromEditor };

export async function importDocxWithMeta(buffer) {
  const zip = await readZip(buffer, {
    maxEagerEntryBytes: 15 * 1024 * 1024,
    skipEagerExts: SKIP_OVERSIZED_MEDIA_EXTS
  });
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

export function exportXlsx(sheets, opts = {}) {
  return buildZip(buildStyledXlsxFiles(sheets, colIndexToLetter, opts));
}

export async function importXlsxBuffer(input, options = {}) {
  const zip = await readZip(input, { lazy: true });
  return importXlsxRich(zip, options);
}

export function exportCsv(grid2D) {
  const lines = grid2D.map(row =>
    row.map(val => {
      const s = String(val ?? "");
      if (s.includes(",") || s.includes('"') || s.includes("\n") || s.includes("\r")) {
        return `"${s.replace(/"/g, '""')}"`;
      }
      return s;
    }).join(",")
  );
  // Prepend UTF-8 BOM so Windows Excel/WPS opens Chinese cleanly without mojibake!
  return "\uFEFF" + lines.join("\r\n");
}

export function parseCsv(text) {
  const clean = String(text ?? "").replace(/^\uFEFF/, "");
  const rows = [];
  let row = [];
  let cur = "";
  let inQuotes = false;
  let fieldQuoted = false;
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
      if (ch === '"' && cur.length === 0 && !fieldQuoted) {
        inQuotes = true;
        fieldQuoted = true;
      } else if (ch === ",") {
        row.push(cur);
        cur = "";
        fieldQuoted = false;
      } else if (ch === "\n") {
        row.push(cur);
        rows.push(row);
        row = [];
        cur = "";
        fieldQuoted = false;
      } else if (ch === "\r") {
        if (clean[i + 1] === "\n") continue;
        row.push(cur);
        rows.push(row);
        row = [];
        cur = "";
        fieldQuoted = false;
      } else {
        cur += ch;
      }
    }
  }
  if (cur.length > 0 || row.length > 0 || fieldQuoted) {
    row.push(cur);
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
  let atFieldStart = true;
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

    const isUtf16Le = detectedEncoding === "utf-16le";
    const isUtf16Be = detectedEncoding === "utf-16be";

    if (isUtf16Le || isUtf16Be) {
      // Exact 2-byte code-unit scan so CJK high bytes (0x0A) never falsely split rows
      const delimCode = isTsv ? 9 : 44;
      for (; i + 1 < bytes.length; i += 2) {
        const cu = isUtf16Le ? (bytes[i] | (bytes[i + 1] << 8)) : ((bytes[i] << 8) | bytes[i + 1]);
        if (!isTsv && cu === 34) {
          if (inQuotes) {
            if (i + 3 < bytes.length) {
              const nextCu = isUtf16Le ? (bytes[i + 2] | (bytes[i + 3] << 8)) : ((bytes[i + 2] << 8) | bytes[i + 3]);
              if (nextCu === 34) { i += 2; continue; }
            }
            inQuotes = false;
          } else if (atFieldStart) {
            inQuotes = true;
            atFieldStart = false;
          }
        } else if (!inQuotes && cu === delimCode) {
          atFieldStart = true;
        } else if (!inQuotes && cu === 10) {
          const nextRowPos = chunkStart + i + 2;
          if (nextRowPos < fileSize) pushOffset(nextRowPos);
          atFieldStart = true;
        } else if (cu !== 13) {
          atFieldStart = false;
        }
      }
    } else if (isTsv || (!inQuotes && bytes.indexOf(34, i) === -1)) {
      // Fast SIMD memchr path whenever current chunk has no unclosed or embedded double-quotes!
      let nl = bytes.indexOf(10, i);
      let lastNl = -1;
      while (nl !== -1) {
        lastNl = nl;
        const nextRowPos = chunkStart + nl + 1;
        if (nextRowPos < fileSize) pushOffset(nextRowPos);
        nl = bytes.indexOf(10, nl + 1);
      }
      if (bytes.length > i) {
        const tailStart = lastNl >= i ? lastNl + 1 : i;
        if (tailStart >= bytes.length) {
          atFieldStart = true;
        } else {
          const lastByte = bytes[bytes.length - 1];
          atFieldStart = lastByte === 44 || lastByte === 10 || (isTsv && lastByte === 9);
        }
      }
    } else {
      const delimByte = isTsv ? 9 : 44;
      for (; i < bytes.length; i++) {
        const b = bytes[i];
        if (b === 34) {
          if (inQuotes) {
            if (i + 1 < bytes.length && bytes[i + 1] === 34) {
              i++;
              continue;
            }
            inQuotes = false;
          } else if (atFieldStart) {
            inQuotes = true;
            atFieldStart = false;
          }
        } else if (!inQuotes && b === delimByte) {
          atFieldStart = true;
        } else if (!inQuotes && b === 10) {
          const nextRowPos = chunkStart + i + 1;
          if (nextRowPos < fileSize) pushOffset(nextRowPos);
          atFieldStart = true;
        } else if (b !== 13) {
          atFieldStart = false;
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
export function exportPptx(slides, opts = {}) {
  return buildZip(buildRichPptxFiles(slides, opts));
}

export async function importPptxBuffer(buffer) {
  const zip = await readZip(buffer, {
    maxEagerEntryBytes: 15 * 1024 * 1024,
    skipEagerExts: SKIP_OVERSIZED_MEDIA_EXTS
  });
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

const _sigImageCache = new Map();

export async function preloadPdfAnnotationImages(pages) {
  if (typeof Image === "undefined" || !Array.isArray(pages)) return;
  const tasks = [];
  for (const pg of pages) {
    for (const a of (pg?.annotations || [])) {
      if (a?.type === "signature" && a.imgUrl && !_sigImageCache.has(a.imgUrl)) {
        tasks.push(new Promise((resolve) => {
          const img = new Image();
          img.onload = () => {
            _sigImageCache.set(a.imgUrl, img);
            resolve();
          };
          img.onerror = () => resolve();
          img.src = a.imgUrl;
        }));
      }
    }
  }
  if (tasks.length > 0) await Promise.all(tasks);
}

function formatPdfBatesLabel(bates, pageIdx) {
  if (!bates?.enabled) return "";
  const prefix = String(bates.prefix ?? "CONF-");
  const start = Math.max(0, Number(bates.start) || 1);
  const pad = Math.max(2, Math.min(8, Number(bates.pad) || 4));
  return `${prefix}${String(start + pageIdx).padStart(pad, "0")}`;
}

function strokeSvgPathFallback(ctx, dStr) {
  const tokens = String(dStr || "").trim().split(/\s+/);
  ctx.beginPath();
  for (let i = 0; i < tokens.length; i++) {
    const cmd = tokens[i];
    if ((cmd === "M" || cmd === "L") && i + 2 < tokens.length) {
      const x = Number(tokens[i + 1]);
      const y = Number(tokens[i + 2]);
      if (Number.isFinite(x) && Number.isFinite(y)) {
        if (cmd === "M") ctx.moveTo(x, y);
        else ctx.lineTo(x, y);
      }
      i += 2;
    }
  }
  ctx.stroke();
}

export function paintPdfPageToCanvas(ctx, pg, pageIdx, totalSrcPages, pxW, pxH, opts = {}) {
  const fontStack = '"Calibri", "DengXian", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", sans-serif';
  const baseW = opts.frameWidth || 760;
  const baseH = opts.frameHeight || 1040;
  const sx = pxW / baseW;
  const sy = pxH / baseH;
  const padX = Math.round(64 * sx);
  const maxTextW = pxW - padX * 2;
  const watermark = String(opts.watermark ?? pg.watermark ?? "").trim();
  const bates = opts.bates || pg.bates || null;
  const showPageNumbers = !!(opts.showPageNumbers ?? pg.showPageNumbers);
  const sliceIdx = opts.sliceIdx || 0;

  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, pxW, pxH);

  if (watermark) {
    ctx.save();
    ctx.font = `600 ${Math.round(38 * sx)}px ${fontStack}`;
    ctx.fillStyle = "rgba(148, 163, 184, 0.16)";
    ctx.textAlign = "center";
    const positions = [
      [pxW * 0.28, pxH * 0.24], [pxW * 0.72, pxH * 0.24],
      [pxW * 0.50, pxH * 0.50],
      [pxW * 0.28, pxH * 0.76], [pxW * 0.72, pxH * 0.76]
    ];
    for (const [wx, wy] of positions) {
      ctx.save();
      ctx.translate(wx, wy);
      ctx.rotate(-Math.PI / 6);
      ctx.fillText(watermark, 0, 0);
      ctx.restore();
    }
    ctx.restore();
  }

  let y = Math.round(72 * sy);
  const headerText = String(bates?.headerText || "").trim();
  if (showPageNumbers || headerText) {
    ctx.save();
    ctx.font = `400 ${Math.round(11.5 * sy)}px ${fontStack}`;
    ctx.fillStyle = "#78716C";
    if (headerText) {
      ctx.textAlign = "left";
      ctx.fillText(headerText, padX, y);
    }
    if (showPageNumbers) {
      ctx.textAlign = "right";
      ctx.fillText(`${pageIdx + 1} / ${Math.max(1, totalSrcPages)}`, pxW - padX, y);
    }
    ctx.strokeStyle = "#E7E5E4";
    ctx.lineWidth = Math.max(1, sx);
    ctx.beginPath();
    ctx.moveTo(padX, y + Math.round(12 * sy));
    ctx.lineTo(pxW - padX, y + Math.round(12 * sy));
    ctx.stroke();
    ctx.restore();
    y += Math.round(42 * sy);
  } else {
    y = Math.round(88 * sy);
  }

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

  if (pg.title && sliceIdx === 0) {
    const titleFont = `700 ${Math.round(21 * sy)}px ${fontStack}`;
    ctx.font = titleFont;
    ctx.fillStyle = "#181715";
    ctx.textAlign = "left";
    const titleLines = wrapCanvasLines(pg.title, titleFont).slice(0, 3);
    for (const tl of titleLines) {
      ctx.fillText(tl, padX, y);
      y += Math.round(30 * sy);
    }
    y += Math.round(10 * sy);
  }

  const bodyFontSize = Math.round(14.5 * sy);
  const bodyFont = `400 ${bodyFontSize}px ${fontStack}`;
  const lineStep = Math.round(25.5 * sy);
  const drawnLineBoxes = []; // { text, top, bottom, rawIdx }

  const linesToDraw = opts.preWrappedSlice || (() => {
    const items = [];
    (pg.textLines || []).forEach((rawLine, rawIdx) => {
      const wrapped = wrapCanvasLines(rawLine, bodyFont);
      wrapped.forEach((wl, wIdx) => items.push({ text: wl, rawIdx, isEndOfPara: wIdx === wrapped.length - 1 }));
    });
    return items;
  })();

  ctx.font = bodyFont;
  ctx.textAlign = "left";
  for (const item of linesToDraw) {
    const lineObj = typeof item === "string" ? { text: item, rawIdx: -1, isEndOfPara: false } : item;
    if (y > pxH - Math.round(58 * sy)) break;
    const top = y - bodyFontSize;
    const bottom = y + Math.round(6 * sy);
    if (lineObj.rawIdx >= 0 && pg.highlightedIdx === lineObj.rawIdx && lineObj.text) {
      const tw = Math.min(maxTextW, ctx.measureText(lineObj.text).width + 8 * sx);
      ctx.fillStyle = "#FEF08A";
      ctx.fillRect(padX - 4 * sx, top - 2 * sy, tw, bodyFontSize + 8 * sy);
    }
    ctx.fillStyle = "#23211E";
    ctx.font = bodyFont;
    ctx.fillText(lineObj.text, padX, y);
    drawnLineBoxes.push({ text: lineObj.text, top, bottom, rawIdx: lineObj.rawIdx });
    y += lineStep + (lineObj.isEndOfPara ? Math.round(8 * sy) : 0);
  }

  // Freehand SVG Ink Strokes
  if (sliceIdx === 0 && Array.isArray(pg.inkStrokes) && pg.inkStrokes.length > 0) {
    for (const st of pg.inkStrokes) {
      if (!st?.d) continue;
      ctx.save();
      ctx.scale(sx, sy);
      ctx.strokeStyle = st.color || "#DC2626";
      ctx.lineWidth = Number(st.width) || 2.8;
      ctx.lineCap = "round";
      ctx.lineJoin = "round";
      if (typeof Path2D !== "undefined") {
        try {
          ctx.stroke(new Path2D(st.d));
        } catch (_) {
          strokeSvgPathFallback(ctx, st.d);
        }
      } else {
        strokeSvgPathFallback(ctx, st.d);
      }
      ctx.restore();
    }
  }

  const redactBoxes = [];
  // All 10 PDF Annotation Types
  if (sliceIdx === 0 && Array.isArray(pg.annotations)) {
    for (const a of pg.annotations) {
      if (!a) continue;
      const ax = (Number(a.x) || 80) * sx;
      const ay = (Number(a.y) || 200) * sy;
      if (a.type === "seal") {
        const r = 48 * sx;
        ctx.save();
        ctx.strokeStyle = "#DC2626";
        ctx.lineWidth = 3 * sx;
        ctx.fillStyle = "rgba(254, 226, 226, 0.22)";
        ctx.beginPath();
        ctx.arc(ax + r, ay + r, r, 0, Math.PI * 2);
        ctx.fill();
        ctx.stroke();
        ctx.fillStyle = "#DC2626";
        ctx.textAlign = "center";
        ctx.font = `700 ${Math.round(13 * sy)}px ${fontStack}`;
        ctx.fillText("★", ax + r, ay + Math.round(28 * sy));
        const sLines = String(a.text || "已审核").split("\n").slice(0, 3);
        sLines.forEach((sl, si) => ctx.fillText(sl, ax + r, ay + Math.round((46 + si * 16) * sy)));
        ctx.restore();
      } else if (a.type === "stamp") {
        const col = a.color || "#15803D";
        const sw = (Number(a.w) || 184) * sx;
        const sh = (Number(a.h) || 56) * sy;
        ctx.save();
        ctx.fillStyle = "rgba(255, 255, 255, 0.92)";
        ctx.strokeStyle = col;
        ctx.lineWidth = 2.5 * sx;
        ctx.fillRect(ax, ay, sw, sh);
        ctx.strokeRect(ax, ay, sw, sh);
        ctx.lineWidth = 1 * sx;
        ctx.strokeRect(ax + 4 * sx, ay + 4 * sy, sw - 8 * sx, sh - 8 * sy);
        ctx.fillStyle = col;
        ctx.textAlign = "left";
        ctx.font = `700 ${Math.round(15 * sy)}px ${fontStack}`;
        ctx.fillText(`${a.icon || "✓"} ${a.title || "已审阅"}`.slice(0, 18), ax + 12 * sx, ay + 25 * sy);
        ctx.font = `600 ${Math.round(10 * sy)}px ${fontStack}`;
        ctx.fillText(`${a.sub || "APPROVED"}${a.date ? ` · ${a.date}` : ""}`.slice(0, 28), ax + 12 * sx, ay + 44 * sy);
        ctx.restore();
      } else if (a.type === "sticky") {
        const sw = (Number(a.w) || 210) * sx;
        const noteLines = wrapCanvasLines(String(a.text || ""), `400 ${Math.round(12.5 * sy)}px ${fontStack}`).slice(0, 4);
        const sh = Math.max(54 * sy, (24 + noteLines.length * 17) * sy);
        ctx.save();
        ctx.fillStyle = "#FEF3C7";
        ctx.strokeStyle = "#F59E0B";
        ctx.lineWidth = 1.8 * sx;
        ctx.fillRect(ax, ay, sw, sh);
        ctx.strokeRect(ax, ay, sw, sh);
        ctx.fillStyle = "#78350F";
        ctx.textAlign = "left";
        ctx.font = `500 ${Math.round(12.5 * sy)}px ${fontStack}`;
        noteLines.forEach((nl, ni) => ctx.fillText(nl, ax + 10 * sx, ay + (22 + ni * 17) * sy));
        ctx.restore();
      } else if (a.type === "redact") {
        const rw = (Number(a.w) || 220) * sx;
        const rh = (Number(a.h) || 32) * sy;
        ctx.save();
        ctx.fillStyle = "#0F172A";
        ctx.fillRect(ax, ay, rw, rh);
        ctx.restore();
        redactBoxes.push({ x1: ax, y1: ay, x2: ax + rw, y2: ay + rh });
      } else if (a.type === "rect") {
        const rw = (Number(a.w) || 210) * sx;
        const rh = (Number(a.h) || 88) * sy;
        ctx.save();
        ctx.strokeStyle = a.color || "#DC2626";
        ctx.lineWidth = 2.6 * sx;
        ctx.strokeRect(ax, ay, rw, rh);
        ctx.restore();
      } else if (a.type === "arrow") {
        const aw = (Number(a.w) || 130) * sx;
        const ah = (Number(a.h) || 44) * sy;
        const x1 = ax + (6 / 130) * aw;
        const y1 = ay + (36 / 44) * ah;
        const x2 = ax + (116 / 130) * aw;
        const y2 = ay + (10 / 44) * ah;
        ctx.save();
        ctx.strokeStyle = a.color || "#DC2626";
        ctx.lineWidth = 3 * sx;
        ctx.lineCap = "round";
        ctx.lineJoin = "round";
        ctx.beginPath();
        ctx.moveTo(x1, y1);
        ctx.lineTo(x2, y2);
        ctx.stroke();
        ctx.beginPath();
        ctx.moveTo(ax + (102 / 130) * aw, ay + (4 / 44) * ah);
        ctx.lineTo(ax + (120 / 130) * aw, ay + (9 / 44) * ah);
        ctx.lineTo(ax + (109 / 130) * aw, ay + (24 / 44) * ah);
        ctx.stroke();
        ctx.restore();
      } else if (a.type === "formfill") {
        const fSize = Math.round((Number(a.fontSize) || 22) * sy);
        ctx.save();
        ctx.fillStyle = a.color || "#15803D";
        ctx.font = `700 ${fSize}px ${fontStack}`;
        ctx.textAlign = "left";
        ctx.fillText(String(a.text || "✓"), ax, ay + fSize);
        ctx.restore();
      } else if (a.type === "signature") {
        const sigImg = a._imgEl || (a.imgUrl ? _sigImageCache.get(a.imgUrl) : null);
        const sw = (Number(a.w) || 190) * sx;
        if (sigImg && sigImg.complete && sigImg.naturalWidth > 0) {
          const ratio = sigImg.naturalHeight / sigImg.naturalWidth;
          const sh = a.h ? Number(a.h) * sy : sw * ratio;
          ctx.drawImage(sigImg, ax, ay, sw, sh);
        } else {
          const sh = (Number(a.h) || 56) * sy;
          ctx.save();
          ctx.strokeStyle = "#1E293B";
          ctx.lineWidth = 1.5 * sx;
          ctx.strokeRect(ax, ay, sw, sh);
          ctx.fillStyle = "#1E293B";
          ctx.font = `italic 600 ${Math.round(15 * sy)}px ${fontStack}`;
          ctx.textAlign = "center";
          ctx.fillText("已附手写电子签名", ax + sw / 2, ay + sh * 0.6);
          ctx.restore();
        }
      } else {
        // Freetext ("text" or custom)
        const txt = String(a.text || "");
        ctx.save();
        ctx.font = `600 ${Math.round(13 * sy)}px ${fontStack}`;
        const tw = Math.min(maxTextW, Math.max(80 * sx, ctx.measureText(txt).width + 20 * sx));
        const th = 28 * sy;
        ctx.fillStyle = "rgba(255, 255, 255, 0.94)";
        ctx.fillRect(ax, ay, tw, th);
        ctx.strokeStyle = a.color || "#DC2626";
        ctx.lineWidth = 1.5 * sx;
        ctx.setLineDash([5 * sx, 3 * sx]);
        ctx.strokeRect(ax, ay, tw, th);
        ctx.setLineDash([]);
        ctx.fillStyle = "#991B1B";
        ctx.textAlign = "left";
        ctx.fillText(txt, ax + 8 * sx, ay + 19 * sy);
        ctx.restore();
      }
    }
  }

  // Bates Numbering Footer
  const batesCode = formatPdfBatesLabel(bates, pageIdx);
  if (batesCode) {
    ctx.save();
    ctx.fillStyle = "#475569";
    ctx.font = `600 ${Math.round(11.5 * sy)}px monospace`;
    ctx.textAlign = "right";
    ctx.fillText(batesCode, pxW - padX, pxH - Math.round(28 * sy));
    ctx.restore();
  }

  // Scrub any drawn text lines overlapped by a redaction box so searchable PDF layer never leaks secrets
  const scrubbedLines = [];
  const redactedRawIndices = new Set();
  for (const lb of drawnLineBoxes) {
    const hitRedact = redactBoxes.some(rb => lb.bottom >= rb.y1 + 2 && lb.top <= rb.y2 - 2);
    if (hitRedact) {
      if (lb.rawIdx >= 0) redactedRawIndices.add(lb.rawIdx);
    } else if (lb.text) {
      scrubbedLines.push(lb.text);
    }
  }

  return { scrubbedLines, redactedRawIndices };
}

export function buildRasterizedTextPages(pages, opts = {}) {
  const srcPages = Array.isArray(pages) && pages.length > 0 ? pages : [{ title: "AirOffice", textLines: [] }];
  if (typeof document === "undefined") return srcPages;

  const isLandscape = !!opts.landscape;
  const widthPt = opts.widthPt || (isLandscape ? 842 : 595);
  const heightPt = opts.heightPt || (isLandscape ? 595 : 842);
  const pxW = isLandscape ? 1684 : 1190;
  const pxH = isLandscape ? 1190 : 1684;
  const fontStack = '"Calibri", "DengXian", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", sans-serif';
  const baseW = opts.frameWidth || 760;
  const baseH = opts.frameHeight || 1040;
  const sx = pxW / baseW;
  const sy = pxH / baseH;
  const padX = Math.round(64 * sx);
  const maxTextW = pxW - padX * 2;
  const out = [];

  srcPages.forEach((pg, pageIdx) => {
    if (pg.jpegBytes) {
      out.push(pg);
      return;
    }
    try {
      const canvas = document.createElement("canvas");
      canvas.width = pxW;
      canvas.height = pxH;
      const ctx = canvas.getContext("2d");
      if (!ctx) {
        out.push(pg);
        return;
      }

      const bodyFont = `400 ${Math.round(14.5 * sy)}px ${fontStack}`;
      ctx.font = bodyFont;
      const allWrapped = [];
      (pg.textLines || []).forEach((rawLine, rawIdx) => {
        const subLines = [];
        for (const raw of String(rawLine ?? "").split("\n")) {
          if (!raw) { subLines.push(""); continue; }
          let cur = "";
          for (const ch of raw) {
            if (ctx.measureText(cur + ch).width > maxTextW && cur) {
              subLines.push(cur);
              cur = ch;
            } else {
              cur += ch;
            }
          }
          if (cur) subLines.push(cur);
        }
        subLines.forEach((wl, wIdx) => {
          allWrapped.push({ text: wl, rawIdx, isEndOfPara: wIdx === subLines.length - 1 });
        });
      });

      const linesPerPage = isLandscape ? 22 : 32;
      const pageSlices = [];
      for (let i = 0; i < Math.max(1, allWrapped.length); i += linesPerPage) {
        pageSlices.push(allWrapped.slice(i, i + linesPerPage));
      }

      pageSlices.forEach((sliceItems, sliceIdx) => {
        const { scrubbedLines, redactedRawIndices } = paintPdfPageToCanvas(
          ctx,
          pg,
          pageIdx,
          srcPages.length,
          pxW,
          pxH,
          { ...opts, sliceIdx, preWrappedSlice: sliceItems }
        );

        const annotSearchNotes = sliceIdx === 0
          ? (pg.annotations || []).map(a => {
              if (!a || a.type === "redact") return "";
              if (a.type === "seal") return `[印章: ${String(a.text || "").replace(/\n/g, " ")}]`;
              if (a.type === "stamp") return `[${a.title || ""} ${a.sub || ""} ${a.date || ""}]`;
              if (a.type === "sticky") return `[便签: ${a.text || ""}]`;
              if (a.type === "signature") return "";
              return String(a.text || "");
            }).filter(Boolean)
          : [];

        const dataUrl = canvas.toDataURL("image/jpeg", 0.90);
        const b64 = dataUrl.split(",")[1] || "";
        const bin = atob(b64);
        const jpegBytes = new Uint8Array(bin.length);
        for (let k = 0; k < bin.length; k++) jpegBytes[k] = bin.charCodeAt(k);

        const cleanRawTextLines = (pg.textLines || []).map((line, rIdx) =>
          redactedRawIndices.has(rIdx) ? "[████████ 已脱敏]" : line
        );

        out.push({
          title: sliceIdx === 0 ? (pg.title || "") : `${pg.title || ""} (${sliceIdx + 1})`,
          textLines: [...scrubbedLines, ...annotSearchNotes],
          rawSourcePage: sliceIdx === 0 ? {
            title: pg.title || "",
            textLines: cleanRawTextLines,
            rotation: pg.rotation || 0,
            highlightedIdx: typeof pg.highlightedIdx === "number" ? pg.highlightedIdx : -1,
            annotations: (pg.annotations || []).map(a => a?.type === "redact" ? { ...a, text: "████████" } : a),
            inkStrokes: pg.inkStrokes || []
          } : null,
          rotation: pg.rotation || 0,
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
  });
  return out;
}

export async function buildRasterizedTextPagesAsync(pages, opts = {}) {
  await preloadPdfAnnotationImages(pages);
  return buildRasterizedTextPages(pages, opts);
}

function scrubPageRedactionsForPdf(pg) {
  const annots = Array.isArray(pg.annotations) ? pg.annotations : [];
  const redacts = annots.filter(a => a && a.type === "redact");
  if (redacts.length === 0) return pg;
  const rawLines = Array.isArray(pg.textLines) ? [...pg.textLines] : [];
  for (const r of redacts) {
    if (typeof r.lineIdx === "number" && r.lineIdx >= 0 && r.lineIdx < rawLines.length) {
      rawLines[r.lineIdx] = "[████████ 已脱敏]";
    } else if (r.targetText) {
      for (let i = 0; i < rawLines.length; i++) {
        rawLines[i] = String(rawLines[i] || "").split(String(r.targetText)).join("████████");
      }
    } else if (Number.isFinite(Number(r.y))) {
      // Estimate covered line index on 760x1040 page frame (title ~128px, ~39px per paragraph)
      const ry1 = Number(r.y);
      const ry2 = ry1 + (Number(r.h) || 32);
      for (let i = 0; i < rawLines.length; i++) {
        const ly = 132 + i * 38;
        if (ly + 18 >= ry1 && ly - 14 <= ry2) {
          rawLines[i] = "[████████ 已脱敏]";
        }
      }
    }
  }
  return {
    ...pg,
    textLines: rawLines,
    annotations: annots.map(a => a?.type === "redact" ? { ...a, text: "████████" } : a)
  };
}

export function buildPdfBinary(pages, metadataTitle = "AirOffice PDF Document", opts = {}) {
  // pages: Array<{ title?: string, textLines: string[], jpegBytes?: Uint8Array, widthPt?: number, heightPt?: number, rotation?: number }>
  const rawPages = Array.isArray(pages) && pages.length > 0 ? pages : [{ title: metadataTitle, textLines: [] }];
  const srcPages = opts.scrubRedactions === false
    ? rawPages
    : rawPages.map(p => p.rawSourcePage ? p : scrubPageRedactionsForPdf(p));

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

  pushStr("%PDF-1.4\n");
  pushBytes(new Uint8Array([0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a]));

  // Fixed Objects:
  // 1: Catalog, 2: Pages, 3: Helvetica (ASCII /F1), 4: Atelier lossless payload,
  // 5: Info dictionary, 6: Type0 CID CJK Font (/F2), 7: CIDFontType0 Descendant
  let nextId = 8;
  const pageObjIds = [];

  const preparedPages = expandedPages.map((p) => {
    const pageId = nextId++;
    const contentId = nextId++;
    const imgId = p.jpegBytes ? nextId++ : null;
    pageObjIds.push(pageId);
    const rot = ((Number(p.rotation) || 0) % 360 + 360) % 360;
    return {
      ...p,
      pageId,
      contentId,
      imgId,
      rotation: [90, 180, 270].includes(rot) ? rot : 0,
      w: p.widthPt || 595,
      h: p.heightPt || 842
    };
  });

  const validBookmarks = Array.isArray(opts.bookmarks)
    ? opts.bookmarks.filter(b => b && b.label).map(b => ({
        label: String(b.label),
        pageIdx: Math.max(0, Math.min(pageObjIds.length - 1, Number(b.pageIdx) || 0))
      }))
    : [];
  const outlinesRootId = validBookmarks.length > 0 ? nextId++ : null;
  const outlineItemIds = validBookmarks.map(() => nextId++);

  startObj(1);
  pushStr(`<< /Type /Catalog /Pages 2 0 R /AtelierPayload 4 0 R${outlinesRootId ? ` /Outlines ${outlinesRootId} 0 R` : ""} >>`);
  endObj();

  startObj(2);
  pushStr(`<< /Type /Pages /Kids [${pageObjIds.map(id => `${id} 0 R`).join(" ")}] /Count ${pageObjIds.length} >>`);
  endObj();

  startObj(3);
  pushStr(`<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>`);
  endObj();

  const atelierPages = [];
  for (const p of srcPages) {
    if (p.rawSourcePage) {
      atelierPages.push(p.rawSourcePage);
    } else if (!p.jpegBytes || srcPages.length === 1) {
      atelierPages.push({
        title: p.title || "",
        textLines: p.textLines || [],
        rotation: p.rotation || 0,
        highlightedIdx: typeof p.highlightedIdx === "number" ? p.highlightedIdx : -1,
        annotations: p.annotations || [],
        inkStrokes: p.inkStrokes || []
      });
    }
  }
  const payloadObj = {
    title: metadataTitle,
    watermark: opts.watermark || "",
    showPageNumbers: !!opts.showPageNumbers,
    meta: opts.meta || null,
    bates: opts.bates || null,
    bookmarks: opts.bookmarks || [],
    pages: atelierPages.length > 0
      ? atelierPages
      : srcPages.map(p => ({ title: p.title || "", textLines: p.textLines || [] }))
  };
  const payloadBytes = encoder.encode(JSON.stringify(payloadObj));
  startObj(4);
  pushStr(`<< /Type /AtelierData /Length ${payloadBytes.length} >>\nstream\n`);
  pushBytes(payloadBytes);
  pushStr(`\nendstream`);
  endObj();

  const meta = opts.meta || {};
  const nowPdfDate = (() => {
    const d = new Date();
    const p2 = n => String(n).padStart(2, "0");
    return `D:${d.getUTCFullYear()}${p2(d.getUTCMonth() + 1)}${p2(d.getUTCDate())}${p2(d.getUTCHours())}${p2(d.getUTCMinutes())}${p2(d.getUTCSeconds())}Z`;
  })();
  const infoParts = [`/Title <${pdfStrToUtf16BeHex(metadataTitle, true)}>`];
  if (meta.author) infoParts.push(`/Author <${pdfStrToUtf16BeHex(meta.author, true)}>`);
  if (meta.subject) infoParts.push(`/Subject <${pdfStrToUtf16BeHex(meta.subject, true)}>`);
  if (meta.keywords) infoParts.push(`/Keywords <${pdfStrToUtf16BeHex(meta.keywords, true)}>`);
  infoParts.push(`/CreationDate (${nowPdfDate})`, `/ModDate (${nowPdfDate})`, `/Producer (AirOffice)`, `/Creator (AirOffice)`);
  startObj(5);
  pushStr(`<< ${infoParts.join(" ")} >>`);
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
      streamStr = `q\n${pg.w} 0 0 ${pg.h} 0 0 cm\n/Im1 Do\nQ\n`;
      const searchLines = [pg.title, ...(pg.textLines || [])].filter(Boolean).slice(0, 46);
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
    const rotPart = pg.rotation ? ` /Rotate ${pg.rotation}` : "";
    startObj(pg.pageId);
    pushStr(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pg.w} ${pg.h}]${rotPart} /Resources << /Font << /F1 3 0 R /F2 6 0 R >>${xObjPart} >> /Contents ${pg.contentId} 0 R >>`);
    endObj();
  }

  if (outlinesRootId && outlineItemIds.length > 0) {
    startObj(outlinesRootId);
    pushStr(`<< /Type /Outlines /First ${outlineItemIds[0]} 0 R /Last ${outlineItemIds[outlineItemIds.length - 1]} 0 R /Count ${outlineItemIds.length} >>`);
    endObj();
    validBookmarks.forEach((bm, idx) => {
      const itemId = outlineItemIds[idx];
      const prevPart = idx > 0 ? ` /Prev ${outlineItemIds[idx - 1]} 0 R` : "";
      const nextPart = idx + 1 < outlineItemIds.length ? ` /Next ${outlineItemIds[idx + 1]} 0 R` : "";
      const destPageId = pageObjIds[bm.pageIdx] || pageObjIds[0];
      startObj(itemId);
      pushStr(`<< /Title <${pdfStrToUtf16BeHex(bm.label, true)}> /Parent ${outlinesRootId} 0 R${prevPart}${nextPart} /Dest [${destPageId} 0 R /Fit] >>`);
      endObj();
    });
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

/* --- PDF Generic Stream, ToUnicode CMap, Hex/Literal & FlateDecode Parser --- */
const latin1Decoder = new TextDecoder("latin1");

function decodePdfUtf16BeHex(cleanHex) {
  const hex = cleanHex.startsWith("FEFF") ? cleanHex.slice(4) : cleanHex;
  let out = "";
  for (let i = 0; i + 3 < hex.length; i += 4) {
    const code = parseInt(hex.slice(i, i + 4), 16);
    if (!Number.isNaN(code) && code > 0) out += String.fromCharCode(code);
  }
  return out;
}

function decodePdfLiteralString(inner) {
  let raw = "";
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i];
    if (ch !== "\\") {
      raw += ch;
      continue;
    }
    const next = inner[++i];
    if (next === undefined) break;
    if (next === "n") raw += "\n";
    else if (next === "r") raw += "\r";
    else if (next === "t") raw += "\t";
    else if (next === "b") raw += "\b";
    else if (next === "f") raw += "\f";
    else if (next === "\r") {
      if (inner[i + 1] === "\n") i++;
    } else if (next === "\n") {
      // ignore escaped newline continuation
    } else if (next >= "0" && next <= "7") {
      let oct = next;
      if (inner[i + 1] >= "0" && inner[i + 1] <= "7") oct += inner[++i];
      if (inner[i + 1] >= "0" && inner[i + 1] <= "7") oct += inner[++i];
      raw += String.fromCharCode(parseInt(oct, 8) & 0xff);
    } else {
      raw += next;
    }
  }
  if (raw.length >= 2 && raw.charCodeAt(0) === 0xfe && raw.charCodeAt(1) === 0xff) {
    let u = "";
    for (let i = 2; i + 1 < raw.length; i += 2) {
      u += String.fromCharCode((raw.charCodeAt(i) << 8) | raw.charCodeAt(i + 1));
    }
    return u;
  }
  return raw;
}

function decodePdfHexToken(rawHex, cmap) {
  let clean = String(rawHex || "").replace(/\s+/g, "").toUpperCase();
  if (!clean) return "";
  if (clean.length % 2 === 1) clean += "0";
  if (clean.startsWith("FEFF")) return decodePdfUtf16BeHex(clean);

  if (cmap && cmap.size > 0) {
    // Try 4-hex CID lookup first if CMap contains 4-hex keys, then 2-hex
    const has4 = cmap._has4;
    const has2 = cmap._has2;
    let mapped = "";
    let pos = 0;
    let hits = 0;
    while (pos < clean.length) {
      if (has4 && pos + 4 <= clean.length) {
        const k4 = clean.slice(pos, pos + 4);
        if (cmap.has(k4)) {
          mapped += cmap.get(k4);
          pos += 4;
          hits++;
          continue;
        }
      }
      if (has2 && pos + 2 <= clean.length) {
        const k2 = clean.slice(pos, pos + 2);
        if (cmap.has(k2)) {
          mapped += cmap.get(k2);
          pos += 2;
          hits++;
          continue;
        }
      }
      if (pos + 4 <= clean.length && has4) {
        mapped += decodePdfUtf16BeHex(clean.slice(pos, pos + 4));
        pos += 4;
      } else {
        const b = parseInt(clean.slice(pos, pos + 2), 16);
        if (b >= 0x20) mapped += String.fromCharCode(b);
        pos += 2;
      }
    }
    if (hits > 0) return mapped;
  }

  if (clean.length % 4 === 0) {
    // Check if UTF-16BE CJK or ASCII pairs
    return decodePdfUtf16BeHex(clean);
  }
  let s = "";
  for (let i = 0; i + 1 < clean.length; i += 2) {
    const b = parseInt(clean.slice(i, i + 2), 16);
    if (b >= 0x20) s += String.fromCharCode(b);
  }
  return s;
}

function parseToUnicodeCMapInto(cmapText, cmap) {
  if (!cmapText || (!cmapText.includes("beginbfchar") && !cmapText.includes("beginbfrange"))) return;
  const bfCharBlocks = cmapText.match(/beginbfchar[\s\S]*?endbfchar/g) || [];
  for (const blk of bfCharBlocks) {
    const pairRe = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g;
    let m;
    while ((m = pairRe.exec(blk)) !== null) {
      const k = m[1].toUpperCase();
      const v = decodePdfUtf16BeHex(m[2].toUpperCase().padStart(4, "0"));
      if (v) {
        cmap.set(k, v);
        if (k.length === 4) cmap._has4 = true;
        if (k.length === 2) cmap._has2 = true;
      }
    }
  }
  const bfRangeBlocks = cmapText.match(/beginbfrange[\s\S]*?endbfrange/g) || [];
  for (const blk of bfRangeBlocks) {
    const rangeRe = /<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*(?:<([0-9A-Fa-f]+)>|\[([^\]]*)\])/g;
    let m;
    while ((m = rangeRe.exec(blk)) !== null) {
      const keyLen = m[1].length;
      const startCode = parseInt(m[1], 16);
      const endCode = Math.min(startCode + 4096, parseInt(m[2], 16));
      if (m[3]) {
        let dstCode = parseInt(m[3], 16);
        for (let c = startCode; c <= endCode; c++, dstCode++) {
          const k = c.toString(16).toUpperCase().padStart(keyLen, "0");
          cmap.set(k, String.fromCodePoint(dstCode));
        }
      } else if (m[4]) {
        const items = m[4].match(/<([0-9A-Fa-f]+)>/g) || [];
        for (let idx = 0; idx < items.length && startCode + idx <= endCode; idx++) {
          const k = (startCode + idx).toString(16).toUpperCase().padStart(keyLen, "0");
          const hexVal = items[idx].slice(1, -1).toUpperCase().padStart(4, "0");
          cmap.set(k, decodePdfUtf16BeHex(hexVal));
        }
      }
      if (keyLen === 4) cmap._has4 = true;
      if (keyLen === 2) cmap._has2 = true;
    }
  }
}

function extractTextLinesFromPdfContentStream(contentStr, cmap) {
  const lines = [];
  let curLine = "";
  const flushLine = () => {
    const t = curLine.replace(/\s+/g, " ").trim();
    if (t) lines.push(t);
    curLine = "";
  };

  let i = 0;
  const n = contentStr.length;
  const readParenLiteral = () => {
    i++; // skip '('
    let depth = 1;
    let buf = "";
    while (i < n && depth > 0) {
      const ch = contentStr[i++];
      if (ch === "\\" && i < n) {
        buf += "\\" + contentStr[i++];
      } else if (ch === "(") {
        depth++;
        buf += "(";
      } else if (ch === ")") {
        depth--;
        if (depth > 0) buf += ")";
      } else {
        buf += ch;
      }
    }
    return decodePdfLiteralString(buf);
  };

  const readHexLiteral = () => {
    const end = contentStr.indexOf(">", i + 1);
    if (end === -1) { i = n; return ""; }
    const hex = contentStr.slice(i + 1, end);
    i = end + 1;
    return decodePdfHexToken(hex, cmap);
  };

  let pendingText = "";
  while (i < n) {
    const ch = contentStr[i];
    if (ch === "%") {
      const nl = contentStr.indexOf("\n", i + 1);
      i = nl === -1 ? n : nl + 1;
      continue;
    }
    if (ch === "(") {
      pendingText = readParenLiteral();
      continue;
    }
    if (ch === "<" && contentStr[i + 1] !== "<") {
      pendingText = readHexLiteral();
      continue;
    }
    if (ch === "[") {
      i++;
      let arrText = "";
      while (i < n && contentStr[i] !== "]") {
        const c2 = contentStr[i];
        if (c2 === "(") {
          arrText += readParenLiteral();
        } else if (c2 === "<" && contentStr[i + 1] !== "<") {
          arrText += readHexLiteral();
        } else if (c2 === "-" || (c2 >= "0" && c2 <= "9") || c2 === ".") {
          let numStr = "";
          while (i < n && /[-0-9.]/.test(contentStr[i])) numStr += contentStr[i++];
          const kern = Number(numStr);
          if (Number.isFinite(kern) && kern < -180 && arrText && !arrText.endsWith(" ")) {
            arrText += " ";
          }
        } else {
          i++;
        }
      }
      if (contentStr[i] === "]") i++;
      pendingText = arrText;
      continue;
    }
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === "<" && contentStr[i + 1] === "<") {
      i += 2;
      continue;
    }
    if (ch === ">" && contentStr[i + 1] === ">") {
      i += 2;
      continue;
    }
    if (ch === "/") {
      i++;
      while (i < n && !/[\s()<>[\]{}/%]/.test(contentStr[i])) i++;
      continue;
    }
    let tok = "";
    while (i < n && !/[\s()<>[\]{}/%]/.test(contentStr[i])) tok += contentStr[i++];
    if (tok === "Tj" || tok === "TJ") {
      curLine += pendingText;
      pendingText = "";
    } else if (tok === "'" || tok === '"') {
      flushLine();
      curLine += pendingText;
      pendingText = "";
    } else if (tok === "T*" || tok === "Td" || tok === "TD" || tok === "ET") {
      flushLine();
    }
  }
  flushLine();
  return lines;
}

function scanPdfObjects(bytes, rawLatin1) {
  const objects = new Map();
  const objOrder = [];
  const objRe = /(?:^|[\r\n\s])(\d+)\s+\d+\s+obj\b/g;
  let m;
  while ((m = objRe.exec(rawLatin1)) !== null) {
    const id = Number(m[1]);
    const bodyStart = m.index + m[0].length;
    const endObjPos = rawLatin1.indexOf("endobj", bodyStart);
    if (endObjPos === -1) continue;
    const chunkStr = rawLatin1.slice(bodyStart, endObjPos);
    const streamKw = chunkStr.indexOf("stream");
    let dictStr = chunkStr;
    let streamStart = -1;
    let streamEnd = -1;
    if (streamKw !== -1) {
      // Ensure 'stream' is not part of a dictionary key like /Subtype
      const before = streamKw > 0 ? chunkStr[streamKw - 1] : " ";
      const afterPos = streamKw + 6;
      const after = chunkStr[afterPos];
      if (!/[A-Za-z/]/.test(before) && (after === "\n" || after === "\r")) {
        dictStr = chunkStr.slice(0, streamKw);
        const relDataStart = after === "\r" && chunkStr[afterPos + 1] === "\n" ? afterPos + 2 : afterPos + 1;
        const endStreamRel = chunkStr.lastIndexOf("endstream");
        if (endStreamRel > relDataStart) {
          streamStart = bodyStart + relDataStart;
          streamEnd = bodyStart + endStreamRel;
          while (streamEnd > streamStart && (bytes[streamEnd - 1] === 10 || bytes[streamEnd - 1] === 13)) {
            streamEnd--;
          }
        }
      }
    }
    const entry = { id, dictStr, streamStart, streamEnd };
    objects.set(id, entry);
    objOrder.push(entry);
    objRe.lastIndex = endObjPos + 6;
  }
  return { objects, objOrder };
}

function parsePdfInfoDict(objects, rawLatin1) {
  const meta = { title: "", author: "", subject: "", keywords: "" };
  const trailerIdx = rawLatin1.lastIndexOf("trailer");
  const searchArea = trailerIdx !== -1 ? rawLatin1.slice(trailerIdx) : rawLatin1.slice(Math.max(0, rawLatin1.length - 4096));
  const infoRef = searchArea.match(/\/Info\s+(\d+)\s+\d+\s+R/);
  const infoObj = infoRef ? objects.get(Number(infoRef[1])) : null;
  const dict = infoObj ? infoObj.dictStr : "";
  if (!dict) return meta;

  const readField = (key) => {
    const hexM = dict.match(new RegExp(`\\/${key}\\s*<([0-9A-Fa-f\\s]+)>`));
    if (hexM) return decodePdfHexToken(hexM[1], null).trim();
    const litM = dict.match(new RegExp(`\\/${key}\\s*\\(([^()\\\\]*(?:\\\\.[^()\\\\]*)*)\\)`));
    if (litM) return decodePdfLiteralString(litM[1]).trim();
    return "";
  };
  meta.title = readField("Title");
  meta.author = readField("Author");
  meta.subject = readField("Subject");
  meta.keywords = readField("Keywords");
  return meta;
}

function parsePdfCore(bytes, rawLatin1, prebuiltScan = null, decompressedStreams = null) {
  if (!rawLatin1.slice(0, 1024).includes("%PDF-")) {
    throw new Error("不是有效的 PDF 文件头 (%PDF-)");
  }

  // 1. Lossless /AtelierData payload check (exact byte offsets via Latin1, decoded as UTF-8)
  const payloadMarker = rawLatin1.indexOf("/Type /AtelierData");
  if (payloadMarker !== -1) {
    let sStart = rawLatin1.indexOf("stream\n", payloadMarker);
    let hdrLen = 7;
    const sStartCrLf = rawLatin1.indexOf("stream\r\n", payloadMarker);
    if (sStartCrLf !== -1 && (sStart === -1 || sStartCrLf < sStart)) {
      sStart = sStartCrLf;
      hdrLen = 8;
    }
    if (sStart !== -1) {
      const sEnd = rawLatin1.indexOf("endstream", sStart + hdrLen);
      if (sEnd !== -1) {
        let trimEnd = sEnd;
        while (trimEnd > sStart + hdrLen && (bytes[trimEnd - 1] === 10 || bytes[trimEnd - 1] === 13)) trimEnd--;
        try {
          const jsonStr = decoder.decode(bytes.subarray(sStart + hdrLen, trimEnd));
          const parsed = JSON.parse(jsonStr);
          if (Array.isArray(parsed.pages) && parsed.pages.length > 0) {
            return parsed;
          }
        } catch (_) { /* fall through to generic PDF parser */ }
      }
    }
  }

  const { objects, objOrder } = prebuiltScan || scanPdfObjects(bytes, rawLatin1);
  const infoMeta = parsePdfInfoDict(objects, rawLatin1);

  const getObjStreamText = (obj) => {
    if (!obj) return "";
    if (decompressedStreams && decompressedStreams.has(obj.id)) {
      return latin1Decoder.decode(decompressedStreams.get(obj.id));
    }
    if (obj.streamStart >= 0 && obj.streamEnd > obj.streamStart && !/\/Filter\b/.test(obj.dictStr)) {
      return rawLatin1.slice(obj.streamStart, obj.streamEnd);
    }
    return "";
  };

  // 2. Build ToUnicode CMap across all non-image font CMap streams
  const cmap = new Map();
  for (const obj of objOrder) {
    if (/\/Subtype\s*\/Image\b|\/DCTDecode\b/.test(obj.dictStr)) continue;
    const stText = getObjStreamText(obj);
    if (stText && (stText.includes("beginbfchar") || stText.includes("beginbfrange"))) {
      parseToUnicodeCMapInto(stText, cmap);
    }
  }

  // 3. Collect all /Type /Page objects in order (no artificial 50-page cap!)
  const pageObjs = objOrder.filter(o => /\/Type\s*\/Page\b(?!s)/.test(o.dictStr));
  const pages = [];

  if (pageObjs.length > 0) {
    pageObjs.forEach((pObj, idx) => {
      const rotM = pObj.dictStr.match(/\/Rotate\s+(-?\d+)/);
      const rawRot = rotM ? ((Number(rotM[1]) % 360) + 360) % 360 : 0;
      const rotation = [90, 180, 270].includes(rawRot) ? rawRot : 0;

      const contentIds = [];
      const arrM = pObj.dictStr.match(/\/Contents\s*\[([^\]]+)\]/);
      if (arrM) {
        const refRe = /(\d+)\s+\d+\s+R/g;
        let rm;
        while ((rm = refRe.exec(arrM[1])) !== null) contentIds.push(Number(rm[1]));
      } else {
        const singleM = pObj.dictStr.match(/\/Contents\s+(\d+)\s+\d+\s+R/);
        if (singleM) contentIds.push(Number(singleM[1]));
      }

      const lines = [];
      for (const cid of contentIds) {
        const cObj = objects.get(cid);
        if (!cObj || /\/Subtype\s*\/Image\b|\/DCTDecode\b/.test(cObj.dictStr)) continue;
        const stText = getObjStreamText(cObj);
        if (stText) {
          lines.push(...extractTextLinesFromPdfContentStream(stText, cmap));
        }
      }

      pages.push({
        title: `PDF 第 ${idx + 1} 页`,
        rotation,
        textLines: lines.length > 0
          ? lines
          : [`已载入本地 PDF 文档（第 ${idx + 1} / ${pageObjs.length} 页）`, "可直接在当前页面添加高亮、签名、防伪水印、涂黑脱敏或一键转 Word 编辑。"]
      });
    });
  } else {
    const countMatch = rawLatin1.match(/\/Type\s*\/Pages[\s\S]{0,400}?\/Count\s+(\d+)/);
    const pageCount = countMatch ? Math.max(1, Math.min(2000, Number(countMatch[1]))) : 1;
    const allLines = [];
    for (const obj of objOrder) {
      if (/\/Subtype\s*\/Image\b|\/DCTDecode\b/.test(obj.dictStr)) continue;
      const stText = getObjStreamText(obj);
      if (stText && stText.includes("BT")) {
        allLines.push(...extractTextLinesFromPdfContentStream(stText, cmap));
      }
    }
    const perPage = Math.max(1, Math.ceil(allLines.length / pageCount));
    for (let i = 0; i < pageCount; i++) {
      const slice = allLines.slice(i * perPage, (i + 1) * perPage);
      pages.push({
        title: `PDF 第 ${i + 1} 页`,
        rotation: 0,
        textLines: slice.length > 0
          ? slice
          : [`已载入本地 PDF 文档（第 ${i + 1} / ${pageCount} 页）`, "可直接在当前页面添加高亮、签名、防伪水印、涂黑脱敏或一键转 Word 编辑。"]
      });
    }
  }

  return {
    title: infoMeta.title || "导入的 PDF 文档",
    meta: {
      author: infoMeta.author || "",
      subject: infoMeta.subject || "",
      keywords: infoMeta.keywords || ""
    },
    pages
  };
}

async function inflatePdfFlateBytes(rawSlice) {
  if (typeof DecompressionStream === "undefined" || !rawSlice || rawSlice.length === 0) return null;
  const tryMode = async (mode, slice) => {
    const stream = createSliceReadableStream(slice).pipeThrough(new DecompressionStream(mode));
    const resp = new Response(stream);
    return new Uint8Array(await resp.arrayBuffer());
  };
  try {
    return await tryMode("deflate", rawSlice);
  } catch (_) {
    try {
      const stripped = (rawSlice.length > 2 && (rawSlice[0] & 0x0f) === 0x08) ? rawSlice.subarray(2) : rawSlice;
      return await tryMode("deflate-raw", stripped);
    } catch (_2) {
      return null;
    }
  }
}

export function parsePdfBuffer(buffer) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const rawLatin1 = latin1Decoder.decode(bytes);
  return parsePdfCore(bytes, rawLatin1, null, null);
}

export async function parsePdfBufferAsync(buffer) {
  const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const rawLatin1 = latin1Decoder.decode(bytes);
  if (!rawLatin1.slice(0, 1024).includes("%PDF-")) {
    throw new Error("不是有效的 PDF 文件头 (%PDF-)");
  }
  if (rawLatin1.includes("/Type /AtelierData")) {
    return parsePdfCore(bytes, rawLatin1, null, null);
  }

  const scan = scanPdfObjects(bytes, rawLatin1);
  const decompressedStreams = new Map();

  for (const obj of scan.objOrder) {
    if (obj.streamStart < 0 || obj.streamEnd <= obj.streamStart) continue;
    if (/\/Subtype\s*\/Image\b|\/DCTDecode\b|\/JPXDecode\b|\/CCITTFaxDecode\b/.test(obj.dictStr)) continue;
    if (!/\/FlateDecode\b/.test(obj.dictStr)) continue;
    if (obj.streamEnd - obj.streamStart > 16 * 1024 * 1024) continue;
    const inflated = await inflatePdfFlateBytes(bytes.subarray(obj.streamStart, obj.streamEnd));
    if (inflated && inflated.length > 0) {
      decompressedStreams.set(obj.id, inflated);
      // Unpack PDF 1.5+ /Type /ObjStm compressed object streams so /Type /Page dictionaries inside are discovered
      if (/\/Type\s*\/ObjStm\b/.test(obj.dictStr)) {
        const nM = obj.dictStr.match(/\/N\s+(\d+)/);
        const firstM = obj.dictStr.match(/\/First\s+(\d+)/);
        if (nM && firstM) {
          const count = Math.min(4000, Number(nM[1]));
          const firstOff = Number(firstM[1]);
          const stmText = latin1Decoder.decode(inflated);
          const hdrTokens = stmText.slice(0, firstOff).trim().split(/\s+/);
          const pairs = [];
          for (let k = 0; k + 1 < hdrTokens.length && pairs.length < count; k += 2) {
            pairs.push({ id: Number(hdrTokens[k]), off: firstOff + Number(hdrTokens[k + 1]) });
          }
          for (let k = 0; k < pairs.length; k++) {
            const subId = pairs[k].id;
            const subStart = pairs[k].off;
            const subEnd = k + 1 < pairs.length ? pairs[k + 1].off : stmText.length;
            if (!scan.objects.has(subId) && subStart >= 0 && subEnd > subStart) {
              const subEntry = { id: subId, dictStr: stmText.slice(subStart, subEnd), streamStart: -1, streamEnd: -1 };
              scan.objects.set(subId, subEntry);
              scan.objOrder.push(subEntry);
            }
          }
        }
      }
    }
  }

  return parsePdfCore(bytes, rawLatin1, scan, decompressedStreams);
}

/* ---------- 6. Streaming Multi-Million-Line Text / SQL / Log Indexer ---------- */
export async function indexLargeTextFile(file, onProgress) {
  const fileSize = typeof file?.size === "number" ? file.size : 0;
  const chunkSize = 16 * 1024 * 1024;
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
    const buf = (pos === 0 && end === fileSize && typeof file.arrayBuffer === "function")
      ? await file.arrayBuffer()
      : await file.slice(pos, end).arrayBuffer();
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

    if (detectedEncoding === "utf-16le") {
      for (; idx + 1 < bytes.length; idx += 2) {
        if (bytes[idx] === 10 && bytes[idx + 1] === 0) {
          const nextOff = pos + idx + 2;
          if (nextOff < fileSize) pushOffset(nextOff);
        }
      }
    } else if (detectedEncoding === "utf-16be") {
      for (; idx + 1 < bytes.length; idx += 2) {
        if (bytes[idx] === 0 && bytes[idx + 1] === 10) {
          const nextOff = pos + idx + 2;
          if (nextOff < fileSize) pushOffset(nextOff);
        }
      }
    } else {
      while (idx < bytes.length) {
        const nl = bytes.indexOf(10, idx);
        if (nl === -1) break;
        const nextOff = pos + nl + 1;
        if (nextOff < fileSize) pushOffset(nextOff);
        idx = nl + 1;
      }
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
      if (enc === "utf-16le") {
        while (segEnd - relStart >= 2 && (bytes[segEnd - 2] === 10 || bytes[segEnd - 2] === 13) && bytes[segEnd - 1] === 0) {
          segEnd -= 2;
        }
      } else if (enc === "utf-16be") {
        while (segEnd - relStart >= 2 && bytes[segEnd - 2] === 0 && (bytes[segEnd - 1] === 10 || bytes[segEnd - 1] === 13)) {
          segEnd -= 2;
        }
      } else {
        while (segEnd > relStart && (bytes[segEnd - 1] === 10 || bytes[segEnd - 1] === 13)) segEnd--;
      }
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

