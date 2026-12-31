/* ==========================================================================
   AirOffice — Shared OOXML Theme, Color Math, Anti-Garble Encoding & Number
   Format Core (ooxml_common.js)
   Zero-dependency, pure ES module shared across Word, Excel, PPT & RTF codecs
   ========================================================================== */

const OOXML_UTF8_DEC = new TextDecoder("utf-8", { fatal: false });
const OOXML_UTF8_STRICT = new TextDecoder("utf-8", { fatal: true });

/* ---------- 1. Smart Anti-Garble Encoding Detector & Decoder ---------- */
export function detectTextEncoding(bytes) {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes || 0);
  if (u8.length === 0) return "utf-8";

  // Explicit BOMs
  if (u8.length >= 3 && u8[0] === 0xef && u8[1] === 0xbb && u8[2] === 0xbf) return "utf-8";
  if (u8.length >= 2 && u8[0] === 0xff && u8[1] === 0xfe) return "utf-16le";
  if (u8.length >= 2 && u8[0] === 0xfe && u8[1] === 0xff) return "utf-16be";

  // Inspect up to 64 KB sample, trimming cleanly to avoid splitting a multi-byte UTF-8 char at the end
  let sampleLen = Math.min(u8.length, 65536);
  if (sampleLen < u8.length) {
    let back = 0;
    while (back < 4 && sampleLen > 0 && (u8[sampleLen - 1] & 0xc0) === 0x80) {
      sampleLen--;
      back++;
    }
    if (sampleLen > 0 && (u8[sampleLen - 1] & 0x80) !== 0 && (u8[sampleLen - 1] & 0xc0) !== 0x80) {
      sampleLen--;
    }
  }
  const sample = u8.subarray(0, sampleLen);

  // Heuristic for BOM-less UTF-16LE / UTF-16BE
  if (sample.length >= 8) {
    let zeroEven = 0;
    let zeroOdd = 0;
    const lim = Math.min(sample.length, 4096);
    for (let i = 0; i < lim; i++) {
      if (sample[i] === 0) {
        if ((i & 1) === 0) zeroEven++;
        else zeroOdd++;
      }
    }
    const half = lim / 2;
    if (zeroOdd > half * 0.28 && zeroEven < half * 0.05) return "utf-16le";
    if (zeroEven > half * 0.28 && zeroOdd < half * 0.05) return "utf-16be";
  }

  // Strict UTF-8 check first (handles ASCII & valid UTF-8 in microseconds)
  try {
    OOXML_UTF8_STRICT.decode(sample);
    return "utf-8";
  } catch (_) {
    // Non-UTF-8 bytes present — score CJK / legacy encodings (GB18030/GBK is #1 for Chinese Windows Excel/WPS!)
  }

  const candidates = ["gb18030", "big5", "shift_jis", "windows-1252"];
  let bestEnc = "gb18030";
  let bestScore = -1e9;
  for (const enc of candidates) {
    try {
      const dec = new TextDecoder(enc, { fatal: false });
      const text = dec.decode(sample);
      let replacement = 0;
      let cjk = 0;
      let ctrl = 0;
      let valid = 0;
      for (let i = 0; i < text.length; i++) {
        const ch = text.charCodeAt(i);
        if (ch === 0xfffd) replacement++;
        else if ((ch >= 0x4e00 && ch <= 0x9fff) || (ch >= 0x3000 && ch <= 0x303f) || (ch >= 0xff00 && ch <= 0xffef)) cjk++;
        else if (ch < 32 && ch !== 9 && ch !== 10 && ch !== 13) ctrl++;
        else valid++;
      }
      // Prefer zero replacement chars & high CJK density; slight tie-break boost for gb18030
      let score = cjk * 4 + valid - replacement * 80 - ctrl * 30;
      if (enc === "gb18030" && replacement === 0) score += 12;
      if (enc === "windows-1252" && cjk === 0) score -= 5;
      if (score > bestScore) {
        bestScore = score;
        bestEnc = enc;
      }
    } catch (_) {
      // Encoding unsupported in runtime
    }
  }
  return bestEnc;
}

export function decodeTextBytesWithMeta(bytes, forcedEncoding = "") {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes || 0);
  const enc = forcedEncoding || detectTextEncoding(u8);
  let start = 0;
  if (enc === "utf-8" && u8.length >= 3 && u8[0] === 0xef && u8[1] === 0xbb && u8[2] === 0xbf) start = 3;
  else if (enc === "utf-16le" && u8.length >= 2 && u8[0] === 0xff && u8[1] === 0xfe) start = 2;
  else if (enc === "utf-16be" && u8.length >= 2 && u8[0] === 0xfe && u8[1] === 0xff) start = 2;
  const slice = start > 0 ? u8.subarray(start) : u8;
  try {
    return { text: new TextDecoder(enc, { fatal: false }).decode(slice), encoding: enc };
  } catch (_) {
    return { text: OOXML_UTF8_DEC.decode(slice), encoding: "utf-8" };
  }
}

export function decodeTextBytesAuto(bytes, forcedEncoding = "") {
  return decodeTextBytesWithMeta(bytes, forcedEncoding).text;
}

/* ---------- 2. Codepage-Aware Chinese & Rich RTF Parser ---------- */
const RTF_CODEPAGE_MAP = {
  "936": "gb18030",
  "54936": "gb18030",
  "950": "big5",
  "932": "shift_jis",
  "949": "euc-kr",
  "1250": "windows-1250",
  "1251": "windows-1251",
  "1252": "windows-1252",
  "65001": "utf-8"
};

const RTF_SKIP_DESTINATIONS = new Set([
  "fonttbl", "stylesheet", "info", "pict", "object", "datafield",
  "fldinst", "header", "footer", "headerl", "headerr", "headerf", "footerl",
  "footerr", "footerf", "footnote", "themedata", "colorschememapping",
  "latentstyles", "datastore", "xmlnstbl", "listtable", "listoverridetable",
  "revtbl", "rsidtbl", "generator", "mmathPr", "shppict", "nonshppict"
]);

export function decodeRtfRichToHtml(rtfInput) {
  const s = String(rtfInput || "");
  if (!s.trim()) return "<p></p>";

  const cpgM = s.match(/\\ansicpg(\d+)/i);
  const enc = (cpgM && RTF_CODEPAGE_MAP[cpgM[1]]) || "gb18030";
  let cpgDec;
  try { cpgDec = new TextDecoder(enc, { fatal: false }); } catch (_) { cpgDec = OOXML_UTF8_DEC; }

  // Parse \colortbl if present (1-based colors after leading empty entry ';')
  const colorTable = [""];
  const ctIdx = s.indexOf("{\\colortbl");
  if (ctIdx !== -1) {
    const ctEnd = s.indexOf("}", ctIdx);
    if (ctEnd !== -1) {
      const ctBody = s.slice(ctIdx + 10, ctEnd);
      const entries = ctBody.split(";");
      for (let k = 0; k < entries.length; k++) {
        const seg = entries[k].trim();
        if (!seg) {
          if (k > 0) colorTable.push("");
          continue;
        }
        const rm = /\\red(\d+)/i.exec(seg);
        const gm = /\\green(\d+)/i.exec(seg);
        const bm = /\\blue(\d+)/i.exec(seg);
        if (rm || gm || bm) {
          const r = Math.min(255, Number(rm?.[1] || 0)).toString(16).padStart(2, "0");
          const g = Math.min(255, Number(gm?.[1] || 0)).toString(16).padStart(2, "0");
          const b = Math.min(255, Number(bm?.[1] || 0)).toString(16).padStart(2, "0");
          colorTable.push(`#${r}${g}${b}`);
        } else {
          colorTable.push("");
        }
      }
    }
  }

  const stack = [{ uc: 1, skip: false, bold: false, italic: false, underline: false, strike: false, fsPt: 0, color: "", align: "" }];
  const curState = () => stack[stack.length - 1];

  const paragraphs = [];
  let curRuns = [];
  let curAlign = "";
  let inTableRow = false;
  let tableRows = [];
  let curRowCells = [];
  let hexBuf = [];

  const flushHex = () => {
    if (hexBuf.length === 0) return;
    const text = cpgDec.decode(new Uint8Array(hexBuf));
    hexBuf = [];
    pushText(text);
  };

  const pushText = (txt) => {
    if (!txt || curState().skip) return;
    const st = curState();
    const last = curRuns[curRuns.length - 1];
    if (
      last &&
      last.b === st.bold &&
      last.i === st.italic &&
      last.u === st.underline &&
      last.s === st.strike &&
      last.fsPt === st.fsPt &&
      last.color === st.color
    ) {
      last.text += txt;
    } else {
      curRuns.push({
        text: txt,
        b: st.bold,
        i: st.italic,
        u: st.underline,
        s: st.strike,
        fsPt: st.fsPt,
        color: st.color
      });
    }
  };

  const runsToHtml = (runs) => runs.map(r => {
    let h = ooxmlEscape(r.text).replace(/\n/g, "<br/>");
    if (r.b) h = `<strong>${h}</strong>`;
    if (r.i) h = `<em>${h}</em>`;
    if (r.u) h = `<u>${h}</u>`;
    if (r.s) h = `<s>${h}</s>`;
    const styles = [];
    if (r.fsPt && Math.abs(r.fsPt - 11) >= 1) styles.push(`font-size:${r.fsPt}pt`);
    if (r.color && r.color.toLowerCase() !== "#000000") styles.push(`color:${r.color}`);
    if (styles.length > 0) h = `<span style="${styles.join(";")}">${h}</span>`;
    return h;
  }).join("");

  const flushTableIfAny = () => {
    if (tableRows.length === 0) return;
    const rowsHtml = tableRows.map((row, rIdx) => {
      const tag = rIdx === 0 ? "th" : "td";
      return `<tr>${row.map(c => `<${tag}>${c || "&nbsp;"}</${tag}>`).join("")}</tr>`;
    }).join("");
    paragraphs.push(`<div class="docx-table-wrap"><table class="docx-table"><tbody>${rowsHtml}</tbody></table></div>`);
    tableRows = [];
  };

  const flushParagraph = () => {
    flushHex();
    if (!inTableRow) flushTableIfAny();
    const html = runsToHtml(curRuns).trim();
    curRuns = [];
    if (!html) return;
    const style = curAlign && curAlign !== "left" ? ` style="text-align:${curAlign};"` : "";
    paragraphs.push(`<p${style}>${html}</p>`);
  };

  let i = 0;
  const len = s.length;
  while (i < len) {
    const ch = s[i];
    if (ch === "{") {
      flushHex();
      const prev = curState();
      stack.push({ ...prev });
      i++;
      continue;
    }
    if (ch === "}") {
      flushHex();
      if (stack.length > 1) stack.pop();
      i++;
      continue;
    }
    if (ch === "\r" || ch === "\n") {
      i++;
      continue;
    }
    if (ch === "\\") {
      const next = s[i + 1];
      if (next === "'" && i + 3 < len && /^[0-9a-fA-F]{2}$/.test(s.slice(i + 2, i + 4))) {
        if (!curState().skip) {
          hexBuf.push(parseInt(s.slice(i + 2, i + 4), 16));
        }
        i += 4;
        continue;
      }
      flushHex();
      if (next === "\\" || next === "{" || next === "}") {
        pushText(next);
        i += 2;
        continue;
      }
      if (next === "~") { pushText("\u00A0"); i += 2; continue; }
      if (next === "_") { pushText("-"); i += 2; continue; }
      if (next === "-") { i += 2; continue; }
      if (next === "*") {
        curState().skip = true;
        i += 2;
        continue;
      }
      if (next === "\r" || next === "\n") {
        flushParagraph();
        i += 2;
        continue;
      }

      // Control word: \[a-zA-Z]+(-?\d+)?[ ]?
      let j = i + 1;
      while (j < len && /[a-zA-Z]/.test(s[j])) j++;
      const word = s.slice(i + 1, j);
      let paramStr = "";
      if (j < len && (s[j] === "-" || /[0-9]/.test(s[j]))) {
        const pStart = j;
        if (s[j] === "-") j++;
        while (j < len && /[0-9]/.test(s[j])) j++;
        paramStr = s.slice(pStart, j);
      }
      if (j < len && s[j] === " ") j++;
      i = j;

      if (!word) { i++; continue; }
      const param = paramStr !== "" ? parseInt(paramStr, 10) : null;

      if (word === "colortbl" || RTF_SKIP_DESTINATIONS.has(word)) {
        curState().skip = true;
        continue;
      }
      if (curState().skip) continue;

      if (word === "uc" && param !== null) {
        curState().uc = Math.max(0, param);
      } else if (word === "u" && param !== null) {
        const cp = param < 0 ? param + 65536 : param;
        // Surrogate-safe UTF-16 / codepoint assembly
        pushText(cp >= 0xd800 && cp <= 0xdfff ? String.fromCharCode(cp) : String.fromCodePoint(Math.max(0, Math.min(0x10ffff, cp))));
        let skipLeft = curState().uc;
        while (skipLeft > 0 && i < len) {
          if (s[i] === "\\" && s[i + 1] === "'" && i + 3 < len) {
            i += 4;
            skipLeft--;
          } else if (s[i] === "{" || s[i] === "}" || s[i] === "\\") {
            break;
          } else {
            i++;
            skipLeft--;
          }
        }
      } else if (word === "par") {
        if (inTableRow) pushText("\n");
        else flushParagraph();
      } else if (word === "line") {
        pushText("\n");
      } else if (word === "tab") {
        pushText("    ");
      } else if (word === "b") {
        curState().bold = param !== 0;
      } else if (word === "i") {
        curState().italic = param !== 0;
      } else if (word === "ul") {
        curState().underline = param !== 0;
      } else if (word === "ulnone") {
        curState().underline = false;
      } else if (word === "strike") {
        curState().strike = param !== 0;
      } else if (word === "fs" && param !== null && param > 0) {
        curState().fsPt = Number((param / 2).toFixed(1));
      } else if (word === "cf" && param !== null) {
        curState().color = colorTable[param] || "";
      } else if (word === "plain") {
        curState().bold = false;
        curState().italic = false;
        curState().underline = false;
        curState().strike = false;
        curState().fsPt = 0;
        curState().color = "";
      } else if (word === "pard") {
        curAlign = "";
        inTableRow = false;
      } else if (word === "qc") {
        curAlign = "center";
      } else if (word === "qr") {
        curAlign = "right";
      } else if (word === "qj") {
        curAlign = "justify";
      } else if (word === "ql") {
        curAlign = "left";
      } else if (word === "trowd" || word === "intbl") {
        if (!inTableRow && curRuns.length > 0 && tableRows.length === 0) {
          flushParagraph();
        }
        inTableRow = true;
      } else if (word === "cell") {
        curRowCells.push(runsToHtml(curRuns).trim());
        curRuns = [];
      } else if (word === "row") {
        if (curRowCells.length > 0) {
          tableRows.push(curRowCells);
          curRowCells = [];
        }
        inTableRow = false;
      }
      continue;
    }

    flushHex();
    pushText(ch);
    i++;
  }

  flushTableIfAny();
  flushParagraph();
  flushTableIfAny();
  return paragraphs.join("\n") || "<p></p>";
}

/* ---------- 3. XML Depth-Aware Scanner & Relationship Helpers ---------- */
export function ooxmlEscape(str) {
  let s = String(str ?? "")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F\uFFFE\uFFFF]/g, "");
  // Strip unpaired UTF-16 surrogates which break strict MS Office / WPS XML parsers
  if (/[\uD800-\uDFFF]/.test(s)) {
    let clean = "";
    for (let i = 0; i < s.length; i++) {
      const c = s.charCodeAt(i);
      if (c >= 0xd800 && c <= 0xdbff) {
        const nxt = i + 1 < s.length ? s.charCodeAt(i + 1) : 0;
        if (nxt >= 0xdc00 && nxt <= 0xdfff) {
          clean += s[i] + s[i + 1];
          i++;
        }
      } else if (c < 0xdc00 || c > 0xdfff) {
        clean += s[i];
      }
    }
    s = clean;
  }
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

export function ooxmlUnescape(str) {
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

export function ooxmlFindTagEnd(xml, startIdx) {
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

export function ooxmlFindMatchingClose(xml, tagName, searchStart) {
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
        if (depth === 0) return { innerEnd: lt, outerEnd: gt === -1 ? len : gt + 1 };
        pos = gt === -1 ? len : gt + 1;
        continue;
      }
    } else if (xml.startsWith(openPrefix, lt)) {
      const after = xml[lt + openPrefix.length];
      if (after === ">" || after === "/" || after === " " || after === "\t" || after === "\r" || after === "\n") {
        const { endIdx, selfClosing } = ooxmlFindTagEnd(xml, lt);
        if (!selfClosing) depth++;
        pos = endIdx + 1;
        continue;
      }
    }
    pos = lt + 1;
  }
  return { innerEnd: len, outerEnd: len };
}

// Smart AlternateContent deduplication: prefers <mc:Choice> over <mc:Fallback> so Word/PPT shapes never double-render!
export function ooxmlIterDirect(xml, wantedSet, unwrapSet = new Set()) {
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
      const { endIdx, selfClosing } = ooxmlFindTagEnd(src, lt);
      const openTag = src.slice(lt, endIdx + 1);

      let inner = "";
      let nextPos = endIdx + 1;
      if (!selfClosing) {
        const closeInfo = ooxmlFindMatchingClose(src, tagName, endIdx + 1);
        inner = src.slice(endIdx + 1, closeInfo.innerEnd);
        nextPos = closeInfo.outerEnd;
      }

      if (tagName === "mc:AlternateContent" && unwrapSet.has("mc:AlternateContent")) {
        const choice = ooxmlGetChild(inner, "mc:Choice");
        if (choice && choice.inner) {
          scan(choice.inner);
        } else {
          const fallback = ooxmlGetChild(inner, "mc:Fallback");
          if (fallback && fallback.inner) scan(fallback.inner);
        }
      } else if (wantedSet.has(tagName)) {
        results.push({ tag: tagName, openTag, inner, selfClosing });
      } else if (unwrapSet.has(tagName) && inner) {
        scan(inner);
      }
      pos = nextPos;
    }
  };
  scan(xml || "");
  return results;
}

export function ooxmlGetChild(xml, tagName) {
  const found = ooxmlIterDirect(xml, new Set([tagName]), new Set());
  return found.length > 0 ? found[0] : null;
}

const _ooxmlAttrRegexCache = new Map();

export function ooxmlGetAttr(tagStr, attrName) {
  if (!tagStr || !attrName) return "";
  let re = _ooxmlAttrRegexCache.get(attrName);
  if (!re) {
    re = new RegExp(`(?:\\s|^)${attrName.replace(/[.*+?^${}()|[\]\\:]/g, "\\$&")}=(?:"([^"]*)"|'([^']*)')`);
    _ooxmlAttrRegexCache.set(attrName, re);
  }
  const m = re.exec(tagStr);
  return m ? ooxmlUnescape(m[1] !== undefined ? m[1] : m[2]) : "";
}

export function ooxmlResolveRelPath(baseDir, target) {
  const cleanTarget = String(target || "").replace(/\\/g, "/");
  if (!cleanTarget) return "";
  if (cleanTarget.startsWith("/")) return cleanTarget.replace(/^\/+/, "");
  const parts = (baseDir ? baseDir.replace(/\/+$/, "").split("/") : []).concat(cleanTarget.split("/"));
  const out = [];
  for (const p of parts) {
    if (!p || p === ".") continue;
    if (p === "..") out.pop();
    else out.push(p);
  }
  return out.join("/");
}

export function ooxmlParseRels(relsXml, baseDir) {
  const map = new Map();
  if (!relsXml) return map;
  const re = /<Relationship\s+([^>]+?)\/?>/gi;
  let m;
  while ((m = re.exec(relsXml)) !== null) {
    const attrs = " " + m[1];
    const id = ooxmlGetAttr(attrs, "Id");
    const target = ooxmlGetAttr(attrs, "Target");
    const type = ooxmlGetAttr(attrs, "Type");
    const targetMode = ooxmlGetAttr(attrs, "TargetMode");
    if (!id || !target) continue;
    const external = targetMode.toLowerCase() === "external" || /^https?:\/\//i.test(target) || /^mailto:/i.test(target);
    map.set(id, {
      id,
      target,
      type,
      external,
      fullPath: external ? target : ooxmlResolveRelPath(baseDir, target)
    });
  }
  return map;
}

export function ooxmlBytesToDataUrl(bytes, ext) {
  if (!bytes || bytes.length === 0) return "";
  const cleanExt = String(ext || "").toLowerCase();
  const mimeMap = {
    png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg",
    gif: "image/gif", webp: "image/webp", svg: "image/svg+xml",
    bmp: "image/bmp", ico: "image/x-icon"
  };
  const mime = mimeMap[cleanExt];
  if (!mime) return "";
  let bin = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  if (typeof btoa === "function") return `data:${mime};base64,${btoa(bin)}`;
  return `data:${mime};base64,${Buffer.from(bytes).toString("base64")}`;
}

/* ---------- 4. OOXML Theme Colors, HSL/RGB Color Math & DrawingML Fill/Stroke ---------- */
export const DEFAULT_OFFICE_THEME_COLORS = {
  dk1: "000000", lt1: "FFFFFF", dk2: "1F497D", lt2: "EEECE1",
  accent1: "4F81BD", accent2: "C0504D", accent3: "9BBB59",
  accent4: "8064A2", accent5: "4BACC6", accent6: "F79646",
  hlink: "0000FF", folHlink: "800080",
  bg1: "FFFFFF", tx1: "000000", bg2: "EEECE1", tx2: "1F497D"
};

export const EXCEL_INDEXED_COLORS = [
  "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
  "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
  "800000","008000","000080","808000","800080","008080","C0C0C0","808080",
  "9999FF","993366","FFFFCC","CCFFFF","660066","FF8080","0066CC","CCCCFF",
  "000080","FF00FF","FFFF00","00FFFF","800080","800000","008080","0000FF",
  "00CCFF","CCFFFF","CCFFCC","FFFF99","99CCFF","FF99CC","CC99FF","FFCC99",
  "3366FF","33CCCC","99CC00","FFCC00","FF9900","FF6600","666699","969696",
  "003366","339966","003300","333300","993300","993366","333399","333333"
];

export const DRAWINGML_PRESET_COLORS = {
  black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF",
  yellow: "FFFF00", cyan: "00FFFF", magenta: "FF00FF", gray: "808080", grey: "808080",
  ltGray: "D3D3D3", dkGray: "A9A9A9", silver: "C0C0C0", navy: "000080", teal: "008080",
  maroon: "800000", olive: "808000", purple: "800080", orange: "FFA500", gold: "FFD700",
  darkBlue: "00008B", darkRed: "8B0000", darkGreen: "006400", lightBlue: "ADD8E6"
};

export function parseOoxmlTheme(themeXml) {
  const colors = { ...DEFAULT_OFFICE_THEME_COLORS };
  let majorFont = "";
  let minorFont = "";
  let eaMajorFont = "";
  let eaMinorFont = "";

  if (themeXml) {
    const slots = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
    for (const slot of slots) {
      const m = themeXml.match(new RegExp(`<a:${slot}\\b[^>]*>([\\s\\S]*?)<\\/a:${slot}>`, "i"));
      if (!m) continue;
      const inner = m[1];
      const srgb = inner.match(/<a:srgbClr\s+[^>]*val="([0-9A-Fa-f]{6})"/i);
      const sys = inner.match(/<a:sysClr\s+[^>]*lastClr="([0-9A-Fa-f]{6})"/i);
      if (srgb) colors[slot] = srgb[1].toUpperCase();
      else if (sys) colors[slot] = sys[1].toUpperCase();
    }
    colors.bg1 = colors.lt1;
    colors.tx1 = colors.dk1;
    colors.bg2 = colors.lt2;
    colors.tx2 = colors.dk2;

    const majM = themeXml.match(/<a:majorFont\b[^>]*>([\s\S]*?)<\/a:majorFont>/i);
    if (majM) {
      majorFont = ooxmlGetAttr(majM[1].match(/<a:latin\s+[^>]+>/)?.[0] || "", "typeface");
      eaMajorFont = ooxmlGetAttr(majM[1].match(/<a:ea\s+[^>]+>/)?.[0] || "", "typeface");
    }
    const minM = themeXml.match(/<a:minorFont\b[^>]*>([\s\S]*?)<\/a:minorFont>/i);
    if (minM) {
      minorFont = ooxmlGetAttr(minM[1].match(/<a:latin\s+[^>]+>/)?.[0] || "", "typeface");
      eaMinorFont = ooxmlGetAttr(minM[1].match(/<a:ea\s+[^>]+>/)?.[0] || "", "typeface");
    }
  }

  return { colors, majorFont, minorFont, eaMajorFont, eaMinorFont };
}

export function parseColorMap(xml) {
  const m = (xml || "").match(/<p:clrMap\s+([^>]+?)\/?>/i);
  if (!m) return null;
  const attrs = " " + m[1];
  const map = {};
  for (const k of ["bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]) {
    const v = ooxmlGetAttr(attrs, k);
    if (v) map[k] = v;
  }
  return map;
}

function rgbToHsl(r, g, b) {
  r /= 255; g /= 255; b /= 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
    else if (max === g) h = ((b - r) / d + 2) / 6;
    else h = ((r - g) / d + 4) / 6;
  }
  return [h, s, l];
}

function hslToRgb(h, s, l) {
  if (s === 0) {
    const v = Math.round(l * 255);
    return [v, v, v];
  }
  const hue2rgb = (p, q, t) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [
    Math.round(hue2rgb(p, q, h + 1 / 3) * 255),
    Math.round(hue2rgb(p, q, h) * 255),
    Math.round(hue2rgb(p, q, h - 1 / 3) * 255)
  ];
}

function clampByte(n) {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function rgbToHex6(r, g, b) {
  return [clampByte(r), clampByte(g), clampByte(b)].map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase();
}

export function ooxmlColorLuminance(hex) {
  const clean = String(hex || "").replace(/^#/, "");
  if (clean.length < 6) return 128;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b;
}

export function applyExcelTint(hex6, tintFloat) {
  const t = Number(tintFloat);
  if (!Number.isFinite(t) || t === 0) return `#${hex6}`;
  const r = parseInt(hex6.slice(0, 2), 16);
  const g = parseInt(hex6.slice(2, 4), 16);
  const b = parseInt(hex6.slice(4, 6), 16);
  let [h, s, l] = rgbToHsl(r, g, b);
  if (t < 0) l = l * (1 + t);
  else l = l * (1 - t) + t;
  l = Math.max(0, Math.min(1, l));
  const [nr, ng, nb] = hslToRgb(h, s, l);
  return `#${rgbToHex6(nr, ng, nb)}`;
}

export function applyDrawingColorMods(hex6, modXml) {
  if (!hex6 || hex6.length < 6) return "";
  let r = parseInt(hex6.slice(0, 2), 16);
  let g = parseInt(hex6.slice(2, 4), 16);
  let b = parseInt(hex6.slice(4, 6), 16);
  let alpha = 1;

  if (modXml) {
    const lumModM = modXml.match(/<a:lumMod\s+[^>]*val="(\d+)"/i);
    const lumOffM = modXml.match(/<a:lumOff\s+[^>]*val="(-?\d+)"/i);
    const satModM = modXml.match(/<a:satMod\s+[^>]*val="(\d+)"/i);
    const tintM = modXml.match(/<a:tint\s+[^>]*val="(\d+)"/i);
    const shadeM = modXml.match(/<a:shade\s+[^>]*val="(\d+)"/i);
    const alphaM = modXml.match(/<a:alpha\s+[^>]*val="(\d+)"/i);

    if (lumModM || lumOffM || satModM) {
      let [h, s, l] = rgbToHsl(r, g, b);
      if (lumModM) l = l * (Number(lumModM[1]) / 100000);
      if (lumOffM) l = l + (Number(lumOffM[1]) / 100000);
      if (satModM) s = Math.min(1, s * (Number(satModM[1]) / 100000));
      l = Math.max(0, Math.min(1, l));
      [r, g, b] = hslToRgb(h, s, l);
    }
    if (tintM) {
      const f = Number(tintM[1]) / 100000;
      r = r * f + 255 * (1 - f);
      g = g * f + 255 * (1 - f);
      b = b * f + 255 * (1 - f);
    }
    if (shadeM) {
      const f = Number(shadeM[1]) / 100000;
      r *= f; g *= f; b *= f;
    }
    if (alphaM) {
      alpha = Math.max(0, Math.min(1, Number(alphaM[1]) / 100000));
    }
  }

  if (alpha < 0.995) {
    return `rgba(${clampByte(r)},${clampByte(g)},${clampByte(b)},${alpha.toFixed(3)})`;
  }
  return `#${rgbToHex6(r, g, b)}`;
}

export function resolveDrawingColor(containerXml, themeColors = DEFAULT_OFFICE_THEME_COLORS, clrMap = null) {
  if (!containerXml) return "";
  const colors = themeColors || DEFAULT_OFFICE_THEME_COLORS;

  const srgbEl = ooxmlGetChild(containerXml, "a:srgbClr");
  if (srgbEl) {
    const hex = ooxmlGetAttr(srgbEl.openTag, "val").replace(/^#/, "");
    if (/^[0-9A-Fa-f]{6}$/.test(hex)) return applyDrawingColorMods(hex.toUpperCase(), srgbEl.inner);
  }

  const schemeEl = ooxmlGetChild(containerXml, "a:schemeClr");
  if (schemeEl) {
    const rawKey = ooxmlGetAttr(schemeEl.openTag, "val");
    const mappedKey = (clrMap && clrMap[rawKey]) || rawKey;
    const hex = colors[mappedKey] || colors[rawKey] || DEFAULT_OFFICE_THEME_COLORS[mappedKey] || "";
    if (hex) return applyDrawingColorMods(hex, schemeEl.inner);
  }

  const sysEl = ooxmlGetChild(containerXml, "a:sysClr");
  if (sysEl) {
    const hex = ooxmlGetAttr(sysEl.openTag, "lastClr");
    if (/^[0-9A-Fa-f]{6}$/.test(hex)) return applyDrawingColorMods(hex.toUpperCase(), sysEl.inner);
  }

  const prstEl = ooxmlGetChild(containerXml, "a:prstClr");
  if (prstEl) {
    const name = ooxmlGetAttr(prstEl.openTag, "val");
    const hex = DRAWINGML_PRESET_COLORS[name] || "";
    if (hex) return applyDrawingColorMods(hex, prstEl.inner);
  }

  // Fallback regex scan for nested srgbClr/schemeClr inside shorthand fragments
  const srgbM = containerXml.match(/<a:srgbClr\s+[^>]*val="([0-9A-Fa-f]{6})"[^>]*>([\s\S]*?)<\/a:srgbClr>/i)
    || containerXml.match(/<a:srgbClr\s+[^>]*val="([0-9A-Fa-f]{6})"[^>]*\/>/i);
  if (srgbM) return applyDrawingColorMods(srgbM[1].toUpperCase(), srgbM[2] || "");

  const schM = containerXml.match(/<a:schemeClr\s+[^>]*val="([^"]+)"[^>]*>([\s\S]*?)<\/a:schemeClr>/i)
    || containerXml.match(/<a:schemeClr\s+[^>]*val="([^"]+)"[^>]*\/>/i);
  if (schM) {
    const k = (clrMap && clrMap[schM[1]]) || schM[1];
    const hex = colors[k] || colors[schM[1]] || "";
    if (hex) return applyDrawingColorMods(hex, schM[2] || "");
  }
  return "";
}

export function resolveDrawingFill(spPrXml, themeColors = DEFAULT_OFFICE_THEME_COLORS, clrMap = null, mediaMap = null) {
  if (!spPrXml) return null;
  if (ooxmlGetChild(spPrXml, "a:noFill")) {
    return { kind: "none", css: "transparent", primaryColor: "" };
  }
  const solidEl = ooxmlGetChild(spPrXml, "a:solidFill");
  if (solidEl) {
    const c = resolveDrawingColor(solidEl.inner, themeColors, clrMap);
    if (c) return { kind: "solid", css: c, primaryColor: c };
  }
  const gradEl = ooxmlGetChild(spPrXml, "a:gradFill");
  if (gradEl) {
    const gsLst = ooxmlGetChild(gradEl.inner, "a:gsLst");
    const stops = [];
    if (gsLst) {
      const gsEls = ooxmlIterDirect(gsLst.inner, new Set(["a:gs"]));
      for (const gs of gsEls) {
        const pos = Math.round((Number(ooxmlGetAttr(gs.openTag, "pos")) || 0) / 1000);
        const c = resolveDrawingColor(gs.inner, themeColors, clrMap);
        if (c) stops.push({ pos, c });
      }
    }
    if (stops.length > 0) {
      stops.sort((a, b) => a.pos - b.pos);
      const linEl = ooxmlGetChild(gradEl.inner, "a:lin");
      const rawAng = linEl ? Number(ooxmlGetAttr(linEl.openTag, "ang") || "0") / 60000 : 90;
      const cssDeg = Math.round((rawAng + 90) % 360);
      const stopsStr = stops.map(s => `${s.c} ${s.pos}%`).join(", ");
      return {
        kind: "gradient",
        css: `linear-gradient(${cssDeg}deg, ${stopsStr})`,
        primaryColor: stops[0].c
      };
    }
  }
  const blipFill = ooxmlGetChild(spPrXml, "a:blipFill");
  if (blipFill && mediaMap) {
    const rIdM = blipFill.inner.match(/r:embed="([^"]+)"/);
    if (rIdM && mediaMap.has(rIdM[1])) {
      return {
        kind: "image",
        css: `url(${mediaMap.get(rIdM[1])}) center/cover no-repeat`,
        primaryColor: "",
        imgUrl: mediaMap.get(rIdM[1])
      };
    }
  }
  return null;
}

export function resolveDrawingStroke(spPrXml, themeColors = DEFAULT_OFFICE_THEME_COLORS, clrMap = null) {
  if (!spPrXml) return null;
  const lnEl = ooxmlGetChild(spPrXml, "a:ln");
  if (!lnEl) return null;
  if (ooxmlGetChild(lnEl.inner, "a:noFill")) {
    return { none: true, widthPx: 0, color: "transparent", dash: "solid" };
  }
  const wEmu = Number(ooxmlGetAttr(lnEl.openTag, "w") || "12700");
  const widthPx = Math.max(1, Math.min(12, Math.round((wEmu / 12700) * 10) / 10));
  const solidEl = ooxmlGetChild(lnEl.inner, "a:solidFill");
  const color = solidEl ? resolveDrawingColor(solidEl.inner, themeColors, clrMap) : "";
  const dashEl = ooxmlGetChild(lnEl.inner, "a:prstDash");
  const dashVal = dashEl ? ooxmlGetAttr(dashEl.openTag, "val").toLowerCase() : "solid";
  let dash = "solid";
  if (dashVal.includes("dot") && !dashVal.includes("dash")) dash = "dotted";
  else if (dashVal.includes("dash")) dash = "dashed";
  const headEnd = ooxmlGetChild(lnEl.inner, "a:headEnd");
  const tailEnd = ooxmlGetChild(lnEl.inner, "a:tailEnd");
  const headType = headEnd ? ooxmlGetAttr(headEnd.openTag, "type") : "none";
  const tailType = tailEnd ? ooxmlGetAttr(tailEnd.openTag, "type") : "none";
  return { none: !color, widthPx, color: color || "transparent", dash, headType, tailType };
}

/* ---------- 5. Authentic Excel Number & Date Formatting Engine ---------- */
export const EXCEL_BUILTIN_NUMFMTS = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  5: "¥#,##0;(¥#,##0)",
  6: "¥#,##0;[Red](¥#,##0)",
  7: "¥#,##0.00;(¥#,##0.00)",
  8: "¥#,##0.00;[Red](¥#,##0.00)",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "yyyy-mm-dd",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "yyyy-mm-dd h:mm",
  27: "yyyy\"年\"m\"月\"",
  28: "m\"月\"d\"日\"",
  29: "m\"月\"d\"日\"",
  30: "yyyy/m/d",
  31: "yyyy\"年\"m\"月\"d\"日\"",
  32: "h\"时\"mm\"分\"",
  33: "h\"时\"mm\"分\"ss\"秒\"",
  34: "AM/PM h\"时\"mm\"分\"",
  35: "AM/PM h\"时\"mm\"分\"ss\"秒\"",
  36: "yyyy\"年\"m\"月\"",
  37: "#,##0;(#,##0)",
  38: "#,##0;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  41: "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
  42: "_(¥* #,##0_);_(¥* (#,##0);_(¥* \"-\"_);_(@_)",
  43: "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
  44: "_(¥* #,##0.00_);_(¥* (#,##0.00);_(¥* \"-\"??_);_(@_)",
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mm:ss.0",
  48: "##0.0E+0",
  49: "@",
  50: "yyyy\"年\"m\"月\"",
  51: "m\"月\"d\"日\"",
  52: "yyyy\"年\"m\"月\"",
  53: "m\"月\"d\"日\"",
  54: "m\"月\"d\"日\"",
  55: "AM/PM h\"时\"mm\"分\"",
  56: "AM/PM h\"时\"mm\"分\"ss\"秒\"",
  57: "yyyy\"年\"m\"月\"",
  58: "m\"月\"d\"日\""
};

const DATE_BUILTIN_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);

function stripExcelFmtLiterals(code) {
  return String(code || "")
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/\[[^\]]*\]/g, "");
}

export function isExcelDateFormat(numFmtCode = "", numFmtId = 0) {
  if (DATE_BUILTIN_IDS.has(Number(numFmtId))) return true;
  if (!numFmtCode || numFmtCode === "General" || numFmtCode === "@") return false;
  const primary = String(numFmtCode).split(";")[0];
  const cleaned = stripExcelFmtLiterals(primary);
  return /[yYdDhHsS]/.test(cleaned) || (/[mM]/.test(cleaned) && !/[#0]/.test(cleaned));
}

export function excelSerialToDateParts(serial, date1904 = false) {
  let num = Number(serial);
  if (!Number.isFinite(num)) return null;
  let days = Math.floor(num);
  let frac = num - days;
  if (frac < 0) frac = 0;

  let utcMs;
  if (date1904) {
    utcMs = Date.UTC(1904, 0, 1) + days * 86400000;
  } else {
    // Excel 1900 epoch intentionally treats 1900 as a leap year (serial 60 = Feb 29, 1900)
    if (days >= 60) days -= 1;
    utcMs = Date.UTC(1899, 11, 31) + days * 86400000;
  }
  const d = new Date(utcMs);
  const totalSec = Math.round(frac * 86400);
  const h = Math.floor(totalSec / 3600) % 24;
  const min = Math.floor((totalSec % 3600) / 60);
  const sec = totalSec % 60;
  return {
    year: d.getUTCFullYear(),
    month: d.getUTCMonth() + 1,
    day: d.getUTCDate(),
    hour: h,
    minute: min,
    second: sec
  };
}

export function formatExcelNumber(value, numFmtCode = "", numFmtId = 0, date1904 = false) {
  const num = Number(value);
  if (!Number.isFinite(num)) return String(value ?? "");

  const code = numFmtCode || EXCEL_BUILTIN_NUMFMTS[Number(numFmtId)] || "General";
  if (!code || code === "General" || code === "@") {
    return Number.isInteger(num) ? String(num) : String(Math.round(num * 1e10) / 1e10);
  }

  const sections = String(code).split(";");
  let active = sections[0];
  let isNegSection = false;
  if (num < 0 && sections[1]) {
    active = sections[1];
    isNegSection = true;
  } else if (num === 0 && sections[2]) {
    active = sections[2];
  }

  // Date & time formatting (supports yyyy/yy/mmmm/mmm/mm/m/dddd/ddd/dd/d/aaaa/aaa/hh/h/mm/ss/AM/PM & Chinese)
  if (isExcelDateFormat(active, numFmtId)) {
    const p = excelSerialToDateParts(num, date1904);
    if (!p) return String(num);
    const pad2 = n => String(n).padStart(2, "0");
    const cleanedDate = stripExcelFmtLiterals(active);
    const hasYear = /y/i.test(cleanedDate);
    const hasMonth = /m/i.test(cleanedDate);
    const hasDay = /d/i.test(cleanedDate);
    const hasTime = /[hHsS]/.test(cleanedDate);
    const isChinese = /年|月|日|时|分/.test(active);
    const useSlash = active.includes("/");
    const isAmPm = /AM\/PM|A\/P/i.test(active);
    const MONTH_SHORT = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
    const MONTH_LONG = ["January","February","March","April","May","June","July","August","September","October","November","December"];
    const WEEK_SHORT = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];
    const WEEK_LONG = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
    const WEEK_ZH = ["星期日","星期一","星期二","星期三","星期四","星期五","星期六"];
    const dow = new Date(Date.UTC(p.year, p.month - 1, p.day)).getUTCDay();

    if (/(?:mmmm|dddd|ddd|aaaa|aaa)/i.test(cleanedDate)) {
      const cleanRaw = String(active)
        .replace(/\[[^\]]*\]/g, "")
        .replace(/_./g, " ")
        .replace(/\*./g, "");
      let out = "";
      let i = 0;
      let prevWasHour = false;
      while (i < cleanRaw.length) {
        const ch = cleanRaw[i];
        if (ch === '"') {
          const endQ = cleanRaw.indexOf('"', i + 1);
          if (endQ > i) { out += cleanRaw.slice(i + 1, endQ); i = endQ + 1; continue; }
        }
        if (ch === "\\" && i + 1 < cleanRaw.length) { out += cleanRaw[i + 1]; i += 2; continue; }
        const rest = cleanRaw.slice(i);
        const m = rest.match(/^(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|aaaa|aaa|hh|h|ss|s|AM\/PM|A\/P)/i);
        if (m) {
          const tok = m[1].toLowerCase();
          if (tok === "yyyy") { out += String(p.year); prevWasHour = false; }
          else if (tok === "yy") { out += String(p.year).slice(-2); prevWasHour = false; }
          else if (tok === "mmmm") { out += MONTH_LONG[p.month - 1] || String(p.month); prevWasHour = false; }
          else if (tok === "mmm") { out += MONTH_SHORT[p.month - 1] || String(p.month); prevWasHour = false; }
          else if (tok === "mm") {
            const nextLooksSec = /^\s*:?\s*s/i.test(rest.slice(2));
            out += (prevWasHour || nextLooksSec) ? pad2(p.minute) : pad2(p.month);
            prevWasHour = false;
          } else if (tok === "m") {
            const nextLooksSec = /^\s*:?\s*s/i.test(rest.slice(1));
            out += (prevWasHour || nextLooksSec) ? String(p.minute) : String(p.month);
            prevWasHour = false;
          } else if (tok === "dddd") { out += WEEK_LONG[dow]; prevWasHour = false; }
          else if (tok === "ddd") { out += WEEK_SHORT[dow]; prevWasHour = false; }
          else if (tok === "dd") { out += pad2(p.day); prevWasHour = false; }
          else if (tok === "d") { out += String(p.day); prevWasHour = false; }
          else if (tok === "aaaa") { out += WEEK_ZH[dow]; prevWasHour = false; }
          else if (tok === "aaa") { out += WEEK_ZH[dow].slice(2); prevWasHour = false; }
          else if (tok === "hh") { out += pad2(isAmPm ? (p.hour % 12 || 12) : p.hour); prevWasHour = true; }
          else if (tok === "h") { out += String(isAmPm ? (p.hour % 12 || 12) : p.hour); prevWasHour = true; }
          else if (tok === "ss") { out += pad2(p.second); prevWasHour = false; }
          else if (tok === "s") { out += String(p.second); prevWasHour = false; }
          else if (tok === "am/pm") { out += p.hour >= 12 ? "PM" : "AM"; prevWasHour = false; }
          else if (tok === "a/p") { out += p.hour >= 12 ? "P" : "A"; prevWasHour = false; }
          i += m[1].length;
          continue;
        }
        out += ch;
        i++;
      }
      return out.trim();
    }

    const parts = [];
    if (hasYear && hasMonth && hasDay) {
      if (isChinese) parts.push(`${p.year}年${p.month}月${p.day}日`);
      else if (/mmm/i.test(cleanedDate)) parts.push(`${p.day}-${MONTH_SHORT[p.month - 1]}-${String(p.year).slice(-2)}`);
      else if (useSlash) parts.push(`${p.year}/${pad2(p.month)}/${pad2(p.day)}`);
      else parts.push(`${p.year}-${pad2(p.month)}-${pad2(p.day)}`);
    } else if (hasYear && hasMonth) {
      if (isChinese) parts.push(`${p.year}年${p.month}月`);
      else if (/mmm/i.test(cleanedDate)) parts.push(`${MONTH_SHORT[p.month - 1]}-${String(p.year).slice(-2)}`);
      else parts.push(`${p.year}-${pad2(p.month)}`);
    } else if (hasMonth && hasDay) {
      if (isChinese) parts.push(`${p.month}月${p.day}日`);
      else if (/mmm/i.test(cleanedDate)) parts.push(`${p.day}-${MONTH_SHORT[p.month - 1]}`);
      else parts.push(`${pad2(p.month)}-${pad2(p.day)}`);
    }

    if (hasTime) {
      const hasSec = /s/i.test(cleanedDate);
      if (isAmPm) {
        const ampm = p.hour >= 12 ? "PM" : "AM";
        const h12 = p.hour % 12 || 12;
        parts.push(hasSec ? `${h12}:${pad2(p.minute)}:${pad2(p.second)} ${ampm}` : `${h12}:${pad2(p.minute)} ${ampm}`);
      } else if (isChinese) {
        parts.push(hasSec ? `${pad2(p.hour)}时${pad2(p.minute)}分${pad2(p.second)}秒` : `${pad2(p.hour)}时${pad2(p.minute)}分`);
      } else {
        parts.push(hasSec ? `${pad2(p.hour)}:${pad2(p.minute)}:${pad2(p.second)}` : `${pad2(p.hour)}:${pad2(p.minute)}`);
      }
    }
    if (parts.length > 0) return parts.join(" ");
    return `${p.year}-${pad2(p.month)}-${pad2(p.day)}`;
  }

  // Zero display literal like "-" in accounting formats
  if (num === 0 && sections[2] && /"-"/.test(sections[2])) {
    return "-";
  }

  const stripped = stripExcelFmtLiterals(active);

  // Fraction notation (# ?/? or # ??/??)
  if (/\?+\/\?+/.test(stripped)) {
    const sign = num < 0 ? "-" : "";
    const absV = Math.abs(num);
    const whole = Math.floor(absV);
    const frac = absV - whole;
    if (frac < 1e-6) return `${sign}${whole}`;
    const maxDen = /\?\?\/\?\?/.test(stripped) ? 99 : 9;
    let bestN = 1, bestD = 1, bestErr = Infinity;
    for (let d = 1; d <= maxDen; d++) {
      const n = Math.round(frac * d);
      const err = Math.abs(frac - n / d);
      if (err < bestErr) { bestErr = err; bestN = n; bestD = d; }
    }
    if (bestN === 0) return `${sign}${whole}`;
    if (bestN === bestD) return `${sign}${whole + 1}`;
    return whole > 0 ? `${sign}${whole} ${bestN}/${bestD}` : `${sign}${bestN}/${bestD}`;
  }

  // Scientific notation
  if (/E[+-]0/i.test(stripped)) {
    const decM = stripped.match(/\.(0+)/);
    return num.toExponential(decM ? decM[1].length : 2).toUpperCase();
  }

  // Percentage
  if (stripped.includes("%")) {
    const decM = stripped.match(/\.([0#]+)/);
    const dec = decM ? decM[1].length : 0;
    return `${(num * 100).toFixed(dec)}%`;
  }

  // Currency / Accounting / Thousands / Fixed decimals / Zero-padding / Quoted unit literals
  const curMatch = active.match(/\[\$([^\-\]]+)(?:-[0-9A-Fa-f]+)?\]/) || active.match(/(¥|￥|\$|€|£|₩|HK\$|US\$)/);
  const currencyPrefix = curMatch ? curMatch[1] : "";
  const leadQuoteM = active.match(/^\s*"([^"]+)"/);
  const trailQuoteM = active.match(/"([^"]+)"\s*\)?\s*$/);
  const literalPrefix = (!currencyPrefix && leadQuoteM) ? leadQuoteM[1] : "";
  const literalSuffix = (trailQuoteM && (!leadQuoteM || trailQuoteM.index !== leadQuoteM.index)) ? trailQuoteM[1] : "";
  const useGrouping = stripped.includes(",");
  const decM = stripped.match(/\.([0#?]+)/);
  const minDec = decM ? (decM[1].match(/0/g) || []).length : 0;
  const maxDec = decM ? decM[1].length : 0;
  const wrapParens = isNegSection && active.includes("(") && active.includes(")");
  const intZeroPadM = (!decM && !useGrouping) ? stripped.trim().match(/^(0{2,})$/) : null;

  const absNum = isNegSection ? Math.abs(num) : num;
  let formatted;
  if (intZeroPadM) {
    const padLen = intZeroPadM[1].length;
    const neg = absNum < 0 ? "-" : "";
    formatted = neg + String(Math.round(Math.abs(absNum))).padStart(padLen, "0");
  } else {
    try {
      formatted = absNum.toLocaleString("en-US", {
        useGrouping,
        minimumFractionDigits: minDec,
        maximumFractionDigits: Math.max(minDec, maxDec)
      });
    } catch (_) {
      formatted = absNum.toFixed(minDec);
    }
  }

  const effPrefix = currencyPrefix || literalPrefix;
  if (effPrefix) {
    if (num < 0 && !isNegSection) {
      formatted = `-${effPrefix}${formatted.replace(/^-/, "")}`;
    } else {
      formatted = `${effPrefix}${formatted}`;
    }
  }
  if (literalSuffix) {
    formatted = `${formatted}${literalSuffix}`;
  }
  if (wrapParens) return `(${formatted})`;
  return formatted;
}

/* ---------- 7. Unified Microsoft Office / WPS Canonical Font Alignment Engine ---------- */
// Aligns 100% with Microsoft Office (Word / Excel / PowerPoint 2007–365), WPS Office,
// GB/T 9704 official Chinese document fonts, Traditional Chinese / Japanese / Korean Office fonts,
// and modern design/code typefaces — with zero-distortion cross-platform metric-compatible stacks.
export const OFFICE_FONT_CATALOG = [
  // Chinese MS Office / WPS / GB/T 9704 Standard Fonts
  {
    id: "DengXian", label: "等线 (Office 默认)", group: "zh", isCjk: true,
    ascii: "Calibri", eastAsia: "DengXian", altName: "等线", charset: "86", family: "swiss",
    aliases: ["等线", "dengxian", "sans"],
    css: "'Calibri', 'DengXian', '等线', 'Microsoft YaHei', 'PingFang SC', 'Hiragino Sans GB', 'Noto Sans CJK SC', sans-serif"
  },
  {
    id: "DengXian Light", label: "等线 Light", group: "zh", isCjk: true,
    ascii: "Calibri Light", eastAsia: "DengXian Light", altName: "等线 Light", charset: "86", family: "swiss",
    aliases: ["等线 light", "dengxian light"],
    css: "'Calibri Light', 'DengXian Light', '等线 Light', 'DengXian', 'PingFang SC', 'Microsoft YaHei', sans-serif"
  },
  {
    id: "Microsoft YaHei", label: "微软雅黑", group: "zh", isCjk: true,
    ascii: "Microsoft YaHei", eastAsia: "Microsoft YaHei", altName: "微软雅黑", charset: "86", family: "swiss",
    aliases: ["微软雅黑", "microsoft yahei", "microsoft yahei ui", "msyh", "yahei"],
    css: "'Microsoft YaHei', '微软雅黑', 'PingFang SC', 'Hiragino Sans GB', 'Noto Sans CJK SC', sans-serif"
  },
  {
    id: "Microsoft YaHei Light", label: "微软雅黑 Light", group: "zh", isCjk: true,
    ascii: "Microsoft YaHei Light", eastAsia: "Microsoft YaHei Light", altName: "微软雅黑 Light", charset: "86", family: "swiss",
    aliases: ["微软雅黑 light", "microsoft yahei light", "msyhl"],
    css: "'Microsoft YaHei Light', '微软雅黑 Light', 'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', sans-serif"
  },
  {
    id: "SimSun", label: "宋体", group: "zh", isCjk: true,
    ascii: "SimSun", eastAsia: "SimSun", altName: "宋体", charset: "86", family: "auto",
    aliases: ["宋体", "simsun", "songti sc", "serif"],
    css: "'SimSun', '宋体', 'NSimSun', 'Songti SC', 'STSong', 'Noto Serif CJK SC', serif"
  },
  {
    id: "NSimSun", label: "新宋体", group: "zh", isCjk: true,
    ascii: "NSimSun", eastAsia: "NSimSun", altName: "新宋体", charset: "86", family: "modern",
    aliases: ["新宋体", "nsimsun"],
    css: "'NSimSun', '新宋体', 'SimSun', '宋体', 'Songti SC', 'Noto Serif CJK SC', serif"
  },
  {
    id: "SimHei", label: "黑体", group: "zh", isCjk: true,
    ascii: "SimHei", eastAsia: "SimHei", altName: "黑体", charset: "86", family: "modern",
    aliases: ["黑体", "simhei", "heiti sc", "stheiti"],
    css: "'SimHei', '黑体', 'Heiti SC', 'STHeiti', 'PingFang SC', 'Noto Sans CJK SC', sans-serif"
  },
  {
    id: "KaiTi", label: "楷体", group: "zh", isCjk: true,
    ascii: "KaiTi", eastAsia: "KaiTi", altName: "楷体", charset: "86", family: "script",
    aliases: ["楷体", "kaiti", "kaiti sc"],
    css: "'KaiTi', '楷体', 'KaiTi_GB2312', 'Kaiti SC', 'STKaiti', 'AR PL UKai CN', serif"
  },
  {
    id: "FangSong", label: "仿宋", group: "zh", isCjk: true,
    ascii: "FangSong", eastAsia: "FangSong", altName: "仿宋", charset: "86", family: "roman",
    aliases: ["仿宋", "fangsong"],
    css: "'FangSong', '仿宋', 'FangSong_GB2312', 'STFangsong', 'Songti SC', 'Noto Serif CJK SC', serif"
  },
  {
    id: "FangSong_GB2312", label: "仿宋_GB2312 (公文正文)", group: "zh", isCjk: true,
    ascii: "FangSong_GB2312", eastAsia: "FangSong_GB2312", altName: "仿宋_GB2312", charset: "86", family: "roman",
    aliases: ["仿宋_gb2312", "fangsong_gb2312"],
    css: "'FangSong_GB2312', '仿宋_GB2312', 'FangSong', '仿宋', 'STFangsong', 'Songti SC', serif"
  },
  {
    id: "KaiTi_GB2312", label: "楷体_GB2312", group: "zh", isCjk: true,
    ascii: "KaiTi_GB2312", eastAsia: "KaiTi_GB2312", altName: "楷体_GB2312", charset: "86", family: "script",
    aliases: ["楷体_gb2312", "kaiti_gb2312"],
    css: "'KaiTi_GB2312', '楷体_GB2312', 'KaiTi', '楷体', 'Kaiti SC', 'STKaiti', serif"
  },
  {
    id: "FZXiaoBiaoSong-B05S", label: "方正小标宋简体 (红头标准)", group: "zh", isCjk: true,
    ascii: "FZXiaoBiaoSong-B05S", eastAsia: "方正小标宋简体", altName: "方正小标宋简体", charset: "86", family: "roman",
    aliases: ["方正小标宋简体", "方正小标宋", "fzxbsjw--gb1-0", "fzxiaobiaosong-b05s"],
    css: "'方正小标宋简体', 'FZXiaoBiaoSong-B05S', 'STZhongsong', '华文中宋', 'Songti SC', 'SimSun', serif"
  },
  {
    id: "FZFangSong-Z02S", label: "方正仿宋_GBK", group: "zh", isCjk: true,
    ascii: "FZFangSong-Z02S", eastAsia: "方正仿宋_GBK", altName: "方正仿宋_GBK", charset: "86", family: "roman",
    aliases: ["方正仿宋_gbk", "方正仿宋简体", "fzfangsong-z02s", "fzfsjw--gb1-0"],
    css: "'方正仿宋_GBK', 'FZFangSong-Z02S', 'FangSong_GB2312', 'FangSong', 'STFangsong', serif"
  },
  {
    id: "FZKai-Z03S", label: "方正楷体_GBK", group: "zh", isCjk: true,
    ascii: "FZKai-Z03S", eastAsia: "方正楷体_GBK", altName: "方正楷体_GBK", charset: "86", family: "script",
    aliases: ["方正楷体_gbk", "方正楷体简体", "fzkai-z03s", "fzktjw--gb1-0"],
    css: "'方正楷体_GBK', 'FZKai-Z03S', 'KaiTi_GB2312', 'KaiTi', 'STKaiti', serif"
  },
  {
    id: "FZHei-B01S", label: "方正黑体_GBK", group: "zh", isCjk: true,
    ascii: "FZHei-B01S", eastAsia: "方正黑体_GBK", altName: "方正黑体_GBK", charset: "86", family: "swiss",
    aliases: ["方正黑体_gbk", "方正黑体简体", "fzhei-b01s", "fzhtjw--gb1-0"],
    css: "'方正黑体_GBK', 'FZHei-B01S', 'SimHei', 'Heiti SC', 'PingFang SC', sans-serif"
  },
  {
    id: "FZShuSong-Z01S", label: "方正书宋简体", group: "zh", isCjk: true,
    ascii: "FZShuSong-Z01S", eastAsia: "方正书宋简体", altName: "方正书宋简体", charset: "86", family: "roman",
    aliases: ["方正书宋简体", "方正书宋_gbk", "fzshusong-z01s", "fzssjw--gb1-0"],
    css: "'方正书宋简体', 'FZShuSong-Z01S', 'SimSun', 'Songti SC', 'Noto Serif CJK SC', serif"
  },
  {
    id: "STZhongsong", label: "华文中宋 (红头标题)", group: "zh", isCjk: true,
    ascii: "STZhongsong", eastAsia: "STZhongsong", altName: "华文中宋", charset: "86", family: "roman",
    aliases: ["华文中宋", "stzhongsong"],
    css: "'STZhongsong', '华文中宋', 'Songti SC', 'STSong', 'SimSun', 'Noto Serif CJK SC', serif"
  },
  {
    id: "STSong", label: "华文宋体", group: "zh", isCjk: true,
    ascii: "STSong", eastAsia: "STSong", altName: "华文宋体", charset: "86", family: "roman",
    aliases: ["华文宋体", "stsong"],
    css: "'STSong', '华文宋体', 'Songti SC', 'SimSun', 'Noto Serif CJK SC', serif"
  },
  {
    id: "STKaiti", label: "华文楷体", group: "zh", isCjk: true,
    ascii: "STKaiti", eastAsia: "STKaiti", altName: "华文楷体", charset: "86", family: "script",
    aliases: ["华文楷体", "stkaiti"],
    css: "'STKaiti', '华文楷体', 'Kaiti SC', 'KaiTi', serif"
  },
  {
    id: "STFangsong", label: "华文仿宋", group: "zh", isCjk: true,
    ascii: "STFangsong", eastAsia: "STFangsong", altName: "华文仿宋", charset: "86", family: "roman",
    aliases: ["华文仿宋", "stfangsong"],
    css: "'STFangsong', '华文仿宋', 'FangSong', 'Songti SC', serif"
  },
  {
    id: "STXihei", label: "华文细黑", group: "zh", isCjk: true,
    ascii: "STXihei", eastAsia: "STXihei", altName: "华文细黑", charset: "86", family: "swiss",
    aliases: ["华文细黑", "stxihei", "华文黑体"],
    css: "'STXihei', '华文细黑', 'Heiti SC', 'PingFang SC', 'Microsoft YaHei', sans-serif"
  },
  {
    id: "STXingkai", label: "华文行楷", group: "zh", isCjk: true,
    ascii: "STXingkai", eastAsia: "STXingkai", altName: "华文行楷", charset: "86", family: "script",
    aliases: ["华文行楷", "stxingkai"],
    css: "'STXingkai', '华文行楷', 'Xingkai SC', 'KaiTi', serif"
  },
  {
    id: "STXinwei", label: "华文新魏", group: "zh", isCjk: true,
    ascii: "STXinwei", eastAsia: "STXinwei", altName: "华文新魏", charset: "86", family: "roman",
    aliases: ["华文新魏", "stxinwei"],
    css: "'STXinwei', '华文新魏', 'Weibei SC', 'KaiTi', serif"
  },
  {
    id: "STLiti", label: "华文隶书", group: "zh", isCjk: true,
    ascii: "STLiti", eastAsia: "STLiti", altName: "华文隶书", charset: "86", family: "roman",
    aliases: ["华文隶书", "stliti"],
    css: "'STLiti', '华文隶书', 'LiSu', 'Baoli SC', serif"
  },
  {
    id: "STCaiyun", label: "华文彩云", group: "zh", isCjk: true,
    ascii: "STCaiyun", eastAsia: "STCaiyun", altName: "华文彩云", charset: "86", family: "decorative",
    aliases: ["华文彩云", "stcaiyun"],
    css: "'STCaiyun', '华文彩云', 'SimHei', 'PingFang SC', sans-serif"
  },
  {
    id: "STHupo", label: "华文琥珀", group: "zh", isCjk: true,
    ascii: "STHupo", eastAsia: "STHupo", altName: "华文琥珀", charset: "86", family: "decorative",
    aliases: ["华文琥珀", "sthupo"],
    css: "'STHupo', '华文琥珀', 'SimHei', 'PingFang SC', sans-serif"
  },
  {
    id: "LiSu", label: "隶书", group: "zh", isCjk: true,
    ascii: "LiSu", eastAsia: "LiSu", altName: "隶书", charset: "86", family: "roman",
    aliases: ["隶书", "lisu"],
    css: "'LiSu', '隶书', 'Baoli SC', 'Songti SC', 'SimSun', serif"
  },
  {
    id: "YouYuan", label: "幼圆", group: "zh", isCjk: true,
    ascii: "YouYuan", eastAsia: "YouYuan", altName: "幼圆", charset: "86", family: "swiss",
    aliases: ["幼圆", "youyuan", "yuanti sc"],
    css: "'YouYuan', '幼圆', 'Yuanti SC', 'PingFang SC', 'Microsoft YaHei', sans-serif"
  },
  {
    id: "PingFang SC", label: "苹方-简 (macOS)", group: "zh", isCjk: true,
    ascii: "PingFang SC", eastAsia: "PingFang SC", altName: "苹方-简", charset: "86", family: "swiss",
    aliases: ["苹方", "苹方-简", "pingfang sc"],
    css: "'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', 'Noto Sans CJK SC', sans-serif"
  },
  {
    id: "PingFang TC", label: "苹方-繁 (macOS)", group: "zh", isCjk: true,
    ascii: "PingFang TC", eastAsia: "PingFang TC", altName: "苹方-繁", charset: "88", family: "swiss",
    aliases: ["苹方-繁", "pingfang tc"],
    css: "'PingFang TC', 'Microsoft JhengHei', 'PingFang SC', 'Noto Sans CJK TC', sans-serif"
  },
  {
    id: "Hiragino Sans GB", label: "冬青黑体 (macOS)", group: "zh", isCjk: true,
    ascii: "Hiragino Sans GB", eastAsia: "Hiragino Sans GB", altName: "冬青黑体简体中文", charset: "86", family: "swiss",
    aliases: ["冬青黑体", "冬青黑体简体中文", "hiragino sans gb"],
    css: "'Hiragino Sans GB', 'PingFang SC', 'Microsoft YaHei', 'Noto Sans CJK SC', sans-serif"
  },
  {
    id: "Noto Sans SC", label: "思源黑体", group: "zh", isCjk: true,
    ascii: "Noto Sans SC", eastAsia: "Noto Sans SC", altName: "思源黑体", charset: "86", family: "swiss",
    aliases: ["思源黑体", "noto sans sc", "noto sans cjk sc", "source han sans sc", "source han sans cn"],
    css: "'Noto Sans SC', 'Noto Sans CJK SC', 'Source Han Sans SC', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Noto Serif SC", label: "思源宋体", group: "zh", isCjk: true,
    ascii: "Noto Serif SC", eastAsia: "Noto Serif SC", altName: "思源宋体", charset: "86", family: "roman",
    aliases: ["思源宋体", "noto serif sc", "noto serif cjk sc", "source han serif sc", "source han serif cn"],
    css: "'Noto Serif SC', 'Noto Serif CJK SC', 'Source Han Serif SC', 'SimSun', 'Songti SC', serif"
  },
  {
    id: "Microsoft JhengHei", label: "微软正黑体 (繁)", group: "zh", isCjk: true,
    ascii: "Microsoft JhengHei", eastAsia: "Microsoft JhengHei", altName: "微軟正黑體", charset: "88", family: "swiss",
    aliases: ["微软正黑体", "微軟正黑體", "microsoft jhenghei", "msjh"],
    css: "'Microsoft JhengHei', '微軟正黑體', 'PingFang TC', 'Microsoft YaHei', 'Noto Sans CJK TC', sans-serif"
  },
  {
    id: "PMingLiU", label: "新细明体 (繁)", group: "zh", isCjk: true,
    ascii: "PMingLiU", eastAsia: "PMingLiU", altName: "新細明體", charset: "88", family: "roman",
    aliases: ["新细明体", "新細明體", "pmingliu", "mingliu", "细明体"],
    css: "'PMingLiU', '新細明體', 'MingLiU', 'Songti TC', 'SimSun', serif"
  },
  {
    id: "DFKai-SB", label: "标楷体 (繁)", group: "zh", isCjk: true,
    ascii: "DFKai-SB", eastAsia: "DFKai-SB", altName: "標楷體", charset: "88", family: "script",
    aliases: ["标楷体", "標楷體", "dfkai-sb", "biaukai"],
    css: "'DFKai-SB', '標楷體', 'BiauKai', 'Kaiti TC', 'KaiTi', serif"
  },
  {
    id: "Meiryo", label: "Meiryo (日文 Office)", group: "zh", isCjk: true,
    ascii: "Meiryo", eastAsia: "Meiryo", altName: "メイリオ", charset: "80", family: "swiss",
    aliases: ["meiryo", "メイリオ", "meiryo ui"],
    css: "'Meiryo', 'Yu Gothic', 'Hiragino Kaku Gothic ProN', 'Noto Sans CJK JP', sans-serif"
  },
  {
    id: "Yu Gothic", label: "Yu Gothic (日文默认)", group: "zh", isCjk: true,
    ascii: "Yu Gothic", eastAsia: "Yu Gothic", altName: "游ゴシック", charset: "80", family: "swiss",
    aliases: ["yu gothic", "游ゴシック", "yu gothic ui", "yugothic"],
    css: "'Yu Gothic', 'YuGothic', 'Meiryo', 'Hiragino Sans', 'Noto Sans CJK JP', sans-serif"
  },
  {
    id: "Malgun Gothic", label: "Malgun Gothic (韩文)", group: "zh", isCjk: true,
    ascii: "Malgun Gothic", eastAsia: "Malgun Gothic", altName: "맑은 고딕", charset: "81", family: "swiss",
    aliases: ["malgun gothic", "맑은 고딕", "apple sd gothic neo"],
    css: "'Malgun Gothic', 'Apple SD Gothic Neo', 'Noto Sans CJK KR', sans-serif"
  },

  // Latin MS Office Standard Fonts (Office 2007–365 & Design / Code)
  {
    id: "Calibri", label: "Calibri (Office 经典默认)", group: "en", isCjk: false,
    ascii: "Calibri", eastAsia: "DengXian", altName: "", charset: "00", family: "swiss",
    aliases: ["calibri", "carlito"],
    css: "'Calibri', 'Carlito', 'DengXian', '等线', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Calibri Light", label: "Calibri Light", group: "en", isCjk: false,
    ascii: "Calibri Light", eastAsia: "DengXian Light", altName: "", charset: "00", family: "swiss",
    aliases: ["calibri light"],
    css: "'Calibri Light', 'Calibri', 'Carlito', 'DengXian Light', 'PingFang SC', sans-serif"
  },
  {
    id: "Aptos", label: "Aptos (Office 365 默认)", group: "en", isCjk: false,
    ascii: "Aptos", eastAsia: "DengXian", altName: "", charset: "00", family: "swiss",
    aliases: ["aptos", "bierstadt"],
    css: "'Aptos', 'Calibri', 'Segoe UI', 'DengXian', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Aptos Display", label: "Aptos Display", group: "en", isCjk: false,
    ascii: "Aptos Display", eastAsia: "DengXian", altName: "", charset: "00", family: "swiss",
    aliases: ["aptos display"],
    css: "'Aptos Display', 'Aptos', 'Calibri', 'Segoe UI', 'DengXian', 'PingFang SC', sans-serif"
  },
  {
    id: "Aptos Narrow", label: "Aptos Narrow", group: "en", isCjk: false,
    ascii: "Aptos Narrow", eastAsia: "DengXian", altName: "", charset: "00", family: "swiss",
    aliases: ["aptos narrow"],
    css: "'Aptos Narrow', 'Arial Narrow', 'Aptos', 'Calibri', 'DengXian', sans-serif"
  },
  {
    id: "Aptos Serif", label: "Aptos Serif", group: "en", isCjk: false,
    ascii: "Aptos Serif", eastAsia: "SimSun", altName: "", charset: "00", family: "roman",
    aliases: ["aptos serif"],
    css: "'Aptos Serif', 'Cambria', 'Georgia', 'SimSun', 'Songti SC', serif"
  },
  {
    id: "Times New Roman", label: "Times New Roman", group: "en", isCjk: false,
    ascii: "Times New Roman", eastAsia: "SimSun", altName: "", charset: "00", family: "roman",
    aliases: ["times new roman", "times", "liberation serif"],
    css: "'Times New Roman', 'Liberation Serif', 'SimSun', '宋体', 'Songti SC', serif"
  },
  {
    id: "Arial", label: "Arial", group: "en", isCjk: false,
    ascii: "Arial", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["arial", "liberation sans", "helvetica"],
    css: "'Arial', 'Helvetica Neue', 'Liberation Sans', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Arial Narrow", label: "Arial Narrow", group: "en", isCjk: false,
    ascii: "Arial Narrow", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["arial narrow"],
    css: "'Arial Narrow', 'Arial', 'Helvetica Neue', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Arial Black", label: "Arial Black", group: "en", isCjk: false,
    ascii: "Arial Black", eastAsia: "SimHei", altName: "", charset: "00", family: "swiss",
    aliases: ["arial black"],
    css: "'Arial Black', 'Arial', 'SimHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Cambria", label: "Cambria", group: "en", isCjk: false,
    ascii: "Cambria", eastAsia: "SimSun", altName: "", charset: "00", family: "roman",
    aliases: ["cambria", "cambria math", "caladea"],
    css: "'Cambria', 'Caladea', 'Georgia', 'SimSun', 'Songti SC', serif"
  },
  {
    id: "Georgia", label: "Georgia", group: "en", isCjk: false,
    ascii: "Georgia", eastAsia: "SimSun", altName: "", charset: "00", family: "roman",
    aliases: ["georgia"],
    css: "'Georgia', 'Times New Roman', 'SimSun', 'Songti SC', serif"
  },
  {
    id: "Garamond", label: "Garamond", group: "en", isCjk: false,
    ascii: "Garamond", eastAsia: "SimSun", altName: "", charset: "00", family: "roman",
    aliases: ["garamond", "eb garamond"],
    css: "'Garamond', 'EB Garamond', 'Georgia', 'Times New Roman', 'SimSun', serif"
  },
  {
    id: "Palatino Linotype", label: "Palatino Linotype", group: "en", isCjk: false,
    ascii: "Palatino Linotype", eastAsia: "SimSun", altName: "", charset: "00", family: "roman",
    aliases: ["palatino linotype", "palatino", "book antiqua"],
    css: "'Palatino Linotype', 'Book Antiqua', 'Palatino', 'Georgia', 'SimSun', serif"
  },
  {
    id: "Century Gothic", label: "Century Gothic", group: "en", isCjk: false,
    ascii: "Century Gothic", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["century gothic", "futura"],
    css: "'Century Gothic', 'Futura', 'Avenir', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Segoe UI", label: "Segoe UI", group: "en", isCjk: false,
    ascii: "Segoe UI", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["segoe ui"],
    css: "'Segoe UI', 'Microsoft YaHei', 'PingFang SC', -apple-system, sans-serif"
  },
  {
    id: "Segoe UI Semibold", label: "Segoe UI Semibold", group: "en", isCjk: false,
    ascii: "Segoe UI Semibold", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["segoe ui semibold"],
    css: "'Segoe UI Semibold', 'Segoe UI', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Verdana", label: "Verdana", group: "en", isCjk: false,
    ascii: "Verdana", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["verdana"],
    css: "'Verdana', 'Geneva', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Tahoma", label: "Tahoma", group: "en", isCjk: false,
    ascii: "Tahoma", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["tahoma"],
    css: "'Tahoma', 'Geneva', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Trebuchet MS", label: "Trebuchet MS", group: "en", isCjk: false,
    ascii: "Trebuchet MS", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["trebuchet ms", "trebuchet"],
    css: "'Trebuchet MS', 'Helvetica Neue', 'Microsoft YaHei', 'PingFang SC', sans-serif"
  },
  {
    id: "Franklin Gothic Medium", label: "Franklin Gothic Medium", group: "en", isCjk: false,
    ascii: "Franklin Gothic Medium", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "swiss",
    aliases: ["franklin gothic medium", "franklin gothic"],
    css: "'Franklin Gothic Medium', 'Arial Narrow', 'Arial', 'Microsoft YaHei', sans-serif"
  },
  {
    id: "Impact", label: "Impact", group: "en", isCjk: false,
    ascii: "Impact", eastAsia: "SimHei", altName: "", charset: "00", family: "swiss",
    aliases: ["impact"],
    css: "'Impact', 'Haettenschweiler', 'Arial Black', 'SimHei', sans-serif"
  },
  {
    id: "Comic Sans MS", label: "Comic Sans MS", group: "en", isCjk: false,
    ascii: "Comic Sans MS", eastAsia: "YouYuan", altName: "", charset: "00", family: "script",
    aliases: ["comic sans ms", "comic sans"],
    css: "'Comic Sans MS', 'Chalkboard SE', 'YouYuan', 'PingFang SC', cursive, sans-serif"
  },
  {
    id: "Helvetica Neue", label: "Helvetica Neue", group: "en", isCjk: false,
    ascii: "Helvetica Neue", eastAsia: "PingFang SC", altName: "", charset: "00", family: "swiss",
    aliases: ["helvetica neue"],
    css: "'Helvetica Neue', 'Arial', 'PingFang SC', 'Microsoft YaHei', sans-serif"
  },
  {
    id: "Inter", label: "Inter (现代无衬线)", group: "en", isCjk: false,
    ascii: "Inter", eastAsia: "PingFang SC", altName: "", charset: "00", family: "swiss",
    aliases: ["inter", "roboto"],
    css: "'Inter', 'Roboto', 'PingFang SC', 'Microsoft YaHei', -apple-system, sans-serif"
  },
  {
    id: "Consolas", label: "Consolas (等宽代码)", group: "en", isCjk: false,
    ascii: "Consolas", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "modern",
    aliases: ["consolas", "sf mono", "menlo", "mono", "monospace"],
    css: "'Consolas', 'SF Mono', 'Menlo', 'Liberation Mono', 'Courier New', monospace"
  },
  {
    id: "Cascadia Code", label: "Cascadia Code", group: "en", isCjk: false,
    ascii: "Cascadia Code", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "modern",
    aliases: ["cascadia code", "cascadia mono", "fira code"],
    css: "'Cascadia Code', 'Fira Code', 'Consolas', 'SF Mono', 'Menlo', monospace"
  },
  {
    id: "JetBrains Mono", label: "JetBrains Mono", group: "en", isCjk: false,
    ascii: "JetBrains Mono", eastAsia: "Microsoft YaHei", altName: "", charset: "00", family: "modern",
    aliases: ["jetbrains mono"],
    css: "'JetBrains Mono', 'SF Mono', 'Consolas', 'Menlo', monospace"
  },
  {
    id: "Courier New", label: "Courier New", group: "en", isCjk: false,
    ascii: "Courier New", eastAsia: "SimSun", altName: "", charset: "00", family: "modern",
    aliases: ["courier new", "courier"],
    css: "'Courier New', 'Consolas', 'Liberation Mono', monospace"
  }
];

// Exact MS Word / WPS Chinese Point-Name Scale + Standard Numeric Sizes (in pt)
export const OFFICE_FONT_SIZES = [
  { pt: 42, label: "初号 (42pt)", group: "zh" },
  { pt: 36, label: "小初 (36pt)", group: "zh" },
  { pt: 26, label: "一号 (26pt)", group: "zh" },
  { pt: 24, label: "小一 (24pt)", group: "zh" },
  { pt: 22, label: "二号 (22pt)", group: "zh" },
  { pt: 18, label: "小二 (18pt)", group: "zh" },
  { pt: 16, label: "三号 (16pt)", group: "zh" },
  { pt: 15, label: "小三 (15pt)", group: "zh" },
  { pt: 14, label: "四号 (14pt)", group: "zh" },
  { pt: 12, label: "小四 (12pt)", group: "zh" },
  { pt: 10.5, label: "五号 (10.5pt)", group: "zh" },
  { pt: 9, label: "小五 (9pt)", group: "zh" },
  { pt: 7.5, label: "六号 (7.5pt)", group: "zh" },
  { pt: 6.5, label: "小六 (6.5pt)", group: "zh" },
  { pt: 5.5, label: "七号 (5.5pt)", group: "zh" },
  { pt: 5, label: "八号 (5pt)", group: "zh" },
  { pt: 8, label: "8 pt", group: "num" },
  { pt: 9, label: "9 pt", group: "num" },
  { pt: 10, label: "10 pt", group: "num" },
  { pt: 10.5, label: "10.5 pt", group: "num" },
  { pt: 11, label: "11 pt", group: "num" },
  { pt: 12, label: "12 pt", group: "num" },
  { pt: 14, label: "14 pt", group: "num" },
  { pt: 16, label: "16 pt", group: "num" },
  { pt: 18, label: "18 pt", group: "num" },
  { pt: 20, label: "20 pt", group: "num" },
  { pt: 22, label: "22 pt", group: "num" },
  { pt: 24, label: "24 pt", group: "num" },
  { pt: 26, label: "26 pt", group: "num" },
  { pt: 28, label: "28 pt", group: "num" },
  { pt: 36, label: "36 pt", group: "num" },
  { pt: 48, label: "48 pt", group: "num" },
  { pt: 72, label: "72 pt", group: "num" }
];

const OFFICE_FONT_LOOKUP = new Map();
for (const entry of OFFICE_FONT_CATALOG) {
  OFFICE_FONT_LOOKUP.set(entry.id.toLowerCase(), entry);
  if (entry.altName) OFFICE_FONT_LOOKUP.set(entry.altName.toLowerCase(), entry);
  for (const al of entry.aliases || []) {
    const key = al.toLowerCase();
    if (!OFFICE_FONT_LOOKUP.has(key)) OFFICE_FONT_LOOKUP.set(key, entry);
  }
}

export function lookupOfficeFont(rawName) {
  const clean = String(rawName || "").replace(/['"]/g, "").trim();
  if (!clean) return null;
  const exact = OFFICE_FONT_LOOKUP.get(clean.toLowerCase());
  if (exact) return exact;
  // Strip localized weight suffixes like "Microsoft YaHei Bold" or "SimSun Regular"
  const stripped = clean.replace(/\s+(regular|medium|bold|thin|normal|gb2312)$/i, "").trim().toLowerCase();
  return OFFICE_FONT_LOOKUP.get(stripped) || null;
}

/**
 * Extract the clean primary font name from a CSS font-family stack or raw Office font name.
 * Used for syncing toolbar dropdowns accurately when clicking inside any imported document.
 */
export function extractPrimaryFontName(fontSpec) {
  const parts = String(fontSpec || "")
    .split(",")
    .map(p => p.replace(/['"]/g, "").trim())
    .filter(p => p && !/^(var\(|inherit|initial|unset|sans-serif|serif|monospace|cursive|system-ui|-apple-system|blinkmacsystemfont)$/i.test(p));
  if (parts.length === 0) return "";
  const first = parts[0];
  const entry = lookupOfficeFont(first);
  return entry ? entry.id : first;
}

/**
 * Ensure a font select dropdown contains and selects any font name — including custom/brand
 * fonts imported from external MS Office / WPS documents so they are never lost or misdisplayed.
 */
export function ensureFontOptionInSelect(selectEl, fontSpec, defaultValue = "") {
  if (!selectEl) return "";
  const primary = extractPrimaryFontName(fontSpec);
  const target = primary || defaultValue;
  if (!target) {
    selectEl.value = "";
    return "";
  }
  const low = target.toLowerCase();
  for (const opt of Array.from(selectEl.options || [])) {
    if (opt.value.toLowerCase() === low) {
      selectEl.value = opt.value;
      return opt.value;
    }
  }
  let customGrp = selectEl.querySelector('optgroup[data-custom-fonts="1"]');
  if (!customGrp) {
    customGrp = document.createElement("optgroup");
    customGrp.label = "文档自定义字体";
    customGrp.dataset.customFonts = "1";
    selectEl.appendChild(customGrp);
  }
  const opt = document.createElement("option");
  opt.value = target;
  opt.textContent = `${target} (文档字体)`;
  opt.dataset.customFont = "1";
  customGrp.appendChild(opt);
  selectEl.value = target;
  return target;
}

/**
 * Resolve one or more Office font names (e.g. "SimSun", "宋体", "Calibri, 微软雅黑", "仿宋_GB2312",
 * or any custom corporate font) into a cross-platform CSS font-family stack (single-quoted, HTML-attribute safe)
 * so documents render identically on Windows, macOS, and Linux!
 */
export function resolveOfficeFontCss(fontInput, extraEastAsia = "") {
  const rawList = [];
  for (const part of String(fontInput || "").split(",")) {
    const c = part.replace(/['"]/g, "").trim();
    if (c && !/^(var\(|inherit|initial|unset|sans-serif|serif|monospace|cursive|system-ui|-apple-system|blinkmacsystemfont)$/i.test(c)) {
      rawList.push(c);
    }
  }
  if (extraEastAsia) {
    const ea = String(extraEastAsia).replace(/['"]/g, "").trim();
    if (ea) rawList.push(ea);
  }
  if (rawList.length === 0) return OFFICE_FONT_CATALOG[0].css;

  const out = [];
  const seen = new Set();
  let generic = "sans-serif";
  let matchedKnown = false;
  const addTok = (tok) => {
    const bare = tok.replace(/['"]/g, "").trim();
    if (!bare) return;
    const low = bare.toLowerCase();
    if (low === "serif" || low === "sans-serif" || low === "monospace" || low === "cursive") {
      generic = low;
      return;
    }
    if (seen.has(low)) return;
    seen.add(low);
    out.push(`'${bare}'`);
  };

  const isCjkToken = (s) => {
    const bare = String(s || "").replace(/['"]/g, "").trim();
    if (!bare) return false;
    const e = lookupOfficeFont(bare);
    if (e) return !!e.isCjk;
    return /[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]|song|hei|kai|fang|yahei|jhenghei|pingfang|dengxian|lisu|youyuan|mingliu|meiryo|hiragino|malgun|noto\s*(?:sans|serif)\s*cjk|source\s*han|fz/i.test(bare);
  };
  const hasExplicitCjk = rawList.length > 1 && rawList.some(isCjkToken);

  for (const name of rawList) {
    const entry = lookupOfficeFont(name);
    if (entry) {
      matchedKnown = true;
      // Preserve explicit font first, then canonical ID & cross-platform metric-compatible stack.
      // CRITICAL: When rawList specifies BOTH a Latin font (e.g. Times New Roman) AND an explicit EastAsia font
      // (e.g. 仿宋_GB2312), omit generic CJK fallbacks (like SimSun/DengXian) from the Latin font's stack so
      // Chinese glyphs render in the explicit EastAsia font and OOXML round-trip preserves w:eastAsia!
      addTok(name);
      for (const tok of entry.css.split(",")) {
        if (hasExplicitCjk && !entry.isCjk && isCjkToken(tok)) continue;
        addTok(tok);
      }
    } else {
      addTok(name);
    }
  }
  // Smart metric-compatible fallback for arbitrary external fonts (e.g. corporate / third-party fonts)
  if (!matchedKnown && rawList.length > 0) {
    const joined = rawList.join(" ");
    if (/mono|code|courier|consolas|menlo|fixed/i.test(joined)) {
      addTok("Consolas"); addTok("SF Mono"); addTok("Menlo");
      generic = "monospace";
    } else if (/serif|song|kai|fang|ming|times|garamond|georgia|cambria|palatino|宋|楷|仿|明|隶/i.test(joined)) {
      addTok("SimSun"); addTok("Songti SC"); addTok("Noto Serif CJK SC");
      generic = "serif";
    } else {
      addTok("Microsoft YaHei"); addTok("PingFang SC"); addTok("Noto Sans CJK SC");
      generic = "sans-serif";
    }
  }
  out.push(generic);
  return out.join(", ");
}

/**
 * Split any Office font name or CSS font-family stack into canonical OOXML Latin + EastAsia pair
 * for 100% Microsoft Office / WPS compatible export.
 */
export function resolveOfficeFontPair(fontSpec, fallbackLatin = "Calibri", fallbackEa = "DengXian") {
  const parts = String(fontSpec || "")
    .split(",")
    .map(p => p.replace(/['"]/g, "").trim())
    .filter(p => p && !/^(var\(|inherit|initial|unset|sans-serif|serif|monospace|cursive|system-ui|-apple-system|blinkmacsystemfont)$/i.test(p));

  if (parts.length === 0) {
    return { ascii: fallbackLatin, hAnsi: fallbackLatin, eastAsia: fallbackEa, cs: fallbackLatin, primary: fallbackEa };
  }

  let latin = "";
  let eastAsia = "";
  let firstPrimary = "";

  for (const p of parts) {
    const entry = lookupOfficeFont(p);
    if (entry) {
      if (!firstPrimary) firstPrimary = entry.id;
      if (entry.isCjk) {
        if (!eastAsia) eastAsia = entry.eastAsia;
        if (!latin && parts.length === 1) latin = entry.ascii;
      } else {
        if (!latin) latin = entry.ascii;
        if (!eastAsia && parts.length === 1) eastAsia = entry.eastAsia;
      }
    } else {
      const isCjkRaw = /[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]|song|hei|kai|fang|yahei|jhenghei|pingfang|dengxian|lisu|youyuan|mingliu|meiryo|gothic|malgun|noto.*cjk|han|fz/i.test(p);
      if (!firstPrimary) firstPrimary = p;
      if (isCjkRaw && !eastAsia) eastAsia = p;
      else if (!isCjkRaw && !latin) latin = p;
    }
    if (latin && eastAsia) break;
  }

  if (!latin && eastAsia) {
    const eaEntry = lookupOfficeFont(eastAsia);
    latin = eaEntry ? eaEntry.ascii : eastAsia;
  }
  if (!eastAsia && latin) {
    const latEntry = lookupOfficeFont(latin);
    eastAsia = latEntry ? latEntry.eastAsia : fallbackEa;
  }
  return {
    ascii: latin || fallbackLatin,
    hAnsi: latin || fallbackLatin,
    eastAsia: eastAsia || fallbackEa,
    cs: latin || fallbackLatin,
    primary: firstPrimary || eastAsia || latin || fallbackLatin
  };
}

/**
 * Build a complete ECMA-376 word/fontTable.xml registering every font used in the document
 * with proper <w:altName>, <w:charset>, and <w:family> attributes identical to MS Word.
 */
export function buildOfficeFontTableXml(usedFontNames = []) {
  const names = new Set(["Calibri", "DengXian", "Microsoft YaHei", "SimSun", "Times New Roman", "Consolas"]);
  for (const n of usedFontNames || []) {
    const clean = String(n || "").replace(/['"]/g, "").trim();
    if (clean) names.add(clean);
  }
  const fontTags = Array.from(names).map((name) => {
    const entry = lookupOfficeFont(name);
    const charset = entry ? entry.charset : (/[\u4e00-\u9fff]/.test(name) ? "86" : "00");
    const family = entry ? entry.family : "auto";
    const altXml = entry && entry.altName && entry.altName !== name
      ? `<w:altName w:val="${ooxmlEscape(entry.altName)}"/>`
      : "";
    return `  <w:font w:name="${ooxmlEscape(name)}">${altXml}<w:charset w:val="${charset}"/><w:family w:val="${family}"/></w:font>`;
  }).join("\n");

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
${fontTags}
</w:fonts>`;
}

export function buildOfficeFontOptionsHtml(selectedId = "DengXian", includeDefaultOpt = false) {
  const selNorm = String(selectedId || "").trim().toLowerCase();
  const zhOpts = OFFICE_FONT_CATALOG.filter(f => f.group === "zh").map(f =>
    `<option value="${ooxmlEscape(f.id)}"${f.id.toLowerCase() === selNorm ? " selected" : ""}>${ooxmlEscape(f.label)}</option>`
  ).join("");
  const enOpts = OFFICE_FONT_CATALOG.filter(f => f.group === "en").map(f =>
    `<option value="${ooxmlEscape(f.id)}"${f.id.toLowerCase() === selNorm ? " selected" : ""}>${ooxmlEscape(f.label)}</option>`
  ).join("");
  const defOpt = includeDefaultOpt ? `<option value=""${!selNorm ? " selected" : ""}>默认 (Calibri / 等线)</option>` : "";
  return `${defOpt}<optgroup label="中文与 CJK 字体（Office / 公文标准）">${zhOpts}</optgroup><optgroup label="西文字体（Office 2007–365）">${enOpts}</optgroup>`;
}

export function buildOfficeFontSizeOptionsHtml(selectedPt = 10.5, unit = "pt", includeChinese = true) {
  const selNum = Number(selectedPt);
  let matched = false;
  const mkOpt = (item) => {
    const val = unit === "pt" ? `${item.pt}pt` : String(item.pt);
    const isSel = !matched && Number.isFinite(selNum) && Math.abs(item.pt - selNum) < 0.05;
    if (isSel) matched = true;
    return `<option value="${val}"${isSel ? " selected" : ""}>${ooxmlEscape(item.label)}</option>`;
  };
  const zhHtml = includeChinese
    ? `<optgroup label="中文字号（Word 标准）">${OFFICE_FONT_SIZES.filter(s => s.group === "zh").map(mkOpt).join("")}</optgroup>`
    : "";
  const numHtml = `<optgroup label="磅值字号 (pt)">${OFFICE_FONT_SIZES.filter(s => s.group === "num").map(mkOpt).join("")}</optgroup>`;
  return zhHtml + numHtml;
}

/**
 * Build a complete ECMA-376 theme1.xml shared by Word, Excel, and PowerPoint
 * so MS Office & WPS Office resolve accent colors and CJK/Latin fonts cleanly.
 */
export function buildOfficeThemeXml(themeName = "Office Theme", latinFont = "Calibri", eaFont = "DengXian") {
  const safeName = ooxmlEscape(themeName || "Office Theme");
  const safeLat = ooxmlEscape(latinFont || "Calibri");
  const safeEa = ooxmlEscape(eaFont || "DengXian");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${safeName}">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="334155"/></a:dk2>
      <a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="0F766E"/></a:accent2>
      <a:accent3><a:srgbClr val="D97706"/></a:accent3>
      <a:accent4><a:srgbClr val="DC2626"/></a:accent4>
      <a:accent5><a:srgbClr val="7C3AED"/></a:accent5>
      <a:accent6><a:srgbClr val="059669"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink>
      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="${safeLat}"/><a:ea typeface="${safeEa}"/><a:cs typeface=""/><a:font script="Hans" typeface="等线"/><a:font script="Hant" typeface="新細明體"/></a:majorFont>
      <a:minorFont><a:latin typeface="${safeLat}"/><a:ea typeface="${safeEa}"/><a:cs typeface=""/><a:font script="Hans" typeface="等线"/><a:font script="Hant" typeface="新細明體"/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;
}

/**
 * Convert WebP / SVG data URLs to universally supported PNG data URLs in browser/WebView
 * so MS Office (2016-365) and WPS Office never display broken red-X placeholders.
 */
export async function ensureOoxmlCompatibleImageDataUrl(dataUrl, fallbackW = 800, fallbackH = 600) {
  const s = String(dataUrl || "");
  if (!/^data:image\/(webp|svg\+xml)/i.test(s)) return s;
  if (typeof document === "undefined" || typeof Image === "undefined") return s;
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      try {
        const w = Math.max(1, Math.min(2400, img.naturalWidth || img.width || fallbackW));
        const h = Math.max(1, Math.min(2400, img.naturalHeight || img.height || fallbackH));
        const cvs = document.createElement("canvas");
        cvs.width = w;
        cvs.height = h;
        const ctx = cvs.getContext("2d");
        if (!ctx) { resolve(s); return; }
        ctx.drawImage(img, 0, 0, w, h);
        const png = cvs.toDataURL("image/png");
        resolve(png && png.startsWith("data:image/png;base64,") ? png : s);
      } catch (_) {
        resolve(s);
      }
    };
    img.onerror = () => resolve(s);
    img.src = s;
  });
}

export async function normalizeOoxmlImagesInBlocks(blocks) {
  if (!Array.isArray(blocks) || typeof document === "undefined") return blocks;
  for (const b of blocks) {
    if (!b || typeof b !== "object") continue;
    if (b.src && /^data:image\/(webp|svg\+xml)/i.test(b.src)) {
      b.src = await ensureOoxmlCompatibleImageDataUrl(b.src, b.widthPx || 640, b.heightPx || 400);
    }
    if (b.imgUrl && /^data:image\/(webp|svg\+xml)/i.test(b.imgUrl)) {
      b.imgUrl = await ensureOoxmlCompatibleImageDataUrl(b.imgUrl, b.widthPx || 640, b.heightPx || 400);
    }
    if (Array.isArray(b.runs)) {
      for (const r of b.runs) {
        if (r?.imgUrl && /^data:image\/(webp|svg\+xml)/i.test(r.imgUrl)) {
          r.imgUrl = await ensureOoxmlCompatibleImageDataUrl(r.imgUrl, r.widthPx || 640, r.heightPx || 400);
        }
      }
    }
    if (b.richTable?.rows) {
      for (const row of b.richTable.rows) {
        for (const cell of (row.cells || [])) {
          for (const p of (cell.paras || [])) {
            for (const r of (p.runs || [])) {
              if (r?.imgUrl && /^data:image\/(webp|svg\+xml)/i.test(r.imgUrl)) {
                r.imgUrl = await ensureOoxmlCompatibleImageDataUrl(r.imgUrl, r.widthPx || 400, r.heightPx || 300);
              }
            }
          }
        }
      }
    }
  }
  return blocks;
}

export async function normalizeOoxmlImagesInSheets(sheets) {
  if (!Array.isArray(sheets) || typeof document === "undefined") return sheets;
  for (const sh of sheets) {
    if (!sh || !Array.isArray(sh.drawings)) continue;
    for (const dr of sh.drawings) {
      if (dr?.kind === "image" && dr.imgUrl && /^data:image\/(webp|svg\+xml)/i.test(dr.imgUrl)) {
        dr.imgUrl = await ensureOoxmlCompatibleImageDataUrl(dr.imgUrl, dr.widthPx || 640, dr.heightPx || 400);
      }
    }
  }
  return sheets;
}

export async function normalizeOoxmlImagesInSlides(slides) {
  if (!Array.isArray(slides) || typeof document === "undefined") return slides;
  for (const sl of slides) {
    if (!sl || !Array.isArray(sl.elements)) continue;
    for (const el of sl.elements) {
      if (!el || el.type !== "image") continue;
      if (el.imgUrl && /^data:image\/(webp|svg\+xml)/i.test(el.imgUrl)) {
        el.imgUrl = await ensureOoxmlCompatibleImageDataUrl(el.imgUrl, el.w || 640, el.h || 400);
      }
      if (el.src && /^data:image\/(webp|svg\+xml)/i.test(el.src)) {
        el.src = await ensureOoxmlCompatibleImageDataUrl(el.src, el.w || 640, el.h || 400);
      }
    }
  }
  return slides;
}



