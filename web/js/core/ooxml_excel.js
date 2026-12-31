/* ==========================================================================
   AirOffice — High-Fidelity Excel (.xlsx) OOXML Parser & Exporter (ooxml_excel.js)
   Preserves xl/styles.xml (fonts, fills, borders, alignment, wrap, indent,
   numFmt dates/currency/percent), <mergeCells>, <cols> widths, <row ht> heights,
   <sheetViews> freeze panes, cached formula values, shared formulas, embedded
   drawings (images + charts), AND keeps zero-OOM streaming for 1M+ row sheets!
   ========================================================================== */

import {
  ooxmlEscape,
  ooxmlUnescape,
  ooxmlIterDirect,
  ooxmlGetChild,
  ooxmlGetAttr,
  ooxmlParseRels,
  ooxmlBytesToDataUrl,
  parseOoxmlTheme,
  applyExcelTint,
  EXCEL_INDEXED_COLORS,
  EXCEL_BUILTIN_NUMFMTS,
  DEFAULT_OFFICE_THEME_COLORS,
  resolveOfficeFontPair,
  lookupOfficeFont,
  buildOfficeThemeXml
} from "./ooxml_common.js";

const EXCEL_THEME_INDEX_ORDER = [
  "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"
];

function resolveExcelColorTag(tagStr, themeColors) {
  if (!tagStr) return "";
  const rgb = ooxmlGetAttr(tagStr, "rgb");
  if (rgb) {
    const clean = rgb.replace(/^#/, "").toUpperCase();
    if (clean.length === 8) {
      // Ignore fully transparent ARGB (00xxxxxx)
      if (clean.startsWith("00")) return "";
      return `#${clean.slice(2)}`;
    }
    if (clean.length === 6) return `#${clean}`;
  }
  const themeAttr = ooxmlGetAttr(tagStr, "theme");
  if (themeAttr !== "") {
    const idx = parseInt(themeAttr, 10);
    const slot = EXCEL_THEME_INDEX_ORDER[idx];
    const hex = (slot && (themeColors[slot] || DEFAULT_OFFICE_THEME_COLORS[slot])) || "";
    if (hex) {
      const tint = ooxmlGetAttr(tagStr, "tint");
      return tint !== "" ? applyExcelTint(hex, parseFloat(tint)) : `#${hex}`;
    }
  }
  const idxAttr = ooxmlGetAttr(tagStr, "indexed");
  if (idxAttr !== "") {
    const idx = parseInt(idxAttr, 10);
    if (idx >= 0 && idx < EXCEL_INDEXED_COLORS.length) {
      return `#${EXCEL_INDEXED_COLORS[idx]}`;
    }
  }
  return "";
}

function mapExcelBorderStyle(styleAttr, colorCss) {
  const s = String(styleAttr || "").toLowerCase();
  if (!s || s === "none") return "";
  const col = colorCss || "#1f2937";
  if (s === "double") return `3px double ${col}`;
  if (s === "thick") return `2.5px solid ${col}`;
  if (s === "medium") return `2px solid ${col}`;
  if (s === "mediumdashed" || s === "mediumdashdot") return `2px dashed ${col}`;
  if (s === "dashed" || s === "dashdot" || s === "dashdotdot" || s === "slantdashdot") return `1px dashed ${col}`;
  if (s === "dotted" || s === "hair") return `1px dotted ${col}`;
  return `1px solid ${col}`;
}

function parseXfAlignment(xfInner) {
  const alEl = ooxmlGetChild(xfInner, "alignment");
  if (!alEl) return null;
  let align = "";
  let vAlign = "";
  const h = ooxmlGetAttr(alEl.openTag, "horizontal").toLowerCase();
  if (h === "center" || h === "centercontinuous") align = "center";
  else if (h === "right") align = "right";
  else if (h === "left" || h === "justify") align = "left";
  const v = ooxmlGetAttr(alEl.openTag, "vertical").toLowerCase();
  if (v === "top") vAlign = "top";
  else if (v === "bottom") vAlign = "bottom";
  else if (v === "center") vAlign = "middle";
  const wrap = ooxmlGetAttr(alEl.openTag, "wrapText") === "1" || ooxmlGetAttr(alEl.openTag, "wrapText").toLowerCase() === "true";
  const shrinkToFit = ooxmlGetAttr(alEl.openTag, "shrinkToFit") === "1" || ooxmlGetAttr(alEl.openTag, "shrinkToFit").toLowerCase() === "true";
  const indent = parseInt(ooxmlGetAttr(alEl.openTag, "indent") || "0", 10) || 0;
  const textRotation = parseInt(ooxmlGetAttr(alEl.openTag, "textRotation") || "0", 10) || 0;
  return { align, vAlign, wrap, shrinkToFit, indent, textRotation };
}

function xlColIdxToLetter(idx) {
  let s = "";
  let n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function stripExcelFnNamespaces(formulaExpr) {
  if (!formulaExpr || !formulaExpr.includes("_xl")) return formulaExpr;
  // Strip _xlfn._xlws. and _xlfn. outside double-quoted string literals
  const parts = String(formulaExpr).split('"');
  for (let i = 0; i < parts.length; i += 2) {
    parts[i] = parts[i].replace(/\b_xlfn\._xlws\./gi, "").replace(/\b_xlfn\./gi, "");
  }
  return parts.join('"');
}

function shiftSharedFormulaExpr(baseExpr, dRow, dCol) {
  if (!baseExpr || (dRow === 0 && dCol === 0)) return baseExpr;
  const parts = String(baseExpr).split('"');
  const refRe = /((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u4e00-\u9fa5]+)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)\b(?![(\w])/gi;
  for (let i = 0; i < parts.length; i += 2) {
    parts[i] = parts[i].replace(refRe, (full, sheetPrefix, absCol, colLetters, absRow, rowDigits) => {
      let c = 0;
      const up = colLetters.toUpperCase();
      for (let k = 0; k < up.length; k++) c = c * 26 + (up.charCodeAt(k) - 64);
      c -= 1;
      let r = parseInt(rowDigits, 10) - 1;
      if (!absCol) c += dCol;
      if (!absRow) r += dRow;
      if (c < 0 || r < 0) return "#REF!";
      return `${sheetPrefix || ""}${absCol}${xlColIdxToLetter(c)}${absRow}${r + 1}`;
    });
  }
  return parts.join('"');
}

function extractFormulaTagFast(cInner) {
  const idx = cInner.indexOf("<f");
  if (idx === -1) return null;
  const after = cInner[idx + 2];
  if (after !== ">" && after !== " " && after !== "/") return null;
  const gt = cInner.indexOf(">", idx + 2);
  if (gt === -1) return null;
  const openTag = cInner.slice(idx, gt + 1);
  if (cInner[gt - 1] === "/") {
    return { openTag, text: "" };
  }
  const end = cInner.indexOf("</f>", gt + 1);
  if (end === -1) return null;
  return { openTag, text: cInner.slice(gt + 1, end) };
}

export function parseXlsxStylesXml(stylesXml, themeColors = DEFAULT_OFFICE_THEME_COLORS) {
  const numFmts = { ...EXCEL_BUILTIN_NUMFMTS };
  const fonts = [];
  const fills = [];
  const borders = [];
  const styleXfs = [];
  const cellXfs = [];
  const dxfs = [];

  if (!stylesXml) return { numFmts, cellXfs, dxfs };
  const ssIdx = stylesXml.indexOf("<styleSheet");
  const ssEnd = ssIdx !== -1 ? stylesXml.indexOf(">", ssIdx) : -1;
  const body = ssEnd !== -1 ? stylesXml.slice(ssEnd + 1) : stylesXml;

  // 1. Custom <numFmts>
  const numFmtsEl = ooxmlGetChild(body, "numFmts");
  if (numFmtsEl) {
    for (const nf of ooxmlIterDirect(numFmtsEl.inner, new Set(["numFmt"]))) {
      const id = parseInt(ooxmlGetAttr(nf.openTag, "numFmtId"), 10);
      const code = ooxmlGetAttr(nf.openTag, "formatCode");
      if (Number.isFinite(id) && code) numFmts[id] = code;
    }
  }

  // 2. <fonts>
  const fontsEl = ooxmlGetChild(body, "fonts");
  if (fontsEl) {
    for (const f of ooxmlIterDirect(fontsEl.inner, new Set(["font"]))) {
      const bEl = ooxmlGetChild(f.inner, "b");
      const bVal = bEl ? ooxmlGetAttr(bEl.openTag, "val").toLowerCase() : "";
      const bold = !!bEl && bVal !== "0" && bVal !== "false";

      const iEl = ooxmlGetChild(f.inner, "i");
      const iVal = iEl ? ooxmlGetAttr(iEl.openTag, "val").toLowerCase() : "";
      const italic = !!iEl && iVal !== "0" && iVal !== "false";

      const uEl = ooxmlGetChild(f.inner, "u");
      const uVal = uEl ? ooxmlGetAttr(uEl.openTag, "val").toLowerCase() : "";
      const underline = !!uEl && uVal !== "none" && uVal !== "0" && uVal !== "false";
      const underlineStyle = (underline && (uVal === "double" || uVal === "doubleaccounting")) ? "double" : "";

      const sEl = ooxmlGetChild(f.inner, "strike");
      const sVal = sEl ? ooxmlGetAttr(sEl.openTag, "val").toLowerCase() : "";
      const strike = !!sEl && sVal !== "0" && sVal !== "false";

      const szEl = ooxmlGetChild(f.inner, "sz");
      const fontSize = szEl ? parseFloat(ooxmlGetAttr(szEl.openTag, "val")) : 0;
      const nameEl = ooxmlGetChild(f.inner, "name");
      const fontFamily = nameEl ? ooxmlGetAttr(nameEl.openTag, "val") : "";
      const colEl = ooxmlGetChild(f.inner, "color");
      const color = colEl ? resolveExcelColorTag(colEl.openTag, themeColors) : "";
      fonts.push({ bold, italic, underline, underlineStyle, strike, fontSize, fontFamily, color });
    }
  }

  // 3. <fills>
  const fillsEl = ooxmlGetChild(body, "fills");
  if (fillsEl) {
    for (const fl of ooxmlIterDirect(fillsEl.inner, new Set(["fill"]))) {
      const pat = ooxmlGetChild(fl.inner, "patternFill");
      let bg = "";
      if (pat) {
        const pType = ooxmlGetAttr(pat.openTag, "patternType").toLowerCase();
        if (pType && pType !== "none") {
          const fgEl = ooxmlGetChild(pat.inner, "fgColor");
          const bgEl = ooxmlGetChild(pat.inner, "bgColor");
          if (pType === "solid") {
            bg = (fgEl && resolveExcelColorTag(fgEl.openTag, themeColors)) || "";
          } else {
            bg = (fgEl && resolveExcelColorTag(fgEl.openTag, themeColors))
              || (bgEl && resolveExcelColorTag(bgEl.openTag, themeColors))
              || "";
            if (pType === "gray125" && (!bg || bg.toUpperCase() === "#FFFFFF" || bg.toUpperCase() === "#000000")) bg = "";
          }
        }
      }
      fills.push({ bg });
    }
  }

  // 4. <borders>
  const bordersEl = ooxmlGetChild(body, "borders");
  if (bordersEl) {
    for (const bd of ooxmlIterDirect(bordersEl.inner, new Set(["border"]))) {
      const sides = {};
      let hasAny = false;
      for (const side of ["top", "right", "bottom", "left"]) {
        const sEl = ooxmlGetChild(bd.inner, side);
        if (!sEl) continue;
        const styleAttr = ooxmlGetAttr(sEl.openTag, "style");
        if (!styleAttr || styleAttr === "none") continue;
        const cEl = ooxmlGetChild(sEl.inner, "color");
        const col = cEl ? resolveExcelColorTag(cEl.openTag, themeColors) : "";
        const css = mapExcelBorderStyle(styleAttr, col);
        if (css) {
          sides[side] = css;
          hasAny = true;
        }
      }
      borders.push(hasAny ? sides : null);
    }
  }

  // 5. <cellStyleXfs> (named base styles inherited via xfId)
  const styleXfsEl = ooxmlGetChild(body, "cellStyleXfs");
  if (styleXfsEl) {
    for (const sxf of ooxmlIterDirect(styleXfsEl.inner, new Set(["xf"]))) {
      styleXfs.push({
        numFmtId: parseInt(ooxmlGetAttr(sxf.openTag, "numFmtId") || "0", 10) || 0,
        fontId: parseInt(ooxmlGetAttr(sxf.openTag, "fontId") || "0", 10) || 0,
        fillId: parseInt(ooxmlGetAttr(sxf.openTag, "fillId") || "0", 10) || 0,
        borderId: parseInt(ooxmlGetAttr(sxf.openTag, "borderId") || "0", 10) || 0,
        alignment: parseXfAlignment(sxf.inner)
      });
    }
  }

  // 6. <cellXfs>
  const xfsEl = ooxmlGetChild(body, "cellXfs");
  if (xfsEl) {
    for (const xf of ooxmlIterDirect(xfsEl.inner, new Set(["xf"]))) {
      const xfIdAttr = ooxmlGetAttr(xf.openTag, "xfId");
      const base = xfIdAttr !== "" ? (styleXfs[parseInt(xfIdAttr, 10)] || null) : null;

      const pickId = (attrName, applyAttrName, baseVal) => {
        const rawVal = ooxmlGetAttr(xf.openTag, attrName);
        const apply = ooxmlGetAttr(xf.openTag, applyAttrName).toLowerCase();
        const parsed = rawVal !== "" ? (parseInt(rawVal, 10) || 0) : -1;
        if (parsed > 0) return parsed;
        if (apply === "1" || apply === "true") return Math.max(0, parsed);
        if (base && baseVal > 0) return baseVal;
        return Math.max(0, parsed);
      };

      const numFmtId = pickId("numFmtId", "applyNumberFormat", base?.numFmtId || 0);
      const fontId = pickId("fontId", "applyFont", base?.fontId || 0);
      const fillId = pickId("fillId", "applyFill", base?.fillId || 0);
      const borderId = pickId("borderId", "applyBorder", base?.borderId || 0);

      const font = fonts[fontId] || {};
      const fill = fills[fillId] || {};
      const bdr = borders[borderId] || null;
      const ownAlign = parseXfAlignment(xf.inner);
      const applyAl = ooxmlGetAttr(xf.openTag, "applyAlignment");
      const al = ownAlign || ((applyAl !== "1" && applyAl.toLowerCase() !== "true" && base?.alignment) ? base.alignment : null);

      const align = al?.align || "";
      const vAlign = al?.vAlign || "";
      const wrap = !!al?.wrap;
      const shrinkToFit = !!al?.shrinkToFit;
      const indent = al?.indent || 0;
      const textRotation = al?.textRotation || 0;

      cellXfs.push({
        numFmtId,
        numFmtCode: numFmts[numFmtId] || "",
        bold: !!font.bold,
        italic: !!font.italic,
        underline: !!font.underline,
        underlineStyle: font.underlineStyle || "",
        strike: !!font.strike,
        fontSize: font.fontSize || 0,
        fontFamily: font.fontFamily || "",
        color: font.color && font.color !== "#000000" ? font.color : "",
        bg: fill.bg && fill.bg !== "#FFFFFF" ? fill.bg : "",
        borders: bdr,
        border: !!bdr,
        align,
        vAlign,
        wrap,
        shrinkToFit,
        indent,
        textRotation
      });
    }
  }

  // 7. <dxfs> (Differential formats used by <conditionalFormatting>)
  const dxfsEl = ooxmlGetChild(body, "dxfs");
  if (dxfsEl) {
    for (const dxf of ooxmlIterDirect(dxfsEl.inner, new Set(["dxf"]))) {
      let color = "";
      let bg = "";
      const fEl = ooxmlGetChild(dxf.inner, "font");
      if (fEl) {
        const cEl = ooxmlGetChild(fEl.inner, "color");
        if (cEl) color = resolveExcelColorTag(cEl.openTag, themeColors);
      }
      const flEl = ooxmlGetChild(dxf.inner, "fill");
      if (flEl) {
        const pat = ooxmlGetChild(flEl.inner, "patternFill");
        if (pat) {
          const bgEl = ooxmlGetChild(pat.inner, "bgColor");
          const fgEl = ooxmlGetChild(pat.inner, "fgColor");
          // Note: in <dxf>, Excel often stores solid background color in <bgColor>!
          bg = (bgEl && resolveExcelColorTag(bgEl.openTag, themeColors))
            || (fgEl && resolveExcelColorTag(fgEl.openTag, themeColors))
            || "";
        }
      }
      dxfs.push({ color, bg });
    }
  }

  return { numFmts, cellXfs, dxfs, defaultFont: fonts[0] || {} };
}

function parseSharedStringItemFast(siXml) {
  const cleaned = siXml.includes("<rPh") ? siXml.replace(/<rPh[\s>][\s\S]*?<\/rPh>/g, "") : siXml;
  let out = "";
  let pos = 0;
  while (true) {
    const tIdx = cleaned.indexOf("<t", pos);
    if (tIdx === -1) break;
    const ch = cleaned[tIdx + 2];
    if (ch !== ">" && ch !== " " && ch !== "/") { pos = tIdx + 2; continue; }
    const gt = cleaned.indexOf(">", tIdx + 2);
    if (gt === -1) break;
    if (cleaned[gt - 1] === "/") { pos = gt + 1; continue; }
    const closeT = cleaned.indexOf("</t>", gt + 1);
    if (closeT === -1) break;
    out += ooxmlUnescape(cleaned.slice(gt + 1, closeT));
    pos = closeT + 4;
  }
  return out;
}

function parseSharedStringRichRuns(siXml, themeColors) {
  if (!siXml || !siXml.includes("<rPr")) return null;
  const cleaned = siXml.includes("<rPh") ? siXml.replace(/<rPh[\s>][\s\S]*?<\/rPh>/g, "") : siXml;
  const inner = cleaned.replace(/^<(?:si|is)\b[^>]*>/i, "").replace(/<\/(?:si|is)>\s*$/i, "");
  const rEls = ooxmlIterDirect(inner, new Set(["r"]));
  if (rEls.length === 0) return null;
  const runs = [];
  let hasStyledRun = false;
  for (const rEl of rEls) {
    const tEl = ooxmlGetChild(rEl.inner, "t");
    const text = tEl ? ooxmlUnescape(tEl.inner) : "";
    const rPr = ooxmlGetChild(rEl.inner, "rPr");
    const run = { text };
    if (rPr && rPr.inner) {
      const bEl = ooxmlGetChild(rPr.inner, "b");
      if (bEl && !/^(0|false)$/i.test(ooxmlGetAttr(bEl.openTag, "val"))) { run.bold = true; hasStyledRun = true; }
      const iEl = ooxmlGetChild(rPr.inner, "i");
      if (iEl && !/^(0|false)$/i.test(ooxmlGetAttr(iEl.openTag, "val"))) { run.italic = true; hasStyledRun = true; }
      const uEl = ooxmlGetChild(rPr.inner, "u");
      if (uEl && !/^(none|0|false)$/i.test(ooxmlGetAttr(uEl.openTag, "val"))) { run.underline = true; hasStyledRun = true; }
      const sEl = ooxmlGetChild(rPr.inner, "strike");
      if (sEl && !/^(0|false)$/i.test(ooxmlGetAttr(sEl.openTag, "val"))) { run.strike = true; hasStyledRun = true; }
      const szEl = ooxmlGetChild(rPr.inner, "sz");
      if (szEl) {
        const sz = parseFloat(ooxmlGetAttr(szEl.openTag, "val"));
        if (Number.isFinite(sz) && sz > 0) { run.fontSize = sz; hasStyledRun = true; }
      }
      const fEl = ooxmlGetChild(rPr.inner, "rFont") || ooxmlGetChild(rPr.inner, "name");
      if (fEl) {
        const fam = ooxmlGetAttr(fEl.openTag, "val");
        if (fam) { run.fontFamily = fam; hasStyledRun = true; }
      }
      const cEl = ooxmlGetChild(rPr.inner, "color");
      if (cEl) {
        const col = resolveExcelColorTag(cEl.openTag, themeColors);
        if (col) { run.color = col; hasStyledRun = true; }
      }
    }
    if (text !== "") runs.push(run);
  }
  return (hasStyledRun && runs.length > 0) ? runs : null;
}

function extractFastAttr(tagStr, attrName) {
  const needle = ` ${attrName}="`;
  const idx = tagStr.indexOf(needle);
  if (idx === -1) return "";
  const valStart = idx + needle.length;
  const valEnd = tagStr.indexOf('"', valStart);
  return valEnd === -1 ? "" : tagStr.slice(valStart, valEnd);
}

function extractSimpleTag(xml, tagName) {
  const open = `<${tagName}`;
  const close = `</${tagName}>`;
  let pos = 0;
  while (true) {
    const idx = xml.indexOf(open, pos);
    if (idx === -1) return null;
    const after = xml[idx + open.length];
    if (after !== ">" && after !== " " && after !== "/") { pos = idx + open.length; continue; }
    const gt = xml.indexOf(">", idx + open.length);
    if (gt === -1) return null;
    if (xml[gt - 1] === "/") return "";
    const end = xml.indexOf(close, gt + 1);
    if (end === -1) return null;
    return xml.slice(gt + 1, end);
  }
}

function parseCellCoordFast(refStr) {
  const clean = String(refStr || "").replace(/\$/g, "");
  let c = 0;
  let i = 0;
  while (i < clean.length) {
    const code = clean.charCodeAt(i);
    if (code >= 65 && code <= 90) { c = c * 26 + (code - 64); i++; }
    else if (code >= 97 && code <= 122) { c = c * 26 + (code - 96); i++; }
    else break;
  }
  if (i === 0 || i >= clean.length) return null;
  const r = parseInt(clean.slice(i), 10) - 1;
  if (!Number.isFinite(r) || r < 0) return null;
  return { r, c: c - 1 };
}

function parseMergeCellsXml(tailXml) {
  const merges = [];
  if (!tailXml) return merges;
  const re = /<mergeCell\s+[^>]*ref="([^"]+)"/gi;
  let m;
  while ((m = re.exec(tailXml)) !== null) {
    const parts = m[1].split(":");
    if (parts.length !== 2) continue;
    const a = parseCellCoordFast(parts[0]);
    const b = parseCellCoordFast(parts[1]);
    if (a && b) {
      merges.push({
        r1: Math.min(a.r, b.r),
        c1: Math.min(a.c, b.c),
        r2: Math.max(a.r, b.r),
        c2: Math.max(a.c, b.c)
      });
    }
  }
  return merges;
}

function parseSheetHeaderMeta(headXml, themeColors = DEFAULT_OFFICE_THEME_COLORS) {
  const colWidths = {};
  const colStyles = {};
  const hiddenCols = {};
  let defaultColWidthPx = 0;
  let defaultRowHeightPx = 0;
  let freeze = null;
  let hideGridLines = false;
  let tabColor = "";
  if (!headXml) return { colWidths, colStyles, hiddenCols, defaultColWidthPx, defaultRowHeightPx, freeze, hideGridLines, tabColor };

  const tcM = headXml.match(/<tabColor\s+([^>]+?)\/?>/i);
  if (tcM) {
    tabColor = resolveExcelColorTag(" " + tcM[1], themeColors) || "";
  }

  if (/<sheetView\b[^>]*showGridLines="(?:0|false)"/i.test(headXml)) {
    hideGridLines = true;
  }

  // <pane xSplit="1" ySplit="1" state="frozen"/>
  const paneM = headXml.match(/<pane\s+([^>]+?)\/?>/i);
  if (paneM) {
    const a = " " + paneM[1];
    const state = ooxmlGetAttr(a, "state").toLowerCase();
    const xSplit = parseInt(ooxmlGetAttr(a, "xSplit") || "0", 10) || 0;
    const ySplit = parseInt(ooxmlGetAttr(a, "ySplit") || "0", 10) || 0;
    if ((state === "frozen" || state === "frozensplit") && (xSplit > 0 || ySplit > 0)) {
      freeze = { row: ySplit, col: xSplit };
    }
  }

  // <sheetFormatPr defaultColWidth="11.5" defaultRowHeight="15"/>
  const fmtM = headXml.match(/<sheetFormatPr\s+([^>]+?)\/?>/i);
  if (fmtM) {
    const a = " " + fmtM[1];
    const dcw = parseFloat(ooxmlGetAttr(a, "defaultColWidth") || "0");
    if (Number.isFinite(dcw) && dcw > 0) {
      defaultColWidthPx = Math.max(40, Math.min(360, Math.round(dcw * 8.0 + 10)));
    }
    const drh = parseFloat(ooxmlGetAttr(a, "defaultRowHeight") || "0");
    if (Number.isFinite(drh) && drh > 0) {
      defaultRowHeightPx = Math.max(18, Math.min(180, Math.round(drh * 1.28)));
    }
  }

  // <cols><col min="1" max="3" width="18.5" customWidth="1" hidden="1" style="2"/></cols>
  const colsM = headXml.match(/<cols\b[^>]*>([\s\S]*?)<\/cols>/i);
  if (colsM) {
    const colRe = /<col\s+([^>]+?)\/?>/gi;
    let cm;
    while ((cm = colRe.exec(colsM[1])) !== null) {
      const a = " " + cm[1];
      const min = parseInt(ooxmlGetAttr(a, "min") || "0", 10);
      const max = parseInt(ooxmlGetAttr(a, "max") || "0", 10);
      const wRaw = ooxmlGetAttr(a, "width");
      const w = wRaw !== "" ? parseFloat(wRaw) : NaN;
      const st = parseInt(ooxmlGetAttr(a, "style") || "0", 10);
      const hiddenAttr = ooxmlGetAttr(a, "hidden").toLowerCase();
      const customWAttr = ooxmlGetAttr(a, "customWidth").toLowerCase();
      const isHidden = hiddenAttr === "1" || hiddenAttr === "true"
        || ((customWAttr === "1" || customWAttr === "true") && Number.isFinite(w) && w === 0);
      if (min >= 1 && max >= min) {
        const lim = Math.min(max, Math.min(min + 256, 512));
        if (isHidden) {
          for (let c = min - 1; c < lim; c++) hiddenCols[c] = true;
        }
        if (Number.isFinite(w) && w > 0) {
          const px = Math.max(36, Math.min(560, Math.round(w * 8.0 + 10)));
          for (let c = min - 1; c < lim; c++) colWidths[c] = px;
        }
        if (Number.isFinite(st) && st > 0) {
          for (let c = min - 1; c < lim; c++) colStyles[c] = st;
        }
      }
    }
  }
  return { colWidths, colStyles, hiddenCols, defaultColWidthPx, defaultRowHeightPx, freeze, hideGridLines, tabColor };
}

export function parseOoxmlChartXml(chartXml) {
  if (!chartXml) return null;
  let chartType = "bar";
  if (/<c:lineChart\b/i.test(chartXml)) chartType = "line";
  else if (/<c:pieChart\b|<c:doughnutChart\b/i.test(chartXml)) chartType = "pie";
  else if (/<c:areaChart\b/i.test(chartXml)) chartType = "line";

  let chartTitle = "";
  const titleM = chartXml.match(/<c:title\b[^>]*>([\s\S]*?)<\/c:title>/i);
  if (titleM) {
    const ts = titleM[1].match(/<a:t>([\s\S]*?)<\/a:t>/g) || [];
    chartTitle = ts.map(t => ooxmlUnescape(t.replace(/^<a:t>|<\/a:t>$/g, ""))).join("").trim();
  }

  const serMatches = chartXml.match(/<c:ser\b[^>]*>[\s\S]*?<\/c:ser>/gi) || [];
  let labels = [];
  let values = [];
  const series = [];

  for (const ser of serMatches) {
    let serName = "";
    const txM = ser.match(/<c:tx\b[^>]*>([\s\S]*?)<\/c:tx>/i);
    if (txM) {
      const vM = txM[1].match(/<c:v>([\s\S]*?)<\/c:v>/i);
      if (vM) serName = ooxmlUnescape(vM[1]).trim();
    }

    if (labels.length === 0) {
      const catM = ser.match(/<c:cat\b[^>]*>([\s\S]*?)<\/c:cat>/i);
      if (catM) {
        const pts = catM[1].match(/<c:pt\b[^>]*>[\s\S]*?<\/c:pt>/gi) || [];
        labels = pts.map(p => {
          const vm = p.match(/<c:v>([\s\S]*?)<\/c:v>/i);
          return vm ? ooxmlUnescape(vm[1]).trim() : "";
        });
      }
    }

    const valM = ser.match(/<c:val\b[^>]*>([\s\S]*?)<\/c:val>/i);
    if (valM) {
      const pts = valM[1].match(/<c:pt\b[^>]*>[\s\S]*?<\/c:pt>/gi) || [];
      const nums = pts.map(p => {
        const vm = p.match(/<c:v>([\s\S]*?)<\/c:v>/i);
        const n = vm ? parseFloat(vm[1]) : 0;
        return Number.isFinite(n) ? n : 0;
      });
      if (nums.length > 0) {
        series.push({ name: serName || `系列${series.length + 1}`, values: nums });
        if (values.length === 0) values = nums;
      }
    }
  }

  if (values.length === 0) return null;
  if (labels.length === 0) labels = values.map((_, i) => `项${i + 1}`);
  return { chartTitle: chartTitle || series[0]?.name || "数据图表", chartType, labels, values, series };
}

async function parseWorksheetDrawings(zip, sheetPath, tailXml) {
  const drawings = [];
  const drawRef = (tailXml || "").match(/<drawing\s+[^>]*r:id="([^"]+)"/i);
  if (!drawRef) return drawings;

  const sheetDir = sheetPath.slice(0, sheetPath.lastIndexOf("/"));
  const sheetFile = sheetPath.slice(sheetPath.lastIndexOf("/") + 1);
  const sheetRelsPath = `${sheetDir}/_rels/${sheetFile}.rels`;
  if (!zip.has(sheetRelsPath)) return drawings;

  const sheetRels = ooxmlParseRels(await zip.getTextAsync(sheetRelsPath), sheetDir);
  const drawRel = sheetRels.get(drawRef[1]);
  if (!drawRel || !zip.has(drawRel.fullPath)) return drawings;

  const drawXml = await zip.getTextAsync(drawRel.fullPath);
  const drawDir = drawRel.fullPath.slice(0, drawRel.fullPath.lastIndexOf("/"));
  const drawFile = drawRel.fullPath.slice(drawRel.fullPath.lastIndexOf("/") + 1);
  const drawRelsPath = `${drawDir}/_rels/${drawFile}.rels`;
  const drawRels = zip.has(drawRelsPath)
    ? ooxmlParseRels(await zip.getTextAsync(drawRelsPath), drawDir)
    : new Map();

  const wsDrOpen = drawXml.indexOf("<xdr:wsDr");
  const wsDrBodyStart = wsDrOpen !== -1 ? drawXml.indexOf(">", wsDrOpen) + 1 : 0;
  const anchors = ooxmlIterDirect(
    drawXml.slice(wsDrBodyStart),
    new Set(["xdr:twoCellAnchor", "xdr:oneCellAnchor"])
  );

  for (const anc of anchors) {
    const fromEl = ooxmlGetChild(anc.inner, "xdr:from");
    const toEl = ooxmlGetChild(anc.inner, "xdr:to");
    const fromCol = parseInt(fromEl?.inner.match(/<xdr:col>(\d+)<\/xdr:col>/i)?.[1] || "0", 10) || 0;
    const fromRow = parseInt(fromEl?.inner.match(/<xdr:row>(\d+)<\/xdr:row>/i)?.[1] || "0", 10) || 0;
    const toCol = parseInt(toEl?.inner.match(/<xdr:col>(\d+)<\/xdr:col>/i)?.[1] || String(fromCol + 5), 10);
    const toRow = parseInt(toEl?.inner.match(/<xdr:row>(\d+)<\/xdr:row>/i)?.[1] || String(fromRow + 12), 10);
    const extM = anc.inner.match(/<xdr:ext\s+[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i);
    const widthPx = extM ? Math.max(120, Math.min(720, Math.round(Number(extM[1]) / 9525))) : Math.max(180, (toCol - fromCol) * 100);
    const heightPx = extM ? Math.max(80, Math.min(480, Math.round(Number(extM[2]) / 9525))) : Math.max(140, (toRow - fromRow) * 28);

    const picEl = ooxmlGetChild(anc.inner, "xdr:pic");
    if (picEl) {
      const rId = picEl.inner.match(/r:embed="([^"]+)"/)?.[1];
      const rel = rId ? drawRels.get(rId) : null;
      if (rel && zip.has(rel.fullPath)) {
        const b = await zip.getBytesAsync(rel.fullPath);
        const url = ooxmlBytesToDataUrl(b, rel.fullPath.split(".").pop());
        if (url) {
          drawings.push({ kind: "image", fromCol, fromRow, toCol, toRow, widthPx, heightPx, imgUrl: url });
        }
      }
      continue;
    }

    const gfEl = ooxmlGetChild(anc.inner, "xdr:graphicFrame");
    if (gfEl) {
      const chartRId = gfEl.inner.match(/<c:chart\s+[^>]*r:id="([^"]+)"/i)?.[1];
      const rel = chartRId ? drawRels.get(chartRId) : null;
      if (rel && zip.has(rel.fullPath)) {
        const cXml = await zip.getTextAsync(rel.fullPath);
        const parsedChart = parseOoxmlChartXml(cXml);
        if (parsedChart) {
          drawings.push({ kind: "chart", fromCol, fromRow, toCol, toRow, widthPx, heightPx, ...parsedChart });
        }
      }
    }
  }

  return drawings;
}

async function streamWorksheetXml(readableStream, onRow, onMeta, onYield = null) {
  const reader = readableStream.getReader();
  const td = new TextDecoder("utf-8");
  let buf = "";
  let elemCount = 0;
  let capturedHead = false;
  let headXml = "";
  let tailXml = "";
  let inTail = false;

  try {
    while (true) {
      const { value, done } = await reader.read();
      if (value) buf += td.decode(value, { stream: true });
      if (done) buf += td.decode();

      if (!capturedHead) {
        const sdIdx = buf.indexOf("<sheetData");
        if (sdIdx !== -1) {
          headXml = buf.slice(0, sdIdx);
          capturedHead = true;
          onMeta("head", headXml);
          const sdEnd = buf.indexOf(">", sdIdx);
          if (sdEnd !== -1 && buf[sdEnd - 1] === "/") {
            // Self-closing <sheetData/>!
            inTail = true;
            tailXml = buf.slice(sdEnd + 1);
            buf = "";
          }
        } else if (done) {
          headXml = buf;
          capturedHead = true;
          onMeta("head", headXml);
        }
      }

      if (!inTail) {
        let searchFrom = 0;
        while (true) {
          const rowStart = buf.indexOf("<row", searchFrom);
          if (rowStart === -1) break;
          const afterR = buf[rowStart + 4];
          if (afterR && afterR !== " " && afterR !== ">" && afterR !== "/") {
            searchFrom = rowStart + 4;
            continue;
          }
          const gt = buf.indexOf(">", rowStart + 4);
          if (gt === -1) break; // need more stream chunks
          if (buf[gt - 1] === "/") {
            // Self-closing <row r="5" ht="28" hidden="1"/>
            onRow(buf.slice(rowStart, gt + 1));
            searchFrom = gt + 1;
          } else {
            const endIdx = buf.indexOf("</row>", gt + 1);
            if (endIdx === -1) break; // need more stream chunks
            onRow(buf.slice(rowStart, endIdx + 6));
            searchFrom = endIdx + 6;
          }
          elemCount++;
          if (elemCount % 25000 === 0) {
            if (onYield) onYield(elemCount);
            await new Promise(resolve => setTimeout(resolve, 0));
          }
        }
        if (searchFrom > 0) buf = buf.slice(searchFrom);

        const closeSd = buf.indexOf("</sheetData>");
        if (closeSd !== -1) {
          inTail = true;
          tailXml = buf.slice(closeSd + 12);
          buf = "";
        } else if (buf.length > 4 * 1024 * 1024) {
          const lastOpen = buf.lastIndexOf("<row");
          buf = lastOpen >= 0 ? buf.slice(lastOpen) : buf.slice(-262144);
        }
      } else {
        tailXml += buf;
        buf = "";
        if (tailXml.length > 2 * 1024 * 1024) tailXml = tailXml.slice(0, 2 * 1024 * 1024);
      }

      if (done) break;
    }
    if (tailXml) onMeta("tail", tailXml);
    else if (!inTail && buf) onMeta("tail", buf);
  } finally {
    reader.releaseLock();
  }
}

function parseWorkbookDefinedNames(wbXml) {
  const namedRanges = {};
  if (!wbXml) return namedRanges;
  const dnM = wbXml.match(/<definedNames\b[^>]*>([\s\S]*?)<\/definedNames>/i);
  if (!dnM) return namedRanges;
  for (const dn of ooxmlIterDirect(dnM[1], new Set(["definedName"]))) {
    const name = ooxmlGetAttr(dn.openTag, "name").trim();
    const hidden = ooxmlGetAttr(dn.openTag, "hidden").toLowerCase();
    if (!name || hidden === "1" || hidden === "true" || /^_xlnm\./i.test(name)) continue;
    const rawVal = ooxmlUnescape(dn.inner).trim();
    if (!rawVal || rawVal.startsWith("#")) continue;
    const cleanRef = rawVal.replace(/^=/, "").replace(/\$/g, "").replace(/^'([^']+)'!/, "$1!");
    namedRanges[name.toUpperCase()] = cleanRef;
  }
  return namedRanges;
}

function parseWorksheetConditionalFormatting(tailXml, dxfs) {
  const condRules = [];
  let dataBarsCol = null;
  let heatScaleCol = null;
  if (!tailXml || !tailXml.includes("<conditionalFormatting")) {
    return { condRules, dataBarsCol, heatScaleCol };
  }
  const cfBlocks = ooxmlIterDirect(tailXml, new Set(["conditionalFormatting"]));
  let ruleSeq = 1;
  for (const cf of cfBlocks) {
    const sqref = ooxmlGetAttr(cf.openTag, "sqref").trim();
    const firstRange = sqref.split(/\s+/)[0] || "";
    const firstCoord = parseCellCoordFast(firstRange.split(":")[0]);
    const colLetter = firstCoord ? xlColIdxToLetter(firstCoord.c) : "A";
    for (const rule of ooxmlIterDirect(cf.inner, new Set(["cfRule"]))) {
      const rType = ooxmlGetAttr(rule.openTag, "type");
      if (rType === "dataBar") {
        if (firstCoord && dataBarsCol === null) dataBarsCol = firstCoord.c;
        continue;
      }
      if (rType === "colorScale") {
        if (firstCoord && heatScaleCol === null) heatScaleCol = firstCoord.c;
        continue;
      }
      const dxfIdAttr = ooxmlGetAttr(rule.openTag, "dxfId");
      const dxf = dxfIdAttr !== "" ? (dxfs[parseInt(dxfIdAttr, 10)] || {}) : {};
      const bg = dxf.bg || "#FEE2E2";
      const color = dxf.color || "#991B1B";
      const fEls = ooxmlIterDirect(rule.inner, new Set(["formula"]));
      const f1 = fEls[0] ? ooxmlUnescape(fEls[0].inner).trim().replace(/^"|"$/g, "") : "";
      const f2 = fEls[1] ? ooxmlUnescape(fEls[1].inner).trim().replace(/^"|"$/g, "") : "";

      let op = "";
      if (rType === "cellIs") {
        const rawOp = ooxmlGetAttr(rule.openTag, "operator");
        const opMap = {
          greaterThan: "gt", greaterThanOrEqual: "gt",
          lessThan: "lt", lessThanOrEqual: "lt",
          equal: "eq", between: "between"
        };
        op = opMap[rawOp] || "";
      } else if (rType === "containsText") {
        op = "contains";
      } else if (rType === "aboveAverage") {
        const aboveAttr = ooxmlGetAttr(rule.openTag, "aboveAverage");
        if (aboveAttr !== "0" && aboveAttr.toLowerCase() !== "false") op = "aboveAvg";
      } else if (rType === "duplicateValues") {
        op = "duplicate";
      }
      if (op) {
        condRules.push({
          id: `cf_imp_${ruleSeq++}`,
          col: colLetter,
          op,
          val: ooxmlGetAttr(rule.openTag, "text") || f1,
          val2: f2,
          preset: "custom",
          bg,
          color
        });
      }
    }
  }
  return { condRules, dataBarsCol, heatScaleCol };
}

function parseWorksheetSparklines(tailXml) {
  const out = [];
  if (!tailXml || !tailXml.includes("sparklineGroup")) return out;
  const grpRe = /<(?:x14:)?sparklineGroup\b([^>]*)>([\s\S]*?)<\/(?:x14:)?sparklineGroup>/gi;
  let gm;
  while ((gm = grpRe.exec(tailXml)) !== null) {
    const attrs = " " + (gm[1] || "");
    const rawType = ooxmlGetAttr(attrs, "type").toLowerCase();
    const spType = rawType === "column" ? "bar" : (rawType === "stacked" ? "winloss" : "line");
    const spRe = /<(?:x14:)?sparkline\b[^>]*>([\s\S]*?)<\/(?:x14:)?sparkline>/gi;
    let sm;
    while ((sm = spRe.exec(gm[2])) !== null) {
      const fM = sm[1].match(/<(?:xm:)?f>([\s\S]*?)<\/(?:xm:)?f>/i);
      const sqM = sm[1].match(/<(?:xm:)?sqref>([\s\S]*?)<\/(?:xm:)?sqref>/i);
      if (fM && sqM) {
        const dataRange = ooxmlUnescape(fM[1]).trim().replace(/\$/g, "").replace(/^[^!]+!/, "");
        const sqref = ooxmlUnescape(sqM[1]).trim();
        const coord = parseCellCoordFast(sqref.split(/\s+/)[0]);
        if (coord && dataRange) {
          out.push({ r: coord.r, c: coord.c, dataRange, spType });
        }
      }
    }
  }
  return out;
}

export async function importXlsxRich(zip, options = {}) {
  const onProgress = typeof options.onProgress === "function" ? options.onProgress : null;
  const bigRowThreshold = options.bigRowThreshold ?? 20_000;

  const getEntryStream = async (name) => {
    if (typeof zip.getStreamAsync === "function") return await zip.getStreamAsync(name);
    return zip.getStream(name);
  };

  // 1. Parse Theme + Styles (small files, <200KB typically)
  const theme = parseOoxmlTheme(zip.has("xl/theme/theme1.xml") ? await zip.getTextAsync("xl/theme/theme1.xml") : "");
  const stylesXml = zip.has("xl/styles.xml") ? await zip.getTextAsync("xl/styles.xml") : "";
  const { cellXfs, dxfs, defaultFont } = parseXlsxStylesXml(stylesXml, theme.colors);
  const baseFontSize = (defaultFont && defaultFont.fontSize > 0) ? defaultFont.fontSize : 11;
  const baseFontFamily = (defaultFont && defaultFont.fontFamily) || "";

  // 2. Stream xl/sharedStrings.xml without giant contiguous string
  const sharedStrings = [];
  const sharedRichMap = new Map();
  if (zip.has("xl/sharedStrings.xml")) {
    const ssStream = await getEntryStream("xl/sharedStrings.xml");
    if (ssStream) {
      const reader = ssStream.getReader();
      const td = new TextDecoder("utf-8");
      let buf = "";
      try {
        while (true) {
          const { value, done } = await reader.read();
          if (value) buf += td.decode(value, { stream: true });
          if (done) buf += td.decode();
          let pos = 0;
          while (true) {
            const endIdx = buf.indexOf("</si>", pos);
            if (endIdx === -1) break;
            const seg = buf.slice(pos, endIdx + 5);
            const start = seg.lastIndexOf("<si");
            if (start !== -1) {
              const siChunk = seg.slice(start);
              const ssIdx = sharedStrings.length;
              sharedStrings.push(parseSharedStringItemFast(siChunk));
              if (sharedRichMap.size < 5000 && siChunk.includes("<rPr")) {
                const runs = parseSharedStringRichRuns(siChunk, theme.colors);
                if (runs) sharedRichMap.set(ssIdx, runs);
              }
            }
            pos = endIdx + 5;
          }
          if (pos > 0) buf = buf.slice(pos);
          if (done) break;
        }
      } finally {
        reader.releaseLock();
      }
    }
  }

  // 3. Workbook metadata + definedNames + sheet paths
  const wbXml = await zip.getTextAsync("xl/workbook.xml");
  const date1904 = /<workbookPr[^>]*date1904="(?:1|true)"/i.test(wbXml || "");
  const namedRanges = parseWorkbookDefinedNames(wbXml);
  const activeTabM = (wbXml || "").match(/<workbookView\b[^>]*activeTab="(\d+)"/i);
  const workbookActiveTab = activeTabM ? parseInt(activeTabM[1], 10) : -1;
  const relsXml = await zip.getTextAsync("xl/_rels/workbook.xml.rels");
  const relMap = ooxmlParseRels(relsXml, "xl");

  const sheetSpecs = [];
  if (wbXml) {
    const sheetRe = /<sheet\s+([^>]+?)\/?>/g;
    let sm;
    while ((sm = sheetRe.exec(wbXml)) !== null) {
      const attrs = " " + sm[1];
      const name = ooxmlGetAttr(attrs, "name") || `Sheet${sheetSpecs.length + 1}`;
      const rId = ooxmlGetAttr(attrs, "r:id");
      const stateAttr = ooxmlGetAttr(attrs, "state").toLowerCase();
      const isHiddenSheet = stateAttr === "hidden" || stateAttr === "veryhidden";
      const rel = rId ? relMap.get(rId) : null;
      const targetPath = rel && zip.has(rel.fullPath) ? rel.fullPath : "";
      sheetSpecs.push({ name, path: targetPath, isHiddenSheet, isActiveTab: sheetSpecs.length === workbookActiveTab });
    }
  }

  const fallbackFiles = zip.names()
    .filter(n => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n))
    .sort((a, b) => parseInt(a.match(/sheet(\d+)/i)?.[1] || "0", 10) - parseInt(b.match(/sheet(\d+)/i)?.[1] || "0", 10));
  if (sheetSpecs.length === 0) {
    fallbackFiles.forEach((p, idx) => sheetSpecs.push({ name: `Sheet${idx + 1}`, path: p, isHiddenSheet: false, isActiveTab: idx === 0 }));
  } else {
    sheetSpecs.forEach((sp, idx) => { if (!sp.path && fallbackFiles[idx]) sp.path = fallbackFiles[idx]; });
  }

  const sheets = [];
  for (let sIdx = 0; sIdx < sheetSpecs.length; sIdx++) {
    const spec = sheetSpecs[sIdx];
    if (!spec.path || !zip.has(spec.path)) continue;
    const sheetStream = await getEntryStream(spec.path);
    if (!sheetStream) continue;

    let isBig = false;
    let cells = {};
    let cellStyleIds = {};
    let cellCount = 0;
    let bigRows = null;
    let bigStyles = null;
    let maxRow = -1;
    let maxCol = 0;
    let lastRowIdx = -1;
    let parsedRowCounter = 0;
    const rowHeights = {};
    const hiddenRows = {};
    const sharedFormulas = new Map(); // si -> { r, c, expr }
    let rowHeightCount = 0;
    let hiddenRowCount = 0;
    let headMeta = { colWidths: {}, colStyles: {}, hiddenCols: {}, defaultColWidthPx: 0, defaultRowHeightPx: 0, freeze: null, hideGridLines: false, tabColor: "" };
    let tailXmlCaptured = "";

    const encodeBigCell = (val) => String(val ?? "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n/g, "\x1e");
    const encodeStyleRowCompact = (arr) => {
      if (!arr || arr.length === 0) return "";
      let lastNonZero = -1;
      for (let i = arr.length - 1; i >= 0; i--) {
        if (arr[i] > 0) { lastNonZero = i; break; }
      }
      if (lastNonZero < 0) return "";
      const out = new Array(lastNonZero + 1);
      for (let i = 0; i <= lastNonZero; i++) out[i] = arr[i] > 0 ? String(arr[i]) : "";
      return out.join(",");
    };

    const promoteToBig = () => {
      if (isBig) return;
      isBig = true;
      bigRows = [];
      bigStyles = [];
      const rowBuckets = new Map();
      const styleBuckets = new Map();
      for (const [k, cell] of Object.entries(cells)) {
        const comma = k.indexOf(",");
        const r = Number(k.slice(0, comma));
        const c = Number(k.slice(comma + 1));
        const displayRaw = (cell.raw && cell.raw.startsWith("=") && cell.cachedValue !== undefined)
          ? String(cell.cachedValue)
          : cell.raw;
        if (displayRaw !== "" && displayRaw != null) {
          let arr = rowBuckets.get(r);
          if (!arr) { arr = []; rowBuckets.set(r, arr); }
          arr[c] = encodeBigCell(displayRaw);
        }
        const sid = cellStyleIds[k] || 0;
        if (sid > 0) {
          let sArr = styleBuckets.get(r);
          if (!sArr) { sArr = []; styleBuckets.set(r, sArr); }
          sArr[c] = sid;
        }
      }
      const maxBucketRow = Math.max(
        rowBuckets.size ? Math.max(...rowBuckets.keys()) : -1,
        styleBuckets.size ? Math.max(...styleBuckets.keys()) : -1
      );
      for (let r = 0; r <= maxBucketRow; r++) {
        const arr = rowBuckets.get(r);
        if (arr) {
          for (let i = 0; i < arr.length; i++) if (arr[i] === undefined) arr[i] = "";
          bigRows.push(arr.join("\x1f"));
        } else {
          bigRows.push("");
        }
        bigStyles.push(encodeStyleRowCompact(styleBuckets.get(r)));
      }
      cells = {};
      cellStyleIds = {};
    };

    await streamWorksheetXml(
      sheetStream,
      (seg) => {
        const rowOpenIdx = seg.lastIndexOf("<row");
        if (rowOpenIdx === -1) return;
        const rowXml = seg.slice(rowOpenIdx);
        const rowTagEnd = rowXml.indexOf(">");
        if (rowTagEnd === -1) return;
        const rowSelfClose = rowXml[rowTagEnd - 1] === "/";
        const rowHeader = rowXml.slice(0, rowTagEnd + 1);
        const rAttr = extractFastAttr(rowHeader, "r");
        const rowIdx = rAttr ? (parseInt(rAttr, 10) - 1) : (lastRowIdx + 1);
        if (!Number.isFinite(rowIdx) || rowIdx < 0) return;
        lastRowIdx = rowIdx;
        if (rowIdx > maxRow) maxRow = rowIdx;

        const rowStyleAttr = extractFastAttr(rowHeader, "s");
        const rowStyleId = rowStyleAttr ? (parseInt(rowStyleAttr, 10) || 0) : 0;

        const rHiddenAttr = extractFastAttr(rowHeader, "hidden").toLowerCase();
        if ((rHiddenAttr === "1" || rHiddenAttr === "true") && hiddenRowCount < 50_000) {
          hiddenRows[rowIdx] = true;
          hiddenRowCount++;
        }

        if (!isBig || rowHeightCount < 5000) {
          const htAttr = extractFastAttr(rowHeader, "ht");
          if (htAttr) {
            const htPt = parseFloat(htAttr);
            if (Number.isFinite(htPt) && htPt > 0) {
              rowHeights[rowIdx] = Math.max(18, Math.min(360, Math.round(htPt * 1.28)));
              rowHeightCount++;
            }
          }
        }

        if (rowSelfClose) {
          parsedRowCounter++;
          return;
        }

        if (!isBig && (rowIdx >= bigRowThreshold || cellCount >= 100_000)) {
          promoteToBig();
        }

        let rowArr = isBig ? [] : null;
        let rowStyleArr = isBig ? [] : null;
        let pos = rowTagEnd + 1;
        let lastCol = -1;

        while (true) {
          const cStart = rowXml.indexOf("<c", pos);
          if (cStart === -1) break;
          const afterC = rowXml[cStart + 2];
          if (afterC !== " " && afterC !== ">" && afterC !== "/") { pos = cStart + 2; continue; }
          const cTagEnd = rowXml.indexOf(">", cStart + 2);
          if (cTagEnd === -1) break;
          const selfClose = rowXml[cTagEnd - 1] === "/";
          const cOpen = rowXml.slice(cStart, cTagEnd + 1);

          const refStr = extractFastAttr(cOpen, "r");
          const coord = refStr ? parseCellCoordFast(refStr) : null;
          const colIdx = coord ? coord.c : (lastCol + 1);
          const actualRow = coord ? coord.r : rowIdx;
          lastCol = colIdx;
          if (colIdx > maxCol) maxCol = colIdx;

          const sAttr = extractFastAttr(cOpen, "s");
          const styleId = sAttr !== "" ? (parseInt(sAttr, 10) || 0) : (rowStyleId || headMeta.colStyles[colIdx] || 0);
          const xf = styleId > 0 ? (cellXfs[styleId] || null) : null;

          if (selfClose) {
            pos = cTagEnd + 1;
            if (xf && (xf.bg || xf.border)) {
              if (isBig) {
                rowStyleArr[colIdx] = styleId;
              } else {
                const styledCell = { raw: "" };
                if (xf.bg) styledCell.bg = xf.bg;
                if (xf.border) { styledCell.border = true; styledCell.borders = xf.borders; }
                const ck = `${actualRow},${colIdx}`;
                cells[ck] = styledCell;
                cellStyleIds[ck] = styleId;
                cellCount++;
              }
            }
            continue;
          }

          const cClose = rowXml.indexOf("</c>", cTagEnd + 1);
          if (cClose === -1) break;
          const cInner = rowXml.slice(cTagEnd + 1, cClose);
          pos = cClose + 4;

          const type = extractFastAttr(cOpen, "t");
          const fNode = !isBig ? extractFormulaTagFast(cInner) : null;
          const vTxt = extractSimpleTag(cInner, "v");

          let raw = "";
          let cachedValue = undefined;
          let richRuns = null;
          if (fNode !== null) {
            const fType = extractFastAttr(fNode.openTag, "t");
            const fSi = extractFastAttr(fNode.openTag, "si");
            let fExpr = stripExcelFnNamespaces(ooxmlUnescape(fNode.text).trim());
            if (fType === "shared" && fSi !== "") {
              if (fExpr !== "") {
                sharedFormulas.set(fSi, { r: actualRow, c: colIdx, expr: fExpr });
              } else if (sharedFormulas.has(fSi)) {
                const master = sharedFormulas.get(fSi);
                fExpr = shiftSharedFormulaExpr(master.expr, actualRow - master.r, colIdx - master.c);
              }
            }
            if (fExpr !== "") {
              raw = "=" + fExpr;
            }
            if (vTxt !== null && vTxt !== "") {
              const decodedV = ooxmlUnescape(vTxt);
              if (type === "str" || type === "e") cachedValue = decodedV;
              else if (type === "b") cachedValue = decodedV === "1" ? "TRUE" : "FALSE";
              else {
                const n = Number(decodedV);
                cachedValue = Number.isFinite(n) ? n : decodedV;
              }
              if (raw === "") raw = String(cachedValue);
            }
          } else if (type === "s" && vTxt !== null) {
            const ssIdx = parseInt(vTxt, 10);
            raw = sharedStrings[ssIdx] ?? "";
            if (!isBig && sharedRichMap.has(ssIdx)) richRuns = sharedRichMap.get(ssIdx);
          } else if (type === "inlineStr") {
            raw = parseSharedStringItemFast(cInner);
            if (!isBig && cInner.includes("<rPr")) richRuns = parseSharedStringRichRuns(cInner, theme.colors);
          } else if (type === "b" && vTxt !== null) {
            raw = vTxt === "1" ? "TRUE" : "FALSE";
          } else if (vTxt !== null) {
            raw = ooxmlUnescape(vTxt);
          }

          if (raw === "" && !(xf && (xf.bg || xf.border))) continue;

          if (isBig) {
            if (raw !== "") rowArr[colIdx] = encodeBigCell(raw);
            if (styleId > 0) rowStyleArr[colIdx] = styleId;
          } else {
            const cellObj = { raw };
            if (cachedValue !== undefined) cellObj.cachedValue = cachedValue;
            if (xf) {
              if (xf.bold) cellObj.bold = true;
              if (xf.italic) cellObj.italic = true;
              if (xf.underline) cellObj.underline = true;
              if (xf.underlineStyle) cellObj.underlineStyle = xf.underlineStyle;
              if (xf.strike) cellObj.strike = true;
              if (xf.fontSize && Math.abs(xf.fontSize - baseFontSize) > 0.4) cellObj.fontSize = xf.fontSize;
              if (xf.fontFamily) cellObj.fontFamily = xf.fontFamily;
              if (xf.color) cellObj.color = xf.color;
              if (xf.bg) cellObj.bg = xf.bg;
              if (xf.align) cellObj.align = xf.align;
              if (xf.vAlign) cellObj.vAlign = xf.vAlign;
              if (xf.wrap) cellObj.wrap = true;
              if (xf.shrinkToFit) cellObj.shrinkToFit = true;
              if (xf.indent > 0) cellObj.indent = xf.indent;
              if (xf.textRotation) cellObj.textRotation = xf.textRotation;
              if (xf.border) { cellObj.border = true; cellObj.borders = xf.borders; }
              if (xf.numFmtId > 0) {
                cellObj.numFmtId = xf.numFmtId;
                if (xf.numFmtCode) cellObj.numFmtCode = xf.numFmtCode;
                if (date1904) cellObj.date1904 = true;
              }
            }
            if (richRuns && richRuns.length > 0) {
              cellObj.richRuns = richRuns;
              const nonWs = richRuns.filter(r => r.text && r.text.trim() !== "");
              if (nonWs.length > 0 && nonWs.every(r => r.bold)) cellObj.bold = true;
              if (nonWs.length > 0 && nonWs.every(r => r.italic)) cellObj.italic = true;
            }
            const ck = `${actualRow},${colIdx}`;
            cells[ck] = cellObj;
            if (styleId > 0) cellStyleIds[ck] = styleId;
            cellCount++;
          }
        }

        if (isBig) {
          while (bigRows.length < rowIdx) {
            bigRows.push("");
            bigStyles.push("");
          }
          for (let i = 0; i < rowArr.length; i++) if (rowArr[i] === undefined) rowArr[i] = "";
          bigRows[rowIdx] = rowArr.join("\x1f");
          bigStyles[rowIdx] = encodeStyleRowCompact(rowStyleArr);
        }
        parsedRowCounter++;
      },
      (phase, chunk) => {
        if (phase === "head") headMeta = parseSheetHeaderMeta(chunk, theme.colors);
        else if (phase === "tail") tailXmlCaptured = chunk;
      },
      () => {
        if (onProgress) onProgress({ sheetName: spec.name, rowsParsed: parsedRowCounter, isBig });
      }
    );

    const merges = parseMergeCellsXml(tailXmlCaptured);
    const drawings = !isBig ? await parseWorksheetDrawings(zip, spec.path, tailXmlCaptured) : [];
    const isProtected = /<sheetProtection\b(?![^>]*sheet="(?:0|false)")/i.test(tailXmlCaptured || "");
    const cfParsed = !isBig ? parseWorksheetConditionalFormatting(tailXmlCaptured, dxfs) : { condRules: [], dataBarsCol: null, heatScaleCol: null };

    if (!isBig) {
      for (const sp of parseWorksheetSparklines(tailXmlCaptured)) {
        const ck = `${sp.r},${sp.c}`;
        if (!cells[ck]) cells[ck] = { raw: `=SPARKLINE(${sp.dataRange}, "${sp.spType}")` };
        else if (!cells[ck].raw) cells[ck].raw = `=SPARKLINE(${sp.dataRange}, "${sp.spType}")`;
      }
    }

    // Parse <autoFilter ref="A1:E20"/>
    let autoFilter = null;
    const afM = (tailXmlCaptured || "").match(/<autoFilter\s+[^>]*ref="([^"]+)"/i);
    if (afM) {
      const afParts = afM[1].split(":");
      const a1 = parseCellCoordFast(afParts[0]);
      const a2 = parseCellCoordFast(afParts[1] || afParts[0]);
      if (a1 && a2) {
        autoFilter = {
          r1: Math.min(a1.r, a2.r),
          c1: Math.min(a1.c, a2.c),
          r2: Math.max(a1.r, a2.r),
          c2: Math.max(a1.c, a2.c),
          ref: afM[1]
        };
      }
    }

    // Parse <dataValidations> (list dropdowns, numeric constraints)
    const validations = [];
    const dvsM = (tailXmlCaptured || "").match(/<dataValidations\b[^>]*>([\s\S]*?)<\/dataValidations>/i);
    if (dvsM) {
      for (const dv of ooxmlIterDirect(dvsM[1], new Set(["dataValidation"]))) {
        const type = ooxmlGetAttr(dv.openTag, "type") || "any";
        const sqref = ooxmlGetAttr(dv.openTag, "sqref");
        const operator = ooxmlGetAttr(dv.openTag, "operator") || "";
        const allowBlank = ooxmlGetAttr(dv.openTag, "allowBlank") !== "0";
        const f1El = ooxmlGetChild(dv.inner, "formula1");
        const f2El = ooxmlGetChild(dv.inner, "formula2");
        const formula1 = f1El ? ooxmlUnescape(f1El.inner).trim() : "";
        const formula2 = f2El ? ooxmlUnescape(f2El.inner).trim() : "";
        let options = [];
        if (type === "list" && formula1) {
          if (formula1.startsWith('"') && formula1.endsWith('"')) {
            options = formula1.slice(1, -1).split(/[,，]/).map(s => s.trim()).filter(Boolean);
          }
        }
        if (sqref) validations.push({ sqref, type, operator, allowBlank, formula1, formula2, options });
      }
    }

    // Parse worksheet rels for <hyperlinks> and xl/commentsN.xml
    if (!isBig) {
      const sheetDir = spec.path.slice(0, spec.path.lastIndexOf("/"));
      const sheetFile = spec.path.slice(spec.path.lastIndexOf("/") + 1);
      const sheetRelsPath = `${sheetDir}/_rels/${sheetFile}.rels`;
      const sheetRels = zip.has(sheetRelsPath)
        ? ooxmlParseRels(await zip.getTextAsync(sheetRelsPath), sheetDir)
        : new Map();

      // Hyperlinks (external http/mailto AND internal location="Sheet2!A1")
      const hlM = (tailXmlCaptured || "").match(/<hyperlinks\b[^>]*>([\s\S]*?)<\/hyperlinks>/i);
      if (hlM) {
        const hlRe = /<hyperlink\s+([^>]+?)\/?>/gi;
        let hm;
        while ((hm = hlRe.exec(hlM[1])) !== null) {
          const a = " " + hm[1];
          const ref = ooxmlGetAttr(a, "ref");
          const rId = ooxmlGetAttr(a, "r:id");
          const loc = ooxmlGetAttr(a, "location");
          const rel = rId ? sheetRels.get(rId) : null;
          const url = rel?.target || "";
          const coord = ref ? parseCellCoordFast(ref.split(":")[0]) : null;
          if (!coord) continue;
          const ck = `${coord.r},${coord.c}`;
          if (url && /^(?:https?:\/\/|mailto:)/i.test(url)) {
            if (!cells[ck]) cells[ck] = { raw: url };
            cells[ck].hyperlink = url;
          } else if (loc) {
            if (!cells[ck]) cells[ck] = { raw: ooxmlGetAttr(a, "display") || loc };
            cells[ck].hyperlink = `#${loc}`;
          }
        }
      }

      // Cell comments (xl/commentsN.xml)
      for (const rel of sheetRels.values()) {
        if (!rel.external && /\/comments$/i.test(rel.type || "") && zip.has(rel.fullPath)) {
          const cmXml = await zip.getTextAsync(rel.fullPath);
          const listM = (cmXml || "").match(/<commentList\b[^>]*>([\s\S]*?)<\/commentList>/i);
          if (listM) {
            for (const cm of ooxmlIterDirect(listM[1], new Set(["comment"]))) {
              const ref = ooxmlGetAttr(cm.openTag, "ref");
              const coord = ref ? parseCellCoordFast(ref) : null;
              if (!coord) continue;
              const txt = parseSharedStringItemFast(cm.inner).trim();
              if (!txt) continue;
              const ck = `${coord.r},${coord.c}`;
              if (!cells[ck]) cells[ck] = { raw: "" };
              cells[ck].comment = txt;
            }
          }
        }
      }
    }

    // Aggregate outer box borders & fallback background fill onto merged anchor cells
    if (!isBig && merges.length > 0) {
      for (const m of merges) {
        const anchorKey = `${m.r1},${m.c1}`;
        let anchor = cells[anchorKey];
        let mergedBorders = anchor?.borders ? { ...anchor.borders } : {};
        let foundBg = anchor?.bg || "";
        const pickSide = (side, r, c) => {
          if (mergedBorders[side]) return;
          const b = cells[`${r},${c}`]?.borders?.[side];
          if (b) mergedBorders[side] = b;
        };
        for (let c = m.c1; c <= m.c2; c++) {
          pickSide("top", m.r1, c);
          pickSide("bottom", m.r2, c);
        }
        for (let r = m.r1; r <= m.r2; r++) {
          pickSide("left", r, m.c1);
          pickSide("right", r, m.c2);
        }
        if (!foundBg) {
          outerBg: for (let r = m.r1; r <= m.r2; r++) {
            for (let c = m.c1; c <= m.c2; c++) {
              const bg = cells[`${r},${c}`]?.bg;
              if (bg) { foundBg = bg; break outerBg; }
            }
          }
        }
        const hasBorders = Object.keys(mergedBorders).length > 0;
        if (hasBorders || foundBg) {
          if (!anchor) {
            anchor = { raw: "" };
            cells[anchorKey] = anchor;
          }
          if (foundBg && !anchor.bg) anchor.bg = foundBg;
          if (hasBorders) {
            anchor.border = true;
            anchor.borders = mergedBorders;
          }
        }
      }
    }

    if (isBig) {
      sheets.push({
        name: spec.name,
        tabColor: headMeta.tabColor || "",
        protected: isProtected,
        merges,
        autoFilter,
        validations,
        colWidths: headMeta.colWidths,
        hiddenCols: headMeta.hiddenCols,
        hiddenRows,
        defaultColWidthPx: headMeta.defaultColWidthPx,
        defaultRowHeightPx: headMeta.defaultRowHeightPx,
        defaultFontSize: baseFontSize,
        defaultFontFamily: baseFontFamily,
        rowHeights,
        freeze: headMeta.freeze,
        hideGridLines: !!headMeta.hideGridLines,
        isHiddenSheet: !!spec.isHiddenSheet,
        isActiveTab: !!spec.isActiveTab,
        isImported: true,
        cellXfs,
        date1904,
        cells: {},
        isBig: true,
        bigRows,
        bigStyles,
        totalRows: Math.max(bigRows.length, maxRow + 1),
        totalCols: Math.max(1, maxCol + 1),
        edits: {}
      });
    } else {
      sheets.push({
        name: spec.name,
        tabColor: headMeta.tabColor || "",
        protected: isProtected,
        condRules: cfParsed.condRules,
        dataBarsCol: cfParsed.dataBarsCol,
        heatScaleCol: cfParsed.heatScaleCol,
        merges,
        autoFilter,
        validations,
        colWidths: headMeta.colWidths,
        hiddenCols: headMeta.hiddenCols,
        hiddenRows,
        defaultColWidthPx: headMeta.defaultColWidthPx,
        defaultRowHeightPx: headMeta.defaultRowHeightPx,
        defaultFontSize: baseFontSize,
        defaultFontFamily: baseFontFamily,
        rowHeights,
        freeze: headMeta.freeze,
        hideGridLines: !!headMeta.hideGridLines,
        isHiddenSheet: !!spec.isHiddenSheet,
        isActiveTab: !!spec.isActiveTab,
        isImported: true,
        drawings,
        date1904,
        cells
      });
    }
  }
  sheets.namedRanges = namedRanges;
  return sheets;
}

/* ---------- Styled .xlsx Exporter (Strict ECMA-376 for MS Excel, WPS, LibreOffice & Numbers) ---------- */
function sanitizeExcelSheetName(rawName, usedLowerSet, fallbackIdx) {
  let s = String(rawName || `Sheet${fallbackIdx}`)
    .replace(/[\x00-\x1F:\\/?*\[\]]/g, "_")
    .replace(/^'+|'+$/g, "")
    .trim();
  if (!s) s = `Sheet${fallbackIdx}`;
  if (s.length > 31) s = s.slice(0, 31).replace(/'+$/, "");
  let candidate = s;
  let suffix = 2;
  while (usedLowerSet.has(candidate.toLowerCase())) {
    const tag = ` (${suffix++})`;
    candidate = s.slice(0, Math.max(1, 31 - tag.length)) + tag;
  }
  usedLowerSet.add(candidate.toLowerCase());
  return candidate;
}

function cssBorderToOoxmlSide(cssVal, sideName) {
  if (!cssVal) return `<${sideName}/>`;
  const str = String(cssVal).trim();
  const pxM = str.match(/([\d.]+)px/i);
  const px = pxM ? Number(pxM[1]) : 1;
  let style = "thin";
  if (/double/i.test(str)) style = "double";
  else if (/dotted/i.test(str)) style = "dotted";
  else if (/dashed/i.test(str)) style = "dashed";
  else if (px >= 2.8) style = "thick";
  else if (px >= 1.8) style = "medium";
  const hexM = str.match(/#([0-9A-Fa-f]{6})/);
  const rgb = hexM ? `FF${hexM[1].toUpperCase()}` : "FFCBD5E1";
  return `<${sideName} style="${style}"><color rgb="${rgb}"/></${sideName}>`;
}

function normalizeNonOverlappingMerges(merges) {
  if (!Array.isArray(merges) || merges.length === 0) return [];
  const occupied = new Set();
  const out = [];
  for (const m of merges) {
    if (!m) continue;
    const r1 = Math.max(0, Math.min(Number(m.r1) || 0, Number(m.r2) || 0));
    const r2 = Math.max(0, Math.max(Number(m.r1) || 0, Number(m.r2) || 0));
    const c1 = Math.max(0, Math.min(Number(m.c1) || 0, Number(m.c2) || 0));
    const c2 = Math.max(0, Math.max(Number(m.c1) || 0, Number(m.c2) || 0));
    if (r1 === r2 && c1 === c2) continue;
    let overlaps = false;
    for (let r = r1; r <= r2 && !overlaps; r++) {
      for (let c = c1; c <= c2; c++) {
        if (occupied.has(`${r},${c}`)) { overlaps = true; break; }
      }
    }
    if (overlaps) continue;
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) occupied.add(`${r},${c}`);
    }
    out.push({ r1, c1, r2, c2 });
  }
  return out;
}

function buildExcelRichRunsXml(richRuns) {
  return richRuns.map((r) => {
    let rPr = "";
    if (r.bold) rPr += "<b/>";
    if (r.italic) rPr += "<i/>";
    if (r.underline) rPr += r.underlineStyle === "double" ? `<u val="double"/>` : "<u/>";
    if (r.strike) rPr += "<strike/>";
    if (r.fontSize && Number(r.fontSize) > 0) rPr += `<sz val="${Number(r.fontSize)}"/>`;
    if (r.color && /^#[0-9A-Fa-f]{6}$/.test(r.color)) rPr += `<color rgb="FF${r.color.slice(1).toUpperCase()}"/>`;
    if (r.fontFamily) {
      const fp = resolveOfficeFontPair(r.fontFamily, "Calibri", "DengXian");
      rPr += `<rFont val="${ooxmlEscape(fp.primary)}"/>`;
    }
    const rPrXml = rPr ? `<rPr>${rPr}</rPr>` : "";
    return `<r>${rPrXml}<t xml:space="preserve">${ooxmlEscape(r.text || "")}</t></r>`;
  }).join("");
}

const EXCEL_DYNAMIC_ARRAY_FN_RE = /(?<![A-Za-z0-9_.])(UNIQUE|SORT|SORTBY|FILTER|TEXTSPLIT|SEQUENCE|VSTACK|HSTACK|TOCOL|TOROW|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSECOLS|CHOOSEROWS)\s*\(/i;

function isDynamicArrayFormulaExpr(formulaExpr) {
  if (!formulaExpr) return false;
  const parts = String(formulaExpr).split('"');
  for (let i = 0; i < parts.length; i += 2) {
    if (EXCEL_DYNAMIC_ARRAY_FN_RE.test(parts[i])) return true;
  }
  return false;
}

function addExcelFnNamespacesForExport(formulaExpr) {
  if (!formulaExpr) return formulaExpr;
  const parts = String(formulaExpr).split('"');
  const xlwsRe = /(?<!_xlfn\._xlws\.|_xlws\.)\b(SORT|FILTER)\s*(?=\()/gi;
  const xlfnRe = /(?<!_xlfn\.)\b(XLOOKUP|XMATCH|IFS|SWITCH|TEXTJOIN|TEXTSPLIT|TEXTBEFORE|TEXTAFTER|UNIQUE|SORTBY|SEQUENCE|MAXIFS|MINIFS|CONCAT|XOR|IFNA|LET|LAMBDA|VSTACK|HSTACK|TOCOL|TOROW|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|REGEXEXTRACT|REGEXMATCH|REGEXTEST|REGEXREPLACE|PERCENTILE\.INC|PERCENTILE\.EXC|QUARTILE\.INC|QUARTILE\.EXC|RANK\.EQ|RANK\.AVG|STDEV\.S|STDEV\.P|VAR\.S|VAR\.P|NETWORKDAYS\.INTL|WORKDAY\.INTL|CEILING\.MATH|FLOOR\.MATH|ISOWEEKNUM|NUMBERVALUE|DAYS|FORMULATEXT|ISFORMULA|UNICHAR|UNICODE|BITAND|BITOR|BITXOR)\s*(?=\()/gi;
  for (let i = 0; i < parts.length; i += 2) {
    parts[i] = parts[i]
      .replace(xlwsRe, (_, fn) => `_xlfn._xlws.${fn.toUpperCase()}`)
      .replace(xlfnRe, (_, fn) => `_xlfn.${fn.toUpperCase()}`);
  }
  return parts.join('"');
}

function xlsxDataUrlToBytes(dataUrl) {
  const m = String(dataUrl || "").match(/^data:image\/(png|jpeg|jpg|gif|webp|bmp);base64,(.+)$/i);
  if (!m) return null;
  const ext = m[1].toLowerCase() === "jpeg" ? "jpg" : m[1].toLowerCase();
  const b64 = m[2].replace(/\s+/g, "");
  let bytes;
  if (typeof atob === "function") {
    const bin = atob(b64);
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  } else {
    bytes = new Uint8Array(Buffer.from(b64, "base64"));
  }
  return { ext, bytes };
}

function buildExcelChartXml(chartItem) {
  const cType = chartItem.chartType === "line" ? "lineChart" : (chartItem.chartType === "pie" ? "pieChart" : "barChart");
  const isPie = cType === "pieChart";
  const isLine = cType === "lineChart";
  const resolvedTitle = String(chartItem.chartTitle || chartItem.title || "").trim();
  const labels = Array.isArray(chartItem.labels) && chartItem.labels.length > 0 ? chartItem.labels : ["项1"];
  const rawSeries = Array.isArray(chartItem.series) && chartItem.series.length > 0
    ? chartItem.series
    : [{ name: resolvedTitle || "系列1", values: Array.isArray(chartItem.values) ? chartItem.values : [0] }];
  const palette = ["2563EB", "0F766E", "D97706", "DC2626", "7C3AED", "059669", "0EA5E9", "EC4899"];

  const catPts = labels.map((lb, i) => `<c:pt idx="${i}"><c:v>${ooxmlEscape(String(lb ?? ""))}</c:v></c:pt>`).join("");
  const serXml = rawSeries.map((ser, sIdx) => {
    const vals = Array.isArray(ser.values) ? ser.values : [];
    const n = Math.max(1, vals.length);
    const valPts = vals.map((v, i) => `<c:pt idx="${i}"><c:v>${Number.isFinite(Number(v)) ? Number(v) : 0}</c:v></c:pt>`).join("");
    const rawHex = String(ser.color || "").replace(/^#/, "").toUpperCase();
    const serHex = /^[0-9A-F]{6}$/.test(rawHex) ? rawHex : palette[sIdx % palette.length];
    let spPrXml = "";
    if (isPie) {
      spPrXml = Array.from({ length: n }, (_, i) =>
        `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${palette[i % palette.length]}"/></a:solidFill></c:spPr></c:dPt>`
      ).join("");
    } else if (isLine) {
      spPrXml = `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${serHex}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>`;
    } else {
      spPrXml = `<c:spPr><a:solidFill><a:srgbClr val="${serHex}"/></a:solidFill></c:spPr>`;
    }
    return `<c:ser><c:idx val="${sIdx}"/><c:order val="${sIdx}"/><c:tx><c:v>${ooxmlEscape(ser.name || `系列${sIdx + 1}`)}</c:v></c:tx>${spPrXml}<c:cat><c:strLit><c:ptCount val="${labels.length}"/>${catPts}</c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${valPts}</c:numLit></c:val></c:ser>`;
  }).join("");

  const chartHeadXml = cType === "barChart"
    ? `<c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>`
    : (isLine ? `<c:grouping val="standard"/><c:varyColors val="0"/>` : `<c:varyColors val="1"/>`);
  const axesRefXml = isPie ? "" : `<c:axId val="1001"/><c:axId val="1002"/>`;
  const axesDefsXml = isPie
    ? ""
    : `<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/><c:crossAx val="1002"/><c:crosses val="autoZero"/></c:catAx><c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="autoZero"/></c:valAx>`;

  const titleStr = resolvedTitle
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1300" b="1"/><a:t>${ooxmlEscape(resolvedTitle)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : `<c:autoTitleDeleted val="1"/>`;

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:lang val="zh-CN"/>
  <c:roundedCorners val="0"/>
  <c:chart>
    ${titleStr}
    <c:plotArea>
      <c:layout/>
      <c:${cType}>${chartHeadXml}${serXml}${axesRefXml}</c:${cType}>
      ${axesDefsXml}
    </c:plotArea>
    <c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="1"/>
  </c:chart>
</c:chartSpace>`;
}

export function buildStyledXlsxFiles(sheets, colIndexToLetterFn, opts = {}) {
  const safeSheets = Array.isArray(sheets) && sheets.length > 0 ? sheets : [{ name: "Sheet1", cells: {} }];
  const namedRanges = opts?.namedRanges || sheets?.namedRanges || null;
  const anyDate1904 = safeSheets.some(s => s && s.date1904);
  const files = [];
  const mediaExts = new Set();
  let hasVml = false;
  let hasDynamicArrays = false;
  let mediaSeq = 1;
  let chartSeq = 1;
  let sheetOverrides = "";
  let extraOverrides = "";
  let workbookSheets = "";
  let workbookRels = "";
  const usedSheetNames = new Set();
  const safeSheetNames = [];

  // Guarantee at least one visible sheet & an active tab that is visible (Excel/WPS strict requirement)
  const firstVisibleIdx = safeSheets.findIndex(s => s && !s.isHiddenSheet);
  const effectiveVisibleIdx = firstVisibleIdx >= 0 ? firstVisibleIdx : 0;
  let activeTabIdx = safeSheets.findIndex(s => s && s.isActiveTab && !s.isHiddenSheet);
  if (activeTabIdx < 0) activeTabIdx = effectiveVisibleIdx;

  // Deduplicated Shared String Table (xl/sharedStrings.xml — native MS Excel & WPS standard)
  const sharedStrings = [];
  const sharedStringIndex = new Map();
  let sharedStringTotalCount = 0;
  const internPlainSharedString = (text) => {
    const str = String(text ?? "");
    const key = `P:${str}`;
    sharedStringTotalCount++;
    if (sharedStringIndex.has(key)) return sharedStringIndex.get(key);
    const id = sharedStrings.length;
    sharedStrings.push(`<si><t xml:space="preserve">${ooxmlEscape(str)}</t></si>`);
    sharedStringIndex.set(key, id);
    return id;
  };
  const internRichSharedString = (richRunsXml) => {
    const key = `R:${richRunsXml}`;
    sharedStringTotalCount++;
    if (sharedStringIndex.has(key)) return sharedStringIndex.get(key);
    const id = sharedStrings.length;
    sharedStrings.push(`<si>${richRunsXml}</si>`);
    sharedStringIndex.set(key, id);
    return id;
  };

  // Deduplicated style tables
  const customNumFmts = [];
  const numFmtIndex = new Map();
  const getNumFmtId = (code, builtinId = 0) => {
    if (builtinId > 0 && builtinId < 164 && !code) return builtinId;
    if (!code || code === "General") return (builtinId > 0 && builtinId < 164) ? builtinId : 0;
    if (numFmtIndex.has(code)) return numFmtIndex.get(code);
    const id = 164 + customNumFmts.length;
    customNumFmts.push({ id, code });
    numFmtIndex.set(code, id);
    return id;
  };

  const baseSheetFontFam = safeSheets[effectiveVisibleIdx]?.defaultFontFamily || "";
  const basePair = baseSheetFontFam ? resolveOfficeFontPair(baseSheetFontFam, "Calibri", "DengXian") : null;
  const defFontName = basePair ? basePair.primary : "Calibri";
  const defFontEntry = lookupOfficeFont(defFontName);
  const defFontCharset = ((defFontEntry && defFontEntry.isCjk) || /[\u4e00-\u9fff]/.test(defFontName)) ? `<charset val="134"/>` : "";
  const fonts = [{ key: "default", xml: `<font><sz val="11"/><color theme="1"/><name val="${ooxmlEscape(defFontName)}"/><family val="2"/>${defFontCharset}</font>` }];
  const fontIndex = new Map([["default", 0]]);
  const getFontId = (c) => {
    const cleanSz = c.fontSize ? Math.max(6, Math.min(144, Number(c.fontSize))) : 11;
    const rawFam = c.fontFamily ? String(c.fontFamily).replace(/['"]/g, "").trim() : "";
    const resolvedPair = rawFam ? resolveOfficeFontPair(rawFam, "Calibri", "DengXian") : null;
    const cleanFam = resolvedPair ? resolvedPair.primary : "";
    const uKey = c.underline ? (c.underlineStyle === "double" ? 2 : 1) : 0;
    const key = `${c.bold ? 1 : 0}|${c.italic ? 1 : 0}|${uKey}|${c.strike ? 1 : 0}|${cleanSz}|${c.color || ""}|${cleanFam}`;
    if (!c.bold && !c.italic && !uKey && !c.strike && !c.fontSize && !c.color && !cleanFam) return 0;
    if (fontIndex.has(key)) return fontIndex.get(key);
    let inner = "";
    if (c.bold) inner += "<b/>";
    if (c.italic) inner += "<i/>";
    if (uKey === 2) inner += `<u val="double"/>`;
    else if (uKey === 1) inner += "<u/>";
    if (c.strike) inner += "<strike/>";
    inner += `<sz val="${cleanSz}"/>`;
    if (c.color && /^#[0-9A-Fa-f]{6}$/.test(c.color)) inner += `<color rgb="FF${c.color.slice(1).toUpperCase()}"/>`;
    const finalFam = cleanFam || defFontName || "Calibri";
    inner += `<name val="${ooxmlEscape(finalFam)}"/>`;
    const fEntry = lookupOfficeFont(finalFam);
    if ((fEntry && fEntry.isCjk) || /[\u4e00-\u9fff]/.test(finalFam)) {
      inner += `<charset val="134"/>`;
    }
    const id = fonts.length;
    fonts.push({ key, xml: `<font>${inner}</font>` });
    fontIndex.set(key, id);
    return id;
  };

  const fills = [
    { xml: `<fill><patternFill patternType="none"/></fill>` },
    { xml: `<fill><patternFill patternType="gray125"/></fill>` }
  ];
  const fillIndex = new Map();
  const getFillId = (bg) => {
    if (!bg || !/^#[0-9A-Fa-f]{6}$/.test(bg)) return 0;
    const hex = bg.slice(1).toUpperCase();
    if (fillIndex.has(hex)) return fillIndex.get(hex);
    const id = fills.length;
    fills.push({ xml: `<fill><patternFill patternType="solid"><fgColor rgb="FF${hex}"/><bgColor indexed="64"/></patternFill></fill>` });
    fillIndex.set(hex, id);
    return id;
  };

  const borders = [
    { xml: `<border><left/><right/><top/><bottom/><diagonal/></border>` },
    { xml: `<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>` }
  ];
  const borderIndex = new Map([["none", 0], ["default-thin", 1]]);
  const getBorderId = (c) => {
    if (c.borders && typeof c.borders === "object") {
      const l = c.borders.left || "";
      const r = c.borders.right || "";
      const t = c.borders.top || "";
      const b = c.borders.bottom || "";
      if (l || r || t || b) {
        const key = `${l}|${r}|${t}|${b}`;
        if (borderIndex.has(key)) return borderIndex.get(key);
        const xml = `<border>${cssBorderToOoxmlSide(l, "left")}${cssBorderToOoxmlSide(r, "right")}${cssBorderToOoxmlSide(t, "top")}${cssBorderToOoxmlSide(b, "bottom")}<diagonal/></border>`;
        const id = borders.length;
        borders.push({ xml });
        borderIndex.set(key, id);
        return id;
      }
    }
    return c.border ? 1 : 0;
  };

  const dxfs = [];
  const dxfIndex = new Map();
  const getDxfId = (bg, color) => {
    const cleanBg = (bg && /^#[0-9A-Fa-f]{6}$/.test(bg)) ? bg.slice(1).toUpperCase() : "FEE2E2";
    const cleanCol = (color && /^#[0-9A-Fa-f]{6}$/.test(color)) ? color.slice(1).toUpperCase() : "991B1B";
    const key = `${cleanBg}|${cleanCol}`;
    if (dxfIndex.has(key)) return dxfIndex.get(key);
    const id = dxfs.length;
    dxfs.push(`<dxf><font><color rgb="FF${cleanCol}"/></font><fill><patternFill patternType="solid"><fgColor rgb="FF${cleanBg}"/><bgColor rgb="FF${cleanBg}"/></patternFill></fill></dxf>`);
    dxfIndex.set(key, id);
    return id;
  };

  const VALID_H_ALIGN = new Set(["left", "center", "right", "fill", "justify", "centerContinuous", "distributed"]);
  const VALID_V_ALIGN = new Set(["top", "center", "bottom", "justify", "distributed"]);

  const xfs = [`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`];
  const xfIndex = new Map([["0|0|0|0|||0|0|0|0", 0]]);
  const getXfId = (c, forceWrap = false) => {
    if (!c) return 0;
    let nfCode = c.numFmtCode || c.numFmt || "";
    let nfId = c.numFmtId || 0;
    if (c.isIdShield && !nfCode && !nfId) {
      // Lock 18-digit IDs / leading-zero codes as "@" Text format so Excel & WPS never convert to scientific notation
      nfId = 49;
    } else if (!nfCode && !nfId && c.fmt) {
      if (c.fmt === "currency") nfCode = "¥#,##0.00";
      else if (c.fmt === "accounting") nfId = 44;
      else if (c.fmt === "percent") nfId = 10;
      else if (c.fmt === "thousands") nfId = 3;
      else if (c.fmt === "fixed2") nfId = 4;
      else if (c.fmt === "integer") nfId = 1;
      else if (c.fmt === "date") nfId = 14;
      else if (c.fmt === "scientific") nfId = 11;
      else if (c.fmt === "text") nfId = 49;
    }
    const finalNfId = getNumFmtId(nfCode, nfId);
    const fId = getFontId(c);
    const flId = getFillId(c.bg);
    const bId = getBorderId(c);
    const align = VALID_H_ALIGN.has(c.align) ? c.align : "";
    const vMapped = c.vAlign === "middle" ? "center" : (c.vAlign || "");
    const vAlign = VALID_V_ALIGN.has(vMapped) ? vMapped : "";
    const wrap = (c.wrap || forceWrap) ? 1 : 0;
    const shrink = c.shrinkToFit ? 1 : 0;
    const indent = Math.max(0, Math.min(15, parseInt(c.indent || 0, 10) || 0));
    const rot = Math.max(0, Math.min(255, parseInt(c.textRotation || 0, 10) || 0));
    const key = `${finalNfId}|${fId}|${flId}|${bId}|${align}|${vAlign}|${wrap}|${shrink}|${indent}|${rot}`;
    if (xfIndex.has(key)) return xfIndex.get(key);

    let attrs = `numFmtId="${finalNfId}" fontId="${fId}" fillId="${flId}" borderId="${bId}" xfId="0"`;
    if (finalNfId > 0) attrs += ` applyNumberFormat="1"`;
    if (fId > 0) attrs += ` applyFont="1"`;
    if (flId > 0) attrs += ` applyFill="1"`;
    if (bId > 0) attrs += ` applyBorder="1"`;

    let inner = "";
    if (align || vAlign || wrap || shrink || indent || rot) {
      attrs += ` applyAlignment="1"`;
      const aParts = [];
      if (align) aParts.push(`horizontal="${align}"`);
      if (vAlign) aParts.push(`vertical="${vAlign}"`);
      if (wrap) aParts.push(`wrapText="1"`);
      if (shrink) aParts.push(`shrinkToFit="1"`);
      if (indent > 0) aParts.push(`indent="${indent}"`);
      if (rot > 0) aParts.push(`textRotation="${rot}"`);
      inner = `<alignment ${aParts.join(" ")}/>`;
    }
    const id = xfs.length;
    xfs.push(inner ? `<xf ${attrs}>${inner}</xf>` : `<xf ${attrs}/>`);
    xfIndex.set(key, id);
    return id;
  };

  safeSheets.forEach((sheet, idx) => {
    const sNum = idx + 1;
    const safeName = sanitizeExcelSheetName(sheet.name, usedSheetNames, sNum);
    safeSheetNames.push(safeName);
    const isHidden = !!(sheet.isHiddenSheet && idx !== activeTabIdx);
    const hiddenSheetAttr = isHidden ? ' state="hidden"' : "";
    sheetOverrides += `<Override PartName="/xl/worksheets/sheet${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
    workbookSheets += `<sheet name="${ooxmlEscape(safeName)}" sheetId="${sNum}"${hiddenSheetAttr} r:id="rId${sNum}"/>`;
    workbookRels += `<Relationship Id="rId${sNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sNum}.xml"/>`;

    const rowMap = new Map();
    const presentKeys = new Set();
    const sheetComments = [];
    const sheetHyperlinks = [];
    const sheetSparklines = [];
    const sheetRels = [];
    let sheetRelSeq = 1;
    let maxR = 0;
    let maxC = 0;
    for (const [key, cell] of Object.entries(sheet.cells || {})) {
      const rawLink = cell?.hyperlink || cell?.link || "";
      if (!cell || (cell.raw === "" && (cell.value === "" || cell.value == null) && !cell.bg && !cell.border && !cell.borders && !cell.comment && !rawLink)) continue;
      const [rStr, cStr] = key.split(",");
      const r = Number(rStr);
      const c = Number(cStr);
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0) continue;
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
      if (!rowMap.has(r)) rowMap.set(r, []);
      rowMap.get(r).push({ c, cell });
      presentKeys.add(`${r},${c}`);
      const ref = `${colIndexToLetterFn(c)}${r + 1}`;
      if (cell.comment && String(cell.comment).trim()) {
        sheetComments.push({ ref, r, c, text: String(cell.comment).trim() });
      }
      if (rawLink) {
        const hl = String(rawLink).trim();
        if (/^(?:https?:\/\/|mailto:)/i.test(hl)) {
          const hlRId = `rId${sheetRelSeq++}`;
          sheetHyperlinks.push({ ref, rId: hlRId });
          sheetRels.push(`<Relationship Id="${hlRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${ooxmlEscape(hl)}" TargetMode="External"/>`);
        } else if (hl.startsWith("#") && hl.length > 1) {
          sheetHyperlinks.push({ ref, location: hl.slice(1) });
        }
      }
    }

    const cleanMerges = normalizeNonOverlappingMerges(sheet.merges);
    for (const m of cleanMerges) {
      if (m.r2 > maxR) maxR = m.r2;
      if (m.c2 > maxC) maxC = m.c2;
      const anchor = sheet.cells?.[`${m.r1},${m.c1}`];
      if (!anchor || (!anchor.bg && !anchor.border && !anchor.borders)) continue;
      const ab = anchor.borders || (anchor.border ? { top: "1px solid #cbd5e1", right: "1px solid #cbd5e1", bottom: "1px solid #cbd5e1", left: "1px solid #cbd5e1" } : null);
      if ((m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1) > 400) continue;
      for (let r = m.r1; r <= m.r2; r++) {
        for (let c = m.c1; c <= m.c2; c++) {
          if (r === m.r1 && c === m.c1) continue;
          const k = `${r},${c}`;
          if (presentKeys.has(k)) continue;
          const edgeBorders = {};
          if (ab) {
            if (r === m.r1 && ab.top) edgeBorders.top = ab.top;
            if (r === m.r2 && ab.bottom) edgeBorders.bottom = ab.bottom;
            if (c === m.c1 && ab.left) edgeBorders.left = ab.left;
            if (c === m.c2 && ab.right) edgeBorders.right = ab.right;
          }
          const hasEdge = Object.keys(edgeBorders).length > 0;
          if (!hasEdge && !anchor.bg) continue;
          if (!rowMap.has(r)) rowMap.set(r, []);
          rowMap.get(r).push({
            c,
            cell: {
              raw: "",
              bg: anchor.bg || "",
              border: hasEdge,
              borders: hasEdge ? edgeBorders : null
            }
          });
          presentKeys.add(k);
        }
      }
    }

    // Include empty hidden or custom-height rows (even beyond maxR) so row metadata never drops
    for (const [rStr, isHid] of Object.entries(sheet.hiddenRows || {})) {
      const r = Number(rStr);
      if (isHid && Number.isInteger(r) && r >= 0 && r < 1048576) {
        if (r > maxR) maxR = r;
        if (!rowMap.has(r)) rowMap.set(r, []);
      }
    }
    for (const [rStr, rhPx] of Object.entries(sheet.rowHeights || {})) {
      const r = Number(rStr);
      if (Number(rhPx) > 0 && Number.isInteger(r) && r >= 0 && r < 1048576) {
        if (r > maxR) maxR = r;
        if (!rowMap.has(r)) rowMap.set(r, []);
      }
    }

    const dimRef = `A1:${colIndexToLetterFn(maxC)}${maxR + 1}`;
    const sheetPrXml = (sheet.tabColor && /^#[0-9A-Fa-f]{6}$/.test(sheet.tabColor))
      ? `<sheetPr><tabColor rgb="FF${sheet.tabColor.slice(1).toUpperCase()}"/></sheetPr>`
      : "";

    // Always emit valid <sheetViews>
    let viewInner = "";
    const freezeRowVal = sheet.freeze ? (sheet.freeze.row ?? sheet.freeze.rows ?? 0) : 0;
    const freezeColVal = sheet.freeze ? (sheet.freeze.col ?? sheet.freeze.cols ?? 0) : 0;
    if (freezeRowVal > 0 || freezeColVal > 0) {
      const fx = Math.max(0, parseInt(freezeColVal, 10) || 0);
      const fy = Math.max(0, parseInt(freezeRowVal, 10) || 0);
      const tl = `${colIndexToLetterFn(fx)}${fy + 1}`;
      const activePane = (fx > 0 && fy > 0) ? "bottomRight" : (fy > 0 ? "bottomLeft" : "topRight");
      let selXml = `<selection pane="${activePane}" activeCell="${tl}" sqref="${tl}"/>`;
      if (fx > 0 && fy > 0) {
        const trCell = `${colIndexToLetterFn(fx)}1`;
        const blCell = `A${fy + 1}`;
        selXml = `<selection pane="topRight" activeCell="${trCell}" sqref="${trCell}"/><selection pane="bottomLeft" activeCell="${blCell}" sqref="${blCell}"/><selection pane="bottomRight" activeCell="${tl}" sqref="${tl}"/>`;
      }
      viewInner = `<pane${fx > 0 ? ` xSplit="${fx}"` : ""}${fy > 0 ? ` ySplit="${fy}"` : ""} topLeftCell="${tl}" activePane="${activePane}" state="frozen"/>${selXml}`;
    }
    const glAttr = sheet.hideGridLines ? ' showGridLines="0"' : "";
    const viewsXml = `<sheetViews><sheetView${idx === activeTabIdx ? ' tabSelected="1"' : ""}${glAttr} workbookViewId="0">${viewInner}</sheetView></sheetViews>`;

    // <cols> column widths & hidden columns (strictly ascending min/max)
    let colsXml = "";
    const colMetaIdxSet = new Set();
    for (const [cIdx, px] of Object.entries(sheet.colWidths || {})) {
      const n = Number(cIdx);
      if (Number.isInteger(n) && n >= 0 && Number(px) > 0) colMetaIdxSet.add(n);
    }
    for (const [cIdx, isHid] of Object.entries(sheet.hiddenCols || {})) {
      const n = Number(cIdx);
      if (isHid && Number.isInteger(n) && n >= 0) colMetaIdxSet.add(n);
    }
    if (colMetaIdxSet.size > 0) {
      const colTags = Array.from(colMetaIdxSet).sort((a, b) => a - b).map((cIdx) => {
        const colNum = cIdx + 1;
        const px = Number(sheet.colWidths?.[cIdx] || 0);
        const hid = !!sheet.hiddenCols?.[cIdx];
        const excelW = px > 0 ? Math.max(4, Math.min(255, (px - 10) / 8.0)).toFixed(2) : "11.50";
        return `<col min="${colNum}" max="${colNum}" width="${excelW}"${px > 0 ? ' customWidth="1"' : ""}${hid ? ' hidden="1"' : ""}/>`;
      }).join("");
      colsXml = `<cols>${colTags}</cols>`;
    }

    const sortedRows = Array.from(rowMap.keys()).sort((a, b) => a - b);
    let sheetData = "";
    for (const r of sortedRows) {
      const items = rowMap.get(r).sort((a, b) => a.c - b.c);
      const rhPx = sheet.rowHeights?.[r];
      const htAttr = rhPx && Number(rhPx) > 0 ? ` ht="${Math.max(8, Math.min(409, Number(rhPx) / 1.28)).toFixed(1)}" customHeight="1"` : "";
      const hidRowAttr = sheet.hiddenRows?.[r] ? ' hidden="1"' : "";
      if (items.length === 0) {
        sheetData += `<row r="${r + 1}"${htAttr}${hidRowAttr}/>`;
        continue;
      }
      sheetData += `<row r="${r + 1}"${htAttr}${hidRowAttr}>`;
      for (const { c, cell } of items) {
        const ref = `${colIndexToLetterFn(c)}${r + 1}`;
        const raw = String(cell.raw ?? "");
        const hasExplicitVal = cell.value !== undefined && cell.value !== null && cell.value !== "";
        const val = hasExplicitVal ? cell.value : raw;

        // Intercept =SPARKLINE(range[, "type"[, "#color"]]) (1, 2, or 3 args) and emit native Excel <x14:sparklineGroups>
        const spMatch = raw.match(/^=\s*SPARKLINE\s*\(\s*([^,)]+)(?:\s*,\s*["']([^"']*)["'])?(?:\s*,\s*["']([^"']*)["'])?\s*\)\s*$/i);
        if (spMatch) {
          const sId = getXfId(cell, false);
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          const rawRange = spMatch[1].trim();
          const rawKind = (spMatch[2] || "line").toLowerCase();
          const rawColorHex = String(spMatch[3] || "").replace(/^#/, "").toUpperCase();
          const spColor = /^[0-9A-F]{6}$/.test(rawColorHex) ? rawColorHex : "2563EB";
          const excelSpType = (rawKind === "bar" || rawKind === "column") ? "column" : (rawKind === "winloss" ? "stacked" : "line");
          const fullRange = rawRange.includes("!") ? rawRange : `'${safeName.replace(/'/g, "''")}'!${rawRange}`;
          sheetSparklines.push({ sqref: ref, f: fullRange, type: excelSpType, color: spColor });
          sheetData += `<c r="${ref}"${sAttr}/>`;
          continue;
        }

        if (raw.startsWith("=")) {
          const rawBody = raw.slice(1);
          const isDynArr = isDynamicArrayFormulaExpr(rawBody);
          if (isDynArr) hasDynamicArrays = true;
          const cmAttr = isDynArr ? ' cm="1"' : "";
          const fExpr = ooxmlEscape(addExcelFnNamespacesForExport(rawBody));
          const effVal = (hasExplicitVal && !String(cell.value).startsWith("#NAME?"))
            ? cell.value
            : (cell.cachedValue !== undefined ? cell.cachedValue : undefined);
          const needsWrap = typeof effVal === "string" && effVal.includes("\n");
          const sId = getXfId(cell, needsWrap);
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          if (typeof effVal === "number" && Number.isFinite(effVal)) {
            sheetData += `<c r="${ref}"${sAttr}${cmAttr}><f>${fExpr}</f><v>${effVal}</v></c>`;
          } else if (typeof effVal === "boolean" || effVal === "TRUE" || effVal === "FALSE") {
            const bVal = (effVal === true || effVal === "TRUE") ? 1 : 0;
            sheetData += `<c r="${ref}"${sAttr}${cmAttr} t="b"><f>${fExpr}</f><v>${bVal}</v></c>`;
          } else if (/^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!)$/.test(String(effVal || ""))) {
            const safeErr = effVal === "#CALC!" ? "#VALUE!" : effVal;
            sheetData += `<c r="${ref}"${sAttr}${cmAttr} t="e"><f>${fExpr}</f><v>${ooxmlEscape(safeErr)}</v></c>`;
          } else if (effVal !== undefined && effVal !== null && String(effVal) !== "") {
            sheetData += `<c r="${ref}"${sAttr}${cmAttr} t="str"><f>${fExpr}</f><v>${ooxmlEscape(String(effVal))}</v></c>`;
          } else {
            sheetData += `<c r="${ref}"${sAttr}${cmAttr}><f>${fExpr}</f></c>`;
          }
        } else if (Array.isArray(cell.richRuns) && cell.richRuns.length > 0 && cell.richRuns.map(rr => rr.text || "").join("") === raw) {
          const sId = getXfId(cell, raw.includes("\n"));
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          const ssIdx = internRichSharedString(buildExcelRichRunsXml(cell.richRuns));
          sheetData += `<c r="${ref}"${sAttr} t="s"><v>${ssIdx}</v></c>`;
        } else if (!cell.isIdShield && typeof val === "number" && Number.isFinite(val)) {
          const sId = getXfId(cell, false);
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          sheetData += `<c r="${ref}"${sAttr}><v>${val}</v></c>`;
        } else if (
          !hasExplicitVal &&
          !cell.isIdShield &&
          !raw.startsWith("'") &&
          /^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(raw.trim()) &&
          raw.replace(/[^0-9]/g, "").length <= 15 &&
          Number.isFinite(Number(raw.trim()))
        ) {
          const sId = getXfId(cell, false);
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          sheetData += `<c r="${ref}"${sAttr}><v>${Number(raw.trim())}</v></c>`;
        } else if (typeof val === "boolean") {
          const sId = getXfId(cell, false);
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          sheetData += `<c r="${ref}"${sAttr} t="b"><v>${val ? 1 : 0}</v></c>`;
        } else if (raw === "" && (cell.value === "" || cell.value == null)) {
          const sId = getXfId(cell, false);
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          sheetData += `<c r="${ref}"${sAttr}/>`;
        } else {
          const cleanText = raw.startsWith("'") ? raw.slice(1) : String(val);
          const sId = getXfId(cell, cleanText.includes("\n"));
          const sAttr = sId > 0 ? ` s="${sId}"` : "";
          const ssIdx = internPlainSharedString(cleanText);
          sheetData += `<c r="${ref}"${sAttr} t="s"><v>${ssIdx}</v></c>`;
        }
      }
      sheetData += `</row>`;
    }

    // Strict ECMA-376 element order:
    // sheetProtection -> autoFilter -> mergeCells -> conditionalFormatting -> dataValidations -> hyperlinks -> pageMargins -> drawing -> legacyDrawing -> extLst
    const protectionXml = sheet.protected ? `<sheetProtection sheet="1" objects="1" scenarios="1"/>` : "";

    let autoFilterXml = "";
    if (sheet.autoFilter && typeof sheet.autoFilter === "object") {
      const afRef = sheet.autoFilter.ref || `${colIndexToLetterFn(sheet.autoFilter.c1 || 0)}${(sheet.autoFilter.r1 || 0) + 1}:${colIndexToLetterFn(sheet.autoFilter.c2 ?? maxC)}${(sheet.autoFilter.r2 ?? maxR) + 1}`;
      autoFilterXml = `<autoFilter ref="${ooxmlEscape(afRef)}"/>`;
    }

    let mergesXml = "";
    if (cleanMerges.length > 0) {
      const tags = cleanMerges.map(m =>
        `<mergeCell ref="${colIndexToLetterFn(m.c1)}${m.r1 + 1}:${colIndexToLetterFn(m.c2)}${m.r2 + 1}"/>`
      ).join("");
      mergesXml = `<mergeCells count="${cleanMerges.length}">${tags}</mergeCells>`;
    }

    // Conditional formatting (<conditionalFormatting>)
    const cfXmlBlocks = [];
    let cfPriority = 1;
    const endRow1 = Math.max(2, maxR + 1);
    if (typeof sheet.dataBarsCol === "number" && sheet.dataBarsCol >= 0) {
      const colL = colIndexToLetterFn(sheet.dataBarsCol);
      cfXmlBlocks.push(`<conditionalFormatting sqref="${colL}2:${colL}${endRow1}"><cfRule type="dataBar" priority="${cfPriority++}"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF3B82F6"/></dataBar></cfRule></conditionalFormatting>`);
    }
    if (typeof sheet.heatScaleCol === "number" && sheet.heatScaleCol >= 0) {
      const colL = colIndexToLetterFn(sheet.heatScaleCol);
      cfXmlBlocks.push(`<conditionalFormatting sqref="${colL}2:${colL}${endRow1}"><cfRule type="colorScale" priority="${cfPriority++}"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFDCFCE7"/><color rgb="FFFEF9C3"/><color rgb="FFFEE2E2"/></colorScale></cfRule></conditionalFormatting>`);
    }
    if (Array.isArray(sheet.condRules)) {
      for (const rule of sheet.condRules) {
        if (!rule || !rule.op) continue;
        const colL = /^[A-Za-z]{1,3}$/.test(String(rule.col || "")) ? String(rule.col).toUpperCase() : "A";
        const sqref = `${colL}2:${colL}${endRow1}`;
        const dxfId = getDxfId(rule.bg, rule.color);
        const prio = cfPriority++;
        const rawV1 = String(rule.val ?? "");
        const numV1 = Number(rawV1);
        const f1Xml = Number.isFinite(numV1) && rawV1.trim() !== "" ? ooxmlEscape(rawV1.trim()) : `"${ooxmlEscape(rawV1.replace(/"/g, '""'))}"`;
        if (rule.op === "gt" || rule.op === "lt" || rule.op === "eq") {
          const opName = rule.op === "gt" ? "greaterThan" : (rule.op === "lt" ? "lessThan" : "equal");
          cfXmlBlocks.push(`<conditionalFormatting sqref="${sqref}"><cfRule type="cellIs" dxfId="${dxfId}" priority="${prio}" operator="${opName}"><formula>${f1Xml}</formula></cfRule></conditionalFormatting>`);
        } else if (rule.op === "between") {
          const rawV2 = String(rule.val2 ?? "");
          const numV2 = Number(rawV2);
          const f2Xml = Number.isFinite(numV2) && rawV2.trim() !== "" ? ooxmlEscape(rawV2.trim()) : `"${ooxmlEscape(rawV2.replace(/"/g, '""'))}"`;
          cfXmlBlocks.push(`<conditionalFormatting sqref="${sqref}"><cfRule type="cellIs" dxfId="${dxfId}" priority="${prio}" operator="between"><formula>${f1Xml}</formula><formula>${f2Xml}</formula></cfRule></conditionalFormatting>`);
        } else if (rule.op === "contains") {
          const escTxt = ooxmlEscape(rawV1);
          const escQuote = ooxmlEscape(rawV1.replace(/"/g, '""'));
          cfXmlBlocks.push(`<conditionalFormatting sqref="${sqref}"><cfRule type="containsText" dxfId="${dxfId}" priority="${prio}" operator="containsText" text="${escTxt}"><formula>NOT(ISERROR(SEARCH("${escQuote}",${colL}2)))</formula></cfRule></conditionalFormatting>`);
        } else if (rule.op === "aboveAvg") {
          cfXmlBlocks.push(`<conditionalFormatting sqref="${sqref}"><cfRule type="aboveAverage" dxfId="${dxfId}" priority="${prio}"/></conditionalFormatting>`);
        } else if (rule.op === "duplicate") {
          cfXmlBlocks.push(`<conditionalFormatting sqref="${sqref}"><cfRule type="duplicateValues" dxfId="${dxfId}" priority="${prio}"/></conditionalFormatting>`);
        }
      }
    }
    const condFmtXml = cfXmlBlocks.join("");

    let dataValXml = "";
    if (Array.isArray(sheet.validations) && sheet.validations.length > 0) {
      const validDvs = [];
      for (const v of sheet.validations) {
        if (!v || !v.sqref) continue;
        const t = v.type || "list";
        let f1 = v.formula1 || "";
        if (!f1 && t === "list" && Array.isArray(v.options)) {
          // Enforce Excel's strict 255-char hard limit on inline dropdown lists to prevent repair dialogs!
          const kept = [];
          let len = 0;
          for (const rawOpt of v.options) {
            const opt = String(rawOpt ?? "").replace(/[",]/g, " ").trim();
            if (!opt) continue;
            const addLen = (kept.length > 0 ? 1 : 0) + opt.length;
            if (len + addLen > 253) break;
            kept.push(opt);
            len += addLen;
          }
          if (kept.length > 0) f1 = `"${kept.join(",")}"`;
        } else if (t === "list" && f1.startsWith('"') && f1.endsWith('"') && f1.length > 255) {
          const inner = f1.slice(1, -1).split(",");
          const kept = [];
          let len = 0;
          for (const opt of inner) {
            const addLen = (kept.length > 0 ? 1 : 0) + opt.length;
            if (len + addLen > 253) break;
            kept.push(opt);
            len += addLen;
          }
          f1 = kept.length > 0 ? `"${kept.join(",")}"` : "";
        }
        const opAttr = v.operator ? ` operator="${ooxmlEscape(v.operator)}"` : "";
        const f2Xml = v.formula2 ? `<formula2>${ooxmlEscape(v.formula2)}</formula2>` : "";
        validDvs.push(`<dataValidation type="${ooxmlEscape(t)}"${opAttr} allowBlank="${v.allowBlank === false ? "0" : "1"}" showInputMessage="1" showErrorMessage="1" sqref="${ooxmlEscape(v.sqref)}">${f1 ? `<formula1>${ooxmlEscape(f1)}</formula1>` : ""}${f2Xml}</dataValidation>`);
      }
      if (validDvs.length > 0) dataValXml = `<dataValidations count="${validDvs.length}">${validDvs.join("")}</dataValidations>`;
    }

    let hyperlinksXml = "";
    if (sheetHyperlinks.length > 0) {
      hyperlinksXml = `<hyperlinks>${sheetHyperlinks.map(h =>
        h.rId
          ? `<hyperlink ref="${h.ref}" r:id="${h.rId}"/>`
          : `<hyperlink ref="${h.ref}" location="${ooxmlEscape(h.location)}"/>`
      ).join("")}</hyperlinks>`;
    }

    // Embedded Drawings (images + charts)
    let drawingTagXml = "";
    if (Array.isArray(sheet.drawings) && sheet.drawings.length > 0) {
      const drawAnchors = [];
      const drawRels = [];
      let drawRelSeq = 1;
      let drawObjId = 2;

      for (const dr of sheet.drawings) {
        if (!dr) continue;
        const fc = Math.max(0, Number(dr.fromCol) || 0);
        const fr = Math.max(0, Number(dr.fromRow) || 0);
        const cx = Math.max(952500, Math.round((Number(dr.widthPx) || 320) * 9525));
        const cy = Math.max(762000, Math.round((Number(dr.heightPx) || 200) * 9525));
        if (dr.kind === "image" && dr.imgUrl) {
          const parsedImg = xlsxDataUrlToBytes(dr.imgUrl);
          if (!parsedImg) continue;
          const mName = `image${mediaSeq++}.${parsedImg.ext}`;
          const dRId = `rId${drawRelSeq++}`;
          const objId = drawObjId++;
          mediaExts.add(parsedImg.ext);
          files.push({ name: `xl/media/${mName}`, data: parsedImg.bytes });
          drawRels.push(`<Relationship Id="${dRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mName}"/>`);
          drawAnchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${fc}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fr}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${objId}" name="${ooxmlEscape(mName)}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="${dRId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`);
        } else if (dr.kind === "chart" && ((Array.isArray(dr.values) && dr.values.length > 0) || (Array.isArray(dr.series) && dr.series.length > 0))) {
          const cIdx = chartSeq++;
          const dRId = `rId${drawRelSeq++}`;
          const objId = drawObjId++;
          files.push({ name: `xl/charts/chart${cIdx}.xml`, data: buildExcelChartXml(dr) });
          extraOverrides += `<Override PartName="/xl/charts/chart${cIdx}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`;
          drawRels.push(`<Relationship Id="${dRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${cIdx}.xml"/>`);
          drawAnchors.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${fc}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fr}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${cx}" cy="${cy}"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${objId}" name="Chart ${objId}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${dRId}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`);
        }
      }

      if (drawAnchors.length > 0) {
        const wsDrawRId = `rId${sheetRelSeq++}`;
        sheetRels.push(`<Relationship Id="${wsDrawRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${sNum}.xml"/>`);
        extraOverrides += `<Override PartName="/xl/drawings/drawing${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`;
        files.push({
          name: `xl/drawings/drawing${sNum}.xml`,
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${drawAnchors.join("")}</xdr:wsDr>`
        });
        files.push({
          name: `xl/drawings/_rels/drawing${sNum}.xml.rels`,
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drawRels.join("")}</Relationships>`
        });
        drawingTagXml = `<drawing r:id="${wsDrawRId}"/>`;
      }
    }

    let legacyDrawingXml = "";
    if (sheetComments.length > 0) {
      hasVml = true;
      const cmRelId = `rId${sheetRelSeq++}`;
      const vmlRelId = `rId${sheetRelSeq++}`;
      sheetRels.push(`<Relationship Id="${cmRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments${sNum}.xml"/>`);
      sheetRels.push(`<Relationship Id="${vmlRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing${sNum}.vml"/>`);
      extraOverrides += `<Override PartName="/xl/comments${sNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`;
      const cmItems = sheetComments.map(cm =>
        `<comment ref="${cm.ref}" authorId="0"><text><r><t xml:space="preserve">${ooxmlEscape(cm.text)}</t></r></text></comment>`
      ).join("");
      files.push({
        name: `xl/comments${sNum}.xml`,
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>AirOffice</author></authors><commentList>${cmItems}</commentList></comments>`
      });
      const vmlShapes = sheetComments.map((cm, cIdx) => {
        const anchor = `${cm.c + 1}, 15, ${Math.max(0, cm.r)}, 2, ${cm.c + 3}, 15, ${cm.r + 3}, 4`;
        return `<v:shape id="_x0000_s${1025 + cIdx}" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:textbox style="mso-direction-alt:auto"/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${cm.r}</x:Row><x:Column>${cm.c}</x:Column></x:ClientData></v:shape>`;
      }).join("");
      files.push({
        name: `xl/drawings/vmlDrawing${sNum}.vml`,
        data: `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${vmlShapes}</xml>`
      });
      legacyDrawingXml = `<legacyDrawing r:id="${vmlRelId}"/>`;
    }

    // Native Excel Sparklines (<extLst><ext><x14:sparklineGroups>)
    let extLstXml = "";
    if (sheetSparklines.length > 0) {
      const grouped = new Map();
      for (const sp of sheetSparklines) {
        const gKey = `${sp.type}|${sp.color}`;
        if (!grouped.has(gKey)) grouped.set(gKey, { type: sp.type, color: sp.color, list: [] });
        grouped.get(gKey).list.push(sp);
      }
      const grpXml = Array.from(grouped.values()).map(({ type: spType, color: spColor, list }) => {
        const spItems = list.map(it => `<x14:sparkline><xm:f>${ooxmlEscape(it.f)}</xm:f><xm:sqref>${ooxmlEscape(it.sqref)}</xm:sqref></x14:sparkline>`).join("");
        return `<x14:sparklineGroup type="${spType}" displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF${spColor}"/><x14:colorNegative rgb="FFDC2626"/><x14:colorAxis rgb="FF000000"/><x14:colorMarkers rgb="FF${spColor}"/><x14:colorFirst rgb="FF16A34A"/><x14:colorLast rgb="FF16A34A"/><x14:colorHigh rgb="FF16A34A"/><x14:colorLow rgb="FFDC2626"/><x14:sparklines>${spItems}</x14:sparklines></x14:sparklineGroup>`;
      }).join("");
      extLstXml = `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${grpXml}</x14:sparklineGroups></ext></extLst>`;
    }

    if (sheetRels.length > 0) {
      files.push({
        name: `xl/worksheets/_rels/sheet${sNum}.xml.rels`,
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRels.join("")}</Relationships>`
      });
    }

    const defRowHtPt = sheet.defaultRowHeightPx > 0 ? Math.max(10, Math.min(200, sheet.defaultRowHeightPx / 1.28)).toFixed(1) : "15";
    const defColWAttr = sheet.defaultColWidthPx > 0 ? ` defaultColWidth="${Math.max(4, Math.min(60, (sheet.defaultColWidthPx - 10) / 8.0)).toFixed(2)}"` : "";
    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${sheetPrXml}<dimension ref="${dimRef}"/>
  ${viewsXml}
  <sheetFormatPr${defColWAttr} defaultRowHeight="${defRowHtPt}"/>
  ${colsXml}<sheetData>${sheetData}</sheetData>${protectionXml}${autoFilterXml}${mergesXml}${condFmtXml}${dataValXml}${hyperlinksXml}
  <pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>
  ${drawingTagXml}${legacyDrawingXml}${extLstXml}
</worksheet>`;
    files.push({ name: `xl/worksheets/sheet${sNum}.xml`, data: sheetXml });
  });

  const numFmtsXml = customNumFmts.length > 0
    ? `<numFmts count="${customNumFmts.length}">${customNumFmts.map(n => `<numFmt numFmtId="${n.id}" formatCode="${ooxmlEscape(n.code)}"/>`).join("")}</numFmts>`
    : "";
  const dxfsXml = dxfs.length > 0
    ? `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>`
    : `<dxfs count="0"/>`;
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  ${numFmtsXml}
  <fonts count="${fonts.length}">${fonts.map(f => f.xml).join("")}</fonts>
  <fills count="${fills.length}">${fills.map(f => f.xml).join("")}</fills>
  <borders count="${borders.length}">${borders.map(b => b.xml).join("")}</borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  ${dxfsXml}
  <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>`;
  files.push({ name: "xl/styles.xml", data: stylesXml });

  let wbRelSeq = safeSheets.length + 1;
  const stylesRelId = `rId${wbRelSeq++}`;
  workbookRels += `<Relationship Id="${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;

  const themeRelId = `rId${wbRelSeq++}`;
  workbookRels += `<Relationship Id="${themeRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`;
  extraOverrides += `<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`;
  files.push({ name: "xl/theme/theme1.xml", data: buildOfficeThemeXml("Office Theme", "Calibri", "DengXian") });

  if (sharedStrings.length > 0) {
    const ssRelId = `rId${wbRelSeq++}`;
    workbookRels += `<Relationship Id="${ssRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`;
    extraOverrides += `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>`;
    files.push({
      name: "xl/sharedStrings.xml",
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sharedStringTotalCount}" uniqueCount="${sharedStrings.length}">${sharedStrings.join("")}</sst>`
    });
  }

  if (hasDynamicArrays) {
    const metaRelId = `rId${wbRelSeq++}`;
    workbookRels += `<Relationship Id="${metaRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>`;
    extraOverrides += `<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>`;
    files.push({
      name: "xl/metadata.xml",
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
  <metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>
  <futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>
  <cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
</metadata>`
    });
  }

  // Workbook <definedNames>
  let definedNamesXml = "";
  if (namedRanges && typeof namedRanges === "object") {
    const firstSheetEsc = `'${(safeSheetNames[0] || "Sheet1").replace(/'/g, "''")}'`;
    const dnItems = [];
    for (const [rawName, rawRef] of Object.entries(namedRanges)) {
      const cleanName = String(rawName || "").trim();
      const cleanRef = String(rawRef || "").trim().replace(/^=/, "");
      if (!cleanName || !cleanRef || !/^[A-Za-z_\u4e00-\u9fa5][A-Za-z0-9_.\u4e00-\u9fa5]*$/.test(cleanName)) continue;
      let fullRef = cleanRef;
      if (!cleanRef.includes("!")) {
        fullRef = `${firstSheetEsc}!${cleanRef}`;
      } else {
        const bang = cleanRef.indexOf("!");
        const shPart = cleanRef.slice(0, bang).replace(/^'+|'+$/g, "");
        const cellPart = cleanRef.slice(bang + 1);
        fullRef = `'${shPart.replace(/'/g, "''")}'!${cellPart}`;
      }
      // Anchor cell refs with $ as Excel expects in definedName
      fullRef = fullRef.replace(/(!|:)\$?([A-Za-z]{1,3})\$?(\d+)/g, "$1$$$2$$$3");
      dnItems.push(`<definedName name="${ooxmlEscape(cleanName)}">${ooxmlEscape(fullRef)}</definedName>`);
    }
    if (dnItems.length > 0) definedNamesXml = `<definedNames>${dnItems.join("")}</definedNames>`;
  }

  const mediaDefaults = Array.from(mediaExts).map(ext => {
    const mime = ext === "jpg" ? "image/jpeg" : `image/${ext}`;
    return `<Default Extension="${ext}" ContentType="${mime}"/>`;
  }).join("\n  ");
  const vmlDefault = hasVml ? `<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>` : "";

  const nowIso = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  files.push({
    name: "docProps/core.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>AirOffice</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`
  });
  files.push({
    name: "docProps/app.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>AirOffice</Application>
</Properties>`
  });
  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${vmlDefault}
  ${mediaDefaults}
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheetOverrides}${extraOverrides}
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`
  });
  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`
  });
  files.push({
    name: "xl/workbook.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr defaultThemeVersion="166925"${anyDate1904 ? ' date1904="1"' : ""}/>
  <bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000"${activeTabIdx > 0 ? ` activeTab="${activeTabIdx}"` : ""}/></bookViews>
  <sheets>${workbookSheets}</sheets>
  ${definedNamesXml}
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>`
  });
  files.push({
    name: "xl/_rels/workbook.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${workbookRels}</Relationships>`
  });

  return files;
}

