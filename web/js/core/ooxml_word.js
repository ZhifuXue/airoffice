/* ==========================================================================
   AirOffice — High-Fidelity Word (.docx) OOXML Parser & Exporter (ooxml_word.js)
   Preserves styles.xml inheritance, theme colors, real numbering.xml lists,
   exact font/size/color/highlight/indents/spacing/borders, inline & floating
   images with EMU dimensions, DrawingML/VML textboxes, complex merged/nested
   tables with exact borders, headers/footers & page setup (landscape/margins).
   ========================================================================== */

import {
  ooxmlEscape,
  ooxmlUnescape,
  ooxmlIterDirect,
  ooxmlGetChild,
  ooxmlGetAttr,
  ooxmlParseRels,
  ooxmlBytesToDataUrl,
  ooxmlColorLuminance,
  parseOoxmlTheme,
  resolveDrawingFill,
  resolveDrawingStroke,
  DEFAULT_OFFICE_THEME_COLORS,
  resolveOfficeFontCss,
  resolveOfficeFontPair,
  buildOfficeFontTableXml
} from "./ooxml_common.js";

const DOCX_UNWRAP = new Set([
  "w:sdt", "w:sdtContent", "w:ins", "w:smartTag", "w:customXml",
  "mc:AlternateContent", "mc:Choice"
]);

const WORD_HIGHLIGHT_MAP = {
  yellow: "#fff59d", green: "#b9f6ca", cyan: "#84ffff", magenta: "#ff80ab",
  blue: "#82b1ff", red: "#ff8a80", darkBlue: "#1a237e", darkCyan: "#006064",
  darkGreen: "#1b5e20", darkMagenta: "#4a148c", darkRed: "#b71c1c",
  darkYellow: "#f57f17", darkGray: "#757575", lightGray: "#e0e0e0", black: "#181715"
};

function isWordToggleOn(xml, tagName) {
  const m = (xml || "").match(new RegExp(`<${tagName}\\b([^>]*)>`, "i"));
  if (!m) return false;
  return !/w:val="(?:0|false|off|none)"/i.test(m[1] || "");
}

function isWordToggleExplicitOff(xml, tagName) {
  const m = (xml || "").match(new RegExp(`<${tagName}\\b([^>]*)>`, "i"));
  if (!m) return false;
  return /w:val="(?:0|false|off|none)"/i.test(m[1] || "");
}

function mapWordAlign(val) {
  const v = String(val || "").toLowerCase();
  if (v === "center") return "center";
  if (v === "right" || v === "end") return "right";
  if (v === "both" || v === "distribute") return "justify";
  if (v === "left" || v === "start") return "left";
  return "";
}

function resolveWordThemeColor(tagStr, themeColors) {
  const val = ooxmlGetAttr(tagStr, "w:val");
  if (val && /^[0-9A-Fa-f]{6}$/.test(val)) return `#${val.toUpperCase()}`;
  const tc = ooxmlGetAttr(tagStr, "w:themeColor");
  if (!tc) return "";
  const slotMap = {
    dark1: "dk1", light1: "lt1", dark2: "dk2", light2: "lt2",
    text1: "dk1", background1: "lt1", text2: "dk2", background2: "lt2",
    hyperlink: "hlink", followedHyperlink: "folHlink"
  };
  const slot = slotMap[tc] || tc;
  let hex = (themeColors && themeColors[slot]) || DEFAULT_OFFICE_THEME_COLORS[slot] || "";
  if (!hex) return "";

  let r = parseInt(hex.slice(0, 2), 16);
  let g = parseInt(hex.slice(2, 4), 16);
  let b = parseInt(hex.slice(4, 6), 16);
  const tintHex = ooxmlGetAttr(tagStr, "w:themeTint");
  const shadeHex = ooxmlGetAttr(tagStr, "w:themeShade");
  if (tintHex && /^[0-9A-Fa-f]{2}$/.test(tintHex)) {
    const f = parseInt(tintHex, 16) / 255;
    r = Math.round(r * f + 255 * (1 - f));
    g = Math.round(g * f + 255 * (1 - f));
    b = Math.round(b * f + 255 * (1 - f));
  } else if (shadeHex && /^[0-9A-Fa-f]{2}$/.test(shadeHex)) {
    const f = parseInt(shadeHex, 16) / 255;
    r = Math.round(r * f);
    g = Math.round(g * f);
    b = Math.round(b * f);
  }
  return `#${[r, g, b].map(v => Math.max(0, Math.min(255, v)).toString(16).padStart(2, "0")).join("").toUpperCase()}`;
}

function parseWordBorderSide(bdrXml, side, themeColors) {
  if (!bdrXml) return null;
  const m = bdrXml.match(new RegExp(`<w:${side}\\s+([^>]+?)/?>`, "i"));
  if (!m) return null;
  const attrs = " " + m[1];
  const val = ooxmlGetAttr(attrs, "w:val").toLowerCase();
  if (!val || val === "none" || val === "nil") return { none: true, css: "none" };
  const szRaw = Number(ooxmlGetAttr(attrs, "w:sz") || "4");
  const px = Math.max(1, Math.min(8, Math.round((szRaw / 8) * 1.33 * 10) / 10));
  const colorAttr = ooxmlGetAttr(attrs, "w:color");
  let color = "#cbd5e1";
  if (colorAttr && /^[0-9A-Fa-f]{6}$/.test(colorAttr)) {
    color = `#${colorAttr.toUpperCase()}`;
  } else {
    const tc = resolveWordThemeColor(attrs, themeColors);
    if (tc) color = tc;
  }
  let style = "solid";
  if (val === "double" || val === "triple") style = "double";
  else if (val.includes("dotted") || val === "dot") style = "dotted";
  else if (val.includes("dash")) style = "dashed";
  const widthCss = style === "double" ? `${Math.max(3, px)}px` : `${px}px`;
  return { none: false, css: `${widthCss} ${style} ${color}` };
}

function resolveWordShdBg(shdAttrs, themeColors) {
  if (!shdAttrs) return "";
  const a = " " + shdAttrs;
  const val = ooxmlGetAttr(a, "w:val").toLowerCase();
  if (val === "nil") return "";
  const fill = ooxmlGetAttr(a, "w:fill").toUpperCase();
  if (/^[0-9A-Fa-f]{6}$/.test(fill) && fill !== "FFFFFF") {
    return `#${fill}`;
  }
  const normalized = a
    .replace(/w:themeFill=/gi, "w:themeColor=")
    .replace(/w:themeFillTint=/gi, "w:themeTint=")
    .replace(/w:themeFillShade=/gi, "w:themeShade=");
  const tc = resolveWordThemeColor(normalized, themeColors);
  return tc && tc !== "#FFFFFF" ? tc : "";
}

function parseWordRPr(rPrXml, themeOrColors) {
  const out = {};
  if (!rPrXml) return out;
  const theme = (themeOrColors && themeOrColors.colors) ? themeOrColors : null;
  const themeColors = theme ? theme.colors : (themeOrColors || DEFAULT_OFFICE_THEME_COLORS);

  if (isWordToggleOn(rPrXml, "w:b")) out.bold = true;
  else if (isWordToggleExplicitOff(rPrXml, "w:b")) out.bold = false;
  if (isWordToggleOn(rPrXml, "w:i")) out.italic = true;
  else if (isWordToggleExplicitOff(rPrXml, "w:i")) out.italic = false;
  if (isWordToggleOn(rPrXml, "w:u")) {
    out.underline = true;
    const uM = rPrXml.match(/<w:u\s+[^>]*w:val="([^"]+)"/i);
    if (uM) {
      const uv = uM[1].toLowerCase();
      if (uv === "double") out.underlineStyle = "double";
      else if (uv.includes("wave")) out.underlineStyle = "wavy";
      else if (uv.includes("dot")) out.underlineStyle = "dotted";
      else if (uv.includes("dash")) out.underlineStyle = "dashed";
    }
  } else if (isWordToggleExplicitOff(rPrXml, "w:u")) {
    out.underline = false;
  }
  if (isWordToggleOn(rPrXml, "w:dstrike")) {
    out.strike = true;
    out.dstrike = true;
  } else if (isWordToggleOn(rPrXml, "w:strike")) {
    out.strike = true;
  }
  if (isWordToggleOn(rPrXml, "w:caps")) out.allCaps = true;
  if (isWordToggleOn(rPrXml, "w:smallCaps")) out.smallCaps = true;

  const spcM = rPrXml.match(/<w:spacing\s+[^>]*w:val="(-?\d+)"/i);
  if (spcM) {
    const pt = Math.round((Number(spcM[1]) / 20) * 10) / 10;
    if (Math.abs(pt) >= 0.2 && Math.abs(pt) <= 30) out.letterSpacingPt = pt;
  }

  const szM = rPrXml.match(/<w:sz\s+[^>]*w:val="(\d+)"/i);
  if (szM) out.fontSizePt = Number(szM[1]) / 2;

  const fontsM = rPrXml.match(/<w:rFonts\s+([^>]+?)\/?>/i);
  if (fontsM) {
    const fAttrs = " " + fontsM[1];
    let ea = ooxmlGetAttr(fAttrs, "w:eastAsia");
    let asc = ooxmlGetAttr(fAttrs, "w:ascii") || ooxmlGetAttr(fAttrs, "w:hAnsi");
    const eaTheme = ooxmlGetAttr(fAttrs, "w:eastAsiaTheme");
    const ascTheme = ooxmlGetAttr(fAttrs, "w:asciiTheme") || ooxmlGetAttr(fAttrs, "w:hAnsiTheme");
    const majLat = theme?.majorFont || "Calibri";
    const minLat = theme?.minorFont || "Calibri";
    const majEa = theme?.eaMajorFont || "DengXian";
    const minEa = theme?.eaMinorFont || "DengXian";
    if (!ea && eaTheme) ea = /major/i.test(eaTheme) ? majEa : minEa;
    if (!asc && ascTheme) asc = /major/i.test(ascTheme) ? majLat : minLat;
    if (ea && /^\+mj/i.test(ea)) ea = majEa;
    else if (ea && /^\+/.test(ea)) ea = minEa;
    if (asc && /^\+mj/i.test(asc)) asc = majLat;
    else if (asc && /^\+/.test(asc)) asc = minLat;
    const families = [asc, ea].filter(Boolean);
    if (families.length > 0) out.fontFamily = resolveOfficeFontCss(families.join(", "));
  }

  const colorM = rPrXml.match(/<w:color\s+([^>]+?)\/?>/i);
  if (colorM) {
    const resolved = resolveWordThemeColor(" " + colorM[1], themeColors);
    if (resolved) out.color = resolved;
  }

  const hlM = rPrXml.match(/<w:highlight\s+[^>]*w:val="([^"]+)"/i);
  if (hlM && WORD_HIGHLIGHT_MAP[hlM[1]]) {
    out.bg = WORD_HIGHLIGHT_MAP[hlM[1]];
  } else {
    const shdM = rPrXml.match(/<w:shd\s+([^>]+?)\/?>/i);
    if (shdM) {
      const shdBg = resolveWordShdBg(shdM[1], themeColors);
      if (shdBg) out.bg = shdBg;
    }
  }

  const vaM = rPrXml.match(/<w:vertAlign\s+[^>]*w:val="(superscript|subscript)"/i);
  if (vaM) out.vertAlign = vaM[1].toLowerCase();

  return out;
}

function parseWordPPr(pPrXml, themeOrColors) {
  const out = {};
  if (!pPrXml) return out;
  const theme = (themeOrColors && themeOrColors.colors) ? themeOrColors : null;
  const themeColors = theme ? theme.colors : (themeOrColors || DEFAULT_OFFICE_THEME_COLORS);

  const styleM = pPrXml.match(/<w:pStyle\s+[^>]*w:val="([^"]+)"/i);
  if (styleM) out.styleId = styleM[1];

  const jcM = pPrXml.match(/<w:jc\s+[^>]*w:val="([^"]+)"/i);
  if (jcM) out.align = mapWordAlign(jcM[1]);

  if (/<w:pageBreakBefore\b(?![^>]*w:val="(?:0|false)")/i.test(pPrXml)) {
    out.pageBreakBefore = true;
  }

  const indM = pPrXml.match(/<w:ind\s+([^>]+?)\/?>/i);
  if (indM) {
    const a = " " + indM[1];
    const flChars = Number(ooxmlGetAttr(a, "w:firstLineChars") || "0");
    const flTwips = Number(ooxmlGetAttr(a, "w:firstLine") || "0");
    const hangTwips = Number(ooxmlGetAttr(a, "w:hanging") || "0");
    const leftChars = Number(ooxmlGetAttr(a, "w:leftChars") || "0");
    const leftTwips = Number(ooxmlGetAttr(a, "w:left") || ooxmlGetAttr(a, "w:start") || "0");
    const rightTwips = Number(ooxmlGetAttr(a, "w:right") || ooxmlGetAttr(a, "w:end") || "0");
    if (flChars > 0) out.textIndent = `${(flChars / 100).toFixed(2)}em`;
    else if (flTwips > 0) out.textIndent = `${(flTwips / 20).toFixed(1)}pt`;
    else if (hangTwips > 0) out.textIndent = `-${(hangTwips / 20).toFixed(1)}pt`;
    if (leftChars > 0) out.marginLeft = `${(leftChars / 100).toFixed(2)}em`;
    else if (leftTwips > 0) out.marginLeft = `${(leftTwips / 20).toFixed(1)}pt`;
    if (rightTwips > 0) out.marginRight = `${(rightTwips / 20).toFixed(1)}pt`;
  }

  const spM = pPrXml.match(/<w:spacing\s+([^>]+?)\/?>/i);
  if (spM) {
    const a = " " + spM[1];
    const before = ooxmlGetAttr(a, "w:before");
    const after = ooxmlGetAttr(a, "w:after");
    const line = ooxmlGetAttr(a, "w:line");
    const lineRule = (ooxmlGetAttr(a, "w:lineRule") || "auto").toLowerCase();
    if (before && Number(before) > 0) out.marginTop = `${Math.min(48, Number(before) / 20).toFixed(1)}pt`;
    if (after !== "" && Number(after) >= 0) out.marginBottom = `${Math.min(48, Number(after) / 20).toFixed(1)}pt`;
    if (line && Number(line) > 0) {
      if (lineRule === "auto") {
        const mult = Math.max(1.05, Math.min(3.2, Number(line) / 240));
        out.lineHeight = mult.toFixed(2);
      } else {
        out.lineHeight = `${Math.max(12, Math.min(64, Number(line) / 20)).toFixed(1)}pt`;
      }
    }
  }

  const shdM = pPrXml.match(/<w:shd\s+([^>]+?)\/?>/i);
  if (shdM) {
    const shdBg = resolveWordShdBg(shdM[1], themeColors);
    if (shdBg) out.bg = shdBg;
  }

  const pBdrEl = ooxmlGetChild(pPrXml, "w:pBdr");
  if (pBdrEl) {
    const bdrs = {};
    for (const side of ["top", "right", "bottom", "left"]) {
      const parsed = parseWordBorderSide(pBdrEl.inner, side, themeColors);
      if (parsed && !parsed.none) bdrs[side] = parsed.css;
    }
    if (Object.keys(bdrs).length > 0) out.borders = bdrs;
  }

  const numPrEl = ooxmlGetChild(pPrXml, "w:numPr");
  if (numPrEl) {
    const numIdM = numPrEl.inner.match(/<w:numId\s+[^>]*w:val="(\d+)"/i);
    const ilvlM = numPrEl.inner.match(/<w:ilvl\s+[^>]*w:val="(\d+)"/i);
    if (numIdM && Number(numIdM[1]) > 0) {
      out.numId = numIdM[1];
      out.ilvl = ilvlM ? Number(ilvlM[1]) : 0;
    }
  }

  const pRPrEl = ooxmlGetChild(pPrXml, "w:rPr");
  if (pRPrEl) out.rPr = parseWordRPr(pRPrEl.inner, theme || themeColors);

  return out;
}

function parseWordTableBordersBlock(bdrXml, themeColors) {
  const out = {};
  if (!bdrXml) return out;
  for (const side of ["top", "right", "bottom", "left", "insideH", "insideV"]) {
    const parsed = parseWordBorderSide(bdrXml, side, themeColors);
    if (parsed) out[side] = parsed;
  }
  return out;
}

function parseWordStylesXml(stylesXml, themeOrColors) {
  const theme = (themeOrColors && themeOrColors.colors) ? themeOrColors : null;
  const themeColors = theme ? theme.colors : (themeOrColors || DEFAULT_OFFICE_THEME_COLORS);
  const styles = new Map();
  const rawTableStyles = new Map();
  let defaultRPr = {};
  let defaultPPr = {};
  if (!stylesXml) return { styles, tableStyles: new Map(), defaultRPr, defaultPPr };

  const body = stylesXml.replace(/^[\s\S]*?<w:styles[^>]*>/, "");
  const docDefEl = ooxmlGetChild(body, "w:docDefaults");
  if (docDefEl) {
    const rDef = ooxmlGetChild(docDefEl.inner, "w:rPrDefault");
    const rPr = rDef ? ooxmlGetChild(rDef.inner, "w:rPr") : null;
    if (rPr) defaultRPr = parseWordRPr(rPr.inner, theme || themeColors);
    const pDef = ooxmlGetChild(docDefEl.inner, "w:pPrDefault");
    const pPr = pDef ? ooxmlGetChild(pDef.inner, "w:pPr") : null;
    if (pPr) defaultPPr = parseWordPPr(pPr.inner, theme || themeColors);
  }

  const styleEls = ooxmlIterDirect(body, new Set(["w:style"]));
  for (const el of styleEls) {
    const styleId = ooxmlGetAttr(el.openTag, "w:styleId");
    if (!styleId) continue;
    const styleType = ooxmlGetAttr(el.openTag, "w:type").toLowerCase();
    const nameEl = ooxmlGetChild(el.inner, "w:name");
    const name = nameEl ? ooxmlGetAttr(nameEl.openTag, "w:val") : "";
    const basedEl = ooxmlGetChild(el.inner, "w:basedOn");
    const basedOn = basedEl ? ooxmlGetAttr(basedEl.openTag, "w:val") : "";
    const pPrEl = ooxmlGetChild(el.inner, "w:pPr");
    const rPrEl = ooxmlGetChild(el.inner, "w:rPr");

    if (styleType === "table") {
      const tblPrEl = ooxmlGetChild(el.inner, "w:tblPr");
      const tblBdrEl = tblPrEl ? ooxmlGetChild(tblPrEl.inner, "w:tblBorders") : null;
      const tcPrEl = ooxmlGetChild(el.inner, "w:tcPr");
      const baseShdM = tcPrEl ? tcPrEl.inner.match(/<w:shd\s+([^>]+?)\/?>/i) : null;
      const baseBg = baseShdM ? resolveWordShdBg(baseShdM[1], themeColors) : "";
      const conds = {};
      for (const cEl of ooxmlIterDirect(el.inner, new Set(["w:tblStylePr"]))) {
        const cType = ooxmlGetAttr(cEl.openTag, "w:type");
        if (!cType) continue;
        const cTcPr = ooxmlGetChild(cEl.inner, "w:tcPr");
        const cRPr = ooxmlGetChild(cEl.inner, "w:rPr");
        const cShdM = cTcPr ? cTcPr.inner.match(/<w:shd\s+([^>]+?)\/?>/i) : null;
        const cBdrEl = cTcPr ? ooxmlGetChild(cTcPr.inner, "w:tcBorders") : null;
        conds[cType] = {
          bg: cShdM ? resolveWordShdBg(cShdM[1], themeColors) : "",
          borders: cBdrEl ? parseWordTableBordersBlock(cBdrEl.inner, themeColors) : null,
          rPr: cRPr ? parseWordRPr(cRPr.inner, theme || themeColors) : {}
        };
      }
      rawTableStyles.set(styleId, {
        id: styleId,
        name,
        basedOn,
        tblBorders: tblBdrEl ? parseWordTableBordersBlock(tblBdrEl.inner, themeColors) : {},
        bg: baseBg,
        rPr: rPrEl ? parseWordRPr(rPrEl.inner, theme || themeColors) : {},
        conds
      });
      continue;
    }

    styles.set(styleId, {
      id: styleId,
      name,
      basedOn,
      pPr: pPrEl ? parseWordPPr(pPrEl.inner, theme || themeColors) : {},
      rPr: rPrEl ? parseWordRPr(rPrEl.inner, theme || themeColors) : {}
    });
  }

  // Resolve paragraph/character basedOn inheritance chain cleanly (including headingTag!)
  const resolved = new Map();
  const resolveOne = (id, depth = 0) => {
    if (resolved.has(id)) return resolved.get(id);
    const st = styles.get(id);
    if (!st || depth > 10) return { id, name: "", headingTag: "p", pPr: { ...defaultPPr }, rPr: { ...defaultRPr } };
    const parent = st.basedOn ? resolveOne(st.basedOn, depth + 1) : { headingTag: "p", pPr: { ...defaultPPr }, rPr: { ...defaultRPr } };
    const ownTag = classifyDocxHeading(st.id, st.name);
    const headingTag = ownTag !== "p" ? ownTag : (parent.headingTag || "p");
    const merged = {
      id: st.id,
      name: st.name || parent.name || "",
      headingTag,
      pPr: { ...parent.pPr, ...st.pPr },
      rPr: { ...parent.rPr, ...st.rPr }
    };
    resolved.set(id, merged);
    return merged;
  };
  for (const id of styles.keys()) resolveOne(id);

  // Resolve table style inheritance chain
  const tableStyles = new Map();
  const resolveTable = (id, depth = 0) => {
    if (tableStyles.has(id)) return tableStyles.get(id);
    const st = rawTableStyles.get(id);
    if (!st || depth > 10) return { id, name: "", tblBorders: {}, bg: "", rPr: {}, conds: {} };
    const parent = st.basedOn ? resolveTable(st.basedOn, depth + 1) : { tblBorders: {}, bg: "", rPr: {}, conds: {} };
    const mergedConds = { ...parent.conds };
    for (const [k, v] of Object.entries(st.conds || {})) {
      const prev = mergedConds[k] || {};
      mergedConds[k] = {
        bg: v.bg || prev.bg || "",
        borders: (prev.borders || v.borders) ? { ...(prev.borders || {}), ...(v.borders || {}) } : null,
        rPr: { ...(prev.rPr || {}), ...(v.rPr || {}) }
      };
    }
    const merged = {
      id: st.id,
      name: st.name || parent.name || "",
      tblBorders: { ...parent.tblBorders, ...st.tblBorders },
      bg: st.bg || parent.bg || "",
      rPr: { ...parent.rPr, ...st.rPr },
      conds: mergedConds
    };
    tableStyles.set(id, merged);
    return merged;
  };
  for (const id of rawTableStyles.keys()) resolveTable(id);

  return { styles: resolved, tableStyles, defaultRPr, defaultPPr };
}

function parseWordNumberingXml(numberingXml) {
  const abstractMap = new Map();
  const numMap = new Map();
  if (!numberingXml) return { numMap, abstractMap };

  const body = numberingXml.replace(/^[\s\S]*?<w:numbering[^>]*>/, "");
  const absEls = ooxmlIterDirect(body, new Set(["w:abstractNum"]));
  for (const abs of absEls) {
    const absId = ooxmlGetAttr(abs.openTag, "w:abstractNumId");
    const lvls = new Map();
    const lvlEls = ooxmlIterDirect(abs.inner, new Set(["w:lvl"]));
    for (const lv of lvlEls) {
      const ilvl = Number(ooxmlGetAttr(lv.openTag, "w:ilvl") || "0");
      const startM = lv.inner.match(/<w:start\s+[^>]*w:val="(\d+)"/i);
      const fmtM = lv.inner.match(/<w:numFmt\s+[^>]*w:val="([^"]+)"/i);
      const txtM = lv.inner.match(/<w:lvlText\s+[^>]*w:val="([^"]*)"/i);
      lvls.set(ilvl, {
        start: startM ? Number(startM[1]) : 1,
        numFmt: fmtM ? fmtM[1] : "bullet",
        lvlText: txtM ? ooxmlUnescape(txtM[1]) : "•"
      });
    }
    abstractMap.set(absId, lvls);
  }

  const numEls = ooxmlIterDirect(body, new Set(["w:num"]));
  for (const nm of numEls) {
    const numId = ooxmlGetAttr(nm.openTag, "w:numId");
    const absM = nm.inner.match(/<w:abstractNumId\s+[^>]*w:val="([^"]+)"/i);
    if (numId && absM) numMap.set(numId, absM[1]);
  }
  return { numMap, abstractMap };
}

function formatListCounter(num, numFmt) {
  const fmt = String(numFmt || "decimal").toLowerCase();
  if (fmt === "bullet" || fmt === "none") return "•";
  if (fmt === "lowerletter") return String.fromCharCode(96 + (((num - 1) % 26) + 1));
  if (fmt === "upperletter") return String.fromCharCode(64 + (((num - 1) % 26) + 1));
  if (fmt === "lowerroman" || fmt === "upperroman") {
    const map = [[1000,"M"],[900,"CM"],[500,"D"],[400,"CD"],[100,"C"],[90,"XC"],[50,"L"],[40,"XL"],[10,"X"],[9,"IX"],[5,"V"],[4,"IV"],[1,"I"]];
    let n = Math.max(1, num), res = "";
    for (const [v, sym] of map) { while (n >= v) { res += sym; n -= v; } }
    return fmt === "lowerroman" ? res.toLowerCase() : res;
  }
  if (fmt.includes("chinese") || fmt.includes("ideograph")) {
    const cn = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九", "十"];
    if (num <= 10) return cn[num] || String(num);
    if (num < 20) return `十${cn[num - 10]}`;
    if (num < 100) return `${cn[Math.floor(num / 10)]}十${num % 10 ? cn[num % 10] : ""}`;
  }
  return String(num);
}

function computeNextListMarker(numId, ilvl, numbering, counterState) {
  const absId = numbering.numMap.get(numId);
  const lvls = absId ? numbering.abstractMap.get(absId) : null;
  const spec = lvls?.get(ilvl) || { start: 1, numFmt: "bullet", lvlText: "•" };
  if (spec.numFmt === "bullet") {
    const glyphs = ["•", "◦", "▪"];
    return glyphs[ilvl % glyphs.length];
  }
  if (spec.numFmt === "none") return "";

  if (!counterState.has(numId)) counterState.set(numId, new Map());
  const numCounters = counterState.get(numId);
  // Reset deeper levels
  for (const k of Array.from(numCounters.keys())) {
    if (k > ilvl) numCounters.delete(k);
  }
  const nextVal = numCounters.has(ilvl) ? (numCounters.get(ilvl) + 1) : (spec.start || 1);
  numCounters.set(ilvl, nextVal);

  let marker = spec.lvlText || `%${ilvl + 1}.`;
  for (let lv = 0; lv <= ilvl; lv++) {
    const lvSpec = lvls?.get(lv) || spec;
    const val = numCounters.get(lv) ?? (lvSpec.start || 1);
    marker = marker.replace(new RegExp(`%${lv + 1}`, "g"), formatListCounter(val, lvSpec.numFmt));
  }
  return marker;
}

function classifyDocxHeading(styleId, styleName) {
  const s = `${styleId || ""} ${styleName || ""}`.toLowerCase();
  if (/\b(?:heading\s*1|heading1|title|标题\s*1|标题1)\b/.test(s) || styleId === "1") return "h1";
  if (/\b(?:heading\s*2|heading2|subtitle|标题\s*2|标题2)\b/.test(s) || styleId === "2") return "h2";
  if (/\b(?:heading\s*3|heading3|标题\s*3|标题3)\b/.test(s) || styleId === "3") return "h3";
  if (/\b(?:heading\s*4|heading4|标题\s*4|标题4)\b/.test(s) || styleId === "4") return "h4";
  if (/\b(?:quote|intense\s*quote|引用)\b/.test(s)) return "blockquote";
  return "p";
}

function parseDocxDrawingHtml(drawingXml, ctx) {
  // 1. Check for DrawingML / VML Textbox (<w:txbxContent>) first!
  const txbxMatch = drawingXml.match(/<w:txbxContent\b[^>]*>([\s\S]*?)<\/w:txbxContent>/i);
  if (txbxMatch) {
    const innerHtml = parseDocxBlockStream(txbxMatch[1], ctx, { insideTextbox: true });
    if (!innerHtml.trim()) return "";
    const extM = drawingXml.match(/<wp:extent\s+[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i)
      || drawingXml.match(/<a:ext\s+[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i);
    const wPx = extM ? Math.max(120, Math.min(680, Math.round(Number(extM[1]) / 9525))) : 0;

    const spPrEl = drawingXml.match(/<(?:wps|a|p):spPr\b[^>]*>([\s\S]*?)<\/(?:wps|a|p):spPr>/i);
    const fill = spPrEl ? resolveDrawingFill(spPrEl[1], ctx.theme.colors) : null;
    const stroke = spPrEl ? resolveDrawingStroke(spPrEl[1], ctx.theme.colors) : null;

    const styles = [];
    if (wPx > 0) styles.push(`width:${wPx}px`, "max-width:100%");
    if (fill && fill.kind !== "none" && fill.css) styles.push(`background:${fill.css}`);
    if (stroke && !stroke.none) styles.push(`border:${stroke.widthPx}px ${stroke.dash} ${stroke.color}`);
    else if (stroke && stroke.none) styles.push("border:none");

    const isAnchor = /<wp:anchor\b/i.test(drawingXml);
    let alignCls = "";
    if (isAnchor) {
      const hAlignM = drawingXml.match(/<wp:positionH\b[^>]*>[\s\S]*?<wp:align>(left|right|center)<\/wp:align>/i);
      const wrapFloat = /<wp:wrap(?:Square|Tight|Through)\b/i.test(drawingXml);
      if (hAlignM) {
        const ha = hAlignM[1].toLowerCase();
        if (ha === "left" && wrapFloat) alignCls = " docx-float-left";
        else if (ha === "right" && wrapFloat) alignCls = " docx-float-right";
        else if (ha === "center") alignCls = " docx-block-center";
      }
    }
    return `<div class="docx-textbox${alignCls}" style="${styles.join(";")};">${innerHtml}</div>`;
  }

  // 2. Embedded Picture (<a:blip r:embed="..."> or VML <v:imagedata r:id="...">)
  const embedM = drawingXml.match(/r:embed="([^"]+)"/) || drawingXml.match(/r:id="([^"]+)"/);
  if (!embedM) return "";
  const dataUrl = ctx.mediaMap.get(embedM[1]);
  if (!dataUrl) return "";

  const extM = drawingXml.match(/<wp:extent\s+[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i)
    || drawingXml.match(/<a:ext\s+[^>]*cx="(\d+)"[^>]*cy="(\d+)"/i);
  const wPx = extM ? Math.round(Number(extM[1]) / 9525) : 0;
  const hPx = extM ? Math.round(Number(extM[2]) / 9525) : 0;

  const imgStyles = ["max-width:100%", "height:auto", "border-radius:4px"];
  if (wPx > 0 && wPx < 900) imgStyles.push(`width:${wPx}px`);
  else if (wPx >= 900) imgStyles.push("width:100%");
  if (wPx > 0 && hPx > 0) imgStyles.push(`aspect-ratio:${wPx}/${hPx}`);

  const isAnchor = /<wp:anchor\b/i.test(drawingXml);
  if (isAnchor) {
    const hAlignM = drawingXml.match(/<wp:positionH\b[^>]*>[\s\S]*?<wp:align>(left|right|center)<\/wp:align>/i);
    const posOffM = drawingXml.match(/<wp:positionH\b[^>]*>[\s\S]*?<wp:posOffset>(-?\d+)<\/wp:posOffset>/i);
    const wrapFloat = /<wp:wrap(?:Square|Tight|Through)\b/i.test(drawingXml);
    let posCls = "";
    if (hAlignM) {
      const ha = hAlignM[1].toLowerCase();
      if (ha === "left" && wrapFloat) posCls = "docx-float-left";
      else if (ha === "right" && wrapFloat) posCls = "docx-float-right";
      else if (ha === "center") posCls = "docx-img-center";
    } else if (posOffM && wrapFloat) {
      const offPx = Number(posOffM[1]) / 9525;
      posCls = offPx > 260 ? "docx-float-right" : "docx-float-left";
    }
    if (posCls) {
      return `<span class="docx-anchored-img ${posCls}"><img src="${dataUrl}" alt="文档插图" style="${imgStyles.join(";")};"/></span>`;
    }
  }
  imgStyles.push("vertical-align:middle");
  return `<img src="${dataUrl}" alt="文档插图" style="${imgStyles.join(";")};"/>`;
}

function parseDocxRunHtml(runInner, ctx, inheritedRPr = {}, isHeading = false) {
  const rPrEl = ooxmlGetChild(runInner, "w:rPr");
  const ownRPr = rPrEl ? parseWordRPr(rPrEl.inner, ctx.theme) : {};
  const eff = { ...inheritedRPr, ...ownRPr };

  const parts = [];
  const children = ooxmlIterDirect(
    runInner,
    new Set(["w:t", "w:delText", "w:br", "w:cr", "w:tab", "w:drawing", "w:pict", "w:object", "w:sym", "w:footnoteReference"]),
    new Set(["mc:AlternateContent", "mc:Choice"])
  );

  let hasPageBreak = false;
  for (const ch of children) {
    if (ch.tag === "w:t" || ch.tag === "w:delText") {
      parts.push(ooxmlEscape(ooxmlUnescape(ch.inner)));
    } else if (ch.tag === "w:br") {
      const brType = ooxmlGetAttr(ch.openTag, "w:type").toLowerCase();
      if (brType === "page") {
        hasPageBreak = true;
      } else {
        parts.push("<br/>");
      }
    } else if (ch.tag === "w:cr") {
      parts.push("<br/>");
    } else if (ch.tag === "w:tab") {
      parts.push("&emsp;");
    } else if (ch.tag === "w:sym") {
      const charHex = ooxmlGetAttr(ch.openTag, "w:char");
      if (charHex) parts.push("•");
    } else if (ch.tag === "w:footnoteReference") {
      const fnId = ooxmlGetAttr(ch.openTag, "w:id");
      if (fnId && ctx.footnotes && ctx.footnotes.has(fnId)) {
        if (!ctx.usedFootnoteIds.includes(fnId)) ctx.usedFootnoteIds.push(fnId);
        const fnNum = ctx.usedFootnoteIds.indexOf(fnId) + 1;
        parts.push(`<sup class="word-fn-ref" data-fn-id="${ooxmlEscape(fnId)}">[${fnNum}]</sup>`);
      }
    } else {
      const dHtml = parseDocxDrawingHtml(ch.inner, ctx);
      if (dHtml) parts.push(dHtml);
    }
  }

  let out = parts.join("");
  if (out) {
    const isRichBlock = out.includes("<div class=\"docx-textbox");
    if (!isRichBlock) {
      if (eff.bold && !isHeading) out = `<strong>${out}</strong>`;
      if (eff.italic) out = `<em>${out}</em>`;
      if (eff.underline) {
        out = eff.underlineStyle
          ? `<u style="text-decoration-style:${eff.underlineStyle};">${out}</u>`
          : `<u>${out}</u>`;
      }
      if (eff.strike) {
        out = eff.dstrike
          ? `<del style="text-decoration-style:double;">${out}</del>`
          : `<del>${out}</del>`;
      }
      if (eff.vertAlign === "superscript") out = `<sup>${out}</sup>`;
      else if (eff.vertAlign === "subscript") out = `<sub>${out}</sub>`;

      const styles = [];
      if (eff.color && eff.color !== "#000000") styles.push(`color:${eff.color}`);
      if (eff.bg) styles.push(`background:${eff.bg};padding:0 2px;border-radius:2px`);
      if (eff.fontSizePt && !isHeading && Math.abs(eff.fontSizePt - 10.5) > 0.4 && Math.abs(eff.fontSizePt - 11) > 0.4) {
        styles.push(`font-size:${Math.max(8, Math.min(72, eff.fontSizePt))}pt`);
      }
      if (eff.fontFamily) styles.push(`font-family:${eff.fontFamily}`);
      if (eff.letterSpacingPt) styles.push(`letter-spacing:${eff.letterSpacingPt}pt`);
      if (eff.allCaps) styles.push("text-transform:uppercase");
      else if (eff.smallCaps) styles.push("font-variant:small-caps");
      if (styles.length > 0) out = `<span style="${styles.join(";")};">${out}</span>`;
    }
  }

  return { html: out, hasPageBreak };
}

const DOCX_P_UNWRAP = new Set(["w:sdt", "w:sdtContent", "w:smartTag", "w:customXml", "mc:AlternateContent", "mc:Choice"]);

function parseDocxParagraphRich(pInner, ctx) {
  const pPrEl = ooxmlGetChild(pInner, "w:pPr");
  const ownPPr = pPrEl ? parseWordPPr(pPrEl.inner, ctx.theme) : {};
  const styleObj = ownPPr.styleId ? ctx.styles.get(ownPPr.styleId) : null;
  const effPPr = { ...ctx.defaultPPr, ...(styleObj?.pPr || {}), ...ownPPr };
  const inheritedRPr = { ...ctx.defaultRPr, ...(styleObj?.rPr || {}), ...(ownPPr.rPr || {}) };

  const blockTag = (styleObj && styleObj.headingTag && styleObj.headingTag !== "p")
    ? styleObj.headingTag
    : classifyDocxHeading(ownPPr.styleId, styleObj?.name);
  const isHeading = blockTag.startsWith("h");

  const pieces = [];
  let hasPageBreak = !!effPPr.pageBreakBefore;

  const items = ooxmlIterDirect(pInner, new Set(["w:r", "w:t", "w:hyperlink", "w:ins", "w:del"]), DOCX_P_UNWRAP);
  for (const it of items) {
    if (it.tag === "w:r") {
      const rRes = parseDocxRunHtml(it.inner, ctx, inheritedRPr, isHeading);
      if (rRes.hasPageBreak) hasPageBreak = true;
      if (rRes.html) pieces.push(rRes.html);
    } else if (it.tag === "w:ins" || it.tag === "w:del") {
      const revRuns = ooxmlIterDirect(it.inner, new Set(["w:r"]), DOCX_P_UNWRAP);
      const revHtml = revRuns.map(rr => parseDocxRunHtml(rr.inner, ctx, inheritedRPr, isHeading).html).join("");
      if (revHtml) {
        const author = ooxmlGetAttr(it.openTag, "w:author") || "审阅者";
        const date = ooxmlGetAttr(it.openTag, "w:date") || "";
        if (it.tag === "w:ins") {
          pieces.push(`<ins class="word-rev-ins" data-author="${ooxmlEscape(author)}" data-date="${ooxmlEscape(date)}">${revHtml}</ins>`);
        } else {
          pieces.push(`<del class="word-rev-del" data-author="${ooxmlEscape(author)}" data-date="${ooxmlEscape(date)}">${revHtml}</del>`);
        }
      }
    } else if (it.tag === "w:hyperlink") {
      const rId = ooxmlGetAttr(it.openTag, "r:id");
      const rel = rId ? ctx.rels.get(rId) : null;
      const href = rel?.external ? rel.target : "";
      const linkRuns = ooxmlIterDirect(it.inner, new Set(["w:r"]), DOCX_UNWRAP);
      const linkHtml = linkRuns.map(lr => parseDocxRunHtml(lr.inner, ctx, inheritedRPr, isHeading).html).join("");
      if (linkHtml) {
        if (href && /^(?:https?:\/\/|mailto:)/i.test(href)) {
          pieces.push(`<a href="${ooxmlEscape(href)}" target="_blank" rel="noopener">${linkHtml}</a>`);
        } else {
          pieces.push(linkHtml);
        }
      }
    } else if (it.tag === "w:t") {
      pieces.push(ooxmlEscape(ooxmlUnescape(it.inner)));
    }
  }

  const html = pieces.join("");
  const plainText = html.replace(/<[^>]+>/g, "").trim();
  return { html, plainText, blockTag, effPPr, hasPageBreak };
}

function parseWordTblLook(tblPrXml) {
  const look = { firstRow: true, lastRow: false, firstCol: false, lastCol: false, hBand: true, vBand: false };
  const m = (tblPrXml || "").match(/<w:tblLook\s+([^>]+?)\/?>/i);
  if (!m) return look;
  const a = " " + m[1];
  const hexVal = ooxmlGetAttr(a, "w:val");
  if (hexVal && /^[0-9A-Fa-f]+$/.test(hexVal)) {
    const bits = parseInt(hexVal, 16);
    look.firstRow = !!(bits & 0x0020);
    look.lastRow = !!(bits & 0x0040);
    look.firstCol = !!(bits & 0x0080);
    look.lastCol = !!(bits & 0x0100);
    look.hBand = !(bits & 0x0200);
    look.vBand = !(bits & 0x0400);
  }
  const flag = (name) => ooxmlGetAttr(a, name);
  if (flag("w:firstRow") !== "") look.firstRow = flag("w:firstRow") === "1";
  if (flag("w:lastRow") !== "") look.lastRow = flag("w:lastRow") === "1";
  if (flag("w:firstColumn") !== "") look.firstCol = flag("w:firstColumn") === "1";
  if (flag("w:lastColumn") !== "") look.lastCol = flag("w:lastColumn") === "1";
  if (flag("w:noHBand") !== "") look.hBand = flag("w:noHBand") !== "1";
  if (flag("w:noVBand") !== "") look.vBand = flag("w:noVBand") !== "1";
  return look;
}

function parseDocxTableRich(tblInner, ctx, isNested = false) {
  const tblPrEl = ooxmlGetChild(tblInner, "w:tblPr");
  const tblPr = tblPrEl ? tblPrEl.inner : "";
  const tblGridEl = ooxmlGetChild(tblInner, "w:tblGrid");
  const gridCols = [];
  if (tblGridEl) {
    const colRe = /<w:gridCol\s+[^>]*w:w="(\d+)"/gi;
    let cm;
    while ((cm = colRe.exec(tblGridEl.inner)) !== null) gridCols.push(Number(cm[1]) || 0);
  }

  const tblStyleM = tblPr.match(/<w:tblStyle\s+[^>]*w:val="([^"]+)"/i);
  const tblStyleObj = (tblStyleM && ctx.tableStyles) ? (ctx.tableStyles.get(tblStyleM[1]) || null) : null;
  const tblLook = parseWordTblLook(tblPr);

  const tblBdrEl = ooxmlGetChild(tblPr, "w:tblBorders");
  const directTblBorders = tblBdrEl ? parseWordTableBordersBlock(tblBdrEl.inner, ctx.theme.colors) : {};
  const tblBorders = { ...(tblStyleObj?.tblBorders || {}), ...directTblBorders };

  const isThreeLineHint = tblBorders.insideV?.none && tblBorders.top && !tblBorders.top.none;
  const isBorderless = tblBorders.top?.none && tblBorders.bottom?.none && tblBorders.insideH?.none && tblBorders.insideV?.none;

  const tblJcM = tblPr.match(/<w:jc\s+[^>]*w:val="([^"]+)"/i);
  const tblAlign = mapWordAlign(tblJcM ? tblJcM[1] : "");

  const trEls = ooxmlIterDirect(tblInner, new Set(["w:tr"]), DOCX_UNWRAP);
  if (trEls.length === 0) return "";

  const activeVMerge = [];
  const rowModels = [];
  let maxCols = gridCols.length;
  const fallbackColW = [];

  for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
    const trInner = trEls[rIdx].inner;
    const trPrEl = ooxmlGetChild(trInner, "w:trPr");
    const trPr = trPrEl ? trPrEl.inner : "";
    const isTblHeader = isWordToggleOn(trPr, "w:tblHeader");
    const gridBeforeM = trPr.match(/<w:gridBefore\s+[^>]*w:val="(\d+)"/i);
    const gridBefore = gridBeforeM ? Math.max(0, Number(gridBeforeM[1])) : 0;
    const trHeightM = trPr.match(/<w:trHeight\s+[^>]*w:val="(\d+)"/i);
    const rowHeightPt = trHeightM ? Math.min(260, Math.round((Number(trHeightM[1]) / 20) * 10) / 10) : 0;

    const tcEls = ooxmlIterDirect(trInner, new Set(["w:tc"]), DOCX_UNWRAP);
    const cells = [];
    let colIdx = 0;

    if (gridBefore > 0) {
      cells.push({
        colStart: 0, colspan: gridBefore, rowspan: 1, html: "&nbsp;",
        align: "", vAlign: "middle", bg: "", darkBg: false, borders: null, hasNestedTable: false
      });
      for (let c = 0; c < gridBefore; c++) activeVMerge[c] = null;
      colIdx += gridBefore;
    }

    for (const tcEl of tcEls) {
      const tcInner = tcEl.inner;
      const tcPrEl = ooxmlGetChild(tcInner, "w:tcPr");
      const tcPr = tcPrEl ? tcPrEl.inner : "";

      const spanM = tcPr.match(/<w:gridSpan\s+[^>]*w:val="(\d+)"/i);
      const colspan = spanM ? Math.max(1, Number(spanM[1])) : 1;

      const vMergeM = tcPr.match(/<w:vMerge\b([^>]*)>/i);
      let vMergeMode = "none";
      if (vMergeM) vMergeMode = /w:val="restart"/i.test(vMergeM[1] || "") ? "restart" : "continue";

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

      let bg = "";
      let darkBg = false;
      const shdM = tcPr.match(/<w:shd\s+([^>]+?)\/?>/i);
      if (shdM) {
        const resolvedBg = resolveWordShdBg(shdM[1], ctx.theme.colors);
        if (resolvedBg) {
          bg = resolvedBg;
          darkBg = ooxmlColorLuminance(resolvedBg) < 130;
        }
      }

      const vAlignM = tcPr.match(/<w:vAlign\s+[^>]*w:val="(top|center|bottom)"/i);
      const vAlign = vAlignM ? (vAlignM[1].toLowerCase() === "center" ? "middle" : vAlignM[1].toLowerCase()) : "middle";

      const tcBdrEl = ooxmlGetChild(tcPr, "w:tcBorders");
      let cellBorders = null;
      if (tcBdrEl) {
        cellBorders = {};
        for (const side of ["top", "right", "bottom", "left"]) {
          const parsed = parseWordBorderSide(tcBdrEl.inner, side, ctx.theme.colors);
          if (parsed) cellBorders[side] = parsed;
        }
      }

      const textDirM = tcPr.match(/<w:textDirection\s+[^>]*w:val="([^"]+)"/i);
      const isVerticalText = textDirM && /tb|bt/i.test(textDirM[1]);

      const cellBlocks = ooxmlIterDirect(tcInner, new Set(["w:p", "w:tbl"]), DOCX_UNWRAP);
      const renderedBlocks = [];
      let cellAlign = "";
      let hasNestedTable = false;

      for (const cb of cellBlocks) {
        if (cb.tag === "w:tbl") {
          hasNestedTable = true;
          const nestedHtml = parseDocxTableRich(cb.inner, ctx, true);
          if (nestedHtml) renderedBlocks.push({ type: "tbl", html: nestedHtml });
        } else {
          const parsedP = parseDocxParagraphRich(cb.inner, ctx);
          if (!cellAlign && parsedP.effPPr.align) cellAlign = parsedP.effPPr.align;
          if (parsedP.html.trim()) {
            renderedBlocks.push({ type: "p", html: parsedP.html, align: parsedP.effPPr.align });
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
        colStart: colIdx, colspan, rowspan: 1, _lastMergedRow: rIdx,
        html: cellHtml, align: cellAlign, vAlign, bg, darkBg,
        borders: cellBorders, isVerticalText, hasNestedTable
      };
      cells.push(cellObj);
      for (let c = colIdx; c < colIdx + colspan; c++) {
        activeVMerge[c] = vMergeMode === "restart" ? cellObj : null;
      }
      colIdx += colspan;
    }

    if (colIdx > maxCols) maxCols = colIdx;
    rowModels.push({ isTblHeader, rowHeightPt, cells, colCount: colIdx });
  }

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

  // Safe <thead> row boundary so rowspan never crosses <thead> -> <tbody>
  let headerRows = 0;
  while (headerRows < rowModels.length && rowModels[headerRows].isTblHeader) headerRows++;
  if (headerRows === 0 && rowModels.length >= 2) {
    const r0 = rowModels[0];
    if (!r0.cells.some(c => c.rowspan > 1) && !r0.cells.some(c => c.hasNestedTable)) {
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
    if (maxHeaderReach > headerRows) headerRows = maxHeaderReach < rowModels.length ? maxHeaderReach : 0;
  }

  const totalRows = rowModels.length;
  const renderRow = (row, rIdx, isHeaderRow) => {
    const tag = isHeaderRow ? "th" : "td";
    const trStyle = row.rowHeightPt > 0 ? ` style="height:${row.rowHeightPt}pt;"` : "";
    const isFirstRow = rIdx === 0 && (tblLook.firstRow || row.isTblHeader);
    const isLastRow = rIdx === totalRows - 1 && totalRows > 1 && tblLook.lastRow;
    const bodyIdx = tblLook.firstRow ? (rIdx - 1) : rIdx;
    const isBand1 = !isFirstRow && !isLastRow && tblLook.hBand && bodyIdx >= 0 && bodyIdx % 2 === 0;
    const isBand2 = !isFirstRow && !isLastRow && tblLook.hBand && bodyIdx >= 0 && bodyIdx % 2 === 1;

    const tds = row.cells.map(c => {
      const attrs = [];
      if (c.colspan > 1) attrs.push(`colspan="${c.colspan}"`);
      if (c.rowspan > 1) attrs.push(`rowspan="${c.rowspan}"`);

      let styleBg = tblStyleObj?.bg || "";
      let styleRPr = { ...(tblStyleObj?.rPr || {}) };
      let condBorders = {};
      if (tblStyleObj?.conds) {
        const layers = [];
        if (isBand1 && tblStyleObj.conds.band1Horz) layers.push(tblStyleObj.conds.band1Horz);
        if (isBand2 && tblStyleObj.conds.band2Horz) layers.push(tblStyleObj.conds.band2Horz);
        if (tblLook.firstCol && c.colStart === 0 && tblStyleObj.conds.firstCol) layers.push(tblStyleObj.conds.firstCol);
        if (tblLook.lastCol && c.colStart + c.colspan >= maxCols && tblStyleObj.conds.lastCol) layers.push(tblStyleObj.conds.lastCol);
        if (isLastRow && tblStyleObj.conds.lastRow) layers.push(tblStyleObj.conds.lastRow);
        if (isFirstRow && tblStyleObj.conds.firstRow) layers.push(tblStyleObj.conds.firstRow);
        for (const ly of layers) {
          if (ly.bg) styleBg = ly.bg;
          if (ly.rPr) styleRPr = { ...styleRPr, ...ly.rPr };
          if (ly.borders) condBorders = { ...condBorders, ...ly.borders };
        }
      }

      const effBg = c.bg || styleBg;
      const effDark = c.bg ? c.darkBg : (effBg ? ooxmlColorLuminance(effBg) < 130 : false);

      const isTopEdge = rIdx === 0;
      const isBottomEdge = rIdx + c.rowspan >= totalRows;
      const isLeftEdge = c.colStart === 0;
      const isRightEdge = c.colStart + c.colspan >= maxCols;
      const resolveEdgeBorder = (side, isOuter, innerKey) => {
        if (c.borders?.[side]) return c.borders[side];
        if (condBorders[side]) return condBorders[side];
        if (!isOuter && condBorders[innerKey]) return condBorders[innerKey];
        if (isOuter && tblBorders[side]) return tblBorders[side];
        if (!isOuter && tblBorders[innerKey]) return tblBorders[innerKey];
        return null;
      };
      const effBorders = {
        top: resolveEdgeBorder("top", isTopEdge, "insideH"),
        bottom: resolveEdgeBorder("bottom", isBottomEdge, "insideH"),
        left: resolveEdgeBorder("left", isLeftEdge, "insideV"),
        right: resolveEdgeBorder("right", isRightEdge, "insideV")
      };

      const styles = [];
      if (c.align) styles.push(`text-align:${c.align}`);
      if (c.vAlign && c.vAlign !== "middle") styles.push(`vertical-align:${c.vAlign}`);
      if (effBg) styles.push(`background:${effBg}`);
      if (styleRPr.color) styles.push(`color:${styleRPr.color}`);
      else if (effDark) styles.push("color:#ffffff");
      if (styleRPr.bold) styles.push("font-weight:700");
      if (styleRPr.italic) styles.push("font-style:italic");
      if (c.isVerticalText) styles.push("writing-mode:vertical-rl");
      for (const side of ["top", "right", "bottom", "left"]) {
        if (effBorders[side]) styles.push(`border-${side}:${effBorders[side].css}`);
      }
      if (styles.length) attrs.push(`style="${styles.join(";")};"`);
      const attrStr = attrs.length ? " " + attrs.join(" ") : "";
      return `<${tag}${attrStr}>${c.html}</${tag}>`;
    }).join("");
    return `<tr${trStyle}>${tds}</tr>`;
  };

  const cls = ["docx-table"];
  if (isThreeLineHint) cls.push("three-line-table");
  if (isBorderless) cls.push("docx-borderless-table");
  if (isNested) cls.push("docx-nested-table");
  if (!isNested && maxCols >= 7) cls.push("docx-wide-table");
  if (colgroupHtml) cls.push("docx-has-colgroup");

  const tblStyle = [];
  if (tblAlign === "center") tblStyle.push("margin-left:auto", "margin-right:auto");
  else if (tblAlign === "right") tblStyle.push("margin-left:auto");
  if (tblBorders.top && !tblBorders.top.none) tblStyle.push(`border-top:${tblBorders.top.css}`);
  if (tblBorders.bottom && !tblBorders.bottom.none) tblStyle.push(`border-bottom:${tblBorders.bottom.css}`);

  const tblStyleAttr = tblStyle.length ? ` style="${tblStyle.join(";")};"` : "";
  let tableHtml = `<table class="${cls.join(" ")}" data-cols="${maxCols}"${tblStyleAttr}>${colgroupHtml}`;
  if (headerRows > 0) {
    tableHtml += `<thead>${rowModels.slice(0, headerRows).map((r, i) => renderRow(r, i, true)).join("")}</thead>`;
    tableHtml += `<tbody>${rowModels.slice(headerRows).map((r, i) => renderRow(r, headerRows + i, false)).join("")}</tbody>`;
  } else {
    tableHtml += `<tbody>${rowModels.map((r, i) => renderRow(r, i, false)).join("")}</tbody>`;
  }
  tableHtml += `</table>`;
  return isNested ? tableHtml : `<div class="docx-table-wrap">${tableHtml}</div>`;
}

function parseDocxBlockStream(xmlFragment, ctx, opts = {}) {
  const blocks = ooxmlIterDirect(xmlFragment, new Set(["w:p", "w:tbl"]), DOCX_UNWRAP);
  const htmlParts = [];

  for (const blk of blocks) {
    if (blk.tag === "w:tbl") {
      const tblHtml = parseDocxTableRich(blk.inner, ctx, !!opts.insideTextbox);
      if (tblHtml) htmlParts.push(tblHtml);
      continue;
    }

    const p = parseDocxParagraphRich(blk.inner, ctx);
    if (p.hasPageBreak && !opts.insideTextbox) {
      htmlParts.push(`<hr class="word-page-break" data-page-break="1" />`);
    }
    if (!p.html.trim()) continue;

    // Pure textbox block shouldn't be double-wrapped in <p>
    if (p.html.trim().startsWith("<div class=\"docx-textbox") && p.html.trim().endsWith("</div>") && !p.plainText.replace(/./g, "").length) {
      // Check if there is nothing outside the textbox div
      const stripped = p.html.replace(/<div class="docx-textbox[\s\S]*<\/div>/, "").trim();
      if (!stripped) {
        htmlParts.push(p.html);
        continue;
      }
    }

    const eff = p.effPPr;
    const pStyles = [];
    if (eff.align && eff.align !== "left") pStyles.push(`text-align:${eff.align}`);
    if (eff.textIndent && p.blockTag === "p" && !eff.numId) pStyles.push(`text-indent:${eff.textIndent}`);
    if (eff.marginLeft) pStyles.push(`margin-left:${eff.marginLeft}`);
    if (eff.marginRight) pStyles.push(`margin-right:${eff.marginRight}`);
    if (eff.marginTop) pStyles.push(`margin-top:${eff.marginTop}`);
    if (eff.marginBottom) pStyles.push(`margin-bottom:${eff.marginBottom}`);
    if (eff.lineHeight) pStyles.push(`line-height:${eff.lineHeight}`);
    if (eff.bg) pStyles.push(`background:${eff.bg};padding:6px 10px;border-radius:4px`);
    if (eff.borders) {
      for (const [side, css] of Object.entries(eff.borders)) {
        pStyles.push(`border-${side}:${css}`);
      }
      if (eff.borders.bottom && !eff.borders.top && !eff.borders.left && !eff.borders.right) {
        pStyles.push("padding-bottom:6px");
      } else {
        pStyles.push("padding:6px 10px");
      }
    }

    let content = p.html;
    if (eff.numId && !p.blockTag.startsWith("h")) {
      const marker = computeNextListMarker(eff.numId, eff.ilvl || 0, ctx.numbering, ctx.listCounters);
      if (marker) {
        content = `<span class="docx-list-marker">${ooxmlEscape(marker)}</span> ${content}`;
      }
      if (!eff.marginLeft && (eff.ilvl || 0) > 0) {
        pStyles.push(`margin-left:${((eff.ilvl || 0) * 1.5).toFixed(1)}em`);
      }
    }

    const styleAttr = pStyles.length ? ` style="${pStyles.join(";")};"` : "";
    const tag = p.blockTag;
    htmlParts.push(`<${tag}${styleAttr}>${content}</${tag}>`);
  }
  return htmlParts.join("\n");
}

function parseDocxPageSetup(bodyXml) {
  const sectM = bodyXml.match(/<w:sectPr\b[^>]*>([\s\S]*?)<\/w:sectPr>/i);
  if (!sectM) return null;
  const sect = sectM[1];
  const pgSzM = sect.match(/<w:pgSz\s+([^>]+?)\/?>/i);
  const pgMarM = sect.match(/<w:pgMar\s+([^>]+?)\/?>/i);
  const colsM = sect.match(/<w:cols\s+([^>]+?)\/?>/i);
  let orientation = "portrait";
  let paperSize = "a4";
  if (pgSzM) {
    const a = " " + pgSzM[1];
    const w = Number(ooxmlGetAttr(a, "w:w") || "11906");
    const h = Number(ooxmlGetAttr(a, "w:h") || "16838");
    const orient = ooxmlGetAttr(a, "w:orient").toLowerCase();
    if (orient === "landscape" || w > h) orientation = "landscape";
    const shortEdge = Math.min(w, h);
    const longEdge = Math.max(w, h);
    if (shortEdge >= 16000) paperSize = "a3";
    else if (Math.abs(shortEdge - 12240) < 300 && Math.abs(longEdge - 15840) < 300) paperSize = "letter";
    else if (shortEdge <= 10800) paperSize = "b5";
  }
  let margin = "normal";
  if (pgMarM) {
    const a = " " + pgMarM[1];
    const left = Number(ooxmlGetAttr(a, "w:left") || "1440");
    const top = Number(ooxmlGetAttr(a, "w:top") || "1440");
    if (Math.abs(top - 2098) < 120 && Math.abs(left - 1587) < 120) margin = "gbt9704";
    else if (left <= 900) margin = "narrow";
    else if (left >= 1800) margin = "wide";
  }
  const columns = colsM ? Math.max(1, Math.min(3, parseInt(ooxmlGetAttr(" " + colsM[1], "w:num") || "1", 10) || 1)) : 1;
  const hdrRef = sect.match(/<w:headerReference\s+[^>]*w:type="default"[^>]*r:id="([^"]+)"/i)
    || sect.match(/<w:headerReference\s+[^>]*r:id="([^"]+)"/i);
  const ftrRef = sect.match(/<w:footerReference\s+[^>]*w:type="default"[^>]*r:id="([^"]+)"/i)
    || sect.match(/<w:footerReference\s+[^>]*r:id="([^"]+)"/i);
  return {
    orientation,
    paperSize,
    margin,
    columns,
    headerRId: hdrRef ? hdrRef[1] : "",
    footerRId: ftrRef ? ftrRef[1] : ""
  };
}

function parseDocxFootnotesXml(fnXml) {
  const map = new Map();
  if (!fnXml) return map;
  const body = fnXml.replace(/^[\s\S]*?<w:footnotes[^>]*>/, "");
  for (const el of ooxmlIterDirect(body, new Set(["w:footnote"]))) {
    const id = ooxmlGetAttr(el.openTag, "w:id");
    const fnType = ooxmlGetAttr(el.openTag, "w:type").toLowerCase();
    if (!id || Number(id) < 1 || fnType === "separator" || fnType === "continuationseparator") continue;
    const texts = [];
    const tRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>/gi;
    let m;
    while ((m = tRe.exec(el.inner)) !== null) texts.push(ooxmlUnescape(m[1]));
    const clean = texts.join("").trim();
    if (clean) map.set(id, clean);
  }
  return map;
}

export async function importDocxRich(zip) {
  const xml = zip.getText("word/document.xml");
  if (!xml) throw new Error("未找到 word/document.xml");

  const theme = parseOoxmlTheme(zip.getText("word/theme/theme1.xml"));
  const { styles, tableStyles, defaultRPr, defaultPPr } = parseWordStylesXml(zip.getText("word/styles.xml"), theme);
  const numbering = parseWordNumberingXml(zip.getText("word/numbering.xml"));
  const rels = ooxmlParseRels(zip.getText("word/_rels/document.xml.rels"), "word");
  const footnotes = parseDocxFootnotesXml(zip.getText("word/footnotes.xml"));

  const mediaMap = new Map();
  for (const [rId, rel] of rels.entries()) {
    if (rel.external) continue;
    if (zip.has(rel.fullPath) && /\.(png|jpe?g|gif|webp|svg|bmp)$/i.test(rel.fullPath)) {
      const b = zip.getBytes(rel.fullPath);
      if (b && b.length > 0 && b.length < 6 * 1024 * 1024) {
        const url = ooxmlBytesToDataUrl(b, rel.fullPath.split(".").pop());
        if (url) mediaMap.set(rId, url);
      }
    }
  }

  const ctx = {
    theme, styles, tableStyles, defaultRPr, defaultPPr, numbering, rels, mediaMap,
    footnotes, usedFootnoteIds: [], listCounters: new Map()
  };
  const bodyEl = ooxmlGetChild(xml.replace(/^[\s\S]*?<w:document[^>]*>/, ""), "w:body");
  const bodyXml = bodyEl ? bodyEl.inner : xml;
  const pageSetup = parseDocxPageSetup(bodyXml);

  let headerHtml = "";
  let footerHtml = "";
  if (pageSetup?.headerRId && rels.has(pageSetup.headerRId)) {
    const hPath = rels.get(pageSetup.headerRId).fullPath;
    const hXml = zip.getText(hPath);
    if (hXml) {
      const hInner = hXml.replace(/^[\s\S]*?<w:hdr[^>]*>/, "").replace(/<\/w:hdr>[\s\S]*$/, "");
      headerHtml = parseDocxBlockStream(hInner, { ...ctx, listCounters: new Map() }, { insideTextbox: true }).trim();
    }
  }
  if (pageSetup?.footerRId && rels.has(pageSetup.footerRId)) {
    const fPath = rels.get(pageSetup.footerRId).fullPath;
    const fXml = zip.getText(fPath);
    if (fXml) {
      const fInner = fXml.replace(/^[\s\S]*?<w:ftr[^>]*>/, "").replace(/<\/w:ftr>[\s\S]*$/, "");
      footerHtml = parseDocxBlockStream(fInner, { ...ctx, listCounters: new Map() }, { insideTextbox: true }).trim();
    }
  }

  const mainHtml = parseDocxBlockStream(bodyXml, ctx) || "<p></p>";
  const parts = [];
  if (headerHtml) parts.push(`<header class="docx-running-header" contenteditable="false">${headerHtml}</header>`);
  parts.push(mainHtml);
  if (ctx.usedFootnoteIds.length > 0) {
    const fnLis = ctx.usedFootnoteIds.map((fnId, idx) =>
      `<li data-fn-id="${ooxmlEscape(fnId)}"><span class="word-fn-num">[${idx + 1}]</span> ${ooxmlEscape(footnotes.get(fnId) || "")}</li>`
    ).join("");
    parts.push(`<section class="word-footnotes"><hr class="word-fn-sep"/><ol>${fnLis}</ol></section>`);
  }
  if (footerHtml) parts.push(`<footer class="docx-running-footer" contenteditable="false">${footerHtml}</footer>`);

  return {
    html: parts.join("\n"),
    pageSetup,
    headerHtml,
    footerHtml
  };
}

/* ---------- High-Fidelity Strict ECMA-376 Word (.docx) Exporter ---------- */
function docxCssColorToHex(raw) {
  const s = String(raw || "").trim();
  if (!s || s === "transparent" || s === "inherit" || s === "initial") return "";
  const hex6 = s.match(/^#([0-9A-Fa-f]{6})$/);
  if (hex6) return hex6[1].toUpperCase();
  const hex3 = s.match(/^#([0-9A-Fa-f]{3})$/);
  if (hex3) return hex3[1].split("").map(c => c + c).join("").toUpperCase();
  const rgb = s.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/i);
  if (rgb) {
    if (rgb[4] !== undefined && Number(rgb[4]) === 0) return "";
    const toH = (v) => Math.max(0, Math.min(255, Number(v))).toString(16).padStart(2, "0").toUpperCase();
    return `${toH(rgb[1])}${toH(rgb[2])}${toH(rgb[3])}`;
  }
  return "";
}

function docxDataUrlToBytes(dataUrl) {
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

function docxParseFontSizePt(fontSizeStr) {
  const s = String(fontSizeStr || "").trim().toLowerCase();
  if (!s) return 0;
  const mPt = s.match(/^([\d.]+)pt$/);
  if (mPt) return Number(mPt[1]);
  const mPx = s.match(/^([\d.]+)px$/);
  if (mPx) return Math.round((Number(mPx[1]) * 0.75) * 2) / 2;
  return 0;
}

function docxParseLenPt(lenStr) {
  const s = String(lenStr || "").trim().toLowerCase();
  if (!s) return 0;
  const mPt = s.match(/^(-?[\d.]+)pt$/);
  if (mPt) return Number(mPt[1]);
  const mPx = s.match(/^(-?[\d.]+)px$/);
  if (mPx) return Math.round(Number(mPx[1]) * 0.75 * 10) / 10;
  const mEm = s.match(/^(-?[\d.]+)em$/);
  if (mEm) return Math.round(Number(mEm[1]) * 12 * 10) / 10;
  const mCm = s.match(/^(-?[\d.]+)cm$/);
  if (mCm) return Math.round(Number(mCm[1]) * 28.3465 * 10) / 10;
  return 0;
}

function docxParseCssBorder(cssStr) {
  const s = String(cssStr || "").trim();
  if (!s || /\bnone\b/i.test(s) || /^0(?:px|pt)?\b/.test(s)) return null;
  const pxM = s.match(/([\d.]+)px/i);
  const ptM = s.match(/([\d.]+)pt/i);
  const pt = ptM ? Number(ptM[1]) : (pxM ? Number(pxM[1]) * 0.75 : 0.75);
  const sz = Math.max(4, Math.min(48, Math.round(pt * 8)));
  let val = "single";
  if (/double/i.test(s)) val = "double";
  else if (/dotted/i.test(s)) val = "dotted";
  else if (/dashed/i.test(s)) val = "dashed";
  const colM = s.match(/#[0-9a-f]{3,6}|rgba?\([^)]+\)/i);
  const color = docxCssColorToHex(colM ? colM[0] : "") || "CBD5E1";
  return { val, sz, color };
}

function docxCollectRunsFromNode(node, inherited = {}, runs = []) {
  if (!node) return runs;
  if (node.nodeType === 3) {
    const txt = node.nodeValue || "";
    if (txt) runs.push({ ...inherited, text: txt });
    return runs;
  }
  if (node.nodeType !== 1) return runs;
  const tag = node.tagName.toLowerCase();
  if (tag === "br") {
    runs.push({ ...inherited, br: true });
    return runs;
  }
  if (tag === "sup" && node.classList?.contains("word-fn-ref")) {
    const fnId = node.getAttribute("data-fn-id") || node.dataset?.fnId || "";
    if (fnId) {
      runs.push({ footnoteId: fnId });
      return runs;
    }
  }
  if (tag === "img") {
    const src = node.getAttribute("src") || "";
    if (src.startsWith("data:image/")) {
      const wStyle = parseFloat(node.style?.width || "0") || node.naturalWidth || node.width || 360;
      const hStyle = parseFloat(node.style?.height || "0") || (node.naturalWidth && node.naturalHeight ? Math.round(wStyle * (node.naturalHeight / node.naturalWidth)) : 220);
      runs.push({ imgUrl: src, widthPx: Math.max(24, Math.min(620, Math.round(wStyle))), heightPx: Math.max(24, Math.min(800, Math.round(hStyle))), alt: node.getAttribute("alt") || "图片" });
    }
    return runs;
  }
  if (tag === "button" || node.classList?.contains("img-card-bar") || node.classList?.contains("docx-list-marker") || node.classList?.contains("word-bookmark-pill")) {
    return runs;
  }

  const next = { ...inherited };
  if (tag === "ins" && node.classList?.contains("word-rev-ins")) {
    next.revType = "ins";
    next.revAuthor = node.getAttribute("data-author") || "AirOffice";
    next.revDate = node.getAttribute("data-date") || "";
  } else if (tag === "del" && node.classList?.contains("word-rev-del")) {
    next.revType = "del";
    next.revAuthor = node.getAttribute("data-author") || "AirOffice";
    next.revDate = node.getAttribute("data-date") || "";
  }
  if (tag === "strong" || tag === "b") next.bold = true;
  if (tag === "em" || tag === "i") next.italic = true;
  if (tag === "u") next.underline = true;
  if ((tag === "del" && !node.classList?.contains("word-rev-del")) || tag === "s" || tag === "strike") next.strike = true;
  if (tag === "sup") next.vertAlign = "superscript";
  if (tag === "sub") next.vertAlign = "subscript";
  if (tag === "code") {
    next.fontFamily = "Consolas";
    next.bg = next.bg || "F3F4F6";
  }
  if (tag === "mark") next.bg = next.bg || "FFF59D";
  if (tag === "a") {
    const href = node.getAttribute("href") || "";
    if (/^(?:https?:\/\/|mailto:)/i.test(href)) {
      next.href = href;
      next.color = next.color || "2563EB";
      next.underline = true;
    }
  }
  const st = node.style;
  if (st) {
    if (st.fontWeight === "bold" || Number(st.fontWeight) >= 600) next.bold = true;
    if (st.fontStyle === "italic") next.italic = true;
    const td = `${st.textDecoration || ""} ${st.textDecorationLine || ""}`;
    if (td.includes("underline")) next.underline = true;
    if (td.includes("line-through")) next.strike = true;
    const tds = (st.textDecorationStyle || "").toLowerCase();
    if (tds && tds !== "solid") {
      if (next.underline) next.underlineStyle = tds;
      if (next.strike && tds === "double") next.dstrike = true;
    }
    if ((st.textTransform || "").toLowerCase() === "uppercase") next.allCaps = true;
    if ((st.fontVariant || "").toLowerCase() === "small-caps") next.smallCaps = true;
    if (st.letterSpacing) {
      const lsPt = docxParseLenPt(st.letterSpacing);
      if (Math.abs(lsPt) >= 0.2) next.letterSpacingPt = lsPt;
    }
    const col = docxCssColorToHex(st.color);
    if (col) next.color = col;
    const bg = docxCssColorToHex(st.backgroundColor || st.background);
    if (bg && bg !== "FFFFFF") next.bg = bg;
    const pt = docxParseFontSizePt(st.fontSize);
    if (pt > 0) next.fontSizePt = pt;
    if (st.fontFamily) {
      const famClean = st.fontFamily.trim();
      if (famClean && !/^(var\(|inherit|initial|unset|sans-serif|serif|monospace|system-ui)/i.test(famClean)) {
        next.fontFamily = famClean;
      }
    }
  }
  for (const child of Array.from(node.childNodes || [])) {
    docxCollectRunsFromNode(child, next, runs);
  }
  return runs;
}

function docxExtractRichTable(tblEl) {
  const directRows = Array.from(tblEl.querySelectorAll(":scope > thead > tr, :scope > tbody > tr, :scope > tr"));
  if (directRows.length === 0) return null;
  const colEls = Array.from(tblEl.querySelectorAll(":scope > colgroup > col"));
  const colWidthsPct = colEls.map(c => parseFloat(c.style?.width || "0") || 0).filter(v => v > 0);
  const isThreeLine = tblEl.classList?.contains("word-three-line") || false;
  const isBorderless = tblEl.classList?.contains("docx-borderless-table") || false;

  const rows = directRows.map((tr) => {
    const isHeader = tr.parentElement?.tagName?.toLowerCase() === "thead";
    const cells = Array.from(tr.querySelectorAll(":scope > th, :scope > td")).map((td) => {
      const colspan = Math.max(1, parseInt(td.getAttribute("colspan") || "1", 10) || 1);
      const rowspan = Math.max(1, parseInt(td.getAttribute("rowspan") || "1", 10) || 1);
      const bg = docxCssColorToHex(td.style?.backgroundColor || td.style?.background);
      const align = (td.style?.textAlign || "").toLowerCase();
      const vAlign = (td.style?.verticalAlign || "").toLowerCase();
      const cellBorders = {};
      for (const side of ["top", "right", "bottom", "left"]) {
        const cap = side[0].toUpperCase() + side.slice(1);
        const parsed = docxParseCssBorder(td.style?.[`border${cap}`]);
        if (parsed) cellBorders[side] = parsed;
      }
      const runs = docxCollectRunsFromNode(td, td.tagName.toLowerCase() === "th" ? { bold: true } : {}, []);
      return {
        colspan,
        rowspan,
        bg,
        align,
        vAlign,
        borders: Object.keys(cellBorders).length > 0 ? cellBorders : null,
        text: (td.textContent || "").trim(),
        runs: runs.length > 0 ? runs : [{ text: (td.textContent || "").trim() }]
      };
    });
    return { isHeader, cells };
  });
  return { type: "table", richTable: { rows, colWidthsPct, isThreeLine, isBorderless } };
}

export function extractRichBlocksFromEditor(editorEl) {
  if (!editorEl) return [];
  const blocks = [];
  const pushPara = (el, type, extra = {}) => {
    const runs = docxCollectRunsFromNode(el, type.startsWith("h") ? { bold: true } : {}, []);
    const hasContent = runs.some(r => r.imgUrl || r.br || r.footnoteId || (r.text && r.text.length > 0));
    if (!hasContent) return;
    const st = el.style || {};
    const align = (st.textAlign || "").toLowerCase();
    const bg = docxCssColorToHex(st.backgroundColor || st.background);
    const bdrBottom = st.borderBottom ? docxCssColorToHex(st.borderBottomColor || (st.borderBottom.match(/#[0-9a-f]{3,6}|rgba?\([^)]+\)/i) || [""])[0]) : "";
    const pBorders = {};
    for (const side of ["top", "right", "bottom", "left"]) {
      const cap = side[0].toUpperCase() + side.slice(1);
      const parsed = docxParseCssBorder(st[`border${cap}`]);
      if (parsed) pBorders[side] = parsed;
    }
    const rawIndent = String(st.textIndent || "").trim();
    const indentEm = rawIndent.match(/^(-?[\d.]+)em$/i);
    const indentPt = rawIndent.match(/^(-?[\d.]+)pt$/i);
    const indentSignedTwips = indentEm ? Math.round(Number(indentEm[1]) * 240) : (indentPt ? Math.round(Number(indentPt[1]) * 20) : 0);
    const firstLineTwips = indentSignedTwips > 0 ? indentSignedTwips : 0;
    const hangingTwips = indentSignedTwips < 0 ? Math.abs(indentSignedTwips) : 0;
    const marginLeftPt = Math.max(0, docxParseLenPt(st.marginLeft || st.paddingLeft));
    const marginRightPt = Math.max(0, docxParseLenPt(st.marginRight));
    const marginTopPt = Math.max(0, docxParseLenPt(st.marginTop));
    const marginBottomPt = Math.max(0, docxParseLenPt(st.marginBottom));
    const lhStr = String(st.lineHeight || "").trim();
    let lineHeight = "";
    if (lhStr && lhStr !== "normal") lineHeight = lhStr;

    blocks.push({
      type,
      runs,
      text: (el.textContent || "").trim(),
      align,
      bg,
      borderBottom: bdrBottom,
      borders: Object.keys(pBorders).length > 0 ? pBorders : null,
      firstLineTwips,
      hangingTwips,
      marginLeftPt,
      marginRightPt,
      marginTopPt,
      marginBottomPt,
      lineHeight,
      ...extra
    });
  };

  const walkList = (listEl, ilvl = 0) => {
    const listKind = listEl.tagName.toLowerCase() === "ol" ? "ol" : "ul";
    for (const li of Array.from(listEl.children || [])) {
      if (li.tagName?.toLowerCase() !== "li") continue;
      // Separate direct text/inline content from nested sublists
      const nestedLists = Array.from(li.children || []).filter(c => c.tagName && /^(ul|ol)$/i.test(c.tagName));
      if (nestedLists.length === 0) {
        pushPara(li, "li", { listKind, ilvl: Math.min(3, ilvl) });
      } else {
        const clone = li.cloneNode(true);
        clone.querySelectorAll(":scope > ul, :scope > ol").forEach(n => n.remove());
        pushPara(clone, "li", { listKind, ilvl: Math.min(3, ilvl) });
        nestedLists.forEach(nl => walkList(nl, ilvl + 1));
      }
    }
  };

  for (const el of Array.from(editorEl.children || [])) {
    if (el.classList?.contains("large-chunk-banner") || el.classList?.contains("docx-running-header") || el.classList?.contains("docx-running-footer")) continue;
    if (el.classList?.contains("word-footnotes")) {
      const items = [];
      el.querySelectorAll("li").forEach((li, idx) => {
        const id = li.getAttribute("data-fn-id") || String(idx + 1);
        const clone = li.cloneNode(true);
        clone.querySelectorAll(".word-fn-num").forEach(s => s.remove());
        const text = (clone.textContent || "").trim();
        if (text) items.push({ id, text });
      });
      if (items.length > 0) blocks.push({ type: "footnotes", items });
      continue;
    }
    const tag = (el.tagName || "").toLowerCase();
    if (el.classList?.contains("word-page-break") || el.dataset?.pageBreak === "1") {
      blocks.push({ type: "pagebreak" });
      continue;
    }
    if (tag === "hr") {
      blocks.push({ type: "hr" });
      continue;
    }
    if (tag === "h1" || tag === "h2" || tag === "h3" || tag === "h4") {
      pushPara(el, tag);
    } else if (tag === "blockquote") {
      pushPara(el, "quote");
    } else if (tag === "pre") {
      blocks.push({ type: "code", text: (el.textContent || "").replace(/\r\n/g, "\n") });
    } else if (tag === "ul" || tag === "ol") {
      walkList(el, 0);
    } else if (tag === "table" || (el.classList?.contains("docx-table-wrap") && el.querySelector(":scope > table"))) {
      const tbl = tag === "table" ? el : el.querySelector(":scope > table");
      const rt = docxExtractRichTable(tbl);
      if (rt) blocks.push(rt);
    } else if (el.classList?.contains("docx-textbox")) {
      const bg = docxCssColorToHex(el.style?.backgroundColor || el.style?.background) || "F8FAFC";
      const innerPs = Array.from(el.querySelectorAll("p, h1, h2, h3, h4, div"));
      if (innerPs.length > 0) {
        innerPs.forEach(p => pushPara(p, "textbox", { bg }));
      } else {
        pushPara(el, "textbox", { bg });
      }
    } else if (tag === "figure" || el.classList?.contains("smart-fig")) {
      const img = el.querySelector("img");
      if (img && (img.getAttribute("src") || "").startsWith("data:image/")) {
        pushPara(el, "p", { align: "center" });
      }
    } else {
      pushPara(el, "p");
    }
  }
  return blocks;
}

export function buildRichDocxFiles(blocks, options = {}) {
  const title = typeof options === "string" ? options : (options.title || "AirOffice Document");
  const pageSetup = (typeof options === "object" && options?.pageSetup) ? options.pageSetup : {};
  const orientation = pageSetup.orientation === "landscape" ? "landscape" : "portrait";
  const paperSize = (pageSetup.paperSize || "a4").toLowerCase();
  const marginMode = pageSetup.margin || "normal";
  const columns = Math.max(1, Math.min(3, parseInt(pageSetup.columns || 1, 10) || 1));
  const headerText = (typeof options === "object" && options?.headerText) ? String(options.headerText).trim() : "";
  const footerText = (typeof options === "object" && options?.footerText) ? String(options.footerText).trim() : "";
  const coverSkipPageNum = !!(typeof options === "object" && options?.coverSkipPageNum);
  const defFontPair = resolveOfficeFontPair(
    (typeof options === "object" && options?.defaultFont) ? options.defaultFont : "DengXian",
    "Calibri",
    "DengXian"
  );
  const usedFonts = new Set([defFontPair.ascii, defFontPair.eastAsia]);

  const PAPER_DIMS = {
    a4: [11906, 16838],
    letter: [12240, 15840],
    a3: [16838, 23811],
    b5: [9979, 14173]
  };
  const [baseW, baseH] = PAPER_DIMS[paperSize] || PAPER_DIMS.a4;
  const pgW = orientation === "landscape" ? baseH : baseW;
  const pgH = orientation === "landscape" ? baseW : baseH;

  let marTop = 1440, marBottom = 1440, marLeft = 1440, marRight = 1440;
  if (marginMode === "narrow") {
    marTop = 720; marBottom = 720; marLeft = 720; marRight = 720;
  } else if (marginMode === "wide") {
    marTop = 1440; marBottom = 1440; marLeft = 1800; marRight = 1800;
  } else if (marginMode === "gbt9704") {
    // GB/T 9704-2012 Official Chinese Document Margins: Top 37mm, Bottom 35mm, Left 28mm, Right 26mm
    marTop = 2098; marBottom = 1984; marLeft = 1587; marRight = 1474;
  }
  const printableTwips = pgW - marLeft - marRight;

  // Collect footnotes from blocks
  const footnoteItems = [];
  const footnoteIdMap = new Map();
  for (const b of (blocks || [])) {
    if (b.type === "footnotes" && Array.isArray(b.items)) {
      for (const it of b.items) {
        const numId = String(footnoteItems.length + 1);
        footnoteIdMap.set(String(it.id), numId);
        footnoteItems.push({ numId, text: it.text || "" });
      }
    }
  }

  const files = [];
  const mediaExts = new Set();
  const docRels = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`,
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
    `<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>`
  ];
  let relSeq = 5;
  let docPrSeq = 1;
  let mediaSeq = 1;
  let revSeq = 1;
  let extraOverrides = "";

  if (footnoteItems.length > 0) {
    const fnRelId = `rId${relSeq++}`;
    docRels.push(`<Relationship Id="${fnRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>`);
    extraOverrides += `<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`;
    const fnEntries = footnoteItems.map(fn =>
      `  <w:footnote w:id="${fn.numId}"><w:p><w:r><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:footnoteRef/><w:t xml:space="preserve"> ${ooxmlEscape(fn.text)}</w:t></w:r></w:p></w:footnote>`
    ).join("\n");
    files.push({
      name: "word/footnotes.xml",
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
${fnEntries}
</w:footnotes>`
    });
  }

  let headerRId = "";
  let footerRId = "";
  if (headerText) {
    headerRId = `rId${relSeq++}`;
    docRels.push(`<Relationship Id="${headerRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>`);
    extraOverrides += `<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`;
    files.push({
      name: "word/header1.xml",
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:color w:val="6B7280"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${ooxmlEscape(headerText)}</w:t></w:r></w:p></w:hdr>`
    });
  }
  if (footerText) {
    footerRId = `rId${relSeq++}`;
    docRels.push(`<Relationship Id="${footerRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>`);
    extraOverrides += `<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`;
    files.push({
      name: "word/footer1.xml",
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="6B7280"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${ooxmlEscape(footerText)}</w:t></w:r></w:p></w:ftr>`
    });
  }

  const normDocxHex = (v) => {
    const s = String(v || "").trim().replace(/^#/, "");
    if (/^[0-9A-Fa-f]{6}$/.test(s)) return s.toUpperCase();
    if (/^[0-9A-Fa-f]{3}$/.test(s)) return (s[0] + s[0] + s[1] + s[1] + s[2] + s[2]).toUpperCase();
    return "";
  };

  const nowIso = new Date().toISOString().replace(/\.\d+Z$/, "Z");

  // Strict ECMA-376 <w:rPr> child ordering: rFonts, b, i, caps, smallCaps, strike, dstrike, color, spacing, sz, szCs, u, shd, vertAlign
  const buildRunXml = (run) => {
    if (run.footnoteId) {
      const mappedId = footnoteIdMap.get(String(run.footnoteId)) || String(run.footnoteId);
      return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${ooxmlEscape(mappedId)}"/></w:r>`;
    }
    const imgSrc = run.imgUrl || run.src;
    if (imgSrc) {
      const img = docxDataUrlToBytes(imgSrc);
      if (!img) return "";
      const rId = `rId${relSeq++}`;
      const mName = `image${mediaSeq++}.${img.ext}`;
      const dpId = docPrSeq++;
      mediaExts.add(img.ext);
      files.push({ name: `word/media/${mName}`, data: img.bytes });
      docRels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${mName}"/>`);
      const cx = Math.min(Math.round((run.widthPx || 320) * 9525), Math.round(printableTwips * 635));
      const cy = Math.max(95250, Math.round((run.heightPx || 200) * 9525));
      return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${dpId}" name="${ooxmlEscape(run.alt || mName)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${dpId}" name="${ooxmlEscape(mName)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    }
    if (run.br) return `<w:r><w:br/></w:r>`;

    let rPr = "";
    if (run.fontFamily) {
      const fp = resolveOfficeFontPair(run.fontFamily, defFontPair.ascii, defFontPair.eastAsia);
      usedFonts.add(fp.ascii);
      usedFonts.add(fp.eastAsia);
      const hintAttr = /[\u4e00-\u9fff]/.test(run.text || "") ? ' w:hint="eastAsia"' : "";
      rPr += `<w:rFonts w:ascii="${ooxmlEscape(fp.ascii)}" w:hAnsi="${ooxmlEscape(fp.hAnsi)}" w:eastAsia="${ooxmlEscape(fp.eastAsia)}" w:cs="${ooxmlEscape(fp.cs)}"${hintAttr}/>`;
    }
    if (run.bold) rPr += `<w:b/>`;
    if (run.italic) rPr += `<w:i/>`;
    if (run.allCaps) rPr += `<w:caps/>`;
    else if (run.smallCaps) rPr += `<w:smallCaps/>`;
    if (run.dstrike) rPr += `<w:dstrike/>`;
    else if (run.strike) rPr += `<w:strike/>`;
    const runColor = normDocxHex(run.color);
    if (runColor) rPr += `<w:color w:val="${runColor}"/>`;
    if (run.letterSpacingPt && Math.abs(run.letterSpacingPt) >= 0.2) {
      rPr += `<w:spacing w:val="${Math.round(run.letterSpacingPt * 20)}"/>`;
    }
    if (run.fontSizePt && run.fontSizePt >= 5 && run.fontSizePt <= 144) {
      const hp = Math.round(run.fontSizePt * 2);
      rPr += `<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`;
    }
    if (run.underline) {
      const uMap = { double: "double", wavy: "wave", dotted: "dotted", dashed: "dash" };
      const uVal = uMap[run.underlineStyle] || "single";
      rPr += `<w:u w:val="${uVal}"/>`;
    }
    const runBg = normDocxHex(run.bg);
    if (runBg) rPr += `<w:shd w:val="clear" w:color="auto" w:fill="${runBg}"/>`;
    const va = run.vertAlign || (run.sup ? "superscript" : (run.sub ? "subscript" : ""));
    if (va === "superscript" || va === "subscript") rPr += `<w:vertAlign w:val="${va}"/>`;

    const rPrXml = rPr ? `<w:rPr>${rPr}</w:rPr>` : "";
    if (run.revType === "ins" || run.revType === "del") {
      const rId = revSeq++;
      const author = ooxmlEscape(run.revAuthor || "AirOffice");
      const rDate = ooxmlEscape(run.revDate || nowIso);
      if (run.revType === "del") {
        return `<w:del w:id="${rId}" w:author="${author}" w:date="${rDate}"><w:r>${rPrXml}<w:delText xml:space="preserve">${ooxmlEscape(run.text || "")}</w:delText></w:r></w:del>`;
      }
      return `<w:ins w:id="${rId}" w:author="${author}" w:date="${rDate}"><w:r>${rPrXml}<w:t xml:space="preserve">${ooxmlEscape(run.text || "")}</w:t></w:r></w:ins>`;
    }

    const runXml = `<w:r>${rPrXml}<w:t xml:space="preserve">${ooxmlEscape(run.text || "")}</w:t></w:r>`;
    if (run.href && /^(?:https?:\/\/|mailto:)/i.test(run.href)) {
      const hRId = `rId${relSeq++}`;
      docRels.push(`<Relationship Id="${hRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${ooxmlEscape(run.href)}" TargetMode="External"/>`);
      return `<w:hyperlink r:id="${hRId}" w:history="1">${runXml}</w:hyperlink>`;
    }
    return runXml;
  };

  const buildTableXml = (b) => {
    const rich = b.richTable || {
      rows: (b.rows || []).map((r, ri) => ({
        isHeader: ri === 0,
        cells: r.map(txt => ({ colspan: 1, rowspan: 1, bg: ri === 0 ? "F3F4F6" : "", align: "", vAlign: "center", text: txt, runs: [{ text: txt, bold: ri === 0 }] }))
      })),
      colWidthsPct: [],
      isThreeLine: b.style === "three-line",
      isBorderless: b.style === "borderless"
    };
    if (!rich.rows || rich.rows.length === 0) return "";

    const grid = [];
    let maxCols = 0;
    for (let r = 0; r < rich.rows.length; r++) {
      if (!grid[r]) grid[r] = [];
      let c = 0;
      for (const cell of rich.rows[r].cells) {
        while (grid[r][c]) c++;
        const cs = Math.max(1, cell.colspan || 1);
        const rs = Math.max(1, cell.rowspan || 1);
        grid[r][c] = { kind: "start", cell, cs, rs };
        for (let cc = 1; cc < cs; cc++) grid[r][c + cc] = { kind: "skip" };
        for (let rr = 1; rr < rs; rr++) {
          if (!grid[r + rr]) grid[r + rr] = [];
          grid[r + rr][c] = { kind: "vCont", cs };
          for (let cc = 1; cc < cs; cc++) grid[r + rr][c + cc] = { kind: "skip" };
        }
        c += cs;
        if (c > maxCols) maxCols = c;
      }
      if (grid[r].length > maxCols) maxCols = grid[r].length;
    }
    if (maxCols === 0) return "";

    const colWidthsTwips = [];
    if (rich.colWidthsPct && rich.colWidthsPct.length === maxCols) {
      const sum = rich.colWidthsPct.reduce((a, v) => a + v, 0) || 100;
      for (let c = 0; c < maxCols; c++) colWidthsTwips.push(Math.max(400, Math.round((rich.colWidthsPct[c] / sum) * printableTwips)));
    } else if (rich.colWidthsPx && rich.colWidthsPx.length === maxCols) {
      const sum = rich.colWidthsPx.reduce((a, v) => a + v, 0) || 1;
      for (let c = 0; c < maxCols; c++) colWidthsTwips.push(Math.max(400, Math.round((rich.colWidthsPx[c] / sum) * printableTwips)));
    } else {
      const each = Math.max(400, Math.floor(printableTwips / maxCols));
      for (let c = 0; c < maxCols; c++) colWidthsTwips.push(each);
    }

    const isBorderless = !!(rich.isBorderless || b.style === "borderless");
    const isThreeLine = !!(rich.isThreeLine || b.style === "three-line");
    let tblBordersXml;
    if (isBorderless) {
      tblBordersXml = `<w:tblBorders><w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`;
    } else if (isThreeLine) {
      tblBordersXml = `<w:tblBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="1F2937"/><w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="12" w:space="0" w:color="1F2937"/><w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/></w:tblBorders>`;
    } else {
      tblBordersXml = `<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/></w:tblBorders>`;
    }

    const tblGridXml = `<w:tblGrid>${colWidthsTwips.map(w => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;
    let rowsXml = "";
    for (let r = 0; r < grid.length; r++) {
      const trPr = rich.rows[r]?.isHeader ? `<w:trPr><w:tblHeader/></w:trPr>` : "";
      let tcsXml = "";
      for (let c = 0; c < maxCols; c++) {
        const slot = grid[r][c];
        if (slot?.kind === "skip") continue;
        if (!slot) {
          tcsXml += `<w:tc><w:tcPr><w:tcW w:w="${colWidthsTwips[c]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
          continue;
        }
        const spanW = colWidthsTwips.slice(c, c + slot.cs).reduce((a, v) => a + v, 0);
        if (slot.kind === "vCont") {
          let tcPr = `<w:tcW w:w="${spanW}" w:type="dxa"/>`;
          if (slot.cs > 1) tcPr += `<w:gridSpan w:val="${slot.cs}"/>`;
          tcPr += `<w:vMerge/>`;
          tcsXml += `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p/></w:tc>`;
          continue;
        }
        const cell = slot.cell;
        let tcPr = `<w:tcW w:w="${spanW}" w:type="dxa"/>`;
        if (slot.cs > 1) tcPr += `<w:gridSpan w:val="${slot.cs}"/>`;
        if (slot.rs > 1) tcPr += `<w:vMerge w:val="restart"/>`;
        if (cell.borders) {
          const bParts = [];
          for (const side of ["top", "left", "bottom", "right"]) {
            const bd = cell.borders[side];
            if (bd) bParts.push(`<w:${side} w:val="${bd.val}" w:sz="${bd.sz}" w:space="0" w:color="${bd.color}"/>`);
          }
          if (bParts.length > 0) tcPr += `<w:tcBorders>${bParts.join("")}</w:tcBorders>`;
        }
        const cellBg = normDocxHex(cell.bg);
        if (cellBg) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${cellBg}"/>`;
        const vaMap = { top: "top", middle: "center", center: "center", bottom: "bottom" };
        if (vaMap[cell.vAlign]) tcPr += `<w:vAlign w:val="${vaMap[cell.vAlign]}"/>`;
        const jcMap = { left: "left", center: "center", right: "right", justify: "both" };
        const pPr = jcMap[cell.align] ? `<w:pPr><w:jc w:val="${jcMap[cell.align]}"/></w:pPr>` : "";
        const cellRuns = (cell.runs && cell.runs.length > 0)
          ? cell.runs
          : [{ text: cell.text || "", bold: !!(cell.bold || cell.isHeader), italic: !!cell.italic, color: cell.color || "", fontSizePt: cell.fontSizePt, fontFamily: cell.fontFamily }];
        const runsXml = cellRuns.map(buildRunXml).join("");
        tcsXml += `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p>${pPr}${runsXml}</w:p></w:tc>`;
      }
      rowsXml += `<w:tr>${trPr}${tcsXml}</w:tr>`;
    }

    return `<w:tbl><w:tblPr><w:tblW w:w="${printableTwips}" w:type="dxa"/>${tblBordersXml}<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar></w:tblPr>${tblGridXml}${rowsXml}</w:tbl>`;
  };

  let bodyXml = "";
  const styleMap = { h1: "Heading1", h2: "Heading2", h3: "Heading3", h4: "Heading4", quote: "Quote" };
  const jcMap = { left: "left", center: "center", right: "right", justify: "both" };

  for (const b of (blocks || [])) {
    if (b.type === "footnotes") continue;
    if (b.type === "pagebreak") {
      bodyXml += `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
      continue;
    }
    if (b.type === "hr") {
      bodyXml += `<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/></w:pBdr><w:spacing w:before="120" w:after="120"/></w:pPr></w:p>`;
      continue;
    }
    if (b.type === "table" || b.type === "rich-table") {
      bodyXml += buildTableXml(b);
      continue;
    }
    if (b.type === "image" && (b.src || b.imgUrl)) {
      const imgRunXml = buildRunXml({ imgUrl: b.src || b.imgUrl, widthPx: b.widthPx, heightPx: b.heightPx, alt: b.caption || b.alt || "" });
      if (imgRunXml) {
        bodyXml += `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${imgRunXml}</w:p>`;
        if (b.caption) {
          bodyXml += `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="6B7280"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${ooxmlEscape(b.caption)}</w:t></w:r></w:p>`;
        }
      }
      continue;
    }
    if (b.type === "code") {
      const codeLines = String(b.text || "").split("\n");
      for (const line of codeLines) {
        bodyXml += `<w:p><w:pPr><w:pBdr><w:left w:val="single" w:sz="12" w:space="8" w:color="94A3B8"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="F5F5F4"/><w:spacing w:before="0" w:after="0" w:line="260" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="Microsoft YaHei"/><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr><w:t xml:space="preserve">${ooxmlEscape(line)}</w:t></w:r></w:p>`;
      }
      continue;
    }

    // Strict ECMA-376 <w:pPr> child order: pStyle, numPr, pBdr, shd, spacing, ind, jc
    let pPr = "";
    if (styleMap[b.type]) pPr += `<w:pStyle w:val="${styleMap[b.type]}"/>`;
    if (b.type === "li" || b.type === "ul" || b.type === "ol") {
      const numId = (b.listKind === "ol" || b.type === "ol") ? 2 : 1;
      const ilvl = Math.max(0, Math.min(3, parseInt(b.ilvl || 0, 10) || 0));
      pPr += `<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
    }
    if (b.type === "textbox") {
      pPr += `<w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="93C5FD"/><w:left w:val="single" w:sz="12" w:space="8" w:color="3B82F6"/><w:bottom w:val="single" w:sz="6" w:space="6" w:color="93C5FD"/><w:right w:val="single" w:sz="6" w:space="6" w:color="93C5FD"/></w:pBdr>`;
    } else if (b.borders) {
      const bParts = [];
      for (const side of ["top", "left", "bottom", "right"]) {
        const bd = b.borders[side];
        if (bd) bParts.push(`<w:${side} w:val="${bd.val}" w:sz="${bd.sz}" w:space="4" w:color="${bd.color}"/>`);
      }
      if (bParts.length > 0) pPr += `<w:pBdr>${bParts.join("")}</w:pBdr>`;
    } else {
      const bBot = normDocxHex(b.borderBottom);
      if (bBot) pPr += `<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="4" w:color="${bBot}"/></w:pBdr>`;
    }
    const bBg = normDocxHex(b.bg);
    if (bBg) {
      pPr += `<w:shd w:val="clear" w:color="auto" w:fill="${bBg}"/>`;
    }
    // Paragraph spacing (before, after, line height)
    const spAttrs = [];
    if (b.marginTopPt > 0) spAttrs.push(`w:before="${Math.round(Math.min(120, b.marginTopPt) * 20)}"`);
    if (b.marginBottomPt > 0) spAttrs.push(`w:after="${Math.round(Math.min(120, b.marginBottomPt) * 20)}"`);
    if (b.lineHeight) {
      const lhPtM = String(b.lineHeight).match(/^([\d.]+)pt$/i);
      const lhNum = parseFloat(b.lineHeight);
      if (lhPtM) {
        spAttrs.push(`w:line="${Math.round(Number(lhPtM[1]) * 20)}"`, `w:lineRule="exact"`);
      } else if (Number.isFinite(lhNum) && lhNum >= 0.8 && lhNum <= 5) {
        spAttrs.push(`w:line="${Math.round(lhNum * 240)}"`, `w:lineRule="auto"`);
      }
    }
    if (spAttrs.length > 0) pPr += `<w:spacing ${spAttrs.join(" ")}/>`;

    // Paragraph indentation (left, right, firstLine or hanging)
    const indAttrs = [];
    if (b.marginLeftPt > 0 && b.type !== "li") indAttrs.push(`w:left="${Math.round(b.marginLeftPt * 20)}"`);
    if (b.marginRightPt > 0) indAttrs.push(`w:right="${Math.round(b.marginRightPt * 20)}"`);
    const firstLineTwips = b.firstLineTwips || (b.indentFirstLinePt ? Math.round(b.indentFirstLinePt * 20) : 0);
    if (firstLineTwips > 0) indAttrs.push(`w:firstLine="${firstLineTwips}"`);
    else if (b.hangingTwips > 0) indAttrs.push(`w:hanging="${b.hangingTwips}"`);
    if (indAttrs.length > 0) pPr += `<w:ind ${indAttrs.join(" ")}/>`;

    if (jcMap[b.align]) pPr += `<w:jc w:val="${jcMap[b.align]}"/>`;

    const pPrXml = pPr ? `<w:pPr>${pPr}</w:pPr>` : "";
    const runs = Array.isArray(b.runs) && b.runs.length > 0
      ? b.runs
      : [{ text: b.text || "", bold: !!(b.bold || (b.type && b.type.startsWith("h"))) }];
    bodyXml += `<w:p>${pPrXml}${runs.map(buildRunXml).join("")}</w:p>`;
  }

  if (!bodyXml) bodyXml = "<w:p/>";

  let sectPr = "";
  if (headerRId) sectPr += `<w:headerReference w:type="default" r:id="${headerRId}"/>`;
  if (footerRId) sectPr += `<w:footerReference w:type="default" r:id="${footerRId}"/>`;
  sectPr += `<w:pgSz w:w="${pgW}" w:h="${pgH}"${orientation === "landscape" ? ' w:orient="landscape"' : ""}/>`;
  sectPr += `<w:pgMar w:top="${marTop}" w:right="${marRight}" w:bottom="${marBottom}" w:left="${marLeft}" w:header="720" w:footer="720" w:gutter="0"/>`;
  if (columns > 1) sectPr += `<w:cols w:num="${columns}" w:space="720"/>`;
  if (coverSkipPageNum) sectPr += `<w:titlePg/>`;

  const mediaDefaults = Array.from(mediaExts).map(ext => {
    const mime = ext === "jpg" ? "image/jpeg" : `image/${ext}`;
    return `<Default Extension="${ext}" ContentType="${mime}"/>`;
  }).join("\n  ");

  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${mediaDefaults}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
  ${extraOverrides}
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`
  });
  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`
  });
  files.push({
    name: "word/_rels/document.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${docRels.join("")}</Relationships>`
  });
  files.push({
    name: "word/styles.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="${ooxmlEscape(defFontPair.ascii)}" w:eastAsia="${ooxmlEscape(defFontPair.eastAsia)}" w:hAnsi="${ooxmlEscape(defFontPair.hAnsi)}" w:cs="${ooxmlEscape(defFontPair.cs)}"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="140" w:line="320" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="280" w:after="160"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="44"/><w:szCs w:val="44"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="100"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="12" w:color="94A3B8"/></w:pBdr><w:ind w:left="360"/></w:pPr><w:rPr><w:i/><w:color w:val="4B5563"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="420"/></w:pPr></w:style>
  <w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>
</w:styles>`
  });
  files.push({
    name: "word/numbering.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="240"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="◦"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="840" w:hanging="240"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="▪"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1260" w:hanging="240"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="3"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1680" w:hanging="240"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="240"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="840" w:hanging="240"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%3."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1260" w:hanging="240"/></w:pPr></w:lvl>
    <w:lvl w:ilvl="3"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="(%4)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1680" w:hanging="240"/></w:pPr></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`
  });
  files.push({
    name: "word/settings.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:zoom w:percent="100"/>
  <w:defaultTabStop w:val="420"/>
  <w:characterSpacingControl w:val="compressPunctuation"/>
  <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>
</w:settings>`
  });
  files.push({
    name: "word/fontTable.xml",
    data: buildOfficeFontTableXml(Array.from(usedFonts))
  });
  files.push({
    name: "docProps/core.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${ooxmlEscape(title)}</dc:title>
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
    name: "word/document.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>${bodyXml}<w:sectPr>${sectPr}</w:sectPr></w:body>
</w:document>`
  });

  return files;
}

