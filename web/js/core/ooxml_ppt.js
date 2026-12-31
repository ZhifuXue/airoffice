/* ==========================================================================
   AirOffice — High-Fidelity PowerPoint (.pptx) OOXML Parser & Exporter
   (ooxml_ppt.js)
   Preserves exact <p:sldSz> dimensions (16:9 / 4:3 / custom), presentation
   slide ordering, theme + slideMaster + slideLayout inheritance (backgrounds &
   placeholder geometry/styles), recursive <p:grpSp> affine transforms,
   <p:sp> preset shapes/fills/gradients/borders/rotations/flips/rich text,
   <p:cxnSp> connectors/arrows, <p:pic> images, <a:tbl> merged tables,
   <c:chart> charts, and speaker notes!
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
  applyExcelTint,
  parseOoxmlTheme,
  parseColorMap,
  resolveDrawingColor,
  resolveDrawingFill,
  resolveDrawingStroke,
  resolveOfficeFontCss,
  resolveOfficeFontPair,
  DEFAULT_OFFICE_THEME_COLORS,
  buildOfficeThemeXml
} from "./ooxml_common.js";
import { parseOoxmlChartXml } from "./ooxml_excel.js";

function getXfrmGeometry(spPrXml) {
  if (!spPrXml) return null;
  const xfrm = ooxmlGetChild(spPrXml, "a:xfrm") || ooxmlGetChild(spPrXml, "p:xfrm");
  if (!xfrm) return null;
  const off = ooxmlGetChild(xfrm.inner, "a:off");
  const ext = ooxmlGetChild(xfrm.inner, "a:ext");
  if (!off || !ext) return null;
  const x = Number(ooxmlGetAttr(off.openTag, "x"));
  const y = Number(ooxmlGetAttr(off.openTag, "y"));
  const cx = Number(ooxmlGetAttr(ext.openTag, "cx"));
  const cy = Number(ooxmlGetAttr(ext.openTag, "cy"));
  if (!Number.isFinite(x) || !Number.isFinite(y) || !Number.isFinite(cx) || !Number.isFinite(cy)) return null;

  const rotRaw = Number(ooxmlGetAttr(xfrm.openTag, "rot") || "0");
  const rotation = Number.isFinite(rotRaw) ? Math.round((rotRaw / 60000) * 10) / 10 : 0;
  const flipH = ooxmlGetAttr(xfrm.openTag, "flipH") === "1";
  const flipV = ooxmlGetAttr(xfrm.openTag, "flipV") === "1";

  const chOff = ooxmlGetChild(xfrm.inner, "a:chOff");
  const chExt = ooxmlGetChild(xfrm.inner, "a:chExt");
  const chOffX = chOff ? Number(ooxmlGetAttr(chOff.openTag, "x") || "0") : 0;
  const chOffY = chOff ? Number(ooxmlGetAttr(chOff.openTag, "y") || "0") : 0;
  const chExtX = chExt ? Number(ooxmlGetAttr(chExt.openTag, "cx") || "0") : 0;
  const chExtY = chExt ? Number(ooxmlGetAttr(chExt.openTag, "cy") || "0") : 0;

  return { x, y, cx, cy, rotation, flipH, flipV, chOffX, chOffY, chExtX, chExtY };
}

function mapGroupBoxToSlide(box, groupTransform, emuToPxX, emuToPxY) {
  let sx = box.x, sy = box.y, scx = box.cx, scy = box.cy;
  if (groupTransform) {
    sx = groupTransform.offX + (sx - groupTransform.chOffX) * groupTransform.scaleX;
    sy = groupTransform.offY + (sy - groupTransform.chOffY) * groupTransform.scaleY;
    scx = scx * groupTransform.scaleX;
    scy = scy * groupTransform.scaleY;
  }
  return {
    x: Math.round(sx * emuToPxX),
    y: Math.round(sy * emuToPxY),
    w: Math.max(2, Math.round(scx * emuToPxX)),
    h: Math.max(2, Math.round(scy * emuToPxY)),
    rotation: box.rotation || 0,
    flipH: !!box.flipH,
    flipV: !!box.flipV
  };
}

function getPlaceholderInfo(spXml) {
  const phM = (spXml || "").match(/<p:ph\b([^>]*)\/?>/i);
  if (!phM) return null;
  const a = " " + phM[1];
  return {
    type: ooxmlGetAttr(a, "type") || "body",
    idx: ooxmlGetAttr(a, "idx") || ""
  };
}

function slicePptXmlRoot(xml) {
  if (!xml) return "";
  const m = xml.match(/<p:(?:sld|sldLayout|sldMaster|notes)\b[^>]*>/i);
  if (!m) return xml;
  return xml.slice(m.index + m[0].length);
}

function resolveOverrideClrMap(xml, inheritedClrMap) {
  if (!xml || !xml.includes("overrideClrMapping")) return inheritedClrMap;
  const ovM = xml.match(/<a:overrideClrMapping\b[^>]*\/?>/i);
  if (!ovM) return inheritedClrMap;
  return parseColorMap(ovM[0]) || inheritedClrMap;
}

function parseSlideTransitionXml(xml) {
  if (!xml || !xml.includes("<p:transition")) return "";
  const trM = xml.match(/<p:transition\b[^>]*>([\s\S]*?)<\/p:transition>/i);
  if (!trM) return "";
  const inner = trM[1];
  if (/<p:push\b/i.test(inner)) return "push";
  if (/<p:zoom\b|<p14:warp\b/i.test(inner)) return "zoom";
  if (/<p:fade\b|<p:dissolve\b|<p:wipe\b|<p:cut\b/i.test(inner)) return "fade";
  return "fade";
}

function indexPlaceholders(xml, themeColors, clrMap) {
  const map = new Map();
  if (!xml) return map;
  const cSld = ooxmlGetChild(slicePptXmlRoot(xml), "p:cSld");
  const spTree = cSld ? ooxmlGetChild(cSld.inner, "p:spTree") : null;
  if (!spTree) return map;

  const sps = ooxmlIterDirect(spTree.inner, new Set(["p:sp"]));
  for (const sp of sps) {
    const ph = getPlaceholderInfo(sp.inner);
    if (!ph) continue;
    const spPr = ooxmlGetChild(sp.inner, "p:spPr");
    const box = spPr ? getXfrmGeometry(spPr.inner) : null;
    const txBody = ooxmlGetChild(sp.inner, "p:txBody");
    let defFontSizePt = 0;
    let defColor = "";
    let defBold = false;
    let defAlign = "";
    if (txBody) {
      const defRPrM = txBody.inner.match(/<a:defRPr\b([^>]*)>([\s\S]*?)<\/a:defRPr>/i)
        || txBody.inner.match(/<a:defRPr\b([^>]*)\/>/i);
      if (defRPrM) {
        const attrs = " " + defRPrM[1];
        const sz = Number(ooxmlGetAttr(attrs, "sz") || "0");
        if (sz > 0) defFontSizePt = sz / 100;
        if (ooxmlGetAttr(attrs, "b") === "1") defBold = true;
        if (defRPrM[2]) {
          const sf = ooxmlGetChild(defRPrM[2], "a:solidFill");
          if (sf) defColor = resolveDrawingColor(sf.inner, themeColors, clrMap);
        }
      }
      const pPrM = txBody.inner.match(/<a:(?:lvl1pPr|pPr)\s+[^>]*algn="([^"]+)"/i);
      if (pPrM) defAlign = mapPptAlign(pPrM[1]);
    }

    const entry = { box, spPrXml: spPr?.inner || "", defFontSizePt, defColor, defBold, defAlign };
    if (ph.idx) map.set(`${ph.type}:${ph.idx}`, entry);
    if (ph.idx && !map.has(`idx:${ph.idx}`)) map.set(`idx:${ph.idx}`, entry);
    if (!map.has(ph.type)) map.set(ph.type, entry);
  }
  return map;
}

function lookupPlaceholder(ph, layoutPhMap, masterPhMap) {
  if (!ph) return null;
  const keys = [];
  if (ph.idx) keys.push(`${ph.type}:${ph.idx}`, `idx:${ph.idx}`);
  keys.push(ph.type);
  if (ph.type === "ctrTitle") keys.push("title");
  if (ph.type === "subTitle") keys.push("body");

  let box = null;
  let spPrXml = "";
  let defFontSizePt = 0;
  let defColor = "";
  let defBold = false;
  let defAlign = "";

  for (const src of [layoutPhMap, masterPhMap]) {
    if (!src) continue;
    for (const k of keys) {
      const hit = src.get(k);
      if (!hit) continue;
      if (!box && hit.box) box = hit.box;
      if (!spPrXml && hit.spPrXml) spPrXml = hit.spPrXml;
      if (!defFontSizePt && hit.defFontSizePt) defFontSizePt = hit.defFontSizePt;
      if (!defColor && hit.defColor) defColor = hit.defColor;
      if (!defBold && hit.defBold) defBold = hit.defBold;
      if (!defAlign && hit.defAlign) defAlign = hit.defAlign;
    }
  }
  return box || defFontSizePt || defColor ? { box, spPrXml, defFontSizePt, defColor, defBold, defAlign } : null;
}

function mapPptAlign(val) {
  const v = String(val || "").toLowerCase();
  if (v === "ctr" || v === "center") return "center";
  if (v === "r" || v === "right") return "right";
  if (v === "just" || v === "dist") return "justify";
  if (v === "l" || v === "left") return "left";
  return "";
}

function parseMasterTxStyles(masterXml, themeColors, clrMap) {
  const res = { title: {}, body: {}, other: {} };
  if (!masterXml) return res;
  const txStyles = masterXml.match(/<p:txStyles\b[^>]*>([\s\S]*?)<\/p:txStyles>/i)?.[1];
  if (!txStyles) return res;

  for (const [key, tag] of [["title", "p:titleStyle"], ["body", "p:bodyStyle"], ["other", "p:otherStyle"]]) {
    const blk = ooxmlGetChild(txStyles, tag);
    if (!blk) continue;
    const levels = {};
    for (let lv = 1; lv <= 9; lv++) {
      const lvlEl = ooxmlGetChild(blk.inner, `a:lvl${lv}pPr`);
      if (!lvlEl) continue;
      const align = mapPptAlign(ooxmlGetAttr(lvlEl.openTag, "algn"));
      const defRPr = ooxmlGetChild(lvlEl.inner, "a:defRPr");
      let fontSizePt = 0, color = "", bold = false;
      if (defRPr) {
        const sz = Number(ooxmlGetAttr(defRPr.openTag, "sz") || "0");
        if (sz > 0) fontSizePt = sz / 100;
        if (ooxmlGetAttr(defRPr.openTag, "b") === "1") bold = true;
        const sf = ooxmlGetChild(defRPr.inner, "a:solidFill");
        if (sf) color = resolveDrawingColor(sf.inner, themeColors, clrMap);
      }
      levels[lv - 1] = { fontSizePt, color, bold, align };
    }
    res[key] = { ...(levels[0] || {}), levels };
  }
  return res;
}

function resolveSlideBackground(xml, themeColors, clrMap, mediaMap) {
  if (!xml) return null;
  const cSld = ooxmlGetChild(slicePptXmlRoot(xml), "p:cSld");
  if (!cSld) return null;
  const bgEl = ooxmlGetChild(cSld.inner, "p:bg");
  if (!bgEl) return null;

  const bgPr = ooxmlGetChild(bgEl.inner, "p:bgPr");
  if (bgPr) {
    const fill = resolveDrawingFill(bgPr.inner, themeColors, clrMap, mediaMap);
    if (fill && fill.kind !== "none") return fill;
  }
  const bgRef = ooxmlGetChild(bgEl.inner, "p:bgRef");
  if (bgRef) {
    const c = resolveDrawingColor(bgRef.inner, themeColors, clrMap);
    if (c) return { kind: "solid", css: c, primaryColor: c };
  }
  return null;
}

function resolveShapeStyleFallback(spXml, themeColors, clrMap) {
  const styleEl = ooxmlGetChild(spXml, "p:style");
  if (!styleEl) return { fill: null, stroke: null, fontColor: "" };
  let fill = null;
  let stroke = null;
  let fontColor = "";

  const fillRef = ooxmlGetChild(styleEl.inner, "a:fillRef");
  if (fillRef) {
    const idx = parseInt(ooxmlGetAttr(fillRef.openTag, "idx") || "0", 10);
    if (idx > 0) {
      const c = resolveDrawingColor(fillRef.inner, themeColors, clrMap);
      if (c) fill = { kind: "solid", css: c, primaryColor: c };
    }
  }
  const lnRef = ooxmlGetChild(styleEl.inner, "a:lnRef");
  if (lnRef) {
    const idx = parseInt(ooxmlGetAttr(lnRef.openTag, "idx") || "0", 10);
    if (idx > 0) {
      const c = resolveDrawingColor(lnRef.inner, themeColors, clrMap);
      if (c) stroke = { none: false, widthPx: 1, color: c, dash: "solid" };
    }
  }
  const fontRef = ooxmlGetChild(styleEl.inner, "a:fontRef");
  if (fontRef) {
    fontColor = resolveDrawingColor(fontRef.inner, themeColors, clrMap);
  }
  return { fill, stroke, fontColor };
}

function parsePptRunProps(rPrEl, ctx) {
  const out = {};
  if (!rPrEl) return out;
  const szRaw = Number(ooxmlGetAttr(rPrEl.openTag, "sz") || "0");
  if (szRaw > 0) out.fontSizePt = szRaw / 100;
  const bAttr = ooxmlGetAttr(rPrEl.openTag, "b");
  if (bAttr !== "") out.bold = bAttr === "1";
  const iAttr = ooxmlGetAttr(rPrEl.openTag, "i");
  if (iAttr !== "") out.italic = iAttr === "1";
  const uAttr = ooxmlGetAttr(rPrEl.openTag, "u");
  if (uAttr !== "") out.underline = uAttr !== "none";
  const sAttr = ooxmlGetAttr(rPrEl.openTag, "strike");
  if (sAttr !== "") out.strike = sAttr !== "noStrike";

  const sf = ooxmlGetChild(rPrEl.inner, "a:solidFill");
  if (sf) {
    const resolved = resolveDrawingColor(sf.inner, ctx.theme.colors, ctx.clrMap);
    if (resolved) out.color = resolved;
  }

  const ea = ooxmlGetChild(rPrEl.inner, "a:ea");
  const latin = ooxmlGetChild(rPrEl.inner, "a:latin");
  let eaTf = ea ? ooxmlGetAttr(ea.openTag, "typeface") : "";
  let latTf = latin ? ooxmlGetAttr(latin.openTag, "typeface") : "";
  const majLat = ctx.theme?.majorFont || "Calibri";
  const minLat = ctx.theme?.minorFont || "Calibri";
  const majEa = ctx.theme?.eaMajorFont || "DengXian";
  const minEa = ctx.theme?.eaMinorFont || "DengXian";
  if (eaTf && /^\+mj/i.test(eaTf)) eaTf = majEa;
  else if (eaTf && /^\+/.test(eaTf)) eaTf = minEa;
  if (latTf && /^\+mj/i.test(latTf)) latTf = majLat;
  else if (latTf && /^\+/.test(latTf)) latTf = minLat;
  const fams = [latTf, eaTf].filter(Boolean);
  if (fams.length) out.fontFamily = resolveOfficeFontCss(fams.join(", "));
  return out;
}

function parsePptLstStyle(txBodyXml, ctx) {
  const levels = {};
  const lstEl = ooxmlGetChild(txBodyXml, "a:lstStyle");
  if (!lstEl) return levels;
  for (let lv = 1; lv <= 9; lv++) {
    const lvlEl = ooxmlGetChild(lstEl.inner, `a:lvl${lv}pPr`);
    if (!lvlEl) continue;
    const align = mapPptAlign(ooxmlGetAttr(lvlEl.openTag, "algn"));
    const marL = Math.round((Number(ooxmlGetAttr(lvlEl.openTag, "marL") || "0")) * ctx.emuToPxX);
    const hasBuNone = /<a:buNone\b/i.test(lvlEl.inner);
    const buCharM = !hasBuNone ? lvlEl.inner.match(/<a:buChar\s+[^>]*char="([^"]+)"/i) : null;
    const buAuto = !hasBuNone && /<a:buAutoNum\b/i.test(lvlEl.inner);
    const defRPrEl = ooxmlGetChild(lvlEl.inner, "a:defRPr");
    levels[lv - 1] = {
      align,
      marL,
      hasBuNone,
      buChar: buCharM ? ooxmlUnescape(buCharM[1]) : "",
      buAuto,
      defRPr: defRPrEl ? parsePptRunProps(defRPrEl, ctx) : {}
    };
  }
  return levels;
}

function parsePptTextBody(txBodyXml, ctx, defaults = {}) {
  if (!txBodyXml) return { text: "", richHtml: "", fontSize: 18, color: defaults.color || "#181715", align: "left", vAlign: "flex-start", paddingCss: "4px 8px" };

  const bodyPr = ooxmlGetChild(txBodyXml, "a:bodyPr");
  let vAlign = "flex-start";
  let paddingCss = "4px 8px";
  if (bodyPr) {
    const anc = ooxmlGetAttr(bodyPr.openTag, "anchor").toLowerCase();
    if (anc === "ctr") vAlign = "center";
    else if (anc === "b") vAlign = "flex-end";
    const lIns = Math.round((Number(ooxmlGetAttr(bodyPr.openTag, "lIns") || "91440")) * ctx.emuToPxX);
    const tIns = Math.round((Number(ooxmlGetAttr(bodyPr.openTag, "tIns") || "45720")) * ctx.emuToPxY);
    const rIns = Math.round((Number(ooxmlGetAttr(bodyPr.openTag, "rIns") || "91440")) * ctx.emuToPxX);
    const bIns = Math.round((Number(ooxmlGetAttr(bodyPr.openTag, "bIns") || "45720")) * ctx.emuToPxY);
    paddingCss = `${Math.max(0, Math.min(36, tIns))}px ${Math.max(0, Math.min(36, rIns))}px ${Math.max(0, Math.min(36, bIns))}px ${Math.max(0, Math.min(36, lIns))}px`;
  }

  const lstLevels = parsePptLstStyle(txBodyXml, ctx);
  const pEls = ooxmlIterDirect(txBodyXml, new Set(["a:p"]));
  const plainLines = [];
  const htmlParas = [];
  let firstFontSizePx = 0;
  let firstColor = "";
  let firstBold = false;
  let firstAlign = "";
  let autoNumCounter = 0;

  const defPt = defaults.fontSizePt || 16;
  const defColor = defaults.color || "#181715";
  const defBold = !!defaults.bold;
  const defAlign = defaults.align || "left";
  const masterLevels = defaults.masterLevels || null;

  for (const pEl of pEls) {
    const pPr = ooxmlGetChild(pEl.inner, "a:pPr");
    const lvl = pPr ? (parseInt(ooxmlGetAttr(pPr.openTag, "lvl") || "0", 10) || 0) : 0;
    const lvlSpec = lstLevels[lvl] || lstLevels[0] || null;
    const mLvlSpec = masterLevels?.[lvl] || null;
    const pDefRPrEl = pPr ? ooxmlGetChild(pPr.inner, "a:defRPr") : null;
    const pDefRPr = pDefRPrEl ? parsePptRunProps(pDefRPrEl, ctx) : {};

    const align = (pPr ? mapPptAlign(ooxmlGetAttr(pPr.openTag, "algn")) : "") || lvlSpec?.align || mLvlSpec?.align || defAlign;
    if (!firstAlign) firstAlign = align;
    const rawMarL = pPr ? Math.round((Number(ooxmlGetAttr(pPr.openTag, "marL") || "0")) * ctx.emuToPxX) : 0;
    const marL = rawMarL > 0 ? rawMarL : (lvlSpec?.marL || 0);

    let bulletPrefix = "";
    const pHasBuNone = pPr ? /<a:buNone\b/i.test(pPr.inner) : false;
    if (!pHasBuNone) {
      const buCharM = pPr ? pPr.inner.match(/<a:buChar\s+[^>]*char="([^"]+)"/i) : null;
      const buAutoM = pPr ? pPr.inner.match(/<a:buAutoNum\b/i) : null;
      if (buCharM) {
        bulletPrefix = `${ooxmlUnescape(buCharM[1])} `;
      } else if (buAutoM) {
        autoNumCounter++;
        bulletPrefix = `${autoNumCounter}. `;
      } else if (lvlSpec && !lvlSpec.hasBuNone) {
        if (lvlSpec.buChar) bulletPrefix = `${lvlSpec.buChar} `;
        else if (lvlSpec.buAuto) {
          autoNumCounter++;
          bulletPrefix = `${autoNumCounter}. `;
        }
      }
    }

    let lineHeightCss = "";
    if (pPr) {
      const spcPctM = pPr.inner.match(/<a:lnSpc>[\s\S]*?<a:spcPct\s+[^>]*val="(\d+)"/i);
      if (spcPctM) {
        const mult = Math.max(1.0, Math.min(2.6, Number(spcPctM[1]) / 100000));
        lineHeightCss = mult.toFixed(2);
      }
    }

    const runs = ooxmlIterDirect(pEl.inner, new Set(["a:r", "a:br", "a:fld"]));
    const runHtmlParts = [];
    const runTextParts = [];
    const baseRun = {
      fontSizePt: mLvlSpec?.fontSizePt || defPt,
      bold: mLvlSpec?.bold ?? defBold,
      italic: false,
      underline: false,
      strike: false,
      color: mLvlSpec?.color || defColor,
      fontFamily: "",
      ...(lvlSpec?.defRPr || {}),
      ...pDefRPr
    };

    for (const r of runs) {
      if (r.tag === "a:br") {
        runHtmlParts.push("<br/>");
        runTextParts.push("\n");
        continue;
      }
      const tEl = ooxmlGetChild(r.inner, "a:t");
      const txt = tEl ? ooxmlUnescape(tEl.inner) : "";
      if (!txt) continue;
      runTextParts.push(txt);

      const rPr = ooxmlGetChild(r.inner, "a:rPr");
      const own = parsePptRunProps(rPr, ctx);
      const eff = { ...baseRun, ...own };

      const px = Math.max(9, Math.min(96, Math.round((eff.fontSizePt || defPt) * ctx.ptToPx * 10) / 10));
      const bold = !!eff.bold;
      const italic = !!eff.italic;
      const underline = !!eff.underline;
      const strike = !!eff.strike;
      const color = eff.color || defColor;
      const fontFamily = eff.fontFamily || "";

      if (!firstFontSizePx) firstFontSizePx = px;
      if (!firstColor) firstColor = color;
      if (bold && !firstBold) firstBold = true;

      const styles = [`font-size:${px}px`, `color:${color}`];
      if (bold) styles.push("font-weight:700");
      if (italic) styles.push("font-style:italic");
      if (underline && strike) styles.push("text-decoration:underline line-through");
      else if (underline) styles.push("text-decoration:underline");
      else if (strike) styles.push("text-decoration:line-through");
      if (fontFamily) styles.push(`font-family:${fontFamily}`);

      runHtmlParts.push(`<span style="${styles.join(";")};">${ooxmlEscape(txt)}</span>`);
    }

    const lineTxt = (bulletPrefix + runTextParts.join("")).trimEnd();
    plainLines.push(lineTxt);
    const pStyles = [`text-align:${align}`, "margin:0 0 4px 0"];
    if (lineHeightCss) pStyles.push(`line-height:${lineHeightCss}`);
    const indentPx = marL > 0 ? Math.min(120, marL) : (lvl * 16);
    if (indentPx > 0) pStyles.push(`padding-left:${indentPx}px`);
    const bulletHtml = bulletPrefix && runHtmlParts.length > 0
      ? `<span style="color:${firstColor || baseRun.color || defColor};font-size:${firstFontSizePx || Math.round((baseRun.fontSizePt || defPt) * ctx.ptToPx)}px;">${ooxmlEscape(bulletPrefix)}</span>`
      : "";
    htmlParas.push(`<div class="ppt-rich-p" style="${pStyles.join(";")};">${bulletHtml}${runHtmlParts.join("") || "&nbsp;"}</div>`);
  }

  const text = plainLines.join("\n").trim();
  return {
    text,
    richHtml: text ? htmlParas.join("") : "",
    fontSize: Math.round(firstFontSizePx || defPt * ctx.ptToPx),
    color: firstColor || defColor,
    fontWeight: firstBold ? 700 : 400,
    align: firstAlign || defAlign,
    vAlign,
    paddingCss
  };
}

function parsePptTableStylesXml(tableStylesXml, themeColors) {
  const map = new Map();
  if (!tableStylesXml) return map;
  const lstOpen = tableStylesXml.indexOf("<a:tblStyleLst");
  const lstStart = lstOpen !== -1 ? tableStylesXml.indexOf(">", lstOpen) + 1 : 0;
  const body = tableStylesXml.slice(lstStart);
  for (const ts of ooxmlIterDirect(body, new Set(["a:tblStyle"]))) {
    const styleId = ooxmlGetAttr(ts.openTag, "styleId").toUpperCase();
    if (!styleId) continue;
    const entry = {};
    for (const partName of ["wholeTbl", "firstRow", "lastRow", "band1H", "band2H", "firstCol", "lastCol"]) {
      const partEl = ooxmlGetChild(ts.inner, `a:${partName}`);
      if (!partEl) continue;
      let bg = "";
      let primaryColor = "";
      const tcStyle = ooxmlGetChild(partEl.inner, "a:tcStyle");
      if (tcStyle) {
        const fillEl = ooxmlGetChild(tcStyle.inner, "a:fill");
        const fillRef = ooxmlGetChild(tcStyle.inner, "a:fillRef");
        if (fillEl) {
          const rf = resolveDrawingFill(fillEl.inner, themeColors);
          if (rf && rf.kind !== "none") { bg = rf.css; primaryColor = rf.primaryColor || ""; }
        } else if (fillRef) {
          const idx = parseInt(ooxmlGetAttr(fillRef.openTag, "idx") || "0", 10);
          if (idx > 0) {
            const c = resolveDrawingColor(fillRef.inner, themeColors);
            if (c) { bg = c; primaryColor = c; }
          }
        }
      }
      let textColor = "";
      let bold = false;
      const tcTxStyle = ooxmlGetChild(partEl.inner, "a:tcTxStyle");
      if (tcTxStyle) {
        if (ooxmlGetAttr(tcTxStyle.openTag, "b").toLowerCase() === "on") bold = true;
        const c = resolveDrawingColor(tcTxStyle.inner, themeColors);
        if (c) textColor = c;
      }
      entry[partName] = { bg, primaryColor, textColor, bold };
    }
    map.set(styleId, entry);
  }
  return map;
}

function parsePptCellBorderSide(tcPrInner, tagName, themeColors, clrMap) {
  const lnEl = ooxmlGetChild(tcPrInner, tagName);
  if (!lnEl) return "";
  if (/<a:noFill\b/i.test(lnEl.inner)) return "none";
  const wrapped = `<a:ln${lnEl.openTag.slice(tagName.length + 1)}${lnEl.inner}</a:ln>`;
  const st = resolveDrawingStroke(wrapped, themeColors, clrMap);
  if (!st || st.none || st.color === "transparent") return "";
  return `${Math.max(1, st.widthPx || 1)}px ${st.dash || "solid"} ${st.color}`;
}

function parsePptTableElement(tblEl, pos, ctx, id) {
  const tblPr = ooxmlGetChild(tblEl.inner, "a:tblPr");
  const firstRowOn = tblPr ? ooxmlGetAttr(tblPr.openTag, "firstRow") === "1" : false;
  const lastRowOn = tblPr ? ooxmlGetAttr(tblPr.openTag, "lastRow") === "1" : false;
  const bandRowOn = tblPr ? ooxmlGetAttr(tblPr.openTag, "bandRow") === "1" : false;
  const firstColOn = tblPr ? ooxmlGetAttr(tblPr.openTag, "firstCol") === "1" : false;
  const lastColOn = tblPr ? ooxmlGetAttr(tblPr.openTag, "lastCol") === "1" : false;

  const tsIdEl = tblPr ? ooxmlGetChild(tblPr.inner, "a:tableStyleId") : null;
  const tsId = tsIdEl ? tsIdEl.inner.trim().toUpperCase() : "";
  let tblStyle = (tsId && ctx.tableStyles) ? (ctx.tableStyles.get(tsId) || null) : null;
  if (!tblStyle && (firstRowOn || bandRowOn)) {
    const accentHex = ctx.theme?.colors?.accent1 || DEFAULT_OFFICE_THEME_COLORS.accent1 || "4472C4";
    const accentCss = `#${accentHex}`;
    const bandCss = applyExcelTint(accentHex, 0.8);
    tblStyle = {
      firstRow: firstRowOn ? { bg: accentCss, primaryColor: accentCss, textColor: ooxmlColorLuminance(accentCss) < 135 ? "#FFFFFF" : "#181715", bold: true } : null,
      band1H: bandRowOn ? { bg: bandCss, primaryColor: bandCss, textColor: "", bold: false } : null,
      band2H: bandRowOn ? { bg: "#FFFFFF", primaryColor: "#FFFFFF", textColor: "", bold: false } : null
    };
  }

  const tblGrid = ooxmlGetChild(tblEl.inner, "a:tblGrid");
  const gridCols = [];
  if (tblGrid) {
    for (const gc of ooxmlIterDirect(tblGrid.inner, new Set(["a:gridCol"]))) {
      gridCols.push(Number(ooxmlGetAttr(gc.openTag, "w") || "0"));
    }
  }
  const sumW = gridCols.reduce((a, b) => a + b, 0);
  const colWidthsPct = sumW > 0 ? gridCols.map(w => Number(((w / sumW) * 100).toFixed(2))) : [];

  const trEls = ooxmlIterDirect(tblEl.inner, new Set(["a:tr"]));
  const totalRows = trEls.length;
  const rows = [];
  const richRows = [];

  for (let rIdx = 0; rIdx < trEls.length; rIdx++) {
    const tr = trEls[rIdx];
    const rowH = Math.max(22, Math.round(Number(ooxmlGetAttr(tr.openTag, "h") || "370840") * ctx.emuToPxY));
    const tcEls = ooxmlIterDirect(tr.inner, new Set(["a:tc"]));
    const totalCols = tcEls.length;
    const plainRow = [];
    const richRow = [];
    for (let cIdx = 0; cIdx < tcEls.length; cIdx++) {
      const tc = tcEls[cIdx];
      const hMerge = ooxmlGetAttr(tc.openTag, "hMerge") === "1";
      const vMerge = ooxmlGetAttr(tc.openTag, "vMerge") === "1";
      const colspan = Math.max(1, parseInt(ooxmlGetAttr(tc.openTag, "gridSpan") || "1", 10) || 1);
      const rowspan = Math.max(1, parseInt(ooxmlGetAttr(tc.openTag, "rowSpan") || "1", 10) || 1);

      let styleBg = "";
      let stylePrimary = "";
      let styleTxColor = "";
      let styleBold = false;
      if (tblStyle) {
        const layers = [];
        if (tblStyle.wholeTbl) layers.push(tblStyle.wholeTbl);
        const bodyR = firstRowOn ? (rIdx - 1) : rIdx;
        if (bandRowOn && !(firstRowOn && rIdx === 0) && !(lastRowOn && rIdx === totalRows - 1)) {
          if (bodyR >= 0 && bodyR % 2 === 0 && tblStyle.band1H) layers.push(tblStyle.band1H);
          else if (bodyR >= 0 && bodyR % 2 === 1 && tblStyle.band2H) layers.push(tblStyle.band2H);
        }
        if (firstColOn && cIdx === 0 && tblStyle.firstCol) layers.push(tblStyle.firstCol);
        if (lastColOn && cIdx + colspan >= totalCols && tblStyle.lastCol) layers.push(tblStyle.lastCol);
        if (lastRowOn && rIdx === totalRows - 1 && totalRows > 1 && tblStyle.lastRow) layers.push(tblStyle.lastRow);
        if (firstRowOn && rIdx === 0 && tblStyle.firstRow) layers.push(tblStyle.firstRow);
        for (const ly of layers) {
          if (ly.bg) { styleBg = ly.bg; stylePrimary = ly.primaryColor || ly.bg; }
          if (ly.textColor) styleTxColor = ly.textColor;
          if (ly.bold) styleBold = true;
        }
      }

      const tcPr = ooxmlGetChild(tc.inner, "a:tcPr");
      const fill = tcPr ? resolveDrawingFill(tcPr.inner, ctx.theme.colors, ctx.clrMap, ctx.mediaMap) : null;
      const directBg = fill && fill.kind !== "none" ? fill.css : "";
      const bg = (directBg && directBg !== "transparent") ? directBg : styleBg;
      const primaryColor = (directBg && directBg !== "transparent") ? (fill?.primaryColor || directBg) : stylePrimary;
      const hasCellBg = !!(bg && bg !== "transparent");
      const isDark = hasCellBg
        ? !!(primaryColor && primaryColor.startsWith("#") && ooxmlColorLuminance(primaryColor) < 130)
        : !!ctx.isDarkSlide;
      const vAnchor = tcPr ? ooxmlGetAttr(tcPr.openTag, "anchor").toLowerCase() : "";
      const vAlign = vAnchor === "t" ? "top" : (vAnchor === "b" ? "bottom" : "middle");

      let borders = null;
      if (tcPr) {
        const bTop = parsePptCellBorderSide(tcPr.inner, "a:lnT", ctx.theme.colors, ctx.clrMap);
        const bRight = parsePptCellBorderSide(tcPr.inner, "a:lnR", ctx.theme.colors, ctx.clrMap);
        const bBottom = parsePptCellBorderSide(tcPr.inner, "a:lnB", ctx.theme.colors, ctx.clrMap);
        const bLeft = parsePptCellBorderSide(tcPr.inner, "a:lnL", ctx.theme.colors, ctx.clrMap);
        if (bTop || bRight || bBottom || bLeft) {
          borders = {};
          if (bTop) borders.top = bTop;
          if (bRight) borders.right = bRight;
          if (bBottom) borders.bottom = bBottom;
          if (bLeft) borders.left = bLeft;
        }
      }

      const defaultTxColor = styleTxColor || (isDark ? "#FFFFFF" : "#181715");
      const txBody = ooxmlGetChild(tc.inner, "a:txBody");
      const parsedTx = parsePptTextBody(txBody?.inner || "", ctx, {
        fontSizePt: 13,
        color: defaultTxColor,
        bold: styleBold
      });
      plainRow.push(parsedTx.text);
      if (!hMerge && !vMerge) {
        richRow.push({
          text: parsedTx.text,
          richHtml: parsedTx.richHtml,
          colspan,
          rowspan,
          bg,
          borders,
          bold: styleBold,
          color: parsedTx.color || defaultTxColor,
          vAlign,
          align: parsedTx.align
        });
      }
    }
    rows.push(plainRow);
    richRows.push({ heightPx: rowH, cells: richRow });
  }

  return {
    id,
    type: "table",
    ...pos,
    rows,
    richRows,
    colWidthsPct,
    bg: "transparent",
    color: "#181715"
  };
}

function parseSpTreeElements(spTreeInner, ctx, groupTransform = null, out = [], idPrefix = "el", skipPlaceholders = false) {
  const children = ooxmlIterDirect(
    spTreeInner,
    new Set(["p:sp", "p:pic", "p:cxnSp", "p:graphicFrame", "p:grpSp"]),
    new Set(["mc:AlternateContent", "mc:Choice"])
  );

  for (let i = 0; i < children.length; i++) {
    const ch = children[i];
    const elId = `${idPrefix}_${out.length}`;

    if (ch.tag === "p:grpSp") {
      const grpSpPr = ooxmlGetChild(ch.inner, "p:grpSpPr");
      const gBox = grpSpPr ? getXfrmGeometry(grpSpPr.inner) : null;
      let nextTransform = groupTransform;
      if (gBox && gBox.chExtX > 0 && gBox.chExtY > 0) {
        const localScaleX = gBox.cx / gBox.chExtX;
        const localScaleY = gBox.cy / gBox.chExtY;
        if (groupTransform) {
          const effOffX = groupTransform.offX + (gBox.x - groupTransform.chOffX) * groupTransform.scaleX;
          const effOffY = groupTransform.offY + (gBox.y - groupTransform.chOffY) * groupTransform.scaleY;
          nextTransform = {
            offX: effOffX,
            offY: effOffY,
            chOffX: gBox.chOffX,
            chOffY: gBox.chOffY,
            scaleX: groupTransform.scaleX * localScaleX,
            scaleY: groupTransform.scaleY * localScaleY
          };
        } else {
          nextTransform = {
            offX: gBox.x,
            offY: gBox.y,
            chOffX: gBox.chOffX,
            chOffY: gBox.chOffY,
            scaleX: localScaleX,
            scaleY: localScaleY
          };
        }
      }
      parseSpTreeElements(ch.inner, ctx, nextTransform, out, idPrefix, skipPlaceholders);
      continue;
    }

    if (ch.tag === "p:pic") {
      const spPr = ooxmlGetChild(ch.inner, "p:spPr");
      const box = spPr ? getXfrmGeometry(spPr.inner) : null;
      if (!box) continue;
      const rIdM = ch.inner.match(/r:embed="([^"]+)"/);
      const imgUrl = rIdM ? ctx.mediaMap.get(rIdM[1]) : "";
      if (!imgUrl) continue;
      const pos = mapGroupBoxToSlide(box, groupTransform, ctx.emuToPxX, ctx.emuToPxY);
      const prstM = spPr.inner.match(/<a:prstGeom\s+[^>]*prst="([^"]+)"/i);
      const prstGeom = prstM ? prstM[1] : "rect";
      const stroke = resolveDrawingStroke(spPr.inner, ctx.theme.colors, ctx.clrMap);
      const cNvPr = ch.inner.match(/<p:cNvPr\s+[^>]*name="([^"]*)"/i);
      out.push({
        id: elId,
        type: "image",
        ...pos,
        imgUrl,
        title: cNvPr ? ooxmlUnescape(cNvPr[1]) : "图片",
        prstGeom,
        borderColor: stroke && !stroke.none ? stroke.color : "",
        borderWidth: stroke && !stroke.none ? stroke.widthPx : 0,
        isMasterDecor: skipPlaceholders
      });
      continue;
    }

    if (ch.tag === "p:cxnSp") {
      const spPr = ooxmlGetChild(ch.inner, "p:spPr");
      const box = spPr ? getXfrmGeometry(spPr.inner) : null;
      if (!box) continue;
      const pos = mapGroupBoxToSlide(box, groupTransform, ctx.emuToPxX, ctx.emuToPxY);
      const styleFb = resolveShapeStyleFallback(ch.inner, ctx.theme.colors, ctx.clrMap);
      const stroke = resolveDrawingStroke(spPr.inner, ctx.theme.colors, ctx.clrMap) || styleFb.stroke || {
        none: false, widthPx: 2, color: "#64748b", dash: "solid", headType: "none", tailType: "none"
      };
      out.push({
        id: elId,
        type: "connector",
        ...pos,
        h: Math.max(2, pos.h),
        w: Math.max(2, pos.w),
        color: stroke.color || "#64748b",
        borderWidth: stroke.widthPx || 2,
        borderDash: stroke.dash || "solid",
        headType: stroke.headType || "none",
        tailType: stroke.tailType || "none",
        isMasterDecor: skipPlaceholders
      });
      continue;
    }

    if (ch.tag === "p:graphicFrame") {
      const box = getXfrmGeometry(ch.inner);
      if (!box) continue;
      const pos = mapGroupBoxToSlide(box, groupTransform, ctx.emuToPxX, ctx.emuToPxY);

      const tblEl = ch.inner.match(/<a:tbl\b[^>]*>([\s\S]*?)<\/a:tbl>/i);
      if (tblEl) {
        out.push(parsePptTableElement({ inner: tblEl[1] }, pos, ctx, elId));
        continue;
      }

      const chartRId = ch.inner.match(/<c:chart\s+[^>]*r:id="([^"]+)"/i)?.[1];
      if (chartRId && ctx.chartMap?.has(chartRId)) {
        const parsedChart = ctx.chartMap.get(chartRId);
        out.push({
          id: elId,
          type: "chart",
          ...pos,
          chartTitle: parsedChart.chartTitle,
          chartType: parsedChart.chartType,
          labels: parsedChart.labels,
          values: parsedChart.values,
          series: parsedChart.series,
          accent: `#${ctx.theme.colors.accent1 || "4F81BD"}`,
          bg: ctx.isDarkSlide ? "rgba(255,255,255,0.06)" : "#ffffff",
          fg: ctx.isDarkSlide ? "#f5f1e8" : "#181715"
        });
      }
      continue;
    }

    if (ch.tag === "p:sp") {
      const ph = getPlaceholderInfo(ch.inner);
      if (skipPlaceholders && ph) continue;
      if (ph && ["dt", "ftr", "sldNum"].includes(ph.type)) continue;

      const spPr = ooxmlGetChild(ch.inner, "p:spPr");
      const inherited = lookupPlaceholder(ph, ctx.layoutPhMap, ctx.masterPhMap);
      const box = (spPr ? getXfrmGeometry(spPr.inner) : null) || inherited?.box;
      if (!box) continue;
      const pos = mapGroupBoxToSlide(box, groupTransform, ctx.emuToPxX, ctx.emuToPxY);

      const spPrXml = spPr?.inner || "";
      const styleFb = resolveShapeStyleFallback(ch.inner, ctx.theme.colors, ctx.clrMap);
      const fill = resolveDrawingFill(spPrXml, ctx.theme.colors, ctx.clrMap, ctx.mediaMap)
        || (inherited?.spPrXml ? resolveDrawingFill(inherited.spPrXml, ctx.theme.colors, ctx.clrMap, ctx.mediaMap) : null)
        || styleFb.fill;
      const stroke = resolveDrawingStroke(spPrXml, ctx.theme.colors, ctx.clrMap) || styleFb.stroke;

      const prstM = spPrXml.match(/<a:prstGeom\s+[^>]*prst="([^"]+)"/i)
        || (inherited?.spPrXml || "").match(/<a:prstGeom\s+[^>]*prst="([^"]+)"/i);
      const prstGeom = prstM ? prstM[1] : "rect";

      const isTitlePh = ph && (ph.type === "title" || ph.type === "ctrTitle");
      const masterStyle = isTitlePh ? ctx.masterTxStyles.title : (ph ? ctx.masterTxStyles.body : ctx.masterTxStyles.other);

      const hasVisibleFill = !!(fill && fill.kind !== "none" && fill.css && fill.css !== "transparent");
      const fillDark = hasVisibleFill && fill.primaryColor?.startsWith("#") && ooxmlColorLuminance(fill.primaryColor) < 130;
      const defaultContrastColor = hasVisibleFill
        ? (fillDark ? "#FFFFFF" : "#181715")
        : (ctx.isDarkSlide ? "#F5F1E8" : "#181715");

      const txBody = ooxmlGetChild(ch.inner, "p:txBody");
      const parsedTx = parsePptTextBody(txBody?.inner || "", ctx, {
        fontSizePt: inherited?.defFontSizePt || masterStyle?.fontSizePt || (isTitlePh ? 32 : 16),
        color: inherited?.defColor || masterStyle?.color || styleFb.fontColor || defaultContrastColor,
        bold: inherited?.defBold || masterStyle?.bold || isTitlePh,
        align: inherited?.defAlign || masterStyle?.align || "left",
        masterLevels: masterStyle?.levels || null
      });

      const hasVisibleStroke = !!(stroke && !stroke.none && stroke.color !== "transparent");
      if (!parsedTx.text && !hasVisibleFill && !hasVisibleStroke) continue;

      if (!parsedTx.text && (hasVisibleFill || hasVisibleStroke)) {
        out.push({
          id: elId,
          type: "shape",
          ...pos,
          prstGeom,
          bg: hasVisibleFill ? fill.css : "transparent",
          fillColor: fill?.primaryColor || "",
          borderColor: hasVisibleStroke ? stroke.color : "",
          borderWidth: hasVisibleStroke ? stroke.widthPx : 0,
          borderDash: hasVisibleStroke ? stroke.dash : "solid",
          isMasterDecor: skipPlaceholders
        });
      } else {
        out.push({
          id: elId,
          type: isTitlePh ? "heading" : (hasVisibleFill || hasVisibleStroke ? "shape" : "text"),
          ...pos,
          prstGeom,
          text: parsedTx.text,
          richHtml: parsedTx.richHtml,
          fontSize: parsedTx.fontSize,
          fontWeight: parsedTx.fontWeight,
          color: parsedTx.color,
          align: parsedTx.align,
          vAlign: parsedTx.vAlign,
          paddingCss: parsedTx.paddingCss,
          bg: hasVisibleFill ? fill.css : "transparent",
          borderColor: hasVisibleStroke ? stroke.color : "",
          borderWidth: hasVisibleStroke ? stroke.widthPx : 0,
          borderDash: hasVisibleStroke ? stroke.dash : "solid",
          isMasterDecor: skipPlaceholders
        });
      }
    }
  }
  return out;
}

export async function importPptxRich(zip) {
  const presXml = zip.getText("ppt/presentation.xml");
  const presRels = ooxmlParseRels(zip.getText("ppt/_rels/presentation.xml.rels"), "ppt");

  // 1. Exact slide dimensions from <p:sldSz cx cy/>
  let sldCx = 12192000; // Default 16:9 widescreen (13.333 in)
  let sldCy = 6858000;  // 7.5 in
  const sldSzM = (presXml || "").match(/<p:sldSz\s+([^>]+?)\/?>/i);
  if (sldSzM) {
    const a = " " + sldSzM[1];
    const cx = Number(ooxmlGetAttr(a, "cx"));
    const cy = Number(ooxmlGetAttr(a, "cy"));
    if (cx > 0 && cy > 0) { sldCx = cx; sldCy = cy; }
  }
  const slideW = 960;
  const slideH = Math.max(360, Math.min(960, Math.round(960 * (sldCy / sldCx))));
  const emuToPxX = slideW / sldCx;
  const emuToPxY = slideH / sldCy;
  const ptToPx = (12700 * slideW) / sldCx;

  // 2. Exact slide order from <p:sldIdLst>
  const slidePaths = [];
  if (presXml) {
    const idRe = /<p:sldId\s+[^>]*r:id="([^"]+)"/gi;
    let m;
    while ((m = idRe.exec(presXml)) !== null) {
      const rel = presRels.get(m[1]);
      if (rel && zip.has(rel.fullPath)) slidePaths.push(rel.fullPath);
    }
  }
  if (slidePaths.length === 0) {
    zip.names()
      .filter(n => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
      .sort((a, b) => parseInt(a.match(/slide(\d+)/i)?.[1] || "0", 10) - parseInt(b.match(/slide(\d+)/i)?.[1] || "0", 10))
      .forEach(p => slidePaths.push(p));
  }

  // 3. Default theme fallback & tableStyles.xml
  const defaultThemePath = zip.names().find(n => /^ppt\/theme\/theme\d+\.xml$/i.test(n)) || "ppt/theme/theme1.xml";
  const defaultTheme = parseOoxmlTheme(zip.getText(defaultThemePath));
  const tableStylesXml = zip.has("ppt/tableStyles.xml") ? zip.getText("ppt/tableStyles.xml") : "";
  const defaultTableStyles = parsePptTableStylesXml(tableStylesXml, defaultTheme.colors);

  const buildMediaMap = (relsMap) => {
    const mMap = new Map();
    for (const [rId, rel] of relsMap.entries()) {
      if (rel.external || !zip.has(rel.fullPath)) continue;
      if (/\.(png|jpe?g|gif|webp|svg|bmp)$/i.test(rel.fullPath)) {
        const b = zip.getBytes(rel.fullPath);
        if (b && b.length > 0 && b.length < 8 * 1024 * 1024) {
          const url = ooxmlBytesToDataUrl(b, rel.fullPath.split(".").pop());
          if (url) mMap.set(rId, url);
        }
      }
    }
    return mMap;
  };

  const layoutCache = new Map();
  const masterCache = new Map();

  const loadMaster = (masterPath) => {
    if (!masterPath || !zip.has(masterPath)) return null;
    if (masterCache.has(masterPath)) return masterCache.get(masterPath);
    const xml = zip.getText(masterPath);
    const dir = masterPath.slice(0, masterPath.lastIndexOf("/"));
    const fname = masterPath.slice(masterPath.lastIndexOf("/") + 1);
    const rels = ooxmlParseRels(zip.getText(`${dir}/_rels/${fname}.rels`), dir);
    let theme = defaultTheme;
    for (const rel of rels.values()) {
      if (/\/theme$/i.test(rel.type) && zip.has(rel.fullPath)) {
        theme = parseOoxmlTheme(zip.getText(rel.fullPath));
        break;
      }
    }
    const clrMap = parseColorMap(xml);
    const mediaMap = buildMediaMap(rels);
    const bg = resolveSlideBackground(xml, theme.colors, clrMap, mediaMap);
    const phMap = indexPlaceholders(xml, theme.colors, clrMap);
    const txStyles = parseMasterTxStyles(xml, theme.colors, clrMap);
    const obj = { xml, theme, clrMap, mediaMap, bg, phMap, txStyles };
    masterCache.set(masterPath, obj);
    return obj;
  };

  const loadLayout = (layoutPath) => {
    if (!layoutPath || !zip.has(layoutPath)) return null;
    if (layoutCache.has(layoutPath)) return layoutCache.get(layoutPath);
    const xml = zip.getText(layoutPath);
    const dir = layoutPath.slice(0, layoutPath.lastIndexOf("/"));
    const fname = layoutPath.slice(layoutPath.lastIndexOf("/") + 1);
    const rels = ooxmlParseRels(zip.getText(`${dir}/_rels/${fname}.rels`), dir);
    let master = null;
    for (const rel of rels.values()) {
      if (/\/slideMaster$/i.test(rel.type)) {
        master = loadMaster(rel.fullPath);
        break;
      }
    }
    const theme = master?.theme || defaultTheme;
    const clrMap = resolveOverrideClrMap(xml, master?.clrMap || null);
    const mediaMap = buildMediaMap(rels);
    const bg = resolveSlideBackground(xml, theme.colors, clrMap, mediaMap);
    const phMap = indexPlaceholders(xml, theme.colors, clrMap);
    const obj = { xml, master, theme, clrMap, mediaMap, bg, phMap };
    layoutCache.set(layoutPath, obj);
    return obj;
  };

  const slides = [];
  let deckTransition = "";
  for (let sIdx = 0; sIdx < slidePaths.length; sIdx++) {
    const sf = slidePaths[sIdx];
    const xml = zip.getText(sf);
    if (!xml) continue;

    const dir = sf.slice(0, sf.lastIndexOf("/"));
    const fname = sf.slice(sf.lastIndexOf("/") + 1);
    const slideRels = ooxmlParseRels(zip.getText(`${dir}/_rels/${fname}.rels`), dir);

    let layout = null;
    let notesText = "";
    const chartMap = new Map();

    for (const [rId, rel] of slideRels.entries()) {
      if (/\/slideLayout$/i.test(rel.type)) {
        layout = loadLayout(rel.fullPath);
      } else if (/\/notesSlide$/i.test(rel.type) && zip.has(rel.fullPath)) {
        const nXml = zip.getText(rel.fullPath);
        const nTreeOpen = nXml.indexOf("<p:spTree");
        const nTreeStart = nTreeOpen !== -1 ? nXml.indexOf(">", nTreeOpen) + 1 : 0;
        const spList = ooxmlIterDirect(nXml.slice(nTreeStart), new Set(["p:sp"]));
        const noteLines = [];
        for (const nsp of spList) {
          const ph = getPlaceholderInfo(nsp.inner);
          if (ph && ph.type === "sldNum") continue;
          const ts = nsp.inner.match(/<a:t>([\s\S]*?)<\/a:t>/g) || [];
          const txt = ts.map(t => ooxmlUnescape(t.replace(/^<a:t>|<\/a:t>$/g, ""))).join("").trim();
          if (txt) noteLines.push(txt);
        }
        notesText = noteLines.join("\n");
      } else if (/\/chart$/i.test(rel.type) && zip.has(rel.fullPath)) {
        const parsedChart = parseOoxmlChartXml(zip.getText(rel.fullPath));
        if (parsedChart) chartMap.set(rId, parsedChart);
      }
    }

    const master = layout?.master || null;
    const theme = layout?.theme || defaultTheme;
    const clrMap = resolveOverrideClrMap(xml, layout?.clrMap || null);
    const mediaMap = buildMediaMap(slideRels);
    const tableStyles = (theme === defaultTheme || !tableStylesXml)
      ? defaultTableStyles
      : parsePptTableStylesXml(tableStylesXml, theme.colors);

    const bgObj = resolveSlideBackground(xml, theme.colors, clrMap, mediaMap)
      || layout?.bg
      || master?.bg
      || { kind: "solid", css: "#ffffff", primaryColor: "#ffffff" };
    const isDarkSlide = !!(bgObj.primaryColor?.startsWith("#") && ooxmlColorLuminance(bgObj.primaryColor) < 130);
    const slideTransition = parseSlideTransitionXml(xml);
    if (slideTransition && !deckTransition) deckTransition = slideTransition;

    const elements = [];
    const baseCtx = {
      theme,
      clrMap,
      tableStyles,
      emuToPxX,
      emuToPxY,
      ptToPx,
      isDarkSlide,
      layoutPhMap: layout?.phMap || null,
      masterPhMap: master?.phMap || null,
      masterTxStyles: master?.txStyles || { title: {}, body: {}, other: {} }
    };

    const showMasterSp = !/<p:sld[^>]*showMasterSp="0"/i.test(xml);
    if (showMasterSp && master?.xml) {
      const mTree = ooxmlGetChild(ooxmlGetChild(slicePptXmlRoot(master.xml), "p:cSld")?.inner || "", "p:spTree");
      if (mTree) parseSpTreeElements(mTree.inner, { ...baseCtx, mediaMap: master.mediaMap }, null, elements, `m_${sIdx}`, true);
    }
    if (showMasterSp && layout?.xml) {
      const lTree = ooxmlGetChild(ooxmlGetChild(slicePptXmlRoot(layout.xml), "p:cSld")?.inner || "", "p:spTree");
      if (lTree) parseSpTreeElements(lTree.inner, { ...baseCtx, mediaMap: layout.mediaMap }, null, elements, `l_${sIdx}`, true);
    }

    const cSld = ooxmlGetChild(slicePptXmlRoot(xml), "p:cSld");
    const spTree = cSld ? ooxmlGetChild(cSld.inner, "p:spTree") : null;
    if (spTree) {
      parseSpTreeElements(spTree.inner, { ...baseCtx, mediaMap, chartMap }, null, elements, `s${sIdx}_el`, false);
    }

    slides.push({
      id: `slide_${Date.now()}_${sIdx}`,
      bg: bgObj.css || "#ffffff",
      bgColor: bgObj.primaryColor || "#ffffff",
      slideW,
      slideH,
      transition: slideTransition || "",
      notes: notesText,
      elements
    });
  }

  if (deckTransition) slides.transition = deckTransition;
  return slides;
}

/* ---------- High-Fidelity .pptx Exporter (Preserves Bg, Geometry, Colors, Diagrams, Images & Tables) ---------- */
function parseCssColorRgba(css, fallbackHex = "") {
  const s = String(css || "").trim();
  if (s === "transparent" || s === "none") return null;
  if (!s) return fallbackHex ? { hex: fallbackHex.replace(/^#/, "").toUpperCase(), alpha: 1 } : null;
  const hex8 = s.match(/#([0-9A-Fa-f]{8})\b/);
  if (hex8) {
    const h = hex8[1];
    const alpha = parseInt(h.slice(6, 8), 16) / 255;
    if (alpha <= 0.004) return null;
    return { hex: h.slice(0, 6).toUpperCase(), alpha };
  }
  const hex6 = s.match(/#([0-9A-Fa-f]{6})\b/);
  if (hex6) return { hex: hex6[1].toUpperCase(), alpha: 1 };
  const hex3 = s.match(/#([0-9A-Fa-f]{3})\b/);
  if (hex3) {
    const h = hex3[1];
    return { hex: (h[0] + h[0] + h[1] + h[1] + h[2] + h[2]).toUpperCase(), alpha: 1 };
  }
  const rgbaM = s.match(/rgba?\(\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)(?:\s*[,/]\s*(\d*(?:\.\d+)?%?))?\s*\)/i);
  if (rgbaM) {
    const r = Math.max(0, Math.min(255, Math.round(Number(rgbaM[1]))));
    const g = Math.max(0, Math.min(255, Math.round(Number(rgbaM[2]))));
    const b = Math.max(0, Math.min(255, Math.round(Number(rgbaM[3]))));
    let alpha = 1;
    if (rgbaM[4] !== undefined && rgbaM[4] !== "") {
      alpha = rgbaM[4].endsWith("%") ? Number(rgbaM[4].slice(0, -1)) / 100 : Number(rgbaM[4]);
    }
    if (!Number.isFinite(alpha)) alpha = 1;
    alpha = Math.max(0, Math.min(1, alpha));
    if (alpha <= 0.004) return null;
    const hex = [r, g, b].map(v => v.toString(16).padStart(2, "0")).join("").toUpperCase();
    return { hex, alpha };
  }
  return fallbackHex ? { hex: fallbackHex.replace(/^#/, "").toUpperCase(), alpha: 1 } : null;
}

function hexColorOnly(css, fallback = "181715") {
  const parsed = parseCssColorRgba(css, "");
  return parsed ? parsed.hex : String(fallback || "181715").replace(/^#/, "").toUpperCase();
}

function buildPptSrgbClrXml(parsed) {
  if (!parsed) return "";
  if (parsed.alpha < 0.996) {
    return `<a:srgbClr val="${parsed.hex}"><a:alpha val="${Math.max(100, Math.min(100000, Math.round(parsed.alpha * 100000)))}"/></a:srgbClr>`;
  }
  return `<a:srgbClr val="${parsed.hex}"/>`;
}

function buildPptSolidFillXml(css, noFillFallback = "<a:noFill/>") {
  const parsed = parseCssColorRgba(css, "");
  if (!parsed) return noFillFallback;
  return `<a:solidFill>${buildPptSrgbClrXml(parsed)}</a:solidFill>`;
}

function dataUrlToBytes(dataUrl) {
  const str = String(dataUrl || "");
  const svgM = str.match(/^data:image\/svg\+xml(?:;charset=[^;,]+)?;(base64,)?([\s\S]+)$/i);
  if (svgM) {
    if (svgM[1]) {
      const b64 = svgM[2].trim();
      if (typeof atob === "function") {
        const bin = atob(b64);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        return { ext: "svg", bytes };
      }
      return { ext: "svg", bytes: new Uint8Array(Buffer.from(b64, "base64")) };
    }
    const rawSvg = decodeURIComponent(svgM[2]);
    return { ext: "svg", bytes: new TextEncoder().encode(rawSvg) };
  }
  const m = str.match(/^data:image\/(png|jpeg|jpg|gif|webp|bmp);base64,([\s\S]+)$/i);
  if (!m) return null;
  const ext = m[1].toLowerCase() === "jpeg" ? "jpg" : m[1].toLowerCase();
  const b64 = m[2].trim();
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

const PPT_VALID_PRST_GEOMS = new Set([
  "rect", "roundRect", "ellipse", "triangle", "rtTriangle", "diamond", "pentagon",
  "hexagon", "octagon", "star5", "rightArrow", "leftArrow", "upArrow", "downArrow",
  "chevron", "homePlate", "parallelogram", "trapezoid", "plus", "cloud", "heart",
  "wedgeRectCallout", "wedgeRoundRectCallout", "line", "straightConnector1", "bentConnector3"
]);

function buildPptGradientFillXml(cssBg) {
  const s = String(cssBg || "");
  if (!/linear-gradient/i.test(s)) return null;
  const colorTokens = s.match(/#[0-9A-Fa-f]{3,8}\b|rgba?\([^)]+\)/gi);
  const parsedStops = (colorTokens || []).map(t => parseCssColorRgba(t, "")).filter(Boolean);
  if (parsedStops.length < 2) return null;
  const degM = s.match(/(-?\d+(?:\.\d+)?)deg/i);
  const cssDeg = degM ? Number(degM[1]) : 135;
  // OOXML linear gradient angle: 0° is left->right (CSS 90°), increases clockwise
  const ooxmlDeg = ((cssDeg - 90) % 360 + 360) % 360;
  const ang = Math.round(ooxmlDeg * 60000);
  const stops = parsedStops.map((st, i) => {
    const pos = Math.round((i / (parsedStops.length - 1)) * 100000);
    return `<a:gs pos="${pos}">${buildPptSrgbClrXml(st)}</a:gs>`;
  }).join("");
  return `<a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="${ang}" scaled="1"/></a:gradFill>`;
}

function buildNativeChartXml(el) {
  const title = ooxmlEscape(el.chartTitle || "数据图表");
  let labels = Array.isArray(el.labels) && el.labels.length > 0 ? el.labels : null;
  let values = Array.isArray(el.values) && el.values.length > 0 ? el.values : null;
  if ((!labels || !values) && Array.isArray(el.data) && el.data.length > 0) {
    labels = el.data.map((d, i) => d.label ?? `Item ${i + 1}`);
    values = el.data.map(d => Number(d.value) || 0);
  }
  if (!labels) labels = ["Q1", "Q2", "Q3", "Q4"];
  if (!values) values = [25, 50, 75, 100];

  const accentHex = hexColorOnly(el.accent, "2563EB");
  const seriesPalette = [accentHex, "0EA5E9", "10B981", "F59E0B", "EF4444", "8B5CF6", "EC4899", "14B8A6"];
  const isPie = el.chartType === "pie";

  const rawSeries = Array.isArray(el.series) && el.series.length > 0 && !isPie
    ? el.series
    : [{ name: el.chartTitle || "数据系列", values, color: `#${accentHex}` }];

  const serXml = rawSeries.map((ser, sIdx) => {
    const sVals = Array.isArray(ser.values) && ser.values.length > 0 ? ser.values : values;
    const n = Math.min(labels.length, sVals.length);
    const catPts = Array.from({ length: n }, (_, i) => `<c:pt idx="${i}"><c:v>${ooxmlEscape(labels[i])}</c:v></c:pt>`).join("");
    const valPts = Array.from({ length: n }, (_, i) => `<c:pt idx="${i}"><c:v>${Number.isFinite(Number(sVals[i])) ? Number(sVals[i]) : 0}</c:v></c:pt>`).join("");
    const serHex = ser.color ? hexColorOnly(ser.color, seriesPalette[sIdx % seriesPalette.length]) : seriesPalette[sIdx % seriesPalette.length];
    const serSpPr = isPie
      ? Array.from({ length: n }, (_, i) => `<c:dPt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${seriesPalette[i % seriesPalette.length]}"/></a:solidFill></c:spPr></c:dPt>`).join("")
      : (el.chartType === "line"
        ? `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${serHex}"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>`
        : `<c:spPr><a:solidFill><a:srgbClr val="${serHex}"/></a:solidFill></c:spPr>`);
    const sName = ooxmlEscape(ser.name || `${el.chartTitle || "系列"} ${sIdx + 1}`);
    return `<c:ser><c:idx val="${sIdx}"/><c:order val="${sIdx}"/><c:tx><c:v>${sName}</c:v></c:tx>${serSpPr}<c:cat><c:strLit><c:ptCount val="${n}"/>${catPts}</c:strLit></c:cat><c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${n}"/>${valPts}</c:numLit></c:val></c:ser>`;
  }).join("");

  const axesXml = `<c:catAx><c:axId val="111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222"/><c:crosses val="autoZero"/></c:catAx><c:valAx><c:axId val="222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:tickLblPos val="nextTo"/><c:crossAx val="111111"/><c:crosses val="autoZero"/></c:valAx>`;

  let plotXml = "";
  if (isPie) {
    plotXml = `<c:pieChart><c:varyColors val="1"/>${serXml}</c:pieChart>`;
  } else if (el.chartType === "line") {
    plotXml = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${serXml}<c:axId val="111111"/><c:axId val="222222"/></c:lineChart>${axesXml}`;
  } else {
    plotXml = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${serXml}<c:axId val="111111"/><c:axId val="222222"/></c:barChart>${axesXml}`;
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:lang val="zh-CN"/>
  <c:roundedCorners val="0"/>
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1400" b="1"/><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>
    <c:autoTitleDeleted val="0"/>
    <c:plotArea><c:layout/>${plotXml}</c:plotArea>
    <c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="1"/>
  </c:chart>
</c:chartSpace>`;
}

function parseInlineCssMap(styleStr) {
  const out = {};
  if (!styleStr) return out;
  for (const part of String(styleStr).split(";")) {
    const colon = part.indexOf(":");
    if (colon <= 0) continue;
    const k = part.slice(0, colon).trim().toLowerCase();
    const v = part.slice(colon + 1).trim();
    if (k && v) out[k] = v;
  }
  return out;
}

function tryBuildParasFromRichHtml(el, defAlgn, defSz, defColHex, defBold, defFontFamily) {
  const html = String(el.richHtml || "").trim();
  if (!html || !/<span\b|<div\b/i.test(html)) return null;
  const plainTarget = String(el.text || "").replace(/\s+/g, " ").trim();
  const strippedHtmlText = ooxmlUnescape(
    html
      .replace(/<br\s*\/?>/gi, "\n")
      .replace(/<\/div>/gi, "\n")
      .replace(/<[^>]+>/g, "")
      .replace(/&nbsp;/gi, " ")
  ).replace(/\s+/g, " ").trim();
  if (plainTarget && strippedHtmlText !== plainTarget) return null;

  const pBlocks = [];
  const divRe = /<div\b([^>]*)>([\s\S]*?)<\/div>/gi;
  let dm;
  while ((dm = divRe.exec(html)) !== null) {
    pBlocks.push({ attrs: dm[1], inner: dm[2] });
  }
  if (pBlocks.length === 0) pBlocks.push({ attrs: "", inner: html });

  const algnMap = { center: "ctr", right: "r", justify: "just", left: "l" };
  const paras = [];
  for (const pb of pBlocks) {
    const pStyleM = pb.attrs.match(/style="([^"]*)"/i);
    const pCss = parseInlineCssMap(pStyleM ? pStyleM[1] : "");
    const pAlgn = algnMap[pCss["text-align"]] || defAlgn;
    let pPrInner = "";
    let marLAttr = "";
    if (pCss["padding-left"]) {
      const px = parseFloat(pCss["padding-left"]);
      if (px > 0) marLAttr = ` marL="${Math.round(px * 12700)}"`;
    }
    if (pCss["line-height"]) {
      const lh = parseFloat(pCss["line-height"]);
      if (lh >= 0.8 && lh <= 4) {
        pPrInner += `<a:lnSpc><a:spcPct val="${Math.round(lh * 100000)}"/></a:lnSpc>`;
      }
    }
    const pPrXml = pPrInner ? `<a:pPr algn="${pAlgn}"${marLAttr}>${pPrInner}</a:pPr>` : `<a:pPr algn="${pAlgn}"${marLAttr}/>`;

    const runsXml = [];
    const tokenRe = /<br\s*\/?>|<span\b([^>]*)>([\s\S]*?)<\/span>|([^<]+)/gi;
    let tm;
    while ((tm = tokenRe.exec(pb.inner)) !== null) {
      if (/^<br/i.test(tm[0])) {
        runsXml.push(`<a:br/>`);
        continue;
      }
      const spanAttrs = tm[1];
      const rawTxt = ooxmlUnescape((spanAttrs !== undefined ? tm[2] : tm[3]).replace(/&nbsp;/gi, " ").replace(/<[^>]+>/g, ""));
      if (!rawTxt) continue;
      const rCss = parseInlineCssMap(spanAttrs ? (spanAttrs.match(/style="([^"]*)"/i)?.[1] || "") : "");
      const rSz = rCss["font-size"] ? Math.max(600, Math.min(9600, Math.round(parseFloat(rCss["font-size"]) * 100))) : defSz;
      const rBold = rCss["font-weight"]
        ? (rCss["font-weight"] === "bold" || Number(rCss["font-weight"]) >= 600)
        : defBold;
      const rItalic = rCss["font-style"] === "italic" || !!el.italic;
      const dec = (rCss["text-decoration"] || "").toLowerCase();
      const rUnder = dec.includes("underline") || !!el.underline;
      const rStrike = dec.includes("line-through") || !!el.strike;
      const rColParsed = parseCssColorRgba(rCss["color"], defColHex);
      const rFillXml = rColParsed ? `<a:solidFill>${buildPptSrgbClrXml(rColParsed)}</a:solidFill>` : `<a:solidFill><a:srgbClr val="${defColHex}"/></a:solidFill>`;
      const rFont = resolveOfficeFontPair(rCss["font-family"] || defFontFamily || "Microsoft YaHei", "Calibri", "Microsoft YaHei");
      const rAttrs = `${rBold ? ' b="1"' : ""}${rItalic ? ' i="1"' : ""}${rUnder ? ' u="sng"' : ""}${rStrike ? ' strike="sngStrike"' : ""}`;
      runsXml.push(`<a:r><a:rPr lang="zh-CN" sz="${rSz}"${rAttrs} dirty="0">${rFillXml}<a:latin typeface="${ooxmlEscape(rFont.ascii)}"/><a:ea typeface="${ooxmlEscape(rFont.eastAsia)}"/></a:rPr><a:t>${ooxmlEscape(rawTxt)}</a:t></a:r>`);
    }
    if (runsXml.length === 0) {
      paras.push(`<a:p>${pPrXml}<a:endParaRPr lang="zh-CN" sz="${defSz}"/></a:p>`);
    } else {
      paras.push(`<a:p>${pPrXml}${runsXml.join("")}</a:p>`);
    }
  }
  return paras.length > 0 ? paras.join("") : null;
}

function buildPptParagraphXml({ text, align = "l", fontSize = 14, color = "#181715", bold = false, italic = false, underline = false, strike = false, fontFamily = "Microsoft YaHei", spaceAfterPt = 0, lineHeight = 0 }) {
  const sz = Math.max(600, Math.min(9600, Math.round((Number(fontSize) || 14) * 100)));
  const colFill = buildPptSolidFillXml(color, `<a:solidFill><a:srgbClr val="181715"/></a:solidFill>`);
  const fPair = resolveOfficeFontPair(fontFamily || "Microsoft YaHei", "Calibri", "Microsoft YaHei");
  const rAttrs = `${bold ? ' b="1"' : ""}${italic ? ' i="1"' : ""}${underline ? ' u="sng"' : ""}${strike ? ' strike="sngStrike"' : ""}`;
  let pPrInner = "";
  if (lineHeight > 0.8) {
    pPrInner += `<a:lnSpc><a:spcPct val="${Math.round(lineHeight * 100000)}"/></a:lnSpc>`;
  }
  if (spaceAfterPt > 0) {
    pPrInner += `<a:spcAft><a:spcPts val="${Math.round(spaceAfterPt * 100)}"/></a:spcAft>`;
  }
  const pPrXml = pPrInner ? `<a:pPr algn="${align}">${pPrInner}</a:pPr>` : `<a:pPr algn="${align}"/>`;
  const lines = String(text ?? "").split("\n");
  return lines.map(line => {
    if (!line) return `<a:p>${pPrXml}<a:endParaRPr lang="zh-CN" sz="${sz}"/></a:p>`;
    return `<a:p>${pPrXml}<a:r><a:rPr lang="zh-CN" sz="${sz}"${rAttrs} dirty="0">${colFill}<a:latin typeface="${ooxmlEscape(fPair.ascii)}"/><a:ea typeface="${ooxmlEscape(fPair.eastAsia)}"/></a:rPr><a:t>${ooxmlEscape(line)}</a:t></a:r></a:p>`;
  }).join("");
}

function makePptBoxSpXml({ id, name, xPx, yPx, wPx, hPx, prst = "roundRect", radiusPx = 0, bg = "", borderColor = "", borderWidth = 1, borderDash = "", vAlign = "t", ins = [10, 8, 10, 8], parasXml = "" }) {
  const EMU = 12700;
  const x = Math.round(xPx * EMU);
  const y = Math.round(yPx * EMU);
  const w = Math.max(EMU, Math.round(wPx * EMU));
  const h = Math.max(EMU, Math.round(hPx * EMU));
  const safePrst = PPT_VALID_PRST_GEOMS.has(prst) ? prst : "rect";
  let avLstXml = "<a:avLst/>";
  if (safePrst === "roundRect" && radiusPx > 0) {
    const minDim = Math.max(1, Math.min(wPx, hPx));
    const adj = Math.max(0, Math.min(50000, Math.round((radiusPx / minDim) * 100000)));
    avLstXml = `<a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst>`;
  }
  const fillXml = buildPptGradientFillXml(bg) || buildPptSolidFillXml(bg, "<a:noFill/>");
  const bdrParsed = parseCssColorRgba(borderColor, "");
  const dashMap = { dashed: "dash", dotted: "sysDot" };
  const dashXml = dashMap[borderDash] ? `<a:prstDash val="${dashMap[borderDash]}"/>` : "";
  const lnXml = bdrParsed
    ? `<a:ln w="${Math.max(9525, Math.round((Number(borderWidth) || 1) * EMU))}"><a:solidFill>${buildPptSrgbClrXml(bdrParsed)}</a:solidFill>${dashXml}</a:ln>`
    : `<a:ln><a:noFill/></a:ln>`;
  const bodyParas = parasXml || `<a:p><a:endParaRPr lang="zh-CN"/></a:p>`;
  const [lPx, tPx, rPx, bPx] = ins;
  return `<p:sp>
    <p:nvSpPr><p:cNvPr id="${id}" name="${ooxmlEscape(name || `Shape ${id}`)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${safePrst}">${avLstXml}</a:prstGeom>${fillXml}${lnXml}</p:spPr>
    <p:txBody><a:bodyPr wrap="square" anchor="${vAlign}" lIns="${Math.round(lPx * EMU)}" tIns="${Math.round(tPx * EMU)}" rIns="${Math.round(rPx * EMU)}" bIns="${Math.round(bPx * EMU)}"/><a:lstStyle/>${bodyParas}</p:txBody>
  </p:sp>`;
}

function buildDiagramGroupXml(el, nextIdFn, eIdx) {
  const EMU = 12700;
  const gx = Number(el.x) || 72;
  const gy = Number(el.y) || 140;
  const gw = Math.max(160, Number(el.w) || 736);
  const gh = Math.max(100, Number(el.h) || 240);
  const grpId = nextIdFn();
  const kind = String(el.diagramKind || "steps").toLowerCase();
  const cardBg = el.bg || "#FFFFFF";
  const fg = el.color || "#181715";
  const sub = el.subColor || "#64748B";
  const accent = el.accent || "#2563EB";
  const isDark = ooxmlColorLuminance(`#${hexColorOnly(cardBg, "FFFFFF")}`) < 96;
  const subCardBg = isDark ? "rgba(255,255,255,0.06)" : "rgba(15,23,42,0.035)";
  const subBorder = isDark ? "rgba(255,255,255,0.14)" : "rgba(148,163,184,0.35)";
  const children = [];

  if (kind === "codecard") {
    const winBg = el.bg || "#111827";
    const codeFg = el.color || "#E5E7EB";
    children.push(makePptBoxSpXml({
      id: nextIdFn(), name: "Code Window", xPx: gx, yPx: gy, wPx: gw, hPx: gh,
      prst: "roundRect", radiusPx: 12, bg: winBg, borderColor: "rgba(255,255,255,0.14)", borderWidth: 1
    }));
    children.push(makePptBoxSpXml({
      id: nextIdFn(), name: "Code Titlebar", xPx: gx, yPx: gy, wPx: gw, hPx: 36,
      prst: "roundRect", radiusPx: 12, bg: "rgba(255,255,255,0.05)", vAlign: "ctr", ins: [68, 4, 14, 4],
      parasXml: buildPptParagraphXml({ text: el.title || "code.ts", fontSize: 12, color: "#94A3B8", bold: true, fontFamily: "Consolas" })
    }));
    const dots = ["#EF4444", "#F59E0B", "#10B981"];
    dots.forEach((dc, di) => {
      children.push(makePptBoxSpXml({
        id: nextIdFn(), name: `Dot ${di + 1}`, xPx: gx + 16 + di * 16, yPx: gy + 13, wPx: 10, hPx: 10,
        prst: "ellipse", bg: dc
      }));
    });
    children.push(makePptBoxSpXml({
      id: nextIdFn(), name: "Code Body", xPx: gx + 14, yPx: gy + 44, wPx: gw - 28, hPx: Math.max(40, gh - 54),
      prst: "rect", bg: "transparent", vAlign: "t", ins: [6, 4, 6, 4],
      parasXml: buildPptParagraphXml({ text: el.code || el.text || "", fontSize: 13, color: codeFg, fontFamily: "Consolas", lineHeight: 1.35 })
    }));
  } else {
    children.push(makePptBoxSpXml({
      id: nextIdFn(), name: "Diagram Frame", xPx: gx, yPx: gy, wPx: gw, hPx: gh,
      prst: "roundRect", radiusPx: 14, bg: cardBg, borderColor: subBorder, borderWidth: 1
    }));
    let bodyTop = gy + 16;
    if (el.title) {
      children.push(makePptBoxSpXml({
        id: nextIdFn(), name: "Diagram Header", xPx: gx + 20, yPx: gy + 14, wPx: gw - 40, hPx: 32,
        prst: "rect", bg: "transparent", vAlign: "ctr", ins: [2, 2, 2, 2],
        parasXml: buildPptParagraphXml({ text: el.title, fontSize: 17, color: fg, bold: true })
      }));
      bodyTop = gy + 54;
    }
    const bodyH = Math.max(48, (gy + gh - 16) - bodyTop);
    const items = Array.isArray(el.items) && el.items.length > 0
      ? el.items
      : [{ tag: "01", title: "要点一", desc: el.text || "" }, { tag: "02", title: "要点二", desc: "" }];

    if (kind === "timeline") {
      const n = Math.max(1, items.length);
      const padX = 24;
      const trackY = bodyTop + 18;
      children.push(makePptBoxSpXml({
        id: nextIdFn(), name: "Timeline Track", xPx: gx + padX + 20, yPx: trackY, wPx: Math.max(40, gw - padX * 2 - 40), hPx: 3,
        prst: "rect", bg: accent
      }));
      const gap = 12;
      const colW = (gw - padX * 2 - gap * (n - 1)) / n;
      items.forEach((it, idx) => {
        const cx = gx + padX + idx * (colW + gap);
        children.push(makePptBoxSpXml({
          id: nextIdFn(), name: `Milestone Tag ${idx + 1}`, xPx: cx + (colW - 56) / 2, yPx: bodyTop + 4, wPx: 56, hPx: 28,
          prst: "roundRect", radiusPx: 14, bg: accent, vAlign: "ctr", ins: [4, 2, 4, 2],
          parasXml: buildPptParagraphXml({ text: it.tag || `${idx + 1}`, align: "ctr", fontSize: 11, color: "#FFFFFF", bold: true })
        }));
        const cardY = bodyTop + 42;
        const cardH = Math.max(44, bodyH - 44);
        const pXml = buildPptParagraphXml({ text: it.title || "", align: "ctr", fontSize: 14, color: fg, bold: true, spaceAfterPt: 4 })
          + (it.desc ? buildPptParagraphXml({ text: it.desc, align: "ctr", fontSize: 11.5, color: sub }) : "");
        children.push(makePptBoxSpXml({
          id: nextIdFn(), name: `Milestone Card ${idx + 1}`, xPx: cx, yPx: cardY, wPx: colW, hPx: cardH,
          prst: "roundRect", radiusPx: 10, bg: subCardBg, borderColor: subBorder, vAlign: "ctr", ins: [8, 8, 8, 8],
          parasXml: pXml
        }));
      });
    } else if (kind === "compare") {
      const padX = 22;
      const gap = 18;
      const colW = (gw - padX * 2 - gap) / 2;
      const leftParas = buildPptParagraphXml({ text: el.leftTitle || "方案 A", fontSize: 15, color: sub, bold: true, spaceAfterPt: 6 })
        + buildPptParagraphXml({ text: el.leftText || "", fontSize: 12.5, color: fg, lineHeight: 1.35 });
      children.push(makePptBoxSpXml({
        id: nextIdFn(), name: "Compare Left", xPx: gx + padX, yPx: bodyTop, wPx: colW, hPx: bodyH,
        prst: "roundRect", radiusPx: 10, bg: subCardBg, borderColor: subBorder, vAlign: "t", ins: [14, 12, 14, 12],
        parasXml: leftParas
      }));
      const rightParas = buildPptParagraphXml({ text: el.rightTitle || "方案 B", fontSize: 15, color: accent, bold: true, spaceAfterPt: 6 })
        + buildPptParagraphXml({ text: el.rightText || "", fontSize: 12.5, color: fg, lineHeight: 1.35 });
      children.push(makePptBoxSpXml({
        id: nextIdFn(), name: "Compare Right", xPx: gx + padX + colW + gap, yPx: bodyTop, wPx: colW, hPx: bodyH,
        prst: "roundRect", radiusPx: 10, bg: subCardBg, borderColor: accent, borderWidth: 1.5, vAlign: "t", ins: [14, 12, 14, 12],
        parasXml: rightParas
      }));
    } else if (kind === "swot") {
      const padX = 22;
      const gap = 12;
      const colW = (gw - padX * 2 - gap) / 2;
      const rowH = (bodyH - gap) / 2;
      const swotAccents = [accent, "#F59E0B", "#10B981", "#EF4444"];
      items.slice(0, 4).forEach((it, idx) => {
        const r = Math.floor(idx / 2);
        const c = idx % 2;
        const qx = gx + padX + c * (colW + gap);
        const qy = bodyTop + r * (rowH + gap);
        const qCol = swotAccents[idx % 4];
        const pXml = buildPptParagraphXml({ text: `${it.tag ? `${it.tag}  ` : ""}${it.title || ""}`, fontSize: 13.5, color: qCol, bold: true, spaceAfterPt: 4 })
          + (it.desc ? buildPptParagraphXml({ text: it.desc, fontSize: 11.5, color: fg, lineHeight: 1.25 }) : "");
        children.push(makePptBoxSpXml({
          id: nextIdFn(), name: `SWOT ${idx + 1}`, xPx: qx, yPx: qy, wPx: colW, hPx: rowH,
          prst: "roundRect", radiusPx: 10, bg: subCardBg, borderColor: qCol, borderWidth: 1.2, vAlign: "ctr", ins: [12, 8, 12, 8],
          parasXml: pXml
        }));
      });
    } else if (kind === "funnel") {
      const n = Math.max(1, items.length);
      const gap = 8;
      const barH = Math.max(24, (bodyH - gap * (n - 1)) / n);
      const maxBarW = gw - 48;
      items.forEach((it, idx) => {
        const ratio = n === 1 ? 1 : (1 - idx * (0.44 / (n - 1)));
        const bw = Math.round(maxBarW * ratio);
        const bx = gx + (gw - bw) / 2;
        const by = bodyTop + idx * (barH + gap);
        const alpha = Math.max(0.28, 0.92 - idx * 0.16);
        const aHex = hexColorOnly(accent, "2563EB");
        const r = parseInt(aHex.slice(0, 2), 16);
        const g = parseInt(aHex.slice(2, 4), 16);
        const b = parseInt(aHex.slice(4, 6), 16);
        const label = [it.tag, it.title, it.desc].filter(Boolean).join("  ·  ");
        children.push(makePptBoxSpXml({
          id: nextIdFn(), name: `Funnel Stage ${idx + 1}`, xPx: bx, yPx: by, wPx: bw, hPx: barH,
          prst: "roundRect", radiusPx: 8, bg: `rgba(${r},${g},${b},${alpha.toFixed(2)})`, borderColor: accent, vAlign: "ctr", ins: [12, 4, 12, 4],
          parasXml: buildPptParagraphXml({ text: label, align: "ctr", fontSize: 12.5, color: "#FFFFFF", bold: true })
        }));
      });
    } else {
      // steps (default)
      const n = Math.max(1, items.length);
      const padX = 22;
      const arrowSpace = n > 1 ? 22 : 0;
      const colW = (gw - padX * 2 - arrowSpace * (n - 1)) / n;
      items.forEach((it, idx) => {
        const cx = gx + padX + idx * (colW + arrowSpace);
        const pXml = buildPptParagraphXml({ text: it.tag || `0${idx + 1}`, fontSize: 11.5, color: accent, bold: true, spaceAfterPt: 3 })
          + buildPptParagraphXml({ text: it.title || "", fontSize: 14.5, color: fg, bold: true, spaceAfterPt: 4 })
          + (it.desc ? buildPptParagraphXml({ text: it.desc, fontSize: 11.5, color: sub, lineHeight: 1.3 }) : "");
        children.push(makePptBoxSpXml({
          id: nextIdFn(), name: `Step ${idx + 1}`, xPx: cx, yPx: bodyTop, wPx: colW, hPx: bodyH,
          prst: "roundRect", radiusPx: 10, bg: subCardBg, borderColor: subBorder, vAlign: "ctr", ins: [12, 10, 12, 10],
          parasXml: pXml
        }));
        if (idx < n - 1) {
          children.push(makePptBoxSpXml({
            id: nextIdFn(), name: `Step Arrow ${idx + 1}`, xPx: cx + colW + 4, yPx: bodyTop + bodyH / 2 - 8, wPx: 14, hPx: 16,
            prst: "rightArrow", bg: accent
          }));
        }
      });
    }
  }

  const xE = Math.round(gx * EMU);
  const yE = Math.round(gy * EMU);
  const wE = Math.round(gw * EMU);
  const hE = Math.round(gh * EMU);
  return `<p:grpSp>
    <p:nvGrpSpPr><p:cNvPr id="${grpId}" name="Diagram ${eIdx + 1}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="${xE}" y="${yE}"/><a:ext cx="${wE}" cy="${hE}"/><a:chOff x="${xE}" y="${yE}"/><a:chExt cx="${wE}" cy="${hE}"/></a:xfrm></p:grpSpPr>
    ${children.join("\n")}
  </p:grpSp>`;
}

function buildPptTransitionXml(transitionKind) {
  const k = String(transitionKind || "").trim().toLowerCase();
  if (!k || k === "none") return "";
  if (k === "fade") return `<p:transition spd="med"><p:fade/></p:transition>`;
  if (k === "push" || k === "slide") return `<p:transition spd="med"><p:push dir="l"/></p:transition>`;
  if (k === "zoom") return `<p:transition spd="med"><p:zoom dir="in"/></p:transition>`;
  if (k === "wipe") return `<p:transition spd="med"><p:wipe dir="l"/></p:transition>`;
  if (k === "split") return `<p:transition spd="med"><p:split orient="horz" dir="out"/></p:transition>`;
  return "";
}

export function buildRichPptxFiles(slides, opts = {}) {
  const safeSlides = Array.isArray(slides) && slides.length > 0 ? slides : [{ bg: "#FFFFFF", elements: [] }];
  const slideW = safeSlides[0]?.slideW || 960;
  const slideH = safeSlides[0]?.slideH || 540;
  const EMU = 12700;
  const sldCx = Math.round(slideW * EMU);
  const sldCy = Math.round(slideH * EMU);
  const sldSzType = Math.abs(slideW / slideH - 4 / 3) < 0.05 ? ' type="screen4x3"' : "";
  const masterOpts = (opts && typeof opts.master === "object" && opts.master) ? opts.master : null;
  const deckTransition = opts?.transition || slides?.transition || "";

  const files = [];
  let extraOverrides = "";
  let sldIdLst = "";
  let presRels = `<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`
    + `<Relationship Id="rIdTheme1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`
    + `<Relationship Id="rIdPresProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>`
    + `<Relationship Id="rIdViewProps" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>`
    + `<Relationship Id="rIdTableStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>`;
  const mediaExts = new Set();
  let mediaCounter = 1;
  let chartCounter = 1;
  let notesCounter = 1;

  safeSlides.forEach((slide, idx) => {
    const num = idx + 1;
    extraOverrides += `<Override PartName="/ppt/slides/slide${num}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
    sldIdLst += `<p:sldId id="${256 + idx}" r:id="rIdSlide${num}"/>`;
    presRels += `<Relationship Id="rIdSlide${num}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${num}.xml"/>`;

    let slideRels = `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`;
    let relSeq = 2;
    let shapeIdSeq = 2;
    const nextShapeId = () => shapeIdSeq++;

    const gradBgXml = buildPptGradientFillXml(slide.bg);
    const bgFillXml = gradBgXml || buildPptSolidFillXml(slide.bgColor || slide.bg, `<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>`);
    const bgXml = `<p:bg><p:bgPr>${bgFillXml}<a:effectLst/></p:bgPr></p:bg>`;

    let shapesXml = "";
    const applyMasterOnSlide = masterOpts && !(masterOpts.skipCover && idx === 0);
    if (applyMasterOnSlide && masterOpts.accentStripe) {
      const firstAccentEl = (slide.elements || []).find(e => e && e.accent);
      const stripeColor = masterOpts.accentColor || firstAccentEl?.accent || "#2563EB";
      shapesXml += makePptBoxSpXml({
        id: nextShapeId(), name: "Master Accent Stripe", xPx: 0, yPx: 0, wPx: slideW, hPx: 5,
        prst: "rect", bg: stripeColor
      });
    }

    (slide.elements || []).forEach((el, eIdx) => {
      if (el.type === "diagram") {
        shapesXml += buildDiagramGroupXml(el, nextShapeId, eIdx);
        return;
      }

      const xPx = Number(el.x) || 0;
      const yPx = Number(el.y) || 0;
      const wPx = Number(el.w) || 200;
      const hPx = Number(el.h) || 40;
      const x = Math.round(xPx * EMU);
      const y = Math.round(yPx * EMU);
      const w = Math.max(EMU, Math.round(wPx * EMU));
      const h = Math.max(EMU, Math.round(hPx * EMU));
      const rotDegRaw = Number(el.rotation ?? el.rotate ?? 0) || 0;
      const rotDeg = ((rotDegRaw % 360) + 360) % 360;
      const rotAttr = rotDeg ? ` rot="${Math.round(rotDeg * 60000)}"` : "";
      const flipAttrs = `${el.flipH ? ' flipH="1"' : ""}${el.flipV ? ' flipV="1"' : ""}`;

      if (el.type === "card" && (el.title || el.accent)) {
        const grpId = nextShapeId();
        const cardParas = (el.title ? buildPptParagraphXml({ text: el.title, fontSize: Number(el.titleSize) || 18, color: el.color || "#181715", bold: true, fontFamily: el.fontFamily, spaceAfterPt: 8 }) : "")
          + (el.text ? buildPptParagraphXml({ text: el.text, fontSize: Number(el.fontSize) || 14, color: el.subColor || el.color || "#475569", fontFamily: el.fontFamily, lineHeight: 1.35 }) : "");
        const cardBody = makePptBoxSpXml({
          id: nextShapeId(), name: `Card Body ${eIdx + 1}`, xPx, yPx, wPx, hPx,
          prst: "roundRect", radiusPx: Number(el.radius) || 12,
          bg: el.bg || "#FFFFFF", borderColor: el.borderColor || "rgba(148,163,184,0.28)", borderWidth: Number(el.borderWidth) || 1,
          vAlign: "t", ins: [18, 20, 18, 16], parasXml: cardParas
        });
        const accentBar = el.accent
          ? makePptBoxSpXml({
            id: nextShapeId(), name: `Card Accent ${eIdx + 1}`, xPx: xPx + 16, yPx: yPx + 1, wPx: Math.max(24, Math.min(72, wPx - 32)), hPx: 4,
            prst: "roundRect", radiusPx: 2, bg: el.accent
          })
          : "";
        shapesXml += `<p:grpSp>
          <p:nvGrpSpPr><p:cNvPr id="${grpId}" name="Card ${eIdx + 1}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr><a:xfrm${rotAttr}${flipAttrs}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/><a:chOff x="${x}" y="${y}"/><a:chExt cx="${w}" cy="${h}"/></a:xfrm></p:grpSpPr>
          ${cardBody}${accentBar}
        </p:grpSp>`;
        return;
      }

      if (el.type === "metric") {
        const shId = nextShapeId();
        const metricParas = buildPptParagraphXml({
          text: String(el.value ?? ""), align: el.align === "center" ? "ctr" : "l",
          fontSize: Number(el.valueSize) || 36, color: el.color || el.accent || "#2563EB", bold: true, fontFamily: el.fontFamily, spaceAfterPt: 6
        }) + buildPptParagraphXml({
          text: String(el.label ?? ""), align: el.align === "center" ? "ctr" : "l",
          fontSize: Number(el.fontSize) || 13, color: el.subColor || "#64748B", fontFamily: el.fontFamily
        });
        shapesXml += makePptBoxSpXml({
          id: shId, name: `Metric ${eIdx + 1}`, xPx, yPx, wPx, hPx,
          prst: "roundRect", radiusPx: Number(el.radius) || 12,
          bg: el.bg || "#FFFFFF", borderColor: el.borderColor || "rgba(148,163,184,0.25)", borderWidth: Number(el.borderWidth) || 1,
          vAlign: "ctr", ins: [20, 14, 20, 14], parasXml: metricParas
        });
        return;
      }

      const shId = nextShapeId();
      const imgSrc = el.imgUrl || el.src;
      if (el.type === "image" && imgSrc) {
        const img = dataUrlToBytes(imgSrc);
        if (img) {
          const rId = `rId${relSeq++}`;
          const mName = `image${mediaCounter++}.${img.ext}`;
          mediaExts.add(img.ext);
          files.push({ name: `ppt/media/${mName}`, data: img.bytes });
          slideRels += `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mName}"/>`;
          const picPrst = PPT_VALID_PRST_GEOMS.has(el.prstGeom) ? el.prstGeom : "rect";
          shapesXml += `<p:pic>
            <p:nvPicPr><p:cNvPr id="${shId}" name="${ooxmlEscape(el.title || mName)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
            <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
            <p:spPr><a:xfrm${rotAttr}${flipAttrs}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${picPrst}"><a:avLst/></a:prstGeom></p:spPr>
          </p:pic>`;
          return;
        }
      }

      if (el.type === "connector" || el.type === "line") {
        const lnParsed = parseCssColorRgba(el.color || el.borderColor, "64748B");
        const lnW = Math.max(12700, Math.round((Number(el.borderWidth || el.strokeWidth) || 2) * EMU));
        const dashMap = { dashed: "dash", dotted: "sysDot" };
        const dashXml = dashMap[el.borderDash] ? `<a:prstDash val="${dashMap[el.borderDash]}"/>` : "";
        const hasHead = (el.headType && el.headType !== "none") || !!el.arrowStart;
        const hasTail = (el.tailType && el.tailType !== "none") || !!el.arrowEnd;
        const headXml = hasHead ? `<a:headEnd type="triangle" w="med" len="med"/>` : "";
        const tailXml = hasTail ? `<a:tailEnd type="triangle" w="med" len="med"/>` : "";
        shapesXml += `<p:cxnSp>
          <p:nvCxnSpPr><p:cNvPr id="${shId}" name="Connector ${eIdx + 1}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
          <p:spPr><a:xfrm${rotAttr}${flipAttrs}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${Math.max(0, Math.round((Number(el.h) || 0) * EMU))}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="${lnW}"><a:solidFill>${buildPptSrgbClrXml(lnParsed)}</a:solidFill>${dashXml}${headXml}${tailXml}</a:ln></p:spPr>
        </p:cxnSp>`;
        return;
      }

      if (el.type === "chart") {
        const cNum = chartCounter++;
        const rId = `rId${relSeq++}`;
        const chartPart = `ppt/charts/chart${cNum}.xml`;
        files.push({ name: chartPart, data: buildNativeChartXml(el) });
        extraOverrides += `<Override PartName="/${chartPart}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`;
        slideRels += `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${cNum}.xml"/>`;
        shapesXml += `<p:graphicFrame>
          <p:nvGraphicFramePr><p:cNvPr id="${shId}" name="${ooxmlEscape(el.chartTitle || `Chart ${cNum}`)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${rId}"/></a:graphicData></a:graphic>
        </p:graphicFrame>`;
        return;
      }

      if (el.type === "table" && ((Array.isArray(el.richRows) && el.richRows.length > 0) || (Array.isArray(el.rows) && el.rows.length > 0))) {
        const useRich = Array.isArray(el.richRows) && el.richRows.length > 0;
        const srcRows = useRich
          ? el.richRows
          : el.rows.map((r, ri) => ({
            heightPx: 0,
            cells: (Array.isArray(r) ? r : []).map(item => (item && typeof item === "object")
              ? {
                text: String(item.text ?? ""),
                colspan: item.colspan || 1,
                rowspan: item.rowspan || 1,
                bg: item.bg || (ri === 0 ? "#EFF6FF" : "#FFFFFF"),
                color: item.color || "#181715",
                bold: !!item.bold,
                italic: !!item.italic,
                underline: !!item.underline,
                fontFamily: item.fontFamily || "",
                align: item.align || "left"
              }
              : { text: String(item ?? ""), colspan: 1, rowspan: 1, bg: ri === 0 ? "#EFF6FF" : "#FFFFFF", color: "#181715", bold: ri === 0, align: "left" })
          }));

        // Construct exact rectangular grid so every <a:tr> has the EXACT same <a:tc> count (strict PowerPoint requirement!)
        const matrix = [];
        let colCnt = 1;
        for (let r = 0; r < srcRows.length; r++) {
          if (!matrix[r]) matrix[r] = [];
          let c = 0;
          for (const cell of (srcRows[r].cells || [])) {
            while (matrix[r][c]) c++;
            const cs = Math.max(1, parseInt(cell.colspan || 1, 10) || 1);
            const rs = Math.max(1, parseInt(cell.rowspan || 1, 10) || 1);
            matrix[r][c] = { kind: "start", cell, cs, rs };
            for (let cc = 1; cc < cs; cc++) matrix[r][c + cc] = { kind: "hMerge" };
            for (let rr = 1; rr < rs; rr++) {
              if (!matrix[r + rr]) matrix[r + rr] = [];
              matrix[r + rr][c] = { kind: "vMerge", cs };
              for (let cc = 1; cc < cs; cc++) matrix[r + rr][c + cc] = { kind: "hvMerge" };
            }
            c += cs;
            if (c > colCnt) colCnt = c;
          }
          if (matrix[r].length > colCnt) colCnt = matrix[r].length;
        }

        let colWidthsEmu;
        if (Array.isArray(el.colWidthsPct) && el.colWidthsPct.length === colCnt) {
          const pctSum = el.colWidthsPct.reduce((a, b) => a + (Number(b) || 0), 0) || 100;
          colWidthsEmu = el.colWidthsPct.map(p => Math.max(EMU * 20, Math.round((w * (Number(p) || (100 / colCnt))) / pctSum)));
          const diff = w - colWidthsEmu.reduce((a, b) => a + b, 0);
          colWidthsEmu[colCnt - 1] = Math.max(EMU * 20, colWidthsEmu[colCnt - 1] + diff);
        } else {
          const colW = Math.round(w / colCnt);
          colWidthsEmu = Array.from({ length: colCnt }, () => colW);
        }
        const defRowH = Math.max(EMU * 20, Math.round(h / Math.max(1, matrix.length)));
        const gridXml = colWidthsEmu.map(cw => `<a:gridCol w="${cw}"/>`).join("");
        const cellBorderXml = `<a:lnL w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnL><a:lnR w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnR><a:lnT w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnT><a:lnB w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:lnB>`;
        const algnMap = { center: "ctr", right: "r", justify: "just", left: "l" };

        const trsXml = matrix.map((mRow, rIdx) => {
          const rh = srcRows[rIdx]?.heightPx ? Math.max(EMU * 18, Math.round(srcRows[rIdx].heightPx * EMU)) : defRowH;
          let tcs = "";
          for (let c = 0; c < colCnt; c++) {
            const slot = mRow[c];
            if (!slot) {
              tcs += `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></a:txBody><a:tcPr>${cellBorderXml}</a:tcPr></a:tc>`;
            } else if (slot.kind === "hMerge") {
              tcs += `<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></a:txBody><a:tcPr/></a:tc>`;
            } else if (slot.kind === "vMerge") {
              const gs = slot.cs > 1 ? ` gridSpan="${slot.cs}"` : "";
              tcs += `<a:tc${gs} vMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></a:txBody><a:tcPr/></a:tc>`;
            } else if (slot.kind === "hvMerge") {
              tcs += `<a:tc hMerge="1" vMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></a:txBody><a:tcPr/></a:tc>`;
            } else {
              const cell = slot.cell;
              const spanAttrs = `${slot.cs > 1 ? ` gridSpan="${slot.cs}"` : ""}${slot.rs > 1 ? ` rowSpan="${slot.rs}"` : ""}`;
              const fillXmlCell = buildPptGradientFillXml(cell.bg) || buildPptSolidFillXml(cell.primaryBg || cell.bg, "");
              const txtCol = buildPptSolidFillXml(cell.color, "");
              const cellRAttrs = `${cell.bold ? ' b="1"' : ""}${cell.italic ? ' i="1"' : ""}${cell.underline ? ' u="sng"' : ""}`;
              const cellFontPair = cell.fontFamily ? resolveOfficeFontPair(cell.fontFamily, "Calibri", "Microsoft YaHei") : null;
              const cellFontXml = cellFontPair
                ? `<a:latin typeface="${ooxmlEscape(cellFontPair.ascii)}"/><a:ea typeface="${ooxmlEscape(cellFontPair.eastAsia)}"/>`
                : "";
              const cAlgn = algnMap[cell.align] || "l";
              const cSz = Math.max(800, Math.min(4800, Math.round((Number(cell.fontSize) || 13) * 100)));
              const cellLines = String(cell.text ?? "").split("\n");
              const pXml = cellLines.map(cl => cl
                ? `<a:p><a:pPr algn="${cAlgn}"/><a:r><a:rPr lang="zh-CN" sz="${cSz}"${cellRAttrs}>${txtCol}${cellFontXml}</a:rPr><a:t>${ooxmlEscape(cl)}</a:t></a:r></a:p>`
                : `<a:p><a:pPr algn="${cAlgn}"/><a:endParaRPr lang="zh-CN" sz="${cSz}"/></a:p>`
              ).join("");
              const cVAnchor = cell.vAlign === "top" ? "t" : (cell.vAlign === "bottom" ? "b" : "ctr");
              tcs += `<a:tc${spanAttrs}><a:txBody><a:bodyPr/><a:lstStyle/>${pXml}</a:txBody><a:tcPr anchor="${cVAnchor}">${cellBorderXml}${fillXmlCell}</a:tcPr></a:tc>`;
            }
          }
          return `<a:tr h="${rh}">${tcs}</a:tr>`;
        }).join("");

        shapesXml += `<p:graphicFrame>
          <p:nvGraphicFramePr><p:cNvPr id="${shId}" name="Table ${eIdx + 1}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
          <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>${gridXml}</a:tblGrid>${trsXml}</a:tbl></a:graphicData></a:graphic>
        </p:graphicFrame>`;
        return;
      }

      const rawPrst = el.prstGeom || el.shapeKind || (el.type === "badge" || el.type === "card" || el.type === "callout" ? "roundRect" : "rect");
      const prst = PPT_VALID_PRST_GEOMS.has(rawPrst) ? rawPrst : "rect";
      let avLstXml = "<a:avLst/>";
      if (prst === "roundRect" && Number(el.radius) > 0) {
        const minDim = Math.max(1, Math.min(wPx, hPx));
        const adj = Math.max(0, Math.min(50000, Math.round((Number(el.radius) / minDim) * 100000)));
        avLstXml = `<a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst>`;
      }
      const gradFillXml = buildPptGradientFillXml(el.bg);
      const fillXml = gradFillXml || buildPptSolidFillXml(el.bg, "<a:noFill/>");
      const bdrParsed = parseCssColorRgba(el.borderColor, "");
      const dashMap = { dashed: "dash", dotted: "sysDot" };
      const dashXml = dashMap[el.borderDash] ? `<a:prstDash val="${dashMap[el.borderDash]}"/>` : "";
      const lnXml = bdrParsed
        ? `<a:ln w="${Math.max(12700, Math.round((Number(el.borderWidth) || 1) * EMU))}"><a:solidFill>${buildPptSrgbClrXml(bdrParsed)}</a:solidFill>${dashXml}</a:ln>`
        : `<a:ln><a:noFill/></a:ln>`;
      const label = el.text ?? el.title ?? (el.value ? `${el.value}\n${el.label || ""}` : "");
      const sz = Math.max(800, Math.min(9600, Math.round((Number(el.fontSize) || 18) * 100)));
      const colParsed = parseCssColorRgba(el.color || el.fg, "181715");
      const colFillXml = `<a:solidFill>${buildPptSrgbClrXml(colParsed)}</a:solidFill>`;
      const isBold = !!(el.bold || (el.fontWeight && Number(el.fontWeight) >= 600) || el.type === "heading");
      const rAttrs = `${isBold ? ' b="1"' : ""}${el.italic ? ' i="1"' : ""}${el.underline ? ' u="sng"' : ""}${el.strike ? ' strike="sngStrike"' : ""}`;
      const algnMap = { center: "ctr", right: "r", justify: "just", left: "l" };
      const algn = algnMap[el.align] || (el.type === "badge" || el.type === "callout" ? "ctr" : "l");
      const vAnchor = (el.vAlign === "middle" || el.vAlign === "center" || el.type === "badge" || el.type === "callout")
        ? ' anchor="ctr"'
        : ((el.vAlign === "bottom" || el.vAlign === "flex-end") ? ' anchor="b"' : ' anchor="t"');

      let parasXml = tryBuildParasFromRichHtml(el, algn, sz, colParsed.hex, isBold, el.fontFamily);
      if (!parasXml) {
        const lines = String(label || "").split("\n");
        const elFontPair = resolveOfficeFontPair(el.fontFamily || "Microsoft YaHei", "Calibri", "Microsoft YaHei");
        const lhNum = Number(el.lineHeight) || 0;
        const pPrXml = lhNum > 0.8
          ? `<a:pPr algn="${algn}"><a:lnSpc><a:spcPct val="${Math.round(lhNum * 100000)}"/></a:lnSpc></a:pPr>`
          : `<a:pPr algn="${algn}"/>`;
        parasXml = lines.map(line => {
          if (!line) return `<a:p>${pPrXml}<a:endParaRPr lang="zh-CN" sz="${sz}"/></a:p>`;
          return `<a:p>${pPrXml}<a:r><a:rPr lang="zh-CN" sz="${sz}"${rAttrs} dirty="0">${colFillXml}<a:latin typeface="${ooxmlEscape(elFontPair.ascii)}"/><a:ea typeface="${ooxmlEscape(elFontPair.eastAsia)}"/></a:rPr><a:t>${ooxmlEscape(line)}</a:t></a:r></a:p>`;
        }).join("");
      }

      shapesXml += `<p:sp>
        <p:nvSpPr><p:cNvPr id="${shId}" name="Element ${eIdx + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm${rotAttr}${flipAttrs}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${prst}">${avLstXml}</a:prstGeom>${fillXml}${lnXml}</p:spPr>
        <p:txBody><a:bodyPr wrap="square"${vAnchor} lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/>${parasXml}</p:txBody>
      </p:sp>`;
    });

    if (applyMasterOnSlide) {
      const darkBg = ooxmlColorLuminance(`#${hexColorOnly(slide.bgColor || slide.bg, "FFFFFF")}`) < 110;
      const metaColor = darkBg ? "rgba(248,250,252,0.55)" : "rgba(71,85,105,0.72)";
      if (masterOpts.footerText) {
        shapesXml += makePptBoxSpXml({
          id: nextShapeId(), name: "Master Footer", xPx: 48, yPx: slideH - 30, wPx: Math.min(520, slideW - 180), hPx: 22,
          prst: "rect", bg: "transparent", vAlign: "ctr", ins: [0, 0, 0, 0],
          parasXml: buildPptParagraphXml({ text: masterOpts.footerText, align: "l", fontSize: 10, color: metaColor })
        });
      }
      if (masterOpts.showSlideNum) {
        shapesXml += makePptBoxSpXml({
          id: nextShapeId(), name: "Master Slide Number", xPx: slideW - 120, yPx: slideH - 30, wPx: 72, hPx: 22,
          prst: "rect", bg: "transparent", vAlign: "ctr", ins: [0, 0, 0, 0],
          parasXml: buildPptParagraphXml({ text: `${num} / ${safeSlides.length}`, align: "r", fontSize: 10, color: metaColor })
        });
      }
    }

    // Optional speaker notes (<p:notes>) — linked to both slide AND notesMaster1.xml (strict MS PowerPoint / WPS requirement!)
    const notesStr = String(slide.notes || "").trim();
    if (notesStr) {
      const nNum = notesCounter++;
      const nRId = `rId${relSeq++}`;
      slideRels += `<Relationship Id="${nRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${nNum}.xml"/>`;
      extraOverrides += `<Override PartName="/ppt/notesSlides/notesSlide${nNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`;
      const noteParas = notesStr.split("\n").map(l => l
        ? `<a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t>${ooxmlEscape(l)}</a:t></a:r></a:p>`
        : `<a:p><a:endParaRPr lang="zh-CN" sz="1200"/></a:p>`
      ).join("");
      files.push({
        name: `ppt/notesSlides/notesSlide${nNum}.xml`,
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${noteParas}</p:txBody></p:sp>
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:notes>`
      });
      files.push({
        name: `ppt/notesSlides/_rels/notesSlide${nNum}.xml.rels`,
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide${num}.xml"/></Relationships>`
      });
    }

    const transitionXml = buildPptTransitionXml(slide.transition || deckTransition);
    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>${bgXml}<p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    ${shapesXml}
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${transitionXml ? `\n  ${transitionXml}` : ""}
</p:sld>`;

    files.push({ name: `ppt/slides/slide${num}.xml`, data: slideXml });
    files.push({
      name: `ppt/slides/_rels/slide${num}.xml.rels`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slideRels}</Relationships>`
    });
  });

  // Emit authentic notesMaster1.xml whenever speaker notes exist (prevents MS PowerPoint / WPS "Repair" dialog!)
  let notesMasterIdLstXml = "";
  if (notesCounter > 1) {
    notesMasterIdLstXml = `<p:notesMasterIdLst><p:notesMasterId r:id="rIdNotesMaster1"/></p:notesMasterIdLst>`;
    presRels += `<Relationship Id="rIdNotesMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>`;
    extraOverrides += `<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>`;
    files.push({
      name: "ppt/notesMasters/notesMaster1.xml",
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4572000"/><a:ext cx="5486400" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN" sz="1200"/></a:p></p:txBody></p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:notesStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr></p:notesStyle>
</p:notesMaster>`
    });
    files.push({
      name: "ppt/notesMasters/_rels/notesMaster1.xml.rels",
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`
    });
  }

  const mediaDefaults = Array.from(mediaExts).map(ext => {
    const mime = ext === "jpg" ? "image/jpeg" : (ext === "svg" ? "image/svg+xml" : `image/${ext}`);
    return `<Default Extension="${ext}" ContentType="${mime}"/>`;
  }).join("\n  ");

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
  <Slides>${safeSlides.length}</Slides>
</Properties>`
  });
  files.push({
    name: "[Content_Types].xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${mediaDefaults}
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  ${extraOverrides}
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`
  });
  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`
  });
  files.push({
    name: "ppt/presentation.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>
  ${notesMasterIdLstXml}
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  <p:sldSz cx="${sldCx}" cy="${sldCy}"${sldSzType}/>
  <p:notesSz cx="6858000" cy="9144000"/>
  <p:defaultTextStyle>
    <a:defPPr><a:defRPr lang="zh-CN"/></a:defPPr>
    <a:lvl1pPr algn="l"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr>
  </p:defaultTextStyle>
</p:presentation>`
  });
  files.push({
    name: "ppt/_rels/presentation.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>`
  });
  files.push({
    name: "ppt/presProps.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`
  });
  files.push({
    name: "ppt/viewProps.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr></p:viewPr>`
  });
  files.push({
    name: "ppt/tableStyles.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`
  });
  files.push({
    name: "ppt/theme/theme1.xml",
    data: buildOfficeThemeXml("AirOffice Theme", "Calibri", "DengXian")
  });
  files.push({
    name: "ppt/slideMasters/slideMaster1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="3600" b="1" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/></a:defRPr></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:lvl1pPr algn="l"><a:defRPr sz="1600" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr></p:otherStyle>
  </p:txStyles>
</p:sldMaster>`
  });
  files.push({
    name: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`
  });
  files.push({
    name: "ppt/slideLayouts/slideLayout1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`
  });
  files.push({
    name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`
  });
  return files;
}

