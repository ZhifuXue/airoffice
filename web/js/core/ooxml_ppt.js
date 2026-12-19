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
  parseOoxmlTheme,
  parseColorMap,
  resolveDrawingColor,
  resolveDrawingFill,
  resolveDrawingStroke,
  DEFAULT_OFFICE_THEME_COLORS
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

function indexPlaceholders(xml, themeColors, clrMap) {
  const map = new Map();
  if (!xml) return map;
  const cSld = ooxmlGetChild(xml.replace(/^[\s\S]*?<p:(?:sldLayout|sldMaster)[^>]*>/, ""), "p:cSld");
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
    const lvl1 = ooxmlGetChild(blk.inner, "a:lvl1pPr");
    if (!lvl1) continue;
    const align = mapPptAlign(ooxmlGetAttr(lvl1.openTag, "algn"));
    const defRPr = ooxmlGetChild(lvl1.inner, "a:defRPr");
    let fontSizePt = 0, color = "", bold = false;
    if (defRPr) {
      const sz = Number(ooxmlGetAttr(defRPr.openTag, "sz") || "0");
      if (sz > 0) fontSizePt = sz / 100;
      if (ooxmlGetAttr(defRPr.openTag, "b") === "1") bold = true;
      const sf = ooxmlGetChild(defRPr.inner, "a:solidFill");
      if (sf) color = resolveDrawingColor(sf.inner, themeColors, clrMap);
    }
    res[key] = { fontSizePt, color, bold, align };
  }
  return res;
}

function resolveSlideBackground(xml, themeColors, clrMap, mediaMap) {
  if (!xml) return null;
  const cSld = ooxmlGetChild(xml.replace(/^[\s\S]*?<p:(?:sld|sldLayout|sldMaster)[^>]*>/, ""), "p:cSld");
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

  for (const pEl of pEls) {
    const pPr = ooxmlGetChild(pEl.inner, "a:pPr");
    const align = (pPr ? mapPptAlign(ooxmlGetAttr(pPr.openTag, "algn")) : "") || defAlign;
    if (!firstAlign) firstAlign = align;
    const lvl = pPr ? (parseInt(ooxmlGetAttr(pPr.openTag, "lvl") || "0", 10) || 0) : 0;
    const marL = pPr ? Math.round((Number(ooxmlGetAttr(pPr.openTag, "marL") || "0")) * ctx.emuToPxX) : 0;

    let bulletPrefix = "";
    if (pPr) {
      const hasBuNone = /<a:buNone\b/i.test(pPr.inner);
      if (!hasBuNone) {
        const buCharM = pPr.inner.match(/<a:buChar\s+[^>]*char="([^"]+)"/i);
        const buAutoM = pPr.inner.match(/<a:buAutoNum\b/i);
        if (buCharM) {
          bulletPrefix = `${ooxmlUnescape(buCharM[1])} `;
        } else if (buAutoM) {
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
      const szRaw = rPr ? Number(ooxmlGetAttr(rPr.openTag, "sz") || "0") : 0;
      const pt = szRaw > 0 ? szRaw / 100 : defPt;
      const px = Math.max(9, Math.min(96, Math.round(pt * ctx.ptToPx * 10) / 10));
      const bAttr = rPr ? ooxmlGetAttr(rPr.openTag, "b") : "";
      const bold = bAttr !== "" ? bAttr === "1" : defBold;
      const italic = rPr ? ooxmlGetAttr(rPr.openTag, "i") === "1" : false;
      const uAttr = rPr ? ooxmlGetAttr(rPr.openTag, "u") : "";
      const underline = !!uAttr && uAttr !== "none";
      const sAttr = rPr ? ooxmlGetAttr(rPr.openTag, "strike") : "";
      const strike = !!sAttr && sAttr !== "noStrike";

      let color = defColor;
      if (rPr) {
        const sf = ooxmlGetChild(rPr.inner, "a:solidFill");
        if (sf) {
          const resolved = resolveDrawingColor(sf.inner, ctx.theme.colors, ctx.clrMap);
          if (resolved) color = resolved;
        }
      }

      let fontFamily = "";
      if (rPr) {
        const ea = ooxmlGetChild(rPr.inner, "a:ea");
        const latin = ooxmlGetChild(rPr.inner, "a:latin");
        const fams = [ea && ooxmlGetAttr(ea.openTag, "typeface"), latin && ooxmlGetAttr(latin.openTag, "typeface")]
          .filter(f => f && !/^\+/.test(f));
        if (fams.length) fontFamily = Array.from(new Set(fams)).map(f => `'${f.replace(/['"]/g, "")}'`).join(", ");
      }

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
      ? `<span style="color:${firstColor || defColor};font-size:${firstFontSizePx || Math.round(defPt * ctx.ptToPx)}px;">${ooxmlEscape(bulletPrefix)}</span>`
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

function parsePptTableElement(tblEl, pos, ctx, id) {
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
  const rows = [];
  const richRows = [];

  for (const tr of trEls) {
    const rowH = Math.max(22, Math.round(Number(ooxmlGetAttr(tr.openTag, "h") || "370840") * ctx.emuToPxY));
    const tcEls = ooxmlIterDirect(tr.inner, new Set(["a:tc"]));
    const plainRow = [];
    const richRow = [];
    for (const tc of tcEls) {
      const hMerge = ooxmlGetAttr(tc.openTag, "hMerge") === "1";
      const vMerge = ooxmlGetAttr(tc.openTag, "vMerge") === "1";
      const colspan = Math.max(1, parseInt(ooxmlGetAttr(tc.openTag, "gridSpan") || "1", 10) || 1);
      const rowspan = Math.max(1, parseInt(ooxmlGetAttr(tc.openTag, "rowSpan") || "1", 10) || 1);

      const tcPr = ooxmlGetChild(tc.inner, "a:tcPr");
      const fill = tcPr ? resolveDrawingFill(tcPr.inner, ctx.theme.colors, ctx.clrMap, ctx.mediaMap) : null;
      const bg = fill && fill.kind !== "none" ? fill.css : "";
      const hasCellBg = !!(bg && bg !== "transparent");
      const isDark = hasCellBg
        ? !!(fill?.primaryColor && fill.primaryColor.startsWith("#") && ooxmlColorLuminance(fill.primaryColor) < 130)
        : !!ctx.isDarkSlide;
      const vAnchor = tcPr ? ooxmlGetAttr(tcPr.openTag, "anchor").toLowerCase() : "";
      const vAlign = vAnchor === "t" ? "top" : (vAnchor === "b" ? "bottom" : "middle");

      const txBody = ooxmlGetChild(tc.inner, "a:txBody");
      const parsedTx = parsePptTextBody(txBody?.inner || "", ctx, {
        fontSizePt: 13,
        color: isDark ? "#FFFFFF" : "#181715"
      });
      plainRow.push(parsedTx.text);
      if (!hMerge && !vMerge) {
        richRow.push({
          text: parsedTx.text,
          richHtml: parsedTx.richHtml,
          colspan,
          rowspan,
          bg,
          color: parsedTx.color || (isDark ? "#FFFFFF" : "#181715"),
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
        align: inherited?.defAlign || masterStyle?.align || "left"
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

  // 3. Default theme fallback
  const defaultThemePath = zip.names().find(n => /^ppt\/theme\/theme\d+\.xml$/i.test(n)) || "ppt/theme/theme1.xml";
  const defaultTheme = parseOoxmlTheme(zip.getText(defaultThemePath));

  // Helper to load media map from a .rels map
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

  // Cache parsed layouts & masters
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
    const clrMap = master?.clrMap || null;
    const mediaMap = buildMediaMap(rels);
    const bg = resolveSlideBackground(xml, theme.colors, clrMap, mediaMap);
    const phMap = indexPlaceholders(xml, theme.colors, clrMap);
    const obj = { xml, master, theme, clrMap, mediaMap, bg, phMap };
    layoutCache.set(layoutPath, obj);
    return obj;
  };

  const slides = [];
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
        const spList = ooxmlIterDirect(nXml.replace(/^[\s\S]*?<p:spTree[^>]*>/, ""), new Set(["p:sp"]));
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
    const clrMap = layout?.clrMap || null;
    const mediaMap = buildMediaMap(slideRels);

    const bgObj = resolveSlideBackground(xml, theme.colors, clrMap, mediaMap)
      || layout?.bg
      || master?.bg
      || { kind: "solid", css: "#ffffff", primaryColor: "#ffffff" };
    const isDarkSlide = !!(bgObj.primaryColor?.startsWith("#") && ooxmlColorLuminance(bgObj.primaryColor) < 130);

    const elements = [];
    const baseCtx = {
      theme,
      clrMap,
      emuToPxX,
      emuToPxY,
      ptToPx,
      isDarkSlide,
      layoutPhMap: layout?.phMap || null,
      masterPhMap: master?.phMap || null,
      masterTxStyles: master?.txStyles || { title: {}, body: {}, other: {} }
    };

    // Decorative non-placeholder shapes from master & layout behind slide content
    const showMasterSp = !/<p:sld[^>]*showMasterSp="0"/i.test(xml);
    if (showMasterSp && master?.xml) {
      const mTree = ooxmlGetChild(ooxmlGetChild(master.xml.replace(/^[\s\S]*?<p:sldMaster[^>]*>/, ""), "p:cSld")?.inner || "", "p:spTree");
      if (mTree) parseSpTreeElements(mTree.inner, { ...baseCtx, mediaMap: master.mediaMap }, null, elements, `m_${sIdx}`, true);
    }
    if (showMasterSp && layout?.xml) {
      const lTree = ooxmlGetChild(ooxmlGetChild(layout.xml.replace(/^[\s\S]*?<p:sldLayout[^>]*>/, ""), "p:cSld")?.inner || "", "p:spTree");
      if (lTree) parseSpTreeElements(lTree.inner, { ...baseCtx, mediaMap: layout.mediaMap }, null, elements, `l_${sIdx}`, true);
    }

    // Actual slide elements
    const cSld = ooxmlGetChild(xml.replace(/^[\s\S]*?<p:sld[^>]*>/, ""), "p:cSld");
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
      notes: notesText,
      elements
    });
  }

  return slides;
}

/* ---------- High-Fidelity .pptx Exporter (Preserves Bg, Geometry, Colors, Images & Tables) ---------- */
function hexColorOnly(css, fallback = "181715") {
  const m = String(css || "").match(/#([0-9A-Fa-f]{6})/);
  return m ? m[1].toUpperCase() : fallback;
}

function dataUrlToBytes(dataUrl) {
  const m = String(dataUrl || "").match(/^data:image\/(png|jpeg|jpg|gif|webp);base64,(.+)$/i);
  if (!m) return null;
  const ext = m[1].toLowerCase() === "jpeg" ? "jpg" : m[1].toLowerCase();
  const b64 = m[2];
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

export function buildRichPptxFiles(slides) {
  const slideW = slides[0]?.slideW || 960;
  const slideH = slides[0]?.slideH || 540;
  const EMU = 12700;
  const sldCx = Math.round(slideW * EMU);
  const sldCy = Math.round(slideH * EMU);

  const files = [];
  let slideOverrides = "";
  let sldIdLst = "";
  let presRels = `<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`;
  const mediaExts = new Set();
  let mediaCounter = 1;

  slides.forEach((slide, idx) => {
    const num = idx + 1;
    slideOverrides += `<Override PartName="/ppt/slides/slide${num}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`;
    sldIdLst += `<p:sldId id="${256 + idx}" r:id="rIdSlide${num}"/>`;
    presRels += `<Relationship Id="rIdSlide${num}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${num}.xml"/>`;

    let slideRels = `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`;
    let relSeq = 2;

    const bgHex = hexColorOnly(slide.bgColor || slide.bg, "FFFFFF");
    const bgXml = `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${bgHex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;

    let shapesXml = "";
    (slide.elements || []).forEach((el, eIdx) => {
      const x = Math.round((el.x || 0) * EMU);
      const y = Math.round((el.y || 0) * EMU);
      const w = Math.max(EMU, Math.round((el.w || 200) * EMU));
      const h = Math.max(EMU, Math.round((el.h || 40) * EMU));
      const rotAttr = el.rotation ? ` rot="${Math.round(el.rotation * 60000)}"` : "";
      const flipAttrs = `${el.flipH ? ' flipH="1"' : ""}${el.flipV ? ' flipV="1"' : ""}`;

      if (el.type === "image" && el.imgUrl) {
        const img = dataUrlToBytes(el.imgUrl);
        if (img) {
          const rId = `rId${relSeq++}`;
          const mName = `image${mediaCounter++}.${img.ext}`;
          mediaExts.add(img.ext);
          files.push({ name: `ppt/media/${mName}`, data: img.bytes });
          slideRels += `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${mName}"/>`;
          shapesXml += `<p:pic>
            <p:nvPicPr><p:cNvPr id="${eIdx + 2}" name="${ooxmlEscape(el.title || mName)}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
            <p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
            <p:spPr><a:xfrm${rotAttr}${flipAttrs}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${ooxmlEscape(el.prstGeom || "rect")}"><a:avLst/></a:prstGeom></p:spPr>
          </p:pic>`;
          return;
        }
      }

      if (el.type === "table" && ((Array.isArray(el.richRows) && el.richRows.length > 0) || (Array.isArray(el.rows) && el.rows.length > 0))) {
        const useRich = Array.isArray(el.richRows) && el.richRows.length > 0;
        const rowCnt = useRich ? el.richRows.length : el.rows.length;
        const colCnt = Math.max(
          1,
          useRich
            ? Math.max(...el.richRows.map(rr => (rr.cells || []).reduce((s, c) => s + (c.colspan || 1), 0)))
            : el.rows[0].length
        );
        const colW = Math.round(w / colCnt);
        const defRowH = Math.round(h / rowCnt);
        const gridXml = Array.from({ length: colCnt }, () => `<a:gridCol w="${colW}"/>`).join("");
        const trsXml = useRich
          ? el.richRows.map(rr => {
            const rh = rr.heightPx ? Math.round(rr.heightPx * EMU) : defRowH;
            const tcs = (rr.cells || []).map(cell => {
              const cs = cell.colspan > 1 ? cell.colspan : 1;
              const rs = cell.rowspan > 1 ? cell.rowspan : 1;
              const spanAttrs = `${cs > 1 ? ` gridSpan="${cs}"` : ""}${rs > 1 ? ` rowSpan="${rs}"` : ""}`;
              const fillXmlCell = cell.bg && /#[0-9A-Fa-f]{6}/.test(cell.bg)
                ? `<a:solidFill><a:srgbClr val="${hexColorOnly(cell.bg)}"/></a:solidFill>` : "";
              const txtCol = cell.color && /#[0-9A-Fa-f]{6}/.test(cell.color)
                ? `<a:solidFill><a:srgbClr val="${hexColorOnly(cell.color)}"/></a:solidFill>` : "";
              let xml = `<a:tc${spanAttrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1300">${txtCol}</a:rPr><a:t>${ooxmlEscape(cell.text || "")}</a:t></a:r></a:p></a:txBody><a:tcPr>${fillXmlCell}</a:tcPr></a:tc>`;
              for (let k = 1; k < cs; k++) xml += `<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>`;
              return xml;
            }).join("");
            return `<a:tr h="${rh}">${tcs}</a:tr>`;
          }).join("")
          : el.rows.map(r => `<a:tr h="${defRowH}">${r.map(c =>
            `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1300"/><a:t>${ooxmlEscape(c)}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`
          ).join("")}</a:tr>`).join("");
        shapesXml += `<p:graphicFrame>
          <p:nvGraphicFramePr><p:cNvPr id="${eIdx + 2}" name="Table ${eIdx + 1}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          <p:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></p:xfrm>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${gridXml}</a:tblGrid>${trsXml}</a:tbl></a:graphicData></a:graphic>
        </p:graphicFrame>`;
        return;
      }

      const prst = el.prstGeom || (el.type === "badge" || el.type === "card" || el.type === "callout" ? "roundRect" : "rect");
      const hasFill = el.bg && el.bg !== "transparent" && !el.bg.includes("gradient") && /#[0-9A-Fa-f]{6}/.test(el.bg);
      const fillXml = hasFill ? `<a:solidFill><a:srgbClr val="${hexColorOnly(el.bg)}"/></a:solidFill>` : `<a:noFill/>`;
      const lnXml = el.borderColor && /#[0-9A-Fa-f]{6}/.test(el.borderColor)
        ? `<a:ln w="${Math.round((el.borderWidth || 1) * EMU)}"><a:solidFill><a:srgbClr val="${hexColorOnly(el.borderColor)}"/></a:solidFill></a:ln>`
        : "";
      const label = el.text || el.title || (el.value ? `${el.value}\n${el.label || ""}` : (el.type === "chart" ? `[Chart: ${el.chartTitle || "Data"}]` : ""));
      const sz = Math.round((el.fontSize || 18) * 100);
      const colHex = hexColorOnly(el.color || el.fg, "181715");
      const boldAttr = (el.fontWeight && Number(el.fontWeight) >= 600) || el.type === "heading" ? ' b="1"' : "";
      const algnMap = { center: "ctr", right: "r", justify: "just", left: "l" };
      const algn = algnMap[el.align] || "l";
      const parasXml = String(label || "").split("\n").map(line =>
        `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="zh-CN" sz="${sz}"${boldAttr}><a:solidFill><a:srgbClr val="${colHex}"/></a:solidFill></a:rPr><a:t>${ooxmlEscape(line)}</a:t></a:r></a:p>`
      ).join("");

      shapesXml += `<p:sp>
        <p:nvSpPr><p:cNvPr id="${eIdx + 2}" name="Element ${eIdx + 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm${rotAttr}${flipAttrs}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${ooxmlEscape(prst)}"><a:avLst/></a:prstGeom>${fillXml}${lnXml}</p:spPr>
        <p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${parasXml}</p:txBody>
      </p:sp>`;
    });

    const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>${bgXml}<p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr/>
    ${shapesXml}
  </p:spTree></p:cSld>
</p:sld>`;

    files.push({ name: `ppt/slides/slide${num}.xml`, data: slideXml });
    files.push({
      name: `ppt/slides/_rels/slide${num}.xml.rels`,
      data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${slideRels}</Relationships>`
    });
  });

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
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  ${slideOverrides}
</Types>`
  });
  files.push({
    name: "_rels/.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`
  });
  files.push({
    name: "ppt/presentation.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIdLst}</p:sldIdLst>
  <p:sldSz cx="${sldCx}" cy="${sldCy}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`
  });
  files.push({
    name: "ppt/_rels/presentation.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${presRels}</Relationships>`
  });
  files.push({
    name: "ppt/slideMasters/slideMaster1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`
  });
  files.push({
    name: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`
  });
  files.push({
    name: "ppt/slideLayouts/slideLayout1.xml",
    data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>`
  });
  return files;
}
