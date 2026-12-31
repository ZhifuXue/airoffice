/* ==========================================================================
   Atelier Office — Universal Multi-Format & GFM Markdown Engine (formats.js)
   Supports: .md / .markdown (GFM bidirectional), .rtf, .odt, .ods, .odp,
             .tsv, .json, .html, .txt, and Markdown Slide Decks (---)
   ========================================================================== */

import { readZip, escapeXml, unescapeXml } from "./codecs.js";
import { highlightSqlToHtml, formatSqlText, parseSqlStructure } from "./sql.js";
import { decodeTextBytesAuto, decodeRtfRichToHtml } from "./ooxml_common.js";

/* ---------- 0. Pure-JS 100% Offline Mermaid Flowchart SVG Renderer ---------- */
export function renderMermaidFlowchartSvg(rawCode) {
  const src = String(rawCode || "").replace(/\r\n/g, "\n").trim();
  const lines = src.split("\n").map(l => l.trim()).filter(l => l && !l.startsWith("%%"));
  if (lines.length === 0) return null;
  const header = lines[0];
  const dirMatch = header.match(/^(?:flowchart|graph)\s+(TD|TB|BT|LR|RL)\b/i);
  if (!dirMatch) return null;
  const dir = dirMatch[1].toUpperCase();
  const horizontal = dir === "LR" || dir === "RL";

  const nodes = new Map(); // id -> { id, label, shape }
  const edges = [];        // { from, to, label, dashed }

  const registerNode = (rawToken) => {
    const t = rawToken.trim();
    if (!t) return null;
    // Patterns: id([label]), id((label)), id[label], id{label}, id(label), or bare id
    const patterns = [
      { shape: "stadium", re: /^([A-Za-z0-9_\u4e00-\u9fa5-]+)\s*\(\[([\s\S]*?)\]\)$/ },
      { shape: "circle",  re: /^([A-Za-z0-9_\u4e00-\u9fa5-]+)\s*\(\(([\s\S]*?)\)\)$/ },
      { shape: "diamond", re: /^([A-Za-z0-9_\u4e00-\u9fa5-]+)\s*\{([\s\S]*?)\}$/ },
      { shape: "rect",    re: /^([A-Za-z0-9_\u4e00-\u9fa5-]+)\s*\[([\s\S]*?)\]$/ },
      { shape: "round",   re: /^([A-Za-z0-9_\u4e00-\u9fa5-]+)\s*\(([\s\S]*?)\)$/ },
      { shape: "rect",    re: /^([A-Za-z0-9_\u4e00-\u9fa5-]+)$/ }
    ];
    for (const p of patterns) {
      const m = t.match(p.re);
      if (m) {
        const id = m[1];
        const label = (m[2] !== undefined ? m[2] : id).replace(/^["']|["']$/g, "").trim();
        if (!nodes.has(id) || (m[2] !== undefined && nodes.get(id).label === id)) {
          nodes.set(id, { id, label: label || id, shape: p.shape });
        }
        return id;
      }
    }
    return null;
  };

  const parseMermaidEdgeLine = (ln) => {
    // Handle A -- label --> B and A -. label .-> B first without backtracking
    const inlineDashArrow = ln.indexOf("-->");
    if (inlineDashArrow > 0) {
      const lhs = ln.slice(0, inlineDashArrow).trim();
      const rhs = ln.slice(inlineDashArrow + 3).trim();
      if (lhs && rhs) {
        if (rhs.startsWith("|")) {
          const endPipe = rhs.indexOf("|", 1);
          if (endPipe > 0) {
            const target = rhs.slice(endPipe + 1).trim();
            const isDotted = lhs.endsWith("-.");
            const cleanLhs = isDotted ? lhs.slice(0, -2).trim() : lhs;
            return { fromRaw: cleanLhs, toRaw: target, label: rhs.slice(1, endPipe).trim(), dashed: isDotted };
          }
        }
        const midDash = lhs.indexOf(" -- ");
        if (midDash > 0) {
          return { fromRaw: lhs.slice(0, midDash).trim(), toRaw: rhs, label: lhs.slice(midDash + 4).trim(), dashed: false };
        }
        const isDotted = lhs.endsWith("-.");
        const cleanLhs = isDotted ? lhs.slice(0, -2).trim() : lhs;
        return { fromRaw: cleanLhs, toRaw: rhs, label: "", dashed: isDotted };
      }
    }
    const dottedArrow = ln.indexOf(".->");
    if (dottedArrow > 0) {
      const lhs = ln.slice(0, dottedArrow).trim();
      const rhs = ln.slice(dottedArrow + 3).trim();
      if (lhs && rhs) {
        if (rhs.startsWith("|")) {
          const endPipe = rhs.indexOf("|", 1);
          if (endPipe > 0) {
            const cleanLhs = lhs.endsWith("-") ? lhs.slice(0, -1).trim() : lhs;
            return { fromRaw: cleanLhs, toRaw: rhs.slice(endPipe + 1).trim(), label: rhs.slice(1, endPipe).trim(), dashed: true };
          }
        }
        const midDot = lhs.indexOf(" -. ");
        if (midDot > 0) {
          return { fromRaw: lhs.slice(0, midDot).trim(), toRaw: rhs, label: lhs.slice(midDot + 4).trim(), dashed: true };
        }
        const cleanLhs = lhs.endsWith("-") ? lhs.slice(0, -1).trim() : lhs;
        return { fromRaw: cleanLhs, toRaw: rhs, label: "", dashed: true };
      }
    }
    for (const op of ["==>", "---"]) {
      const idx = ln.indexOf(op);
      if (idx > 0) {
        const lhs = ln.slice(0, idx).trim();
        let rhs = ln.slice(idx + op.length).trim();
        let label = "";
        if (rhs.startsWith("|")) {
          const endPipe = rhs.indexOf("|", 1);
          if (endPipe > 0) {
            label = rhs.slice(1, endPipe).trim();
            rhs = rhs.slice(endPipe + 1).trim();
          }
        }
        if (lhs && rhs) return { fromRaw: lhs, toRaw: rhs, label, dashed: false };
      }
    }
    return null;
  };

  for (let i = 1; i < lines.length; i++) {
    const ln = lines[i];
    if (/^(?:subgraph|end|style|classDef|class|click|linkStyle)\b/i.test(ln)) continue;
    const parsedEdge = parseMermaidEdgeLine(ln);
    if (parsedEdge) {
      const fromId = registerNode(parsedEdge.fromRaw);
      const toId = registerNode(parsedEdge.toRaw);
      if (fromId && toId) {
        edges.push({ from: fromId, to: toId, label: parsedEdge.label, dashed: parsedEdge.dashed });
      }
    } else {
      registerNode(ln);
    }
  }

  if (nodes.size === 0) return null;

  // Topological BFS layering
  const inDeg = new Map();
  const adj = new Map();
  for (const id of nodes.keys()) { inDeg.set(id, 0); adj.set(id, []); }
  for (const e of edges) {
    adj.get(e.from)?.push(e.to);
    inDeg.set(e.to, (inDeg.get(e.to) || 0) + 1);
  }

  const layer = new Map();
  const queue = [];
  for (const [id, deg] of inDeg.entries()) {
    if (deg === 0) { layer.set(id, 0); queue.push(id); }
  }
  if (queue.length === 0) {
    const firstId = nodes.keys().next().value;
    layer.set(firstId, 0);
    queue.push(firstId);
  }
  const visited = new Set(queue);
  while (queue.length > 0) {
    const cur = queue.shift();
    const curL = layer.get(cur) || 0;
    for (const nxt of adj.get(cur) || []) {
      const nextL = Math.max(layer.get(nxt) ?? 0, curL + 1);
      layer.set(nxt, Math.min(nextL, 24));
      if (!visited.has(nxt)) { visited.add(nxt); queue.push(nxt); }
    }
  }
  for (const id of nodes.keys()) {
    if (!layer.has(id)) layer.set(id, 0);
  }

  const layers = [];
  for (const [id, l] of layer.entries()) {
    if (!layers[l]) layers[l] = [];
    layers[l].push(nodes.get(id));
  }
  const cleanLayers = layers.filter(Boolean);

  const measureNode = (n) => {
    const textLines = n.label.split(/<br\s*\/?>|\\n|\n/i).map(s => s.trim()).filter(Boolean);
    const maxCols = Math.max(6, ...textLines.map(s => {
      let w = 0;
      for (const ch of s) w += /[\u4e00-\u9fa5\u3000-\u303f\uff00-\uffef]/.test(ch) ? 1.85 : 1;
      return w;
    }));
    const w = Math.min(280, Math.max(118, Math.round(maxCols * 7.6 + (n.shape === "diamond" ? 56 : 30))));
    const h = Math.max(44, textLines.length * 18 + (n.shape === "diamond" ? 30 : 20));
    return { textLines, w, h };
  };

  const pos = new Map();
  const gapX = 40;
  const gapY = 56;
  const pad = 28;
  let totalW = 360;
  let totalH = 180;

  if (!horizontal) {
    const rowWidths = cleanLayers.map(row => row.reduce((acc, n) => acc + measureNode(n).w, 0) + (row.length - 1) * gapX);
    totalW = Math.max(420, ...rowWidths) + pad * 2;
    let y = pad;
    cleanLayers.forEach((row, idx) => {
      const dims = row.map(measureNode);
      const rowH = Math.max(...dims.map(d => d.h));
      let x = (totalW - rowWidths[idx]) / 2;
      row.forEach((n, j) => {
        const d = dims[j];
        pos.set(n.id, { x, y: y + (rowH - d.h) / 2, w: d.w, h: d.h, cx: x + d.w / 2, cy: y + rowH / 2, textLines: d.textLines, shape: n.shape });
        x += d.w + gapX;
      });
      y += rowH + gapY;
    });
    totalH = y - gapY + pad;
  } else {
    const colHeights = cleanLayers.map(col => col.reduce((acc, n) => acc + measureNode(n).h, 0) + (col.length - 1) * 30);
    totalH = Math.max(220, ...colHeights) + pad * 2;
    let x = pad;
    cleanLayers.forEach((col, idx) => {
      const dims = col.map(measureNode);
      const colW = Math.max(...dims.map(d => d.w));
      let y = (totalH - colHeights[idx]) / 2;
      col.forEach((n, j) => {
        const d = dims[j];
        pos.set(n.id, { x: x + (colW - d.w) / 2, y, w: d.w, h: d.h, cx: x + colW / 2, cy: y + d.h / 2, textLines: d.textLines, shape: n.shape });
        y += d.h + 30;
      });
      x += colW + 64;
    });
    totalW = x - 64 + pad;
  }

  const edgeSvg = edges.map(e => {
    const a = pos.get(e.from);
    const b = pos.get(e.to);
    if (!a || !b) return "";
    let x1, y1, x2, y2, pathD;
    if (!horizontal) {
      x1 = a.cx; y1 = a.y + a.h;
      x2 = b.cx; y2 = b.y;
      const midY = (y1 + y2) / 2;
      pathD = `M ${x1} ${y1} C ${x1} ${midY}, ${x2} ${midY}, ${x2} ${y2 - 4}`;
    } else {
      x1 = a.x + a.w; y1 = a.cy;
      x2 = b.x; y2 = b.cy;
      const midX = (x1 + x2) / 2;
      pathD = `M ${x1} ${y1} C ${midX} ${y1}, ${midX} ${y2}, ${x2 - 4} ${y2}`;
    }
    const lx = (x1 + x2) / 2;
    const ly = (y1 + y2) / 2;
    const dash = e.dashed ? ` stroke-dasharray="5,4"` : "";
    const lbl = e.label
      ? `<rect x="${lx - Math.max(18, e.label.length * 7 + 8)}" y="${ly - 10}" width="${Math.max(36, e.label.length * 14 + 16)}" height="20" rx="10" fill="#ffffff" stroke="#d6d3d1" stroke-width="1"/><text x="${lx}" y="${ly + 4}" text-anchor="middle" font-size="11" font-weight="600" fill="#57534e">${escapeXml(e.label)}</text>`
      : "";
    return `<path d="${pathD}" fill="none" stroke="#78716c" stroke-width="1.6"${dash} marker-end="url(#mmd-arrow)"/>${lbl}`;
  }).join("");

  const nodeSvg = Array.from(pos.values()).map(n => {
    let shapeEl;
    if (n.shape === "diamond") {
      const pts = `${n.cx},${n.y} ${n.x + n.w},${n.cy} ${n.cx},${n.y + n.h} ${n.x},${n.cy}`;
      shapeEl = `<polygon points="${pts}" fill="#fef9ee" stroke="#c28b2c" stroke-width="1.5"/>`;
    } else if (n.shape === "stadium" || n.shape === "round") {
      shapeEl = `<rect x="${n.x}" y="${n.y}" width="${n.w}" height="${n.h}" rx="${Math.round(n.h / 2)}" fill="#f0f9ff" stroke="#0284c7" stroke-width="1.5"/>`;
    } else {
      shapeEl = `<rect x="${n.x}" y="${n.y}" width="${n.w}" height="${n.h}" rx="8" fill="#ffffff" stroke="#44403c" stroke-width="1.4"/>`;
    }
    const startY = n.cy - ((n.textLines.length - 1) * 16) / 2 + 4;
    const textEl = n.textLines
      .map((t, idx) => `<tspan x="${n.cx}" y="${startY + idx * 16}">${escapeXml(t)}</tspan>`)
      .join("");
    return `${shapeEl}<text text-anchor="middle" font-size="12.5" font-weight="500" fill="#1c1917">${textEl}</text>`;
  }).join("");

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${Math.ceil(totalW)} ${Math.ceil(totalH)}" width="${Math.ceil(totalW)}" height="${Math.ceil(totalH)}">
    <defs><marker id="mmd-arrow" viewBox="0 0 10 10" refX="8" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse"><path d="M 0 1 L 10 5 L 0 9 z" fill="#78716c"/></marker></defs>
    ${edgeSvg}${nodeSvg}
  </svg>`;
}

/* ---------- 1. GFM Markdown -> Rich Semantic HTML ---------- */
export function markdownToHtml(md) {
  let raw = String(md ?? "").replace(/\r\n/g, "\n");
  const out = [];

  // Strip leading YAML frontmatter and render as clean property card once (no duplicate <hr>)
  const fmMatch = /^---\n([\s\S]*?)\n---(?:\n|$)/.exec(raw);
  if (fmMatch) {
    const fmLines = fmMatch[1].split("\n").map(l => l.trim()).filter(Boolean);
    const pairs = fmLines
      .map(l => /^([A-Za-z0-9_.\-\u4e00-\u9fa5]+)\s*:\s*(.*)$/.exec(l))
      .filter(Boolean);
    if (pairs.length > 0 && pairs.length >= Math.ceil(fmLines.length * 0.6)) {
      out.push(`<div class="md-frontmatter-card" contenteditable="false"><div class="md-fm-title">文档属性 · YAML Frontmatter</div><div class="md-fm-grid">${pairs.map(m => `<span class="md-fm-key">${escapeXml(m[1])}</span><span class="md-fm-val">${escapeXml(m[2])}</span>`).join("")}</div></div>`);
      raw = raw.slice(fmMatch[0].length);
    }
  }

  const lines = raw.split("\n");
  let inCode = false;
  let codeLang = "";
  let codeBuf = [];
  let inMath = false;
  let mathBuf = [];
  let listType = null; // 'ul' | 'ol'
  let tableBuf = [];
  let quoteBuf = [];

  const closeList = () => {
    if (listType) {
      out.push(`</${listType}>`);
      listType = null;
    }
  };

  const flushQuote = () => {
    if (quoteBuf.length === 0) return;
    out.push(`<blockquote>${quoteBuf.map(l => formatInlineMd(l)).join("<br/>")}</blockquote>`);
    quoteBuf = [];
  };

  const flushTable = () => {
    if (tableBuf.length === 0) return;
    const rows = tableBuf.map(r =>
      r.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map(c => c.trim())
    );
    const hasSep = rows.length >= 2 && rows[1].every(c => /^:?-{2,}:?$/.test(c));
    const colAligns = hasSep
      ? rows[1].map(c => {
          const l = c.startsWith(":");
          const r = c.endsWith(":");
          if (l && r) return "center";
          if (r) return "right";
          return "left";
        })
      : [];
    const alignAttr = (idx) => {
      const a = colAligns[idx];
      return a && a !== "left" ? ` style="text-align:${a};"` : "";
    };
    let html = `<table>`;
    if (hasSep) {
      html += `<thead><tr>${rows[0].map((c, idx) => `<th${alignAttr(idx)}>${formatInlineMd(c)}</th>`).join("")}</tr></thead><tbody>`;
      for (let i = 2; i < rows.length; i++) {
        html += `<tr>${rows[i].map((c, idx) => `<td${alignAttr(idx)}>${formatInlineMd(c)}</td>`).join("")}</tr>`;
      }
      html += `</tbody>`;
    } else {
      html += `<tbody>${rows.map(r => `<tr>${r.map(c => `<td>${formatInlineMd(c)}</td>`).join("")}</tr>`).join("")}</tbody>`;
    }
    html += `</table>`;
    out.push(html);
    tableBuf = [];
  };

  const emitCodeBlock = (lang, buf) => {
    const rawCode = buf.join("\n");
    const isMermaid = /^mermaid$/i.test(lang) || (!lang && /^\s*(?:flowchart|graph)\s+(?:TD|TB|BT|LR|RL)\b/i.test(rawCode));
    if (isMermaid) {
      const svg = renderMermaidFlowchartSvg(rawCode);
      if (svg) {
        out.push(`<div class="mermaid-diagram-card" contenteditable="false" data-mermaid-src="${escapeXml(rawCode)}"><div class="mermaid-card-bar"><span>❖ Mermaid 矢量流程图（100% 离线实时渲染）</span><button type="button" data-toggle-mermaid-src="1">查看源码</button></div><div class="mermaid-svg-wrap">${svg}</div><pre class="mermaid-raw-code"><code>${escapeXml(rawCode)}</code></pre></div>`);
        return;
      }
    }
    const langBadge = lang ? `<div class="code-lang-badge" style="font-size:11px;color:var(--ink-tertiary);margin-bottom:4px;font-family:var(--font-mono);">${escapeXml(lang)}</div>` : "";
    const langAttr = lang ? ` data-lang="${escapeXml(lang)}"` : "";
    out.push(`<pre${langAttr} style="background:hsla(24,12%,50%,0.08);padding:12px 14px;border-radius:8px;overflow-x:auto;font-family:var(--font-mono);font-size:13px;line-height:1.55;margin:14px 0;">${langBadge}<code>${escapeXml(rawCode)}</code></pre>`);
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const trimmed = line.trim();

    // Fenced code blocks
    if (trimmed.startsWith("```")) {
      closeList();
      flushTable();
      flushQuote();
      if (!inCode) {
        inCode = true;
        codeLang = trimmed.slice(3).trim();
        codeBuf = [];
      } else {
        inCode = false;
        emitCodeBlock(codeLang, codeBuf);
      }
      continue;
    }

    if (inCode) {
      codeBuf.push(line);
      continue;
    }

    // Multi-line or single-line $$ ... $$ display LaTeX math block
    if (inMath) {
      if (trimmed === "$$" || trimmed.endsWith("$$")) {
        if (trimmed !== "$$") mathBuf.push(trimmed.slice(0, -2));
        inMath = false;
        out.push(`<div class="md-math-raw">${escapeXml(mathBuf.join(" ").trim())}</div>`);
        mathBuf = [];
      } else {
        mathBuf.push(line);
      }
      continue;
    }
    if (trimmed.startsWith("$$")) {
      closeList();
      flushTable();
      flushQuote();
      if (trimmed.length > 4 && trimmed.endsWith("$$")) {
        out.push(`<div class="md-math-raw">${escapeXml(trimmed.slice(2, -2).trim())}</div>`);
      } else {
        inMath = true;
        mathBuf = trimmed.length > 2 ? [trimmed.slice(2)] : [];
      }
      continue;
    }

    // Safe <details><summary>...</summary>...</details> collapsible toggle block
    if (/^<details(?:\s+open)?\s*>/i.test(trimmed)) {
      closeList();
      flushTable();
      flushQuote();
      const isOpen = /\bopen\b/i.test(trimmed);
      const detLines = [trimmed.replace(/^<details(?:\s+open)?\s*>/i, "")];
      while (i + 1 < lines.length && !/<\/details\s*>/i.test(lines[i])) {
        i++;
        detLines.push(lines[i]);
      }
      const detRaw = detLines.join("\n").replace(/<\/details\s*>\s*$/i, "");
      const sumM = /<summary\s*>([\s\S]*?)<\/summary\s*>/i.exec(detRaw);
      const sumTxt = sumM ? sumM[1].replace(/<[^>]+>/g, "").trim() : "折叠详情";
      const bodyMd = sumM ? detRaw.slice(sumM.index + sumM[0].length).trim() : detRaw.trim();
      out.push(`<details class="word-toggle-block"${isOpen ? " open" : ""}><summary>${formatInlineMd(sumTxt)}</summary><div class="word-toggle-body">${markdownToHtml(bodyMd)}</div></details>`);
      continue;
    }

    // Blockquote (group consecutive '>' lines into a single <blockquote> so multi-line [!TIP] Callouts work!)
    if (trimmed.startsWith(">")) {
      closeList();
      flushTable();
      quoteBuf.push(trimmed.replace(/^>\s?/, ""));
      continue;
    } else if (quoteBuf.length > 0) {
      flushQuote();
    }

    // GFM Pipe Table detection
    if (/^\|.+\|$/.test(trimmed)) {
      closeList();
      tableBuf.push(line);
      continue;
    } else if (tableBuf.length > 0) {
      flushTable();
    }

    // Blank line
    if (!trimmed) {
      closeList();
      continue;
    }

    // Horizontal Rule
    if (/^(-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
      closeList();
      out.push(`<hr style="border:none;border-top:1px solid hsla(24,12%,50%,0.22);margin:20px 0;"/>`);
      continue;
    }

    // Headings H1 - H6
    const hMatch = line.match(/^(#{1,6})\s+(.+)$/);
    if (hMatch) {
      closeList();
      const lvl = Math.min(6, hMatch[1].length);
      out.push(`<h${lvl}>${formatInlineMd(hMatch[2].trim())}</h${lvl}>`);
      continue;
    }

    // Task Checklist & Unordered List
    const taskMatch = line.match(/^\s*[-*+]\s+\[([ xX])\]\s+(.+)$/);
    if (taskMatch) {
      if (listType !== "ul") { closeList(); out.push(`<ul style="list-style:none;padding-left:6px;">`); listType = "ul"; }
      const checked = taskMatch[1].toLowerCase() === "x";
      out.push(`<li data-task="${checked ? "done" : "todo"}"><input type="checkbox" ${checked ? "checked" : ""} style="margin-right:8px;"/>${formatInlineMd(taskMatch[2])}</li>`);
      continue;
    }

    const ulMatch = line.match(/^\s*[-*+]\s+(.+)$/);
    if (ulMatch) {
      if (listType !== "ul") { closeList(); out.push(`<ul>`); listType = "ul"; }
      out.push(`<li>${formatInlineMd(ulMatch[1])}</li>`);
      continue;
    }

    // Ordered List
    const olMatch = line.match(/^\s*\d+\.\s+(.+)$/);
    if (olMatch) {
      if (listType !== "ol") { closeList(); out.push(`<ol>`); listType = "ol"; }
      out.push(`<li>${formatInlineMd(olMatch[1])}</li>`);
      continue;
    }

    closeList();
    out.push(`<p>${formatInlineMd(line)}</p>`);
  }

  closeList();
  flushTable();
  flushQuote();
  if (inMath && mathBuf.length) {
    out.push(`<div class="md-math-raw">${escapeXml(mathBuf.join(" ").trim())}</div>`);
  }
  if (inCode && codeBuf.length) {
    emitCodeBlock(codeLang, codeBuf);
  }
  return out.join("\n") || "<p></p>";
}

export function formatInlineMd(text) {
  let s = escapeXml(text);
  // Protect inline code spans first so asterisks/underscores inside `code_name` are untouched
  const codeSpans = [];
  s = s.replace(/`([^`]+)`/g, (_, code) => {
    const idx = codeSpans.length;
    codeSpans.push(`<code style="background:hsla(24,12%,50%,0.1);padding:1px 5px;border-radius:4px;font-family:var(--font-mono);font-size:0.9em;">${code}</code>`);
    return `@@MD_IC_${idx}@@`;
  });
  // Markdown Images ![alt](url)
  s = s.replace(/!\[([^\]]*)\]\(([^)\s]+)\)/g, (_, alt, src) => {
    if (/^(?:data:image\/|https?:\/\/|blob:|\.?\/)/i.test(src)) {
      return `<img src="${src}" alt="${alt}" style="max-width:100%;height:auto;border-radius:6px;vertical-align:middle;"/>`;
    }
    return `<span class="inline-doc-chip" title="${alt || "文档附件"}">📄</span>`;
  });
  // Bold + Italic
  s = s.replace(/\*\*\*([^*]+)\*\*\*/g, "<strong><em>$1</em></strong>");
  s = s.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
  s = s.replace(/__([^_]+)__/g, "<strong>$1</strong>");
  s = s.replace(/\*([^*]+)\*/g, "<em>$1</em>");
  s = s.replace(/(^|[\s(])_([^_\s][^_]*?)_(?=[\s).,!?;:，。！？]|$)/g, "$1<em>$2</em>");
  // Strikethrough
  s = s.replace(/~~([^~]+)~~/g, "<del>$1</del>");
  // Links (http/https, mailto:, #anchor, relative paths — block javascript:/data:text)
  s = s.replace(/\[([^\]]+)\]\(([^\s)]+)\)/g, (full, label, href) => {
    if (/^\s*(?:javascript|vbscript|data):/i.test(href)) return label;
    const isExt = /^https?:\/\//i.test(href);
    const targetAttr = isExt ? ` target="_blank" rel="noopener"` : "";
    return `<a href="${href}"${targetAttr} style="color:var(--mod-word);text-decoration:underline;">${label}</a>`;
  });
  s = s.replace(/@@MD_IC_(\d+)@@/g, (_, i) => codeSpans[Number(i)] || "");
  return s;
}

/* ---------- 2. Rich Semantic HTML -> Clean GFM Markdown ---------- */
export function htmlToMarkdown(rootEl) {
  if (typeof rootEl === "string") {
    if (typeof DOMParser !== "undefined") {
      const doc = new DOMParser().parseFromString(rootEl, "text/html");
      return domNodesToMarkdown(doc.body);
    }
    return rootEl.replace(/<[^>]+>/g, "");
  }
  return domNodesToMarkdown(rootEl);
}

function inlineNodeToMd(node) {
  if (node.nodeType === 3) return node.nodeValue || "";
  if (node.nodeType !== 1) return "";
  const tag = node.tagName.toLowerCase();
  if (tag === "input" && node.type === "checkbox") return "";
  if (node.classList?.contains("inline-doc-chip") || node.classList?.contains("code-lang-badge")) return "";
  if (tag === "img") {
    const src = node.getAttribute("src") || "";
    const alt = node.getAttribute("alt") || "插图";
    return src ? `![${alt}](${src})` : "";
  }
  if (node.classList?.contains("md-wikilink-pill")) {
    const target = node.getAttribute("data-md-wikilink") || "";
    return target ? `[[${target}]]` : (node.textContent || "");
  }
  const inner = Array.from(node.childNodes).map(inlineNodeToMd).join("");
  if (tag === "strong" || tag === "b") return inner.trim() ? `**${inner.trim()}**` : "";
  if (tag === "em" || tag === "i") return inner.trim() ? `*${inner.trim()}*` : "";
  if (tag === "del" || tag === "s" || tag === "strike") return inner.trim() ? `~~${inner.trim()}~~` : "";
  if (tag === "code") return `\`${inner}\``;
  if (tag === "a") return `[${inner}](${node.getAttribute("href") || "#"})`;
  if (tag === "br") return "\n";
  return inner;
}

function domNodesToMarkdown(container) {
  const blocks = [];
  for (const child of Array.from(container.children)) {
    const tag = child.tagName.toLowerCase();
    if (child.classList && (child.classList.contains("word-toc-box") || child.classList.contains("smart-figure-bar"))) {
      continue;
    }
    if (child.classList?.contains("md-frontmatter-card")) {
      const keys = Array.from(child.querySelectorAll(".md-fm-key")).map(n => n.textContent.trim());
      const vals = Array.from(child.querySelectorAll(".md-fm-val")).map(n => n.textContent.trim());
      if (keys.length > 0) {
        blocks.push(["---", ...keys.map((k, idx) => `${k}: ${vals[idx] || ""}`), "---"].join("\n"));
      }
      continue;
    }
    if (child.classList?.contains("mermaid-diagram-card")) {
      const rawMermaid = child.getAttribute("data-mermaid-src") || child.querySelector("code")?.textContent || "";
      blocks.push("```mermaid\n" + rawMermaid.trim() + "\n```");
      continue;
    }
    if (child.classList?.contains("md-callout")) {
      const kindM = /md-callout-(note|tip|important|warning|caution)/i.exec(child.className);
      const kind = (kindM ? kindM[1] : "NOTE").toUpperCase();
      const bodyEl = child.querySelector(".md-callout-body");
      const bodyLines = (bodyEl ? inlineNodeToMd(bodyEl) : child.textContent || "").trim().split("\n");
      blocks.push([`> [!${kind}]`, ...bodyLines.map(l => `> ${l}`)].join("\n"));
      continue;
    }
    if (tag === "details" || child.classList?.contains("word-toggle-block")) {
      const sum = child.querySelector("summary")?.textContent?.trim() || "详情";
      const bodyEl = child.querySelector(".word-toggle-body");
      const bodyMd = bodyEl ? domNodesToMarkdown(bodyEl) : "";
      blocks.push(`<details open>\n<summary>${sum}</summary>\n\n${bodyMd}\n</details>`);
      continue;
    }
    if (child.classList?.contains("word-cols-block")) {
      const cards = Array.from(child.querySelectorAll(".word-col-card")).map(c => c.textContent.trim()).filter(Boolean);
      if (cards.length) blocks.push(cards.map(t => `> ${t.replace(/\n+/g, " ")}`).join("\n\n"));
      continue;
    }
    if (/^h[1-6]$/.test(tag)) {
      const lvl = Number(tag[1]);
      blocks.push(`${"#".repeat(lvl)} ${inlineNodeToMd(child).trim()}`);
    } else if (tag === "blockquote") {
      blocks.push(inlineNodeToMd(child).trim().split("\n").map(l => `> ${l}`).join("\n"));
    } else if (tag === "hr") {
      blocks.push(`---`);
    } else if (tag === "pre") {
      const lang = child.getAttribute("data-lang") || child.querySelector(".code-lang-badge")?.textContent?.trim() || "";
      const codeEl = child.querySelector("code");
      const rawCode = codeEl ? codeEl.textContent : child.textContent;
      blocks.push("```" + lang + "\n" + rawCode.trim() + "\n```");
    } else if (tag === "ul") {
      const items = Array.from(child.querySelectorAll(":scope > li")).map(li => {
        const cb = li.querySelector('input[type="checkbox"]');
        const txt = inlineNodeToMd(li).trim();
        if (cb) return `- [${cb.checked ? "x" : " "}] ${txt}`;
        return `- ${txt}`;
      });
      blocks.push(items.join("\n"));
    } else if (tag === "ol") {
      const items = Array.from(child.querySelectorAll(":scope > li")).map((li, i) => `${i + 1}. ${inlineNodeToMd(li).trim()}`);
      blocks.push(items.join("\n"));
    } else if (tag === "table" || (child.classList?.contains("docx-table-wrap") && child.querySelector(":scope > table"))) {
      const tbl = tag === "table" ? child : child.querySelector(":scope > table");
      const trs = Array.from(tbl.querySelectorAll(":scope > thead > tr, :scope > tbody > tr, :scope > tr"));
      if (trs.length > 0) {
        const matrix = trs.map(tr =>
          Array.from(tr.querySelectorAll(":scope > th, :scope > td")).map(cell => inlineNodeToMd(cell).trim().replace(/\n+/g, " ").replace(/\|/g, "\\|"))
        );
        const colCount = Math.max(...matrix.map(r => r.length), 1);
        const norm = matrix.map(r => {
          while (r.length < colCount) r.push("");
          return `| ${r.join(" | ")} |`;
        });
        const sep = `| ${Array(colCount).fill("---").join(" | ")} |`;
        norm.splice(1, 0, sep);
        blocks.push(norm.join("\n"));
      }
    } else if (tag === "figure") {
      const cap = child.querySelector("figcaption")?.textContent?.trim() || "插图";
      const imgSrc = child.querySelector("img")?.getAttribute("src") || "";
      blocks.push(imgSrc ? `![${cap}](${imgSrc})` : `*${cap}*`);
    } else {
      const txt = inlineNodeToMd(child).trim();
      if (txt) blocks.push(txt);
    }
  }
  return blocks.join("\n\n");
}

/* ---------- 3. RTF (.rtf) & OpenDocument (.odt, .ods, .odp) Parsers ---------- */
export function parseRtfToHtml(rtfText) {
  return decodeRtfRichToHtml(rtfText);
}

function escapeRtfUnicodeStr(str) {
  const s = String(str ?? "");
  let escaped = "";
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    const code = s.charCodeAt(i);
    if (ch === "\\" || ch === "{" || ch === "}") escaped += "\\" + ch;
    else if (ch === "\r") continue;
    else if (ch === "\n") escaped += "\\line ";
    else if (ch === "\t") escaped += "\\tab ";
    else if (code > 127) {
      // RTF 1.9 spec strictly requires signed 16-bit integers (-32768..32767) for \uN!
      const signed = code > 32767 ? code - 65536 : code;
      escaped += `\\u${signed}?`;
    } else if (code >= 32) {
      escaped += ch;
    }
  }
  return escaped;
}

export function exportRtfFromText(paragraphsOrBlocks) {
  const items = Array.isArray(paragraphsOrBlocks) ? paragraphsOrBlocks : [];
  const colorList = ["#181715"];
  const colorIdxMap = new Map([["#181715", 1]]);
  const registerHexColor = (hex) => {
    const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || "").trim());
    if (!m) return 0;
    const norm = `#${m[1].toLowerCase()}`;
    if (colorIdxMap.has(norm)) return colorIdxMap.get(norm);
    colorList.push(norm);
    colorIdxMap.set(norm, colorList.length);
    return colorList.length;
  };

  // Pre-scan runs and table cell backgrounds for colors if structured rich blocks were supplied
  for (const item of items) {
    if (item && typeof item === "object") {
      if (Array.isArray(item.runs)) {
        for (const r of item.runs) {
          if (r?.color) registerHexColor(r.color);
        }
      }
      if (item.richTable?.rows) {
        for (const row of item.richTable.rows) {
          for (const c of (row.cells || [])) {
            if (c?.bg) registerHexColor(c.bg);
            if (c?.color) registerHexColor(c.color);
          }
        }
      }
    }
  }

  let olIdx = 0;
  const lines = items.map(item => {
    if (typeof item === "string" || !item || typeof item !== "object") {
      olIdx = 0;
      return `\\pard\\plain\\sa120\\sl276\\slmult1\\f0\\fs22\\cf1 ${escapeRtfUnicodeStr(item)}\\par`;
    }
    if (item.type === "image") return "";
    if (item.type === "pagebreak") {
      olIdx = 0;
      return `\\page`;
    }
    if (item.type === "hr") {
      olIdx = 0;
      return `\\pard\\plain\\brdrb\\brdrs\\brdrw10\\brsp20\\sa120\\par`;
    }
    if (item.type === "footnotes" && Array.isArray(item.items) && item.items.length > 0) {
      olIdx = 0;
      return item.items.map((fn, fi) =>
        `\\pard\\plain\\sa80\\f0\\fs18\\cf1 [${fi + 1}] ${escapeRtfUnicodeStr(fn.text || "")}\\par`
      ).join("\n");
    }
    if ((item.type === "table" || item.type === "rich-table") && (item.rows || item.richTable?.rows)) {
      olIdx = 0;
      const tRows = item.richTable?.rows
        ? item.richTable.rows.map(r => ({
            isHeader: !!r.isHeader,
            cells: (r.cells || []).map(c => ({
              text: c.text ?? "",
              bg: c.bg || "",
              bold: !!(r.isHeader || c.bold),
              italic: !!c.italic,
              color: c.color || "",
              align: c.align || "",
              colspan: Math.max(1, parseInt(c.colspan || 1, 10) || 1)
            }))
          }))
        : (item.rows || []).map((row, ri) => ({
            isHeader: ri === 0,
            cells: (row || []).map(val => ({ text: val ?? "", bg: ri === 0 ? "#F3F4F6" : "", bold: ri === 0, italic: false, color: "", align: "", colspan: 1 }))
          }));
      const maxCols = Math.max(1, ...tRows.map(r => r.cells.reduce((acc, c) => acc + c.colspan, 0)));
      const unitW = Math.max(900, Math.floor(9000 / maxCols));
      const alignMapTbl = { center: "\\qc", right: "\\qr", justify: "\\qj", left: "\\ql" };
      return tRows.map(row => {
        let curRight = 0;
        const cellx = row.cells.map(c => {
          curRight += unitW * c.colspan;
          const bgIdx = c.bg ? registerHexColor(c.bg) : 0;
          const shd = bgIdx > 0 ? `\\clcbpat${bgIdx}` : "";
          return `\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10${shd}\\cellx${curRight}`;
        }).join("");
        const cells = row.cells.map(c => {
          const al = alignMapTbl[c.align] || "";
          const bCmd = c.bold ? "\\b" : "";
          const iCmd = c.italic ? "\\i" : "";
          const cfIdx = c.color ? registerHexColor(c.color) : 1;
          return `\\pard\\plain\\intbl${al}\\f0\\fs21{\\f0\\fs21${bCmd}${iCmd}\\cf${cfIdx} ${escapeRtfUnicodeStr(c.text)}}\\cell`;
        }).join("");
        return `\\trowd\\trgaph108${row.isHeader ? "\\trhdr" : ""}${cellx}${cells}\\row`;
      }).join("\n");
    }
    const alignMap = { center: "\\qc", right: "\\qr", justify: "\\qj", left: "\\ql" };
    const alignCmd = alignMap[item.align] || "";
    const defFs = item.type === "h1" ? 36 : (item.type === "h2" ? 28 : (item.type === "h3" ? 24 : 22));
    const defBold = /^h[1-4]$/.test(item.type || "");
    const pbPrefix = item.pageBreakBefore ? "\\pagebb" : "";
    let listPrefix = "";
    if (item.type === "ul" || (item.type === "li" && item.listKind !== "ol")) {
      olIdx = 0;
      listPrefix = "• ";
    } else if (item.type === "ol" || (item.type === "li" && item.listKind === "ol")) {
      olIdx += 1;
      listPrefix = `${olIdx}. `;
    } else {
      olIdx = 0;
    }
    if (Array.isArray(item.runs) && item.runs.length > 0) {
      const runStr = item.runs.map(r => {
        if (r.footnoteId) return `{\\f0\\fs16\\super\\cf1 [${escapeRtfUnicodeStr(r.footnoteId)}]}`;
        const cmds = ["\\f0"];
        const fs = r.fontSizePt ? Math.round(r.fontSizePt * 2) : defFs;
        cmds.push(`\\fs${fs}`);
        if (r.bold || defBold) cmds.push("\\b");
        if (r.italic) cmds.push("\\i");
        if (r.underline) cmds.push("\\ul");
        if (r.strike) cmds.push("\\strike");
        const ci = r.color ? registerHexColor(r.color) : 1;
        cmds.push(`\\cf${ci}`);
        return `{${cmds.join("")} ${escapeRtfUnicodeStr(r.text || "")}}`;
      }).join("");
      const pre = listPrefix ? `{\\f0\\fs${defFs}\\cf1 ${escapeRtfUnicodeStr(listPrefix)}}` : "";
      return `\\pard\\plain${pbPrefix}${alignCmd}\\sa120\\sl276\\slmult1 ${pre}${runStr}\\par`;
    }
    const bCmd = defBold ? "\\b" : "";
    return `\\pard\\plain${pbPrefix}${alignCmd}\\sa120\\sl276\\slmult1{\\f0\\fs${defFs}${bCmd}\\cf1 ${escapeRtfUnicodeStr(listPrefix + (item.text || ""))}}\\par`;
  }).filter(Boolean);

  const colorTblEntries = colorList.map(hex => {
    const r = parseInt(hex.slice(1, 3), 16);
    const g = parseInt(hex.slice(3, 5), 16);
    const b = parseInt(hex.slice(5, 7), 16);
    return `\\red${r}\\green${g}\\blue${b};`;
  }).join("");

  return `{\\rtf1\\ansi\\ansicpg936\\deff0\\nouicompat{\\fonttbl{\\f0\\fnil\\fcharset134 Microsoft YaHei;}{\\f1\\fnil\\fcharset0 Calibri;}{\\f2\\fnil\\fcharset134 DengXian;}{\\f3\\fnil\\fcharset134 SimSun;}}{\\colortbl ;${colorTblEntries}}\\viewkind4\\uc1\n${lines.join("\n")}\n}`;
}

export async function importOdtBuffer(buffer) {
  const zip = await readZip(buffer, { lazy: true });
  const xml = await zip.getTextAsync("content.xml");
  if (!xml) throw new Error("无效的 ODT 文件 (缺少 content.xml)");
  const blocks = [];
  const tokenRe = /<table:table\b[^>]*>[\s\S]*?<\/table:table>|<text:(h|p)\b([^>]*)>([\s\S]*?)<\/text:\1>/g;
  let m;
  while ((m = tokenRe.exec(xml)) !== null) {
    const full = m[0];
    if (full.startsWith("<table:table")) {
      const rows = (full.match(/<table:table-row\b[^>]*>[\s\S]*?<\/table:table-row>/g) || []).map((rXml, rIdx) => {
        const tag = rIdx === 0 ? "th" : "td";
        const cells = (rXml.match(/<table:table-cell\b[^>]*>[\s\S]*?<\/table:table-cell>/g) || []).map(cXml => {
          const txt = unescapeXml(cXml.replace(/<[^>]+>/g, "")).trim();
          return `<${tag}>${escapeXml(txt) || "&nbsp;"}</${tag}>`;
        }).join("");
        return `<tr>${cells}</tr>`;
      }).join("");
      if (rows) blocks.push(`<div class="docx-table-wrap"><table class="docx-table"><tbody>${rows}</tbody></table></div>`);
      continue;
    }
    const kind = m[1];
    const attrs = m[2] || "";
    const inner = m[3] || "";
    const clean = unescapeXml(inner.replace(/<text:line-break\s*\/?>/g, "\n").replace(/<text:tab\s*\/?>/g, "    ").replace(/<[^>]+>/g, "")).trim();
    if (!clean) continue;
    if (kind === "h") {
      const lvlM = /text:outline-level="(\d+)"/.exec(attrs);
      const lvl = Math.max(1, Math.min(4, Number(lvlM?.[1] || 2)));
      blocks.push(`<h${lvl}>${escapeXml(clean)}</h${lvl}>`);
    } else {
      blocks.push(`<p>${escapeXml(clean).replace(/\n/g, "<br/>")}</p>`);
    }
  }
  return blocks.join("\n") || "<p></p>";
}

export async function importOdsBuffer(buffer) {
  const zip = await readZip(buffer, { lazy: true });
  const xml = await zip.getTextAsync("content.xml");
  if (!xml) throw new Error("无效的 ODS 文件");
  const tables = xml.match(/<table:table\b[^>]*>[\s\S]*?<\/table:table>/g) || [xml];
  const sheets = tables.map((tXml, tIdx) => {
    const nameM = /table:name="([^"]+)"/.exec(tXml);
    const sheetName = nameM ? unescapeXml(nameM[1]) : `ODS表${tIdx + 1}`;
    const cells = {};
    const rowMatches = tXml.match(/<table:table-row\b[^>]*>[\s\S]*?<\/table:table-row>|<table:table-row\b[^>]*\/>/g) || [];
    let rCursor = 0;
    for (const rXml of rowMatches) {
      const rRepM = /table:number-rows-repeated="(\d+)"/.exec(rXml);
      const rowRepeat = Math.min(64, Math.max(1, Number(rRepM?.[1] || 1)));
      const cMatches = rXml.match(/<table:table-cell\b[^>]*>[\s\S]*?<\/table:table-cell>|<table:table-cell\b[^>]*\/>/g) || [];
      let hasAnyInRow = false;
      const rowCells = [];
      let cCursor = 0;
      for (const cXml of cMatches) {
        const cRepM = /table:number-columns-repeated="(\d+)"/.exec(cXml);
        const colRepeat = Math.min(256, Math.max(1, Number(cRepM?.[1] || 1)));
        const isSelfClosing = /\/>\s*$/.test(cXml);
        const txt = isSelfClosing ? "" : unescapeXml(cXml.replace(/<[^>]+>/g, "")).trim();
        if (txt) {
          hasAnyInRow = true;
          for (let k = 0; k < colRepeat; k++) {
            rowCells.push({ c: cCursor + k, raw: txt });
          }
        }
        cCursor += colRepeat;
      }
      if (hasAnyInRow) {
        for (let rr = 0; rr < rowRepeat; rr++) {
          for (const item of rowCells) {
            cells[`${rCursor + rr},${item.c}`] = { raw: item.raw };
          }
        }
        rCursor += rowRepeat;
      } else {
        // Empty repeated rows at bottom of ODS (often 1048500) shouldn't inflate rCursor infinitely
        if (Number(rRepM?.[1] || 1) < 1000) rCursor += Number(rRepM?.[1] || 1);
      }
    }
    return { name: sheetName, cells };
  });
  return sheets.length > 0 ? sheets : [{ name: "ODS导入表", cells: {} }];
}

export async function importOdpBuffer(buffer) {
  const zip = await readZip(buffer, { lazy: true });
  const xml = await zip.getTextAsync("content.xml");
  if (!xml) throw new Error("无效的 ODP 演示文件");
  const pageMatches = xml.match(/<draw:page\b[^>]*>[\s\S]*?<\/draw:page>/g) || [];
  return pageMatches.map((pXml, idx) => {
    const frames = pXml.match(/<draw:(?:frame|custom-shape|rect|g)\b[^>]*>[\s\S]*?<\/draw:(?:frame|custom-shape|rect|g)>/g) || [];
    const elements = [];
    const cmToPx = (v, scale) => {
      const m = /([\d.]+)\s*(cm|in|pt|px)/i.exec(String(v || ""));
      if (!m) return null;
      const num = Number(m[1]);
      const u = m[2].toLowerCase();
      const cm = u === "in" ? num * 2.54 : (u === "pt" ? num * 0.0352778 : (u === "px" ? num * 0.026458 : num));
      return Math.round(cm * scale);
    };
    frames.forEach((fXml, i) => {
      const texts = (fXml.match(/<text:p\b[^>]*>[\s\S]*?<\/text:p>/g) || [])
        .map(t => unescapeXml(t.replace(/<[^>]+>/g, "")).trim())
        .filter(Boolean);
      if (texts.length === 0) return;
      const openTag = fXml.slice(0, fXml.indexOf(">") + 1);
      const x = cmToPx(/svg:x="([^"]+)"/.exec(openTag)?.[1], 960 / 25.4) ?? 68;
      const y = cmToPx(/svg:y="([^"]+)"/.exec(openTag)?.[1], 540 / 14.29) ?? (64 + elements.length * 74);
      const w = cmToPx(/svg:width="([^"]+)"/.exec(openTag)?.[1], 960 / 25.4) ?? 820;
      const h = cmToPx(/svg:height="([^"]+)"/.exec(openTag)?.[1], 540 / 14.29) ?? 64;
      const isTitle = /presentation:class="(?:title|subtitle)"/i.test(openTag) || elements.length === 0;
      elements.push({
        id: `odp_el_${idx}_${i}`,
        type: isTitle ? "heading" : "text",
        x: Math.max(16, Math.min(900, x)),
        y: Math.max(16, Math.min(490, y)),
        w: Math.max(80, Math.min(920, w)),
        h: Math.max(36, Math.min(480, h)),
        text: texts.join("\n"),
        fontSize: isTitle ? 32 : 18,
        bold: isTitle,
        color: "#181715"
      });
    });
    if (elements.length === 0) {
      const directParas = (pXml.match(/<text:p\b[^>]*>[\s\S]*?<\/text:p>/g) || [])
        .map(t => unescapeXml(t.replace(/<[^>]+>/g, "")).trim())
        .filter(Boolean);
      directParas.forEach((txt, i) => {
        elements.push({
          id: `odp_p_${idx}_${i}`,
          type: i === 0 ? "heading" : "text",
          x: 68,
          y: 64 + i * 74,
          w: 820,
          h: 60,
          text: txt,
          fontSize: i === 0 ? 32 : 18,
          bold: i === 0,
          color: "#181715"
        });
      });
    }
    return {
      id: `odp_${idx}`,
      bg: "#ffffff",
      notes: "",
      elements
    };
  });
}

/* ---------- 4. Markdown Slides (---) <-> PPT Deck & JSON <-> Excel ---------- */
export function markdownSlidesToDeck(mdText) {
  const rawSlides = String(mdText || "").split(/\n---\n/);
  return rawSlides.map((chunk, sIdx) => {
    const lines = chunk.split("\n").map(l => l.trim()).filter(Boolean);
    const elements = [];
    let yCursor = 72;
    lines.forEach((line, i) => {
      if (line.startsWith("# ")) {
        elements.push({
          id: `md_s${sIdx}_${i}`, type: "heading",
          x: 72, y: yCursor, w: 816, h: 68,
          text: line.slice(2).trim(), fontSize: 36, fontWeight: 700, color: "#181715"
        });
        yCursor += 86;
      } else if (line.startsWith("## ")) {
        elements.push({
          id: `md_s${sIdx}_${i}`, type: "heading",
          x: 72, y: yCursor, w: 816, h: 48,
          text: line.slice(3).trim(), fontSize: 24, fontWeight: 600, color: "#3b3834"
        });
        yCursor += 62;
      } else {
        elements.push({
          id: `md_s${sIdx}_${i}`, type: "text",
          x: 72, y: yCursor, w: 816, h: 44,
          text: line.replace(/^[-*]\s+/, "• "), fontSize: 18, color: "#2d2a26"
        });
        yCursor += 50;
      }
    });
    return {
      id: `md_slide_${Date.now()}_${sIdx}`,
      bg: "#fbfaf7",
      notes: "",
      elements
    };
  }).filter(s => s.elements.length > 0);
}

export function deckToMarkdownSlides(slides) {
  return slides.map(s => {
    const lines = (s.elements || []).map((el, idx) => {
      const txt = el.text || el.title || (el.type === "metric" ? `${el.value} (${el.label})` : "");
      if (!txt) return "";
      if (el.type === "heading" || idx === 0) return `# ${txt}`;
      return `- ${txt}`;
    }).filter(Boolean);
    return lines.join("\n\n");
  }).join("\n\n---\n\n");
}

export function jsonToSheetCells(jsonData) {
  const parsed = typeof jsonData === "string" ? parseTolerantJson(jsonData).value : jsonData;
  const cells = {};
  if (Array.isArray(parsed) && parsed.length > 0) {
    if (typeof parsed[0] === "object" && parsed[0] !== null && !Array.isArray(parsed[0])) {
      const headers = Array.from(new Set(parsed.flatMap(obj => (obj && typeof obj === "object" ? Object.keys(obj) : []))));
      headers.forEach((h, c) => { cells[`0,${c}`] = { raw: h, bold: true }; });
      parsed.forEach((rowObj, rIdx) => {
        if (!rowObj || typeof rowObj !== "object") return;
        headers.forEach((h, c) => {
          const val = rowObj[h];
          if (val !== undefined && val !== null) {
            cells[`${rIdx + 1},${c}`] = { raw: typeof val === "object" ? JSON.stringify(val) : String(val) };
          }
        });
      });
      return cells;
    }
    if (Array.isArray(parsed[0])) {
      parsed.forEach((rowArr, r) => {
        if (!Array.isArray(rowArr)) return;
        rowArr.forEach((val, c) => {
          if (val !== undefined && val !== null) cells[`${r},${c}`] = { raw: typeof val === "object" ? JSON.stringify(val) : String(val) };
        });
      });
      return cells;
    }
    cells["0,0"] = { raw: "序号", bold: true };
    cells["0,1"] = { raw: "值", bold: true };
    parsed.forEach((val, r) => {
      cells[`${r + 1},0`] = { raw: String(r + 1) };
      cells[`${r + 1},1`] = { raw: val == null ? "" : String(val) };
    });
    return cells;
  }
  if (parsed && typeof parsed === "object") {
    // If object wraps a primary array (e.g. { code: 200, data: [...] }), prefer tabularizing that array
    const arrEntry = Object.entries(parsed).find(([, v]) => Array.isArray(v) && v.length > 0 && typeof v[0] === "object");
    if (arrEntry) return jsonToSheetCells(arrEntry[1]);
    cells["0,0"] = { raw: "键名 (Key)", bold: true };
    cells["0,1"] = { raw: "类型", bold: true };
    cells["0,2"] = { raw: "值 (Value)", bold: true };
    Object.entries(parsed).forEach(([k, v], r) => {
      cells[`${r + 1},0`] = { raw: k };
      cells[`${r + 1},1`] = { raw: v === null ? "null" : Array.isArray(v) ? `array[${v.length}]` : typeof v };
      cells[`${r + 1},2`] = { raw: v && typeof v === "object" ? JSON.stringify(v) : String(v ?? "null") };
    });
    return cells;
  }
  throw new Error("JSON 需为对象或非空数组");
}

/* ---------- 5. JSON / JSONC / JSONL Auto-Formatting, Sorting, Highlighting & Outline ---------- */
function stripJsonCommentsAndTrailingCommas(src) {
  // Fast chunked slice buffering — O(N) even on 10MB+ JSONC files
  const ncParts = [];
  let segStart = 0;
  let inStr = false;
  let escaped = false;
  const n = src.length;
  for (let i = 0; i < n; i++) {
    const ch = src[i];
    if (inStr) {
      if (escaped) escaped = false;
      else if (ch === "\\") escaped = true;
      else if (ch === '"') inStr = false;
      continue;
    }
    if (ch === '"') {
      inStr = true;
      continue;
    }
    if (ch === "/") {
      const nxt = src[i + 1];
      if (nxt === "/") {
        if (i > segStart) ncParts.push(src.slice(segStart, i));
        i += 2;
        while (i < n && src[i] !== "\n") i++;
        segStart = i; // Keep newline if present
        continue;
      }
      if (nxt === "*") {
        if (i > segStart) ncParts.push(src.slice(segStart, i));
        i += 2;
        while (i < n && !(src[i] === "*" && src[i + 1] === "/")) i++;
        i++; // Advance to '/'
        segStart = i + 1;
        continue;
      }
    }
  }
  if (segStart < n) ncParts.push(src.slice(segStart));
  const noComments = ncParts.length === 1 ? ncParts[0] : ncParts.join("");

  // String-aware trailing comma removal (NEVER mutates ",}" or ",]" inside string literals!)
  const outParts = [];
  segStart = 0;
  inStr = false;
  escaped = false;
  const m = noComments.length;
  for (let i = 0; i < m; i++) {
    const ch = noComments[i];
    if (inStr) {
      if (escaped) escaped = false;
      else if (ch === "\\") escaped = true;
      else if (ch === '"') inStr = false;
      continue;
    }
    if (ch === '"') {
      inStr = true;
      continue;
    }
    if (ch === ",") {
      let j = i + 1;
      while (j < m && (noComments[j] === " " || noComments[j] === "\t" || noComments[j] === "\n" || noComments[j] === "\r")) j++;
      if (noComments[j] === "}" || noComments[j] === "]") {
        if (i > segStart) outParts.push(noComments.slice(segStart, i));
        segStart = i + 1;
      }
    }
  }
  if (segStart < m) outParts.push(noComments.slice(segStart));
  return outParts.length === 1 ? outParts[0] : outParts.join("");
}

export function parseTolerantJson(rawText) {
  const trimmed = String(rawText ?? "").replace(/^\uFEFF/, "").trim();
  if (!trimmed) throw new Error("JSON 内容为空");
  try {
    return { value: JSON.parse(trimmed), repaired: false, kind: "json" };
  } catch (strictErr) {
    // Try JSONC (comments + trailing commas outside strings)
    const cleaned = stripJsonCommentsAndTrailingCommas(trimmed);
    try {
      return { value: JSON.parse(cleaned), repaired: true, kind: "jsonc" };
    } catch (_) {}

    // Try JSONL / NDJSON (newline-delimited JSON / JSONC objects)
    const lines = trimmed.split(/\r?\n/).map(l => l.trim()).filter(l => l && !l.startsWith("//"));
    if (lines.length >= 2) {
      try {
        const items = lines.map(l => JSON.parse(stripJsonCommentsAndTrailingCommas(l)));
        return { value: items, repaired: true, kind: "jsonl" };
      } catch (_) {}
    }
    throw strictErr;
  }
}

export function sortJsonDeep(val) {
  if (Array.isArray(val)) return val.map(sortJsonDeep);
  if (val && typeof val === "object") {
    const sorted = {};
    for (const k of Object.keys(val).sort((a, b) => a.localeCompare(b))) {
      sorted[k] = sortJsonDeep(val[k]);
    }
    return sorted;
  }
  return val;
}

export function formatJsonText(rawText, { indent = 2, sortKeys = false, minify = false } = {}) {
  const { value, repaired, kind } = parseTolerantJson(rawText);
  const target = sortKeys ? sortJsonDeep(value) : value;
  const formatted = minify ? JSON.stringify(target) : JSON.stringify(target, null, indent);
  return { formatted, value: target, repaired, kind };
}

// Strict O(N) zero-backtracking, zero-rest-slice JSON syntax highlighter
export function highlightJsonToHtml(prettyJson) {
  const s = String(prettyJson ?? "");
  const out = [];
  let i = 0;
  const n = s.length;
  while (i < n) {
    const ch = s[i];
    if (ch === '"') {
      let j = i + 1;
      let esc = false;
      while (j < n) {
        const c = s[j];
        if (esc) esc = false;
        else if (c === "\\") esc = true;
        else if (c === '"') { j++; break; }
        j++;
      }
      const rawStr = s.slice(i, j);
      let k = j;
      while (k < n && (s[k] === " " || s[k] === "\t")) k++;
      const isKey = s[k] === ":";
      out.push(`<span class="${isKey ? "json-key" : "json-str"}">${escapeXml(rawStr)}</span>`);
      i = j;
      continue;
    }
    if (ch === "{" || ch === "}" || ch === "[" || ch === "]" || ch === "," || ch === ":") {
      out.push(`<span class="json-punct">${ch}</span>`);
      i++;
      continue;
    }
    if (ch === "-" || (ch >= "0" && ch <= "9")) {
      let j = i;
      if (s[j] === "-") j++;
      const intStart = j;
      while (j < n && s[j] >= "0" && s[j] <= "9") j++;
      if (j > intStart) {
        if (j < n && s[j] === ".") {
          j++;
          while (j < n && s[j] >= "0" && s[j] <= "9") j++;
        }
        if (j < n && (s[j] === "e" || s[j] === "E")) {
          let e = j + 1;
          if (e < n && (s[e] === "+" || s[e] === "-")) e++;
          const expStart = e;
          while (e < n && s[e] >= "0" && s[e] <= "9") e++;
          if (e > expStart) j = e;
        }
        out.push(`<span class="json-num">${s.slice(i, j)}</span>`);
        i = j;
        continue;
      }
    }
    if (ch === "t" && s.startsWith("true", i) && !/[A-Za-z0-9_$]/.test(s[i + 4] || "")) {
      out.push(`<span class="json-bool">true</span>`);
      i += 4;
      continue;
    }
    if (ch === "f" && s.startsWith("false", i) && !/[A-Za-z0-9_$]/.test(s[i + 5] || "")) {
      out.push(`<span class="json-bool">false</span>`);
      i += 5;
      continue;
    }
    if (ch === "n" && s.startsWith("null", i) && !/[A-Za-z0-9_$]/.test(s[i + 4] || "")) {
      out.push(`<span class="json-null">null</span>`);
      i += 4;
      continue;
    }
    // Batch plain whitespace runs for fewer array pushes
    if (ch === " " || ch === "\n" || ch === "\r" || ch === "\t") {
      let j = i + 1;
      while (j < n && (s[j] === " " || s[j] === "\n" || s[j] === "\r" || s[j] === "\t")) j++;
      out.push(s.slice(i, j));
      i = j;
      continue;
    }
    out.push(escapeXml(ch));
    i++;
  }
  return out.join("");
}

export function extractJsonStatsAndOutline(value) {
  let keys = 0;
  let maxDepth = 0;
  const walk = (node, depth) => {
    if (depth > maxDepth) maxDepth = depth;
    if (Array.isArray(node)) {
      if (depth < 12) node.slice(0, 200).forEach(item => walk(item, depth + 1));
    } else if (node && typeof node === "object") {
      const ks = Object.keys(node);
      keys += ks.length;
      if (depth < 12) ks.slice(0, 200).forEach(k => walk(node[k], depth + 1));
    }
  };
  walk(value, 1);

  const outline = [];
  if (Array.isArray(value)) {
    outline.push({ label: `Root Array [${value.length} 项]`, level: 1, key: "" });
    value.slice(0, 30).forEach((item, i) => {
      const preview = item && typeof item === "object"
        ? (item.name || item.title || item.id || `{${Object.keys(item).length} 键}`)
        : String(item);
      outline.push({ label: `[${i}] ${String(preview).slice(0, 28)}`, level: 2, key: String(i) });
    });
  } else if (value && typeof value === "object") {
    for (const [k, v] of Object.entries(value)) {
      const badge = v === null ? "null"
        : Array.isArray(v) ? `[${v.length}]`
        : typeof v === "object" ? `{${Object.keys(v).length}}`
        : typeof v;
      outline.push({ label: `${k} : ${badge}`, level: 1, key: k });
      if (v && typeof v === "object" && !Array.isArray(v)) {
        Object.keys(v).slice(0, 12).forEach(subK => {
          outline.push({ label: subK, level: 2, key: subK });
        });
      }
    }
  }
  return { keys, maxDepth, outline };
}

/* ---------- 5b. Interactive Collapsible Structured Tree & YAML / XML / CONF Engines ---------- */
function formatPrimitiveSpan(val) {
  if (val === null || val === undefined) return `<span class="json-null">null</span>`;
  if (typeof val === "boolean") return `<span class="json-bool">${val}</span>`;
  if (typeof val === "number") return `<span class="json-num">${val}</span>`;
  const s = String(val);
  if (s.length > 2000) {
    return `<span class="json-str">&quot;${escapeXml(s.slice(0, 2000))}…&quot;</span> <span class="st-badge">共 ${s.length.toLocaleString()} 字符</span>`;
  }
  return `<span class="json-str">&quot;${escapeXml(s)}&quot;</span>`;
}

function renderStructuredChildrenChunk(entries, startIdx, depth, maxDepth, state) {
  const { pageSize, maxTotalNodes, budget, lazyStore } = state;
  const endIdx = Math.min(entries.length, startIdx + pageSize);
  const parts = [];
  for (let i = startIdx; i < endIdx; i++) {
    const [k, v] = entries[i];
    parts.push(renderStructuredNodeInternal(v, k, depth, maxDepth, state, false));
  }
  if (endIdx < entries.length) {
    const rem = entries.length - endIdx;
    const nextBatch = Math.min(pageSize, rem);
    if (lazyStore) {
      const moreId = lazyStore.length;
      lazyStore.push({ kind: "more-struct", entries, startIdx: endIdx, depth, maxDepth });
      parts.push(`<div class="st-leaf"><button type="button" class="struct-pill-btn st-load-more-btn" data-st-more="${moreId}">⚡ 继续加载下 ${nextBatch} 项（剩余 ${rem.toLocaleString()} 项）</button></div>`);
    } else {
      parts.push(`<div class="st-leaf"><span class="json-null">… 其余 ${rem.toLocaleString()} 项已折叠</span></div>`);
    }
  }
  return parts.join("");
}

function renderStructuredNodeInternal(val, keyLabel, depth, maxDepth, state, isRoot = false) {
  const { budget, maxTotalNodes, lazyStore } = state;
  budget.count++;
  const keyHtml = keyLabel !== null
    ? `<span class="json-key">${escapeXml(String(keyLabel))}</span><span class="json-punct">: </span>`
    : "";

  if (Array.isArray(val)) {
    if (val.length === 0) {
      return `<div class="st-leaf">${keyHtml}<span class="json-punct">[]</span> <span class="st-badge">空数组</span></div>`;
    }
    if (depth >= maxDepth) {
      return `<div class="st-leaf">${keyHtml}<span class="st-badge">Array [${val.length}]</span></div>`;
    }
    const shouldDefer = !isRoot && (depth >= 4 || budget.count >= maxTotalNodes);
    if (shouldDefer && lazyStore) {
      const lazyId = lazyStore.length;
      lazyStore.push({ kind: "lazy-struct", val, depth: depth + 1, maxDepth });
      return `<details class="st-node st-lazy" data-st-lazy="${lazyId}">
        <summary class="st-summary">${keyHtml}<span class="st-badge st-arr">Array [${val.length}]</span> <span class="st-lazy-hint">点击按需展开</span></summary>
        <div class="st-children"></div>
      </details>`;
    }
    const entries = val.map((item, idx) => [`[${idx}]`, item]);
    const openAttr = depth < 4 && budget.count < maxTotalNodes ? " open" : "";
    const inner = renderStructuredChildrenChunk(entries, 0, depth + 1, maxDepth, state);
    return `<details class="st-node${isRoot ? " st-root" : ""}"${openAttr}>
      <summary class="st-summary">${keyHtml}<span class="st-badge st-arr">Array [${val.length}]</span></summary>
      <div class="st-children">${inner}</div>
    </details>`;
  }

  if (val && typeof val === "object") {
    const entries = Object.entries(val);
    if (entries.length === 0) {
      return `<div class="st-leaf">${keyHtml}<span class="json-punct">{}</span> <span class="st-badge">空对象</span></div>`;
    }
    if (depth >= maxDepth) {
      return `<div class="st-leaf">${keyHtml}<span class="st-badge">Object {${entries.length}}</span></div>`;
    }
    const shouldDefer = !isRoot && (depth >= 4 || budget.count >= maxTotalNodes);
    if (shouldDefer && lazyStore) {
      const lazyId = lazyStore.length;
      lazyStore.push({ kind: "lazy-struct", val, depth: depth + 1, maxDepth });
      return `<details class="st-node st-lazy" data-st-lazy="${lazyId}">
        <summary class="st-summary">${keyHtml}<span class="st-badge st-obj">Object {${entries.length}}</span> <span class="st-lazy-hint">点击按需展开</span></summary>
        <div class="st-children"></div>
      </details>`;
    }
    const openAttr = depth < 4 && budget.count < maxTotalNodes ? " open" : "";
    const inner = renderStructuredChildrenChunk(entries, 0, depth + 1, maxDepth, state);
    return `<details class="st-node${isRoot ? " st-root" : ""}"${openAttr}>
      <summary class="st-summary">${keyHtml}<span class="st-badge st-obj">Object {${entries.length}}</span></summary>
      <div class="st-children">${inner}</div>
    </details>`;
  }

  return `<div class="st-leaf">${keyHtml}${formatPrimitiveSpan(val)}</div>`;
}

export function renderStructuredTreeHtml(value, rootLabel = "root", maxDepth = 14, opts = {}) {
  const state = {
    pageSize: opts.pageSize || 80,
    maxTotalNodes: opts.maxTotalNodes || 550,
    budget: { count: 0 },
    lazyStore: opts.lazyStore || null
  };
  return `<div class="structured-tree st-tree">${renderStructuredNodeInternal(value, rootLabel, 0, maxDepth, state, true)}</div>`;
}

export function hydrateLazyTreeEntry(lazyStore, id, opts = {}) {
  const entry = lazyStore?.[id];
  if (!entry) return "";
  const state = {
    pageSize: opts.pageSize || 80,
    maxTotalNodes: opts.maxTotalNodes || 350,
    budget: { count: 0 },
    lazyStore
  };
  if (entry.kind === "lazy-struct") {
    const entries = Array.isArray(entry.val)
      ? entry.val.map((item, idx) => [`[${idx}]`, item])
      : Object.entries(entry.val);
    return renderStructuredChildrenChunk(entries, 0, entry.depth, entry.maxDepth, state);
  }
  if (entry.kind === "more-struct") {
    return renderStructuredChildrenChunk(entry.entries, entry.startIdx, entry.depth, entry.maxDepth, state);
  }
  if (entry.kind === "lazy-xml") {
    return renderXmlChildrenChunk(entry.children, 0, entry.depth, state);
  }
  if (entry.kind === "more-xml") {
    return renderXmlChildrenChunk(entry.children, entry.startIdx, entry.depth, state);
  }
  return "";
}

/* --- YAML (.yml / .yaml) Parser, Serializer & Highlighter --- */
function stripInlineComment(str, commentChars = "#") {
  let inSingle = false;
  let inDouble = false;
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (ch === "\\" && inDouble) { i++; continue; }
    if (ch === "'" && !inDouble) inSingle = !inSingle;
    else if (ch === '"' && !inSingle) inDouble = !inDouble;
    else if (!inSingle && !inDouble && commentChars.includes(ch)) {
      if (i === 0 || /\s/.test(str[i - 1])) return str.slice(0, i).trimEnd();
    }
  }
  return str.trimEnd();
}

function splitTopLevelCommas(inner) {
  const parts = [];
  let cur = "";
  let depth = 0;
  let inSingle = false;
  let inDouble = false;
  for (let i = 0; i < inner.length; i++) {
    const ch = inner[i];
    if (ch === "\\" && inDouble) { cur += ch + (inner[i + 1] || ""); i++; continue; }
    if (ch === "'" && !inDouble) inSingle = !inSingle;
    else if (ch === '"' && !inSingle) inDouble = !inDouble;
    else if (!inSingle && !inDouble) {
      if (ch === "[" || ch === "{") depth++;
      else if (ch === "]" || ch === "}") depth = Math.max(0, depth - 1);
      else if (ch === "," && depth === 0) {
        parts.push(cur.trim());
        cur = "";
        continue;
      }
    }
    cur += ch;
  }
  if (cur.trim() !== "") parts.push(cur.trim());
  return parts;
}

function parseYamlScalar(raw) {
  const s = stripInlineComment(String(raw ?? "").trim(), "#").trim();
  if (s === "" || s === "null" || s === "~" || s === "Null" || s === "NULL") return null;
  if (s === "true" || s === "True" || s === "TRUE") return true;
  if (s === "false" || s === "False" || s === "FALSE") return false;
  if ((s.startsWith('"') && s.endsWith('"') && s.length >= 2)) {
    try { return JSON.parse(s); } catch (_) { return s.slice(1, -1); }
  }
  if (s.startsWith("'") && s.endsWith("'") && s.length >= 2) {
    return s.slice(1, -1).replace(/''/g, "'");
  }
  if (s.startsWith("[") && s.endsWith("]")) {
    const inner = s.slice(1, -1).trim();
    if (!inner) return [];
    return splitTopLevelCommas(inner).map(parseYamlScalar);
  }
  if (s.startsWith("{") && s.endsWith("}")) {
    const inner = s.slice(1, -1).trim();
    if (!inner) return {};
    const obj = {};
    for (const pair of splitTopLevelCommas(inner)) {
      const ci = pair.indexOf(":");
      if (ci > 0) {
        const k = pair.slice(0, ci).trim().replace(/^["']|["']$/g, "");
        obj[k] = parseYamlScalar(pair.slice(ci + 1));
      }
    }
    return obj;
  }
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(s)) {
    const n = Number(s);
    if (Number.isFinite(n)) return n;
  }
  return s;
}

function findYamlKeyColon(content) {
  let inSingle = false;
  let inDouble = false;
  for (let i = 0; i < content.length; i++) {
    const ch = content[i];
    if (ch === "\\" && inDouble) { i++; continue; }
    if (ch === "'" && !inDouble) inSingle = !inSingle;
    else if (ch === '"' && !inSingle) inDouble = !inDouble;
    else if (!inSingle && !inDouble && ch === ":") {
      const next = content[i + 1];
      if (next === undefined || next === " " || next === "\t") return i;
    }
  }
  return -1;
}

function parseSingleYamlDoc(rawLines) {
  const entries = [];
  for (let i = 0; i < rawLines.length; i++) {
    const line = rawLines[i];
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith("#")) continue;
    const indent = line.match(/^\s*/)[0].length;
    entries.push({ indent, raw: line, text: trimmed, lineNo: i });
  }
  if (entries.length === 0) return {};

  let idx = 0;
  const parseBlock = (minIndent) => {
    if (idx >= entries.length) return null;
    const first = entries[idx];
    const isSeq = first.text === "-" || first.text.startsWith("- ");
    if (isSeq) {
      const arr = [];
      const seqIndent = first.indent;
      while (idx < entries.length && entries[idx].indent === seqIndent && (entries[idx].text === "-" || entries[idx].text.startsWith("- "))) {
        const cur = entries[idx];
        const afterDash = cur.text.length > 1 ? cur.text.slice(1).trim() : "";
        idx++;
        if (!afterDash) {
          if (idx < entries.length && entries[idx].indent > seqIndent) arr.push(parseBlock(entries[idx].indent));
          else arr.push(null);
        } else {
          const ci = findYamlKeyColon(afterDash);
          if (ci > 0) {
            // Inline mapping started on the same line as "- key: val"
            const itemObj = {};
            const k = afterDash.slice(0, ci).trim().replace(/^["']|["']$/g, "");
            const vStr = afterDash.slice(ci + 1).trim();
            if (vStr === "" || /^[|>][+-]?$/.test(vStr)) {
              if (idx < entries.length && entries[idx].indent > seqIndent) {
                itemObj[k] = /^[|>][+-]?$/.test(vStr) ? collectBlockScalar(rawLines, cur.lineNo, seqIndent, vStr) : parseBlock(entries[idx].indent);
              } else {
                itemObj[k] = null;
              }
            } else {
              itemObj[k] = parseYamlScalar(vStr);
            }
            if (idx < entries.length && entries[idx].indent > seqIndent) {
              const extra = parseBlock(entries[idx].indent);
              if (extra && typeof extra === "object" && !Array.isArray(extra)) Object.assign(itemObj, extra);
            }
            arr.push(itemObj);
          } else {
            arr.push(parseYamlScalar(afterDash));
          }
        }
      }
      return arr;
    }

    const obj = {};
    const mapIndent = first.indent;
    while (idx < entries.length && entries[idx].indent >= minIndent) {
      const cur = entries[idx];
      if (cur.indent < mapIndent) break;
      if (cur.indent > mapIndent) { idx++; continue; }
      if (cur.text === "-" || cur.text.startsWith("- ")) break;
      const ci = findYamlKeyColon(cur.text);
      if (ci === -1) {
        idx++;
        continue;
      }
      const key = cur.text.slice(0, ci).trim().replace(/^["']|["']$/g, "");
      const rest = cur.text.slice(ci + 1).trim();
      idx++;
      if (/^[|>][+-]?$/.test(rest)) {
        obj[key] = collectBlockScalar(rawLines, cur.lineNo, mapIndent, rest);
        while (idx < entries.length && entries[idx].indent > mapIndent) idx++;
      } else if (rest === "" || rest.startsWith("#")) {
        if (idx < entries.length && (entries[idx].indent > mapIndent || (entries[idx].indent === mapIndent && (entries[idx].text === "-" || entries[idx].text.startsWith("- "))))) {
          obj[key] = parseBlock(entries[idx].indent);
        } else {
          obj[key] = null;
        }
      } else {
        obj[key] = parseYamlScalar(rest);
      }
    }
    return obj;
  };

  const collectBlockScalar = (allLines, headerLineNo, baseIndent, style) => {
    const buf = [];
    let blockIndent = -1;
    for (let li = headerLineNo + 1; li < allLines.length; li++) {
      const l = allLines[li];
      if (!l.trim()) { buf.push(""); continue; }
      const ind = l.match(/^\s*/)[0].length;
      if (ind <= baseIndent) break;
      if (blockIndent === -1) blockIndent = ind;
      buf.push(l.slice(Math.min(blockIndent, ind)));
    }
    while (buf.length > 0 && buf[buf.length - 1] === "") buf.pop();
    return style.startsWith(">") ? buf.join(" ").trim() : buf.join("\n");
  };

  return parseBlock(entries[0].indent);
}

export function parseYaml(rawText) {
  const cleaned = String(rawText ?? "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n");
  if (!cleaned.trim()) throw new Error("YAML 内容为空");
  const allLines = cleaned.split("\n");
  const docs = [];
  let cur = [];
  for (const line of allLines) {
    if (/^---\s*(?:#.*)?$/.test(line)) {
      if (cur.some(l => l.trim() && !l.trim().startsWith("#"))) docs.push(cur);
      cur = [];
    } else if (/^\.\.\.\s*(?:#.*)?$/.test(line)) {
      if (cur.some(l => l.trim() && !l.trim().startsWith("#"))) docs.push(cur);
      cur = [];
    } else {
      cur.push(line);
    }
  }
  if (cur.some(l => l.trim() && !l.trim().startsWith("#"))) docs.push(cur);
  if (docs.length === 0) return {};
  if (docs.length === 1) return parseSingleYamlDoc(docs[0]);
  return docs.map(d => parseSingleYamlDoc(d));
}

export function stringifyYaml(val, indentStep = 2, depth = 0) {
  const pad = " ".repeat(depth * indentStep);
  if (val === null || val === undefined) return "null";
  if (typeof val === "boolean" || typeof val === "number") return String(val);
  if (typeof val === "string") {
    if (val.includes("\n")) {
      const innerPad = " ".repeat((depth + 1) * indentStep);
      return "|\n" + val.split("\n").map(l => innerPad + l).join("\n");
    }
    if (val === "" || /[:#\[\]{}&*!|>'"%@`]|^\s|\s$|^(?:true|false|null|~|-?\d+(?:\.\d+)?)$/i.test(val)) {
      return JSON.stringify(val);
    }
    return val;
  }
  if (Array.isArray(val)) {
    if (val.length === 0) return "[]";
    return val.map(item => {
      if (item && typeof item === "object") {
        const nested = stringifyYaml(item, indentStep, depth + 1);
        const lines = nested.split("\n");
        const firstLine = lines[0].trimStart();
        const rest = lines.slice(1).join("\n");
        return `${pad}- ${firstLine}${rest ? "\n" + rest : ""}`;
      }
      return `${pad}- ${stringifyYaml(item, indentStep, depth + 1)}`;
    }).join("\n");
  }
  if (typeof val === "object") {
    const entries = Object.entries(val);
    if (entries.length === 0) return "{}";
    return entries.map(([k, v]) => {
      const keyOut = /[:#\s\[\]{}]/.test(k) ? JSON.stringify(k) : k;
      if (v && typeof v === "object" && (Array.isArray(v) ? v.length > 0 : Object.keys(v).length > 0)) {
        return `${pad}${keyOut}:\n${stringifyYaml(v, indentStep, depth + 1)}`;
      }
      return `${pad}${keyOut}: ${stringifyYaml(v, indentStep, depth + 1)}`;
    }).join("\n");
  }
  return String(val);
}

export function formatYamlText(rawText, { indent = 2, sortKeys = false } = {}) {
  const parsed = parseYaml(rawText);
  const target = sortKeys ? sortJsonDeep(parsed) : parsed;
  const formatted = stringifyYaml(target, indent, 0);
  return { formatted, value: target };
}

export function highlightYamlToHtml(text) {
  return String(text ?? "").split("\n").map(line => {
    const trimmed = line.trim();
    if (!trimmed) return "";
    if (trimmed.startsWith("#")) return `<span class="code-comment">${escapeXml(line)}</span>`;
    if (/^(?:---|\.\.\.)\s*$/.test(trimmed)) return `<span class="json-bool">${escapeXml(line)}</span>`;
    const m = line.match(/^(\s*)(-\s+)?([^:#\n]+?)(:)(\s*)(.*)$/);
    if (m) {
      const [, sp, dash = "", key, colon, gap, valRaw] = m;
      const valHtml = highlightInlineConfigValue(valRaw, "#");
      return `${escapeXml(sp)}<span class="json-punct">${escapeXml(dash)}</span><span class="json-key">${escapeXml(key)}</span><span class="json-punct">${colon}</span>${escapeXml(gap)}${valHtml}`;
    }
    const seqM = line.match(/^(\s*)(-\s+)(.*)$/);
    if (seqM) {
      return `${escapeXml(seqM[1])}<span class="json-punct">${escapeXml(seqM[2])}</span>${highlightInlineConfigValue(seqM[3], "#")}`;
    }
    return highlightInlineConfigValue(line, "#");
  }).join("\n");
}

function highlightInlineConfigValue(valRaw, commentChars = "#") {
  if (!valRaw) return "";
  const stripped = stripInlineComment(valRaw, commentChars);
  const commentPart = valRaw.slice(stripped.length);
  const cHtml = commentPart ? `<span class="code-comment">${escapeXml(commentPart)}</span>` : "";
  const s = stripped.trim();
  const leadSp = stripped.slice(0, stripped.length - stripped.trimStart().length);
  if (!s) return escapeXml(stripped) + cHtml;
  if (/^(?:true|false|yes|no|on|off)$/i.test(s)) return `${escapeXml(leadSp)}<span class="json-bool">${escapeXml(s)}</span>${cHtml}`;
  if (/^(?:null|~)$/i.test(s)) return `${escapeXml(leadSp)}<span class="json-null">${escapeXml(s)}</span>${cHtml}`;
  if (/^-?\d+(?:\.\d+)?(?:ms|s|m|h|d|k|kb|m|mb|g|gb|%)?$/i.test(s)) return `${escapeXml(leadSp)}<span class="json-num">${escapeXml(s)}</span>${cHtml}`;
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
    return `${escapeXml(leadSp)}<span class="json-str">${escapeXml(s)}</span>${cHtml}`;
  }
  return `${escapeXml(leadSp)}<span class="json-str">${escapeXml(s)}</span>${cHtml}`;
}

/* --- XML (.xml / .plist / .svg / .pom / .xaml) Pure-JS Parser, Formatter, Tree & Highlighter --- */
export function parseXmlToTree(rawText) {
  const src = String(rawText ?? "").replace(/^\uFEFF/, "");
  if (!src.trim()) throw new Error("XML 内容为空");

  const tokenRe = /<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<!DOCTYPE[\s\S]*?>|<\/[A-Za-z_][\w:.-]*\s*>|<[A-Za-z_][\w:.-]*(?:\s+[^<>]*?)?\s*\/?>|[^<]+/g;
  const rootWrapper = { type: "document", prolog: [], children: [] };
  const stack = [rootWrapper];
  let m;
  let lastIdx = 0;

  while ((m = tokenRe.exec(src)) !== null) {
    if (m.index > lastIdx) {
      const gap = src.slice(lastIdx, m.index).trim();
      if (gap) throw new Error(`XML 语法异常，位置 ${lastIdx} 附近: ${gap.slice(0, 24)}`);
    }
    lastIdx = tokenRe.lastIndex;
    const tok = m[0];
    const parent = stack[stack.length - 1];

    if (tok.startsWith("<?") || tok.startsWith("<!DOCTYPE")) {
      rootWrapper.prolog.push(tok);
    } else if (tok.startsWith("<!--")) {
      parent.children.push({ type: "comment", text: tok.slice(4, -3).trim() });
    } else if (tok.startsWith("<![CDATA[")) {
      parent.children.push({ type: "cdata", text: tok.slice(9, -3) });
    } else if (tok.startsWith("</")) {
      const closeTag = tok.slice(2, -1).trim();
      if (stack.length <= 1 || parent.tag !== closeTag) {
        throw new Error(`XML 标签不匹配：遇到 </${closeTag}>，期望 </${parent.tag || "文档结束"}>`);
      }
      stack.pop();
    } else if (tok.startsWith("<")) {
      const selfClosing = tok.endsWith("/>");
      const inner = tok.slice(1, selfClosing ? -2 : -1).trim();
      const nameMatch = inner.match(/^([A-Za-z_][\w:.-]*)/);
      if (!nameMatch) throw new Error(`无效的 XML 标签：${tok.slice(0, 32)}`);
      const tag = nameMatch[1];
      const attrSrc = inner.slice(tag.length);
      const attrs = [];
      const attrRe = /([A-Za-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
      let am;
      while ((am = attrRe.exec(attrSrc)) !== null) {
        attrs.push({ name: am[1], value: unescapeXml(am[2] ?? am[3] ?? "") });
      }
      const elNode = { type: "element", tag, attrs, children: [] };
      parent.children.push(elNode);
      if (!selfClosing) stack.push(elNode);
    } else {
      const trimmed = tok.trim();
      if (trimmed) parent.children.push({ type: "text", text: unescapeXml(trimmed) });
    }
  }

  if (stack.length > 1) {
    throw new Error(`XML 存在未闭合标签：<${stack[stack.length - 1].tag}>`);
  }
  const elements = rootWrapper.children.filter(c => c.type === "element");
  if (elements.length === 0) throw new Error("未检测到有效的 XML 根元素");
  return { prolog: rootWrapper.prolog, children: rootWrapper.children, root: elements[0] };
}

export function formatXmlText(rawText, { indent = 2, minify = false } = {}) {
  const ast = parseXmlToTree(rawText);
  const renderAttrs = (attrs) => attrs.map(a => ` ${a.name}="${escapeXml(a.value)}"`).join("");
  const serialize = (node, depth) => {
    const pad = minify ? "" : " ".repeat(depth * indent);
    const nl = minify ? "" : "\n";
    if (node.type === "comment") return `${pad}<!-- ${node.text} -->`;
    if (node.type === "cdata") return `${pad}<![CDATA[${node.text}]]>`;
    if (node.type === "text") return `${pad}${escapeXml(node.text)}`;
    const attrStr = renderAttrs(node.attrs || []);
    if (!node.children || node.children.length === 0) return `${pad}<${node.tag}${attrStr}/>`;
    if (node.children.length === 1 && node.children[0].type === "text") {
      return `${pad}<${node.tag}${attrStr}>${escapeXml(node.children[0].text)}</${node.tag}>`;
    }
    const inner = node.children.map(c => serialize(c, depth + 1)).join(nl);
    return `${pad}<${node.tag}${attrStr}>${nl}${inner}${nl}${pad}</${node.tag}>`;
  };
  const parts = [...ast.prolog, ...ast.children.map(c => serialize(c, 0))];
  return { formatted: parts.join(minify ? "" : "\n"), ast };
}

export function highlightXmlToHtml(rawText) {
  const src = String(rawText ?? "");
  const tokenRe = /(<!--[\s\S]*?-->)|(<!\[CDATA\[[\s\S]*?\]\]>)|(<\?[\s\S]*?\?>)|(<!DOCTYPE[\s\S]*?>)|(<\/?[A-Za-z_][\w:.-]*(?:\s+[^<>]*?)?\s*\/?>)/g;
  let out = "";
  let last = 0;
  let m;
  while ((m = tokenRe.exec(src)) !== null) {
    if (m.index > last) out += escapeXml(src.slice(last, m.index));
    last = tokenRe.lastIndex;
    if (m[1]) out += `<span class="code-comment">${escapeXml(m[1])}</span>`;
    else if (m[2]) out += `<span class="json-null">${escapeXml(m[2])}</span>`;
    else if (m[3] || m[4]) out += `<span class="json-bool">${escapeXml(m[3] || m[4])}</span>`;
    else if (m[5]) {
      const tagTok = m[5];
      const tagM = tagTok.match(/^(<\/?)([A-Za-z_][\w:.-]*)([\s\S]*?)(\/?>)$/);
      if (!tagM) {
        out += escapeXml(tagTok);
      } else {
        const [, openBracket, tagName, attrPart, closeBracket] = tagM;
        const attrsHtml = attrPart.replace(/([A-Za-z_][\w:.-]*)(\s*=\s*)("[^"]*"|'[^']*')/g, (_, aName, eq, aVal) =>
          `<span class="json-num">${escapeXml(aName)}</span><span class="json-punct">${escapeXml(eq)}</span><span class="json-str">${escapeXml(aVal)}</span>`
        );
        out += `<span class="json-punct">${escapeXml(openBracket)}</span><span class="json-key">${escapeXml(tagName)}</span>${attrsHtml}<span class="json-punct">${escapeXml(closeBracket)}</span>`;
      }
    }
  }
  if (last < src.length) out += escapeXml(src.slice(last));
  return out;
}

function renderXmlNodeInternal(node, depth, state, isRoot = false) {
  const { budget, maxTotalNodes, lazyStore } = state;
  budget.count++;
  if (node.type === "comment") {
    const txt = node.text.length > 2000 ? `${node.text.slice(0, 2000)}…` : node.text;
    return `<div class="st-leaf"><span class="code-comment">&lt;!-- ${escapeXml(txt)} --&gt;</span></div>`;
  }
  if (node.type === "cdata") {
    const txt = node.text.length > 2000 ? `${node.text.slice(0, 2000)}…` : node.text;
    return `<div class="st-leaf"><span class="st-badge">CDATA</span> <span class="json-str">${escapeXml(txt)}</span></div>`;
  }
  if (node.type === "text") {
    const txt = node.text.length > 2000 ? `${node.text.slice(0, 2000)}…` : node.text;
    return `<div class="st-leaf"><span class="json-str">${escapeXml(txt)}</span></div>`;
  }
  const attrsHtml = (node.attrs || []).map(a =>
    ` <span class="xml-attr-pill"><span class="json-num">${escapeXml(a.name)}</span>=<span class="json-str">&quot;${escapeXml(a.value)}&quot;</span></span>`
  ).join("");
  const tagBadge = `<span class="json-punct">&lt;</span><span class="json-key">${escapeXml(node.tag)}</span>${attrsHtml}<span class="json-punct">&gt;</span>`;
  if (!node.children || node.children.length === 0) {
    return `<div class="st-leaf">${tagBadge} <span class="st-badge">空标签</span></div>`;
  }
  if (node.children.length === 1 && node.children[0].type === "text") {
    const t = node.children[0].text;
    const shown = t.length > 2000 ? `${t.slice(0, 2000)}…` : t;
    return `<div class="st-leaf">${tagBadge} <span class="json-str">${escapeXml(shown)}</span></div>`;
  }
  const shouldDefer = !isRoot && (depth >= 3 || budget.count >= maxTotalNodes);
  if (shouldDefer && lazyStore) {
    const lazyId = lazyStore.length;
    lazyStore.push({ kind: "lazy-xml", children: node.children, depth: depth + 1 });
    return `<details class="st-node st-lazy" data-st-lazy="${lazyId}">
      <summary class="st-summary">${tagBadge} <span class="st-badge st-obj">${node.children.length} 子节点</span> <span class="st-lazy-hint">点击按需展开</span></summary>
      <div class="st-children"></div>
    </details>`;
  }
  const openAttr = depth < 3 && budget.count < maxTotalNodes ? " open" : "";
  const kids = renderXmlChildrenChunk(node.children, 0, depth + 1, state);
  return `<details class="st-node${isRoot ? " st-root" : ""}"${openAttr}>
    <summary class="st-summary">${tagBadge} <span class="st-badge st-obj">${node.children.length} 子节点</span></summary>
    <div class="st-children">${kids}</div>
  </details>`;
}

function renderXmlChildrenChunk(children, startIdx, depth, state) {
  const { pageSize, lazyStore } = state;
  const endIdx = Math.min(children.length, startIdx + pageSize);
  const parts = [];
  for (let i = startIdx; i < endIdx; i++) {
    parts.push(renderXmlNodeInternal(children[i], depth, state, false));
  }
  if (endIdx < children.length) {
    const rem = children.length - endIdx;
    const nextBatch = Math.min(pageSize, rem);
    if (lazyStore) {
      const moreId = lazyStore.length;
      lazyStore.push({ kind: "more-xml", children, startIdx: endIdx, depth });
      parts.push(`<div class="st-leaf"><button type="button" class="struct-pill-btn st-load-more-btn" data-st-more="${moreId}">⚡ 继续加载下 ${nextBatch} 个节点（剩余 ${rem.toLocaleString()} 个）</button></div>`);
    } else {
      parts.push(`<div class="st-leaf"><span class="json-null">… 其余 ${rem.toLocaleString()} 个子节点已折叠</span></div>`);
    }
  }
  return parts.join("");
}

export function renderXmlTreeHtml(ast, opts = {}) {
  const state = {
    pageSize: opts.pageSize || 80,
    maxTotalNodes: opts.maxTotalNodes || 550,
    budget: { count: 0 },
    lazyStore: opts.lazyStore || null
  };
  return `<div class="structured-tree st-tree">${(ast.children || []).map((c, i) => renderXmlNodeInternal(c, 0, state, i === 0)).join("")}</div>`;
}

export function extractXmlStatsAndOutline(ast) {
  let keys = 0;
  let maxDepth = 0;
  const outline = [];
  const walk = (node, depth) => {
    if (depth > maxDepth) maxDepth = depth;
    if (node.type !== "element") return;
    keys++;
    if (depth <= 2 && outline.length < 40) {
      const idAttr = (node.attrs || []).find(a => a.name === "id" || a.name === "name");
      const label = `<${node.tag}>${idAttr ? ` (${idAttr.value})` : ""}`;
      outline.push({ label, level: depth, key: node.tag });
    }
    (node.children || []).forEach(c => walk(c, depth + 1));
  };
  (ast.children || []).forEach(c => walk(c, 1));
  return { keys, maxDepth, outline };
}

export function xmlTreeToPlainObject(node) {
  if (!node) return {};
  if (node.root) return { [node.root.tag]: xmlTreeToPlainObject(node.root) };
  if (node.type === "text" || node.type === "cdata") return node.text;
  const elChildren = (node.children || []).filter(c => c.type === "element");
  const textChildren = (node.children || []).filter(c => c.type === "text" || c.type === "cdata");
  if (elChildren.length === 0 && (node.attrs || []).length === 0) {
    return textChildren.map(t => t.text).join(" ").trim();
  }
  const obj = {};
  (node.attrs || []).forEach(a => { obj[`@${a.name}`] = a.value; });
  for (const child of elChildren) {
    const val = xmlTreeToPlainObject(child);
    if (obj[child.tag] !== undefined) {
      if (!Array.isArray(obj[child.tag])) obj[child.tag] = [obj[child.tag]];
      obj[child.tag].push(val);
    } else {
      obj[child.tag] = val;
    }
  }
  if (textChildren.length > 0 && elChildren.length === 0) {
    obj["#text"] = textChildren.map(t => t.text).join(" ").trim();
  }
  return obj;
}

/* --- CONF / INI / TOML / ENV / PROPERTIES / Nginx-style .conf Engine --- */
function parseConfScalar(raw) {
  const s = stripInlineComment(String(raw ?? "").trim(), "#;").trim();
  if (s === "true" || s === "on" || s === "yes") return true;
  if (s === "false" || s === "off" || s === "no") return false;
  if ((s.startsWith('"') && s.endsWith('"') && s.length >= 2) || (s.startsWith("'") && s.endsWith("'") && s.length >= 2)) {
    return s.slice(1, -1);
  }
  if (s.startsWith("[") && s.endsWith("]")) {
    const inner = s.slice(1, -1).trim();
    if (!inner) return [];
    return splitTopLevelCommas(inner).map(parseConfScalar);
  }
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(s)) {
    const n = Number(s);
    if (Number.isFinite(n)) return n;
  }
  return s;
}

export function parseConfToStructure(rawText) {
  const src = String(rawText ?? "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n");
  if (!src.trim()) throw new Error("配置文件内容为空");
  const lines = src.split("\n");

  // Detect Nginx / Caddy / Apache brace-block config style
  const hasBraceBlocks = lines.some(l => /^\s*[A-Za-z_][\w./:-]*(?:\s+[^{;\n#]+)?\s*\{\s*(?:#.*)?$/.test(l));
  if (hasBraceBlocks) {
    const root = {};
    const stack = [root];
    const addProp = (target, key, val) => {
      if (target[key] === undefined) target[key] = val;
      else if (Array.isArray(target[key])) target[key].push(val);
      else target[key] = [target[key], val];
    };
    for (const rawLine of lines) {
      const line = stripInlineComment(rawLine, "#").trim();
      if (!line) continue;
      if (line === "}" || line === "};") {
        if (stack.length > 1) stack.pop();
        continue;
      }
      const openM = line.match(/^([^{]+?)\s*\{\s*$/);
      if (openM) {
        const blockName = openM[1].trim();
        const child = {};
        addProp(stack[stack.length - 1], blockName, child);
        stack.push(child);
        continue;
      }
      const cleanStmt = line.replace(/;\s*$/, "").trim();
      const kvEq = cleanStmt.match(/^([A-Za-z_][\w.-]*)\s*=\s*(.*)$/);
      if (kvEq) {
        addProp(stack[stack.length - 1], kvEq[1], parseConfScalar(kvEq[2]));
        continue;
      }
      const dirM = cleanStmt.match(/^([^\s]+)\s+(.+)$/);
      if (dirM) {
        addProp(stack[stack.length - 1], dirM[1], parseConfScalar(dirM[2]));
      } else if (cleanStmt) {
        addProp(stack[stack.length - 1], cleanStmt, true);
      }
    }
    return { value: root, dialect: "nginx-conf" };
  }

  // INI / TOML / .env / .properties / systemd .conf dialect
  const root = {};
  let currentTarget = root;
  for (const rawLine of lines) {
    const trimmed = rawLine.trim();
    if (!trimmed || trimmed.startsWith("#") || trimmed.startsWith(";")) continue;

    const arrSec = trimmed.match(/^\[\[([^\]]+)\]\]\s*(?:[#;].*)?$/);
    if (arrSec) {
      const secName = arrSec[1].trim();
      if (!Array.isArray(root[secName])) root[secName] = [];
      const item = {};
      root[secName].push(item);
      currentTarget = item;
      continue;
    }

    const secM = trimmed.match(/^\[([^\]]+)\]\s*(?:[#;].*)?$/);
    if (secM) {
      const secPath = secM[1].trim();
      if (!root[secPath] || typeof root[secPath] !== "object" || Array.isArray(root[secPath])) {
        root[secPath] = {};
      }
      currentTarget = root[secPath];
      continue;
    }

    const bodyLine = trimmed.replace(/^export\s+/, "");
    const eqIdx = bodyLine.indexOf("=");
    const colonIdx = bodyLine.indexOf(":");
    let sepIdx = -1;
    if (eqIdx > 0 && (colonIdx === -1 || eqIdx < colonIdx)) sepIdx = eqIdx;
    else if (colonIdx > 0) sepIdx = colonIdx;

    if (sepIdx > 0) {
      const k = bodyLine.slice(0, sepIdx).trim();
      const v = parseConfScalar(bodyLine.slice(sepIdx + 1));
      if (currentTarget[k] === undefined) currentTarget[k] = v;
      else if (Array.isArray(currentTarget[k])) currentTarget[k].push(v);
      else currentTarget[k] = [currentTarget[k], v];
    }
  }
  return { value: root, dialect: "ini-conf" };
}

export function formatConfText(rawText, { indent = 2, sortKeys = false } = {}) {
  const { value, dialect } = parseConfToStructure(rawText);
  const src = String(rawText ?? "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n");
  const lines = src.split("\n");

  if (dialect === "nginx-conf") {
    let depth = 0;
    const out = [];
    for (const rawLine of lines) {
      const t = rawLine.trim();
      if (!t) { out.push(""); continue; }
      if (t.startsWith("}")) depth = Math.max(0, depth - 1);
      out.push(" ".repeat(depth * indent) + t);
      if (t.endsWith("{")) depth++;
    }
    return { formatted: out.join("\n"), value: sortKeys ? sortJsonDeep(value) : value, dialect };
  }

  // Normalize INI/TOML/ENV spacing while preserving comments & optional per-section key sort
  const sections = [{ header: null, items: [] }];
  for (const rawLine of lines) {
    const t = rawLine.trim();
    if (!t) continue;
    if (/^\[+[^\]]+\]+\s*(?:[#;].*)?$/.test(t)) {
      sections.push({ header: t, items: [] });
    } else if (t.startsWith("#") || t.startsWith(";")) {
      sections[sections.length - 1].items.push({ type: "comment", text: t });
    } else {
      const eqM = t.match(/^(export\s+)?([^=:\s][^=:]*?)\s*([=:])\s*(.*)$/);
      if (eqM) {
        const exp = eqM[1] || "";
        const sep = eqM[3] === "=" ? (exp ? "=" : " = ") : ": ";
        sections[sections.length - 1].items.push({ type: "kv", key: eqM[2].trim(), text: `${exp}${eqM[2].trim()}${sep}${eqM[4].trim()}` });
      } else {
        sections[sections.length - 1].items.push({ type: "raw", text: t });
      }
    }
  }
  const formattedBlocks = sections.filter(s => s.header || s.items.length > 0).map(s => {
    const items = sortKeys
      ? [
          ...s.items.filter(i => i.type !== "kv"),
          ...s.items.filter(i => i.type === "kv").sort((a, b) => a.key.localeCompare(b.key))
        ]
      : s.items;
    return [s.header, ...items.map(i => i.text)].filter(Boolean).join("\n");
  });
  return { formatted: formattedBlocks.join("\n\n"), value: sortKeys ? sortJsonDeep(value) : value, dialect };
}

export function highlightConfToHtml(rawText) {
  return String(rawText ?? "").split("\n").map(line => {
    const t = line.trim();
    if (!t) return "";
    if (t.startsWith("#") || t.startsWith(";")) return `<span class="code-comment">${escapeXml(line)}</span>`;
    if (/^\[+[^\]]+\]+/.test(t)) return `<span class="json-bool">${escapeXml(line)}</span>`;
    const braceM = line.match(/^(\s*)([^{#\n]+?)(\s*\{\s*)(#.*)?$/);
    if (braceM) {
      const c = braceM[4] ? `<span class="code-comment">${escapeXml(braceM[4])}</span>` : "";
      return `${escapeXml(braceM[1])}<span class="json-key">${escapeXml(braceM[2])}</span><span class="json-punct">${escapeXml(braceM[3])}</span>${c}`;
    }
    if (t === "}" || t === "};") return `<span class="json-punct">${escapeXml(line)}</span>`;
    const kvM = line.match(/^(\s*)(export\s+)?([^=:\s][^=:\n]*?)(\s*[=:]\s*)(.*)$/);
    if (kvM) {
      return `${escapeXml(kvM[1])}<span class="json-bool">${escapeXml(kvM[2] || "")}</span><span class="json-key">${escapeXml(kvM[3])}</span><span class="json-punct">${escapeXml(kvM[4])}</span>${highlightInlineConfigValue(kvM[5], "#;")}`;
    }
    const dirM = line.match(/^(\s*)([A-Za-z_][\w.-]*)(\s+)(.+?)(;?)(\s*#.*)?$/);
    if (dirM) {
      const c = dirM[6] ? `<span class="code-comment">${escapeXml(dirM[6])}</span>` : "";
      return `${escapeXml(dirM[1])}<span class="json-key">${escapeXml(dirM[2])}</span>${escapeXml(dirM[3])}${highlightInlineConfigValue(dirM[4], "#;")}<span class="json-punct">${escapeXml(dirM[5])}</span>${c}`;
    }
    return escapeXml(line);
  }).join("\n");
}

function sliceAtLineBoundary(str, maxChars) {
  const s = String(str ?? "");
  if (!Number.isFinite(maxChars) || maxChars <= 0 || s.length <= maxChars) {
    return { slice: s, truncated: false, shownChars: s.length, totalChars: s.length };
  }
  const nlIdx = s.indexOf("\n", maxChars);
  const cut = nlIdx !== -1 && nlIdx < maxChars + 4000 ? nlIdx : maxChars;
  return {
    slice: s.slice(0, cut),
    truncated: cut < s.length,
    shownChars: cut,
    totalChars: s.length
  };
}

/* --- Unified Non-Destructive Structured Analyzer (JSON / YAML / XML / CONF / SQL) --- */
export function analyzeStructuredText(rawText, kind = "json", opts = {}) {
  const {
    indent = 2,
    sortKeys = false,
    minify = false,
    view = "both",
    needPrettyText = false,
    maxHighlightChars = 120_000,
    lazyStore = null,
    preParsed = null
  } = opts;
  const k = ["json", "yaml", "xml", "conf", "sql"].includes(kind) ? kind : "json";
  const wantTree = view === "both" || view === "tree";
  const wantPretty = view === "both" || view === "pretty" || needPrettyText;
  const wantHighlight = view === "both" || view === "pretty";

  try {
    if (k === "sql") {
      const parsed = preParsed && preParsed.kind === "sql" ? preParsed.sqlAst : parseSqlStructure(rawText);
      const prettyText = wantPretty ? formatSqlText(rawText, { indent, minify }) : "";
      const rawChunk = wantHighlight ? sliceAtLineBoundary(rawText, maxHighlightChars) : null;
      const fmtChunk = (view === "both") ? sliceAtLineBoundary(prettyText, maxHighlightChars) : null;
      return {
        ok: true,
        kind: "sql",
        subKind: "sql",
        repaired: false,
        value: parsed.value,
        sqlAst: parsed,
        prettyText,
        highlightedHtml: rawChunk ? highlightSqlToHtml(rawChunk.slice) : "",
        formattedHighlightedHtml: fmtChunk ? highlightSqlToHtml(fmtChunk.slice) : "",
        highlightTruncated: rawChunk ? rawChunk.truncated : false,
        highlightedChars: rawChunk ? rawChunk.shownChars : 0,
        totalHighlightChars: rawChunk ? rawChunk.totalChars : 0,
        treeHtml: wantTree ? renderStructuredTreeHtml(parsed.value, `SQL (${parsed.statements.length} 语句 · ${parsed.tables.length} 表)`, 14, { lazyStore }) : "",
        stats: parsed.stats
      };
    }
    if (k === "json") {
      const parsed = preParsed && preParsed.kind === "json"
        ? preParsed
        : (() => {
            const p = parseTolerantJson(rawText);
            return { kind: "json", value: p.value, repaired: p.repaired, subKind: p.kind };
          })();
      const value = sortKeys ? sortJsonDeep(parsed.value) : parsed.value;
      const stats = extractJsonStatsAndOutline(value);
      const prettyText = wantPretty
        ? (minify ? JSON.stringify(value) : JSON.stringify(value, null, indent))
        : "";
      const chunk = wantHighlight ? sliceAtLineBoundary(prettyText, maxHighlightChars) : null;
      return {
        ok: true, kind: "json", subKind: parsed.subKind, repaired: parsed.repaired, value,
        prettyText,
        highlightedHtml: chunk ? highlightJsonToHtml(chunk.slice) : "",
        highlightTruncated: chunk ? chunk.truncated : false,
        highlightedChars: chunk ? chunk.shownChars : 0,
        totalHighlightChars: chunk ? chunk.totalChars : 0,
        treeHtml: wantTree ? renderStructuredTreeHtml(value, Array.isArray(value) ? "JSON Array" : "JSON Root", 14, { lazyStore }) : "",
        stats
      };
    }
    if (k === "yaml") {
      const rawValue = preParsed && preParsed.kind === "yaml" ? preParsed.value : parseYaml(rawText);
      const value = sortKeys ? sortJsonDeep(rawValue) : rawValue;
      const stats = extractJsonStatsAndOutline(value);
      const prettyText = wantPretty ? stringifyYaml(value, indent, 0) : "";
      const rawChunk = wantHighlight ? sliceAtLineBoundary(rawText, maxHighlightChars) : null;
      const fmtChunk = (view === "both") ? sliceAtLineBoundary(prettyText, maxHighlightChars) : null;
      return {
        ok: true, kind: "yaml", subKind: "yaml", repaired: false, value,
        prettyText,
        highlightedHtml: rawChunk ? highlightYamlToHtml(rawChunk.slice) : "",
        formattedHighlightedHtml: fmtChunk ? highlightYamlToHtml(fmtChunk.slice) : "",
        highlightTruncated: rawChunk ? rawChunk.truncated : false,
        highlightedChars: rawChunk ? rawChunk.shownChars : 0,
        totalHighlightChars: rawChunk ? rawChunk.totalChars : 0,
        treeHtml: wantTree ? renderStructuredTreeHtml(value, "YAML Document", 14, { lazyStore }) : "",
        stats
      };
    }
    if (k === "xml") {
      const ast = preParsed && preParsed.kind === "xml" ? preParsed.xmlAst : parseXmlToTree(rawText);
      const stats = extractXmlStatsAndOutline(ast);
      const value = (view === "both" || needPrettyText) ? xmlTreeToPlainObject(ast) : null;
      let prettyText = "";
      if (wantPretty) {
        const renderAttrs = (attrs) => attrs.map(a => ` ${a.name}="${escapeXml(a.value)}"`).join("");
        const serialize = (node, depth) => {
          const pad = minify ? "" : " ".repeat(depth * indent);
          const nl = minify ? "" : "\n";
          if (node.type === "comment") return `${pad}<!-- ${node.text} -->`;
          if (node.type === "cdata") return `${pad}<![CDATA[${node.text}]]>`;
          if (node.type === "text") return `${pad}${escapeXml(node.text)}`;
          const attrStr = renderAttrs(node.attrs || []);
          if (!node.children || node.children.length === 0) return `${pad}<${node.tag}${attrStr}/>`;
          if (node.children.length === 1 && node.children[0].type === "text") {
            return `${pad}<${node.tag}${attrStr}>${escapeXml(node.children[0].text)}</${node.tag}>`;
          }
          const inner = node.children.map(c => serialize(c, depth + 1)).join(nl);
          return `${pad}<${node.tag}${attrStr}>${nl}${inner}${nl}${pad}</${node.tag}>`;
        };
        prettyText = [...ast.prolog, ...ast.children.map(c => serialize(c, 0))].join(minify ? "" : "\n");
      }
      const chunk = wantHighlight ? sliceAtLineBoundary(prettyText, maxHighlightChars) : null;
      return {
        ok: true, kind: "xml", subKind: "xml", repaired: false, value, xmlAst: ast,
        prettyText,
        highlightedHtml: chunk ? highlightXmlToHtml(chunk.slice) : "",
        highlightTruncated: chunk ? chunk.truncated : false,
        highlightedChars: chunk ? chunk.shownChars : 0,
        totalHighlightChars: chunk ? chunk.totalChars : 0,
        treeHtml: wantTree ? renderXmlTreeHtml(ast, { lazyStore }) : "",
        stats
      };
    }
    const parsedConf = preParsed && preParsed.kind === "conf" ? preParsed : parseConfToStructure(rawText);
    const value = sortKeys ? sortJsonDeep(parsedConf.value) : parsedConf.value;
    const dialect = parsedConf.dialect || parsedConf.subKind || "ini-conf";
    const stats = extractJsonStatsAndOutline(value);
    const prettyText = wantPretty ? formatConfText(rawText, { indent, sortKeys }).formatted : "";
    const rawChunk = wantHighlight ? sliceAtLineBoundary(rawText, maxHighlightChars) : null;
    const fmtChunk = (view === "both") ? sliceAtLineBoundary(prettyText, maxHighlightChars) : null;
    return {
      ok: true, kind: "conf", subKind: dialect, repaired: false, value,
      prettyText,
      highlightedHtml: rawChunk ? highlightConfToHtml(rawChunk.slice) : "",
      formattedHighlightedHtml: fmtChunk ? highlightConfToHtml(fmtChunk.slice) : "",
      highlightTruncated: rawChunk ? rawChunk.truncated : false,
      highlightedChars: rawChunk ? rawChunk.shownChars : 0,
      totalHighlightChars: rawChunk ? rawChunk.totalChars : 0,
      treeHtml: wantTree ? renderStructuredTreeHtml(value, dialect === "nginx-conf" ? "CONF Blocks" : "CONF Sections", 14, { lazyStore }) : "",
      stats
    };
  } catch (error) {
    return { ok: false, kind: k, error };
  }
}

/* ---------- 6. Adaptive Multi-Format File Type Detector (Magic Bytes + Fast 8KB Sniffing) ---------- */
function readFileBufferSafe(file) {
  if (typeof file?.arrayBuffer === "function") return file.arrayBuffer();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error || new Error("读取文件内容失败"));
    reader.readAsArrayBuffer(file);
  });
}

function decodeTextBytesSmart(bytes) {
  return decodeTextBytesAuto(bytes);
}

const LARGE_TEXT_EXT_KIND = {
  ".sql": "sql", ".ddl": "sql", ".dml": "sql", ".psql": "sql", ".mysql": "sql",
  ".log": "txt", ".txt": "txt",
  ".md": "md", ".markdown": "md",
  ".json": "json", ".jsonc": "json", ".jsonl": "json", ".ndjson": "json",
  ".yml": "yaml", ".yaml": "yaml",
  ".xml": "xml", ".svg": "xml",
  ".conf": "conf", ".cfg": "conf", ".ini": "conf", ".toml": "conf", ".env": "conf", ".properties": "conf"
};

const CFB_NOISE_TOKENS = /^(?:Root Entry|WordDocument|Workbook|Book|PowerPoint Document|Current User|Pictures|SummaryInformation|DocumentSummaryInformation|CompObj|1Table|0Table|Data|ObjectPool|MsoDataStore|Normal\.dotm?|Times New Roman|Calibri|SimSun|Arial|Microsoft (?:Office )?(?:Word|Excel|PowerPoint).*)$/i;

export function extractLegacyCfbParagraphs(bytes) {
  const paras = [];
  const seen = new Set();
  const pushClean = (raw) => {
    const cleaned = String(raw || "")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F\uFFFD\uF000-\uF8FF]/g, "")
      .replace(/\s+/g, " ")
      .trim();
    if (cleaned.length < 3 || CFB_NOISE_TOKENS.test(cleaned)) return;
    if (/^[0-9A-Za-z_./:\\-]{1,4}$/.test(cleaned)) return;
    if (!seen.has(cleaned)) {
      seen.add(cleaned);
      paras.push(cleaned);
    }
  };

  // 1. Scan UTF-16LE runs (standard storage for CJK & Unicode text inside Office 97-2003 .doc/.xls/.ppt)
  for (let parity = 0; parity < 2; parity++) {
    let run = [];
    let cjkOrAlpha = 0;
    for (let i = parity; i + 1 < bytes.length; i += 2) {
      const cp = bytes[i] | (bytes[i + 1] << 8);
      const isPrintableAscii = cp >= 0x20 && cp <= 0x7e;
      const isCjk = (cp >= 0x4e00 && cp <= 0x9fff) || (cp >= 0x3000 && cp <= 0x303f) || (cp >= 0xff01 && cp <= 0xff5e);
      const isBreak = cp === 0x000d || cp === 0x000a;
      if (isPrintableAscii || isCjk || isBreak) {
        if (isBreak) {
          if (run.length >= 4 && cjkOrAlpha >= 2) pushClean(String.fromCharCode(...run));
          run = [];
          cjkOrAlpha = 0;
        } else {
          run.push(cp);
          if (isCjk || (cp >= 65 && cp <= 90) || (cp >= 97 && cp <= 122)) cjkOrAlpha++;
          if (run.length >= 600) {
            if (cjkOrAlpha >= 4) pushClean(String.fromCharCode(...run));
            run = [];
            cjkOrAlpha = 0;
          }
        }
      } else {
        if (run.length >= 5 && cjkOrAlpha >= 3) pushClean(String.fromCharCode(...run));
        run = [];
        cjkOrAlpha = 0;
      }
    }
    if (run.length >= 5 && cjkOrAlpha >= 3) pushClean(String.fromCharCode(...run));
  }

  // 2. Scan clean single-byte ASCII runs if UTF-16LE yielded very few lines
  if (paras.length < 4) {
    let asc = "";
    for (let i = 512; i < bytes.length; i++) {
      const b = bytes[i];
      if ((b >= 0x20 && b <= 0x7e) || b === 0x09) {
        asc += String.fromCharCode(b);
      } else {
        if (asc.length >= 8 && /[A-Za-z]{3,}/.test(asc)) pushClean(asc);
        asc = "";
      }
    }
    if (asc.length >= 8 && /[A-Za-z]{3,}/.test(asc)) pushClean(asc);
  }
  return paras.slice(0, 1200);
}

export async function detectAdaptiveFileType(file) {
  const name = (file?.name || "").toLowerCase();
  const ext = name.includes(".") ? name.slice(name.lastIndexOf(".")) : "";
  const fileSize = typeof file?.size === "number" ? file.size : 0;

  // 0. Zero-OOM fast-path for huge spreadsheets (> 4 MB .xlsx / .xlsm / .csv / .tsv): inspect only 64KB header!
  if (fileSize > 4 * 1024 * 1024 && (ext === ".xlsx" || ext === ".xlsm" || ext === ".csv" || ext === ".tsv") && typeof file.slice === "function") {
    const headBuf = await file.slice(0, 65536).arrayBuffer();
    const headBytes = new Uint8Array(headBuf);
    if ((ext === ".xlsx" || ext === ".xlsm") && headBytes.length >= 4 && headBytes[0] === 0x50 && headBytes[1] === 0x4b && headBytes[2] === 0x03 && headBytes[3] === 0x04) {
      return {
        kind: "xlsx",
        module: "excel",
        label: "超大 Excel 工作簿 (.xlsx 流式引擎)",
        isLargeFile: true,
        macroEnabled: ext === ".xlsm",
        originalExt: ext
      };
    }
    if (ext === ".csv" || ext === ".tsv") {
      return { kind: ext.slice(1), module: "excel", label: ext === ".tsv" ? "超大 TSV 表格 (流式索引)" : "超大 CSV 表格 (流式索引)", isLargeFile: true };
    }
  }

  // 0b. Zero-OOM fast-path for huge text/SQL/log/JSONL files (> 4 MB): never load full file into RAM!
  if (fileSize > 4 * 1024 * 1024 && LARGE_TEXT_EXT_KIND[ext] && typeof file.slice === "function") {
    const headBuf = await file.slice(0, 65536).arrayBuffer();
    const sampleText = decodeTextBytesSmart(new Uint8Array(headBuf));
    const kind = LARGE_TEXT_EXT_KIND[ext];
    return {
      kind,
      module: "word",
      label: kind === "sql" ? "超大 SQL 脚本 (流式分页)" : `超大 ${kind.toUpperCase()} 文件 (流式分页)`,
      isLargeText: true,
      sampleText
    };
  }

  const buf = await readFileBufferSafe(file);
  const bytes = new Uint8Array(buf);

  // 1. Magic-byte binary detection (resilient even if extension is missing or misnamed!)
  if (bytes.length >= 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46) {
    return { kind: "pdf", module: "pdf", label: "PDF 文档", buffer: buf };
  }
  // 1b. Legacy Microsoft Office 97-2003 OLE2 / CFB binary container (D0 CF 11 E0 A1 B1 1A E1)
  if (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0 &&
    bytes[4] === 0xa1 && bytes[5] === 0xb1 && bytes[6] === 0x1a && bytes[7] === 0xe1
  ) {
    const rawAscii = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(bytes.length, 262144)));
    const isXls = ext === ".xls" || (!ext && /W\x00o\x00r\x00k\x00b\x00o\x00o\x00k|B\x00o\x00o\x00k/.test(rawAscii));
    const isPpt = ext === ".ppt" || (!ext && /P\x00o\x00w\x00e\x00r\x00P\x00o\x00i\x00n\x00t/.test(rawAscii));
    const recovered = extractLegacyCfbParagraphs(bytes);
    if (isXls) {
      return {
        kind: "legacy-xls",
        module: "excel",
        label: "旧版 Excel 97-2003 (.xls 兼容提取)",
        isLegacyCfb: true,
        originalExt: ext || ".xls",
        recoveredLines: recovered,
        buffer: buf
      };
    }
    if (isPpt) {
      return {
        kind: "legacy-ppt",
        module: "ppt",
        label: "旧版 PowerPoint 97-2003 (.ppt 兼容提取)",
        isLegacyCfb: true,
        originalExt: ext || ".ppt",
        recoveredLines: recovered,
        buffer: buf
      };
    }
    return {
      kind: "legacy-doc",
      module: "word",
      label: "旧版 Word 97-2003 (.doc 兼容提取)",
      isLegacyCfb: true,
      originalExt: ext || ".doc",
      recoveredLines: recovered,
      buffer: buf
    };
  }
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) {
    try {
      const zip = await readZip(buf, { lazy: true });
      const hasVba = zip.has("word/vbaProject.bin") || zip.has("xl/vbaProject.bin") || zip.has("ppt/vbaProject.bin");
      if (zip.has("word/document.xml")) {
        const macro = hasVba || ext === ".docm";
        return { kind: "docx", module: "word", label: macro ? "Word 启用宏文档 (.docm)" : "Word (.docx)", macroEnabled: macro, originalExt: ext, buffer: buf };
      }
      if (zip.has("xl/workbook.xml")) {
        const macro = hasVba || ext === ".xlsm";
        return { kind: "xlsx", module: "excel", label: macro ? "Excel 启用宏工作簿 (.xlsm)" : "Excel (.xlsx)", macroEnabled: macro, originalExt: ext, buffer: buf };
      }
      if (zip.has("ppt/presentation.xml")) {
        const macro = hasVba || ext === ".pptm";
        return { kind: "pptx", module: "ppt", label: macro ? "PowerPoint 启用宏演示 (.pptm)" : "PowerPoint (.pptx)", macroEnabled: macro, originalExt: ext, buffer: buf };
      }
      const mime = (await zip.getTextAsync("mimetype")).toLowerCase();
      if (mime.includes("spreadsheet")) return { kind: "ods", module: "excel", label: "OpenDocument 表格 (.ods)", buffer: buf };
      if (mime.includes("presentation")) return { kind: "odp", module: "ppt", label: "OpenDocument 演示 (.odp)", buffer: buf };
      if (zip.has("content.xml")) return { kind: "odt", module: "word", label: "OpenDocument 文档 (.odt)", buffer: buf };
    } catch (_) {}
  }

  const text = decodeTextBytesSmart(bytes);
  // Sniff ONLY 8KB header + 4KB tail so 20MB+ text/JSON/CSV files detect in <1ms without full-string regexes!
  const head = text.slice(0, 8192).replace(/^\uFEFF/, "").trimStart();
  const tail = (text.length > 4096 ? text.slice(-4096) : head).trimEnd();

  // 2. RTF header
  if (ext === ".rtf" || head.startsWith("{\\rtf")) {
    return { kind: "rtf", module: "word", label: "RTF 富文本", text, buffer: buf };
  }

  // 2b. Explicit SQL script formats
  if ([".sql", ".ddl", ".dml", ".psql", ".mysql"].includes(ext)) {
    return { kind: "sql", module: "word", label: "SQL 脚本", text, buffer: buf };
  }

  // 3. Explicit or sniffed JSON / JSONC / JSONL / GeoJSON
  const looksJsonExt = [".json", ".jsonc", ".jsonl", ".ndjson", ".geojson"].includes(ext);
  const noLeadComments = head.replace(/^(?:\s*(?:\/\/[^\n]*|\/\*[\s\S]*?\*\/)\s*)+/, "");
  const looksJsonBody = (noLeadComments.startsWith("{") && tail.endsWith("}")) || (noLeadComments.startsWith("[") && tail.endsWith("]"));

  if (looksJsonExt && text.length > 200_000 && !(head.includes('"slides"') && head.includes('"elements"'))) {
    // Fast-path for large JSON files: avoid double-parsing here (WordStudio parses once with lazy tree!)
    const lbl = ext === ".jsonl" || ext === ".ndjson" ? "JSONL 大数据流" : "JSON 大文件（极速只读模式）";
    return { kind: "json", module: "word", label: lbl, text, buffer: buf };
  }

  if (looksJsonExt || looksJsonBody) {
    try {
      const parsed = parseTolerantJson(text);
      const isRealAirSlideDeck = parsed.value
        && !Array.isArray(parsed.value)
        && Array.isArray(parsed.value.slides)
        && parsed.value.slides.length > 0
        && parsed.value.slides.every(s => s && typeof s === "object" && Array.isArray(s.elements));
      if (isRealAirSlideDeck) {
        return { kind: "ppt-json", module: "ppt", label: "AirSlide 演示 JSON", text, parsed: parsed.value, buffer: buf };
      }
      return { kind: "json", module: "word", label: parsed.kind === "jsonl" ? "JSONL 数据流" : "JSON 数据文档", text, parsed: parsed.value, parsedMeta: parsed, buffer: buf };
    } catch (_) {
      if (looksJsonExt) {
        return { kind: "json", module: "word", label: "JSON（待修复语法）", text, buffer: buf };
      }
    }
  }

  // 4. Explicit Structured Config / Markup Formats: YAML / XML / CONF / INI / TOML / ENV / PROPERTIES
  if ([".yml", ".yaml"].includes(ext)) {
    return { kind: "yaml", module: "word", label: "YAML 配置文件", text, buffer: buf };
  }
  if ([".xml", ".plist", ".xhtml", ".xaml", ".csproj", ".pom", ".svg"].includes(ext)) {
    return { kind: "xml", module: "word", label: "XML 结构化文档", text, buffer: buf };
  }
  if ([".conf", ".cfg", ".ini", ".toml", ".env", ".properties", ".cnf"].includes(ext) || name === ".env" || name.startsWith(".env.")) {
    return { kind: "conf", module: "word", label: "CONF / 配置文档", text, buffer: buf };
  }

  // 5. Explicit Spreadsheet / Slide Formats
  if (ext === ".csv" || ext === ".tsv") {
    return { kind: ext.slice(1), module: "excel", label: ext === ".tsv" ? "TSV 制表符表格" : "CSV 表格", text, buffer: buf };
  }
  if (ext === ".xlsx" || ext === ".ods") return { kind: ext.slice(1), module: "excel", label: "电子表格", buffer: buf };
  if (ext === ".pptx" || ext === ".odp") return { kind: ext.slice(1), module: "ppt", label: "演示文稿", buffer: buf };
  if (name.endsWith(".slides.md")) return { kind: "slides-md", module: "ppt", label: "Markdown 演示文稿", text, buffer: buf };

  // 6. Explicit HTML or sniffed HTML document
  if (ext === ".html" || ext === ".htm" || /^<!doctype\s+html|^<html[\s>]/i.test(head)) {
    return { kind: "html", module: "word", label: "HTML 网页文档", text, buffer: buf };
  }

  // 7. Sniffed XML (header + tail check, zero full-file backtracking!)
  const xmlOpenM = head.match(/^<([A-Za-z_][\w:.-]*)(?:\s[^>]*)?>/);
  if (/^<\?xml\b/i.test(head) || (xmlOpenM && !/^(?:html|div|p|span|h[1-6])$/i.test(xmlOpenM[1]) && tail.endsWith(`</${xmlOpenM[1]}>`))) {
    return { kind: "xml", module: "word", label: "自适应识别为 XML", text, buffer: buf };
  }

  // 8. Explicit Markdown
  if (ext === ".md" || ext === ".markdown") {
    return { kind: "md", module: "word", label: "Markdown 文档", text, buffer: buf };
  }

  // 8b. Sniffed SQL in .txt / extensionless files
  const headNoSqlComments = head.replace(/^(?:\s*(?:--[^\n]*|\/\*[\s\S]*?\*\/)\s*)+/, "");
  if (
    /^\s*(?:SELECT\b[\s\S]{1,400}\bFROM\b|CREATE\s+(?:OR\s+REPLACE\s+)?(?:TABLE|VIEW|INDEX|DATABASE|SCHEMA)\b|INSERT\s+INTO\b|UPDATE\s+[`"\w.\u4e00-\u9fa5-]+\s+SET\b|DELETE\s+FROM\b|ALTER\s+TABLE\b|WITH\s+[`"\w-]+\s+AS\s*\()/i.test(headNoSqlComments)
  ) {
    return { kind: "sql", module: "word", label: "自适应识别为 SQL", text, buffer: buf };
  }

  // 9. Sniffed CSV / TSV in .txt / extensionless files (only split 8KB head!)
  const sampleLines = head.split(/\r?\n/).filter(l => l.trim()).slice(0, 12);
  if (sampleLines.length >= 3) {
    const commaCounts = sampleLines.slice(0, 8).map(l => (l.match(/,/g) || []).length);
    if (commaCounts[0] >= 2 && commaCounts.every(c => c === commaCounts[0])) {
      return { kind: "csv", module: "excel", label: "自适应识别为 CSV 表格", text, buffer: buf };
    }
    const tabCounts = sampleLines.slice(0, 8).map(l => (l.match(/\t/g) || []).length);
    if (tabCounts[0] >= 2 && tabCounts.every(c => c === tabCounts[0])) {
      return { kind: "tsv", module: "excel", label: "自适应识别为 TSV 表格", text, buffer: buf };
    }
  }

  // 10. Sniffed CONF (Nginx brace blocks, INI/TOML sections, or .env KEY=VALUE pairs)
  const nonCommentLines = sampleLines.filter(l => !/^\s*[#;]/.test(l));
  const looksNginxConf = nonCommentLines.some(l => /^\s*[A-Za-z_][\w./:-]*(?:\s+[^{;\n]+)?\s*\{/.test(l)) && nonCommentLines.some(l => /;\s*$/.test(l));
  const looksIniConf = nonCommentLines.some(l => /^\[[^\]]+\]$/.test(l.trim())) && nonCommentLines.some(l => /^[A-Za-z_][\w.-]*\s*=/.test(l.trim()));
  const kvEqCount = nonCommentLines.filter(l => /^(?:export\s+)?[A-Za-z_][\w.-]*\s*=\s*.+/.test(l.trim())).length;
  if (looksNginxConf || looksIniConf || (nonCommentLines.length >= 2 && kvEqCount >= 2 && kvEqCount >= nonCommentLines.length * 0.6)) {
    return { kind: "conf", module: "word", label: "自适应识别为 CONF 配置", text, buffer: buf };
  }

  // 11. Sniffed YAML (key: value pairs with nested hierarchy; allow YAML '# comment' lines without confusing them for Markdown H1!)
  const hasStrongMdSignals = /^#{2,4}\s+.+/m.test(head) || /^```/m.test(head) || /^\|.+\|$/m.test(head);
  if (!hasStrongMdSignals && nonCommentLines.length >= 2) {
    const yamlKvCount = nonCommentLines.filter(l => /^\s*(?:-\s+)?[A-Za-z0-9_.-]+:\s*(?:.+)?$/.test(l)).length;
    if (yamlKvCount >= 2 && yamlKvCount >= nonCommentLines.length * 0.6) {
      return { kind: "yaml", module: "word", label: "自适应识别为 YAML 配置", text, buffer: buf };
    }
  }

  // 12. Sniffed Markdown
  if (hasStrongMdSignals || /^#\s+.+/m.test(head)) {
    return { kind: "md", module: "word", label: "自适应识别为 Markdown", text, buffer: buf };
  }

  return { kind: "txt", module: "word", label: "纯文本 / 代码文档", text, buffer: buf };
}


