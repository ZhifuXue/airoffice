/* ==========================================================================
   Atelier Office — Universal Multi-Format & GFM Markdown Engine (formats.js)
   Supports: .md / .markdown (GFM bidirectional), .rtf, .odt, .ods, .odp,
             .tsv, .json, .html, .txt, and Markdown Slide Decks (---)
   ========================================================================== */

import { readZip, escapeXml, unescapeXml } from "./codecs.js";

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

  for (let i = 1; i < lines.length; i++) {
    const ln = lines[i];
    if (/^(?:subgraph|end|style|classDef|class|click|linkStyle)\b/i.test(ln)) continue;
    // Match edges like A[foo] -->|label| B{bar}, A -.-> B, A -- label --> B
    const edgeRe = /^(.+?)\s*(-->|-\.->|==>|--)\s*(?:\|([^|]*)\|\s*|([^-=>\s][^->]*?)\s*-->\s*)?(.+)$/;
    const m = ln.match(edgeRe);
    if (m) {
      const fromId = registerNode(m[1]);
      const toId = registerNode(m[5]);
      const edgeLabel = (m[3] || m[4] || "").trim();
      if (fromId && toId) {
        edges.push({ from: fromId, to: toId, label: edgeLabel, dashed: m[2] === "-.->" });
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
  const lines = String(md ?? "").replace(/\r\n/g, "\n").split("\n");
  const out = [];
  let inCode = false;
  let codeLang = "";
  let codeBuf = [];
  let listType = null; // 'ul' | 'ol'
  let tableBuf = [];

  const closeList = () => {
    if (listType) {
      out.push(`</${listType}>`);
      listType = null;
    }
  };

  const flushTable = () => {
    if (tableBuf.length === 0) return;
    const rows = tableBuf.map(r =>
      r.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map(c => c.trim())
    );
    const hasSep = rows.length >= 2 && rows[1].every(c => /^:?-{2,}:?$/.test(c));
    let html = `<table>`;
    if (hasSep) {
      html += `<thead><tr>${rows[0].map(c => `<th>${formatInlineMd(c)}</th>`).join("")}</tr></thead><tbody>`;
      for (let i = 2; i < rows.length; i++) {
        html += `<tr>${rows[i].map(c => `<td>${formatInlineMd(c)}</td>`).join("")}</tr>`;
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
    const langBadge = lang ? `<div style="font-size:11px;color:var(--ink-tertiary);margin-bottom:4px;font-family:var(--font-mono);">${escapeXml(lang)}</div>` : "";
    out.push(`<pre style="background:hsla(24,12%,50%,0.08);padding:12px 14px;border-radius:8px;overflow-x:auto;font-family:var(--font-mono);font-size:13px;line-height:1.55;margin:14px 0;">${langBadge}<code>${escapeXml(rawCode)}</code></pre>`);
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    // Fenced code blocks
    if (line.trim().startsWith("```")) {
      closeList();
      flushTable();
      if (!inCode) {
        inCode = true;
        codeLang = line.trim().slice(3).trim();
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

    // GFM Pipe Table detection
    if (/^\|.+\|$/.test(line.trim())) {
      closeList();
      tableBuf.push(line);
      continue;
    } else if (tableBuf.length > 0) {
      flushTable();
    }

    // Blank line
    if (!line.trim()) {
      closeList();
      continue;
    }

    // Horizontal Rule
    if (/^(-{3,}|\*{3,}|_{3,})$/.test(line.trim())) {
      closeList();
      out.push(`<hr style="border:none;border-top:1px solid hsla(24,12%,50%,0.22);margin:20px 0;"/>`);
      continue;
    }

    // Headings
    const hMatch = line.match(/^(#{1,4})\s+(.+)$/);
    if (hMatch) {
      closeList();
      const lvl = Math.min(3, hMatch[1].length);
      out.push(`<h${lvl}>${formatInlineMd(hMatch[2].trim())}</h${lvl}>`);
      continue;
    }

    // Blockquote
    if (line.trim().startsWith(">")) {
      closeList();
      out.push(`<blockquote>${formatInlineMd(line.trim().replace(/^>\s?/, ""))}</blockquote>`);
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
  if (inCode && codeBuf.length) {
    emitCodeBlock(codeLang, codeBuf);
  }
  return out.join("\n") || "<p></p>";
}

export function formatInlineMd(text) {
  let s = escapeXml(text);
  // Inline code
  s = s.replace(/`([^`]+)`/g, `<code style="background:hsla(24,12%,50%,0.1);padding:1px 5px;border-radius:4px;font-family:var(--font-mono);font-size:0.9em;">$1</code>`);
  // Markdown Images ![alt](url)
  s = s.replace(/!\[([^\]]*)\]\(([^)\s]+)\)/g, (_, alt, src) => {
    if (/^(?:data:image\/|https?:\/\/)/i.test(src)) {
      return `<img src="${src}" alt="${alt}" style="max-width:100%;height:auto;border-radius:6px;vertical-align:middle;"/>`;
    }
    return `<span class="inline-doc-chip" title="${alt || "文档附件"}">📄</span>`;
  });
  // Bold + Italic
  s = s.replace(/\*\*\*([^*]+)\*\*\*/g, "<strong><em>$1</em></strong>");
  s = s.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
  s = s.replace(/__([^_]+)__/g, "<strong>$1</strong>");
  s = s.replace(/\*([^*]+)\*/g, "<em>$1</em>");
  // Strikethrough
  s = s.replace(/~~([^~]+)~~/g, "<del>$1</del>");
  // Links
  s = s.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, `<a href="$2" target="_blank" rel="noopener" style="color:var(--mod-word);text-decoration:underline;">$1</a>`);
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
  if (node.classList?.contains("inline-doc-chip")) return "";
  const inner = Array.from(node.childNodes).map(inlineNodeToMd).join("");
  if (tag === "strong" || tag === "b") return `**${inner.trim()}**`;
  if (tag === "em" || tag === "i") return `*${inner.trim()}*`;
  if (tag === "del" || tag === "s" || tag === "strike") return `~~${inner.trim()}~~`;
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
    if (child.classList && child.classList.contains("mermaid-diagram-card")) {
      const rawMermaid = child.getAttribute("data-mermaid-src") || child.querySelector("code")?.textContent || "";
      blocks.push("```mermaid\n" + rawMermaid.trim() + "\n```");
      continue;
    }
    if (tag === "h1") blocks.push(`# ${inlineNodeToMd(child).trim()}`);
    else if (tag === "h2") blocks.push(`## ${inlineNodeToMd(child).trim()}`);
    else if (tag === "h3" || tag === "h4") blocks.push(`### ${inlineNodeToMd(child).trim()}`);
    else if (tag === "blockquote") blocks.push(`> ${inlineNodeToMd(child).trim()}`);
    else if (tag === "hr") blocks.push(`---`);
    else if (tag === "pre") {
      const codeEl = child.querySelector("code");
      const rawCode = codeEl ? codeEl.textContent : child.textContent;
      blocks.push("```\n" + rawCode.trim() + "\n```");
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
    } else if (tag === "table") {
      const trs = Array.from(child.querySelectorAll("tr"));
      if (trs.length > 0) {
        const matrix = trs.map(tr =>
          Array.from(tr.querySelectorAll("th,td")).map(cell => inlineNodeToMd(cell).trim().replace(/\|/g, "\\|"))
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
      blocks.push(`![${cap}](figure)`);
    } else {
      const txt = inlineNodeToMd(child).trim();
      if (txt) blocks.push(txt);
    }
  }
  return blocks.join("\n\n");
}

/* ---------- 3. RTF (.rtf) & OpenDocument (.odt, .ods, .odp) Parsers ---------- */
export function parseRtfToHtml(rtfText) {
  let s = String(rtfText || "");
  s = s.replace(/\{\\(?:fonttbl|colortbl|stylesheet|info)[\s\S]*?\}/g, "");
  s = s.replace(/\\par\b\s*/g, "\n");
  s = s.replace(/\\line\b\s*/g, "\n");
  s = s.replace(/\\'([0-9a-fA-F]{2})/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
  s = s.replace(/\\u(-?\d+)\??/g, (_, code) => {
    const n = Number(code);
    return String.fromCharCode(n < 0 ? n + 65536 : n);
  });
  s = s.replace(/\\[a-zA-Z]+-?\d*\s?/g, "");
  s = s.replace(/[{}]/g, "");
  const paras = s.split(/\n+/).map(p => p.trim()).filter(Boolean);
  return paras.map(p => `<p>${escapeXml(p)}</p>`).join("\n") || "<p></p>";
}

export function exportRtfFromText(paragraphs) {
  const lines = paragraphs.map(p => {
    let escaped = "";
    for (const ch of p) {
      const code = ch.charCodeAt(0);
      if (ch === "\\" || ch === "{" || ch === "}") escaped += "\\" + ch;
      else if (code > 127) escaped += `\\u${code}?`;
      else escaped += ch;
    }
    return escaped + "\\par";
  });
  return `{\\rtf1\\ansi\\ansicpg65001\\deff0\n${lines.join("\n")}\n}`;
}

export async function importOdtBuffer(buffer) {
  const zip = await readZip(buffer);
  const xml = zip.getText("content.xml");
  if (!xml) throw new Error("无效的 ODT 文件 (缺少 content.xml)");
  const blocks = [];
  const matches = xml.match(/<text:(?:h|p)\b[^>]*>[\s\S]*?<\/text:(?:h|p)>/g) || [];
  for (const m of matches) {
    const isH = m.startsWith("<text:h");
    const clean = unescapeXml(m.replace(/<[^>]+>/g, "")).trim();
    if (!clean) continue;
    blocks.push(isH ? `<h2>${escapeXml(clean)}</h2>` : `<p>${escapeXml(clean)}</p>`);
  }
  return blocks.join("\n") || "<p></p>";
}

export async function importOdsBuffer(buffer) {
  const zip = await readZip(buffer);
  const xml = zip.getText("content.xml");
  if (!xml) throw new Error("无效的 ODS 文件");
  const cells = {};
  const rowMatches = xml.match(/<table:table-row\b[^>]*>[\s\S]*?<\/table:table-row>/g) || [];
  rowMatches.forEach((rXml, rIdx) => {
    const cMatches = rXml.match(/<table:table-cell\b[^>]*>[\s\S]*?<\/table:table-cell>/g) || [];
    cMatches.forEach((cXml, cIdx) => {
      const txt = unescapeXml(cXml.replace(/<[^>]+>/g, "")).trim();
      if (txt) cells[`${rIdx},${cIdx}`] = { raw: txt };
    });
  });
  return [{ name: "ODS导入表", cells }];
}

export async function importOdpBuffer(buffer) {
  const zip = await readZip(buffer);
  const xml = zip.getText("content.xml");
  if (!xml) throw new Error("无效的 ODP 演示文件");
  const pageMatches = xml.match(/<draw:page\b[^>]*>[\s\S]*?<\/draw:page>/g) || [];
  return pageMatches.map((pXml, idx) => {
    const texts = (pXml.match(/<text:p\b[^>]*>[\s\S]*?<\/text:p>/g) || [])
      .map(t => unescapeXml(t.replace(/<[^>]+>/g, "")).trim())
      .filter(Boolean);
    return {
      id: `odp_${idx}`,
      bg: "#ffffff",
      notes: "",
      elements: texts.map((t, i) => ({
        id: `odp_el_${idx}_${i}`,
        type: i === 0 ? "heading" : "text",
        x: 68,
        y: 64 + i * 74,
        w: 820,
        h: 60,
        text: t,
        fontSize: i === 0 ? 34 : 18,
        color: "#181715"
      }))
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
  let out = "";
  let inStr = false;
  let quote = '"';
  let escaped = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    const nxt = src[i + 1];
    if (inStr) {
      out += ch;
      if (escaped) escaped = false;
      else if (ch === "\\") escaped = true;
      else if (ch === quote) inStr = false;
      continue;
    }
    if (ch === '"') {
      inStr = true;
      quote = ch;
      out += ch;
      continue;
    }
    if (ch === "/" && nxt === "/") {
      while (i < src.length && src[i] !== "\n") i++;
      out += "\n";
      continue;
    }
    if (ch === "/" && nxt === "*") {
      i += 2;
      while (i < src.length && !(src[i] === "*" && src[i + 1] === "/")) i++;
      i++;
      continue;
    }
    out += ch;
  }
  // Remove trailing commas before } or ]
  return out.replace(/,(\s*[}\]])/g, "$1");
}

export function parseTolerantJson(rawText) {
  const trimmed = String(rawText ?? "").replace(/^\uFEFF/, "").trim();
  if (!trimmed) throw new Error("JSON 内容为空");
  try {
    return { value: JSON.parse(trimmed), repaired: false, kind: "json" };
  } catch (strictErr) {
    // Try JSONC (comments + trailing commas)
    const cleaned = stripJsonCommentsAndTrailingCommas(trimmed);
    try {
      return { value: JSON.parse(cleaned), repaired: true, kind: "jsonc" };
    } catch (_) {}

    // Try JSONL / NDJSON (newline-delimited JSON objects)
    const lines = trimmed.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    if (lines.length >= 2) {
      try {
        const items = lines.map(l => JSON.parse(l));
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

export function highlightJsonToHtml(prettyJson) {
  const escaped = escapeXml(String(prettyJson ?? ""));
  const tokenRe = /(&quot;(?:\\.|[^&]|&(?!quot;))*?&quot;)(\s*:)?|\b(true|false)\b|\b(null)\b|(-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)|([{}\[\],:])/g;
  return escaped.replace(tokenRe, (m, strTok, colon, boolTok, nullTok, numTok, punct) => {
    if (strTok) {
      if (colon) return `<span class="json-key">${strTok}</span><span class="json-punct">${colon}</span>`;
      return `<span class="json-str">${strTok}</span>`;
    }
    if (boolTok) return `<span class="json-bool">${boolTok}</span>`;
    if (nullTok) return `<span class="json-null">${nullTok}</span>`;
    if (numTok) return `<span class="json-num">${numTok}</span>`;
    if (punct) return `<span class="json-punct">${punct}</span>`;
    return m;
  });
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

/* ---------- 6. Adaptive Multi-Format File Type Detector (Magic Bytes + Content Sniffing) ---------- */
export async function detectAdaptiveFileType(file) {
  const name = (file?.name || "").toLowerCase();
  const ext = name.includes(".") ? name.slice(name.lastIndexOf(".")) : "";
  const buf = await file.arrayBuffer();
  const bytes = new Uint8Array(buf);

  // 1. Magic-byte binary detection (resilient even if extension is missing or misnamed!)
  if (bytes.length >= 4 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46) {
    return { kind: "pdf", module: "pdf", label: "PDF 文档", buffer: buf };
  }
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) {
    try {
      const zip = await readZip(buf);
      if (zip.has("word/document.xml")) return { kind: "docx", module: "word", label: "Word (.docx)", buffer: buf };
      if (zip.has("xl/workbook.xml")) return { kind: "xlsx", module: "excel", label: "Excel (.xlsx)", buffer: buf };
      if (zip.has("ppt/presentation.xml")) return { kind: "pptx", module: "ppt", label: "PowerPoint (.pptx)", buffer: buf };
      const mime = zip.getText("mimetype").toLowerCase();
      if (mime.includes("spreadsheet")) return { kind: "ods", module: "excel", label: "OpenDocument 表格 (.ods)", buffer: buf };
      if (mime.includes("presentation")) return { kind: "odp", module: "ppt", label: "OpenDocument 演示 (.odp)", buffer: buf };
      if (zip.has("content.xml")) return { kind: "odt", module: "word", label: "OpenDocument 文档 (.odt)", buffer: buf };
    } catch (_) {}
  }

  const text = new TextDecoder("utf-8", { fatal: false }).decode(bytes);
  const trimmed = text.replace(/^\uFEFF/, "").trim();

  // 2. RTF header
  if (ext === ".rtf" || trimmed.startsWith("{\\rtf")) {
    return { kind: "rtf", module: "word", label: "RTF 富文本", text, buffer: buf };
  }

  // 3. Explicit or sniffed JSON / JSONC / JSONL / GeoJSON
  const looksJsonExt = [".json", ".jsonc", ".jsonl", ".ndjson", ".geojson"].includes(ext);
  const noLeadComments = trimmed.replace(/^(?:\s*(?:\/\/[^\n]*|\/\*[\s\S]*?\*\/)\s*)+/, "");
  const looksJsonBody = (noLeadComments.startsWith("{") && noLeadComments.endsWith("}")) || (noLeadComments.startsWith("[") && noLeadComments.endsWith("]"));
  if (looksJsonExt || looksJsonBody) {
    try {
      const parsed = parseTolerantJson(trimmed);
      if (parsed.value && !Array.isArray(parsed.value) && Array.isArray(parsed.value.slides)) {
        return { kind: "ppt-json", module: "ppt", label: "AirSlide 演示 JSON", text, parsed: parsed.value, buffer: buf };
      }
      return { kind: "json", module: "word", label: parsed.kind === "jsonl" ? "JSONL 数据流" : "JSON 数据文档", text, parsed: parsed.value, buffer: buf };
    } catch (_) {
      if (looksJsonExt) {
        return { kind: "json", module: "word", label: "JSON（待修复语法）", text, buffer: buf };
      }
    }
  }

  // 4. Explicit or sniffed Spreadsheet CSV / TSV
  if (ext === ".csv" || ext === ".tsv") {
    return { kind: ext.slice(1), module: "excel", label: ext === ".tsv" ? "TSV 制表符表格" : "CSV 表格", text, buffer: buf };
  }
  if (ext === ".xlsx" || ext === ".ods") return { kind: ext.slice(1), module: "excel", label: "电子表格", buffer: buf };
  if (ext === ".pptx" || ext === ".odp") return { kind: ext.slice(1), module: "ppt", label: "演示文稿", buffer: buf };
  if (name.endsWith(".slides.md")) return { kind: "slides-md", module: "ppt", label: "Markdown 演示文稿", text, buffer: buf };

  // 5. Explicit HTML or sniffed HTML document
  if (ext === ".html" || ext === ".htm" || /^<!doctype\s+html|^<html[\s>]/i.test(trimmed)) {
    return { kind: "html", module: "word", label: "HTML 网页文档", text, buffer: buf };
  }

  // 6. Explicit Markdown or sniffed Markdown / CSV in .txt / extensionless files
  if (ext === ".md" || ext === ".markdown") {
    return { kind: "md", module: "word", label: "Markdown 文档", text, buffer: buf };
  }

  const sampleLines = trimmed.split(/\r?\n/).filter(l => l.trim()).slice(0, 8);
  if (sampleLines.length >= 3) {
    const commaCounts = sampleLines.map(l => (l.match(/,/g) || []).length);
    if (commaCounts[0] >= 2 && commaCounts.every(c => c === commaCounts[0])) {
      return { kind: "csv", module: "excel", label: "自适应识别为 CSV 表格", text, buffer: buf };
    }
    const tabCounts = sampleLines.map(l => (l.match(/\t/g) || []).length);
    if (tabCounts[0] >= 2 && tabCounts.every(c => c === tabCounts[0])) {
      return { kind: "tsv", module: "excel", label: "自适应识别为 TSV 表格", text, buffer: buf };
    }
  }

  if (/^#{1,4}\s+.+/m.test(trimmed) || /^```/m.test(trimmed) || /^\|.+\|$/m.test(trimmed)) {
    return { kind: "md", module: "word", label: "自适应识别为 Markdown", text, buffer: buf };
  }

  return { kind: "txt", module: "word", label: "纯文本 / 代码文档", text, buffer: buf };
}

