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
  let noComments = "";
  let inStr = false;
  let escaped = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    const nxt = src[i + 1];
    if (inStr) {
      noComments += ch;
      if (escaped) escaped = false;
      else if (ch === "\\") escaped = true;
      else if (ch === '"') inStr = false;
      continue;
    }
    if (ch === '"') {
      inStr = true;
      noComments += ch;
      continue;
    }
    if (ch === "/" && nxt === "/") {
      while (i < src.length && src[i] !== "\n") i++;
      if (i < src.length) noComments += "\n";
      continue;
    }
    if (ch === "/" && nxt === "*") {
      i += 2;
      while (i < src.length && !(src[i] === "*" && src[i + 1] === "/")) i++;
      i++;
      continue;
    }
    noComments += ch;
  }

  // String-aware trailing comma removal (NEVER mutates ",}" or ",]" inside string literals!)
  let out = "";
  inStr = false;
  escaped = false;
  for (let i = 0; i < noComments.length; i++) {
    const ch = noComments[i];
    if (inStr) {
      out += ch;
      if (escaped) escaped = false;
      else if (ch === "\\") escaped = true;
      else if (ch === '"') inStr = false;
      continue;
    }
    if (ch === '"') {
      inStr = true;
      out += ch;
      continue;
    }
    if (ch === ",") {
      let j = i + 1;
      while (j < noComments.length && /\s/.test(noComments[j])) j++;
      if (noComments[j] === "}" || noComments[j] === "]") {
        continue; // Skip trailing comma outside string
      }
    }
    out += ch;
  }
  return out;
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

// Zero-backtracking O(N) linear JSON syntax highlighter (safe on huge files, arbitrary escapes & unclosed strings)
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
      const m = s.slice(i).match(/^-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/);
      if (m) {
        out.push(`<span class="json-num">${m[0]}</span>`);
        i += m[0].length;
        continue;
      }
    }
    if (s.startsWith("true", i) && !/[A-Za-z0-9_$]/.test(s[i + 4] || "")) {
      out.push(`<span class="json-bool">true</span>`);
      i += 4;
      continue;
    }
    if (s.startsWith("false", i) && !/[A-Za-z0-9_$]/.test(s[i + 5] || "")) {
      out.push(`<span class="json-bool">false</span>`);
      i += 5;
      continue;
    }
    if (s.startsWith("null", i) && !/[A-Za-z0-9_$]/.test(s[i + 4] || "")) {
      out.push(`<span class="json-null">null</span>`);
      i += 4;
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
  return `<span class="json-str">&quot;${escapeXml(String(val))}&quot;</span>`;
}

export function renderStructuredTreeHtml(value, rootLabel = "root", maxDepth = 14) {
  const renderNode = (val, keyLabel, depth, isRoot = false) => {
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
      const openAttr = depth < 4 ? " open" : "";
      const items = val.slice(0, 400).map((item, idx) => renderNode(item, `[${idx}]`, depth + 1)).join("");
      const more = val.length > 400 ? `<div class="st-leaf"><span class="json-null">… 其余 ${val.length - 400} 项已折叠</span></div>` : "";
      return `<details class="st-node${isRoot ? " st-root" : ""}"${openAttr}>
        <summary class="st-summary">${keyHtml}<span class="st-badge st-arr">Array [${val.length}]</span></summary>
        <div class="st-children">${items}${more}</div>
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
      const openAttr = depth < 4 ? " open" : "";
      const children = entries.slice(0, 400).map(([k, v]) => renderNode(v, k, depth + 1)).join("");
      const more = entries.length > 400 ? `<div class="st-leaf"><span class="json-null">… 其余 ${entries.length - 400} 项已折叠</span></div>` : "";
      return `<details class="st-node${isRoot ? " st-root" : ""}"${openAttr}>
        <summary class="st-summary">${keyHtml}<span class="st-badge st-obj">Object {${entries.length}}</span></summary>
        <div class="st-children">${children}${more}</div>
      </details>`;
    }
    return `<div class="st-leaf">${keyHtml}${formatPrimitiveSpan(val)}</div>`;
  };
  return `<div class="structured-tree">${renderNode(value, rootLabel, 0, true)}</div>`;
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

export function renderXmlTreeHtml(ast) {
  const renderEl = (node, depth, isRoot = false) => {
    if (node.type === "comment") {
      return `<div class="st-leaf"><span class="code-comment">&lt;!-- ${escapeXml(node.text)} --&gt;</span></div>`;
    }
    if (node.type === "cdata") {
      return `<div class="st-leaf"><span class="st-badge">CDATA</span> <span class="json-str">${escapeXml(node.text)}</span></div>`;
    }
    if (node.type === "text") {
      return `<div class="st-leaf"><span class="json-str">${escapeXml(node.text)}</span></div>`;
    }
    const attrsHtml = (node.attrs || []).map(a =>
      ` <span class="xml-attr-pill"><span class="json-num">${escapeXml(a.name)}</span>=<span class="json-str">&quot;${escapeXml(a.value)}&quot;</span></span>`
    ).join("");
    const tagBadge = `<span class="json-punct">&lt;</span><span class="json-key">${escapeXml(node.tag)}</span>${attrsHtml}<span class="json-punct">&gt;</span>`;
    if (!node.children || node.children.length === 0) {
      return `<div class="st-leaf">${tagBadge} <span class="st-badge">空标签</span></div>`;
    }
    if (node.children.length === 1 && node.children[0].type === "text") {
      return `<div class="st-leaf">${tagBadge} <span class="json-str">${escapeXml(node.children[0].text)}</span></div>`;
    }
    const openAttr = depth < 3 ? " open" : "";
    const kids = node.children.slice(0, 300).map(c => renderEl(c, depth + 1)).join("");
    return `<details class="st-node${isRoot ? " st-root" : ""}"${openAttr}>
      <summary class="st-summary">${tagBadge} <span class="st-badge st-obj">${node.children.length} 子节点</span></summary>
      <div class="st-children">${kids}</div>
    </details>`;
  };
  return `<div class="structured-tree">${ast.children.map((c, i) => renderEl(c, 0, i === 0)).join("")}</div>`;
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

/* --- Unified Non-Destructive Structured Analyzer (JSON / YAML / XML / CONF) --- */
export function analyzeStructuredText(rawText, kind = "json", { indent = 2, sortKeys = false, minify = false } = {}) {
  const k = ["json", "yaml", "xml", "conf"].includes(kind) ? kind : "json";
  try {
    if (k === "json") {
      const { formatted, value, repaired, kind: subKind } = formatJsonText(rawText, { indent, sortKeys, minify });
      const stats = extractJsonStatsAndOutline(value);
      return {
        ok: true, kind: "json", subKind, repaired, value,
        prettyText: formatted,
        highlightedHtml: highlightJsonToHtml(formatted),
        treeHtml: renderStructuredTreeHtml(value, Array.isArray(value) ? "JSON Array" : "JSON Root"),
        stats
      };
    }
    if (k === "yaml") {
      const { formatted, value } = formatYamlText(rawText, { indent, sortKeys });
      const stats = extractJsonStatsAndOutline(value);
      return {
        ok: true, kind: "yaml", subKind: "yaml", repaired: false, value,
        prettyText: formatted,
        highlightedHtml: highlightYamlToHtml(rawText),
        formattedHighlightedHtml: highlightYamlToHtml(formatted),
        treeHtml: renderStructuredTreeHtml(value, "YAML Document"),
        stats
      };
    }
    if (k === "xml") {
      const { formatted, ast } = formatXmlText(rawText, { indent, minify });
      const stats = extractXmlStatsAndOutline(ast);
      const value = xmlTreeToPlainObject(ast);
      return {
        ok: true, kind: "xml", subKind: "xml", repaired: false, value, xmlAst: ast,
        prettyText: formatted,
        highlightedHtml: highlightXmlToHtml(formatted),
        treeHtml: renderXmlTreeHtml(ast),
        stats
      };
    }
    const { formatted, value, dialect } = formatConfText(rawText, { indent, sortKeys });
    const stats = extractJsonStatsAndOutline(value);
    return {
      ok: true, kind: "conf", subKind: dialect, repaired: false, value,
      prettyText: formatted,
      highlightedHtml: highlightConfToHtml(rawText),
      formattedHighlightedHtml: highlightConfToHtml(formatted),
      treeHtml: renderStructuredTreeHtml(value, dialect === "nginx-conf" ? "CONF Blocks" : "CONF Sections"),
      stats
    };
  } catch (error) {
    return { ok: false, kind: k, error };
  }
}

/* ---------- 6. Adaptive Multi-Format File Type Detector (Magic Bytes + Content Sniffing) ---------- */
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
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    try { return new TextDecoder("utf-16le", { fatal: false }).decode(bytes.subarray(2)); } catch (_) {}
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    try { return new TextDecoder("utf-16be", { fatal: false }).decode(bytes.subarray(2)); } catch (_) {}
  }
  return new TextDecoder("utf-8", { fatal: false }).decode(bytes);
}

export async function detectAdaptiveFileType(file) {
  const name = (file?.name || "").toLowerCase();
  const ext = name.includes(".") ? name.slice(name.lastIndexOf(".")) : "";
  const buf = await readFileBufferSafe(file);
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

  const text = decodeTextBytesSmart(bytes);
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
      const isRealAirSlideDeck = parsed.value
        && !Array.isArray(parsed.value)
        && Array.isArray(parsed.value.slides)
        && parsed.value.slides.length > 0
        && parsed.value.slides.every(s => s && typeof s === "object" && Array.isArray(s.elements));
      if (isRealAirSlideDeck) {
        return { kind: "ppt-json", module: "ppt", label: "AirSlide 演示 JSON", text, parsed: parsed.value, buffer: buf };
      }
      return { kind: "json", module: "word", label: parsed.kind === "jsonl" ? "JSONL 数据流" : "JSON 数据文档", text, parsed: parsed.value, buffer: buf };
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
  if (ext === ".html" || ext === ".htm" || /^<!doctype\s+html|^<html[\s>]/i.test(trimmed)) {
    return { kind: "html", module: "word", label: "HTML 网页文档", text, buffer: buf };
  }

  // 7. Sniffed XML (even inside .txt or extensionless files!)
  if (/^<\?xml\b/i.test(trimmed) || (/^<([A-Za-z_][\w:.-]*)(?:\s[^>]*)?>[\s\S]*<\/\1>\s*$/.test(trimmed) && !/^<(?:html|div|p|span|h[1-6])\b/i.test(trimmed))) {
    return { kind: "xml", module: "word", label: "自适应识别为 XML", text, buffer: buf };
  }

  // 8. Explicit Markdown
  if (ext === ".md" || ext === ".markdown") {
    return { kind: "md", module: "word", label: "Markdown 文档", text, buffer: buf };
  }

  // 9. Sniffed CSV / TSV in .txt / extensionless files
  const sampleLines = trimmed.split(/\r?\n/).filter(l => l.trim()).slice(0, 12);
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
  const hasStrongMdSignals = /^#{2,4}\s+.+/m.test(trimmed) || /^```/m.test(trimmed) || /^\|.+\|$/m.test(trimmed);
  if (!hasStrongMdSignals && nonCommentLines.length >= 2) {
    const yamlKvCount = nonCommentLines.filter(l => /^\s*(?:-\s+)?[A-Za-z0-9_.-]+:\s*(?:.+)?$/.test(l)).length;
    if (yamlKvCount >= 2 && yamlKvCount >= nonCommentLines.length * 0.6) {
      return { kind: "yaml", module: "word", label: "自适应识别为 YAML 配置", text, buffer: buf };
    }
  }

  // 12. Sniffed Markdown
  if (hasStrongMdSignals || /^#\s+.+/m.test(trimmed)) {
    return { kind: "md", module: "word", label: "自适应识别为 Markdown", text, buffer: buf };
  }

  return { kind: "txt", module: "word", label: "纯文本 / 代码文档", text, buffer: buf };
}


