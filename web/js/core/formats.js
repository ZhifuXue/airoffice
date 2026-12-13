/* ==========================================================================
   Atelier Office — Universal Multi-Format & GFM Markdown Engine (formats.js)
   Supports: .md / .markdown (GFM bidirectional), .rtf, .odt, .ods, .odp,
             .tsv, .json, .html, .txt, and Markdown Slide Decks (---)
   ========================================================================== */

import { readZip, escapeXml, unescapeXml } from "./codecs.js";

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
    // Check if row 1 is GFM alignment separator |---|---|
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
        const langBadge = codeLang ? `<div style="font-size:11px;color:var(--ink-tertiary);margin-bottom:4px;font-family:var(--font-mono);">${escapeXml(codeLang)}</div>` : "";
        out.push(`<pre style="background:hsla(24,12%,50%,0.08);padding:12px 14px;border-radius:8px;overflow-x:auto;font-family:var(--font-mono);font-size:13px;line-height:1.55;margin:14px 0;">${langBadge}<code>${escapeXml(codeBuf.join("\n"))}</code></pre>`);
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
    out.push(`<pre><code>${escapeXml(codeBuf.join("\n"))}</code></pre>`);
  }
  return out.join("\n") || "<p></p>";
}

export function formatInlineMd(text) {
  let s = escapeXml(text);
  // Inline code
  s = s.replace(/`([^`]+)`/g, `<code style="background:hsla(24,12%,50%,0.1);padding:1px 5px;border-radius:4px;font-family:var(--font-mono);font-size:0.9em;">$1</code>`);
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
  const arr = typeof jsonData === "string" ? JSON.parse(jsonData) : jsonData;
  if (!Array.isArray(arr) || arr.length === 0) throw new Error("JSON 需为非空数组");
  const cells = {};
  if (typeof arr[0] === "object" && arr[0] !== null && !Array.isArray(arr[0])) {
    const headers = Array.from(new Set(arr.flatMap(obj => Object.keys(obj))));
    headers.forEach((h, c) => { cells[`0,${c}`] = { raw: h, bold: true }; });
    arr.forEach((rowObj, rIdx) => {
      headers.forEach((h, c) => {
        const val = rowObj[h];
        if (val !== undefined && val !== null) {
          cells[`${rIdx + 1},${c}`] = { raw: String(val) };
        }
      });
    });
  } else if (Array.isArray(arr[0])) {
    arr.forEach((rowArr, r) => {
      rowArr.forEach((val, c) => {
        if (val !== undefined && val !== null) cells[`${r},${c}`] = { raw: String(val) };
      });
    });
  }
  return cells;
}
