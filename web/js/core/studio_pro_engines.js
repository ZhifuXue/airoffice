/* ==========================================================================
   AirOffice (轻氧办公) v1.12.0 — Complete Best-in-Class Pro Studio Engines
   100% Offline Pure-JS Core Engines powering:
   - AirMD  (Typora / Obsidian / Bear): Offline LaTeX Math, Pipe-Table Formatter,
             Heading Shifter, Auto-TOC, [[WikiLinks]] & #Tags Indexer
   - AirJSON (JSON Crack / DevTools / Insomnia): Visual Node-Graph Layout,
             Array-to-Table Extractor, JSON Schema Validator, Flatten/Unflatten,
             Null Cleaner, Stats Analyzer, Bidirectional YAML/XML/TOML/Query/JWT->JSON
   - AirDoc  (MS Word / Notion / Craft): Redline Document Diff, Mail Merge Engine
   - AirSheet (Excel / Airtable / Google Sheets): Goal Seek Solver, Descriptive
             Statistics, Flash Fill / Batch Column Transform, Inline Sparklines
   - AirPDF  (PDF Expert / Acrobat / Preview): Page Range / Odd-Even / Split Parser,
             Bates Numbering Formatter
   ========================================================================== */

import { enhanceMarkdownHtml } from "./office_power_tools.js";

function escHtml(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

/* ==========================================================================
   1. AirMD Pro Engine (Typora / Obsidian / Bear)
   ========================================================================== */
const LATEX_SYMBOLS = {
  "\\alpha": "α", "\\beta": "β", "\\gamma": "γ", "\\delta": "δ", "\\epsilon": "ε",
  "\\varepsilon": "ε", "\\zeta": "ζ", "\\eta": "η", "\\theta": "θ", "\\iota": "ι",
  "\\kappa": "κ", "\\lambda": "λ", "\\mu": "μ", "\\nu": "ν", "\\xi": "ξ",
  "\\pi": "π", "\\rho": "ρ", "\\sigma": "σ", "\\tau": "τ", "\\upsilon": "υ",
  "\\phi": "φ", "\\varphi": "φ", "\\chi": "χ", "\\psi": "ψ", "\\omega": "ω",
  "\\Gamma": "Γ", "\\Delta": "Δ", "\\Theta": "Θ", "\\Lambda": "Λ", "\\Xi": "Ξ",
  "\\Pi": "Π", "\\Sigma": "Σ", "\\Phi": "Φ", "\\Psi": "Ψ", "\\Omega": "Ω",
  "\\infty": "∞", "\\pm": "±", "\\mp": "∓", "\\times": "×", "\\div": "÷",
  "\\cdot": "·", "\\leq": "≤", "\\le": "≤", "\\geq": "≥", "\\ge": "≥",
  "\\neq": "≠", "\\ne": "≠", "\\approx": "≈", "\\equiv": "≡", "\\sim": "∼",
  "\\to": "→", "\\rightarrow": "→", "\\leftarrow": "←", "\\Rightarrow": "⇒",
  "\\Leftarrow": "⇐", "\\leftrightarrow": "↔", "\\Leftrightarrow": "⇔",
  "\\sum": "∑", "\\prod": "∏", "\\int": "∫", "\\partial": "∂", "\\nabla": "∇",
  "\\forall": "∀", "\\exists": "∃", "\\in": "∈", "\\notin": "∉", "\\subset": "⊂",
  "\\subseteq": "⊆", "\\cup": "∪", "\\cap": "∩", "\\emptyset": "∅", "\\degree": "°",
  "\\ldots": "…", "\\cdots": "⋯", "\\therefore": "∴", "\\because": "∵"
};

export function renderOfflineLatex(tex, displayMode = false) {
  let s = escHtml(String(tex || "").trim());
  // Handle \frac{a}{b} (iteratively for simple nesting)
  for (let pass = 0; pass < 3; pass++) {
    s = s.replace(/\\frac\{([^{}]+)\}\{([^{}]+)\}/g,
      '<span class="math-frac"><span class="math-num">$1</span><span class="math-den">$2</span></span>');
    s = s.replace(/\\sqrt\{([^{}]+)\}/g,
      '<span class="math-sqrt"><span class="math-rad">√</span><span class="math-rad-body">$1</span></span>');
  }
  // Superscripts & subscripts: ^{...} / ^x and _{...} / _x
  s = s.replace(/\^\{([^{}]+)\}/g, "<sup>$1</sup>");
  s = s.replace(/\^([A-Za-z0-9+\-])/g, "<sup>$1</sup>");
  s = s.replace(/_\{([^{}]+)\}/g, "<sub>$1</sub>");
  s = s.replace(/_([A-Za-z0-9+\-])/g, "<sub>$1</sub>");
  // Named LaTeX symbols
  s = s.replace(/\\[A-Za-z]+/g, m => LATEX_SYMBOLS[m] || m);
  // Clean remaining \left \right braces
  s = s.replace(/\\(left|right)\b/g, "");
  return displayMode
    ? `<div class="md-math-block" contenteditable="false"><span class="md-math-expr">${s}</span></div>`
    : `<span class="md-math-inline">${s}</span>`;
}

export function formatMarkdownPipeTables(mdSource) {
  const lines = String(mdSource || "").replace(/\r\n/g, "\n").split("\n");
  const out = [];
  let inFence = false;
  let i = 0;

  const splitRow = (line) => {
    let t = line.trim();
    if (t.startsWith("|")) t = t.slice(1);
    if (t.endsWith("|")) t = t.slice(0, -1);
    return t.split("|").map(c => c.trim());
  };
  const isSepRow = (line) => /^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$/.test(line);
  const displayWidth = (str) => {
    let w = 0;
    for (const ch of String(str || "")) {
      const cp = ch.codePointAt(0) || 0;
      w += (cp >= 0x1100 && (cp <= 0x115f || cp >= 0x2e80)) ? 2 : 1;
    }
    return w;
  };
  const padCell = (str, width, align) => {
    const pad = Math.max(0, width - displayWidth(str));
    if (align === "right") return " ".repeat(pad) + str;
    if (align === "center") {
      const l = Math.floor(pad / 2);
      return " ".repeat(l) + str + " ".repeat(pad - l);
    }
    return str + " ".repeat(pad);
  };

  while (i < lines.length) {
    const line = lines[i];
    if (/^\s*```/.test(line)) {
      inFence = !inFence;
      out.push(line);
      i++;
      continue;
    }
    if (!inFence && line.includes("|") && i + 1 < lines.length && isSepRow(lines[i + 1])) {
      const block = [line, lines[i + 1]];
      let j = i + 2;
      while (j < lines.length && lines[j].trim() && lines[j].includes("|") && !/^\s*```/.test(lines[j])) {
        block.push(lines[j]);
        j++;
      }
      const parsed = block.map(splitRow);
      const colCount = Math.max(...parsed.map(r => r.length));
      const aligns = [];
      for (let c = 0; c < colCount; c++) {
        const seg = (parsed[1][c] || "---").trim();
        if (seg.startsWith(":") && seg.endsWith(":")) aligns.push("center");
        else if (seg.endsWith(":")) aligns.push("right");
        else if (seg.startsWith(":")) aligns.push("left");
        else aligns.push("default");
      }
      const widths = new Array(colCount).fill(3);
      parsed.forEach((row, rIdx) => {
        if (rIdx === 1) return;
        for (let c = 0; c < colCount; c++) {
          widths[c] = Math.max(widths[c], displayWidth(row[c] || ""));
        }
      });
      const formatDataRow = (row) => {
        const cells = [];
        for (let c = 0; c < colCount; c++) {
          cells.push(padCell(row[c] || "", widths[c], aligns[c]));
        }
        return `| ${cells.join(" | ")} |`;
      };
      const sepCells = [];
      for (let c = 0; c < colCount; c++) {
        const w = widths[c];
        if (aligns[c] === "center") sepCells.push(`:${"-".repeat(Math.max(1, w - 2))}:`);
        else if (aligns[c] === "right") sepCells.push(`${"-".repeat(Math.max(2, w - 1))}:`);
        else if (aligns[c] === "left") sepCells.push(`:${"-".repeat(Math.max(2, w - 1))}`);
        else sepCells.push("-".repeat(w));
      }
      out.push(formatDataRow(parsed[0]));
      out.push(`| ${sepCells.join(" | ")} |`);
      for (let r = 2; r < parsed.length; r++) out.push(formatDataRow(parsed[r]));
      i = j;
      continue;
    }
    out.push(line);
    i++;
  }
  return out.join("\n");
}

export function shiftMarkdownHeadings(mdSource, delta = 1) {
  const lines = String(mdSource || "").replace(/\r\n/g, "\n").split("\n");
  let inFence = false;
  return lines.map(line => {
    if (/^\s*```/.test(line)) { inFence = !inFence; return line; }
    if (inFence) return line;
    const m = /^(#{1,6})(\s+.*)$/.exec(line);
    if (!m) return line;
    const nextLvl = Math.max(1, Math.min(6, m[1].length + delta));
    return `${"#".repeat(nextLvl)}${m[2]}`;
  }).join("\n");
}

export function generateMarkdownToc(mdSource) {
  const lines = String(mdSource || "").replace(/\r\n/g, "\n").split("\n");
  let inFence = false;
  const headings = [];
  for (const line of lines) {
    if (/^\s*```/.test(line)) { inFence = !inFence; continue; }
    if (inFence) continue;
    const m = /^(#{1,4})\s+(.+?)\s*#*$/.exec(line);
    if (m) headings.push({ level: m[1].length, text: m[2].trim() });
  }
  if (headings.length === 0) return "";
  const minLvl = Math.min(...headings.map(h => h.level));
  return "## 目录\n\n" + headings.map(h => {
    const indent = "  ".repeat(Math.max(0, h.level - minLvl));
    const slug = h.text.toLowerCase().replace(/[^\w\u4e00-\u9fa5\- ]+/g, "").trim().replace(/\s+/g, "-");
    return `${indent}- [${h.text}](#${slug})`;
  }).join("\n") + "\n";
}

export function extractMarkdownTagsAndLinks(mdSource) {
  const stripped = String(mdSource || "")
    .replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n?/, "")
    .replace(/```[\s\S]*?```/g, "")
    .replace(/`[^`]+`/g, "");
  const tags = new Set();
  const links = new Set();
  for (const m of stripped.matchAll(/(?:^|\s)#([A-Za-z\u4e00-\u9fa5][\w\u4e00-\u9fa5/\-]{0,28})/g)) {
    tags.add(m[1]);
  }
  for (const m of stripped.matchAll(/\[\[([^\[\]|#]+)(?:#([^\[\]|]+))?(?:\|([^\[\]]+))?\]\]/g)) {
    links.add((m[1] || "").trim());
  }
  return { tags: Array.from(tags), wikiLinks: Array.from(links) };
}

export function enhanceMarkdownProHtml(rawHtml, mdSource = "") {
  let html = enhanceMarkdownHtml(rawHtml, mdSource);

  // Protect <pre> and <code> segments from math/wikilink/tag replacements
  const codeSlots = [];
  html = html.replace(/<(pre|code)\b[^>]*>[\s\S]*?<\/\1>/gi, (m) => {
    const idx = codeSlots.length;
    codeSlots.push(m);
    return `@@CODE_SLOT_${idx}@@`;
  });

  // 1. Block LaTeX math: <div class="md-math-raw">...</div> or <p>$$ ... $$</p> (including multi-paragraph split $$...\n...$$)
  html = html.replace(/<div class="md-math-raw">([\s\S]*?)<\/div>/gi, (_, tex) => {
    const unesc = tex.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, "&");
    return renderOfflineLatex(unesc.trim(), true);
  });
  html = html.replace(/(?:<p>\s*)?\$\$([\s\S]+?)\$\$(?:\s*<\/p>)?/g, (_, tex) => {
    const cleanTex = tex
      .replace(/<\/?p[^>]*>/gi, " ")
      .replace(/<br\s*\/?>/gi, " ")
      .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&")
      .trim();
    return renderOfflineLatex(cleanTex, true);
  });

  // 2. Inline LaTeX math: $expr$ (avoid currency like $100 or $50)
  html = html.replace(/(?<![\\$\d])\$([^\s$<][^$<]{0,120}?[^\s$<\\]|[^\s$<\\])\$(?!\d)/g, (full, tex) => {
    if (/^\d+(?:[.,]\d+)?$/.test(tex.trim())) return full;
    const unesc = tex.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
    return renderOfflineLatex(unesc, false);
  });

  // 3. Obsidian [[WikiLinks]] -> interactive jump pills
  html = html.replace(/\[\[([^\[\]|]+?)(?:\|([^\[\]]+?))?\]\]/g, (_, target, alias) => {
    const t = target.trim();
    const label = (alias || t).trim();
    return `<button type="button" class="md-wikilink-pill" data-md-wikilink="${escHtml(t)}" title="跳转到章节：${escHtml(t)}">[[${escHtml(label)}]]</button>`;
  });

  // 4. Academic Footnotes [^id] + [^id]: definition
  const fnDefs = new Map();
  html = html.replace(/<p>\s*\[\^([^\]\s]+)\]:\s*([\s\S]*?)<\/p>/g, (_, id, body) => {
    fnDefs.set(id.trim(), body.trim());
    return "";
  });
  html = html.replace(/\[\^([^\]\s:]+)\](?!:)/g, (_, id) => {
    const cleanId = id.trim();
    return `<sup class="word-fn-ref" data-fn-id="${escHtml(cleanId)}"><a href="#md-fn-${escHtml(cleanId)}">[${escHtml(cleanId)}]</a></sup>`;
  });
  if (fnDefs.size > 0) {
    const items = Array.from(fnDefs.entries())
      .map(([id, body]) => `<li id="md-fn-${escHtml(id)}" data-fn-id="${escHtml(id)}"><strong>[${escHtml(id)}]</strong> ${body}</li>`)
      .join("");
    html += `<section class="word-footnotes"><hr class="word-fn-sep"/><ol class="word-fn-list" style="list-style:none;padding-left:0;">${items}</ol></section>`;
  }

  // 5. Bear / Obsidian inline #Tags (only outside HTML tags/attributes)
  html = html.replace(/(^|[\s>])#([A-Za-z\u4e00-\u9fa5][\w\u4e00-\u9fa5/\-]{1,24})(?=[\s<,.!?;:，。！？]|$)/g,
    (_, lead, tag) => `${lead}<span class="md-tag-pill" data-md-tag="${escHtml(tag)}">#${escHtml(tag)}</span>`);

  // Restore code slots
  html = html.replace(/@@CODE_SLOT_(\d+)@@/g, (_, i) => codeSlots[Number(i)] || "");
  return html;
}

/* ==========================================================================
   2. AirJSON Pro Engine (JSON Crack Graph, Table, Schema Validator & DevTools)
   ========================================================================== */
export function validateJsonAgainstSchema(data, schema, path = "$", errors = []) {
  if (!schema || typeof schema !== "object") return { valid: true, errors: [] };

  const actualType = data === null ? "null" : (Array.isArray(data) ? "array" : typeof data);
  if (schema.type) {
    const allowed = Array.isArray(schema.type) ? schema.type : [schema.type];
    const typeOk = allowed.some(t => t === actualType || (t === "integer" && typeof data === "number" && Number.isInteger(data)));
    if (!typeOk) {
      errors.push({ path, message: `类型不匹配：期望 ${allowed.join("|")}，实际为 ${actualType}` });
      return { valid: false, errors };
    }
  }
  if (Array.isArray(schema.enum)) {
    const matched = schema.enum.some(v => JSON.stringify(v) === JSON.stringify(data));
    if (!matched) {
      errors.push({ path, message: `值不在允许枚举范围 [${schema.enum.map(v => JSON.stringify(v)).join(", ")}] 内` });
    }
  }
  if (typeof data === "number") {
    if (typeof schema.minimum === "number" && data < schema.minimum) {
      errors.push({ path, message: `数值 ${data} 小于最小值 ${schema.minimum}` });
    }
    if (typeof schema.maximum === "number" && data > schema.maximum) {
      errors.push({ path, message: `数值 ${data} 大于最大值 ${schema.maximum}` });
    }
  }
  if (typeof data === "string") {
    if (typeof schema.minLength === "number" && data.length < schema.minLength) {
      errors.push({ path, message: `字符串长度 ${data.length} 小于最小长度 ${schema.minLength}` });
    }
    if (typeof schema.maxLength === "number" && data.length > schema.maxLength) {
      errors.push({ path, message: `字符串长度 ${data.length} 超过最大长度 ${schema.maxLength}` });
    }
    if (typeof schema.pattern === "string") {
      try {
        if (!new RegExp(schema.pattern).test(data)) {
          errors.push({ path, message: `不匹配正则规则 /${schema.pattern}/` });
        }
      } catch (_) {}
    }
  }
  if (Array.isArray(data)) {
    if (typeof schema.minItems === "number" && data.length < schema.minItems) {
      errors.push({ path, message: `数组元素个数 ${data.length} 少于 minItems (${schema.minItems})` });
    }
    if (typeof schema.maxItems === "number" && data.length > schema.maxItems) {
      errors.push({ path, message: `数组元素个数 ${data.length} 超过 maxItems (${schema.maxItems})` });
    }
    if (schema.items && typeof schema.items === "object") {
      data.forEach((item, idx) => validateJsonAgainstSchema(item, schema.items, `${path}[${idx}]`, errors));
    }
  }
  if (actualType === "object") {
    if (Array.isArray(schema.required)) {
      for (const reqKey of schema.required) {
        if (!Object.prototype.hasOwnProperty.call(data, reqKey)) {
          errors.push({ path: `${path}.${reqKey}`, message: `缺少必填字段 "${reqKey}"` });
        }
      }
    }
    if (schema.properties && typeof schema.properties === "object") {
      for (const [k, propSchema] of Object.entries(schema.properties)) {
        if (Object.prototype.hasOwnProperty.call(data, k)) {
          validateJsonAgainstSchema(data[k], propSchema, `${path}.${k}`, errors);
        }
      }
    }
  }
  return { valid: errors.length === 0, errors };
}

export function flattenJsonObject(data, prefix = "", out = {}) {
  if (data === null || data === undefined || typeof data !== "object") {
    out[prefix || "$"] = data;
    return out;
  }
  if (Array.isArray(data)) {
    if (data.length === 0) { out[prefix || "$"] = []; return out; }
    data.forEach((v, i) => flattenJsonObject(v, prefix ? `${prefix}[${i}]` : `[${i}]`, out));
    return out;
  }
  const entries = Object.entries(data);
  if (entries.length === 0) { out[prefix || "$"] = {}; return out; }
  for (const [k, v] of entries) {
    const nextKey = prefix ? `${prefix}.${k}` : k;
    flattenJsonObject(v, nextKey, out);
  }
  return out;
}

export function unflattenJsonObject(flat) {
  if (!flat || typeof flat !== "object" || Array.isArray(flat)) return flat;
  const root = {};
  for (const [rawKey, val] of Object.entries(flat)) {
    const segs = [];
    for (const m of String(rawKey).matchAll(/([^.\[\]]+)|\[(\d+)\]/g)) {
      if (m[1] !== undefined) segs.push({ type: "key", key: m[1] });
      else if (m[2] !== undefined) segs.push({ type: "idx", idx: Number(m[2]) });
    }
    if (segs.length === 0) continue;
    let cur = root;
    for (let i = 0; i < segs.length; i++) {
      const seg = segs[i];
      const next = segs[i + 1];
      const k = seg.type === "idx" ? seg.idx : seg.key;
      if (!next) {
        cur[k] = val;
      } else {
        if (cur[k] === undefined || cur[k] === null || typeof cur[k] !== "object") {
          cur[k] = next.type === "idx" ? [] : {};
        }
        cur = cur[k];
      }
    }
  }
  return root;
}

export function cleanJsonNullsAndEmpty(data) {
  if (Array.isArray(data)) {
    return data
      .map(cleanJsonNullsAndEmpty)
      .filter(v => v !== undefined && v !== null && v !== "" && !(typeof v === "object" && Object.keys(v).length === 0));
  }
  if (data && typeof data === "object") {
    const out = {};
    for (const [k, v] of Object.entries(data)) {
      const cleaned = cleanJsonNullsAndEmpty(v);
      if (cleaned === undefined || cleaned === null || cleaned === "") continue;
      if (typeof cleaned === "object" && Object.keys(cleaned).length === 0) continue;
      out[k] = cleaned;
    }
    return out;
  }
  return data;
}

export function computeJsonStats(data) {
  let maxDepth = 0, totalKeys = 0, objects = 0, arrays = 0, primitives = 0, nulls = 0;
  const walk = (v, depth) => {
    if (depth > maxDepth) maxDepth = depth;
    if (v === null) { nulls++; primitives++; return; }
    if (typeof v !== "object") { primitives++; return; }
    if (Array.isArray(v)) {
      arrays++;
      for (const it of v) walk(it, depth + 1);
      return;
    }
    objects++;
    for (const val of Object.values(v)) {
      totalKeys++;
      walk(val, depth + 1);
    }
  };
  walk(data, 0);
  const str = JSON.stringify(data) || "";
  return {
    maxDepth,
    totalKeys,
    objects,
    arrays,
    primitives,
    nulls,
    byteSize: new TextEncoder().encode(str).length
  };
}

function parseScalarLiteral(raw) {
  const s = String(raw || "").trim();
  if (s === "" || s === "null" || s === "~") return null;
  if (s === "true") return true;
  if (s === "false") return false;
  if (/^[+-]?\d+$/.test(s)) return Number(s);
  if (/^[+-]?\d+\.\d+$/.test(s)) return Number(s);
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
    try { return JSON.parse(s.startsWith("'") ? `"${s.slice(1, -1).replace(/"/g, '\\"')}"` : s); } catch (_) { return s.slice(1, -1); }
  }
  if (s.startsWith("[") && s.endsWith("]")) {
    const inner = s.slice(1, -1).trim();
    return inner ? inner.split(",").map(x => parseScalarLiteral(x)) : [];
  }
  return s;
}

export function parseYamlToJson(yamlText) {
  const rawLines = String(yamlText || "").replace(/\r\n/g, "\n").split("\n")
    .filter(l => l.trim() && !l.trim().startsWith("#") && l.trim() !== "---");
  const parseBlock = (startIdx, minIndent) => {
    if (startIdx >= rawLines.length) return [null, startIdx];
    const firstTrim = rawLines[startIdx].trim();
    const isArray = firstTrim.startsWith("- ") || firstTrim === "-";
    const result = isArray ? [] : {};
    let i = startIdx;
    while (i < rawLines.length) {
      const line = rawLines[i];
      const indent = line.length - line.trimStart().length;
      if (indent < minIndent) break;
      const trim = line.trim();
      if (isArray) {
        if (!trim.startsWith("-")) break;
        const rest = trim.slice(1).trim();
        if (!rest) {
          const [child, nextI] = parseBlock(i + 1, indent + 1);
          result.push(child);
          i = nextI;
        } else if (/^[^:\s][^:]*:\s*/.test(rest)) {
          const colon = rest.indexOf(":");
          const k = rest.slice(0, colon).trim().replace(/^['"]|['"]$/g, "");
          const vRaw = rest.slice(colon + 1).trim();
          const obj = {};
          obj[k] = vRaw ? parseScalarLiteral(vRaw) : null;
          i++;
          while (i < rawLines.length) {
            const subIndent = rawLines[i].length - rawLines[i].trimStart().length;
            if (subIndent <= indent) break;
            const st = rawLines[i].trim();
            const sc = st.indexOf(":");
            if (sc !== -1) {
              const sk = st.slice(0, sc).trim().replace(/^['"]|['"]$/g, "");
              const sv = st.slice(sc + 1).trim();
              if (sv) { obj[sk] = parseScalarLiteral(sv); i++; }
              else { const [ch, ni] = parseBlock(i + 1, subIndent + 1); obj[sk] = ch; i = ni; }
            } else i++;
          }
          result.push(obj);
        } else {
          result.push(parseScalarLiteral(rest));
          i++;
        }
      } else {
        const colon = trim.indexOf(":");
        if (colon === -1) { i++; continue; }
        const k = trim.slice(0, colon).trim().replace(/^['"]|['"]$/g, "");
        const vRaw = trim.slice(colon + 1).trim();
        if (vRaw) {
          result[k] = parseScalarLiteral(vRaw);
          i++;
        } else {
          const [child, nextI] = parseBlock(i + 1, indent + 1);
          result[k] = child;
          i = nextI;
        }
      }
    }
    return [result, i];
  };
  return parseBlock(0, 0)[0] ?? {};
}

export function parseTomlToJson(tomlText) {
  const root = {};
  let current = root;
  for (const rawLine of String(tomlText || "").replace(/\r\n/g, "\n").split("\n")) {
    const line = rawLine.replace(/#.*$/, "").trim();
    if (!line) continue;
    const secM = /^\[([^\[\]]+)\]$/.exec(line);
    if (secM) {
      const path = secM[1].trim().split(".");
      current = root;
      for (const seg of path) {
        if (!current[seg] || typeof current[seg] !== "object") current[seg] = {};
        current = current[seg];
      }
      continue;
    }
    const eq = line.indexOf("=");
    if (eq !== -1) {
      const k = line.slice(0, eq).trim().replace(/^['"]|['"]$/g, "");
      const v = line.slice(eq + 1).trim();
      current[k] = parseScalarLiteral(v);
    }
  }
  return root;
}

export function parseXmlToJson(xmlText) {
  const clean = String(xmlText || "").replace(/<\?xml[\s\S]*?\?>/gi, "").replace(/<!--[\s\S]*?-->/g, "").trim();
  const stack = [{ tag: "__root__", children: {}, text: "" }];
  const tagRe = /<(\/?)([A-Za-z_][\w:.\-]*)([^>]*?)(\/?)>/g;
  let lastIdx = 0;
  let m;
  while ((m = tagRe.exec(clean)) !== null) {
    const textChunk = clean.slice(lastIdx, m.index).trim();
    if (textChunk && stack.length > 0) stack[stack.length - 1].text += textChunk;
    lastIdx = m.index + m[0].length;
    const isClose = m[1] === "/";
    const tag = m[2];
    const attrsRaw = m[3] || "";
    const isSelfClose = m[4] === "/";

    if (!isClose) {
      const attrs = {};
      for (const am of attrsRaw.matchAll(/([A-Za-z_][\w:.\-]*)\s*=\s*"([^"]*)"/g)) {
        attrs[`@${am[1]}`] = am[2];
      }
      const node = { tag, attrs, children: {}, text: "" };
      stack.push(node);
      if (isSelfClose) {
        const done = stack.pop();
        const parent = stack[stack.length - 1];
        const val = Object.keys(done.attrs).length ? done.attrs : "";
        if (parent.children[tag] !== undefined) {
          if (!Array.isArray(parent.children[tag])) parent.children[tag] = [parent.children[tag]];
          parent.children[tag].push(val);
        } else parent.children[tag] = val;
      }
    } else if (stack.length > 1) {
      const done = stack.pop();
      const parent = stack[stack.length - 1];
      const hasKids = Object.keys(done.children).length > 0;
      const hasAttrs = Object.keys(done.attrs).length > 0;
      let val;
      if (!hasKids && !hasAttrs) {
        val = parseScalarLiteral(done.text);
      } else {
        val = { ...done.attrs, ...done.children };
        if (done.text) val["#text"] = parseScalarLiteral(done.text);
      }
      if (parent.children[done.tag] !== undefined) {
        if (!Array.isArray(parent.children[done.tag])) parent.children[done.tag] = [parent.children[done.tag]];
        parent.children[done.tag].push(val);
      } else {
        parent.children[done.tag] = val;
      }
    }
  }
  return stack[0].children;
}

export function parseQueryStringToJson(input) {
  const s = String(input || "").trim();
  const qIdx = s.indexOf("?");
  const query = qIdx >= 0 ? s.slice(qIdx + 1).split("#")[0] : s.replace(/^\?/, "");
  const params = new URLSearchParams(query);
  const out = {};
  for (const [k, v] of params.entries()) {
    const parsed = parseScalarLiteral(v);
    if (Object.prototype.hasOwnProperty.call(out, k)) {
      if (!Array.isArray(out[k])) out[k] = [out[k]];
      out[k].push(parsed);
    } else {
      out[k] = parsed;
    }
  }
  return out;
}

export function decodeJwtToken(token) {
  const parts = String(token || "").trim().replace(/^Bearer\s+/i, "").split(".");
  if (parts.length < 2) throw new Error("不是有效的 JWT Token（需包含 header.payload.signature）");
  const decodeB64Url = (seg) => {
    const pad = "=".repeat((4 - (seg.length % 4)) % 4);
    const b64 = (seg + pad).replace(/-/g, "+").replace(/_/g, "/");
    const bin = atob(b64);
    const bytes = Uint8Array.from(bin, c => c.charCodeAt(0));
    return JSON.parse(new TextDecoder("utf-8").decode(bytes));
  };
  const header = decodeB64Url(parts[0]);
  const payload = decodeB64Url(parts[1]);
  const meta = {};
  if (typeof payload.iat === "number") meta.issuedAt = new Date(payload.iat * 1000).toISOString();
  if (typeof payload.exp === "number") {
    meta.expiresAt = new Date(payload.exp * 1000).toISOString();
    meta.isExpired = Date.now() > payload.exp * 1000;
  }
  return { header, payload, signature: parts[2] || "", meta };
}

export function buildJsonGraphLayout(data, { maxNodes = 64 } = {}) {
  const nodes = [];
  const edges = [];
  const colSlots = [];
  const NODE_W = 228;
  const COL_GAP = 64;
  const ROW_GAP = 18;

  const visit = (val, label, path, depth, parentId) => {
    if (nodes.length >= maxNodes) return null;
    const id = `n_${nodes.length}`;
    const isArr = Array.isArray(val);
    const isObj = val !== null && typeof val === "object" && !isArr;
    const rows = [];
    const childTasks = [];

    if (isObj) {
      for (const [k, v] of Object.entries(val)) {
        if (v !== null && typeof v === "object") {
          const summary = Array.isArray(v) ? `[Array · ${v.length}]` : `{Object · ${Object.keys(v).length}}`;
          rows.push({ k, v: summary, isRef: true });
          childTasks.push({ val: v, label: k, path: `${path}.${k}` });
        } else {
          rows.push({ k, v: JSON.stringify(v), isRef: false });
        }
      }
    } else if (isArr) {
      val.slice(0, 14).forEach((item, idx) => {
        if (item !== null && typeof item === "object") {
          const summary = Array.isArray(item) ? `[Array · ${item.length}]` : `{Object · ${Object.keys(item).length}}`;
          rows.push({ k: `[${idx}]`, v: summary, isRef: true });
          childTasks.push({ val: item, label: `${label}[${idx}]`, path: `${path}[${idx}]` });
        } else {
          rows.push({ k: `[${idx}]`, v: JSON.stringify(item), isRef: false });
        }
      });
      if (val.length > 14) rows.push({ k: "…", v: `其余 ${val.length - 14} 项`, isRef: false });
    } else {
      rows.push({ k: label, v: JSON.stringify(val), isRef: false });
    }

    const h = Math.max(54, 32 + Math.min(rows.length, 10) * 20 + 10);
    if (colSlots[depth] === undefined) colSlots[depth] = 24;
    const x = 24 + depth * (NODE_W + COL_GAP);
    const y = colSlots[depth];
    colSlots[depth] = y + h + ROW_GAP;

    const node = { id, label, path, kind: isArr ? "array" : (isObj ? "object" : "value"), x, y, w: NODE_W, h, rows: rows.slice(0, 10) };
    nodes.push(node);
    if (parentId) edges.push({ from: parentId, to: id });

    for (const ct of childTasks) {
      if (nodes.length >= maxNodes) break;
      visit(ct.val, ct.label, ct.path, depth + 1, id);
    }
    return node;
  };

  visit(data, "Root", "$", 0, null);
  const width = Math.max(640, ...nodes.map(n => n.x + n.w + 36));
  const height = Math.max(360, ...nodes.map(n => n.y + n.h + 36));
  return { nodes, edges, width, height, truncated: nodes.length >= maxNodes };
}

export function extractJsonTableData(data) {
  let list = null;
  let sourcePath = "$";
  if (Array.isArray(data) && data.length > 0 && typeof data[0] === "object" && data[0] !== null) {
    list = data;
  } else if (data && typeof data === "object" && !Array.isArray(data)) {
    for (const [k, v] of Object.entries(data)) {
      if (Array.isArray(v) && v.length > 0 && typeof v[0] === "object" && v[0] !== null) {
        list = v;
        sourcePath = `$.${k}`;
        break;
      }
    }
    if (!list) {
      // Fallback: render key-value table for single object
      return {
        sourcePath: "$",
        columns: ["键名 (Key)", "类型 (Type)", "值 (Value)"],
        rows: Object.entries(data).map(([k, v]) => [
          k,
          v === null ? "null" : (Array.isArray(v) ? `array(${v.length})` : typeof v),
          typeof v === "object" && v !== null ? JSON.stringify(v) : String(v ?? "")
        ])
      };
    }
  }
  if (!list) return { sourcePath: "$", columns: ["Value"], rows: [[JSON.stringify(data)]] };
  const colSet = new Set();
  list.slice(0, 300).forEach(row => {
    if (row && typeof row === "object" && !Array.isArray(row)) {
      Object.keys(row).forEach(k => colSet.add(k));
    }
  });
  const columns = Array.from(colSet);
  const rows = list.slice(0, 500).map(item =>
    columns.map(c => {
      const v = item?.[c];
      return (v !== null && typeof v === "object") ? JSON.stringify(v) : (v ?? "");
    })
  );
  return { sourcePath, columns, rows };
}

/* ==========================================================================
   3. AirDoc Pro Engine (Redline Document Compare + Mail Merge Variables)
   ========================================================================== */
export function computeTextWordDiff(leftText, rightText) {
  const splitUnits = (t) => String(t || "").replace(/\r\n/g, "\n").split(/\n+/).map(s => s.trim()).filter(Boolean);
  const fullA = splitUnits(leftText);
  const fullB = splitUnits(rightText);

  // Fast O(N) common prefix & suffix trimming
  let prefixLen = 0;
  const minLen = Math.min(fullA.length, fullB.length);
  while (prefixLen < minLen && fullA[prefixLen] === fullB[prefixLen]) prefixLen++;
  let suffixLen = 0;
  while (
    suffixLen < (minLen - prefixLen) &&
    fullA[fullA.length - 1 - suffixLen] === fullB[fullB.length - 1 - suffixLen]
  ) {
    suffixLen++;
  }

  const a = fullA.slice(prefixLen, fullA.length - suffixLen);
  const b = fullB.slice(prefixLen, fullB.length - suffixLen);
  const m = a.length, n = b.length;

  const ops = [];
  let added = 0, removed = 0, unchanged = 0;
  for (let p = 0; p < prefixLen; p++) {
    ops.push({ type: "equal", text: fullA[p] });
    unchanged++;
  }

  if (m * n <= 640_000) {
    const dp = Array.from({ length: m + 1 }, () => new Uint32Array(n + 1));
    for (let i = m - 1; i >= 0; i--) {
      for (let j = n - 1; j >= 0; j--) {
        dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
      }
    }
    let i = 0, j = 0;
    while (i < m && j < n) {
      if (a[i] === b[j]) {
        ops.push({ type: "equal", text: a[i] });
        unchanged++; i++; j++;
      } else if (dp[i + 1][j] >= dp[i][j + 1]) {
        ops.push({ type: "del", text: a[i] });
        removed++; i++;
      } else {
        ops.push({ type: "ins", text: b[j] });
        added++; j++;
      }
    }
    while (i < m) { ops.push({ type: "del", text: a[i++] }); removed++; }
    while (j < n) { ops.push({ type: "ins", text: b[j++] }); added++; }
  } else {
    // Bounded-RAM O(N) lookahead window diff for ultra-long documents (>800 changed paragraphs)
    let i = 0, j = 0;
    const WIN = 48;
    while (i < m && j < n) {
      if (a[i] === b[j]) {
        ops.push({ type: "equal", text: a[i] });
        unchanged++; i++; j++;
        continue;
      }
      let matchI = -1, matchJ = -1;
      for (let d = 1; d <= WIN && matchI < 0; d++) {
        if (j + d < n && a[i] === b[j + d]) { matchI = i; matchJ = j + d; break; }
        if (i + d < m && a[i + d] === b[j]) { matchI = i + d; matchJ = j; break; }
      }
      if (matchI === i && matchJ > j) {
        while (j < matchJ) { ops.push({ type: "ins", text: b[j++] }); added++; }
      } else if (matchJ === j && matchI > i) {
        while (i < matchI) { ops.push({ type: "del", text: a[i++] }); removed++; }
      } else {
        ops.push({ type: "del", text: a[i++] }); removed++;
        ops.push({ type: "ins", text: b[j++] }); added++;
      }
    }
    while (i < m) { ops.push({ type: "del", text: a[i++] }); removed++; }
    while (j < n) { ops.push({ type: "ins", text: b[j++] }); added++; }
  }

  for (let s = fullA.length - suffixLen; s < fullA.length; s++) {
    ops.push({ type: "equal", text: fullA[s] });
    unchanged++;
  }

  const html = ops.map(op => {
    if (op.type === "equal") return `<p>${escHtml(op.text)}</p>`;
    if (op.type === "ins") return `<p><ins class="word-rev-ins" data-author="Compare">${escHtml(op.text)}</ins></p>`;
    return `<p><del class="word-rev-del" data-author="Compare">${escHtml(op.text)}</del></p>`;
  }).join("");

  return { ops, summary: { added, removed, unchanged, totalChanges: added + removed }, html };
}

export function extractTemplateVariables(textOrHtml) {
  const vars = new Set();
  for (const m of String(textOrHtml || "").matchAll(/\{\{\s*([A-Za-z0-9_\u4e00-\u9fa5.\-]+)\s*\}\}/g)) {
    vars.add(m[1]);
  }
  return Array.from(vars);
}

export function applyMailMergeVariables(html, valuesMap = {}) {
  return String(html || "").replace(/\{\{\s*([A-Za-z0-9_\u4e00-\u9fa5.\-]+)\s*\}\}/g, (full, key) => {
    if (Object.prototype.hasOwnProperty.call(valuesMap, key) && valuesMap[key] !== "") {
      return escHtml(valuesMap[key]);
    }
    return full;
  });
}

/* ==========================================================================
   4. AirSheet Pro Engine (Descriptive Stats, Goal Seek, Flash Fill, Sparklines)
   ========================================================================== */
export function computeDescriptiveStats(values = []) {
  const nums = [];
  for (const v of values) {
    if (v === null || v === undefined || String(v).trim() === "") continue;
    const n = typeof v === "number" ? v : Number(String(v).replace(/[,¥$€£%\s]/g, ""));
    if (Number.isFinite(n) && !/^\d{15,}$/.test(String(v).trim())) nums.push(n);
  }
  if (nums.length === 0) return { count: 0 };
  nums.sort((a, b) => a - b);
  const n = nums.length;
  const sum = nums.reduce((a, b) => a + b, 0);
  const mean = sum / n;
  const quantile = (p) => {
    const pos = (n - 1) * p;
    const lo = Math.floor(pos), hi = Math.ceil(pos);
    return lo === hi ? nums[lo] : nums[lo] + (nums[hi] - nums[lo]) * (pos - lo);
  };
  const median = quantile(0.5);
  const q1 = quantile(0.25);
  const q3 = quantile(0.75);
  const varP = nums.reduce((acc, x) => acc + (x - mean) ** 2, 0) / n;
  const varS = n > 1 ? nums.reduce((acc, x) => acc + (x - mean) ** 2, 0) / (n - 1) : 0;
  const freq = new Map();
  let mode = nums[0], maxF = 0;
  for (const x of nums) {
    const f = (freq.get(x) || 0) + 1;
    freq.set(x, f);
    if (f > maxF) { maxF = f; mode = x; }
  }
  const round4 = (x) => Number(x.toFixed(4));
  return {
    count: n,
    sum: round4(sum),
    mean: round4(mean),
    median: round4(median),
    mode: maxF > 1 ? mode : null,
    min: nums[0],
    max: nums[n - 1],
    range: round4(nums[n - 1] - nums[0]),
    q1: round4(q1),
    q3: round4(q3),
    iqr: round4(q3 - q1),
    stdDevP: round4(Math.sqrt(varP)),
    stdDevS: round4(Math.sqrt(varS)),
    varianceS: round4(varS)
  };
}

export function solveGoalSeek(evalFn, initialGuess = 1, targetValue = 0, { maxIter = 80, tol = 1e-6 } = {}) {
  let x0 = Number.isFinite(initialGuess) ? initialGuess : 1;
  let x1 = x0 === 0 ? 1 : x0 * 1.1 + 0.5;
  let f0 = evalFn(x0) - targetValue;
  if (Math.abs(f0) <= tol) return { converged: true, x: x0, fx: f0 + targetValue, iterations: 0 };
  let f1 = evalFn(x1) - targetValue;

  for (let iter = 1; iter <= maxIter; iter++) {
    if (!Number.isFinite(f1)) break;
    if (Math.abs(f1) <= tol) {
      return { converged: true, x: Number(x1.toFixed(6)), fx: Number((f1 + targetValue).toFixed(6)), iterations: iter };
    }
    const denom = f1 - f0;
    let x2;
    if (Math.abs(denom) < 1e-12) {
      x2 = x1 + (Math.abs(x1) * 0.25 + 1);
    } else {
      x2 = x1 - f1 * (x1 - x0) / denom;
    }
    if (!Number.isFinite(x2) || Math.abs(x2) > 1e15) break;
    x0 = x1; f0 = f1;
    x1 = x2; f1 = evalFn(x1) - targetValue;
  }
  return {
    converged: Number.isFinite(f1) && Math.abs(f1) <= Math.max(tol * 100, 1e-3),
    x: Number(x1.toFixed(6)),
    fx: Number((f1 + targetValue).toFixed(6)),
    iterations: maxIter
  };
}

export function applyColumnTransform(values = [], mode = "trim-all", param = "") {
  return values.map(raw => {
    const s = String(raw ?? "");
    if (!s && mode !== "prefix" && mode !== "suffix") return s;
    if (mode === "prefix") return `${param}${s}`;
    if (mode === "suffix") return `${s}${param}`;
    if (mode === "upper") return s.toUpperCase();
    if (mode === "lower") return s.toLowerCase();
    if (mode === "title") return s.replace(/\b[a-z]/g, c => c.toUpperCase());
    if (mode === "trim-all") return s.replace(/\s+/g, " ").trim();
    if (mode === "extract-numbers") {
      const m = s.match(/-?\d+(?:\.\d+)?/);
      return m ? m[0] : "";
    }
    if (mode === "extract-email") {
      const m = s.match(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/);
      return m ? m[0] : "";
    }
    if (mode === "regex-extract" && param) {
      try {
        const m = new RegExp(param).exec(s);
        return m ? (m[1] ?? m[0]) : "";
      } catch (_) {
        return s;
      }
    }
    return s;
  });
}

export function renderSparklineSvg(values = [], kind = "line", color = "#1e6b4b") {
  const nums = values.map(v => Number(v)).filter(Number.isFinite);
  if (nums.length === 0) return "";
  const W = 86, H = 20, pad = 2;
  const min = Math.min(...nums), max = Math.max(...nums);
  const span = max - min || 1;
  if (kind === "bar") {
    const bw = Math.max(3, Math.floor((W - pad * 2) / nums.length) - 1);
    const bars = nums.map((v, i) => {
      const bh = Math.max(2, Math.round(((v - Math.min(0, min)) / (Math.max(max, 0) - Math.min(0, min) || 1)) * (H - pad * 2)));
      const x = pad + i * (bw + 1);
      const y = H - pad - bh;
      return `<rect x="${x}" y="${y}" width="${bw}" height="${bh}" rx="1" fill="${v < 0 ? "#dc2626" : color}" opacity="0.88"/>`;
    }).join("");
    return `<svg class="xl-sparkline" viewBox="0 0 ${W} ${H}" width="${W}" height="${H}">${bars}</svg>`;
  }
  const pts = nums.map((v, i) => {
    const x = nums.length === 1 ? W / 2 : pad + (i / (nums.length - 1)) * (W - pad * 2);
    const y = H - pad - ((v - min) / span) * (H - pad * 2);
    return `${x.toFixed(1)},${y.toFixed(1)}`;
  });
  const last = pts[pts.length - 1].split(",");
  return `<svg class="xl-sparkline" viewBox="0 0 ${W} ${H}" width="${W}" height="${H}"><polyline fill="none" stroke="${color}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" points="${pts.join(" ")}"/><circle cx="${last[0]}" cy="${last[1]}" r="2" fill="${color}"/></svg>`;
}

/* ==========================================================================
   5. AirPDF Pro Engine (Advanced Page Range Parser + Bates Numbering)
   ========================================================================== */
export function parsePageRanges(rangeStr, totalPages) {
  const raw = String(rangeStr || "").trim().toLowerCase();
  const n = Math.max(0, Number(totalPages) || 0);
  if (!raw || n === 0) return [];
  if (raw === "odd" || raw === "奇数页") {
    return Array.from({ length: n }, (_, i) => i).filter(i => (i + 1) % 2 === 1);
  }
  if (raw === "even" || raw === "偶数页") {
    return Array.from({ length: n }, (_, i) => i).filter(i => (i + 1) % 2 === 0);
  }
  if (raw === "reverse" || raw === "倒序") {
    return Array.from({ length: n }, (_, i) => n - 1 - i);
  }
  const picked = [];
  const seen = new Set();
  for (const part of raw.split(/[,，\s]+/).filter(Boolean)) {
    const m = /^(\d+)-(\d+)$/.exec(part);
    if (m) {
      const a = Math.max(1, Math.min(n, Number(m[1])));
      const b = Math.max(1, Math.min(n, Number(m[2])));
      const step = a <= b ? 1 : -1;
      for (let p = a; step > 0 ? p <= b : p >= b; p += step) {
        if (!seen.has(p - 1)) { seen.add(p - 1); picked.push(p - 1); }
      }
    } else if (/^\d+$/.test(part)) {
      const p = Number(part);
      if (p >= 1 && p <= n && !seen.has(p - 1)) { seen.add(p - 1); picked.push(p - 1); }
    }
  }
  return picked;
}

export function formatBatesNumber(prefix = "DOC-", startNum = 1, padWidth = 4, pageOffset = 0) {
  const num = Math.max(0, (Number(startNum) || 1) + (Number(pageOffset) || 0));
  return `${String(prefix ?? "")}${String(num).padStart(Math.max(1, Number(padWidth) || 4), "0")}`;
}
