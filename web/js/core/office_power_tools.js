/* ==========================================================================
   AirOffice — Cross-Suite Power Tools Engine (office_power_tools.js)
   Pure, 100% offline testable helpers learned from best-in-class software:
   - JSON Crack / DevTools / Insomnia:
     * JSONPath & Field Query Engine ($.a.b[*].c)
     * Smart Broken-JSON Auto-Repair (trailing commas, single quotes, unquoted keys, Python bools)
     * Deep Semantic JSON Diff Comparator (added / removed / changed paths)
     * 1-Click Format Converters (JSON -> YAML / XML / TOML / CSV; YAML/XML -> JSON)
     * 1-Click Code & Schema Generators (TypeScript interface, Go struct, Python dataclass, JSON Schema)
     * JSON String Escape / Unescape
   - Typora / Obsidian / Notion:
     * Obsidian/GitHub Callout Card Renderer ([!NOTE]/[TIP]/[IMPORTANT]/[WARNING]/[CAUTION])
     * Interactive GFM Task List Toggle Helper
     * YAML Frontmatter Pretty Card Extractor
     * Standalone Styled HTML Document Exporter
   - Excel / Airtable / WPS:
     * Live Selection Aggregate Summary (sum, avg, count, numCount, min, max)
     * Smart Data Cleaning (Trim whitespace, Text-to-Columns split, Transpose 2D matrix)
   ========================================================================== */

function escHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

/* ==========================================================================
   1. JSON Smart Auto-Repair (Fixes JS objects, Python dicts, trailing commas)
   ========================================================================== */
export function repairBrokenJson(raw) {
  let s = String(raw || "").trim();
  if (!s) throw new Error("输入内容为空");

  // Fast path: already valid JSON
  try {
    const parsed = JSON.parse(s);
    return { value: parsed, formatted: JSON.stringify(parsed, null, 2), repaired: false };
  } catch (_) {}

  // Strip UTF-8 BOM & markdown ```json fences if pasted from chat/docs
  s = s.replace(/^\uFEFF/, "").replace(/^```(?:json|jsonc|js|javascript)?\s*\r?\n?/i, "").replace(/\r?\n?```\s*$/i, "").trim();

  // Strip // and /* */ comments outside strings (O(N) array buffer)
  const outParts = [];
  let inStr = false;
  let quoteChar = "";
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    const next = s[i + 1];
    if (inStr) {
      outParts.push(ch);
      if (ch === "\\" && i + 1 < s.length) {
        outParts.push(s[++i]);
      } else if (ch === quoteChar) {
        inStr = false;
      }
      continue;
    }
    if (ch === '"' || ch === "'") {
      inStr = true;
      quoteChar = ch;
      outParts.push(ch);
      continue;
    }
    if (ch === "/" && next === "/") {
      while (i < s.length && s[i] !== "\n") i++;
      outParts.push("\n");
      continue;
    }
    if (ch === "/" && next === "*") {
      i += 2;
      while (i < s.length && !(s[i] === "*" && s[i + 1] === "/")) i++;
      i++;
      continue;
    }
    outParts.push(ch);
  }
  const out = outParts.join("");

  // Convert single-quoted strings -> double-quoted strings cleanly
  const dqParts = [];
  inStr = false;
  quoteChar = "";
  for (let i = 0; i < out.length; i++) {
    const ch = out[i];
    if (!inStr) {
      if (ch === "'") {
        inStr = true;
        quoteChar = "'";
        dqParts.push('"');
        continue;
      }
      if (ch === '"') {
        inStr = true;
        quoteChar = '"';
        dqParts.push('"');
        continue;
      }
      dqParts.push(ch);
    } else {
      if (ch === "\\" && i + 1 < out.length) {
        const nxt = out[++i];
        if (quoteChar === "'" && nxt === "'") dqParts.push("'");
        else dqParts.push("\\", nxt);
        continue;
      }
      if (ch === quoteChar) {
        inStr = false;
        dqParts.push('"');
        continue;
      }
      if (quoteChar === "'" && ch === '"') {
        dqParts.push('\\"');
        continue;
      }
      dqParts.push(ch);
    }
  }
  const dq = dqParts.join("");

  // Quote unquoted object keys: { foo: 1, bar_2: "x" } -> { "foo": 1, "bar_2": "x" }
  // Replace Python literals True/False/None & JS undefined outside strings
  const fixedParts = [];
  inStr = false;
  const bufParts = [];
  const flushNonString = (seg) => seg
    .replace(/([{,]\s*)([A-Za-z_$][\w$-]*)(\s*:)/g, '$1"$2"$3')
    .replace(/\bTrue\b/g, "true")
    .replace(/\bFalse\b/g, "false")
    .replace(/\bNone\b/g, "null")
    .replace(/\bundefined\b/g, "null");

  for (let i = 0; i < dq.length; i++) {
    const ch = dq[i];
    if (!inStr) {
      if (ch === '"') {
        if (bufParts.length) { fixedParts.push(flushNonString(bufParts.join(""))); bufParts.length = 0; }
        fixedParts.push('"');
        inStr = true;
      } else {
        bufParts.push(ch);
      }
    } else {
      fixedParts.push(ch);
      if (ch === "\\" && i + 1 < dq.length) {
        fixedParts.push(dq[++i]);
      } else if (ch === '"') {
        inStr = false;
      }
    }
  }
  if (bufParts.length) fixedParts.push(flushNonString(bufParts.join("")));

  // Remove trailing commas before } or ]
  const fixed = fixedParts.join("").replace(/,\s*([}\]])/g, "$1");

  const parsed = JSON.parse(fixed);
  return { value: parsed, formatted: JSON.stringify(parsed, null, 2), repaired: true };
}

/* ==========================================================================
   2. JSONPath / Dot-Path Query Engine (Supports $.a.b[0], [*], ..key)
   ========================================================================== */
export function evaluateJsonPath(data, queryStr) {
  const q = String(queryStr || "").trim();
  if (!q || q === "$") return { matches: [data], paths: ["$"] };

  // Tokenize path like $.users[*].name or items[0].price or ..email
  let expr = q.startsWith("$") ? q.slice(1) : q;
  const tokens = [];
  let i = 0;
  while (i < expr.length) {
    if (expr[i] === "." && expr[i + 1] === ".") {
      i += 2;
      let key = "";
      while (i < expr.length && expr[i] !== "." && expr[i] !== "[") key += expr[i++];
      if (key) tokens.push({ type: "deep", key });
    } else if (expr[i] === ".") {
      i++;
      let key = "";
      while (i < expr.length && expr[i] !== "." && expr[i] !== "[") key += expr[i++];
      if (key === "*") tokens.push({ type: "wildcard" });
      else if (key) tokens.push({ type: "prop", key });
    } else if (expr[i] === "[") {
      const end = expr.indexOf("]", i);
      if (end === -1) throw new Error("JSONPath 缺少闭合括号 ]");
      const inner = expr.slice(i + 1, end).trim();
      i = end + 1;
      if (inner === "*") {
        tokens.push({ type: "wildcard" });
      } else if (inner.startsWith("?")) {
        let pred = inner.slice(1).trim();
        if (pred.startsWith("(") && pred.endsWith(")")) pred = pred.slice(1, -1).trim();
        tokens.push({ type: "filter", pred });
      } else if (/^-?\d+$/.test(inner)) {
        tokens.push({ type: "index", index: Number(inner) });
      } else if ((inner.startsWith("'") && inner.endsWith("'")) || (inner.startsWith('"') && inner.endsWith('"'))) {
        tokens.push({ type: "prop", key: inner.slice(1, -1) });
      } else if (inner.includes(":")) {
        const [a, b] = inner.split(":");
        tokens.push({ type: "slice", start: a ? Number(a) : 0, end: b ? Number(b) : undefined });
      } else {
        tokens.push({ type: "prop", key: inner });
      }
    } else {
      let key = "";
      while (i < expr.length && expr[i] !== "." && expr[i] !== "[") key += expr[i++];
      if (key === "*") tokens.push({ type: "wildcard" });
      else if (key) tokens.push({ type: "prop", key });
    }
  }

  let nodes = [{ val: data, path: "$" }];

  const evalFilterPred = (item, pred) => {
    const cmpM = /^@(?:\.([A-Za-z0-9_.\-$]+))?\s*(===|!==|==|!=|>=|<=|>|<)\s*(.+)$/.exec(pred);
    const readAt = (obj, subPath) => {
      if (!subPath) return obj;
      return subPath.split(".").reduce((cur, k) => (cur && typeof cur === "object" ? cur[k] : undefined), obj);
    };
    if (cmpM) {
      const lhs = readAt(item, cmpM[1] || "");
      const op = cmpM[2];
      const rhsRaw = cmpM[3].trim();
      let rhs;
      if ((rhsRaw.startsWith("'") && rhsRaw.endsWith("'")) || (rhsRaw.startsWith('"') && rhsRaw.endsWith('"'))) {
        rhs = rhsRaw.slice(1, -1);
      } else if (rhsRaw === "true") rhs = true;
      else if (rhsRaw === "false") rhs = false;
      else if (rhsRaw === "null") rhs = null;
      else if (/^[+-]?\d+(?:\.\d+)?$/.test(rhsRaw)) rhs = Number(rhsRaw);
      else rhs = rhsRaw;
      if (op === "==" || op === "===") return lhs === rhs;
      if (op === "!=" || op === "!==") return lhs !== rhs;
      if (op === ">=") return lhs >= rhs;
      if (op === "<=") return lhs <= rhs;
      if (op === ">") return lhs > rhs;
      if (op === "<") return lhs < rhs;
      return false;
    }
    const existM = /^@\.([A-Za-z0-9_.\-$]+)$/.exec(pred);
    if (existM) return Boolean(readAt(item, existM[1]));
    return false;
  };

  const collectDeep = (node, key, acc) => {
    if (!node || typeof node.val !== "object") return;
    if (Array.isArray(node.val)) {
      node.val.forEach((item, idx) => {
        collectDeep({ val: item, path: `${node.path}[${idx}]` }, key, acc);
      });
    } else {
      for (const [k, v] of Object.entries(node.val)) {
        const nextPath = `${node.path}.${k}`;
        if (k === key || key === "*") acc.push({ val: v, path: nextPath });
        collectDeep({ val: v, path: nextPath }, key, acc);
      }
    }
  };

  for (const tok of tokens) {
    const next = [];
    for (const n of nodes) {
      const v = n.val;
      if (v === null || v === undefined || typeof v !== "object") continue;
      if (tok.type === "prop") {
        if (!Array.isArray(v) && Object.prototype.hasOwnProperty.call(v, tok.key)) {
          next.push({ val: v[tok.key], path: `${n.path}.${tok.key}` });
        }
      } else if (tok.type === "index") {
        if (Array.isArray(v)) {
          const idx = tok.index < 0 ? v.length + tok.index : tok.index;
          if (idx >= 0 && idx < v.length) next.push({ val: v[idx], path: `${n.path}[${idx}]` });
        }
      } else if (tok.type === "slice") {
        if (Array.isArray(v)) {
          const start = tok.start < 0 ? Math.max(0, v.length + tok.start) : tok.start;
          const end = tok.end === undefined ? v.length : (tok.end < 0 ? v.length + tok.end : tok.end);
          for (let k = start; k < Math.min(v.length, end); k++) {
            next.push({ val: v[k], path: `${n.path}[${k}]` });
          }
        }
      } else if (tok.type === "filter") {
        if (Array.isArray(v)) {
          v.forEach((item, idx) => {
            if (evalFilterPred(item, tok.pred)) next.push({ val: item, path: `${n.path}[${idx}]` });
          });
        } else {
          for (const [k, child] of Object.entries(v)) {
            if (evalFilterPred(child, tok.pred)) next.push({ val: child, path: `${n.path}.${k}` });
          }
        }
      } else if (tok.type === "wildcard") {
        if (Array.isArray(v)) {
          v.forEach((item, idx) => next.push({ val: item, path: `${n.path}[${idx}]` }));
        } else {
          for (const [k, child] of Object.entries(v)) {
            next.push({ val: child, path: `${n.path}.${k}` });
          }
        }
      } else if (tok.type === "deep") {
        collectDeep(n, tok.key, next);
      }
    }
    nodes = next;
  }

  return {
    matches: nodes.map(n => n.val),
    paths: nodes.map(n => n.path)
  };
}

/* ==========================================================================
   3. Deep Semantic JSON Diff Comparator (Insomnia / JSONCompare Pattern)
   ========================================================================== */
export function computeJsonSemanticDiff(left, right, basePath = "$") {
  const diffs = [];
  const walk = (a, b, path) => {
    if (a === b) return;
    if (a === null || b === null || typeof a !== "object" || typeof b !== "object" || Array.isArray(a) !== Array.isArray(b)) {
      diffs.push({ type: "changed", path, before: a, after: b });
      return;
    }
    if (Array.isArray(a)) {
      const maxLen = Math.max(a.length, b.length);
      for (let i = 0; i < maxLen; i++) {
        const p = `${path}[${i}]`;
        if (i >= a.length) diffs.push({ type: "added", path: p, before: undefined, after: b[i] });
        else if (i >= b.length) diffs.push({ type: "removed", path: p, before: a[i], after: undefined });
        else walk(a[i], b[i], p);
      }
      return;
    }
    const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
    for (const k of keys) {
      const p = /^[A-Za-z_$][\w$]*$/.test(k) ? `${path}.${k}` : `${path}["${k}"]`;
      const inA = Object.prototype.hasOwnProperty.call(a, k);
      const inB = Object.prototype.hasOwnProperty.call(b, k);
      if (!inA && inB) diffs.push({ type: "added", path: p, before: undefined, after: b[k] });
      else if (inA && !inB) diffs.push({ type: "removed", path: p, before: a[k], after: undefined });
      else walk(a[k], b[k], p);
    }
  };
  walk(left, right, basePath);
  const summary = {
    total: diffs.length,
    added: diffs.filter(d => d.type === "added").length,
    removed: diffs.filter(d => d.type === "removed").length,
    changed: diffs.filter(d => d.type === "changed").length
  };
  return { diffs, summary };
}

/* ==========================================================================
   4. 1-Click Format Converters (JSON -> YAML / XML / TOML)
   ========================================================================== */
function yamlScalar(v) {
  if (v === null || v === undefined) return "null";
  if (typeof v === "boolean" || typeof v === "number") return String(v);
  const s = String(v);
  if (s === "" || /^[\s]|[\s]$|[:#[\]{},&*?|<>=!%@`]|^(true|false|null|yes|no|on|off|\d+(\.\d+)?)$/i.test(s) || s.includes("\n")) {
    return JSON.stringify(s);
  }
  return s;
}

export function jsonToYaml(value, indent = 0) {
  const pad = "  ".repeat(indent);
  if (value === null || typeof value !== "object") return yamlScalar(value);
  if (Array.isArray(value)) {
    if (value.length === 0) return "[]";
    return value.map(item => {
      if (item !== null && typeof item === "object") {
        if (Array.isArray(item)) {
          return `${pad}-\n${jsonToYaml(item, indent + 1)}`;
        }
        const entries = Object.entries(item);
        if (entries.length === 0) return `${pad}- {}`;
        const [firstK, firstV] = entries[0];
        const firstLine = (firstV !== null && typeof firstV === "object")
          ? `${pad}- ${firstK}:\n${jsonToYaml(firstV, indent + 2)}`
          : `${pad}- ${firstK}: ${yamlScalar(firstV)}`;
        const rest = entries.slice(1).map(([k, v]) => {
          if (v !== null && typeof v === "object") {
            return `${pad}  ${k}:\n${jsonToYaml(v, indent + 2)}`;
          }
          return `${pad}  ${k}: ${yamlScalar(v)}`;
        });
        return [firstLine, ...rest].join("\n");
      }
      return `${pad}- ${yamlScalar(item)}`;
    }).join("\n");
  }
  const entries = Object.entries(value);
  if (entries.length === 0) return "{}";
  return entries.map(([k, v]) => {
    const safeKey = /^[A-Za-z0-9_.-]+$/.test(k) ? k : JSON.stringify(k);
    if (v !== null && typeof v === "object") {
      if ((Array.isArray(v) && v.length === 0) || (!Array.isArray(v) && Object.keys(v).length === 0)) {
        return `${pad}${safeKey}: ${Array.isArray(v) ? "[]" : "{}"}`;
      }
      return `${pad}${safeKey}:\n${jsonToYaml(v, indent + 1)}`;
    }
    return `${pad}${safeKey}: ${yamlScalar(v)}`;
  }).join("\n");
}

function xmlSafeTag(name) {
  let clean = String(name || "item").replace(/[^A-Za-z0-9_.-]/g, "_");
  if (!/^[A-Za-z_]/.test(clean)) clean = `n_${clean}`;
  return clean;
}

export function jsonToXml(value, rootTag = "root") {
  const renderNode = (tag, val, depth) => {
    const pad = "  ".repeat(depth);
    const t = xmlSafeTag(tag);
    if (val === null || val === undefined) return `${pad}<${t} />`;
    if (typeof val !== "object") return `${pad}<${t}>${escHtml(String(val))}</${t}>`;
    if (Array.isArray(val)) {
      if (val.length === 0) return `${pad}<${t} />`;
      return val.map(item => renderNode(t, item, depth)).join("\n");
    }
    const entries = Object.entries(val);
    if (entries.length === 0) return `${pad}<${t} />`;
    const children = entries.map(([k, v]) => renderNode(k, v, depth + 1)).join("\n");
    return `${pad}<${t}>\n${children}\n${pad}</${t}>`;
  };
  return `<?xml version="1.0" encoding="UTF-8"?>\n${renderNode(rootTag, value, 0)}`;
}

export function jsonToToml(value) {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    return `value = ${JSON.stringify(value)}`;
  }
  const scalarVal = (v) => {
    if (v === null || v === undefined) return '""';
    if (typeof v === "boolean" || typeof v === "number") return String(v);
    if (typeof v === "string") return JSON.stringify(v);
    if (Array.isArray(v)) return `[${v.map(scalarVal).join(", ")}]`;
    return JSON.stringify(v);
  };
  const lines = [];
  const sections = [];
  const emitObj = (obj, prefix) => {
    const primitives = [];
    const nested = [];
    for (const [k, v] of Object.entries(obj)) {
      if (v !== null && typeof v === "object" && !Array.isArray(v)) nested.push([k, v]);
      else primitives.push([k, v]);
    }
    if (prefix) sections.push(`[${prefix}]`);
    for (const [k, v] of primitives) {
      const sk = /^[A-Za-z0-9_-]+$/.test(k) ? k : JSON.stringify(k);
      const line = `${sk} = ${scalarVal(v)}`;
      if (prefix) sections.push(line);
      else lines.push(line);
    }
    if (prefix) sections.push("");
    for (const [k, v] of nested) {
      const sk = /^[A-Za-z0-9_-]+$/.test(k) ? k : JSON.stringify(k);
      emitObj(v, prefix ? `${prefix}.${sk}` : sk);
    }
  };
  emitObj(value, "");
  return [...lines, ...(lines.length && sections.length ? [""] : []), ...sections].join("\n").trim();
}

/* ==========================================================================
   5. 1-Click Code & Schema Generators (TypeScript / Go / Python / JSON Schema)
   ========================================================================== */
function toPascalCase(name, fallback = "Root") {
  const parts = String(name || fallback)
    .replace(/[^A-Za-z0-9]+/g, " ")
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  if (!parts.length) return fallback;
  let out = parts.map(p => p[0].toUpperCase() + p.slice(1)).join("");
  if (/^\d/.test(out)) out = `T${out}`;
  return out;
}

export function generateCodeFromJson(data, target = "ts", rootName = "RootData") {
  const sample = Array.isArray(data) ? (data[0] ?? {}) : data;

  if (target === "schema") {
    const buildSchema = (v) => {
      if (v === null) return { type: "null" };
      if (Array.isArray(v)) {
        return { type: "array", items: v.length > 0 ? buildSchema(v[0]) : {} };
      }
      if (typeof v === "object") {
        const props = {};
        const req = [];
        for (const [k, val] of Object.entries(v)) {
          props[k] = buildSchema(val);
          if (val !== null && val !== undefined) req.push(k);
        }
        return { type: "object", properties: props, required: req };
      }
      if (typeof v === "number") return { type: Number.isInteger(v) ? "integer" : "number" };
      return { type: typeof v };
    };
    return JSON.stringify({
      $schema: "https://json-schema.org/draft/2020-12/schema",
      title: toPascalCase(rootName),
      ...buildSchema(data)
    }, null, 2);
  }

  if (target === "ts") {
    const defs = [];
    const seen = new Set();
    const resolveTs = (v, hint) => {
      if (v === null || v === undefined) return "null";
      if (typeof v === "string") return "string";
      if (typeof v === "number") return "number";
      if (typeof v === "boolean") return "boolean";
      if (Array.isArray(v)) {
        if (v.length === 0) return "unknown[]";
        return `${resolveTs(v[0], `${hint}Item`)}[]`;
      }
      const name = toPascalCase(hint);
      if (!seen.has(name)) {
        seen.add(name);
        const fields = Object.entries(v).map(([k, val]) => {
          const safeK = /^[A-Za-z_$][\w$]*$/.test(k) ? k : JSON.stringify(k);
          return `  ${safeK}: ${resolveTs(val, k)};`;
        });
        defs.push(`export interface ${name} {\n${fields.join("\n")}\n}`);
      }
      return name;
    };
    const rootType = resolveTs(sample, rootName);
    if (Array.isArray(data)) defs.push(`export type ${toPascalCase(rootName)}List = ${rootType}[];`);
    return defs.reverse().join("\n\n");
  }

  if (target === "go") {
    const defs = [];
    const seen = new Set();
    const resolveGo = (v, hint) => {
      if (v === null || v === undefined) return "any";
      if (typeof v === "string") return "string";
      if (typeof v === "boolean") return "bool";
      if (typeof v === "number") return Number.isInteger(v) ? "int64" : "float64";
      if (Array.isArray(v)) {
        if (v.length === 0) return "[]any";
        return `[]${resolveGo(v[0], `${hint}Item`)}`;
      }
      const name = toPascalCase(hint);
      if (!seen.has(name)) {
        seen.add(name);
        const fields = Object.entries(v).map(([k, val]) => {
          const fname = toPascalCase(k, "Field");
          return `\t${fname} ${resolveGo(val, k)} \`json:"${k}"\``;
        });
        defs.push(`type ${name} struct {\n${fields.join("\n")}\n}`);
      }
      return name;
    };
    resolveGo(sample, rootName);
    return `package model\n\n${defs.reverse().join("\n\n")}`;
  }

  if (target === "python") {
    const defs = [];
    const seen = new Set();
    const resolvePy = (v, hint) => {
      if (v === null || v === undefined) return "Optional[Any]";
      if (typeof v === "string") return "str";
      if (typeof v === "boolean") return "bool";
      if (typeof v === "number") return Number.isInteger(v) ? "int" : "float";
      if (Array.isArray(v)) {
        if (v.length === 0) return "List[Any]";
        return `List[${resolvePy(v[0], `${hint}Item`)}]`;
      }
      const name = toPascalCase(hint);
      if (!seen.has(name)) {
        seen.add(name);
        const fields = Object.entries(v).map(([k, val]) => {
          const safeK = k.replace(/[^A-Za-z0-9_]/g, "_");
          return `    ${safeK}: ${resolvePy(val, k)}`;
        });
        defs.push(`@dataclass\nclass ${name}:\n${fields.length ? fields.join("\n") : "    pass"}`);
      }
      return name;
    };
    resolvePy(sample, rootName);
    return `from dataclasses import dataclass\nfrom typing import Any, List, Optional\n\n${defs.join("\n\n")}`;
  }

  return JSON.stringify(data, null, 2);
}

export function escapeJsonAsString(raw) {
  return JSON.stringify(String(raw ?? ""));
}

export function unescapeJsonString(raw) {
  let s = String(raw ?? "").trim();
  if (!s) return "";
  if (s.startsWith('"') && s.endsWith('"')) {
    const inner = JSON.parse(s);
    if (typeof inner === "string") {
      try {
        return JSON.stringify(JSON.parse(inner), null, 2);
      } catch (_) {
        return inner;
      }
    }
  }
  // Handle unquoted escaped payload like {\"a\":1}
  const wrapped = JSON.parse(`"${s.replace(/(?<!\\)"/g, '\\"')}"`);
  try {
    return JSON.stringify(JSON.parse(wrapped), null, 2);
  } catch (_) {
    return wrapped;
  }
}

/* ==========================================================================
   6. Markdown Power Enhancements (Obsidian Callouts, Frontmatter, Standalone HTML)
   ========================================================================== */
export function enhanceMarkdownHtml(rawHtml, mdSource = "") {
  let html = String(rawHtml || "");

  // 6a. Pretty YAML Frontmatter card if source starts with --- ... ---
  if (!html.includes('class="md-frontmatter-card"')) {
    const fmMatch = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/.exec(String(mdSource || ""));
    if (fmMatch) {
      const pairs = fmMatch[1]
        .split(/\r?\n/)
        .map(l => /^([A-Za-z0-9_\-\u4e00-\u9fa5]+)\s*:\s*(.*)$/.exec(l.trim()))
        .filter(Boolean);
      if (pairs.length > 0) {
        const fmCard = `<div class="md-frontmatter-card"><div class="md-fm-title">文档属性 · YAML Frontmatter</div><div class="md-fm-grid">${pairs.map(m => `<span class="md-fm-key">${escHtml(m[1])}</span><span class="md-fm-val">${escHtml(m[2])}</span>`).join("")}</div></div>`;
        // Strip any naive <hr>...<hr> or <h2> frontmatter artifact if rawHtml came from an older renderer
        html = html.replace(/^\s*<hr[^>]*>\s*(?:<p>[\s\S]*?<\/p>\s*)+<hr[^>]*>\s*/i, "");
        html = fmCard + html;
      }
    }
  }

  // 6b. Obsidian / GitHub Alert Callouts inside blockquotes: > [!NOTE] / [!TIP] / [!IMPORTANT] / [!WARNING] / [!CAUTION]
  const calloutMeta = {
    NOTE:      { cls: "note",      label: "说明 · NOTE" },
    TIP:       { cls: "tip",       label: "技巧 · TIP" },
    IMPORTANT: { cls: "important", label: "重点 · IMPORTANT" },
    WARNING:   { cls: "warning",   label: "注意 · WARNING" },
    CAUTION:   { cls: "caution",   label: "警示 · CAUTION" }
  };
  html = html.replace(/<blockquote>\s*(?:<p>)?\s*\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*(?:<br\s*\/?>|\r?\n)?([\s\S]*?)(?:<\/p>)?\s*<\/blockquote>/gi, (_, kind, body) => {
    const meta = calloutMeta[String(kind).toUpperCase()] || calloutMeta.NOTE;
    return `<div class="md-callout md-callout-${meta.cls}"><div class="md-callout-head">${meta.label}</div><div class="md-callout-body">${body.trim()}</div></div>`;
  });

  // 6c. Make GFM task list checkboxes interactive (data-md-task-idx)
  let taskIdx = 0;
  html = html.replace(/<input([^>]*?)type="checkbox"([^>]*?)>/gi, (m, a, b) => {
    const cleaned = `<input${a}type="checkbox"${b}`.replace(/\sdisabled(?:="[^"]*")?/gi, "");
    return `${cleaned} class="md-task-checkbox" data-md-task-idx="${taskIdx++}">`;
  });

  return html;
}

export function toggleNthMarkdownCheckbox(mdSource, targetIdx, checked) {
  let seen = 0;
  return String(mdSource || "").replace(/^(\s*(?:[-*+]|\d+\.)\s+\[)([ xX])(\])/gm, (full, pre, state, post) => {
    if (seen++ === targetIdx) {
      return `${pre}${checked ? "x" : " "}${post}`;
    }
    return full;
  });
}

export function buildStandaloneMarkdownHtml(title, bodyHtml) {
  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>${escHtml(title || "Markdown Document")}</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Microsoft YaHei", sans-serif; color: #1d1d1f; background: #faf9f6; margin: 0; padding: 40px 20px; line-height: 1.75; }
  article { max-width: 820px; margin: 0 auto; background: #fff; padding: 48px 56px; border-radius: 14px; box-shadow: 0 8px 30px rgba(0,0,0,.06); }
  h1,h2,h3 { letter-spacing: -0.02em; margin-top: 1.6em; }
  pre { background: #181a20; color: #e5e7eb; padding: 14px 16px; border-radius: 9px; overflow-x: auto; }
  code { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 0.9em; }
  table { border-collapse: collapse; width: 100%; margin: 16px 0; }
  th, td { border: 1px solid #d4d4d8; padding: 8px 12px; text-align: left; }
  th { background: #f4f4f5; }
  blockquote { border-left: 3px solid #2563eb; margin: 14px 0; padding: 6px 14px; background: #f8fafc; color: #475569; }
  .md-callout { border-radius: 9px; padding: 12px 15px; margin: 14px 0; border-left: 3.5px solid #2563eb; background: #eff6ff; }
  .md-callout-tip { border-color: #16a34a; background: #f0fdf4; }
  .md-callout-warning { border-color: #d97706; background: #fffbeb; }
  .md-callout-caution { border-color: #dc2626; background: #fef2f2; }
  .md-callout-important { border-color: #7c3aed; background: #f5f3ff; }
  .md-callout-head { font-size: 12px; font-weight: 700; margin-bottom: 4px; }
</style>
</head>
<body><article>${bodyHtml}</article></body>
</html>`;
}

/* ==========================================================================
   7. Excel / Airtable / WPS Selection Summary & Smart Cleaning Helpers
   ========================================================================== */
export function computeExcelSelectionSummary(values = []) {
  let count = 0;
  let numCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  for (const v of values) {
    if (v === null || v === undefined || String(v).trim() === "") continue;
    count++;
    const cleaned = typeof v === "number"
      ? v
      : Number(String(v).replace(/[,¥$€£%\s]/g, ""));
    if (Number.isFinite(cleaned) && String(v).trim() !== "" && !/^\d{15,}$/.test(String(v).trim())) {
      numCount++;
      sum += cleaned;
      if (cleaned < min) min = cleaned;
      if (cleaned > max) max = cleaned;
    }
  }
  return {
    count,
    numCount,
    sum: numCount > 0 ? Number(sum.toFixed(6)) : 0,
    avg: numCount > 0 ? Number((sum / numCount).toFixed(4)) : 0,
    min: numCount > 0 ? min : 0,
    max: numCount > 0 ? max : 0
  };
}

export function transposeMatrix2D(matrix = []) {
  if (!matrix.length) return [];
  const rows = matrix.length;
  const cols = Math.max(...matrix.map(r => r.length));
  const out = [];
  for (let c = 0; c < cols; c++) {
    const newRow = [];
    for (let r = 0; r < rows; r++) {
      newRow.push(matrix[r]?.[c] ?? "");
    }
    out.push(newRow);
  }
  return out;
}

export function splitCellTextByDelimiter(text, delimiter = ",") {
  const s = String(text ?? "");
  if (!delimiter) return [s];
  if (delimiter === "\\t") return s.split("\t").map(x => x.trim());
  if (delimiter === " ") return s.trim().split(/\s+/);
  return s.split(delimiter).map(x => x.trim());
}
