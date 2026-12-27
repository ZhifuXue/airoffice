/* ==========================================================================
   AirOffice (轻氧办公) — Native SQL Workbench & Local Spreadsheet SQL Engine
   1. O(N) SQL Tokenizer & Semantic Syntax Highlighter
   2. SQL Formatter / Beautifier & Minifier (Non-Destructive)
   3. SQL Multi-Statement AST & Schema Outline Tree + INSERT->Sheet Converter
   4. Real Local SQL Query Engine on AirSheet Tables (SELECT, DISTINCT, WHERE,
      AND/OR/NOT/LIKE/IN/BETWEEN/IS NULL, GROUP BY, HAVING, COUNT/SUM/AVG/MIN/MAX,
      ORDER BY, LIMIT, OFFSET, DESCRIBE, SHOW TABLES)
   ========================================================================== */

import { escapeXml } from "./codecs.js";

const SQL_KEYWORDS = new Set([
  "SELECT", "FROM", "WHERE", "AS", "DISTINCT", "ALL", "TOP",
  "JOIN", "INNER", "LEFT", "RIGHT", "FULL", "OUTER", "CROSS", "ON", "USING",
  "GROUP", "BY", "HAVING", "ORDER", "ASC", "DESC", "NULLS", "FIRST", "LAST",
  "LIMIT", "OFFSET", "UNION", "INTERSECT", "EXCEPT",
  "AND", "OR", "NOT", "IN", "IS", "NULL", "TRUE", "FALSE", "LIKE", "ILIKE", "BETWEEN", "EXISTS", "CASE", "WHEN", "THEN", "ELSE", "END",
  "CREATE", "TABLE", "VIEW", "INDEX", "DATABASE", "SCHEMA", "IF", "REPLACE", "TEMP", "TEMPORARY",
  "PRIMARY", "KEY", "FOREIGN", "REFERENCES", "UNIQUE", "CHECK", "DEFAULT", "AUTO_INCREMENT", "AUTOINCREMENT", "COMMENT", "ENGINE", "CHARSET",
  "INSERT", "INTO", "VALUES", "UPDATE", "SET", "DELETE", "DROP", "ALTER", "ADD", "COLUMN", "MODIFY", "TRUNCATE",
  "WITH", "RECURSIVE", "OVER", "PARTITION", "WINDOW", "ROWS", "RANGE", "UNBOUNDED", "PRECEDING", "FOLLOWING",
  "SHOW", "TABLES", "DESCRIBE", "DESC", "EXPLAIN", "BEGIN", "COMMIT", "ROLLBACK", "TRANSACTION",
  "INT", "INTEGER", "BIGINT", "SMALLINT", "TINYINT", "FLOAT", "DOUBLE", "DECIMAL", "NUMERIC", "VARCHAR", "CHAR", "TEXT", "BLOB", "BOOLEAN", "BOOL", "DATE", "DATETIME", "TIMESTAMP", "JSON"
]);

const SQL_FUNCTIONS = new Set([
  "COUNT", "SUM", "AVG", "MIN", "MAX", "COALESCE", "IFNULL", "NULLIF", "CAST", "CONVERT",
  "LOWER", "UPPER", "TRIM", "LTRIM", "RTRIM", "LENGTH", "CHAR_LENGTH", "SUBSTR", "SUBSTRING", "CONCAT", "CONCAT_WS", "REPLACE",
  "ROUND", "FLOOR", "CEIL", "CEILING", "ABS", "MOD", "POWER", "SQRT",
  "NOW", "CURRENT_DATE", "CURRENT_TIMESTAMP", "DATE", "YEAR", "MONTH", "DAY", "DATE_FORMAT", "DATEDIFF",
  "ROW_NUMBER", "RANK", "DENSE_RANK", "LAG", "LEAD", "GROUP_CONCAT", "STRING_AGG"
]);

/* ---------- 1. O(N) SQL Tokenizer ---------- */
export function tokenizeSql(input) {
  const s = String(input ?? "");
  const n = s.length;
  const tokens = [];
  let i = 0;

  while (i < n) {
    const ch = s[i];

    // Whitespace
    if (ch === " " || ch === "\t" || ch === "\n" || ch === "\r") {
      let j = i + 1;
      while (j < n && (s[j] === " " || s[j] === "\t" || s[j] === "\n" || s[j] === "\r")) j++;
      tokens.push({ type: "ws", value: s.slice(i, j) });
      i = j;
      continue;
    }

    // Line comment (-- or #)
    if ((ch === "-" && s[i + 1] === "-") || ch === "#") {
      let j = i + (ch === "-" ? 2 : 1);
      while (j < n && s[j] !== "\n") j++;
      tokens.push({ type: "comment", value: s.slice(i, j) });
      i = j;
      continue;
    }

    // Block comment /* ... */
    if (ch === "/" && s[i + 1] === "*") {
      const end = s.indexOf("*/", i + 2);
      const j = end === -1 ? n : end + 2;
      tokens.push({ type: "comment", value: s.slice(i, j) });
      i = j;
      continue;
    }

    // Single-quoted string literal
    if (ch === "'") {
      let j = i + 1;
      while (j < n) {
        if (s[j] === "'" && s[j + 1] === "'") { j += 2; continue; }
        if (s[j] === "\\" && j + 1 < n) { j += 2; continue; }
        if (s[j] === "'") { j++; break; }
        j++;
      }
      tokens.push({ type: "string", value: s.slice(i, j) });
      i = j;
      continue;
    }

    // Quoted identifier (`col` or "col" or [col])
    if (ch === "`" || ch === '"' || ch === "[") {
      const endQ = ch === "[" ? "]" : ch;
      let j = i + 1;
      while (j < n) {
        if (s[j] === endQ && s[j + 1] === endQ) { j += 2; continue; }
        if (s[j] === endQ) { j++; break; }
        j++;
      }
      tokens.push({ type: "ident", value: s.slice(i, j) });
      i = j;
      continue;
    }

    // Number
    if ((ch >= "0" && ch <= "9") || (ch === "." && s[i + 1] >= "0" && s[i + 1] <= "9")) {
      let j = i;
      while (j < n && ((s[j] >= "0" && s[j] <= "9") || s[j] === ".")) j++;
      if (j < n && (s[j] === "e" || s[j] === "E")) {
        let e = j + 1;
        if (e < n && (s[e] === "+" || s[e] === "-")) e++;
        const startE = e;
        while (e < n && s[e] >= "0" && s[e] <= "9") e++;
        if (e > startE) j = e;
      }
      tokens.push({ type: "number", value: s.slice(i, j) });
      i = j;
      continue;
    }

    // Two-char operators
    const two = s.slice(i, i + 2);
    if (["<>", "!=", ">=", "<=", "||", "::", "->"].includes(two)) {
      tokens.push({ type: "op", value: two });
      i += 2;
      continue;
    }

    // Punctuation & single-char operators
    if ("(),;.".includes(ch)) {
      tokens.push({ type: "punct", value: ch });
      i++;
      continue;
    }
    if ("=<>+-*/%".includes(ch)) {
      tokens.push({ type: "op", value: ch });
      i++;
      continue;
    }

    // Word (keyword / function / identifier, including CJK column names!)
    if (/[A-Za-z_\u4e00-\u9fa5$]/.test(ch)) {
      let j = i + 1;
      while (j < n && /[A-Za-z0-9_\u4e00-\u9fa5$]/.test(s[j])) j++;
      const word = s.slice(i, j);
      const upper = word.toUpperCase();
      let k = j;
      while (k < n && (s[k] === " " || s[k] === "\t")) k++;
      const followedByParen = s[k] === "(";
      if (followedByParen && SQL_FUNCTIONS.has(upper)) {
        tokens.push({ type: "func", value: word, upper });
      } else if (SQL_KEYWORDS.has(upper)) {
        tokens.push({ type: "kw", value: word, upper });
      } else {
        tokens.push({ type: "ident", value: word });
      }
      i = j;
      continue;
    }

    tokens.push({ type: "other", value: ch });
    i++;
  }
  return tokens;
}

/* ---------- 2. Semantic SQL Syntax Highlighter ---------- */
export function highlightSqlToHtml(rawSql) {
  const tokens = tokenizeSql(rawSql);
  const out = [];
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.type === "ws") out.push(t.value);
    else if (t.type === "kw") out.push(`<span class="sql-kw">${escapeXml(t.value)}</span>`);
    else if (t.type === "func") out.push(`<span class="sql-fn">${escapeXml(t.value)}</span>`);
    else if (t.type === "string") out.push(`<span class="json-str">${escapeXml(t.value)}</span>`);
    else if (t.type === "number") out.push(`<span class="json-num">${escapeXml(t.value)}</span>`);
    else if (t.type === "comment") out.push(`<span class="code-comment">${escapeXml(t.value)}</span>`);
    else if (t.type === "op" || t.type === "punct") out.push(`<span class="json-punct">${escapeXml(t.value)}</span>`);
    else out.push(`<span class="sql-ident">${escapeXml(t.value)}</span>`);
  }
  return out.join("");
}

/* ---------- 3. SQL Formatter & Minifier ---------- */
export function formatSqlText(rawSql, { indent = 2, minify = false } = {}) {
  const tokens = tokenizeSql(rawSql);
  if (minify) {
    const parts = [];
    let prev = null;
    for (const t of tokens) {
      if (t.type === "ws" || t.type === "comment") continue;
      const val = (t.type === "kw" || t.type === "func") ? t.value.toUpperCase() : t.value;
      const needSpace = prev
        && prev.value !== "(" && prev.value !== "." && t.value !== ")" && t.value !== "," && t.value !== ";" && t.value !== "."
        && !(prev.type === "func" && t.value === "(");
      if (needSpace) parts.push(" ");
      parts.push(val);
      prev = { type: t.type, value: val };
    }
    return parts.join("").trim();
  }

  const unit = " ".repeat(Math.max(2, indent));
  const nonWs = tokens.filter(t => t.type !== "ws");
  const out = [];
  let depth = 0;
  let inSelectCols = false;
  let prev = null;

  const nl = (extra = 0) => "\n" + unit.repeat(Math.max(0, depth + extra));

  for (let i = 0; i < nonWs.length; i++) {
    const t = nonWs[i];
    const next = nonWs[i + 1];
    const upper = t.upper || t.value.toUpperCase();
    const val = (t.type === "kw" || t.type === "func") ? upper : t.value;

    if (t.type === "comment") {
      if (out.length > 0 && !out[out.length - 1].endsWith("\n")) out.push("\n" + unit.repeat(depth));
      out.push(t.value + "\n" + unit.repeat(depth));
      prev = null;
      continue;
    }

    if (val === ";") {
      out.push(";\n\n");
      depth = 0;
      inSelectCols = false;
      prev = null;
      continue;
    }

    if (val === "(") {
      const isFuncCall = prev && (prev.type === "func" || prev.type === "kw" && ["IN", "VALUES", "COUNT", "SUM", "AVG", "MIN", "MAX", "CAST"].includes(prev.upper));
      if (prev && !isFuncCall && prev.value !== "(") out.push(" ");
      out.push("(");
      depth++;
      if (!isFuncCall && next && (next.upper === "SELECT" || (prev && prev.upper === "TABLE"))) {
        out.push(nl());
      }
      prev = { ...t, value: "(" };
      continue;
    }

    if (val === ")") {
      depth = Math.max(0, depth - 1);
      if (inSelectCols && depth === 0) inSelectCols = false;
      out.push(")");
      prev = { ...t, value: ")" };
      continue;
    }

    if (val === ",") {
      out.push(",");
      if (inSelectCols || depth === 1) {
        out.push(nl(inSelectCols ? 1 : 0));
        prev = null;
        continue;
      }
      out.push(" ");
      prev = null;
      continue;
    }

    // Major SQL clauses start on a new line
    const isMajorBreak = t.type === "kw" && [
      "SELECT", "FROM", "WHERE", "HAVING", "LIMIT", "OFFSET", "VALUES", "SET", "UNION", "INTERSECT", "EXCEPT"
    ].includes(upper);
    const isTwoWordBreak = t.type === "kw" && (
      ((upper === "GROUP" || upper === "ORDER") && next?.upper === "BY")
      || ((upper === "LEFT" || upper === "RIGHT" || upper === "INNER" || upper === "FULL" || upper === "CROSS") && (next?.upper === "JOIN" || next?.upper === "OUTER"))
      || (upper === "JOIN" && !(prev && ["LEFT", "RIGHT", "INNER", "FULL", "CROSS", "OUTER"].includes(prev.upper)))
    );

    if (isMajorBreak || isTwoWordBreak) {
      if (upper === "SELECT") inSelectCols = true;
      else if (upper === "FROM" || upper === "WHERE" || upper === "GROUP" || upper === "ORDER" || upper === "LIMIT") inSelectCols = false;
      if (out.length > 0 && !out[out.length - 1].endsWith("\n")) {
        out.push(nl());
      }
      out.push(val);
      if (upper === "SELECT") {
        out.push(nl(1));
        prev = null;
        continue;
      }
      prev = { ...t, value: val, upper };
      continue;
    }

    if (t.type === "kw" && (upper === "AND" || upper === "OR") && depth === 0) {
      out.push(nl(1) + val);
      prev = { ...t, value: val, upper };
      continue;
    }

    const needSpace = prev && prev.value !== "(" && prev.value !== "." && val !== ".";
    if (needSpace) out.push(" ");
    out.push(val);
    prev = { ...t, value: val, upper };
  }

  return out.join("").replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
}

/* ---------- 4. SQL Multi-Statement AST, Schema Outline & INSERT->Sheet ---------- */
export function splitSqlStatements(rawSql) {
  const tokens = tokenizeSql(rawSql);
  const stmts = [];
  let cur = [];
  for (const t of tokens) {
    if (t.type === "punct" && t.value === ";") {
      const txt = cur.map(x => x.value).join("").trim();
      if (txt) stmts.push(txt);
      cur = [];
    } else {
      cur.push(t);
    }
  }
  const tail = cur.map(x => x.value).join("").trim();
  if (tail) stmts.push(tail);
  return stmts;
}

function unquoteIdent(s) {
  const t = String(s || "").trim();
  if ((t.startsWith("`") && t.endsWith("`")) || (t.startsWith('"') && t.endsWith('"')) || (t.startsWith("[") && t.endsWith("]"))) {
    return t.slice(1, -1);
  }
  return t;
}

function stripSqlComments(s) {
  return tokenizeSql(s).filter(t => t.type !== "comment").map(t => t.value).join("").trim();
}

export function parseSqlStructure(rawSql) {
  const stmts = splitSqlStatements(rawSql);
  const parsed = [];
  const tables = new Set();
  const outline = [];
  let selectCount = 0, ddlCount = 0, dmlCount = 0;

  stmts.forEach((stmtRaw, idx) => {
    const clean = stripSqlComments(stmtRaw);
    if (!clean) return;
    const headM = clean.match(/^(SELECT|WITH|CREATE|INSERT|UPDATE|DELETE|ALTER|DROP|SHOW|DESCRIBE|EXPLAIN)\b/i);
    const kind = headM ? headM[1].toUpperCase() : "STATEMENT";

    const item = { index: idx + 1, kind, sql: clean, tables: [], columns: [], detail: {} };

    // Extract referenced table names
    const tblMatches = clean.matchAll(/\b(?:FROM|JOIN|INTO|UPDATE|TABLE(?:\s+IF\s+(?:NOT\s+)?EXISTS)?)\s+([`"\w.\u4e00-\u9fa5-]+)/gi);
    for (const m of tblMatches) {
      const tbl = unquoteIdent(m[1]);
      if (tbl && !SQL_KEYWORDS.has(tbl.toUpperCase())) {
        if (!item.tables.includes(tbl)) item.tables.push(tbl);
        tables.add(tbl);
      }
    }

    if (kind === "CREATE" && /\bTABLE\b/i.test(clean)) {
      ddlCount++;
      const openP = clean.indexOf("(");
      const closeP = clean.lastIndexOf(")");
      if (openP !== -1 && closeP > openP) {
        const body = clean.slice(openP + 1, closeP);
        // Split top-level comma-separated column definitions
        const cols = [];
        let buf = "", d = 0, inQ = false;
        for (let i = 0; i < body.length; i++) {
          const c = body[i];
          if (c === "'") inQ = !inQ;
          else if (!inQ && c === "(") d++;
          else if (!inQ && c === ")") d = Math.max(0, d - 1);
          else if (!inQ && d === 0 && c === ",") { cols.push(buf.trim()); buf = ""; continue; }
          buf += c;
        }
        if (buf.trim()) cols.push(buf.trim());
        for (const colDef of cols) {
          if (/^(?:PRIMARY|FOREIGN|UNIQUE|KEY|INDEX|CONSTRAINT|CHECK)\b/i.test(colDef)) continue;
          const cm = colDef.match(/^([`"\w\u4e00-\u9fa5-]+)\s+([^\s,]+(?:\([^)]*\))?)/);
          if (cm) item.columns.push({ name: unquoteIdent(cm[1]), type: cm[2].toUpperCase(), raw: colDef });
        }
      }
      const tName = item.tables[0] || `table_${idx + 1}`;
      outline.push({ label: `CREATE TABLE ${tName} (${item.columns.length} 列)`, level: 1, key: tName });
      item.columns.slice(0, 14).forEach(col => outline.push({ label: `${col.name} : ${col.type}`, level: 2, key: col.name }));
    } else if (kind === "SELECT" || kind === "WITH") {
      selectCount++;
      const tLabel = item.tables.length > 0 ? item.tables.join(", ") : "查询";
      outline.push({ label: `${kind} · ${tLabel}`, level: 1, key: item.tables[0] || `stmt_${idx + 1}` });
    } else if (kind === "INSERT" || kind === "UPDATE" || kind === "DELETE") {
      dmlCount++;
      const tLabel = item.tables[0] || "";
      outline.push({ label: `${kind} ${tLabel}`.trim(), level: 1, key: tLabel || `stmt_${idx + 1}` });
    } else {
      if (kind === "ALTER" || kind === "DROP") ddlCount++;
      outline.push({ label: `${kind} ${item.tables[0] || ""}`.trim(), level: 1, key: item.tables[0] || `stmt_${idx + 1}` });
    }

    parsed.push(item);
  });

  // Build plain object representation for structured tree & JSON export
  const value = {
    summary: {
      statements: parsed.length,
      tables: Array.from(tables),
      selectQueries: selectCount,
      ddlStatements: ddlCount,
      dmlStatements: dmlCount
    },
    statements: parsed.map(st => ({
      index: st.index,
      type: st.kind,
      tables: st.tables,
      ...(st.columns.length > 0 ? { columns: st.columns.map(c => `${c.name} (${c.type})`) } : {}),
      preview: st.sql.replace(/\s+/g, " ").slice(0, 140)
    }))
  };

  return {
    statements: parsed,
    tables: Array.from(tables),
    value,
    stats: { keys: parsed.length, maxDepth: 3, outline, tables: tables.size }
  };
}

export function sqlToSheetCells(rawSql) {
  const stmts = splitSqlStatements(rawSql);
  // 1. Prefer extracting INSERT INTO table (cols) VALUES (...), (...) rows!
  const insertRows = [];
  let insertCols = null;
  let tableName = "SQL数据表";

  for (const s of stmts) {
    const clean = stripSqlComments(s);
    const m = clean.match(/^INSERT\s+INTO\s+([`"\w.\u4e00-\u9fa5-]+)\s*(?:\(([^)]+)\))?\s*VALUES\s*([\s\S]+)$/i);
    if (!m) continue;
    tableName = unquoteIdent(m[1]);
    if (m[2] && !insertCols) {
      insertCols = m[2].split(",").map(c => unquoteIdent(c));
    }
    const valsStr = m[3].trim();
    // Parse (...) tuple groups
    let i = 0;
    while (i < valsStr.length) {
      const open = valsStr.indexOf("(", i);
      if (open === -1) break;
      let j = open + 1, d = 1, inQ = false;
      while (j < valsStr.length && d > 0) {
        const ch = valsStr[j];
        if (ch === "'" && valsStr[j + 1] === "'") { j += 2; continue; }
        if (ch === "'") inQ = !inQ;
        else if (!inQ && ch === "(") d++;
        else if (!inQ && ch === ")") d--;
        j++;
      }
      const tupleStr = valsStr.slice(open + 1, j - 1);
      const rowVals = [];
      let buf = "", q = false;
      for (let k = 0; k < tupleStr.length; k++) {
        const c = tupleStr[k];
        if (c === "'" && tupleStr[k + 1] === "'") { buf += "'"; k++; continue; }
        if (c === "'") { q = !q; continue; }
        if (!q && c === ",") { rowVals.push(buf.trim()); buf = ""; continue; }
        buf += c;
      }
      rowVals.push(buf.trim());
      insertRows.push(rowVals);
      i = j;
    }
  }

  if (insertRows.length > 0) {
    const maxCols = Math.max(insertCols?.length || 0, ...insertRows.map(r => r.length));
    const headers = insertCols && insertCols.length === maxCols
      ? insertCols
      : Array.from({ length: maxCols }, (_, i) => insertCols?.[i] || `col_${i + 1}`);
    const cells = {};
    headers.forEach((h, c) => { cells[`0,${c}`] = { raw: h, bold: true, bg: "#eef4f2" }; });
    insertRows.forEach((row, r) => {
      row.forEach((val, c) => {
        cells[`${r + 1},${c}`] = { raw: /^null$/i.test(val) ? "" : val };
      });
    });
    return { name: tableName, cells, rowCount: insertRows.length, colCount: maxCols };
  }

  // 2. Fallback: export schema/statement overview table
  const struct = parseSqlStructure(rawSql);
  const cells = {
    "0,0": { raw: "序号", bold: true, bg: "#eef4f2" },
    "0,1": { raw: "语句类型", bold: true, bg: "#eef4f2" },
    "0,2": { raw: "涉及数据表", bold: true, bg: "#eef4f2" },
    "0,3": { raw: "字段/摘要", bold: true, bg: "#eef4f2" }
  };
  struct.statements.forEach((st, idx) => {
    cells[`${idx + 1},0`] = { raw: String(st.index) };
    cells[`${idx + 1},1`] = { raw: st.kind };
    cells[`${idx + 1},2`] = { raw: st.tables.join(", ") || "-" };
    cells[`${idx + 1},3`] = { raw: st.columns.length ? st.columns.map(c => `${c.name}:${c.type}`).join(", ") : st.sql.replace(/\s+/g, " ").slice(0, 120) };
  });
  return { name: "SQL结构总览", cells, rowCount: struct.statements.length, colCount: 4 };
}

/* ---------- 5. Local Spreadsheet SQL Query Engine (SELECT/WHERE/GROUP BY/AGG/ORDER BY/LIMIT) ---------- */
function parseSqlValueLiteral(raw) {
  const s = String(raw ?? "").trim();
  if (/^null$/i.test(s)) return null;
  if (/^true$/i.test(s)) return true;
  if (/^false$/i.test(s)) return false;
  if ((s.startsWith("'") && s.endsWith("'")) || (s.startsWith('"') && s.endsWith('"'))) {
    return s.slice(1, -1).replace(/''/g, "'");
  }
  if (/^[+-]?\d+(?:\.\d+)?$/.test(s)) return Number(s);
  return s;
}

function splitTopLevel(str, sep = ",") {
  const parts = [];
  let cur = "", depth = 0, inS = false, inD = false;
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (ch === "'" && !inD) {
      if (inS && str[i + 1] === "'") { cur += "''"; i++; continue; }
      inS = !inS; cur += ch; continue;
    }
    if (ch === '"' && !inS) { inD = !inD; cur += ch; continue; }
    if (!inS && !inD) {
      if (ch === "(") depth++;
      else if (ch === ")") depth = Math.max(0, depth - 1);
      else if (depth === 0 && str.slice(i, i + sep.length) === sep) {
        parts.push(cur.trim());
        cur = "";
        i += sep.length - 1;
        continue;
      }
    }
    cur += ch;
  }
  if (cur.trim() !== "") parts.push(cur.trim());
  return parts;
}

function splitTopLevelKeyword(str, kw, { respectBetween = false } = {}) {
  const re = new RegExp(`^${kw}$`, "i");
  const btwRe = /^BETWEEN$/i;
  const parts = [];
  let cur = "", depth = 0, inS = false, inD = false, inB = false;
  let pendingBetween = false;
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (ch === "'" && !inD && !inB) {
      if (inS && str[i + 1] === "'") { cur += "''"; i++; continue; }
      inS = !inS; cur += ch; continue;
    }
    if (ch === '"' && !inS && !inB) {
      if (inD && str[i + 1] === '"') { cur += '""'; i++; continue; }
      inD = !inD; cur += ch; continue;
    }
    if (ch === "[" && !inS && !inD && !inB) { inB = true; cur += ch; continue; }
    if (ch === "]" && inB) {
      if (str[i + 1] === "]") { cur += "]]"; i++; continue; }
      inB = false; cur += ch; continue;
    }
    if (!inS && !inD && !inB) {
      if (ch === "(") depth++;
      else if (ch === ")") depth = Math.max(0, depth - 1);
      else if (depth === 0 && (i === 0 || !/[\w\u4e00-\u9fa5]/.test(str[i - 1]))) {
        if (respectBetween) {
          const bSub = str.slice(i, i + 7);
          const bAfter = str[i + 7] || "";
          if (btwRe.test(bSub) && !/[\w\u4e00-\u9fa5]/.test(bAfter)) {
            pendingBetween = true;
            cur += bSub;
            i += 6;
            continue;
          }
        }
        const sub = str.slice(i, i + kw.length);
        const after = str[i + kw.length] || "";
        if (re.test(sub) && !/[\w\u4e00-\u9fa5]/.test(after)) {
          if (respectBetween && pendingBetween && /^AND$/i.test(kw)) {
            pendingBetween = false;
            cur += sub;
            i += kw.length - 1;
            continue;
          }
          parts.push(cur.trim());
          cur = "";
          i += kw.length - 1;
          continue;
        }
      }
    }
    cur += ch;
  }
  if (cur.trim() !== "") parts.push(cur.trim());
  return parts;
}

function toComparableNum(v) {
  if (typeof v === "number") return Number.isFinite(v) ? v : NaN;
  const s = String(v ?? "").trim().replace(/^[¥$,\s]+/, "").replace(/,/g, "");
  if (!s || /^0\d+$/.test(s) || /^\d{12,}$/.test(s) || /^\d+[eE]\d+$/.test(s)) return NaN;
  const n = Number(s);
  return Number.isFinite(n) ? n : NaN;
}

function resolveColIndex(colName, headers) {
  const clean = unquoteIdent(colName).trim();
  const lower = clean.toLowerCase();
  const norm = lower.replace(/\s+/g, "");
  // 1. Exact header match (case-insensitive, plus normalized fallback for expressions like COUNT(*))
  for (let i = 0; i < headers.length; i++) {
    const h = String(headers[i] || "").trim().toLowerCase();
    if (h === lower || (norm && h.replace(/\s+/g, "") === norm)) return i;
  }
  // 2. Column letter fallback (A, B, C, ... or c1, c2, ...)
  if (/^[A-Za-z]{1,2}$/.test(clean) && !/['"`[\]]/.test(String(colName))) {
    let idx = 0;
    const up = clean.toUpperCase();
    for (let i = 0; i < up.length; i++) idx = idx * 26 + (up.charCodeAt(i) - 64);
    if (idx - 1 >= 0 && idx - 1 < headers.length) return idx - 1;
  }
  const cNum = clean.match(/^(?:col_|c)(\d+)$/i);
  if (cNum) {
    const idx = parseInt(cNum[1], 10) - 1;
    if (idx >= 0 && idx < headers.length) return idx;
  }
  return -1;
}

function compileWherePredicate(whereStr, headers) {
  const src = String(whereStr || "").trim();
  if (!src) return () => true;

  const evalExpr = (expr) => {
    let e = expr.trim();
    // Strip wrapping parens if balanced
    while (e.startsWith("(") && e.endsWith(")")) {
      let d = 0, wrapsAll = true, inS = false, inD = false, inB = false;
      for (let i = 0; i < e.length - 1; i++) {
        const ch = e[i];
        if (ch === "'" && !inD && !inB) {
          if (inS && e[i + 1] === "'") { i++; continue; }
          inS = !inS;
        } else if (ch === '"' && !inS && !inB) inD = !inD;
        else if (ch === "[" && !inS && !inD) inB = true;
        else if (ch === "]" && inB) inB = false;
        else if (!inS && !inD && !inB && ch === "(") d++;
        else if (!inS && !inD && !inB && ch === ")") { d--; if (d === 0) { wrapsAll = false; break; } }
      }
      if (!wrapsAll) break;
      e = e.slice(1, -1).trim();
    }

    const orParts = splitTopLevelKeyword(e, "OR");
    if (orParts.length > 1) {
      const fns = orParts.map(evalExpr);
      return (row) => fns.some(fn => fn(row));
    }

    const andParts = splitTopLevelKeyword(e, "AND", { respectBetween: true });
    if (andParts.length > 1) {
      const fns = andParts.map(evalExpr);
      return (row) => fns.every(fn => fn(row));
    }

    if (/^NOT\s+/i.test(e)) {
      const inner = evalExpr(e.replace(/^NOT\s+/i, ""));
      return (row) => !inner(row);
    }

    // IS [NOT] NULL
    const nullM = e.match(/^(.+?)\s+IS\s+(NOT\s+)?NULL$/i);
    if (nullM) {
      const colIdx = resolveColIndex(nullM[1], headers);
      const isNot = !!nullM[2];
      return (row) => {
        const v = colIdx >= 0 ? (row[colIdx] ?? "") : "";
        const empty = v === "" || v === null || v === undefined;
        return isNot ? !empty : empty;
      };
    }

    // [NOT] BETWEEN a AND b
    const btwM = e.match(/^(.+?)\s+(NOT\s+)?BETWEEN\s+([\s\S]+?)\s+AND\s+([\s\S]+)$/i);
    if (btwM) {
      const colIdx = resolveColIndex(btwM[1], headers);
      const isNot = !!btwM[2];
      const loLit = parseSqlValueLiteral(btwM[3]);
      const hiLit = parseSqlValueLiteral(btwM[4]);
      const loNum = toComparableNum(loLit);
      const hiNum = toComparableNum(hiLit);
      return (row) => {
        const lv = colIdx >= 0 ? (row[colIdx] ?? "") : parseSqlValueLiteral(btwM[1]);
        const ln = toComparableNum(lv);
        let hit = false;
        if (Number.isFinite(ln) && Number.isFinite(loNum) && Number.isFinite(hiNum)) {
          hit = ln >= loNum && ln <= hiNum;
        } else {
          const s = String(lv ?? "").trim();
          hit = s >= String(loLit ?? "").trim() && s <= String(hiLit ?? "").trim();
        }
        return isNot ? !hit : hit;
      };
    }

    // [NOT] IN (...)
    const inM = e.match(/^(.+?)\s+(NOT\s+)?IN\s*\(([\s\S]+)\)$/i);
    if (inM) {
      const colIdx = resolveColIndex(inM[1], headers);
      const isNot = !!inM[2];
      const set = new Set(splitTopLevel(inM[3], ",").map(v => String(parseSqlValueLiteral(v) ?? "").toLowerCase()));
      return (row) => {
        const v = colIdx >= 0 ? String(row[colIdx] ?? "").trim().toLowerCase() : "";
        const hit = set.has(v);
        return isNot ? !hit : hit;
      };
    }

    // [NOT] LIKE 'pattern'
    const likeM = e.match(/^(.+?)\s+(NOT\s+)?I?LIKE\s+([\s\S]+)$/i);
    if (likeM) {
      const colIdx = resolveColIndex(likeM[1], headers);
      const isNot = !!likeM[2];
      const patRaw = String(parseSqlValueLiteral(likeM[3]) ?? "");
      const rxStr = "^" + patRaw.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/%/g, ".*").replace(/_/g, ".") + "$";
      const rx = new RegExp(rxStr, "i");
      return (row) => {
        const v = colIdx >= 0 ? String(row[colIdx] ?? "") : "";
        const hit = rx.test(v);
        return isNot ? !hit : hit;
      };
    }

    // Binary comparison: =, !=, <>, >=, <=, >, <
    const cmpM = e.match(/^(.+?)\s*(>=|<=|<>|!=|=|>|<)\s*([\s\S]+)$/);
    if (cmpM) {
      const lhsCol = resolveColIndex(cmpM[1], headers);
      const op = cmpM[2];
      const rhsTrim = cmpM[3].trim();
      const rhsIsLit = /^['"]/.test(rhsTrim);
      const rhsCol = rhsIsLit ? -1 : resolveColIndex(rhsTrim, headers);
      const rhsLit = parseSqlValueLiteral(rhsTrim);
      const rhsNum = toComparableNum(rhsLit);
      return (row) => {
        const lv = lhsCol >= 0 ? (row[lhsCol] ?? "") : parseSqlValueLiteral(cmpM[1]);
        const rv = rhsCol >= 0 ? (row[rhsCol] ?? "") : rhsLit;
        const ln = toComparableNum(lv);
        const rn = rhsCol >= 0 ? toComparableNum(rv) : rhsNum;
        const bothNum = Number.isFinite(ln) && Number.isFinite(rn);
        if (op === "=") return bothNum ? ln === rn : String(lv).trim().toLowerCase() === String(rv ?? "").trim().toLowerCase();
        if (op === "!=" || op === "<>") return bothNum ? ln !== rn : String(lv).trim().toLowerCase() !== String(rv ?? "").trim().toLowerCase();
        if (op === ">") return bothNum ? ln > rn : String(lv) > String(rv ?? "");
        if (op === ">=") return bothNum ? ln >= rn : String(lv) >= String(rv ?? "");
        if (op === "<") return bothNum ? ln < rn : String(lv) < String(rv ?? "");
        if (op === "<=") return bothNum ? ln <= rn : String(lv) <= String(rv ?? "");
        return false;
      };
    }

    throw new Error(`无法解析 WHERE 条件: ${e}`);
  };

  return evalExpr(src);
}

function evalSqlScalarTerm(rawTerm, row, headers) {
  const t = String(rawTerm ?? "").trim();
  if (!t) return "";
  if ((t.startsWith("'") && t.endsWith("'")) || /^null$/i.test(t) || /^true$/i.test(t) || /^false$/i.test(t) || /^[+-]?\d+(?:\.\d+)?$/.test(t)) {
    const lit = parseSqlValueLiteral(t);
    return lit === null ? "" : lit;
  }
  const fnM = t.match(/^([A-Za-z_]+)\s*\(([\s\S]*)\)$/);
  if (fnM) {
    const fn = fnM[1].toUpperCase();
    const args = splitTopLevel(fnM[2], ",").map(a => evalSqlScalarTerm(a, row, headers));
    switch (fn) {
      case "COALESCE":
      case "IFNULL":
      case "NVL": {
        for (const v of args) {
          if (v !== "" && v !== null && v !== undefined) return v;
        }
        return "";
      }
      case "NULLIF":
        return String(args[0] ?? "") === String(args[1] ?? "") ? "" : (args[0] ?? "");
      case "UPPER":
      case "UCASE":
        return String(args[0] ?? "").toUpperCase();
      case "LOWER":
      case "LCASE":
        return String(args[0] ?? "").toLowerCase();
      case "TRIM":
        return String(args[0] ?? "").trim();
      case "LENGTH":
      case "CHAR_LENGTH":
      case "LEN":
        return String(args[0] ?? "").length;
      case "CONCAT":
        return args.map(v => String(v ?? "")).join("");
      case "SUBSTR":
      case "SUBSTRING": {
        const s = String(args[0] ?? "");
        const start = Math.max(1, Number(args[1]) || 1) - 1;
        const len = args.length >= 3 ? Math.max(0, Number(args[2]) || 0) : s.length;
        return s.slice(start, start + len);
      }
      case "REPLACE":
        return String(args[0] ?? "").split(String(args[1] ?? "")).join(String(args[2] ?? ""));
      case "ROUND": {
        const n = toComparableNum(args[0]);
        const d = args.length >= 2 ? Math.max(0, Math.min(10, Math.trunc(Number(args[1]) || 0))) : 0;
        if (!Number.isFinite(n)) return "";
        const f = Math.pow(10, d);
        return Math.round(n * f) / f;
      }
      case "ABS": {
        const n = toComparableNum(args[0]);
        return Number.isFinite(n) ? Math.abs(n) : "";
      }
      case "CEIL":
      case "CEILING": {
        const n = toComparableNum(args[0]);
        return Number.isFinite(n) ? Math.ceil(n) : "";
      }
      case "FLOOR": {
        const n = toComparableNum(args[0]);
        return Number.isFinite(n) ? Math.floor(n) : "";
      }
      default:
        break;
    }
  }
  const ci = resolveColIndex(t, headers);
  return ci >= 0 ? (row[ci] ?? "") : "";
}

function parseSelectSpec(itemStr, headers) {
  const s = itemStr.trim();
  if (s === "*") return { kind: "star" };
  let expr = s;
  let alias = "";
  const asM = s.match(/^([\s\S]+?)\s+AS\s+(\[[^\]]+\]|`[^`]+`|"[^"]+"|[\w\u4e00-\u9fa5-]+)$/i);
  if (asM) {
    expr = asM[1].trim();
    alias = unquoteIdent(asM[2]);
  }
  const aggM = expr.match(/^(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(DISTINCT\s+)?([\s\S]+?)\s*\)$/i);
  if (aggM) {
    const fn = aggM[1].toUpperCase();
    const distinct = !!aggM[2];
    const arg = aggM[3].trim();
    const colIdx = arg === "*" ? -1 : resolveColIndex(arg, headers);
    return {
      kind: "agg",
      fn,
      distinct,
      arg,
      colIdx,
      rawExpr: `${fn}(${distinct ? "DISTINCT " : ""}${arg})`,
      label: alias || `${fn}(${arg})`
    };
  }
  const colIdx = resolveColIndex(expr, headers);
  if (colIdx < 0 && (/^[A-Za-z_]+\s*\([\s\S]*\)$/.test(expr) || (expr.startsWith("'") && expr.endsWith("'")) || /^[+-]?\d+(?:\.\d+)?$/.test(expr))) {
    return {
      kind: "scalar",
      colIdx: -1,
      expr,
      rawExpr: expr,
      label: alias || expr,
      evalRow: (row) => evalSqlScalarTerm(expr, row, headers)
    };
  }
  return {
    kind: "col",
    colIdx,
    expr,
    rawExpr: expr,
    label: alias || (colIdx >= 0 ? headers[colIdx] : unquoteIdent(expr))
  };
}

function evalAggSpecOnBucket(spec, bucket) {
  if (spec.fn === "COUNT") {
    if (spec.arg === "*") return bucket.length;
    const vals = [];
    for (let i = 0; i < bucket.length; i++) {
      const v = spec.colIdx >= 0 ? bucket[i][spec.colIdx] : undefined;
      if (v !== "" && v != null) vals.push(v);
    }
    return spec.distinct ? new Set(vals.map(String)).size : vals.length;
  }
  let countNum = 0, sum = 0, minNum = Infinity, maxNum = -Infinity;
  let minStr = null, maxStr = null;
  const seenDistinct = spec.distinct ? new Set() : null;
  for (let i = 0; i < bucket.length; i++) {
    const rawVal = spec.colIdx >= 0 ? bucket[i][spec.colIdx] : undefined;
    if (rawVal === "" || rawVal == null) continue;
    if (seenDistinct) {
      const k = String(rawVal);
      if (seenDistinct.has(k)) continue;
      seenDistinct.add(k);
    }
    const n = toComparableNum(rawVal);
    if (Number.isFinite(n)) {
      countNum++;
      sum += n;
      if (n < minNum) minNum = n;
      if (n > maxNum) maxNum = n;
    } else if (spec.fn === "MIN" || spec.fn === "MAX") {
      const sv = String(rawVal);
      if (minStr === null || sv < minStr) minStr = sv;
      if (maxStr === null || sv > maxStr) maxStr = sv;
    }
  }
  if (spec.fn === "SUM") return countNum === 0 ? 0 : Math.round(sum * 10000) / 10000;
  if (spec.fn === "AVG") return countNum === 0 ? 0 : Math.round((sum / countNum) * 10000) / 10000;
  if (spec.fn === "MIN") return countNum > 0 ? minNum : (minStr ?? "");
  if (spec.fn === "MAX") return countNum > 0 ? maxNum : (maxStr ?? "");
  return "";
}

function parseTopLevelSelectQuery(clean) {
  const tokens = tokenizeSql(clean);
  let i = 0;
  const skipWs = () => { while (i < tokens.length && (tokens[i].type === "ws" || tokens[i].type === "comment")) i++; };
  skipWs();
  if (i >= tokens.length || (tokens[i].upper || tokens[i].value.toUpperCase()) !== "SELECT") return null;
  i++;
  skipWs();
  let isDistinct = false;
  if (i < tokens.length && (tokens[i].upper || tokens[i].value.toUpperCase()) === "DISTINCT") {
    isDistinct = true;
    i++;
    skipWs();
  }

  const clauses = { select: [], from: [], where: [], groupBy: [], having: [], orderBy: [], limit: [] };
  let curClause = "select";
  let depth = 0;

  while (i < tokens.length) {
    const t = tokens[i];
    if (t.type === "punct" && t.value === "(") {
      depth++;
      clauses[curClause].push(t.value);
      i++;
      continue;
    }
    if (t.type === "punct" && t.value === ")") {
      depth = Math.max(0, depth - 1);
      clauses[curClause].push(t.value);
      i++;
      continue;
    }
    if (depth === 0 && t.type === "kw") {
      const up = t.upper || t.value.toUpperCase();
      let nextIdx = i + 1;
      while (nextIdx < tokens.length && (tokens[nextIdx].type === "ws" || tokens[nextIdx].type === "comment")) nextIdx++;
      const nextUp = nextIdx < tokens.length ? (tokens[nextIdx].upper || tokens[nextIdx].value.toUpperCase()) : "";

      if (up === "FROM" && curClause === "select") { curClause = "from"; i++; continue; }
      if (up === "WHERE" && (curClause === "select" || curClause === "from")) { curClause = "where"; i++; continue; }
      if (up === "GROUP" && nextUp === "BY" && ["select", "from", "where"].includes(curClause)) {
        curClause = "groupBy"; i = nextIdx + 1; continue;
      }
      if (up === "HAVING" && ["select", "from", "where", "groupBy"].includes(curClause)) {
        curClause = "having"; i++; continue;
      }
      if (up === "ORDER" && nextUp === "BY" && ["select", "from", "where", "groupBy", "having"].includes(curClause)) {
        curClause = "orderBy"; i = nextIdx + 1; continue;
      }
      if (up === "LIMIT" && curClause !== "limit") {
        curClause = "limit"; i++; continue;
      }
    }
    clauses[curClause].push(t.value);
    i++;
  }

  const selectListRaw = clauses.select.join("").trim();
  if (!selectListRaw) return null;

  let fromName = "";
  const fromRaw = clauses.from.join("").trim();
  if (fromRaw) {
    const fm = fromRaw.match(/^(\[[^\]]+\]|`[^`]+`|"[^"]+"|[\w\u4e00-\u9fa5.-]+)/);
    if (fm) fromName = unquoteIdent(fm[1]).trim();
  }

  let limitNum = 500;
  let offsetNum = 0;
  const limitRaw = clauses.limit.join("").trim();
  if (limitRaw) {
    const lm = limitRaw.match(/^(\d+)(?:\s*(?:OFFSET|,)\s*(\d+))?$/i);
    if (!lm) return null;
    if (limitRaw.includes(",") && !/OFFSET/i.test(limitRaw)) {
      offsetNum = parseInt(lm[1], 10);
      limitNum = parseInt(lm[2], 10);
    } else {
      limitNum = parseInt(lm[1], 10);
      offsetNum = lm[2] !== undefined ? parseInt(lm[2], 10) : 0;
    }
  }

  return {
    isDistinct,
    selectListRaw,
    fromName,
    whereRaw: clauses.where.join("").trim(),
    groupByRaw: clauses.groupBy.join("").trim(),
    havingRaw: clauses.having.join("").trim(),
    orderByRaw: clauses.orderBy.join("").trim(),
    limitNum,
    offsetNum
  };
}

export function extractSheetRowsForSql(sheet) {
  if (!sheet) return { headers: [], rows: [], totalRows: 0 };
  if (sheet.isBig && Array.isArray(sheet.bigRows)) {
    const total = sheet.bigRows.length;
    const headerLine = sheet.bigRows[0] || "";
    const headers = headerLine ? headerLine.split("\x1f") : (sheet.headerValues || []);
    const edits = sheet.edits || {};
    const rows = [];
    for (let r = 1; r < total; r++) {
      const line = sheet.bigRows[r] || "";
      const vals = line ? line.split("\x1f") : [];
      for (let c = 0; c < headers.length; c++) {
        const ek = `${r},${c}`;
        if (Object.prototype.hasOwnProperty.call(edits, ek)) vals[c] = edits[ek];
      }
      rows.push(vals);
    }
    return { headers, rows, totalRows: rows.length };
  }

  let maxR = 0, maxC = 0;
  for (const k of Object.keys(sheet.cells || {})) {
    const [r, c] = k.split(",").map(Number);
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  const headers = [];
  for (let c = 0; c <= maxC; c++) {
    const hCell = sheet.cells[`0,${c}`];
    const hTxt = String(hCell?.value ?? hCell?.raw ?? "").trim();
    headers.push(hTxt || `列${c + 1}`);
  }
  const rows = [];
  for (let r = 1; r <= maxR; r++) {
    const arr = [];
    let nonEmpty = false;
    for (let c = 0; c <= maxC; c++) {
      const cell = sheet.cells[`${r},${c}`];
      const v = cell ? (cell.value ?? cell.raw ?? "") : "";
      if (v !== "" && v != null) nonEmpty = true;
      arr.push(v);
    }
    if (nonEmpty) rows.push(arr);
  }
  return { headers, rows, totalRows: rows.length };
}

export function executeSqlOnSheets(sqlQuery, sheets, activeSheetIdx = 0) {
  const t0 = typeof performance !== "undefined" ? performance.now() : Date.now();
  const clean = stripSqlComments(sqlQuery).replace(/;\s*$/, "").trim();
  if (!clean) throw new Error("请输入 SQL 查询语句");

  // SHOW TABLES
  if (/^SHOW\s+TABLES\b/i.test(clean)) {
    const rows = (sheets || []).map((s, idx) => [String(idx + 1), s.name || `Sheet${idx + 1}`, s.isBig ? String(s.totalRows || 0) : String(Object.keys(s.cells || {}).length)]);
    return {
      columns: ["序号", "工作表名", "数据规模"],
      rows,
      scannedRows: rows.length,
      matchedRows: rows.length,
      elapsedMs: Math.max(0.1, (typeof performance !== "undefined" ? performance.now() : Date.now()) - t0)
    };
  }

  // DESCRIBE [table]
  const descM = clean.match(/^(?:DESCRIBE|DESC)\s*(.*)$/i);
  if (descM) {
    const targetName = unquoteIdent(descM[1] || "").toLowerCase();
    const targetSheet = targetName
      ? (sheets.find(s => (s.name || "").toLowerCase() === targetName) || sheets[activeSheetIdx])
      : sheets[activeSheetIdx];
    const { headers, rows } = extractSheetRowsForSql(targetSheet);
    const outRows = headers.map((h, idx) => {
      const sample = rows.slice(0, 5).map(r => r[idx]).find(v => v !== "" && v != null) ?? "";
      const isNum = Number.isFinite(toComparableNum(sample));
      return [String(idx + 1), h, isNum ? "NUMBER" : "TEXT", String(sample).slice(0, 40)];
    });
    return {
      columns: ["列号", "字段名", "推断类型", "示例值"],
      rows: outRows,
      scannedRows: rows.length,
      matchedRows: outRows.length,
      elapsedMs: Math.max(0.1, (typeof performance !== "undefined" ? performance.now() : Date.now()) - t0)
    };
  }

  const parsedQuery = parseTopLevelSelectQuery(clean);
  if (!parsedQuery) {
    throw new Error("目前表格 SQL 引擎支持 SELECT / WHERE / GROUP BY / ORDER BY / LIMIT / DESCRIBE / SHOW TABLES 查询");
  }

  const {
    isDistinct,
    selectListRaw,
    fromName,
    whereRaw,
    groupByRaw,
    havingRaw,
    orderByRaw,
    limitNum,
    offsetNum
  } = parsedQuery;

  let targetSheet = sheets[activeSheetIdx] || sheets[0];
  if (fromName && !["data", "sheet", "t", "table", "current"].includes(fromName.toLowerCase())) {
    const found = sheets.find(s => (s.name || "").toLowerCase() === fromName.toLowerCase());
    if (found) targetSheet = found;
  }

  const { headers, rows } = extractSheetRowsForSql(targetSheet);
  const whereFn = compileWherePredicate(whereRaw, headers);
  const filtered = [];
  for (let i = 0; i < rows.length; i++) {
    if (whereFn(rows[i])) filtered.push(rows[i]);
  }

  const rawSpecs = splitTopLevel(selectListRaw, ",").map(s => parseSelectSpec(s, headers));
  const hasAgg = rawSpecs.some(s => s.kind === "agg") || !!groupByRaw;

  let outColumns = [];
  let outRows = [];

  if (hasAgg) {
    const groupCols = groupByRaw ? splitTopLevel(groupByRaw, ",").map(g => resolveColIndex(g, headers)) : [];
    const groups = new Map();
    for (const r of filtered) {
      const gKey = groupCols.length > 0 ? groupCols.map(ci => String(ci >= 0 ? (r[ci] ?? "") : "")).join("\x1f") : "__ALL__";
      let bucket = groups.get(gKey);
      if (!bucket) { bucket = []; groups.set(gKey, bucket); }
      bucket.push(r);
    }
    if (groups.size === 0 && groupCols.length === 0) {
      groups.set("__ALL__", []);
    }

    // Collect any extra aggregate expressions referenced in HAVING that weren't in SELECT
    const extraHavingSpecs = [];
    if (havingRaw) {
      const aggMatches = havingRaw.matchAll(/\b(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(?:DISTINCT\s+)?[^)]+\)/gi);
      for (const m of aggMatches) {
        const exprTxt = m[0].trim();
        const norm = exprTxt.replace(/\s+/g, "").toLowerCase();
        const exists = rawSpecs.some(sp =>
          sp.label.replace(/\s+/g, "").toLowerCase() === norm
          || (sp.rawExpr || "").replace(/\s+/g, "").toLowerCase() === norm
        ) || extraHavingSpecs.some(sp => (sp.rawExpr || "").replace(/\s+/g, "").toLowerCase() === norm);
        if (!exists) extraHavingSpecs.push(parseSelectSpec(exprTxt, headers));
      }
    }

    outColumns = rawSpecs.map(s => s.kind === "star" ? "*" : s.label);
    const havingHeaders = [
      ...rawSpecs.map(s => s.kind === "star" ? "*" : s.label),
      ...rawSpecs.map(s => s.rawExpr || s.label),
      ...extraHavingSpecs.map(s => s.rawExpr || s.label)
    ];
    const havingFn = havingRaw ? compileWherePredicate(havingRaw, havingHeaders) : null;

    for (const bucket of groups.values()) {
      const sampleRow = bucket[0] || [];
      const rowOut = rawSpecs.map(spec => {
        if (spec.kind === "col") return spec.colIdx >= 0 ? (sampleRow[spec.colIdx] ?? "") : "";
        if (spec.kind === "scalar") return spec.evalRow(sampleRow);
        if (spec.kind === "agg") return evalAggSpecOnBucket(spec, bucket);
        return "";
      });
      if (havingFn) {
        const extraVals = extraHavingSpecs.map(spec => evalAggSpecOnBucket(spec, bucket));
        const augRow = [...rowOut, ...rowOut, ...extraVals];
        if (!havingFn(augRow)) continue;
      }
      outRows.push(rowOut);
    }
  } else {
    const expandedSpecs = [];
    for (const sp of rawSpecs) {
      if (sp.kind === "star") {
        headers.forEach((h, idx) => expandedSpecs.push({ kind: "col", colIdx: idx, label: h }));
      } else {
        expandedSpecs.push(sp);
      }
    }
    outColumns = expandedSpecs.map(s => s.label);
    outRows = filtered.map(r => expandedSpecs.map(s => {
      if (s.kind === "scalar") return s.evalRow(r);
      return s.colIdx >= 0 ? (r[s.colIdx] ?? "") : "";
    }));
  }

  if (isDistinct) {
    const seen = new Set();
    outRows = outRows.filter(r => {
      const key = r.map(x => String(x ?? "")).join("\x1f");
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  }

  if (orderByRaw) {
    const orders = splitTopLevel(orderByRaw, ",").map(part => {
      const m = part.match(/^([\s\S]+?)(?:\s+(ASC|DESC))?$/i);
      const colName = (m?.[1] || part).trim();
      const desc = (m?.[2] || "ASC").toUpperCase() === "DESC";
      let idx = -1;
      if (/^\d+$/.test(colName)) {
        const posIdx = parseInt(colName, 10) - 1;
        if (posIdx >= 0 && posIdx < outColumns.length) idx = posIdx;
      }
      if (idx < 0) idx = resolveColIndex(colName, outColumns);
      if (idx < 0 && hasAgg) {
        const norm = colName.replace(/\s+/g, "").toLowerCase();
        idx = rawSpecs.findIndex(sp => (sp.rawExpr || "").replace(/\s+/g, "").toLowerCase() === norm);
      }
      if (idx < 0) idx = resolveColIndex(colName, headers);
      return { idx, desc };
    });
    outRows.sort((a, b) => {
      for (const ord of orders) {
        if (ord.idx < 0) continue;
        const av = a[ord.idx] ?? "";
        const bv = b[ord.idx] ?? "";
        const an = toComparableNum(av), bn = toComparableNum(bv);
        let cmp = 0;
        if (Number.isFinite(an) && Number.isFinite(bn)) cmp = an - bn;
        else cmp = String(av).localeCompare(String(bv), "zh-CN");
        if (cmp !== 0) return ord.desc ? -cmp : cmp;
      }
      return 0;
    });
  }

  const matchedRows = outRows.length;
  const pagedRows = outRows.slice(offsetNum, offsetNum + Math.max(1, limitNum));
  const elapsedMs = Math.max(0.1, (typeof performance !== "undefined" ? performance.now() : Date.now()) - t0);

  return {
    columns: outColumns,
    rows: pagedRows,
    scannedRows: rows.length,
    matchedRows,
    truncated: matchedRows > offsetNum + pagedRows.length,
    elapsedMs
  };
}
