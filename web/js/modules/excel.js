/* ==========================================================================
   AirOffice (轻氧办公) — AirSheet: Zero-Distortion Spreadsheet & Formula Engine
   46 Functions · Smart 18-Digit ID & Product-Code 'E' Shield · Zero Date Hijack
   Silent Auto-Close Parentheses · Isolated Undo/Redo · 1-Click Freeze & AutoFit
   Pure-Values Matrix Paste · Unmerge & Fill · Live Linked SVG Charts · Pivot
   ========================================================================== */

import {
  colIndexToLetter,
  letterToColIndex,
  exportXlsx,
  importXlsxBuffer,
  exportCsv,
  parseCsv,
  indexLargeDelimitedFile,
  readDelimitedPage,
  buildPdfBinary,
  buildRasterizedTextPages,
  triggerDownload,
  saveFileSmart,
  escapeXml
} from "../core/codecs.js";
import { importOdsBuffer, jsonToSheetCells } from "../core/formats.js";
import { executeSqlOnSheets, formatSqlText } from "../core/sql.js";
import {
  formatExcelNumber,
  parseOoxmlTheme,
  ooxmlColorLuminance,
  resolveOfficeFontCss,
  buildOfficeFontOptionsHtml,
  buildOfficeFontSizeOptionsHtml
} from "../core/ooxml_common.js";
import { parseXlsxStylesXml } from "../core/ooxml_excel.js";
import { showToast, openModal } from "../core/vault.js";

/* ---------- 1. Smart Long-Number, 18-Digit ID & '123E45' SKU Shield ---------- */
export function isProtectedLongId(raw) {
  const s = String(raw ?? "").trim();
  if (!s || s.startsWith("=")) return false;
  if (s.startsWith("'")) return true;
  // 18-digit Chinese ID (with optional trailing X/x)
  if (/^\d{17}[\dXx]$/.test(s)) return true;
  // 12+ digit bank card / waybill / serial number
  if (/^\d{12,}$/.test(s)) return true;
  // Leading zero codes like 00782 (not 0.xxx)
  if (/^0\d+$/.test(s)) return true;
  // Solves r/excel top rant: Product IDs like "123E45" or "88e04" without explicit '+'/'-' sign or decimal!
  if (/^\d+[Ee]\d+$/.test(s)) return true;
  return false;
}

export function autoBalanceFormulaParens(raw) {
  const s = String(raw ?? "");
  if (!s.startsWith("=")) return s;
  let depth = 0;
  let inStr = false;
  for (let i = 0; i < s.length; i++) {
    if (s[i] === '"') inStr = !inStr;
    else if (!inStr && s[i] === "(") depth++;
    else if (!inStr && s[i] === ")") depth = Math.max(0, depth - 1);
  }
  return depth > 0 ? s + ")".repeat(depth) : s;
}

export function parseLiteralCellValue(raw) {
  const s = String(raw ?? "");
  if (s === "") return "";
  if (s.startsWith("'")) return s.slice(1);
  if (isProtectedLongId(s)) return s; // Never convert to IEEE-754 float!
  // Zero Date Hijack: keep "3-5" or "1/2" strictly as text!
  if (/^\d{1,2}[-/]\d{1,2}$/.test(s.trim())) return s.trim();
  if (/^[+-]?\d+(\.\d+)?$/.test(s.trim())) return Number(s.trim());
  return s;
}

/* ---------- 2. High-Speed Pure-JS 46-Function Formula Engine ---------- */
export function parseCellRef(refStr) {
  const m = String(refStr).trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (!m) return null;
  return { r: Number(m[2]) - 1, c: letterToColIndex(m[1]) };
}

export function expandRangeCoords(rangeStr) {
  const parts = String(rangeStr).trim().split(":");
  if (parts.length !== 2) return [];
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1]);
  if (!a || !b) return [];
  const r1 = Math.min(a.r, b.r), r2 = Math.max(a.r, b.r);
  const c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
  const coords = [];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) coords.push({ r, c });
  }
  return coords;
}

function toNum(v) {
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  if (v === "" || v == null) return 0;
  if (isProtectedLongId(v)) return NaN;
  const n = Number(v);
  return Number.isFinite(n) ? n : NaN;
}

function matchesCriteria(val, criteria) {
  const critStr = String(criteria ?? "").trim();
  const opMatch = critStr.match(/^(>=|<=|<>|>|<|=)(.*)$/);
  if (opMatch) {
    const [, op, rhsRaw] = opMatch;
    const rhsTrim = rhsRaw.trim();
    const lv = Number(val), rv = Number(rhsTrim);
    const bothNum = !isProtectedLongId(val) && !isProtectedLongId(rhsTrim) && Number.isFinite(lv) && Number.isFinite(rv) && rhsTrim !== "";
    if (op === ">") return bothNum ? lv > rv : String(val) > rhsTrim;
    if (op === "<") return bothNum ? lv < rv : String(val) < rhsTrim;
    if (op === ">=") return bothNum ? lv >= rv : String(val) >= rhsTrim;
    if (op === "<=") return bothNum ? lv <= rv : String(val) <= rhsTrim;
    if (op === "<>") return bothNum ? lv !== rv : String(val) !== rhsTrim;
    if (op === "=") return bothNum ? lv === rv : String(val) === rhsTrim;
  }
  const lv = Number(val), rv = Number(critStr);
  if (!isProtectedLongId(val) && !isProtectedLongId(critStr) && critStr !== "" && Number.isFinite(lv) && Number.isFinite(rv)) {
    return lv === rv;
  }
  return String(val ?? "").toLowerCase() === critStr.toLowerCase();
}

export function recalcSheetCells(cells) {
  const memo = new Map();
  const visiting = new Set();
  const diagnostics = [];

  const getVal = (r, c) => {
    const key = `${r},${c}`;
    if (memo.has(key)) return memo.get(key);
    const cell = cells[key];
    if (!cell || cell.raw === "" || cell.raw == null) return "";
    const raw = autoBalanceFormulaParens(String(cell.raw));
    if (!raw.startsWith("=")) {
      const lit = parseLiteralCellValue(raw);
      cell.value = lit;
      cell.isIdShield = isProtectedLongId(raw);
      cell.errorHint = "";
      memo.set(key, lit);
      return lit;
    }

    if (visiting.has(key)) {
      cell.value = "#CYCLE!";
      cell.errorHint = `单元格 ${colIndexToLetter(c)}${r + 1} 存在循环引用`;
      diagnostics.push(cell.errorHint);
      return "#CYCLE!";
    }

    visiting.add(key);
    try {
      const val = evalExpr(raw.slice(1).trim(), getVal, { r, c });
      // Preserve Excel pre-computed cachedValue if formula uses an external/cross-sheet/exotic construct
      if (typeof val === "string" && val.startsWith("#") && cell.cachedValue !== undefined && !String(cell.cachedValue).startsWith("#")) {
        cell.value = cell.cachedValue;
        cell.isIdShield = false;
        cell.errorHint = "";
        memo.set(key, cell.cachedValue);
        return cell.cachedValue;
      }
      cell.value = val;
      cell.isIdShield = false;
      cell.errorHint = typeof val === "string" && val.startsWith("#") ? `公式诊断 (${colIndexToLetter(c)}${r + 1}): 请检查参数范围或除零` : "";
      memo.set(key, val);
      return val;
    } catch (err) {
      if (cell.cachedValue !== undefined) {
        cell.value = cell.cachedValue;
        cell.isIdShield = false;
        cell.errorHint = "";
        memo.set(key, cell.cachedValue);
        return cell.cachedValue;
      }
      cell.value = "#ERR!";
      cell.errorHint = `${colIndexToLetter(c)}${r + 1}: ${err.message || "语法错误"}`;
      diagnostics.push(cell.errorHint);
      memo.set(key, "#ERR!");
      return "#ERR!";
    } finally {
      visiting.delete(key);
    }
  };

  for (const key of Object.keys(cells)) {
    const [r, c] = key.split(",").map(Number);
    getVal(r, c);
  }
  return diagnostics;
}

function tokenizeFormula(expr) {
  const tokens = [];
  let i = 0;
  while (i < expr.length) {
    const ch = expr[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let str = "";
      i++;
      while (i < expr.length) {
        if (expr[i] === '"' && expr[i + 1] === '"') { str += '"'; i += 2; }
        else if (expr[i] === '"') { i++; break; }
        else { str += expr[i++]; }
      }
      tokens.push({ type: "STR", value: str });
      continue;
    }
    const two = expr.slice(i, i + 2);
    if (["<=", ">=", "<>"].includes(two)) {
      tokens.push({ type: "OP", value: two });
      i += 2;
      continue;
    }
    if ("+-*/^&=<>(),".includes(ch)) {
      tokens.push({ type: "(),:".includes(ch) ? ch : "OP", value: ch });
      i++;
      continue;
    }
    if (ch === "%") {
      tokens.push({ type: "PERCENT", value: "%" });
      i++;
      continue;
    }
    const numMatch = expr.slice(i).match(/^\d+(\.\d+)?(?![A-Za-z])/);
    if (numMatch) {
      tokens.push({ type: "NUM", value: Number(numMatch[0]) });
      i += numMatch[0].length;
      continue;
    }
    const idMatch = expr.slice(i).match(/^\$?[A-Za-z_][A-Za-z0-9_.$:]*/);
    if (idMatch) {
      const word = idMatch[0];
      tokens.push({ type: word.includes(":") ? "RANGE" : "IDENT", value: word });
      i += word.length;
      continue;
    }
    throw new Error(`无法识别的符号 '${ch}'`);
  }
  return tokens;
}

export function evalExpr(exprStr, getVal, curCoord = { r: 0, c: 0 }) {
  const tokens = tokenizeFormula(exprStr);
  let pos = 0;
  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  const resolveRange2D = (rangeTokenVal) => {
    const [p1, p2] = rangeTokenVal.split(":");
    const a = parseCellRef(p1);
    const b = parseCellRef(p2);
    if (!a || !b) return [];
    const r1 = Math.min(a.r, b.r), r2 = Math.max(a.r, b.r);
    const c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
    const grid = [];
    for (let r = r1; r <= r2; r++) {
      const row = [];
      for (let c = c1; c <= c2; c++) row.push(getVal(r, c));
      grid.push(row);
    }
    return grid;
  };

  const flattenArgs = (rawArgs) => {
    const flat = [];
    for (const a of rawArgs) {
      if (Array.isArray(a)) {
        for (const r of a) {
          if (Array.isArray(r)) flat.push(...r);
          else flat.push(r);
        }
      } else {
        flat.push(a);
      }
    }
    return flat;
  };

  const numericValues = (rawArgs) =>
    flattenArgs(rawArgs)
      .filter(v => v !== "" && v !== null && v !== undefined && typeof v !== "boolean")
      .map(v => Number(v))
      .filter(n => Number.isFinite(n));

  function parseComparison() {
    let left = parseConcat();
    while (peek() && peek().type === "OP" && ["=", "<>", "<", ">", "<=", ">="].includes(peek().value)) {
      const op = consume().value;
      const right = parseConcat();
      const ln = Number(left), rn = Number(right);
      const cmpNum = left !== "" && right !== "" && Number.isFinite(ln) && Number.isFinite(rn) && !isProtectedLongId(left) && !isProtectedLongId(right);
      if (op === "=") left = cmpNum ? ln === rn : String(left) === String(right);
      else if (op === "<>") left = cmpNum ? ln !== rn : String(left) !== String(right);
      else if (op === "<") left = cmpNum ? ln < rn : String(left) < String(right);
      else if (op === ">") left = cmpNum ? ln > rn : String(left) > String(right);
      else if (op === "<=") left = cmpNum ? ln <= rn : String(left) <= String(right);
      else if (op === ">=") left = cmpNum ? ln >= rn : String(left) >= String(right);
    }
    return left;
  }

  function parseConcat() {
    let left = parseAddSub();
    while (peek() && peek().type === "OP" && peek().value === "&") {
      consume();
      const right = parseAddSub();
      left = String(left ?? "") + String(right ?? "");
    }
    return left;
  }

  function parseAddSub() {
    let left = parseMulDiv();
    while (peek() && peek().type === "OP" && (peek().value === "+" || peek().value === "-")) {
      const op = consume().value;
      const right = parseMulDiv();
      const a = toNum(left), b = toNum(right);
      if (Number.isNaN(a) || Number.isNaN(b)) return "#VALUE!";
      left = op === "+" ? a + b : a - b;
    }
    return left;
  }

  function parseMulDiv() {
    let left = parsePower();
    while (peek() && peek().type === "OP" && (peek().value === "*" || peek().value === "/")) {
      const op = consume().value;
      const right = parsePower();
      const a = toNum(left), b = toNum(right);
      if (Number.isNaN(a) || Number.isNaN(b)) return "#VALUE!";
      if (op === "/") {
        if (b === 0) return "#DIV/0!";
        left = a / b;
      } else {
        left = a * b;
      }
    }
    return left;
  }

  function parsePower() {
    let left = parseUnary();
    while (peek() && peek().type === "OP" && peek().value === "^") {
      consume();
      const right = parseUnary();
      left = Math.pow(toNum(left), toNum(right));
    }
    return left;
  }

  function parseUnary() {
    if (peek() && peek().type === "OP" && (peek().value === "-" || peek().value === "+")) {
      const op = consume().value;
      const v = toNum(parseUnary());
      return op === "-" ? -v : v;
    }
    let val = parsePrimary();
    while (peek() && peek().type === "PERCENT") {
      consume();
      val = toNum(val) / 100;
    }
    return val;
  }

  function parsePrimary() {
    const tk = peek();
    if (!tk) return 0;
    if (tk.type === "NUM") { consume(); return tk.value; }
    if (tk.type === "STR") { consume(); return tk.value; }
    if (tk.type === "RANGE") { consume(); return resolveRange2D(tk.value); }
    if (tk.type === "(") {
      consume();
      const v = parseComparison();
      if (peek() && peek().type === ")") consume();
      return v;
    }
    if (tk.type === "IDENT") {
      consume();
      const upper = tk.value.toUpperCase();
      if (upper === "TRUE") return true;
      if (upper === "FALSE") return false;

      if (peek() && peek().type === "(") {
        consume();
        if (upper === "IF") {
          const cond = parseComparison();
          if (peek()?.type === ",") consume();
          const tVal = parseComparison();
          let fVal = false;
          if (peek()?.type === ",") { consume(); fVal = parseComparison(); }
          if (peek()?.type === ")") consume();
          return Boolean(cond && cond !== 0) ? tVal : fVal;
        }
        if (upper === "IFERROR") {
          const v = parseComparison();
          if (peek()?.type === ",") consume();
          const fallback = parseComparison();
          if (peek()?.type === ")") consume();
          return (typeof v === "string" && v.startsWith("#")) || Number.isNaN(v) ? fallback : v;
        }

        const args = [];
        if (peek() && peek().type !== ")") {
          args.push(parseComparison());
          while (peek() && peek().type === ",") {
            consume();
            args.push(parseComparison());
          }
        }
        if (peek() && peek().type === ")") consume();
        return invokeExcelFunction(upper, args, curCoord);
      }

      const ref = parseCellRef(tk.value);
      if (ref) return getVal(ref.r, ref.c);
      return "#NAME?";
    }
    throw new Error("表达式不完整");
  }

  function invokeExcelFunction(fn, args, coord) {
    switch (fn) {
      case "SUM": return numericValues(args).reduce((a, b) => a + b, 0);
      case "AVERAGE":
      case "AVG": {
        const nums = numericValues(args);
        return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
      }
      case "COUNT": return numericValues(args).length;
      case "COUNTA": return flattenArgs(args).filter(v => v !== "" && v != null).length;
      case "MIN": { const nums = numericValues(args); return nums.length ? Math.min(...nums) : 0; }
      case "MAX": { const nums = numericValues(args); return nums.length ? Math.max(...nums) : 0; }
      case "MEDIAN": {
        const nums = numericValues(args).sort((a, b) => a - b);
        if (!nums.length) return 0;
        const mid = Math.floor(nums.length / 2);
        return nums.length % 2 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
      }
      case "PRODUCT": return numericValues(args).reduce((a, b) => a * b, 1);
      case "ROUND": { const n = toNum(args[0]), d = args.length > 1 ? toNum(args[1]) : 0, f = Math.pow(10, d); return Math.round((n + Number.EPSILON) * f) / f; }
      case "ROUNDUP": { const n = toNum(args[0]), d = args.length > 1 ? toNum(args[1]) : 0, f = Math.pow(10, d); return (n >= 0 ? Math.ceil(n * f) : Math.floor(n * f)) / f; }
      case "ROUNDDOWN":
      case "INT": { const n = toNum(args[0]), d = args.length > 1 ? toNum(args[1]) : 0, f = Math.pow(10, d); return Math.trunc(n * f) / f; }
      case "ABS": return Math.abs(toNum(args[0]));
      case "SQRT": return toNum(args[0]) < 0 ? "#NUM!" : Math.sqrt(toNum(args[0]));
      case "POWER": return Math.pow(toNum(args[0]), toNum(args[1]));
      case "MOD": return toNum(args[1]) === 0 ? "#DIV/0!" : (toNum(args[0]) % toNum(args[1]));
      case "PI": return Math.PI;
      case "RAND": return Math.round(Math.random() * 10000) / 10000;
      case "AND": return flattenArgs(args).every(v => Boolean(v && v !== 0));
      case "OR": return flattenArgs(args).some(v => Boolean(v && v !== 0));
      case "NOT": return !Boolean(args[0] && args[0] !== 0);
      case "IFS": { for (let i = 0; i + 1 < args.length; i += 2) { if (args[i]) return args[i + 1]; } return "#N/A"; }
      case "COUNTIF": return flattenArgs([args[0]]).filter(v => matchesCriteria(v, args[1])).length;
      case "SUMIF": {
        const rangeVals = flattenArgs([args[0]]);
        const sumVals = args.length >= 3 ? flattenArgs([args[2]]) : rangeVals;
        let total = 0;
        for (let i = 0; i < rangeVals.length; i++) {
          if (matchesCriteria(rangeVals[i], args[1])) { const n = Number(sumVals[i]); if (Number.isFinite(n)) total += n; }
        }
        return total;
      }
      case "AVERAGEIF": {
        const rangeVals = flattenArgs([args[0]]);
        const sumVals = args.length >= 3 ? flattenArgs([args[2]]) : rangeVals;
        let total = 0, cnt = 0;
        for (let i = 0; i < rangeVals.length; i++) {
          if (matchesCriteria(rangeVals[i], args[1])) { const n = Number(sumVals[i]); if (Number.isFinite(n)) { total += n; cnt++; } }
        }
        return cnt ? total / cnt : 0;
      }
      case "VLOOKUP": {
        const key = args[0], grid = Array.isArray(args[1]) ? args[1] : [[args[1]]], colIdx = Math.max(1, toNum(args[2])) - 1;
        for (const row of grid) {
          if (String(row[0] ?? "").toLowerCase() === String(key ?? "").toLowerCase()) return row[colIdx] !== undefined ? row[colIdx] : "#REF!";
        }
        return "#N/A";
      }
      case "XLOOKUP": {
        const key = args[0], lookupArr = flattenArgs([args[1]]), returnArr = flattenArgs([args[2]]), notFound = args.length >= 4 ? args[3] : "#N/A";
        for (let i = 0; i < lookupArr.length; i++) {
          if (String(lookupArr[i] ?? "").toLowerCase() === String(key ?? "").toLowerCase()) return returnArr[i] !== undefined ? returnArr[i] : notFound;
        }
        return notFound;
      }
      case "INDEX": {
        const grid = Array.isArray(args[0]) ? args[0] : [[args[0]]];
        return grid[Math.max(1, toNum(args[1] ?? 1)) - 1]?.[Math.max(1, toNum(args[2] ?? 1)) - 1] ?? "#REF!";
      }
      case "MATCH": {
        const key = args[0], arr = flattenArgs([args[1]]);
        for (let i = 0; i < arr.length; i++) { if (String(arr[i]).toLowerCase() === String(key).toLowerCase()) return i + 1; }
        return "#N/A";
      }
      case "CONCAT":
      case "CONCATENATE": return flattenArgs(args).map(v => String(v ?? "")).join("");
      case "LEFT": return String(args[0] ?? "").slice(0, args.length > 1 ? toNum(args[1]) : 1);
      case "RIGHT": { const s = String(args[0] ?? ""), len = args.length > 1 ? toNum(args[1]) : 1; return len <= 0 ? "" : s.slice(-len); }
      case "MID": { const s = String(args[0] ?? ""), start = Math.max(1, toNum(args[1])) - 1, len = toNum(args[2]); return s.slice(start, start + len); }
      case "LEN": return String(args[0] ?? "").length;
      case "TRIM": return String(args[0] ?? "").trim().replace(/\s+/g, " ");
      case "UPPER": return String(args[0] ?? "").toUpperCase();
      case "LOWER": return String(args[0] ?? "").toLowerCase();
      case "PROPER": return String(args[0] ?? "").toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
      case "SUBSTITUTE": return String(args[0] ?? "").split(String(args[1] ?? "")).join(String(args[2] ?? ""));
      case "TODAY": return new Date().toISOString().slice(0, 10);
      case "NOW": return new Date().toISOString().replace("T", " ").slice(0, 19);
      case "YEAR": return new Date(String(args[0])).getFullYear() || 2026;
      case "MONTH": return (new Date(String(args[0])).getMonth() + 1) || 12;
      case "DAY": return new Date(String(args[0])).getDate() || 13;
      case "ROW": return coord.r + 1;
      case "COLUMN": return coord.c + 1;
      case "PMT": {
        const rate = toNum(args[0]), nper = toNum(args[1]), pv = toNum(args[2]);
        if (rate === 0) return -(pv / nper);
        return -(pv * rate * Math.pow(1 + rate, nper)) / (Math.pow(1 + rate, nper) - 1);
      }
      case "NPV": {
        const rate = toNum(args[0]), cfs = numericValues(args.slice(1));
        return cfs.reduce((acc, cf, idx) => acc + cf / Math.pow(1 + rate, idx + 1), 0);
      }
      case "RANK": {
        const target = toNum(args[0]), list = numericValues([args[1]]).sort((a, b) => b - a);
        const idx = list.indexOf(target);
        return idx === -1 ? "#N/A" : idx + 1;
      }
      case "IFERROR": {
        const v = args[0];
        return (typeof v === "string" && v.startsWith("#")) ? (args[1] ?? "") : v;
      }
      case "IFNA": {
        const v = args[0];
        return v === "#N/A" ? (args[1] ?? "") : v;
      }
      case "SUMIFS": {
        const sumVals = flattenArgs([args[0]]);
        let total = 0;
        const pairs = [];
        for (let i = 1; i + 1 < args.length; i += 2) {
          pairs.push([flattenArgs([args[i]]), args[i + 1]]);
        }
        for (let idx = 0; idx < sumVals.length; idx++) {
          if (pairs.every(([rng, crit]) => matchesCriteria(rng[idx], crit))) {
            const n = Number(sumVals[idx]);
            if (Number.isFinite(n)) total += n;
          }
        }
        return total;
      }
      case "COUNTIFS": {
        const pairs = [];
        for (let i = 0; i + 1 < args.length; i += 2) {
          pairs.push([flattenArgs([args[i]]), args[i + 1]]);
        }
        if (pairs.length === 0) return 0;
        const len = pairs[0][0].length;
        let cnt = 0;
        for (let idx = 0; idx < len; idx++) {
          if (pairs.every(([rng, crit]) => matchesCriteria(rng[idx], crit))) cnt++;
        }
        return cnt;
      }
      case "SUBTOTAL": {
        const code = toNum(args[0]) % 100;
        const nums = numericValues(args.slice(1));
        if (code === 1) return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
        if (code === 2) return nums.length;
        if (code === 3) return flattenArgs(args.slice(1)).filter(v => v !== "" && v != null).length;
        if (code === 4) return nums.length ? Math.max(...nums) : 0;
        if (code === 5) return nums.length ? Math.min(...nums) : 0;
        if (code === 9) return nums.reduce((a, b) => a + b, 0);
        return nums.reduce((a, b) => a + b, 0);
      }
      default: return `#NAME?(${fn})`;
    }
  }

  return parseComparison();
}

/* ---------- 3. Interactive AirSheet Studio Controller ---------- */
export const ExcelStudio = {
  ROWS: 32,
  COLS: 12,
  MIN_ROWS: 32,
  MIN_COLS: 12,
  PAGE_ROWS: 150,
  pageStartRow: 0,
  _filterTimer: null,
  _bigPageCache: null,
  _bigPageLRU: new Map(),
  _bigPageReqSeq: 0,
  _pagerScrubRaf: 0,
  _lastSqlResult: null,
  state: {
    title: "未命名轻氧表格",
    activeSheetIdx: 0,
    activeCell: { r: 1, c: 1 },
    selection: { r1: 1, c1: 1, r2: 1, c2: 1 },
    filterQuery: "",
    dataBarsCol: -1,
    heatScaleCol: -1,
    freezeHeader: true,
    freezeFirstCol: false,
    purePasteOnly: true,
    colWidths: {},
    showChart: false,
    chartType: "bar",
    chartRange: "A2:B7",
    chartTitle: "实时数据联动图表",
    sheets: [
      { name: "主数据表", merges: [], cells: {} }
    ]
  },

  undoStack: [],
  redoStack: [],
  isSelecting: false,
  editingCoord: null,
  onChangeCallback: null,

  init(onChange) {
    this.onChangeCallback = onChange;
    this.tableEl = document.getElementById("excel-grid-table");
    this.pagerEl = document.getElementById("excel-pager-bar");
    this.formulaInput = document.getElementById("excel-formula-input");
    this.coordBox = document.getElementById("excel-coord-box");
    this.diagPill = document.getElementById("excel-diag-pill");
    this.sheetTabsEl = document.getElementById("excel-sheet-tabs");
    this.chartPanel = document.getElementById("excel-chart-panel");
    this.chartSvgWrap = document.getElementById("excel-chart-svg-wrap");
    this.sqlPanelEl = document.getElementById("excel-sql-panel");

    this.bindGridDelegation();
    this.bindToolbar();
    this.bindSqlConsole();
    this.recalcAndRender();
  },

  bindGridDelegation() {
    if (!this.tableEl) return;
    this.tableEl.addEventListener("mousedown", (e) => {
      // Fix UX loophole: click column header (A/B/C) selects entire visible column!
      const colHdr = e.target.closest("th[data-col-hdr]");
      if (colHdr) {
        const c = Number(colHdr.getAttribute("data-col-hdr"));
        const maxR = Math.min(this.ROWS - 1, this.pageStartRow + this.PAGE_ROWS - 1);
        this.state.activeCell = { r: this.pageStartRow, c };
        this.state.selection = { r1: this.pageStartRow, c1: c, r2: maxR, c2: c };
        this.highlightSelectionInDom();
        this.updateFormulaBarAndStats();
        return;
      }
      // Fix UX loophole: click row header (1/2/3) selects entire row!
      const rowHdr = e.target.closest("th[data-row-hdr]");
      if (rowHdr) {
        const r = Number(rowHdr.getAttribute("data-row-hdr"));
        this.state.activeCell = { r, c: 0 };
        this.state.selection = { r1: r, c1: 0, r2: r, c2: this.COLS - 1 };
        this.highlightSelectionInDom();
        this.updateFormulaBarAndStats();
        return;
      }

      const td = e.target.closest("td[data-r]");
      if (!td) return;
      const r = Number(td.getAttribute("data-r"));
      const c = Number(td.getAttribute("data-c"));
      if (this.editingCoord && (this.editingCoord.r !== r || this.editingCoord.c !== c)) {
        this.commitInlineEdit();
      }
      this.isSelecting = true;
      this.state.activeCell = { r, c };
      this.state.selection = { r1: r, c1: c, r2: r, c2: c };
      this.highlightSelectionInDom();
      this.updateFormulaBarAndStats();
    });
    this.tableEl.addEventListener("mouseover", (e) => {
      if (!this.isSelecting) return;
      const td = e.target.closest("td[data-r]");
      if (!td) return;
      const r = Number(td.getAttribute("data-r"));
      const c = Number(td.getAttribute("data-c"));
      if (this.state.selection.r2 === r && this.state.selection.c2 === c) return;
      this.state.selection.r2 = r;
      this.state.selection.c2 = c;
      this.highlightSelectionInDom();
      this.updateFormulaBarAndStats();
    });
    this.tableEl.addEventListener("dblclick", (e) => {
      const td = e.target.closest("td[data-r]");
      if (!td) return;
      this.startInlineEdit(Number(td.getAttribute("data-r")), Number(td.getAttribute("data-c")));
    });
  },

  isBigSheet(sheet = this.currentSheet()) {
    return !!sheet?.isBig;
  },

  isLargeSheetMode() {
    return this.isBigSheet();
  },

  getCellRawForSheet(sheet, r, c) {
    if (!sheet) return "";
    if (!sheet.isBig) return sheet.cells?.[`${r},${c}`]?.raw ?? "";
    const editKey = `${r},${c}`;
    if (sheet.edits && Object.prototype.hasOwnProperty.call(sheet.edits, editKey)) {
      return sheet.edits[editKey];
    }
    if (this._bigPageCache?.rowMap?.has(r)) {
      const rowVals = this._bigPageCache.rowMap.get(r);
      return rowVals?.[c] ?? "";
    }
    if (r === 0 && Array.isArray(sheet.headerValues)) {
      return sheet.headerValues[c] ?? "";
    }
    if (Array.isArray(sheet.bigRows) && r >= 0 && r < sheet.bigRows.length) {
      const line = sheet.bigRows[r];
      return line ? (line.split("\x1f")[c] ?? "").replace(/\x1e/g, "\n") : "";
    }
    return "";
  },

  syncSheetDimensions() {
    const sheet = this.currentSheet();
    if (this.isBigSheet(sheet)) {
      this.ROWS = Math.max(this.MIN_ROWS, Number(sheet.totalRows) || 0);
      this.COLS = Math.max(this.MIN_COLS, Math.min(100, Number(sheet.totalCols) || this.MIN_COLS));
      const maxStart = Math.max(0, Math.floor((this.ROWS - 1) / this.PAGE_ROWS) * this.PAGE_ROWS);
      if (this.pageStartRow > maxStart) this.pageStartRow = maxStart;
      if (this.pageStartRow < 0) this.pageStartRow = 0;
      return;
    }
    let maxR = -1;
    let maxC = -1;
    const keys = Object.keys(sheet.cells || {});
    for (let i = 0; i < keys.length; i++) {
      const k = keys[i];
      const comma = k.indexOf(",");
      if (comma <= 0) continue;
      const r = Number(k.slice(0, comma));
      const c = Number(k.slice(comma + 1));
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
    }
    this.ROWS = Math.max(this.MIN_ROWS, maxR + 5);
    this.COLS = Math.max(this.MIN_COLS, Math.min(100, maxC + 2));
    const maxStart = Math.max(0, Math.floor((this.ROWS - 1) / this.PAGE_ROWS) * this.PAGE_ROWS);
    if (this.pageStartRow > maxStart) this.pageStartRow = maxStart;
    if (this.pageStartRow < 0) this.pageStartRow = 0;
  },

  currentSheet() {
    return this.state.sheets[this.state.activeSheetIdx] || this.state.sheets[0];
  },

  pushUndoSnapshot() {
    if (this.isBigSheet()) return;
    const cellCount = Object.keys(this.currentSheet()?.cells || {}).length;
    if (cellCount > 10_000) return; // Skip heavy deep-JSON snapshot on huge sheets to guarantee zero lag
    const snap = JSON.stringify(this.state.sheets);
    if (this.undoStack[this.undoStack.length - 1] !== snap) {
      this.undoStack.push(snap);
      if (this.undoStack.length > 40) this.undoStack.shift();
      this.redoStack = [];
    }
  },

  undo() {
    if (this.undoStack.length === 0) {
      showToast("已回到最早编辑步骤", "i");
      return;
    }
    this.redoStack.push(JSON.stringify(this.state.sheets));
    this.state.sheets = JSON.parse(this.undoStack.pop());
    this.recalcAndRender();
    showToast("已撤销上一步表格编辑（独立历史栈，绝不跨表误撤！）");
    this.notifyChanged();
  },

  redo() {
    if (this.redoStack.length === 0) {
      showToast("没有可重做的操作", "i");
      return;
    }
    this.undoStack.push(JSON.stringify(this.state.sheets));
    this.state.sheets = JSON.parse(this.redoStack.pop());
    this.recalcAndRender();
    showToast("已重做表格操作");
    this.notifyChanged();
  },

  bindToolbar() {
    if (this.formulaInput) {
      this.formulaInput.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          const { r, c } = this.state.activeCell;
          const balanced = autoBalanceFormulaParens(this.formulaInput.value);
          const didAutoClose = balanced !== this.formulaInput.value;
          this.setCellRaw(r, c, balanced);
          if (didAutoClose) showToast("已静默自动补全公式缺失的右括号（零烦人报错音！）");
          this.moveActiveCell(1, 0);
        }
      });
      this.formulaInput.addEventListener("change", () => {
        const { r, c } = this.state.activeCell;
        this.setCellRaw(r, c, autoBalanceFormulaParens(this.formulaInput.value));
      });
    }

    // Undo / Redo buttons
    document.getElementById("excel-btn-undo")?.addEventListener("click", () => this.undo());
    document.getElementById("excel-btn-redo")?.addEventListener("click", () => this.redo());

    // NEW Pain-Point Killer: 1-Click Sticky Header & First-Col Freeze (Never freezes wrong row!)
    const freezeBtn = document.getElementById("excel-btn-freeze");
    if (freezeBtn) {
      freezeBtn.onclick = () => {
        if (!this.state.freezeHeader) {
          this.state.freezeHeader = true;
          this.state.freezeFirstCol = false;
          showToast("已锁定首行表头：向下滚动千行表头始终置顶可见！");
        } else if (!this.state.freezeFirstCol) {
          this.state.freezeFirstCol = true;
          showToast("已同时锁定「首行表头 + 首列维度」（不会再像传统冻结窗格那样冻错位置！）");
        } else {
          this.state.freezeHeader = false;
          this.state.freezeFirstCol = false;
          showToast("已解除表头与首列冻结");
        }
        freezeBtn.classList.toggle("active", this.state.freezeHeader || this.state.freezeFirstCol);
        this.renderGrid();
      };
    }

    // NEW Pain-Point Killer: 1-Click Auto-Fit All Columns (No more ### truncation!)
    document.getElementById("excel-btn-autofit")?.addEventListener("click", () => this.autoFitAllColumns());

    document.getElementById("excel-btn-unhide-all")?.addEventListener("click", () => {
      const sheet = this.currentSheet();
      if (!sheet) return;
      const hidC = Object.keys(sheet.hiddenCols || {}).filter(k => sheet.hiddenCols[k]).length;
      const hidR = Object.keys(sheet.hiddenRows || {}).filter(k => sheet.hiddenRows[k]).length;
      if (hidC === 0 && hidR === 0) {
        showToast("当前工作表没有隐藏的行或列");
        return;
      }
      sheet.hiddenCols = {};
      sheet.hiddenRows = {};
      this.renderGrid();
      this.notifyChanged();
      showToast(`已展开全部隐藏行列（${hidC} 列，${hidR} 行）`);
    });

    // NEW Pain-Point Killer: Pure-Values Paste Shield toggle
    const pasteBtn = document.getElementById("excel-btn-paste-values");
    if (pasteBtn) {
      pasteBtn.onclick = () => {
        this.state.purePasteOnly = !this.state.purePasteOnly;
        pasteBtn.classList.toggle("active", this.state.purePasteOnly);
        showToast(this.state.purePasteOnly
          ? "已开启「默认纯值粘贴」：从外部复制数据自动剥离丑陋边框与底色，且无视合并区大小限制！"
          : "已切换为保留源格式粘贴");
      };
    }

    document.querySelectorAll("[data-excel-quickfn]").forEach(btn => {
      btn.onclick = () => {
        const fn = btn.getAttribute("data-excel-quickfn");
        const { r1, c1, r2, c2 } = this.normalizedSelection();
        const rangeRef = `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
        const targetR = Math.min(this.ROWS - 1, r2 + 1);
        let formula = `=${fn}(${rangeRef})`;
        if (fn === "IF") formula = `=IF(${colIndexToLetter(c1)}${r1 + 1}>0,"达标","待跟进")`;
        else if (fn === "XLOOKUP") formula = `=XLOOKUP(${colIndexToLetter(c1)}${r1 + 1},A2:A6,B2:B6,"未匹配")`;
        else if (fn === "SUMIF") formula = `=SUMIF(${rangeRef},">0")`;
        else if (fn === "COUNTIF") formula = `=COUNTIF(${rangeRef},">0")`;
        this.setCellRaw(targetR, c1, formula);
        this.selectSingleCell(targetR, c1);
        showToast(`已在 ${colIndexToLetter(c1)}${targetR + 1} 生成 ${fn} 公式`);
      };
    });

    document.getElementById("excel-btn-bold")?.addEventListener("click", () => this.toggleSelectionProp("bold"));
    document.getElementById("excel-btn-italic")?.addEventListener("click", () => this.toggleSelectionProp("italic"));
    document.getElementById("excel-btn-wrap-text")?.addEventListener("click", () => this.toggleSelectionProp("wrap"));
    document.getElementById("excel-btn-borders")?.addEventListener("click", () => this.toggleSelectionProp("border"));
    document.getElementById("excel-btn-dec-inc")?.addEventListener("click", () => this.adjustDecimals(1));
    document.getElementById("excel-btn-dec-dec")?.addEventListener("click", () => this.adjustDecimals(-1));
    document.querySelectorAll("[data-excel-align]").forEach(btn => {
      btn.onclick = () => this.setSelectionProp("align", btn.getAttribute("data-excel-align"));
    });
    document.getElementById("excel-fg-color")?.addEventListener("input", (e) => this.setSelectionProp("color", e.target.value));
    document.getElementById("excel-bg-color")?.addEventListener("input", (e) => this.setSelectionProp("bg", e.target.value));

    const excelFontSel = document.getElementById("excel-font-select");
    if (excelFontSel) {
      excelFontSel.innerHTML = buildOfficeFontOptionsHtml("DengXian");
      excelFontSel.onchange = () => {
        this.setSelectionProp("fontFamily", excelFontSel.value);
        showToast(`单元格字体已设为：${excelFontSel.options[excelFontSel.selectedIndex]?.text || excelFontSel.value}`);
      };
    }
    const excelFsSel = document.getElementById("excel-fontsize-select");
    if (excelFsSel) {
      excelFsSel.innerHTML = buildOfficeFontSizeOptionsHtml(11, "num", false);
      excelFsSel.onchange = () => {
        const sz = Number(excelFsSel.value);
        if (Number.isFinite(sz) && sz >= 6) {
          this.setSelectionProp("fontSize", sz);
          showToast(`单元格字号已设为：${sz}pt`);
        }
      };
    }

    const fmtSel = document.getElementById("excel-numfmt-select");
    if (fmtSel) {
      fmtSel.onchange = () => {
        this.setSelectionProp("fmt", fmtSel.value);
        showToast(`单元格格式已设为：${fmtSel.options[fmtSel.selectedIndex].text}`);
      };
    }

    document.getElementById("excel-btn-ins-row")?.addEventListener("click", () => this.insertRowAtActive());
    document.getElementById("excel-btn-del-row")?.addEventListener("click", () => this.deleteActiveRow());
    document.getElementById("excel-btn-ins-col")?.addEventListener("click", () => this.insertColAtActive());
    document.getElementById("excel-btn-del-col")?.addEventListener("click", () => this.deleteActiveCol());
    document.getElementById("excel-btn-text-to-cols")?.addEventListener("click", () => this.openTextToColumnsModal());
    document.getElementById("excel-btn-transpose")?.addEventListener("click", () => this.transposeCurrentSheet());
    document.getElementById("excel-btn-fill-blanks")?.addEventListener("click", () => this.openFillBlanksModal());

    document.getElementById("excel-btn-parse-id")?.addEventListener("click", () => this.oneClickParseIdCards());
    document.getElementById("excel-btn-merge")?.addEventListener("click", () => this.mergeCurrentSelection());
    document.getElementById("excel-btn-unmerge-fill")?.addEventListener("click", () => this.unmergeAndAutoFillDown());

    document.getElementById("excel-btn-sort-asc")?.addEventListener("click", () => this.sortByActiveColumn(true));
    document.getElementById("excel-btn-sort-desc")?.addEventListener("click", () => this.sortByActiveColumn(false));
    document.getElementById("excel-btn-dedupe")?.addEventListener("click", () => this.deduplicateRows());
    document.getElementById("excel-btn-trim")?.addEventListener("click", () => this.cleanAllWhitespace());

    // Excel Cell-Level Find & Replace controls
    this.findState = { query: "", caseSensitive: false, exactMatch: false, matches: [], activeIdx: -1 };
    document.getElementById("excel-btn-find")?.addEventListener("click", () => {
      const bar = document.getElementById("excel-find-bar");
      if (bar?.classList.contains("open")) this.closeFindBar();
      else this.openFindBar({ showReplace: false });
    });
    document.getElementById("excel-find-toggle-replace")?.addEventListener("click", () => {
      const bar = document.getElementById("excel-find-bar");
      if (!bar) return;
      const expanded = bar.classList.toggle("show-replace");
      const btn = document.getElementById("excel-find-toggle-replace");
      if (btn) btn.textContent = expanded ? "▾ 替换" : "▸ 替换";
      if (expanded) document.getElementById("excel-replace-input")?.focus();
    });
    const xlFindInp = document.getElementById("excel-find-input");
    if (xlFindInp) {
      xlFindInp.addEventListener("input", () => {
        if (this._xlFindTimer) clearTimeout(this._xlFindTimer);
        this._xlFindTimer = setTimeout(() => this.runFind({ jump: true }), 90);
      });
      xlFindInp.addEventListener("keydown", (e) => {
        if (e.key === "Enter") { e.preventDefault(); this.navigateFind(e.shiftKey ? -1 : 1); }
        else if (e.key === "Escape") { e.preventDefault(); this.closeFindBar(); }
      });
    }
    document.getElementById("excel-replace-input")?.addEventListener("keydown", (e) => {
      if (e.key === "Enter") { e.preventDefault(); this.executeReplaceOne(); }
      else if (e.key === "Escape") { e.preventDefault(); this.closeFindBar(); }
    });
    document.getElementById("excel-find-prev")?.addEventListener("click", () => this.navigateFind(-1));
    document.getElementById("excel-find-next")?.addEventListener("click", () => this.navigateFind(1));
    document.getElementById("excel-find-case")?.addEventListener("click", (e) => {
      this.findState.caseSensitive = !this.findState.caseSensitive;
      e.currentTarget.classList.toggle("active", this.findState.caseSensitive);
      this.runFind({ jump: true });
    });
    document.getElementById("excel-find-exact")?.addEventListener("click", (e) => {
      this.findState.exactMatch = !this.findState.exactMatch;
      e.currentTarget.classList.toggle("active", this.findState.exactMatch);
      this.runFind({ jump: true });
    });
    document.getElementById("excel-replace-one")?.addEventListener("click", () => this.executeReplaceOne());
    document.getElementById("excel-replace-exec")?.addEventListener("click", () => this.executeReplaceAll());
    document.getElementById("excel-find-close")?.addEventListener("click", () => this.closeFindBar());

    const filterInput = document.getElementById("excel-filter-input");
    if (filterInput) {
      filterInput.oninput = () => {
        const apply = () => {
          this.state.filterQuery = filterInput.value.trim().toLowerCase();
          this.pageStartRow = 0;
          if (this.isBigSheet()) {
            this.fetchAndRenderBigPage();
          } else {
            this.renderGrid();
          }
        };
        if (this._filterTimer) clearTimeout(this._filterTimer);
        if (this.ROWS > this.PAGE_ROWS || this.isBigSheet()) {
          this._filterTimer = setTimeout(apply, this.isBigSheet() ? 220 : 140);
        } else {
          apply();
        }
      };
    }

    document.getElementById("excel-btn-databars")?.addEventListener("click", () => {
      const col = this.state.activeCell.c;
      const next = this.state.dataBarsCol === col ? -1 : col;
      this.state.dataBarsCol = next;
      const sheet = this.currentSheet();
      if (sheet) sheet.dataBarsCol = next;
      this.renderGrid();
      showToast(next === col ? `已为 ${colIndexToLetter(col)} 列开启视觉数据条` : "已关闭数据条");
    });

    document.getElementById("excel-btn-heatscale")?.addEventListener("click", () => {
      const col = this.state.activeCell.c;
      const next = this.state.heatScaleCol === col ? -1 : col;
      this.state.heatScaleCol = next;
      const sheet = this.currentSheet();
      if (sheet) sheet.heatScaleCol = next;
      this.renderGrid();
      showToast(next === col ? `已为 ${colIndexToLetter(col)} 列开启热力色阶` : "已关闭热力色阶");
    });

    document.getElementById("excel-btn-chart")?.addEventListener("click", () => {
      const { r1, c1, r2, c2 } = this.normalizedSelection();
      if (r2 > r1 && c2 >= c1) {
        this.state.chartRange = `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
      }
      this.state.showChart = !this.state.showChart;
      this.renderChart();
    });

    document.querySelectorAll("[data-chart-type]").forEach(btn => {
      btn.onclick = () => {
        this.state.chartType = btn.getAttribute("data-chart-type");
        document.querySelectorAll("[data-chart-type]").forEach(b => b.classList.toggle("active", b === btn));
        this.renderChart();
      };
    });

    document.getElementById("excel-btn-pivot")?.addEventListener("click", () => this.openInstantPivotModal());

    document.getElementById("excel-btn-add-sheet")?.addEventListener("click", () => {
      this.pushUndoSnapshot();
      const idx = this.state.sheets.length + 1;
      this.state.sheets.push({
        name: `工作表 ${idx}`,
        merges: [],
        cells: {
          "0,0": { raw: "项目维度", bold: true, bg: "#f2f5f3" },
          "0,1": { raw: "核心数值", bold: true, bg: "#f2f5f3" }
        }
      });
      this.state.activeSheetIdx = this.state.sheets.length - 1;
      this.pageStartRow = 0;
      this.recalcAndRender();
      showToast(`已新建工作表 ${idx}`);
    });

    document.getElementById("excel-export-xlsx")?.addEventListener("click", () => this.exportAsXlsx());
    document.getElementById("excel-export-csv")?.addEventListener("click", () => this.exportAsCsv());
    document.getElementById("excel-export-json")?.addEventListener("click", () => this.exportAsJson());
    document.getElementById("excel-export-pdf")?.addEventListener("click", () => this.exportAsPdf());

    // Multi-Cell Pure-Values Matrix Clipboard Paste — auto-expands dynamically for huge tables (zero 32-row truncation!)
    document.addEventListener("paste", (e) => {
      if (!document.getElementById("studio-excel")?.classList.contains("active")) return;
      if (this.editingCoord || ["INPUT", "TEXTAREA"].includes(document.activeElement?.tagName)) return;
      const text = e.clipboardData?.getData("text/plain");
      if (!text) return;
      e.preventDefault();
      this.pushUndoSnapshot();
      const lines = text.replace(/\r\n/g, "\n").replace(/\n$/, "").split("\n");
      const sheet = this.currentSheet();
      const { r: sr, c: sc } = this.state.activeCell;
      let count = 0;
      const MAX_COLS = 100;
      for (let dr = 0; dr < lines.length; dr++) {
        const cols = lines[dr].split("\t");
        const colLim = Math.min(cols.length, MAX_COLS - sc);
        for (let dc = 0; dc < colLim; dc++) {
          const tr = sr + dr;
          const tc = sc + dc;
          const key = `${tr},${tc}`;
          const prevCell = sheet.cells[key];
          const prev = this.state.purePasteOnly
            ? (prevCell ? { bold: prevCell.bold, bg: prevCell.bg } : {})
            : (prevCell || {});
          sheet.cells[key] = { ...prev, raw: cols[dc].trim() };
          count++;
        }
      }
      this.recalcAndRender();
      showToast(`已极速纯值粘贴 ${count.toLocaleString()} 个单元格（${lines.length.toLocaleString()} 行，已自动扩容并过滤外部脏格式）`);
      this.notifyChanged();
    });

    // Keyboard navigation + Cmd+C TSV copy + PageUp/PageDown smooth paging + Ctrl+Z / Ctrl+Y undo/redo
    document.addEventListener("keydown", (e) => {
      if (!document.getElementById("studio-excel")?.classList.contains("active")) return;
      if (this.editingCoord || ["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement?.tagName)) return;
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "c") {
        e.preventDefault();
        this.copySelectionToClipboard();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "z" && !e.shiftKey) {
        e.preventDefault();
        this.undo();
        return;
      }
      if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === "y" || (e.shiftKey && e.key.toLowerCase() === "z"))) {
        e.preventDefault();
        this.redo();
        return;
      }
      if (e.key === "PageDown") {
        if (this.ROWS > this.PAGE_ROWS) {
          e.preventDefault();
          this.stepPage(1);
        }
        return;
      }
      if (e.key === "PageUp") {
        if (this.ROWS > this.PAGE_ROWS) {
          e.preventDefault();
          this.stepPage(-1);
        }
        return;
      }
      if (e.key === "ArrowDown") { e.preventDefault(); this.moveActiveCell(1, 0); }
      else if (e.key === "ArrowUp") { e.preventDefault(); this.moveActiveCell(-1, 0); }
      else if (e.key === "ArrowRight" || e.key === "Tab") { e.preventDefault(); this.moveActiveCell(0, 1); }
      else if (e.key === "ArrowLeft") { e.preventDefault(); this.moveActiveCell(0, -1); }
      else if (e.key === "Delete" || e.key === "Backspace") {
        e.preventDefault();
        this.clearSelectionValues();
      } else if (e.key === "Enter") {
        e.preventDefault();
        this.startInlineEdit(this.state.activeCell.r, this.state.activeCell.c);
      }
    });

    document.addEventListener("mouseup", () => { this.isSelecting = false; });
  },

  copySelectionToClipboard() {
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const rowLim = Math.min(r2, r1 + 2000);
    const lines = [];
    for (let r = r1; r <= rowLim; r++) {
      const vals = [];
      for (let c = c1; c <= c2; c++) {
        if (this.isBigSheet(sheet)) {
          vals.push(this.getCellRawForSheet(sheet, r, c));
        } else {
          const cell = sheet.cells[`${r},${c}`];
          vals.push(cell ? String(cell.value ?? cell.raw ?? "") : "");
        }
      }
      lines.push(vals.join("\t"));
    }
    const tsv = lines.join("\n");
    if (typeof window !== "undefined") window.__lastCopiedTsv = tsv;
    if (navigator.clipboard?.writeText) {
      navigator.clipboard.writeText(tsv).catch(() => {});
    }
    const cellCount = (rowLim - r1 + 1) * (c2 - c1 + 1);
    showToast(`已复制 ${cellCount} 个单元格 (TSV 格式)`);
  },

  stepPage(delta) {
    const total = this.isBigSheet()
      ? (this._bigPageCache?.totalLogicalRows ?? this.ROWS)
      : this.ROWS;
    if (total <= this.PAGE_ROWS) return;
    const totalPages = Math.max(1, Math.ceil(total / this.PAGE_ROWS));
    const maxStart = (totalPages - 1) * this.PAGE_ROWS;
    const next = Math.max(0, Math.min(maxStart, this.pageStartRow + delta * this.PAGE_ROWS));
    if (next !== this.pageStartRow) {
      this.pageStartRow = next;
      if (this.isBigSheet()) this.fetchAndRenderBigPage();
      else this.renderGrid();
      this.tableEl?.parentElement?.scrollTo({ top: 0 });
    }
  },

  autoFitAllColumns() {
    const sheet = this.currentSheet();
    const widths = {};
    const sampleLimit = Math.min(this.ROWS, 500);
    for (let c = 0; c < this.COLS; c++) {
      let maxVisualChars = 6;
      for (let r = 0; r < sampleLimit; r++) {
        const cell = sheet.cells[`${r},${c}`];
        const disp = this.formatDisplayValue(cell);
        if (!disp) continue;
        const cjk = (disp.match(/[\u4e00-\u9fa5]/g) || []).length;
        const visualLen = disp.length + cjk * 0.85 + (cell?.isIdShield ? 4 : 0);
        if (visualLen > maxVisualChars) maxVisualChars = visualLen;
      }
      widths[c] = Math.min(280, Math.max(88, Math.round(maxVisualChars * 8.4 + 22)));
    }
    this.state.colWidths = widths;
    this.renderGrid();
    showToast("已一键自适应全部列宽：长数字与长标题完整展开，彻底消灭 ### 截断！");
  },

  normalizedSelection() {
    const { r1, c1, r2, c2 } = this.state.selection;
    return { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) };
  },

  selectSingleCell(r, c) {
    this.state.activeCell = { r, c };
    this.state.selection = { r1: r, c1: c, r2: r, c2: c };
    this.updateFormulaBarAndStats();
    this.highlightSelectionInDom();
  },

  moveActiveCell(dr, dc) {
    const sheet = this.currentSheet();
    const hiddenRows = sheet?.hiddenRows || {};
    const hiddenCols = sheet?.hiddenCols || {};
    let nr = this.state.activeCell.r + dr;
    let nc = this.state.activeCell.c + dc;
    if (dr !== 0) {
      const step = dr > 0 ? 1 : -1;
      while (nr >= 0 && nr < this.ROWS && hiddenRows[nr]) nr += step;
    }
    if (dc !== 0) {
      const step = dc > 0 ? 1 : -1;
      while (nc >= 0 && nc < this.COLS && hiddenCols[nc]) nc += step;
    }
    nr = Math.max(0, Math.min(this.ROWS - 1, nr));
    nc = Math.max(0, Math.min(this.COLS - 1, nc));
    if (hiddenRows[nr]) nr = this.state.activeCell.r;
    if (hiddenCols[nc]) nc = this.state.activeCell.c;
    if (this.ROWS > this.PAGE_ROWS) {
      const targetPageStart = Math.floor(nr / this.PAGE_ROWS) * this.PAGE_ROWS;
      if (targetPageStart !== this.pageStartRow) {
        this.pageStartRow = targetPageStart;
        this.state.activeCell = { r: nr, c: nc };
        this.state.selection = { r1: nr, c1: nc, r2: nr, c2: nc };
        if (this.isBigSheet()) {
          this.fetchAndRenderBigPage();
        } else {
          this.renderGrid();
          this.updateFormulaBarAndStats();
        }
        return;
      }
    }
    this.selectSingleCell(nr, nc);
  },

  setCellRaw(r, c, rawVal) {
    const sheet = this.currentSheet();
    const valStr = autoBalanceFormulaParens(String(rawVal ?? ""));
    if (this.isBigSheet(sheet)) {
      sheet.edits = sheet.edits || {};
      sheet.edits[`${r},${c}`] = valStr;
      this._bigPageLRU.clear();
      if (r === 0 && Array.isArray(sheet.headerValues)) sheet.headerValues[c] = valStr;
      if (this._bigPageCache?.rowMap?.has(r)) {
        const arr = this._bigPageCache.rowMap.get(r);
        arr[c] = valStr;
      }
      if (sheet.remoteSessionId) {
        fetch("/api/bigsheet/edit", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            sessionId: sheet.remoteSessionId,
            sheetIdx: sheet.remoteSheetIdx ?? this.state.activeSheetIdx,
            row: r,
            col: c,
            value: valStr
          })
        }).catch(() => {});
      }
      this.renderGrid();
      this.updateFormulaBarAndStats();
      return;
    }
    this.pushUndoSnapshot();
    const key = `${r},${c}`;
    const existing = { ...(sheet.cells[key] || {}) };
    delete existing.cachedValue;
    delete existing.richRuns;
    sheet.cells[key] = { ...existing, raw: valStr };
    this.recalcAndRender();
    if (isProtectedLongId(rawVal)) {
      showToast("已自动启用「智能编码精度护盾」：18 位身份证与含 E 编码原样保存，绝不变科学计数法！");
    }
    this.notifyChanged();
  },

  toggleSelectionProp(prop) {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const first = sheet.cells[`${r1},${c1}`] || {};
    const nextVal = !first[prop];
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const nextCell = { ...(sheet.cells[k] || { raw: "" }), [prop]: nextVal };
        if (prop === "bold" || prop === "italic" || prop === "underline" || prop === "strike") {
          delete nextCell.richRuns;
        }
        sheet.cells[k] = nextCell;
      }
    }
    this.renderGrid();
    this.notifyChanged();
  },

  setSelectionProp(prop, val) {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        sheet.cells[k] = { ...(sheet.cells[k] || { raw: "" }), [prop]: val };
      }
    }
    this.recalcAndRender();
    this.notifyChanged();
  },

  clearSelectionValues() {
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    if (this.isBigSheet(sheet)) {
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) this.setCellRaw(r, c, "");
      }
      return;
    }
    this.pushUndoSnapshot();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        if (sheet.cells[`${r},${c}`]) sheet.cells[`${r},${c}`].raw = "";
      }
    }
    this.recalcAndRender();
    this.notifyChanged();
  },

  oneClickParseIdCards() {
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    let idCol = -1;
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (/^\d{17}[\dXx]$/.test(String(cell?.raw || "").trim())) {
        idCol = Number(k.split(",")[1]);
        break;
      }
    }
    if (idCol < 0) {
      idCol = this.state.activeCell.c;
      sheet.cells[`0,${idCol}`] = { raw: "18位身份证号", bold: true };
      sheet.cells[`1,${idCol}`] = { raw: "31010419940816252X" };
      sheet.cells[`2,${idCol}`] = { raw: "110108199211053819" };
    }

    let outCol = Math.min(this.COLS - 3, idCol + 1);
    for (let c = idCol + 1; c <= this.COLS - 3; c++) {
      if (!sheet.cells[`0,${c}`]?.raw) { outCol = c; break; }
    }

    sheet.cells[`0,${outCol}`] = { raw: "出生日期(解析)", bold: true, bg: "#eef6f2" };
    sheet.cells[`0,${outCol + 1}`] = { raw: "年龄", bold: true, bg: "#eef6f2" };
    sheet.cells[`0,${outCol + 2}`] = { raw: "性别", bold: true, bg: "#eef6f2" };

    let parsedCount = 0;
    for (let r = 1; r < this.ROWS; r++) {
      const s = String(sheet.cells[`${r},${idCol}`]?.raw || "").trim();
      if (/^\d{17}[\dXx]$/.test(s)) {
        const yyyy = s.slice(6, 10), mm = s.slice(10, 12), dd = s.slice(12, 14);
        const genderCode = Number(s[16]);
        sheet.cells[`${r},${outCol}`] = { raw: `${yyyy}-${mm}-${dd}` };
        sheet.cells[`${r},${outCol + 1}`] = { raw: String(2026 - Number(yyyy)) };
        sheet.cells[`${r},${outCol + 2}`] = { raw: genderCode % 2 === 1 ? "男" : "女" };
        parsedCount++;
      }
    }
    this.recalcAndRender();
    showToast(`已一键解析 ${parsedCount} 条身份证号（自动提取出生日期、年龄与性别，免写复杂公式！）`);
    this.notifyChanged();
  },

  mergeCurrentSelection() {
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    if (r1 === r2 && c1 === c2) {
      showToast("请拖动框选至少 2 个单元格进行合并", "i");
      return;
    }
    this.pushUndoSnapshot();
    sheet.merges = (sheet.merges || []).filter(m => !(m.r1 === r1 && m.c1 === c1));
    sheet.merges.push({ r1, c1, r2, c2 });
    this.renderGrid();
    showToast("已合并单元格（随时可点击「拆解合并并填充」恢复可排序状态）");
    this.notifyChanged();
  },

  unmergeAndAutoFillDown() {
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const merges = sheet.merges || [];
    if (merges.length === 0) {
      const col = this.state.activeCell.c;
      let filled = 0, lastVal = "";
      for (let r = 1; r < this.ROWS; r++) {
        const cur = sheet.cells[`${r},${col}`]?.raw || "";
        const neighbor = sheet.cells[`${r},${Math.min(this.COLS - 1, col + 1)}`]?.raw || "";
        if (cur) lastVal = cur;
        else if (!cur && neighbor && lastVal) {
          sheet.cells[`${r},${col}`] = { raw: lastVal };
          filled++;
        }
      }
      this.recalcAndRender();
      showToast(filled > 0 ? `已自动向下填充 ${filled} 个分组空白单元格` : "当前无合并单元格阻塞，可自由排序与筛选");
      return;
    }

    let count = 0;
    for (const m of merges) {
      const topVal = sheet.cells[`${m.r1},${m.c1}`]?.raw ?? "";
      for (let r = m.r1; r <= m.r2; r++) {
        for (let c = m.c1; c <= m.c2; c++) {
          sheet.cells[`${r},${c}`] = { ...(sheet.cells[`${r},${c}`] || {}), raw: topVal };
          count++;
        }
      }
    }
    sheet.merges = [];
    this.recalcAndRender();
    showToast(`已拆解全部合并单元格并自动填充 ${count} 格数据，排序与透视畅通无阻！`);
    this.notifyChanged();
  },

  sortByActiveColumn(asc = true) {
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const sortCol = this.state.activeCell.c;
    const dataRowIndices = [];
    for (let r = 1; r < this.ROWS; r++) {
      let hasData = false, isSummaryRow = false;
      for (let c = 0; c < this.COLS; c++) {
        const raw = String(sheet.cells[`${r},${c}`]?.raw || "");
        if (raw) hasData = true;
        if (/^=(SUM|AVERAGE|COUNTA|COUNTIF|SUMIF)\(/i.test(raw)) isSummaryRow = true;
      }
      if (hasData && !isSummaryRow) dataRowIndices.push(r);
    }
    if (dataRowIndices.length <= 1) return;

    const snapshots = dataRowIndices.map(r => {
      const rowCells = {};
      for (let c = 0; c < this.COLS; c++) {
        if (sheet.cells[`${r},${c}`]) rowCells[c] = { ...sheet.cells[`${r},${c}`] };
      }
      return { sortVal: sheet.cells[`${r},${sortCol}`]?.value ?? "", rowCells };
    });

    snapshots.sort((a, b) => {
      const na = Number(a.sortVal), nb = Number(b.sortVal);
      const bothNum = a.sortVal !== "" && b.sortVal !== "" && Number.isFinite(na) && Number.isFinite(nb) && !isProtectedLongId(a.sortVal);
      const cmp = bothNum ? (na - nb) : String(a.sortVal).localeCompare(String(b.sortVal), "zh-CN");
      return asc ? cmp : -cmp;
    });

    dataRowIndices.forEach((targetR, idx) => {
      for (let c = 0; c < this.COLS; c++) delete sheet.cells[`${targetR},${c}`];
      for (const [cStr, cellObj] of Object.entries(snapshots[idx].rowCells)) {
        sheet.cells[`${targetR},${cStr}`] = cellObj;
      }
    });

    this.recalcAndRender();
    showToast(`已按 ${colIndexToLetter(sortCol)} 列完成${asc ? "升序 (A→Z)" : "降序 (Z→A)"}排列`);
    this.notifyChanged();
  },

  deduplicateRows() {
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const seen = new Set();
    let removed = 0;
    const keptRows = [];
    for (let r = 0; r < this.ROWS; r++) {
      const sigParts = [];
      let nonEmpty = false;
      for (let c = 0; c < this.COLS; c++) {
        const v = String(sheet.cells[`${r},${c}`]?.raw || "").trim();
        if (v) nonEmpty = true;
        sigParts.push(v);
      }
      if (!nonEmpty) continue;
      const sig = sigParts.join("\x1F");
      if (r > 0 && seen.has(sig)) removed++;
      else {
        seen.add(sig);
        const rowCopy = {};
        for (let c = 0; c < this.COLS; c++) {
          if (sheet.cells[`${r},${c}`]) rowCopy[c] = sheet.cells[`${r},${c}`];
        }
        keptRows.push(rowCopy);
      }
    }
    sheet.cells = {};
    keptRows.forEach((rowObj, rIdx) => {
      for (const [cStr, cell] of Object.entries(rowObj)) sheet.cells[`${rIdx},${cStr}`] = cell;
    });
    this.recalcAndRender();
    showToast(removed > 0 ? `已一键剔除 ${removed} 行重复记录` : "扫描完成：当前数据表无重复行");
  },

  cleanAllWhitespace() {
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    let cleaned = 0;
    for (const cell of Object.values(sheet.cells)) {
      if (cell && typeof cell.raw === "string" && !cell.raw.startsWith("=")) {
        const trimmed = cell.raw.replace(/[\u200B-\u200D\uFEFF]/g, "").trim();
        if (trimmed !== cell.raw) {
          cell.raw = trimmed;
          cleaned++;
        }
      }
    }
    this.recalcAndRender();
    showToast(`已清洗 ${cleaned} 处首尾隐藏空格与零宽字符（VLOOKUP/XLOOKUP 不再因隐形空格报错！）`);
  },

  openInstantPivotModal() {
    const sheet = this.currentSheet();
    let catCol = 0, valCol = 1;
    for (let c = 0; c < this.COLS; c++) {
      const sample = sheet.cells[`1,${c}`]?.value;
      if (typeof sample === "string" && sample && !isProtectedLongId(sample)) catCol = c;
      if (typeof sample === "number" && Number.isFinite(sample)) valCol = c;
    }
    const groups = new Map();
    for (let r = 1; r < this.ROWS; r++) {
      const rawFormula = String(sheet.cells[`${r},${valCol}`]?.raw || "");
      if (/^=SUM\(/i.test(rawFormula)) continue;
      const cat = String(sheet.cells[`${r},${catCol}`]?.value ?? "").trim();
      const num = Number(sheet.cells[`${r},${valCol}`]?.value);
      if (!cat || !Number.isFinite(num)) continue;
      const g = groups.get(cat) || { count: 0, sum: 0 };
      g.count++;
      g.sum += num;
      groups.set(cat, g);
    }

    const catHeader = sheet.cells[`0,${catCol}`]?.value || `${colIndexToLetter(catCol)}列`;
    const valHeader = sheet.cells[`0,${valCol}`]?.value || `${colIndexToLetter(valCol)}列`;
    const rowsHtml = Array.from(groups.entries()).map(([k, g]) => `
      <tr>
        <td style="padding:7px 10px;border-bottom:1px solid var(--border-hairline);font-weight:500;">${escapeXml(k)}</td>
        <td style="padding:7px 10px;border-bottom:1px solid var(--border-hairline);text-align:right;font-family:var(--font-mono);">${g.count}</td>
        <td style="padding:7px 10px;border-bottom:1px solid var(--border-hairline);text-align:right;font-family:var(--font-mono);font-weight:600;">${g.sum.toLocaleString("zh-CN", { maximumFractionDigits: 2 })}</td>
        <td style="padding:7px 10px;border-bottom:1px solid var(--border-hairline);text-align:right;font-family:var(--font-mono);">${(g.sum / g.count).toLocaleString("zh-CN", { maximumFractionDigits: 2 })}</td>
      </tr>
    `).join("") || `<tr><td colspan="4" style="padding:14px;text-align:center;color:var(--ink-tertiary);">暂无可聚合的分类与数值列</td></tr>`;

    openModal({
      title: `一键数据透视汇总（按「${catHeader}」统计「${valHeader}」 · 直接生成普通数值表免 GETPIVOTDATA 烦恼）`,
      bodyHtml: `<table style="width:100%;border-collapse:collapse;font-size:12.5px;">
        <thead><tr style="background:var(--bg-subtle);">
          <th style="padding:8px 10px;text-align:left;">维度 (${escapeXml(String(catHeader))})</th>
          <th style="padding:8px 10px;text-align:right;">计数</th>
          <th style="padding:8px 10px;text-align:right;">求和汇总</th>
          <th style="padding:8px 10px;text-align:right;">均值</th>
        </tr></thead>
        <tbody>${rowsHtml}</tbody>
      </table>`,
      confirmText: "插入为新透视工作表",
      onConfirm: () => {
        if (groups.size === 0) return;
        this.pushUndoSnapshot();
        const pCells = {
          "0,0": { raw: String(catHeader), bold: true, bg: "#eef6f2" },
          "0,1": { raw: "记录数", bold: true, bg: "#eef6f2" },
          "0,2": { raw: `${valHeader}(求和)`, bold: true, bg: "#eef6f2" },
          "0,3": { raw: `${valHeader}(均值)`, bold: true, bg: "#eef6f2" }
        };
        Array.from(groups.entries()).forEach(([k, g], i) => {
          const r = i + 1;
          pCells[`${r},0`] = { raw: k };
          pCells[`${r},1`] = { raw: String(g.count) };
          pCells[`${r},2`] = { raw: String(Math.round(g.sum * 100) / 100) };
          pCells[`${r},3`] = { raw: String(Math.round((g.sum / g.count) * 100) / 100) };
        });
        this.state.sheets.push({ name: "透视汇总表", merges: [], cells: pCells });
        this.state.activeSheetIdx = this.state.sheets.length - 1;
        this.recalcAndRender();
        showToast("已生成独立「透视汇总表」标签页（支持普通坐标引用，绝不产生讨厌的 GETPIVOTDATA！）");
      }
    });
  },

  /* ---------- Practical Office Excel Tools: Row/Col Ops, Decimals, Split, Transpose, Fill Blanks ---------- */
  adjustDecimals(delta) {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const cell = sheet.cells[k];
        if (!cell) continue;
        const cur = Number.isInteger(cell.decimals) ? cell.decimals : 2;
        cell.decimals = Math.max(0, Math.min(6, cur + delta));
      }
    }
    this.renderGrid();
    this.notifyChanged();
  },

  insertRowAtActive() {
    if (this.isBigSheet()) { showToast("超大表只读结构暂不支持插入整行", "i"); return; }
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const targetR = this.state.activeCell.r;
    const nextCells = {};
    for (const [k, v] of Object.entries(sheet.cells)) {
      const [r, c] = k.split(",").map(Number);
      nextCells[r >= targetR ? `${r + 1},${c}` : k] = v;
    }
    sheet.cells = nextCells;
    if (Array.isArray(sheet.merges)) {
      sheet.merges.forEach(m => { if (m.r1 >= targetR) { m.r1++; m.r2++; } else if (m.r2 >= targetR) m.r2++; });
    }
    this.recalcAndRender();
    showToast(`已在第 ${targetR + 1} 行上方插入新行`);
    this.notifyChanged();
  },

  deleteActiveRow() {
    if (this.isBigSheet()) { showToast("超大表暂不支持删除整行", "i"); return; }
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const targetR = this.state.activeCell.r;
    const nextCells = {};
    for (const [k, v] of Object.entries(sheet.cells)) {
      const [r, c] = k.split(",").map(Number);
      if (r === targetR) continue;
      nextCells[r > targetR ? `${r - 1},${c}` : k] = v;
    }
    sheet.cells = nextCells;
    if (Array.isArray(sheet.merges)) {
      sheet.merges = sheet.merges.filter(m => !(m.r1 === targetR && m.r2 === targetR)).map(m => ({
        ...m,
        r1: m.r1 > targetR ? m.r1 - 1 : m.r1,
        r2: m.r2 >= targetR ? Math.max(m.r1, m.r2 - 1) : m.r2
      }));
    }
    this.recalcAndRender();
    showToast(`已删除第 ${targetR + 1} 行`);
    this.notifyChanged();
  },

  insertColAtActive() {
    if (this.isBigSheet()) { showToast("超大表暂不支持插入整列", "i"); return; }
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const targetC = this.state.activeCell.c;
    const nextCells = {};
    for (const [k, v] of Object.entries(sheet.cells)) {
      const [r, c] = k.split(",").map(Number);
      nextCells[c >= targetC ? `${r},${c + 1}` : k] = v;
    }
    sheet.cells = nextCells;
    if (Array.isArray(sheet.merges)) {
      sheet.merges.forEach(m => { if (m.c1 >= targetC) { m.c1++; m.c2++; } else if (m.c2 >= targetC) m.c2++; });
    }
    this.recalcAndRender();
    showToast(`已在 ${colIndexToLetter(targetC)} 列左侧插入新列`);
    this.notifyChanged();
  },

  deleteActiveCol() {
    if (this.isBigSheet()) { showToast("超大表暂不支持删除整列", "i"); return; }
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const targetC = this.state.activeCell.c;
    const nextCells = {};
    for (const [k, v] of Object.entries(sheet.cells)) {
      const [r, c] = k.split(",").map(Number);
      if (c === targetC) continue;
      nextCells[c > targetC ? `${r},${c - 1}` : k] = v;
    }
    sheet.cells = nextCells;
    if (Array.isArray(sheet.merges)) {
      sheet.merges = sheet.merges.filter(m => !(m.c1 === targetC && m.c2 === targetC)).map(m => ({
        ...m,
        c1: m.c1 > targetC ? m.c1 - 1 : m.c1,
        c2: m.c2 >= targetC ? Math.max(m.c1, m.c2 - 1) : m.c2
      }));
    }
    this.recalcAndRender();
    showToast(`已删除 ${colIndexToLetter(targetC)} 列`);
    this.notifyChanged();
  },

  openTextToColumnsModal() {
    if (this.isBigSheet()) { showToast("超大表暂不支持就地分列", "i"); return; }
    const col = this.state.activeCell.c;
    openModal({
      title: `数据分列（${colIndexToLetter(col)} 列）`,
      bodyHtml: `
        <div class="dialog-field">
          <label>分隔符号</label>
          <select id="xl-split-delim" class="dialog-input">
            <option value=",">英文逗号 (,)</option>
            <option value="，">中文逗号 (，)</option>
            <option value="-">短横线 (-)</option>
            <option value="/">斜杠 (/)</option>
            <option value=" ">空格</option>
            <option value="|">竖线 (|)</option>
            <option value=";">分号 (;)</option>
          </select>
        </div>
      `,
      confirmText: "执行分列",
      onConfirm: () => {
        const delim = document.getElementById("xl-split-delim")?.value || ",";
        this.pushUndoSnapshot();
        const sheet = this.currentSheet();
        let splitRows = 0;
        let maxParts = 1;
        const parsed = [];
        for (let r = 0; r < this.ROWS; r++) {
          const cell = sheet.cells[`${r},${col}`];
          if (!cell || cell.raw === "" || cell.raw == null) continue;
          const parts = String(cell.value ?? cell.raw).split(delim);
          if (parts.length > 1) {
            splitRows++;
            if (parts.length > maxParts) maxParts = parts.length;
            parsed.push({ r, parts });
          }
        }
        if (splitRows === 0) { showToast(`未在 ${colIndexToLetter(col)} 列找到分隔符“${delim}”`, "i"); return; }
        const extraCols = maxParts - 1;
        // Shift columns to the right of `col` so existing data is never overwritten!
        const nextCells = {};
        for (const [k, v] of Object.entries(sheet.cells)) {
          const [r, c] = k.split(",").map(Number);
          nextCells[c > col ? `${r},${c + extraCols}` : k] = v;
        }
        for (const item of parsed) {
          item.parts.forEach((p, idx) => {
            nextCells[`${item.r},${col + idx}`] = { ...(nextCells[`${item.r},${col + idx}`] || {}), raw: p.trim() };
          });
        }
        sheet.cells = nextCells;
        this.recalcAndRender();
        showToast(`已将 ${colIndexToLetter(col)} 列拆分为 ${maxParts} 列（共处理 ${splitRows} 行）`);
        this.notifyChanged();
      }
    });
  },

  transposeCurrentSheet() {
    if (this.isBigSheet()) { showToast("超大表暂不支持行列转置", "i"); return; }
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const nextCells = {};
    let moved = 0;
    for (const [k, v] of Object.entries(sheet.cells)) {
      const [r, c] = k.split(",").map(Number);
      if (v.raw === "" || v.raw == null) continue;
      nextCells[`${c},${r}`] = { ...v };
      moved++;
    }
    sheet.cells = nextCells;
    sheet.merges = [];
    this.recalcAndRender();
    showToast(`已完成行列转置（共转置 ${moved} 个单元格）`);
    this.notifyChanged();
  },

  openFillBlanksModal() {
    if (this.isBigSheet()) { showToast("超大表暂不支持批量填白", "i"); return; }
    const col = this.state.activeCell.c;
    openModal({
      title: `填充空白单元格（${colIndexToLetter(col)} 列）`,
      bodyHtml: `
        <div class="dialog-field">
          <label>填充方式</label>
          <select id="xl-fill-mode" class="dialog-input">
            <option value="down">向下沿用上一行非空值</option>
            <option value="custom">统一填入指定默认值</option>
          </select>
        </div>
        <div class="dialog-field">
          <label>默认值（选择“指定默认值”时生效）</label>
          <input id="xl-fill-val" class="dialog-input" value="0" />
        </div>
      `,
      confirmText: "填充空白",
      onConfirm: () => {
        const mode = document.getElementById("xl-fill-mode")?.value || "down";
        const customVal = document.getElementById("xl-fill-val")?.value ?? "0";
        this.pushUndoSnapshot();
        const sheet = this.currentSheet();
        let maxDataRow = 0;
        for (const k of Object.keys(sheet.cells)) {
          const [r] = k.split(",").map(Number);
          if (sheet.cells[k]?.raw !== "" && r > maxDataRow) maxDataRow = r;
        }
        let filled = 0;
        let lastVal = "";
        for (let r = 1; r <= maxDataRow; r++) {
          const cell = sheet.cells[`${r},${col}`];
          const isEmpty = !cell || cell.raw === "" || cell.raw == null;
          if (!isEmpty) {
            lastVal = cell.raw;
          } else {
            const nextRaw = mode === "down" ? lastVal : customVal;
            if (nextRaw !== "") {
              sheet.cells[`${r},${col}`] = { ...(cell || {}), raw: nextRaw };
              filled++;
            }
          }
        }
        this.recalcAndRender();
        showToast(filled > 0 ? `已填充 ${filled} 个空白单元格` : "该列数据区无空白单元格");
        this.notifyChanged();
      }
    });
  },

  /* ---------- Full Excel Cell-Level Find & Replace Engine ---------- */
  openFindBar({ showReplace = false } = {}) {
    const bar = document.getElementById("excel-find-bar");
    const inp = document.getElementById("excel-find-input");
    const toggleBtn = document.getElementById("excel-find-toggle-replace");
    if (!bar || !inp) return;
    bar.classList.add("open");
    bar.classList.toggle("show-replace", !!showReplace);
    if (toggleBtn) toggleBtn.textContent = showReplace ? "▾ 替换" : "▸ 替换";
    document.getElementById("excel-btn-find")?.classList.add("active");
    inp.focus();
    inp.select();
    if (inp.value) this.runFind({ jump: true });
  },

  closeFindBar() {
    const bar = document.getElementById("excel-find-bar");
    if (!bar) return;
    bar.classList.remove("open", "show-replace");
    const toggleBtn = document.getElementById("excel-find-toggle-replace");
    if (toggleBtn) toggleBtn.textContent = "▸ 替换";
    document.getElementById("excel-btn-find")?.classList.remove("active");
    this.findState.matches = [];
    this.findState.activeIdx = -1;
    const countEl = document.getElementById("excel-find-count");
    if (countEl) { countEl.textContent = ""; countEl.classList.remove("no-match"); }
    this.applyFindHighlightInDom();
  },

  cellMatchesFind(text, query) {
    if (!query) return false;
    const src = this.findState.caseSensitive ? String(text ?? "") : String(text ?? "").toLowerCase();
    const q = this.findState.caseSensitive ? query : query.toLowerCase();
    return this.findState.exactMatch ? src === q : src.includes(q);
  },

  runFind({ jump = true, keepIdx = 0 } = {}) {
    const query = document.getElementById("excel-find-input")?.value || "";
    this.findState.query = query;
    this.findState.matches = [];
    this.findState.activeIdx = -1;
    const countEl = document.getElementById("excel-find-count");
    if (!query) {
      if (countEl) { countEl.textContent = ""; countEl.classList.remove("no-match"); }
      this.applyFindHighlightInDom();
      return;
    }

    const sheet = this.currentSheet();
    const hits = [];
    if (this.isBigSheet(sheet)) {
      const rows = this._bigPageCache?.rows || [];
      for (const rowObj of rows) {
        const vals = rowObj.values || [];
        for (let c = 0; c < vals.length; c++) {
          if (this.cellMatchesFind(vals[c], query)) hits.push({ r: rowObj.r, c });
        }
      }
    } else {
      const keys = Object.keys(sheet.cells || {});
      const coords = [];
      for (const k of keys) {
        const cell = sheet.cells[k];
        if (!cell) continue;
        const text = this.formatDisplayValue(cell) || String(cell.raw ?? "");
        if (this.cellMatchesFind(text, query) || this.cellMatchesFind(cell.raw, query)) {
          const [r, c] = k.split(",").map(Number);
          coords.push({ r, c });
        }
      }
      coords.sort((a, b) => (a.r - b.r) || (a.c - b.c));
      hits.push(...coords);
    }

    this.findState.matches = hits;
    if (hits.length > 0) {
      this.findState.activeIdx = Math.max(0, Math.min(keepIdx, hits.length - 1));
      if (countEl) { countEl.textContent = `${this.findState.activeIdx + 1} / ${hits.length}`; countEl.classList.remove("no-match"); }
      if (jump) this.jumpToExcelMatch(this.findState.activeIdx);
      else this.applyFindHighlightInDom();
    } else {
      if (countEl) { countEl.textContent = "无结果"; countEl.classList.add("no-match"); }
      this.applyFindHighlightInDom();
    }
  },

  jumpToExcelMatch(idx) {
    const hit = this.findState.matches[idx];
    if (!hit) return;
    const targetPage = Math.floor(hit.r / this.PAGE_ROWS) * this.PAGE_ROWS;
    if (this.ROWS > this.PAGE_ROWS && targetPage !== this.pageStartRow && !this.isBigSheet()) {
      this.pageStartRow = targetPage;
      this.state.activeCell = { r: hit.r, c: hit.c };
      this.state.selection = { r1: hit.r, c1: hit.c, r2: hit.r, c2: hit.c };
      this.renderGrid();
      this.updateFormulaBarAndStats();
    } else {
      this.selectSingleCell(hit.r, hit.c);
      this.applyFindHighlightInDom();
    }
    const td = this.tableEl?.querySelector(`td[data-r="${hit.r}"][data-c="${hit.c}"]`);
    td?.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
    const countEl = document.getElementById("excel-find-count");
    if (countEl && this.findState.matches.length > 0) {
      countEl.textContent = `${idx + 1} / ${this.findState.matches.length}`;
      countEl.classList.remove("no-match");
    }
  },

  navigateFind(delta) {
    const total = this.findState.matches.length;
    if (total === 0) { this.runFind({ jump: true }); return; }
    this.findState.activeIdx = (this.findState.activeIdx + delta + total) % total;
    this.jumpToExcelMatch(this.findState.activeIdx);
  },

  applyFindHighlightInDom() {
    if (!this.tableEl) return;
    const hitSet = new Set(this.findState.matches.map(m => `${m.r},${m.c}`));
    const active = this.findState.matches[this.findState.activeIdx];
    const activeKey = active ? `${active.r},${active.c}` : "";
    this.tableEl.querySelectorAll("td[data-r]").forEach(td => {
      const k = `${td.getAttribute("data-r")},${td.getAttribute("data-c")}`;
      td.classList.toggle("excel-find-hit", hitSet.has(k));
      td.classList.toggle("active", k === activeKey);
    });
  },

  replaceInText(src, query, repVal) {
    if (this.findState.exactMatch) return repVal;
    const esc = query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const rx = new RegExp(esc, this.findState.caseSensitive ? "g" : "gi");
    return String(src ?? "").replace(rx, () => repVal);
  },

  executeReplaceOne() {
    const query = document.getElementById("excel-find-input")?.value || "";
    const repVal = document.getElementById("excel-replace-input")?.value || "";
    if (!query) { showToast("请输入要查找的内容", "!"); return; }
    if (this.findState.matches.length === 0) this.runFind({ jump: false });
    const idx = this.findState.activeIdx;
    const hit = this.findState.matches[idx];
    if (!hit) { showToast(`未找到“${query}”`); return; }
    const sheet = this.currentSheet();
    const curRaw = this.getCellRawForSheet(sheet, hit.r, hit.c);
    const nextRaw = this.replaceInText(curRaw, query, repVal);
    this.setCellRaw(hit.r, hit.c, nextRaw);
    this.runFind({ jump: true, keepIdx: idx });
    showToast(`已替换 ${colIndexToLetter(hit.c)}${hit.r + 1}`);
  },

  executeReplaceAll() {
    const query = document.getElementById("excel-find-input")?.value || "";
    const repVal = document.getElementById("excel-replace-input")?.value || "";
    if (!query) { showToast("请输入要查找的内容", "!"); return; }
    if (this.findState.matches.length === 0) this.runFind({ jump: false });
    const hits = this.findState.matches.slice();
    if (hits.length === 0) { showToast(`未找到“${query}”`); return; }
    const sheet = this.currentSheet();
    if (!this.isBigSheet(sheet)) this.pushUndoSnapshot();
    let count = 0;
    for (const hit of hits) {
      const curRaw = this.getCellRawForSheet(sheet, hit.r, hit.c);
      const nextRaw = this.replaceInText(curRaw, query, repVal);
      if (nextRaw !== curRaw) {
        if (this.isBigSheet(sheet)) {
          this.setCellRaw(hit.r, hit.c, nextRaw);
        } else {
          const k = `${hit.r},${hit.c}`;
          sheet.cells[k] = { ...(sheet.cells[k] || {}), raw: nextRaw };
        }
        count++;
      }
    }
    if (!this.isBigSheet(sheet)) {
      this.recalcAndRender();
      this.notifyChanged();
    }
    this.runFind({ jump: false });
    showToast(`已替换 ${count} 个单元格`);
  },

  formatDisplayValue(cell) {
    if (!cell || cell.value === "" || cell.value == null) return "";
    const v = cell.value;
    if (typeof v === "number" && Number.isFinite(v)) {
      if (Number.isInteger(cell.decimals)) {
        if (cell.fmt === "currency") return "¥ " + v.toLocaleString("zh-CN", { minimumFractionDigits: cell.decimals, maximumFractionDigits: cell.decimals });
        if (cell.fmt === "percent") return (v * 100).toFixed(cell.decimals) + "%";
        return v.toLocaleString("zh-CN", { minimumFractionDigits: cell.decimals, maximumFractionDigits: cell.decimals });
      }
      if (cell.fmt === "currency") return "¥ " + v.toLocaleString("zh-CN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      if (cell.fmt === "percent") return (v * 100).toFixed(1) + "%";
      if (cell.fmt === "thousands") return v.toLocaleString("zh-CN", { maximumFractionDigits: 2 });
      if (cell.fmt === "integer") return Math.round(v).toLocaleString("zh-CN");
      if (cell.fmt === "fixed2") return v.toLocaleString("zh-CN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      if (cell.numFmtCode || (cell.numFmtId && cell.numFmtId > 0)) {
        return formatExcelNumber(v, cell.numFmtCode, cell.numFmtId, !!cell.date1904);
      }
      return Number.isInteger(v) ? String(v) : String(Math.round(v * 10000) / 10000);
    }
    return String(v);
  },

  excelPtToPx(pt) {
    const n = Number(pt);
    if (!Number.isFinite(n) || n <= 0) return 13;
    return Math.round(Math.max(7, Math.min(48, n)) * 1.18 * 10) / 10;
  },

  renderCellRichRunsHtml(runs, hasDarkBg = false) {
    if (!Array.isArray(runs) || runs.length === 0) return "";
    return runs.map((run) => {
      let s = "";
      if (run.bold) s += "font-weight:700;";
      if (run.italic) s += "font-style:italic;";
      if (run.underline && run.strike) s += "text-decoration:underline line-through;";
      else if (run.underline) s += "text-decoration:underline;";
      else if (run.strike) s += "text-decoration:line-through;";
      if (run.fontSize) s += `font-size:${this.excelPtToPx(run.fontSize)}px;`;
      if (run.fontFamily) s += `font-family:${resolveOfficeFontCss(run.fontFamily)};`;
      if (run.color && !(hasDarkBg && run.color.toUpperCase() === "#000000")) s += `color:${run.color};`;
      return s ? `<span style="${s}">${escapeXml(run.text || "")}</span>` : escapeXml(run.text || "");
    }).join("");
  },

  syncActiveSheetLayout() {
    const sheet = this.currentSheet();
    if (!sheet) return;
    this.state.colWidths = sheet.colWidths && Object.keys(sheet.colWidths).length > 0 ? { ...sheet.colWidths } : {};
    this.state.dataBarsCol = Number.isInteger(sheet.dataBarsCol) ? sheet.dataBarsCol : -1;
    this.state.heatScaleCol = Number.isInteger(sheet.heatScaleCol) ? sheet.heatScaleCol : -1;

    const row0HasVerticalMerge = Array.isArray(sheet.merges) && sheet.merges.some(m => m && m.r1 === 0 && m.r2 > 0);
    if (sheet.freeze) {
      const fRows = Number(sheet.freeze.row ?? sheet.freeze.rows ?? 0) || 0;
      const fCols = Number(sheet.freeze.col ?? sheet.freeze.cols ?? 0) || 0;
      this.state.freezeHeader = fRows === 1 && !row0HasVerticalMerge;
      this.state.freezeFirstCol = fCols > 0;
    } else if (sheet.isImported || row0HasVerticalMerge || (Array.isArray(sheet.cellXfs) && sheet.cellXfs.length > 1)) {
      this.state.freezeHeader = false;
      this.state.freezeFirstCol = false;
    }
    document.getElementById("excel-btn-freeze")?.classList.toggle("active", this.state.freezeHeader || this.state.freezeFirstCol);

    const hiddenCols = sheet.hiddenCols || {};
    const hiddenRows = sheet.hiddenRows || {};
    let ar = this.state.activeCell?.r ?? 0;
    let ac = this.state.activeCell?.c ?? 0;
    if (hiddenRows[ar]) {
      for (let r = 0; r < this.ROWS; r++) { if (!hiddenRows[r]) { ar = r; break; } }
    }
    if (hiddenCols[ac]) {
      for (let c = 0; c < this.COLS; c++) { if (!hiddenCols[c]) { ac = c; break; } }
    }
    this.state.activeCell = { r: ar, c: ac };
    this.state.selection = { r1: ar, c1: ac, r2: ar, c2: ac };
  },

  recalcAndRender() {
    this.syncSheetDimensions();
    const sheet = this.currentSheet();
    if (this.isBigSheet(sheet)) {
      if (this.diagPill) {
        const modeTag = sheet.remoteSessionId ? "磁盘流式" : (sheet.blobIndex ? "分片索引" : "紧凑流式");
        this.diagPill.style.display = "inline-flex";
        this.diagPill.textContent = `⚡ ${modeTag} · ${this.ROWS.toLocaleString()} 行`;
        this.diagPill.classList.remove("warn");
      }
      this.renderSheetTabs();
      this.fetchAndRenderBigPage();
      this.renderChart();
      return;
    }

    this._bigPageCache = null;
    const diags = recalcSheetCells(sheet.cells);
    if (this.diagPill) {
      if (diags.length > 0) {
        this.diagPill.style.display = "inline-flex";
        this.diagPill.textContent = `⚠ ${diags[0]}`;
        this.diagPill.classList.add("warn");
      } else {
        this.diagPill.style.display = "none";
        this.diagPill.textContent = "";
        this.diagPill.classList.remove("warn");
      }
    }
    this.renderSheetTabs();
    this.renderGrid();
    this.updateFormulaBarAndStats();
    this.renderChart();
  },

  makeBigPageKey(sheet, start, limit, q) {
    const id = sheet.remoteSessionId
      ? `r:${sheet.remoteSessionId}:${sheet.remoteSheetIdx ?? this.state.activeSheetIdx}`
      : (sheet.blobFile ? `b:${sheet.blobFile.name}:${sheet.totalRows}` : `m:${this.state.activeSheetIdx}:${sheet.totalRows}`);
    return `${id}|${start}|${limit}|${q}`;
  },

  decodeBigRowValues(line) {
    if (!line) return [];
    const parts = line.split("\x1f");
    for (let i = 0; i < parts.length; i++) {
      if (parts[i].includes("\x1e")) parts[i] = parts[i].replace(/\x1e/g, "\n");
    }
    return parts;
  },

  decodeBigRowStyles(styleLine) {
    if (!styleLine) return null;
    const parts = styleLine.split(",");
    const out = new Array(parts.length);
    for (let i = 0; i < parts.length; i++) out[i] = parts[i] ? (parseInt(parts[i], 10) || 0) : 0;
    return out;
  },

  async fetchBigPageRaw(sheet, start, limit, q, isStale = () => false) {
    const key = this.makeBigPageKey(sheet, start, limit, q);
    if (this._bigPageLRU.has(key)) {
      const hit = this._bigPageLRU.get(key);
      this._bigPageLRU.delete(key);
      this._bigPageLRU.set(key, hit);
      return hit;
    }

    let rows = [];
    let totalLogicalRows = sheet.totalRows || 0;
    let headerValues = sheet.headerValues || [];
    let headerStyles = sheet.headerStyles || null;
    let truncated = false;

    if (sheet.remoteSessionId) {
      const qs = new URLSearchParams({
        session: sheet.remoteSessionId,
        sheet: String(sheet.remoteSheetIdx ?? this.state.activeSheetIdx),
        start: String(start),
        limit: String(limit),
        q
      });
      const resp = await fetch(`/api/bigsheet/page?${qs.toString()}`);
      const data = await resp.json();
      if (isStale()) return null;
      if (!data || !data.ok) throw new Error(data?.error || "大表分页读取失败");
      rows = data.rows || [];
      totalLogicalRows = q ? (data.matchedTotal ?? rows.length) : (data.totalRows ?? totalLogicalRows);
      headerValues = data.header || headerValues;
      if (start === 0 && rows.length > 0 && rows[0].r === 0 && Array.isArray(rows[0].styles)) {
        sheet.headerStyles = rows[0].styles;
        headerStyles = rows[0].styles;
      }
      truncated = !!data.truncated;
      if (data.totalCols && data.totalCols > sheet.totalCols) {
        sheet.totalCols = data.totalCols;
        this.COLS = Math.max(this.MIN_COLS, Math.min(100, sheet.totalCols));
      }
    } else if (sheet.blobIndex && sheet.blobFile) {
      headerValues = sheet.blobIndex.headerValues || headerValues;
      if (!q) {
        const page = await readDelimitedPage(sheet.blobFile, sheet.blobIndex, start, limit);
        if (isStale()) return null;
        rows = page.rows;
        totalLogicalRows = page.totalRows;
      } else {
        const matchedRows = [];
        const total = sheet.blobIndex.totalRows;
        const batchSize = 2000;
        let matchedTotal = 0;
        for (let offset = 0; offset < total; offset += batchSize) {
          if (isStale()) return null;
          const chunk = await readDelimitedPage(sheet.blobFile, sheet.blobIndex, offset, batchSize);
          for (const rowObj of chunk.rows) {
            const hit = rowObj.r === 0 || rowObj.values.some(v => String(v).toLowerCase().includes(q));
            if (hit) {
              if (matchedTotal >= start && matchedRows.length < limit) matchedRows.push(rowObj);
              matchedTotal++;
              if (matchedTotal >= 50000) { truncated = true; break; }
            }
          }
          if (truncated) break;
        }
        rows = matchedRows;
        totalLogicalRows = matchedTotal;
      }
    } else if (Array.isArray(sheet.bigRows)) {
      const total = sheet.bigRows.length;
      const bigStyles = Array.isArray(sheet.bigStyles) ? sheet.bigStyles : null;
      headerValues = sheet.bigRows[0] ? this.decodeBigRowValues(sheet.bigRows[0]) : headerValues;
      headerStyles = bigStyles && bigStyles[0] ? this.decodeBigRowStyles(bigStyles[0]) : headerStyles;
      if (!q) {
        const end = Math.min(total, start + limit);
        for (let r = start; r < end; r++) {
          const line = sheet.bigRows[r] || "";
          const sLine = bigStyles ? (bigStyles[r] || "") : "";
          rows.push({
            r,
            values: this.decodeBigRowValues(line),
            styles: sLine ? this.decodeBigRowStyles(sLine) : null
          });
        }
        totalLogicalRows = total;
      } else {
        let matchedTotal = 0;
        for (let r = 0; r < total; r++) {
          const line = sheet.bigRows[r] || "";
          const hit = r === 0 || line.toLowerCase().includes(q);
          if (hit) {
            if (matchedTotal >= start && rows.length < limit) {
              const sLine = bigStyles ? (bigStyles[r] || "") : "";
              rows.push({
                r,
                values: this.decodeBigRowValues(line),
                styles: sLine ? this.decodeBigRowStyles(sLine) : null
              });
            }
            matchedTotal++;
            if (matchedTotal >= 50000) { truncated = true; break; }
          }
        }
        totalLogicalRows = matchedTotal;
      }
    }

    const payload = { rows, totalLogicalRows, headerValues, headerStyles, truncated };
    this._bigPageLRU.set(key, payload);
    if (this._bigPageLRU.size > 12) {
      const oldest = this._bigPageLRU.keys().next().value;
      this._bigPageLRU.delete(oldest);
    }
    return payload;
  },

  prefetchBigSheetNeighbors(sheet, start, limit, totalRows) {
    if (!sheet || this.state.filterQuery) return;
    const targets = [start + limit, start - limit].filter(s => s >= 0 && s < totalRows);
    for (const s of targets) {
      const k = this.makeBigPageKey(sheet, s, limit, "");
      if (!this._bigPageLRU.has(k)) {
        this.fetchBigPageRaw(sheet, s, limit, "").catch(() => {});
      }
    }
  },

  async fetchAndRenderBigPage() {
    const sheet = this.currentSheet();
    if (!this.isBigSheet(sheet)) return;
    const reqId = ++this._bigPageReqSeq;
    const start = Math.max(0, this.pageStartRow);
    const limit = this.PAGE_ROWS;
    const q = this.state.filterQuery || "";

    try {
      const data = await this.fetchBigPageRaw(sheet, start, limit, q, () => reqId !== this._bigPageReqSeq);
      if (!data || reqId !== this._bigPageReqSeq) return;
      const { rows, totalLogicalRows, headerValues, headerStyles, truncated } = data;

      const edits = sheet.edits || {};
      const rowMap = new Map();
      const styleMap = new Map();
      const applyEdits = (rIdx, rawVals) => {
        const vals = Array.isArray(rawVals) ? rawVals.slice() : [];
        for (let c = 0; c < this.COLS; c++) {
          const ek = `${rIdx},${c}`;
          if (Object.prototype.hasOwnProperty.call(edits, ek)) vals[c] = edits[ek];
        }
        return vals;
      };

      const finalRows = [];
      const hasRow0 = rows.some(x => x.r === 0);
      if (start > 0 && !hasRow0 && headerValues && headerValues.length > 0) {
        const hVals = applyEdits(0, headerValues);
        finalRows.push({ r: 0, values: hVals, styles: headerStyles || null });
        rowMap.set(0, hVals);
        if (headerStyles) styleMap.set(0, headerStyles);
      }
      for (const item of rows) {
        const vals = applyEdits(item.r, item.values);
        const st = Array.isArray(item.styles) ? item.styles : null;
        finalRows.push({ r: item.r, values: vals, styles: st });
        rowMap.set(item.r, vals);
        if (st) styleMap.set(item.r, st);
      }

      this._bigPageCache = { rows: finalRows, rowMap, styleMap, totalLogicalRows, headerValues, truncated };
      this.renderGrid();
      this.updateFormulaBarAndStats();
      this.prefetchBigSheetNeighbors(sheet, start, limit, totalLogicalRows);
    } catch (err) {
      if (reqId !== this._bigPageReqSeq) return;
      showToast(`大表格分页加载失败：${err.message}`, "!");
    }
  },

  renderSheetTabs() {
    if (!this.sheetTabsEl) return;
    const canDelete = this.state.sheets.length > 1;
    this.sheetTabsEl.innerHTML = this.state.sheets.map((s, idx) =>
      `<button type="button" class="sheet-tab ${idx === this.state.activeSheetIdx ? "active" : ""}" data-sheet-idx="${idx}" title="双击重命名工作表"><span>${escapeXml(s.name)}</span>${canDelete ? `<span class="sheet-tab-close" data-del-sheet="${idx}" title="删除此工作表">×</span>` : ""}</button>`
    ).join("");

    this.sheetTabsEl.querySelectorAll("[data-del-sheet]").forEach(delEl => {
      delEl.addEventListener("click", (e) => {
        e.stopPropagation();
        if (this.state.sheets.length <= 1) return;
        const idx = Number(delEl.getAttribute("data-del-sheet"));
        const removed = this.state.sheets[idx]?.name || `Sheet${idx + 1}`;
        this.pushUndoSnapshot();
        this.state.sheets.splice(idx, 1);
        this.state.activeSheetIdx = Math.max(0, Math.min(this.state.activeSheetIdx, this.state.sheets.length - 1));
        this.pageStartRow = 0;
        this._bigPageLRU.clear();
        this.syncActiveSheetLayout();
        this.recalcAndRender();
        if (document.getElementById("excel-find-bar")?.classList.contains("open")) this.runFind({ jump: false });
        showToast(`已删除工作表「${removed}」`);
        this.notifyChanged();
      });
    });

    this.sheetTabsEl.querySelectorAll("[data-sheet-idx]").forEach(btn => {
      btn.onclick = () => {
        const nextIdx = Number(btn.getAttribute("data-sheet-idx"));
        if (nextIdx === this.state.activeSheetIdx) return;
        const prevSheet = this.currentSheet();
        if (prevSheet) prevSheet.colWidths = { ...this.state.colWidths };
        this.state.activeSheetIdx = nextIdx;
        this.pageStartRow = 0;
        this.syncActiveSheetLayout();
        this.recalcAndRender();
        if (document.getElementById("excel-find-bar")?.classList.contains("open")) {
          this.runFind({ jump: false });
        }
      };
      btn.ondblclick = (e) => {
        e.stopPropagation();
        const idx = Number(btn.getAttribute("data-sheet-idx"));
        const cur = this.state.sheets[idx];
        if (!cur) return;
        openModal({
          title: "重命名工作表",
          bodyHtml: `<div class="dialog-field"><label for="rename-sheet-inp">工作表名称</label><input type="text" class="dialog-input" id="rename-sheet-inp" value="${escapeXml(cur.name)}" /></div>`,
          onMount: (body) => {
            const inp = body.querySelector("#rename-sheet-inp");
            setTimeout(() => { inp?.focus(); inp?.select(); }, 20);
          },
          onConfirm: (body) => {
            const val = (body.querySelector("#rename-sheet-inp")?.value || "").trim();
            if (!val) return false;
            this.pushUndoSnapshot();
            cur.name = val;
            this.renderSheetTabs();
            this.notifyChanged();
            showToast(`工作表已重命名为「${val}」`);
          }
        });
      };
    });
  },

  renderSheetDrawings(sheet) {
    const scrollHost = this.tableEl?.parentElement;
    if (!scrollHost) return;
    let layer = scrollHost.querySelector(".excel-drawings-layer");
    const drawings = Array.isArray(sheet?.drawings) ? sheet.drawings : [];
    if (drawings.length === 0 || this.isBigSheet(sheet)) {
      if (layer) layer.remove();
      return;
    }
    if (!layer) {
      layer = document.createElement("div");
      layer.id = "excel-drawings-layer";
      layer.className = "excel-drawings-layer";
      scrollHost.appendChild(layer);
    }

    const hiddenColsDraw = sheet.hiddenCols || {};
    const hiddenRowsDraw = sheet.hiddenRows || {};
    const defColWDraw = sheet.defaultColWidthPx || 104;
    const defRowHDraw = sheet.defaultRowHeightPx || 23;
    const colLeft = (colIdx) => {
      let x = 44;
      for (let c = 0; c < colIdx; c++) {
        if (hiddenColsDraw[c]) continue;
        x += this.state.colWidths[c] || defColWDraw;
      }
      return x;
    };
    const rowTop = (rowIdx) => {
      let y = 24;
      for (let r = 0; r < rowIdx; r++) {
        if (hiddenRowsDraw[r]) continue;
        y += sheet.rowHeights?.[r] || defRowHDraw;
      }
      return y;
    };

    layer.innerHTML = drawings.map((d, idx) => {
      const left = colLeft(d.fromCol || 0);
      const top = rowTop(d.fromRow || 0);
      const w = d.widthPx || 320;
      const h = d.heightPx || 200;
      if (d.kind === "image" && d.imgUrl) {
        return `<div class="excel-drawing-card" style="left:${left}px;top:${top}px;width:${w}px;height:${h}px;">
          <img src="${d.imgUrl}" alt="表格嵌入图片 ${idx + 1}" style="width:100%;height:100%;object-fit:contain;border-radius:4px;"/>
        </div>`;
      }
      if (d.kind === "chart") {
        const vals = d.values || [];
        const labels = d.labels || [];
        const maxV = Math.max(...vals, 1);
        const W = 360, H = 170, step = (W - 36) / Math.max(1, vals.length), bw = Math.min(36, Math.max(8, step - 10));
        const bars = vals.map((v, i) => {
          const bh = Math.max(4, (v / maxV) * 116), x = 20 + i * step + (step - bw) / 2, y = 140 - bh;
          return `<rect x="${x}" y="${y}" width="${bw}" height="${bh}" rx="3" fill="#2c7a5b"/>
                  <text x="${x + bw / 2}" y="${y - 4}" text-anchor="middle" fill="#181715" font-size="9.5" font-weight="600">${v}</text>
                  <text x="${x + bw / 2}" y="158" text-anchor="middle" fill="#64748b" font-size="9.5">${escapeXml(String(labels[i] || "").slice(0, 7))}</text>`;
        }).join("");
        return `<div class="excel-drawing-card" style="left:${left}px;top:${top}px;width:${w}px;height:${h}px;">
          <div style="font-size:12px;font-weight:700;margin-bottom:4px;color:var(--ink-primary);">${escapeXml(d.chartTitle || "嵌入图表")}</div>
          <svg viewBox="0 0 ${W} ${H}" style="width:100%;height:calc(100% - 22px);"><line x1="14" y1="140" x2="${W - 10}" y2="140" stroke="#cbd5e1"/>${bars}</svg>
        </div>`;
      }
      return "";
    }).join("");
  },

  renderGrid() {
    if (!this.tableEl) return;
    const sheet = this.currentSheet();
    this.tableEl.classList.toggle("freeze-row1", !!this.state.freezeHeader);
    this.tableEl.classList.toggle("freeze-col0", !!this.state.freezeFirstCol);
    this.tableEl.classList.toggle("no-gridlines", !!sheet.hideGridLines);

    const hiddenCols = sheet.hiddenCols || {};
    const hiddenRows = sheet.hiddenRows || {};
    const defaultColW = sheet.defaultColWidthPx || 104;
    const defaultRowH = sheet.defaultRowHeightPx || 0;
    const baseFontPt = sheet.defaultFontSize > 0 ? sheet.defaultFontSize : 11;
    const baseFontPx = this.excelPtToPx(baseFontPt);
    const baseFontCss = sheet.defaultFontFamily ? resolveOfficeFontCss(sheet.defaultFontFamily) : "";

    const visibleCols = [];
    for (let c = 0; c < this.COLS; c++) {
      if (!hiddenCols[c]) visibleCols.push(c);
    }
    if (visibleCols.length === 0) visibleCols.push(0);

    const colWidthAt = (c) => this.state.colWidths[c] || defaultColW;
    const buildHeaderHtml = () => {
      const hdr = [`<thead><tr><th class="corner-hdr"></th>`];
      for (let i = 0; i < visibleCols.length; i++) {
        const c = visibleCols[i];
        const cw = colWidthAt(c);
        const hasHidBefore = c > 0 && !!hiddenCols[c - 1];
        const cls = hasHidBefore ? ' class="has-hidden-before"' : "";
        const title = hasHidBefore ? ' title="左侧有隐藏列（视图 → 取消隐藏行列 可展开）"' : "";
        hdr.push(`<th data-col-hdr="${c}"${cls}${title} style="width:${cw}px;min-width:${cw}px;max-width:${cw}px;">${colIndexToLetter(c)}</th>`);
      }
      hdr.push(`</tr></thead><tbody>`);
      return hdr;
    };

    if (this.isBigSheet(sheet)) {
      this.renderSheetDrawings(sheet);
      const cache = this._bigPageCache || { rows: [], styleMap: new Map(), totalLogicalRows: sheet.totalRows || 0, truncated: false };
      const cellXfs = Array.isArray(sheet.cellXfs) ? sheet.cellXfs : null;
      const hasStyledXfs = !!(cellXfs && cellXfs.length > 1);
      const styleMap = cache.styleMap || new Map();

      const visibleBigRows = cache.rows.filter(ro => !hiddenRows[ro.r]);
      const rowPosMap = new Map();
      for (let idx = 0; idx < visibleBigRows.length; idx++) rowPosMap.set(visibleBigRows[idx].r, idx);

      const bigMergeSkip = new Set();
      const bigMergeSpan = new Map();
      const bigMergeFmt = new Map();
      const bigMergeOrigin = new Map();
      if (Array.isArray(sheet.merges) && sheet.merges.length > 0 && visibleBigRows.length > 0) {
        const xfAt = (rr, cc) => {
          if (!cellXfs) return null;
          const sid = styleMap.get(rr)?.[cc] || 0;
          return sid > 0 ? (cellXfs[sid] || null) : null;
        };
        for (const m of sheet.merges) {
          if (!m || m.c1 >= this.COLS) continue;
          const visMergeRows = [];
          for (let rr = m.r1; rr <= m.r2; rr++) {
            if (rowPosMap.has(rr)) visMergeRows.push(rr);
          }
          if (visMergeRows.length === 0) continue;
          const visMergeCols = [];
          const endC = Math.min(m.c2, this.COLS - 1);
          for (let cc = m.c1; cc <= endC; cc++) {
            if (!hiddenCols[cc]) visMergeCols.push(cc);
          }
          if (visMergeCols.length === 0) continue;
          // Ensure rows are contiguous in rendered page
          let contRows = 1;
          const firstIdx = rowPosMap.get(visMergeRows[0]);
          while (contRows < visMergeRows.length && rowPosMap.get(visMergeRows[contRows]) === firstIdx + contRows) {
            contRows++;
          }
          const usedRows = visMergeRows.slice(0, contRows);
          const anchorR = usedRows[0];
          const anchorC = visMergeCols[0];
          const anchorKey = `${anchorR},${anchorC}`;
          if (usedRows.length > 1 || visMergeCols.length > 1) {
            bigMergeSpan.set(anchorKey, { rs: usedRows.length, cs: visMergeCols.length, cols: visMergeCols });
          }
          if (anchorR !== m.r1 || anchorC !== m.c1) {
            bigMergeOrigin.set(anchorKey, { r: m.r1, c: m.c1 });
          }
          for (const rr of usedRows) {
            for (const cc of visMergeCols) {
              if (rr !== anchorR || cc !== anchorC) bigMergeSkip.add(`${rr},${cc}`);
            }
          }
          if (hasStyledXfs) {
            const anchorXf = xfAt(m.r1, m.c1);
            const mergedBorders = anchorXf?.borders ? { ...anchorXf.borders } : {};
            let foundBg = anchorXf?.bg || "";
            const pickSide = (side, rr, cc) => {
              if (mergedBorders[side]) return;
              const b = xfAt(rr, cc)?.borders?.[side];
              if (b) mergedBorders[side] = b;
            };
            for (let cc = m.c1; cc <= endC; cc++) {
              pickSide("top", m.r1, cc);
              pickSide("bottom", m.r2, cc);
            }
            for (let rr = m.r1; rr <= m.r2; rr++) {
              pickSide("left", rr, m.c1);
              pickSide("right", rr, endC);
            }
            if (!foundBg) {
              outerBigBg: for (let rr = m.r1; rr <= m.r2; rr++) {
                for (let cc = m.c1; cc <= endC; cc++) {
                  const bg = xfAt(rr, cc)?.bg;
                  if (bg) { foundBg = bg; break outerBigBg; }
                }
              }
            }
            bigMergeFmt.set(anchorKey, {
              borders: Object.keys(mergedBorders).length > 0 ? mergedBorders : null,
              bg: foundBg
            });
          }
        }
      }

      const parts = buildHeaderHtml();
      for (let idx = 0; idx < visibleBigRows.length; idx++) {
        const rowObj = visibleBigRows[idx];
        const r = rowObj.r;
        const vals = rowObj.values || [];
        const styles = rowObj.styles || null;
        const rh = sheet.rowHeights?.[r] || defaultRowH;
        const trStyle = rh ? ` style="height:${rh}px;"` : "";
        const hasHidRowBefore = r > 0 && !!hiddenRows[r - 1];
        const rowHdrCls = hasHidRowBefore ? "row-hdr has-hidden-before" : "row-hdr";
        parts.push(`<tr${trStyle}><th class="${rowHdrCls}" data-row-hdr="${r}">${r + 1}</th>`);
        for (let vi = 0; vi < visibleCols.length; vi++) {
          const c = visibleCols[vi];
          const key = `${r},${c}`;
          if (bigMergeSkip.has(key)) continue;
          const span = bigMergeSpan.get(key);
          const spanAttrs = span ? ` rowspan="${span.rs}" colspan="${span.cs}"` : "";
          const orig = bigMergeOrigin.get(key);
          const srcC = orig ? orig.c : c;

          const raw = vals[srcC] ?? "";
          const styleId = styles ? (styles[srcC] || 0) : 0;
          const xf = (cellXfs && styleId > 0) ? (cellXfs[styleId] || null) : null;
          const mFmt = bigMergeFmt.get(key) || null;

          const isShield = raw !== "" && isProtectedLongId(raw);
          const isNum = !isShield && raw !== "" && /^[+-]?\d+(\.\d+)?$/.test(String(raw).trim());
          let disp = String(raw);
          if (isNum && xf && (xf.numFmtCode || xf.numFmtId > 0)) {
            disp = formatExcelNumber(Number(raw), xf.numFmtCode, xf.numFmtId, !!sheet.date1904);
          }

          const align = xf?.align || (isNum ? "right" : "left");
          const effBg = xf?.bg || mFmt?.bg || "";
          const effBorders = mFmt?.borders || xf?.borders || null;
          const isWrap = !!(xf?.wrap || disp.includes("\n"));

          let styleStr = `text-align:${align};`;
          if (!span || span.cs === 1) {
            const cw = colWidthAt(c);
            styleStr += `width:${cw}px;min-width:${cw}px;max-width:${cw}px;`;
          }
          if (xf) {
            if (xf.bold) styleStr += "font-weight:700;";
            if (xf.italic) styleStr += "font-style:italic;";
            if (xf.underline && xf.strike) styleStr += "text-decoration:underline line-through;";
            else if (xf.underline) styleStr += "text-decoration:underline;";
            else if (xf.strike) styleStr += "text-decoration:line-through;";
            if (xf.fontSize && Math.abs(xf.fontSize - baseFontPt) > 0.4) {
              styleStr += `font-size:${this.excelPtToPx(xf.fontSize)}px;`;
            } else if (Math.abs(baseFontPx - 13) > 0.3) {
              styleStr += `font-size:${baseFontPx}px;`;
            }
            if (xf.fontFamily) styleStr += `font-family:${resolveOfficeFontCss(xf.fontFamily)};`;
            else if (baseFontCss) styleStr += `font-family:${baseFontCss};`;
            if (xf.vAlign) styleStr += `vertical-align:${xf.vAlign};`;
            if (xf.indent > 0) styleStr += `padding-left:${Math.min(72, 6 + xf.indent * 12)}px;`;
          } else {
            if (Math.abs(baseFontPx - 13) > 0.3) styleStr += `font-size:${baseFontPx}px;`;
            if (baseFontCss) styleStr += `font-family:${baseFontCss};`;
            if (r === 0 && !hasStyledXfs) {
              styleStr += "font-weight:700;background:var(--bg-subtle);";
            }
          }
          if (effBg) {
            styleStr += `background:${effBg};`;
            if (xf?.color) styleStr += `color:${xf.color};`;
            else styleStr += `color:${ooxmlColorLuminance(effBg) >= 135 ? "#111827" : "#ffffff"};`;
          } else if (xf?.color) {
            styleStr += `color:${xf.color};`;
          }
          if (effBorders) {
            for (const side of ["top", "right", "bottom", "left"]) {
              if (effBorders[side]) styleStr += `border-${side}:${effBorders[side]};`;
            }
          }

          const extraCls = [isWrap ? "cell-wrap" : "", (xf?.border && !effBorders) ? "cell-border" : ""].filter(Boolean).join(" ");
          const clsAttr = extraCls ? ` class="${extraCls}"` : "";
          const shieldHtml = isShield ? `<span class="id-shield-tag" title="长数字/含E编码无损护盾">ID</span>` : "";
          parts.push(`<td data-r="${r}" data-c="${c}"${clsAttr}${spanAttrs} style="${styleStr}"><span class="cell-text-layer">${shieldHtml}${escapeXml(disp)}</span></td>`);
        }
        parts.push(`</tr>`);
      }
      parts.push(`</tbody>`);
      this.tableEl.innerHTML = parts.join("");
      this.highlightSelectionInDom();
      this.renderPagerBar(cache.totalLogicalRows, cache.truncated);
      return;
    }

    const getColMax = (col) => {
      let max = 0;
      const scanLim = Math.min(this.ROWS, 5000);
      for (let r = 1; r < scanLim; r++) {
        if (hiddenRows[r]) continue;
        const raw = String(sheet.cells[`${r},${col}`]?.raw || "");
        if (/^=SUM\(/i.test(raw)) continue;
        const v = Number(sheet.cells[`${r},${col}`]?.value);
        if (Number.isFinite(v) && v > max) max = v;
      }
      return max || 1;
    };
    const barMax = this.state.dataBarsCol >= 0 ? getColMax(this.state.dataBarsCol) : 1;
    const heatMax = this.state.heatScaleCol >= 0 ? getColMax(this.state.heatScaleCol) : 1;

    // Build windowed visible row indices (max PAGE_ROWS = 150 rows in DOM)
    let totalLogicalRows = this.ROWS;
    let renderRowIndices = [];
    if (this.state.filterQuery) {
      const q = this.state.filterQuery;
      const matched = [];
      if (!hiddenRows[0]) matched.push(0);
      for (let r = 1; r < this.ROWS; r++) {
        if (hiddenRows[r]) continue;
        let rowHasContent = false, rowMatches = false;
        for (let vi = 0; vi < visibleCols.length; vi++) {
          const c = visibleCols[vi];
          const cell = sheet.cells[`${r},${c}`];
          if (!cell) continue;
          const txt = String(cell.value ?? "").toLowerCase();
          if (txt) rowHasContent = true;
          if (txt.includes(q)) { rowMatches = true; break; }
        }
        if (!rowHasContent || rowMatches) matched.push(r);
      }
      totalLogicalRows = matched.length;
      const start = Math.min(this.pageStartRow, Math.max(0, matched.length - 1));
      const end = Math.min(matched.length, start + this.PAGE_ROWS);
      if (start > 0 && !hiddenRows[0]) renderRowIndices.push(0);
      for (let i = start; i < end; i++) {
        if (start > 0 && matched[i] === 0) continue;
        renderRowIndices.push(matched[i]);
      }
    } else if (this.ROWS <= this.PAGE_ROWS) {
      for (let r = 0; r < this.ROWS; r++) {
        if (!hiddenRows[r]) renderRowIndices.push(r);
      }
    } else {
      const start = this.pageStartRow;
      const end = Math.min(this.ROWS, start + this.PAGE_ROWS);
      if (start > 0 && !hiddenRows[0]) renderRowIndices.push(0);
      for (let r = start; r < end; r++) {
        if (!hiddenRows[r]) renderRowIndices.push(r);
      }
    }

    const rowPosSet = new Map();
    for (let idx = 0; idx < renderRowIndices.length; idx++) rowPosSet.set(renderRowIndices[idx], idx);

    const mergeSkip = new Set();
    const mergeSpan = new Map();
    const mergeOrigin = new Map();
    for (const m of (sheet.merges || [])) {
      if (!m) continue;
      const visMergeRows = [];
      for (let r = m.r1; r <= m.r2; r++) {
        if (rowPosSet.has(r)) visMergeRows.push(r);
      }
      if (visMergeRows.length === 0) continue;
      const visMergeCols = [];
      const endC = Math.min(m.c2, this.COLS - 1);
      for (let c = m.c1; c <= endC; c++) {
        if (!hiddenCols[c]) visMergeCols.push(c);
      }
      if (visMergeCols.length === 0) continue;
      let contRows = 1;
      const firstIdx = rowPosSet.get(visMergeRows[0]);
      while (contRows < visMergeRows.length && rowPosSet.get(visMergeRows[contRows]) === firstIdx + contRows) {
        contRows++;
      }
      const usedRows = visMergeRows.slice(0, contRows);
      const anchorR = usedRows[0];
      const anchorC = visMergeCols[0];
      const anchorKey = `${anchorR},${anchorC}`;
      if (usedRows.length > 1 || visMergeCols.length > 1) {
        mergeSpan.set(anchorKey, { rs: usedRows.length, cs: visMergeCols.length });
      }
      if (anchorR !== m.r1 || anchorC !== m.c1) {
        mergeOrigin.set(anchorKey, `${m.r1},${m.c1}`);
      }
      for (const r of usedRows) {
        for (const c of visMergeCols) {
          if (r !== anchorR || c !== anchorC) mergeSkip.add(`${r},${c}`);
        }
      }
    }

    const parts = buildHeaderHtml();

    for (let idx = 0; idx < renderRowIndices.length; idx++) {
      const r = renderRowIndices[idx];
      const rh = sheet.rowHeights?.[r] || defaultRowH;
      const trStyle = rh ? ` style="height:${rh}px;"` : "";
      const hasHidRowBefore = r > 0 && !!hiddenRows[r - 1];
      const rowHdrCls = hasHidRowBefore ? "row-hdr has-hidden-before" : "row-hdr";
      parts.push(`<tr${trStyle}><th class="${rowHdrCls}" data-row-hdr="${r}">${r + 1}</th>`);
      for (let vi = 0; vi < visibleCols.length; vi++) {
        const c = visibleCols[vi];
        const key = `${r},${c}`;
        if (mergeSkip.has(key)) continue;
        const span = mergeSpan.get(key);
        const spanAttrs = span ? ` rowspan="${span.rs}" colspan="${span.cs}"` : "";
        const cell = sheet.cells[mergeOrigin.get(key) || key];
        const disp = this.formatDisplayValue(cell);
        const isNum = cell && typeof cell.value === "number" && Number.isFinite(cell.value) && !cell.isIdShield;
        const align = cell?.align || (isNum ? "right" : "left");

        let styleStr = `text-align:${align};`;
        if (!span || span.cs === 1) {
          const cw = colWidthAt(c);
          styleStr += `width:${cw}px;min-width:${cw}px;max-width:${cw}px;`;
        }
        if (cell?.bold) styleStr += "font-weight:700;";
        if (cell?.italic) styleStr += "font-style:italic;";
        if (cell?.underline && cell?.strike) styleStr += "text-decoration:underline line-through;";
        else if (cell?.underline) styleStr += "text-decoration:underline;";
        else if (cell?.strike) styleStr += "text-decoration:line-through;";
        if (cell?.fontSize) {
          styleStr += `font-size:${this.excelPtToPx(cell.fontSize)}px;`;
        } else if (Math.abs(baseFontPx - 13) > 0.3) {
          styleStr += `font-size:${baseFontPx}px;`;
        }
        if (cell?.fontFamily) styleStr += `font-family:${resolveOfficeFontCss(cell.fontFamily)};`;
        else if (baseFontCss) styleStr += `font-family:${baseFontCss};`;
        if (cell?.vAlign) styleStr += `vertical-align:${cell.vAlign};`;
        if (cell?.indent > 0) styleStr += `padding-left:${Math.min(72, 6 + cell.indent * 12)}px;`;
        let isDarkBg = false;
        if (cell?.bg) {
          styleStr += `background:${cell.bg};`;
          isDarkBg = ooxmlColorLuminance(cell.bg) < 135;
          if (cell?.color) styleStr += `color:${cell.color};`;
          else styleStr += `color:${isDarkBg ? "#ffffff" : "#111827"};`;
        } else if (cell?.color) {
          styleStr += `color:${cell.color};`;
        }
        if (cell?.borders) {
          for (const side of ["top", "right", "bottom", "left"]) {
            if (cell.borders[side]) styleStr += `border-${side}:${cell.borders[side]};`;
          }
        }

        if (r > 0 && c === this.state.heatScaleCol && isNum && !String(cell.raw).toUpperCase().startsWith("=SUM(")) {
          const ratio = Math.min(1, Math.max(0, cell.value / heatMax));
          styleStr += `background:hsla(156, 56%, 42%, ${(0.06 + ratio * 0.28).toFixed(2)});`;
        }

        let barHtml = "";
        if (r > 0 && c === this.state.dataBarsCol && isNum && !String(cell.raw).toUpperCase().startsWith("=SUM(")) {
          const pct = Math.min(96, Math.max(4, Math.round((cell.value / barMax) * 94)));
          barHtml = `<span class="cell-databar" style="width:${pct}%;"></span>`;
        }

        const isWrap = !!(cell?.wrap || String(disp).includes("\n"));
        const shieldHtml = cell?.isIdShield && disp ? `<span class="id-shield-tag" title="长数字/含E产品编码无损护盾已激活">ID</span>` : "";
        const extraCls = [isWrap ? "cell-wrap" : "", (cell?.border && !cell?.borders) ? "cell-border" : ""].filter(Boolean).join(" ");
        const clsAttr = extraCls ? ` class="${extraCls}"` : "";
        const contentHtml = (Array.isArray(cell?.richRuns) && cell.richRuns.length > 0 && disp === String(cell.raw ?? ""))
          ? this.renderCellRichRunsHtml(cell.richRuns, isDarkBg)
          : escapeXml(disp);

        parts.push(`<td data-r="${r}" data-c="${c}"${clsAttr}${spanAttrs} style="${styleStr}">${barHtml}<span class="cell-text-layer">${shieldHtml}${contentHtml}</span></td>`);
      }
      parts.push(`</tr>`);
    }
    parts.push(`</tbody>`);
    this.tableEl.innerHTML = parts.join("");

    this.highlightSelectionInDom();
    this.applyFindHighlightInDom();
    this.renderSheetDrawings(sheet);
    this.renderPagerBar(totalLogicalRows, false);
  },

  renderPagerBar(totalRows, truncated = false) {
    if (!this.pagerEl) return;
    if (totalRows <= this.PAGE_ROWS) {
      this.pagerEl.style.display = "none";
      this.pagerEl.innerHTML = "";
      return;
    }
    const totalPages = Math.max(1, Math.ceil(totalRows / this.PAGE_ROWS));
    const curPage = Math.min(totalPages, Math.floor(this.pageStartRow / this.PAGE_ROWS) + 1);
    const startDisp = this.pageStartRow + 1;
    const endDisp = Math.min(totalRows, this.pageStartRow + this.PAGE_ROWS);
    const truncNote = truncated ? "+" : "";

    this.pagerEl.style.display = "flex";
    this.pagerEl.innerHTML = `
      <span>第 <strong>${startDisp.toLocaleString()}–${endDisp.toLocaleString()}</strong> / <strong>${totalRows.toLocaleString()}${truncNote}</strong> 行</span>
      <div class="pager-scrub-wrap" title="拖动滑块丝滑定位任意页（支持 PageUp / PageDown）">
        <input type="range" class="pager-scrub-slider" id="excel-page-slider" min="1" max="${totalPages}" value="${curPage}" />
      </div>
      <div class="pager-actions">
        <input type="number" id="excel-jump-row-input" class="tool-select" min="1" max="${totalRows}" placeholder="跳至行号" style="width:86px;height:24px;font-size:11.5px;" />
        <button type="button" class="btn btn-sm" id="excel-jump-row-btn" style="height:24px;padding:0 8px;">跳转</button>
        <button type="button" class="btn btn-sm" data-excel-page="first" ${curPage <= 1 ? "disabled" : ""}>首页</button>
        <button type="button" class="btn btn-sm" data-excel-page="prev" ${curPage <= 1 ? "disabled" : ""}>上一页</button>
        <span style="font-family:var(--font-mono);font-weight:600;">${curPage.toLocaleString()} / ${totalPages.toLocaleString()}</span>
        <button type="button" class="btn btn-sm" data-excel-page="next" ${curPage >= totalPages ? "disabled" : ""}>下一页</button>
        <button type="button" class="btn btn-sm" data-excel-page="last" ${curPage >= totalPages ? "disabled" : ""}>末页</button>
      </div>
    `;

    const applyPage = () => {
      if (this.isBigSheet()) this.fetchAndRenderBigPage();
      else this.renderGrid();
      this.tableEl?.parentElement?.scrollTo({ top: 0 });
    };

    const slider = document.getElementById("excel-page-slider");
    slider?.addEventListener("input", () => {
      const p = Math.max(1, Math.min(totalPages, parseInt(slider.value, 10) || 1));
      if (this._pagerScrubRaf) cancelAnimationFrame(this._pagerScrubRaf);
      this._pagerScrubRaf = requestAnimationFrame(() => {
        this.pageStartRow = (p - 1) * this.PAGE_ROWS;
        applyPage();
      });
    });

    const doJump = () => {
      const inp = document.getElementById("excel-jump-row-input");
      const targetRow = Math.max(1, Math.min(totalRows, parseInt(inp?.value || "1", 10) || 1));
      this.pageStartRow = Math.floor((targetRow - 1) / this.PAGE_ROWS) * this.PAGE_ROWS;
      this.state.activeCell = { r: targetRow - 1, c: 0 };
      this.state.selection = { r1: targetRow - 1, c1: 0, r2: targetRow - 1, c2: 0 };
      applyPage();
    };
    document.getElementById("excel-jump-row-btn")?.addEventListener("click", doJump);
    document.getElementById("excel-jump-row-input")?.addEventListener("keydown", (e) => {
      if (e.key === "Enter") { e.preventDefault(); doJump(); }
    });

    this.pagerEl.querySelectorAll("[data-excel-page]").forEach(btn => {
      btn.onclick = () => {
        const act = btn.getAttribute("data-excel-page");
        if (act === "first") this.pageStartRow = 0;
        else if (act === "prev") this.pageStartRow = Math.max(0, this.pageStartRow - this.PAGE_ROWS);
        else if (act === "next") this.pageStartRow = Math.min((totalPages - 1) * this.PAGE_ROWS, this.pageStartRow + this.PAGE_ROWS);
        else if (act === "last") this.pageStartRow = (totalPages - 1) * this.PAGE_ROWS;
        applyPage();
      };
    });
  },

  /* ---------- Built-In Local SQL Query Workbench ---------- */
  bindSqlConsole() {
    document.getElementById("excel-btn-sql")?.addEventListener("click", () => this.toggleSqlPanel());
    document.getElementById("excel-sql-close")?.addEventListener("click", () => this.toggleSqlPanel(false));
    document.getElementById("excel-sql-run")?.addEventListener("click", () => this.runSqlQuery());
    document.getElementById("excel-sql-clear")?.addEventListener("click", () => {
      const inp = document.getElementById("excel-sql-input");
      if (inp) { inp.value = ""; inp.focus(); }
    });
    document.getElementById("excel-sql-format")?.addEventListener("click", () => {
      const inp = document.getElementById("excel-sql-input");
      if (inp && inp.value.trim()) {
        inp.value = formatSqlText(inp.value, { indent: 2 });
      }
    });
    document.getElementById("excel-sql-to-sheet")?.addEventListener("click", () => this.createSheetFromSqlResult());
    document.getElementById("excel-sql-export-csv")?.addEventListener("click", () => this.exportSqlResultCsv());

    document.querySelectorAll("[data-sql-preset]").forEach(btn => {
      btn.onclick = () => this.applySqlPreset(btn.getAttribute("data-sql-preset"));
    });

    const sqlInput = document.getElementById("excel-sql-input");
    sqlInput?.addEventListener("keydown", (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key === "Enter") {
        e.preventDefault();
        this.runSqlQuery();
      }
    });
  },

  toggleSqlPanel(force = null) {
    if (!this.sqlPanelEl) return;
    const open = force === null ? !this.sqlPanelEl.classList.contains("open") : Boolean(force);
    this.sqlPanelEl.classList.toggle("open", open);
    document.getElementById("excel-btn-sql")?.classList.toggle("active", open);
    if (open) {
      const inp = document.getElementById("excel-sql-input");
      if (inp && !inp.value.trim()) {
        this.applySqlPreset("preview", { autoRun: false });
      }
      setTimeout(() => inp?.focus(), 20);
    }
  },

  getActiveSheetHeadersForSql() {
    const sheet = this.currentSheet();
    if (!sheet) return [];
    if (this.isBigSheet(sheet)) {
      return (sheet.headerValues || []).filter(Boolean);
    }
    const headers = [];
    for (let c = 0; c < this.COLS; c++) {
      const v = String(sheet.cells[`0,${c}`]?.value ?? sheet.cells[`0,${c}`]?.raw ?? "").trim();
      if (v) headers.push(v);
    }
    return headers;
  },

  applySqlPreset(preset, { autoRun = true } = {}) {
    const inp = document.getElementById("excel-sql-input");
    if (!inp) return;
    const headers = this.getActiveSheetHeadersForSql();
    const sheetName = this.currentSheet()?.name || "sheet";
    if (preset === "describe") {
      inp.value = `DESCRIBE sheet;`;
    } else if (preset === "tables") {
      inp.value = `SHOW TABLES;`;
    } else if (preset === "group") {
      const groupCol = headers[1] || headers[0] || "A";
      const valCol = headers.find((h, i) => i > 0 && /薪|额|价|数|分|量|amount|price|salary|total|score/i.test(h)) || headers[headers.length - 1] || "B";
      inp.value = `SELECT \`${groupCol}\`, COUNT(*) AS 数量, SUM(\`${valCol}\`) AS 合计\nFROM sheet\nGROUP BY \`${groupCol}\`\nORDER BY 数量 DESC\nLIMIT 50;`;
    } else {
      inp.value = `-- 当前工作表：${sheetName}\nSELECT * FROM sheet LIMIT 50;`;
    }
    if (autoRun) this.runSqlQuery();
  },

  async runSqlQuery(overrideSql = null) {
    const inp = document.getElementById("excel-sql-input");
    const statusEl = document.getElementById("excel-sql-status-text");
    const outEl = document.getElementById("excel-sql-results");
    const toSheetBtn = document.getElementById("excel-sql-to-sheet");
    const expCsvBtn = document.getElementById("excel-sql-export-csv");
    const rawSql = String(overrideSql ?? inp?.value ?? "").trim();
    if (!rawSql) {
      showToast("请输入 SQL 查询语句", "i");
      return null;
    }

    const sheet = this.currentSheet();
    if (statusEl) statusEl.textContent = "正在执行本地 SQL 查询...";

    try {
      let res;
      if (sheet?.isBig && sheet.remoteSessionId) {
        const resp = await fetch("/api/bigsheet/sql", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            sessionId: sheet.remoteSessionId,
            sheetIdx: sheet.remoteSheetIdx ?? this.state.activeSheetIdx,
            sql: rawSql
          })
        });
        res = await resp.json();
        if (!res || !res.ok) throw new Error(res?.error || "SQL 查询失败");
      } else if (sheet?.isBig && sheet.blobIndex && sheet.blobFile) {
        // Browser blob-backed huge sheet: stream up to 120,000 rows in batches for pure-JS SQL execution
        const cap = Math.min(sheet.blobIndex.totalRows, 120_000);
        const bigRows = [];
        const batch = 4000;
        for (let off = 0; off < cap; off += batch) {
          const pg = await readDelimitedPage(sheet.blobFile, sheet.blobIndex, off, Math.min(batch, cap - off));
          for (const rowObj of pg.rows) bigRows.push((rowObj.values || []).join("\x1f"));
        }
        const tempSheet = { ...sheet, bigRows };
        res = executeSqlOnSheets(rawSql, [tempSheet], 0);
        if (sheet.blobIndex.totalRows > cap) res.truncated = true;
      } else {
        res = executeSqlOnSheets(rawSql, this.state.sheets, this.state.activeSheetIdx);
      }

      this._lastSqlResult = res;
      if (toSheetBtn) toSheetBtn.disabled = !(res.columns?.length);
      if (expCsvBtn) expCsvBtn.disabled = !(res.columns?.length);

      const ms = typeof res.elapsedMs === "number" ? res.elapsedMs.toFixed(1) : "0.1";
      const scannedTxt = typeof res.scannedRows === "number" ? `扫描 ${res.scannedRows.toLocaleString()} 行 · ` : "";
      const truncTxt = res.truncated ? "（已截断显示）" : "";
      if (statusEl) {
        statusEl.style.color = "var(--status-ok)";
        statusEl.textContent = `✓ ${scannedTxt}返回 ${(res.rows?.length || 0).toLocaleString()} 行${truncTxt} · 耗时 ${ms} ms`;
      }

      if (outEl) {
        const cols = res.columns || [];
        const rows = res.rows || [];
        const thead = `<thead><tr>${cols.map(c => `<th>${escapeXml(c)}</th>`).join("")}</tr></thead>`;
        const tbody = rows.length === 0
          ? `<tbody><tr><td colspan="${Math.max(1, cols.length)}" style="text-align:center;color:var(--ink-tertiary);padding:16px;">查询结果为空 (0 行)</td></tr></tbody>`
          : `<tbody>${rows.slice(0, 500).map(r => `<tr>${cols.map((_, ci) => `<td>${escapeXml(r[ci] ?? "")}</td>`).join("")}</tr>`).join("")}</tbody>`;
        outEl.innerHTML = `<table class="sql-result-table">${thead}${tbody}</table>`;
      }
      return res;
    } catch (err) {
      this._lastSqlResult = null;
      if (toSheetBtn) toSheetBtn.disabled = true;
      if (expCsvBtn) expCsvBtn.disabled = true;
      if (statusEl) {
        statusEl.style.color = "var(--status-danger)";
        statusEl.textContent = `✕ ${err.message}`;
      }
      if (outEl) {
        outEl.innerHTML = `<div style="padding:14px;color:var(--status-danger);font-size:12px;">SQL 执行提示：${escapeXml(err.message)}</div>`;
      }
      return null;
    }
  },

  createSheetFromSqlResult() {
    const res = this._lastSqlResult;
    if (!res || !res.columns?.length) return;
    this.pushUndoSnapshot();
    const cells = {};
    res.columns.forEach((col, c) => {
      cells[`0,${c}`] = { raw: String(col), bold: true, bg: "#eef6f2" };
    });
    (res.rows || []).slice(0, 10000).forEach((row, rIdx) => {
      row.forEach((val, c) => {
        if (val !== "" && val != null) cells[`${rIdx + 1},${c}`] = { raw: String(val) };
      });
    });
    const name = `SQL结果_${this.state.sheets.length + 1}`;
    this.state.sheets.push({ name, merges: [], cells });
    this.state.activeSheetIdx = this.state.sheets.length - 1;
    this.pageStartRow = 0;
    this.recalcAndRender();
    showToast(`已将 SQL 查询结果生成为新工作表「${name}」`);
    this.notifyChanged();
  },

  exportSqlResultCsv() {
    const res = this._lastSqlResult;
    if (!res || !res.columns?.length) return;
    const grid = [res.columns, ...(res.rows || [])];
    triggerDownload(`${this.state.title}_sql结果.csv`, exportCsv(grid), "text/csv;charset=utf-8");
    showToast(`已导出 SQL 查询结果 CSV（${(res.rows?.length || 0).toLocaleString()} 行）`);
  },

  highlightSelectionInDom() {
    if (!this.tableEl) return;
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const { r: ar, c: ac } = this.state.activeCell;
    this.tableEl.querySelectorAll("td[data-r]").forEach(td => {
      const r = Number(td.getAttribute("data-r"));
      const c = Number(td.getAttribute("data-c"));
      td.classList.toggle("in-selection", r >= r1 && r <= r2 && c >= c1 && c <= c2);
      td.classList.toggle("active-cell", r === ar && c === ac);
    });
  },

  startInlineEdit(r, c) {
    const td = this.tableEl?.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
    if (!td) return;
    this.editingCoord = { r, c };
    const raw = this.getCellRawForSheet(this.currentSheet(), r, c);
    td.innerHTML = `<input type="text" class="excel-cell-editor" id="excel-active-editor"/>`;
    const inp = td.querySelector("input");
    inp.value = raw;
    inp.focus();
    inp.select();
    inp.onkeydown = (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        this.commitInlineEdit();
        this.moveActiveCell(1, 0);
      } else if (e.key === "Escape") {
        this.editingCoord = null;
        this.renderGrid();
      }
    };
    inp.onblur = () => {
      if (this.editingCoord) this.commitInlineEdit();
    };
  },

  commitInlineEdit() {
    if (!this.editingCoord) return;
    const { r, c } = this.editingCoord;
    const inp = document.getElementById("excel-active-editor");
    const val = inp ? inp.value : "";
    this.editingCoord = null;
    this.setCellRaw(r, c, val);
  },

  updateFormulaBarAndStats() {
    const { r, c } = this.state.activeCell;
    const sheet = this.currentSheet();
    if (this.coordBox) this.coordBox.textContent = `${colIndexToLetter(c)}${r + 1}`;
    if (this.formulaInput) this.formulaInput.value = this.getCellRawForSheet(sheet, r, c);

    const statEl = document.getElementById("status-metric-primary");
    if (this.isBigSheet(sheet)) {
      if (statEl && document.getElementById("studio-excel")?.classList.contains("active")) {
        statEl.textContent = `${colIndexToLetter(c)}${r + 1} · ${this.ROWS.toLocaleString()} 行 × ${this.COLS} 列`;
      }
      return;
    }

    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const nums = [];
    let nonEmpty = 0;
    for (let rr = r1; rr <= r2; rr++) {
      for (let cc = c1; cc <= c2; cc++) {
        const cell = sheet.cells[`${rr},${cc}`];
        if (cell && cell.value !== "" && cell.value != null) {
          nonEmpty++;
          if (!cell.isIdShield && typeof cell.value === "number" && Number.isFinite(cell.value)) nums.push(cell.value);
        }
      }
    }
    if (statEl && document.getElementById("studio-excel")?.classList.contains("active")) {
      if (nums.length > 0) {
        const sum = nums.reduce((a, b) => a + b, 0);
        const avg = sum / nums.length;
        const fmtN = (n) => n.toLocaleString("zh-CN", { maximumFractionDigits: 2 });
        const extra = nums.length > 1 ? ` · 最小 ${fmtN(Math.min(...nums))} · 最大 ${fmtN(Math.max(...nums))}` : "";
        statEl.textContent = `计数 ${nonEmpty} · 求和 ${fmtN(sum)} · 均值 ${fmtN(avg)}${extra}`;
      } else {
        statEl.textContent = `${colIndexToLetter(c)}${r + 1} · ${this.ROWS.toLocaleString()} 行 × ${this.COLS} 列`;
      }
    }
  },

  renderChart() {
    if (!this.chartPanel || !this.chartSvgWrap) return;
    this.chartPanel.classList.toggle("open", this.state.showChart);
    if (!this.state.showChart) return;

    const sheet = this.currentSheet();
    const [p1, p2] = (this.state.chartRange || "A2:B7").split(":");
    const a = parseCellRef(p1) || { r: 1, c: 0 };
    const b = parseCellRef(p2) || { r: 6, c: 1 };
    const r1 = Math.min(a.r, b.r), r2 = Math.min(Math.max(a.r, b.r), Math.min(a.r, b.r) + 30);
    const labelCol = Math.min(a.c, b.c), valCol = Math.max(a.c, b.c);

    const items = [];
    for (let r = r1; r <= r2; r++) {
      const rawLabel = this.isBigSheet(sheet) ? this.getCellRawForSheet(sheet, r, labelCol) : sheet.cells[`${r},${labelCol}`]?.value;
      const rawVal = this.isBigSheet(sheet) ? this.getCellRawForSheet(sheet, r, valCol) : sheet.cells[`${r},${valCol}`]?.value;
      const label = String(rawLabel ?? `行${r + 1}`);
      const val = Number(rawVal);
      if (Number.isFinite(val)) items.push({ label: label.slice(0, 8), val });
    }

    if (items.length === 0) {
      this.chartSvgWrap.innerHTML = `<div style="padding:24px;text-align:center;color:var(--ink-tertiary);font-size:12.5px;">框选含数值区域后点击「图表」生成可视化</div>`;
      return;
    }

    const maxV = Math.max(...items.map(i => Math.abs(i.val)), 1);
    const W = 336, H = 230;
    let svgInner = "";

    if (this.state.chartType === "donut") {
      const total = items.reduce((acc, x) => acc + Math.max(0, x.val), 0) || 1;
      const palette = ["#1e6b4b", "#d4a86a", "#2563eb", "#9a5b3c", "#475569", "#0d9488"];
      const R = 64, CX = 106, CY = 112, C = 2 * Math.PI * R;
      let offset = 0;
      items.forEach((it, idx) => {
        const len = (Math.max(0, it.val) / total) * C;
        const col = palette[idx % palette.length];
        svgInner += `<circle cx="${CX}" cy="${CY}" r="${R}" fill="none" stroke="${col}" stroke-width="22" stroke-dasharray="${len} ${C - len}" stroke-dashoffset="${-offset}" transform="rotate(-90 ${CX} ${CY})"/>`;
        svgInner += `<rect x="200" y="${42 + idx * 26}" width="10" height="10" rx="2" fill="${col}"/>`;
        svgInner += `<text x="216" y="${51 + idx * 26}" fill="currentColor" font-size="11">${escapeXml(it.label)} (${Math.round(it.val / total * 100)}%)</text>`;
        offset += len;
      });
    } else if (this.state.chartType === "line") {
      const pts = items.map((it, idx) => ({
        x: 36 + (idx / Math.max(1, items.length - 1)) * (W - 68),
        y: 186 - (it.val / maxV) * 136,
        ...it
      }));
      const poly = pts.map(p => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
      svgInner += `<line x1="28" y1="186" x2="${W - 20}" y2="186" stroke="currentColor" stroke-opacity="0.18"/>`;
      svgInner += `<polyline fill="none" stroke="var(--mod-excel)" stroke-width="2.5" points="${poly}"/>`;
      pts.forEach(p => {
        svgInner += `<circle cx="${p.x}" cy="${p.y}" r="4" fill="var(--mod-excel)"/>`;
        svgInner += `<text x="${p.x}" y="${p.y - 9}" text-anchor="middle" fill="currentColor" font-size="10.5" font-weight="600">${p.val}</text>`;
        svgInner += `<text x="${p.x}" y="206" text-anchor="middle" fill="currentColor" fill-opacity="0.68" font-size="10">${escapeXml(p.label)}</text>`;
      });
    } else {
      const barW = Math.min(36, Math.floor((W - 56) / items.length) - 10);
      const step = (W - 48) / items.length;
      svgInner += `<line x1="24" y1="188" x2="${W - 18}" y2="188" stroke="currentColor" stroke-opacity="0.18"/>`;
      items.forEach((it, idx) => {
        const h = Math.max(4, (Math.max(0, it.val) / maxV) * 136);
        const x = 28 + idx * step + (step - barW) / 2;
        const y = 188 - h;
        svgInner += `<rect x="${x}" y="${y}" width="${barW}" height="${h}" rx="4" fill="var(--mod-excel)" fill-opacity="0.86"/>`;
        svgInner += `<text x="${x + barW / 2}" y="${y - 6}" text-anchor="middle" fill="currentColor" font-size="10.5" font-weight="600">${it.val}</text>`;
        svgInner += `<text x="${x + barW / 2}" y="206" text-anchor="middle" fill="currentColor" fill-opacity="0.7" font-size="10">${escapeXml(it.label)}</text>`;
      });
    }

    document.getElementById("excel-chart-heading").textContent = this.state.chartTitle || "实时联动图表";
    this.chartSvgWrap.innerHTML = `<svg viewBox="0 0 ${W} ${H}" style="width:100%;height:auto;color:var(--ink-primary);">${svgInner}</svg>`;
  },

  loadTemplatePayload(payload) {
    this.undoStack = [];
    this.redoStack = [];
    this._bigPageCache = null;
    this._bigPageLRU.clear();
    this.pageStartRow = 0;
    this.state.colWidths = {};
    this.state.title = payload.title || "未命名轻氧表格";
    this.state.showChart = false;
    this.state.chartType = payload.chartType || "bar";
    this.state.chartRange = payload.chartRange || "A2:B7";
    this.state.chartTitle = payload.chartTitle || "实时联动数据图";
    const tplDataBars = payload.dataBarsCol ?? -1;
    this.state.dataBarsCol = tplDataBars;
    this.state.heatScaleCol = -1;
    this.state.freezeHeader = true;
    this.state.freezeFirstCol = false;
    this.state.filterQuery = "";
    this.state.activeSheetIdx = 0;
    this.state.activeCell = { r: 0, c: 0 };
    this.state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    this.state.sheets = JSON.parse(JSON.stringify(payload.sheets)).map((s, idx) => ({
      name: s.name || "Sheet1",
      merges: s.merges || [],
      dataBarsCol: idx === 0 ? tplDataBars : -1,
      heatScaleCol: -1,
      cells: s.cells || {}
    }));
    this.syncActiveSheetLayout();
    this.recalcAndRender();
  },

  extractGrid2D() {
    const sheet = this.currentSheet();
    if (this.isBigSheet(sheet)) {
      return (this._bigPageCache?.rows || []).map(r => r.values || []);
    }
    let maxR = 0, maxC = 0;
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (cell && (cell.raw || cell.value !== "")) {
        const comma = k.indexOf(",");
        const r = Number(k.slice(0, comma));
        const c = Number(k.slice(comma + 1));
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
      }
    }
    const grid = [];
    for (let r = 0; r <= maxR; r++) {
      const row = [];
      for (let c = 0; c <= maxC; c++) row.push(sheet.cells[`${r},${c}`]?.value ?? "");
      grid.push(row);
    }
    return grid;
  },

  async saveDocument({ format = "xlsx", baseName = "", directPath = "", saveAs = false } = {}) {
    const title = (baseName || this.state.title || "未命名表格").trim();
    if (baseName) this.state.title = title;
    const opts = { directPath, saveAs };
    const sheet = this.currentSheet();

    if (format === "csv" || (this.isBigSheet(sheet) && format !== "json" && format !== "pdf")) {
      if (this.isBigSheet(sheet) && sheet.remoteSessionId) {
        const resp = await fetch("/api/bigsheet/export-csv", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            sessionId: sheet.remoteSessionId,
            sheetIdx: sheet.remoteSheetIdx ?? this.state.activeSheetIdx,
            filename: `${title}.csv`
          })
        });
        const res = await resp.json();
        if (res?.ok) {
          showToast(`已流式直存 ${(res.rows || 0).toLocaleString()} 行至 ${res.savedPath}`);
          return { ok: true, savedPath: res.savedPath, filename: `${title}.csv` };
        }
        return { ok: false, canceled: !!res?.canceled, error: res?.error };
      }
      return saveFileSmart(`${title}.csv`, exportCsv(this.extractGrid2D()), "text/csv;charset=utf-8", opts);
    }
    if (format === "json") {
      const grid = this.extractGrid2D();
      const headers = grid[0] || [];
      const objs = grid.slice(1).map(row => {
        const o = {};
        headers.forEach((h, i) => { o[h || `col_${i + 1}`] = row[i]; });
        return o;
      });
      return saveFileSmart(`${title}.json`, JSON.stringify(objs, null, 2), "application/json;charset=utf-8", opts);
    }
    if (format === "pdf") {
      const lines = this.extractGrid2D().slice(0, 200).map(r => r.join("   |   "));
      const pdfBytes = buildPdfBinary(buildRasterizedTextPages([{ title, textLines: lines }], { landscape: true }), title);
      return saveFileSmart(`${title}.pdf`, pdfBytes, "application/pdf", opts);
    }
    if (sheet) {
      sheet.colWidths = { ...this.state.colWidths };
      sheet.freeze = (this.state.freezeHeader || this.state.freezeFirstCol)
        ? { row: this.state.freezeHeader ? 1 : 0, col: this.state.freezeFirstCol ? 1 : 0 }
        : null;
    }
    const bytes = exportXlsx(this.state.sheets);
    return saveFileSmart(`${title}.xlsx`, bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", opts);
  },

  exportAsXlsx() {
    if (this.isBigSheet()) {
      showToast("超大表格请使用「导出 .csv」流式直存磁盘，避免浏览器内存溢出", "i");
      return;
    }
    const sheet = this.currentSheet();
    if (sheet) {
      sheet.colWidths = { ...this.state.colWidths };
      sheet.freeze = (this.state.freezeHeader || this.state.freezeFirstCol)
        ? { row: this.state.freezeHeader ? 1 : 0, col: this.state.freezeFirstCol ? 1 : 0 }
        : null;
    }
    const bytes = exportXlsx(this.state.sheets);
    triggerDownload(`${this.state.title}.xlsx`, bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    showToast(`已导出标准 Excel 工作簿 (${this.state.title}.xlsx)`);
  },

  async exportAsCsv() {
    const sheet = this.currentSheet();
    if (this.isBigSheet(sheet)) {
      if (sheet.remoteSessionId) {
        try {
          const resp = await fetch("/api/bigsheet/export-csv", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              sessionId: sheet.remoteSessionId,
              sheetIdx: sheet.remoteSheetIdx ?? this.state.activeSheetIdx,
              filename: `${this.state.title}.csv`
            })
          });
          const res = await resp.json();
          if (res?.canceled) return;
          if (!res?.ok) throw new Error(res?.error || "导出失败");
          showToast(`已流式直存 ${(res.rows || 0).toLocaleString()} 行至 ${res.savedPath}`);
        } catch (err) {
          showToast(`大表格导出失败：${err.message}`, "!");
        }
        return;
      }
      if (Array.isArray(sheet.bigRows)) {
        const parts = ["\uFEFF"];
        const edits = sheet.edits || {};
        for (let r = 0; r < sheet.bigRows.length; r++) {
          const cols = this.decodeBigRowValues(sheet.bigRows[r] || "");
          for (let c = 0; c < this.COLS; c++) {
            const ek = `${r},${c}`;
            if (Object.prototype.hasOwnProperty.call(edits, ek)) cols[c] = edits[ek];
          }
          parts.push(cols.map(v => {
            const s = String(v ?? "");
            return (s.includes(",") || s.includes('"') || s.includes("\n")) ? `"${s.replace(/"/g, '""')}"` : s;
          }).join(",") + "\r\n");
        }
        const blob = new Blob(parts, { type: "text/csv;charset=utf-8" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `${this.state.title}.csv`;
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 4000);
        showToast(`已导出 ${sheet.bigRows.length.toLocaleString()} 行 CSV (${this.state.title}.csv)`);
        return;
      }
    }
    triggerDownload(`${this.state.title}.csv`, exportCsv(this.extractGrid2D()), "text/csv;charset=utf-8");
    showToast(`已导出 UTF-8 BOM CSV (${this.state.title}.csv)`);
  },

  exportAsJson() {
    const grid = this.extractGrid2D();
    const headers = grid[0] || [];
    const objs = grid.slice(1).map(row => {
      const o = {};
      headers.forEach((h, i) => { o[h || `col_${i + 1}`] = row[i]; });
      return o;
    });
    triggerDownload(`${this.state.title}.json`, JSON.stringify(objs, null, 2), "application/json;charset=utf-8");
    showToast(`已导出 JSON (${this.state.title}.json)`);
  },

  exportAsPdf() {
    const lines = this.extractGrid2D().slice(0, 200).map(r => r.join("   |   "));
    const pdfBytes = buildPdfBinary(buildRasterizedTextPages([{ title: this.state.title, textLines: lines }], { landscape: true }), this.state.title);
    triggerDownload(`${this.state.title}.pdf`, pdfBytes, "application/pdf");
    showToast(`已导出 PDF (${this.state.title}.pdf)`);
  },

  async loadRemoteBigSheet(meta) {
    this.undoStack = [];
    this.redoStack = [];
    this._bigPageCache = null;
    this._bigPageLRU.clear();
    this.pageStartRow = 0;
    this.state.filterQuery = "";
    this.state.colWidths = {};
    this.state.dataBarsCol = -1;
    this.state.heatScaleCol = -1;
    this.state.activeCell = { r: 0, c: 0 };
    this.state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    this.state.showChart = false;
    const filterInp = document.getElementById("excel-filter-input");
    if (filterInp) filterInp.value = "";

    const theme = parseOoxmlTheme(meta.themeXml || "");
    const { cellXfs, defaultFont } = meta.stylesXml
      ? parseXlsxStylesXml(meta.stylesXml, theme.colors)
      : { cellXfs: [], defaultFont: {} };

    const rawSheets = Array.isArray(meta.sheets) && meta.sheets.length > 0 ? meta.sheets : [{ idx: 0, name: "Sheet1", totalRows: 0, totalCols: 12, header: [] }];
    this.state.sheets = rawSheets.map(s => ({
      name: s.name || `Sheet${s.idx + 1}`,
      merges: Array.isArray(s.merges) ? s.merges : [],
      colWidths: s.colWidths && typeof s.colWidths === "object" ? s.colWidths : {},
      rowHeights: s.rowHeights && typeof s.rowHeights === "object" ? s.rowHeights : {},
      hiddenCols: s.hiddenCols && typeof s.hiddenCols === "object" ? s.hiddenCols : {},
      hiddenRows: s.hiddenRows && typeof s.hiddenRows === "object" ? s.hiddenRows : {},
      defaultColWidthPx: Number(s.defaultColWidthPx) || 0,
      defaultRowHeightPx: Number(s.defaultRowHeightPx) || 0,
      defaultFontSize: (defaultFont && defaultFont.fontSize > 0) ? defaultFont.fontSize : 11,
      defaultFontFamily: (defaultFont && defaultFont.fontFamily) || "",
      freeze: s.freeze || null,
      isImported: true,
      dataBarsCol: -1,
      heatScaleCol: -1,
      cellXfs,
      date1904: !!meta.date1904,
      cells: {},
      isBig: true,
      remoteSessionId: meta.sessionId,
      remoteSheetIdx: s.idx,
      totalRows: s.totalRows || 0,
      totalCols: s.totalCols || 12,
      headerValues: s.header || [],
      edits: {}
    }));
    this.state.activeSheetIdx = 0;
    this.state.title = (meta.filename || "大数据表格").replace(/\.[^.]+$/, "");
    this.syncActiveSheetLayout();
    this.recalcAndRender();
    const scroller = this.tableEl?.closest(".excel-grid-scroll");
    if (scroller) { scroller.scrollTop = 0; scroller.scrollLeft = 0; }
    const firstRows = this.state.sheets[0]?.totalRows || 0;
    showToast(`⚡ 流式引擎已就绪：${meta.filename}（${firstRows.toLocaleString()} 行 × ${this.COLS} 列）`);
  },

  async importFile(file, detected = null) {
    const name = file.name.toLowerCase();
    const kind = detected?.kind || "";
    this.undoStack = [];
    this.redoStack = [];
    this._bigPageCache = null;
    this._bigPageLRU.clear();
    this.pageStartRow = 0;
    this.state.filterQuery = "";
    this.state.colWidths = {};
    this.state.dataBarsCol = -1;
    this.state.heatScaleCol = -1;
    this.state.activeCell = { r: 0, c: 0 };
    this.state.selection = { r1: 0, c1: 0, r2: 0, c2: 0 };
    this.state.showChart = false;
    const filterInp = document.getElementById("excel-filter-input");
    if (filterInp) filterInp.value = "";

    const updateProgress = (msg) => {
      if (this.diagPill) {
        this.diagPill.style.display = "inline-flex";
        this.diagPill.textContent = msg;
      }
    };

    if (kind === "xlsx" || name.endsWith(".xlsx")) {
      // Stream directly from Blob for large .xlsx (>4MB) to avoid giant contiguous ArrayBuffer!
      const useBlobStream = typeof Blob !== "undefined" && file instanceof Blob && !detected?.buffer;
      const source = useBlobStream ? file : (detected?.buffer ?? file);
      const sheets = await importXlsxBuffer(source, {
        onProgress: ({ sheetName, rowsParsed }) => updateProgress(`⚡ 流式解析 ${sheetName}：${rowsParsed.toLocaleString()} 行...`)
      });
      this.state.sheets = sheets.map(s => ({ ...s, merges: s.merges || [], dataBarsCol: -1, heatScaleCol: -1 }));
    } else if (kind === "ods" || name.endsWith(".ods")) {
      this.state.sheets = (await importOdsBuffer(detected?.buffer ?? await file.arrayBuffer())).map(s => ({ ...s, merges: [], isImported: true, dataBarsCol: -1, heatScaleCol: -1 }));
    } else if (kind === "json" || name.endsWith(".json")) {
      this.state.sheets = [{ name: "JSON数据表", merges: [], isImported: true, dataBarsCol: -1, heatScaleCol: -1, cells: jsonToSheetCells(detected?.text ?? await file.text()) }];
    } else {
      const isTsv = kind === "tsv" || name.endsWith(".tsv");
      const fileSize = typeof file?.size === "number" ? file.size : 0;
      if (fileSize > 3 * 1024 * 1024 && typeof file.slice === "function") {
        // Multi-million-row CSV/TSV browser streaming indexer (8 bytes/row RAM!)
        const idx = await indexLargeDelimitedFile(file, isTsv, ({ rowsIndexed }) => {
          updateProgress(`⚡ 流式索引：已扫描 ${rowsIndexed.toLocaleString()} 行...`);
        });
        this.state.sheets = [{
          name: file.name,
          merges: [],
          isImported: true,
          dataBarsCol: -1,
          heatScaleCol: -1,
          cells: {},
          isBig: true,
          blobFile: file,
          blobIndex: idx,
          totalRows: idx.totalRows,
          totalCols: idx.totalCols,
          headerValues: idx.headerValues,
          edits: {}
        }];
      } else {
        const text = detected?.text ?? await file.text();
        const rows = isTsv
          ? text.replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").split("\n").filter(l => l !== "").map(l => l.split("\t"))
          : parseCsv(text);
        if (rows.length > 20_000) {
          const bigRows = rows.map(r => r.join("\x1f"));
          const maxC = rows.slice(0, 50).reduce((m, r) => Math.max(m, r.length), 1);
          this.state.sheets = [{
            name: "导入数据",
            merges: [],
            isImported: true,
            dataBarsCol: -1,
            heatScaleCol: -1,
            cells: {},
            isBig: true,
            bigRows,
            totalRows: bigRows.length,
            totalCols: maxC,
            headerValues: rows[0] || [],
            edits: {}
          }];
        } else {
          const cells = {};
          for (let r = 0; r < rows.length; r++) {
            const row = rows[r];
            for (let c = 0; c < row.length; c++) {
              const val = row[c];
              if (val !== "") cells[`${r},${c}`] = { raw: val, bold: r === 0 };
            }
          }
          this.state.sheets = [{ name: "导入数据", merges: [], isImported: true, dataBarsCol: -1, heatScaleCol: -1, cells }];
        }
      }
    }
    let initialSheetIdx = this.state.sheets.findIndex(s => s && s.isActiveTab && !s.isHiddenSheet);
    if (initialSheetIdx < 0) initialSheetIdx = this.state.sheets.findIndex(s => s && !s.isHiddenSheet);
    this.state.activeSheetIdx = initialSheetIdx >= 0 ? initialSheetIdx : 0;
    this.state.title = file.name.replace(/\.[^.]+$/, "") || "导入数据表";
    this.syncActiveSheetLayout();
    this.recalcAndRender();
    const scroller = this.tableEl?.closest(".excel-grid-scroll");
    if (scroller) { scroller.scrollTop = 0; scroller.scrollLeft = 0; }
    const rowNote = this.ROWS > this.PAGE_ROWS ? `（${this.ROWS.toLocaleString()} 行 · 流式分页）` : "";
    showToast(`已载入 ${file.name}${rowNote}`);
  },

  getSerializableState() {
    if (this.isBigSheet()) {
      return { title: this.state.title, sheets: [] };
    }
    const totalCells = Object.keys(this.currentSheet()?.cells || {}).length;
    if (totalCells > 15_000) {
      return { title: this.state.title, sheets: [] };
    }
    return this.state;
  },

  captureTabState() {
    const scroller = this.tableEl?.closest(".excel-grid-scroll");
    const clonedSheets = (this.state.sheets || []).map(s => (
      s && s.isBig ? s : JSON.parse(JSON.stringify(s))
    ));
    return {
      state: {
        ...this.state,
        activeCell: { ...(this.state.activeCell || { r: 0, c: 0 }) },
        selection: { ...(this.state.selection || { r1: 0, c1: 0, r2: 0, c2: 0 }) },
        colWidths: { ...(this.state.colWidths || {}) },
        sheets: clonedSheets
      },
      ROWS: this.ROWS,
      COLS: this.COLS,
      pageStartRow: this.pageStartRow || 0,
      undoStack: [...(this.undoStack || [])],
      redoStack: [...(this.redoStack || [])],
      _bigPageCache: this._bigPageCache || null,
      _bigPageLRU: new Map(this._bigPageLRU || []),
      _lastSqlResult: this._lastSqlResult || null,
      sqlOpen: this.sqlPanelEl?.classList?.contains("open") || false,
      sqlQuery: document.getElementById("excel-sql-input")?.value || "",
      scrollTop: scroller?.scrollTop || 0,
      scrollLeft: scroller?.scrollLeft || 0
    };
  },

  restoreTabState(snap) {
    if (!snap || !snap.state) return;
    this.closeFindBar?.();
    this.editingCoord = null;
    const restoredSheets = (snap.state.sheets || []).map(s => (
      s && s.isBig ? s : JSON.parse(JSON.stringify(s))
    ));
    this.state = {
      ...this.state,
      ...snap.state,
      activeCell: { ...(snap.state.activeCell || { r: 0, c: 0 }) },
      selection: { ...(snap.state.selection || { r1: 0, c1: 0, r2: 0, c2: 0 }) },
      colWidths: { ...(snap.state.colWidths || {}) },
      sheets: restoredSheets.length ? restoredSheets : [{ name: "Sheet1", merges: [], cells: {} }]
    };
    this.ROWS = snap.ROWS || this.MIN_ROWS;
    this.COLS = snap.COLS || this.MIN_COLS;
    this.pageStartRow = snap.pageStartRow || 0;
    this.undoStack = [...(snap.undoStack || [])];
    this.redoStack = [...(snap.redoStack || [])];
    this._bigPageCache = snap._bigPageCache || null;
    this._bigPageLRU = new Map(snap._bigPageLRU || []);
    this._lastSqlResult = snap._lastSqlResult || null;

    const sqlInp = document.getElementById("excel-sql-input");
    if (sqlInp && typeof snap.sqlQuery === "string") sqlInp.value = snap.sqlQuery;
    if (typeof this.toggleSqlPanel === "function") this.toggleSqlPanel(!!snap.sqlOpen);

    this.syncActiveSheetLayout();
    this.recalcAndRender();
    requestAnimationFrame(() => {
      const scroller = this.tableEl?.closest(".excel-grid-scroll");
      if (scroller) {
        scroller.scrollTop = snap.scrollTop || 0;
        scroller.scrollLeft = snap.scrollLeft || 0;
      }
    });
  },

  notifyChanged() {
    if (this.onChangeCallback) this.onChangeCallback();
  }
};
