/* ==========================================================================
   AirOffice (轻氧办公) — AirSheet: Full-Featured Excel Spreadsheet Engine
   115+ Excel Functions · Cross-Sheet Refs · Wildcards · Formula Autocomplete
   Smart Drag Fill Handle · Column AutoFilter · Conditional Formatting · Data
   Validation · Comments · Multi-Level Sort · Right-Click Context Menu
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
  excelSerialToDateParts,
  parseOoxmlTheme,
  ooxmlColorLuminance,
  resolveOfficeFontCss,
  buildOfficeFontOptionsHtml,
  buildOfficeFontSizeOptionsHtml,
  ensureFontOptionInSelect,
  extractPrimaryFontName
} from "../core/ooxml_common.js";
import { parseXlsxStylesXml } from "../core/ooxml_excel.js";
import { computeExcelSelectionSummary } from "../core/office_power_tools.js";
import {
  computeDescriptiveStats,
  solveGoalSeek,
  applyColumnTransform,
  renderSparklineSvg
} from "../core/studio_pro_engines.js";
import { showToast, openModal } from "../core/vault.js";

/* ---------- 1. Smart Long-Number, 18-Digit ID & '123E45' SKU Shield ---------- */
export function isProtectedLongId(raw) {
  const s = String(raw ?? "").trim();
  if (!s || s.startsWith("=")) return false;
  if (s.startsWith("'")) return true;
  if (/^\d{17}[\dXx]$/.test(s)) return true;
  if (/^\d{12,}$/.test(s)) return true;
  if (/^0\d+$/.test(s)) return true;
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
  if (isProtectedLongId(s)) return s;
  if (/^\d{1,2}[-/]\d{1,2}$/.test(s.trim())) return s.trim();
  if (/^[+-]?\d+(\.\d+)?$/.test(s.trim())) return Number(s.trim());
  return s;
}

/* ---------- 2. Formula Ref Shifting & Autocomplete Catalog (115+ Functions) ---------- */
export function shiftFormulaRefs(formula, dr, dc) {
  const s = String(formula ?? "");
  if (!s.startsWith("=") || (dr === 0 && dc === 0)) return s;
  let out = "=";
  let i = 1;
  while (i < s.length) {
    if (s[i] === '"') {
      let j = i + 1;
      while (j < s.length) {
        if (s[j] === '"' && s[j + 1] === '"') { j += 2; continue; }
        if (s[j] === '"') { j++; break; }
        j++;
      }
      out += s.slice(i, j);
      i = j;
      continue;
    }
    if (s[i] === "'") {
      let j = i + 1;
      while (j < s.length) {
        if (s[j] === "'" && s[j + 1] === "'") { j += 2; continue; }
        if (s[j] === "'") { j++; break; }
        j++;
      }
      out += s.slice(i, j);
      i = j;
      continue;
    }
    const rest = s.slice(i);
    // Match optional sheet prefix + cell ref (avoid matching function names followed by '(')
    const m = rest.match(/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/);
    if (m && (i === 1 || !/[A-Za-z0-9_.]/.test(s[i - 1]))) {
      const [, cLock, colStr, rLock, rowStr] = m;
      const newC = cLock ? letterToColIndex(colStr) : Math.max(0, letterToColIndex(colStr) + dc);
      const newR = rLock ? Number(rowStr) - 1 : Math.max(0, Number(rowStr) - 1 + dr);
      out += `${cLock}${colIndexToLetter(newC)}${rLock}${newR + 1}`;
      i += m[0].length;
      continue;
    }
    out += s[i++];
  }
  return out;
}

export const EXCEL_FUNCTION_CATALOG = [
  // Lookup & Reference
  { name: "VLOOKUP", syntax: "VLOOKUP(查找值, 区域, 列序数, [精确匹配0/近似1])", cat: "查找", desc: "按首列纵向查找并返回指定列值" },
  { name: "HLOOKUP", syntax: "HLOOKUP(查找值, 区域, 行序数, [精确匹配0/近似1])", cat: "查找", desc: "按首行横向查找并返回指定行值" },
  { name: "XLOOKUP", syntax: "XLOOKUP(查找值, 查找数组, 返回数组, [未找到值], [匹配模式])", cat: "查找", desc: "现代双向查找，支持通配符与默认值" },
  { name: "LOOKUP", syntax: "LOOKUP(查找值, 查找向量, [结果向量])", cat: "查找", desc: "在有序单行/单列向量中近似查找" },
  { name: "INDEX", syntax: "INDEX(区域, 行号, [列号])", cat: "查找", desc: "返回区域中指定行列位置的单元格值" },
  { name: "MATCH", syntax: "MATCH(查找值, 查找区域, [匹配类型0/1/-1])", cat: "查找", desc: "返回目标值在区域中的相对位置" },
  { name: "CHOOSE", syntax: "CHOOSE(索引号, 值1, 值2, ...)", cat: "查找", desc: "根据索引号从参数列表中选值" },
  { name: "INDIRECT", syntax: "INDIRECT(引用文本)", cat: "查找", desc: "将文本字符串动态解析为单元格引用" },
  { name: "OFFSET", syntax: "OFFSET(基点, 行偏移, 列偏移)", cat: "查找", desc: "返回相对参考位置的偏移单元格" },
  { name: "ROW", syntax: "ROW([引用])", cat: "查找", desc: "返回单元格的行号" },
  { name: "COLUMN", syntax: "COLUMN([引用])", cat: "查找", desc: "返回单元格的列号" },
  { name: "ROWS", syntax: "ROWS(区域)", cat: "查找", desc: "返回区域包含的行数" },
  { name: "COLUMNS", syntax: "COLUMNS(区域)", cat: "查找", desc: "返回区域包含的列数" },
  { name: "ADDRESS", syntax: "ADDRESS(行号, 列号, [绝对类型])", cat: "查找", desc: "按行列号生成单元格地址文本" },
  { name: "UNIQUE", syntax: "UNIQUE(区域)", cat: "查找", desc: "提取区域中的唯一不重复值" },
  { name: "SORT", syntax: "SORT(区域, [排序列], [升序1/降序-1])", cat: "查找", desc: "对区域内容进行排序" },
  { name: "FILTER", syntax: "FILTER(区域, 条件数组, [无结果时])", cat: "查找", desc: "按条件筛选区域数据" },
  { name: "FORMULATEXT", syntax: "FORMULATEXT(单元格)", cat: "查找", desc: "以文本形式显示单元格公式" },
  // Math & Conditional
  { name: "SUM", syntax: "SUM(数值1, [数值2], ...)", cat: "数学", desc: "计算所有数值之和" },
  { name: "SUMIF", syntax: "SUMIF(条件区域, 条件, [求和区域])", cat: "数学", desc: "按单个条件求和（支持通配符）" },
  { name: "SUMIFS", syntax: "SUMIFS(求和区域, 条件区域1, 条件1, ...)", cat: "数学", desc: "按多个条件求和" },
  { name: "SUMPRODUCT", syntax: "SUMPRODUCT(数组1, [数组2], ...)", cat: "数学", desc: "数组对应元素相乘并求和" },
  { name: "SUMSQ", syntax: "SUMSQ(数值1, ...)", cat: "数学", desc: "计算参数的平方和" },
  { name: "SUBTOTAL", syntax: "SUBTOTAL(功能代码, 区域)", cat: "数学", desc: "分类汇总（1平均/2计数/4最大/5最小/9求和）" },
  { name: "PRODUCT", syntax: "PRODUCT(数值1, ...)", cat: "数学", desc: "计算所有参数乘积" },
  { name: "ROUND", syntax: "ROUND(数值, 小数位数)", cat: "数学", desc: "四舍五入到指定位数" },
  { name: "ROUNDUP", syntax: "ROUNDUP(数值, 小数位数)", cat: "数学", desc: "远离零值向上舍入" },
  { name: "ROUNDDOWN", syntax: "ROUNDDOWN(数值, 小数位数)", cat: "数学", desc: "趋近零值向下舍入" },
  { name: "INT", syntax: "INT(数值)", cat: "数学", desc: "向下取最接近整数" },
  { name: "TRUNC", syntax: "TRUNC(数值, [位数])", cat: "数学", desc: "截断小数部分保留指定位数" },
  { name: "CEILING", syntax: "CEILING(数值, 基数)", cat: "数学", desc: "向上舍入为基数的最近倍数" },
  { name: "FLOOR", syntax: "FLOOR(数值, 基数)", cat: "数学", desc: "向下舍入为基数的最近倍数" },
  { name: "MROUND", syntax: "MROUND(数值, 基数)", cat: "数学", desc: "四舍五入到指定基数的倍数" },
  { name: "ABS", syntax: "ABS(数值)", cat: "数学", desc: "返回绝对值" },
  { name: "SIGN", syntax: "SIGN(数值)", cat: "数学", desc: "返回数值符号（1/0/-1）" },
  { name: "SQRT", syntax: "SQRT(数值)", cat: "数学", desc: "返回正平方根" },
  { name: "POWER", syntax: "POWER(底数, 指数)", cat: "数学", desc: "计算乘幂" },
  { name: "MOD", syntax: "MOD(被除数, 除数)", cat: "数学", desc: "返回两数相除余数" },
  { name: "QUOTIENT", syntax: "QUOTIENT(分子, 分母)", cat: "数学", desc: "返回商的整数部分" },
  { name: "LOG", syntax: "LOG(数值, [底数])", cat: "数学", desc: "返回指定底数的对数" },
  { name: "LOG10", syntax: "LOG10(数值)", cat: "数学", desc: "返回以 10 为底的对数" },
  { name: "LN", syntax: "LN(数值)", cat: "数学", desc: "返回自然对数" },
  { name: "EXP", syntax: "EXP(数值)", cat: "数学", desc: "返回 e 的 n 次幂" },
  { name: "FACT", syntax: "FACT(数值)", cat: "数学", desc: "返回非负整数阶乘" },
  { name: "COMBIN", syntax: "COMBIN(总数, 选取数)", cat: "数学", desc: "计算组合数 C(n,k)" },
  { name: "PERMUT", syntax: "PERMUT(总数, 选取数)", cat: "数学", desc: "计算排列数 P(n,k)" },
  { name: "GCD", syntax: "GCD(数值1, 数值2, ...)", cat: "数学", desc: "返回最大公约数" },
  { name: "LCM", syntax: "LCM(数值1, 数值2, ...)", cat: "数学", desc: "返回最小公倍数" },
  { name: "RAND", syntax: "RAND()", cat: "数学", desc: "返回 [0,1) 随机小数" },
  { name: "RANDBETWEEN", syntax: "RANDBETWEEN(最小值, 最大值)", cat: "数学", desc: "返回区间内随机整数" },
  { name: "PI", syntax: "PI()", cat: "数学", desc: "返回圆周率 π" },
  { name: "SIN", syntax: "SIN(弧度)", cat: "数学", desc: "正弦函数" },
  { name: "COS", syntax: "COS(弧度)", cat: "数学", desc: "余弦函数" },
  { name: "TAN", syntax: "TAN(弧度)", cat: "数学", desc: "正切函数" },
  { name: "DEGREES", syntax: "DEGREES(弧度)", cat: "数学", desc: "弧度转角度" },
  { name: "RADIANS", syntax: "RADIANS(角度)", cat: "数学", desc: "角度转弧度" },
  { name: "EVEN", syntax: "EVEN(数值)", cat: "数学", desc: "向上舍入为最接近偶数" },
  { name: "ODD", syntax: "ODD(数值)", cat: "数学", desc: "向上舍入为最接近奇数" },
  { name: "ROMAN", syntax: "ROMAN(数值)", cat: "数学", desc: "将阿拉伯数字转为罗马数字" },
  // Statistical
  { name: "AVERAGE", syntax: "AVERAGE(数值1, ...)", cat: "统计", desc: "计算算术平均值" },
  { name: "AVERAGEIF", syntax: "AVERAGEIF(区域, 条件, [平均区域])", cat: "统计", desc: "单条件求平均值" },
  { name: "AVERAGEIFS", syntax: "AVERAGEIFS(平均区域, 条件区域1, 条件1, ...)", cat: "统计", desc: "多条件求平均值" },
  { name: "MAX", syntax: "MAX(数值1, ...)", cat: "统计", desc: "返回最大值" },
  { name: "MAXIFS", syntax: "MAXIFS(最大区域, 条件区域1, 条件1, ...)", cat: "统计", desc: "多条件最大值" },
  { name: "MIN", syntax: "MIN(数值1, ...)", cat: "统计", desc: "返回最小值" },
  { name: "MINIFS", syntax: "MINIFS(最小区域, 条件区域1, 条件1, ...)", cat: "统计", desc: "多条件最小值" },
  { name: "COUNT", syntax: "COUNT(区域)", cat: "统计", desc: "统计数字单元格个数" },
  { name: "COUNTA", syntax: "COUNTA(区域)", cat: "统计", desc: "统计非空单元格个数" },
  { name: "COUNTBLANK", syntax: "COUNTBLANK(区域)", cat: "统计", desc: "统计空白单元格个数" },
  { name: "COUNTIF", syntax: "COUNTIF(区域, 条件)", cat: "统计", desc: "按单个条件计数" },
  { name: "COUNTIFS", syntax: "COUNTIFS(区域1, 条件1, ...)", cat: "统计", desc: "按多个条件计数" },
  { name: "MEDIAN", syntax: "MEDIAN(数值1, ...)", cat: "统计", desc: "返回中位数" },
  { name: "MODE", syntax: "MODE(数值1, ...)", cat: "统计", desc: "返回众数" },
  { name: "STDEV.S", syntax: "STDEV.S(区域)", cat: "统计", desc: "估算样本标准差" },
  { name: "STDEV.P", syntax: "STDEV.P(区域)", cat: "统计", desc: "计算总体标准差" },
  { name: "VAR.S", syntax: "VAR.S(区域)", cat: "统计", desc: "估算样本方差" },
  { name: "VAR.P", syntax: "VAR.P(区域)", cat: "统计", desc: "计算总体方差" },
  { name: "LARGE", syntax: "LARGE(区域, k)", cat: "统计", desc: "返回第 k 个最大值" },
  { name: "SMALL", syntax: "SMALL(区域, k)", cat: "统计", desc: "返回第 k 个最小值" },
  { name: "RANK", syntax: "RANK(数值, 区域, [降序0/升序1])", cat: "统计", desc: "返回数值在区域中的排名" },
  { name: "RANK.AVG", syntax: "RANK.AVG(数值, 区域, [顺序])", cat: "统计", desc: "返回平均排名（并列取均值）" },
  { name: "PERCENTILE", syntax: "PERCENTILE(区域, k)", cat: "统计", desc: "返回第 k 百分位数 (0~1)" },
  { name: "QUARTILE", syntax: "QUARTILE(区域, 四分位0~4)", cat: "统计", desc: "返回数据集的四分位数" },
  { name: "CORREL", syntax: "CORREL(数组1, 数组2)", cat: "统计", desc: "计算两组数据相关系数" },
  { name: "SLOPE", syntax: "SLOPE(已知Y, 已知X)", cat: "统计", desc: "计算线性回归斜率" },
  { name: "INTERCEPT", syntax: "INTERCEPT(已知Y, 已知X)", cat: "统计", desc: "计算线性回归截距" },
  { name: "FORECAST", syntax: "FORECAST(x, 已知Y, 已知X)", cat: "统计", desc: "根据线性趋势预测 Y 值" },
  // Text
  { name: "CONCAT", syntax: "CONCAT(文本1, ...)", cat: "文本", desc: "合并多个文本或区域" },
  { name: "TEXTJOIN", syntax: "TEXTJOIN(分隔符, 忽略空值, 文本1, ...)", cat: "文本", desc: "用指定分隔符合并文本" },
  { name: "TEXT", syntax: "TEXT(数值, 格式代码)", cat: "文本", desc: "按自定义格式代码将数值转为文本" },
  { name: "VALUE", syntax: "VALUE(文本)", cat: "文本", desc: "将数字文本转为数值" },
  { name: "LEFT", syntax: "LEFT(文本, [字符数])", cat: "文本", desc: "从左侧截取指定字符" },
  { name: "RIGHT", syntax: "RIGHT(文本, [字符数])", cat: "文本", desc: "从右侧截取指定字符" },
  { name: "MID", syntax: "MID(文本, 起始位, 长度)", cat: "文本", desc: "从指定位置截取子串" },
  { name: "LEN", syntax: "LEN(文本)", cat: "文本", desc: "返回文本字符数" },
  { name: "LENB", syntax: "LENB(文本)", cat: "文本", desc: "按双字节计算文本字节长度" },
  { name: "FIND", syntax: "FIND(查找串, 原文本, [起始位])", cat: "文本", desc: "区分大小写查找子串位置" },
  { name: "SEARCH", syntax: "SEARCH(查找串, 原文本, [起始位])", cat: "文本", desc: "不区分大小写且支持通配符查找" },
  { name: "SUBSTITUTE", syntax: "SUBSTITUTE(文本, 旧文本, 新文本, [第N次])", cat: "文本", desc: "替换指定子字符串" },
  { name: "REPLACE", syntax: "REPLACE(原文本, 起始位, 长度, 新文本)", cat: "文本", desc: "按位置替换文本片段" },
  { name: "TEXTBEFORE", syntax: "TEXTBEFORE(文本, 分隔符)", cat: "文本", desc: "提取分隔符之前的文本" },
  { name: "TEXTAFTER", syntax: "TEXTAFTER(文本, 分隔符)", cat: "文本", desc: "提取分隔符之后的文本" },
  { name: "TRIM", syntax: "TRIM(文本)", cat: "文本", desc: "清除首尾及多余空格" },
  { name: "CLEAN", syntax: "CLEAN(文本)", cat: "文本", desc: "删除不可打印控制字符" },
  { name: "UPPER", syntax: "UPPER(文本)", cat: "文本", desc: "转为全部大写" },
  { name: "LOWER", syntax: "LOWER(文本)", cat: "文本", desc: "转为全部小写" },
  { name: "PROPER", syntax: "PROPER(文本)", cat: "文本", desc: "英文单词首字母大写" },
  { name: "REPT", syntax: "REPT(文本, 次数)", cat: "文本", desc: "按指定次数重复文本" },
  { name: "EXACT", syntax: "EXACT(文本1, 文本2)", cat: "文本", desc: "区分大小写比较两文本是否相同" },
  { name: "CHAR", syntax: "CHAR(编码)", cat: "文本", desc: "返回编码对应字符" },
  { name: "CODE", syntax: "CODE(文本)", cat: "文本", desc: "返回首字符数字编码" },
  { name: "FIXED", syntax: "FIXED(数值, [小数位], [无逗号])", cat: "文本", desc: "按固定小数位格式化为文本" },
  { name: "RMB", syntax: "RMB(数值, [小数位])", cat: "文本", desc: "格式化为人民币 ¥ 文本" },
  // Date & Time
  { name: "TODAY", syntax: "TODAY()", cat: "日期", desc: "返回今日日期 (YYYY-MM-DD)" },
  { name: "NOW", syntax: "NOW()", cat: "日期", desc: "返回当前日期时间" },
  { name: "DATE", syntax: "DATE(年, 月, 日)", cat: "日期", desc: "按年月日构造日期" },
  { name: "TIME", syntax: "TIME(时, 分, 秒)", cat: "日期", desc: "构造时间小数 (0~1)" },
  { name: "DATEVALUE", syntax: "DATEVALUE(日期文本)", cat: "日期", desc: "将日期文本转为 Excel 序列号" },
  { name: "YEAR", syntax: "YEAR(日期)", cat: "日期", desc: "提取年份" },
  { name: "MONTH", syntax: "MONTH(日期)", cat: "日期", desc: "提取月份 (1~12)" },
  { name: "DAY", syntax: "DAY(日期)", cat: "日期", desc: "提取日 (1~31)" },
  { name: "HOUR", syntax: "HOUR(时间)", cat: "日期", desc: "提取小时 (0~23)" },
  { name: "MINUTE", syntax: "MINUTE(时间)", cat: "日期", desc: "提取分钟 (0~59)" },
  { name: "SECOND", syntax: "SECOND(时间)", cat: "日期", desc: "提取秒 (0~59)" },
  { name: "WEEKDAY", syntax: "WEEKDAY(日期, [返回类型1/2])", cat: "日期", desc: "返回星期几（类型2为周一=1..周日=7）" },
  { name: "WEEKNUM", syntax: "WEEKNUM(日期)", cat: "日期", desc: "返回一年中的第几周" },
  { name: "DATEDIF", syntax: "DATEDIF(开始日期, 结束日期, \"Y\"/\"M\"/\"D\")", cat: "日期", desc: "计算两日期间隔年/月/天数" },
  { name: "DAYS", syntax: "DAYS(结束日期, 开始日期)", cat: "日期", desc: "计算两个日期之间的天数差" },
  { name: "EDATE", syntax: "EDATE(开始日期, 月数)", cat: "日期", desc: "返回增减指定月数后的日期" },
  { name: "EOMONTH", syntax: "EOMONTH(开始日期, 月数)", cat: "日期", desc: "返回增减月数后的月末日期" },
  { name: "NETWORKDAYS", syntax: "NETWORKDAYS(开始日期, 结束日期)", cat: "日期", desc: "计算两日期之间的工作日天数" },
  { name: "WORKDAY", syntax: "WORKDAY(开始日期, 工作日数)", cat: "日期", desc: "返回增减工作日后的目标日期" },
  { name: "YEARFRAC", syntax: "YEARFRAC(开始日期, 结束日期)", cat: "日期", desc: "计算两日期占全年比例" },
  // Logical & Info
  { name: "IF", syntax: "IF(条件, 真值, 假值)", cat: "逻辑", desc: "条件判断分支" },
  { name: "IFS", syntax: "IFS(条件1, 值1, 条件2, 值2, ...)", cat: "逻辑", desc: "多分支顺序条件判断" },
  { name: "SWITCH", syntax: "SWITCH(表达式, 值1, 结果1, ..., [默认])", cat: "逻辑", desc: "按枚举值匹配返回对应结果" },
  { name: "IFERROR", syntax: "IFERROR(公式, 出错替代值)", cat: "逻辑", desc: "捕获任意公式错误并返回替代值" },
  { name: "IFNA", syntax: "IFNA(公式, NA替代值)", cat: "逻辑", desc: "仅捕获 #N/A 错误并返回替代值" },
  { name: "AND", syntax: "AND(条件1, 条件2, ...)", cat: "逻辑", desc: "全部条件为真时返回 TRUE" },
  { name: "OR", syntax: "OR(条件1, 条件2, ...)", cat: "逻辑", desc: "任一条件为真时返回 TRUE" },
  { name: "XOR", syntax: "XOR(条件1, 条件2, ...)", cat: "逻辑", desc: "逻辑异或（奇数个真为 TRUE）" },
  { name: "NOT", syntax: "NOT(条件)", cat: "逻辑", desc: "对逻辑值取反" },
  { name: "ISBLANK", syntax: "ISBLANK(值)", cat: "信息", desc: "判断是否为空单元格" },
  { name: "ISNUMBER", syntax: "ISNUMBER(值)", cat: "信息", desc: "判断是否为数字" },
  { name: "ISTEXT", syntax: "ISTEXT(值)", cat: "信息", desc: "判断是否为文本" },
  { name: "ISERROR", syntax: "ISERROR(值)", cat: "信息", desc: "判断是否为任意错误值" },
  { name: "ISNA", syntax: "ISNA(值)", cat: "信息", desc: "判断是否为 #N/A" },
  { name: "ISLOGICAL", syntax: "ISLOGICAL(值)", cat: "信息", desc: "判断是否为布尔逻辑值" },
  { name: "ISEVEN", syntax: "ISEVEN(数值)", cat: "信息", desc: "判断是否为偶数" },
  { name: "ISODD", syntax: "ISODD(数值)", cat: "信息", desc: "判断是否为奇数" },
  // Financial
  { name: "PMT", syntax: "PMT(利率, 期数, 现值, [终值], [期初1/期末0])", cat: "财务", desc: "计算等额本息每期还款额" },
  { name: "FV", syntax: "FV(利率, 期数, 每期付款, [现值])", cat: "财务", desc: "计算定期定额投资未来终值" },
  { name: "PV", syntax: "PV(利率, 期数, 每期付款, [终值])", cat: "财务", desc: "计算未来现金流折现现值" },
  { name: "NPER", syntax: "NPER(利率, 每期付款, 现值, [终值])", cat: "财务", desc: "计算还清贷款或达标所需期数" },
  { name: "RATE", syntax: "RATE(期数, 每期付款, 现值, [终值])", cat: "财务", desc: "反推每期年化/月化利率" },
  { name: "NPV", syntax: "NPV(贴现率, 现金流1, ...)", cat: "财务", desc: "计算现金流净现值" },
  { name: "IRR", syntax: "IRR(现金流区域, [初值])", cat: "财务", desc: "计算内部收益率 (牛顿迭代)" },
  { name: "IPMT", syntax: "IPMT(利率, 第几期, 总期数, 现值)", cat: "财务", desc: "计算指定期次的利息部分" },
  { name: "PPMT", syntax: "PPMT(利率, 第几期, 总期数, 现值)", cat: "财务", desc: "计算指定期次的本金部分" },
  { name: "SLN", syntax: "SLN(原值, 残值, 折旧年限)", cat: "财务", desc: "直线法计算每期折旧额" }
];

/* ---------- 3. High-Speed Pure-JS 115-Function Cross-Sheet Formula Engine ---------- */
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

function isErrorValue(v) {
  return typeof v === "string" && /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CYCLE!|ERR!)/.test(v);
}

function excelWildcardToRegex(pattern) {
  let out = "^";
  const s = String(pattern);
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === "~" && i + 1 < s.length && (s[i + 1] === "*" || s[i + 1] === "?" || s[i + 1] === "~")) {
      out += "\\" + s[++i];
    } else if (ch === "*") {
      out += "[\\s\\S]*";
    } else if (ch === "?") {
      out += "[\\s\\S]";
    } else {
      out += ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }
  }
  return new RegExp(out + "$", "i");
}

function hasExcelWildcard(str) {
  return /(?:^|[^~])[*?]/.test(String(str ?? ""));
}

function matchesWildcardOrExact(val, pattern) {
  const p = String(pattern ?? "");
  if (hasExcelWildcard(p)) {
    return excelWildcardToRegex(p).test(String(val ?? ""));
  }
  return String(val ?? "").toLowerCase() === p.toLowerCase();
}

function matchesCriteria(val, criteria) {
  const critStr = String(criteria ?? "").trim();
  const opMatch = critStr.match(/^(>=|<=|<>|>|<|=)(.*)$/);
  if (opMatch) {
    const [, op, rhsRaw] = opMatch;
    const rhsTrim = rhsRaw.trim();
    if ((op === "=" || op === "<>") && hasExcelWildcard(rhsTrim)) {
      const m = excelWildcardToRegex(rhsTrim).test(String(val ?? ""));
      return op === "=" ? m : !m;
    }
    const lv = Number(val), rv = Number(rhsTrim);
    const bothNum = val !== "" && !isProtectedLongId(val) && !isProtectedLongId(rhsTrim) && Number.isFinite(lv) && Number.isFinite(rv) && rhsTrim !== "";
    if (op === ">") return bothNum ? lv > rv : String(val ?? "") > rhsTrim;
    if (op === "<") return bothNum ? lv < rv : String(val ?? "") < rhsTrim;
    if (op === ">=") return bothNum ? lv >= rv : String(val ?? "") >= rhsTrim;
    if (op === "<=") return bothNum ? lv <= rv : String(val ?? "") <= rhsTrim;
    if (op === "<>") return bothNum ? lv !== rv : String(val ?? "").toLowerCase() !== rhsTrim.toLowerCase();
    if (op === "=") return bothNum ? lv === rv : String(val ?? "").toLowerCase() === rhsTrim.toLowerCase();
  }
  if (hasExcelWildcard(critStr)) {
    return excelWildcardToRegex(critStr).test(String(val ?? ""));
  }
  const lv = Number(val), rv = Number(critStr);
  if (val !== "" && !isProtectedLongId(val) && !isProtectedLongId(critStr) && critStr !== "" && Number.isFinite(lv) && Number.isFinite(rv)) {
    return lv === rv;
  }
  return String(val ?? "").toLowerCase() === critStr.toLowerCase();
}

function parseExcelDateInput(v) {
  if (v instanceof Date && !Number.isNaN(v.getTime())) return v;
  if (typeof v === "number" && Number.isFinite(v) && v >= 0 && v < 2958466) {
    const p = excelSerialToDateParts(v, false);
    if (p) return new Date(Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second));
  }
  const s = String(v ?? "").trim();
  if (!s) return null;
  if (/^\d+(\.\d+)?$/.test(s)) {
    const num = Number(s);
    if (num >= 0 && num < 2958466) {
      const p = excelSerialToDateParts(num, false);
      if (p) return new Date(Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second));
    }
  }
  const ymd = s.match(/^(\d{4})[-/年](\d{1,2})[-/月](\d{1,2})日?(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
  if (ymd) {
    return new Date(Date.UTC(Number(ymd[1]), Number(ymd[2]) - 1, Number(ymd[3]), Number(ymd[4] || 0), Number(ymd[5] || 0), Number(ymd[6] || 0)));
  }
  const d = new Date(s);
  return Number.isNaN(d.getTime()) ? null : d;
}

function dateToIsoYmd(d) {
  if (!d) return "#VALUE!";
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, "0");
  const day = String(d.getUTCDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

function dateToExcelSerial(d) {
  if (!d) return NaN;
  const utc = Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  const days = Math.round((utc - Date.UTC(1899, 11, 31)) / 86400000);
  return days >= 60 ? days + 1 : days;
}

function computeSheetBounds(cellsMap) {
  let maxR = 0, maxC = 0;
  for (const k of Object.keys(cellsMap || {})) {
    const idx = k.indexOf(",");
    if (idx === -1) continue;
    const r = Number(k.slice(0, idx));
    const c = Number(k.slice(idx + 1));
    if (r > maxR) maxR = r;
    if (c > maxC) maxC = c;
  }
  return { maxR, maxC };
}

export function recalcSheetCells(cells, allSheets = null, namedRanges = null) {
  const memo = new Map();
  const visiting = new Set();
  const diagnostics = [];
  const nameEntries = namedRanges && typeof namedRanges === "object"
    ? Object.entries(namedRanges).filter(([k, v]) => k && v).sort((a, b) => b[0].length - a[0].length)
    : [];

  const expandNamedRanges = (expr) => {
    if (nameEntries.length === 0) return expr;
    // Substitute defined names outside quoted strings
    const parts = expr.split(/("(?:[^"]|"")*"|'(?:[^']|'')*')/g);
    return parts.map((seg, idx) => {
      if (idx % 2 === 1) return seg;
      let s = seg;
      for (const [nKey, nRef] of nameEntries) {
        const esc = nKey.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        s = s.replace(new RegExp(`(?<![A-Za-z0-9_!.])${esc}(?![A-Za-z0-9_(])`, "gi"), String(nRef));
      }
      return s;
    }).join("");
  };

  const sheetList = Array.isArray(allSheets) && allSheets.length > 0
    ? allSheets
    : [{ name: "__current__", cells }];
  const currentSheetObj = sheetList.find(s => s && s.cells === cells) || { name: "__current__", cells };
  const sheetBoundsCache = new Map();

  const findSheetByName = (nameRaw) => {
    if (!nameRaw) return currentSheetObj;
    const clean = String(nameRaw).replace(/^'+|'+$/g, "").replace(/''/g, "'").trim().toLowerCase();
    return sheetList.find(s => s && String(s.name || "").trim().toLowerCase() === clean) || null;
  };

  const getBounds = (sheetName) => {
    const sh = findSheetByName(sheetName);
    if (!sh) return { maxR: 0, maxC: 0 };
    if (!sheetBoundsCache.has(sh)) sheetBoundsCache.set(sh, computeSheetBounds(sh.cells));
    return sheetBoundsCache.get(sh);
  };

  const getCellRaw = (r, c, sheetName = "") => {
    const sh = findSheetByName(sheetName);
    if (!sh || !sh.cells) return "";
    return sh.cells[`${r},${c}`]?.raw ?? "";
  };

  const getVal = (r, c, sheetName = "") => {
    const sh = findSheetByName(sheetName);
    if (!sh) return "#REF!";
    const targetCells = sh.cells || {};
    const mKey = `${sh.name || ""}!${r},${c}`;
    if (memo.has(mKey)) return memo.get(mKey);
    const key = `${r},${c}`;
    const cell = targetCells[key];
    if (!cell || cell.raw === "" || cell.raw == null) return "";
    const raw = autoBalanceFormulaParens(String(cell.raw));
    delete cell.sparkline;
    if (!raw.startsWith("=")) {
      const lit = parseLiteralCellValue(raw);
      cell.value = lit;
      cell.isIdShield = isProtectedLongId(raw);
      cell.errorHint = "";
      memo.set(mKey, lit);
      return lit;
    }

    if (visiting.has(mKey)) {
      cell.value = "#CYCLE!";
      cell.errorHint = `单元格 ${colIndexToLetter(c)}${r + 1} 存在循环引用`;
      diagnostics.push(cell.errorHint);
      return "#CYCLE!";
    }

    visiting.add(mKey);
    try {
      const boundGetVal = (rr, cc, sn = "") => getVal(rr, cc, sn || (sh === currentSheetObj ? "" : sh.name));
      boundGetVal.getBounds = (sn = "") => getBounds(sn || (sh === currentSheetObj ? "" : sh.name));
      boundGetVal.getRaw = (rr, cc, sn = "") => getCellRaw(rr, cc, sn || (sh === currentSheetObj ? "" : sh.name));
      const exprBody = expandNamedRanges(raw.slice(1).trim());

      // Built-in Google Sheets / Excel SPARKLINE(range[, "line"|"bar"[, "#color"]])
      const spMatch = /^SPARKLINE\s*\(\s*([^,)]+)(?:\s*,\s*["']([^"']+)["'])?(?:\s*,\s*["']([^"']+)["'])?\s*\)$/i.exec(exprBody);
      if (spMatch) {
        const refTxt = spMatch[1].trim();
        const kind = (spMatch[2] || "line").toLowerCase() === "bar" ? "bar" : "line";
        const color = spMatch[3] || "#1e6b4b";
        const vals = [];
        const rm = /^(?:(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))!)?\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(refTxt);
        if (rm) {
          const sn = rm[1] || rm[2] || "";
          const c1 = Math.min(letterToColIndex(rm[3]), letterToColIndex(rm[5]));
          const c2 = Math.max(letterToColIndex(rm[3]), letterToColIndex(rm[5]));
          const r1 = Math.min(Number(rm[4]) - 1, Number(rm[6]) - 1);
          const r2 = Math.max(Number(rm[4]) - 1, Number(rm[6]) - 1);
          for (let rr = r1; rr <= r2 && vals.length < 100; rr++) {
            for (let cc = c1; cc <= c2 && vals.length < 100; cc++) {
              const vv = boundGetVal(rr, cc, sn);
              const num = typeof vv === "number" ? vv : Number(String(vv).replace(/[,¥$%\s]/g, ""));
              if (Number.isFinite(num) && String(vv).trim() !== "") vals.push(num);
            }
          }
        }
        cell.sparkline = { values: vals, kind, color };
        cell.value = vals.length > 0 ? vals[vals.length - 1] : "";
        cell.isIdShield = false;
        cell.errorHint = "";
        memo.set(mKey, cell.value);
        return cell.value;
      }

      const val = evalExpr(exprBody, boundGetVal, { r, c });
      if (typeof val === "string" && val.startsWith("#") && cell.cachedValue !== undefined && !String(cell.cachedValue).startsWith("#")) {
        cell.value = cell.cachedValue;
        cell.isIdShield = false;
        cell.errorHint = "";
        memo.set(mKey, cell.cachedValue);
        return cell.cachedValue;
      }
      cell.value = val;
      cell.isIdShield = false;
      cell.errorHint = typeof val === "string" && val.startsWith("#") ? `公式诊断 (${colIndexToLetter(c)}${r + 1}): 请检查参数范围或除零` : "";
      memo.set(mKey, val);
      return val;
    } catch (err) {
      if (cell.cachedValue !== undefined) {
        cell.value = cell.cachedValue;
        cell.isIdShield = false;
        cell.errorHint = "";
        memo.set(mKey, cell.cachedValue);
        return cell.cachedValue;
      }
      cell.value = "#ERR!";
      cell.errorHint = `${colIndexToLetter(c)}${r + 1}: ${err.message || "语法错误"}`;
      diagnostics.push(cell.errorHint);
      memo.set(mKey, "#ERR!");
      return "#ERR!";
    } finally {
      visiting.delete(mKey);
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
    // Quoted sheet reference: 'Sheet Name'!A1 or '销售明细'!B2:D10 or 'Sheet 2'!A:A
    if (ch === "'") {
      let j = i + 1;
      let sheetName = "";
      while (j < expr.length) {
        if (expr[j] === "'" && expr[j + 1] === "'") { sheetName += "'"; j += 2; }
        else if (expr[j] === "'") { j++; break; }
        else { sheetName += expr[j++]; }
      }
      if (expr[j] === "!") {
        const refM = expr.slice(j + 1).match(/^(?:\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?|\$?[A-Za-z]+:\$?[A-Za-z]+|\$?\d+:\$?\d+)/);
        if (refM) {
          const refPart = refM[0];
          tokens.push({ type: refPart.includes(":") ? "RANGE" : "CELLREF", value: refPart, sheet: sheetName });
          i = j + 1 + refPart.length;
          continue;
        }
      }
      throw new Error(`无效的工作表引用 '${sheetName}'`);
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
    // Whole-row range like 1:5 or $1:$5
    const rowRangeM = expr.slice(i).match(/^\$?\d+:\$?\d+/);
    if (rowRangeM) {
      tokens.push({ type: "RANGE", value: rowRangeM[0] });
      i += rowRangeM[0].length;
      continue;
    }
    const numMatch = expr.slice(i).match(/^\d+(\.\d+)?(?![A-Za-z])/);
    if (numMatch) {
      tokens.push({ type: "NUM", value: Number(numMatch[0]) });
      i += numMatch[0].length;
      continue;
    }
    // Unquoted cross-sheet ref (including Unicode Chinese sheet names): Sheet2!A1:B10 or 汇总!A1
    const crossM = expr.slice(i).match(/^([\u4e00-\u9fffA-Za-z_][\u4e00-\u9fffA-Za-z0-9_.-]*)!(\$?[A-Za-z]+\$?\d+(?::\$?[A-Za-z]+\$?\d+)?|\$?[A-Za-z]+:\$?[A-Za-z]+|\$?\d+:\$?\d+)/);
    if (crossM) {
      const refPart = crossM[2];
      tokens.push({ type: refPart.includes(":") ? "RANGE" : "CELLREF", value: refPart, sheet: crossM[1] });
      i += crossM[0].length;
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

function gcd2(a, b) {
  a = Math.abs(Math.trunc(a)); b = Math.abs(Math.trunc(b));
  while (b !== 0) { const t = b; b = a % b; a = t; }
  return a;
}

export function evalExpr(exprStr, getVal, curCoord = { r: 0, c: 0 }) {
  const tokens = tokenizeFormula(exprStr);
  let pos = 0;
  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  const resolveRange2D = (rangeTokenVal, sheetName = "") => {
    const [p1, p2] = String(rangeTokenVal).split(":");
    let a = parseCellRef(p1);
    let b = parseCellRef(p2);
    const bounds = typeof getVal.getBounds === "function" ? getVal.getBounds(sheetName) : { maxR: 200, maxC: 26 };
    if (!a && !b) {
      // Whole-column range A:C
      const cm1 = p1.match(/^\$?([A-Za-z]+)$/);
      const cm2 = p2.match(/^\$?([A-Za-z]+)$/);
      if (cm1 && cm2) {
        a = { r: 0, c: letterToColIndex(cm1[1]) };
        b = { r: Math.min(bounds.maxR, 5000), c: letterToColIndex(cm2[1]) };
      } else {
        // Whole-row range 1:3
        const rm1 = p1.match(/^\$?(\d+)$/);
        const rm2 = p2.match(/^\$?(\d+)$/);
        if (rm1 && rm2) {
          a = { r: Math.max(0, Number(rm1[1]) - 1), c: 0 };
          b = { r: Math.max(0, Number(rm2[1]) - 1), c: Math.min(bounds.maxC, 256) };
        }
      }
    }
    if (!a || !b) return [];
    const r1 = Math.min(a.r, b.r), r2 = Math.max(a.r, b.r);
    const c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
    const grid = [];
    for (let r = r1; r <= r2; r++) {
      const row = [];
      for (let c = c1; c <= c2; c++) row.push(getVal(r, c, sheetName));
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
      .filter(v => v !== "" && v !== null && v !== undefined && typeof v !== "boolean" && !isProtectedLongId(v))
      .map(v => Number(v))
      .filter(n => Number.isFinite(n));

  function parseComparison() {
    let left = parseConcat();
    while (peek() && peek().type === "OP" && ["=", "<>", "<", ">", "<=", ">="].includes(peek().value)) {
      const op = consume().value;
      const right = parseConcat();
      const ln = Number(left), rn = Number(right);
      const cmpNum = left !== "" && right !== "" && typeof left !== "boolean" && typeof right !== "boolean"
        && Number.isFinite(ln) && Number.isFinite(rn) && !isProtectedLongId(left) && !isProtectedLongId(right);
      if (op === "=") left = cmpNum ? ln === rn : String(left ?? "").toLowerCase() === String(right ?? "").toLowerCase();
      else if (op === "<>") left = cmpNum ? ln !== rn : String(left ?? "").toLowerCase() !== String(right ?? "").toLowerCase();
      else if (op === "<") left = cmpNum ? ln < rn : String(left ?? "") < String(right ?? "");
      else if (op === ">") left = cmpNum ? ln > rn : String(left ?? "") > String(right ?? "");
      else if (op === "<=") left = cmpNum ? ln <= rn : String(left ?? "") <= String(right ?? "");
      else if (op === ">=") left = cmpNum ? ln >= rn : String(left ?? "") >= String(right ?? "");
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
      if (isErrorValue(left)) return left;
      if (isErrorValue(right)) return right;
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
      if (isErrorValue(left)) return left;
      if (isErrorValue(right)) return right;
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
      if (isErrorValue(left)) return left;
      if (isErrorValue(right)) return right;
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
    if (tk.type === "RANGE") { consume(); return resolveRange2D(tk.value, tk.sheet || ""); }
    if (tk.type === "CELLREF") {
      consume();
      const ref = parseCellRef(tk.value);
      return ref ? getVal(ref.r, ref.c, tk.sheet || "") : "#REF!";
    }
    if (tk.type === "(") {
      consume();
      const v = parseComparison();
      if (peek() && peek().type === ")") consume();
      return v;
    }
    if (tk.type === "IDENT") {
      consume();
      const upper = tk.value.toUpperCase();
      if (upper === "TRUE") {
        if (peek()?.type === "(") { consume(); if (peek()?.type === ")") consume(); }
        return true;
      }
      if (upper === "FALSE") {
        if (peek()?.type === "(") { consume(); if (peek()?.type === ")") consume(); }
        return false;
      }

      if (peek() && peek().type === "(") {
        consume();
        // Special forms needing raw token ref inspection
        if (upper === "FORMULATEXT") {
          const refTok = peek();
          let rawRes = "#N/A";
          if (refTok && (refTok.type === "IDENT" || refTok.type === "CELLREF")) {
            consume();
            const cRef = parseCellRef(refTok.value);
            if (cRef && typeof getVal.getRaw === "function") {
              const rawStr = String(getVal.getRaw(cRef.r, cRef.c, refTok.sheet || ""));
              rawRes = rawStr.startsWith("=") ? rawStr : "#N/A";
            }
          }
          if (peek()?.type === ")") consume();
          return rawRes;
        }
        if (upper === "ROW" || upper === "COLUMN") {
          if (peek()?.type === ")") {
            consume();
            return upper === "ROW" ? curCoord.r + 1 : curCoord.c + 1;
          }
          const refTok = peek();
          if (refTok && (refTok.type === "IDENT" || refTok.type === "CELLREF" || refTok.type === "RANGE")) {
            consume();
            const firstPart = refTok.value.split(":")[0];
            const cRef = parseCellRef(firstPart);
            if (peek()?.type === ")") consume();
            if (cRef) return upper === "ROW" ? cRef.r + 1 : cRef.c + 1;
          }
          if (peek()?.type === ")") consume();
          return upper === "ROW" ? curCoord.r + 1 : curCoord.c + 1;
        }
        if (upper === "OFFSET") {
          const refTok = peek();
          let baseCoord = null;
          let baseSheet = "";
          if (refTok && (refTok.type === "IDENT" || refTok.type === "CELLREF")) {
            consume();
            baseCoord = parseCellRef(refTok.value);
            baseSheet = refTok.sheet || "";
          }
          if (peek()?.type === ",") consume();
          const dRow = toNum(parseComparison());
          let dCol = 0;
          if (peek()?.type === ",") { consume(); dCol = toNum(parseComparison()); }
          while (peek() && peek().type === ",") { consume(); parseComparison(); }
          if (peek()?.type === ")") consume();
          if (!baseCoord) return "#REF!";
          const nr = baseCoord.r + dRow, nc = baseCoord.c + dCol;
          if (nr < 0 || nc < 0) return "#REF!";
          return getVal(nr, nc, baseSheet);
        }
        if (upper === "IF") {
          const cond = parseComparison();
          if (peek()?.type === ",") consume();
          const tVal = parseComparison();
          let fVal = false;
          if (peek()?.type === ",") { consume(); fVal = parseComparison(); }
          if (peek()?.type === ")") consume();
          return Boolean(cond && cond !== 0 && cond !== "FALSE") ? tVal : fVal;
        }
        if (upper === "IFERROR") {
          const v = parseComparison();
          if (peek()?.type === ",") consume();
          const fallback = parseComparison();
          if (peek()?.type === ")") consume();
          return isErrorValue(v) || Number.isNaN(v) ? fallback : v;
        }
        if (upper === "IFNA") {
          const v = parseComparison();
          if (peek()?.type === ",") consume();
          const fallback = parseComparison();
          if (peek()?.type === ")") consume();
          return v === "#N/A" ? fallback : v;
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
      /* --- Core Aggregation & Math --- */
      case "SUM": return numericValues(args).reduce((a, b) => a + b, 0);
      case "AVERAGE":
      case "AVG": {
        const nums = numericValues(args);
        return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : "#DIV/0!";
      }
      case "AVERAGEA": {
        const flat = flattenArgs(args).filter(v => v !== "" && v != null);
        if (!flat.length) return "#DIV/0!";
        return flat.reduce((acc, v) => acc + (typeof v === "boolean" ? (v ? 1 : 0) : (Number.isFinite(Number(v)) ? Number(v) : 0)), 0) / flat.length;
      }
      case "COUNT": return numericValues(args).length;
      case "COUNTA": return flattenArgs(args).filter(v => v !== "" && v != null).length;
      case "COUNTBLANK": return flattenArgs(args).filter(v => v === "" || v == null).length;
      case "MIN": { const nums = numericValues(args); return nums.length ? Math.min(...nums) : 0; }
      case "MAX": { const nums = numericValues(args); return nums.length ? Math.max(...nums) : 0; }
      case "MEDIAN": {
        const nums = numericValues(args).sort((a, b) => a - b);
        if (!nums.length) return 0;
        const mid = Math.floor(nums.length / 2);
        return nums.length % 2 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
      }
      case "MODE":
      case "MODE.SNGL": {
        const nums = numericValues(args);
        const freq = new Map();
        let best = null, bestC = 1;
        for (const n of nums) {
          const c = (freq.get(n) || 0) + 1;
          freq.set(n, c);
          if (c > bestC) { bestC = c; best = n; }
        }
        return best !== null ? best : "#N/A";
      }
      case "STDEV":
      case "STDEV.S":
      case "STDEV.P":
      case "STDEVP":
      case "VAR":
      case "VAR.S":
      case "VAR.P":
      case "VARP": {
        const nums = numericValues(args);
        const isPop = fn.endsWith(".P") || fn.endsWith("P");
        if (nums.length < (isPop ? 1 : 2)) return "#DIV/0!";
        const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
        const sq = nums.reduce((a, b) => a + (b - mean) ** 2, 0);
        const variance = sq / (isPop ? nums.length : nums.length - 1);
        return fn.startsWith("STDEV") ? Math.sqrt(variance) : variance;
      }
      case "LARGE": {
        const nums = numericValues([args[0]]).sort((a, b) => b - a);
        const k = Math.trunc(toNum(args[1]));
        return (k >= 1 && k <= nums.length) ? nums[k - 1] : "#NUM!";
      }
      case "SMALL": {
        const nums = numericValues([args[0]]).sort((a, b) => a - b);
        const k = Math.trunc(toNum(args[1]));
        return (k >= 1 && k <= nums.length) ? nums[k - 1] : "#NUM!";
      }
      case "PERCENTILE":
      case "PERCENTILE.INC": {
        const nums = numericValues([args[0]]).sort((a, b) => a - b);
        const k = toNum(args[1]);
        if (!nums.length || k < 0 || k > 1) return "#NUM!";
        const pos = k * (nums.length - 1);
        const lo = Math.floor(pos), hi = Math.ceil(pos);
        return nums[lo] + (nums[hi] - nums[lo]) * (pos - lo);
      }
      case "QUARTILE":
      case "QUARTILE.INC": {
        const q = Math.trunc(toNum(args[1]));
        if (q < 0 || q > 4) return "#NUM!";
        return invokeExcelFunction("PERCENTILE", [args[0], q * 0.25], coord);
      }
      case "CORREL": {
        const xs = flattenArgs([args[0]]).map(Number), ys = flattenArgs([args[1]]).map(Number);
        const pairs = [];
        for (let i = 0; i < Math.min(xs.length, ys.length); i++) {
          if (Number.isFinite(xs[i]) && Number.isFinite(ys[i])) pairs.push([xs[i], ys[i]]);
        }
        if (pairs.length < 2) return "#DIV/0!";
        const mx = pairs.reduce((a, p) => a + p[0], 0) / pairs.length;
        const my = pairs.reduce((a, p) => a + p[1], 0) / pairs.length;
        let num = 0, dx2 = 0, dy2 = 0;
        for (const [x, y] of pairs) { num += (x - mx) * (y - my); dx2 += (x - mx) ** 2; dy2 += (y - my) ** 2; }
        const denom = Math.sqrt(dx2 * dy2);
        return denom === 0 ? "#DIV/0!" : num / denom;
      }
      case "SLOPE":
      case "INTERCEPT":
      case "FORECAST":
      case "FORECAST.LINEAR": {
        const isForecast = fn.startsWith("FORECAST");
        const xTarget = isForecast ? toNum(args[0]) : 0;
        const ys = flattenArgs([args[isForecast ? 1 : 0]]).map(Number);
        const xs = flattenArgs([args[isForecast ? 2 : 1]]).map(Number);
        const pairs = [];
        for (let i = 0; i < Math.min(xs.length, ys.length); i++) {
          if (Number.isFinite(xs[i]) && Number.isFinite(ys[i])) pairs.push([xs[i], ys[i]]);
        }
        if (pairs.length < 2) return "#DIV/0!";
        const mx = pairs.reduce((a, p) => a + p[0], 0) / pairs.length;
        const my = pairs.reduce((a, p) => a + p[1], 0) / pairs.length;
        let num = 0, den = 0;
        for (const [x, y] of pairs) { num += (x - mx) * (y - my); den += (x - mx) ** 2; }
        if (den === 0) return "#DIV/0!";
        const slope = num / den;
        const intercept = my - slope * mx;
        if (fn === "SLOPE") return slope;
        if (fn === "INTERCEPT") return intercept;
        return intercept + slope * xTarget;
      }
      case "GEOMEAN": {
        const nums = numericValues(args);
        if (!nums.length || nums.some(n => n <= 0)) return "#NUM!";
        return Math.exp(nums.reduce((a, b) => a + Math.log(b), 0) / nums.length);
      }
      case "HARMEAN": {
        const nums = numericValues(args);
        if (!nums.length || nums.some(n => n <= 0)) return "#NUM!";
        return nums.length / nums.reduce((a, b) => a + 1 / b, 0);
      }
      case "PRODUCT": return numericValues(args).reduce((a, b) => a * b, 1);
      case "SUMSQ": return numericValues(args).reduce((a, b) => a + b * b, 0);
      case "SUMPRODUCT": {
        const arrays = args.map(a => flattenArgs([a]).map(v => (typeof v === "boolean" ? (v ? 1 : 0) : (Number.isFinite(Number(v)) && v !== "" ? Number(v) : 0))));
        if (!arrays.length) return 0;
        const len = arrays[0].length;
        let total = 0;
        for (let i = 0; i < len; i++) {
          let prod = 1;
          for (const arr of arrays) prod *= (arr[i] ?? 0);
          total += prod;
        }
        return total;
      }
      case "ROUND": { const n = toNum(args[0]), d = args.length > 1 ? toNum(args[1]) : 0, f = Math.pow(10, d); return Math.round((n + Number.EPSILON) * f) / f; }
      case "ROUNDUP": { const n = toNum(args[0]), d = args.length > 1 ? toNum(args[1]) : 0, f = Math.pow(10, d); return (n >= 0 ? Math.ceil(n * f) : Math.floor(n * f)) / f; }
      case "ROUNDDOWN":
      case "TRUNC": { const n = toNum(args[0]), d = args.length > 1 ? toNum(args[1]) : 0, f = Math.pow(10, d); return Math.trunc(n * f) / f; }
      case "INT": return Math.floor(toNum(args[0]));
      case "CEILING": {
        const n = toNum(args[0]), sig = args.length > 1 ? toNum(args[1]) : 1;
        if (sig === 0) return 0;
        return Math.ceil(n / sig) * sig;
      }
      case "FLOOR": {
        const n = toNum(args[0]), sig = args.length > 1 ? toNum(args[1]) : 1;
        if (sig === 0) return "#DIV/0!";
        return Math.floor(n / sig) * sig;
      }
      case "MROUND": {
        const n = toNum(args[0]), mult = toNum(args[1]);
        if (mult === 0) return 0;
        if ((n > 0 && mult < 0) || (n < 0 && mult > 0)) return "#NUM!";
        return Math.round(n / mult) * mult;
      }
      case "ABS": return Math.abs(toNum(args[0]));
      case "SIGN": { const n = toNum(args[0]); return n > 0 ? 1 : (n < 0 ? -1 : 0); }
      case "SQRT": return toNum(args[0]) < 0 ? "#NUM!" : Math.sqrt(toNum(args[0]));
      case "POWER": return Math.pow(toNum(args[0]), toNum(args[1]));
      case "MOD": {
        const a = toNum(args[0]), b = toNum(args[1]);
        if (b === 0) return "#DIV/0!";
        return ((a % b) + b) % b;
      }
      case "QUOTIENT": { const b = toNum(args[1]); return b === 0 ? "#DIV/0!" : Math.trunc(toNum(args[0]) / b); }
      case "LOG": { const x = toNum(args[0]), base = args.length > 1 ? toNum(args[1]) : 10; return (x <= 0 || base <= 0 || base === 1) ? "#NUM!" : Math.log(x) / Math.log(base); }
      case "LOG10": { const x = toNum(args[0]); return x <= 0 ? "#NUM!" : Math.log10(x); }
      case "LN": { const x = toNum(args[0]); return x <= 0 ? "#NUM!" : Math.log(x); }
      case "EXP": return Math.exp(toNum(args[0]));
      case "FACT": {
        const n = Math.trunc(toNum(args[0]));
        if (n < 0 || n > 170) return "#NUM!";
        let res = 1;
        for (let i = 2; i <= n; i++) res *= i;
        return res;
      }
      case "COMBIN": {
        const n = Math.trunc(toNum(args[0])), k = Math.trunc(toNum(args[1]));
        if (n < 0 || k < 0 || k > n) return "#NUM!";
        const r = Math.min(k, n - k);
        let res = 1;
        for (let i = 1; i <= r; i++) res = (res * (n - r + i)) / i;
        return Math.round(res);
      }
      case "PERMUT": {
        const n = Math.trunc(toNum(args[0])), k = Math.trunc(toNum(args[1]));
        if (n < 0 || k < 0 || k > n) return "#NUM!";
        let res = 1;
        for (let i = 0; i < k; i++) res *= (n - i);
        return res;
      }
      case "GCD": {
        const nums = numericValues(args);
        if (!nums.length || nums.some(n => n < 0)) return "#NUM!";
        return nums.reduce((a, b) => gcd2(a, b));
      }
      case "LCM": {
        const nums = numericValues(args);
        if (!nums.length || nums.some(n => n < 0)) return "#NUM!";
        return nums.reduce((a, b) => (a === 0 || b === 0) ? 0 : Math.abs(Math.trunc(a) * Math.trunc(b)) / gcd2(a, b));
      }
      case "PI": return Math.PI;
      case "RAND": return Math.round(Math.random() * 10000) / 10000;
      case "RANDBETWEEN": {
        const lo = Math.ceil(toNum(args[0])), hi = Math.floor(toNum(args[1]));
        if (lo > hi) return "#NUM!";
        return Math.floor(Math.random() * (hi - lo + 1)) + lo;
      }
      case "SIN": return Math.sin(toNum(args[0]));
      case "COS": return Math.cos(toNum(args[0]));
      case "TAN": return Math.tan(toNum(args[0]));
      case "DEGREES": return (toNum(args[0]) * 180) / Math.PI;
      case "RADIANS": return (toNum(args[0]) * Math.PI) / 180;
      case "EVEN": { const n = toNum(args[0]); const c = n >= 0 ? Math.ceil(n) : Math.floor(n); return c % 2 === 0 ? c : (n >= 0 ? c + 1 : c - 1); }
      case "ODD": { const n = toNum(args[0]); const c = n >= 0 ? Math.ceil(n) : Math.floor(n); return Math.abs(c) % 2 === 1 ? c : (n >= 0 ? c + 1 : c - 1); }
      case "ROMAN": {
        let n = Math.trunc(toNum(args[0]));
        if (n < 0 || n > 3999) return "#VALUE!";
        if (n === 0) return "";
        const tbl = [[1000,"M"],[900,"CM"],[500,"D"],[400,"CD"],[100,"C"],[90,"XC"],[50,"L"],[40,"XL"],[10,"X"],[9,"IX"],[5,"V"],[4,"IV"],[1,"I"]];
        let out = "";
        for (const [v, sym] of tbl) { while (n >= v) { out += sym; n -= v; } }
        return out;
      }

      /* --- Logical & Info --- */
      case "AND": return flattenArgs(args).every(v => Boolean(v && v !== 0 && v !== "FALSE"));
      case "OR": return flattenArgs(args).some(v => Boolean(v && v !== 0 && v !== "FALSE"));
      case "XOR": return flattenArgs(args).filter(v => Boolean(v && v !== 0 && v !== "FALSE")).length % 2 === 1;
      case "NOT": return !Boolean(args[0] && args[0] !== 0 && args[0] !== "FALSE");
      case "IFS": { for (let i = 0; i + 1 < args.length; i += 2) { if (args[i] && args[i] !== "FALSE") return args[i + 1]; } return "#N/A"; }
      case "SWITCH": {
        const expr = args[0];
        for (let i = 1; i + 1 < args.length; i += 2) {
          if (String(expr ?? "").toLowerCase() === String(args[i] ?? "").toLowerCase()) return args[i + 1];
        }
        return args.length % 2 === 0 ? args[args.length - 1] : "#N/A";
      }
      case "ISBLANK": return args[0] === "" || args[0] === null || args[0] === undefined;
      case "ISNUMBER": return typeof args[0] === "number" && Number.isFinite(args[0]);
      case "ISTEXT": return typeof args[0] === "string" && !isErrorValue(args[0]);
      case "ISERROR": return isErrorValue(args[0]) || Number.isNaN(args[0]);
      case "ISERR": return (isErrorValue(args[0]) && args[0] !== "#N/A") || Number.isNaN(args[0]);
      case "ISNA": return args[0] === "#N/A";
      case "ISLOGICAL": return typeof args[0] === "boolean";
      case "ISEVEN": return Math.trunc(toNum(args[0])) % 2 === 0;
      case "ISODD": return Math.abs(Math.trunc(toNum(args[0]))) % 2 === 1;
      case "NA": return "#N/A";
      case "TYPE": {
        const v = args[0];
        if (Array.isArray(v)) return 64;
        if (isErrorValue(v)) return 16;
        if (typeof v === "boolean") return 4;
        if (typeof v === "string" && v !== "") return 2;
        return 1;
      }

      /* --- Conditional Aggregations (Wildcard-Ready) --- */
      case "COUNTIF": return flattenArgs([args[0]]).filter(v => matchesCriteria(v, args[1])).length;
      case "SUMIF": {
        const rangeVals = flattenArgs([args[0]]);
        const sumVals = args.length >= 3 ? flattenArgs([args[2]]) : rangeVals;
        let total = 0;
        for (let i = 0; i < rangeVals.length; i++) {
          if (matchesCriteria(rangeVals[i], args[1])) { const n = Number(sumVals[i]); if (Number.isFinite(n) && sumVals[i] !== "") total += n; }
        }
        return total;
      }
      case "AVERAGEIF": {
        const rangeVals = flattenArgs([args[0]]);
        const sumVals = args.length >= 3 ? flattenArgs([args[2]]) : rangeVals;
        let total = 0, cnt = 0;
        for (let i = 0; i < rangeVals.length; i++) {
          if (matchesCriteria(rangeVals[i], args[1])) { const n = Number(sumVals[i]); if (Number.isFinite(n) && sumVals[i] !== "") { total += n; cnt++; } }
        }
        return cnt ? total / cnt : "#DIV/0!";
      }
      case "SUMIFS": {
        const sumVals = flattenArgs([args[0]]);
        let total = 0;
        const pairs = [];
        for (let i = 1; i + 1 < args.length; i += 2) pairs.push([flattenArgs([args[i]]), args[i + 1]]);
        for (let idx = 0; idx < sumVals.length; idx++) {
          if (pairs.every(([rng, crit]) => matchesCriteria(rng[idx], crit))) {
            const n = Number(sumVals[idx]);
            if (Number.isFinite(n) && sumVals[idx] !== "") total += n;
          }
        }
        return total;
      }
      case "AVERAGEIFS": {
        const avgVals = flattenArgs([args[0]]);
        const pairs = [];
        for (let i = 1; i + 1 < args.length; i += 2) pairs.push([flattenArgs([args[i]]), args[i + 1]]);
        let total = 0, cnt = 0;
        for (let idx = 0; idx < avgVals.length; idx++) {
          if (pairs.every(([rng, crit]) => matchesCriteria(rng[idx], crit))) {
            const n = Number(avgVals[idx]);
            if (Number.isFinite(n) && avgVals[idx] !== "") { total += n; cnt++; }
          }
        }
        return cnt ? total / cnt : "#DIV/0!";
      }
      case "MAXIFS":
      case "MINIFS": {
        const vals = flattenArgs([args[0]]);
        const pairs = [];
        for (let i = 1; i + 1 < args.length; i += 2) pairs.push([flattenArgs([args[i]]), args[i + 1]]);
        const matched = [];
        for (let idx = 0; idx < vals.length; idx++) {
          if (pairs.every(([rng, crit]) => matchesCriteria(rng[idx], crit))) {
            const n = Number(vals[idx]);
            if (Number.isFinite(n) && vals[idx] !== "") matched.push(n);
          }
        }
        if (!matched.length) return 0;
        return fn === "MAXIFS" ? Math.max(...matched) : Math.min(...matched);
      }
      case "COUNTIFS": {
        const pairs = [];
        for (let i = 0; i + 1 < args.length; i += 2) pairs.push([flattenArgs([args[i]]), args[i + 1]]);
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
        if (code === 1) return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : "#DIV/0!";
        if (code === 2) return nums.length;
        if (code === 3) return flattenArgs(args.slice(1)).filter(v => v !== "" && v != null).length;
        if (code === 4) return nums.length ? Math.max(...nums) : 0;
        if (code === 5) return nums.length ? Math.min(...nums) : 0;
        if (code === 6) return nums.reduce((a, b) => a * b, 1);
        if (code === 7) return invokeExcelFunction("STDEV.S", args.slice(1), coord);
        if (code === 8) return invokeExcelFunction("STDEV.P", args.slice(1), coord);
        if (code === 9) return nums.reduce((a, b) => a + b, 0);
        if (code === 10) return invokeExcelFunction("VAR.S", args.slice(1), coord);
        if (code === 11) return invokeExcelFunction("VAR.P", args.slice(1), coord);
        return nums.reduce((a, b) => a + b, 0);
      }

      /* --- Lookup & Reference --- */
      case "VLOOKUP": {
        const key = args[0], grid = Array.isArray(args[1]) ? args[1] : [[args[1]]], colIdx = Math.max(1, toNum(args[2])) - 1;
        const approx = args.length >= 4 ? Boolean(args[3] && args[3] !== 0 && args[3] !== "FALSE") : false;
        if (!approx) {
          for (const row of grid) {
            if (matchesWildcardOrExact(row[0], key)) return row[colIdx] !== undefined ? row[colIdx] : "#REF!";
          }
          return "#N/A";
        }
        const kn = Number(key);
        let bestRow = null;
        for (const row of grid) {
          const rn = Number(row[0]);
          if (Number.isFinite(kn) && Number.isFinite(rn) && rn <= kn) bestRow = row;
          else if (!Number.isFinite(kn) && String(row[0] ?? "").toLowerCase() <= String(key ?? "").toLowerCase()) bestRow = row;
        }
        return bestRow ? (bestRow[colIdx] !== undefined ? bestRow[colIdx] : "#REF!") : "#N/A";
      }
      case "HLOOKUP": {
        const key = args[0], grid = Array.isArray(args[1]) ? args[1] : [[args[1]]], rowIdx = Math.max(1, toNum(args[2])) - 1;
        const approx = args.length >= 4 ? Boolean(args[3] && args[3] !== 0 && args[3] !== "FALSE") : false;
        const firstRow = grid[0] || [];
        if (!approx) {
          for (let c = 0; c < firstRow.length; c++) {
            if (matchesWildcardOrExact(firstRow[c], key)) return grid[rowIdx]?.[c] !== undefined ? grid[rowIdx][c] : "#REF!";
          }
          return "#N/A";
        }
        const kn = Number(key);
        let bestCol = -1;
        for (let c = 0; c < firstRow.length; c++) {
          const vn = Number(firstRow[c]);
          if (Number.isFinite(kn) && Number.isFinite(vn) && vn <= kn) bestCol = c;
        }
        return bestCol >= 0 ? (grid[rowIdx]?.[bestCol] ?? "#REF!") : "#N/A";
      }
      case "XLOOKUP": {
        const key = args[0], lookupArr = flattenArgs([args[1]]), returnArr = flattenArgs([args[2]]);
        const notFound = args.length >= 4 ? args[3] : "#N/A";
        const matchMode = args.length >= 5 ? toNum(args[4]) : 0;
        const searchMode = args.length >= 6 ? toNum(args[5]) : 1;
        const indices = lookupArr.map((_, i) => i);
        if (searchMode === -1) indices.reverse();
        for (const i of indices) {
          const matched = matchMode === 2
            ? matchesWildcardOrExact(lookupArr[i], key)
            : String(lookupArr[i] ?? "").toLowerCase() === String(key ?? "").toLowerCase();
          if (matched) return returnArr[i] !== undefined ? returnArr[i] : notFound;
        }
        return notFound;
      }
      case "LOOKUP": {
        const key = args[0], lookupArr = flattenArgs([args[1]]);
        const resultArr = args.length >= 3 ? flattenArgs([args[2]]) : lookupArr;
        const kn = Number(key);
        let bestIdx = -1;
        for (let i = 0; i < lookupArr.length; i++) {
          const vn = Number(lookupArr[i]);
          if (Number.isFinite(kn) && Number.isFinite(vn)) {
            if (vn <= kn) bestIdx = i;
          } else if (String(lookupArr[i] ?? "").toLowerCase() <= String(key ?? "").toLowerCase()) {
            bestIdx = i;
          }
        }
        return bestIdx >= 0 ? (resultArr[bestIdx] ?? "#N/A") : "#N/A";
      }
      case "INDEX": {
        const grid = Array.isArray(args[0]) ? args[0] : [[args[0]]];
        return grid[Math.max(1, toNum(args[1] ?? 1)) - 1]?.[Math.max(1, toNum(args[2] ?? 1)) - 1] ?? "#REF!";
      }
      case "MATCH": {
        const key = args[0], arr = flattenArgs([args[1]]);
        const matchType = args.length >= 3 ? toNum(args[2]) : 0;
        if (matchType === 0) {
          for (let i = 0; i < arr.length; i++) {
            if (matchesWildcardOrExact(arr[i], key)) return i + 1;
          }
          return "#N/A";
        }
        const kn = Number(key);
        let best = -1;
        for (let i = 0; i < arr.length; i++) {
          const vn = Number(arr[i]);
          if (matchType > 0 && Number.isFinite(kn) && Number.isFinite(vn) && vn <= kn) best = i;
          if (matchType < 0 && Number.isFinite(kn) && Number.isFinite(vn) && vn >= kn) best = i;
        }
        return best >= 0 ? best + 1 : "#N/A";
      }
      case "CHOOSE": {
        const idx = Math.trunc(toNum(args[0]));
        return (idx >= 1 && idx < args.length) ? args[idx] : "#VALUE!";
      }
      case "INDIRECT": {
        const refText = String(args[0] ?? "").trim();
        const crossM = refText.match(/^(?:'([^']+)'|([^!]+))!(.+)$/);
        const sn = crossM ? (crossM[1] || crossM[2]) : "";
        const targetRef = crossM ? crossM[3] : refText;
        if (targetRef.includes(":")) return resolveRange2D(targetRef, sn);
        const cRef = parseCellRef(targetRef);
        return cRef ? getVal(cRef.r, cRef.c, sn) : "#REF!";
      }
      case "ROWS": return Array.isArray(args[0]) ? args[0].length : 1;
      case "COLUMNS": return Array.isArray(args[0]) && Array.isArray(args[0][0]) ? args[0][0].length : 1;
      case "ADDRESS": {
        const r = Math.trunc(toNum(args[0])), c = Math.trunc(toNum(args[1])), absType = args.length >= 3 ? Math.trunc(toNum(args[2])) : 1;
        if (r < 1 || c < 1) return "#VALUE!";
        const colL = colIndexToLetter(c - 1);
        const cLock = (absType === 1 || absType === 3) ? "$" : "";
        const rLock = (absType === 1 || absType === 2) ? "$" : "";
        return `${cLock}${colL}${rLock}${r}`;
      }
      case "UNIQUE": {
        const seen = new Set(), out = [];
        for (const v of flattenArgs([args[0]])) {
          const k = String(v ?? "");
          if (k !== "" && !seen.has(k)) { seen.add(k); out.push(v); }
        }
        return out.length === 1 ? out[0] : out.join(", ");
      }
      case "SORT": {
        const flat = flattenArgs([args[0]]).filter(v => v !== "" && v != null);
        const order = args.length >= 3 ? toNum(args[2]) : 1;
        flat.sort((a, b) => {
          const an = Number(a), bn = Number(b);
          const d = (Number.isFinite(an) && Number.isFinite(bn)) ? (an - bn) : String(a).localeCompare(String(b), "zh-CN");
          return order < 0 ? -d : d;
        });
        return flat.length === 1 ? flat[0] : flat.join(", ");
      }
      case "FILTER": {
        const arr = flattenArgs([args[0]]), conds = flattenArgs([args[1]]);
        const out = [];
        for (let i = 0; i < arr.length; i++) if (conds[i] && conds[i] !== "FALSE") out.push(arr[i]);
        if (!out.length) return args.length >= 3 ? args[2] : "#CALC!";
        return out.length === 1 ? out[0] : out.join(", ");
      }
      case "RANK":
      case "RANK.EQ":
      case "RANK.AVG": {
        const target = toNum(args[0]);
        const asc = args.length >= 3 && Boolean(args[2] && args[2] !== 0);
        const list = numericValues([args[1]]).sort((a, b) => asc ? a - b : b - a);
        const firstIdx = list.indexOf(target);
        if (firstIdx === -1) return "#N/A";
        if (fn === "RANK.AVG") {
          const lastIdx = list.lastIndexOf(target);
          return ((firstIdx + 1) + (lastIdx + 1)) / 2;
        }
        return firstIdx + 1;
      }

      /* --- Text Functions --- */
      case "CONCAT":
      case "CONCATENATE": return flattenArgs(args).map(v => String(v ?? "")).join("");
      case "TEXTJOIN": {
        const delim = String(args[0] ?? "");
        const ignoreEmpty = Boolean(args[1] && args[1] !== 0 && args[1] !== "FALSE");
        const items = flattenArgs(args.slice(2)).map(v => String(v ?? ""));
        return (ignoreEmpty ? items.filter(s => s !== "") : items).join(delim);
      }
      case "TEXT": {
        const val = args[0], fmt = String(args[1] ?? "General");
        const dt = typeof val === "string" && /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(val) ? parseExcelDateInput(val) : null;
        if (dt) return formatExcelNumber(dateToExcelSerial(dt), fmt, 0, false);
        const n = Number(val);
        if (Number.isFinite(n) && val !== "") return formatExcelNumber(n, fmt, 0, false);
        return String(val ?? "");
      }
      case "VALUE":
      case "NUMBERVALUE": {
        const clean = String(args[0] ?? "").replace(/[,¥￥$€£%\s]/g, "");
        const n = Number(clean);
        if (!Number.isFinite(n)) return "#VALUE!";
        return String(args[0] ?? "").includes("%") ? n / 100 : n;
      }
      case "LEFT": return String(args[0] ?? "").slice(0, args.length > 1 ? Math.max(0, toNum(args[1])) : 1);
      case "RIGHT": { const s = String(args[0] ?? ""), len = args.length > 1 ? toNum(args[1]) : 1; return len <= 0 ? "" : s.slice(-len); }
      case "MID": { const s = String(args[0] ?? ""), start = Math.max(1, toNum(args[1])) - 1, len = Math.max(0, toNum(args[2])); return s.slice(start, start + len); }
      case "LEN": return String(args[0] ?? "").length;
      case "LENB": return Array.from(String(args[0] ?? "")).reduce((acc, ch) => acc + (ch.charCodeAt(0) > 255 ? 2 : 1), 0);
      case "FIND": {
        const needle = String(args[0] ?? ""), hay = String(args[1] ?? ""), start = Math.max(1, args.length >= 3 ? toNum(args[2]) : 1) - 1;
        const idx = hay.indexOf(needle, start);
        return idx === -1 ? "#VALUE!" : idx + 1;
      }
      case "SEARCH": {
        const needle = String(args[0] ?? ""), hay = String(args[1] ?? ""), start = Math.max(1, args.length >= 3 ? toNum(args[2]) : 1) - 1;
        const sub = hay.slice(start);
        if (hasExcelWildcard(needle)) {
          const re = new RegExp(excelWildcardToRegex(needle).source.slice(1, -1), "i");
          const m = sub.match(re);
          return m ? start + m.index + 1 : "#VALUE!";
        }
        const idx = sub.toLowerCase().indexOf(needle.toLowerCase());
        return idx === -1 ? "#VALUE!" : start + idx + 1;
      }
      case "SUBSTITUTE": {
        const src = String(args[0] ?? ""), oldS = String(args[1] ?? ""), newS = String(args[2] ?? "");
        if (!oldS) return src;
        if (args.length >= 4) {
          const nth = Math.trunc(toNum(args[3]));
          if (nth < 1) return "#VALUE!";
          let count = 0, pos = 0;
          while ((pos = src.indexOf(oldS, pos)) !== -1) {
            if (++count === nth) return src.slice(0, pos) + newS + src.slice(pos + oldS.length);
            pos += oldS.length;
          }
          return src;
        }
        return src.split(oldS).join(newS);
      }
      case "REPLACE": {
        const src = String(args[0] ?? ""), start = Math.max(1, toNum(args[1])) - 1, len = Math.max(0, toNum(args[2])), rep = String(args[3] ?? "");
        return src.slice(0, start) + rep + src.slice(start + len);
      }
      case "TEXTBEFORE": {
        const src = String(args[0] ?? ""), d = String(args[1] ?? "");
        const idx = src.indexOf(d);
        return idx === -1 ? (args.length >= 6 ? args[5] : "#N/A") : src.slice(0, idx);
      }
      case "TEXTAFTER": {
        const src = String(args[0] ?? ""), d = String(args[1] ?? "");
        const idx = src.indexOf(d);
        return idx === -1 ? (args.length >= 6 ? args[5] : "#N/A") : src.slice(idx + d.length);
      }
      case "TRIM": return String(args[0] ?? "").trim().replace(/\s+/g, " ");
      case "CLEAN": return String(args[0] ?? "").replace(/[\x00-\x1F]/g, "");
      case "UPPER": return String(args[0] ?? "").toUpperCase();
      case "LOWER": return String(args[0] ?? "").toLowerCase();
      case "PROPER": return String(args[0] ?? "").toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
      case "REPT": { const n = Math.max(0, Math.min(2000, Math.trunc(toNum(args[1])))); return String(args[0] ?? "").repeat(n); }
      case "EXACT": return String(args[0] ?? "") === String(args[1] ?? "");
      case "CHAR": return String.fromCharCode(Math.trunc(toNum(args[0])));
      case "CODE": { const s = String(args[0] ?? ""); return s ? s.charCodeAt(0) : "#VALUE!"; }
      case "FIXED": {
        const n = toNum(args[0]), dec = args.length >= 2 ? Math.max(0, Math.trunc(toNum(args[1]))) : 2;
        const noCommas = args.length >= 3 && Boolean(args[2] && args[2] !== 0);
        return n.toLocaleString("en-US", { useGrouping: !noCommas, minimumFractionDigits: dec, maximumFractionDigits: dec });
      }
      case "DOLLAR":
      case "RMB": {
        const sym = fn === "RMB" ? "¥" : "$";
        const n = toNum(args[0]), dec = args.length >= 2 ? Math.max(0, Math.trunc(toNum(args[1]))) : 2;
        const absF = Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
        return n < 0 ? `-${sym}${absF}` : `${sym}${absF}`;
      }
      case "T": return typeof args[0] === "string" ? args[0] : "";
      case "N": return typeof args[0] === "number" ? args[0] : (typeof args[0] === "boolean" ? (args[0] ? 1 : 0) : 0);

      /* --- Date & Time Functions --- */
      case "TODAY": return new Date().toISOString().slice(0, 10);
      case "NOW": return new Date().toISOString().replace("T", " ").slice(0, 19);
      case "DATE": {
        const d = new Date(Date.UTC(Math.trunc(toNum(args[0])), Math.trunc(toNum(args[1])) - 1, Math.trunc(toNum(args[2]))));
        return dateToIsoYmd(d);
      }
      case "TIME": return ((toNum(args[0]) * 3600 + toNum(args[1]) * 60 + toNum(args[2])) % 86400) / 86400;
      case "DATEVALUE": { const d = parseExcelDateInput(args[0]); return d ? dateToExcelSerial(d) : "#VALUE!"; }
      case "YEAR": { const d = parseExcelDateInput(args[0]); return d ? d.getUTCFullYear() : "#VALUE!"; }
      case "MONTH": { const d = parseExcelDateInput(args[0]); return d ? d.getUTCMonth() + 1 : "#VALUE!"; }
      case "DAY": { const d = parseExcelDateInput(args[0]); return d ? d.getUTCDate() : "#VALUE!"; }
      case "HOUR": { const d = parseExcelDateInput(args[0]); return d ? d.getUTCHours() : "#VALUE!"; }
      case "MINUTE": { const d = parseExcelDateInput(args[0]); return d ? d.getUTCMinutes() : "#VALUE!"; }
      case "SECOND": { const d = parseExcelDateInput(args[0]); return d ? d.getUTCSeconds() : "#VALUE!"; }
      case "WEEKDAY": {
        const d = parseExcelDateInput(args[0]);
        if (!d) return "#VALUE!";
        const dow = d.getUTCDay(); // 0=Sun..6=Sat
        const rt = args.length >= 2 ? Math.trunc(toNum(args[1])) : 1;
        if (rt === 2) return dow === 0 ? 7 : dow;
        if (rt === 3) return dow === 0 ? 6 : dow - 1;
        return dow + 1;
      }
      case "WEEKNUM":
      case "ISOWEEKNUM": {
        const d = parseExcelDateInput(args[0]);
        if (!d) return "#VALUE!";
        const start = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
        return Math.ceil((((d - start) / 86400000) + start.getUTCDay() + 1) / 7);
      }
      case "DAYS": {
        const d2 = parseExcelDateInput(args[0]), d1 = parseExcelDateInput(args[1]);
        if (!d1 || !d2) return "#VALUE!";
        return Math.round((Date.UTC(d2.getUTCFullYear(), d2.getUTCMonth(), d2.getUTCDate()) - Date.UTC(d1.getUTCFullYear(), d1.getUTCMonth(), d1.getUTCDate())) / 86400000);
      }
      case "DATEDIF": {
        const d1 = parseExcelDateInput(args[0]), d2 = parseExcelDateInput(args[1]);
        const unit = String(args[2] ?? "D").toUpperCase();
        if (!d1 || !d2 || d1 > d2) return "#NUM!";
        if (unit === "D") return Math.round((d2 - d1) / 86400000);
        let years = d2.getUTCFullYear() - d1.getUTCFullYear();
        let months = d2.getUTCMonth() - d1.getUTCMonth();
        let days = d2.getUTCDate() - d1.getUTCDate();
        if (days < 0) months--;
        if (months < 0) { years--; months += 12; }
        if (unit === "Y") return years;
        if (unit === "M") return years * 12 + months;
        if (unit === "YM") return months;
        return Math.round((d2 - d1) / 86400000);
      }
      case "EDATE": {
        const d = parseExcelDateInput(args[0]), m = Math.trunc(toNum(args[1]));
        if (!d) return "#VALUE!";
        const target = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + m, d.getUTCDate()));
        return dateToIsoYmd(target);
      }
      case "EOMONTH": {
        const d = parseExcelDateInput(args[0]), m = Math.trunc(toNum(args[1]));
        if (!d) return "#VALUE!";
        const target = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + m + 1, 0));
        return dateToIsoYmd(target);
      }
      case "NETWORKDAYS": {
        const d1 = parseExcelDateInput(args[0]), d2 = parseExcelDateInput(args[1]);
        if (!d1 || !d2) return "#VALUE!";
        const sign = d2 >= d1 ? 1 : -1;
        const start = new Date(Date.UTC((sign > 0 ? d1 : d2).getUTCFullYear(), (sign > 0 ? d1 : d2).getUTCMonth(), (sign > 0 ? d1 : d2).getUTCDate()));
        const end = new Date(Date.UTC((sign > 0 ? d2 : d1).getUTCFullYear(), (sign > 0 ? d2 : d1).getUTCMonth(), (sign > 0 ? d2 : d1).getUTCDate()));
        let cnt = 0;
        for (let cur = new Date(start); cur <= end; cur.setUTCDate(cur.getUTCDate() + 1)) {
          const wd = cur.getUTCDay();
          if (wd !== 0 && wd !== 6) cnt++;
        }
        return cnt * sign;
      }
      case "WORKDAY": {
        const d = parseExcelDateInput(args[0]);
        let days = Math.trunc(toNum(args[1]));
        if (!d) return "#VALUE!";
        const step = days >= 0 ? 1 : -1;
        let rem = Math.abs(days);
        const cur = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
        while (rem > 0) {
          cur.setUTCDate(cur.getUTCDate() + step);
          if (cur.getUTCDay() !== 0 && cur.getUTCDay() !== 6) rem--;
        }
        return dateToIsoYmd(cur);
      }
      case "YEARFRAC": {
        const d1 = parseExcelDateInput(args[0]), d2 = parseExcelDateInput(args[1]);
        if (!d1 || !d2) return "#VALUE!";
        return Math.abs(d2 - d1) / (86400000 * 365.25);
      }

      /* --- Financial Functions --- */
      case "PMT": {
        const rate = toNum(args[0]), nper = toNum(args[1]), pv = toNum(args[2]), fv = args.length >= 4 ? toNum(args[3]) : 0, type = args.length >= 5 ? toNum(args[4]) : 0;
        if (rate === 0) return -(pv + fv) / nper;
        const pvif = Math.pow(1 + rate, nper);
        let pmt = -(rate * (pv * pvif + fv)) / (pvif - 1);
        if (type === 1) pmt /= (1 + rate);
        return pmt;
      }
      case "FV": {
        const rate = toNum(args[0]), nper = toNum(args[1]), pmt = toNum(args[2]), pv = args.length >= 4 ? toNum(args[3]) : 0, type = args.length >= 5 ? toNum(args[4]) : 0;
        if (rate === 0) return -(pv + pmt * nper);
        const f = Math.pow(1 + rate, nper);
        return -(pv * f + pmt * (1 + rate * type) * ((f - 1) / rate));
      }
      case "PV": {
        const rate = toNum(args[0]), nper = toNum(args[1]), pmt = toNum(args[2]), fv = args.length >= 4 ? toNum(args[3]) : 0, type = args.length >= 5 ? toNum(args[4]) : 0;
        if (rate === 0) return -(fv + pmt * nper);
        const f = Math.pow(1 + rate, nper);
        return -(fv + pmt * (1 + rate * type) * ((f - 1) / rate)) / f;
      }
      case "NPER": {
        const rate = toNum(args[0]), pmt = toNum(args[1]), pv = toNum(args[2]), fv = args.length >= 4 ? toNum(args[3]) : 0, type = args.length >= 5 ? toNum(args[4]) : 0;
        if (rate === 0) return -(pv + fv) / pmt;
        const p = pmt * (1 + rate * type);
        return Math.log((p - fv * rate) / (p + pv * rate)) / Math.log(1 + rate);
      }
      case "RATE": {
        const nper = toNum(args[0]), pmt = toNum(args[1]), pv = toNum(args[2]), fv = args.length >= 4 ? toNum(args[3]) : 0, type = args.length >= 5 ? toNum(args[4]) : 0;
        let r = args.length >= 6 ? toNum(args[5]) : 0.1;
        for (let iter = 0; iter < 50; iter++) {
          const f = Math.pow(1 + r, nper);
          const y = pv * f + pmt * (1 + r * type) * ((f - 1) / r) + fv;
          const dy = nper * pv * Math.pow(1 + r, nper - 1) + pmt * (type * ((f - 1) / r) + (1 + r * type) * ((nper * r * Math.pow(1 + r, nper - 1) - (f - 1)) / (r * r)));
          if (Math.abs(dy) < 1e-12) break;
          const next = r - y / dy;
          if (Math.abs(next - r) < 1e-9) return next;
          r = next;
        }
        return r;
      }
      case "IPMT":
      case "PPMT": {
        const rate = toNum(args[0]), per = Math.trunc(toNum(args[1])), nper = toNum(args[2]), pv = toNum(args[3]), fv = args.length >= 5 ? toNum(args[4]) : 0;
        if (per < 1 || per > nper) return "#NUM!";
        const pmt = invokeExcelFunction("PMT", [rate, nper, pv, fv, 0], coord);
        const bal = pv * Math.pow(1 + rate, per - 1) + pmt * ((Math.pow(1 + rate, per - 1) - 1) / rate);
        const ipmt = -bal * rate;
        return fn === "IPMT" ? ipmt : (pmt - ipmt);
      }
      case "NPV": {
        const rate = toNum(args[0]), cfs = numericValues(args.slice(1));
        return cfs.reduce((acc, cf, idx) => acc + cf / Math.pow(1 + rate, idx + 1), 0);
      }
      case "IRR": {
        const cfs = numericValues([args[0]]);
        if (cfs.length < 2) return "#NUM!";
        let r = args.length >= 2 ? toNum(args[1]) : 0.1;
        for (let iter = 0; iter < 100; iter++) {
          let npv = 0, dnpv = 0;
          for (let t = 0; t < cfs.length; t++) {
            const denom = Math.pow(1 + r, t);
            npv += cfs[t] / denom;
            if (t > 0) dnpv -= (t * cfs[t]) / (denom * (1 + r));
          }
          if (Math.abs(npv) < 1e-7) return r;
          if (Math.abs(dnpv) < 1e-12) break;
          r = r - npv / dnpv;
        }
        return Number.isFinite(r) ? r : "#NUM!";
      }
      case "SLN": return (toNum(args[0]) - toNum(args[1])) / toNum(args[2]);
      case "DB":
      case "DDB": {
        const cost = toNum(args[0]), salvage = toNum(args[1]), life = toNum(args[2]), period = Math.trunc(toNum(args[3]));
        const factor = args.length >= 5 ? toNum(args[4]) : 2;
        if (life <= 0 || period < 1) return "#NUM!";
        let book = cost, dep = 0;
        for (let p = 1; p <= period; p++) {
          dep = Math.min(book - salvage, (book * factor) / life);
          if (dep < 0) dep = 0;
          book -= dep;
        }
        return dep;
      }
      case "IFERROR": {
        const v = args[0];
        return isErrorValue(v) ? (args[1] ?? "") : v;
      }
      case "IFNA": {
        const v = args[0];
        return v === "#N/A" ? (args[1] ?? "") : v;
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
  _formatPainterStyle: null,
  _formatPainterLocked: false,
  _clipboardInternal: null,
  _fillDrag: null,
  _colResize: null,
  _rowResize: null,
  _fnAcState: { items: [], activeIdx: 0, tokenStart: 0, tokenEnd: 0 },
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
    showFormulas: false,
    colWidths: {},
    showChart: false,
    chartType: "bar",
    chartRange: "A2:B7",
    chartTitle: "实时数据联动图表",
    altView: "grid", // 'grid' | 'kanban' | 'gallery'
    kanbanGroupCol: -1,
    namedRanges: {},
    formulaAudit: null, // { cellKey, precedents: Set, dependents: Set }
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
    this.gridContainerEl = document.getElementById("excel-grid-container");
    this.altViewEl = document.getElementById("excel-alt-view");
    this.pagerEl = document.getElementById("excel-pager-bar");
    this.formulaInput = document.getElementById("excel-formula-input");
    this.coordBox = document.getElementById("excel-coord-box");
    this.diagPill = document.getElementById("excel-diag-pill");
    this.sheetTabsEl = document.getElementById("excel-sheet-tabs");
    this.chartPanel = document.getElementById("excel-chart-panel");
    this.chartSvgWrap = document.getElementById("excel-chart-svg-wrap");
    this.sqlPanelEl = document.getElementById("excel-sql-panel");
    this.fnAcEl = document.getElementById("excel-fn-autocomplete");
    this.filterPopoverEl = document.getElementById("excel-filter-popover");
    this.ctxMenuEl = document.getElementById("excel-context-menu");

    this.bindGridDelegation();
    this.bindToolbar();
    this.bindSqlConsole();
    this.recalcAndRender();
  },

  closeExcelOverlays() {
    if (this.ctxMenuEl) this.ctxMenuEl.style.display = "none";
    if (this.filterPopoverEl) this.filterPopoverEl.style.display = "none";
    this.hideFormulaAutocomplete();
  },

  bindGridDelegation() {
    if (!this.tableEl) return;

    // Close overlays on outside click
    document.addEventListener("mousedown", (e) => {
      if (this.ctxMenuEl && this.ctxMenuEl.style.display !== "none" && !this.ctxMenuEl.contains(e.target)) {
        this.ctxMenuEl.style.display = "none";
      }
      if (this.filterPopoverEl && this.filterPopoverEl.style.display !== "none"
        && !this.filterPopoverEl.contains(e.target) && !e.target.closest(".excel-af-btn")) {
        this.filterPopoverEl.style.display = "none";
      }
      if (this.fnAcEl && this.fnAcEl.classList.contains("open")
        && !this.fnAcEl.contains(e.target) && e.target !== this.formulaInput) {
        this.hideFormulaAutocomplete();
      }
    });

    this.tableEl.addEventListener("mousedown", (e) => {
      if (e.button === 2) return; // Handled by contextmenu
      this.closeExcelOverlays();

      // 1. Column resize handle drag
      const colResizer = e.target.closest(".excel-col-resizer");
      if (colResizer) {
        e.preventDefault();
        e.stopPropagation();
        const c = Number(colResizer.getAttribute("data-resize-col"));
        const th = colResizer.closest("th");
        const startW = th ? th.getBoundingClientRect().width : (this.state.colWidths[c] || 104);
        this._colResize = { c, startX: e.clientX, startW };
        document.body.classList.add("excel-resizing-col");
        return;
      }

      // 2. Row resize handle drag
      const rowResizer = e.target.closest(".excel-row-resizer");
      if (rowResizer) {
        e.preventDefault();
        e.stopPropagation();
        const r = Number(rowResizer.getAttribute("data-resize-row"));
        const tr = rowResizer.closest("tr");
        const startH = tr ? tr.getBoundingClientRect().height : (this.currentSheet()?.rowHeights?.[r] || 28);
        this._rowResize = { r, startY: e.clientY, startH };
        document.body.classList.add("excel-resizing-row");
        return;
      }

      // 3. Smart Fill Handle drag
      if (e.target.closest(".excel-fill-handle")) {
        e.preventDefault();
        e.stopPropagation();
        const bounds = this.normalizedSelection();
        this._fillDrag = { src: bounds, target: { ...bounds } };
        return;
      }

      // 4. Column AutoFilter dropdown trigger button
      const afBtn = e.target.closest(".excel-af-btn");
      if (afBtn) {
        e.preventDefault();
        e.stopPropagation();
        const col = Number(afBtn.getAttribute("data-af-col"));
        this.openColumnFilterPopover(col, afBtn);
        return;
      }

      // 5. Data Validation inline dropdown picker trigger
      const dvBtn = e.target.closest(".excel-dv-btn");
      if (dvBtn) {
        e.preventDefault();
        e.stopPropagation();
        const r = Number(dvBtn.getAttribute("data-dv-r"));
        const c = Number(dvBtn.getAttribute("data-dv-c"));
        this.openCellValidationPicker(r, c, dvBtn);
        return;
      }

      // 6. Corner header click -> select all visible cells
      if (e.target.closest("th.corner-hdr")) {
        const maxR = Math.min(this.ROWS - 1, this.pageStartRow + this.PAGE_ROWS - 1);
        this.state.activeCell = { r: this.pageStartRow, c: 0 };
        this.state.selection = { r1: this.pageStartRow, c1: 0, r2: maxR, c2: this.COLS - 1 };
        this.highlightSelectionInDom();
        this.updateFormulaBarAndStats();
        return;
      }

      // 7. Column header click -> select column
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

      // 8. Row header click -> select row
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
      if (e.shiftKey) {
        this.state.selection = { r1: this.state.activeCell.r, c1: this.state.activeCell.c, r2: r, c2: c };
      } else {
        this.isSelecting = true;
        this.state.activeCell = { r, c };
        this.state.selection = { r1: r, c1: c, r2: r, c2: c };
      }
      this.highlightSelectionInDom();
      this.updateFormulaBarAndStats();
    });

    this.tableEl.addEventListener("mouseover", (e) => {
      if (this._fillDrag) {
        const td = e.target.closest("td[data-r]");
        if (!td) return;
        const r = Number(td.getAttribute("data-r"));
        const c = Number(td.getAttribute("data-c"));
        const s = this._fillDrag.src;
        // Decide whether fill is primarily vertical or horizontal (just like Excel)
        const vDist = r > s.r2 ? (r - s.r2) : (r < s.r1 ? (s.r1 - r) : 0);
        const hDist = c > s.c2 ? (c - s.c2) : (c < s.c1 ? (s.c1 - c) : 0);
        if (vDist >= hDist) {
          this._fillDrag.target = {
            r1: Math.min(s.r1, r),
            c1: s.c1,
            r2: Math.max(s.r2, r),
            c2: s.c2
          };
        } else {
          this._fillDrag.target = {
            r1: s.r1,
            c1: Math.min(s.c1, c),
            r2: s.r2,
            c2: Math.max(s.c2, c)
          };
        }
        this.highlightFillPreviewInDom();
        return;
      }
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
      // Double-click column resizer -> autofit that single column
      const colResizer = e.target.closest(".excel-col-resizer");
      if (colResizer) {
        e.preventDefault();
        e.stopPropagation();
        this.autoFitSingleColumn(Number(colResizer.getAttribute("data-resize-col")));
        return;
      }
      // Double-click row resizer -> reset row height
      const rowResizer = e.target.closest(".excel-row-resizer");
      if (rowResizer) {
        e.preventDefault();
        e.stopPropagation();
        const r = Number(rowResizer.getAttribute("data-resize-row"));
        const sheet = this.currentSheet();
        if (sheet?.rowHeights) { delete sheet.rowHeights[r]; this.renderGrid(); this.notifyChanged(); }
        return;
      }
      // Double-click fill handle -> auto-fill down to adjacent column's bottom row!
      if (e.target.closest(".excel-fill-handle")) {
        e.preventDefault();
        e.stopPropagation();
        this.doubleClickFillHandleDown();
        return;
      }
      const td = e.target.closest("td[data-r]");
      if (!td) return;
      this.startInlineEdit(Number(td.getAttribute("data-r")), Number(td.getAttribute("data-c")));
    });

    // Right-click Context Menu on cells, column headers, and row headers
    this.tableEl.addEventListener("contextmenu", (e) => {
      const td = e.target.closest("td[data-r]");
      const colHdr = e.target.closest("th[data-col-hdr]");
      const rowHdr = e.target.closest("th[data-row-hdr]");
      if (!td && !colHdr && !rowHdr) return;
      e.preventDefault();
      if (td) {
        const r = Number(td.getAttribute("data-r"));
        const c = Number(td.getAttribute("data-c"));
        const sel = this.normalizedSelection();
        if (r < sel.r1 || r > sel.r2 || c < sel.c1 || c > sel.c2) {
          this.selectSingleCell(r, c);
        }
        this.openExcelContextMenu(e.clientX, e.clientY, "cell");
      } else if (colHdr) {
        const c = Number(colHdr.getAttribute("data-col-hdr"));
        const maxR = Math.min(this.ROWS - 1, this.pageStartRow + this.PAGE_ROWS - 1);
        this.state.activeCell = { r: this.pageStartRow, c };
        this.state.selection = { r1: this.pageStartRow, c1: c, r2: maxR, c2: c };
        this.highlightSelectionInDom();
        this.updateFormulaBarAndStats();
        this.openExcelContextMenu(e.clientX, e.clientY, "col");
      } else if (rowHdr) {
        const r = Number(rowHdr.getAttribute("data-row-hdr"));
        this.state.activeCell = { r, c: 0 };
        this.state.selection = { r1: r, c1: 0, r2: r, c2: this.COLS - 1 };
        this.highlightSelectionInDom();
        this.updateFormulaBarAndStats();
        this.openExcelContextMenu(e.clientX, e.clientY, "row");
      }
    });

    // Global mousemove / mouseup for column resize, row resize, fill handle, and format painter
    document.addEventListener("mousemove", (e) => {
      if (this._colResize) {
        const { c, startX, startW } = this._colResize;
        const nextW = Math.max(44, Math.min(520, Math.round(startW + (e.clientX - startX))));
        this.state.colWidths[c] = nextW;
        const sheet = this.currentSheet();
        if (sheet) { sheet.colWidths = sheet.colWidths || {}; sheet.colWidths[c] = nextW; }
        this.tableEl?.querySelectorAll(`th[data-col-hdr="${c}"], td[data-c="${c}"]:not([colspan])`).forEach(el => {
          el.style.width = `${nextW}px`;
          el.style.minWidth = `${nextW}px`;
          el.style.maxWidth = `${nextW}px`;
        });
        return;
      }
      if (this._rowResize) {
        const { r, startY, startH } = this._rowResize;
        const nextH = Math.max(20, Math.min(280, Math.round(startH + (e.clientY - startY))));
        const sheet = this.currentSheet();
        if (sheet) { sheet.rowHeights = sheet.rowHeights || {}; sheet.rowHeights[r] = nextH; }
        const tr = this.tableEl?.querySelector(`th[data-row-hdr="${r}"]`)?.closest("tr");
        if (tr) tr.style.height = `${nextH}px`;
      }
    });

    document.addEventListener("mouseup", () => {
      if (this._colResize) {
        this._colResize = null;
        document.body.classList.remove("excel-resizing-col");
        this.notifyChanged();
      }
      if (this._rowResize) {
        this._rowResize = null;
        document.body.classList.remove("excel-resizing-row");
        this.notifyChanged();
      }
      if (this._fillDrag) {
        const { src, target } = this._fillDrag;
        this._fillDrag = null;
        this.tableEl?.querySelectorAll("td.fill-preview").forEach(td => td.classList.remove("fill-preview"));
        if (target.r1 !== src.r1 || target.r2 !== src.r2 || target.c1 !== src.c1 || target.c2 !== src.c2) {
          this.applySmartFillDrag(src, target);
        }
      }
      if (this.isSelecting) {
        this.isSelecting = false;
        if (this._formatPainterStyle) {
          this.applyFormatPainterToSelection();
        }
      }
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
    if (cellCount > 10_000) return;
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
    // Editable Name Box (jump to C20, A1:D10, or Sheet2!B5)
    if (this.coordBox) {
      this.coordBox.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          e.stopPropagation();
          this.jumpToNameBoxAddress(this.coordBox.value);
          this.coordBox.blur();
        } else if (e.key === "Escape") {
          e.preventDefault();
          e.stopPropagation();
          this.updateFormulaBarAndStats();
          this.coordBox.blur();
        }
      });
      this.coordBox.addEventListener("focus", () => this.coordBox.select());
    }

    // fx Function Catalog Button
    document.getElementById("excel-fx-btn")?.addEventListener("click", () => this.openFunctionCatalogModal());
    document.getElementById("excel-btn-fn-catalog")?.addEventListener("click", () => this.openFunctionCatalogModal());

    // Formula Bar with Live Function Autocomplete
    if (this.formulaInput) {
      this.formulaInput.addEventListener("input", () => this.updateFormulaAutocomplete());
      this.formulaInput.addEventListener("keydown", (e) => {
        if (this.fnAcEl?.classList.contains("open") && this._fnAcState.items.length > 0) {
          if (e.key === "ArrowDown") {
            e.preventDefault();
            e.stopPropagation();
            this._fnAcState.activeIdx = (this._fnAcState.activeIdx + 1) % this._fnAcState.items.length;
            this.renderFormulaAutocompleteList();
            return;
          }
          if (e.key === "ArrowUp") {
            e.preventDefault();
            e.stopPropagation();
            this._fnAcState.activeIdx = (this._fnAcState.activeIdx - 1 + this._fnAcState.items.length) % this._fnAcState.items.length;
            this.renderFormulaAutocompleteList();
            return;
          }
          if (e.key === "Tab") {
            e.preventDefault();
            e.stopPropagation();
            this.acceptFormulaAutocomplete(this._fnAcState.activeIdx);
            return;
          }
          if (e.key === "Escape") {
            e.preventDefault();
            e.stopPropagation();
            this.hideFormulaAutocomplete();
            return;
          }
        }
        if (e.key === "Enter") {
          e.preventDefault();
          e.stopPropagation();
          this.hideFormulaAutocomplete();
          const { r, c } = this.state.activeCell;
          const balanced = autoBalanceFormulaParens(this.formulaInput.value);
          const didAutoClose = balanced !== this.formulaInput.value;
          this._skipNextFormulaChange = true;
          this.setCellRaw(r, c, balanced);
          if (didAutoClose) showToast("已静默自动补全公式缺失的右括号（零烦人报错音！）");
          this.formulaInput.blur();
          this.moveActiveCell(1, 0);
          setTimeout(() => { this._skipNextFormulaChange = false; }, 0);
        }
      });
      this.formulaInput.addEventListener("change", () => {
        if (this._skipNextFormulaChange) {
          this._skipNextFormulaChange = false;
          return;
        }
        this.hideFormulaAutocomplete();
        const { r, c } = this.state.activeCell;
        this.setCellRaw(r, c, autoBalanceFormulaParens(this.formulaInput.value));
      });
    }

    // Undo / Redo / Format Painter
    document.getElementById("excel-btn-undo")?.addEventListener("click", () => this.undo());
    document.getElementById("excel-btn-redo")?.addEventListener("click", () => this.redo());
    const painterBtn = document.getElementById("excel-btn-painter");
    if (painterBtn) {
      painterBtn.addEventListener("click", () => this.toggleFormatPainter(false));
      painterBtn.addEventListener("dblclick", () => this.toggleFormatPainter(true));
    }

    // Freeze Header / First-Col
    const freezeBtn = document.getElementById("excel-btn-freeze");
    if (freezeBtn) {
      freezeBtn.onclick = () => {
        if (!this.state.freezeHeader) {
          this.state.freezeHeader = true;
          this.state.freezeFirstCol = false;
          showToast("已锁定首行表头：向下滚动千行表头始终置顶可见！");
        } else if (!this.state.freezeFirstCol) {
          this.state.freezeFirstCol = true;
          showToast("已同时锁定「首行表头 + 首列维度」");
        } else {
          this.state.freezeHeader = false;
          this.state.freezeFirstCol = false;
          showToast("已解除表头与首列冻结");
        }
        freezeBtn.classList.toggle("active", this.state.freezeHeader || this.state.freezeFirstCol);
        this.renderGrid();
      };
    }

    // Gridlines Toggle
    document.getElementById("excel-btn-gridlines")?.addEventListener("click", () => {
      const sheet = this.currentSheet();
      if (!sheet) return;
      sheet.hideGridLines = !sheet.hideGridLines;
      document.getElementById("excel-btn-gridlines")?.classList.toggle("active", !sheet.hideGridLines);
      this.renderGrid();
      this.notifyChanged();
      showToast(sheet.hideGridLines ? "已隐藏单元格网格线" : "已显示单元格网格线");
    });

    // Show Formulas Toggle (Ctrl+~)
    document.getElementById("excel-btn-show-formulas")?.addEventListener("click", () => this.toggleShowFormulas());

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

    const pasteBtn = document.getElementById("excel-btn-paste-values");
    if (pasteBtn) {
      pasteBtn.onclick = () => {
        this.state.purePasteOnly = !this.state.purePasteOnly;
        pasteBtn.classList.toggle("active", this.state.purePasteOnly);
        showToast(this.state.purePasteOnly
          ? "已开启「默认纯值粘贴」：从外部复制数据自动剥离边框与底色"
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
        else if (fn === "VLOOKUP") formula = `=VLOOKUP(${colIndexToLetter(c1)}${r1 + 1},A2:C10,2,0)`;
        else if (fn === "XLOOKUP") formula = `=XLOOKUP(${colIndexToLetter(c1)}${r1 + 1},A2:A6,B2:B6,"未匹配")`;
        else if (fn === "SUMIF") formula = `=SUMIF(${rangeRef},">0")`;
        else if (fn === "SUMIFS") formula = `=SUMIFS(${rangeRef},${rangeRef},">0")`;
        else if (fn === "COUNTIF") formula = `=COUNTIF(${rangeRef},">0")`;
        else if (fn === "IFERROR") {
          const curRaw = String(this.currentSheet()?.cells?.[`${r1},${c1}`]?.raw || "");
          const inner = curRaw.startsWith("=") ? curRaw.slice(1) : `${colIndexToLetter(c1)}${r1 + 1}`;
          this.setCellRaw(r1, c1, `=IFERROR(${inner},0)`);
          showToast(`已为 ${colIndexToLetter(c1)}${r1 + 1} 包裹 IFERROR 容错公式`);
          return;
        }
        this.setCellRaw(targetR, c1, formula);
        this.selectSingleCell(targetR, c1);
        showToast(`已在 ${colIndexToLetter(c1)}${targetR + 1} 生成 ${fn} 公式`);
      };
    });

    // Character & Cell formatting
    document.getElementById("excel-btn-bold")?.addEventListener("click", () => this.toggleSelectionProp("bold"));
    document.getElementById("excel-btn-italic")?.addEventListener("click", () => this.toggleSelectionProp("italic"));
    document.getElementById("excel-btn-underline")?.addEventListener("click", () => this.toggleSelectionProp("underline"));
    document.getElementById("excel-btn-strike")?.addEventListener("click", () => this.toggleSelectionProp("strike"));
    document.getElementById("excel-btn-wrap-text")?.addEventListener("click", () => this.toggleSelectionProp("wrap"));
    document.getElementById("excel-btn-borders")?.addEventListener("click", () => this.toggleSelectionProp("border"));
    document.getElementById("excel-btn-dec-inc")?.addEventListener("click", () => this.adjustDecimals(1));
    document.getElementById("excel-btn-dec-dec")?.addEventListener("click", () => this.adjustDecimals(-1));
    document.getElementById("excel-btn-indent-inc")?.addEventListener("click", () => this.adjustSelectionIndent(1));
    document.getElementById("excel-btn-indent-dec")?.addEventListener("click", () => this.adjustSelectionIndent(-1));
    document.querySelectorAll("[data-excel-align]").forEach(btn => {
      btn.onclick = () => this.setSelectionProp("align", btn.getAttribute("data-excel-align"));
    });
    document.querySelectorAll("[data-excel-valign]").forEach(btn => {
      btn.onclick = () => this.setSelectionProp("vAlign", btn.getAttribute("data-excel-valign"));
    });
    document.querySelectorAll("[data-excel-bdr]").forEach(btn => {
      btn.onclick = () => this.applyBorderPreset(btn.getAttribute("data-excel-bdr"));
    });
    document.getElementById("excel-fg-color")?.addEventListener("input", (e) => this.setSelectionProp("color", e.target.value));
    document.getElementById("excel-bg-color")?.addEventListener("input", (e) => this.setSelectionProp("bg", e.target.value));
    document.getElementById("excel-btn-clear-fmt")?.addEventListener("click", () => this.clearSelectionFormats());
    document.getElementById("excel-btn-clear-all")?.addEventListener("click", () => this.clearSelectionAll());
    document.getElementById("excel-btn-condfmt")?.addEventListener("click", () => this.openConditionalFormatModal());

    // Data & Review tools
    document.getElementById("excel-btn-autofilter")?.addEventListener("click", () => this.toggleAutoFilter());
    document.getElementById("excel-btn-multi-sort")?.addEventListener("click", () => this.openMultiLevelSortModal());
    document.getElementById("excel-btn-validation")?.addEventListener("click", () => this.openDataValidationModal());
    document.getElementById("excel-btn-comment")?.addEventListener("click", () => this.openCellCommentModal());
    document.getElementById("excel-btn-hyperlink")?.addEventListener("click", () => this.openCellHyperlinkModal());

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
        if (fmtSel.value === "custom") {
          this.openCustomNumFmtModal();
          return;
        }
        this.applySelectionNumFmt(fmtSel.value);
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
    document.getElementById("excel-btn-drop-empty-rows")?.addEventListener("click", () => this.dropEmptyRows());
    document.getElementById("excel-btn-copy-md-table")?.addEventListener("click", () => this.copySelectionAsMarkdownTable());
    document.getElementById("excel-btn-sparkline")?.addEventListener("click", () => this.openSparklineModal());
    document.getElementById("excel-btn-named-ranges")?.addEventListener("click", () => this.openNamedRangesModal());
    document.getElementById("excel-btn-audit-formula")?.addEventListener("click", () => this.toggleFormulaAudit());
    document.getElementById("excel-btn-flashfill")?.addEventListener("click", () => this.openFlashFillModal());
    document.getElementById("excel-btn-goalseek")?.addEventListener("click", () => this.openGoalSeekModal());
    document.getElementById("excel-btn-stats")?.addEventListener("click", () => this.openDescriptiveStatsModal());
    document.getElementById("excel-btn-kanban")?.addEventListener("click", () => this.setAltView(this.state.altView === "kanban" ? "grid" : "kanban"));
    document.getElementById("excel-btn-gallery")?.addEventListener("click", () => this.setAltView(this.state.altView === "gallery" ? "grid" : "gallery"));
    document.getElementById("excel-btn-freeze-here")?.addEventListener("click", () => this.freezeToActiveCell());
    document.getElementById("excel-btn-protect-sheet")?.addEventListener("click", () => this.toggleSheetProtection());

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
          if (this.isBigSheet()) this.fetchAndRenderBigPage();
          else this.renderGrid();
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

    // Multi-Cell Matrix Clipboard Paste (supports internal formula shifting & cut/move + external TSV)
    document.addEventListener("paste", (e) => {
      if (!document.getElementById("studio-excel")?.classList.contains("active")) return;
      if (this.editingCoord || ["INPUT", "TEXTAREA"].includes(document.activeElement?.tagName)) return;
      const text = e.clipboardData?.getData("text/plain");
      if (!text && !this._clipboardInternal) return;
      e.preventDefault();
      if (this._clipboardInternal && (!text || text === this._clipboardInternal.tsv)) {
        this.pasteInternalClipboard(this.state.purePasteOnly);
        return;
      }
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
      showToast(`已极速纯值粘贴 ${count.toLocaleString()} 个单元格（${lines.length.toLocaleString()} 行）`);
      this.notifyChanged();
    });

    // Full Excel Keyboard Navigation, Selection, Shortcuts & Direct Typing
    document.addEventListener("keydown", (e) => {
      if (!document.getElementById("studio-excel")?.classList.contains("active")) return;
      if (this.editingCoord || ["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement?.tagName)) return;
      if (document.getElementById("modal-backdrop")?.classList.contains("open")) return;

      const mod = e.ctrlKey || e.metaKey;
      const keyLow = e.key.toLowerCase();

      if (mod && keyLow === "c") { e.preventDefault(); this.copySelectionToClipboard(false); return; }
      if (mod && keyLow === "x") { e.preventDefault(); this.copySelectionToClipboard(true); return; }
      if (mod && keyLow === "v" && this._clipboardInternal) {
        // Native paste event handles system clipboard; fallback if triggered synthetically
        return;
      }
      if (mod && keyLow === "z" && !e.shiftKey) { e.preventDefault(); this.undo(); return; }
      if (mod && (keyLow === "y" || (e.shiftKey && keyLow === "z"))) { e.preventDefault(); this.redo(); return; }
      if (mod && keyLow === "b") { e.preventDefault(); this.toggleSelectionProp("bold"); return; }
      if (mod && keyLow === "i") { e.preventDefault(); this.toggleSelectionProp("italic"); return; }
      if (mod && keyLow === "u") { e.preventDefault(); this.toggleSelectionProp("underline"); return; }
      if (mod && keyLow === "d") { e.preventDefault(); this.fillDownSelection(); return; }
      if (mod && keyLow === "r") { e.preventDefault(); this.fillRightSelection(); return; }
      if (mod && keyLow === "a") { e.preventDefault(); this.selectSmartDataRegion(); return; }
      if (mod && e.key === ";") {
        e.preventDefault();
        const { r, c } = this.state.activeCell;
        this.setCellRaw(r, c, new Date().toISOString().slice(0, 10));
        showToast("已插入今日日期");
        return;
      }
      if (mod && e.shiftKey && keyLow === "l") { e.preventDefault(); this.toggleAutoFilter(); return; }
      if (e.ctrlKey && (e.key === "`" || e.key === "~")) { e.preventDefault(); this.toggleShowFormulas(); return; }

      if (e.key === "Escape") {
        this.closeExcelOverlays();
        if (this._formatPainterStyle) { this.cancelFormatPainter(); }
        if (this._clipboardInternal) { this._clipboardInternal = null; this.highlightSelectionInDom(); }
        return;
      }
      if (e.key === "F2") {
        e.preventDefault();
        this.startInlineEdit(this.state.activeCell.r, this.state.activeCell.c, { selectAll: false });
        return;
      }
      if (e.key === "PageDown") {
        if (this.ROWS > this.PAGE_ROWS) { e.preventDefault(); this.stepPage(1); }
        return;
      }
      if (e.key === "PageUp") {
        if (this.ROWS > this.PAGE_ROWS) { e.preventDefault(); this.stepPage(-1); }
        return;
      }

      if (["ArrowDown", "ArrowUp", "ArrowRight", "ArrowLeft"].includes(e.key)) {
        e.preventDefault();
        const dr = e.key === "ArrowDown" ? 1 : (e.key === "ArrowUp" ? -1 : 0);
        const dc = e.key === "ArrowRight" ? 1 : (e.key === "ArrowLeft" ? -1 : 0);
        if (mod) this.jumpToDataEdge(dr, dc, e.shiftKey);
        else if (e.shiftKey) this.extendSelectionBy(dr, dc);
        else this.moveActiveCell(dr, dc);
        return;
      }
      if (e.key === "Tab") {
        e.preventDefault();
        this.moveActiveCell(0, e.shiftKey ? -1 : 1);
        return;
      }
      if (e.key === "Delete" || e.key === "Backspace") {
        e.preventDefault();
        this.clearSelectionValues();
        return;
      }
      if (e.key === "Enter") {
        e.preventDefault();
        this.startInlineEdit(this.state.activeCell.r, this.state.activeCell.c);
        return;
      }
      // Direct typing into active cell (just like real Excel!)
      if (!mod && !e.altKey && e.key.length === 1 && !/[\x00-\x1F]/.test(e.key)) {
        e.preventDefault();
        this.startInlineEdit(this.state.activeCell.r, this.state.activeCell.c, { initialText: e.key });
      }
    });
  },

  copySelectionToClipboard(isCut = false) {
    const sheet = this.currentSheet();
    const bounds = this.normalizedSelection();
    const { r1, c1, r2, c2 } = bounds;
    const rowLim = Math.min(r2, r1 + 2000);
    const lines = [];
    const matrix = [];
    for (let r = r1; r <= rowLim; r++) {
      const vals = [];
      const rowCells = [];
      for (let c = c1; c <= c2; c++) {
        if (this.isBigSheet(sheet)) {
          const v = this.getCellRawForSheet(sheet, r, c);
          vals.push(v);
          rowCells.push({ raw: v });
        } else {
          const cell = sheet.cells[`${r},${c}`];
          vals.push(cell ? String(cell.value ?? cell.raw ?? "") : "");
          rowCells.push(cell ? JSON.parse(JSON.stringify(cell)) : null);
        }
      }
      lines.push(vals.join("\t"));
      matrix.push(rowCells);
    }
    const tsv = lines.join("\n");
    this._clipboardInternal = {
      isCut,
      sheetIdx: this.state.activeSheetIdx,
      bounds: { r1, c1, r2: rowLim, c2 },
      matrix,
      tsv
    };
    if (typeof window !== "undefined") window.__lastCopiedTsv = tsv;
    if (navigator.clipboard?.writeText) {
      navigator.clipboard.writeText(tsv).catch(() => {});
    }
    this.highlightSelectionInDom();
    const cellCount = (rowLim - r1 + 1) * (c2 - c1 + 1);
    showToast(isCut ? `已剪切 ${cellCount} 个单元格（粘贴后自动移动）` : `已复制 ${cellCount} 个单元格 (TSV + 公式引用)`);
  },

  pasteInternalClipboard(valuesOnly = false) {
    const cb = this._clipboardInternal;
    if (!cb || this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r: sr, c: sc } = this.state.activeCell;
    const drBase = sr - cb.bounds.r1;
    const dcBase = sc - cb.bounds.c1;
    const srcSheet = this.state.sheets[cb.sheetIdx];
    let count = 0;

    if (cb.isCut && srcSheet && !srcSheet.isBig) {
      for (let r = cb.bounds.r1; r <= cb.bounds.r2; r++) {
        for (let c = cb.bounds.c1; c <= cb.bounds.c2; c++) {
          delete srcSheet.cells[`${r},${c}`];
        }
      }
    }

    for (let dr = 0; dr < cb.matrix.length; dr++) {
      for (let dc = 0; dc < cb.matrix[dr].length; dc++) {
        const src = cb.matrix[dr][dc];
        const tr = sr + dr;
        const tc = sc + dc;
        const k = `${tr},${tc}`;
        if (!src) {
          if (cb.isCut) delete sheet.cells[k];
          continue;
        }
        if (valuesOnly) {
          const valText = src.value !== undefined && src.value !== null ? String(src.value) : String(src.raw ?? "");
          const prev = sheet.cells[k] ? { bold: sheet.cells[k].bold, bg: sheet.cells[k].bg } : {};
          sheet.cells[k] = { ...prev, raw: valText };
        } else {
          const copy = JSON.parse(JSON.stringify(src));
          if (!cb.isCut && typeof copy.raw === "string" && copy.raw.startsWith("=")) {
            copy.raw = shiftFormulaRefs(copy.raw, drBase, dcBase);
          }
          delete copy.cachedValue;
          sheet.cells[k] = copy;
        }
        count++;
      }
    }
    if (cb.isCut) this._clipboardInternal = null;
    this.recalcAndRender();
    showToast(valuesOnly ? `已纯值粘贴 ${count} 个单元格` : `已粘贴 ${count} 个单元格（公式引用已智能偏移）`);
    this.notifyChanged();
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
    if (sheet?.protected) {
      showToast("当前工作表已开启只读保护（可在「视图 → 工作表只读保护」解除）", "!");
      return;
    }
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
    const key = `${r},${c}`;
    const prevRaw = sheet.cells[key]?.raw ?? "";
    if (prevRaw === valStr) return;
    this.pushUndoSnapshot();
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
    this.syncToolbarToActiveCell();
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
    if (!cell) return "";
    if (this.state.showFormulas && typeof cell.raw === "string" && cell.raw.startsWith("=")) {
      return cell.raw;
    }
    if (cell.value === "" || cell.value == null) return "";
    const v = cell.value;
    if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
    if (typeof v === "number" && Number.isFinite(v)) {
      if (cell.fmt === "text") return String(cell.raw ?? v);
      if (cell.fmt === "scientific") return v.toExponential(2).toUpperCase();
      if (cell.fmt === "date") return formatExcelNumber(v, "yyyy-mm-dd", 14, !!cell.date1904);
      if (cell.fmt === "accounting") {
        if (v === 0) return "¥  -";
        const absF = Math.abs(v).toLocaleString("zh-CN", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        return v < 0 ? `¥ (${absF})` : `¥ ${absF}`;
      }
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
      else if (run.underline) s += `text-decoration:underline;${run.underlineStyle === "double" ? "text-decoration-style:double;" : ""}`;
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
    document.getElementById("excel-btn-gridlines")?.classList.toggle("active", !sheet.hideGridLines);
    document.getElementById("excel-btn-autofilter")?.classList.toggle("active", !!sheet.autoFilter);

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
    // Cross-sheet formula + Named Ranges support
    const diags = recalcSheetCells(sheet.cells, this.state.sheets, this.state.namedRanges);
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
    const protBtn = document.getElementById("excel-btn-protect-sheet");
    if (protBtn) {
      protBtn.classList.toggle("active", !!sheet.protected);
      protBtn.textContent = sheet.protected ? "🔒 工作表只读保护 (开)" : "工作表只读保护 (关)";
    }
    this.renderSheetTabs();
    this.renderGrid();
    if (this.state.altView !== "grid") this.renderAltView();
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
    this.sheetTabsEl.innerHTML = this.state.sheets.map((s, idx) => {
      const colorStyle = s.tabColor ? ` style="border-bottom:3px solid ${escapeXml(s.tabColor)};"` : "";
      return `<button type="button" class="sheet-tab ${idx === this.state.activeSheetIdx ? "active" : ""}" data-sheet-idx="${idx}"${colorStyle} title="双击重命名 · 右键更多操作"><span>${escapeXml(s.name)}</span>${canDelete ? `<span class="sheet-tab-close" data-del-sheet="${idx}" title="删除此工作表">×</span>` : ""}</button>`;
    }).join("");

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
      btn.addEventListener("contextmenu", (e) => {
        e.preventDefault();
        e.stopPropagation();
        const idx = Number(btn.getAttribute("data-sheet-idx"));
        this.openSheetTabContextMenu(e.clientX, e.clientY, idx);
      });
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
      const hdr = [`<thead><tr><th class="corner-hdr" title="点击全选可见单元格"></th>`];
      for (let i = 0; i < visibleCols.length; i++) {
        const c = visibleCols[i];
        const cw = colWidthAt(c);
        const hasHidBefore = c > 0 && !!hiddenCols[c - 1];
        const cls = hasHidBefore ? ' class="has-hidden-before"' : "";
        const title = hasHidBefore ? ' title="左侧有隐藏列（视图 → 取消隐藏行列 可展开）"' : "";
        hdr.push(`<th data-col-hdr="${c}"${cls}${title} style="width:${cw}px;min-width:${cw}px;max-width:${cw}px;">${colIndexToLetter(c)}<span class="excel-col-resizer" data-resize-col="${c}" title="拖动调整列宽 · 双击自适应"></span></th>`);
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
        parts.push(`<tr${trStyle}><th class="${rowHdrCls}" data-row-hdr="${r}">${r + 1}<span class="excel-row-resizer" data-resize-row="${r}" title="拖动调整行高 · 双击重置"></span></th>`);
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
            else if (xf.underline) styleStr += `text-decoration:underline;${xf.underlineStyle === "double" ? "text-decoration-style:double;" : ""}`;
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

          const extraCls = [isWrap ? "cell-wrap" : "", xf?.shrinkToFit ? "cell-shrink" : "", (xf?.border && !effBorders) ? "cell-border" : ""].filter(Boolean).join(" ");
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

    const af = sheet.autoFilter || null;
    const hasColFilters = !!(af && af.colFilters && Object.keys(af.colFilters).length > 0);
    const hasValidations = Array.isArray(sheet.validations) && sheet.validations.length > 0;
    const hasCondRules = Array.isArray(sheet.condRules) && sheet.condRules.length > 0;

    // Build windowed visible row indices (max PAGE_ROWS = 150 rows in DOM)
    let totalLogicalRows = this.ROWS;
    let renderRowIndices = [];
    if (this.state.filterQuery || hasColFilters) {
      const q = this.state.filterQuery;
      const matched = [];
      const headerLimit = af ? af.r1 : 0;
      for (let r = 0; r <= headerLimit && r < this.ROWS; r++) {
        if (!hiddenRows[r]) matched.push(r);
      }
      for (let r = headerLimit + 1; r < this.ROWS; r++) {
        if (hiddenRows[r]) continue;
        if (hasColFilters && !this.rowPassesColumnFilters(sheet, r)) continue;
        if (q) {
          let rowHasContent = false, rowMatches = false;
          for (let vi = 0; vi < visibleCols.length; vi++) {
            const c = visibleCols[vi];
            const cell = sheet.cells[`${r},${c}`];
            if (!cell) continue;
            const txt = String(cell.value ?? "").toLowerCase();
            if (txt) rowHasContent = true;
            if (txt.includes(q)) { rowMatches = true; break; }
          }
          if (rowHasContent && !rowMatches) continue;
        }
        matched.push(r);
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
      parts.push(`<tr${trStyle}><th class="${rowHdrCls}" data-row-hdr="${r}">${r + 1}<span class="excel-row-resizer" data-resize-row="${r}" title="拖动调整行高 · 双击重置"></span></th>`);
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

        const condStyle = hasCondRules ? this.evaluateCellCondFormat(sheet, r, c, cell) : null;
        const effBg = condStyle?.bg || cell?.bg || "";
        const effColor = condStyle?.color || cell?.color || "";
        const effBold = !!(condStyle?.bold || cell?.bold);

        let styleStr = `text-align:${align};`;
        if (!span || span.cs === 1) {
          const cw = colWidthAt(c);
          styleStr += `width:${cw}px;min-width:${cw}px;max-width:${cw}px;`;
        }
        if (effBold) styleStr += "font-weight:700;";
        if (cell?.italic) styleStr += "font-style:italic;";
        if (cell?.underline && cell?.strike) styleStr += "text-decoration:underline line-through;";
        else if (cell?.underline) styleStr += `text-decoration:underline;${cell.underlineStyle === "double" ? "text-decoration-style:double;" : ""}`;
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
        if (effBg) {
          styleStr += `background:${effBg};`;
          isDarkBg = ooxmlColorLuminance(effBg) < 135;
          if (effColor) styleStr += `color:${effColor};`;
          else styleStr += `color:${isDarkBg ? "#ffffff" : "#111827"};`;
        } else if (effColor) {
          styleStr += `color:${effColor};`;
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

        let rotStyle = "";
        if (cell?.textRotation) {
          if (cell.textRotation === 255) {
            rotStyle = ` style="writing-mode:vertical-rl;text-orientation:upright;"`;
          } else if (cell.textRotation >= 1 && cell.textRotation <= 90) {
            rotStyle = ` style="display:inline-block;transform:rotate(-${cell.textRotation}deg);transform-origin:center;"`;
          } else if (cell.textRotation >= 91 && cell.textRotation <= 180) {
            rotStyle = ` style="display:inline-block;transform:rotate(${cell.textRotation - 90}deg);transform-origin:center;"`;
          }
        }

        const isWrap = !!(cell?.wrap || String(disp).includes("\n"));
        const shieldHtml = cell?.isIdShield && disp ? `<span class="id-shield-tag" title="长数字/含E产品编码无损护盾已激活">ID</span>` : "";
        const audit = this.state.formulaAudit;
        const extraCls = [
          isWrap ? "cell-wrap" : "",
          cell?.shrinkToFit ? "cell-shrink" : "",
          (cell?.border && !cell?.borders) ? "cell-border" : "",
          cell?.comment ? "has-comment" : "",
          cell?.hyperlink ? "has-hyperlink" : "",
          audit?.precedents?.has(key) ? "audit-precedent" : "",
          audit?.dependents?.has(key) ? "audit-dependent" : ""
        ].filter(Boolean).join(" ");
        const clsAttr = extraCls ? ` class="${extraCls}"` : "";
        const titleAttr = cell?.comment ? ` title="批注：${escapeXml(cell.comment)}"` : "";
        let contentHtml = (cell?.sparkline && !this.state.showFormulas)
          ? renderSparklineSvg(cell.sparkline.values, cell.sparkline.kind, cell.sparkline.color)
          : (Array.isArray(cell?.richRuns) && cell.richRuns.length > 0 && disp === String(cell.raw ?? ""))
            ? this.renderCellRichRunsHtml(cell.richRuns, isDarkBg)
            : escapeXml(disp);
        if (cell?.hyperlink && /^(?:https?:\/\/|mailto:)/i.test(cell.hyperlink) && disp) {
          contentHtml = `<a class="cell-hyperlink" href="${escapeXml(cell.hyperlink)}" target="_blank" rel="noopener noreferrer" title="${escapeXml(cell.hyperlink)}">${contentHtml}</a>`;
        }

        // AutoFilter dropdown button on header row
        let afBtnHtml = "";
        if (af && r === af.r1 && c >= af.c1 && c <= af.c2) {
          const isColFiltered = !!(af.colFilters && af.colFilters[c]);
          afBtnHtml = `<button type="button" class="excel-af-btn${isColFiltered ? " filtered" : ""}" data-af-col="${c}" title="点击筛选或排序本列">${isColFiltered ? "▾" : "▾"}</button>`;
        }

        // Data Validation list picker trigger
        let dvBtnHtml = "";
        if (hasValidations) {
          const dv = this.getCellValidation(sheet, r, c);
          if (dv && dv.type === "list") {
            const opts = this.resolveValidationOptions(sheet, dv);
            if (opts.length > 0) {
              dvBtnHtml = `<button type="button" class="excel-dv-btn" data-dv-r="${r}" data-dv-c="${c}" title="选择预设下拉项">▾</button>`;
            }
          }
        }

        const commentMarkHtml = cell?.comment ? `<span class="excel-comment-mark" title="${escapeXml(cell.comment)}"></span>` : "";

        parts.push(`<td data-r="${r}" data-c="${c}"${clsAttr}${spanAttrs}${titleAttr} style="${styleStr}">${barHtml}<span class="cell-text-layer"${rotStyle}>${shieldHtml}${contentHtml}</span>${afBtnHtml}${dvBtnHtml}${commentMarkHtml}</td>`);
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
    const cb = this._clipboardInternal && this._clipboardInternal.sheetIdx === this.state.activeSheetIdx
      ? this._clipboardInternal : null;
    this.tableEl.querySelectorAll(".excel-fill-handle").forEach(el => el.remove());
    this.tableEl.querySelectorAll("td[data-r]").forEach(td => {
      const r = Number(td.getAttribute("data-r"));
      const c = Number(td.getAttribute("data-c"));
      td.classList.toggle("in-selection", r >= r1 && r <= r2 && c >= c1 && c <= c2);
      td.classList.toggle("active-cell", r === ar && c === ac);
      const inCb = !!(cb && r >= cb.bounds.r1 && r <= cb.bounds.r2 && c >= cb.bounds.c1 && c <= cb.bounds.c2);
      td.classList.toggle("copy-source", inCb && !cb.isCut);
      td.classList.toggle("cut-source", inCb && cb.isCut);
    });
    if (!this.isBigSheet() && !this.editingCoord) {
      const brTd = this.tableEl.querySelector(`td[data-r="${r2}"][data-c="${c2}"]`);
      if (brTd) {
        const handle = document.createElement("span");
        handle.className = "excel-fill-handle";
        handle.title = "拖动智能填充序列或公式 · 双击自动向下填充";
        brTd.appendChild(handle);
      }
    }
  },

  startInlineEdit(r, c, opts = {}) {
    const { selectAll = true, initialText = null } = opts || {};
    const td = this.tableEl?.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
    if (!td) return;
    this.editingCoord = { r, c };
    const raw = this.getCellRawForSheet(this.currentSheet(), r, c);
    td.innerHTML = `<input type="text" class="excel-cell-editor" id="excel-active-editor"/>`;
    const inp = td.querySelector("input");
    inp.value = initialText !== null ? String(initialText) : raw;
    inp.focus();
    if (initialText === null && selectAll) {
      inp.select();
    } else {
      const len = inp.value.length;
      try { inp.setSelectionRange(len, len); } catch {}
    }
    inp.onkeydown = (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        e.stopPropagation();
        this.commitInlineEdit();
        this.moveActiveCell(e.shiftKey ? -1 : 1, 0);
      } else if (e.key === "Tab") {
        e.preventDefault();
        e.stopPropagation();
        this.commitInlineEdit();
        this.moveActiveCell(0, e.shiftKey ? -1 : 1);
      } else if (e.key === "Escape") {
        e.stopPropagation();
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
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const refLabel = (r1 === r2 && c1 === c2)
      ? `${colIndexToLetter(c)}${r + 1}`
      : `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
    if (this.coordBox) {
      if ("value" in this.coordBox && this.coordBox.tagName === "INPUT") {
        if (document.activeElement !== this.coordBox) this.coordBox.value = refLabel;
      } else {
        this.coordBox.textContent = refLabel;
      }
    }
    if (this.formulaInput && document.activeElement !== this.formulaInput) {
      this.formulaInput.value = this.getCellRawForSheet(sheet, r, c);
    }

    const statEl = document.getElementById("status-metric-primary");
    const summaryEl = document.getElementById("excel-selection-summary");
    const excelActive = !!document.getElementById("studio-excel")?.classList.contains("active");
    if (this.isBigSheet(sheet)) {
      if (statEl && excelActive) {
        statEl.textContent = `${colIndexToLetter(c)}${r + 1} · ${this.ROWS.toLocaleString()} 行 × ${this.COLS} 列`;
      }
      if (summaryEl) summaryEl.style.display = "none";
      this.syncToolbarToActiveCell();
      return;
    }

    const vals = [];
    for (let rr = r1; rr <= r2; rr++) {
      for (let cc = c1; cc <= c2; cc++) {
        const cell = sheet.cells[`${rr},${cc}`];
        if (cell && cell.value !== "" && cell.value != null) {
          vals.push(cell.isIdShield ? String(cell.value) : cell.value);
        }
      }
    }
    const summary = computeExcelSelectionSummary(vals);
    if (statEl && excelActive) {
      statEl.textContent = `${refLabel} · ${this.ROWS.toLocaleString()} 行 × ${this.COLS} 列`;
    }
    if (summaryEl) {
      if (excelActive && summary.count > 0) {
        const fmtN = (n) => Number(n).toLocaleString("zh-CN", { maximumFractionDigits: 4 });
        const pills = [{ label: "计数", val: String(summary.count), disp: String(summary.count) }];
        if (summary.numCount > 0) {
          pills.push({ label: "求和", val: String(summary.sum), disp: fmtN(summary.sum) });
          pills.push({ label: "均值", val: String(summary.avg), disp: fmtN(summary.avg) });
          if (summary.numCount > 1) {
            pills.push({ label: "最小", val: String(summary.min), disp: fmtN(summary.min) });
            pills.push({ label: "最大", val: String(summary.max), disp: fmtN(summary.max) });
          }
        }
        summaryEl.innerHTML = pills.map(p =>
          `<button type="button" class="xl-sum-pill" data-copy-stat="${escapeXml(p.val)}" title="点击复制${p.label}值 (${escapeXml(p.val)})"><span class="xl-sum-k">${p.label}</span><span class="xl-sum-v">${escapeXml(p.disp)}</span></button>`
        ).join("");
        summaryEl.querySelectorAll("[data-copy-stat]").forEach(btn => {
          btn.onclick = async () => {
            const v = btn.getAttribute("data-copy-stat") || "";
            try { await navigator.clipboard.writeText(v); } catch (_) {}
            showToast(`已复制汇总值：${v}`);
          };
        });
        summaryEl.style.display = "inline-flex";
      } else {
        summaryEl.style.display = "none";
      }
    }
    this.syncToolbarToActiveCell();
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
    this.state.sheets.forEach((s, i) => { if (s) s.isActiveTab = i === this.state.activeSheetIdx; });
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
    this.state.sheets.forEach((s, i) => { if (s) s.isActiveTab = i === this.state.activeSheetIdx; });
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

  /* ---------- 4. Excel v1.9.0 Full Core Capabilities ---------- */
  syncToolbarToActiveCell() {
    const sheet = this.currentSheet();
    if (!sheet) return;
    const { r, c } = this.state.activeCell;
    const cell = this.isBigSheet(sheet) ? null : (sheet.cells[`${r},${c}`] || {});
    document.getElementById("excel-btn-bold")?.classList.toggle("active", !!cell?.bold);
    document.getElementById("excel-btn-italic")?.classList.toggle("active", !!cell?.italic);
    document.getElementById("excel-btn-underline")?.classList.toggle("active", !!cell?.underline);
    document.getElementById("excel-btn-strike")?.classList.toggle("active", !!cell?.strike);
    document.getElementById("excel-btn-wrap-text")?.classList.toggle("active", !!cell?.wrap);
    document.getElementById("excel-btn-show-formulas")?.classList.toggle("active", !!this.state.showFormulas);
    document.getElementById("excel-btn-gridlines")?.classList.toggle("active", !sheet.hideGridLines);
    document.getElementById("excel-btn-autofilter")?.classList.toggle("active", !!sheet.autoFilter);

    const align = cell?.align || "";
    document.querySelectorAll("[data-excel-align]").forEach(btn => {
      btn.classList.toggle("active", btn.getAttribute("data-excel-align") === align);
    });
    const vAlign = cell?.vAlign || "";
    document.querySelectorAll("[data-excel-valign]").forEach(btn => {
      btn.classList.toggle("active", btn.getAttribute("data-excel-valign") === vAlign);
    });

    const fontSel = document.getElementById("excel-font-select");
    if (fontSel) {
      const fam = extractPrimaryFontName(cell?.fontFamily || sheet.defaultFontFamily || "DengXian");
      ensureFontOptionInSelect(fontSel, fam);
    }
    const fsSel = document.getElementById("excel-fontsize-select");
    if (fsSel) {
      const sz = cell?.fontSize || sheet.defaultFontSize || 11;
      const szStr = String(sz);
      if ([...fsSel.options].some(o => o.value === szStr)) {
        fsSel.value = szStr;
      } else {
        const opt = document.createElement("option");
        opt.value = szStr;
        opt.textContent = `${szStr}pt`;
        fsSel.appendChild(opt);
        fsSel.value = szStr;
      }
    }
    const fmtSel = document.getElementById("excel-numfmt-select");
    if (fmtSel) {
      const fVal = cell?.fmt || "general";
      if ([...fmtSel.options].some(o => o.value === fVal)) fmtSel.value = fVal;
      else fmtSel.value = "general";
    }
  },

  jumpToNameBoxAddress(addrStr) {
    const raw = String(addrStr || "").trim();
    if (!raw) return;
    let targetSheetIdx = this.state.activeSheetIdx;
    let refPart = raw;
    const bangIdx = raw.lastIndexOf("!");
    if (bangIdx > 0) {
      const shName = raw.slice(0, bangIdx).replace(/^'|'$/g, "").replace(/''/g, "'").trim();
      refPart = raw.slice(bangIdx + 1).trim();
      const foundIdx = this.state.sheets.findIndex(s => s && s.name.toLowerCase() === shName.toLowerCase());
      if (foundIdx >= 0) targetSheetIdx = foundIdx;
    }
    const parts = refPart.split(":");
    const p1 = parseCellRef(parts[0]);
    const p2 = parts[1] ? parseCellRef(parts[1]) : p1;
    if (!p1 || !p2) {
      showToast(`无效的单元格地址：${raw}（示例：C20、A1:D10、Sheet2!B5）`, "!");
      this.updateFormulaBarAndStats();
      return;
    }
    if (targetSheetIdx !== this.state.activeSheetIdx) {
      const prevSheet = this.currentSheet();
      if (prevSheet) prevSheet.colWidths = { ...this.state.colWidths };
      this.state.activeSheetIdx = targetSheetIdx;
      this.pageStartRow = 0;
      this.syncActiveSheetLayout();
    }
    const r1 = Math.max(0, Math.min(p1.r, p2.r));
    const c1 = Math.max(0, Math.min(99, Math.min(p1.c, p2.c)));
    const r2 = Math.max(0, Math.max(p1.r, p2.r));
    const c2 = Math.max(0, Math.min(99, Math.max(p1.c, p2.c)));
    if (r2 >= this.ROWS && !this.isBigSheet()) this.ROWS = Math.min(5000, r2 + 5);
    if (c2 >= this.COLS) this.COLS = Math.min(100, c2 + 2);
    this.pageStartRow = Math.floor(r1 / this.PAGE_ROWS) * this.PAGE_ROWS;
    this.state.activeCell = { r: r1, c: c1 };
    this.state.selection = { r1, c1, r2, c2 };
    this.recalcAndRender();
    const td = this.tableEl?.querySelector(`td[data-r="${r1}"][data-c="${c1}"]`);
    td?.scrollIntoView({ block: "nearest", inline: "nearest" });
  },

  /* ---------- Formula Autocomplete & fx Catalog ---------- */
  updateFormulaAutocomplete() {
    if (!this.formulaInput || !this.fnAcEl) return;
    const val = this.formulaInput.value;
    const pos = this.formulaInput.selectionStart ?? val.length;
    if (!val.startsWith("=")) {
      this.hideFormulaAutocomplete();
      return;
    }
    const prefix = val.slice(0, pos);
    const m = prefix.match(/(?:^|[=+\-*/^(,&\s])([A-Za-z][A-Za-z0-9._]*)$/);
    if (!m || m[1].length < 1) {
      this.hideFormulaAutocomplete();
      return;
    }
    const query = m[1].toUpperCase();
    const items = EXCEL_FUNCTION_CATALOG.filter(f =>
      f.name.startsWith(query) || f.name.includes(query)
    ).sort((a, b) => {
      const aStarts = a.name.startsWith(query) ? 0 : 1;
      const bStarts = b.name.startsWith(query) ? 0 : 1;
      return aStarts - bStarts || a.name.localeCompare(b.name);
    }).slice(0, 12);

    if (items.length === 0) {
      this.hideFormulaAutocomplete();
      return;
    }
    this._fnAcState = {
      items,
      activeIdx: 0,
      tokenStart: pos - m[1].length,
      tokenEnd: pos
    };
    this.renderFormulaAutocompleteList();
    this.fnAcEl.classList.add("open");
  },

  renderFormulaAutocompleteList() {
    if (!this.fnAcEl) return;
    const { items, activeIdx } = this._fnAcState;
    this.fnAcEl.innerHTML = items.map((item, idx) => `
      <div class="excel-fn-ac-item ${idx === activeIdx ? "active" : ""}" data-fn-ac-idx="${idx}">
        <span class="excel-fn-ac-name">${escapeXml(item.name)}</span>
        <span class="excel-fn-ac-cat">${escapeXml(item.cat)}</span>
        <span class="excel-fn-ac-desc">${escapeXml(item.desc)}</span>
      </div>
    `).join("");
    this.fnAcEl.querySelectorAll("[data-fn-ac-idx]").forEach(el => {
      el.addEventListener("mousedown", (e) => {
        e.preventDefault();
        this.acceptFormulaAutocomplete(Number(el.getAttribute("data-fn-ac-idx")));
      });
    });
  },

  acceptFormulaAutocomplete(idx) {
    const item = this._fnAcState.items[idx];
    if (!item || !this.formulaInput) return;
    const val = this.formulaInput.value;
    const before = val.slice(0, this._fnAcState.tokenStart);
    const after = val.slice(this._fnAcState.tokenEnd);
    const insert = `${item.name}(`;
    this.formulaInput.value = before + insert + after;
    const nextPos = before.length + insert.length;
    this.formulaInput.focus();
    try { this.formulaInput.setSelectionRange(nextPos, nextPos); } catch {}
    this.hideFormulaAutocomplete();
  },

  hideFormulaAutocomplete() {
    if (this.fnAcEl) {
      this.fnAcEl.classList.remove("open");
      this.fnAcEl.innerHTML = "";
    }
    this._fnAcState.items = [];
  },

  openFunctionCatalogModal() {
    const cats = ["全部", ...new Set(EXCEL_FUNCTION_CATALOG.map(f => f.cat))];
    openModal({
      title: `插入 Excel 函数（内置 ${EXCEL_FUNCTION_CATALOG.length} 个常用函数）`,
      bodyHtml: `
        <div class="dialog-field">
          <div style="display:flex;gap:8px;">
            <input type="text" class="dialog-input" id="fn-cat-search" placeholder="搜索函数名或用途（如 XLOOKUP、SUMIFS、日期、IRR）..." style="flex:1;" />
            <select class="dialog-input" id="fn-cat-filter" style="width:110px;">
              ${cats.map(c => `<option value="${escapeXml(c)}">${escapeXml(c)}</option>`).join("")}
            </select>
          </div>
        </div>
        <div id="fn-cat-list" style="max-height:290px;overflow-y:auto;border:1px solid var(--border-subtle);border-radius:8px;padding:4px;"></div>
        <div id="fn-cat-preview" style="margin-top:8px;padding:8px 10px;border-radius:8px;background:var(--bg-subtle);font-size:12px;color:var(--ink-secondary);min-height:42px;">
          点击任意函数即可插入到当前单元格公式栏
        </div>
      `,
      confirmText: "插入选中函数",
      onMount: (body) => {
        const searchInp = body.querySelector("#fn-cat-search");
        const catSel = body.querySelector("#fn-cat-filter");
        const listEl = body.querySelector("#fn-cat-list");
        const prevEl = body.querySelector("#fn-cat-preview");
        let selectedFn = EXCEL_FUNCTION_CATALOG[0];
        body._getSelectedFn = () => selectedFn;

        const render = () => {
          const q = (searchInp.value || "").trim().toLowerCase();
          const cat = catSel.value;
          const filtered = EXCEL_FUNCTION_CATALOG.filter(f => {
            if (cat !== "全部" && f.cat !== cat) return false;
            if (!q) return true;
            return f.name.toLowerCase().includes(q) || f.desc.toLowerCase().includes(q) || f.syntax.toLowerCase().includes(q);
          });
          if (!filtered.includes(selectedFn)) selectedFn = filtered[0] || null;
          listEl.innerHTML = filtered.map(f => `
            <div class="fn-catalog-row ${f === selectedFn ? "active" : ""}" data-fn-name="${escapeXml(f.name)}" style="display:flex;align-items:center;justify-content:space-between;gap:10px;padding:6px 8px;border-radius:6px;cursor:pointer;font-size:12.5px;">
              <div><strong style="font-family:var(--font-mono);color:var(--mod-excel);">${escapeXml(f.name)}</strong> <span style="font-size:11px;color:var(--ink-tertiary);margin-left:4px;">${escapeXml(f.cat)}</span></div>
              <span style="font-size:11.5px;color:var(--ink-secondary);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeXml(f.desc)}</span>
            </div>
          `).join("") || `<div style="padding:18px;text-align:center;color:var(--ink-tertiary);font-size:12px;">未找到匹配函数</div>`;
          if (selectedFn) {
            prevEl.innerHTML = `<div style="font-family:var(--font-mono);font-weight:700;color:var(--ink-primary);margin-bottom:2px;">=${escapeXml(selectedFn.syntax)}</div><div>${escapeXml(selectedFn.desc)}</div>`;
          }
          listEl.querySelectorAll(".fn-catalog-row").forEach(row => {
            row.onclick = () => {
              selectedFn = EXCEL_FUNCTION_CATALOG.find(x => x.name === row.getAttribute("data-fn-name")) || selectedFn;
              render();
            };
            row.ondblclick = () => {
              selectedFn = EXCEL_FUNCTION_CATALOG.find(x => x.name === row.getAttribute("data-fn-name")) || selectedFn;
              document.getElementById("modal-confirm")?.click();
            };
          });
        };
        searchInp.oninput = render;
        catSel.onchange = render;
        render();
        setTimeout(() => searchInp.focus(), 20);
      },
      onConfirm: (body) => {
        const fn = body._getSelectedFn?.();
        if (!fn || !this.formulaInput) return false;
        this.formulaInput.value = `=${fn.name}(`;
        this.formulaInput.focus();
        const len = this.formulaInput.value.length;
        try { this.formulaInput.setSelectionRange(len, len); } catch {}
        showToast(`已插入公式模板 =${fn.name}(…`);
      }
    });
  },

  /* ---------- Smart Fill Handle, Series Inference, Ctrl+D / Ctrl+R ---------- */
  highlightFillPreviewInDom() {
    if (!this.tableEl || !this._fillDrag) return;
    const { r1, c1, r2, c2 } = this._fillDrag.target;
    this.tableEl.querySelectorAll("td[data-r]").forEach(td => {
      const r = Number(td.getAttribute("data-r"));
      const c = Number(td.getAttribute("data-c"));
      td.classList.toggle("fill-preview", r >= r1 && r <= r2 && c >= c1 && c <= c2);
    });
  },

  computeNextSeriesValue(srcRaws, stepOffset) {
    if (!srcRaws || srcRaws.length === 0) return "";
    const n = srcRaws.length;
    const last = String(srcRaws[n - 1] ?? "");
    // 1. Arithmetic numeric series
    const nums = srcRaws.map(v => (/^[+-]?\d+(\.\d+)?$/.test(String(v).trim()) ? Number(String(v).trim()) : NaN));
    if (nums.every(x => Number.isFinite(x))) {
      const step = n >= 2 ? (nums[n - 1] - nums[0]) / (n - 1) : 1;
      const val = nums[n - 1] + step * stepOffset;
      return String(Math.round(val * 1e8) / 1e8);
    }
    // 2. ISO date series (YYYY-MM-DD)
    if (srcRaws.every(v => /^\d{4}-\d{2}-\d{2}$/.test(String(v).trim()))) {
      const toMs = (s) => Date.parse(s + "T00:00:00Z");
      const dayMs = 86400000;
      const stepDays = n >= 2 ? Math.round((toMs(srcRaws[n - 1]) - toMs(srcRaws[0])) / ((n - 1) * dayMs)) : 1;
      const d = new Date(toMs(srcRaws[n - 1]) + stepDays * stepOffset * dayMs);
      return d.toISOString().slice(0, 10);
    }
    // 3. Chinese/English cyclic calendars (星期/周/月份/季度)
    const cycles = [
      ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"],
      ["周一", "周二", "周三", "周四", "周五", "周六", "周日"],
      ["一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月", "十月", "十一月", "十二月"],
      ["1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月"],
      ["Q1", "Q2", "Q3", "Q4"],
      ["第一季度", "第二季度", "第三季度", "第四季度"],
      ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
      ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    ];
    for (const cyc of cycles) {
      const idx = cyc.indexOf(last.trim());
      if (idx >= 0) {
        const len = cyc.length;
        return cyc[((idx + stepOffset) % len + len) % len];
      }
    }
    // 4. Text with trailing digits (e.g. "产品1", "SKU-001", "第1周")
    const numTailM = srcRaws.map(v => String(v).match(/^(.*?)(\d+)([^\d]*)$/));
    if (numTailM.every(m => m && m[1] === numTailM[0][1] && m[3] === numTailM[0][3])) {
      const prefix = numTailM[0][1];
      const suffix = numTailM[0][3];
      const padLen = numTailM[0][2].length;
      const tailNums = numTailM.map(m => Number(m[2]));
      const step = n >= 2 ? (tailNums[n - 1] - tailNums[0]) / (n - 1) : 1;
      const nextNum = Math.round(tailNums[n - 1] + step * stepOffset);
      const formatted = padLen > 1 && numTailM[0][2].startsWith("0")
        ? String(Math.max(0, nextNum)).padStart(padLen, "0")
        : String(nextNum);
      return `${prefix}${formatted}${suffix}`;
    }
    // 5. Fallback repeat pattern
    const idx = ((stepOffset - 1) % n + n) % n;
    return String(srcRaws[idx] ?? "");
  },

  applySmartFillDrag(src, target) {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    let count = 0;

    const cloneStyle = (srcCell) => {
      if (!srcCell) return {};
      const c = JSON.parse(JSON.stringify(srcCell));
      delete c.value;
      delete c.cachedValue;
      delete c.richRuns;
      delete c.comment;
      return c;
    };

    if (target.r2 > src.r2 || target.r1 < src.r1) {
      // Vertical fill (down or up)
      const isDown = target.r2 > src.r2;
      for (let c = src.c1; c <= src.c2; c++) {
        const srcRaws = [];
        for (let r = src.r1; r <= src.r2; r++) srcRaws.push(sheet.cells[`${r},${c}`]?.raw ?? "");
        const srcHeight = src.r2 - src.r1 + 1;
        if (isDown) {
          for (let r = src.r2 + 1; r <= target.r2; r++) {
            const stepOffset = r - src.r2;
            const modIdx = (stepOffset - 1) % srcHeight;
            const tplR = src.r1 + modIdx;
            const tplCell = sheet.cells[`${tplR},${c}`];
            const baseStyle = cloneStyle(tplCell);
            let nextRaw;
            if (typeof tplCell?.raw === "string" && tplCell.raw.startsWith("=")) {
              nextRaw = shiftFormulaRefs(tplCell.raw, r - tplR, 0);
            } else {
              nextRaw = this.computeNextSeriesValue(srcRaws, stepOffset);
            }
            sheet.cells[`${r},${c}`] = { ...baseStyle, raw: nextRaw };
            count++;
          }
        } else {
          for (let r = src.r1 - 1; r >= target.r1; r--) {
            const stepOffset = r - src.r1; // negative
            const tplCell = sheet.cells[`${src.r1},${c}`];
            const baseStyle = cloneStyle(tplCell);
            let nextRaw;
            if (typeof tplCell?.raw === "string" && tplCell.raw.startsWith("=")) {
              nextRaw = shiftFormulaRefs(tplCell.raw, r - src.r1, 0);
            } else {
              nextRaw = this.computeNextSeriesValue(srcRaws.slice().reverse(), -stepOffset);
            }
            sheet.cells[`${r},${c}`] = { ...baseStyle, raw: nextRaw };
            count++;
          }
        }
      }
    } else if (target.c2 > src.c2 || target.c1 < src.c1) {
      // Horizontal fill (right or left)
      const isRight = target.c2 > src.c2;
      for (let r = src.r1; r <= src.r2; r++) {
        const srcRaws = [];
        for (let c = src.c1; c <= src.c2; c++) srcRaws.push(sheet.cells[`${r},${c}`]?.raw ?? "");
        const srcWidth = src.c2 - src.c1 + 1;
        if (isRight) {
          for (let c = src.c2 + 1; c <= target.c2; c++) {
            const stepOffset = c - src.c2;
            const modIdx = (stepOffset - 1) % srcWidth;
            const tplC = src.c1 + modIdx;
            const tplCell = sheet.cells[`${r},${tplC}`];
            const baseStyle = cloneStyle(tplCell);
            let nextRaw;
            if (typeof tplCell?.raw === "string" && tplCell.raw.startsWith("=")) {
              nextRaw = shiftFormulaRefs(tplCell.raw, 0, c - tplC);
            } else {
              nextRaw = this.computeNextSeriesValue(srcRaws, stepOffset);
            }
            sheet.cells[`${r},${c}`] = { ...baseStyle, raw: nextRaw };
            count++;
          }
        } else {
          for (let c = src.c1 - 1; c >= target.c1; c--) {
            const stepOffset = c - src.c1;
            const tplCell = sheet.cells[`${r},${src.c1}`];
            const baseStyle = cloneStyle(tplCell);
            let nextRaw;
            if (typeof tplCell?.raw === "string" && tplCell.raw.startsWith("=")) {
              nextRaw = shiftFormulaRefs(tplCell.raw, 0, c - src.c1);
            } else {
              nextRaw = this.computeNextSeriesValue(srcRaws.slice().reverse(), -stepOffset);
            }
            sheet.cells[`${r},${c}`] = { ...baseStyle, raw: nextRaw };
            count++;
          }
        }
      }
    }

    this.state.selection = { ...target };
    this.recalcAndRender();
    showToast(`智能填充完成：已自动填充 ${count} 个单元格`);
    this.notifyChanged();
  },

  doubleClickFillHandleDown() {
    if (this.isBigSheet()) return;
    const sheet = this.currentSheet();
    const src = this.normalizedSelection();
    // Look at adjacent left column (or right column) to determine bottom contiguous row
    const neighborCol = src.c1 > 0 ? src.c1 - 1 : src.c2 + 1;
    let lastRow = src.r2;
    for (let r = src.r2 + 1; r < this.ROWS; r++) {
      const cell = sheet.cells[`${r},${neighborCol}`];
      if (cell && String(cell.raw ?? "").trim() !== "") lastRow = r;
      else break;
    }
    if (lastRow <= src.r2) {
      showToast("相邻列下方没有连续数据行可自动填充", "i");
      return;
    }
    this.applySmartFillDrag(src, { r1: src.r1, c1: src.c1, r2: lastRow, c2: src.c2 });
  },

  fillDownSelection() {
    if (this.isBigSheet()) return;
    const sel = this.normalizedSelection();
    if (sel.r2 <= sel.r1) {
      if (sel.r1 === 0) return;
      this.applySmartFillDrag({ r1: sel.r1 - 1, c1: sel.c1, r2: sel.r1 - 1, c2: sel.c2 }, { r1: sel.r1 - 1, c1: sel.c1, r2: sel.r1, c2: sel.c2 });
      return;
    }
    this.applySmartFillDrag({ r1: sel.r1, c1: sel.c1, r2: sel.r1, c2: sel.c2 }, sel);
  },

  fillRightSelection() {
    if (this.isBigSheet()) return;
    const sel = this.normalizedSelection();
    if (sel.c2 <= sel.c1) {
      if (sel.c1 === 0) return;
      this.applySmartFillDrag({ r1: sel.r1, c1: sel.c1 - 1, r2: sel.r2, c2: sel.c1 - 1 }, { r1: sel.r1, c1: sel.c1 - 1, r2: sel.r2, c2: sel.c1 });
      return;
    }
    this.applySmartFillDrag({ r1: sel.r1, c1: sel.c1, r2: sel.r2, c2: sel.c1 }, sel);
  },

  autoFitSingleColumn(c) {
    const sheet = this.currentSheet();
    let maxVisualChars = 6;
    const sampleLimit = Math.min(this.ROWS, 500);
    for (let r = 0; r < sampleLimit; r++) {
      const disp = this.isBigSheet(sheet)
        ? String(this.getCellRawForSheet(sheet, r, c))
        : this.formatDisplayValue(sheet.cells[`${r},${c}`]);
      if (!disp) continue;
      const cjk = (disp.match(/[\u4e00-\u9fa5]/g) || []).length;
      const visualLen = disp.length + cjk * 0.85;
      if (visualLen > maxVisualChars) maxVisualChars = visualLen;
    }
    const w = Math.min(340, Math.max(72, Math.round(maxVisualChars * 8.4 + 24)));
    this.state.colWidths[c] = w;
    if (sheet) { sheet.colWidths = sheet.colWidths || {}; sheet.colWidths[c] = w; }
    this.renderGrid();
    this.notifyChanged();
    showToast(`已自适应 ${colIndexToLetter(c)} 列宽度 (${w}px)`);
  },

  /* ---------- Format Painter ---------- */
  toggleFormatPainter(locked = false) {
    if (this.isBigSheet()) return;
    const btn = document.getElementById("excel-btn-painter");
    if (this._formatPainterStyle && !locked) {
      this.cancelFormatPainter();
      return;
    }
    const sheet = this.currentSheet();
    const { r, c } = this.state.activeCell;
    const src = sheet.cells[`${r},${c}`] || {};
    this._formatPainterStyle = {
      bold: !!src.bold,
      italic: !!src.italic,
      underline: !!src.underline,
      underlineStyle: src.underlineStyle || "",
      strike: !!src.strike,
      fontFamily: src.fontFamily || "",
      fontSize: src.fontSize || 0,
      color: src.color || "",
      bg: src.bg || "",
      align: src.align || "",
      vAlign: src.vAlign || "",
      wrap: !!src.wrap,
      indent: src.indent || 0,
      border: !!src.border,
      borders: src.borders ? JSON.parse(JSON.stringify(src.borders)) : null,
      fmt: src.fmt || "",
      numFmtCode: src.numFmtCode || "",
      decimals: Number.isInteger(src.decimals) ? src.decimals : undefined
    };
    this._formatPainterLocked = !!locked;
    btn?.classList.add("active");
    this.tableEl?.classList.add("excel-painter-cursor");
    showToast(locked ? "格式刷已锁定（连续刷取，按 Esc 退出）" : "格式刷已就绪：点击或框选目标单元格即可应用样式");
  },

  applyFormatPainterToSelection() {
    if (!this._formatPainterStyle || this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const st = this._formatPainterStyle;
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const cur = sheet.cells[k] || { raw: "" };
        const merged = { ...cur, ...JSON.parse(JSON.stringify(st)) };
        if (st.decimals === undefined) delete merged.decimals;
        if (!st.borders) delete merged.borders;
        delete merged.richRuns;
        sheet.cells[k] = merged;
      }
    }
    if (!this._formatPainterLocked) this.cancelFormatPainter();
    this.recalcAndRender();
    this.notifyChanged();
    showToast("已应用格式刷样式");
  },

  cancelFormatPainter() {
    this._formatPainterStyle = null;
    this._formatPainterLocked = false;
    document.getElementById("excel-btn-painter")?.classList.remove("active");
    this.tableEl?.classList.remove("excel-painter-cursor");
  },

  /* ---------- Display, Indent, Borders, Number Formats & Clear ---------- */
  toggleShowFormulas() {
    this.state.showFormulas = !this.state.showFormulas;
    document.getElementById("excel-btn-show-formulas")?.classList.toggle("active", this.state.showFormulas);
    this.renderGrid();
    showToast(this.state.showFormulas ? "已开启「显示公式」模式 (Ctrl+`)" : "已恢复显示公式计算结果");
  },

  adjustSelectionIndent(delta) {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const cur = sheet.cells[k] || { raw: "" };
        const nextIndent = Math.max(0, Math.min(8, (cur.indent || 0) + delta));
        sheet.cells[k] = { ...cur, indent: nextIndent };
      }
    }
    this.renderGrid();
    this.notifyChanged();
  },

  applyBorderPreset(preset) {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const thin = "1px solid #334155";
    const thick = "2px solid #0f172a";
    const dblBottom = "3px double #0f172a";
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const cur = { ...(sheet.cells[k] || { raw: "" }) };
        const b = { ...(cur.borders || {}) };
        if (preset === "all") {
          cur.borders = { top: thin, right: thin, bottom: thin, left: thin };
          cur.border = true;
        } else if (preset === "outer" || preset === "thick-outer") {
          const line = preset === "thick-outer" ? thick : thin;
          if (r === r1) b.top = line;
          if (r === r2) b.bottom = line;
          if (c === c1) b.left = line;
          if (c === c2) b.right = line;
          cur.borders = b;
        } else if (preset === "bottom") {
          if (r === r2) b.bottom = thin;
          cur.borders = b;
        } else if (preset === "top-double-bottom") {
          if (r === r1) b.top = thin;
          if (r === r2) b.bottom = dblBottom;
          cur.borders = b;
        } else if (preset === "none") {
          delete cur.borders;
          cur.border = false;
        }
        sheet.cells[k] = cur;
      }
    }
    this.renderGrid();
    this.notifyChanged();
    showToast(preset === "none" ? "已清除选区边框" : "已应用单元格边框样式");
  },

  applySelectionNumFmt(fmtVal) {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const cur = { ...(sheet.cells[k] || { raw: "" }), fmt: fmtVal };
        delete cur.decimals;
        if (fmtVal === "general") delete cur.numFmtCode;
        sheet.cells[k] = cur;
      }
    }
    this.recalcAndRender();
    this.notifyChanged();
  },

  openCustomNumFmtModal() {
    const sheet = this.currentSheet();
    const { r, c } = this.state.activeCell;
    const curCode = sheet?.cells?.[`${r},${c}`]?.numFmtCode || "#,##0.00";
    openModal({
      title: "自定义数字格式代码",
      bodyHtml: `
        <div class="dialog-field">
          <label for="custom-numfmt-inp">Excel 数字格式代码（支持日期、千分位、货币、分数、中文后缀）</label>
          <input type="text" class="dialog-input" id="custom-numfmt-inp" value="${escapeXml(curCode)}" placeholder='如：#,##0.00"元" 或 yyyy"年"mm"月"dd"日"' />
        </div>
        <div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:8px;">
          ${['#,##0.00', '¥#,##0.00', '0.00%', 'yyyy-mm-dd', 'yyyy"年"mm"月"dd"日"', '#,##0"元"', '0.00E+00', '# ?/?'].map(p =>
            `<button type="button" class="btn btn-sm custom-fmt-chip" data-fmt-chip="${escapeXml(p)}">${escapeXml(p)}</button>`
          ).join("")}
        </div>
      `,
      onMount: (body) => {
        const inp = body.querySelector("#custom-numfmt-inp");
        body.querySelectorAll(".custom-fmt-chip").forEach(btn => {
          btn.onclick = () => { inp.value = btn.getAttribute("data-fmt-chip"); inp.focus(); };
        });
        setTimeout(() => { inp?.focus(); inp?.select(); }, 20);
      },
      onConfirm: (body) => {
        const code = (body.querySelector("#custom-numfmt-inp")?.value || "").trim();
        if (!code) return false;
        this.pushUndoSnapshot();
        const { r1, c1, r2, c2 } = this.normalizedSelection();
        for (let rr = r1; rr <= r2; rr++) {
          for (let cc = c1; cc <= c2; cc++) {
            const k = `${rr},${cc}`;
            const cur = { ...(sheet.cells[k] || { raw: "" }), numFmtCode: code };
            delete cur.fmt;
            delete cur.decimals;
            sheet.cells[k] = cur;
          }
        }
        this.recalcAndRender();
        this.notifyChanged();
        showToast(`已应用自定义数字格式：${code}`);
      }
    });
  },

  clearSelectionFormats() {
    if (this.isBigSheet()) return;
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const k = `${r},${c}`;
        const cur = sheet.cells[k];
        if (cur) sheet.cells[k] = { raw: cur.raw ?? "" };
      }
    }
    this.recalcAndRender();
    this.notifyChanged();
    showToast("已清除选区全部样式与格式（保留数值）");
  },

  clearSelectionAll() {
    if (this.isBigSheet()) { this.clearSelectionValues(); return; }
    this.pushUndoSnapshot();
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) delete sheet.cells[`${r},${c}`];
    }
    this.recalcAndRender();
    this.notifyChanged();
    showToast("已清除选区全部内容与格式");
  },

  /* ---------- Excel Keyboard Selection & Edge Navigation ---------- */
  extendSelectionBy(dr, dc) {
    const r2 = Math.max(0, Math.min(this.ROWS - 1, this.state.selection.r2 + dr));
    const c2 = Math.max(0, Math.min(this.COLS - 1, this.state.selection.c2 + dc));
    this.state.selection = { ...this.state.selection, r2, c2 };
    this.highlightSelectionInDom();
    this.updateFormulaBarAndStats();
  },

  jumpToDataEdge(dr, dc, extendSel = false) {
    const sheet = this.currentSheet();
    const hasVal = (r, c) => String(this.getCellRawForSheet(sheet, r, c)).trim() !== "";
    let r = extendSel ? this.state.selection.r2 : this.state.activeCell.r;
    let c = extendSel ? this.state.selection.c2 : this.state.activeCell.c;
    const curNonEmpty = hasVal(r, c);
    const nextNonEmpty = (r + dr >= 0 && r + dr < this.ROWS && c + dc >= 0 && c + dc < this.COLS) && hasVal(r + dr, c + dc);
    if (curNonEmpty && nextNonEmpty) {
      while (r + dr >= 0 && r + dr < this.ROWS && c + dc >= 0 && c + dc < this.COLS && hasVal(r + dr, c + dc)) {
        r += dr; c += dc;
      }
    } else {
      do {
        const nr = r + dr, nc = c + dc;
        if (nr < 0 || nr >= this.ROWS || nc < 0 || nc >= this.COLS) break;
        r = nr; c = nc;
      } while (!hasVal(r, c));
    }
    if (extendSel) {
      this.state.selection = { ...this.state.selection, r2: r, c2: c };
      this.highlightSelectionInDom();
      this.updateFormulaBarAndStats();
    } else {
      const targetPageStart = Math.floor(r / this.PAGE_ROWS) * this.PAGE_ROWS;
      if (this.ROWS > this.PAGE_ROWS && targetPageStart !== this.pageStartRow) {
        this.pageStartRow = targetPageStart;
        this.state.activeCell = { r, c };
        this.state.selection = { r1: r, c1: c, r2: r, c2: c };
        if (this.isBigSheet()) this.fetchAndRenderBigPage();
        else { this.renderGrid(); this.updateFormulaBarAndStats(); }
      } else {
        this.selectSingleCell(r, c);
      }
    }
  },

  selectSmartDataRegion() {
    const sheet = this.currentSheet();
    if (this.isBigSheet(sheet)) {
      const maxR = Math.min(this.ROWS - 1, this.pageStartRow + this.PAGE_ROWS - 1);
      this.state.selection = { r1: this.pageStartRow, c1: 0, r2: maxR, c2: this.COLS - 1 };
      this.highlightSelectionInDom();
      this.updateFormulaBarAndStats();
      return;
    }
    let maxR = 0, maxC = 0;
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (!cell || String(cell.raw ?? "").trim() === "") continue;
      const [rr, cc] = k.split(",").map(Number);
      if (rr > maxR) maxR = rr;
      if (cc > maxC) maxC = cc;
    }
    this.state.selection = { r1: 0, c1: 0, r2: Math.max(0, maxR), c2: Math.max(0, maxC) };
    this.highlightSelectionInDom();
    this.updateFormulaBarAndStats();
  },

  /* ---------- Real Column Header AutoFilter ---------- */
  toggleAutoFilter() {
    if (this.isBigSheet()) {
      showToast("超大流式表格请直接使用顶部全局筛选框或 SQL 控制台", "i");
      return;
    }
    const sheet = this.currentSheet();
    this.pushUndoSnapshot();
    if (sheet.autoFilter) {
      sheet.autoFilter = null;
      document.getElementById("excel-btn-autofilter")?.classList.remove("active");
      this.renderGrid();
      this.notifyChanged();
      showToast("已关闭列头自动筛选并恢复全部行");
      return;
    }
    let maxR = 1, maxC = 0;
    for (const [k, cell] of Object.entries(sheet.cells)) {
      if (!cell || String(cell.raw ?? "").trim() === "") continue;
      const [rr, cc] = k.split(",").map(Number);
      if (rr > maxR) maxR = rr;
      if (cc > maxC) maxC = cc;
    }
    const sel = this.normalizedSelection();
    const headerRow = (sel.r2 > sel.r1) ? sel.r1 : 0;
    const c1 = (sel.c2 > sel.c1) ? sel.c1 : 0;
    const c2 = (sel.c2 > sel.c1) ? sel.c2 : Math.max(0, maxC);
    const r2 = (sel.r2 > sel.r1) ? sel.r2 : Math.max(headerRow + 1, maxR);
    sheet.autoFilter = {
      r1: headerRow,
      c1,
      r2,
      c2,
      ref: `${colIndexToLetter(c1)}${headerRow + 1}:${colIndexToLetter(c2)}${r2 + 1}`,
      colFilters: {}
    };
    document.getElementById("excel-btn-autofilter")?.classList.add("active");
    this.renderGrid();
    this.notifyChanged();
    showToast(`已开启列头筛选 (${sheet.autoFilter.ref})：点击表头 ▾ 即可多选筛选或排序`);
  },

  rowPassesColumnFilters(sheet, r) {
    const af = sheet?.autoFilter;
    if (!af || !af.colFilters) return true;
    if (r <= af.r1) return true;
    const filterCols = Object.keys(af.colFilters);
    if (filterCols.length === 0) return true;
    // Empty rows past data table stay visible
    let hasAny = false;
    for (let c = af.c1; c <= af.c2; c++) {
      if (String(sheet.cells[`${r},${c}`]?.raw ?? "").trim() !== "") { hasAny = true; break; }
    }
    if (!hasAny) return false;
    for (const colKey of filterCols) {
      const allowed = af.colFilters[colKey];
      if (!Array.isArray(allowed)) continue;
      const disp = this.formatDisplayValue(sheet.cells[`${r},${Number(colKey)}`]).trim() || "(空白)";
      if (!allowed.includes(disp)) return false;
    }
    return true;
  },

  openColumnFilterPopover(col, anchorEl) {
    const sheet = this.currentSheet();
    const pop = this.filterPopoverEl;
    if (!sheet?.autoFilter || !pop) return;
    const af = sheet.autoFilter;
    const valuesSet = new Set();
    const endR = Math.max(af.r2, this.ROWS - 1);
    for (let r = af.r1 + 1; r <= endR; r++) {
      let rowHas = false;
      for (let cc = af.c1; cc <= af.c2; cc++) {
        if (String(sheet.cells[`${r},${cc}`]?.raw ?? "").trim() !== "") { rowHas = true; break; }
      }
      if (!rowHas) continue;
      const disp = this.formatDisplayValue(sheet.cells[`${r},${col}`]).trim() || "(空白)";
      valuesSet.add(disp);
    }
    const uniqueVals = [...valuesSet].sort((a, b) => a.localeCompare(b, "zh-CN", { numeric: true }));
    const activeAllowed = Array.isArray(af.colFilters?.[col]) ? new Set(af.colFilters[col]) : new Set(uniqueVals);

    const rect = anchorEl.getBoundingClientRect();
    const left = Math.min(window.innerWidth - 260, Math.max(12, rect.left - 180));
    const top = Math.min(window.innerHeight - 340, rect.bottom + 4);
    pop.style.left = `${left}px`;
    pop.style.top = `${top}px`;
    pop.style.display = "block";
    pop.innerHTML = `
      <div class="af-pop-head">
        <span>筛选列 ${colIndexToLetter(col)}</span>
        <div style="display:flex;gap:4px;">
          <button type="button" class="btn btn-sm" id="af-sort-asc">↑ 升序</button>
          <button type="button" class="btn btn-sm" id="af-sort-desc">↓ 降序</button>
        </div>
      </div>
      <input type="text" class="dialog-input" id="af-search-inp" placeholder="搜索筛选值..." style="height:28px;font-size:12px;margin:6px 0;" />
      <label class="af-check-row" style="font-weight:600;border-bottom:1px solid var(--border-subtle);padding-bottom:4px;margin-bottom:4px;">
        <input type="checkbox" id="af-select-all" ${activeAllowed.size === uniqueVals.length ? "checked" : ""} /> 全选 (${uniqueVals.length})
      </label>
      <div class="af-val-list" id="af-val-list"></div>
      <div class="af-pop-foot">
        <button type="button" class="btn btn-sm" id="af-clear-btn">清除此列筛选</button>
        <button type="button" class="btn btn-sm btn-primary" id="af-apply-btn">确定</button>
      </div>
    `;

    const listEl = pop.querySelector("#af-val-list");
    const searchInp = pop.querySelector("#af-search-inp");
    const selAllChk = pop.querySelector("#af-select-all");
    const checked = new Set(activeAllowed);

    const renderList = () => {
      const q = (searchInp.value || "").trim().toLowerCase();
      const shown = q ? uniqueVals.filter(v => v.toLowerCase().includes(q)) : uniqueVals;
      listEl.innerHTML = shown.map(v => `
        <label class="af-check-row">
          <input type="checkbox" class="af-item-chk" value="${escapeXml(v)}" ${checked.has(v) ? "checked" : ""} />
          <span>${escapeXml(v)}</span>
        </label>
      `).join("");
      listEl.querySelectorAll(".af-item-chk").forEach(chk => {
        chk.onchange = () => {
          if (chk.checked) checked.add(chk.value);
          else checked.delete(chk.value);
          selAllChk.checked = checked.size === uniqueVals.length;
        };
      });
    };
    renderList();

    searchInp.oninput = renderList;
    selAllChk.onchange = () => {
      checked.clear();
      if (selAllChk.checked) uniqueVals.forEach(v => checked.add(v));
      renderList();
    };
    pop.querySelector("#af-sort-asc").onclick = () => {
      this.state.activeCell.c = col;
      this.sortByActiveColumn(true);
      pop.style.display = "none";
    };
    pop.querySelector("#af-sort-desc").onclick = () => {
      this.state.activeCell.c = col;
      this.sortByActiveColumn(false);
      pop.style.display = "none";
    };
    pop.querySelector("#af-clear-btn").onclick = () => {
      if (af.colFilters) delete af.colFilters[col];
      pop.style.display = "none";
      this.pageStartRow = 0;
      this.renderGrid();
      this.notifyChanged();
      showToast(`已清除 ${colIndexToLetter(col)} 列筛选`);
    };
    pop.querySelector("#af-apply-btn").onclick = () => {
      af.colFilters = af.colFilters || {};
      if (checked.size === uniqueVals.length) delete af.colFilters[col];
      else af.colFilters[col] = [...checked];
      pop.style.display = "none";
      this.pageStartRow = 0;
      this.renderGrid();
      this.notifyChanged();
      showToast(`已按 ${colIndexToLetter(col)} 列筛选（选中 ${checked.size} 项）`);
    };
  },

  /* ---------- Conditional Formatting Rules ---------- */
  openConditionalFormatModal() {
    if (this.isBigSheet()) return;
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const rangeRef = `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
    const existing = Array.isArray(sheet.condRules) ? sheet.condRules : [];
    openModal({
      title: "条件格式规则",
      bodyHtml: `
        <div class="dialog-field">
          <label>应用区域</label>
          <input type="text" class="dialog-input" id="cf-range" value="${rangeRef}" />
        </div>
        <div class="dialog-row">
          <div class="dialog-field">
            <label>触发条件</label>
            <select class="dialog-input" id="cf-type">
              <option value="gt">大于 (&gt;)</option>
              <option value="lt">小于 (&lt;)</option>
              <option value="between">介于 (闭区间)</option>
              <option value="eq">等于 (=)</option>
              <option value="contains">文本包含</option>
              <option value="aboveAvg">高于平均值</option>
              <option value="duplicate">重复值高亮</option>
            </select>
          </div>
          <div class="dialog-field">
            <label>高亮风格</label>
            <select class="dialog-input" id="cf-preset">
              <option value="red">浅红填充 · 深红文字</option>
              <option value="green">浅绿填充 · 深绿文字</option>
              <option value="yellow">浅黄填充 · 深黄文字</option>
              <option value="blue">浅蓝填充 · 深蓝文字</option>
            </select>
          </div>
        </div>
        <div class="dialog-row" id="cf-val-row">
          <div class="dialog-field"><label>阈值 1</label><input type="text" class="dialog-input" id="cf-v1" placeholder="例如：100 或 已延期" /></div>
          <div class="dialog-field" id="cf-v2-wrap" style="display:none;"><label>阈值 2</label><input type="text" class="dialog-input" id="cf-v2" placeholder="上限值" /></div>
        </div>
        ${existing.length > 0 ? `<div style="margin-top:8px;padding-top:8px;border-top:1px solid var(--border-subtle);display:flex;align-items:center;justify-content:space-between;font-size:12px;color:var(--ink-secondary);">
          <span>当前工作表已有 <strong>${existing.length}</strong> 条条件格式规则</span>
          <button type="button" class="btn btn-sm" id="cf-clear-all">清空全部规则</button>
        </div>` : ""}
      `,
      onMount: (body) => {
        const typeSel = body.querySelector("#cf-type");
        const vRow = body.querySelector("#cf-val-row");
        const v2Wrap = body.querySelector("#cf-v2-wrap");
        const sync = () => {
          const t = typeSel.value;
          vRow.style.display = (t === "aboveAvg" || t === "duplicate") ? "none" : "flex";
          v2Wrap.style.display = t === "between" ? "block" : "none";
        };
        typeSel.onchange = sync;
        sync();
        body.querySelector("#cf-clear-all")?.addEventListener("click", () => {
          this.pushUndoSnapshot();
          sheet.condRules = [];
          this.renderGrid();
          this.notifyChanged();
          document.getElementById("modal-cancel")?.click();
          showToast("已清空全部条件格式规则");
        });
      },
      onConfirm: (body) => {
        const range = (body.querySelector("#cf-range")?.value || rangeRef).trim().toUpperCase();
        const type = body.querySelector("#cf-type").value;
        const v1 = (body.querySelector("#cf-v1")?.value || "").trim();
        const v2 = (body.querySelector("#cf-v2")?.value || "").trim();
        const preset = body.querySelector("#cf-preset").value;
        const styles = {
          red: { bg: "#fee2e2", color: "#991b1b", bold: true },
          green: { bg: "#dcfce7", color: "#166534", bold: true },
          yellow: { bg: "#fef9c3", color: "#854d0e", bold: true },
          blue: { bg: "#dbeafe", color: "#1e40af", bold: true }
        };
        this.pushUndoSnapshot();
        sheet.condRules = Array.isArray(sheet.condRules) ? sheet.condRules : [];
        sheet.condRules.push({ range, type, v1, v2, ...(styles[preset] || styles.red) });
        this.renderGrid();
        this.notifyChanged();
        showToast(`已对 ${range} 应用条件格式高亮规则`);
      }
    });
  },

  evaluateCellCondFormat(sheet, r, c, cell) {
    if (!cell || !Array.isArray(sheet?.condRules) || sheet.condRules.length === 0) return null;
    for (const rule of sheet.condRules) {
      if (!rule || !rule.range) continue;
      const parts = rule.range.split(":");
      const a = parseCellRef(parts[0]);
      const b = parseCellRef(parts[1] || parts[0]);
      if (!a || !b) continue;
      const r1 = Math.min(a.r, b.r), r2 = Math.max(a.r, b.r);
      const c1 = Math.min(a.c, b.c), c2 = Math.max(a.c, b.c);
      if (r < r1 || r > r2 || c < c1 || c > c2) continue;

      const val = cell.value;
      const num = typeof val === "number" ? val : Number(val);
      const str = String(val ?? "");
      if (str === "") continue;
      let hit = false;
      if (rule.type === "gt" && Number.isFinite(num)) hit = num > Number(rule.v1);
      else if (rule.type === "lt" && Number.isFinite(num)) hit = num < Number(rule.v1);
      else if (rule.type === "between" && Number.isFinite(num)) hit = num >= Number(rule.v1) && num <= Number(rule.v2);
      else if (rule.type === "eq") hit = str.toLowerCase() === String(rule.v1).toLowerCase() || (Number.isFinite(num) && num === Number(rule.v1));
      else if (rule.type === "contains") hit = str.toLowerCase().includes(String(rule.v1).toLowerCase());
      else if (rule.type === "aboveAvg" && Number.isFinite(num)) {
        let sum = 0, cnt = 0;
        for (let rr = r1; rr <= r2; rr++) {
          for (let cc = c1; cc <= c2; cc++) {
            const v = sheet.cells[`${rr},${cc}`]?.value;
            if (typeof v === "number" && Number.isFinite(v)) { sum += v; cnt++; }
          }
        }
        hit = cnt > 0 && num > sum / cnt;
      } else if (rule.type === "duplicate") {
        let dupCnt = 0;
        for (let rr = r1; rr <= r2; rr++) {
          for (let cc = c1; cc <= c2; cc++) {
            if (String(sheet.cells[`${rr},${cc}`]?.value ?? "") === str) dupCnt++;
          }
        }
        hit = dupCnt > 1;
      }
      if (hit) return { bg: rule.bg, color: rule.color, bold: rule.bold };
    }
    return null;
  },

  /* ---------- Data Validation Dropdowns & Constraints ---------- */
  openDataValidationModal() {
    if (this.isBigSheet()) return;
    const sheet = this.currentSheet();
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const sqref = (r1 === r2 && c1 === c2)
      ? `${colIndexToLetter(c1)}${r1 + 1}`
      : `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
    const existing = this.getCellValidation(sheet, r1, c1);
    const initOpts = existing?.options?.length ? existing.options.join(", ") : "已完成, 进行中, 待开始, 已延期";
    openModal({
      title: `数据验证 / 下拉列表 (${sqref})`,
      bodyHtml: `
        <div class="dialog-field">
          <label>验证类型</label>
          <select class="dialog-input" id="dv-type">
            <option value="list" ${!existing || existing.type === "list" ? "selected" : ""}>序列下拉列表（单元格显示 ▾ 快捷选择）</option>
            <option value="decimal" ${existing?.type === "decimal" ? "selected" : ""}>数值范围限制</option>
          </select>
        </div>
        <div class="dialog-field" id="dv-list-wrap">
          <label>下拉选项（逗号分隔，或引用区域如 A2:A6）</label>
          <input type="text" class="dialog-input" id="dv-options" value="${escapeXml(initOpts)}" />
        </div>
        <div class="dialog-row" id="dv-num-wrap" style="display:none;">
          <div class="dialog-field"><label>最小值</label><input type="number" class="dialog-input" id="dv-min" value="${escapeXml(existing?.formula1 || "0")}" /></div>
          <div class="dialog-field"><label>最大值</label><input type="number" class="dialog-input" id="dv-max" value="${escapeXml(existing?.formula2 || "100")}" /></div>
        </div>
        ${existing ? `<div style="margin-top:8px;"><button type="button" class="btn btn-sm" id="dv-remove-btn">移除当前区域数据验证</button></div>` : ""}
      `,
      onMount: (body) => {
        const tSel = body.querySelector("#dv-type");
        const sync = () => {
          body.querySelector("#dv-list-wrap").style.display = tSel.value === "list" ? "block" : "none";
          body.querySelector("#dv-num-wrap").style.display = tSel.value === "decimal" ? "flex" : "none";
        };
        tSel.onchange = sync;
        sync();
        body.querySelector("#dv-remove-btn")?.addEventListener("click", () => {
          this.pushUndoSnapshot();
          sheet.validations = (sheet.validations || []).filter(v => v !== existing);
          this.renderGrid();
          this.notifyChanged();
          document.getElementById("modal-cancel")?.click();
          showToast("已移除数据验证规则");
        });
      },
      onConfirm: (body) => {
        const type = body.querySelector("#dv-type").value;
        this.pushUndoSnapshot();
        sheet.validations = Array.isArray(sheet.validations) ? sheet.validations : [];
        if (type === "list") {
          const rawOpts = (body.querySelector("#dv-options")?.value || "").trim();
          if (!rawOpts) return false;
          const isRange = /^\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+$/.test(rawOpts);
          const options = isRange ? [] : rawOpts.split(/[,，]/).map(s => s.trim()).filter(Boolean);
          const formula1 = isRange ? rawOpts : `"${options.join(",")}"`;
          sheet.validations.push({ sqref, type: "list", allowBlank: true, formula1, formula2: "", options });
        } else {
          const minV = body.querySelector("#dv-min").value || "0";
          const maxV = body.querySelector("#dv-max").value || "100";
          sheet.validations.push({ sqref, type: "decimal", operator: "between", allowBlank: true, formula1: minV, formula2: maxV, options: [] });
        }
        this.renderGrid();
        this.notifyChanged();
        showToast(`已对 ${sqref} 设置数据验证（支持 .xlsx 双向兼容）`);
      }
    });
  },

  getCellValidation(sheet, r, c) {
    if (!Array.isArray(sheet?.validations)) return null;
    for (let i = sheet.validations.length - 1; i >= 0; i--) {
      const dv = sheet.validations[i];
      if (!dv?.sqref) continue;
      const chunks = String(dv.sqref).split(/\s+/);
      for (const ch of chunks) {
        const [p1, p2] = ch.split(":");
        const a = parseCellRef(p1);
        const b = parseCellRef(p2 || p1);
        if (!a || !b) continue;
        if (r >= Math.min(a.r, b.r) && r <= Math.max(a.r, b.r) && c >= Math.min(a.c, b.c) && c <= Math.max(a.c, b.c)) {
          return dv;
        }
      }
    }
    return null;
  },

  resolveValidationOptions(sheet, dv) {
    if (!dv || dv.type !== "list") return [];
    if (Array.isArray(dv.options) && dv.options.length > 0) return dv.options;
    const f1 = String(dv.formula1 || "").replace(/^=/, "").trim();
    if (!f1) return [];
    if (f1.startsWith('"') && f1.endsWith('"')) {
      return f1.slice(1, -1).split(/[,，]/).map(s => s.trim()).filter(Boolean);
    }
    const parts = f1.split(":");
    if (parts.length === 2) {
      const a = parseCellRef(parts[0]);
      const b = parseCellRef(parts[1]);
      if (a && b) {
        const out = [];
        for (let r = Math.min(a.r, b.r); r <= Math.max(a.r, b.r); r++) {
          for (let c = Math.min(a.c, b.c); c <= Math.max(a.c, b.c); c++) {
            const v = String(sheet.cells[`${r},${c}`]?.value ?? sheet.cells[`${r},${c}`]?.raw ?? "").trim();
            if (v) out.push(v);
          }
        }
        return out;
      }
    }
    return [];
  },

  openCellValidationPicker(r, c, anchorEl) {
    const sheet = this.currentSheet();
    const dv = this.getCellValidation(sheet, r, c);
    const pop = this.filterPopoverEl;
    if (!dv || !pop) return;
    const opts = this.resolveValidationOptions(sheet, dv);
    if (opts.length === 0) return;
    const rect = anchorEl.getBoundingClientRect();
    pop.style.left = `${Math.min(window.innerWidth - 190, Math.max(10, rect.left - 110))}px`;
    pop.style.top = `${Math.min(window.innerHeight - 240, rect.bottom + 4)}px`;
    pop.style.display = "block";
    pop.innerHTML = `<div class="dv-picker-list">${opts.map(o =>
      `<button type="button" class="dv-picker-item" data-dv-val="${escapeXml(o)}">${escapeXml(o)}</button>`
    ).join("")}</div>`;
    pop.querySelectorAll(".dv-picker-item").forEach(btn => {
      btn.onclick = () => {
        pop.style.display = "none";
        this.setCellRaw(r, c, btn.getAttribute("data-dv-val"));
      };
    });
  },

  /* ---------- Comments, Hyperlinks & Multi-Level Sort ---------- */
  openCellCommentModal() {
    if (this.isBigSheet()) return;
    const sheet = this.currentSheet();
    const { r, c } = this.state.activeCell;
    const coord = `${colIndexToLetter(c)}${r + 1}`;
    const existing = sheet.cells[`${r},${c}`]?.comment || "";
    openModal({
      title: `单元格批注 (${coord})`,
      bodyHtml: `<div class="dialog-field"><label>批注内容（留空保存将删除批注，完全兼容 .xlsx 批注）</label><textarea class="dialog-input" id="cell-comment-inp" rows="4" placeholder="输入对该单元格的审核说明或备注...">${escapeXml(existing)}</textarea></div>`,
      onMount: (body) => setTimeout(() => body.querySelector("#cell-comment-inp")?.focus(), 20),
      onConfirm: (body) => {
        const txt = (body.querySelector("#cell-comment-inp")?.value || "").trim();
        this.pushUndoSnapshot();
        const k = `${r},${c}`;
        const cur = { ...(sheet.cells[k] || { raw: "" }) };
        if (txt) cur.comment = txt;
        else delete cur.comment;
        sheet.cells[k] = cur;
        this.renderGrid();
        this.notifyChanged();
        showToast(txt ? `已为 ${coord} 添加批注` : `已删除 ${coord} 批注`);
      }
    });
  },

  openCellHyperlinkModal() {
    if (this.isBigSheet()) return;
    const sheet = this.currentSheet();
    const { r, c } = this.state.activeCell;
    const coord = `${colIndexToLetter(c)}${r + 1}`;
    const cur = sheet.cells[`${r},${c}`] || {};
    openModal({
      title: `插入 / 编辑超链接 (${coord})`,
      bodyHtml: `
        <div class="dialog-field"><label>显示文本</label><input type="text" class="dialog-input" id="hl-text-inp" value="${escapeXml(cur.raw || "")}" placeholder="如：查看官网文档" /></div>
        <div class="dialog-field"><label>目标网址 (https:// 或 mailto:，留空则移除超链接)</label><input type="text" class="dialog-input" id="hl-url-inp" value="${escapeXml(cur.hyperlink || "")}" placeholder="https://example.com" /></div>
      `,
      onMount: (body) => setTimeout(() => body.querySelector("#hl-url-inp")?.focus(), 20),
      onConfirm: (body) => {
        const txt = (body.querySelector("#hl-text-inp")?.value || "").trim();
        const url = (body.querySelector("#hl-url-inp")?.value || "").trim();
        if (url && !/^(?:https?:\/\/|mailto:)/i.test(url)) {
          showToast("请输入以 https://、http:// 或 mailto: 开头的有效链接", "!");
          return false;
        }
        this.pushUndoSnapshot();
        const k = `${r},${c}`;
        const next = { ...(sheet.cells[k] || { raw: "" }) };
        if (txt) next.raw = txt;
        else if (url && !next.raw) next.raw = url;
        if (url) {
          next.hyperlink = url;
          next.color = next.color || "#2563eb";
          next.underline = true;
        } else {
          delete next.hyperlink;
        }
        sheet.cells[k] = next;
        this.recalcAndRender();
        this.notifyChanged();
        showToast(url ? `已为 ${coord} 设置超链接` : `已移除 ${coord} 超链接`);
      }
    });
  },

  openMultiLevelSortModal() {
    if (this.isBigSheet()) return;
    const sheet = this.currentSheet();
    const colOpts = [];
    for (let c = 0; c < this.COLS; c++) {
      const hdr = String(sheet.cells[`0,${c}`]?.value ?? sheet.cells[`0,${c}`]?.raw ?? "").trim();
      colOpts.push({ c, label: hdr ? `${colIndexToLetter(c)} 列 (${hdr})` : `${colIndexToLetter(c)} 列` });
    }
    const mkOpts = (defC) => colOpts.map(o => `<option value="${o.c}" ${o.c === defC ? "selected" : ""}>${escapeXml(o.label)}</option>`).join("");
    openModal({
      title: "多列自定义排序",
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field"><label>主要关键字</label><select class="dialog-input" id="ms-c1">${mkOpts(this.state.activeCell.c)}</select></div>
          <div class="dialog-field"><label>排序方向</label><select class="dialog-input" id="ms-d1"><option value="asc">升序 (A→Z / 小→大)</option><option value="desc">降序 (Z→A / 大→小)</option></select></div>
        </div>
        <div class="dialog-row">
          <div class="dialog-field"><label>次要关键字</label><select class="dialog-input" id="ms-c2"><option value="-1">（不使用）</option>${mkOpts(-1)}</select></div>
          <div class="dialog-field"><label>次要方向</label><select class="dialog-input" id="ms-d2"><option value="asc">升序</option><option value="desc">降序</option></select></div>
        </div>
        <label style="display:flex;align-items:center;gap:6px;font-size:12.5px;margin-top:6px;">
          <input type="checkbox" id="ms-has-hdr" checked /> 首行作为表头不参与排序
        </label>
      `,
      onConfirm: (body) => {
        const c1 = Number(body.querySelector("#ms-c1").value);
        const d1 = body.querySelector("#ms-d1").value === "asc" ? 1 : -1;
        const c2 = Number(body.querySelector("#ms-c2").value);
        const d2 = body.querySelector("#ms-d2").value === "asc" ? 1 : -1;
        const startR = body.querySelector("#ms-has-hdr").checked ? 1 : 0;

        this.pushUndoSnapshot();
        let maxR = startR;
        for (const [k, cell] of Object.entries(sheet.cells)) {
          if (!cell || String(cell.raw ?? "").trim() === "") continue;
          const rr = Number(k.split(",")[0]);
          if (rr > maxR) maxR = rr;
        }
        const rows = [];
        for (let r = startR; r <= maxR; r++) {
          const rowMap = {};
          let nonEmpty = false;
          for (let c = 0; c < this.COLS; c++) {
            const cell = sheet.cells[`${r},${c}`];
            if (cell) {
              rowMap[c] = cell;
              if (String(cell.raw ?? "").trim() !== "") nonEmpty = true;
            }
          }
          if (nonEmpty) rows.push(rowMap);
        }
        const cmpVal = (a, b) => {
          const va = a?.value ?? a?.raw ?? "";
          const vb = b?.value ?? b?.raw ?? "";
          const na = Number(va), nb = Number(vb);
          if (va !== "" && vb !== "" && Number.isFinite(na) && Number.isFinite(nb)) return na - nb;
          return String(va).localeCompare(String(vb), "zh-CN", { numeric: true });
        };
        rows.sort((ra, rb) => {
          const p = cmpVal(ra[c1], rb[c1]) * d1;
          if (p !== 0 || c2 < 0) return p;
          return cmpVal(ra[c2], rb[c2]) * d2;
        });
        for (let r = startR; r <= maxR; r++) {
          for (let c = 0; c < this.COLS; c++) delete sheet.cells[`${r},${c}`];
        }
        rows.forEach((rowMap, idx) => {
          const tr = startR + idx;
          for (const [cStr, cell] of Object.entries(rowMap)) sheet.cells[`${tr},${cStr}`] = cell;
        });
        this.recalcAndRender();
        this.notifyChanged();
        showToast(`已完成多列自定义排序（共 ${rows.length} 行）`);
      }
    });
  },

  /* ---------- Right-Click Context Menus (Cells, Rows, Columns, Sheet Tabs) ---------- */
  openExcelContextMenu(x, y, kind = "cell") {
    const menu = this.ctxMenuEl;
    if (!menu) return;
    const { r, c } = this.state.activeCell;
    const items = kind === "col" ? [
      { label: "在左侧插入列", act: () => this.insertColAtActive() },
      { label: "删除当前列", act: () => this.deleteActiveCol() },
      { label: "自适应列宽", act: () => this.autoFitSingleColumn(c) },
      { sep: true },
      { label: "升序排序本列 (A→Z)", act: () => this.sortByActiveColumn(true) },
      { label: "降序排序本列 (Z→A)", act: () => this.sortByActiveColumn(false) },
      { sep: true },
      { label: "隐藏此列", act: () => { const s = this.currentSheet(); s.hiddenCols = s.hiddenCols || {}; s.hiddenCols[c] = true; this.renderGrid(); this.notifyChanged(); } },
      { label: "清除本列格式", act: () => this.clearSelectionFormats() }
    ] : kind === "row" ? [
      { label: "在上方插入行", act: () => this.insertRowAtActive() },
      { label: "删除当前行", act: () => this.deleteActiveRow() },
      { sep: true },
      { label: "隐藏此行", act: () => { const s = this.currentSheet(); s.hiddenRows = s.hiddenRows || {}; s.hiddenRows[r] = true; this.renderGrid(); this.notifyChanged(); } },
      { label: "清除本行内容", act: () => this.clearSelectionValues() }
    ] : [
      { label: "剪切 (⌘X)", act: () => this.copySelectionToClipboard(true) },
      { label: "复制 (⌘C)", act: () => this.copySelectionToClipboard(false) },
      { label: "智能粘贴（含公式偏移）", act: () => this.pasteInternalClipboard(false), disabled: !this._clipboardInternal },
      { label: "仅粘贴数值", act: () => this.pasteInternalClipboard(true), disabled: !this._clipboardInternal },
      { sep: true },
      { label: "插入行 / 删除行", act: () => this.insertRowAtActive() },
      { label: "合并单元格", act: () => this.mergeCurrentSelection() },
      { label: "向下填充 (Ctrl+D)", act: () => this.fillDownSelection() },
      { sep: true },
      { label: "插入 / 编辑批注", act: () => this.openCellCommentModal() },
      { label: "插入 / 编辑超链接", act: () => this.openCellHyperlinkModal() },
      { label: "数据验证下拉列表", act: () => this.openDataValidationModal() },
      { label: "条件格式高亮", act: () => this.openConditionalFormatModal() },
      { sep: true },
      { label: "清除内容", act: () => this.clearSelectionValues() },
      { label: "清除格式", act: () => this.clearSelectionFormats() }
    ];
    this._renderContextMenu(menu, x, y, items);
  },

  openSheetTabContextMenu(x, y, idx) {
    const menu = this.ctxMenuEl;
    if (!menu) return;
    const canDel = this.state.sheets.length > 1;
    const items = [
      { label: "重命名工作表", act: () => this.sheetTabsEl?.querySelector(`[data-sheet-idx="${idx}"]`)?.dispatchEvent(new MouseEvent("dblclick", { bubbles: true })) },
      { label: "复制工作表", act: () => this.duplicateSheet(idx) },
      { label: "向左移动", act: () => this.moveSheet(idx, -1), disabled: idx <= 0 },
      { label: "向右移动", act: () => this.moveSheet(idx, 1), disabled: idx >= this.state.sheets.length - 1 },
      { sep: true },
      { label: "🟢 设标签色：翡翠绿", act: () => this.setSheetTabColor(idx, "#16a34a") },
      { label: "🔵 设标签色：海蓝", act: () => this.setSheetTabColor(idx, "#2563eb") },
      { label: "🟠 设标签色：琥珀橙", act: () => this.setSheetTabColor(idx, "#ea580c") },
      { label: "🟣 设标签色：紫罗兰", act: () => this.setSheetTabColor(idx, "#7c3aed") },
      { label: "清除标签颜色", act: () => this.setSheetTabColor(idx, "") },
      { sep: true },
      { label: "删除工作表", act: () => this.sheetTabsEl?.querySelector(`[data-del-sheet="${idx}"]`)?.click(), disabled: !canDel }
    ];
    this._renderContextMenu(menu, x, y, items);
  },

  _renderContextMenu(menu, x, y, items) {
    menu.innerHTML = items.map((it, i) => it.sep
      ? `<div class="air-ctx-sep"></div>`
      : `<button type="button" class="air-ctx-item" data-ctx-idx="${i}" ${it.disabled ? "disabled" : ""}>${escapeXml(it.label)}</button>`
    ).join("");
    menu.style.display = "block";
    const mw = menu.offsetWidth || 190;
    const mh = menu.offsetHeight || 260;
    menu.style.left = `${Math.min(window.innerWidth - mw - 10, Math.max(8, x))}px`;
    menu.style.top = `${Math.min(window.innerHeight - mh - 10, Math.max(8, y))}px`;
    menu.querySelectorAll("[data-ctx-idx]").forEach(btn => {
      btn.onclick = () => {
        menu.style.display = "none";
        const item = items[Number(btn.getAttribute("data-ctx-idx"))];
        if (item && !item.disabled && item.act) item.act();
      };
    });
  },

  duplicateSheet(idx) {
    const src = this.state.sheets[idx];
    if (!src || src.isBig) {
      showToast("流式超大表暂不支持直接复制工作表", "i");
      return;
    }
    this.pushUndoSnapshot();
    const copy = JSON.parse(JSON.stringify(src));
    copy.name = `${src.name} (副本)`;
    this.state.sheets.splice(idx + 1, 0, copy);
    this.state.activeSheetIdx = idx + 1;
    this.pageStartRow = 0;
    this.syncActiveSheetLayout();
    this.recalcAndRender();
    this.notifyChanged();
    showToast(`已复制工作表「${copy.name}」`);
  },

  moveSheet(idx, delta) {
    const target = idx + delta;
    if (target < 0 || target >= this.state.sheets.length) return;
    this.pushUndoSnapshot();
    const [moved] = this.state.sheets.splice(idx, 1);
    this.state.sheets.splice(target, 0, moved);
    this.state.activeSheetIdx = target;
    this.renderSheetTabs();
    this.notifyChanged();
  },

  setSheetTabColor(idx, color) {
    const sh = this.state.sheets[idx];
    if (!sh) return;
    this.pushUndoSnapshot();
    sh.tabColor = color;
    this.renderSheetTabs();
    this.notifyChanged();
  },

  dropEmptyRows() {
    const sh = this.currentSheet();
    if (!sh || this.isBigSheet(sh)) {
      showToast("流式超大表暂不支持直接删空行，请先用 SQL 过滤", "i");
      return;
    }
    let maxR = -1;
    const rowMap = new Map();
    for (const [key, cell] of Object.entries(sh.cells || {})) {
      if (!cell) continue;
      const [r, c] = key.split(",").map(Number);
      if (!Number.isFinite(r) || !Number.isFinite(c)) continue;
      const hasVal = cell.raw !== "" && cell.raw != null && String(cell.raw).trim() !== "";
      if (!rowMap.has(r)) rowMap.set(r, { hasVal: false, entries: [] });
      const entry = rowMap.get(r);
      if (hasVal) {
        entry.hasVal = true;
        if (r > maxR) maxR = r;
      }
      entry.entries.push([c, cell]);
    }
    if (maxR < 0) {
      showToast("当前工作表暂无数据", "i");
      return;
    }
    const rowRemap = new Map();
    let newR = 0;
    let removed = 0;
    for (let r = 0; r <= maxR; r++) {
      const info = rowMap.get(r);
      if (info && info.hasVal) {
        rowRemap.set(r, newR++);
      } else {
        removed++;
      }
    }
    if (removed === 0) {
      showToast("当前数据区域内没有空白行，无需清理", "i");
      return;
    }
    this.pushUndoSnapshot();
    const nextCells = {};
    for (const [oldR, targetR] of rowRemap.entries()) {
      const info = rowMap.get(oldR);
      if (!info) continue;
      for (const [c, cell] of info.entries) {
        nextCells[`${targetR},${c}`] = cell;
      }
    }
    sh.cells = nextCells;
    if (Array.isArray(sh.merges) && sh.merges.length > 0) {
      sh.merges = sh.merges
        .filter(m => rowRemap.has(m.r1) && rowRemap.has(m.r2))
        .map(m => ({ ...m, r1: rowRemap.get(m.r1), r2: rowRemap.get(m.r2) }));
    }
    if (sh.rowHeights) {
      const nextH = {};
      for (const [oldR, targetR] of rowRemap.entries()) {
        if (sh.rowHeights[oldR] != null) nextH[targetR] = sh.rowHeights[oldR];
      }
      sh.rowHeights = nextH;
    }
    this.recalcAndRender();
    this.notifyChanged();
    showToast(`已一键清理 ${removed} 行空白行，数据行已紧凑上移`);
  },

  async copySelectionAsMarkdownTable() {
    const sh = this.currentSheet();
    if (!sh) return;
    let { r1, c1, r2, c2 } = this.normalizedSelection();
    // If only a single cell is selected, smartly export the populated bounding table!
    if (r1 === r2 && c1 === c2 && !this.isBigSheet(sh)) {
      let minR = Infinity, maxR = -1, minC = Infinity, maxC = -1;
      for (const [key, cell] of Object.entries(sh.cells || {})) {
        if (!cell || (cell.raw === "" && cell.value === "")) continue;
        const [r, c] = key.split(",").map(Number);
        if (r < minR) minR = r;
        if (r > maxR) maxR = r;
        if (c < minC) minC = c;
        if (c > maxC) maxC = c;
      }
      if (maxR >= 0 && maxC >= 0) {
        r1 = minR; c1 = minC;
        r2 = Math.min(maxR, minR + 199);
        c2 = Math.min(maxC, minC + 39);
      }
    }
    const escCell = (v) => String(v ?? "").replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>");
    const rows = [];
    for (let r = r1; r <= r2; r++) {
      const line = [];
      for (let c = c1; c <= c2; c++) {
        const val = this.isBigSheet(sh)
          ? this.getCellRawForSheet(sh, r, c)
          : (sh.cells[`${r},${c}`]?.value ?? sh.cells[`${r},${c}`]?.raw ?? "");
        line.push(escCell(val));
      }
      rows.push(line);
    }
    if (rows.length === 0) {
      showToast("当前选区无内容可导出为 Markdown 表格", "i");
      return;
    }
    const header = rows[0];
    const sep = header.map(() => "---");
    const body = rows.length > 1 ? rows.slice(1) : [header.map(() => "")];
    const md = [
      `| ${header.join(" | ")} |`,
      `| ${sep.join(" | ")} |`,
      ...body.map(r => `| ${r.join(" | ")} |`)
    ].join("\n");
    this._lastCopiedMarkdown = md;
    try { await navigator.clipboard.writeText(md); } catch (_) {}
    showToast(`已将 ${rows.length} 行 × ${header.length} 列复制为 Markdown 表格`);
  },

  /* ========================================================================
     v1.12.0 AirSheet Complete Pro Toolkit:
     Sparklines · Named Ranges · Formula Audit · Goal Seek · Descriptive Stats
     Flash Fill · Airtable Kanban & Gallery Views · Freeze-Here · Sheet Protect
     ======================================================================== */
  _parseA1Ref(refStr) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(refStr || "").trim());
    if (!m) return null;
    return { r: Number(m[2]) - 1, c: letterToColIndex(m[1]) };
  },

  openSparklineModal() {
    const { r, c } = this.state.activeCell;
    const targetCoord = `${colIndexToLetter(c)}${r + 1}`;
    const defaultRange = c > 1 ? `B${r + 1}:${colIndexToLetter(c - 1)}${r + 1}` : "B2:B7";
    openModal({
      title: `插入迷你趋势图 SPARKLINE（写入 ${targetCoord}）`,
      bodyHtml: `
        <div class="dialog-field"><label>数据区域（如 B2:E2 或 B2:B7）</label><input id="xl-sp-range" class="dialog-input" value="${defaultRange}"/></div>
        <div class="dialog-row">
          <div class="dialog-field"><label>图形样式</label>
            <select id="xl-sp-kind" class="dialog-input">
              <option value="line">折线趋势图 (Line)</option>
              <option value="bar">柱状迷你图 (Bar)</option>
            </select>
          </div>
          <div class="dialog-field"><label>主题色</label><input id="xl-sp-color" type="color" class="dialog-input" value="#1e6b4b" style="height:36px;padding:3px;"/></div>
        </div>
      `,
      confirmText: "插入迷你趋势图",
      onConfirm: () => {
        const rng = (document.getElementById("xl-sp-range")?.value || "").trim().toUpperCase();
        const kind = document.getElementById("xl-sp-kind")?.value || "line";
        const color = document.getElementById("xl-sp-color")?.value || "#1e6b4b";
        if (!rng) return;
        this.setCellRaw(r, c, `=SPARKLINE(${rng},"${kind}","${color}")`);
        showToast(`已在 ${targetCoord} 插入实时联动迷你趋势图`);
      }
    });
  },

  openNamedRangesModal() {
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const curSelRef = (r1 === r2 && c1 === c2)
      ? `${colIndexToLetter(c1)}${r1 + 1}`
      : `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;

    const renderListHtml = () => {
      const entries = Object.entries(this.state.namedRanges || {});
      if (entries.length === 0) return `<div style="font-size:12px;color:var(--ink-tertiary);padding:8px 0;">暂无已定义名称（例如将 B2:B7 命名为 Sales，之后可写 =SUM(Sales)）</div>`;
      return entries.map(([k, v]) => `
        <div class="xl-nr-row">
          <strong>${escapeXml(k)}</strong>
          <code>${escapeXml(v)}</code>
          <button type="button" class="btn btn-sm btn-ghost" data-del-nr="${escapeXml(k)}">删除</button>
        </div>
      `).join("");
    };

    openModal({
      title: "名称管理器（Named Ranges）",
      hideFooter: true,
      bodyHtml: `
        <div class="dialog-row">
          <div class="dialog-field"><label>名称（字母/中文开头）</label><input id="xl-nr-name" class="dialog-input" placeholder="如：TaxRate 或 Sales"/></div>
          <div class="dialog-field"><label>引用区域</label><input id="xl-nr-ref" class="dialog-input" value="${curSelRef}"/></div>
        </div>
        <div style="display:flex;justify-content:flex-end;margin-bottom:10px;">
          <button type="button" class="btn btn-sm btn-primary" id="xl-nr-add">+ 定义名称</button>
        </div>
        <div id="xl-nr-list" class="xl-nr-list">${renderListHtml()}</div>
      `,
      onMount: (body) => {
        const bindDel = () => {
          body.querySelectorAll("[data-del-nr]").forEach(btn => {
            btn.addEventListener("click", () => {
              const k = btn.getAttribute("data-del-nr");
              delete this.state.namedRanges[k];
              body.querySelector("#xl-nr-list").innerHTML = renderListHtml();
              bindDel();
              this.recalcAndRender();
              this.notifyChanged();
            });
          });
        };
        bindDel();
        body.querySelector("#xl-nr-add")?.addEventListener("click", () => {
          const name = (body.querySelector("#xl-nr-name").value || "").trim().replace(/\s+/g, "_");
          const ref = (body.querySelector("#xl-nr-ref").value || "").trim().toUpperCase();
          if (!name || !ref) { showToast("请填写名称与引用区域", "!"); return; }
          this.state.namedRanges[name] = ref;
          body.querySelector("#xl-nr-name").value = "";
          body.querySelector("#xl-nr-list").innerHTML = renderListHtml();
          bindDel();
          this.recalcAndRender();
          this.notifyChanged();
          showToast(`已定义名称 ${name} = ${ref}（可在任意公式中直接使用）`);
        });
      }
    });
  },

  toggleFormulaAudit() {
    const sheet = this.currentSheet();
    if (!sheet || this.isBigSheet(sheet)) return;
    const { r, c } = this.state.activeCell;
    const curKey = `${r},${c}`;
    const btn = document.getElementById("excel-btn-audit-formula");
    if (this.state.formulaAudit && this.state.formulaAudit.cellKey === curKey) {
      this.state.formulaAudit = null;
      btn?.classList.remove("active");
      this.renderGrid();
      showToast("已关闭公式追踪高亮", "i");
      return;
    }

    const extractRefsFromFormula = (formulaStr) => {
      const refs = new Set();
      const s = String(formulaStr || "");
      if (!s.startsWith("=")) return refs;
      for (const m of s.matchAll(/\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?/g)) {
        const c1 = letterToColIndex(m[1]), r1 = Number(m[2]) - 1;
        if (m[3] && m[4]) {
          const c2 = letterToColIndex(m[3]), r2 = Number(m[4]) - 1;
          for (let rr = Math.min(r1, r2); rr <= Math.max(r1, r2) && refs.size < 400; rr++) {
            for (let cc = Math.min(c1, c2); cc <= Math.max(c1, c2) && refs.size < 400; cc++) {
              refs.add(`${rr},${cc}`);
            }
          }
        } else {
          refs.add(`${r1},${c1}`);
        }
      }
      return refs;
    };

    const precedents = extractRefsFromFormula(sheet.cells[curKey]?.raw || "");
    const dependents = new Set();
    for (const [k, cell] of Object.entries(sheet.cells || {})) {
      if (k === curKey || !cell?.raw || !String(cell.raw).startsWith("=")) continue;
      if (extractRefsFromFormula(cell.raw).has(curKey)) dependents.add(k);
    }

    this.state.formulaAudit = { cellKey: curKey, precedents, dependents };
    btn?.classList.add("active");
    this.renderGrid();
    showToast(`公式追踪 (${colIndexToLetter(c)}${r + 1})：蓝色引用 ${precedents.size} 格 · 绿色从属 ${dependents.size} 格（再次点击关闭）`);
  },

  openGoalSeekModal() {
    const sheet = this.currentSheet();
    if (!sheet || this.isBigSheet(sheet)) {
      showToast("流式超大表暂不支持单变量求解", "i");
      return;
    }
    const { r, c } = this.state.activeCell;
    const defTarget = `${colIndexToLetter(c)}${r + 1}`;
    openModal({
      title: "单变量求解（MS Excel Goal Seek）",
      hideFooter: true,
      bodyHtml: `
        <div class="dialog-field"><label>目标公式单元格（需包含公式，如 B8）</label><input id="xl-gs-target" class="dialog-input" value="${defTarget}"/></div>
        <div class="dialog-row">
          <div class="dialog-field"><label>目标期望值</label><input id="xl-gs-val" type="number" step="any" class="dialog-input" value="1000"/></div>
          <div class="dialog-field"><label>可变单元格（输入变量，如 B2）</label><input id="xl-gs-var" class="dialog-input" value="B2"/></div>
        </div>
        <div id="xl-gs-result" style="font-size:12.5px;color:var(--ink-secondary);padding:8px 0;min-height:24px;">设置目标值与可变单元格，自动反向迭代求解！</div>
        <div style="display:flex;justify-content:flex-end;gap:8px;margin-top:6px;">
          <button type="button" class="btn btn-sm" id="xl-gs-solve">试算求解</button>
          <button type="button" class="btn btn-sm btn-primary" id="xl-gs-apply" disabled>应用求解结果</button>
        </div>
      `,
      onMount: (body, closeModal) => {
        let solved = null;
        const resEl = body.querySelector("#xl-gs-result");
        const applyBtn = body.querySelector("#xl-gs-apply");
        body.querySelector("#xl-gs-solve")?.addEventListener("click", () => {
          const tRef = this._parseA1Ref(body.querySelector("#xl-gs-target").value);
          const vRef = this._parseA1Ref(body.querySelector("#xl-gs-var").value);
          const targetVal = Number(body.querySelector("#xl-gs-val").value);
          if (!tRef || !vRef || !Number.isFinite(targetVal)) {
            resEl.textContent = "✕ 请输入合法的单元格地址（如 B8、B2）与目标数值";
            return;
          }
          const tKey = `${tRef.r},${tRef.c}`;
          const vKey = `${vRef.r},${vRef.c}`;
          if (!String(sheet.cells[tKey]?.raw || "").startsWith("=")) {
            resEl.textContent = `✕ 目标单元格 ${body.querySelector("#xl-gs-target").value.toUpperCase()} 不是公式单元格`;
            return;
          }
          const initGuess = Number(sheet.cells[vKey]?.value ?? sheet.cells[vKey]?.raw ?? 1) || 1;
          const evalAt = (x) => {
            const clone = {};
            for (const [k, cell] of Object.entries(sheet.cells || {})) clone[k] = { ...cell };
            clone[vKey] = { ...(clone[vKey] || {}), raw: String(x) };
            recalcSheetCells(clone, null, this.state.namedRanges);
            return Number(clone[tKey]?.value);
          };
          const out = solveGoalSeek(evalAt, initGuess, targetVal);
          solved = { vRef, out };
          resEl.innerHTML = out.converged
            ? `<strong style="color:var(--status-ok);">✓ 求解成功（${out.iterations} 次迭代）</strong>：当 <code>${body.querySelector("#xl-gs-var").value.toUpperCase()} = ${out.x}</code> 时，目标值 = <code>${out.fx}</code>`
            : `<span style="color:#b45309;">⚠ 达到最大迭代次数，近似解：x = ${out.x}（目标值 = ${out.fx}）</span>`;
          applyBtn.disabled = !Number.isFinite(out.x);
        });
        applyBtn?.addEventListener("click", () => {
          if (!solved) return;
          this.setCellRaw(solved.vRef.r, solved.vRef.c, String(solved.out.x));
          closeModal();
          showToast(`单变量求解已应用：可变单元格已更新为 ${solved.out.x}`);
        });
      }
    });
  },

  openDescriptiveStatsModal() {
    const sheet = this.currentSheet();
    if (!sheet || this.isBigSheet(sheet)) {
      showToast("流式超大表请使用 SQL 聚合查询（SELECT AVG/MIN/MAX）", "i");
      return;
    }
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const vals = [];
    let scopeLabel = "";
    if (r1 === r2 && c1 === c2) {
      scopeLabel = `${colIndexToLetter(c1)} 列全列数值`;
      for (const [k, cell] of Object.entries(sheet.cells || {})) {
        const [, cc] = k.split(",").map(Number);
        if (cc === c1 && cell) vals.push(cell.value ?? cell.raw);
      }
    } else {
      scopeLabel = `${colIndexToLetter(c1)}${r1 + 1}:${colIndexToLetter(c2)}${r2 + 1}`;
      for (let rr = r1; rr <= r2; rr++) {
        for (let cc = c1; cc <= c2; cc++) {
          const cell = sheet.cells[`${rr},${cc}`];
          if (cell) vals.push(cell.value ?? cell.raw);
        }
      }
    }
    const s = computeDescriptiveStats(vals);
    if (!s.count) {
      showToast(`选区（${scopeLabel}）内暂无可统计的数值单元格`, "i");
      return;
    }
    const items = [
      ["样本数 (Count)", s.count],
      ["总和 (Sum)", s.sum],
      ["算术均值 (Mean)", s.mean],
      ["中位数 (Median)", s.median],
      ["众数 (Mode)", s.mode ?? "无重复"],
      ["最小值 (Min)", s.min],
      ["最大值 (Max)", s.max],
      ["极差 (Range)", s.range],
      ["下四分位 (Q1)", s.q1],
      ["上四分位 (Q3)", s.q3],
      ["四分位距 (IQR)", s.iqr],
      ["样本标准差 (STDEV.S)", s.stdDevS],
      ["总体标准差 (STDEV.P)", s.stdDevP],
      ["样本方差 (VAR.S)", s.varianceS]
    ];
    openModal({
      title: `描述统计分析 · ${scopeLabel}`,
      hideFooter: true,
      bodyHtml: `
        <div class="stats-kpi-grid">
          ${items.map(([l, v]) => `<div class="stats-kpi-card"><div class="stats-kpi-v">${escapeXml(String(v))}</div><div class="stats-kpi-l">${escapeXml(l)}</div></div>`).join("")}
        </div>
        <div style="display:flex;justify-content:flex-end;margin-top:12px;">
          <button type="button" class="btn btn-sm btn-primary" id="xl-stats-tosheet">导出为新统计摘要表</button>
        </div>
      `,
      onMount: (body, closeModal) => {
        body.querySelector("#xl-stats-tosheet")?.addEventListener("click", () => {
          this.pushUndoSnapshot();
          const cells = { "0,0": { raw: "统计指标", bold: true, bg: "#f1f5f9" }, "0,1": { raw: scopeLabel, bold: true, bg: "#f1f5f9" } };
          items.forEach(([l, v], i) => {
            cells[`${i + 1},0`] = { raw: l };
            cells[`${i + 1},1`] = { raw: String(v) };
          });
          this.state.sheets.push({ name: `统计_${this.state.sheets.length + 1}`, merges: [], cells });
          this.state.activeSheetIdx = this.state.sheets.length - 1;
          this.syncActiveSheetLayout();
          this.recalcAndRender();
          this.notifyChanged();
          closeModal();
          showToast("已将描述统计摘要输出为独立工作表");
        });
      }
    });
  },

  openFlashFillModal() {
    const sheet = this.currentSheet();
    if (!sheet || this.isBigSheet(sheet)) return;
    const { r1, c1, r2, c2 } = this.normalizedSelection();
    const targetCol = c1;
    const colLetter = colIndexToLetter(targetCol);
    openModal({
      title: `快速填充 / 批量列转换（${colLetter} 列）`,
      bodyHtml: `
        <div class="dialog-field"><label>批量转换规则</label>
          <select id="xl-ff-mode" class="dialog-input">
            <option value="prefix">统一添加前缀（如 SKU-）</option>
            <option value="suffix">统一添加后缀（如 元 / %）</option>
            <option value="extract-numbers">智能提取首个数字</option>
            <option value="extract-email">智能提取电子邮箱</option>
            <option value="upper">全部转为大写 (UPPER)</option>
            <option value="lower">全部转为小写 (LOWER)</option>
            <option value="title">英文首字母大写 (PROPER)</option>
            <option value="trim-all">清理首尾及多余空格</option>
            <option value="regex-extract">正则捕获提取（输入正则表达式）</option>
          </select>
        </div>
        <div class="dialog-field"><label>参数（前缀 / 后缀 / 正则表达式）</label><input id="xl-ff-param" class="dialog-input" placeholder="例如：ID- 或 (\\d{4})"/></div>
        <label style="display:flex;align-items:center;gap:6px;font-size:12.5px;"><input type="checkbox" id="xl-ff-skip-hdr" checked/> 跳过第 1 行表头</label>
      `,
      confirmText: "立即批量转换",
      onConfirm: () => {
        const mode = document.getElementById("xl-ff-mode")?.value || "trim-all";
        const param = document.getElementById("xl-ff-param")?.value || "";
        const skipHdr = !!document.getElementById("xl-ff-skip-hdr")?.checked;
        const single = r1 === r2 && c1 === c2;
        const coords = [];
        if (single) {
          for (const [k, cell] of Object.entries(sheet.cells || {})) {
            const [rr, cc] = k.split(",").map(Number);
            if (cc === targetCol && (!skipHdr || rr > 0) && cell && String(cell.raw ?? "").trim() !== "") {
              coords.push({ r: rr, c: cc, raw: String(cell.value ?? cell.raw ?? "") });
            }
          }
        } else {
          for (let rr = r1; rr <= r2; rr++) {
            if (skipHdr && rr === 0) continue;
            for (let cc = c1; cc <= c2; cc++) {
              const cell = sheet.cells[`${rr},${cc}`];
              if (cell && String(cell.raw ?? "").trim() !== "") {
                coords.push({ r: rr, c: cc, raw: String(cell.value ?? cell.raw ?? "") });
              }
            }
          }
        }
        if (coords.length === 0) { showToast("目标列/选区暂无可转换的数据", "i"); return; }
        this.pushUndoSnapshot();
        const transformed = applyColumnTransform(coords.map(x => x.raw), mode, param);
        coords.forEach((item, idx) => {
          const k = `${item.r},${item.c}`;
          sheet.cells[k] = { ...(sheet.cells[k] || {}), raw: transformed[idx] };
        });
        this.recalcAndRender();
        this.notifyChanged();
        showToast(`已完成 ${coords.length} 个单元格的快速填充批量转换`);
      }
    });
  },

  setAltView(mode = "grid") {
    this.state.altView = ["grid", "kanban", "gallery"].includes(mode) ? mode : "grid";
    const isGrid = this.state.altView === "grid";
    if (this.gridContainerEl) this.gridContainerEl.style.display = isGrid ? "" : "none";
    if (this.altViewEl) this.altViewEl.style.display = isGrid ? "none" : "flex";
    document.getElementById("excel-btn-kanban")?.classList.toggle("active", this.state.altView === "kanban");
    document.getElementById("excel-btn-gallery")?.classList.toggle("active", this.state.altView === "gallery");
    if (!isGrid) {
      this.renderAltView();
      showToast(this.state.altView === "kanban" ? "已切换 Airtable 看板视图（卡片左右箭头可直接更新单元格状态）" : "已切换卡片画廊视图");
    } else {
      showToast("已返回电子表格网格视图", "i");
    }
  },

  renderAltView() {
    if (!this.altViewEl || this.state.altView === "grid") return;
    const sheet = this.currentSheet();
    if (!sheet || this.isBigSheet(sheet)) {
      this.altViewEl.innerHTML = `<div style="padding:36px;color:var(--ink-tertiary);text-align:center;">超大流式表暂不支持看板/画廊视图</div>`;
      return;
    }
    const { maxR, maxC } = computeSheetBounds(sheet.cells || {});
    const headers = [];
    for (let c = 0; c <= Math.min(maxC, 20); c++) {
      const h = String(sheet.cells[`0,${c}`]?.value ?? sheet.cells[`0,${c}`]?.raw ?? "").trim();
      headers.push(h || `${colIndexToLetter(c)} 列`);
    }
    const dataRows = [];
    for (let r = 1; r <= Math.min(maxR, 300); r++) {
      const vals = [];
      let nonEmpty = false;
      for (let c = 0; c < headers.length; c++) {
        const v = String(this.formatDisplayValue(sheet.cells[`${r},${c}`]) || "").trim();
        if (v) nonEmpty = true;
        vals.push(v);
      }
      if (nonEmpty) dataRows.push({ r, vals });
    }

    // Auto-select best categorical grouping column for Kanban
    if (this.state.kanbanGroupCol < 0 || this.state.kanbanGroupCol >= headers.length) {
      let bestCol = Math.min(1, headers.length - 1);
      let bestScore = -1;
      for (let c = 0; c < headers.length; c++) {
        const uniq = new Set(dataRows.map(d => d.vals[c]).filter(Boolean));
        if (uniq.size >= 2 && uniq.size <= 8) {
          const score = 10 - Math.abs(uniq.size - 4) + (/状态|阶段|分类|部门|区域|类型|status|stage|cat/i.test(headers[c]) ? 10 : 0);
          if (score > bestScore) { bestScore = score; bestCol = c; }
        }
      }
      this.state.kanbanGroupCol = bestCol;
    }

    const groupCol = this.state.kanbanGroupCol;
    const topBar = `
      <div class="xl-alt-bar">
        <div style="display:flex;align-items:center;gap:6px;">
          <button type="button" class="btn btn-sm" data-alt-mode="grid">← 返回表格</button>
          <button type="button" class="btn btn-sm ${this.state.altView === "kanban" ? "btn-primary" : ""}" data-alt-mode="kanban">看板 Kanban</button>
          <button type="button" class="btn btn-sm ${this.state.altView === "gallery" ? "btn-primary" : ""}" data-alt-mode="gallery">卡片画廊</button>
        </div>
        ${this.state.altView === "kanban" ? `
          <div style="display:flex;align-items:center;gap:6px;font-size:12px;">
            <span style="color:var(--ink-secondary);">分组字段：</span>
            <select class="tool-select" id="xl-kanban-col-sel" style="height:26px;">
              ${headers.map((h, i) => `<option value="${i}" ${i === groupCol ? "selected" : ""}>${escapeXml(h)}</option>`).join("")}
            </select>
          </div>
        ` : `<span style="font-size:12px;color:var(--ink-tertiary);">共 ${dataRows.length} 张数据记录卡片</span>`}
      </div>
    `;

    let bodyHtml = "";
    if (this.state.altView === "kanban") {
      const lanes = new Map();
      for (const row of dataRows) {
        const g = row.vals[groupCol] || "未分组";
        if (!lanes.has(g)) lanes.set(g, []);
        lanes.get(g).push(row);
      }
      const laneNames = Array.from(lanes.keys());
      bodyHtml = `<div class="xl-kanban-board">${laneNames.map((lane, lIdx) => {
        const cards = lanes.get(lane);
        return `<div class="xl-kanban-lane">
          <div class="xl-kanban-lane-head"><span>${escapeXml(lane)}</span><span class="xl-kanban-count">${cards.length}</span></div>
          <div class="xl-kanban-cards">
            ${cards.map(row => {
              const title = row.vals[0] || `第 ${row.r + 1} 行`;
              const fields = headers.map((h, ci) => (ci === 0 || ci === groupCol || !row.vals[ci]) ? "" :
                `<div class="xl-kcard-kv"><span>${escapeXml(h)}</span><strong>${escapeXml(row.vals[ci])}</strong></div>`).filter(Boolean).slice(0, 4).join("");
              return `<div class="xl-kanban-card" data-kb-row="${row.r}">
                <div class="xl-kcard-title" data-jump-row="${row.r}">${escapeXml(title)}</div>
                ${fields}
                <div class="xl-kcard-actions">
                  ${lIdx > 0 ? `<button type="button" class="xl-kmove-btn" data-kb-move-row="${row.r}" data-kb-to="${escapeXml(laneNames[lIdx - 1])}" title="移至 ${escapeXml(laneNames[lIdx - 1])}">← ${escapeXml(laneNames[lIdx - 1])}</button>` : "<span></span>"}
                  ${lIdx < laneNames.length - 1 ? `<button type="button" class="xl-kmove-btn" data-kb-move-row="${row.r}" data-kb-to="${escapeXml(laneNames[lIdx + 1])}" title="移至 ${escapeXml(laneNames[lIdx + 1])}">${escapeXml(laneNames[lIdx + 1])} →</button>` : ""}
                </div>
              </div>`;
            }).join("")}
          </div>
        </div>`;
      }).join("")}</div>`;
    } else {
      bodyHtml = `<div class="xl-gallery-grid">${dataRows.map(row => `
        <div class="xl-gallery-card" data-jump-row="${row.r}">
          <div class="xl-gcard-head"><strong>${escapeXml(row.vals[0] || `第 ${row.r + 1} 行`)}</strong><span>#${row.r + 1}</span></div>
          <div class="xl-gcard-body">
            ${headers.slice(1, 7).map((h, idx) => `<div class="xl-kcard-kv"><span>${escapeXml(h)}</span><strong>${escapeXml(row.vals[idx + 1] || "—")}</strong></div>`).join("")}
          </div>
        </div>
      `).join("")}</div>`;
    }

    this.altViewEl.innerHTML = topBar + bodyHtml;
    this.altViewEl.querySelectorAll("[data-alt-mode]").forEach(b => {
      b.addEventListener("click", () => this.setAltView(b.getAttribute("data-alt-mode")));
    });
    this.altViewEl.querySelector("#xl-kanban-col-sel")?.addEventListener("change", (e) => {
      this.state.kanbanGroupCol = Number(e.target.value);
      this.renderAltView();
    });
    this.altViewEl.querySelectorAll("[data-kb-move-row]").forEach(btn => {
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        const rr = Number(btn.getAttribute("data-kb-move-row"));
        const nextVal = btn.getAttribute("data-kb-to");
        this.setCellRaw(rr, groupCol, nextVal);
        showToast(`已将第 ${rr + 1} 行更新至「${nextVal}」`);
      });
    });
    this.altViewEl.querySelectorAll("[data-jump-row]").forEach(el => {
      el.addEventListener("click", () => {
        const rr = Number(el.getAttribute("data-jump-row"));
        this.setAltView("grid");
        this.selectSingleCell(rr, 0);
      });
    });
  },

  freezeToActiveCell() {
    const { r, c } = this.state.activeCell;
    const sheet = this.currentSheet();
    this.state.freezeHeader = r > 0;
    this.state.freezeFirstCol = c > 0;
    if (sheet) sheet.freeze = { row: r > 0 ? 1 : 0, col: c > 0 ? 1 : 0 };
    document.getElementById("excel-btn-freeze")?.classList.toggle("active", this.state.freezeHeader || this.state.freezeFirstCol);
    this.renderGrid();
    this.notifyChanged();
    showToast(`已按当前单元格 ${colIndexToLetter(c)}${r + 1} 设置窗格冻结（首行:${this.state.freezeHeader ? "冻" : "否"} · 首列:${this.state.freezeFirstCol ? "冻" : "否"}）`);
  },

  toggleSheetProtection() {
    const sheet = this.currentSheet();
    if (!sheet) return;
    sheet.protected = !sheet.protected;
    const btn = document.getElementById("excel-btn-protect-sheet");
    if (btn) {
      btn.classList.toggle("active", sheet.protected);
      btn.textContent = sheet.protected ? "🔒 工作表只读保护 (开)" : "工作表只读保护 (关)";
    }
    this.notifyChanged();
    showToast(sheet.protected ? `已开启工作表「${sheet.name}」只读保护，防误改公式与数据` : `已解除工作表「${sheet.name}」只读保护`);
  },

  notifyChanged() {
    if (this.onChangeCallback) this.onChangeCallback();
  }
};
