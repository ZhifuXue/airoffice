/* ==========================================================================
   AirOffice — World-Class Multi-Tab Core Helpers (tab_manager_helpers.js)
   Pure, testable helpers for:
   - Collapsible Color Tab Groups (Chrome / Edge / Brave pattern)
   - MRU (Most Recently Used) Tab Ordering & Smart Close Fallback (VS Code / JetBrains)
   - Duplicate-Name Disambiguation (VS Code / JetBrains parent-path / format suffix)
   - Tab Sorting (by type, title, MRU, group-preserving)
   - Rich Live Hover Preview Snippet Extraction (Chrome / Safari / Edge)
   - Side-by-Side Split Comparison HTML Renderer (WPS / VS Code / Obsidian)
   ========================================================================== */

export const TAB_GROUP_COLORS = [
  { id: "blue",    label: "钴蓝", hex: "#2f6fed" },
  { id: "emerald", label: "翡翠", hex: "#1b8a5a" },
  { id: "amber",   label: "琥珀", hex: "#c87a16" },
  { id: "rose",    label: "绯红", hex: "#d1495b" },
  { id: "violet",  label: "紫罗兰", hex: "#7c52d9" },
  { id: "teal",    label: "青碧", hex: "#0e8a9c" },
  { id: "gold",    label: "流金", hex: "#a98237" },
  { id: "slate",   label: "石墨", hex: "#5c6674" }
];

export const TAB_PIN_SVG = `<svg viewBox="0 0 14 14" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linecap="round" stroke-linejoin="round"><path d="M8.8 2.2l3 3-1.4 1.4-1-.2-2 2 .3 2.1-1.1 1.1-2.1-2.1-2.3 2.3"/><path d="M5.6 5.4l2-2-.2-1 1.4-1.4"/></svg>`;

function escHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

export function normalizeGroupColor(color) {
  const c = String(color || "").trim().toLowerCase();
  return TAB_GROUP_COLORS.some(x => x.id === c) ? c : "blue";
}

/**
 * Computes subtle disambiguation labels when 2+ open tabs share the same title.
 * Follows VS Code / JetBrains convention:
 *  - If paths differ, shows shortest unique parent folder segment (e.g. "2026/").
 *  - Otherwise if formats differ, shows uppercase format badge (e.g. "XLSX").
 *  - Otherwise shows compact index suffix ("#2").
 */
export function computeTabDisambiguationLabels(tabs = []) {
  const map = new Map();
  const byTitle = new Map();
  for (const t of tabs) {
    if (!t || !t.id) continue;
    const key = String(t.title || "").trim().toLowerCase();
    if (!byTitle.has(key)) byTitle.set(key, []);
    byTitle.get(key).push(t);
  }

  for (const [, group] of byTitle.entries()) {
    if (group.length < 2) continue;

    // Extract path segments excluding filename
    const segsById = new Map();
    for (const t of group) {
      const p = String(t.bound?.path || "").replace(/\\/g, "/");
      const parts = p ? p.split("/").filter(Boolean) : [];
      parts.pop(); // remove filename
      segsById.set(t.id, parts);
    }

    const usedPathLabels = new Map();
    let anyPath = false;
    for (const t of group) {
      const parts = segsById.get(t.id) || [];
      if (parts.length > 0) anyPath = true;
    }

    if (anyPath) {
      // Find shortest differing tail directory per tab
      for (const t of group) {
        const parts = segsById.get(t.id) || [];
        if (parts.length === 0) {
          usedPathLabels.set(t.id, (t.format || t.module || "草稿").toUpperCase());
          continue;
        }
        let chosen = parts[parts.length - 1];
        for (let depth = 1; depth <= Math.min(3, parts.length); depth++) {
          const cand = parts.slice(-depth).join("/");
          const clashes = group.some(other => {
            if (other.id === t.id) return false;
            const op = segsById.get(other.id) || [];
            return op.slice(-depth).join("/") === cand;
          });
          chosen = cand;
          if (!clashes) break;
        }
        usedPathLabels.set(t.id, `${chosen}/`);
      }
      for (const [id, lbl] of usedPathLabels.entries()) map.set(id, lbl);
    } else {
      // Disambiguate by format if formats differ, else numeric #1 / #2
      const fmtSet = new Set(group.map(t => String(t.format || t.module || "").toUpperCase()));
      if (fmtSet.size === group.length) {
        for (const t of group) map.set(t.id, String(t.format || t.module || "").toUpperCase());
      } else {
        group.forEach((t, i) => {
          const fmt = String(t.format || t.module || "").toUpperCase();
          map.set(t.id, fmtSet.size > 1 ? `${fmt} #${i + 1}` : `#${i + 1}`);
        });
      }
    }
  }
  return map;
}

/**
 * Maintains an MRU stack of tab IDs with active tab at index 0.
 */
export function touchMruTab(mruIds = [], tabId, existingTabIds = null) {
  const clean = Array.isArray(mruIds) ? mruIds.filter(id => id && id !== tabId) : [];
  if (tabId) clean.unshift(tabId);
  if (existingTabIds) {
    const valid = existingTabIds instanceof Set ? existingTabIds : new Set(existingTabIds);
    return clean.filter(id => valid.has(id));
  }
  return clean;
}

/**
 * Returns tabs sorted by MRU stack (most recently used first), appending any tabs not yet in MRU.
 */
export function getTabsInMruOrder(tabs = [], mruIds = []) {
  const byId = new Map(tabs.map(t => [t.id, t]));
  const result = [];
  const seen = new Set();
  for (const id of (mruIds || [])) {
    const t = byId.get(id);
    if (t && !seen.has(id)) {
      result.push(t);
      seen.add(id);
    }
  }
  const rest = tabs
    .filter(t => !seen.has(t.id))
    .sort((a, b) => (Number(b.lastActiveAt) || 0) - (Number(a.lastActiveAt) || 0));
  return [...result, ...rest];
}

/**
 * Normalizes tab array so:
 *  1) Pinned tabs are always clustered at the far left (and have groupId cleared).
 *  2) Tabs sharing the same groupId are clustered contiguously in the order the group first appears.
 */
export function normalizeTabOrderWithGroups(tabs = [], groups = []) {
  const validGroupIds = new Set((groups || []).map(g => g.id));
  const pinned = [];
  const unpinned = [];
  for (const t of tabs) {
    if (!t) continue;
    if (t.pinned) {
      t.groupId = "";
      pinned.push(t);
    } else {
      if (t.groupId && !validGroupIds.has(t.groupId)) t.groupId = "";
      unpinned.push(t);
    }
  }

  const orderedUnpinned = [];
  const emittedGroups = new Set();
  for (const t of unpinned) {
    if (!t.groupId) {
      orderedUnpinned.push(t);
      continue;
    }
    if (emittedGroups.has(t.groupId)) continue;
    emittedGroups.add(t.groupId);
    for (const member of unpinned) {
      if (member.groupId === t.groupId) orderedUnpinned.push(member);
    }
  }

  return [...pinned, ...orderedUnpinned];
}

/**
 * Sorts unpinned tabs by mode ("type" | "title" | "recent"), preserving pinned zone
 * and keeping groups cleanly clustered.
 */
export function sortTabsSmart(tabs = [], groups = [], mode = "type") {
  const pinned = tabs.filter(t => t.pinned);
  const unpinned = tabs.filter(t => !t.pinned);
  const typeWeight = { word: 1, excel: 2, ppt: 3, pdf: 4 };

  const cmp = (a, b) => {
    if (mode === "title") {
      return String(a.title || "").localeCompare(String(b.title || ""), "zh-Hans-CN", { numeric: true });
    }
    if (mode === "recent") {
      return (Number(b.lastActiveAt) || 0) - (Number(a.lastActiveAt) || 0);
    }
    // default: by module/type, then format, then title
    const wa = typeWeight[a.module] || 9;
    const wb = typeWeight[b.module] || 9;
    if (wa !== wb) return wa - wb;
    const fa = String(a.format || "").localeCompare(String(b.format || ""));
    if (fa !== 0) return fa;
    return String(a.title || "").localeCompare(String(b.title || ""), "zh-Hans-CN", { numeric: true });
  };

  unpinned.sort(cmp);
  return normalizeTabOrderWithGroups([...pinned, ...unpinned], groups);
}

/**
 * Formats relative access time for hover preview & recently closed list.
 */
export function formatRelativeTimeZh(ts, now = Date.now()) {
  const diffSec = Math.max(0, Math.floor((now - (Number(ts) || now)) / 1000));
  if (diffSec < 45) return "刚刚";
  const diffMin = Math.floor(diffSec / 60);
  if (diffMin < 60) return `${diffMin} 分钟前`;
  const diffHr = Math.floor(diffMin / 60);
  if (diffHr < 24) return `${diffHr} 小时前`;
  const diffDay = Math.floor(diffHr / 24);
  return `${diffDay} 天前`;
}

function stripHtmlToLines(html, maxLines = 4) {
  const text = String(html || "")
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<(br|\/p|\/div|\/h[1-6]|\/li|\/tr)[^>]*>/gi, "\n")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'");
  return text
    .split(/\r?\n/)
    .map(l => l.replace(/\s+/g, " ").trim())
    .filter(Boolean)
    .slice(0, maxLines);
}

function excelColName(c) {
  let n = c;
  let out = "";
  while (n >= 0) {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  }
  return out;
}

/**
 * Extracts a structured live preview payload for the Tab Hover Preview Card.
 * Works purely from a tab object (and its snapshot) with zero DOM mutation.
 */
export function extractTabHoverPreviewData(tab) {
  if (!tab) return { summary: "", lines: [], miniTable: null, stats: "" };
  const snap = tab.snapshot;
  if (!snap) {
    return {
      summary: tab.bound?.path ? "已绑定本地文件" : "空白文档草稿",
      lines: [],
      miniTable: null,
      stats: ""
    };
  }

  if (tab.module === "excel") {
    if (snap.largeSheet?.totalRows) {
      const rowsCnt = Number(snap.largeSheet.totalRows) || 0;
      const colsCnt = Number(snap.largeSheet.totalCols) || 0;
      return {
        summary: `百万行流式数据表`,
        lines: [`${rowsCnt.toLocaleString()} 行 × ${colsCnt} 列 · 零内存溢出流式引擎`],
        miniTable: null,
        stats: `${rowsCnt.toLocaleString()} 行`
      };
    }
    const sheets = snap.state?.sheets || [];
    const rawSheetIdx = snap.state?.activeSheetIdx ?? snap.state?.activeSheet ?? 0;
    const activeIdx = Math.max(0, Math.min(sheets.length - 1, Number(rawSheetIdx) || 0));
    const sh = sheets[activeIdx];
    if (!sh) return { summary: "空工作簿", lines: [], miniTable: null, stats: "" };

    const sheetMeta = `${sh.name || "Sheet1"} · 共 ${sheets.length} 个工作表`;
    if (sh.isBig) {
      return {
        summary: sheetMeta,
        lines: [`百万行流式数据表 · ${(sh.rowCount || 0).toLocaleString()} 行 × ${sh.colCount || 0} 列`],
        miniTable: null,
        stats: `${(sh.rowCount || 0).toLocaleString()} 行`
      };
    }

    const cells = sh.cells || {};
    let maxR = -1;
    let maxC = -1;
    let nonEmpty = 0;
    const readCellDisplay = (cell) => {
      if (!cell) return "";
      if (cell.val !== undefined && cell.val !== null && cell.val !== "") return String(cell.val);
      if (cell.v !== undefined && cell.v !== null && cell.v !== "") return String(cell.v);
      return String(cell.raw ?? "");
    };
    for (const key of Object.keys(cells)) {
      const m = /^(\d+),(\d+)$/.exec(key);
      if (!m) continue;
      const r = Number(m[1]);
      const c = Number(m[2]);
      const v = readCellDisplay(cells[key]);
      if (v.trim() !== "") {
        nonEmpty++;
        if (r > maxR) maxR = r;
        if (c > maxC) maxC = c;
      }
    }
    if (nonEmpty === 0) {
      return { summary: sheetMeta, lines: ["当前工作表暂无数据"], miniTable: null, stats: "0 单元格" };
    }
    const rowsToShow = Math.min(4, maxR + 1);
    const colsToShow = Math.min(4, maxC + 1);
    const headers = [];
    for (let c = 0; c < colsToShow; c++) headers.push(excelColName(c));
    const rows = [];
    for (let r = 0; r < rowsToShow; r++) {
      const rowVals = [];
      for (let c = 0; c < colsToShow; c++) {
        const raw = readCellDisplay(cells[`${r},${c}`]);
        rowVals.push(raw.length > 18 ? `${raw.slice(0, 17)}…` : raw);
      }
      rows.push(rowVals);
    }
    return {
      summary: sheetMeta,
      lines: [],
      miniTable: { headers, rows },
      stats: `${nonEmpty} 个有效单元格`
    };
  }

  if (tab.module === "ppt") {
    const slides = snap.state?.slides || [];
    const rawSlideIdx = snap.state?.activeSlideIdx ?? snap.state?.activeIndex ?? 0;
    const idx = Math.max(0, Math.min(slides.length - 1, Number(rawSlideIdx) || 0));
    const cur = slides[idx];
    const texts = [];
    if (cur?.elements) {
      for (const el of cur.elements) {
        let txt = String(el?.text || el?.html || el?.title || "").replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
        if (!txt && el?.type === "table" && Array.isArray(el.rows) && el.rows[0]) {
          txt = `[表格] ${el.rows[0].join(" · ")}`;
        } else if (!txt && el?.type === "chart") {
          txt = `[图表] ${(el.labels || []).join(" / ")}`;
        } else if (!txt && el?.type === "codecard" && el.code) {
          txt = `[代码] ${String(el.code).split("\n")[0] || ""}`;
        }
        if (txt) texts.push(txt.length > 64 ? `${txt.slice(0, 63)}…` : txt);
        if (texts.length >= 3) break;
      }
    }
    return {
      summary: `第 ${idx + 1} / ${Math.max(1, slides.length)} 页幻灯片`,
      lines: texts.length ? texts : ["空白画布幻灯片"],
      miniTable: null,
      stats: `${slides.length} 页`
    };
  }

  if (tab.module === "pdf") {
    const pages = snap.state?.pages || [];
    const activeIdx = Math.max(0, Math.min(pages.length - 1, Number(snap.state?.activePageIdx) || 0));
    const curPage = pages[activeIdx] || pages[0];
    const lines = [];
    if (curPage?.title) {
      const t = String(curPage.title).trim();
      if (t) lines.push(t.length > 68 ? `${t.slice(0, 67)}…` : t);
    }
    if (Array.isArray(curPage?.textLines) && curPage.textLines.length) {
      for (const l of curPage.textLines) {
        const s = String(l || "").replace(/\s+/g, " ").trim();
        if (s) lines.push(s.length > 68 ? `${s.slice(0, 67)}…` : s);
        if (lines.length >= 4) break;
      }
    } else if (curPage?.textItems?.length) {
      const joined = curPage.textItems.map(it => it.str || "").join(" ").replace(/\s+/g, " ").trim();
      if (joined) lines.push(joined.length > 140 ? `${joined.slice(0, 139)}…` : joined);
    } else if (curPage?.lines?.length) {
      for (const l of curPage.lines.slice(0, 3)) {
        const s = String(l.text || "").trim();
        if (s) lines.push(s.length > 68 ? `${s.slice(0, 67)}…` : s);
      }
    }
    const annotCnt = pages.reduce((acc, p) => acc + (p?.annotations?.length || 0) + (p?.inkStrokes?.length || 0), 0);
    return {
      summary: `PDF 版式文档 · 共 ${Math.max(1, pages.length)} 页`,
      lines: lines.length ? lines : ["点击查看或原地编辑 PDF 页面"],
      miniTable: null,
      stats: annotCnt > 0 ? `${Math.max(1, pages.length)} 页 · ${annotCnt} 批注` : `${Math.max(1, pages.length)} 页`
    };
  }

  // Word / Markdown / JSON / SQL / Config
  const bigMeta = snap._bigText || snap.bigText;
  if (bigMeta?.totalLines) {
    return {
      summary: `大文件流式预览 · ${(bigMeta.totalLines || 0).toLocaleString()} 行`,
      lines: (bigMeta.sampleLines || []).slice(0, 4),
      miniTable: null,
      stats: `${(bigMeta.totalLines || 0).toLocaleString()} 行`
    };
  }
  const mode = snap.state?.mode || "wysiwyg";
  if (mode === "json") {
    const raw = String(snap.state?.jsonSource ?? snap.jsonRaw ?? snap.state?.jsonRaw ?? snap.mdValue ?? "");
    const lines = raw.split(/\r?\n/).map(l => l.trimEnd()).filter(Boolean).slice(0, 4).map(l => l.length > 72 ? `${l.slice(0, 71)}…` : l);
    return {
      summary: `${String(snap.state?.structuredKind || tab.format || "JSON").toUpperCase()} 结构化视图`,
      lines: lines.length ? lines : ["空结构化文件"],
      miniTable: null,
      stats: `${raw.length.toLocaleString()} 字符`
    };
  }
  if (mode === "split-md" || mode === "raw-md") {
    const md = String(snap.mdValue ?? snap.mdRaw ?? snap.state?.mdSource ?? "");
    const lines = md.split(/\r?\n/).map(l => l.trim()).filter(Boolean).slice(0, 4).map(l => l.length > 72 ? `${l.slice(0, 71)}…` : l);
    return {
      summary: "Markdown 实时排版视图",
      lines: lines.length ? lines : ["空白 Markdown 文档"],
      miniTable: null,
      stats: `${md.length.toLocaleString()} 字符`
    };
  }
  const html = String(snap.html ?? snap.editorHtml ?? "");
  const lines = stripHtmlToLines(html, 4).map(l => l.length > 72 ? `${l.slice(0, 71)}…` : l);
  const plainLen = stripHtmlToLines(html, 9999).join("").length;
  return {
    summary: "富文本排版文档",
    lines: lines.length ? lines : ["空白文档"],
    miniTable: null,
    stats: `${plainLen.toLocaleString()} 字`
  };
}

function isSafePreviewImgUrl(url) {
  const s = String(url || "").trim();
  if (!s) return false;
  return /^data:image\/[a-z0-9.+-]+;base64,/i.test(s) || /^blob:/i.test(s) || /^https?:\/\//i.test(s);
}

function sanitizeSplitRichHtml(rawHtml) {
  return String(rawHtml || "")
    .replace(/<(script|iframe|object|embed|applet|meta|base|link|form)\b[\s\S]*?<\/\1>/gi, "")
    .replace(/<(script|iframe|object|embed|applet|meta|base|link|form)\b[^>]*\/?>/gi, "")
    .replace(/\son[a-z0-9_-]+\s*=\s*(?:"[^"]*"|'[^']*'|`[^`]*`|[^\s>]+)/gi, "")
    .replace(/\s(href|src|xlink:href|action|formaction)\s*=\s*(?:"\s*(?:javascript|vbscript|data:text\/html)[^"]*"|'\s*(?:javascript|vbscript|data:text\/html)[^']*'|`\s*(?:javascript|vbscript|data:text\/html)[^`]*`|(?:javascript|vbscript|data:text\/html)[^\s>]*)/gi, "")
    .replace(/style\s*=\s*("[^"]*"|'[^']*')/gi, (full, quoted) => {
      if (/expression\s*\(|javascript\s*:/i.test(quoted)) return "";
      return full;
    });
}

/**
 * Renders a faithful, read-only, text-selectable comparison preview of ANY open tab
 * for the Side-by-Side Split View companion pane.
 */
export function renderSplitPaneContentHtml(tab, { sheetIndex = null, slideIndex = null } = {}) {
  if (!tab) {
    return `<div class="tab-split-empty">请选择一个已打开的页签进行左右对照</div>`;
  }
  const snap = tab.snapshot;
  if (!snap) {
    return `<div class="tab-split-empty">「${escHtml(tab.title)}」尚未加载预览快照，可点击“交换左右”打开</div>`;
  }

  // 1. Excel Split View (Interactive sheet tabs + scrollable formatted grid)
  if (tab.module === "excel") {
    if (snap.largeSheet?.totalRows) {
      return `<div class="tab-split-empty"><strong>${escHtml(snap.largeSheet.filename || tab.title)}</strong><br/>百万行流式数据表（${(snap.largeSheet.totalRows || 0).toLocaleString()} 行 × ${snap.largeSheet.totalCols || 0} 列）<br/><span style="font-size:11.5px;opacity:0.75;">点击右上角“交换左右”可在主表格中流式翻页与 SQL 查询</span></div>`;
    }
    const sheets = snap.state?.sheets || [];
    if (sheets.length === 0) {
      return `<div class="tab-split-empty">该工作簿暂无工作表</div>`;
    }
    const rawSheetIdx = snap.state?.activeSheetIdx ?? snap.state?.activeSheet ?? 0;
    const activeIdx = sheetIndex !== null
      ? Math.max(0, Math.min(sheets.length - 1, Number(sheetIndex) || 0))
      : Math.max(0, Math.min(sheets.length - 1, Number(rawSheetIdx) || 0));
    const sh = sheets[activeIdx];

    const sheetBar = sheets.length > 1
      ? `<div class="split-sheet-tabs">${sheets.map((s, i) => `<button type="button" class="split-sheet-tab ${i === activeIdx ? "active" : ""}" data-split-sheet="${i}">${escHtml(s.name || `Sheet${i + 1}`)}</button>`).join("")}</div>`
      : "";

    if (sh.isBig) {
      return `${sheetBar}<div class="tab-split-empty"><strong>${escHtml(sh.name || "Sheet1")}</strong><br/>百万行流式数据表（${(sh.rowCount || 0).toLocaleString()} 行 × ${sh.colCount || 0} 列）<br/><span style="font-size:11.5px;opacity:0.75;">点击右上角“交换左右”可在主表格中流式翻页与 SQL 查询</span></div>`;
    }

    const cells = sh.cells || {};
    let maxR = 14;
    let maxC = 6;
    for (const key of Object.keys(cells)) {
      const m = /^(\d+),(\d+)$/.exec(key);
      if (!m) continue;
      const r = Number(m[1]);
      const c = Number(m[2]);
      if (r > maxR) maxR = r;
      if (c > maxC) maxC = c;
    }
    const rowLimit = Math.min(200, maxR + 1);
    const colLimit = Math.min(26, maxC + 1);

    let thead = `<tr><th class="split-row-num">#</th>`;
    for (let c = 0; c < colLimit; c++) thead += `<th>${excelColName(c)}</th>`;
    thead += `</tr>`;

    const rowsHtml = [];
    for (let r = 0; r < rowLimit; r++) {
      let tr = `<tr><td class="split-row-num">${r + 1}</td>`;
      for (let c = 0; c < colLimit; c++) {
        const cell = cells[`${r},${c}`];
        const val = cell?.val !== undefined && cell?.val !== ""
          ? String(cell.val)
          : (cell?.v !== undefined && cell?.v !== "" ? String(cell.v) : String(cell?.raw ?? ""));
        const st = [];
        if (cell?.bold || cell?.style?.bold) st.push("font-weight:700");
        if (cell?.italic || cell?.style?.italic) st.push("font-style:italic");
        const fg = cell?.color || cell?.style?.color;
        const bg = cell?.bg || cell?.style?.bg;
        const al = cell?.align || cell?.style?.align;
        if (fg) st.push(`color:${fg}`);
        if (bg) st.push(`background:${bg}`);
        if (al) st.push(`text-align:${al}`);
        tr += `<td${st.length ? ` style="${escHtml(st.join(";"))}"` : ""}>${escHtml(val)}</td>`;
      }
      tr += `</tr>`;
      rowsHtml.push(tr);
    }

    const truncNote = (maxR + 1 > rowLimit || maxC + 1 > colLimit)
      ? `<div class="split-trunc-note">对照视图已渲染前 ${rowLimit} 行 × ${colLimit} 列，点击“交换左右”可完整编辑全部数据</div>`
      : "";

    return `
      ${sheetBar}
      <div class="split-excel-wrap">
        <table class="split-excel-table">
          <thead>${thead}</thead>
          <tbody>${rowsHtml.join("")}</tbody>
        </table>
        ${truncNote}
      </div>
    `;
  }

  // 2. PPT Split View (Interactive slide pager)
  if (tab.module === "ppt") {
    const slides = snap.state?.slides || [];
    if (slides.length === 0) return `<div class="tab-split-empty">该演示文稿暂无幻灯片</div>`;
    const rawSlideIdx = snap.state?.activeSlideIdx ?? snap.state?.activeIndex ?? 0;
    const idx = slideIndex !== null
      ? Math.max(0, Math.min(slides.length - 1, Number(slideIndex) || 0))
      : Math.max(0, Math.min(slides.length - 1, Number(rawSlideIdx) || 0));
    const slide = slides[idx];
    const bg = slide?.bg || "#ffffff";
    const items = (slide?.elements || []).map(el => {
      const imgSrc = el?.imgUrl || el?.src || "";
      if (el?.type === "image" && isSafePreviewImgUrl(imgSrc)) {
        return `<div class="split-ppt-item"><img src="${escHtml(imgSrc)}" alt="" style="max-width:100%;max-height:180px;border-radius:6px;" /></div>`;
      }
      if (el?.type === "table" && Array.isArray(el.rows) && el.rows.length > 0) {
        const tblRows = el.rows.slice(0, 12).map((row, ri) =>
          `<tr>${(row || []).map(cell => ri === 0 ? `<th>${escHtml(cell)}</th>` : `<td>${escHtml(cell)}</td>`).join("")}</tr>`
        ).join("");
        return `<div class="split-ppt-item"><table class="split-excel-table" style="margin:4px 0;">${tblRows}</table></div>`;
      }
      if (el?.type === "chart") {
        const pairs = (el.labels || []).map((lb, ci) => `${lb}: ${(el.values || [])[ci] ?? 0}`).join(" · ");
        return `<div class="split-ppt-item"><strong>${escHtml(el.title || "数据图表")}</strong><div style="font-size:12px;opacity:.82;margin-top:2px;">${escHtml(pairs)}</div></div>`;
      }
      const txt = String(el?.text || el?.html || el?.code || el?.title || "").replace(/<[^>]+>/g, " ").trim();
      if (!txt) return "";
      const isTitle = Number(el?.fontSize || 16) >= 24 || el?.type === "heading";
      return `<div class="split-ppt-item ${isTitle ? "is-title" : ""}" style="${el?.color ? `color:${escHtml(el.color)};` : ""}">${escHtml(txt)}</div>`;
    }).filter(Boolean).join("");

    return `
      <div class="split-ppt-wrap">
        <div class="split-ppt-nav">
          <button type="button" class="btn btn-sm" data-split-slide="${Math.max(0, idx - 1)}" ${idx === 0 ? "disabled" : ""}>← 上一页</button>
          <span class="split-ppt-counter">第 ${idx + 1} / ${slides.length} 页</span>
          <button type="button" class="btn btn-sm" data-split-slide="${Math.min(slides.length - 1, idx + 1)}" ${idx >= slides.length - 1 ? "disabled" : ""}>下一页 →</button>
        </div>
        <div class="split-ppt-card" style="background:${escHtml(bg)};">
          ${items || `<div class="split-ppt-empty-slide">空白幻灯片</div>`}
        </div>
        ${slide?.notes ? `<div class="split-ppt-notes"><strong>演讲备注：</strong>${escHtml(slide.notes)}</div>` : ""}
      </div>
    `;
  }

  // 3. PDF Split View
  if (tab.module === "pdf") {
    const pages = snap.state?.pages || [];
    if (pages.length === 0) return `<div class="tab-split-empty">PDF 暂无页面</div>`;
    const rendered = pages.slice(0, 30).map((pg, i) => {
      if (pg.imgDataUrl && isSafePreviewImgUrl(pg.imgDataUrl)) {
        return `<div class="split-pdf-page"><div class="split-pdf-page-num">第 ${i + 1} 页</div><img src="${escHtml(pg.imgDataUrl)}" alt="PDF 第 ${i + 1} 页" /></div>`;
      }
      const titleHtml = pg.title ? `<h4 style="margin:0 0 8px;font-size:15px;">${escHtml(pg.title)}</h4>` : "";
      const textLinesHtml = Array.isArray(pg.textLines) && pg.textLines.length
        ? pg.textLines.map(l => `<p>${escHtml(l || "")}</p>`).join("")
        : (pg.lines || []).map(l => `<p>${escHtml(l.text || "")}</p>`).join("");
      const textItems = !textLinesHtml && pg.textItems?.length
        ? `<p>${escHtml(pg.textItems.map(it => it.str || "").join(" "))}</p>`
        : "";
      const annotPills = Array.isArray(pg.annotations) && pg.annotations.length
        ? `<div style="margin-top:8px;padding-top:6px;border-top:1px dashed var(--border-subtle);font-size:11.5px;color:var(--ink-secondary);">批注/签章 (${pg.annotations.length})：${pg.annotations.map(a => escHtml(a.title || a.text || a.type)).join(" · ")}</div>`
        : "";
      return `<div class="split-pdf-page text-only"><div class="split-pdf-page-num">第 ${i + 1} 页${pg.rotation ? ` · ${pg.rotation}°` : ""}</div>${titleHtml}${textLinesHtml || textItems || "<p style='opacity:.5'>(空白页)</p>"}${annotPills}</div>`;
    }).join("");
    return `<div class="split-pdf-wrap">${rendered}</div>`;
  }

  // 4. Word / Markdown / JSON / SQL / Config Split View
  const bigMeta = snap._bigText || snap.bigText;
  if (bigMeta?.totalLines) {
    const sample = (bigMeta.sampleLines || []).join("\n");
    return `<pre class="split-code-view"><code>${escHtml(sample || `大文件流式预览（共 ${(bigMeta.totalLines || 0).toLocaleString()} 行）`)}</code></pre>`;
  }
  const mode = snap.state?.mode || "wysiwyg";
  if (mode === "json") {
    const raw = String(snap.state?.jsonSource ?? snap.jsonRaw ?? snap.state?.jsonRaw ?? snap.mdValue ?? "");
    const shown = raw.length > 60000 ? `${raw.slice(0, 60000)}\n\n... (对照预览截断前 60,000 字符，点击“交换左右”查看全部)` : raw;
    return `<pre class="split-code-view"><code>${escHtml(shown)}</code></pre>`;
  }
  if (mode === "raw-md") {
    const raw = String(snap.mdValue ?? snap.mdRaw ?? snap.state?.mdSource ?? "");
    return `<pre class="split-code-view"><code>${escHtml(raw)}</code></pre>`;
  }
  // Rich Word / Split-MD rendered paper
  const rawHtml = String(snap.html ?? snap.editorHtml ?? "");
  const safeHtml = sanitizeSplitRichHtml(rawHtml);
  if (!safeHtml.trim() && (mode === "split-md") && (snap.mdValue || snap.state?.mdSource)) {
    return `<pre class="split-code-view"><code>${escHtml(String(snap.mdValue || snap.state?.mdSource || ""))}</code></pre>`;
  }
  return `
    <div class="split-word-paper">
      ${safeHtml || "<p style='color:var(--ink-tertiary);'>空白文档</p>"}
    </div>
  `;
}
