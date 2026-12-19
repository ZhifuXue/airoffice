/* ==========================================================================
   Plume Studio (轻羽) — Universal Zero-Install Single-File HTML Bundler
   Inlines CSS, SVG icon, and ES modules into ONE standalone offline .html!
   ========================================================================== */

import fs from "node:fs";
import path from "node:path";

const ROOT = path.resolve(import.meta.dirname, "../..");
const WEB = path.join(ROOT, "web");
const OUT_PATH = process.argv[2] || path.join(ROOT, "dist/installers/Plume-Studio-1.0.0-Universal-Offline-SingleFile.html");

const cssFiles = [
  "styles/tokens.css",
  "styles/layout.css",
  "styles/studios.css"
];

const jsOrder = [
  "js/core/ooxml_common.js",
  "js/core/sql.js",
  "js/core/ooxml_word.js",
  "js/core/ooxml_excel.js",
  "js/core/ooxml_ppt.js",
  "js/core/codecs.js",
  "js/core/formats.js",
  "js/core/vault.js",
  "js/templates/gallery.js",
  "js/modules/word.js",
  "js/modules/excel.js",
  "js/modules/ppt.js",
  "js/modules/pdf.js",
  "js/app.js"
];

const combinedCss = cssFiles.map(f => fs.readFileSync(path.join(WEB, f), "utf8")).join("\n\n");

// Strip ES module import/export keywords so all modules execute cleanly inside a single IIFE!
const combinedJs = "(function(){\n'use strict';\n" + jsOrder.map(f => {
  let code = fs.readFileSync(path.join(WEB, f), "utf8");
  code = code.replace(/^\s*import\s+[\s\S]*?from\s+["'][^"']+["'];?\s*$/gm, "");
  code = code.replace(/^\s*export\s*\{[\s\S]*?\}(?:\s*from\s*["'][^"']+["'])?;?\s*$/gm, "");
  code = code.replace(/^\s*export\s+(async\s+function|function|const|let|class)\b/gm, "$1");
  return `/* --- ${f} --- */\n` + code;
}).join("\n\n") + "\n})();";

const iconSvg = fs.readFileSync(path.join(WEB, "assets/icon.svg"), "utf8");
const iconDataUri = "data:image/svg+xml;base64," + Buffer.from(iconSvg).toString("base64");

let html = fs.readFileSync(path.join(WEB, "index.html"), "utf8");
html = html.replace(/<link rel="icon"[^>]*>/, () => `<link rel="icon" type="image/svg+xml" href="${iconDataUri}" />`);
html = html.replace(/<link rel="manifest"[^>]*>\s*/, "");
html = html.replace(
  /<link rel="stylesheet" href="\.\/styles\/tokens\.css" \/>\s*<link rel="stylesheet" href="\.\/styles\/layout\.css" \/>\s*<link rel="stylesheet" href="\.\/styles\/studios\.css" \/>/,
  () => `<style>\n${combinedCss}\n</style>`
);
html = html.replace(
  /<script type="module" src="\.\/js\/app\.js"><\/script>/,
  () => `<script>\n${combinedJs}\n</script>`
);

fs.mkdirSync(path.dirname(OUT_PATH), { recursive: true });
fs.writeFileSync(OUT_PATH, html, "utf8");
console.log(`[SingleFile] Built ${OUT_PATH} (${(Buffer.byteLength(html) / 1024).toFixed(1)} KB)`);
