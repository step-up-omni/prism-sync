// Prism Sync · formatting fingerprint: resolves every cell's style to app-independent values (RGB colours after theme/tint,
// font, number format code, alignment, borders) so manual formatting can be detected across Excel / LibreOffice re-saves.
import { decodeXml, splitAddr, addr, normFormula } from "./xlsx.js";
const attr = (tag, name) => { const m = tag.match(new RegExp("\\s" + name + '="([^"]*)"')); return m ? decodeXml(m[1]) : null; };
const IDX = ["000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF","000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF","800000","008000","000080","808000","800080","008080","C0C0C0","808080","9999FF","993366","FFFFCC","CCFFFF","660066","FF8080","0066CC","CCCCFF","000080","FF00FF","FFFF00","00FFFF","800080","800000","008080","0000FF","00CCFF","CCFFFF","CCFFCC","FFFF99","99CCFF","FF99CC","CC99FF","FFCC99","3366FF","33CCCC","99CC00","FFCC00","FF9900","FF6600","666699","969696","003366","339966","003300","333300","993300","993366","333399","333333"];
const BUILTIN_FMT = { 0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??", 14: "m/d/yyyy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yyyy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@" };
const normFmt = (s) => (s || "General").replace(/\\(.)/g, "$1").replace(/"([^"]*)"/g, "$1").replace(/;+$/, "").toUpperCase() === "GENERAL" ? "General" : (s || "").replace(/\\(.)/g, "$1").replace(/"([^"]*)"/g, "$1");
function tint(hex, t) { if (!t) return hex; let [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0, l = (mx + mn) / 2; const d = mx - mn;
  if (d) { s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  const f = (p, q, x) => { if (x < 0) x += 1; if (x > 1) x -= 1; return x < 1 / 6 ? p + (q - p) * 6 * x : x < 1 / 2 ? q : x < 2 / 3 ? p + (q - p) * (2 / 3 - x) * 6 : p; };
  let R, G, B; if (!s) R = G = B = l; else { const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; R = f(p, q, h + 1 / 3); G = f(p, q, h); B = f(p, q, h - 1 / 3); }
  return [R, G, B].map((v) => Math.round(v * 255).toString(16).padStart(2, "0")).join("").toUpperCase(); }
export async function loadStyles(book) {
  const x = (await book.text("xl/styles.xml")) || ""; const th = (await book.text("xl/theme/theme1.xml")) || "";
  const scheme = {}; const cs = th.match(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/); if (cs) for (const m of cs[0].matchAll(/<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>([\s\S]*?)<\/a:\1>/g)) { const v = m[2].match(/lastClr="([0-9A-Fa-f]{6})"|val="([0-9A-Fa-f]{6})"/); scheme[m[1]] = v ? (v[1] || v[2]).toUpperCase() : "000000"; }
  const themeIdx = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
  const color = (el) => { if (!el) return "auto"; const rgb = attr(el, "rgb"), th = attr(el, "theme"), ix = attr(el, "indexed"), t = +(attr(el, "tint") || 0);
    if (rgb) return tint(rgb.slice(-6).toUpperCase(), t); if (th != null) return tint(scheme[themeIdx[+th]] || "000000", t); if (ix != null) return +ix >= 64 ? "auto" : tint(IDX[+ix], t); return "auto"; };
  const sect = (name) => (x.match(new RegExp(`<${name}\\b[^>]*>([\\s\\S]*?)</${name}>`)) || [, ""])[1];
  const numFmts = {}; for (const m of x.matchAll(/<numFmt\b[^>]*\/?>/g)) numFmts[attr(m[0], "numFmtId")] = attr(m[0], "formatCode");
  const bool = (blk, tag) => { const m = blk.match(new RegExp(`<${tag}\\b([^>]*)\\/?>`)); if (!m) return 0; const v = attr(m[0], "val"); return v == null || v === "1" || v === "true" ? 1 : 0; };
  const fonts = [...sect("fonts").matchAll(/<font\b[^>]*?(?:\/>|>([\s\S]*?)<\/font>)/g)].map((m) => { const b = m[1] || ""; const u = b.match(/<u\b[^>]*\/?>/);
    return { name: (attr((b.match(/<name\b[^>]*\/?>/) || [""])[0], "val") || "").toLowerCase(), sz: +(attr((b.match(/<sz\b[^>]*\/?>/) || [""])[0], "val") || 11),
      b: bool(b, "b"), i: bool(b, "i"), s: bool(b, "strike"), u: u ? attr(u[0], "val") || "single" : "none", color: color((b.match(/<color\b[^>]*\/?>/) || [null])[0]) }; });
  const fills = [...sect("fills").matchAll(/<fill\b[^>]*?(?:\/>|>([\s\S]*?)<\/fill>)/g)].map((m) => { const b = m[1] || ""; if (/<gradientFill/.test(b)) return "gradient";
    const pf = b.match(/<patternFill\b[^>]*?(?:\/>|>[\s\S]*?<\/patternFill>)/); const pt = pf ? attr(pf[0], "patternType") || (/<fgColor/.test(pf[0]) ? "solid" : "none") : "none";
    if (pt === "none") return "none"; return pt + ":" + color((pf[0].match(/<fgColor\b[^>]*\/?>/) || [null])[0]); });
  const borders = [...sect("borders").matchAll(/<border\b[^>]*?(?:\/>|>([\s\S]*?)<\/border>)/g)].map((m) => { const b = m[1] || "";
    return ["left", "right", "top", "bottom"].map((side) => { const s = b.match(new RegExp(`<${side}\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/${side}>)`)); const st = s ? attr("<x" + s[1] + ">", "style") : null;
      return st && st !== "none" ? st + ":" + color(((s[2] || "").match(/<color\b[^>]*\/?>/) || [null])[0]) : "none"; }).join(","); });
  const xfs = [...sect("cellXfs").matchAll(/<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g)].map((m) => { const h = "<xf" + m[1] + ">", al = ((m[2] || "").match(/<alignment\b[^>]*\/?>/) || [""])[0];
    const nid = attr(h, "numFmtId") || "0"; const f = fonts[+(attr(h, "fontId") || 0)] || fonts[0] || {};
    return { fill: fills[+(attr(h, "fillId") || 0)] || "none", font: `${f.name}|${f.sz}|${f.b}${f.i}${f.s}|${f.u}|${f.color}`, fontColor: f.color, num: normFmt(numFmts[nid] ?? BUILTIN_FMT[nid] ?? "General"),
      align: `${attr(al, "horizontal") || "general"}|${attr(al, "vertical") || "bottom"}|${attr(al, "wrapText") === "1" || attr(al, "wrapText") === "true" ? 1 : 0}|${attr(al, "textRotation") || 0}|${attr(al, "indent") || 0}`,
      border: borders[+(attr(h, "borderId") || 0)] || "none,none,none,none" }; });
  return { xfs, sig: (s) => xfs[s == null ? 0 : +s] || xfs[0] };
}
// a range list in any order ("B2 A1:A3" ≡ "A1:A3 B2"): Excel and LibreOffice reorder sqref lists when saving
const normSq = (sq) => String(sq || "").trim().split(/\s+/).filter(Boolean).sort().join(" ");
export const DIMS = ["fill", "font", "num", "align", "border"];
export const DIM_AR = { fill: "لون/نقش الخلفية", font: "الخط (اللون أو النمط أو الحجم)", num: "تنسيق الأرقام", align: "المحاذاة/التفاف النص", border: "الحدود" };
// layout of a sheet: column widths / hidden, custom row heights / hidden rows, merges, conditional formats, validations
export function sheetLayout(sh, st) {
  const cols = {}; const cx = sh.xml.match(/<cols>([\s\S]*?)<\/cols>/); if (cx) for (const m of cx[1].matchAll(/<col\b[^>]*\/?>/g)) { const a = +attr(m[0], "min"), b = +attr(m[0], "max");
    for (let c = a; c <= Math.min(b, a + 300); c++) cols[c] = { w: +(+attr(m[0], "width") || 0).toFixed(1), h: attr(m[0], "hidden") === "1" || attr(m[0], "hidden") === "true" ? 1 : 0, s: attr(m[0], "style") }; }
  const rows = {}; for (const [r, row] of sh.rows) { const hid = /\shidden="(1|true)"/.test(row.open), ch = /\scustomHeight="(1|true)"/.test(row.open); const ht = row.open.match(/\sht="([\d.]+)"/);
    const cf = /\scustomFormat="(1|true)"/.test(row.open) ? (row.open.match(/\ss="(\d+)"/) || [])[1] : null;
    if (hid || ch || cf) rows[r] = { h: hid ? 1 : 0, ht: ch && ht ? +(+ht[1]).toFixed(1) : null, s: cf }; }
  const cfs = []; for (const m of sh.xml.matchAll(/<conditionalFormatting\b([^>]*)>([\s\S]*?)<\/conditionalFormatting>/g)) { const sq = attr("<x" + m[1] + ">", "sqref");
    for (const r of m[2].matchAll(/<cfRule\b([^>]*)>([\s\S]*?)<\/cfRule>|<cfRule\b([^>]*)\/>/g)) { const h = "<x" + (r[1] || r[3]) + ">";
      const fs = [...(r[2] || "").matchAll(/<formula>([\s\S]*?)<\/formula>/g)].map((f) => normFormula(decodeXml(f[1]))).join("¦");
      cfs.push(`${normSq(sq)}|${attr(h, "type")}|${attr(h, "operator") || ""}|${fs}`); } }
  // Excel 2010+ moves rules that reference other sheets into <extLst><x14:conditionalFormatting> when it saves the file;
  // they are the same rules (an Excel re-save must not read as "52 rules deleted"). Data bars / icon sets keep their main
  // rule and only add display details there, so those are not counted twice.
  for (const m of sh.xml.matchAll(/<x14:conditionalFormatting\b[^>]*>([\s\S]*?)<\/x14:conditionalFormatting>/g)) { const sq = (m[1].match(/<xm:sqref>([^<]*)<\/xm:sqref>/) || [])[1] || "";
    for (const r of m[1].matchAll(/<x14:cfRule\b([^>]*)>([\s\S]*?)<\/x14:cfRule>/g)) { const h = "<x" + r[1] + ">"; const ty = attr(h, "type"); if (ty === "dataBar" || ty === "iconSet") continue;
      const fs = [...r[2].matchAll(/<xm:f>([\s\S]*?)<\/xm:f>/g)].map((f) => normFormula(decodeXml(f[1]))).join("¦");
      cfs.push(`${normSq(sq)}|${ty}|${attr(h, "operator") || ""}|${fs}`); } }
  const dvs = sh.validations.map((d) => `${normSq(d.sqref)}|${d.type}|${normFormula(d.formula1 || "")}`);
  return { cols, rows, merges: [...sh.merges].sort(), cfs: cfs.sort(), dvs: dvs.sort() };
}
