// Prism Sync · manual-formatting detection (cell styles + sheet layout) against the pristine version profile.
import { splitAddr, addr, colLet, parseRange } from "./xlsx.js";
import { loadStyles, sheetLayout, DIMS, DIM_AR } from "./styles.js";
import { compress } from "./zones.js";
const effective = (sh, st, layout, r, c) => { const cell = sh.cells.get(addr(r, c)); if (cell) return st.sig(cell.s);
  const rs = layout.rows[r]?.s; if (rs != null) return st.sig(rs); const cs = layout.cols[c]?.s; return st.sig(cs != null ? cs : 0); };
export async function buildFormatProfile(book, sheetNames) {
  const st = await loadStyles(book); const table = [], idx = new Map(); const ix = (sig) => { const k = JSON.stringify(sig); if (!idx.has(k)) { idx.set(k, table.length); table.push(sig); } return idx.get(k); };
  const sheets = {};
  for (const name of sheetNames) { const sh = await book.sheet(name); const lay = sheetLayout(sh, st); const cols = {};
    for (const cell of [...sh.cells.values()].sort((a, b) => a.c - b.c || a.r - b.r)) { const i = ix(st.sig(cell.s)); const runs = (cols[cell.c] ||= []); const last = runs[runs.length - 1];
      if (last && last[1] === cell.r - 1 && last[2] === i) last[1] = cell.r; else runs.push([cell.r, cell.r, i]); }
    const colDef = {}; for (const [c, v] of Object.entries(lay.cols)) colDef[c] = ix(st.sig(v.s != null ? v.s : 0));
    const rowDef = {}; for (const [r, v] of Object.entries(lay.rows)) if (v.s != null) rowDef[r] = ix(st.sig(v.s));
    sheets[name] = { cols, colDef, rowDef, layout: { cols: Object.fromEntries(Object.entries(lay.cols).map(([c, v]) => [c, [v.w, v.h]])), rows: Object.fromEntries(Object.entries(lay.rows).map(([r, v]) => [r, [v.h, v.ht]])), merges: lay.merges, cfs: lay.cfs, dvs: lay.dvs } }; }
  return { table, sheets };
}
// → [{kind, sheet, dim?, msg, cells?}] ; nothing here is carried into the new file (template formatting applies)
export async function compareFormatting(book, fp, { zoneOf = () => false } = {}) {
  const st = await loadStyles(book); const out = [];
  for (const [name, P] of Object.entries(fp.sheets)) {
    const sh = await book.sheet(name); if (!sh) continue; const lay = sheetLayout(sh, st);
    const exp = new Map(); for (const [c, runs] of Object.entries(P.cols)) for (const [r1, r2, i] of runs) for (let r = r1; r <= r2; r++) exp.set(r * 16384 + +c, i);
    const pEff = (r, c) => { const k = r * 16384 + c; if (exp.has(k)) return fp.table[exp.get(k)]; if (P.rowDef[r] != null) return fp.table[P.rowDef[r]]; return fp.table[P.colDef[c] ?? 0] || fp.table[0]; };
    const keys = new Set(exp.keys()); for (const cell of sh.cells.values()) keys.add(cell.r * 16384 + cell.c);
    // merged ranges: hidden (non-anchor) cells carry no visible format; a merge's border is the union of its edge cells,
    // which Excel, LibreOffice and openpyxl each store differently → compare the outer border of the whole range instead.
    const inMerge = new Map(), mergeOf = new Map(), mergeRange = new Map(); let mi = 0;
    for (const m of new Set([...P.layout.merges, ...lay.merges])) { const g = parseRange(m); if (!g) continue; mergeRange.set(mi, g);
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { inMerge.set(r * 16384 + c, r === g.r1 && c === g.c1 ? "anchor" : "hidden"); mergeOf.set(r * 16384 + c, mi); } mi++; }
    const sEff = (r, c) => effective(sh, st, lay, r, c);
    const groups = new Map(); // dim|to → cells
    // borders are compared as rendered edges: the line between two cells shows if either side carries it, and Excel,
    // LibreOffice and openpyxl each store it on a different side (or on hidden merged cells) when re-saving.
    const W = { hair: 1, dotted: 2, dashDotDot: 3, dashDot: 4, dashed: 5, thin: 6, mediumDashDotDot: 7, slantDashDot: 8, mediumDashDot: 9, mediumDashed: 10, medium: 11, double: 12, thick: 13 };
    const comb = (x, y) => x === "none" ? y : y === "none" ? x : (W[x.split(":")[0]] || 0) >= (W[y.split(":")[0]] || 0) ? x : y;
    // near-white hairlines (every channel ≥ D8, e.g. the template's #E9DFE2 separators) are not compared: re-saving tools
    // move them between neighbouring and merged cells, and they are barely visible. Any darker/coloured border is compared.
    const faint = (v) => { const m = /:([0-9A-F]{6})$/.exec(v); return !!m && [0, 2, 4].every((k) => parseInt(m[1].substr(k, 2), 16) >= 0xD8); };
    const own = (eff, r, c, i) => { if (r < 1 || c < 1) return "none"; const v = eff(r, c).border.split(",")[i]; return faint(v) ? "none" : v; };
    // a merged block shows one outline: each side is the heaviest border found on any cell along that side
    const bd = (eff, r, c, i) => { const g = mergeRange.get(mergeOf.get(r * 16384 + c)); if (!g) return own(eff, r, c, i);
      const onSide = [c === g.c1, c === g.c2, r === g.r1, r === g.r2][i]; if (!onSide) return own(eff, r, c, i); let v = "none";
      if (i < 2) for (let rr = g.r1; rr <= g.r2; rr++) v = comb(v, own(eff, rr, c, i)); else for (let cc = g.c1; cc <= g.c2; cc++) v = comb(v, own(eff, r, cc, i)); return v; };
    const sameMerge = (r1, c1, r2, c2) => { const a = mergeOf.get(r1 * 16384 + c1); return a != null && a === mergeOf.get(r2 * 16384 + c2); };
    const edges = (eff, r, c) => [ sameMerge(r, c, r, c - 1) ? "none" : comb(bd(eff, r, c, 0), bd(eff, r, c - 1, 1)), sameMerge(r, c, r, c + 1) ? "none" : comb(bd(eff, r, c, 1), bd(eff, r, c + 1, 0)),
      sameMerge(r, c, r - 1, c) ? "none" : comb(bd(eff, r, c, 2), bd(eff, r - 1, c, 3)), sameMerge(r, c, r + 1, c) ? "none" : comb(bd(eff, r, c, 3), bd(eff, r + 1, c, 2)) ].join(",");
    for (const k of keys) { const mm = inMerge.get(k); const r = Math.floor(k / 16384), c = k % 16384; const a = pEff(r, c), b = sEff(r, c);
      for (const d of DIMS) { if (mm === "hidden" && d !== "border") continue; const x = d === "border" ? edges(pEff, r, c) : a[d], y = d === "border" ? edges(sEff, r, c) : b[d]; if (!same(x, y, d === "border" ? 32 : 4)) { const g = `${d}\u0001${y}`;
        if (!groups.has(g)) groups.set(g, { cells: [], from: new Set() }); const G = groups.get(g); G.cells.push(addr(r, c)); G.from.add(x); } } }
    for (const [g, G] of groups) { const [dim, to] = g.split("\u0001"); const cells = G.cells, from = [...G.from][0], nFrom = G.from.size; const inZone = cells.filter((x) => zoneOf(name, x)).length;
      out.push({ kind: "format", sheet: name, dim, from, to, count: cells.length, inZone, cells: compress(cells), carried: false,
        msg: `«${name}»: ${DIM_AR[dim]} مختلف عن الأصل في ${cells.length} خلية${inZone ? ` (${inZone} منها خلايا إدخال)` : ""}: ${compress(cells).slice(0, 8).join("، ")}${compress(cells).length > 8 ? "…" : ""} — ${describe(dim, from, to, nFrom)} — لن يُنقل؛ يُطبَّق تنسيق القالب.` }); }
    // layout
    const L = P.layout; const colsChanged = [], hidCols = [], unhidCols = [];
    for (const c of new Set([...Object.keys(L.cols), ...Object.keys(lay.cols)])) { const p = L.cols[c] || [0, 0], s = lay.cols[c] ? [lay.cols[c].w, lay.cols[c].h] : [0, 0];
      if (p[1] !== s[1]) (s[1] ? hidCols : unhidCols).push(colLet(+c)); else if (p[0] && s[0] && Math.abs(p[0] - s[0]) > 0.75) colsChanged.push(colLet(+c)); }
    if (hidCols.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: أعمدة أُخفيت: ${hidCols.join("، ")} — ستظهر بحسب القالب.` });
    if (unhidCols.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: أعمدة مخفية في الأصل أُظهرت: ${unhidCols.slice(0, 12).join("، ")}${unhidCols.length > 12 ? "…" : ""} — ستعود مخفية بحسب القالب.` });
    if (colsChanged.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: عرض ${colsChanged.length} عمود معدّل (${colsChanged.slice(0, 12).join("، ")}${colsChanged.length > 12 ? "…" : ""}) — يُطبَّق عرض القالب.` });
    const hidRows = [], unhidRows = [], htRows = [];
    for (const r of new Set([...Object.keys(L.rows), ...Object.keys(lay.rows)])) { const p = L.rows[r] || [0, null], s = lay.rows[r] ? [lay.rows[r].h, lay.rows[r].ht] : [0, null];
      if (p[0] !== s[0]) (s[0] ? hidRows : unhidRows).push(+r); else if (p[1] != null && s[1] != null && Math.abs(p[1] - s[1]) > 0.75) htRows.push(+r); else if ((p[1] == null) !== (s[1] == null) && s[1] != null) htRows.push(+r); }
    const rr = (a) => compress(a.map((r) => "A" + r)).map((x) => x.replace(/A/g, "")).join("، ");
    if (hidRows.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: صفوف أُخفيت: ${rr(hidRows)} — ستظهر بحسب القالب.` });
    if (unhidRows.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: صفوف مخفية في الأصل أُظهرت: ${rr(unhidRows)} — ستعود بحسب القالب.` });
    if (htRows.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: ارتفاع ${htRows.length} صف معدّل (${rr(htRows).slice(0, 60)}) — يُطبَّق ارتفاع القالب.` });
    const diff = (a, b) => b.filter((x) => !a.includes(x));
    const addM = diff(L.merges, lay.merges), remM = diff(lay.merges, L.merges);
    if (addM.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: دمج خلايا مُضاف: ${addM.slice(0, 10).join("، ")} — لن يُنقل.` });
    if (remM.length) out.push({ kind: "layout", sheet: name, carried: false, msg: `«${name}»: دمج أصلي أُلغي: ${remM.slice(0, 10).join("، ")} — سيعود بحسب القالب.` });
    const addC = diff(L.cfs, lay.cfs), remC = diff(lay.cfs, L.cfs);
    if (addC.length) out.push({ kind: "cf", sheet: name, carried: false, msg: `«${name}»: ${addC.length} قاعدة تنسيق شرطي مُضافة أو معدّلة (${addC.slice(0, 3).map((x) => x.split("|")[0]).join("، ")}) — لن تُنقل.` });
    if (remC.length) out.push({ kind: "cf", sheet: name, carried: false, msg: `«${name}»: ${remC.length} قاعدة تنسيق شرطي أصلية حُذفت أو عُدّلت — ستعود قواعد القالب.` });
    const addV = diff(L.dvs, lay.dvs), remV = diff(lay.dvs, L.dvs);
    if (addV.length || remV.length) out.push({ kind: "dv", sheet: name, carried: false, msg: `«${name}»: قواعد التحقق من البيانات/القوائم المنسدلة معدّلة (${[...addV, ...remV].slice(0, 3).map((x) => x.split("|")[0]).join("، ")}) — تُستخدم قواعد القالب.` });
  }
  return out;
}
function describe(dim, from, to, nFrom = 1) {
  if (nFrom > 1) { const col = (v) => { const m = /([0-9A-F]{6})$/.exec(v); return m ? "#" + m[1] : v; };
    if (dim === "fill") return `الخلفية الآن ${col(to)} (كانت ألوان القالب المتعددة)`; if (dim === "num") return `التنسيق الآن «${to}»`; }
  const col = (s) => { const m = /([0-9A-F]{6})$/.exec(s); return m ? "#" + m[1] : s === "none" ? "بلا" : s; };
  if (dim === "fill") return `الخلفية ${col(from)} ← ${col(to)}`;
  if (dim === "font") { const [n1, z1, f1, u1, c1] = from.split("|"), [n2, z2, f2, u2, c2] = to.split("|"); const p = [];
    if (c1 !== c2) p.push(`لون الخط ${col(c1)} ← ${col(c2)}`); if (f1 !== f2) { const w = ["عريض", "مائل", "يتوسطه خط"]; const on = [], off = []; for (let i = 0; i < 3; i++) if (f1[i] !== f2[i]) (f2[i] === "1" ? on : off).push(w[i]);
      if (on.length) p.push(`أصبح ${on.join(" و")}`); if (off.length) p.push(`أُلغي ${off.join(" و")}`); } if (u1 !== u2) p.push("تسطير"); if (z1 !== z2) p.push(`الحجم ${z1}←${z2}`); if (n1 !== n2) p.push(`نوع الخط ${n1}←${n2}`); return p.join("، "); }
  if (dim === "num") return `«${from}» ← «${to}»`;
  return "";
}

// colours differ by a few units after LibreOffice re-computes theme tints (±4 per channel), and LibreOffice snaps border
// colours to a near shade when it de-duplicates borders (±32): such shifts are invisible re-save noise, not teacher edits.
function same(x, y, tol = 4) { if (x === y) return true; const hx = String(x).match(/[0-9A-F]{6}/g) || [], hy = String(y).match(/[0-9A-F]{6}/g) || [];
  if (hx.length !== hy.length || String(x).replace(/[0-9A-F]{6}/g, "#") !== String(y).replace(/[0-9A-F]{6}/g, "#")) return false;
  return hx.every((h, i) => [0, 2, 4].every((k) => Math.abs(parseInt(h.substr(k, 2), 16) - parseInt(hy[i].substr(k, 2), 16)) <= tol)); }
