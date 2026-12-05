// Teacher-input zone of a pristine workbook: unlocked ∪ value-validated cells (+ student names), minus formula cells.
import { lockedXfs, rangeCells, splitAddr, addr, colLet } from "./xlsx.js";
const INPUT_DV = new Set(["list", "whole", "decimal", "textLength", "date", "time"]);
export async function computeZones(book) {
  const lk = await lockedXfs(book); const zones = {};
  for (const info of book.sheets) {
    const sh = await book.sheet(info.name); const set = new Set();
    for (const c of sh.cells.values()) if (!lk(c.s)) set.add(c.a);
    for (const dv of sh.validations) if (INPUT_DV.has(dv.type) || (dv.type === "custom" && !/^\s*(FALSE|0)\s*$/i.test(dv.formula1 || ""))) for (const a of rangeCells(dv.sqref)) set.add(a);
    if (/^Entry /.test(info.name)) for (let r = 6; r <= 255; r++) set.add("B" + r);
    for (const a of [...set]) if (sh.formula(a) != null) set.delete(a);
    for (const m of sh.merges) { let first = true; for (const a of rangeCells(m)) { if (!first) set.delete(a); first = false; } } // only the anchor of a merged area holds a value
    if (set.size) zones[info.name] = compress([...set]);
  }
  return zones;
}
// compress a list of addresses to column-major rectangles "B6:B255"
export function compress(list) {
  const byCol = new Map(); for (const a of list) { const { r, c } = splitAddr(a); if (!byCol.has(c)) byCol.set(c, []); byCol.get(c).push(r); }
  const segs = []; for (const [c, rs] of [...byCol].sort((x, y) => x[0] - y[0])) { rs.sort((x, y) => x - y); let a = rs[0], b = a;
    for (const r of rs.slice(1)) { if (r === b + 1) { b = r; continue; } segs.push([c, a, b]); a = b = r; } segs.push([c, a, b]); }
  // merge adjacent columns with identical row spans
  const out = []; for (const s of segs) { const last = out[out.length - 1]; if (last && last.r1 === s[1] && last.r2 === s[2] && last.c2 === s[0] - 1) last.c2 = s[0]; else out.push({ c1: s[0], c2: s[0], r1: s[1], r2: s[2] }); }
  return out.map((g) => colLet(g.c1) + g.r1 + (g.c1 === g.c2 && g.r1 === g.r2 ? "" : ":" + colLet(g.c2) + g.r2));
}
export function expand(ranges) { const s = new Set(); for (const x of ranges) for (const a of rangeCells(x)) s.add(a); return s; }
