// Structural fingerprint of a workbook outside its input zone, exact to the cell but compact:
// per column, runs of rows whose content hash is identical. Formulas are hashed in position-independent (R1C1) form,
// so a filled-down column of 250 formulas is a single run.
import { normFormula, relFormula, splitAddr } from "./xlsx.js";
import { expand } from "./zones.js";
export function fnv(str) { let h = 0x811c9dc5; for (let i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 0x01000193); } return (h >>> 0).toString(36); }
export function cellHash(sh, cell) {
  const f = sh.formula(cell.a); if (f != null) return "f" + fnv(relFormula(normFormula(f), cell.r, cell.c));
  const v = sh.value(cell.a); if (v.k === "blank") return null; return "k" + fnv(v.k + ":" + (v.k === "n" ? String(+v.v) : String(v.v).replace(/\r\n?/g, "\n").trim()));
}
export async function fingerprint(book, zones, sheetNames) {
  const out = {};
  for (const name of sheetNames) {
    const sh = await book.sheet(name); if (!sh) continue; const zone = expand(zones[name] || []); const cols = {}; let nf = 0;
    const cells = [...sh.cells.values()].filter((c) => !zone.has(c.a)).sort((a, b) => a.c - b.c || a.r - b.r);
    for (const c of cells) { const h = cellHash(sh, c); if (!h) continue; if (h[0] === "f") nf++;
      const runs = (cols[c.c] ||= []); const last = runs[runs.length - 1];
      if (last && last[1] === c.r - 1 && last[2] === h) last[1] = c.r; else runs.push([c.r, c.r, h]); }
    out[name] = { cols, formulas: nf };
  }
  return out;
}
// expected hash per address from a stored fingerprint
export function expected(fpSheet) { const m = new Map(); for (const [c, runs] of Object.entries(fpSheet.cols)) for (const [r1, r2, h] of runs) for (let r = r1; r <= r2; r++) m.set(r * 16384 + +c, h); return m; }
// compare a live sheet against a stored fingerprint → {total, okF, totF, diffs:[{r,c,exp,got}], extra:[cells with content where pristine had none]}
export function compareSheet(sh, zoneSet, fpSheet) {
  const exp = expected(fpSheet); let totF = 0, okF = 0; const diffs = [], extra = [];
  for (const [k, h] of exp) { const r = Math.floor(k / 16384), c = k % 16384; const cell = sh.cells.get(colA(c) + r); const got = cell ? cellHash(sh, cell) : null;
    if (h[0] === "f") { totF++; if (got === h) okF++; } if (got !== h) diffs.push({ r, c, exp: h, got }); }
  for (const cell of sh.cells.values()) { if (zoneSet.has(cell.a) || exp.has(cell.r * 16384 + cell.c)) continue; const h = cellHash(sh, cell); if (h) extra.push({ r: cell.r, c: cell.c, got: h }); }
  return { okF, totF, diffs, extra };
}
function colA(n) { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
