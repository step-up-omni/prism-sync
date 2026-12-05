// Prism Sync · OOXML workbook reader/writer (cells, shared strings, shared formulas, validations, protection).
// Regex-based on purpose: the sheet XML is never re-serialised — edits are spliced into the original text, so all
// unrelated markup (styles, conditional formats, drawings, extLst…) survives untouched.
import { readZip, entryText, entryBytes } from "./zip.js";

export const decodeXml = (s) => s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (m, e) =>
  e[0] === "#" ? String.fromCodePoint(e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) :
  ({ amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" })[e]).replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));
export const escXml = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
  .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, (c) => "_x" + c.charCodeAt(0).toString(16).padStart(4, "0").toUpperCase() + "_");
const attr = (tag, name) => { const m = tag.match(new RegExp("\\s" + name + '="([^"]*)"')); return m ? decodeXml(m[1]) : null; };

export function colNum(L) { let n = 0; for (const ch of L) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
export function colLet(n) { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
export function splitAddr(a) { const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(a); return m ? { c: colNum(m[1]), r: +m[2] } : null; }
export const addr = (r, c) => colLet(c) + r;
export function parseRange(ref) { // "A1:C3" | "A1" | "A:A" → {r1,c1,r2,c2}
  const [a, b = a] = ref.replace(/\$/g, "").split(":"); const p = (x, end) => {
    const m = /^([A-Z]{0,3})(\d*)$/.exec(x); return { c: m[1] ? colNum(m[1]) : (end ? 16384 : 1), r: m[2] ? +m[2] : (end ? 1048576 : 1) }; };
  const A = p(a, false), B = p(b, true); return { r1: Math.min(A.r, B.r), c1: Math.min(A.c, B.c), r2: Math.max(A.r, B.r), c2: Math.max(A.c, B.c) };
}
export function* rangeCells(sqref) { for (const part of sqref.trim().split(/\s+/)) { const g = parseRange(part); for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) yield addr(r, c); } }

// ---------- formulas ----------
// Tokenise just enough to shift A1 references safely (strings, sheet names, function/defined names are skipped).
const REF = /(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(.])/y;
// Walk a formula and rewrite every A1 reference through fn({colAbs,col,rowAbs,row}) → string (strings, quoted sheet names,
// function and defined names are skipped). Whole-column refs (A:B) are passed with row = null.
export function mapRefs(f, fn) {
  let out = "", i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') { let k = i + 1; for (;;) { const j = f.indexOf('"', k); if (j < 0) { k = f.length; break; } if (f[j + 1] === '"') { k = j + 2; continue; } k = j + 1; break; } out += f.slice(i, k); i = k; continue; }
    if (ch === "'") { let k = i + 1; while (k < f.length && !(f[k] === "'" && f[k + 1] !== "'")) k += f[k] === "'" ? 2 : 1; out += f.slice(i, k + 1); i = k + 1; continue; }
    const prev = i ? f[i - 1] : "";
    if (/[A-Z$]/.test(ch) && !/[A-Za-z0-9_.]/.test(prev)) {
      REF.lastIndex = i; const m = REF.exec(f);
      if (m) { out += fn({ colAbs: !!m[1], col: colNum(m[2]), rowAbs: !!m[3], row: +m[4] }); i = REF.lastIndex; continue; }
      const wc = /^(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![A-Za-z0-9_(])/.exec(f.slice(i, i + 12));
      if (wc) { out += fn({ colAbs: !!wc[1], col: colNum(wc[2]), rowAbs: true, row: null }) + ":" + fn({ colAbs: !!wc[3], col: colNum(wc[4]), rowAbs: true, row: null }); i += wc[0].length; continue; }
    }
    if (/[A-Za-z_\\$]/.test(ch) && !/[A-Za-z0-9_.]/.test(prev)) { const w = /^[A-Za-z_\\$][A-Za-z0-9_.\\]*/.exec(f.slice(i, i + 255)); out += w[0]; i += w[0].length; continue; }
    out += ch; i++;
  }
  return out;
}
export const shiftFormula = (f, dr, dc) => (!dr && !dc ? f : mapRefs(f, (x) => (x.colAbs ? "$" : "") + colLet(x.colAbs ? x.col : x.col + dc) + (x.row == null ? "" : (x.rowAbs ? "$" : "") + (x.rowAbs ? x.row : x.row + dr))));
// position-independent form (R1C1-like): identical for every cell of a filled-down/right formula
export const relFormula = (f, r, c) => mapRefs(f, (x) => (x.row == null ? "" : x.rowAbs ? "R" + x.row : "R[" + (x.row - r) + "]") + (x.colAbs ? "C" + x.col : "C[" + (x.col - c) + "]"));
// Canonical form for comparisons across Excel / LibreOffice / openpyxl saves: no whitespace, upper case, no sheet-name
// quotes, no _xlfn. prefixes, TRUE()/FALSE() → TRUE/FALSE, Sheet!A1:Sheet!B2 → Sheet!A1:B2, numeric literals canonical (0.0 → 0).
function canonCode(seg) {
  seg = seg.replace(/\s+/g, "").toUpperCase().replace(/_XLFN\.|_XLWS\.|_XLPM\.|_XLUDF\./g, "").replace(/\b(TRUE|FALSE)\(\)/g, "$1");
  seg = seg.replace(/([A-Z0-9_. ]+)!(\$?[A-Z]{1,3}\$?\d+):\1!(?=\$?[A-Z]{1,3}\$?\d+)/g, "$1!$2:");
  return seg.replace(/(^|[^A-Z0-9_.$:!])(\d+\.\d*|\.\d+|\d+)(E[+-]?\d+)?(?![A-Z0-9_.(:!$])/g, (m, pre, n, e) => pre + String(Number(n + (e || ""))));
}
export function normFormula(f) {
  if (f == null) return null; f = f.replace(/^=/, ""); let out = "", code = "", i = 0;
  const flush = () => { out += canonCode(code); code = ""; };
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') { flush(); let k = i + 1; for (;;) { const j = f.indexOf('"', k); if (j < 0) { k = f.length; break; } if (f[j + 1] === '"') { k = j + 2; continue; } k = j + 1; break; } out += f.slice(i, k); i = k; continue; }
    if (ch === "'") { let k = i + 1; while (k < f.length && !(f[k] === "'" && f[k + 1] !== "'")) k += f[k] === "'" ? 2 : 1; code += f.slice(i + 1, k).replace(/''/g, "'"); i = k + 1; continue; }
    code += ch; i++;
  }
  flush(); return out.replace(/^\+/, "");
}

// ---------- workbook ----------
function relTarget(base, t) { if (t.startsWith("/")) return t.slice(1); const parts = base.split("/"); parts.pop(); for (const p of t.split("/")) { if (p === "..") parts.pop(); else if (p !== ".") parts.push(p); } return parts.join("/"); }

export class Book {
  static async open(bytes) {
    const b = new Book(); b.entries = readZip(bytes); b.bytes = bytes;
    const need = (n) => { const e = b.entries.get(n); if (!e) throw new Error("MISSING_PART:" + n); return e; };
    const ct = await entryText(need("[Content_Types].xml"));
    if (!/spreadsheetml\.sheet\.main\+xml|spreadsheetml\.template\.main\+xml/.test(ct)) throw new Error(/macroEnabled/.test(ct) ? "MACRO_WORKBOOK" : "NOT_XLSX");
    b.wbXml = await entryText(need("xl/workbook.xml"));
    const rels = await entryText(need("xl/_rels/workbook.xml.rels")); const rmap = {};
    for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) rmap[attr(m[0], "Id")] = { target: relTarget("xl/workbook.xml", attr(m[0], "Target")), type: attr(m[0], "Type") };
    b.sheets = [...b.wbXml.matchAll(/<sheet\b[^>]*>/g)].map((m, i) => ({ index: i, name: attr(m[0], "name"), sheetId: attr(m[0], "sheetId"), state: attr(m[0], "state") || "visible", path: rmap[attr(m[0], "r:id")]?.target }));
    b.names = [...b.wbXml.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)].map((m) => ({ name: attr(m[0], "name"), local: attr(m[0], "localSheetId"), hidden: attr(m[0], "hidden"), text: decodeXml(m[2]) }));
    b.calcPr = (b.wbXml.match(/<calcPr\b[^>]*>/) || [""])[0];
    b.sst = []; const sstRel = Object.values(rmap).find((r) => /sharedStrings$/.test(r.type));
    if (sstRel && b.entries.has(sstRel.target)) {
      const x = await entryText(b.entries.get(sstRel.target));
      for (const m of x.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)) b.sst.push(m[1] ? textOf(m[1]) : "");
    }
    b.cache = new Map(); return b;
  }
  sheetInfo(name) { return this.sheets.find((s) => s.name === name); }
  async sheet(name) {
    if (this.cache.has(name)) return this.cache.get(name);
    const info = this.sheetInfo(name); if (!info) return null; const en = this.entries.get(info.path); if (!en) throw new Error("MISSING_PART:" + info.path);
    const sh = new Sheet(this, info, await entryText(en)); this.cache.set(name, sh); return sh;
  }
  partNames() { return [...this.entries.keys()]; }
  async text(part) { const e = this.entries.get(part); return e ? entryText(e) : null; }
  async raw(part) { const e = this.entries.get(part); return e ? entryBytes(e) : null; }
}
function textOf(inner) { // <si>/<is> content: concat all <t>, ignoring phonetic runs
  let s = ""; for (const m of inner.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "").matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>|<t\b[^>]*\/>/g)) s += m[1] ? decodeXml(m[1]) : ""; return s;
}

export class Sheet {
  constructor(book, info, xml) {
    this.book = book; this.info = info; this.name = info.name; this.xml = xml; this.cells = new Map(); this.rows = new Map(); this.edits = new Map();
    const sdS = xml.indexOf("<sheetData"); const sdOpenEnd = xml.indexOf(">", sdS);
    this.selfClosingData = xml[sdOpenEnd - 1] === "/"; this.sdOpenEnd = sdOpenEnd + 1; this.sdClose = this.selfClosingData ? -1 : xml.indexOf("</sheetData>", sdOpenEnd);
    const shared = new Map(); const pend = []; let autoRow = 0;
    const rowRe = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g; rowRe.lastIndex = this.sdOpenEnd;
    const body = this.selfClosingData ? "" : xml;
    let m; while (body && (m = rowRe.exec(xml)) && m.index < this.sdClose) {
      const rAttr = attr("<row" + m[1] + ">", "r"); const r = rAttr ? +rAttr : autoRow + 1; autoRow = r;
      const row = { r, start: m.index, end: rowRe.lastIndex, open: "<row" + m[1] + (m[2] === "/>" ? "/>" : ">"), selfClosing: m[2] === "/>", innerStart: m.index + 4 + m[1].length + 1, cells: [] };
      this.rows.set(r, row);
      if (!row.selfClosing) {
        const cRe = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g; let cm, autoCol = 0; const inner = m[3]; const base = row.innerStart;
        while ((cm = cRe.exec(inner))) {
          const head = "<c" + cm[1] + ">"; let a = attr(head, "r"); let c;
          if (a) c = splitAddr(a).c; else { c = autoCol + 1; a = addr(r, c); } autoCol = c;
          const t = attr(head, "t") || "n", s = attr(head, "s"), body = cm[3] || "";
          const fm = body.match(/<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/); const vm = body.match(/<v>([\s\S]*?)<\/v>/);
          const cell = { a, r, c, t, s, start: base + cm.index, end: base + cRe.lastIndex, v: vm ? decodeXml(vm[1]) : null };
          if (t === "inlineStr") { const im = body.match(/<is>([\s\S]*?)<\/is>/); cell.v = im ? textOf(im[1]) : ""; }
          if (fm) { const fh = "<f" + fm[1] + ">"; const ft = attr(fh, "t"), si = attr(fh, "si"); cell.fType = ft || "normal";
            if (ft === "shared") { if (fm[2] != null && fm[2] !== "") { cell.f = decodeXml(fm[2]); shared.set(si, { r, c, f: cell.f }); } else pend.push([cell, si]); }
            else cell.f = fm[2] != null ? decodeXml(fm[2]) : ""; if (ft === "array") cell.ref = attr(fh, "ref"); }
          row.cells.push(cell); this.cells.set(a, cell);
        }
      }
    }
    for (const [cell, si] of pend) { const mst = shared.get(si); cell.f = mst ? shiftFormula(mst.f, cell.r - mst.r, cell.c - mst.c) : ""; }
    this.validations = [...xml.matchAll(/<dataValidation\b([^>]*)>([\s\S]*?)<\/dataValidation>|<dataValidation\b([^>]*)\/>/g)].map((x) => {
      const h = "<dv" + (x[1] || x[3]) + ">"; const f1 = (x[2] || "").match(/<formula1>([\s\S]*?)<\/formula1>/);
      return { sqref: attr(h, "sqref") || ((x[2] || "").match(/<xm:sqref>([^<]*)/) || [])[1] || "", type: attr(h, "type") || "none", formula1: f1 ? decodeXml(f1[1]) : null };
    });
    // Excel 2010+ stores validations whose list/formula points at another sheet in <extLst><x14:dataValidations>
    for (const x of xml.matchAll(/<x14:dataValidation\b([^>]*)>([\s\S]*?)<\/x14:dataValidation>/g)) { const h = "<dv" + x[1] + ">"; const f1 = x[2].match(/<x14:formula1>\s*<xm:f>([\s\S]*?)<\/xm:f>/);
      this.validations.push({ sqref: (x[2].match(/<xm:sqref>([^<]*)<\/xm:sqref>/) || [])[1] || "", type: attr(h, "type") || "none", formula1: f1 ? decodeXml(f1[1]) : null, ext: true }); }
    this.protected = /<sheetProtection\b[^>]*\bsheet="(1|true)"/.test(xml);
    const dm = xml.match(/<dimension ref="([^"]+)"/); this.dimension = dm ? dm[1] : null;
    const mc = xml.match(/<mergeCells\b[\s\S]*?<\/mergeCells>/); this.merges = mc ? [...mc[0].matchAll(/ref="([^"]+)"/g)].map((x) => x[1]) : [];
  }
  get(a) { return this.cells.get(a) || null; }
  // canonical value: {k:'blank'|'n'|'s'|'b'|'e', v}
  value(a) {
    const c = this.cells.get(a); if (!c) return BLANK;
    if (c.t === "s") { const i = c.v == null ? NaN : +c.v; const s = this.book.sst[i]; return s == null ? BLANK : s === "" ? BLANK : { k: "s", v: s }; }
    if (c.t === "inlineStr" || c.t === "str") return c.v == null || c.v === "" ? BLANK : { k: "s", v: c.v };
    if (c.v == null || c.v === "") return BLANK;
    if (c.t === "b") return { k: "b", v: c.v === "1" || c.v === "true" ? "1" : "0" };
    if (c.t === "e") return { k: "e", v: c.v };
    if (c.t === "d") return { k: "s", v: c.v };
    return { k: "n", v: c.v };
  }
  formula(a) { const c = this.cells.get(a); return c && c.f != null && (c.f !== "" || c.fType === "array") ? c.f : null; }
  isLocked(a) { return true; } // replaced by styles-aware check in Styles
  set(a, val, force = false) { this.edits.set(a, force ? { ...val, force: true } : val); }
  serialize() {
    if (!this.edits.size) return this.xml;
    const splices = []; const newByRow = new Map();
    for (const [a, val] of this.edits) {
      const cell = this.cells.get(a); const { r, c } = splitAddr(a);
      if (cell) { if (cell.f != null && cell.f !== "" && !val.force) throw new Error("WRITE_OVER_FORMULA:" + this.name + "!" + a); splices.push([cell.start, cell.end, cellXml(a, cell.s, val)]); }
      else { if (!newByRow.has(r)) newByRow.set(r, []); newByRow.get(r).push([c, a, val]); }
    }
    let newRowsXml = []; // rows that do not exist yet
    for (const [r, list] of newByRow) {
      list.sort((x, y) => x[0] - y[0]); const row = this.rows.get(r);
      if (!row) { newRowsXml.push([r, `<row r="${r}">` + list.map(([c, a, v]) => cellXml(a, null, v)).join("") + "</row>"]); continue; }
      if (row.selfClosing) { splices.push([row.start, row.end, row.open.replace(/\s*spans="[^"]*"/, "").replace(/\/>$/, ">") + list.map(([c, a, v]) => cellXml(a, rowStyle(row), v)).join("") + "</row>"]); continue; }
      for (const [c, a, v] of list) { const after = row.cells.find((x) => x.c > c); const pos = after ? after.start : row.end - 6; splices.push([pos, pos, cellXml(a, rowStyle(row), v)]); }
      const sp = row.open.match(/\s*spans="[^"]*"/); if (sp) { const p = row.start + row.open.indexOf(sp[0]); splices.push([p, p + sp[0].length, ""]); }
    }
    if (newRowsXml.length) {
      newRowsXml.sort((x, y) => x[0] - y[0]);
      for (const [r, x] of newRowsXml) { const after = [...this.rows.values()].find((w) => w.r > r); const pos = after ? after.start : this.sdClose; if (pos < 0) throw new Error("EMPTY_SHEETDATA_UNSUPPORTED"); splices.push([pos, pos, x]); }
    }
    return applySplices(this.xml, splices);
  }
}
// apply non-overlapping [start,end,text] edits in one linear pass (insertions at equal positions keep their order)
export function applySplices(xml, splices) {
  splices = splices.map((x, i) => [...x, i]).sort((a, b) => a[0] - b[0] || a[1] - b[1] || a[3] - b[3]); const parts = []; let pos = 0;
  for (const [s, e, txt] of splices) { if (s < pos) throw new Error("OVERLAPPING_EDITS"); parts.push(xml.slice(pos, s), txt); pos = e; }
  parts.push(xml.slice(pos)); return parts.join("");
}
const rowStyle = (row) => { const m = row.open.match(/\bs="(\d+)"/); return m && /customFormat="(1|true)"/.test(row.open) ? m[1] : null; };
export const BLANK = Object.freeze({ k: "blank", v: "" });
export function cellXml(a, s, val) {
  const S = s != null ? ` s="${s}"` : "";
  if (!val || val.k === "blank") return `<c r="${a}"${S}/>`;
  if (val.f != null) { const t = val.k === "s" ? ' t="str"' : val.k === "b" ? ' t="b"' : val.k === "e" ? ' t="e"' : "";
    return `<c r="${a}"${S}${t}><f>${escXml(val.f)}</f>${val.k === "blank" ? "" : `<v>${escXml(val.v)}</v>`}</c>`; }
  if (val.k === "n") return `<c r="${a}"${S}><v>${escXml(val.v)}</v></c>`;
  if (val.k === "b") return `<c r="${a}"${S} t="b"><v>${val.v}</v></c>`;
  if (val.k === "e") return `<c r="${a}"${S} t="e"><v>${escXml(val.v)}</v></c>`;
  return `<c r="${a}"${S} t="inlineStr"><is><t xml:space="preserve">${escXml(val.v)}</t></is></c>`;
}

// ---------- styles: locked flag per xf ----------
export async function lockedXfs(book) {
  const x = await book.text("xl/styles.xml"); if (!x) return () => true;
  const xfs = (x.match(/<cellXfs\b[\s\S]*?<\/cellXfs>/) || [""])[0]; const list = [...xfs.matchAll(/<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g)];
  const unlocked = list.map((m) => /<protection\b[^>]*\blocked="(0|false)"/.test(m[2] || ""));
  return (s) => !unlocked[s == null ? 0 : +s];
}
