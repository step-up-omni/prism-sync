// Prism Sync · Prism Shield pipeline: Version Check → Backup → Data Mapping → Integrity Check → Safe Release.
// Everything runs locally on the bytes given; nothing is sent anywhere.
import { Book, splitAddr, addr, rangeCells, normFormula, BLANK } from "./xlsx.js";
import { readZip, writeZip, entryBytes } from "./zip.js";
import { expand } from "./zones.js";
import { compareSheet } from "./fingerprint.js";
import { compareFormatting } from "./format.js";
import { REMAP, isKeyed, targetOf, category, DATA_CATS, CAT_AR } from "./maps.js";
import { KEY_RE, DEMO_KEYS, newKey, ownerPrint, MIGRATED_LABEL } from "./filekey.js";

export const SYNC_VERSION = "1.2.0";
const eq = (a, b) => a.k === b.k && (a.k === "blank" || (a.k === "n" ? +a.v === +b.v : a.v === b.v));
const show = (v) => (v.k === "blank" ? "(فارغ)" : v.v);
export async function sha256(u8) { const h = await crypto.subtle.digest("SHA-256", u8); return [...new Uint8Array(h)].map((b) => b.toString(16).padStart(2, "0")).join(""); }
const literalList = (dv) => (dv.type === "list" && dv.formula1 && /^".*"$/.test(dv.formula1) ? dv.formula1.slice(1, -1).split(",") : null);

// ---------- 1 · Version Check ----------
export async function analyze(bytes, profiles, opts = {}) {
  const res = { ok: false, blockers: [], warnings: [], customizations: [], notes: [], source: {}, plan: [] };
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  res.source.size = u8.length; res.source.sha256 = await sha256(u8);
  if (u8[0] === 0xd0 && u8[1] === 0xcf && u8[2] === 0x11 && u8[3] === 0xe0) return block(res, "ENCRYPTED_OR_XLS", "الملف محمي بكلمة مرور أو بصيغة ‎.xls‎ القديمة. افتحه في Excel واحفظه بصيغة ‎.xlsx‎ دون كلمة مرور ثم أعد المحاولة.");
  let book; try { book = await Book.open(u8); } catch (e) {
    const code = String(e.message || e);
    const msg = code === "MACRO_WORKBOOK" ? "الملف بصيغة تحتوي وحدات ماكرو (xlsm). Skill Prism لا يستخدم ماكرو؛ احفظ الملف بصيغة xlsx أولًا." :
      code === "NOT_XLSX" ? "الملف ليس مصنف Excel ‏(xlsx)." : "تعذّرت قراءة الملف — قد يكون تالفًا أو غير مكتمل التنزيل. (" + code + ")";
    return block(res, "UNREADABLE:" + code, msg); }
  { let total = 0; for (const en of book.entries.values()) total += en.size; // zip-bomb guard (Skill Prism files are ~45 MB unpacked)
    if (book.entries.size > 3000 || total > 400 * 1024 * 1024) return block(res, "TOO_LARGE", "حجم محتوى الملف غير طبيعي لملف Skill Prism؛ أُوقف الفحص حمايةً لجهازك."); }
  // integrity of every part (CRC) before anything else
  try { for (const en of book.entries.values()) await entryBytes(en); } catch (e) { return block(res, "CORRUPT:" + e.message, "الملف تالف (فشل التحقق من سلامة أحد أجزائه). لن يُرحَّل؛ استخدم نسخة سليمة منه."); }
  const names = book.sheets.map((s) => s.name); res.source.sheets = names;
  if (names.includes("Prism Entry") && !names.includes("Entry G7"))
    return block(res, "UNSUPPORTED_SINGLE_ENTRY", "هذا إصدار تجريبي مبكر (Skill Prism Intelligence بصفحة رصد واحدة «Prism Entry»). بنيته تختلف جذريًا (صف واحد وجدول معلمين مختلف) ولم يُوزَّع رسميًا، لذا لا يدعمه الترحيل الآلي. انقل الأسماء والدرجات يدويًا أو تواصل مع Step Up Omni.");
  if (!names.includes("Prism Info") || !names.some((n) => /^Entry G\d$/.test(n)))
    return block(res, "NOT_SKILL_PRISM", "لم يُتعرَّف على الملف كأحد إصدارات Skill Prism (صفحات Prism Info وEntry غير موجودة أو أُعيدت تسميتها).");
  const info = await book.sheet("Prism Info"); const label = info.value("F115").v || null; res.source.versionLabel = label;
  // score each profile by structural (formula) fingerprint agreement
  const scores = []; const order = [...profiles].sort((a, b) => (b.versionLabel === label) - (a.versionLabel === label) || profiles.indexOf(b) - profiles.indexOf(a));
  for (const p of order) {
    const missing = p.sheets.map((s) => s.name).filter((n) => !names.includes(n)); if (missing.length) { scores.push({ p, score: 0, missing }); continue; }
    const fp = {}; let tot = 0, ok = 0;
    for (const s of p.sheets) { const sh = await book.sheet(s.name); const cmp = compareSheet(sh, expand(p.zones[s.name] || []), p.fp[s.name]); fp[s.name] = cmp; tot += cmp.totF; ok += cmp.okF; }
    scores.push({ p, score: tot ? ok / tot : 0, fp, missing });
    if (scores.at(-1).score >= 0.995 && (!label || p.versionLabel === label || !p.versionLabel)) break; // exact structural match: no need to score the rest
  }
  scores.sort((x, y) => y.score - x.score); const best = scores[0];
  res.source.candidates = scores.map((s) => ({ id: s.p.id, score: +s.score.toFixed(4), missing: s.missing }));
  let chosen = best; if (label) { const byLabel = scores.find((s) => s.p.versionLabel === label); if (byLabel && byLabel.score >= best.score - 0.02) chosen = byLabel; }
  if (!chosen || chosen.score < 0.8) {
    const miss = best && best.missing.length ? " الصفحات المفقودة: " + best.missing.join("، ") : "";
    return block(res, "UNKNOWN_VARIANT", "الملف يشبه Skill Prism لكن بنيته لا تطابق أي إصدار معروف بدرجة كافية (أعلى تطابق " + Math.round((best?.score || 0) * 100) + "%)." + miss + " لن يُرحَّل حفاظًا على البيانات.");
  }
  const P = chosen.p; res.source.version = P.id; res.source.versionName = P.label; res.source.match = +chosen.score.toFixed(4);
  if (label && P.versionLabel && label !== P.versionLabel) res.warnings.push({ code: "LABEL_MISMATCH", msg: `لافتة الإصدار في الملف (${label}) لا تطابق البنية المكتشفة (${P.label}).` });
  res.profile = P; res.book = book; res.fp = chosen.fp;
  const T = targetOf(profiles); if (P.id === T.id) res.notes.push({ code: "ALREADY_LATEST", msg: "الملف بأحدث إصدار (" + T.label + "). يمكن إعادة بنائه على القالب النظيف مع الحفاظ على بياناتك (مفيد إذا تلفت معادلات أو تنسيقات)." });
  await detectCustomizations(res, book, P, chosen.fp);
  return res;
}
function block(res, code, msg) { res.blockers.push({ code, msg }); return res; }

// ---------- customization detection ----------
async function detectCustomizations(res, book, P, fp) {
  const C = res.customizations; const pSheets = P.sheets.map((s) => s.name);
  for (const s of book.sheets) if (!pSheets.includes(s.name)) C.push({ kind: "extra-sheet", sheet: s.name, carried: false, msg: `صفحة أضافها المعلم «${s.name}» — لن تُنقل تلقائيًا (تبقى في نسختك الأصلية والاحتياطية).` });
  for (const s of P.sheets) { const cur = book.sheetInfo(s.name); if (cur && cur.state !== s.state) res.notes.push({ code: "SHEET_STATE", msg: `حالة إظهار الصفحة «${s.name}» تغيّرت (${cur.state}); سيُستخدم وضع القالب.` }); }
  for (const part of book.partNames()) if (/^xl\/(comments\d*|threadedComments\/[^/]+)\.xml$/.test(part)) {
    const x = await book.text(part); const refs = [...x.matchAll(/<comment\b[^>]*ref="([^"]+)"[\s\S]*?<\/comment>/g)].map((m) => m[1]);
    C.push({ kind: "comments", part, carried: false, msg: `تعليقات/ملاحظات خلايا (${refs.length}) في ${part.replace("xl/", "")}: ${refs.slice(0, 12).join("، ")}${refs.length > 12 ? "…" : ""} — لا تُنقل آليًا.` }); }
  const pNames = new Set(Object.keys(P.names)); for (const n of book.names) { const k = n.name + (n.local != null ? "@" + n.local : ""); if (!pNames.has(k) && !/^_xlnm\.|^_xlfn\.|^_xlws\./i.test(n.name) && !n.hidden) C.push({ kind: "extra-name", name: n.name, carried: false, msg: `اسم معرّف أضافه المعلم «${n.name}» — لن يُنقل.` }); }
  for (const name of pSheets) {
    const sh = await book.sheet(name); const cmp = fp[name]; if (!cmp) continue;
    const rows = new Set(cmp.diffs.map((d) => d.r));
    if (rows.size > 25 || cmp.diffs.length > 150) {
      C.push({ kind: "structure", sheet: name, blocking: true, msg: `تغيّرت بنية الصفحة «${name}» (صفوف/أعمدة مضافة أو محذوفة أو معادلات كثيرة معدّلة: ${cmp.diffs.length} خلية في ${rows.size} صفًا). لا يمكن مطابقة البيانات بأمان.` }); continue; }
    for (const d of cmp.diffs) { const a = addr(d.r, d.c); const f = sh.formula(a), v = sh.value(a);
      if (d.exp[0] === "f") {
        if (f == null) C.push({ kind: v.k === "blank" ? "formula-cleared" : "formula-overwritten", sheet: name, cell: a, value: show(v), carried: false,
          msg: v.k === "blank" ? `«${name}»!${a}: حُذفت معادلة أصلية — ستُعاد من القالب.` : `«${name}»!${a}: قيمة يدوية «${show(v)}» كُتبت فوق معادلة — سيُستخدم حساب القالب بدلًا منها.` });
        else C.push({ kind: "formula-edited", sheet: name, cell: a, formula: f, carried: false, msg: `«${name}»!${a}: معادلة معدّلة (=${f.slice(0, 90)}) — ستُستبدل بمعادلة القالب المعتمدة.` });
      } else if (f != null) C.push({ kind: "formula-added", sheet: name, cell: a, formula: f, carried: false, msg: `«${name}»!${a}: معادلة أُضيفت مكان نص ثابت (=${f.slice(0, 60)}) — سيُستخدم نص القالب.` });
      else C.push({ kind: v.k === "blank" ? "label-cleared" : "label-edited", sheet: name, cell: a, value: show(v), carried: false, msg: `«${name}»!${a}: نص ثابت ${v.k === "blank" ? "محذوف" : "معدّل إلى «" + show(v) + "»"} — سيُستخدم نص القالب.` }); }
    for (const x of cmp.extra) { const a = addr(x.r, x.c); const f = sh.formula(a); const v = sh.value(a);
      C.push({ kind: "note", sheet: name, cell: a, value: f != null ? { ...v, f } : v, msg: `«${name}»!${a}: ${f != null ? "معادلة" : "ملاحظة/قيمة"} أضافها المعلم خارج مناطق الإدخال «${f != null ? "=" + f.slice(0, 60) : show(v)}».` }); }
  }
  // teacher formulas typed into input cells (kept as-is, flagged)
  for (const [name, rs] of Object.entries(P.zones)) { const sh = await book.sheet(name); for (const a of expand(rs)) { const f = sh.formula(a); if (f != null) res.notes.push({ code: "INPUT_FORMULA", msg: `«${name}»!${a}: خلية إدخال تحتوي معادلة كتبها المعلم (=${f.slice(0, 60)}) — نُقلت كما هي.` }); } }
  // manual formatting (fills incl. input-cell colours, fonts, number formats, alignment, borders, widths/heights, hidden
  // rows/cols, merges, conditional formats, validations). The new file always takes the template's formatting, so every
  // difference is listed and needs the teacher's acknowledgement — nothing is dropped silently.
  if (P.fmt && !C.some((c) => c.blocking)) { const zs = {}; for (const [n, rs] of Object.entries(P.zones)) zs[n] = new Set(expand(rs));
    for (const f of await compareFormatting(book, P.fmt, { zoneOf: (n, a) => !!zs[n]?.has(a) })) C.push(f); }
  if (C.some((c) => c.blocking)) res.blockers.push({ code: "STRUCTURE_CHANGED", msg: "اكتُشفت تغييرات بنيوية لا يمكن حلها آليًا بأمان. لم يُنشأ أي ملف. راجع التفاصيل وتواصل مع Step Up Omni إن احتجت ترحيلًا يدويًا." });
}

// ---------- 3 · Data Mapping ----------
export async function plan(res, target) {
  const { book, profile: P } = res; const T = target.profile; const tb = target.book; const items = []; const lost = [];
  const tZones = {}; for (const [s, rs] of Object.entries(T.zones)) tZones[s] = expand(rs);
  const remap = REMAP[P.id] || {};
  for (const [sheet, rs] of Object.entries(P.zones)) {
    const sh = await book.sheet(sheet); const dv = sh.validations;
    for (const a of expand(rs)) {
      const key = sheet + "!" + a; let [ts, ta] = remap[key] ? remap[key].split("!") : [sheet, a];
      const v = sh.value(a); const f = sh.formula(a);
      if (!tZones[ts] || !tZones[ts].has(ta)) { const d = P.defaults[sheet]?.[a] || BLANK; if (!eq(v, d)) lost.push({ sheet, cell: a, value: show(v), cat: "view", msg: `«${sheet}»!${a} = «${show(v)}» لا مقابل له في الإصدار الجديد.` }); continue; }
      const cat = category(ts, ta); const srcDef = P.defaults[sheet]?.[a] || BLANK; const tgtDef = T.defaults[ts]?.[ta] || BLANK;
      let val = f != null && !remap[key] ? { ...v, f } : v, action = "copy", note = null;
      if (!DATA_CATS.has(cat) && eq(v, srcDef) && !eq(srcDef, tgtDef)) { val = tgtDef; action = "default"; note = `القيمة الافتراضية القديمة «${show(srcDef)}» ← الافتراضية الجديدة «${show(tgtDef)}»`; }
      if (!DATA_CATS.has(cat) && action === "copy") { const tdv = (await tb.sheet(ts)).validations.find((d) => [...rangeCells(d.sqref)].includes(ta)); const lst = tdv && literalList(tdv);
        if (lst && v.k !== "blank" && !lst.includes(v.v)) { val = tgtDef; action = "default"; note = `القيمة «${show(v)}» غير متاحة في القائمة الجديدة؛ أُبقيت الافتراضية «${show(tgtDef)}»`; } }
      items.push({ ss: sheet, sa: a, ts, ta, cat, src: v, val, action, note, hasFormula: f != null });
    }
  }
  // teacher notes outside input zones → carried only where the template cell is free
  for (const c of res.customizations.filter((x) => x.kind === "note")) {
    const ts = c.sheet; const tsh = await tb.sheet(ts); const { r: nr, c: nc } = splitAddr(c.cell); const merged = tsh ? mergedChild(tsh, c.cell) : true;
    const tocc = T.fp[ts] ? (T.fp[ts].cols[nc] || []).some(([r1, r2]) => nr >= r1 && nr <= r2) : true;
    if (tsh && !tocc && !tZones[ts]?.has(c.cell) && tsh.formula(c.cell) == null && tsh.value(c.cell).k === "blank" && !merged) {
      items.push({ ss: ts, sa: c.cell, ts, ta: c.cell, cat: "note", src: c.value, val: c.value, action: "copy", note: "ملاحظة المعلم" }); c.carried = true; c.msg += " ← نُقلت إلى الموقع نفسه."; }
    else { c.carried = false; c.msg += " ← تعذّر نقلها (الموقع مستخدم في القالب الجديد)."; }
  }
  // Prism Boost state: never switched on without the teacher's explicit choice. Older versions either store
  // «غير مفعّل» (Final, Signature) or have no Boost at all (Intelligence); the 1.4 template default is «مفعّل».
  { const key = "Prism Info!F70"; let it = items.find((i) => i.ts + "!" + i.ta === key);
    if (!it) { it = { ss: null, sa: null, ts: "Prism Info", ta: "F70", cat: "setting", src: BLANK, val: BLANK, action: "boost", note: null, hasFormula: false }; items.push(it); }
    const src = it.src.k === "blank" ? null : String(it.src.v).trim();
    res.boost = { source: src, needsChoice: src !== BOOST_ON, choice: src === BOOST_ON ? "on" : "off", chosenBy: src === BOOST_ON ? "source" : "default-keep" };
    it.action = "boost"; applyBoost(res, it); }
  res.plan = items; planFileKey(res, P); planLegacy(res, P); res.lost = lost; return res;
}

// ---------- work-file key (SP-IMPACT 1.5) ----------
// Each teacher's working copy carries its own random key (Prism Info!F120), never a fixed key from the distributed
// template. Upgrading keeps the key (so links already sent keep working); a copy prepared for another teacher or school
// gets a new one. F121 stores a print of the school + subject names when the key was made, to detect such copies.
// The key is not a secret and proves nothing about students: it only stops results meant for one file counting in another.
const item = (res, ts, ta) => res.plan.find((i) => i.ts === ts && i.ta === ta);
function ensureItem(res, ts, ta, cat) { let it = item(res, ts, ta);
  if (!it) { it = { ss: null, sa: null, ts, ta, cat, src: BLANK, val: BLANK, action: "copy", note: null, hasFormula: false }; res.plan.push(it); } return it; }
const txt = (v) => (v && v.k !== "blank" ? String(v.v) : "");
function planFileKey(res, P) {
  const kIt = ensureItem(res, "Prism Info", "F120", "filekey"), pIt = ensureItem(res, "Prism Info", "F121", "filekey");
  const srcKey = txt(kIt.src).trim().toUpperCase(), printSaved = txt(pIt.src).trim();
  const printNow = ownerPrint(txt(item(res, "Prism Info", "D7")?.val), txt(item(res, "Prism Info", "L7")?.val));
  const fromKeyed = isKeyed(P); const from = !fromKeyed ? "none" : srcKey === "" ? "blank" : !KEY_RE.test(srcKey) ? "invalid" : DEMO_KEYS.includes(srcKey) ? "demo" : "valid";
  const mismatch = from === "valid" && printSaved !== "" && printNow !== "" && printSaved !== printNow;
  res.fileKey = { from, sourceKey: fromKeyed ? srcKey : null, printSaved: printSaved || null, printNow: printNow || null, mismatch,
    needsChoice: mismatch, canFork: from === "valid", choice: from === "valid" && !mismatch ? "mine" : null, chosenBy: from === "valid" && !mismatch ? "default-keep" : null, freshKey: newKey() };
  applyFileKey(res); }
function applyFileKey(res) { const f = res.fileKey; const kIt = item(res, "Prism Info", "F120"), pIt = item(res, "Prism Info", "F121");
  const keep = f.from === "valid" && f.choice === "mine"; f.key = keep ? f.sourceKey : f.freshKey; f.mode = keep ? "keep" : "new";
  kIt.action = pIt.action = "key"; kIt.val = { k: "s", v: f.key }; pIt.val = f.printNow ? { k: "s", v: f.printNow } : BLANK;
  // previous keys of this file (F126): results already in the inbox under the old key stay counted; new ones are rejected
  const vIt = ensureItem(res, "Prism Info", "F126", "filekey"); const prev = txt(vIt.src).split(/[|,\s]+/).filter((k) => KEY_RE.test(k));
  if (!keep && KEY_RE.test(f.sourceKey || "") && !prev.includes(f.sourceKey)) prev.push(f.sourceKey);
  f.prevKeys = prev; vIt.action = "key"; vIt.val = prev.length ? { k: "s", v: prev.join("|") } : BLANK; vIt.note = prev.length ? "مفاتيح سابقة لهذا الملف" : null;
  // inbox rows carrying a previous key and no teacher review → «✓ معتمدة سابقًا (ترحيل)» (exactly as they were counted)
  f.carriedRows = 0; for (let r = 187; r <= 1186; r++) { const b = item(res, "Prism Intelligence", "B" + r); const m = b && /PBR2\|[^|\s]+\|([2-9A-HJ-NP-Z]{6})\|/.exec(txt(b.val)); if (!m) continue;
    const u = ensureItem(res, "Prism Intelligence", "U" + r, "review"); const hasReview = txt(u.src).trim() !== "" && u.action !== "prevkey";
    if (!keep && prev.includes(m[1]) && !hasReview) { u.val = { k: "s", v: MIGRATED_LABEL }; u.action = "prevkey"; u.note = "نتيجة بمفتاح سابق كانت في الصندوق قبل تغيير المفتاح: بقيت محتسبة"; f.carriedRows++; }
    else if (u.action === "prevkey") { u.val = u.src; u.action = "copy"; u.note = null; } }
  f.reason = keep ? (f.chosenBy === "teacher" ? "أكّد المعلم أن هذا ملفه نفسه (تغيّر اسم المدرسة أو المادة فقط): بقي المفتاح وحُدّثت بصمة الهوية" : "بقي مفتاح ملفك كما هو؛ روابط المتابعة التي أرسلتها سابقًا تبقى صالحة")
    : f.from === "none" ? "أول مفتاح لهذا الملف (إصداره السابق لا يدعم المفاتيح)؛ أُنشئ عشوائيًا على هذا الجهاز"
    : f.from === "blank" ? "الملف لم يكن مهيأً بمفتاح؛ أُنشئ له مفتاح جديد" : f.from === "invalid" ? `المفتاح السابق «${f.sourceKey}» غير صالح (عُدّل يدويًا؟)؛ أُنشئ مفتاح جديد`
    : f.from === "demo" ? "الملف يحمل مفتاح نسخة العرض التجريبية الموزّع؛ أُنشئ مفتاح مستقل لنسخة عملك"
    : "نسخة عمل مستقلة لمعلم أو مدرسة أخرى (باختيار المعلم): مفتاح جديد؛ نتائج روابط الملف الأصلي لن تُحتسب في هذه النسخة";
  kIt.note = f.reason; pIt.note = "بصمة هوية الملف (المدرسة والمادة) عند إنشاء/تأكيد المفتاح"; }
// teacher's explicit decision: "mine" = same file (keep key), "fork" = independent working copy for another teacher/school (new key)
export function setKeyChoice(res, choice) { const f = res.fileKey; if (!f || !f.canFork || !["mine", "fork"].includes(choice)) return; f.choice = choice; f.chosenBy = "teacher"; f.needsChoice = false; applyFileKey(res); }

// ---------- results from links issued before 1.5 (PBR1, no file key) ----------
// In 1.5 such a message waits for the teacher's approval. Messages already in the file were counted by the earlier
// version; by default they are marked «معتمدة سابقًا (ترحيل)» so that every level stays exactly as it was. The teacher
// may instead leave them pending. Rows with a teacher review are never touched.
function planLegacy(res, P) { if (isKeyed(P)) { res.legacy = null; return; } const rows = [];
  for (let r = 187; r <= 1186; r++) { const b = item(res, "Prism Intelligence", "B" + r); if (!b || !/PBR1\|/.test(txt(b.val))) continue;
    const u = item(res, "Prism Intelligence", "U" + r); if (u && txt(u.val).trim() !== "") continue; rows.push(r); }
  res.legacy = { count: rows.length, rows, choice: "approve", chosenBy: "default" }; applyLegacy(res); }
function applyLegacy(res) { const L = res.legacy; if (!L) return;
  for (const r of L.rows) { const it = ensureItem(res, "Prism Intelligence", "U" + r, "review");
    if (L.choice === "approve") { it.val = { k: "s", v: MIGRATED_LABEL }; it.action = "legacy"; it.note = "رسالة سابقة احتُسبت في الإصدار السابق: اعتُمدت كما احتُسبت"; }
    else { it.val = it.src; it.action = "copy"; it.note = null; } } }
export function setLegacy(res, choice) { if (!res.legacy || !["approve", "pending"].includes(choice)) return; res.legacy.choice = choice; res.legacy.chosenBy = "teacher"; applyLegacy(res); }

// a fresh, empty working copy of the latest template with its own key (for a new teacher / school / year)
export async function newWorkCopy(templateBytes) { const tpl = await Book.open(templateBytes); const sh = await tpl.sheet("Prism Info");
  const key = newKey(); sh.set("F120", { k: "s", v: key }); const list = [];
  for (const [name, en] of tpl.entries) list.push(name === sh.info.path ? { name, data: stripCache(sh.serialize()) } : isSheetPart(name) ? { name, data: stripCache(await tpl.text(name)) } : en);
  return { key, bytes: await writeZip(list) }; }
export const BOOST_ON = "مفعّل", BOOST_OFF = "غير مفعّل";
function applyBoost(res, it = res.plan.find((i) => i.ts === "Prism Info" && i.ta === "F70")) {
  const b = res.boost; it.val = { k: "s", v: b.choice === "on" ? BOOST_ON : BOOST_OFF };
  it.note = b.source === BOOST_ON ? "Prism Boost مفعّل في ملفك وبقي مفعّلًا" : b.chosenBy === "teacher" && b.choice === "on" ? `فعّله المعلم صراحةً أثناء الترقية (كان «${b.source || "غير موجود في هذا الإصدار"}»)`
    : `بقي «غير مفعّل» (كان «${b.source || "غير موجود في هذا الإصدار"}»)؛ لا يُفعَّل إلا باختيار المعلم`; }
// teacher's explicit decision (UI radio / CLI --boost=on|off); only meaningful when the source was not already on
export function setBoost(res, choice) { if (!res.boost || !res.boost.needsChoice || !["on", "off"].includes(choice)) return; res.boost.choice = choice; res.boost.chosenBy = "teacher"; applyBoost(res); }
function mergedChild(sh, a) { const { r, c } = splitAddr(a); for (const m of sh.merges) { const [x, y = x] = m.split(":"); const A = splitAddr(x), B = splitAddr(y); if (r >= A.r && r <= B.r && c >= A.c && c <= B.c) return !(r === A.r && c === A.c); } return false; }

// ---------- write ----------
// Cached formula results in the template describe an EMPTY workbook. They are removed from every sheet so that
// Excel (fullCalcOnLoad) and any other app compute everything from the migrated data, never from stale results.
export const stripCache = (xml) => xml.replace(/<c ([^>]*?)>(<f\b[^>]*?(?:\/>|>[^<]*<\/f>))<v>[^<]*<\/v><\/c>/g, (m, a, f) => `<c ${a.replace(/\s?t="(str|n|b|e)"/, "")}>${f}</c>`);
const isSheetPart = (n) => /^xl\/worksheets\/sheet\d+\.xml$/.test(n);
export async function build(res, templateBytes) {
  const tpl = await Book.open(templateBytes); const changed = new Map();
  for (const it of res.plan) { const sh = await tpl.sheet(it.ts); const cur = sh.value(it.ta);
    if (it.val.f == null && eq(cur, it.val) && sh.formula(it.ta) == null) continue; sh.set(it.ta, it.val); changed.set(it.ts, sh); }
  const list = []; for (const [name, en] of tpl.entries) {
    const s = [...changed.values()].find((x) => x.info.path === name);
    if (s) list.push({ name, data: stripCache(s.serialize()) });
    else if (isSheetPart(name)) list.push({ name, data: stripCache(await tpl.text(name)) });
    else list.push(en); }
  return writeZip(list);
}

// ---------- 4 · Integrity Check ----------
export async function verify(res, outBytes, templateBytes) {
  const checks = []; const add = (id, ok, detail) => checks.push({ id, ok, detail });
  let out; try { out = await Book.open(outBytes); for (const en of out.entries.values()) await entryBytes(en); add("zip", true, out.entries.size + " جزءًا سليمًا (CRC)"); }
  catch (e) { add("zip", false, String(e.message || e)); return { ok: false, checks }; }
  const tpl = await Book.open(templateBytes);
  add("sheets", JSON.stringify(out.sheets.map((s) => [s.name, s.state])) === JSON.stringify(tpl.sheets.map((s) => [s.name, s.state])), out.sheets.length + " صفحة بالترتيب والحالة نفسيهما");
  add("names", JSON.stringify(out.names) === JSON.stringify(tpl.names), out.names.length + " اسمًا معرّفًا مطابقًا للقالب");
  add("calc", /fullCalcOnLoad="1"/.test(out.calcPr), "إعادة الحساب الكامل عند الفتح مفعّلة");
  let parts = 0, sheetsSame = 0, partsBad = []; const touched = new Set(res.plan.map((i) => i.ts));
  for (const [name, en] of tpl.entries) { const o = out.entries.get(name); if (!o) { partsBad.push(name); continue; }
    if (isSheetPart(name)) { if ([...touched].some((t) => tpl.sheetInfo(t)?.path === name)) continue;
      if (await out.text(name) === stripCache(await tpl.text(name))) sheetsSame++; else partsBad.push(name); continue; }
    parts++; if (o.crc !== en.crc || o.size !== en.size) partsBad.push(name); }
  add("parts", partsBad.length === 0 && out.entries.size === tpl.entries.size, `${parts} جزءًا (تنسيقات، رسوم، صور، تحققات…) مطابقة بايتًا ببايت للقالب، و${sheetsSame} صفحات غير معدّلة مطابقة للقالب` + (partsBad.length ? " — مختلفة: " + partsBad.join(", ") : ""));
  { let leftover = 0; for (const n of out.partNames()) if (isSheetPart(n)) leftover += ((await out.text(n)).match(/<\/f><v>/g) || []).length;
    add("fresh", leftover === 0, leftover ? leftover + " نتيجة محفوظة قديمة بقيت" : "لا نتائج محفوظة قديمة: كل المعادلات تُحسب من بياناتك عند الفتح"); }
  // formulas & non-planned cells identical to template in edited sheets
  const planned = new Map(); for (const i of res.plan) planned.set(i.ts + "!" + i.ta, i);
  let fCount = 0, fBad = [], cellBad = [];
  for (const ts of touched) { const a = await tpl.sheet(ts), b = await out.sheet(ts);
    for (const c of a.cells.values()) { const k = ts + "!" + c.a; const oc = b.get(c.a);
      if (planned.has(k)) continue;
      if (!oc) { cellBad.push(k); continue; }
      if (c.f != null) { fCount++; if (normFormula(a.formula(c.a)) !== normFormula(b.formula(c.a))) fBad.push(k); }
      else if (!eq(a.value(c.a), b.value(c.a)) || c.s !== oc.s) cellBad.push(k); }
    for (const c of b.cells.values()) if (!a.get(c.a) && !planned.has(ts + "!" + c.a)) cellBad.push(ts + "!" + c.a + "(+)"); }
  add("formulas", fBad.length === 0, `${fCount} معادلة في الصفحات المحدّثة مطابقة للقالب` + (fBad.length ? " — مختلفة: " + fBad.slice(0, 10).join(", ") : ""));
  add("untouched", cellBad.length === 0, cellBad.length ? "خلايا تغيّرت خارج الخطة: " + cellBad.slice(0, 10).join(", ") : "لا تغيير خارج خلايا الإدخال المخطط لها");
  // data: every planned value landed, and equals the source (field by field)
  let ok = 0, bad = []; for (const i of res.plan) { const sh = await out.sheet(i.ts); const got = sh.value(i.ta); const fx = sh.formula(i.ta);
    const want = i.val; const good = want.f != null ? normFormula(fx) === normFormula(want.f) : eq(got, want) && fx == null; if (good) ok++; else bad.push(`${i.ts}!${i.ta}: متوقع «${show(want)}» وُجد «${show(got)}»`); }
  add("data", bad.length === 0, `${ok}/${res.plan.length} خلية بيانات مطابقة` + (bad.length ? " — " + bad.slice(0, 8).join(" | ") : ""));
  if (res.fileKey) { const k = (await out.sheet("Prism Info")).value("F120"); const kv = k.k === "s" ? k.v : "";
    add("filekey", kv === res.fileKey.key && KEY_RE.test(kv) && !DEMO_KEYS.includes(kv), res.fileKey.mode === "keep" ? "مفتاح ملف العمل بقي كما هو" : "مفتاح ملف عمل جديد ومستقل (ليس مفتاح القالب أو نسخة العرض)"); }
  const srcSum = await summarize(res.book, res.profile, "src", res), outSum = await summarize(out, null, "out", res);
  const newFeat = !res.plan.some((i) => i.cat === "impact-code"); if (newFeat) { srcSum.totals.codes = outSum.totals.codes = "جديد"; }
  const sumOk = JSON.stringify(srcSum.totals) === JSON.stringify(outSum.totals);
  add("summary", sumOk, "ملخص البيانات (طلاب، درجات، غياب، أصفار، رموز، رسائل…) متطابق قبل وبعد");
  const perStudent = compareStudents(srcSum.students, outSum.students); add("students", perStudent.bad.length === 0, `${perStudent.ok} طالبًا × ${perStudent.fields} حقلًا مطابقة` + (perStudent.bad.length ? " — " + perStudent.bad.slice(0, 6).join(" | ") : ""));
  return { ok: checks.every((c) => c.ok), checks, srcSummary: srcSum.totals, outSummary: outSum.totals, perStudent };
}

// per-student records (by grade sheet + row) and totals
const FIELDS = ["B", "C", "D", "E", "F", "G", "I", "J", "AL", "AM", "BE", "BF"];
export async function summarize(book, profile, which, res) {
  const students = {}; const t = { students: 0, marks: 0, absent: 0, zeros: 0, blanksInRoster: 0, followUps: 0, codes: 0, inbox: 0, reviews: 0, reassess: 0, teachers: 0, sections: 0 };
  // for the source, read fields through the plan's address mapping so remapped versions compare like-for-like
  const planBy = new Map(); for (const i of res.plan) planBy.set(i.ts + "!" + i.ta, i);
  const val = async (ts, ta) => { if (which === "src") { const i = planBy.get(ts + "!" + ta); return i ? i.val : null; } const sh = await book.sheet(ts); if (!sh) return null;
    const f = sh.formula(ta); if (f == null) return sh.value(ta);
    // a teacher formula in an input cell is written without a cached result (Excel computes it on open):
    // it counts as identical when the formula itself was transferred exactly
    const i = planBy.get(ts + "!" + ta); return i && i.val.f != null && normFormula(i.val.f) === normFormula(f) ? i.val : { k: "s", v: "ƒ=" + f }; };
  for (const g of ["Entry G7", "Entry G8", "Entry G9"]) for (let r = 6; r <= 255; r++) {
    const name = await val(g, "B" + r); if (!name || name.k === "blank") continue; t.students++; const rec = {};
    for (const c of FIELDS) { const v = await val(g, c + r); rec[c] = v ? show(v) : "—"; }
    for (const c of ["D", "E", "F", "G", "I", "J"]) { const v = await val(g, c + r); if (!v || v.k === "blank") t.blanksInRoster++; else if (v.v === "غ") t.absent++; else { t.marks++; if (v.k === "n" && +v.v === 0) t.zeros++; } }
    for (const c of ["AL", "AM"]) { const v = await val(g, c + r); if (v && v.k !== "blank") t.followUps++; }
    { const v = await val(g, "BE" + r); if (v && v.k !== "blank") t.codes++; }
    students[g + "#" + r] = rec; }
  for (let r = 187; r <= 1186; r++) { const v = await val("Prism Intelligence", "B" + r); if (v && v.k !== "blank") t.inbox++; const w = await val("Prism Intelligence", "U" + r); if (w && w.k !== "blank") t.reviews++; }
  for (let r = 141; r <= 180; r++) { const v = await val("Prism Intelligence", "B" + r); if (v && v.k !== "blank") t.reassess++; }
  for (let r = 34; r <= 43; r++) for (const c of ["C", "I", "O"]) { const v = await val("Prism Info", c + r); if (v && v.k !== "blank") t.sections++; }
  for (let r = 34; r <= 43; r++) for (const c of ["E", "K", "Q"]) { const v = await val("Prism Info", c + r); if (v && v.k !== "blank") t.teachers++; }
  return { totals: t, students };
}
function compareStudents(a, b) { let ok = 0, bad = []; const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
  for (const k of keys) { const x = a[k], y = b[k]; if (!x || !y) { bad.push(k + (x ? " مفقود في الناتج" : " زائد في الناتج")); continue; }
    const diffs = FIELDS.filter((f) => x[f] !== "—" && x[f] !== y[f]); /* "—" = field absent in the source version (new feature → template default) */ if (diffs.length) bad.push(k + ": " + diffs.map((f) => `${f} «${x[f]}»≠«${y[f]}»`).join(", ")); else ok++; }
  return { ok, bad, fields: FIELDS.length };
}

// ---------- full pipeline (two phases so the teacher reviews findings before anything is built) ----------
export async function prepare(sourceBytes, templateBytes, profiles, { onStage = () => {} } = {}) {
  const t0 = Date.now(); onStage("check");
  const res = await analyze(sourceBytes, profiles); res.t0 = t0; if (res.blockers.length) return res;
  onStage("backup"); res.backup = { sha256: res.source.sha256, size: res.source.size };
  onStage("map"); const T = targetOf(profiles); res.targetLabel = T.label; res.tplBook = await Book.open(templateBytes);
  await plan(res, { profile: T, book: res.tplBook });
  res.preview = (await summarize(res.book, res.profile, "src", res)).totals;
  res.defaultsUpdated = res.plan.filter((i) => i.action === "default").map((i) => ({ cell: i.ts + "!" + i.ta, note: i.note }));
  res.needsAck = res.customizations.some((c) => c.carried === false) || res.lost.length > 0;
  return res;
}
export async function execute(res, templateBytes, { acknowledged = false, boost, keyChoice, legacy, onStage = () => {} } = {}) {
  if (res.blockers.length) return finish(res, null); if (boost) setBoost(res, boost); if (keyChoice) setKeyChoice(res, keyChoice); if (legacy) setLegacy(res, legacy);
  if (res.fileKey?.needsChoice) { res.awaitingKeyChoice = true; return finish(res, null); } res.awaitingKeyChoice = false;
  if (res.needsAck && !acknowledged) { res.awaitingAck = true; return finish(res, null); }
  res.acknowledged = !!res.needsAck; onStage("build"); const out = await build(res, templateBytes);
  onStage("verify"); const v = await verify(res, out, templateBytes); res.verify = v;
  if (!v.ok) { res.blockers.push({ code: "INTEGRITY_FAILED", msg: "فشل التحقق النهائي من سلامة الملف الناتج؛ لم يُسمح بتنزيله. نسختك الأصلية لم تُمس." }); return finish(res, null); }
  onStage("release"); res.output = { sha256: await sha256(out), size: out.length };
  return finish(res, out);
}
export async function runSync(sourceBytes, templateBytes, profiles, opts = {}) {
  const res = await prepare(sourceBytes, templateBytes, profiles, opts); return execute(res, templateBytes, opts);
}
export function publicView(res) { const r = { ...res }; for (const k of ["book", "profile", "fp", "tplBook", "t0"]) delete r[k];
  r.ms = Date.now() - (res.t0 || Date.now()); r.targetLabel = res.targetLabel; if (r.fileKey) r.fileKey = { ...r.fileKey, freshKey: undefined }; if (r.legacy) r.legacy = { ...r.legacy, rows: undefined }; r.engine = SYNC_VERSION; r.planCount = res.plan?.length || 0;
  r.planByCategory = (res.plan || []).reduce((m, i) => ((m[i.cat] = (m[i.cat] || 0) + 1), m), {}); r.plan = undefined; return r; }
function finish(res, out) { const r = publicView(res); r.ok = !!out; return { result: r, bytes: out }; }
export { CAT_AR };
