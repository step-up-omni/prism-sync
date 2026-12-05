// Prism Sync · offline update package verification (origin + authenticity + integrity + anti-rollback).
// .prismpkg = zip { pkg.json (manifest), pkg.sig (ECDSA P-256/SHA-256 over the exact pkg.json bytes), listed files }.
// The manifest lists the SHA-256 of every other file, so one signature covers the whole package.
import { readZip, entryBytes } from "./zip.js";
import { TRUSTED_KEYS } from "./trust.js";
const b64 = (s) => Uint8Array.from(atob(s.replace(/-/g, "+").replace(/_/g, "/")), (c) => c.charCodeAt(0));
const hex = async (u8) => [...new Uint8Array(await crypto.subtle.digest("SHA-256", u8))].map((b) => b.toString(16).padStart(2, "0")).join("");
const cmpVer = (a, b) => { const x = String(a).split(".").map(Number), y = String(b).split(".").map(Number); for (let i = 0; i < 3; i++) if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) - (y[i] || 0); return 0; };
export const PKG_ERR = {
  FORMAT: "الملف ليس حزمة تحديث Prism Sync صالحة.",
  NO_SIGNATURE: "الحزمة غير موقّعة — رُفضت. تُقبل فقط الحزم الموقّعة من Step Up Omni.",
  UNTRUSTED_KEY: "الحزمة موقّعة بمفتاح غير معتمد — رُفضت. قد تكون من مصدر غير رسمي.",
  BAD_SIGNATURE: "توقيع الحزمة غير صحيح: ليست من Step Up Omni أو عُدّلت بعد توقيعها — رُفضت.",
  HASH_MISMATCH: "محتوى الحزمة لا يطابق ما وُقّع عليه — رُفضت.",
  UNLISTED_FILE: "الحزمة تحتوي ملفًا غير مدرج في البيان الموقّع — رُفضت.",
  MISSING_FILE: "الحزمة ناقصة — رُفضت.",
  ROLLBACK: "الحزمة أقدم من الإصدار المثبّت؛ لا يُسمح بالرجوع إلى إصدار أقدم.",
  SAME: "هذا الإصدار مثبّت بالفعل.",
  APP_TOO_OLD: "الحزمة تحتاج إصدارًا أحدث من تطبيق Prism Sync؛ حدّث التطبيق أولًا.",
  WRONG_APP: "الحزمة ليست لتطبيق Prism Sync.",
};
const fail = (code, extra) => { const e = new Error(PKG_ERR[code] + (extra ? ` (${extra})` : "")); e.code = code; throw e; };
// → { man, files, keyId, sha256 } or throws Error with .code
export async function verifyPackage(buf, { installedSeq = 0, appVersion = "1.0.0", keys = TRUSTED_KEYS } = {}) {
  let z; try { z = readZip(buf); } catch { fail("FORMAT"); }
  if (!z.has("pkg.json")) fail("FORMAT");
  const manBytes = await entryBytes(z.get("pkg.json")); let man; try { man = JSON.parse(new TextDecoder().decode(manBytes)); } catch { fail("FORMAT"); }
  if (man.format !== "prismpkg/2") fail(man.format === "prismpkg/1" ? "NO_SIGNATURE" : "FORMAT");
  if (!z.has("pkg.sig")) fail("NO_SIGNATURE");
  let sig; try { sig = JSON.parse(new TextDecoder().decode(await entryBytes(z.get("pkg.sig")))); } catch { fail("NO_SIGNATURE"); }
  const jwk = keys[sig.keyId]; if (!jwk || sig.keyId !== man.keyId) fail("UNTRUSTED_KEY", sig.keyId);
  const pub = await crypto.subtle.importKey("jwk", { kty: "EC", crv: "P-256", x: jwk.x, y: jwk.y, ext: true }, { name: "ECDSA", namedCurve: "P-256" }, false, ["verify"]);
  let good = false; try { good = await crypto.subtle.verify({ name: "ECDSA", hash: "SHA-256" }, pub, b64(sig.sig), manBytes); } catch { good = false; }
  if (!good) fail("BAD_SIGNATURE");
  // from here on the manifest is authentic
  if (man.app !== "prism-sync") fail("WRONG_APP");
  for (const n of z.keys()) if (n !== "pkg.json" && n !== "pkg.sig" && !(n in man.files)) fail("UNLISTED_FILE", n);
  const files = {}; for (const [n, h] of Object.entries(man.files)) { if (!z.has(n)) fail("MISSING_FILE", n); const b = await entryBytes(z.get(n)); if ((await hex(b)) !== h) fail("HASH_MISMATCH", n); files[n] = b; }
  if (cmpVer(appVersion, man.minApp) < 0) fail("APP_TOO_OLD", man.minApp);
  if (!(Number.isInteger(man.seq) && man.seq > 0)) fail("FORMAT");
  if (man.seq < installedSeq) fail("ROLLBACK", `${man.seq} < ${installedSeq}`);
  if (man.seq === installedSeq) fail("SAME");
  return { man, files, keyId: sig.keyId, sha256: await hex(buf) };
}
