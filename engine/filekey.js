// Prism Sync · SP-IMPACT 1.5 work-file key + identity fingerprint (shared with the 1.5 workbook builder).
// The key identifies a teacher's WORK FILE (not a student) so Prism Boost results are counted only in the file that
// issued the link. It is not secret and not an anti-forgery or identity measure.
export const KEY_ALPHA = "23456789ABCDEFGHJKLMNPQRSTUVWXYZ"; // no 0/1/I/O — same alphabet as follow-up codes
export const KEY_RE = /^[2-9A-HJ-NP-Z]{6}$/;
export const DEMO_KEYS = ["D3M7Q2"]; // keys shipped inside distributed sample files → never kept for a real work file
export function newKey() { const a = new Uint8Array(6); crypto.getRandomValues(a); return Array.from(a, (b) => KEY_ALPHA[b % 32]).join(""); } // 256 % 32 = 0 → uniform
// Identity fingerprint of a work file = school name (Prism Info!D7) + subject (Prism Info!L7). Mirrors the Excel formula in
// Prism Info!F122 exactly: TRIM (spaces only, inner runs collapsed), "|" separator, padded with "~" to 60 UTF-16 units,
// Σ UNICODE(char_i) × prime_i, MOD 999983, 6 digits.
export const PRIMES = [2,3,5,7,11,13,17,19,23,29,31,37,41,43,47,53,59,61,67,71,73,79,83,89,97,101,103,107,109,113,127,131,137,139,149,151,157,163,167,173,179,181,191,193,197,199,211,223,227,229,233,239,241,251,257,263,269,271,277,281];
const xlTrim = (s) => String(s ?? "").replace(/^ +| +$/g, "").replace(/ {2,}/g, " ");
export function ownerPrint(school, subject) {
  const a = xlTrim(school), b = xlTrim(subject); if (a === "" && b === "") return "";
  const t = (a + "|" + b + "~".repeat(60)).slice(0, 60); let v = 0; for (let i = 0; i < 60; i++) v += t.charCodeAt(i) * PRIMES[i];
  return String(v % 999983).padStart(6, "0");
}
export const APPROVE_LABEL = "✓ اعتماد كما وردت", MIGRATED_LABEL = "✓ معتمدة سابقًا (ترحيل)";
