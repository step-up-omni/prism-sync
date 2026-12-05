// Prism Sync · declarative migration map (source version → the current SP-IMPACT target, 1.5.1 in this build).
// Default rule: a teacher-input cell present at the same address in both versions (label-verified at build time,
// see tools/verify-map.mjs) is copied as-is. The entries below are the exceptions, each verified by hand.
export const TARGET = "impact-1.5.1"; // default target; an installed update package may bring a newer one (profiles flag isTarget)
// versions whose files carry a work-file key (Prism Info!F120); newer profiles declare it with keyed:true
export const KEYED = new Set(["impact-1.5", "impact-1.5.1"]);
export const isKeyed = (p) => !!p && (p.keyed === true || KEYED.has(p.id));
export const targetOf = (profiles) => profiles.find((p) => p.isTarget) || profiles.find((p) => p.id === TARGET) || profiles[profiles.length - 1];
export const REMAP = {
  "intel-2": {
    "Prism Intelligence!B5": "Prism Intelligence!D5",   // فلتر الصف
    "Prism Intelligence!E5": "Prism Intelligence!H5",   // فلتر الشعبة
    "Prism Intelligence!H5": "Prism Intelligence!L5",   // فلتر المعلم (H5 أصبح فلتر الشعبة في الإصدارات اللاحقة)
    "Prism Intelligence!M5": "Prism Intelligence!S5",   // اختيار الطالب
    "Prism Intelligence!R5": "Prism Intelligence!Q13",  // ماذا لو: المهارة
    "Prism Intelligence!U5": "Prism Intelligence!U13",  // ماذا لو: النسبة المستهدفة
    "Prism Intelligence!I56": "Prism Info!H61",         // حد عدم التوازن (Hidden Gaps)
    "Prism Intelligence!S56": "Prism Info!H62",         // حد القرب من النجاح (Near Pass)
  },
  "final": {
    "Prism Intelligence!I64": "Prism Info!H61",         // حد عدم التوازن (Hidden Gaps)
    "Prism Intelligence!S64": "Prism Info!H62",         // حد القرب من النجاح (Near Pass)
    "Prism Info!L9": "Prism Info!F69",                  // رابط Prism Boost
    "Prism Info!L10": "Prism Info!F70",                 // حالة تفعيل Prism Boost
  },
};
// Category of a TARGET cell (drives the report wording and the safety rules)
export function category(sheet, a) {
  const m = /^([A-Z]+)(\d+)$/.exec(a); const col = m[1], r = +m[2];
  if (/^Entry G\d$/.test(sheet)) {
    if (col === "B") return "student"; if (col === "C") return "section";
    if ("DEFGIJ".includes(col) && col.length === 1) return "mark";
    if (col === "AL" || col === "AM") return "impact-level"; if (col === "BE") return "impact-code"; if (col === "BF") return "impact-setting";
  }
  if (sheet === "Prism Intelligence") {
    if (r >= 141 && r <= 180) return "reassess"; if (r >= 187 && r <= 1186) return col === "U" ? "review" : "inbox";
    return "view";
  }
  if (sheet === "Prism Info") return a === "F120" || a === "F121" || a === "F126" ? "filekey" : "setting";
  return "view";
}
export const CAT_AR = { student: "أسماء الطلاب", section: "الشعب", mark: "الدرجات", "impact-level": "مستويات المتابعة (Impact)", "impact-code": "رموز المتابعة",
  "impact-setting": "إعدادات المتابعة لكل طالب", reassess: "سجل إعادة التقييم", filekey: "مفتاح ملف العمل", inbox: "رسائل نتائج Prism Boost", review: "مراجعات المعلم", setting: "الإعدادات والمعلمون والشعب", view: "اختيارات العرض" };
// Categories where the teacher's value always wins (even if it equals the old default)
export const DATA_CATS = new Set(["student", "section", "mark", "impact-level", "impact-code", "impact-setting", "reassess", "inbox", "review"]);
