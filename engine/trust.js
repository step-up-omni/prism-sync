// Prism Sync · trust anchor for offline update packages (.prismpkg).
// Only packages signed with one of these ECDSA P-256 keys are accepted. The private key never lives in this
// repository: it is held offline by the publisher (Step Up Omni). The app itself is authenticated by HTTPS from its
// own origin; a package is authenticated by this signature, whatever channel it arrived through (USB, WhatsApp, email…).
// To rotate: add the new public key here, ship the app update, then sign packages with the new key; remove the old key later.
export const TRUSTED_KEYS = {
  // production signing keys of Step Up Omni (public keys only), set with Prism Publisher
  "spo-prod-2026": { kty: "EC", crv: "P-256", x: "Py-Gy5qpUSgmlkT62ktOohJ6QLhTx2rYB1ZcUGYF8vo", y: "juKGqFfI3G-MpcDyU5RRBRnKXE-Oiku6-wvvAr8QXu0" },
};
export const BUNDLED_SEQ = 3; // package sequence of the template bundled with this app build (SP-IMPACT 1.5.1)
