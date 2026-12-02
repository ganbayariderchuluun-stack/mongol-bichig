// Монгол бичиг — лицензийн шалгалт (хөтөч / Office Add-in / Node 20+).
// Түлхүүр: base64url("MB1|serial|нэр|YYYY-MM-DD") + "." + base64url(ECDSA P-256 / SHA-256 гарын үсэг, r||s).
// MB_PUB (license-pub.json-ийн агуулга)-ыг энэ файлаас өмнө ачаална (build нь license-pub.js үүсгэнэ).
(function (root) {
  const TRIAL_DAYS = 14;
  const K_LIC = 'mb.license', K_TRIAL = 'mb.trialStart';
  const subtle = (root.crypto || require('crypto').webcrypto).subtle;
  const DAY = 864e5;

  function b64uToBytes(s) {
    s = s.replace(/-/g, '+').replace(/_/g, '/');
    while (s.length % 4) s += '=';
    const bin = typeof atob === 'function' ? atob(s) : Buffer.from(s, 'base64').toString('binary');
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function today() { const d = new Date(); return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function parseYmd(s) { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); }
  function ymd(d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }

  // Түлхүүрийн гарын үсэг, хэлбэрийг шалгана (хугацааг биш).
  async function verifyKey(key, pubJwk) {
    const m = /^([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(String(key || '').replace(/\s+/g, ''));
    if (!m) return { ok: false, reason: 'Түлхүүрийн хэлбэр буруу байна.' };
    const payload = b64uToBytes(m[1]), sig = b64uToBytes(m[2]);
    if (sig.length !== 64) return { ok: false, reason: 'Түлхүүр буруу байна.' };
    const pub = await subtle.importKey('jwk', pubJwk || root.MB_PUB, { name: 'ECDSA', namedCurve: 'P-256' }, false, ['verify']);
    const good = await subtle.verify({ name: 'ECDSA', hash: 'SHA-256' }, pub, sig, payload);
    if (!good) return { ok: false, reason: 'Түлхүүр буруу байна.' };
    const [ver, serial, name, expires] = new TextDecoder().decode(payload).split('|');
    if (ver !== 'MB1' || !/^\d{4}-\d{2}-\d{2}$/.test(expires || '')) return { ok: false, reason: 'Түлхүүрийн хувилбар танигдсангүй.' };
    return { ok: true, serial, name, expires };
  }

  // Одоогийн төлөв: {state:'licensed'|'trial'|'expired'|'trial-over', ...}
  async function status(store) {
    store = store || root.localStorage;
    const key = store.getItem(K_LIC);
    let lic = null;
    if (key) {
      lic = await verifyKey(key);
      if (lic.ok) {
        const left = Math.round((parseYmd(lic.expires) - today()) / DAY);
        if (left >= 0) return { state: 'licensed', name: lic.name, expires: lic.expires, serial: lic.serial, daysLeft: left, canUse: true };
      }
    }
    let start = store.getItem(K_TRIAL);
    if (!start) { start = ymd(today()); store.setItem(K_TRIAL, start); }
    const left = TRIAL_DAYS - Math.round((today() - parseYmd(start)) / DAY);
    if (lic && lic.ok) return { state: 'expired', name: lic.name, expires: lic.expires, canUse: false };
    if (left > 0) return { state: 'trial', daysLeft: left, canUse: true };
    return { state: 'trial-over', canUse: false };
  }

  async function activate(key, store) {
    store = store || root.localStorage;
    const r = await verifyKey(key);
    if (!r.ok) return r;
    if (parseYmd(r.expires) < today()) return { ok: false, reason: 'Энэ түлхүүрийн хугацаа ' + r.expires + '-нд дууссан байна.' };
    store.setItem(K_LIC, String(key).replace(/\s+/g, ''));
    return r;
  }

  function deactivate(store) { (store || root.localStorage).removeItem(K_LIC); }

  const api = { verifyKey, status, activate, deactivate, TRIAL_DAYS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.MBLicense = api;
})(typeof window !== 'undefined' ? window : globalThis);
