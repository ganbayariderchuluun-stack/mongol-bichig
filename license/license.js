// Монгол бичиг — лицензийн шалгалт (хөтөч / Office Add-in / Node 20+).
// MB1 (офлайн, keygen.js): base64url("MB1|serial|нэр|YYYY-MM-DD") + "." + base64url(ECDSA P-256 / SHA-256, r||s) — үндсэн түлхүүр MB_PUB.
// MB2 (онлайн, Gmail, server/): base64url("MB2|gmail|дуусах|төхөөрөмж|интернэтгүй хүчинтэй огноо") + "." + гарын үсэг — серверийн түлхүүр MB_SERVER_PUB.
//   Хөтөчид компьютерийн код (Windows-ийн диск/нэр) авах боломжгүй тул энэ хөтөчид санамсаргүй 16 hex код үүсгэж
//   localStorage-д хадгална — хөтөч (Chromebook) бүр нэг «компьютер»-т тооцогдоно.
// MB_PUB, MB_SERVER_PUB, MB_PRODUCT.licenseServer-ийг энэ файлаас өмнө ачаална (build-web.js үүсгэнэ).
(function (root) {
  const TRIAL_DAYS = 14;
  const K_LIC = 'mb.license', K_TRIAL = 'mb.trialStart', K_DEV = 'mb.device', K_CHECKED = 'mb.checked';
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
  const isYmd = s => /^\d{4}-\d{2}-\d{2}$/.test(s || '');
  const st0 = store => store || root.localStorage;

  // Энэ хөтчийн «компьютерийн код» (16 том hex) — сервер ийм хэлбэр шаардана
  function deviceId(store) {
    store = st0(store);
    let d = store.getItem(K_DEV);
    if (!/^[0-9A-F]{16}$/.test(d || '')) {
      const b = new Uint8Array(8);
      (root.crypto || require('crypto').webcrypto).getRandomValues(b);
      d = Array.from(b, x => x.toString(16).padStart(2, '0')).join('').toUpperCase();
      store.setItem(K_DEV, d);
    }
    return d;
  }

  // Түлхүүрийн гарын үсэг, хэлбэрийг шалгана (хугацааг биш). MB2 бол энэ төхөөрөмжид олгогдсон байх ёстой.
  async function verifyKey(key, pubJwk, store) {
    const m = /^([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(String(key || '').replace(/\s+/g, ''));
    if (!m) return { ok: false, reason: 'Түлхүүрийн хэлбэр буруу байна.' };
    const payload = b64uToBytes(m[1]), sig = b64uToBytes(m[2]);
    if (sig.length !== 64) return { ok: false, reason: 'Түлхүүр буруу байна.' };
    const f = new TextDecoder().decode(payload).split('|');
    let jwk, r;
    if (f[0] === 'MB1' && f.length === 4 && isYmd(f[3])) { jwk = pubJwk || root.MB_PUB; r = { kind: 'MB1', serial: f[1], name: f[2], expires: f[3] }; }
    else if (f[0] === 'MB2' && f.length === 5 && isYmd(f[2]) && isYmd(f[4])) { jwk = root.MB_SERVER_PUB; r = { kind: 'MB2', name: f[1], email: f[1], expires: f[2], device: f[3], validUntil: f[4] }; }
    else return { ok: false, reason: 'Түлхүүрийн хувилбар танигдсангүй.' };
    if (!jwk) return { ok: false, reason: 'Түлхүүр буруу байна.' };
    const pub = await subtle.importKey('jwk', jwk, { name: 'ECDSA', namedCurve: 'P-256' }, false, ['verify']);
    const good = await subtle.verify({ name: 'ECDSA', hash: 'SHA-256' }, pub, sig, payload);
    if (!good) return { ok: false, reason: 'Түлхүүр буруу байна.' };
    if (r.kind === 'MB2' && r.device !== deviceId(store)) return { ok: false, reason: 'Энэ түлхүүр өөр төхөөрөмжид олгогдсон байна.' };
    return { ok: true, ...r };
  }

  // Одоогийн төлөв: {state:'licensed'|'stale'|'trial'|'expired'|'trial-over', kind, ...}
  //   stale = онлайн лиценз 30+ хоног интернэтгүй — нэг удаа «Шинэчлэх» хэрэгтэй.
  async function status(store) {
    store = st0(store);
    const key = store.getItem(K_LIC);
    let lic = null;
    if (key) {
      lic = await verifyKey(key, null, store);
      if (lic.ok) {
        const left = Math.round((parseYmd(lic.expires) - today()) / DAY);
        const base = { name: lic.name, expires: lic.expires, serial: lic.serial, kind: lic.kind, daysLeft: left };
        if (left < 0) return { state: 'expired', ...base, canUse: false };
        if (lic.kind === 'MB2' && parseYmd(lic.validUntil) < today()) return { state: 'stale', ...base, canUse: false };
        return { state: 'licensed', ...base, canUse: true };
      }
    }
    let start = store.getItem(K_TRIAL);
    if (!start) { start = ymd(today()); store.setItem(K_TRIAL, start); }
    const left = TRIAL_DAYS - Math.round((today() - parseYmd(start)) / DAY);
    if (left > 0) return { state: 'trial', daysLeft: left, canUse: true };
    return { state: 'trial-over', canUse: false };
  }

  // Офлайн (MB1) түлхүүр оруулах
  async function activate(key, store) {
    store = st0(store);
    const r = await verifyKey(key, null, store);
    if (!r.ok) return r;
    if (parseYmd(r.expires) < today()) return { ok: false, reason: 'Энэ түлхүүрийн хугацаа ' + r.expires + '-нд дууссан байна.' };
    store.setItem(K_LIC, String(key).replace(/\s+/g, ''));
    return r;
  }

  function deactivate(store) { st0(store).removeItem(K_LIC); }

  // ---------------------------------------------------------------- онлайн (Gmail)
  function server() { return String((root.MB_PRODUCT && root.MB_PRODUCT.licenseServer) || root.MB_LICENSE_SERVER || '').replace(/\/+$/, ''); }

  async function post(path, body) {
    if (!server()) return { status: 0, error: 'Онлайн идэвхжүүлэлт тохируулаагүй байна.' };
    try {
      const res = await fetch(server() + path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
      let j = {};
      try { j = await res.json(); } catch { }
      return { status: res.status, ...j, error: j.error || (res.ok ? '' : 'Серверийн алдаа (' + res.status + ').') };
    } catch {
      return { status: 0, error: 'Лицензийн сервертэй холбогдож чадсангүй. Интернэтээ шалгана уу.' };
    }
  }

  async function save(token, store) {
    const r = await verifyKey(token, null, store);
    if (!r.ok || r.kind !== 'MB2') throw new Error('Серверээс ирсэн түлхүүр буруу байна.');
    store.setItem(K_LIC, token);
    store.setItem(K_CHECKED, ymd(today()));
  }

  function sendCode(email) { return post('/api/code', { email: String(email || '').trim() }); }

  async function activateOnline(email, code, store) {
    store = st0(store);
    const r = await post('/api/activate', { email: String(email || '').trim(), code: String(code || '').trim(), device: deviceId(store), name: deviceName() });
    if (r.status === 200) await save(r.token, store);
    return r;
  }

  // 0 = шинэчилсэн, 1 = онлайн түлхүүр алга, 2 = холбогдсонгүй, 3 = цуцлагдсан
  async function refresh(store) {
    store = st0(store);
    const key = store.getItem(K_LIC);
    const k = key ? await verifyKey(key, null, store) : { ok: false };
    if (!k.ok || k.kind !== 'MB2') return { code: 1 };
    const r = await post('/api/refresh', { token: key });
    if (r.status === 200) { await save(r.token, store); return { code: 0 }; }
    if (r.status === 403 && r.revoked) { store.removeItem(K_LIC); store.setItem(K_CHECKED, ymd(today())); return { code: 3, error: r.error }; }
    return { code: 2, error: r.error };
  }

  // Онлайн түлхүүрийг өдөрт нэг удаа (чимээгүй) шинэчилнэ — админ хугацаа сунгасныг татна
  async function dailyRefresh(store) {
    store = st0(store);
    if (store.getItem(K_CHECKED) === ymd(today())) return { code: -1 };
    return refresh(store);
  }

  async function release(store) {
    store = st0(store);
    const r = await post('/api/release', { token: store.getItem(K_LIC) || '' });
    if (r.status === 200) { store.removeItem(K_LIC); store.removeItem(K_CHECKED); }
    return r;
  }

  // Үгийн санд үг санал болгох: {kind:'conv'|'spell', cyr, mn, note}. Лицензтэй бол түлхүүрийг хавсаргана (админд хэнээс ирснийг харуулна).
  async function suggest(word, store) {
    store = st0(store);
    const key = store.getItem(K_LIC) || '';
    const k = key ? await verifyKey(key, null, store).catch(() => null) : null;
    return post('/api/suggest', { ...word, token: k && k.ok && k.kind === 'MB2' ? key : '' });
  }

  function deviceName() {
    const ua = (root.navigator && root.navigator.userAgent) || '';
    const os = /CrOS/.test(ua) ? 'Chromebook' : /Mac OS X/.test(ua) ? 'Mac' : /Windows/.test(ua) ? 'Windows' : /Android/.test(ua) ? 'Android' : /iPhone|iPad/.test(ua) ? 'iOS' : /Linux/.test(ua) ? 'Linux' : 'Хөтөч';
    return os + ' (вэб)';
  }

  const api = { verifyKey, status, activate, deactivate, deviceId, sendCode, activateOnline, refresh, dailyRefresh, release, suggest, server, TRIAL_DAYS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.MBLicense = api;
})(typeof window !== 'undefined' ? window : globalThis);
