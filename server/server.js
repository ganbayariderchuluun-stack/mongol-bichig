#!/usr/bin/env node
// Монгол бичиг — онлайн лицензийн сервер (Node 20+, гадны сангүй).
//
// Хэрэглэгч програмын «Лиценз» цонхонд Gmail-ээ оруулна → энэ сервер тэр хаяг руу 6 оронтой код илгээнэ →
// кодыг оруулахад тухайн компьютерт уясан, гарын үсэгтэй түлхүүр (MB2) буцаана. Програм өдөрт нэг удаа
// /api/refresh дуудаж түлхүүрээ шинэчилдэг тул админ хугацааг сунгахад шинэ түлхүүр илгээх шаардлагагүй.
//
// MB2 түлхүүр: base64url("MB2|имэйл|дуусах YYYY-MM-DD|төхөөрөмж|хүчинтэй YYYY-MM-DD") + "." + base64url(ECDSA P-256 r||s)
//   «хүчинтэй» = min(дуусах, өнөөдөр + OFFLINE_DAYS): интернэтгүй үед ч ийм хугацаанд ажиллана.
//
// Орчны хувьсагч:
//   PORT (3570)                  DATA_DIR (./data)          ADMIN_PASSWORD (заавал)
//   LICENSE_SERVER_KEY           серверийн хувийн түлхүүр (PEM); эсвэл LICENSE_SERVER_KEY_FILE
//                                (анхдагч %USERPROFILE%\.mongol-bichig\license-server-private.pem)
//   MAIL_MODE=smtp|log           log = кодыг DATA_DIR/mail.log-д бичнэ (тест)
//   SMTP_HOST, SMTP_PORT (465), SMTP_SECURE (1), SMTP_USER, SMTP_PASS, MAIL_FROM
//   OFFLINE_DAYS (30), DEFAULT_DEVICES (2), CONTACT (худалдан авах мэдээлэл — алдааны текстэд)
'use strict';
const http = require('http'), fs = require('fs'), path = require('path'), os = require('os'), crypto = require('crypto');
const mailer = require('./mailer');

const PORT = Number(process.env.PORT || 3570);
const DATA_DIR = path.resolve(process.env.DATA_DIR || path.join(__dirname, 'data'));
const OFFLINE_DAYS = Number(process.env.OFFLINE_DAYS || 30);
const DEFAULT_DEVICES = Number(process.env.DEFAULT_DEVICES || 2);
const ADMIN_PASSWORD = process.env.ADMIN_PASSWORD || '';
const CONTACT = process.env.CONTACT || '';
const CODE_TTL = 10 * 60e3, CODE_TRIES = 5;

if (!ADMIN_PASSWORD) { console.error('ADMIN_PASSWORD тохируулаагүй байна.'); process.exit(1); }
fs.mkdirSync(DATA_DIR, { recursive: true });

// ---------------------------------------------------------------- гарын үсгийн түлхүүр
function loadKey() {
  let pem = process.env.LICENSE_SERVER_KEY;
  if (!pem) {
    const f = process.env.LICENSE_SERVER_KEY_FILE || path.join(os.homedir(), '.mongol-bichig', 'license-server-private.pem');
    if (!fs.existsSync(f)) { console.error('Серверийн хувийн түлхүүр алга: ' + f + '\n  node tools/keygen.js init-server'); process.exit(1); }
    pem = fs.readFileSync(f, 'utf8');
  }
  return crypto.createPrivateKey(pem.replace(/\\n/g, '\n'));
}
const PRIV = loadKey();
const PUB = crypto.createPublicKey(PRIV);
const b64u = b => Buffer.from(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const fromB64u = s => Buffer.from(String(s).replace(/-/g, '+').replace(/_/g, '/'), 'base64');

function sign(fields) {
  const payload = Buffer.from(fields.join('|'), 'utf8');
  return b64u(payload) + '.' + b64u(crypto.sign('sha256', payload, { key: PRIV, dsaEncoding: 'ieee-p1363' }));
}
function verifyToken(tok) {
  const m = /^([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(String(tok || '').trim());
  if (!m) return null;
  const payload = fromB64u(m[1]), sig = fromB64u(m[2]);
  if (sig.length !== 64 || !crypto.verify('sha256', payload, { key: PUB, dsaEncoding: 'ieee-p1363' }, sig)) return null;
  const f = payload.toString('utf8').split('|');
  if (f.length !== 5 || f[0] !== 'MB2') return null;
  return { email: f[1], expires: f[2], device: f[3], validUntil: f[4] };
}

// ---------------------------------------------------------------- өгөгдөл
const DB_FILE = path.join(DATA_DIR, 'licenses.json');
let db = { licenses: {} };
try { db = JSON.parse(fs.readFileSync(DB_FILE, 'utf8')); } catch { }
function save() {
  const tmp = DB_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(db, null, 1));
  fs.renameSync(tmp, DB_FILE);
}
function audit(ev) { try { fs.appendFileSync(path.join(DATA_DIR, 'audit.log'), JSON.stringify({ t: new Date().toISOString(), ...ev }) + '\n'); } catch { } }

// Gmail: том/жижиг үсэг, цэг, +шошго ялгахгүй — нэг хаяг хоёр өөр бичлэгтэй болохоос сэргийлнэ
function normEmail(e) {
  e = String(e || '').trim().toLowerCase();
  const m = /^([^@\s|]+)@([^@\s|]+\.[^@\s|]+)$/.exec(e);
  if (!m) return null;
  let [, u, d] = m;
  if (d === 'googlemail.com') d = 'gmail.com';
  if (d === 'gmail.com') u = u.split('+')[0].replace(/\./g, '');
  return u + '@' + d;
}
const today = () => new Date().toISOString().slice(0, 10);
function addDays(ymd, n) { const d = new Date(ymd + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function addMonths(ymd, n) { const d = new Date(ymd + 'T00:00:00Z'); d.setUTCMonth(d.getUTCMonth() + n); return d.toISOString().slice(0, 10); }
const isYmd = s => /^\d{4}-\d{2}-\d{2}$/.test(s || '');

function tokenFor(lic, device) {
  const vu = lic.expires < addDays(today(), OFFLINE_DAYS) ? lic.expires : addDays(today(), OFFLINE_DAYS);
  return sign(['MB2', lic.email, lic.expires, device, vu]);
}
function publicLic(lic) { return { email: lic.email, name: lic.name || '', expires: lic.expires, maxDevices: lic.maxDevices }; }

// ---------------------------------------------------------------- хязгаарлалт (санах ойд)
const hits = new Map();
function limited(key, max, windowMs) {
  const now = Date.now(), a = (hits.get(key) || []).filter(t => now - t < windowMs);
  if (a.length >= max) { hits.set(key, a); return true; }
  a.push(now); hits.set(key, a); return false;
}
setInterval(() => { const now = Date.now(); for (const [k, a] of hits) if (!a.some(t => now - t < 36e5)) hits.delete(k); }, 6e5).unref();

const codes = new Map();   // normEmail -> {hash, exp, tries}
const hashCode = (email, code) => crypto.createHmac('sha256', ADMIN_PASSWORD).update(email + '|' + code).digest('hex');

// ---------------------------------------------------------------- HTTP туслах
function send(res, status, obj, headers = {}) {
  const body = typeof obj === 'string' ? obj : JSON.stringify(obj);
  res.writeHead(status, {
    'Content-Type': typeof obj === 'string' ? 'text/html; charset=utf-8' : 'application/json; charset=utf-8',
    'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...headers,
  });
  res.end(body);
}
const fail = (res, status, error, extra) => send(res, status, { ok: false, error, ...extra });
function readJson(req) {
  return new Promise((resolve, reject) => {
    let n = 0; const chunks = [];
    req.on('data', c => { n += c.length; if (n > 16384) { reject(new Error('too big')); req.destroy(); } else chunks.push(c); });
    req.on('end', () => { try { resolve(chunks.length ? JSON.parse(Buffer.concat(chunks).toString('utf8')) : {}); } catch { reject(new Error('bad json')); } });
    req.on('error', reject);
  });
}
function ip(req) { return (req.headers['x-forwarded-for'] || '').split(',')[0].trim() || req.socket.remoteAddress || ''; }
const CORS = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Methods': 'POST, OPTIONS', 'Access-Control-Allow-Headers': 'Content-Type' };
const noLic = () => 'Энэ имэйлд лиценз бүртгэгдээгүй байна.' + (CONTACT ? ' Худалдан авах: ' + CONTACT : '');

// ---------------------------------------------------------------- хэрэглэгчийн API (програм дууддаг)
async function apiCode(req, res, b) {
  const email = normEmail(b.email);
  if (!email) return fail(res, 400, 'Имэйл хаяг буруу байна.');
  if (limited('code-ip:' + ip(req), 20, 36e5) || limited('code:' + email, 5, 36e5)) return fail(res, 429, 'Хэт олон оролдлого. Түр хүлээгээд дахин оролдоно уу.');
  const lic = db.licenses[email];
  if (!lic) { audit({ ev: 'code-nolic', email }); return fail(res, 404, noLic()); }
  const prev = codes.get(email);
  if (prev && Date.now() - prev.sent < 60e3) return fail(res, 429, 'Код саяхан илгээсэн. Имэйлээ шалгаад 1 минутын дараа дахин оролдоно уу.');
  const code = String(crypto.randomInt(0, 1e6)).padStart(6, '0');
  codes.set(email, { hash: hashCode(email, code), exp: Date.now() + CODE_TTL, tries: 0, sent: Date.now() });
  try {
    await mailer.send({
      to: lic.email,
      subject: 'Монгол бичиг — баталгаажуулах код ' + code,
      text: 'Сайн байна уу,\n\n«Монгол бичиг хөрвүүлэгч»-ийн лицензийг идэвхжүүлэх код:\n\n    ' + code + '\n\n'
        + 'Код 10 минут хүчинтэй. Та хүсээгүй бол энэ захидлыг үл тооно уу — таны лицензэд юу ч өөрчлөгдөхгүй.\n',
    });
  } catch (e) {
    codes.delete(email);
    console.error('mail:', e.message);
    return fail(res, 502, 'Имэйл илгээж чадсангүй. Дараа дахин оролдоно уу.');
  }
  audit({ ev: 'code', email });
  send(res, 200, { ok: true, email: lic.email });
}

async function apiActivate(req, res, b) {
  const email = normEmail(b.email), code = String(b.code || '').replace(/\D/g, ''), device = String(b.device || '');
  if (!email || !/^[0-9A-F]{16}$/.test(device)) return fail(res, 400, 'Хүсэлт буруу байна.');
  if (limited('act-ip:' + ip(req), 30, 36e5)) return fail(res, 429, 'Хэт олон оролдлого. Түр хүлээнэ үү.');
  const c = codes.get(email);
  if (!c || Date.now() > c.exp) return fail(res, 400, 'Кодын хугацаа дууссан эсвэл код илгээгээгүй байна. «Код илгээх» дахин дарна уу.');
  if (++c.tries > CODE_TRIES) { codes.delete(email); return fail(res, 400, 'Олон удаа буруу оруулсан. Шинэ код авна уу.'); }
  if (!crypto.timingSafeEqual(Buffer.from(c.hash), Buffer.from(hashCode(email, code)))) return fail(res, 400, 'Код буруу байна.');
  codes.delete(email);
  const lic = db.licenses[email];
  if (!lic) return fail(res, 404, noLic());
  lic.devices = lic.devices || [];
  let d = lic.devices.find(x => x.id === device);
  if (!d) {
    if (lic.devices.length >= lic.maxDevices) {
      audit({ ev: 'device-limit', email, device });
      return fail(res, 409, 'Энэ лиценз ' + lic.maxDevices + ' компьютерт аль хэдийн идэвхжсэн байна. Өөр компьютер нэмэх бол борлуулагчид хандана уу.'
        + (CONTACT ? ' ' + CONTACT : ''), { devices: lic.devices.map(x => x.name) });
    }
    d = { id: device, name: String(b.name || '').slice(0, 60), added: today() };
    lic.devices.push(d);
  }
  d.seen = today();
  save();
  audit({ ev: 'activate', email, device });
  send(res, 200, { ok: true, token: tokenFor(lic, device), ...publicLic(lic) });
}

async function apiRefresh(req, res, b) {
  const t = verifyToken(b.token);
  if (!t) return fail(res, 400, 'Түлхүүр буруу байна.');
  if (limited('ref:' + t.device, 30, 36e5)) return fail(res, 429, 'Хэт олон хүсэлт.');
  const lic = db.licenses[normEmail(t.email)];
  const d = lic && (lic.devices || []).find(x => x.id === t.device);
  if (!lic || !d) { audit({ ev: 'refresh-revoked', email: t.email, device: t.device }); return fail(res, 403, 'Энэ компьютерийн лиценз цуцлагдсан байна.', { revoked: true }); }
  d.seen = today(); save();
  send(res, 200, { ok: true, token: tokenFor(lic, t.device), ...publicLic(lic) });
}

// Хэрэглэгч өөрөө энэ компьютерийг лицензээс хасна (шинэ компьютер руу шилжихэд)
async function apiRelease(req, res, b) {
  const t = verifyToken(b.token);
  if (!t) return fail(res, 400, 'Түлхүүр буруу байна.');
  const lic = db.licenses[normEmail(t.email)];
  if (lic) { lic.devices = (lic.devices || []).filter(d => d.id !== t.device); save(); }
  audit({ ev: 'release', email: t.email, device: t.device });
  send(res, 200, { ok: true });
}

// ---------------------------------------------------------------- үгийн сангийн санал
// Хэрэглэгч програмаас үг санал болгоно → админ батлах/засах/татгалзана → «Татах» JSON-ийг
// `node tools/words-import.js <файл>`-аар repo-ийн толинд нэмээд шинэ хувилбар гаргана.
//   conv:  кирилл үг → монгол бичиг (dict/script-manual.tsv)
//   spell: зөв бичгийн толинд байхгүй ч зөв кирилл үг (spell/extra-mn.txt)
const WORDS_FILE = path.join(DATA_DIR, 'words.json');
let words = { items: [] };
try { words = JSON.parse(fs.readFileSync(WORDS_FILE, 'utf8')); } catch { }
function saveWords() {
  const tmp = WORDS_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(words, null, 1));
  fs.renameSync(tmp, WORDS_FILE);
}
const MAX_PENDING = 5000;
const CYR_RE = /^[а-яёөү]+(?:-[а-яёөү]+)*$/;
const MONG_RE = /^[᠀-᢯ ]+(?: [᠀-᢯ ]+)*$/;   // U+180E (MVS) нь U+1800-18AF дотор
// Тэмдэглэгээг (dict/script-manual.tsv-тэй ижил) жинхэнэ тэмдэгт болгоно: _ = U+202F, ~ = U+180E
const normMong = s => String(s || '').trim().replace(/_/g, ' ').replace(/~/g, '᠎').replace(/\s+/g, ' ');
function cleanWord(b) {
  const kind = b.kind === 'spell' ? 'spell' : b.kind === 'conv' ? 'conv' : null;
  const cyr = String(b.cyr || '').trim().toLowerCase().replace(/\s+/g, ' ');
  const mn = normMong(b.mn);
  if (!kind) return { error: 'Төрөл буруу.' };
  if (!cyr || cyr.length > 40 || !CYR_RE.test(cyr)) return { error: 'Кирилл үг буруу байна (зөвхөн кирилл үсэг, нэг үг).' };
  // Хэрэглэгч монгол бичгээр бичиж чадахгүй байж болно — хоосон бол админ бөглөөд батална
  if (kind === 'conv' && mn && (mn.length > 80 || !MONG_RE.test(mn))) return { error: 'Монгол бичгийн хэлбэр буруу байна.' };
  if (kind === 'spell' && mn) return { error: 'Зөв бичгийн үгэнд монгол бичиг хэрэггүй.' };
  return { kind, cyr, mn: kind === 'conv' ? mn : '', note: String(b.note || '').trim().slice(0, 200) };
}
const wordKey = w => w.kind + '|' + w.cyr + '|' + w.mn;

async function apiSuggest(req, res, b) {
  const w = cleanWord(b);
  if (w.error) return fail(res, 400, w.error);
  if (limited('sug-ip:' + ip(req), 60, 36e5)) return fail(res, 429, 'Хэт олон санал. Түр хүлээгээд дахин оролдоно уу.');
  const t = b.token ? verifyToken(b.token) : null;
  const from = t ? t.email : 'зочин';
  const ex = words.items.find(x => wordKey(x) === wordKey(w));
  if (ex) {
    if (ex.status === 'approved') return send(res, 200, { ok: true, state: 'approved' });
    ex.count = (ex.count || 1) + 1; ex.last = today();
    if (w.note && !ex.note) ex.note = w.note;
    if (!ex.from.includes(from) && ex.from.length < 10) ex.from.push(from);
  } else {
    if (words.items.filter(x => x.status === 'pending').length >= MAX_PENDING) return fail(res, 503, 'Санал хүлээн авах түр боломжгүй байна.');
    words.items.push({ id: crypto.randomBytes(6).toString('hex'), ...w, count: 1, from: [from], first: today(), last: today(), status: 'pending' });
  }
  saveWords();
  audit({ ev: 'suggest', kind: w.kind, cyr: w.cyr, from });
  send(res, 200, { ok: true, state: 'pending' });   // «status» биш: клиент HTTP төлөвийг status-д хадгалдаг
}

async function wordsApi(req, res, parts) {
  const b = req.method === 'POST' ? await readJson(req) : {};
  if (req.method === 'GET' && parts.length === 1) return send(res, 200, { ok: true, items: words.items });
  if (req.method === 'GET' && parts[1] === 'export') {              // батлагдсан бүх үг — tools/words-import.js
    const ok = words.items.filter(x => x.status === 'approved');
    return send(res, 200, {
      format: 'mongol-bichig-words/1', exported: new Date().toISOString(),
      conv: ok.filter(x => x.kind === 'conv' && x.mn).map(x => [x.cyr, x.mn]),
      spell: ok.filter(x => x.kind === 'spell').map(x => x.cyr),
    }, { 'Content-Disposition': 'attachment; filename="mongol-bichig-words-' + today() + '.json"' });
  }
  if (req.method === 'POST' && parts.length === 1) {                // админ өөрөө шууд нэмнэ (батлагдсан)
    const w = cleanWord(b);
    if (w.error) return fail(res, 400, w.error);
    if (w.kind === 'conv' && !w.mn) return fail(res, 400, 'Монгол бичгийг нь бичнэ үү.');
    let ex = words.items.find(x => wordKey(x) === wordKey(w));
    if (!ex) words.items.push(ex = { id: crypto.randomBytes(6).toString('hex'), ...w, count: 0, from: ['админ'], first: today(), last: today() });
    ex.status = 'approved'; ex.decided = today();
    // Нэг кирилл үгэнд нэг л батлагдсан монгол бичиг байна
    if (w.kind === 'conv') words.items.forEach(x => { if (x !== ex && x.kind === 'conv' && x.cyr === w.cyr && x.status === 'approved') x.status = 'rejected'; });
    saveWords();
    audit({ ev: 'admin-word-add', kind: w.kind, cyr: w.cyr });
    return send(res, 200, { ok: true, item: ex });
  }
  const it = words.items.find(x => x.id === parts[1]);
  if (!it) return fail(res, 404, 'Үг олдсонгүй.');
  if (req.method === 'DELETE' && parts.length === 2) {
    words.items = words.items.filter(x => x !== it); saveWords();
    audit({ ev: 'admin-word-delete', kind: it.kind, cyr: it.cyr });
    return send(res, 200, { ok: true });
  }
  if (req.method === 'POST' && parts.length === 2) {                // засах + шийдвэр
    if (b.cyr !== undefined || b.mn !== undefined) {
      const w = cleanWord({ kind: it.kind, cyr: b.cyr ?? it.cyr, mn: b.mn ?? it.mn, note: it.note });
      if (w.error) return fail(res, 400, w.error);
      const dup = words.items.find(x => x !== it && wordKey(x) === wordKey(w));
      if (dup) return fail(res, 409, 'Ийм үг жагсаалтад аль хэдийн байна.');
      it.cyr = w.cyr; it.mn = w.mn;
    }
    if (['approved', 'rejected', 'pending'].includes(b.status)) {
      if (b.status === 'approved' && it.kind === 'conv' && !it.mn) return fail(res, 400, 'Эхлээд «Засах»-аар монгол бичгийг нь бөглөнө үү.');
      it.status = b.status; it.decided = today();
      if (b.status === 'approved' && it.kind === 'conv')
        words.items.forEach(x => { if (x !== it && x.kind === 'conv' && x.cyr === it.cyr && x.status === 'approved') x.status = 'rejected'; });
    }
    saveWords();
    audit({ ev: 'admin-word', kind: it.kind, cyr: it.cyr, status: it.status });
    return send(res, 200, { ok: true, item: it });
  }
  return fail(res, 404, 'Олдсонгүй.');
}

// ---------------------------------------------------------------- админ
const sessions = new Map();   // token -> exp
function isAdmin(req) {
  const m = /(?:^|;\s*)mbadmin=([a-f0-9]{64})/.exec(req.headers.cookie || '');
  const exp = m && sessions.get(m[1]);
  return !!exp && exp > Date.now();
}
async function adminApi(req, res, url) {
  if (url.pathname === '/admin/api/login' && req.method === 'POST') {
    if (limited('login:' + ip(req), 10, 15 * 60e3)) return fail(res, 429, 'Хэт олон оролдлого. 15 минут хүлээнэ үү.');
    const b = await readJson(req);
    const a = crypto.createHash('sha256').update(String(b.password || '')).digest(), e = crypto.createHash('sha256').update(ADMIN_PASSWORD).digest();
    if (!crypto.timingSafeEqual(a, e)) return fail(res, 401, 'Нууц үг буруу.');
    const tok = crypto.randomBytes(32).toString('hex');
    sessions.set(tok, Date.now() + 12 * 36e5);
    const secure = (req.headers['x-forwarded-proto'] || '') === 'https' ? '; Secure' : '';
    return send(res, 200, { ok: true }, { 'Set-Cookie': 'mbadmin=' + tok + '; HttpOnly; SameSite=Strict; Path=/admin; Max-Age=43200' + secure });
  }
  if (!isAdmin(req)) return fail(res, 401, 'Нэвтэрнэ үү.');
  if (req.method === 'POST' && !/^application\/json/.test(req.headers['content-type'] || '')) return fail(res, 415, 'JSON хүлээж байна.');
  const parts = url.pathname.split('/').slice(3);   // ['licenses', email?, action?, id?] | ['words', id?]
  if (parts[0] === 'words') return await wordsApi(req, res, parts);
  if (parts[0] !== 'licenses') return fail(res, 404, 'Олдсонгүй.');
  if (req.method === 'GET' && parts.length === 1) {
    const list = Object.values(db.licenses).sort((a, b) => a.expires.localeCompare(b.expires));
    return send(res, 200, { ok: true, today: today(), licenses: list });
  }
  const b = req.method === 'POST' ? await readJson(req) : {};
  if (req.method === 'POST' && parts.length === 1) {                    // шинэ лиценз эсвэл засвар
    const key = normEmail(b.email);
    if (!key) return fail(res, 400, 'Имэйл буруу.');
    const lic = db.licenses[key] || { email: String(b.email).trim(), devices: [], created: today() };
    if (b.name !== undefined) lic.name = String(b.name).slice(0, 100);
    if (b.note !== undefined) lic.note = String(b.note).slice(0, 300);
    if (b.maxDevices !== undefined) lic.maxDevices = Math.max(1, Math.min(20, Number(b.maxDevices) || DEFAULT_DEVICES));
    if (!lic.maxDevices) lic.maxDevices = DEFAULT_DEVICES;
    if (isYmd(b.expires)) lic.expires = b.expires;
    else if (b.months) lic.expires = addMonths(lic.expires && lic.expires > today() ? lic.expires : today(), Number(b.months));
    if (!isYmd(lic.expires)) return fail(res, 400, 'Дуусах огноо эсвэл сар заана уу.');
    db.licenses[key] = lic; save();
    audit({ ev: 'admin-save', email: lic.email, expires: lic.expires, maxDevices: lic.maxDevices });
    return send(res, 200, { ok: true, license: lic });
  }
  const key = normEmail(decodeURIComponent(parts[1] || ''));
  const lic = key && db.licenses[key];
  if (!lic) return fail(res, 404, 'Лиценз олдсонгүй.');
  if (req.method === 'POST' && parts[2] === 'extend') {                 // +N сар (дууссан бол өнөөдрөөс)
    const n = Number(b.months) || 12;
    lic.expires = addMonths(lic.expires > today() ? lic.expires : today(), n); save();
    audit({ ev: 'admin-extend', email: lic.email, months: n, expires: lic.expires });
    return send(res, 200, { ok: true, license: lic });
  }
  if (req.method === 'DELETE' && parts[2] === 'devices' && parts[3]) {
    lic.devices = (lic.devices || []).filter(d => d.id !== parts[3]); save();
    audit({ ev: 'admin-device-remove', email: lic.email, device: parts[3] });
    return send(res, 200, { ok: true, license: lic });
  }
  if (req.method === 'DELETE' && parts.length === 2) {
    delete db.licenses[key]; save();
    audit({ ev: 'admin-delete', email: lic.email });
    return send(res, 200, { ok: true });
  }
  return fail(res, 404, 'Олдсонгүй.');
}

// ---------------------------------------------------------------- чиглүүлэлт
const ADMIN_HTML = fs.readFileSync(path.join(__dirname, 'admin.html'), 'utf8');
const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, 'http://x');
  try {
    if (url.pathname.startsWith('/api/')) {
      if (req.method === 'OPTIONS') { res.writeHead(204, CORS); return res.end(); }
      if (req.method !== 'POST') return fail(res, 405, 'POST');
      Object.entries(CORS).forEach(([k, v]) => res.setHeader(k, v));
      const b = await readJson(req);
      if (url.pathname === '/api/code') return await apiCode(req, res, b);
      if (url.pathname === '/api/activate') return await apiActivate(req, res, b);
      if (url.pathname === '/api/refresh') return await apiRefresh(req, res, b);
      if (url.pathname === '/api/release') return await apiRelease(req, res, b);
      if (url.pathname === '/api/suggest') return await apiSuggest(req, res, b);
      return fail(res, 404, 'Олдсонгүй.');
    }
    if (url.pathname === '/admin' || url.pathname === '/admin/') return send(res, 200, ADMIN_HTML, { 'Content-Security-Policy': "default-src 'self'; script-src 'unsafe-inline'; style-src 'unsafe-inline'", 'X-Frame-Options': 'DENY' });
    if (url.pathname.startsWith('/admin/api/')) return await adminApi(req, res, url);
    if (url.pathname === '/healthz') return send(res, 200, { ok: true, licenses: Object.keys(db.licenses).length });
    if (url.pathname === '/') return send(res, 200, '<!doctype html><meta charset="utf-8"><title>Монгол бичиг</title><p>Монгол бичиг хөрвүүлэгч — лицензийн сервер.</p>');
    fail(res, 404, 'Олдсонгүй.');
  } catch (e) {
    console.error(e);
    if (!res.headersSent) fail(res, 400, 'Хүсэлт буруу байна.');
  }
});
server.listen(PORT, () => console.log('Лицензийн сервер: http://localhost:' + PORT + '  (өгөгдөл: ' + DATA_DIR + ', имэйл: ' + mailer.mode() + ')'));
