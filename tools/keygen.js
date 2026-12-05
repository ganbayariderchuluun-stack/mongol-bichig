#!/usr/bin/env node
// Лицензийн түлхүүр үүсгэгч (зөвхөн борлуулагчид).
// Хувийн түлхүүр repo-д БИШ, %USERPROFILE%\.mongol-bichig\ (эсвэл MB_KEY_DIR) хавтсанд хадгалагдана.
//
//   node tools/keygen.js init                       — түлхүүрийн хос нэг удаа үүсгэнэ
//   node tools/keygen.js issue --name "Бат" [--months 12 | --until 2027-12-31]
//   node tools/keygen.js check <түлхүүр>            — түлхүүрийг шалгана
//   node tools/keygen.js list                       — олгосон түлхүүрүүд
//   node tools/keygen.js init-server                — онлайн лицензийн серверийн түлхүүр (нэг удаа)
const fs = require('fs'), path = require('path'), os = require('os'), crypto = require('crypto');

const KEY_DIR = process.env.MB_KEY_DIR || path.join(os.homedir(), '.mongol-bichig');
const PRIV = path.join(KEY_DIR, 'license-private.pem');
const LOG = path.join(KEY_DIR, 'issued.csv');
const PUB_OUT = path.join(__dirname, '..', 'license', 'license-pub.json');

const b64u = b => Buffer.from(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const fromB64u = s => Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64');

function arg(name) {
  const i = process.argv.indexOf('--' + name);
  return i > 0 ? process.argv[i + 1] : undefined;
}

function ymd(d) { return d.toISOString().slice(0, 10); }

function init() {
  if (fs.existsSync(PRIV)) {
    console.error('Хувийн түлхүүр аль хэдийн байна: ' + PRIV + '\nДахин үүсгэвэл өмнө олгосон бүх лиценз хүчингүй болно. Зогслоо.');
    process.exit(1);
  }
  fs.mkdirSync(KEY_DIR, { recursive: true });
  const { privateKey, publicKey } = crypto.generateKeyPairSync('ec', { namedCurve: 'P-256' });
  fs.writeFileSync(PRIV, privateKey.export({ type: 'pkcs8', format: 'pem' }), { mode: 0o600 });
  const jwk = publicKey.export({ format: 'jwk' });
  fs.writeFileSync(PUB_OUT, JSON.stringify({ kty: 'EC', crv: 'P-256', x: jwk.x, y: jwk.y }, null, 2) + '\n');
  fs.writeFileSync(LOG, 'serial,name,expires,issued,key\n');
  console.log('Үүсгэлээ:\n  хувийн: ' + PRIV + '  (НӨӨЦЛӨЖ хадгална уу, repo-д бүү оруул)\n  нийтийн: ' + PUB_OUT);
}

// Онлайн серверийн тусдаа түлхүүр: сервер хакердагдсан ч үндсэн (офлайн) түлхүүр аюулгүй үлдэнэ.
// Хувийнх нь серверийн LICENSE_SERVER_KEY орчны хувьсагчид, нийтийнх нь license/server-pub.json (програмд шингэнэ).
function initServer() {
  const f = path.join(KEY_DIR, 'license-server-private.pem');
  if (fs.existsSync(f)) { console.error('Серверийн түлхүүр аль хэдийн байна: ' + f + '\nДахин үүсгэвэл онлайнаар идэвхжүүлсэн бүх компьютер түгжигдэнэ. Зогслоо.'); process.exit(1); }
  fs.mkdirSync(KEY_DIR, { recursive: true });
  const { privateKey, publicKey } = crypto.generateKeyPairSync('ec', { namedCurve: 'P-256' });
  fs.writeFileSync(f, privateKey.export({ type: 'pkcs8', format: 'pem' }), { mode: 0o600 });
  const jwk = publicKey.export({ format: 'jwk' });
  fs.writeFileSync(path.join(__dirname, '..', 'license', 'server-pub.json'), JSON.stringify({ kty: 'EC', crv: 'P-256', x: jwk.x, y: jwk.y }, null, 2) + '\n');
  console.log('Үүсгэлээ:\n  серверийн хувийн: ' + f + '  (серверийн LICENSE_SERVER_KEY-д; repo-д бүү оруул)\n  нийтийн: license/server-pub.json');
}

function loadPriv() {
  if (!fs.existsSync(PRIV)) { console.error('Хувийн түлхүүр алга: ' + PRIV + '\nЭхлээд: node tools/keygen.js init'); process.exit(1); }
  return crypto.createPrivateKey(fs.readFileSync(PRIV));
}

function issue() {
  const name = (arg('name') || '').trim();
  if (!name || name.includes('|')) { console.error('--name "Худалдан авагчийн нэр" заавал (| тэмдэггүй)'); process.exit(1); }
  let until = arg('until');
  if (!until) {
    const d = new Date();
    d.setMonth(d.getMonth() + Number(arg('months') || 12));
    until = ymd(d);
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(until)) { console.error('--until YYYY-MM-DD хэлбэртэй'); process.exit(1); }
  const serial = crypto.randomBytes(4).toString('hex').toUpperCase();
  const payload = Buffer.from(['MB1', serial, name, until].join('|'), 'utf8');
  const sig = crypto.sign('sha256', payload, { key: loadPriv(), dsaEncoding: 'ieee-p1363' });
  const key = b64u(payload) + '.' + b64u(sig);
  const csv = s => '"' + String(s).replace(/"/g, '""') + '"';
  fs.appendFileSync(LOG, [serial, csv(name), until, ymd(new Date()), key].join(',') + '\n');
  console.log('Лиценз: ' + name + '  (' + until + ' хүртэл, #' + serial + ')\n\n' + key + '\n');
}

function check(key) {
  const pub = crypto.createPublicKey({ key: JSON.parse(fs.readFileSync(PUB_OUT, 'utf8')), format: 'jwk' });
  const [p, s] = String(key || '').replace(/\s+/g, '').split('.');
  if (!p || !s) { console.log('Буруу хэлбэр'); process.exit(1); }
  const payload = fromB64u(p), sig = fromB64u(s);
  const ok = crypto.verify('sha256', payload, { key: pub, dsaEncoding: 'ieee-p1363' }, sig);
  console.log(ok ? 'ЗӨВ: ' + payload.toString('utf8') : 'ГАРЫН ҮСЭГ БУРУУ');
  process.exit(ok ? 0 : 1);
}

const cmd = process.argv[2];
if (cmd === 'init') init();
else if (cmd === 'init-server') initServer();
else if (cmd === 'issue') issue();
else if (cmd === 'check') check(process.argv[3]);
else if (cmd === 'list') console.log(fs.existsSync(LOG) ? fs.readFileSync(LOG, 'utf8') : 'Олгосон лиценз алга.');
else console.log(fs.readFileSync(__filename, 'utf8').split('\n').slice(1, 9).map(l => l.replace(/^\/\/ ?/, '')).join('\n'));
