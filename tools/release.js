#!/usr/bin/env node
// Шинэ хувилбар гаргах: dist/update.json (автомат шинэчлэлийн манифест) үүсгэнэ — зөвхөн борлуулагчийн компьютерт.
//
//   node tools/release.js [--notes "Юу өөрчлөгдсөн"] [--url <Setup.exe-ийн хаяг>] [--exe <файл>] [--out <файл>] [--version 1.2.0]
//   node tools/release.js check [dist/update.json]  — гарын үсэг, файлын SHA256-ийг шалгана
//
// Дараалал: product.json "version"-ийг нэмэгдүүлэх → build.ps1 → node tools/release.js --notes "…" →
//   gh release create v<хувилбар> dist/MongolBichig-Setup.exe dist/update.json  (энэ скрипт өөрөө нийтлэхгүй)
// Програм (MongolSpell.exe /daily) product.json "updateManifest" хаягаас манифестыг өдөрт нэг удаа уншина.
// Гарын үсэг ҮНДСЭН түлхүүрээр (license-private.pem) — GitHub эсвэл сервер эвдэрсэн ч хуурамч суулгагч ажиллахгүй.
const fs = require('fs'), path = require('path'), os = require('os'), crypto = require('crypto');

const ROOT = path.join(__dirname, '..');
const KEY_DIR = process.env.MB_KEY_DIR || path.join(os.homedir(), '.mongol-bichig');
const PRIV = path.join(KEY_DIR, 'license-private.pem');
const P = JSON.parse(fs.readFileSync(path.join(ROOT, 'product.json'), 'utf8'));
const b64u = b => Buffer.from(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const fromB64u = s => Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64');
const arg = n => { const i = process.argv.indexOf('--' + n); return i > 0 ? process.argv[i + 1] : undefined; };
const sha256 = f => crypto.createHash('sha256').update(fs.readFileSync(f)).digest('hex');
const fail = m => { console.error(m); process.exit(1); };

function pubKey() {
  const j = JSON.parse(fs.readFileSync(path.join(ROOT, 'license', 'license-pub.json'), 'utf8'));
  return crypto.createPublicKey({ key: { kty: 'EC', crv: 'P-256', x: j.x, y: j.y }, format: 'jwk' });
}

function check(file) {
  const m = JSON.parse(fs.readFileSync(file, 'utf8'));
  const pay = fromB64u(m.payload), sig = fromB64u(m.sig);
  const ok = crypto.verify('sha256', pay, { key: pubKey(), dsaEncoding: 'ieee-p1363' }, sig);
  const f = pay.toString('utf8').split('|');
  const [tag, v, url, sha, size] = f, notes = f.slice(5).join('|');
  console.log((ok && tag === 'MBUPD' ? '✓ гарын үсэг зөв' : '✗ ГАРЫН ҮСЭГ БУРУУ') + '\n  хувилбар: ' + v + '\n  url: ' + url + '\n  sha256: ' + sha + '\n  хэмжээ: ' + size + '\n  тайлбар: ' + notes);
  const exe = arg('exe') || path.join(ROOT, 'dist', 'MongolBichig-Setup.exe');
  if (fs.existsSync(exe)) {
    const same = sha256(exe) === sha && fs.statSync(exe).size === Number(size);
    console.log((same ? '✓ ' : '✗ ') + exe + (same ? ' таарч байна' : ' ТААРАХГҮЙ (дахин build хийсэн бол release.js-ийг дахин ажиллуул)'));
    if (!same) process.exitCode = 1;
  }
  if (!ok || tag !== 'MBUPD') process.exitCode = 1;
}

function release() {
  if (!fs.existsSync(PRIV)) fail('Үндсэн хувийн түлхүүр алга: ' + PRIV);
  const v = arg('version') || P.version;
  if (!/^\d+(\.\d+){1,3}$/.test(v)) fail('Хувилбарын дугаар буруу: ' + v);
  const exe = arg('exe') || path.join(ROOT, 'dist', 'MongolBichig-Setup.exe');
  if (!fs.existsSync(exe)) fail('Суулгагч алга: ' + exe + '\nЭхлээд build.ps1');
  const notes = (arg('notes') || '').replace(/[\r\n]+/g, ' ').trim();
  let url = arg('url');
  if (!url) {
    const m = String(P.updateManifest || '');
    if (!/\/releases\/latest\/download\/update\.json$/.test(m)) fail('product.json updateManifest нь GitHub releases хаяг биш — --url өгнө үү');
    url = m.replace(/\/releases\/latest\/download\/update\.json$/, '/releases/download/v' + v + '/MongolBichig-Setup.exe');
  }
  if (url.includes('|') || notes.length > 400) fail('url-д «|» байж болохгүй, тайлбар ≤400 тэмдэгт');
  const size = fs.statSync(exe).size, sha = sha256(exe);
  const pay = Buffer.from(['MBUPD', v, url, sha, size, notes].join('|'), 'utf8');
  const sig = crypto.sign('sha256', pay, { key: crypto.createPrivateKey(fs.readFileSync(PRIV)), dsaEncoding: 'ieee-p1363' });
  const out = arg('out') || path.join(ROOT, 'dist', 'update.json');
  fs.writeFileSync(out, JSON.stringify({ payload: b64u(pay), sig: b64u(sig) }) + '\n');
  console.log('Манифест: ' + out + '\n  хувилбар ' + v + ', ' + Math.round(size / 1024) + ' KB, sha256 ' + sha.slice(0, 16) + '…\n  ' + url);
  console.log('\nНийтлэх (GitHub-д, нийтэд харагдана):\n  gh release create v' + v + ' "' + exe + '" "' + out + '" --title "' + P.shortName + ' ' + v + '"' + (notes ? ' --notes "' + notes.replace(/"/g, "'") + '"' : ''));
}

if (process.argv[2] === 'check') check(process.argv[3] && !process.argv[3].startsWith('--') ? process.argv[3] : path.join(ROOT, 'dist', 'update.json'));
else release();
