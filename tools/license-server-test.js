#!/usr/bin/env node
// Лицензийн серверийн бүрэн тест: түр DATA_DIR, MAIL_MODE=log, хуурамч SMTP сервер.
//   node tools/license-server-test.js
'use strict';
const { spawn } = require('child_process'), fs = require('fs'), path = require('path'), os = require('os'), net = require('net'), crypto = require('crypto');
const ROOT = path.join(__dirname, '..');
const PUB = crypto.createPublicKey({ key: JSON.parse(fs.readFileSync(path.join(ROOT, 'license', 'server-pub.json'), 'utf8')), format: 'jwk' });
const fromB64u = s => Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64');
let fails = 0;
const ok = (c, m) => { console.log((c ? '  ✓ ' : '  ✗ ') + m); if (!c) fails++; };

function token(t) {
  const [p, s] = t.split('.');
  const good = crypto.verify('sha256', fromB64u(p), { key: PUB, dsaEncoding: 'ieee-p1363' }, fromB64u(s));
  return { good, f: fromB64u(p).toString('utf8').split('|') };
}

async function start(env) {
  const port = 20000 + Math.floor(Math.random() * 20000);
  const p = spawn(process.execPath, [path.join(ROOT, 'server', 'server.js')], { env: { ...process.env, PORT: String(port), ADMIN_PASSWORD: 'test-pass', ...env }, stdio: ['ignore', 'pipe', 'pipe'] });
  let out = '';
  p.stdout.on('data', d => out += d); p.stderr.on('data', d => out += d);
  for (let i = 0; i < 50 && !out.includes('http://'); i++) await new Promise(r => setTimeout(r, 100));
  if (!out.includes('http://')) throw new Error('server did not start: ' + out);
  return { p, base: 'http://127.0.0.1:' + port, log: () => out };
}
async function call(base, method, url, body, cookie) {
  const r = await fetch(base + url, { method, headers: { ...(body ? { 'Content-Type': 'application/json' } : {}), ...(cookie ? { Cookie: cookie } : {}) }, body: body ? JSON.stringify(body) : undefined });
  const j = await r.json().catch(() => ({}));
  return { status: r.status, j, cookie: (r.headers.get('set-cookie') || '').split(';')[0] };
}
function lastCode(dir) {
  const lines = fs.readFileSync(path.join(dir, 'mail.log'), 'utf8').trim().split('\n');
  return /(\d{6})/.exec(JSON.parse(lines[lines.length - 1]).text)[1];
}

(async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'mb-lic-'));
  const s = await start({ DATA_DIR: dir, MAIL_MODE: 'log', CONTACT: 'утас 99112233' });
  const B = s.base;
  const DEV1 = 'A1B2C3D4E5F60718', DEV2 = '1111222233334444', DEV3 = '9999888877776666';
  try {
    console.log('админ');
    let r = await call(B, 'GET', '/admin/api/licenses');
    ok(r.status === 401, 'нэвтрээгүй бол 401');
    r = await call(B, 'POST', '/admin/api/login', { password: 'wrong' });
    ok(r.status === 401, 'буруу нууц үг 401');
    r = await call(B, 'POST', '/admin/api/login', { password: 'test-pass' });
    const ck = r.cookie;
    ok(r.status === 200 && /^mbadmin=/.test(ck), 'нэвтэрлээ');
    r = await call(B, 'POST', '/admin/api/licenses', { email: 'Bat.Erdene+shop@Gmail.com', name: 'Бат-Эрдэнэ', months: 12, maxDevices: 2 }, ck);
    ok(r.status === 200 && r.j.license.maxDevices === 2, 'лиценз нэмлээ (12 сар, 2 комп.)');
    const exp1 = r.j.license.expires;

    console.log('код / идэвхжүүлэлт');
    r = await call(B, 'POST', '/api/code', { email: 'nobody@gmail.com' });
    ok(r.status === 404 && /бүртгэгдээгүй/.test(r.j.error) && /99112233/.test(r.j.error), 'бүртгэлгүй имэйл → 404 + холбоо барих');
    r = await call(B, 'POST', '/api/code', { email: 'baterdene@gmail.com' });
    ok(r.status === 200, 'Gmail цэг/+шошго/том үсэг ялгахгүй — код илгээлээ');
    const code = lastCode(dir);
    r = await call(B, 'POST', '/api/code', { email: 'baterdene@gmail.com' });
    ok(r.status === 429, '1 минутын дотор дахин код → 429');
    r = await call(B, 'POST', '/api/activate', { email: 'baterdene@gmail.com', code: code === '000000' ? '111111' : '000000', device: DEV1 });
    ok(r.status === 400 && /буруу/.test(r.j.error), 'буруу код → 400');
    r = await call(B, 'POST', '/api/activate', { email: 'BatErdene@gmail.com', code, device: DEV1, name: 'PC-1' });
    ok(r.status === 200 && r.j.token, 'зөв кодоор идэвхжлээ');
    const tok1 = r.j.token;
    let t = token(r.j.token);
    ok(t.good, 'түлхүүрийн гарын үсэг зөв (server-pub.json)');
    ok(t.f[0] === 'MB2' && t.f[1] === 'Bat.Erdene+shop@Gmail.com' && t.f[2] === exp1 && t.f[3] === DEV1 && t.f[4] <= exp1, 'MB2|имэйл|дуусах|төхөөрөмж|хүчинтэй: ' + t.f.join('|'));
    r = await call(B, 'POST', '/api/activate', { email: 'baterdene@gmail.com', code, device: DEV1 });
    ok(r.status === 400, 'нэг кодыг дахин ашиглаж болохгүй');
    ok((await call(B, 'POST', '/api/refresh', { token: '' })).status === 400, 'хоосон түлхүүрээр refresh → 400');

    console.log('2 компьютерийн хязгаар');
    // кодны 1 минутын хязгаарыг тойрохын тулд серверийг дахин эхлүүлэхгүй — шууд 2 дахь кодыг хүлээх
    const wait = async () => { for (let i = 0; i < 62; i++) await new Promise(r => setTimeout(r, 1000)); };
    await wait();
    await call(B, 'POST', '/api/code', { email: 'baterdene@gmail.com' });
    r = await call(B, 'POST', '/api/activate', { email: 'baterdene@gmail.com', code: lastCode(dir), device: DEV2, name: 'PC-2' });
    ok(r.status === 200, '2 дахь компьютер идэвхжлээ');
    const tok2 = r.j.token;
    await wait();
    await call(B, 'POST', '/api/code', { email: 'baterdene@gmail.com' });
    r = await call(B, 'POST', '/api/activate', { email: 'baterdene@gmail.com', code: lastCode(dir), device: DEV3, name: 'PC-3' });
    ok(r.status === 409 && r.j.devices.length === 2, '3 дахь компьютер → 409 (хязгаар 2)');

    console.log('сунгалт / шинэчлэлт');
    r = await call(B, 'POST', '/admin/api/licenses/' + encodeURIComponent('Bat.Erdene+shop@Gmail.com') + '/extend', { months: 12 }, ck);
    ok(r.status === 200 && r.j.license.expires > exp1, 'админ +12 сар: ' + exp1 + ' → ' + r.j.license.expires);
    const exp2 = r.j.license.expires;
    r = await call(B, 'POST', '/api/refresh', { token: tok2 });
    t = token(r.j.token);
    ok(r.status === 200 && t.good && t.f[2] === exp2 && t.f[3] === DEV2, 'refresh шинэ дуусах огноотой түлхүүр буцаалаа');
    const vu = new Date(); vu.setUTCDate(vu.getUTCDate() + 30);
    ok(t.f[4] === vu.toISOString().slice(0, 10), 'офлайн хүчинтэй хугацаа = өнөөдөр + 30: ' + t.f[4]);
    const forged = tok2.split('.')[0] + '.' + Buffer.alloc(64).toString('base64url');
    r = await call(B, 'POST', '/api/refresh', { token: forged });
    ok(r.status === 400, 'хуурамч гарын үсэг → 400');

    console.log('цуцлалт');
    r = await call(B, 'DELETE', '/admin/api/licenses/' + encodeURIComponent('baterdene@gmail.com') + '/devices/' + DEV2, null, ck);
    ok(r.status === 200 && r.j.license.devices.length === 1, 'админ PC-2-г хаслаа');
    r = await call(B, 'POST', '/api/refresh', { token: tok2 });
    ok(r.status === 403 && r.j.revoked === true, 'хасагдсан компьютерийн refresh → 403 revoked');

    r = await call(B, 'POST', '/api/release', { token: tok1 });
    ok(r.status === 200, 'хэрэглэгч PC-1-ээ өөрөө хаслаа (release)');
    r = await call(B, 'POST', '/api/refresh', { token: tok1 });
    ok(r.status === 403, 'хассаны дараа refresh → 403');

    console.log('админ: огноо, устгах, өгөгдөл хадгалагдах');
    r = await call(B, 'POST', '/admin/api/licenses', { email: 'old@gmail.com', expires: '2020-01-01' }, ck);
    ok(r.status === 200 && r.j.license.expires === '2020-01-01', 'гараар огноо тавьлаа');
    r = await call(B, 'POST', '/admin/api/licenses/old%40gmail.com/extend', { months: 12 }, ck);
    const y = new Date(); y.setUTCMonth(y.getUTCMonth() + 12);
    ok(r.j.license.expires === y.toISOString().slice(0, 10), 'дууссан лицензийг өнөөдрөөс сунгана: ' + r.j.license.expires);
    r = await call(B, 'DELETE', '/admin/api/licenses/old%40gmail.com', null, ck);
    ok(r.status === 200, 'устгалаа');
    s.p.kill(); await new Promise(r => setTimeout(r, 300));
    const s2 = await start({ DATA_DIR: dir, MAIL_MODE: 'log' });
    r = await call(s2.base, 'POST', '/admin/api/login', { password: 'test-pass' });
    r = await call(s2.base, 'GET', '/admin/api/licenses', null, r.cookie);
    ok(r.j.licenses.length === 1 && r.j.licenses[0].expires === exp2 && r.j.licenses[0].devices.length === 0, 'дахин асаахад өгөгдөл хадгалагдсан');
    const html = await (await fetch(s2.base + '/admin')).text();
    ok(/лицензийн удирдлага/.test(html), '/admin хуудас');
    s2.p.kill();

    console.log('SMTP (хуурамч сервер)');
    let got = '';
    const fake = net.createServer(c => {
      c.write('220 fake\r\n'); let data = false, buf = '';
      c.on('data', d => {
        buf += d; let i;
        while ((i = buf.indexOf('\r\n')) >= 0) {
          const line = buf.slice(0, i); buf = buf.slice(i + 2);
          if (data) { if (line === '.') { data = false; c.write('250 queued\r\n'); } else got += line + '\n'; continue; }
          if (/^EHLO/.test(line)) c.write('250-fake\r\n250 AUTH LOGIN\r\n');
          else if (line === 'AUTH LOGIN') c.write('334 VXNlcm5hbWU6\r\n');
          else if (Buffer.from(line, 'base64').toString() === 'me@gmail.com') c.write('334 UGFzc3dvcmQ6\r\n');
          else if (Buffer.from(line, 'base64').toString() === 'app-pass') c.write('235 ok\r\n');
          else if (/^MAIL FROM|^RCPT TO/.test(line)) c.write('250 ok\r\n');
          else if (line === 'DATA') { data = true; c.write('354 go\r\n'); }
          else if (line === 'QUIT') { c.write('221 bye\r\n'); c.end(); }
          else c.write('500 ?\r\n');
        }
      });
    }).listen(0);
    await new Promise(r => fake.on('listening', r));
    const dir2 = fs.mkdtempSync(path.join(os.tmpdir(), 'mb-lic-'));
    const s3 = await start({ DATA_DIR: dir2, MAIL_MODE: 'smtp', SMTP_HOST: '127.0.0.1', SMTP_PORT: String(fake.address().port), SMTP_SECURE: '0', SMTP_USER: 'me@gmail.com', SMTP_PASS: 'app-pass' });
    r = await call(s3.base, 'POST', '/admin/api/login', { password: 'test-pass' });
    await call(s3.base, 'POST', '/admin/api/licenses', { email: 'x@gmail.com', months: 1 }, r.cookie);
    r = await call(s3.base, 'POST', '/api/code', { email: 'x@gmail.com' });
    ok(r.status === 200, 'SMTP-ээр илгээлээ (AUTH LOGIN)');
    const body = Buffer.from(got.split('\n\n')[1].replace(/\s/g, ''), 'base64').toString('utf8');
    ok(/=\?UTF-8\?B\?/.test(got) && /\d{6}/.test(body) && /идэвхжүүлэх код/.test(body), 'захидал: UTF-8 гарчиг, код бүхий монгол текст');
    s3.p.kill(); fake.close();
  } catch (e) { console.error(e); fails++; s.p.kill(); }
  console.log(fails ? '\nАЛДАА: ' + fails : '\nБүгд зөв.');
  process.exit(fails ? 1 : 0);
})();
