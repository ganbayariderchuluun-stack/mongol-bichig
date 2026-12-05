// Энгийн SMTP илгээгч (гадны сангүй). Gmail: SMTP_HOST=smtp.gmail.com, SMTP_PORT=465, SMTP_USER=хаяг@gmail.com,
// SMTP_PASS=«App password» (Google бүртгэл → Security → 2-Step Verification → App passwords).
// MAIL_MODE=log бол илгээхгүй, DATA_DIR/mail.log-д бичнэ (локал тест).
'use strict';
const net = require('net'), tls = require('tls'), fs = require('fs'), path = require('path'), os = require('os');

const env = k => process.env[k] || '';
function mode() { return (env('MAIL_MODE') || (env('SMTP_HOST') ? 'smtp' : 'log')).toLowerCase(); }

const b64 = s => Buffer.from(s, 'utf8').toString('base64');
const encHeader = s => /^[\x20-\x7e]*$/.test(s) ? s : '=?UTF-8?B?' + b64(s) + '?=';
const wrap = s => s.replace(/.{1,76}/g, '$&\r\n');

function build({ from, to, subject, text }) {
  const id = Date.now().toString(36) + Math.random().toString(36).slice(2) + '@' + (from.split('@')[1] || 'localhost');
  return [
    'From: ' + encHeader('Монгол бичиг') + ' <' + from + '>',
    'To: <' + to + '>',
    'Subject: ' + encHeader(subject),
    'Date: ' + new Date().toUTCString().replace('GMT', '+0000'),
    'Message-ID: <' + id + '>',
    'MIME-Version: 1.0',
    'Content-Type: text/plain; charset=utf-8',
    'Content-Transfer-Encoding: base64',
    '', wrap(b64(text.replace(/\r?\n/g, '\r\n'))),
  ].join('\r\n');
}

function smtp(msg, to) {
  const host = env('SMTP_HOST'), port = Number(env('SMTP_PORT') || 465), secure = env('SMTP_SECURE') !== '0';
  const user = env('SMTP_USER'), pass = env('SMTP_PASS'), from = env('MAIL_FROM') || user;
  return new Promise((resolve, reject) => {
    const sock = secure ? tls.connect({ host, port, servername: host }) : net.connect({ host, port });
    sock.setTimeout(20000, () => { sock.destroy(); reject(new Error('SMTP timeout')); });
    sock.on('error', reject);
    let buf = '';
    const steps = [
      [220, () => 'EHLO ' + (os.hostname() || 'localhost')],
      [250, () => user ? 'AUTH LOGIN' : null],
      ...(user ? [[334, () => b64(user)], [334, () => b64(pass)], [235, () => null]] : []),
    ];
    const rest = [
      [null, () => 'MAIL FROM:<' + from + '>'],
      [250, () => 'RCPT TO:<' + to + '>'],
      [250, () => 'DATA'],
      [354, () => msg.replace(/^\./gm, '..') + '\r\n.'],
      [250, () => 'QUIT'],
    ];
    let queue = steps.concat(rest), i = 0;
    sock.on('data', d => {
      buf += d.toString('utf8');
      // олон мөрт хариу: «250-...» ... «250 ...»
      const lines = buf.split('\r\n');
      if (lines.length < 2) return;
      const last = lines[lines.length - 2];
      if (!/^\d{3} /.test(last)) return;
      buf = '';
      const code = Number(last.slice(0, 3));
      while (i < queue.length) {
        const [want, next] = queue[i];
        if (want !== null && code !== want) { sock.destroy(); return reject(new Error('SMTP ' + last)); }
        i++;
        const cmd = next();
        if (cmd === null) continue;            // энэ алхам команд илгээхгүй — дараагийнх руу (ижил хариугаар)
        sock.write(cmd + '\r\n');
        if (cmd === 'QUIT') { sock.end(); return resolve(); }
        return;
      }
    });
  });
}

async function send({ to, subject, text }) {
  const from = env('MAIL_FROM') || env('SMTP_USER') || 'noreply@localhost';
  const msg = build({ from, to, subject, text });
  if (mode() === 'log') {
    const dir = path.resolve(env('DATA_DIR') || path.join(__dirname, 'data'));
    fs.appendFileSync(path.join(dir, 'mail.log'), JSON.stringify({ t: new Date().toISOString(), to, subject, text }) + '\n');
    console.log('[mail:log] ' + to + ' — ' + subject);
    return;
  }
  await smtp(msg, to);
}

module.exports = { send, mode, build };
