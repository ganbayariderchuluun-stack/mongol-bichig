// C# (MongolSpell.exe /batch) ба JS (spell/hunspell.js) хөдөлгүүр яг ижил үр дүн өгөх эсэхийг шалгана.
//   node tools/spellparity.js [exe]   (анхдагч: dist/installer/MongolSpell.exe)
'use strict';
const fs = require('fs'), path = require('path'), os = require('os');
const { execFileSync } = require('child_process');
const { Speller } = require('../spell/hunspell.js');
const ROOT = path.join(__dirname, '..');
const exe = process.argv[2] || path.join(ROOT, 'dist', 'installer', 'MongolSpell.exe');
const dir = path.join(ROOT, 'third_party', 'mn_MN');
const sp = new Speller(fs.readFileSync(path.join(dir, 'mn_MN.aff'), 'utf8'), fs.readFileSync(path.join(dir, 'mn_MN.dic'), 'utf8'));

// Туршилтын үгс: толины үгс, тэдгээрийн гажуудал, том үсэгтэй хэлбэр, зураастай үг
const rnd = (() => { let s = 777; return () => (s = (s * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff; })();
const keys = [...sp.words.keys()].filter(w => /^[А-Яа-яЁёӨөҮү-]+$/.test(w));
const T = 'аэиоуөүеёыяюйнгмлбвсдтрхшчжзцкпфщъь';
const words = new Set();
for (let i = 0; i < 1500; i++) {
  const w = keys[Math.floor(rnd() * keys.length)];
  words.add(w);
  const k = Math.floor(rnd() * w.length);
  const op = Math.floor(rnd() * 4), c = T[Math.floor(rnd() * T.length)];
  const bad = op === 0 ? w.slice(0, k) + w.slice(k + 1) : op === 1 ? w.slice(0, k) + c + w.slice(k) : op === 2 ? w.slice(0, k) + c + w.slice(k + 1) : w.slice(0, k) + (w[k + 1] || '') + w[k] + w.slice(k + 2);
  if (bad) words.add(i % 5 === 0 ? bad[0].toUpperCase() + bad.slice(1) : i % 13 === 0 ? bad.toUpperCase() : bad);
}
for (const w of ['ААН-ийн', 'хүн-ам', 'Улаанбаатарт', 'МОНГОЛ', 'мОнгол', 'эмнлэг', 'монголчуд', 'компютер']) words.add(w);
const list = [...words];
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'mbspell-'));
const fin = path.join(tmp, 'in.txt'), fout = path.join(tmp, 'out.txt');
fs.writeFileSync(fin, list.join('\n') + '\n', 'utf8');
let t = Date.now();
execFileSync(exe, ['/batch', fin, fout], { stdio: 'inherit' });
console.log('C# /batch', list.length, 'үг:', Date.now() - t, 'ms (толь ачаалал орсон)');
const cs = fs.readFileSync(fout, 'utf8').split('\n').filter(Boolean).map(l => l.split('\t'));
let diff = 0, bad = 0;
let fixes = 0;
for (const [w, ok, sg, af] of cs) {
  const jok = sp.check(w);
  const jsg = jok ? '' : sp.suggest(w).join('|');
  const jaf = sp.autoFix(w) || '';
  if (!jok) bad++;
  if (jaf) fixes++;
  if ((ok === '1') !== jok || (sg || '') !== jsg || (af || '') !== jaf) { if (++diff < 15) console.log('ЗӨРҮҮ', w, 'C#', ok, sg, af, '| JS', jok, jsg, jaf); }
}
console.log('автомат засвар (autoFix) гаргасан', fixes);
fs.rmSync(tmp, { recursive: true, force: true });
console.log('шалгасан', cs.length, '; буруу гэж танисан', bad, '; зөрүү', diff);
process.exit(diff || cs.length !== list.length ? 1 : 0);
