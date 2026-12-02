// spell/common-mn.txt (түгээмэл үгс) → spell/hunspell.js ба spell/MongolSpell.cs доторх COMMON мөр.
// Толинд байхгүй үгийг хасна. Хоёр хөдөлгүүрт яг ижил жагсаалт орно.
//   node tools/common-sync.js
'use strict';
const fs = require('fs'), path = require('path');
const ROOT = path.join(__dirname, '..');
const js = path.join(ROOT, 'spell', 'hunspell.js'), cs = path.join(ROOT, 'spell', 'MongolSpell.cs');
const src = fs.readFileSync(path.join(ROOT, 'spell', 'common-mn.txt'), 'utf8');
const all = [...new Set(src.split('\n').filter(l => !l.startsWith('#')).join(' ').split(/\s+/)
  .filter(Boolean).map(w => w.toLowerCase()))];
// Шалгалтыг COMMON-гүй (хоосон) хөдөлгүүрээр хийнэ — check() COMMON-оос хамаардаггүй
const { Speller } = require(js);
const dir = path.join(ROOT, 'third_party', 'mn_MN');
const sp = new Speller(fs.readFileSync(path.join(dir, 'mn_MN.aff'), 'utf8'), fs.readFileSync(path.join(dir, 'mn_MN.dic'), 'utf8'));
const ok = all.filter(w => /^[а-яёөү]+$/.test(w) && sp.check(w));
const bad = all.filter(w => !ok.includes(w));
const line = ok.join(' ');
let a = fs.readFileSync(js, 'utf8');
a = a.replace(/const COMMON = new Set\('[^']*'\.split\(' '\)\);/, () => `const COMMON = new Set('${line}'.split(' '));`);
fs.writeFileSync(js, a, 'utf8');
let b = fs.readFileSync(cs, 'utf8');
b = b.replace(/static readonly HashSet<string> COMMON = new HashSet<string>\("[^"]*"\.Split\(' '\)\);/, () => `static readonly HashSet<string> COMMON = new HashSet<string>("${line}".Split(' '));`);
fs.writeFileSync(cs, b, 'utf8');
console.log('COMMON:', ok.length, 'үг; толинд байхгүй тул хассан:', bad.length ? bad.join(' ') : '—');
