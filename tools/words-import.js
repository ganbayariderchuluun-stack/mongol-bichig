// Лицензийн серверийн админаас татсан «батлагдсан үгс» JSON-ийг repo-ийн толинд нэмнэ.
//   node tools/words-import.js mongol-bichig-words-YYYY-MM-DD.json [--dry]
//   conv  → dict/script-manual.tsv  (кирилл<TAB>монгол бичиг; _ = U+202F, ~ = U+180E)
//   spell → spell/extra-mn.txt      (mn_MN толинд байхгүй ч зөв кирилл үгс; толь LPPL тул өөрчлөхгүй)
// Дараа нь dict-build.js-ийг ажиллуулна. Байгаа гар засварыг өөрөөр бичсэн бол дарж бичихгүй — анхааруулна.
'use strict';
const fs = require('fs'), path = require('path'), { execFileSync } = require('child_process');
const ROOT = path.join(__dirname, '..');
const args = process.argv.slice(2), dry = args.includes('--dry'), file = args.find(a => !a.startsWith('--'));
if (!file) { console.error('Хэрэглээ: node tools/words-import.js <words.json> [--dry]'); process.exit(1); }
const data = JSON.parse(fs.readFileSync(file, 'utf8'));
if (data.format !== 'mongol-bichig-words/1') { console.error('Файлын хэлбэр танигдсангүй (format: mongol-bichig-words/1 хүлээж байна).'); process.exit(1); }

const CYR = /^[а-яёөү]+(?:-[а-яёөү]+)*$/, MONG = /^[᠀-᢯  ]+$/;
const toNotation = s => s.replace(/ /g, '_').replace(/᠎/g, '~');

// ---- хөрвүүлэлт
const manualFile = path.join(ROOT, 'dict', 'script-manual.tsv');
const manualText = fs.readFileSync(manualFile, 'utf8');
const manual = new Map();
for (const l of manualText.split(/\r?\n/)) { if (!l || l[0] === '#') continue; const [k, v] = l.split('\t'); if (k && v) manual.set(k.trim().toLowerCase(), v.trim()); }
const addConv = [], conflicts = [];
for (const [cyr, mn] of data.conv || []) {
  if (!CYR.test(cyr) || !MONG.test(mn)) { console.warn('алгаслаа (хэлбэр буруу):', cyr); continue; }
  const v = toNotation(mn), have = manual.get(cyr);
  if (have === v) continue;
  if (have) { conflicts.push(cyr + ': байгаа ' + have + ' ≠ шинэ ' + v); continue; }
  manual.set(cyr, v); addConv.push(cyr + '\t' + v);
}

// ---- зөв бичиг
const extraFile = path.join(ROOT, 'spell', 'extra-mn.txt');
const extraText = fs.existsSync(extraFile) ? fs.readFileSync(extraFile, 'utf8') : '# Зөв бичгийн нэмэлт үгс (mn_MN толинд байхгүй ч зөв). Мөр бүрт нэг үг. tools/words-import.js нэмнэ; гараар ч засаж болно.\n';
const extra = new Set(extraText.split(/\r?\n/).filter(l => l && l[0] !== '#').map(l => l.trim().toLowerCase()));
const addSpell = [];
for (const w of data.spell || []) {
  if (!CYR.test(w)) { console.warn('алгаслаа (хэлбэр буруу):', w); continue; }
  if (!extra.has(w)) { extra.add(w); addSpell.push(w); }
}

console.log('Хөрвүүлэлт: +' + addConv.length + (conflicts.length ? ', зөрүүтэй ' + conflicts.length + ' (нэмээгүй)' : ''));
for (const c of conflicts) console.log('  ! ' + c + '  — dict/script-manual.tsv-д гараар шийднэ үү');
console.log('Зөв бичиг: +' + addSpell.length);
if (dry) { console.log('--dry: юу ч бичсэнгүй.'); process.exit(0); }

if (addConv.length) {
  const nl = manualText.includes('\r\n') ? '\r\n' : '\n';
  fs.writeFileSync(manualFile, manualText.replace(/\s*$/, '') + nl + '# ' + new Date().toISOString().slice(0, 10) + ' — хэрэглэгчийн санал (админ баталсан)' + nl + addConv.join(nl) + nl, 'utf8');
}
if (addSpell.length) fs.writeFileSync(extraFile, extraText.replace(/\s*$/, '') + '\n' + addSpell.join('\n') + '\n', 'utf8');
if (addConv.length) execFileSync(process.execPath, [path.join(__dirname, 'dict-build.js')], { stdio: 'inherit' });
if (addConv.length || addSpell.length) console.log('Дараа нь: node build/build-web.js (Add-in), build.ps1 (Word/Excel, суулгагч) → commit → шинэ хувилбар.');
