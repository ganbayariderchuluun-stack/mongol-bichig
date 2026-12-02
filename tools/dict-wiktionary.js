// Викитоль (Wiktionary, kaikki.org-ийн задалсан өгөгдөл) → dict/script-wiktionary.tsv  (кирилл<TAB>монгол бичиг)
//   node tools/dict-wiktionary.js <kaikki.org-dictionary-Mongolian.jsonl>
// Эх: https://kaikki.org/dictionary/Mongolian/ (Wiktionary, CC BY-SA 4.0). Үр дүнгийн файл ч CC BY-SA 4.0.
// Авах дүрэм:
//  1) forms[]-ийн «Mongolian» шошготой (стандарт) монгол бичгийн хэлбэр (archaic/alternative биш);
//  2) байхгүй бол «Inherited from Classical Mongolian X (rom)» — гийгүүлэгчийн араг яс кирилл үгтэй тохирвол
//     (жишээ нь байх ← bayiqu; харин гэх ← kemekü тохирохгүй тул авахгүй).
'use strict';
const fs = require('fs'), path = require('path');
const src = process.argv[2];
if (!src) { console.error('usage: node tools/dict-wiktionary.js <jsonl>'); process.exit(1); }
const OUT = path.join(__dirname, '..', 'dict', 'script-wiktionary.tsv');
const MS = /[ᠠ-᢯]/;
const CYR = /^[а-яёөү]+$/;

// Гийгүүлэгчийн араг яс: ойролцоо авиаг нэг ангид
const CLS = { б: 'B', в: 'B', п: 'B', ф: 'B', г: 'K', к: 'K', х: 'K', д: 'D', т: 'D', ж: 'J', з: 'J', ч: 'J', ц: 'J', с: 'S', ш: 'S', щ: 'S', л: 'L', м: 'M', н: 'N', р: 'R' };
const LCLS = { b: 'B', w: 'B', v: 'B', p: 'B', f: 'B', g: 'K', 'γ': 'K', 'ɣ': 'K', q: 'K', k: 'K', x: 'K', h: 'K', d: 'D', t: 'D', j: 'J', 'ǰ': 'J', 'č': 'J', c: 'J', z: 'J', s: 'S', 'š': 'S', l: 'L', m: 'M', n: 'N', 'ŋ': 'N', r: 'R' };
const skelC = w => [...w].map(c => CLS[c] || '').join('');
const skelL = r => [...r.toLowerCase().normalize('NFC')].map(c => LCLS[c] || '').join('');
function skelOk(cyr, rom) {
  const a = skelC(cyr), b = skelL(rom);
  if (!a || !b || a[0] !== b[0]) return false;
  // кирилл араг яс нь сонгодог араг ясны дэд дараалал, илүү үсэг нь зөвхөн γ/g/b/w (урт эгшигт уусдаг)
  let i = 0;
  for (const ch of b) { if (i < a.length && ch === a[i]) i++; else if (ch !== 'K' && ch !== 'B') return false; }
  return i === a.length;
}

const pick = new Map(); // кирилл → {s, src}
let nForms = 0, nEty = 0, nEtyRej = 0;
for (const line of fs.readFileSync(src, 'utf8').split('\n')) {
  if (!line.trim()) continue;
  let e; try { e = JSON.parse(line); } catch { continue; }
  const w = String(e.word || '').toLowerCase();
  if (!CYR.test(w) || w.length < 1) continue;
  const forms = (e.forms || []).filter(f => MS.test(f.form || '') && !/[^᠀-᢯  ]/.test(f.form));
  const std = forms.find(f => (f.tags || []).includes('Mongolian') && !(f.tags || []).some(t => /archaic|alternative|obsolete|dated|plural|genitive|accusative|dative|ablative|comitative|instrumental|directional/.test(t)));
  if (std) { if (!pick.has(w) || pick.get(w).src !== 'form') { pick.set(w, { s: std.form, src: 'form' }); nForms++; } continue; }
  if (pick.has(w)) continue;
  for (const t of e.etymology_templates || []) {
    const a = t.args || {};
    if (!/^(inh|inh\+|der|bor)$/.test(t.name || '') || a['2'] !== 'cmg') continue;
    const s = a['3'] || '', m = /\(([^)]+)\)/.exec(t.expansion || '');
    if (!MS.test(s) || /[^᠀-᢯]/.test(s) || !m) continue;
    if (skelOk(w, m[1])) { pick.set(w, { s, src: 'ety' }); nEty++; } else nEtyRej++;
    break;
  }
}
const rows = [...pick.entries()].sort((a, b) => a[0].localeCompare(b[0], 'mn'));
fs.mkdirSync(path.dirname(OUT), { recursive: true });
fs.writeFileSync(OUT, '# Wiktionary (https://en.wiktionary.org, kaikki.org-ийн задалсан хувилбар) — CC BY-SA 4.0. tools/dict-wiktionary.js үүсгэсэн, гараар бүү засварла.\n'
  + rows.map(([k, v]) => k + '\t' + v.s).join('\n') + '\n', 'utf8');
console.log('бичсэн', rows.length, '(forms', nForms, '+ ety', nEty, '; ety тохироогүй', nEtyRej + ')', '→', path.relative(process.cwd(), OUT));
