// dict/script-wiktionary.tsv + dict/script-manual.tsv → conv-dict.js (вэб, Add-in, node)
//                                                    + dist/dict/mongol-script.txt (Word/Excel VBA, суулгагч)
//   node tools/dict-build.js
//   dict/script-toli.tsv (+ script-toli-first.txt) → conv-toli.js, dist/dict/mongol-script-toli.txt (нөөц сан; файл байхгүй бол хоосон)
// Давуу дараалал: гараар нэмсэн > conv.js доторх суурь DICT > Викитоль > toli.query.mn (зөвхөн бусад нь танихгүй үед).
'use strict';
const fs = require('fs'), path = require('path');
const ROOT = path.join(__dirname, '..');
function readTsv(f, manual) {
  const o = {};
  for (const l of fs.readFileSync(path.join(ROOT, 'dict', f), 'utf8').split(/\r?\n/)) {
    if (!l || l[0] === '#') continue;
    const [k, v] = l.split('\t');
    if (!k || !v) continue;
    o[k.trim().toLowerCase()] = manual ? v.trim().replace(/_/g, ' ').replace(/~/g, '᠎') : v.trim().replace(/ (?=(?:[ᠤᠦ]ᠨ?|ᠶᠢᠨ?|ᠢ)$)/, '\u202F'); // залгаврын өмнө нарийн зай
  }
  return o;
}
// toli.query.mn — өөр лицензтэй тул тусдаа файлд
const has = f => fs.existsSync(path.join(ROOT, 'dict', f));
const t = has('script-toli.tsv') ? readTsv('script-toli.tsv', false) : {}, first = {};
if (has('script-toli-first.txt')) for (const k of fs.readFileSync(path.join(ROOT, 'dict', 'script-toli-first.txt'), 'utf8').split(/\r?\n/).filter(l => l && l[0] !== '#').join(' ').split(/\s+/)) if (t[k]) first[k] = t[k];
// Хянаж хассан үгс (tools/review.js)
if (has('script-toli-skip.txt')) for (const k of fs.readFileSync(path.join(ROOT, 'dict', 'script-toli-skip.txt'), 'utf8').split(/\r?\n/)) if (k && k[0] !== '#') { delete t[k.trim()]; delete first[k.trim()]; }
const w = readTsv('script-wiktionary.tsv', false), m = readTsv('script-manual.tsv', true);
fs.writeFileSync(path.join(ROOT, 'conv-dict.js'),
  '// tools/dict-build.js үүсгэсэн — гараар бүү засварла. w: Wiktionary (CC BY-SA 4.0, https://en.wiktionary.org), m: гараар нэмсэн.\n'
  + 'var MB_XDICT=' + JSON.stringify({ w, m }) + ';\nif(typeof module!==\'undefined\')module.exports=MB_XDICT;\n', 'utf8');
const { data: { DICT } } = require(path.join(ROOT, 'conv.js'));
for (const k of Object.keys(t)) if (first[k] || w[k] || m[k] || DICT[k]) delete t[k];
const TOLI_SRC = 'toli.query.mn (Mongol helnii tailbar toli; words and script forms only, encoding repaired), CC BY-NC-SA 3.0, http://toli.query.mn/usage';
fs.writeFileSync(path.join(ROOT, 'conv-toli.js'), '// tools/dict-build.js үүсгэсэн — гараар бүү засварла. ' + TOLI_SRC + '\nvar MB_XTOLI=' + JSON.stringify({ f: first, t })
  + ';\nif(typeof module!==\'undefined\')module.exports=MB_XTOLI;\n', 'utf8');
delete require.cache[require.resolve(path.join(ROOT, 'conv-toli.js'))];
delete require.cache[require.resolve(path.join(ROOT, 'conv-dict.js'))];
delete require.cache[require.resolve(path.join(ROOT, 'conv.js'))];
const base = require(path.join(ROOT, 'conv.js')).base;
const out = path.join(ROOT, 'dist', 'dict', 'mongol-script.txt');
fs.mkdirSync(path.dirname(out), { recursive: true });
fs.writeFileSync(out, '# Mongol Bichig script dictionary. Most entries from Wiktionary (https://en.wiktionary.org, via kaikki.org), licensed CC BY-SA 4.0 (https://creativecommons.org/licenses/by-sa/4.0/). Format: cyrillic<TAB>script\n'
  + Object.entries(base).map(([k, v]) => k + '\t' + v).join('\n') + '\n', 'utf8');
fs.writeFileSync(path.join(path.dirname(out), 'mongol-script-toli.txt'), '# ' + TOLI_SRC + '. Format: cyrillic<TAB>script\n'
  + Object.entries(t).map(([k, v]) => k + '\t' + v).join('\n') + '\n', 'utf8');
console.log('conv-toli.js:', Object.keys(t).length, '+ түрүүлэх', Object.keys(first).length);
console.log('conv-dict.js: Викитоль', Object.keys(w).length, '+ гар', Object.keys(m).length, '; нийт', Object.keys(base).length, '→', path.relative(ROOT, out));
