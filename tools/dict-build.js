// dict/script-wiktionary.tsv + dict/script-manual.tsv → conv-dict.js (вэб, Add-in, node)
//                                                    + dist/dict/mongol-script.txt (Word/Excel VBA, суулгагч)
//   node tools/dict-build.js
// Давуу дараалал: гараар нэмсэн > conv.js доторх суурь DICT > Викитоль.
'use strict';
const fs = require('fs'), path = require('path');
const ROOT = path.join(__dirname, '..');
function readTsv(f, manual) {
  const o = {};
  for (const l of fs.readFileSync(path.join(ROOT, 'dict', f), 'utf8').split(/\r?\n/)) {
    if (!l || l[0] === '#') continue;
    const [k, v] = l.split('\t');
    if (!k || !v) continue;
    o[k.trim().toLowerCase()] = manual ? v.trim().replace(/_/g, ' ').replace(/~/g, '᠎') : v.trim();
  }
  return o;
}
const w = readTsv('script-wiktionary.tsv', false), m = readTsv('script-manual.tsv', true);
fs.writeFileSync(path.join(ROOT, 'conv-dict.js'),
  '// tools/dict-build.js үүсгэсэн — гараар бүү засварла. w: Wiktionary (CC BY-SA 4.0, https://en.wiktionary.org), m: гараар нэмсэн.\n'
  + 'var MB_XDICT=' + JSON.stringify({ w, m }) + ';\nif(typeof module!==\'undefined\')module.exports=MB_XDICT;\n', 'utf8');
delete require.cache[require.resolve(path.join(ROOT, 'conv-dict.js'))];
delete require.cache[require.resolve(path.join(ROOT, 'conv.js'))];
const base = require(path.join(ROOT, 'conv.js')).base;
const out = path.join(ROOT, 'dist', 'dict', 'mongol-script.txt');
fs.mkdirSync(path.dirname(out), { recursive: true });
fs.writeFileSync(out, '# Mongol Bichig script dictionary. Most entries from Wiktionary (https://en.wiktionary.org, via kaikki.org), licensed CC BY-SA 4.0 (https://creativecommons.org/licenses/by-sa/4.0/). Format: cyrillic<TAB>script\n'
  + Object.entries(base).map(([k, v]) => k + '\t' + v).join('\n') + '\n', 'utf8');
console.log('conv-dict.js: Викитоль', Object.keys(w).length, '+ гар', Object.keys(m).length, '; нийт', Object.keys(base).length, '→', path.relative(ROOT, out));
