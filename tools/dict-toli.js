// toli.query.mn-ийн CSV (задалсан: толгой үг<TAB>тайлбар<TAB>монгол бичиг<TAB>галиг) → dict/script-toli.tsv (кирилл<TAB>монгол бичиг)
//   node tools/dict-toli.js <toli.csv> [нэмэлт.csv …]   (эхний файл давуу)
// ЛИЦЕНЗ: http://toli.query.mn/usage — CC BY-NC-SA 3.0 (эх сурвалжийг дурдах, ашгийн бус). Иймд бусад сангаас тусдаа файлд
// хадгална; dict/script-toli.tsv-г устгаад dict-build.js ажиллуулахад бүтээгдэхүүнээс бүрэн хасагдана.
// Зөвхөн «кирилл үг = монгол бичгийн хэлбэр» хосыг авна; толины тайлбар, жишээг АВАХГҮЙ (зохиогчийн эрх).
//
// Эх файлд монгол бичгийг дүрсээр нь шивсэн: ᠶ бараг байхгүй (ямар = ᠠᠮᠠᠷ), ижил дүрстэй ᠲ/ᠳ, ᠬ/ᠭ (эм үг), ᠣ/ᠤ, ᠥ/ᠦ
// холилдсон, эхний үеийн ᠦ = «ᠤᠢ», ᠭ᠎ᠠ = «ᠭ᠋ ᠠ» гэх мэт. Кирилл бичлэгтэй нь тулгаж зөв кодчиллыг сэргээнэ (repair);
// гийгүүлэгчийн араг яс нь тохирохгүй бол (эх файлын алдаа) хаяна.
'use strict';
const fs = require('fs'), path = require('path');
const MVS = '\u180E', NB = '\u202F';
const V = 'ᠠᠡᠢᠣᠤᠥᠦᠧ', CYRW = /^[а-яёөү]+$/;
const front = c => !/[аоуыяё]/.test(c) && (/[эөү]/.test(c) || !/ю/.test(c) && /[еи]/.test(c)); // «юм» — кириллээс нь мэдэхгүй
const back = c => /[аоуыяё]/.test(c) && !/[эөү]/.test(c);

function repair(cyr, raw) {
  let s = raw.replace(/[\u200c\u200d]/g, '').trim();
  // Хувилбар сонгогч: гадаад үгийн ᠲ᠋ ᠳ᠋ ᠦ᠋-г үлдээж, бусдыг (дүрс тааруулах гэсэн) хасна
  s = s.replace(/ᠥ\u180B/g, 'ᠦ\u180B').replace(/([^ᠲᠳᠦ])[\u180B-\u180D]/g, '$1').replace(/[\u180C\u180D]/g, '');
  if (!/[фкпщ]/.test(cyr) && !/[ᠹᠺᠻᠫᠸᠧ]/.test(s)) s = s.replace(/\u180B/g, '');
  s = s.replace(/[ \u202F\u180E]+([ᠠᠡ])$/, MVS + '$1'); // цацлага
  // Салангид бичигдэх төгсгөл
  if (/гүй$/.test(cyr)) s = s.replace(/[ \u202F\u180E]*[ᠦᠥᠤ]ᠢ?[ᠭᠬ][ᠡᠦᠤ]ᠢ?$/, ' ᠦᠭᠡᠢ');
  s = s.replace(/[ \u202F\u180E]+[ᠲᠳ]([ᠠᠡ])ᠢ$/, NB + 'ᠲ$1ᠢ');

  const f = front(cyr), b = back(cyr);
  const tail = f || b ? (/ ᠦᠭᠡᠢ$/.exec(s) || [''])[0] : '';
  if (tail) s = s.slice(0, -tail.length);
  const cy = tail ? cyr.slice(0, -3) : cyr, bk = back(cy), fr = front(cy);
  // Эгшиг зохицол
  const nuur = /^нүүр(?!с)/.test(cy) && /^ᠨᠢᠭᠤᠷ/.test(s); // нүүр ᠨᠢᠭᠤᠷ — бичгээрээ эр үг
  if (/х$/.test(cy)) s = s.replace(/([ᠠᠡᠢ])([ᠤᠦ])$/, '$1ᠬ$2'); // «…ᠭᠠᠤ» — төгсгөлийн ᠬ гээгдсэн
  if (fr && !nuur) s = s.replace(/ᠠ/g, 'ᠡ').replace(/ᠣ/g, 'ᠥ').replace(/ᠤ/g, 'ᠦ');
  if (bk) s = s.replace(/ᠡ/g, 'ᠠ').replace(/ᠥ/g, 'ᠣ').replace(/ᠦ(?!\u180B)/g, 'ᠤ');

  // Эхний үеийн ᠦ/ᠥ-г «ᠤᠢ» гэж шивсэн
  const c1 = /^([^аэиоөуүеёюяый]*)([аэиоөуүеёюяы]+)(й?)/.exec(cy) || ['', '', '', ''];
  if (fr && /^[өү]/.test(c1[2])) s = s.replace(/^([^ᠠ-ᠧ]?)([ᠥᠦ])ᠢ{1,2}(?=[^ᠠ-ᠧ])/, (m, c, v) => c + v + (c1[3] ? 'ᠢ' : ''));
  // ᠶ сэргээх
  if (/^[яёюе]/.test(cy) && s[0] !== 'ᠶ' && !(cy[0] === 'я' && s[0] === 'ᠢ')) s = 'ᠶ' + s;
  if (cy[0] === 'и' && s[0] === 'ᠡ') s = 'ᠶ' + s;
  s = s.replace(/([ᠠᠡᠣᠥ])ᠢᠢ/g, '$1ᠶᠢ').replace(/([ᠤᠦ])ᠢᠢ/g, '$1ᠢ');
  s = s.replace(/ᠢᠢ(?=\u180E?[ᠠᠡᠣᠤᠥᠦ])/g, 'ᠢᠶ').replace(/ᠢ(?=[ᠠᠡᠣᠤᠥᠦ])/g, 'ᠢᠶ');
  s = s.replace(/([ᠠᠡᠣᠤᠥᠦ])ᠢ(?=\u180E[ᠠᠡ])/g, '$1ᠶ').replace(/([ᠠᠡᠣᠤᠥᠦ])ᠢᠶ(?=[ᠠᠡᠣᠤᠥᠦ])/g, '$1ᠶ');
  s = s.replace(/[яёюе]/.test(cy) ? /([ᠠᠡᠣᠤᠥᠦ])(?=\u180E[ᠠᠡ])/g : /(?<=.)([ᠠᠡᠣᠤᠥᠦ])(?=\u180E[ᠠᠡ])/g, '$1ᠶ').replace(/ᠢ(?=\u180E[ᠠᠡ])/g, 'ᠢᠶ').replace(/([ᠠᠡᠣᠥ])ᠢ(?=[^ᠠ-ᠧ\u180B-\u180E \u202F])/g, '$1ᠶᠢ');
  const need = (cy.match(/[аэоөуүий][яёюе]|[уү]й(?=[^аэиоөуүеёюя])/g) || []).length;
  if (need && !/.ᠶ/.test(s)) {
    let n = need;
    s = s.replace(/([ᠠᠡᠣᠤᠥᠦ])(?=[ᠠᠡᠣᠤᠥᠦ])/g, m => n-- > 0 ? m + 'ᠶ' : m);
  }
  // Уруулын эгшиг: эхний үед кириллээр, дараагийн үед ᠤ/ᠦ (ᠣ…ᠣ нь кирилл «о…о» үед л)
  let vi = 0;
  const r1 = { 'о': 'ᠣ', 'ё': 'ᠣ', 'у': 'ᠤ', 'ө': 'ᠥ', 'ү': 'ᠦ', 'ю': fr ? 'ᠦ' : 'ᠤ' }[c1[2][0]];
  // Гадаад үгийн у = «ᠤᠢ» гэж шивсэн (автобус, минут) → ᠦ᠋
  if (/(^|[^у])у([^у]|$)|ью/.test(cy) && cy[0] !== 'ю' && !/й/.test(cy) && !/[эөү]/.test(cy)) s = s.replace(/(?<=[^ᠠ-ᠧ])[ᠤᠦ]ᠢ(?=[^ᠠ-ᠧ\u180B-\u180E \u202F])/g, 'ᠦ\u180B');
  const loan = /[ᠹᠺᠻᠸᠧᠼ\u180B]/.test(s);
  if (!loan) s = s.replace(/[ᠠᠡᠢᠣᠤᠥᠦ]/g, (v, i) => {
    vi++;
    if (!'ᠣᠤᠥᠦ'.includes(v)) return v;
    if (vi === 1 && r1) return r1;
    if (vi === 1) return v;
    if (v === 'ᠣ') return vi === 2 && s[i - 1] === 'ᠣ' ? 'ᠣ' : 'ᠤ';
    return v === 'ᠥ' ? 'ᠦ' : v;
  });
  s = s.replace(/([ᠤᠦ])ᠶᠢ(?=[^ᠠ-ᠧ])/g, '$1ᠢ');
  // ᠲ/ᠳ: эгшгийн өмнө кириллийн т/д-гээр, бусад газар ᠳ
  if (!loan) {
    const cd = [...cy].filter(c => c === 'т' || c === 'д');
    const sd = (s.match(/[ᠲᠳ]/g) || []).length;
    let k = 0;
    s = s.replace(/[ᠲᠳ]/g, (d, i) => {
      const c = cd.length === sd ? cd[k++] : null, nx = s[i + 1];
      if (nx && !V.includes(nx) && nx !== MVS) return 'ᠳ';
      if (!nx) return 'ᠳ';
      return c ? (c === 'т' ? 'ᠲ' : 'ᠳ') : d;
    });
  }
  // ᠬ/ᠭ: эм үгэнд дүрс ижил тул кириллээр (х → ᠬ, г → ᠭ, уртын чимээгүй ᠭ; тг → ᠳᠬ)
  if (!loan) s = fixCons(cy, s);
  else if (!/х/.test(cy)) s = s.replace(/ᠬ/g, 'ᠭ');
  s = s.replace(/ᠨ(?=ᠭ)/g, 'ᠩ');
  if (!loan) s = s.replace(/ᠱ(?=ᠢ)/g, 'ᠰ');
  return (s + tail).trim();
}

// Гийгүүлэгчийн араг яс (dict-wiktionary.js-тэй ижил зарчим)
const LONG = /аа|ээ|оо|өө|уу|үү|ий|ы|я|ё|е|ю|й/;
const CLS = { б: 'B', в: 'B', п: 'B', ф: 'B', г: 'K', к: 'K', х: 'K', д: 'D', т: 'D', ж: 'J', з: 'J', ч: 'J', ц: 'J', с: 'S', ш: 'S', щ: 'S', л: 'L', м: 'M', н: 'N', р: 'R' };
const LCLS = { ᠪ: 'B', ᠫ: 'B', ᠹ: 'B', ᠸ: 'B', ᠬ: 'K', ᠭ: 'K', ᠺ: 'K', ᠻ: 'K', ᠾ: 'K', ᠳ: 'D', ᠲ: 'D', ᠵ: 'J', ᠴ: 'J', ᠼ: 'J', ᠽ: 'J', ᠰ: 'S', ᠱ: 'S', ᠯ: 'L', ᠮ: 'M', ᠨ: 'N', ᠩ: 'N', ᠷ: 'R' };
// Кирилл ба монгол бичгийн гийгүүлэгчдийг зэрэгцүүлнэ. Илүү ᠭ/ᠪ (уртын чимээгүй) урт эгшгийн байранд 0, бусад газар 2 өртөгтэй.
// Буцаах: { cost, pairs: [[кирилл үсэг эсвэл '', бичгийн индекс], …] } эсвэл null (тохирохгүй)
function align(cyr, s) {
  const A = [], B = [];
  for (let i = 0, gap = ''; i < cyr.length; i++) { if (CLS[cyr[i]]) { A.push({ c: cyr[i], long: LONG.test(gap) }); gap = ''; } else gap += cyr[i]; if (i === cyr.length - 1) A.end = LONG.test(gap); }
  [...s].forEach((ch, i) => { if (LCLS[ch]) B.push({ c: ch, i, k: LCLS[ch] }); });
  const memo = new Map();
  const go = (i, j) => {
    if (i === A.length && j === B.length) return { cost: 0, next: null };
    const key = i * 64 + j; if (memo.has(key)) return memo.get(key);
    let best = null; const x = A[i], y = B[j];
    const same = x && y && (CLS[x.c] === y.k || (x.c === 'г' && y.c === 'ᠩ' && A[i + 1] && A[i + 1].c === 'н') // чагнах = ᠴᠢᠩᠨᠠᠬᠤ
      || (x.c === 'м' && y.c === 'ᠨ' && A[i + 1]) || (x.c === 'н' && y.c === 'ᠮ' && A[i + 1])); // ундлах/ᠤᠮᠳᠠᠯᠠᠬᠤ
    if (same) { const r = go(i + 1, j + 1); if (r) best = { cost: r.cost + (CLS[x.c] === y.k ? 0 : 1), pair: [x.c, y.i], next: r }; }
    if (x && x.c === 'в' && y && y.c === 'ᠯ' && B[j + 1] && B[j + 1].k === 'B') { // тавих = ᠲᠠᠯᠪᠢᠬᠤ
      const r = go(i, j + 1); if (r) best = { cost: r.cost + 1, pair: ['', y.i], next: r };
    }
    if (y && (y.k === 'K' || y.k === 'B') && (j || !CLS[cyr[0]])) {
      const r = go(i, j + 1), w = (x ? x.long : A.end) ? 0 : 2;
      if (r && (!best || r.cost + w < best.cost)) best = { cost: r.cost + w, pair: ['', y.i], next: r };
    }
    memo.set(key, best); return best;
  };
  const r = go(0, 0); if (!r) return null;
  const pairs = []; for (let n = r; n && n.pair; n = n.next) pairs.push(n.pair);
  return { cost: r.cost, pairs };
}
// Ижил дүрстэй/андуурсан гийгүүлэгчийг кириллээр: х→ᠬ, г→ᠭ (ᠰ, ᠳ-ийн дараа эгшгийн өмнө ᠬ: сэтгэл ᠰᠡᠳᠬᠢᠯ), ж/з→ᠵ, ч/ц→ᠴ
function fixCons(cyr, s) {
  const r = align(cyr, s); if (!r) return s;
  const o = [...s];
  for (const [c, i] of r.pairs) {
    const k = LCLS[o[i]];
    if (k === 'K') o[i] = c === 'х' ? 'ᠬ' : c === 'г' && 'ᠰᠳ'.includes(o[i - 1]) && V.includes(o[i + 1]) ? 'ᠬ' : 'ᠭ';
    else if (k === 'J' && c) o[i] = 'жз'.includes(c) ? 'ᠵ' : 'ᠴ';
  }
  return o.join('');
}
const cost = (cyr, s) => { const r = align(cyr, s); return r ? r.cost + ((s.match(/[ᠪᠭᠬᠳᠲᠵᠴᠰᠱᠯᠮᠨᠷ]{3}/g) || []).length) : 99; };
const skelOk = (cyr, s) => cost(cyr, s) <= 3;
// Эгшиггүй гийгүүлэгчийн цуваа, хэт богино/урт бичлэгийг таслах нэмэлт шалгуур
function shapeOk(cyr, s) {
  const l = s.replace(/[\u180B-\u180E \u202F]/g, '');
  if (l.length < cyr.replace(/[ьъ]/g, '').length * 0.6 || l.length > cyr.length * 2.2 + 2) return false;
  if (/[ᠪᠭᠬᠳᠲᠵᠴᠰᠱᠯᠮᠨᠷ]{4}/.test(l)) return false;
  if (/^[ᠪᠭᠬᠳᠲᠵᠴᠰᠱᠯᠮᠨᠷ]{2}/.test(l) && CLS[cyr[0]] && !CLS[cyr[1]]) return false;
  if (cyr.length > 2 && /х$/.test(cyr) && /[аэоөи]х$/.test(cyr) && LCLS[l.slice(-1)]) return false; // үйл үг ᠬᠤ/ᠬᠦ-ээр төгсөнө
  return !new RegExp('[' + V + ']{3}').test(l.replace(/ᠢ/g, ''));
}

function headwords(h) {
  h = h.toLowerCase().replace(/[ \u00a0_]*(?:[ivxl]+|[ⅰ-ⅿ]+)[:.]?\s*$/i, '').replace(/[\u00a0_]/g, ' ').replace(/[:.]+\s*$/, '');
  h = h.replace(/\s*\(.*$/, '').trim(); // «олс(он)», «яриа (н)»
  const p = h.split(/\s*[,\/|]\s*/).filter(Boolean);
  return p.filter((x, i) => CYRW.test(x) && (!i || x.length > 2 && x.slice(0, 2) === p[0].slice(0, 2)));
}

function build(...files) {
  const out = new Map(), st = { lines: 0, noScript: 0, noHead: 0, bad: 0 }, rejects = [];
  for (const l of files.map(f => fs.readFileSync(f, 'utf8')).join('\n').split(/\r?\n/)) {
    if (!l) continue;
    st.lines++;
    const c = l.split('\t'), raw = (c[2] || '').trim();
    if (!raw) { st.noScript++; continue; }
    const hs = headwords(c[0]);
    if (!hs.length) { st.noHead++; continue; }
    let vs = raw.split(/\s*[᠂,᠃᠀]\s*/).filter(Boolean);
    if (!vs.length || /[^ᠠ-ᢨ\u180B-\u180E\u200d\u202F ]/.test(vs.join(''))) { st.bad++; continue; }
    hs.forEach((h, i) => {
      const cand = hs.length > 1 && vs.length === hs.length ? [vs[i]] : vs;
      // зайгаар тусгаарласан хувилбарууд
      const all = cand.flatMap(v => [v, ...(/ /.test(v) ? v.split(' ').filter(x => x.length > 2) : [])]);
      const ok = all.map(v => repair(h, v)).filter(v => skelOk(h, v) && shapeOk(h, v)).sort((x, y) => cost(h, x) - cost(h, y));
      if (ok.length) { if (!out.has(h)) out.set(h, []); for (const v of ok) if (!out.get(h).includes(v)) out.get(h).push(v); }
      else { st.bad++; rejects.push(h + '\t' + raw + '\t' + repair(h, cand[0])); }
    });
  }
  return { out, st, rejects };
}
module.exports = { build, repair, skelOk, cost };

if (require.main === module) {
  const files = process.argv.slice(2);
  if (!files.length) { console.error('Хэрэглээ: node tools/dict-toli.js <toli.csv> [нэмэлт.csv …]'); process.exit(1); }
  const { out, st } = build(...files);
  const rows = [...out.entries()].sort((a, b) => a[0].localeCompare(b[0], 'mn'));
  const OUT = path.join(__dirname, '..', 'dict', 'script-toli.tsv');
  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  fs.writeFileSync(OUT, '# toli.query.mn (CC BY-NC-SA 3.0, http://toli.query.mn/usage) — зөвхөн үг ба монгол бичгийн хэлбэр. tools/dict-toli.js кодчиллыг засаж үүсгэсэн, гараар бүү засварла (засвар: script-manual.tsv).\n'
    + rows.map(([k, v]) => k + '\t' + v[0]).join('\n') + '\n', 'utf8');
  console.log('бичсэн', rows.length, st, '→', path.relative(process.cwd(), OUT));
}
