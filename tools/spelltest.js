// Зөв бичгийн хөдөлгүүрийн тест: node tools/spelltest.js [--json out.json]
// Толины үгс + үүсгэсэн дагавартай хэлбэрийг зөв, гажуудуулсан үгийг буруу гэж танихыг шалгана.
'use strict';
const fs = require('fs');
const path = require('path');
const { Speller } = require('../spell/hunspell.js');

const dir = path.join(__dirname, '..', 'third_party', 'mn_MN');
let t = Date.now();
const sp = new Speller(fs.readFileSync(path.join(dir, 'mn_MN.aff'), 'utf8'), fs.readFileSync(path.join(dir, 'mn_MN.dic'), 'utf8'));
console.log('ачаалал', Date.now() - t, 'ms; үг', sp.words.size, '; SFX add', sp.sfxByAdd.size);

let fail = 0;
const expect = (w, v) => { const r = sp.check(w); if (r !== v) { fail++; console.log('  БУРУУ:', w, '→', r, '(хүлээсэн', v + ')'); } };

// 1) Гарын жишээ
for (const w of ['монгол', 'Монгол', 'МОНГОЛ', 'хэл', 'бичиг', 'сургууль', 'сургуулийн', 'сургуульд', 'номын', 'номоо', 'хүмүүс', 'хүмүүсийн', 'явсан', 'явж', 'байна', 'байгаа', 'Улаанбаатар', 'Улаанбаатарт']) expect(w, true);
for (const w of ['монгл', 'сургуль', 'хүмүсийн', 'явсаан', 'байнаа', 'бичгиг', 'номмын']) expect(w, false);

// 2) Дагавар үүсгээд шалгах: санамсаргүй үндэс × тохирох SFX
const rnd = (() => { let s = 12345; return () => (s = (s * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff; })();
// FORBIDDENWORD (!!) үндэсийн дагавартай хэлбэр ч хориотой (Hunspell-ийн дүрэм) тул тестэд оруулахгүй
const entries = [...sp.words.entries()].filter(([w, f]) => f && /^[а-яөүё]+$/.test(w) && !Speller.hasFlag(f, sp.FORBID));
const byFlag = new Map();
for (const list of sp.sfxByAdd.values()) for (const e of list) { if (!byFlag.has(e.flag)) byFlag.set(e.flag, []); byFlag.get(e.flag).push(e); }
let gen = 0, gen2 = 0;
const genWords = [];
for (let k = 0; k < 3000; k++) {
  const [w, f] = entries[Math.floor(rnd() * entries.length)];
  for (const fl of sp.splitFlags(f)) {
    for (const e of byFlag.get(fl) || []) {
      if (e.onlyCpd) continue;
      if (e.strip && !w.endsWith(e.strip)) continue;
      if (e.cond && !e.cond.test(w)) continue;
      const form = w.slice(0, w.length - e.strip.length) + e.add;
      if (!form) continue;
      genWords.push(form); gen++;
      if (!sp.check(form)) { fail++; if (fail < 30) console.log('  үүсгэсэн хэлбэр танигдсангүй:', w, fl, '→', form); }
      if (e.cont) for (const cf of e.cont) for (const e2 of byFlag.get(cf) || []) {
        if (e2.onlyCpd) continue;
        if (e2.strip && !form.endsWith(e2.strip)) continue;
        if (e2.cond && !e2.cond.test(form)) continue;
        const f2 = form.slice(0, form.length - e2.strip.length) + e2.add;
        gen2++;
        if (!sp.check(f2)) { fail++; if (fail < 30) console.log('  2-р түвшин танигдсангүй:', w, '→', form, '→', f2); }
      }
    }
  }
}
console.log('үүсгэсэн хэлбэр', gen, '+ 2-р түвшин', gen2);

// 3) Гажуудуулсан үг: санал болгох чанар
const sample = ['сургуулиуд', 'монголчууд', 'хөдөлмөр', 'эмнэлэг', 'компьютер', 'зөвлөгөө', 'байгууллага', 'хэлбэр', 'ажилчид'];
const typos = { 'сургулиуд': 'сургуулиуд', 'монголчуд': 'монголчууд', 'хөдөлмөөр': 'хөдөлмөр', 'эмнлэг': 'эмнэлэг', 'компютер': 'компьютер', 'зөвлөгөө': null, 'байгуулага': 'байгууллага', 'хэлбээр': 'хэлбэр', 'ажилчдид': 'ажилчид', 'эмнэлег': 'эмнэлэг' };
let hit = 0, tot = 0;
t = Date.now();
for (const [bad, good] of Object.entries(typos)) {
  if (!good) continue;
  tot++;
  const ok = sp.check(bad);
  const s = sp.suggest(bad);
  if (s.includes(good)) hit++;
  console.log(' ', bad, ok ? '(толинд байна!)' : '', '→', s.join(', '));
}
console.log('санал зөв', hit + '/' + tot, '; дундаж', ((Date.now() - t) / tot).toFixed(0), 'ms/үг');

// 3b) Өдөр тутмын алдаа: зөв үг ЭХЭНД гарах ёстой (эрэмбийн регресс)
const first = 'сансан санасан|хэрг хэрэг|гээдд гээд|байнаа байна|сайм сайн|сйан сайн|хэрэк хэрэг|санасн санасан|бутээх бүтээх|байху байх|эмнлэг эмнэлэг|байан байна|бйана байна|байнв байна|гэжж гэж|өнөөдр өнөөдөр|маргаш маргааш|баярлалла баярлалаа|сайхн сайхан|хүүхд хүүхэд|хухэд хүүхэд|болх болох|хийсн хийсэн|учр учир|ямр ямар|гэсн гэсэн|байдаак байдаг|асуудад асуудал|ажилтн ажилтан|захирл захирал|мэдээлл мэдээлэл|бидэнь бидэнд|тантаи тантай';
let fhit = 0, ftot = 0;
for (const p of first.split('|')) {
  const [bad, good] = p.split(' ');
  ftot++;
  const s = sp.suggest(bad);
  if (s[0] === good) fhit++; else { fail++; console.log('  эхний санал буруу:', bad, '→', s.slice(0, 4).join(', '), '(хүлээсэн', good + ')'); }
}
console.log('эхний санал зөв', fhit + '/' + ftot);

// 4) Хурд
t = Date.now();
for (const w of genWords.slice(0, 20000)) sp.check(w);
console.log('check хурд', ((Date.now() - t) / Math.min(20000, genWords.length) * 1000).toFixed(1), 'µs/үг');

// 5) Tokenize
console.log(Speller.tokenize('ААН-ийн 1990-ээд онд Монгол улс, хүн-ам; test үг.').map(x => x.word).join(' | '));

if (process.argv[2] === '--json') {
  const pick = genWords.filter((_, i) => i % 7 === 0).slice(0, 2000).concat(Object.keys(typos), sample);
  fs.writeFileSync(process.argv[3], JSON.stringify(pick.map(w => [w, sp.check(w), sp.check(w) ? [] : sp.suggest(w)])));
}
console.log(fail ? 'АЛДАА ' + fail : 'OK');
process.exit(fail ? 1 : 0);
