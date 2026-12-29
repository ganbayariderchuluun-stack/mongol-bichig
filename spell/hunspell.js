// Hunspell-тэй нийцтэй жижиг зөв бичгийн шалгагч (mn_MN толинд хэрэгтэй хэсэг).
// Дэмжих: FLAG long, SFX (2 түвшин — continuation), FORBIDDENWORD, NOSUGGEST, ONLYINCOMPOUND,
// REP / MAP / KEY / TRY-гаар санал. PFX, COMPOUNDRULE-ийг хэрэгжүүлээгүй (тоо, товчилсон үгийг тусад нь шийднэ).
// C# хувилбар: spell/MongolSpell.cs — алгоритм яг ижил байх ёстой (tools/spelltest.js-ээр харьцуулна).
(function (root) {
  'use strict';
  const LETTER = /[А-Яа-яЁёӨөҮү]/;
  // Санал эрэмбэлэх: эгшиг/зөөлний тэмдэг дутуу-илүү хямд, ойролцоо авиатай үсэг солих хямд
  const SOFT = 'аэиоуөүыяеёюйьъ';
  const SIM = ['оө', 'уү', 'эе', 'иы', 'ий', 'ьъ', 'шщ', 'гк', 'дт', 'бп', 'зс', 'жч', 'вф', 'её'];
  // COMMON: spell/common-mn.txt-ээс tools/common-sync.js үүсгэнэ — гараар бүү засварла
  const COMMON = new Set('би чи тэр бид та тэд энэ эдгээр тэдгээр үүн түүн үүнийг түүнийг үүний түүний үүнд түүнд үүнээс түүнээс миний чиний бидний таны тэдний манай танай өөр өөрийн өөрөө өөрийгөө өөртөө надад надаас намайг чамайг чамд бидэнд бидэнтэй танд тантай тэдэнд тэдэнтэй түүнтэй үүнтэй хүн хүний хүнд хүнийг хүмүүс хүмүүсийн хүмүүст хүмүүсийг байна байгаа байсан байх байдаг байлаа байжээ байгаагүй байхгүй байгаад байж байвал байхад байхаар байгаль байлгах байсныг байгааг байхыг байдал байдлаар байдлыг байдлын уу байцгаана гэж гэсэн гэх гэдэг гээд гэвэл гэхэд гэнэ гэлээ гэв гэжээ гэхдээ гэвч мэт гэдгийг гэсэнгүй гэе болно болох болсон болж болжээ болгох болгон болсныг болохоор болохыг болохгүй болъё боллоо болов бол болтол юм юу юмаа юмыг юмны юмнаас юмтай юмгүй ямар яаж яагаад хаана хаашаа хаанаас хэзээ хэн хэний хэнд хэнийг хэд хэдэн хэдий тийм тиймээ үгүй ээ за зүгээр мэдээж магадгүй л ч харин бас мөн болон эсвэл тэгээд тэгвэл тэгэхээр тэгэхэд тэгж ингэж ийм ингээд тиймээс иймээс учир учраас тул хэрэв хэдийгээр одоо дараа өмнө хойно урьд урд хойш хүртэл хамт хамтдаа хамгийн маш их бага илүү дутуу нэлээд арай дахин дахиад бүр бүх бүгд бүгдээрээ ганц ганцхан сайн муу сайхан гоё зөв буруу үнэн худал шинэ хуучин том жижиг өндөр нам урт богино хурдан удаан амархан хэцүү хялбар чухал хэрэгтэй хэрэггүй хэрэг хэргийн хэргээ хэрэгт хэрэгцээ шаардлагатай боломжтой боломжгүй өнөөдөр маргааш өчигдөр нөгөөдөр өглөө үдээс орой шөнө өдөр өдрийн долоо хоног сар жил цаг минут баярлалаа уучлаарай амраарай баяртай мэнд мэндчилгээ уулзъя санах санасан санаж санаа санаагаа санаатай санал саналаа санагдаж санагдсан санагдана хийх хийсэн хийж хийгээд хийнэ хийе хийлээ хийгдэх хийгдсэн хийхгүй хийсэнгүй хийдэг мэдэх мэдсэн мэдэж мэдээд мэдэхгүй мэднэ мэдлээ мэдээ мэдээлэл мэдээллийн мэдэгдэл явах явсан явж явна явлаа явъя явдаг явахгүй явуулах явуулсан ирэх ирсэн ирж ирнэ ирлээ ирээд ирэхгүй очих очсон очиж очно очлоо гарах гарсан гарч гарна гарлаа орох орсон орж орно орлоо суух сууж суусан өгөх өгсөн өгч өгнө өгөөд авах авсан авч авна авлаа аваад авъя үзэх үзсэн үзэж үзнэ харах харсан харж харна хэлэх хэлсэн хэлж хэлнэ хэллээ хэлээд ярих ярьсан ярьж ярина ярилцах бичих бичсэн бичиж бичнэ унших уншсан уншиж уншина сурах сурсан сурч сурна заах заасан зааж туслах тусалсан тусалж тусална тусламж ажиллах ажилласан ажиллаж ажиллана ажил ажлын ажилд ажлаа ажилтай ажилгүй гэр гэрт гэрээ гэрийн гэрээсээ гэртээ бүл бүлийн хүүхэд хүүхдийн хүүхдүүд хүүхдүүдийн хүүхдээ хүүхдэд ээж аав ах эгч дүү найз найзууд нөхөр эхнэр охин хүү ном номын номоо сургууль сургуулийн сургуульд багш сурагч оюутан хичээл хичээлээ анги эмнэлэг эмнэлгийн эмнэлэгт эмч эм өвчин эрүүл мэндийн монгол монголын монголд улс улсын улсад хот хотын хотод аймаг сум мөнгө мөнгөө төгрөг үнэ үнэтэй хямд төлөх төлбөр худалдах худалдаж дэлгүүр зах ус хоол хоолоо цай талх мах сүү идэх идсэн уух уусан унтах унтсан босох боссон бүтээх бүтээсэн бүтээж бүтээгдэхүүн хүсэх хүссэн хүсэж хүсэлт хүлээх хүлээсэн хүлээж хүлээгээрэй эхлэх эхэлсэн эхэлж эхлээд дуусах дууссан дуусгах үргэлжлэх үргэлжилж асуух асуусан асууж асуулт хариулах хариулсан хариулт хариу утас утсаар утасны дугаар нэг хоёр гурав дөрөв тав зургаа найм ес арав зуу мянга сая хэсэг талаар тухай тухайн хувьд хүрээнд дагуу шалтгаан эсэх эсэхийг зэрэг зэргийг амьдрал амьдралын ертөнц орон нутаг газар газрын зам замын машин автобус сэтгэл сэтгэлээ хайр хайртай дуртай дургүй гунигтай бэлэн бэлтгэх бэлтгэсэн байгууллага компани ажилтан дарга захирал хурал уулзалт төсөл төлөвлөгөө тайлан шийдвэр асуудал асуудлыг монголчууд аймгийн аймагт сумын суманд засаг засгийн захиргаа захиргааны төр төрийн төрөл төрлийн газарт яам яамны сайд сайдын ерөнхий ерөнхийлөгч ерөнхийлөгчийн хурлын хуралдаан хуралдааны хууль хуулийн хуулиар хуульд журам журмын тогтоол тогтоолын шийдвэрийн захирамж захирамжийн тушаал тушаалын албан албаны алба ажилтны ажилтнууд ажилтнуудын ажилчид ажилчдын ажиллагаа ажиллагааны үйл үйлдвэр үйлдвэрийн үйлчилгээ үйлчилгээний үйлчлүүлэгч үйлчлүүлэгчид эцэг эхийн гэрээний сургуулиуд сургуулиудын сурагчид сурагчдын оюутны оюутнууд оюутнуудын багшийн нар боловсрол боловсролын эмчийн эмчилгээ эмчилгээний өвчний өвчтөн өвчтөний өвчтөнүүд эмийн тусламжийн үзлэг үзлэгийн шинжилгээ шинжилгээний хөгжил хөгжлийн хөгжүүлэх хөгжүүлэлт санхүү санхүүгийн төсөв төсвийн мөнгөний төгрөгийн үнийн татвар татварын банк банкны зээл зээлийн компанийн ахуй ахуйн нэгж нэгжийн байгууллагын байгууллагууд байгууллагуудын хэлтэс хэлтсийн төв төвийн хороо хорооны дүүрэг дүүргийн баг багийн оршин суугч суугчид иргэн иргэний иргэд иргэдийн нийгэм нийгмийн олон олны нийт нийтийн хамтын хамтран хамтрал хөтөлбөр хөтөлбөрийн төслийн арга хэмжээ хэмжээний зорилго зорилгоор зорилт үр дүн дүнгийн тайлангийн судалгаа судалгааны шинжлэх ухаан ухааны технологи технологийн компьютер цахим цахилгаан цахилгааны усны байгалийн орчин орчны нутгийн малчин малчид мал малын хөдөө хөдөөгийн хөдөлмөр хөдөлмөрийн тээвэр тээврийн барилга барилгын сууц байр байрны өрөө хүсэлтийн өргөдөл гомдол асуудлын саналын зөвлөгөө зөвлөмж зөвлөл зөвлөлийн уулзалтын ярилцлага сонин сэтгүүл сэтгүүлч телевиз радио хэвлэл хэвлэлийн сан түүх түүхийн соёл соёлын урлаг урлагийн спорт спортын тэмцээн тэмцээний баяр баярын наадам наадмын шинэчлэл шинэчлэлийн онцгой тусгай бүрэн хангалттай тодорхой байнга үргэлж заримдаа хэрхэн тэрбум жилийн сарын цагийн хугацаа хугацааны үе үеийн удаа хэсгийн хувиар хувь хүрээ шалтгаанаар түүнчлэн бичиг бичгийн суралцах суралцаж хамгаалах хамгаалалт хамгаалалтын хангах хангасан хэрэгжүүлэх хэрэгжүүлсэн хэрэгжилт зохион байгуулах байгуулсан байгуулалт батлах баталсан баталгаа баталгаажуулах шалгах шалгасан хянах хяналт хяналтын үнэлгээ үнэлгээний тооцоо тооцох төлбөрийн худалдаа худалдааны худалдан авалт үйлдвэрлэл үйлдвэрлэлийн хүнс хүнсний бараа барааны бүтээн оролцоо оролцох оролцогч оролцогчид хүлээн зөвшөөрөл зөвшөөрөх эрх эрхийн үүрэг үүргийн хариуцлага хариуцлагын аюулгүй гамшиг осол ослын гал түймэр цагдаа цагдаагийн шүүх шүүхийн прокурор өмгөөлөгч гэмт цэрэг цэргийн батлан бүтээгдэхүүний бүртгэл бүртгэлийн бүлэг бүхий гүйцэтгэл гүйцэтгэх гишүүн гишүүд гишүүдийн даргын захирлын менежер ажилгүйдэл хүндэтгэлтэй хүндэтгэсэн эрдэм эрдмийн эрдэмтэн эрдэмтэд коллеж ангийн хичээлийн шалгалт шалгалтын дүнгээр дархан эрдэнэт'.split(' '));

  function compileCond(c) {
    if (!c || c === '.') return null;
    let re = '', i = 0;
    while (i < c.length) {
      const ch = c[i];
      if (ch === '[') {
        const j = c.indexOf(']', i);
        let body = c.slice(i + 1, j), neg = false;
        if (body[0] === '^') { neg = true; body = body.slice(1); }
        re += '[' + (neg ? '^' : '') + body.replace(/[\\\]\-^]/g, '\\$&') + ']';
        i = j + 1;
      } else if (ch === '.') { re += '[\\s\\S]'; i++; }
      else { re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); i++; }
    }
    return new RegExp('(?:' + re + ')$');
  }

  class Speller {
    constructor(aff, dic) {
      this.flagLong = false;
      this.sfxByAdd = new Map();      // add -> [entry]
      this.contIndex = new Map();     // flag -> Map(add -> [entry]) : cont-д тэр флагтай entry-үүд
      this.maxAdd = 0;
      this.rep = []; this.map = []; this.key = ''; this.tryChars = '';
      this.FORBID = '!!'; this.NOSUG = null; this.ONLYCPD = null;
      this.words = new Map();
      this.user = new Set();
      this._parseAff(aff);
      this._parseDic(dic);
    }

    splitFlags(s) {
      if (!s) return [];
      if (!this.flagLong) return [...s];
      const out = [];
      for (let i = 0; i + 1 < s.length; i += 2) out.push(s.slice(i, i + 2));
      return out;
    }

    static hasFlag(flags, f) {
      if (!flags) return false;
      for (let i = 0; i + 1 < flags.length; i += 2) if (flags[i] === f[0] && flags[i + 1] === f[1]) return true;
      return false;
    }

    _parseAff(text) {
      const lines = text.split(/\r?\n/);
      let keyDone = false;
      for (let n = 0; n < lines.length; n++) {
        const line = lines[n];
        if (!line || line[0] === '#') continue;
        const p = line.trim().split(/\s+/);
        switch (p[0]) {
          case 'FLAG': this.flagLong = p[1] === 'long'; break;
          case 'FORBIDDENWORD': this.FORBID = p[1]; break;
          case 'NOSUGGEST': this.NOSUG = p[1]; break;
          case 'ONLYINCOMPOUND': this.ONLYCPD = p[1]; break;
          case 'TRY': this.tryChars = p[1] || ''; break;
          case 'KEY': if (!keyDone) { this.key = p[1] || ''; keyDone = true; } break;
          case 'REP':
            if (p.length >= 3) this.rep.push([p[1], p[2]]);
            break;
          case 'MAP':
            if (p.length >= 2 && !/^\d+$/.test(p[1])) {
              const g = []; const s = p[1];
              for (let i = 0; i < s.length; i++) {
                if (s[i] === '(') { const j = s.indexOf(')', i); g.push(s.slice(i + 1, j)); i = j; } else g.push(s[i]);
              }
              this.map.push(g);
            }
            break;
          case 'SFX': {
            if (p.length >= 4 && (p[2] === 'Y' || p[2] === 'N') && /^\d+$/.test(p[3]) && p.length === 4) break; // толгой
            if (p.length < 4) break;
            const flag = p[1], strip = p[2] === '0' ? '' : p[2];
            let [add, cont] = p[3].split('/');
            if (add === '0') add = '';
            const e = { flag, strip, add, cont: cont ? this.splitFlags(cont) : null, cond: compileCond(p[4]) };
            if (e.cont && this.ONLYCPD && e.cont.includes(this.ONLYCPD)) e.onlyCpd = true;
            if (!this.sfxByAdd.has(add)) this.sfxByAdd.set(add, []);
            this.sfxByAdd.get(add).push(e);
            if (add.length > this.maxAdd) this.maxAdd = add.length;
            if (e.cont) for (const cf of e.cont) {
              if (!this.contIndex.has(cf)) this.contIndex.set(cf, new Map());
              const m = this.contIndex.get(cf);
              if (!m.has(add)) m.set(add, []);
              m.get(add).push(e);
            }
            break;
          }
        }
      }
    }

    _parseDic(text) {
      let i = text.indexOf('\n') + 1; // эхний мөр: тоо
      const len = text.length;
      while (i < len) {
        let j = text.indexOf('\n', i);
        if (j < 0) j = len;
        let line = text.slice(i, j);
        i = j + 1;
        if (!line || line[0] === '#') continue;
        if (line.endsWith('\r')) line = line.slice(0, -1);
        const sp = line.search(/[\t ]/);
        if (sp >= 0) line = line.slice(0, sp);
        let w = line, f = '';
        const sl = line.indexOf('/');
        if (sl > 0) { w = line.slice(0, sl); f = line.slice(sl + 1); }
        const prev = this.words.get(w);
        this.words.set(w, prev === undefined ? f : prev + f);
      }
    }

    // Үгийн хэлбэр толинд байгаа эсэх. Үндсийн флагуудыг буцаана (null = байхгүй).
    _root(w) {
      const f = this.words.get(w);
      if (f === undefined) return this.user.has(w) ? '' : null;
      if (Speller.hasFlag(f, this.FORBID) || (this.ONLYCPD && Speller.hasFlag(f, this.ONLYCPD))) return null;
      return f;
    }

    _form(w) {
      const r = this._root(w);
      if (r !== null) return r;
      const n = w.length;
      for (let L = 0; L <= Math.min(n, this.maxAdd); L++) {
        const list = this.sfxByAdd.get(w.slice(n - L));
        if (!list) continue;
        const stem = w.slice(0, n - L);
        for (const e of list) {
          if (e.onlyCpd) continue;
          const base = stem + e.strip;
          if (!base || (e.cond && !e.cond.test(base))) continue;
          const f = this.words.get(base);
          if (f !== undefined && Speller.hasFlag(f, e.flag) && !Speller.hasFlag(f, this.FORBID)) return f;
          // 2 дахь түвшин: base = үндэс + дотоод дагавар (cont-д e.flag-тай)
          const inner = this.contIndex.get(e.flag);
          if (!inner) continue;
          const m = base.length;
          for (let L1 = 0; L1 <= Math.min(m, this.maxAdd); L1++) {
            const l1 = inner.get(base.slice(m - L1));
            if (!l1) continue;
            const stem1 = base.slice(0, m - L1);
            for (const e1 of l1) {
              const b1 = stem1 + e1.strip;
              if (!b1 || (e1.cond && !e1.cond.test(b1))) continue;
              const f1 = this.words.get(b1);
              if (f1 !== undefined && Speller.hasFlag(f1, e1.flag) && !Speller.hasFlag(f1, this.FORBID)) return f1;
            }
          }
        }
      }
      return null;
    }

    static capType(w) {
      const up = w.toUpperCase(), lo = w.toLowerCase();
      if (w === lo) return 0;           // жижиг
      if (w === up && w.length > 1) return 2;  // БҮГД ТОМ
      if (w[0] === up[0] && w.slice(1) === lo.slice(1)) return 1;  // Эхний том
      return 3;                          // холимог
    }
    static initCap(w) { return w[0].toUpperCase() + w.slice(1).toLowerCase(); }

    _checkCased(w) {
      if (this._form(w) !== null) return true;
      const ct = Speller.capType(w);
      if (ct === 1 || ct === 3) return this._form(w.toLowerCase()) !== null;
      if (ct === 2) return this._form(w.toLowerCase()) !== null || this._form(Speller.initCap(w)) !== null;
      return false;
    }

    check(word) {
      if (!word || !LETTER.test(word)) return true;
      if (this._checkCased(word)) return true;
      if (word.includes('-')) {
        const parts = word.split('-').filter(Boolean);
        if (!parts.length) return true;
        // Товчилсон үг / нэр + нөхцөл (ААН-ийн): эхний хэсэг зөв бол зөв
        if (this._checkCased(parts[0])) return true;
      }
      return false;
    }

    _ok(w) { // санал болгоход тохирох (NOSUGGEST биш)
      const f = this._form(w);
      return f !== null && !(this.NOSUG && Speller.hasFlag(f, this.NOSUG));
    }

    suggest(word, max = 8) {
      const { out, ct } = this._ranked(word);
      let res = out.slice(0, max).map(x => x[2]);
      if (ct === 1) res = res.map(s => s[0] === s[0].toUpperCase() ? s : Speller.initCap(s));
      else if (ct === 2) res = res.map(s => s.toUpperCase());
      return [...new Set(res)];
    }

    // Бичих явцад автоматаар засах: зөвхөн жижиг үсгийн, ≥3 үсэгтэй, толинд байхгүй үг; эхний санал ойрхон
    // (оноо ≤ AUTOFIX_MAX) бөгөөд дараагийнхаасаа тод давуу (≥ AUTOFIX_GAP) бол л тэр саналыг буцаана, үгүй бол null.
    // known: үгийн сангийн кирилл үгс (MongolSpell.cs Known) — өөрийг нь ч, нөхцөлтэйг нь ч солихгүй.
    _isKnown(w) {
      const K = this.known;
      if (!K) return false;
      if (K.has(w)) return true;
      for (let L = w.length - 1; L >= Math.max(4, w.length - 6); L--) { const s = w.slice(0, L); if (K.has(s) && !this.check(s)) return true; }
      return false;
    }
    autoFix(word) {
      if (!word || word.length < 3 || word !== word.toLowerCase() || this.check(word) || this._isKnown(word)) return null;
      const { out } = this._ranked(word);
      const a = out[0], b = out[1];
      if (!a || a[2].includes(' ') || a[3] > Speller.AUTOFIX_MAX) return null;
      if (b && b[3] - a[3] < (word.length < 4 ? Speller.AUTOFIX_GAP3 : Speller.AUTOFIX_GAP)) return null;
      return a[2];
    }

    _ranked(word) {
      const ct = Speller.capType(word);
      const w = ct === 0 ? word : word.toLowerCase();
      // Нэр дэвшигч бүр алдааны төрлөөр жинтэй: REP 0 < MAP 1 < солих 2 < дутуу 3 < KEY 4 < илүү 5 < буруу үсэг 6 < салгах 7
      const out = [], seen = new Set([w]);
      let wt = 0;
      const add = c => {
        if (seen.has(c)) return;
        seen.add(c);
        if (c.includes(' ')) { if (c.split(' ').every(x => x.length > 1 && this._ok(x))) out.push([wt, out.length, c]); }
        else if (this._ok(c)) out.push([wt, out.length, c]);
      };
      if (ct !== 0) { // том үсгийн хэлбэр л буруу байж магадгүй
        const ic = Speller.initCap(w);
        if (ic !== word && this._ok(ic)) out.push([-1, -1, ic]);
      }
      // REP
      for (const [from, to0] of this.rep) {
        const to = to0.replace(/_/g, ' ');
        let f = from, start = false, end = false;
        if (f[0] === '^') { start = true; f = f.slice(1); }
        if (f.endsWith('$')) { end = true; f = f.slice(0, -1); }
        if (!f) continue;
        if (start || end) {
          if (start && end) { if (w === f) add(to); }
          else if (start) { if (w.startsWith(f)) add(to + w.slice(f.length)); }
          else if (w.endsWith(f)) add(w.slice(0, w.length - f.length) + to);
          continue;
        }
        let i = w.indexOf(f);
        while (i >= 0) { add(w.slice(0, i) + to + w.slice(i + f.length)); i = w.indexOf(f, i + 1); }
      }
      // MAP
      wt = 1;
      for (const g of this.map) for (const a of g) {
        let i = w.indexOf(a);
        while (i >= 0) {
          for (const b of g) if (b !== a) add(w.slice(0, i) + b + w.slice(i + a.length));
          i = w.indexOf(a, i + 1);
        }
      }
      // Зэргэлдээ хоёр үсэг солих
      wt = 2;
      for (let i = 0; i + 1 < w.length; i++) add(w.slice(0, i) + w[i + 1] + w[i] + w.slice(i + 2));
      const T = [...this.tryChars].filter(c => c === c.toLowerCase());
      // Дутуу үсэг нэмэх
      wt = 3;
      for (let i = 0; i <= w.length; i++) for (const c of T) add(w.slice(0, i) + c + w.slice(i));
      // Гарын ойролцоо товч (KEY)
      wt = 4;
      const groups = this.key.split('|');
      for (let i = 0; i < w.length; i++) for (const g of groups) {
        const k = g.indexOf(w[i]);
        if (k < 0) continue;
        if (k > 0) add(w.slice(0, i) + g[k - 1] + w.slice(i + 1));
        if (k + 1 < g.length) add(w.slice(0, i) + g[k + 1] + w.slice(i + 1));
      }
      // Илүү үсэг хасах
      wt = 5;
      for (let i = 0; i < w.length; i++) add(w.slice(0, i) + w.slice(i + 1));
      // Буруу үсэг солих
      wt = 6;
      for (let i = 0; i < w.length; i++) for (const c of T) if (c !== w[i]) add(w.slice(0, i) + c + w.slice(i + 1));
      // Хоёр үг болгон салгах
      wt = 7;
      for (let i = 2; i < w.length - 1; i++) add(w.slice(0, i) + ' ' + w.slice(i));
      // Ойрын санал цөөн бол хоёр «хямд» засвар (эгшиг нэмэх/хасах/солих, ойролцоо авиа, байр солих)
      wt = 8;
      if (w.length >= 3 && w.length <= 12 && out.filter(o => !o[2].includes(' ') && this._dist(w, o[2]) <= 100).length < 2) {
        const l1 = Speller._cheap(w, true);
        for (const a of l1) for (const b of Speller._cheap(a, false)) add(b);
      }
      // Эрэмбэ: жинтэй засварын зай (давхар үсэг/эгшиг дутуу-илүү хямд) + эхний үсэг өөрчлөгдвөл торгууль
      // − түгээмэл үг бол урамшуулал. REP-ээс гарсан олон үсгийн солилт 120-оос хэтрэхгүй.
      for (const o of out) {
        if (o[0] < 0) { o.push(-1000); continue; }
        let d = this._dist(w, o[2]);
        if (o[0] === 0 && d > 120) d = 120;
        if (o[2][0] !== w[0]) d += 30;
        if (COMMON.has(o[2])) d -= 40;
        o.push(d);
      }
      out.sort((a, b) => a[3] - b[3] || a[0] - b[0] || a[1] - b[1]);
      return { out, ct };
    }

    // Нэг хямд засвар (шалгалтгүй): хасах, эгшиг нэмэх, эгшиг↔эгшиг / ойролцоо авиа солих, байр солих
    // full=false (2 дахь шат): эгшиг нэмэхийн оронд зөвхөн үсэг давхарлана
    static _cheap(w, full) {
      const r = [];
      for (let i = 0; i < w.length; i++) r.push(w.slice(0, i) + w.slice(i + 1));
      if (full) { for (let i = 0; i <= w.length; i++) for (const c of SOFT) r.push(w.slice(0, i) + c + w.slice(i)); }
      else for (let i = 0; i < w.length; i++) r.push(w.slice(0, i) + w[i] + w.slice(i));
      for (let i = 0; i < w.length; i++) {
        const a = w[i];
        if (SOFT.includes(a)) { for (const c of SOFT) if (c !== a) r.push(w.slice(0, i) + c + w.slice(i + 1)); }
        for (const p of SIM) {
          const b = p[0] === a ? p[1] : p[1] === a ? p[0] : '';
          if (b && !(SOFT.includes(a) && SOFT.includes(b))) r.push(w.slice(0, i) + b + w.slice(i + 1));
        }
      }
      for (let i = 0; i + 1 < w.length; i++) if (w[i] !== w[i + 1]) r.push(w.slice(0, i) + w[i + 1] + w[i] + w.slice(i + 2));
      return r;
    }

    // Жинтэй засварын зай (×100, бүхэл тоо — C#-тай яг ижил)
    _cost1(s, k) { // s[k]-г нэмэх/хасах
      const c = s[k];
      if (c === s[k - 1] || c === s[k + 1]) return 50;
      return SOFT.includes(c) ? 80 : 100;
    }
    _sub(a, b) {
      for (const p of SIM) if ((p[0] === a && p[1] === b) || (p[0] === b && p[1] === a)) return 60;
      for (const g of this.key.split('|')) { const i = g.indexOf(a), j = g.indexOf(b); if (i >= 0 && j >= 0 && Math.abs(i - j) === 1) return 80; }
      return 100;
    }
    _dist(a, b) {
      const n = a.length, m = b.length;
      const d = [];
      for (let i = 0; i <= n; i++) { d.push(new Array(m + 1).fill(0)); }
      for (let i = 1; i <= n; i++) d[i][0] = d[i - 1][0] + this._cost1(a, i - 1);
      for (let j = 1; j <= m; j++) d[0][j] = d[0][j - 1] + this._cost1(b, j - 1);
      for (let i = 1; i <= n; i++) for (let j = 1; j <= m; j++) {
        let v = Math.min(d[i - 1][j] + this._cost1(a, i - 1), d[i][j - 1] + this._cost1(b, j - 1),
          d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : this._sub(a[i - 1], b[j - 1])));
        if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1] && a[i - 1] !== a[i - 2]) v = Math.min(v, d[i - 2][j - 2] + 70);
        d[i][j] = v;
      }
      return d[n][m];
    }

    addWord(w) { this.user.add(w); this.user.add(w.toLowerCase()); }

    // Текстээс шалгах үгсийг гаргана: {word, start, end}
    static tokenize(text) {
      const out = [];
      const re = /[А-Яа-яЁёӨөҮү]+(?:-[А-Яа-яЁёӨөҮү]+)*/g;
      let m;
      while ((m = re.exec(text))) {
        const s = m.index, e = s + m[0].length;
        const before = text[s - 1] || '', after = text[e] || '';
        if (/[0-9A-Za-z]/.test(before) || /[0-9A-Za-z]/.test(after)) continue; // тоо/латин холимог
        if (before === '-' && /[0-9A-Za-zА-ЯЁӨҮ]/.test(text[s - 2] || '')) continue; // 1990-ээд, ААН-ийн
        out.push({ word: m[0], start: s, end: e });
      }
      return out;
    }
  }
  // autoFix-ийн босго (MongolSpell.cs-тэй ижил). Тест: 69 алдаанаас 48-ыг зөв, 0 буруу засав.
  Speller.AUTOFIX_MAX = 100; Speller.AUTOFIX_GAP = 30; Speller.AUTOFIX_GAP3 = 60;

  if (typeof module !== 'undefined' && module.exports) module.exports = { Speller };
  root.MBSpeller = Speller;
})(typeof window !== 'undefined' ? window : globalThis);
