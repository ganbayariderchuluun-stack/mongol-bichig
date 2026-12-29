// Word / Excel дээр хөрвүүлэх логик (taskpane.js, commands.js хоёулаа ашиглана).
// conv.js (convert) болон license.js (MBLicense) өмнө нь ачаалагдсан байх ёстой.
(function (root) {
  const CYR = /[А-Яа-яЁёӨөҮү\u1888\u1889]|[\u1820-\u1827]\u1836\u1822[\u1828-\u1842]/; // кирилл, эсвэл засах монгол бичиг (conv.js PUNC, fixYi)
  const FONT = 'Mongolian Baiti';
  const K_DICT = 'mb.userDict';

  function userDict() {
    const d = {};
    const raw = root.localStorage.getItem(K_DICT) || '';
    for (const line of raw.split('\n')) {
      const m = line.split('=');
      if (m.length === 2 && m[0].trim() && m[1].trim()) d[m[0].trim().toLowerCase()] = m[1].trim();
    }
    return d;
  }

  function toMongol(text, user) {
    return convert(text, user || userDict()).map(p => p.t).join('');
  }

  // Таамагласан үгтэй хэсгүүд: «Шалгах үгс»-д засвар хийхэд эх кириллээс нь дахин хөрвүүлнэ (refix)
  let kept = [], keptKind = '';
  function conv(text, user, gs) {
    const parts = convert(text, user), had = parts.some(p => p.k === 'guess');
    MBReview.guesses(parts, gs);
    return { t: parts.map(p => p.t).join(''), had };
  }
  async function dropKept() {
    const old = kept, kind = keptKind;
    kept = []; keptKind = '';
    if (kind === 'word' && old.length) try { await Word.run(old.map(k => k.r), async ctx => { for (const k of old) ctx.trackedObjects.remove(k.r); await ctx.sync(); }); } catch (e) { /* баримт хаагдсан */ }
  }
  // Буцаах: дахин хөрвүүлсэн хэсгийн тоо. Хэрэглэгч тэр хэсгийг өөрчилсөн бол хүрэхгүй.
  async function refix() {
    if (!kept.length) return 0;
    const user = userDict(), items = kept;
    let n = 0;
    if (keptKind === 'word') {
      await Word.run(items.map(k => k.r), async ctx => {
        for (const k of items) k.r.load('text');
        await ctx.sync();
        for (const k of items) {
          const t = toMongol(k.src, user);
          if (k.r.text !== k.out || t === k.out) continue;
          const nr = k.r.insertText(t, 'Replace');
          nr.font.name = FONT; ctx.trackedObjects.remove(k.r); ctx.trackedObjects.add(nr);
          k.r = nr; k.out = t; n++;
        }
        await ctx.sync();
      });
    } else {
      await Excel.run(async ctx => {
        for (const k of items) { k.c = ctx.workbook.worksheets.getItem(k.sheet).getCell(k.row, k.col); k.c.load('formulas'); }
        await ctx.sync();
        for (const k of items) {
          const t = toMongol(k.src, user);
          if (k.c.formulas[0][0] === k.out && t !== k.out) { k.c.formulas = [[t]]; k.out = t; n++; }
        }
        await ctx.sync();
      });
    }
    return n;
  }

  // Word: сонголт (эсвэл whole=true үед бүх баримт) доторх догол мөр бүрийг хөрвүүлнэ.
  async function wordConvert(whole) {
    const user = userDict(), gs = new Map();
    await dropKept();
    return Word.run(async ctx => {
      const target = whole ? ctx.document.body.getRange('Whole') : ctx.document.getSelection();
      target.load('isEmpty');
      await ctx.sync();
      if (target.isEmpty) return { changed: 0, empty: true };
      const paras = target.paragraphs;
      paras.load('items');
      await ctx.sync();
      const ranges = paras.items.map(p => {
        const r = p.getRange('Content').intersectWithOrNullObject(target);
        r.load('text,isNullObject');
        return r;
      });
      await ctx.sync();
      let changed = 0;
      for (const r of ranges) {
        if (r.isNullObject || !CYR.test(r.text)) continue;
        const src = r.text, c = conv(src, user, gs), nr = r.insertText(c.t, 'Replace');
        nr.font.name = FONT;
        if (c.had && kept.length < 2000) { ctx.trackedObjects.add(nr); kept.push({ r: nr, src, out: c.t }); }
        changed++;
      }
      keptKind = 'word';
      await ctx.sync();
      return { changed, guesses: [...gs.values()] };
    });
  }

  // Excel: сонгосон нүднүүдийн кирилл текстийг хөрвүүлнэ (томьёо бүхий нүдэнд хүрэхгүй).
  async function excelConvert() {
    const user = userDict(), gs = new Map();
    await dropKept();
    return Excel.run(async ctx => {
      const rng = ctx.workbook.getSelectedRange();
      rng.load('formulas,rowCount,columnCount,rowIndex,columnIndex');
      rng.worksheet.load('id');
      await ctx.sync();
      if (rng.rowCount * rng.columnCount > 200000) return { changed: 0, tooBig: true };
      const cells = [];
      const out = rng.formulas.map((row, i) => row.map((v, j) => {
        if (typeof v === 'string' && v[0] !== '=' && CYR.test(v)) {
          cells.push([i, j]);
          const c = conv(v, user, gs);
          if (c.had && kept.length < 2000) kept.push({ sheet: rng.worksheet.id, row: rng.rowIndex + i, col: rng.columnIndex + j, src: v, out: c.t });
          return c.t;
        }
        return v;
      }));
      if (!cells.length) return { changed: 0 };
      rng.formulas = out;
      if (cells.length <= 3000) for (const [i, j] of cells) rng.getCell(i, j).format.font.name = FONT;
      else rng.format.font.name = FONT;
      keptKind = 'excel';
      await ctx.sync();
      return { changed: cells.length, guesses: [...gs.values()] };
    });
  }

  // Бэлэн монгол текстийг курсорын байрлалд (Word) эсвэл идэвхтэй нүдэнд (Excel) оруулна.
  async function insertText(t) {
    if (root.Office.context.host === Office.HostType.Word) {
      return Word.run(async ctx => {
        const r = ctx.document.getSelection().insertText(t, 'Replace');
        r.font.name = FONT;
        await ctx.sync();
      });
    }
    return Excel.run(async ctx => {
      const c = ctx.workbook.getActiveCell();
      c.values = [[t]];
      c.format.font.name = FONT;
      await ctx.sync();
    });
  }

  async function convertSelection(whole) {
    const st = await MBLicense.status();
    if (!st.canUse) return { locked: true, status: st };
    return root.Office.context.host === Office.HostType.Excel ? excelConvert() : wordConvert(whole);
  }

  root.MBApp = { convertSelection, refix, insertText, toMongol, userDict, K_DICT, FONT };
})(window);
