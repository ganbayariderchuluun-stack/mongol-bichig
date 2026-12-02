// Word / Excel дээр хөрвүүлэх логик (taskpane.js, commands.js хоёулаа ашиглана).
// conv.js (convert) болон license.js (MBLicense) өмнө нь ачаалагдсан байх ёстой.
(function (root) {
  const CYR = /[А-Яа-яЁёӨөҮү]/;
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

  // Word: сонголт (эсвэл whole=true үед бүх баримт) доторх догол мөр бүрийг хөрвүүлнэ.
  async function wordConvert(whole) {
    const user = userDict();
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
        const nr = r.insertText(toMongol(r.text, user), 'Replace');
        nr.font.name = FONT;
        changed++;
      }
      await ctx.sync();
      return { changed };
    });
  }

  // Excel: сонгосон нүднүүдийн кирилл текстийг хөрвүүлнэ (томьёо бүхий нүдэнд хүрэхгүй).
  async function excelConvert() {
    const user = userDict();
    return Excel.run(async ctx => {
      const rng = ctx.workbook.getSelectedRange();
      rng.load('formulas,rowCount,columnCount');
      await ctx.sync();
      if (rng.rowCount * rng.columnCount > 200000) return { changed: 0, tooBig: true };
      const cells = [];
      const out = rng.formulas.map((row, i) => row.map((v, j) => {
        if (typeof v === 'string' && v[0] !== '=' && CYR.test(v)) { cells.push([i, j]); return toMongol(v, user); }
        return v;
      }));
      if (!cells.length) return { changed: 0 };
      rng.formulas = out;
      if (cells.length <= 3000) for (const [i, j] of cells) rng.getCell(i, j).format.font.name = FONT;
      else rng.format.font.name = FONT;
      await ctx.sync();
      return { changed: cells.length };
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

  root.MBApp = { convertSelection, insertText, toMongol, userDict, K_DICT, FONT };
})(window);
