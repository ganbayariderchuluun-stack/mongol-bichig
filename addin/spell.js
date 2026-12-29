// «Зөв бичиг» таб: Word/Excel-ийн текстийг шалгаж, сонгосон засварыг бүтэн үгээр солино.
// hunspell.js (MBSpeller.tokenize) өмнө нь ачаалагдсан байх ёстой; толь spell-worker.js-д.
(function (root) {
  const K_USER = 'mb.spellUser';
  const WCH = /[Ѐ-ӿ0-9A-Za-z]/;
  let worker = null, seq = 0;
  const waiting = new Map();

  function call(op, words) {
    if (!worker) {
      worker = new Worker(root.MB_SPELL_WORKER || 'spell-worker.js');
      worker.onmessage = e => { const w = waiting.get(e.data.id); if (w) { waiting.delete(e.data.id); e.data.error ? w[1](new Error(e.data.error)) : w[0](e.data); } };
      const user = userWords();
      if (user.length) call('add', user);
    }
    return new Promise((res, rej) => { const id = ++seq; waiting.set(id, [res, rej]); worker.postMessage({ id, op, words }); });
  }

  function userWords() { return (root.localStorage.getItem(K_USER) || '').split('\n').map(s => s.trim()).filter(Boolean); }
  async function addUserWord(w) {
    const list = userWords();
    if (!list.includes(w)) { list.push(w); root.localStorage.setItem(K_USER, list.join('\n')); }
    await call('add', [w]);
  }

  // Бүтэн үгээр солих (VBA-ийн ReplaceWord-тэй ижил дүрэм): үсэг/тоо, «үг-үг» залгаасанд хүрэхгүй
  function replaceWord(s, a, b) {
    let o = '', st = 0, p = s.indexOf(a);
    while (p >= 0) {
      const e = p + a.length;
      let ok = !WCH.test(s[p - 1] || '') && !WCH.test(s[e] || '');
      if (ok && s[p - 1] === '-' && WCH.test(s[p - 2] || '')) ok = false;
      if (ok && s[e] === '-' && WCH.test(s[e + 1] || '')) ok = false;
      if (ok) { o += s.slice(st, p) + b; st = e; p = s.indexOf(a, st); } else p = s.indexOf(a, p + 1);
    }
    return o + s.slice(st);
  }

  // Текстээс алдаатай үгс: [{word, count, ctx}] (ctx = үгийн орчим)
  async function findErrors(texts) {
    const seen = new Map();
    for (const t of texts) for (const tok of MBSpeller.tokenize(t)) {
      const it = seen.get(tok.word);
      if (it) { it.count++; continue; }
      const a = Math.max(0, tok.start - 40), b = Math.min(t.length, tok.end + 40);
      seen.set(tok.word, { word: tok.word, count: 1, ctx: [(a > 0 ? '…' : '') + t.slice(a, tok.start).replace(/^\S*\s/, a > 0 ? '' : '$&'), tok.word, t.slice(tok.end, b) + (b < t.length ? '…' : '')] });
    }
    const words = [...seen.keys()];
    const { bad } = await call('check', words);
    const list = bad.slice(0, 300).map(w => seen.get(w));
    if (list.length) {
      const { sugg } = await call('suggest', list.map(x => x.word));
      for (const x of list) x.sugg = sugg[x.word] || [];
    }
    return { list, total: bad.length };
  }

  const isExcel = () => root.Office.context.host === Office.HostType.Excel;

  // Шалгах хүрээ: Word — сонголт (хоосон бол бүх баримт); Excel — сонгосон нүд (нэг нүд бол хуудасны ашигласан хүрээ)
  async function readTarget() {
    if (!isExcel()) {
      return Word.run(async ctx => {
        const sel = ctx.document.getSelection();
        sel.load('isEmpty');
        await ctx.sync();
        const whole = sel.isEmpty;
        const r = whole ? ctx.document.body.getRange('Whole') : sel;
        r.load('text');
        await ctx.sync();
        return { whole, texts: [r.text] };
      });
    }
    return Excel.run(async ctx => {
      let rng = ctx.workbook.getSelectedRange();
      rng.load('cellCount');
      await ctx.sync();
      if (rng.cellCount === 1) rng = ctx.workbook.worksheets.getActiveWorksheet().getUsedRange(true);
      rng.load('formulas,address,cellCount');
      await ctx.sync();
      if (rng.cellCount > 200000) return { tooBig: true, texts: [] };
      const texts = [];
      for (const row of rng.formulas) for (const v of row) if (typeof v === 'string' && v[0] !== '=' && /[А-Яа-яЁёӨөҮү]/.test(v)) texts.push(v);
      return { address: rng.address, texts };
    });
  }

  // pairs: [[буруу, зөв], ...]
  async function apply(target, pairs) {
    if (!pairs.length) return 0;
    if (!isExcel()) {
      return Word.run(async ctx => {
        const scope = target.whole ? ctx.document.body.getRange('Whole') : ctx.document.getSelection();
        const found = pairs.map(([a, b]) => { const r = scope.search(a, { matchCase: true, matchWholeWord: true }); r.load('items'); return [r, b]; });
        await ctx.sync();
        let n = 0;
        for (const [r, b] of found) for (const it of r.items) { it.insertText(b, 'Replace'); n++; }
        await ctx.sync();
        return n;
      });
    }
    return Excel.run(async ctx => {
      const [sheet, addr] = target.address.includes('!') ? target.address.split('!') : [null, target.address];
      const ws = sheet ? ctx.workbook.worksheets.getItem(sheet.replace(/^'|'$/g, '').replace(/''/g, "'")) : ctx.workbook.worksheets.getActiveWorksheet();
      const rng = ws.getRange(addr);
      rng.load('formulas');
      await ctx.sync();
      let n = 0;
      rng.formulas.forEach((row, i) => row.forEach((v, j) => {
        if (typeof v !== 'string' || v[0] === '=') return;
        let nv = v;
        for (const [a, b] of pairs) if (nv.includes(a)) nv = replaceWord(nv, a, b);
        if (nv !== v) { rng.getCell(i, j).formulas = [[nv]]; n++; }
      }));
      await ctx.sync();
      return n;
    });
  }

  root.MBSpell = { findErrors, readTarget, apply, addUserWord, replaceWord, warm: () => call('noop', []) };
})(window);
