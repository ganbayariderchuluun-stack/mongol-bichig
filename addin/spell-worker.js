// Зөв бичгийн толийг тусдаа thread-д ачаалж шалгана (самбар гацахгүй).
// Мессеж: {id, op:'check', words:[...]} → {id, bad:[...]}; {id, op:'suggest', words} → {id, sugg:{w:[...]}}; {id, op:'add', words}
// ?repo — index.html-ийг repo-оос шууд нээхэд файлууд эх байрлалдаа байна
const REPO = location.search === '?repo';
importScripts(REPO ? '../spell/hunspell.js' : 'hunspell.js');
const DICT = f => !REPO ? 'dict/' + f : f === 'extra-mn.txt' ? '../spell/' + f : '../third_party/mn_MN/' + f;
let sp = null, loading = null;

async function load() {
  const get = f => fetch(DICT(f)).then(r => { if (!r.ok) throw new Error(f + ': ' + r.status); return r.text(); });
  const [aff, dic] = await Promise.all([get('mn_MN.aff'), get('mn_MN.dic')]);
  sp = new MBSpeller(aff, dic);
  // Хэрэглэгчийн саналаар баталсан нэмэлт үгс (spell/extra-mn.txt) — байхгүй бол алгасна
  const extra = await get('extra-mn.txt').catch(() => '');
  for (const l of extra.split(/\r?\n/)) { const w = l.trim(); if (w && w[0] !== '#') sp.addWord(w); }
}

onmessage = async e => {
  const { id, op, words } = e.data;
  try {
    if (!loading) loading = load();
    await loading;
    if (op === 'check') postMessage({ id, bad: words.filter(w => !sp.check(w)) });
    else if (op === 'suggest') { const sugg = {}; for (const w of words) sugg[w] = sp.suggest(w); postMessage({ id, sugg }); }
    else if (op === 'add') { for (const w of words) sp.addWord(w); postMessage({ id }); }
    else postMessage({ id });
  } catch (err) {
    loading = null;
    postMessage({ id, error: String(err && err.message || err) });
  }
};
