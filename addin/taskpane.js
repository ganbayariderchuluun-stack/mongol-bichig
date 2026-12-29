const $ = id => document.getElementById(id);
const P = window.MB_PRODUCT || {};
const esc = s => s.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function say(text, kind) {
  const m = $('msg');
  m.textContent = text;
  m.className = kind || '';
}

async function refreshLicense() {
  const st = await MBLicense.status();
  const badge = $('badge'), lt = $('licText'), buy = $('buy');
  const online = !!MBLicense.server(), mb2 = st.kind === 'MB2';
  document.body.classList.toggle('locked', !st.canUse);
  // MB1 (офлайн түлхүүр): «устгах»; MB2 (Gmail): «Шинэчлэх» / «Энэ төхөөрөмжөөс хасах»
  $('licActions').hidden = !(!mb2 && (st.state === 'licensed' || st.state === 'expired'));
  $('onlineActions').hidden = !mb2;
  $('onlineForm').hidden = !online || st.state === 'licensed' || mb2;
  $('keyDet').hidden = st.state === 'licensed' || st.state === 'stale';
  if (!online) $('keyDet').open = true;   // сервергүй үед офлайн түлхүүр л байна
  buy.textContent = [P.priceYear && 'Жилийн лиценз: ' + P.priceYear, P.contactPhone && 'Утас: ' + P.contactPhone, P.contactEmail && 'Имэйл: ' + P.contactEmail].filter(Boolean).join(' · ');
  buy.hidden = st.state === 'licensed' || !buy.textContent;
  if (st.state === 'licensed') {
    badge.textContent = 'Лицензтэй';
    badge.className = 'badge ok';
    lt.innerHTML = '<b>' + esc(st.name) + '</b><br>' + esc(st.expires) + ' хүртэл хүчинтэй (' + st.daysLeft + ' хоног үлдсэн).';
  } else if (st.state === 'stale') {
    badge.textContent = 'Лицензээ шалгана уу';
    badge.className = 'badge bad';
    lt.innerHTML = '<b>' + esc(st.name) + '</b>: 30 хоногоос дээш интернэтгүй байсан тул лицензээ шалгах шаардлагатай. Интернэтэд холбогдоод «Шинэчлэх» дарна уу.';
  } else if (st.state === 'trial') {
    badge.textContent = 'Туршилт: ' + st.daysLeft + ' хоног үлдсэн';
    badge.className = 'badge';
    lt.textContent = 'Та ' + MBLicense.TRIAL_DAYS + ' хоногийн үнэгүй туршилтыг ашиглаж байна. Үргэлжлүүлэн ашиглахын тулд жилийн лиценз авна уу.';
  } else if (st.state === 'expired') {
    badge.textContent = 'Лицензийн хугацаа дууссан';
    badge.className = 'badge bad';
    lt.innerHTML = '<b>' + esc(st.name) + '</b>-ийн лиценз ' + esc(st.expires) + '-нд дууссан. ' +
      (mb2 ? 'Сунгасны дараа «Шинэчлэх» дарна уу.' : 'Сунгасан шинэ түлхүүрээ доор оруулна уу.');
    if (!mb2) $('keyDet').open = true;
  } else {
    badge.textContent = 'Туршилт дууссан';
    badge.className = 'badge bad';
    lt.textContent = 'Үнэгүй туршилтын хугацаа дууслаа. ' + (online ? 'Gmail хаягаараа идэвхжүүлнэ үү.' : 'Лицензийн түлхүүрээ доор оруулна уу.');
  }
  return st;
}

// convert()-ийн хэсгүүд нь энэ regex-ийн тэмдэгтүүдтэй нэг нэгээр тохирно — үг бүрийн кирилл эхийг хадгална
let outSrc = [], srcG = new Map(), docG = [], revKey = '';
function preview() {
  const src = $('src').value, parts = convert(src, MBApp.userDict());
  outSrc = src.match(/[А-Яа-яЁёӨөҮү]+|[0-9]|[\s\S]/g) || [];
  $('out').innerHTML = parts.map((x, i) => x.k === 'p' ? esc(x.t)
    : '<span data-i="' + i + '"' + (x.k === 'guess' ? ' class="guess"' : '') + '>' + esc(x.t) + '</span>').join('');
  srcG = MBReview.guesses(parts);
  renderReview();
  return parts.map(x => x.t).join('');
}

// ---------------------------------------------------------------- Шалгах үгс: сүүлд хөрвүүлсэн баримт + «Бичиж хөрвүүлэх» талбарын таамгууд
function renderReview() {
  const user = MBApp.userDict(), m = new Map();
  docG = docG.filter(x => !user[x.cyr]);
  for (const x of [...docG, ...srcG.values()]) { const o = m.get(x.cyr); if (o) o.count += x.count; else m.set(x.cyr, { ...x }); }
  const items = [...m.values()], key = items.map(x => x.cyr + x.count).join('|');
  $('revBox').hidden = !items.length;
  if (key === revKey) return;   // засаж буй мөрийг дахин зурж хаахгүй
  revKey = key;
  $('revN').textContent = items.length;
  MBReview.render($('revList'), items, { save: saveReview });
}
async function saveReview(it, mn) {
  $('dict').value = MBReview.upsert($('dict').value, it.cyr, mn);
  localStorage.setItem(MBApp.K_DICT, $('dict').value);
  const inDoc = docG.some(x => x.cyr === it.cyr);
  preview();
  let n = 0;
  if (inDoc && mn !== it.mn) try { n = await MBApp.refix(); } catch (e) { return say('Үгийн санд хадгаллаа, харин баримтад засаж чадсангүй: ' + (e.message || e), 'bad'); }
  say('«' + it.cyr + '» үгийн санд хадгалагдлаа.' + (n ? ' Баримтад ' + n + (Office.context.host === Office.HostType.Excel ? ' нүд' : ' хэсэг') + ' засагдлаа.' : ''), 'ok');
}

// ---------------------------------------------------------------- Үг санал болгох
// Оруулах талбарт монгол бичиг хэвтээ (эргэсэн) харагддаг тул доор нь босоогоор харуулна; _ = U+202F, ~ = U+180E
function sugView() { $('sugMnView').textContent = $('sugMn').value.replace(/_/g, ' ').replace(/~/g, '᠎'); }
function convWord(cyr) { return convert(cyr, MBApp.userDict()).map(x => x.t).join(''); }
function openSuggest(kind, cyr, mn) {
  $('sugDet').open = true;
  $('sugKind').value = kind;
  $('sugCyr').value = cyr || '';
  $('sugMn').value = kind === 'conv' ? (mn !== undefined ? mn : cyr ? convWord(cyr) : '') : '';
  $('sugMnL').hidden = kind !== 'conv';
  sugView();
  $('sugBox').scrollIntoView({ behavior: 'smooth', block: 'start' });
  (cyr ? $('sugMn') : $('sugCyr')).focus();
}
async function sendSuggest() {
  const kind = $('sugKind').value, cyr = $('sugCyr').value.trim().toLowerCase();
  if (!/^[а-яёөү]+(-[а-яёөү]+)*$/.test(cyr)) { $('sugCyr').focus(); return say('Кирилл үгээ нэг үгээр бичнэ үү.', 'bad'); }
  $('sugSend').disabled = true; say('Илгээж байна…');
  const r = await MBLicense.suggest({ kind, cyr, mn: kind === 'conv' ? $('sugMn').value.trim() : '', note: $('sugNote').value.trim() });
  $('sugSend').disabled = false;
  if (r.status !== 200) return say(r.error, 'bad');
  say(r.state === 'approved' ? '«' + cyr + '» аль хэдийн батлагдсан байна — дараагийн шинэчлэлээр орно.' : '«' + cyr + '»-г илгээлээ. Баярлалаа!', 'ok');
  $('sugCyr').value = ''; $('sugMn').value = ''; $('sugNote').value = ''; sugView();
}

async function run(whole) {
  say('Хөрвүүлж байна…');
  try {
    const r = await MBApp.convertSelection(whole);
    if (r.locked) { await refreshLicense(); say('Лиценз шаардлагатай.', 'bad'); }
    else if (r.empty) say('Текст сонгоогүй байна. Текстээ сонгох эсвэл «Бүх баримтыг» дарна уу.', 'bad');
    else if (r.tooBig) say('Сонголт хэтэрхий том (200 000 нүднээс их).', 'bad');
    else if (!r.changed) say('Сонгосон хэсэгт кирилл текст олдсонгүй.');
    else {
      docG = r.guesses || [];
      renderReview();
      say(r.changed + (Office.context.host === Office.HostType.Excel ? ' нүд' : ' хэсэг') + ' хөрвүүллээ. Буцаах бол Ctrl+Z.' + (docG.length ? ' Доорх ' + docG.length + ' үгийг шалгана уу.' : ''), 'ok');
    }
  } catch (e) {
    say('Алдаа: ' + (e.message || e), 'bad');
  }
}

// ---------------------------------------------------------------- Табууд
function showTab(spell) {
  $('tabConv').setAttribute('aria-selected', String(!spell));
  $('tabSpell').setAttribute('aria-selected', String(spell));
  $('paneConv').hidden = spell;
  $('paneSpell').hidden = !spell;
  document.body.classList.toggle('spell-on', spell);
  say('');
  if (spell) MBSpell.warm().catch(() => {}); // толийг урьдчилан ачаална
}

// ---------------------------------------------------------------- Зөв бичиг
let spTarget = null, spItems = [];
// Word/Excel-ээс гадуур (зүгээр хөтчид) нээсэн бол «Бичиж хөрвүүлэх» талбарын текстийг шалгана
const noHost = () => !(Office.context && Office.context.host);

function renderSpell() {
  const ul = $('spList');
  ul.innerHTML = '';
  spItems.forEach(it => {
    const li = document.createElement('li');
    li.className = 'sp' + (it.fix ? ' done' : '') + (it.skip ? ' skip' : '');
    li.innerHTML =
      '<div class="sp-head"><span class="sp-word">' + esc(it.word) + '</span>' +
      (it.count > 1 ? '<span class="sp-cnt">×' + it.count + '</span>' : '') +
      (it.fix ? '<span class="sp-fix">→ ' + esc(it.fix) + '</span>' : '') + '</div>' +
      '<div class="sp-ctx">' + esc(it.ctx[0]) + '<mark>' + esc(it.ctx[1]) + '</mark>' + esc(it.ctx[2]) + '</div>' +
      '<div class="sp-sugg">' + (it.sugg.length ? it.sugg.map(s => '<button data-s="' + esc(s) + '"' + (it.fix === s ? ' class="on"' : '') + '>' + esc(s) + '</button>').join('') : '<span class="note">Санал олдсонгүй — доор зөвийг нь бичнэ үү.</span>') + '</div>' +
      '<div class="sp-act"><input type="text" placeholder="Өөр үг…" value="' + esc(it.custom || '') + '"><button data-a="ok">Солих</button><button data-a="skip">' + (it.skip ? 'Буцаах' : 'Алгасах') + '</button><button data-a="add" title="Энэ үгийг зөв гэж тэмдэглэж, дахин алдаа гэж харуулахгүй">Толинд нэмэх</button>' +
      (MBLicense.server() ? '<button data-a="sug" title="Энэ үг зөв бол үндсэн толинд нэмэхийг санал болгоно">Санал болгох</button>' : '') + '</div>';
    li.querySelector('.sp-sugg').onclick = e => {
      const s = e.target.dataset && e.target.dataset.s;
      if (s === undefined) return;
      it.fix = it.fix === s ? null : s; it.skip = false;
      renderSpell();
    };
    const inp = li.querySelector('input');
    const custom = () => { const v = inp.value.trim(); if (v && v !== it.word) { it.fix = v; it.custom = v; it.skip = false; renderSpell(); } };
    inp.onkeydown = e => { if (e.key === 'Enter') custom(); };
    li.querySelector('[data-a=ok]').onclick = custom;
    li.querySelector('[data-a=skip]').onclick = () => { it.skip = !it.skip; it.fix = null; renderSpell(); };
    li.querySelector('[data-a=add]').onclick = async () => {
      try { await MBSpell.addUserWord(it.word); } catch (e) { return say('Алдаа: ' + (e.message || e), 'bad'); }
      spItems = spItems.filter(x => x !== it);
      renderSpell();
      say('«' + it.word + '» толинд нэмэгдлээ.', 'ok');
    };
    const sug = li.querySelector('[data-a=sug]');
    if (sug) sug.onclick = () => openSuggest('spell', it.word.toLowerCase());
    ul.appendChild(li);
  });
  const n = spItems.filter(x => x.fix).length;
  $('spApply').hidden = !spItems.length;
  $('spApply').disabled = !n;
  $('spApply').textContent = n ? 'Засварыг хэрэглэх (' + n + ')' : 'Засварыг хэрэглэх';
}

async function spellCheck() {
  const st = await MBLicense.status();
  if (!st.canUse) { await refreshLicense(); return say('Лиценз шаардлагатай.', 'bad'); }
  say('');
  $('spCheck').disabled = true;
  $('spStatus').textContent = 'Шалгаж байна… (анх удаа толь ачаалахад хэдэн секунд болно)';
  try {
    const t = noHost() ? { src: true, texts: [$('src').value] } : await MBSpell.readTarget();
    if (t.tooBig) { $('spStatus').textContent = 'Сонголт хэтэрхий том (200 000 нүднээс их).'; return; }
    if (!t.texts.some(x => /[А-Яа-яЁёӨөҮү]/.test(x))) { spItems = []; renderSpell(); $('spStatus').textContent = 'Шалгах кирилл текст олдсонгүй.'; return; }
    const { list, total } = await MBSpell.findErrors(t.texts);
    spTarget = t; spItems = list;
    renderSpell();
    $('spStatus').textContent = total
      ? 'Алдаатай байж болох ' + total + ' үг' + (total > list.length ? ' (эхний ' + list.length + '-г харууллаа)' : '') + '. Зөв хувилбарыг сонгоод «Засварыг хэрэглэх» дарна уу.'
      : 'Зөв бичгийн алдаа олдсонгүй.';
  } catch (e) {
    $('spStatus').textContent = 'Алдаа: ' + (e.message || e);
  } finally {
    $('spCheck').disabled = false;
  }
}

async function spellApply() {
  const pairs = spItems.filter(x => x.fix).map(x => [x.word, x.fix]);
  if (!pairs.length || !spTarget) return;
  $('spApply').disabled = true;
  try {
    if (spTarget.src) {
      for (const [a, b] of pairs) $('src').value = MBSpell.replaceWord($('src').value, a, b);
      $('src').dispatchEvent(new Event('input'));
      spItems = spItems.filter(x => !x.fix);
      renderSpell();
      return say(pairs.length + ' үг засагдлаа — «Хөрвүүлэх» табын текстэд орсон.', 'ok');
    }
    const n = await MBSpell.apply(spTarget, pairs);
    spItems = spItems.filter(x => !x.fix);
    renderSpell();
    const xl = Office.context.host === Office.HostType.Excel;
    say(n + (xl ? ' нүдэнд' : ' газар') + ' засварлалаа.' + (xl ? '' : ' Буцаах бол Ctrl+Z.'), 'ok');
  } catch (e) {
    say('Алдаа: ' + (e.message || e), 'bad');
    renderSpell();
  }
}

Office.onReady(async info => {
  const isWord = info.host === Office.HostType.Word;
  $('tabConv').onclick = () => showTab(false);
  $('tabSpell').onclick = () => showTab(true);
  $('spCheck').onclick = spellCheck;
  $('spApply').onclick = spellApply;
  if (noHost()) $('spNote').textContent = '«Хөрвүүлэх» табын «Бичиж хөрвүүлэх» талбарт бичсэн текстийг шалгана.';
  else if (!isWord) $('spNote').textContent = 'Шалгах нүднүүдээ сонгоно уу. Нэг нүд сонгосон бол бүх хуудсыг шалгана.';
  $('convAll').hidden = !isWord;
  if (!isWord) $('hostNote').textContent = 'Кирилл текст бүхий нүднүүдээ сонгоод доорх товчийг дарна уу. Томьёотой нүдэнд хүрэхгүй.';
  if (!isWord) $('ins').textContent = 'Идэвхтэй нүдэнд оруулах';

  $('dict').value = localStorage.getItem(MBApp.K_DICT) || '';
  $('dict').addEventListener('input', () => { localStorage.setItem(MBApp.K_DICT, $('dict').value); preview(); });
  $('src').value = localStorage.getItem('mb.src') || '';
  $('src').addEventListener('input', () => { localStorage.setItem('mb.src', $('src').value); preview(); });
  preview();

  $('conv').onclick = () => run(false);
  $('convAll').onclick = () => run(true);
  $('ins').onclick = async () => {
    const st = await MBLicense.status();
    if (!st.canUse) { await refreshLicense(); return say('Лиценз шаардлагатай.', 'bad'); }
    const t = preview();
    if (!t.trim()) return say('Эхлээд текстээ бичнэ үү.', 'bad');
    try { await MBApp.insertText(t); say('Орууллаа.', 'ok'); } catch (e) { say('Алдаа: ' + (e.message || e), 'bad'); }
  };
  $('copy').onclick = async () => {
    try { await navigator.clipboard.writeText(preview()); say('Хуулагдлаа.', 'ok'); }
    catch (e) { say('Хуулж чадсангүй — «Баримтад оруулах»-ыг ашиглана уу.', 'bad'); }
  };
  $('act').onclick = async () => {
    const r = await MBLicense.activate($('key').value);
    if (!r.ok) return say(r.reason, 'bad');
    $('key').value = '';
    await refreshLicense();
    say('Лиценз идэвхжлээ. Баярлалаа!', 'ok');
  };
  $('deact').onclick = async () => {
    MBLicense.deactivate();
    await refreshLicense();
    say('Лицензийг энэ компьютерээс устгалаа.');
  };

  // Онлайн (Gmail) лиценз
  const busy = (on, ...ids) => ids.forEach(i => { $(i).disabled = on; });
  $('sendCode').onclick = async () => {
    const em = $('email').value.trim();
    if (em.indexOf('@') < 1) { $('email').focus(); return say('Gmail хаягаа бичнэ үү.', 'bad'); }
    busy(true, 'sendCode'); say('Түр хүлээнэ үү…');
    const r = await MBLicense.sendCode(em);
    busy(false, 'sendCode');
    if (r.status !== 200) return say(r.error, 'bad');
    localStorage.setItem('mb.email', em);
    $('codeRow').hidden = false; $('code').value = ''; $('code').focus();
    say(em + ' хаяг руу код илгээлээ. Имэйлээ (Spam хавтсыг ч) шалгана уу.', 'ok');
  };
  $('email').onkeydown = e => { if (e.key === 'Enter') $('sendCode').click(); };
  $('actOnline').onclick = async () => {
    busy(true, 'actOnline'); say('Түр хүлээнэ үү…');
    try {
      const r = await MBLicense.activateOnline($('email').value, $('code').value);
      if (r.status !== 200) return say(r.error, 'bad');
      $('codeRow').hidden = true;
      await refreshLicense();
      say('Идэвхжлээ. Баярлалаа!', 'ok');
    } catch (e) { say(e.message || String(e), 'bad'); }
    finally { busy(false, 'actOnline'); }
  };
  $('code').onkeydown = e => { if (e.key === 'Enter') $('actOnline').click(); };
  $('refresh').onclick = async () => {
    busy(true, 'refresh', 'release'); say('Түр хүлээнэ үү…');
    const r = await MBLicense.refresh().catch(e => ({ code: 2, error: e.message }));
    busy(false, 'refresh', 'release');
    await refreshLicense();
    if (r.code === 0) say('Лиценз шинэчлэгдлээ.', 'ok');
    else if (r.code === 3) say(r.error || 'Энэ төхөөрөмжийн лиценз цуцлагдсан байна.', 'bad');
    else say(r.error || 'Шинэчилж чадсангүй.', 'bad');
  };
  // Office Add-in-д confirm() ажилладаггүй — хоёр дахь даралтаар баталгаажуулна
  let relArmed = 0;
  $('release').onclick = async () => {
    if (Date.now() - relArmed > 8000) {
      relArmed = Date.now();
      $('release').textContent = 'Тийм, хасах';
      setTimeout(() => { if (Date.now() - relArmed >= 8000) $('release').textContent = 'Энэ төхөөрөмжөөс хасах'; }, 8100);
      return say('Энэ төхөөрөмжөөс лицензийг хасах бол дахин дарна уу. Дараа нь өөр компьютер дээр идэвхжүүлж болно.');
    }
    relArmed = 0; $('release').textContent = 'Энэ төхөөрөмжөөс хасах';
    busy(true, 'refresh', 'release'); say('Түр хүлээнэ үү…');
    const r = await MBLicense.release();
    busy(false, 'refresh', 'release');
    await refreshLicense();
    say(r.status === 200 ? 'Энэ төхөөрөмжөөс хаслаа.' : r.error, r.status === 200 ? 'ok' : 'bad');
  };
  $('email').value = localStorage.getItem('mb.email') || '';

  // Үгийн санд санал болгох (лицензийн сервер тохируулсан үед л)
  if (MBLicense.server()) {
    $('sugBox').hidden = false;
    document.body.classList.add('can-sug');
    document.querySelector('.sug-link').hidden = false;
    $('sugOpen').onclick = e => { e.preventDefault(); openSuggest('conv', ''); };
    $('out').onclick = e => {
      const s = e.target.closest('[data-i]');
      if (s && /[А-Яа-яЁёӨөҮү]/.test(outSrc[+s.dataset.i] || '')) openSuggest('conv', outSrc[+s.dataset.i].toLowerCase(), s.textContent);
    };
    $('sugKind').onchange = () => { $('sugMnL').hidden = $('sugKind').value !== 'conv'; if ($('sugKind').value === 'conv' && !$('sugMn').value && $('sugCyr').value.trim()) $('sugMn').value = convWord($('sugCyr').value.trim().toLowerCase()); sugView(); };
    $('sugCyr').onchange = () => { if ($('sugKind').value === 'conv') { $('sugMn').value = convWord($('sugCyr').value.trim().toLowerCase()); sugView(); } };
    $('sugMn').oninput = sugView;
    $('sugSend').onclick = sendSuggest;
  }

  await refreshLicense();
  // Онлайн лицензийг өдөрт нэг удаа чимээгүй шинэчилнэ (админ сунгасан хугацааг татна)
  MBLicense.dailyRefresh().then(r => { if (r.code === 0 || r.code === 3) refreshLicense(); }).catch(() => {});
});
