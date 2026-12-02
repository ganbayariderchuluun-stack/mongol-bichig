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
  document.body.classList.toggle('locked', !st.canUse);
  $('licActions').hidden = !(st.state === 'licensed' || st.state === 'expired');
  $('keyForm').hidden = st.state === 'licensed';
  buy.hidden = st.state === 'licensed';
  buy.textContent = [P.priceYear && 'Жилийн лиценз: ' + P.priceYear, P.contactPhone && 'Утас: ' + P.contactPhone, P.contactEmail && 'Имэйл: ' + P.contactEmail].filter(Boolean).join(' · ');
  if (st.state === 'licensed') {
    badge.textContent = 'Лицензтэй';
    badge.className = 'badge ok';
    lt.innerHTML = '<b>' + esc(st.name) + '</b><br>' + esc(st.expires) + ' хүртэл хүчинтэй (' + st.daysLeft + ' хоног үлдсэн).';
  } else if (st.state === 'trial') {
    badge.textContent = 'Туршилт: ' + st.daysLeft + ' хоног үлдсэн';
    badge.className = 'badge';
    lt.textContent = 'Та ' + MBLicense.TRIAL_DAYS + ' хоногийн үнэгүй туршилтыг ашиглаж байна. Үргэлжлүүлэн ашиглахын тулд жилийн лиценз авна уу.';
  } else if (st.state === 'expired') {
    badge.textContent = 'Лицензийн хугацаа дууссан';
    badge.className = 'badge bad';
    lt.innerHTML = '<b>' + esc(st.name) + '</b>-ийн лиценз ' + esc(st.expires) + '-нд дууссан. Сунгасан шинэ түлхүүрээ доор оруулна уу.';
    $('keyForm').hidden = false;
  } else {
    badge.textContent = 'Туршилт дууссан';
    badge.className = 'badge bad';
    lt.textContent = 'Үнэгүй туршилтын хугацаа дууслаа. Лицензийн түлхүүрээ доор оруулна уу.';
  }
  return st;
}

function preview() {
  const parts = convert($('src').value, MBApp.userDict());
  $('out').innerHTML = parts.map(x => x.k === 'guess' ? '<span class="guess">' + esc(x.t) + '</span>' : esc(x.t)).join('');
  return parts.map(x => x.t).join('');
}

async function run(whole) {
  say('Хөрвүүлж байна…');
  try {
    const r = await MBApp.convertSelection(whole);
    if (r.locked) { await refreshLicense(); say('Лиценз шаардлагатай.', 'bad'); }
    else if (r.empty) say('Текст сонгоогүй байна. Текстээ сонгох эсвэл «Бүх баримтыг» дарна уу.', 'bad');
    else if (r.tooBig) say('Сонголт хэтэрхий том (200 000 нүднээс их).', 'bad');
    else if (!r.changed) say('Сонгосон хэсэгт кирилл текст олдсонгүй.');
    else say(r.changed + (Office.context.host === Office.HostType.Excel ? ' нүд' : ' хэсэг') + ' хөрвүүллээ. Буцаах бол Ctrl+Z.', 'ok');
  } catch (e) {
    say('Алдаа: ' + (e.message || e), 'bad');
  }
}

Office.onReady(async info => {
  const isWord = info.host === Office.HostType.Word;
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
  await refreshLicense();
});
