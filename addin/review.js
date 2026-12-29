// «Шалгах үгс» — дүрмээр таамагласан үгсийн жагсаалт: «Зөв» эсвэл «Засах» дарж өөрийн үгийн санд хадгална.
// taskpane.html, index.html, tools/review.html ашиглана (review.css-тэй хамт). conv.js-ээс хамаарахгүй.
(function (root) {
  const MVS = '\u180E', NB = '\u202F';
  // [оруулах тэмдэгт, товчны бичиг, кирилл тайлбар]
  const KEYS = [['ᠠ', 'а'], ['ᠡ', 'э'], ['ᠢ', 'и'], ['ᠣ', 'о'], ['ᠤ', 'у'], ['ᠥ', 'ө'], ['ᠦ', 'ү'], ['ᠨ', 'н'], ['ᠩ', 'нг'], ['ᠪ', 'б'], ['ᠫ', 'п'],
    ['ᠬ', 'х'], ['ᠭ', 'г'], ['ᠮ', 'м'], ['ᠯ', 'л'], ['ᠰ', 'с'], ['ᠱ', 'ш'], ['ᠲ', 'т'], ['ᠳ', 'д'], ['ᠴ', 'ч'], ['ᠵ', 'ж'], ['ᠶ', 'й/я'], ['ᠷ', 'р'], ['ᠸ', 'в'], ['ᠹ', 'ф'], ['ᠺ', 'к']];
  const MONG = /^[\u1800-\u18AF\u202F ]+$/;

  // Монгол гар байхгүй хүнд: үсэг дарж оруулна
  function keypad(input) {
    const d = document.createElement('div');
    d.className = 'rv-keys';
    const put = s => {
      const a = input.selectionStart, b = input.selectionEnd;
      input.setRangeText(s, a, b, 'end');
      input.focus(); input.dispatchEvent(new Event('input'));
    };
    const key = (html, title, fn) => {
      const b = document.createElement('button');
      b.type = 'button'; b.innerHTML = html; b.title = title; b.onclick = fn;
      d.appendChild(b);
    };
    for (const [m, c] of KEYS) key('<i>' + m + '</i><small>' + c + '</small>', c, () => put(m));
    key('<i>ᠠ</i><small>сул а</small>', 'Салангид төгсгөлийн а (цацлага)', () => put(MVS + 'ᠠ'));
    key('<i>ᠡ</i><small>сул э</small>', 'Салангид төгсгөлийн э (цацлага)', () => put(MVS + 'ᠡ'));
    key('<b>␣</b><small>зай</small>', 'Нөхцлийн өмнөх нарийн зай', () => put(NB));
    key('<b>⌫</b>', 'Нэг үсэг арилгах', () => {
      const a = input.selectionStart, b = input.selectionEnd;
      if (a !== b) return put('');
      if (a > 0) { input.setSelectionRange(a - 1, a); put(''); }
    });
    return d;
  }

  // convert()-ийн хэсгүүдээс таамагласан үгс: [{cyr, mn, count}], гарсан дарааллаар
  function guesses(parts, into) {
    const m = into || new Map();
    for (const p of parts) {
      if (p.k !== 'guess') continue;
      const c = p.w.toLowerCase(), it = m.get(c);
      if (it) it.count++; else m.set(c, { cyr: c, mn: p.t, count: 1 });
    }
    return m;
  }

  // «кирилл = монгол» мөртэй үгийн санд үг нэмэх / солих
  function upsert(text, cyr, mn) {
    const line = cyr + ' = ' + mn;
    let done = false;
    const out = text.split('\n').filter(l => l.trim()).map(l => {
      if (l.split('=')[0].trim().toLowerCase() !== cyr) return l;
      if (done) return null;
      done = true; return line;
    }).filter(l => l !== null);
    if (!done) out.push(line);
    return out.join('\n');
  }

  // opt: { save(item, mn) , max, actions: [{label, title, run(item)}], ok: 'Зөв' }
  function render(ul, items, opt) {
    const max = opt.max || 100;
    ul.classList.add('rv-list');
    ul.innerHTML = '';
    for (const it of items.slice(0, max)) {
      const li = document.createElement('li');
      li.className = 'rv';
      li.innerHTML = '<span class="rv-mn" lang="mn-Mong"></span><div class="rv-body"><div class="rv-head"><b class="rv-cyr"></b><span class="rv-note"></span></div>'
        + '<div class="rv-act"><button type="button" class="rv-ok"></button><button type="button" class="rv-edit" aria-expanded="false">Засах</button></div><div class="rv-form" hidden></div></div>';
      const q = s => li.querySelector(s), view = q('.rv-mn'), form = q('.rv-form');
      view.textContent = it.mn;
      q('.rv-cyr').textContent = it.cyr;
      q('.rv-note').textContent = (it.count > 1 ? '×' + it.count : '') + (it.note ? ' ' + it.note : '');
      q('.rv-ok').textContent = opt.ok || 'Зөв';
      q('.rv-ok').title = 'Энэ бичлэг зөв — дахин таамаг гэж харуулахгүй';
      q('.rv-ok').onclick = () => opt.save(it, it.mn);
      for (const a of opt.actions || []) {
        const b = document.createElement('button');
        b.type = 'button'; b.textContent = a.label; b.title = a.title || ''; b.onclick = () => a.run(it);
        q('.rv-act').appendChild(b);
      }
      q('.rv-edit').onclick = e => {
        const open = form.hidden;
        form.hidden = !open; e.target.setAttribute('aria-expanded', String(open)); e.target.textContent = open ? 'Болих' : 'Засах';
        if (!open) { view.textContent = it.mn; return; }
        form.innerHTML = '<div class="rv-row"><input type="text" class="rv-in" lang="mn-Mong" spellcheck="false" maxlength="80"><button type="button" class="pri">Хадгалах</button></div><p class="rv-err" role="alert"></p>';
        const inp = form.querySelector('input'), err = form.querySelector('.rv-err');
        inp.setAttribute('aria-label', it.cyr + ' — монгол бичгээр');
        inp.value = it.mn;
        inp.oninput = () => { view.textContent = inp.value; err.textContent = ''; };
        const save = () => {
          const v = inp.value.trim();
          if (!MONG.test(v)) { err.textContent = 'Монгол бичгийн үсгээр бичнэ үү.'; return inp.focus(); }
          opt.save(it, v);
        };
        form.querySelector('.pri').onclick = save;
        inp.onkeydown = ev => { if (ev.key === 'Enter') save(); };
        form.appendChild(keypad(inp));
        inp.focus();
      };
      ul.appendChild(li);
    }
    if (items.length > max) {
      const li = document.createElement('li');
      li.className = 'rv-more'; li.textContent = 'Эхний ' + max + ' үгийг харууллаа, нийт ' + items.length + '.';
      ul.appendChild(li);
    }
  }

  root.MBReview = { render, guesses, upsert, keypad, MONG };
})(window);
