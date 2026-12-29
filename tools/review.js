// Үгийн сан хянах хуудас (зөвхөн энэ компьютер дээр, 127.0.0.1): эргэлзээтэй үгсийг жагсааж «Зөв / Засах / Хасах».
//   node tools/review.js   → http://localhost:3720
//   Засах → dict/script-manual.tsv, Хасах → dict/script-toli-skip.txt, Зөв → dict/review-ok.txt (дахин гарахгүй)
//   «Санг шинэчлэх» → tools/dict-build.js. Дараа нь build.ps1 → commit.
'use strict';
const fs = require('fs'), path = require('path'), http = require('http'), { execFile } = require('child_process');
const ROOT = path.join(__dirname, '..'), DICT = path.join(ROOT, 'dict');
const PORT = Number(process.env.PORT) || 3720;
const { cost } = require('./dict-toli.js');
const F = { manual: path.join(DICT, 'script-manual.tsv'), skip: path.join(DICT, 'script-toli-skip.txt'), ok: path.join(DICT, 'review-ok.txt') };
const HEAD = {
  skip: '# toli.query.mn-ээс хассан (буруу) толгой үгс — tools/review.js нэмнэ, dict-build.js алгасна. Мөр бүрт нэг үг.\n',
  ok: '# Хянаж «зөв» гэж тэмдэглэсэн үгс (tools/review.js дахин харуулахгүй). Мөр бүрт: кирилл<TAB>монгол бичиг.\n',
};
const NOTE = '# Хянах хуудсаар (tools/review.js) зассан';
const read = f => fs.existsSync(f) ? fs.readFileSync(f, 'utf8') : '';
const lines = t => t.split(/\r?\n/).filter(l => l && l[0] !== '#');
const enc = s => s.replace(/\u202F/g, '_').replace(/\u180E/g, '~'), dec = s => s.replace(/_/g, '\u202F').replace(/~/g, '\u180E');
const CYR = /^[а-яёөү]+(?:-[а-яёөү]+)*$/, MONG = /^[\u1800-\u18AF\u202F ]+$/;

let C; // conv.js — санг шинэчлэх бүрт дахин ачаална
function load() {
  for (const f of ['conv.js', 'conv-dict.js', 'conv-toli.js']) delete require.cache[path.join(ROOT, f)];
  C = require(path.join(ROOT, 'conv.js'));
}
load();
const common = [...new Set(lines(read(path.join(ROOT, 'spell', 'common-mn.txt'))).join(' ').toLowerCase().split(/\s+/).filter(w => CYR.test(w)))];
const commonSet = new Set(common);

const bare = s => s.replace(/[\u180B-\u180E\u202F ]/g, '');
// Яагаад эргэлзээтэй вэ (хоосон = эргэлзээгүй)
function doubt(k, s) {
  const body = s.replace(/ ᠦᠭᠡᠢ$/, ''), cy = body === s ? k : k.replace(/гүй$/, '');
  if (/[ᠬᠭ][ᠤᠦ]$/.test(bare(body)) && !/х$|г[аэоөуү]?$/.test(cy) && /[аэоөидржлсш]$/.test(cy)) return 'толгой үг дутуу (…х?)';
  if (/[аэоөи]х$/.test(cy) && cy.length > 3 && !/ᠬ[ᠤᠦ]$/.test(bare(body))) return 'үйл үгийн төгсгөл -ᠬᠤ/-ᠬᠦ биш';
  if (/[ᠠᠣᠤ]/.test(body) && /[ᠡᠥ]/.test(body)) return 'эр, эм эгшиг холилдсон';
  if (/ᠡᠸᠢᠭᠢ|[^\u1800-\u18AF\u202F ]/.test(s)) return 'танигдахгүй хэлбэр';
  if (cost(k, s) >= 2 && !/иу|уа/.test(k)) return 'гийгүүлэгч нь кириллтэй таарахгүй';
  for (let n = k.length - 1; n >= 4; n--) {
    const p = k.slice(0, n), b = C.base[p];
    if (!b) continue;
    if (!bare(s).startsWith(bare(b).slice(0, -1))) return 'үндэс нь «' + p + '» ' + b + '-тай зөрүүтэй';
    break;
  }
  return '';
}
// Викитоль ба toli.query.mn-ий бичлэг өөр (дүрс нь ялгаатай) үгс. о/у, ө/ү-ийн код, FVS-ийг тооцохгүй.
const tsv = f => new Map(lines(read(path.join(DICT, f))).map(l => l.split('\t')).filter(a => a[1]));
const look = s => s.replace(/[\u180B-\u180D]/g, '').replace(/([\u1820-\u1827])\u1836\u1822/g, '$1\u1822').replace(/\u1823/g, '\u1824').replace(/\u1825/g, '\u1826');
function conflicts() {
  const t = tsv('script-toli.tsv'), out = [];
  for (const [k, v] of tsv('script-wiktionary.tsv')) if (t.has(k) && C.base[k] === v && look(t.get(k)) !== look(v)) out.push({ cyr: k, mn: v, note: 'тайлбар тольд ' + t.get(k) });
  return out;
}
function state() {
  const ok = new Map(lines(read(F.ok)).map(l => l.split('\t'))), skip = new Set(lines(read(F.skip)).map(l => l.trim()));
  const manual = new Map(lines(read(F.manual)).map(l => l.split('\t')).filter(a => a[1]).map(([k, v]) => [k.trim().toLowerCase(), dec(v.trim())]));
  return { ok, skip, manual };
}
const conv1 = w => { const p = C.convert(w); return { mn: p.map(x => x.t).join(''), guess: p.some(x => x.k === 'guess') }; };
function list(tab, q) {
  const { ok, skip, manual } = state(), done = (k, s) => manual.has(k) || skip.has(k) || ok.get(k) === s;
  if (tab === 'missing') return common.map(w => ({ cyr: w, ...conv1(w) })).filter(x => x.guess && !done(x.cyr, x.mn)).map(x => ({ cyr: x.cyr, mn: x.mn, note: 'санд алга — дүрмээр таамагласан' }));
  if (tab === 'search') {
    q = String(q || '').trim().toLowerCase();
    if (!q) return [];
    const src = k => manual.has(k) ? 'гараар зассан' : k in C.toli ? 'toli.query.mn' : 'үндсэн сан';
    const keys = [...new Set([...manual.keys(), ...Object.keys(C.base), ...Object.keys(C.toli)])].filter(k => k.startsWith(q)).sort((a, b) => a.length - b.length || (a < b ? -1 : 1)).slice(0, 200);
    const out = keys.map(k => ({ cyr: k, mn: manual.get(k) || C.base[k] || C.toli[k], note: src(k), toli: k in C.toli && !manual.has(k) }));
    if (CYR.test(q) && !keys.includes(q)) out.unshift({ cyr: q, mn: conv1(q).mn, note: conv1(q).guess ? 'санд алга — дүрмээр таамагласан' : 'нөхцлийн дүрмээр' });
    return out;
  }
  return conflicts().filter(x => !done(x.cyr, x.mn)).concat(Object.entries(C.toli).filter(([k, s]) => !done(k, s)).map(([k, s]) => ({ cyr: k, mn: s, note: doubt(k, s), toli: true })).filter(x => x.note))
    .sort((a, b) => commonSet.has(b.cyr) - commonSet.has(a.cyr) || a.cyr.length - b.cyr.length || (a.cyr < b.cyr ? -1 : 1));
}

const write = (f, t) => { fs.writeFileSync(f + '.tmp', t, 'utf8'); fs.renameSync(f + '.tmp', f); };
const eol = t => t.includes('\r\n') ? '\r\n' : '\n';
let before = null; // сүүлийн шийдвэрийн өмнөх агуулга (Буцаах)
// Үгийн өмнөх шийдвэрийг гурван файлаас хасаад шинийг бичнэ
function decide(act, cyr, mn) {
  if (act === 'undo') { if (!before) throw new Error('Буцаах зүйл алга.'); for (const [f, t] of before) if (fs.existsSync(f)) write(f, t); before = null; return; }
  if (!CYR.test(cyr)) throw new Error('Кирилл үг буруу байна.');
  if ((act === 'fix' || act === 'ok') && !MONG.test(mn)) throw new Error('Монгол бичгийн үсгээр бичнэ үү.');
  if (!['ok', 'fix', 'drop'].includes(act)) throw new Error('Үйлдэл танигдсангүй.');
  const without = t => { const n = eol(t); return t.split(/\r?\n/).filter(l => l[0] === '#' || l.split('\t')[0].trim().toLowerCase() !== cyr).join(n).replace(/\s*$/, '') + n; };
  const m0 = read(F.manual), s0 = read(F.skip) || HEAD.skip, o0 = read(F.ok) || HEAD.ok;
  let m = without(m0), s = without(s0), o = without(o0);
  if (act === 'fix') { if (!m.includes(NOTE)) m += NOTE + eol(m); m += cyr + '\t' + enc(mn) + eol(m); }
  if (act === 'drop') s += cyr + eol(s);
  if (act === 'ok') o += cyr + '\t' + mn + eol(o);
  before = [[F.manual, m0], [F.skip, read(F.skip) || HEAD.skip], [F.ok, read(F.ok) || HEAD.ok]];
  if (m !== m0) write(F.manual, m);
  if (s !== s0) write(F.skip, s);
  if (o !== o0) write(F.ok, o);
}

const FILES = { '/': ['tools/review.html', 'text/html'], '/review-ui.js': ['addin/review.js', 'text/javascript'], '/review-ui.css': ['addin/review.css', 'text/css'], '/font.ttf': ['third_party/noto-mongolian/NotoSansMongolian-Regular.ttf', 'font/ttf'] };
const server = http.createServer((req, res) => {
  const json = (c, o) => { res.writeHead(c, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }); res.end(JSON.stringify(o)); };
  // Өөр сайтаас (DNS rebinding, CSRF) хандуулахгүй
  if (!['localhost:' + PORT, '127.0.0.1:' + PORT].includes(req.headers.host)) return json(403, { error: 'host' });
  const u = new URL(req.url, 'http://localhost');
  if (req.method === 'GET' && FILES[u.pathname]) {
    const [f, t] = FILES[u.pathname];
    res.writeHead(200, { 'Content-Type': t + '; charset=utf-8', 'Cache-Control': 'no-cache' });
    return res.end(fs.readFileSync(path.join(ROOT, f)));
  }
  if (req.method === 'GET' && u.pathname === '/api/list') {
    const { manual, skip, ok } = state(), all = list(u.searchParams.get('tab'), u.searchParams.get('q'));
    return json(200, { total: all.length, items: all.slice(0, 200), done: { ok: ok.size, skip: skip.size, manual: manual.size } });
  }
  if (req.method !== 'POST' || !/^application\/json/.test(req.headers['content-type'] || '')) return json(404, { error: 'not found' });
  let b = '';
  req.on('data', d => { b += d; if (b.length > 5000) req.destroy(); });
  req.on('end', () => {
    try {
      const j = JSON.parse(b || '{}');
      if (u.pathname === '/api/decide') { decide(j.act, String(j.cyr || '').trim().toLowerCase(), String(j.mn || '').trim()); return json(200, { ok: true }); }
      if (u.pathname === '/api/build') return execFile(process.execPath, [path.join(__dirname, 'dict-build.js')], (e, out, err) => { if (e) return json(500, { error: err || e.message }); load(); json(200, { ok: true, out }); });
      json(404, { error: 'not found' });
    } catch (e) { json(400, { error: e.message }); }
  });
});
module.exports = { list, decide, doubt };
if (require.main === module) server.listen(PORT, '127.0.0.1', () => console.log('Үгийн сан хянах: http://localhost:' + PORT));
