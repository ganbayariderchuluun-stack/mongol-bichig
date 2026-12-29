// dist/MongolBichig-Setup.exe — .NET Framework 4-ийн csc.exe-ээр (Windows-д суусан) хөрвүүлнэ.
// Шаардлага: dist/office/MongolBichig.dotm, .xlam (py build/vbaproj.py), dist/web/manifest.xml (node build/build-web.js)
const fs = require('fs'), path = require('path'), { execFileSync } = require('child_process');
const ROOT = path.join(__dirname, '..');
const DIST = path.join(ROOT, 'dist');
const GEN = path.join(DIST, 'installer');
const P = JSON.parse(fs.readFileSync(path.join(ROOT, 'product.json'), 'utf8'));
const pv = k => (P[k] && !String(P[k]).startsWith('TODO')) ? String(P[k]) : '';
const cs = s => '"' + String(s).replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\n/g, '\\n') + '"';
const html = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

fs.mkdirSync(GEN, { recursive: true });
const contact = [pv('priceYear') && 'Жилийн лиценз: ' + pv('priceYear'), pv('contactPhone') && 'Утас: ' + pv('contactPhone'), pv('contactEmail') && 'Имэйл: ' + pv('contactEmail')].filter(Boolean);

fs.writeFileSync(path.join(GEN, 'Product.g.cs'), `// build-installer.js-ээр product.json-оос үүсгэсэн
static partial class Product {
    public const string Name = ${cs(P.name)};
    public const string Version = ${cs(P.version)};
    public const string Publisher = ${cs(pv('publisher') || P.shortName)};
    public const string AddinId = ${cs(P.addinId)};
    public const string Contact = ${cs(contact.join(' · '))};
    public const int TrialDays = ${Number(P.trialDays) || 14};
}
`, 'utf8');

const help = fs.readFileSync(path.join(ROOT, 'installer', 'help.html'), 'utf8')
  .replace('{{contactHtml}}', contact.length ? contact.map(html).join('<br>') : '')
  .replace(/{{(\w+)}}/g, (m, k) => html(P[k] ?? ''));
fs.writeFileSync(path.join(GEN, 'help.html'), help, 'utf8');

const master = JSON.parse(fs.readFileSync(path.join(ROOT, 'license', 'license-pub.json'), 'utf8'));
const serverPub = JSON.parse(fs.readFileSync(path.join(ROOT, 'license', 'server-pub.json'), 'utf8'));
fs.writeFileSync(path.join(GEN, 'SpellProduct.g.cs'), `static partial class SpellProduct {
    public const string Version = ${cs(P.version)};
    public const string LicenseServer = ${cs(pv('licenseServer'))};
    public const string UpdateManifest = ${cs(pv('updateManifest'))};
    public const string Contact = ${cs(contact.join(' · '))};
    public const int TrialDays = ${Number(P.trialDays) || 14};
    public const string MasterX = ${cs(master.x)}, MasterY = ${cs(master.y)};
    public const string ServerX = ${cs(serverPub.x)}, ServerY = ${cs(serverPub.y)};
}
`, 'utf8');

const need = [path.join(DIST, 'office', 'MongolBichig.dotm'), path.join(DIST, 'office', 'MongolBichig.xlam'), path.join(DIST, 'web', 'manifest.xml')];
for (const f of need) if (!fs.existsSync(f)) { console.error('Алга: ' + f); process.exit(1); }

const csc = ['Framework64', 'Framework'].map(d => path.join(process.env.WINDIR, 'Microsoft.NET', d, 'v4.0.30319', 'csc.exe')).find(fs.existsSync);
if (!csc) { console.error('csc.exe (.NET Framework 4) олдсонгүй'); process.exit(1); }
// Зөв бичгийн туслах програм
const spellExe = path.join(GEN, 'MongolSpell.exe');
execFileSync(csc, [
  '/nologo', '/target:winexe', '/optimize+', '/codepage:65001', '/platform:anycpu',
  '/out:' + spellExe,
  '/win32icon:' + path.join(ROOT, 'assets', 'app.ico'),
  '/win32manifest:' + path.join(ROOT, 'installer', 'app.manifest'),
  '/r:System.Windows.Forms.dll', '/r:System.Drawing.dll', '/r:System.Core.dll', '/r:Microsoft.CSharp.dll', '/r:System.Web.Extensions.dll',
  path.join(ROOT, 'spell', 'MongolSpell.cs'), path.join(ROOT, 'spell', 'License.cs'), path.join(ROOT, 'spell', 'Update.cs'), path.join(ROOT, 'spell', 'Review.cs'), path.join(GEN, 'SpellProduct.g.cs'),
], { stdio: 'inherit' });

// mn_MN толь: өөрчлөлтгүй, суулгагчид зөвхөн шахаж (gzip) шингээнэ — суулгахад яг эх файл нь гарна
const zlib = require('zlib');
const MN = path.join(ROOT, 'third_party', 'mn_MN');
const dictRes = [];
for (const f of ['mn_MN.aff', 'mn_MN.dic', 'README_mn_MN.txt', 'lppl.txt']) {
  const gz = path.join(GEN, f + '.gz');
  fs.writeFileSync(gz, zlib.gzipSync(fs.readFileSync(path.join(MN, f)), { level: 9 }));
  dictRes.push(gz);
}

const out = path.join(DIST, 'MongolBichig-Setup.exe');
const res = (f, name) => '/resource:' + f + ',' + name;
execFileSync(csc, [
  '/nologo', '/target:winexe', '/optimize+', '/codepage:65001', '/platform:anycpu',
  '/out:' + out,
  '/win32icon:' + path.join(ROOT, 'assets', 'app.ico'),
  '/win32manifest:' + path.join(ROOT, 'installer', 'app.manifest'),
  '/r:System.Windows.Forms.dll', '/r:System.Drawing.dll', '/r:Microsoft.CSharp.dll', '/r:System.Core.dll',
  res(need[0], 'MongolBichig.dotm'), res(need[1], 'MongolBichig.xlam'), res(need[2], 'manifest.xml'),
  res(path.join(GEN, 'help.html'), 'help.html'), res(path.join(ROOT, 'assets', 'app.ico'), 'app.ico'),
  res(spellExe, 'MongolSpell.exe'), res(path.join(ROOT, 'autocorrect', 'mn-autocorrect.txt'), 'autocorrect.txt'), res(path.join(DIST, 'dict', 'mongol-script.txt'), 'mongol-script.txt'), res(path.join(DIST, 'dict', 'mongol-script-toli.txt'), 'mongol-script-toli.txt'), res(path.join(ROOT, 'spell', 'extra-mn.txt'), 'extra-mn.txt'), ...dictRes.map(f => res(f, 'dict/' + path.basename(f))),
  path.join(ROOT, 'installer', 'Setup.cs'), path.join(GEN, 'Product.g.cs'),
], { stdio: 'inherit' });
console.log('Суулгагч: ' + out + ' (' + Math.round(fs.statSync(out).size / 1024) + ' KB)');
