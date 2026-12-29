// dist/web/ — Cloudflare Pages-д байршуулах: нүүр/татах хуудас, Office Add-in, manifest.xml
// node build/build-web.js
const fs = require('fs'), path = require('path');
const ROOT = path.join(__dirname, '..');
const OUT = path.join(ROOT, 'dist', 'web');
const P = JSON.parse(fs.readFileSync(path.join(ROOT, 'product.json'), 'utf8'));
const xml = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const html = xml;

fs.rmSync(OUT, { recursive: true, force: true });
for (const d of ['addin', 'assets', 'download']) fs.mkdirSync(path.join(OUT, d), { recursive: true });

const todo = Object.entries(P).filter(([, v]) => typeof v === 'string' && v.startsWith('TODO')).map(([k]) => k);
if (todo.length) console.warn('АНХААР: product.json-д бөглөөгүй талбар: ' + todo.join(', '));
const pub = (k, fallback) => (P[k] && !String(P[k]).startsWith('TODO')) ? P[k] : fallback;

// product.js — хуудсуудад харагдах борлуулагчийн мэдээлэл
const productPublic = { name: P.name, version: P.version, publisher: pub('publisher', ''), contactPhone: pub('contactPhone', ''), contactEmail: pub('contactEmail', ''), priceYear: pub('priceYear', ''), licenseServer: pub('licenseServer', '') };
const productJs = 'window.MB_PRODUCT=' + JSON.stringify(productPublic) + ';\n';

// Add-in
for (const f of fs.readdirSync(path.join(ROOT, 'addin'))) {
  if (f.endsWith('.template.xml')) continue;
  fs.copyFileSync(path.join(ROOT, 'addin', f), path.join(OUT, 'addin', f));
}
fs.copyFileSync(path.join(ROOT, 'conv.js'), path.join(OUT, 'addin', 'conv.js'));
fs.copyFileSync(path.join(ROOT, 'conv-toli.js'), path.join(OUT, 'addin', 'conv-toli.js')); // toli.query.mn CC BY-NC-SA 3.0
fs.copyFileSync(path.join(ROOT, 'conv-dict.js'), path.join(OUT, 'addin', 'conv-dict.js')); // Wiktionary CC BY-SA 4.0 + гараар нэмсэн
fs.copyFileSync(path.join(ROOT, 'license', 'license.js'), path.join(OUT, 'addin', 'license.js'));
// Зөв бичиг: хөдөлгүүр + mn_MN толь (LPPL 1.3 — өөрчлөхгүй, README/лицензийн хамт)
fs.copyFileSync(path.join(ROOT, 'spell', 'hunspell.js'), path.join(OUT, 'addin', 'hunspell.js'));
fs.mkdirSync(path.join(OUT, 'addin', 'dict'), { recursive: true });
for (const f of ['mn_MN.aff', 'mn_MN.dic', 'README_mn_MN.txt', 'lppl.txt'])
  fs.copyFileSync(path.join(ROOT, 'third_party', 'mn_MN', f), path.join(OUT, 'addin', 'dict', f));
fs.copyFileSync(path.join(ROOT, 'spell', 'extra-mn.txt'), path.join(OUT, 'addin', 'dict', 'extra-mn.txt')); // хэрэглэгчийн саналаар баталсан нэмэлт үгс
// Монгол бичгийн вэб фонт (Noto Sans Mongolian, SIL OFL 1.1 — лицензийн хамт)
fs.mkdirSync(path.join(OUT, 'addin', 'fonts'), { recursive: true });
for (const f of ['NotoSansMongolian-Regular.ttf', 'OFL.txt'])
  fs.copyFileSync(path.join(ROOT, 'third_party', 'noto-mongolian', f), path.join(OUT, 'addin', 'fonts', f));
const pubKey =JSON.parse(fs.readFileSync(path.join(ROOT, 'license', 'license-pub.json'), 'utf8'));
// MB_PUB = үндсэн (офлайн MB1) түлхүүр, MB_SERVER_PUB = онлайн лицензийн сервер (MB2)
const serverPub = JSON.parse(fs.readFileSync(path.join(ROOT, 'license', 'server-pub.json'), 'utf8'));
fs.writeFileSync(path.join(OUT, 'addin', 'license-pub.js'), 'window.MB_PUB=' + JSON.stringify(pubKey) + ';\nwindow.MB_SERVER_PUB=' + JSON.stringify(serverPub) + ';\n');
fs.writeFileSync(path.join(OUT, 'addin', 'product.js'), productJs);

// Дүрс
for (const f of fs.readdirSync(path.join(ROOT, 'assets'))) fs.copyFileSync(path.join(ROOT, 'assets', f), path.join(OUT, 'assets', f));

// manifest.xml
const icons = '<Icon><bt:Image size="16" resid="Icon.16"/><bt:Image size="32" resid="Icon.32"/><bt:Image size="80" resid="Icon.80"/></Icon>';
const desktop = `<DesktopFormFactor>
          <GetStarted><Title resid="GetStarted.Title"/><Description resid="GetStarted.Description"/><LearnMoreUrl resid="LearnMore.Url"/></GetStarted>
          <FunctionFile resid="Commands.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <CustomTab id="MB.Tab">
              <Group id="MB.Group">
                <Label resid="Group.Label"/>
                ${icons}
                <Control xsi:type="Button" id="MB.Convert">
                  <Label resid="Convert.Label"/>
                  <Supertip><Title resid="Convert.Label"/><Description resid="Convert.Tip"/></Supertip>
                  ${icons}
                  <Action xsi:type="ExecuteFunction"><FunctionName>convertSelection</FunctionName></Action>
                </Control>
                <Control xsi:type="Button" id="MB.Pane">
                  <Label resid="Pane.Label"/>
                  <Supertip><Title resid="Pane.Label"/><Description resid="Pane.Tip"/></Supertip>
                  ${icons}
                  <Action xsi:type="ShowTaskpane"><TaskpaneId>MB.Taskpane</TaskpaneId><SourceLocation resid="Taskpane.Url"/></Action>
                </Control>
              </Group>
              <Label resid="Tab.Label"/>
            </CustomTab>
          </ExtensionPoint>
        </DesktopFormFactor>`;
const vars = { ...P, publisher: pub('publisher', P.shortName), version4: P.version.split('.').concat(['0', '0', '0']).slice(0, 4).join('.') };
let manifest = fs.readFileSync(path.join(ROOT, 'addin', 'manifest.template.xml'), 'utf8')
  .replace(/<!--.*?-->\n/, '')
  .replace(/{{desktop}}/g, desktop)
  .replace(/{{(\w+)}}/g, (m, k) => { if (!(k in vars)) throw new Error('manifest: ' + k); return xml(vars[k]); });
fs.writeFileSync(path.join(OUT, 'manifest.xml'), manifest);
fs.copyFileSync(path.join(OUT, 'manifest.xml'), path.join(OUT, 'download', 'MongolBichig-manifest.xml'));

// Нүүр / татах хуудас, зааврууд (site/*.html)
for (const f of fs.readdirSync(path.join(ROOT, 'site')).filter(f => f.endsWith('.html'))) {
  const page = fs.readFileSync(path.join(ROOT, 'site', f), 'utf8')
    .replace(/{{(\w+)}}/g, (m, k) => html(k in productPublic ? productPublic[k] : (P[k] ?? '')));
  fs.writeFileSync(path.join(OUT, f), page);
}
fs.writeFileSync(path.join(OUT, '_headers'), '/*\n  X-Content-Type-Options: nosniff\n/addin/*\n  Cache-Control: no-cache\n/addin/dict/*\n  ! Cache-Control\n  Cache-Control: public, max-age=604800\n/addin/fonts/*\n  ! Cache-Control\n  Cache-Control: public, max-age=2592000\n/manifest.xml\n  Cache-Control: no-cache\n');

// Суулгагч бэлэн бол татах хавтсанд хуулна
const setup = path.join(ROOT, 'dist', 'MongolBichig-Setup.exe');
if (fs.existsSync(setup)) fs.copyFileSync(setup, path.join(OUT, 'download', 'MongolBichig-Setup.exe'));
else console.warn('АНХААР: dist/MongolBichig-Setup.exe алга — эхлээд суулгагчаа бүтээнэ үү.');

console.log('dist/web бэлэн: ' + P.baseUrl);
