# Монгол бичиг хөрвүүлэгч

Кирилл бичгээр бичсэн монгол текстийг Word, Excel дотроо монгол бичиг (Юникод) рүү хөрвүүлж, кирилл текстийн зөв бичгийг шалгах программ. 14 хоног үнэгүй туршиж, дараа нь жилийн лицензээр ашиглана.

## Хэрэглэгчид

1. `MongolBichig-Setup.exe`-г ажиллуулна (админ эрх хэрэггүй). Word, Excel-ийг суулгахаас өмнө хаана.
2. Word/Excel-ийн дээд цэсэнд (File, Home, Insert …-ийн эгнээнд) өөрийн **Монгол бичиг** таб гарна. «Хөрвүүлэх» бүлэгт:
   - **Хөрвүүлэх** — сонгосон текст / нүднүүдийг хөрвүүлнэ (Word-д Ctrl+Z-ээр буцна).
   - **Бүх баримт** (Word) — бүх баримтыг хөрвүүлнэ.
   - **Босоо** (Word) — сонгосон текстийг (кирилл бол монгол бичигт хөрвүүлээд — нэг товчоор) байранд нь босоо хайрцагт оруулж, монгол бичгийн журмаар босоо болгоно: мөр ЗҮҮНЭЭС баруун тийш. Хуудас, бусад мөр хэвтээгээрээ үлдэнэ (албан бичгийн загварт). Хүснэгтийн нүд, бичвэрийн хайрцаг дотор дарвал тэр нүд/хайрцаг босоо ↔ хэвтээ болно. Word-ын өөрийн «Босоо» чиглэл мөрийг баруунаас эхлүүлдэг тул хөрвүүлэх үед ийм хэсгийг автоматаар зүүнээс баруун болгоно.
   - **Лиценз** (табын төгсгөлд) — лицензийн цонх нээгдэнэ: Gmail хаягаа бичээд «Код илгээх» → имэйлд ирсэн 6 оронтой кодыг оруулаад «Идэвхжүүлэх». Хугацаа сунгасан бол програм өөрөө (өдөрт нэг удаа, ард нь) шинэчилнэ; «Шинэчлэх» товчоор тэр даруй. Интернэтгүй 30 хоног ажиллана. Офлайн түлхүүрийг хуулаад (Ctrl+C) дарахад ч идэвхжинэ.
3. Мөн табд **Зөв бичиг** бүлэг: сонгосон текст (сонгоогүй бол бүх баримт; Excel-д нэг нүд сонгосон бол бүх хуудас) дахь алдаатай байж болох үгсийг цонхонд жагсааж, засах санал гаргана. **Солих / Алгасах / Толинд нэмэх**, дараа нь **Хэрэглэх** — сонгосон засвар бүтэн үгээр солигдоно (Word-д Ctrl+Z нэг алхмаар буцна). Цонхны «Засварыг автомат засварт нэмэх» сонголт (анхдагчаар идэвхтэй) хийсэн засварыг Office-ийн AutoCorrect-д нэмнэ — дараа нь тэр алдааг бичихэд зай/цэг дарахад өөрөө засна.
   - **Бичих явцад засах** (зөвхөн Word, анхдагчаар асаалттай): үг бичээд зай/цэг дарахад толинд байхгүй, эхний санал нь тод давуу (`autoFix`: оноо ≤100, дараагийнхаас ≥30, 3 үсэгтэй бол ≥60) бол өөрөө солино — жагсаалтаас үл хамааран. Том үсгээр эхэлсэн үг (нэр), эргэлзээтэйд хүрэхгүй. Ctrl+Z-ээр буцаавал тэр үгийг толинд нэмнэ. Ажиглагч (`MongolSpell.exe /watch`) хийнэ; доогуур зурах унтраалттай ч ажиллана. Унтраах туг `%APPDATA%\MongolBichig\autofix-off.txt`.
   - **Доогуур зурах** (зөвхөн Word, анхдагчаар асаалттай): бичих явцад кирилл текстийн алдаатай үгийн доогуур улаан долгион зурна. Word-д монгол хэлний шалгагч байхгүй тул `MongolSpell.exe /watch` Word-ын дээр тунгалаг, хулганы даралтыг нэвтрүүлдэг цонхоор зурна — баримт, хэвлэх, Ctrl+Z-д юу ч нөлөөлөхгүй. Товчоор унтраана/асаана. Зурагдсан үг дээр **баруун товч** дарахад цэсний дээд хэсэгт санал (3 хүртэл, бусад нь «Бусад санал»-д) ба «Толинд нэмэх» гарна — Word-ын өөрийн зөв бичиг шиг. Санал ажиглагчаас (WM_COPYDATA) шууд ирдэг тул доогуур зурах унтраалттай үед гарахгүй.
   - **Автомат засвар** товч: **Тийм** — түгээмэл алдааны жагсаалтыг (utocorrect/mn-autocorrect.txt, ~3400 үг) AutoCorrect-д нэмнэ; **Үгүй** — «Монгол бичиг»-ийн нэмсэн бүгдийг хасна (хэрэглэгчийн өөрийн оруулгад хүрэхгүй). Word-д монгол (mn-MN) хэлний жагсаалтад, Excel-д өөрийнх нь жагсаалтад нэмдэг тул програм бүрт тусад нь дарна.
4. Excel-д томьёогоор: `=MONGOL(A1)`.
5. Өөрийн үгийн сан: `Documents\mongol_toli.txt` (UTF-8), мөр бүр `кирилл = монгол`. Зөв бичигт нэмсэн үгс: `%APPDATA%\MongolBichig\userdict.txt`.

Устгах: Windows → Апп → «Монгол бичиг хөрвүүлэгч» → Устгах. Лиценз, нэмсэн үгс `%APPDATA%\MongolBichig\`-д үлдэнэ. Автомат засварын үгсийг устгахаас өмнө Word, Excel тус бүрд **Автомат засвар → Үгүй** дарж хасна (Office-ийн жагсаалтад үлддэг).

Mac / вэб Office: `manifest.xml`-ээр Office Add-in болгон нэмнэ (сайт байршуулсны дараа). Самбарт **Хөрвүүлэх** ба **Зөв бичиг** таб.

### Зөв бичгийн толь

[mn_MN Hunspell толь](third_party/mn_MN/README_mn_MN.txt) (© 2020–2026 Batmunkh Dorjgotov, LPPL 1.3 — [`lppl.txt`](third_party/mn_MN/lppl.txt)). Толийг **өөрчлөхгүйгээр**, README болон лицензийн хамт түгээнэ (суулгагч `dict\`, Add-in `addin/dict/`). Толийг уншдаг хөдөлгүүр нь өөрийн бичсэн, Hunspell-тэй нийцтэй: `spell/hunspell.js` (Add-in) ба `spell/MongolSpell.cs` (Word/Excel-ийн туслах цонх) — хоёулаа яг ижил үр дүн өгдөг.

### Монгол бичгийн үгийн сан

Хөрвүүлэлтийн үгийн сангийн ихэнх хэсгийг [Викитоль (Wiktionary)](https://en.wiktionary.org/)-ийн монгол үгсээс [kaikki.org](https://kaikki.org/dictionary/Mongolian/)-ийн задалсан өгөгдлөөр авсан ([CC BY-SA 4.0](https://creativecommons.org/licenses/by-sa/4.0/)): `dict/script-wiktionary.tsv`. Энэ хүснэгт (болон түүнээс үүсгэсэн `conv-dict.js`, `mongol-script.txt`) мөн CC BY-SA 4.0 лицензтэй. Гараар нэмсэн засвар `dict/script-manual.tsv`.

Нөөц үгийн сан (21 600 орчим үг): [toli.query.mn](http://toli.query.mn/) — Монгол хэлний тайлбар толь, [CC BY-NC-SA 3.0](http://creativecommons.org/licenses/by-nc-sa/3.0/) ([ашиглах нөхцөл](http://toli.query.mn/usage)). Зөвхөн үг ба монгол бичгийн хэлбэрийг авч, кодчиллыг засаж өөрчилсөн (`tools/dict-toli.js`); тайлбарыг аваагүй. `dict/script-toli.tsv` болон түүнээс үүсгэсэн `conv-toli.js`, `mongol-script-toli.txt` энэ лицензтэй. Эдгээр файлгүйгээр ч програм ажиллана.

### Фонт

Add-in-ийн самбар ба сайт монгол бичгийн фонт суугаагүй төхөөрөмжид (Chromebook, Mac) [Noto Sans Mongolian](https://github.com/notofonts/mongolian)-ийг ачаална (© 2022 The Noto Project Authors, [SIL OFL 1.1](third_party/noto-mongolian/OFL.txt)): `third_party/noto-mongolian/` → `addin/fonts/`. «Mongolian Baiti» суусан бол түүнийг хэрэглэж, вэб фонт татагдахгүй.

## Борлуулагчид — лиценз олгох

```powershell
node tools/keygen.js issue --name "Худалдан авагчийн нэр" --months 12
node tools/keygen.js list
node tools/keygen.js check <түлхүүр>
```

- Хувийн гарын үсгийн түлхүүр: `%USERPROFILE%\.mongol-bichig\license-private.pem` — **нөөцлөөд нууцал**, repo-д бүү оруул. Алдвал шинээр олгосон түлхүүр хуучин программд ажиллахгүй.
- Олгосон лицензийн бүртгэл: `%USERPROFILE%\.mongol-bichig\issued.csv`.
- Түлхүүр нь ECDSA P-256 гарын үсэгтэй (`MB1|serial|нэр|дуусах огноо`), интернэтгүйгээр шалгагдана, нэг түлхүүр Word, Excel хоёуланд хүчинтэй.

### Онлайн лиценз (Gmail) — `server/`

Худалдан авагчийн Gmail-ийг админ хуудсанд бүртгэж, хугацааг нь тэндээс сунгана — шинэ түлхүүр илгээх шаардлагагүй.

1. Нэг удаа: `node tools/keygen.js init-server` — серверийн гарын үсгийн түлхүүр (`%USERPROFILE%\.mongol-bichig\license-server-private.pem`, **нууц**) ба нийтийн хэсэг `license/server-pub.json` (commit хийнэ).
2. Серверийг байршуулна (Node 20, гадны сангүй): `cd server; npm start`. Орчны хувьсагч:
   - `ADMIN_PASSWORD` — админ хуудасны нууц үг (заавал);
   - `LICENSE_SERVER_KEY` — `license-server-private.pem`-ийн агуулга (эсвэл `LICENSE_SERVER_KEY_FILE`);
   - `DATA_DIR` — `licenses.json`, `audit.log` хадгалах хавтас (Railway-д **Volume** холбоно, үгүй бол deploy бүрт устна);
   - Имэйл: `SMTP_HOST=smtp.gmail.com`, `SMTP_PORT=465`, `SMTP_USER=хаяг@gmail.com`, `SMTP_PASS=` Google «App password» (2-Step Verification → App passwords), `MAIL_FROM`; локал тестэд `MAIL_MODE=log` (код `DATA_DIR/mail.log`-д бичигдэнэ);
   - `OFFLINE_DAYS` (30), `DEFAULT_DEVICES` (2), `CONTACT`, `PORT` (3570).
3. `product.json` → `licenseServer` = серверийн https хаяг, дараа нь `build.ps1`.
4. Админ: `https://<сервер>/admin` — Gmail нэмэх (хугацаа, компьютерийн тоо), «+12 сар» сунгах, компьютер хасах, устгах.

Токен: `MB2|gmail|дуусах|компьютерийн код|интернэтгүй хүчинтэй огноо` + серверийн ECDSA гарын үсэг; өөр компьютерт хуулбал хүчингүй. Компьютерийн код = SHA256(`MBDEV|` + системийн дискийн serial + `|` + COMPUTERNAME)-ийн эхний 8 байт (C# `Lic.DeviceId` = VBA `MB_DeviceId`). Тест: `node tools/license-server-test.js` (~2.5 мин). Тестэд `MB_LICENSE_SERVER=http://127.0.0.1:порт` орчны хувьсагчаар MongolSpell.exe-г локал сервер рүү чиглүүлнэ (`/lic-info <файл>`, `/lic-code`, `/lic-activate`, `/lic-refresh`). Office Add-in (вэб) ч Gmail-ээр идэвхжүүлнэ: хөтөчид компьютерийн код авах боломжгүй тул санамсаргүй 16 hex кодыг `localStorage`-д (`mb.device`) хадгална — хөтөч бүр нэг «компьютер»-т тооцогдоно (хөтчийн өгөгдлийг цэвэрлэвэл шинэ төхөөрөмж болно, админаас хуучныг нь хасна). Хөтчийн нэр серверт «Chromebook (вэб)», «Windows (вэб)» гэх мэтээр бичигдэнэ.

### Үгийн санг хэрэглэгчийн саналаар баяжуулах

1. Хэрэглэгч Add-in-ийн самбараас үг санал болгоно (лицензийн сервер тохируулсан үед л харагдана):
   - «Бичиж хөрвүүлэх» хэсэгт буруу хөрвүүлсэн үг дээр дарна → «Үгийн санд санал болгох» нээгдэж, кирилл үг болон автомат хөрвүүлэлт бөглөгдөнө. Хэрэглэгч монгол бичгийг засна, эсвэл хоосон орхино.
   - «Зөв бичиг»-ийн үр дүнд «Санал болгох» дарна → тухайн үгийг зөв гэж санал болгоно.
   - Сервер: `POST /api/suggest` (IP тутамд цагт 60, хүлээгдэж буй нь ≤5000). Gmail лицензтэй бол хэнээс ирснийг харуулна, бусад нь «зочин».
2. Админ `https://<сервер>/admin` → «Үгийн сан»: Батлах / Татгалзах / Засах / Устгах. «Шууд нэмэх»-ээр өөрөө гараас үг нэмнэ. Хадгалагдах газар: `DATA_DIR/words.json`.
3. «Батлагдсаныг татах (JSON)» → `node tools/words-import.js mongol-bichig-words-YYYY-MM-DD.json` (эхлээд `--dry`).
   - Хөрвүүлэлтийн үгс `dict/script-manual.tsv`-д нэмэгдэнэ. Байгаа гар засвартай зөрвөл дарж бичихгүй, анхааруулна.
   - Зөв бичгийн үгс `spell/extra-mn.txt`-д нэмэгдэнэ. mn_MN толь LPPL тул өөрчлөхгүй; энэ жагсаалтыг Add-in болон MongolSpell.exe хоёулаа ачаална.
   - Дараа нь `conv-dict.js`-ийг дахин үүсгэнэ.
4. `node build/build-web.js` (Add-in), `build.ps1` (Word/Excel, суулгагч) → commit → шинэ хувилбар. Ингэснээр бүх хэрэглэгчид хүрнэ.

### Chromebook

`MongolBichig-Setup.exe`, VBA нэмэлт, MongolSpell.exe нь зөвхөн Windows-д ажиллана. Chromebook (ChromeOS)-д Office-ийн вэб хувилбар (Word/Excel for the web) л байдаг тул тэнд **Office Add-in** ашиглана: самбар (Хөрвүүлэх, Зөв бичиг, Лиценз — Gmail эсвэл офлайн түлхүүр, өдөрт нэг удаа автомат шинэчлэл). Нөхцөл: `dist/web`-ийг `baseUrl`-д байршуулах, `product.json` `licenseServer` бөглөх; хэрэглэгч Word for the web → Insert → Add-ins → Upload My Add-in → `manifest.xml`. Баримтын фонт `Mongolian Baiti` хэвээр (Windows-д нээхэд зөв харагдана); Chromebook-д энэ фонт байхгүй тул хөтөч өөр монгол фонтоор (Noto Sans Mongolian гэх мэт) орлуулна — жинхэнэ Chromebook дээр шалгаагүй.

### Үгийн санг хянах (зөвхөн хөгжүүлэгч)

`node tools/review.js` → http://localhost:3720. Гурван таб: **Эргэлзээтэй үгс** (toli.query.mn-ээс орсон, бичлэг нь сэжигтэй), **Дутуу түгээмэл үгс** (санд алга, дүрмээр таамагласан), **Хайх, нэмэх**. «Засах» → `dict/script-manual.tsv`, «Хасах» → `dict/script-toli-skip.txt`, «Зөв» → `dict/review-ok.txt`. «Санг шинэчлэх» нь `tools/dict-build.js`-ийг ажиллуулна; дараа нь `build.ps1` → commit → push.

## Шинэ хувилбар гаргах (автомат шинэчлэл)

Суусан програм Word/Excel эхлэхэд өдөрт нэг удаа (`MongolSpell.exe /daily`, далд) `product.json` → `updateManifest` (GitHub Releases-ийн `latest/download/update.json`)-ийг шалгана. Шинэ хувилбар байвал `%LOCALAPPDATA%\MongolBichig\update\`-д татаж, хэмжээ ба SHA256-ийг шалгаад Word, Excel хоёулаа хаагдахыг хүлээж, суулгагчийг `/update` горимоор (асуултгүй, өмнө суулгасан бүрэлдэхүүнээр) ажиллуулна. Хэрэглэгч юу ч хийх шаардлагагүй; «Лиценз» цонхонд «Шинэ хувилбар … бэлэн» гэж харагдана. Лог: `%LOCALAPPDATA%\MongolBichig\update\update.log`.

```powershell
# 1. product.json "version"-ийг нэмэгдүүлнэ (жишээ 1.0.0 → 1.1.0), дараа нь:
powershell -ExecutionPolicy Bypass -File build.ps1
node tools/release.js --notes "Юу өөрчлөгдсөн"
node tools/release.js check
gh release create v1.1.0 dist/MongolBichig-Setup.exe dist/update.json --title "Монгол бичиг 1.1.0"
```

- `update.json`-д ҮНДСЭН түлхүүрээр (`license-private.pem`) гарын үсэг зурна — GitHub эсвэл лицензийн сервер эвдэрсэн ч хуурамч суулгагч хэрэглэгчид ажиллахгүй.
- Release-ийн хавсралтын нэр яг `MongolBichig-Setup.exe`, `update.json` байх ёстой (release.js-ийн гаргасан url). Build-ийг дахин хийсэн бол release.js-ийг дахин ажиллуулна (`check` SHA256 зөрвөл анхааруулна).
- Шинэчлэгчгүй хуучин хувилбар (1.0.0-оос өмнөх) суусан компьютерт нэг удаа гараар суулгана.
- Тест: `MB_UPDATE_URL=http://127.0.0.1:порт/update.json` (http зөвшөөрнө), `MB_UPDATE_WAITFOR=процесс` (Word/Excel-ийн оронд хүлээх процесс), `MongolSpell.exe /upd-check <файл>`.

## Бүтээх

```powershell
powershell -ExecutionPolicy Bypass -File build.ps1
```

Шаардлага: Node 20+, Python 3, Windows (.NET Framework 4-ийн `csc.exe`). Office заавал биш.
Үр дүн `dist/`: `MongolBichig-Setup.exe`, `office/*.dotm|.xlam`, `vba/*.bas` (гараар импортлох), `web/` (Cloudflare Pages-д байршуулах сайт + Add-in).

Худалдагчийн нэр, утас, имэйл, үнийг `product.json`-д бөглөнө (`TODO` гэсэн талбарууд).

## Бүтэц

| Зам | Юу |
|---|---|
| `conv.js` | Хөрвүүлэх үндсэн логик (үгийн сан, залгавар, дуудлагын дүрэм) |
| `index.html` | Хөтөч дээрх үнэгүй вэб хэрэгсэл |
| `gen.py` | VBA модулиуд (`dist/vba`) — хөрвүүлэлт + лиценз шалгалт (Windows CNG) |
| `build/vbaproj.py` | `.dotm`/`.xlam`-ийг Office-гүйгээр бүтээнэ (MS-OVBA / MS-CFB) |
| `build/build-office.ps1` | Нөөц арга: Office COM-оор бүтээх (AccessVBOM асаалттай үед) |
| `addin/` | Office Add-in (Word, Excel): самбар, туузны товч, лиценз |
| `license/` | Лиценз шалгагч (JS) ба нийтийн түлхүүр |
| `installer/` | C# суулгагч (WinForms), тусламжийн хуудас |
| `site/` | Нүүр / татах хуудас |
| `tools/keygen.js` | Лицензийн түлхүүр үүсгэгч |
| `spell/` | Зөв бичгийн хөдөлгүүр: `hunspell.js` (JS), `MongolSpell.cs` (C# туслах цонх) |
| `third_party/mn_MN/` | mn_MN Hunspell толь (LPPL 1.3, өөрчлөхгүй) |
| `third_party/noto-mongolian/` | Noto Sans Mongolian вэб фонт (SIL OFL 1.1) |
| `spell/extra-mn.txt` | Зөв бичгийн нэмэлт үгс (хэрэглэгчийн саналаар баталсан; `tools/words-import.js`) |
| `tools/spelltest.js` | Толины ~7.9 сая үүсгэсэн хэлбэрийг таних, санал болгох тест |
| `tools/autocorrect-gen.js` | Түгээмэл алдааны жагсаалт `autocorrect/mn-autocorrect.txt` үүсгэнэ (толинд буруу, эхний санал нь яг тэр үг, давхцалгүй) |
| `tools/spellparity.js` | C# ба JS хөдөлгүүр ижил үр дүн өгөх эсэх (build.ps1 ажиллуулна) |
| `tools/spell-office-test.ps1` | Word/Excel дээр «Зөв бичиг» ба автомат засварт сурахыг COM-оор бүрэн шалгана (суулгасны дараа; dotm/xlam-ийг `dist\office`-оос) |
