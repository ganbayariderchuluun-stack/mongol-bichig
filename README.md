# Монгол бичиг хөрвүүлэгч

Кирилл бичгээр бичсэн монгол текстийг Word, Excel дотроо монгол бичиг (Юникод) рүү хөрвүүлж, кирилл текстийн зөв бичгийг шалгах программ. 14 хоног үнэгүй туршиж, дараа нь жилийн лицензээр ашиглана.

## Хэрэглэгчид

1. `MongolBichig-Setup.exe`-г ажиллуулна (админ эрх хэрэггүй). Word, Excel-ийг суулгахаас өмнө хаана.
2. Word/Excel-ийн **Нүүр (Home)** цэсэнд **Монгол бичиг** бүлэг гарна:
   - **Хөрвүүлэх** — сонгосон текст / нүднүүдийг хөрвүүлнэ (Word-д Ctrl+Z-ээр буцна).
   - **Бүх баримт** (Word) — бүх баримтыг хөрвүүлнэ.
   - **Лиценз** — төлөв харуулна; илгээсэн түлхүүрээ хуулаад (Ctrl+C) дарахад идэвхжинэ.
3. Хажууд нь **Зөв бичиг** бүлэг: сонгосон текст (сонгоогүй бол бүх баримт; Excel-д нэг нүд сонгосон бол бүх хуудас) дахь алдаатай байж болох үгсийг цонхонд жагсааж, засах санал гаргана. **Солих / Алгасах / Толинд нэмэх**, дараа нь **Хэрэглэх** — сонгосон засвар бүтэн үгээр солигдоно (Word-д Ctrl+Z нэг алхмаар буцна).
4. Excel-д томьёогоор: `=MONGOL(A1)`.
5. Өөрийн үгийн сан: `Documents\mongol_toli.txt` (UTF-8), мөр бүр `кирилл = монгол`. Зөв бичигт нэмсэн үгс: `%APPDATA%\MongolBichig\userdict.txt`.

Устгах: Windows → Апп → «Монгол бичиг хөрвүүлэгч» → Устгах. Лиценз, нэмсэн үгс `%APPDATA%\MongolBichig\`-д үлдэнэ.

Mac / вэб Office: `manifest.xml`-ээр Office Add-in болгон нэмнэ (сайт байршуулсны дараа). Самбарт **Хөрвүүлэх** ба **Зөв бичиг** таб.

### Зөв бичгийн толь

[mn_MN Hunspell толь](third_party/mn_MN/README_mn_MN.txt) (© 2020–2026 Batmunkh Dorjgotov, LPPL 1.3 — [`lppl.txt`](third_party/mn_MN/lppl.txt)). Толийг **өөрчлөхгүйгээр**, README болон лицензийн хамт түгээнэ (суулгагч `dict\`, Add-in `addin/dict/`). Толийг уншдаг хөдөлгүүр нь өөрийн бичсэн, Hunspell-тэй нийцтэй: `spell/hunspell.js` (Add-in) ба `spell/MongolSpell.cs` (Word/Excel-ийн туслах цонх) — хоёулаа яг ижил үр дүн өгдөг.

## Борлуулагчид — лиценз олгох

```powershell
node tools/keygen.js issue --name "Худалдан авагчийн нэр" --months 12
node tools/keygen.js list
node tools/keygen.js check <түлхүүр>
```

- Хувийн гарын үсгийн түлхүүр: `%USERPROFILE%\.mongol-bichig\license-private.pem` — **нөөцлөөд нууцал**, repo-д бүү оруул. Алдвал шинээр олгосон түлхүүр хуучин программд ажиллахгүй.
- Олгосон лицензийн бүртгэл: `%USERPROFILE%\.mongol-bichig\issued.csv`.
- Түлхүүр нь ECDSA P-256 гарын үсэгтэй (`MB1|serial|нэр|дуусах огноо`), интернэтгүйгээр шалгагдана, нэг түлхүүр Word, Excel хоёуланд хүчинтэй.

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
| `tools/spelltest.js` | Толины ~7.9 сая үүсгэсэн хэлбэрийг таних, санал болгох тест |
| `tools/spellparity.js` | C# ба JS хөдөлгүүр ижил үр дүн өгөх эсэх (build.ps1 ажиллуулна) |
| `tools/spell-office-test.ps1` | Word/Excel дээр «Зөв бичиг»-ийг COM-оор бүрэн шалгана (суулгасны дараа) |
