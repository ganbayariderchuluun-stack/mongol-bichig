# Монгол бичиг хөрвүүлэгч — хөгжүүлэлтийн тэмдэглэл

- `conv.js` — хөрвүүлэх логикийн эх. Өөрчилбөл: `index.html` доторх хуулбарыг шинэчилж, `build.ps1`-ээр бүгдийг дахин бүтээнэ (data.json → VBA → .dotm/.xlam → Add-in → суулгагч).
- Гаралт: Юникод U+1800–18AF, залгаврын өмнө U+202F, эцсийн a/e-ийн өмнө U+180E. JS ба VBA гаралт яг ижил байх ёстой (Excel COM-оор `=MONGOL()`-ыг node-ийн `convert`-тэй харьцуулж шалгасан).
- `gen.py` → `dist/vba/*.bas` зөвхөн ASCII (монгол текстийг `MBU("hex")`-ээр). `%NAME%` загварын орлуулга бүрэн эсэхийг шалгадаг тул VBA сэтгэгдэлд `%...%` бүү бич.
- `build/vbaproj.py` vbaProject.bin-ийг шууд бичдэг: Word-ийн `ThisDocument` VB_Base нь `0{00020906-...}` байх ёстой (`1Normal.ThisDocument` бол «Can't find project or library»). `_VBA_PROJECT` version 0xFFFF → Office эх кодыг дахин хөрвүүлнэ.
- Лиценз/туршилтын огноо VBA-д `%APPDATA%\MongolBichig\license.txt` (Click-to-Run Office `SaveSetting`-ийг виртуал registry-д хадгалдаг тул гаднаас харагдахгүй). Add-in-д localStorage.
- Хувийн гарын үсгийн түлхүүр `%USERPROFILE%\.mongol-bichig\` — repo PUBLIC тул хэзээ ч commit хийхгүй. `license/license-pub.json` нийтийн, commit хийнэ.
- Суулгагч хэрэглэгч тус бүрд: Word `%APPDATA%\Microsoft\Word\STARTUP`, Excel `%APPDATA%\Microsoft\AddIns` + `HKCU\...\Excel\Options\OPENn`, Add-in `HKCU\...\WEF\Developer`. Аль аль нь Office-ийн итгэмжлэгдсэн байршил тул макро асуулгагүй ачаална.
- PowerShell 5.1: .ps1 файлд кирилл бичвэл UTF-8 BOM-той хадгална (эсвэл ASCII). Word COM-д `Quit([ref]0)`, `Close([ref]0)`.
- VBA-д `MsgBox` бүү ашигла — ANSI тул Windows-ийн non-Unicode хэл кирилл биш үед «????» болно. `MB_Msg` (MessageBoxW) ашигла; gen.py ASCII шалгалт үүнийг барихгүй.
- Зөв бичиг: `spell/hunspell.js` ба `spell/MongolSpell.cs` алгоритм яг ижил байх ёстой — нэгийг өөрчилбөл нөгөөг нь ч, `node tools/spellparity.js` (build.ps1-д орсон) 0 зөрүү. Том тест: `node tools/spelltest.js` (~2 мин). Word/Excel бүрэн тест: суулгаад `tools\spell-office-test.ps1` (AUTOTEST exe-г түр сольж, цонх дэлгэцнээс гадуур — хэрэглэгчийн фокус авахгүй).
- `third_party/mn_MN/` LPPL 1.3: файлуудыг өөрчлөхгүй (SHA256 .dic ACF71F26…39BB), README/lppl.txt-тэй хамт түгээнэ. Суулгагчид gzip-ээр шингээж, суулгахад эх файл яг хэвээрээ гарна. FORBIDDENWORD (!!) үндэсийн дагавартай хэлбэр ч хориотой.
- VBA ↔ MongolSpell.exe: `%TEMP%\mb-spell-in.txt` (UTF-8) → цонх → `mb-spell-out.txt` мөр бүр «буруу<TAB>зөв»; гаралтын код 0 хэрэглэх / 1 болих / 2 алдаагүй.
- Office COM тест: хэрэглэгчийн нээлттэй Word-д хүрэхгүй — шинэ процессыг PID-ээр ялгаж, далд VBA цонх гарвал UI Automation-аар уншаад зөвхөн тэр процессыг хаана.
