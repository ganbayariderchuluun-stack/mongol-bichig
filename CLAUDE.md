# Монгол бичиг хөрвүүлэгч — хөгжүүлэлтийн тэмдэглэл

- `conv.js` — хөрвүүлэх логикийн эх. Өөрчилбөл: `index.html` доторх хуулбарыг шинэчилж, `build.ps1`-ээр бүгдийг дахин бүтээнэ (data.json → VBA → .dotm/.xlam → Add-in → суулгагч).
- Гаралт: Юникод U+1800–18AF, залгаврын өмнө U+202F, эцсийн a/e-ийн өмнө U+180E. JS ба VBA гаралт яг ижил байх ёстой (Excel COM-оор `=MONGOL()`-ыг node-ийн `convert`-тэй харьцуулж шалгасан).
- `gen.py` → `dist/vba/*.bas` зөвхөн ASCII (монгол текстийг `MBU("hex")`-ээр). `%NAME%` загварын орлуулга бүрэн эсэхийг шалгадаг тул VBA сэтгэгдэлд `%...%` бүү бич.
- `build/vbaproj.py` vbaProject.bin-ийг шууд бичдэг: Word-ийн `ThisDocument` VB_Base нь `0{00020906-...}` байх ёстой (`1Normal.ThisDocument` бол «Can't find project or library»). `_VBA_PROJECT` version 0xFFFF → Office эх кодыг дахин хөрвүүлнэ.
- Лиценз/туршилтын огноо VBA-д `%APPDATA%\MongolBichig\license.txt` (Click-to-Run Office `SaveSetting`-ийг виртуал registry-д хадгалдаг тул гаднаас харагдахгүй). Add-in-д localStorage.
- Хувийн гарын үсгийн түлхүүр `%USERPROFILE%\.mongol-bichig\` — repo PUBLIC тул хэзээ ч commit хийхгүй. `license/license-pub.json` нийтийн, commit хийнэ.
- Суулгагч хэрэглэгч тус бүрд: Word `%APPDATA%\Microsoft\Word\STARTUP`, Excel `%APPDATA%\Microsoft\AddIns` + `HKCU\...\Excel\Options\OPENn`, Add-in `HKCU\...\WEF\Developer`. Аль аль нь Office-ийн итгэмжлэгдсэн байршил тул макро асуулгагүй ачаална.
- PowerShell 5.1: .ps1 файлд кирилл бичвэл UTF-8 BOM-той хадгална (эсвэл ASCII). Word COM-д `Quit([ref]0)`, `Close([ref]0)`.
- Office COM тест: хэрэглэгчийн нээлттэй Word-д хүрэхгүй — шинэ процессыг PID-ээр ялгаж, далд VBA цонх гарвал UI Automation-аар уншаад зөвхөн тэр процессыг хаана.
