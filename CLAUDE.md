# Кирилл → Монгол бичиг хөрвүүлэгч

- `conv.js` — хөрвүүлэх логик (DICT үгийн сан, SUF залгавар, phonetic дүрэм). Node дээр: `require('./conv.js').convert(text)`.
- `index.html` — вэб хэрэгсэл (conv.js-ийн кодыг дотроо агуулсан, conv.js өөрчилбөл дахин оруулах).
- `gen.py` — `data.json`-оос Word VBA макро `MongolBichig.bas` үүсгэнэ (зөвхөн ASCII, монгол үсгийг hex кодоор).
- `data.json` үүсгэх: `node -e 'const {data}=require("./conv.js");require("fs").writeFileSync("data.json",JSON.stringify(data))'`
- Гаралт: Юникод U+1800–18AF, залгаврын өмнө U+202F, эцсийн a/e-ийн өмнө U+180E.
