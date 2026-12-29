// Монгол бичиг — кирилл текстийн зөв бичгийн шалгагч (Word/Excel-ийн VBA дууддаг туслах програм).
//   MongolSpell.exe <in.txt> <out.txt>     — in.txt (UTF-8) текстийг шалгаж цонх нээнэ; сонгосон засварыг
//                                            out.txt-д "буруу<TAB>зөв" мөрөөр бичнэ.
//                                            Гаралтын код: 0 = хэрэглэх, 1 = болих/алдаа, 2 = алдаа олдсонгүй
//   MongolSpell.exe /batch <in> <out>      — тест: мөр бүрийн үгэнд "үг<TAB>1|0<TAB>санал|санал" (JS-тэй харьцуулна)
//   MongolSpell.exe /watch <WINWORD pid>   — Word-ын харагдаж буй хуудсыг тогтмол шалгаж, алдаатай үгийн доор
//                                            улаан долгион зурна (баримтад хүрэхгүй, тунгалаг давхарга цонх).
//                                            Word хаагдах эсвэл %APPDATA%\MongolBichig\underline-off.txt үүсэхэд гарна.
//                                            Нуугдмал "MongolBichigSuggest_<pid>" цонх WM_COPYDATA хүлээн авна:
//                                            dwData 1 = үгийг шалгаж %TEMP%\mb-sugg-<pid>.txt-д "1"/"0"+санал бичнэ,
//                                            2 = үгийг хэрэглэгчийн толинд нэмнэ (Word-ын баруун товчны цэс).
//   MongolSpell.exe /suggest <үг> <out>    — нэг үгийн санал (гараар/тест; ~1 сек толь ачаална): out-д дээрхтэй ижил
// Хөдөлгүүр нь spell/hunspell.js-тэй яг ижил алгоритм (tools/spelltest.js, tools/spellparity.js).
// Толь: mn_MN (LPPL 1.3) — exe-ийн дэргэдэх dict\ хавтаст өөрчлөгдөөгүйгээр.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Монгол бичиг — зөв бичиг")]
[assembly: AssemblyProduct("Монгол бичиг хөрвүүлэгч")]
[assembly: AssemblyVersion(SpellProduct.Version + ".0")]
[assembly: AssemblyFileVersion(SpellProduct.Version + ".0")]

static partial class SpellProduct { }

class Speller
{
    class Cond { public string[] Sets; public bool[] Neg; }
    class Sfx { public string Flag, Strip, Add; public string[] Cont; public Cond C; public bool OnlyCpd; }

    bool flagLong;
    readonly Dictionary<string, List<Sfx>> sfxByAdd = new Dictionary<string, List<Sfx>>();
    readonly Dictionary<string, Dictionary<string, List<Sfx>>> contIndex = new Dictionary<string, Dictionary<string, List<Sfx>>>();
    int maxAdd;
    readonly List<string[]> rep = new List<string[]>();
    readonly List<List<string>> map = new List<List<string>>();
    string key = "", tryChars = "";
    string FORBID = "!!", NOSUG = null, ONLYCPD = null;
    public readonly Dictionary<string, string> Words = new Dictionary<string, string>(700000, StringComparer.Ordinal);
    public readonly HashSet<string> User = new HashSet<string>(StringComparer.Ordinal);

    public Speller(string aff, string dic) { ParseAff(aff); ParseDic(dic); }

    // Санал эрэмбэлэх (hunspell.js-тэй яг ижил): эгшиг/зөөлний тэмдэг дутуу-илүү хямд, ойролцоо авиа солих хямд
    const string SOFT = "аэиоуөүыяеёюйьъ";
    static readonly string[] SIM = { "оө", "уү", "эе", "иы", "ий", "ьъ", "шщ", "гк", "дт", "бп", "зс", "жч", "вф", "её" };
    // COMMON: spell/common-mn.txt-ээс tools/common-sync.js үүсгэнэ — гараар бүү засварла
    static readonly HashSet<string> COMMON = new HashSet<string>("би чи тэр бид та тэд энэ эдгээр тэдгээр үүн түүн үүнийг түүнийг үүний түүний үүнд түүнд үүнээс түүнээс миний чиний бидний таны тэдний манай танай өөр өөрийн өөрөө өөрийгөө өөртөө надад надаас намайг чамайг чамд бидэнд бидэнтэй танд тантай тэдэнд тэдэнтэй түүнтэй үүнтэй хүн хүний хүнд хүнийг хүмүүс хүмүүсийн хүмүүст хүмүүсийг байна байгаа байсан байх байдаг байлаа байжээ байгаагүй байхгүй байгаад байж байвал байхад байхаар байгаль байлгах байсныг байгааг байхыг байдал байдлаар байдлыг байдлын уу байцгаана гэж гэсэн гэх гэдэг гээд гэвэл гэхэд гэнэ гэлээ гэв гэжээ гэхдээ гэвч мэт гэдгийг гэсэнгүй гэе болно болох болсон болж болжээ болгох болгон болсныг болохоор болохыг болохгүй болъё боллоо болов бол болтол юм юу юмаа юмыг юмны юмнаас юмтай юмгүй ямар яаж яагаад хаана хаашаа хаанаас хэзээ хэн хэний хэнд хэнийг хэд хэдэн хэдий тийм тиймээ үгүй ээ за зүгээр мэдээж магадгүй л ч харин бас мөн болон эсвэл тэгээд тэгвэл тэгэхээр тэгэхэд тэгж ингэж ийм ингээд тиймээс иймээс учир учраас тул хэрэв хэдийгээр одоо дараа өмнө хойно урьд урд хойш хүртэл хамт хамтдаа хамгийн маш их бага илүү дутуу нэлээд арай дахин дахиад бүр бүх бүгд бүгдээрээ ганц ганцхан сайн муу сайхан гоё зөв буруу үнэн худал шинэ хуучин том жижиг өндөр нам урт богино хурдан удаан амархан хэцүү хялбар чухал хэрэгтэй хэрэггүй хэрэг хэргийн хэргээ хэрэгт хэрэгцээ шаардлагатай боломжтой боломжгүй өнөөдөр маргааш өчигдөр нөгөөдөр өглөө үдээс орой шөнө өдөр өдрийн долоо хоног сар жил цаг минут баярлалаа уучлаарай амраарай баяртай мэнд мэндчилгээ уулзъя санах санасан санаж санаа санаагаа санаатай санал саналаа санагдаж санагдсан санагдана хийх хийсэн хийж хийгээд хийнэ хийе хийлээ хийгдэх хийгдсэн хийхгүй хийсэнгүй хийдэг мэдэх мэдсэн мэдэж мэдээд мэдэхгүй мэднэ мэдлээ мэдээ мэдээлэл мэдээллийн мэдэгдэл явах явсан явж явна явлаа явъя явдаг явахгүй явуулах явуулсан ирэх ирсэн ирж ирнэ ирлээ ирээд ирэхгүй очих очсон очиж очно очлоо гарах гарсан гарч гарна гарлаа орох орсон орж орно орлоо суух сууж суусан өгөх өгсөн өгч өгнө өгөөд авах авсан авч авна авлаа аваад авъя үзэх үзсэн үзэж үзнэ харах харсан харж харна хэлэх хэлсэн хэлж хэлнэ хэллээ хэлээд ярих ярьсан ярьж ярина ярилцах бичих бичсэн бичиж бичнэ унших уншсан уншиж уншина сурах сурсан сурч сурна заах заасан зааж туслах тусалсан тусалж тусална тусламж ажиллах ажилласан ажиллаж ажиллана ажил ажлын ажилд ажлаа ажилтай ажилгүй гэр гэрт гэрээ гэрийн гэрээсээ гэртээ бүл бүлийн хүүхэд хүүхдийн хүүхдүүд хүүхдүүдийн хүүхдээ хүүхдэд ээж аав ах эгч дүү найз найзууд нөхөр эхнэр охин хүү ном номын номоо сургууль сургуулийн сургуульд багш сурагч оюутан хичээл хичээлээ анги эмнэлэг эмнэлгийн эмнэлэгт эмч эм өвчин эрүүл мэндийн монгол монголын монголд улс улсын улсад хот хотын хотод аймаг сум мөнгө мөнгөө төгрөг үнэ үнэтэй хямд төлөх төлбөр худалдах худалдаж дэлгүүр зах ус хоол хоолоо цай талх мах сүү идэх идсэн уух уусан унтах унтсан босох боссон бүтээх бүтээсэн бүтээж бүтээгдэхүүн хүсэх хүссэн хүсэж хүсэлт хүлээх хүлээсэн хүлээж хүлээгээрэй эхлэх эхэлсэн эхэлж эхлээд дуусах дууссан дуусгах үргэлжлэх үргэлжилж асуух асуусан асууж асуулт хариулах хариулсан хариулт хариу утас утсаар утасны дугаар нэг хоёр гурав дөрөв тав зургаа найм ес арав зуу мянга сая хэсэг талаар тухай тухайн хувьд хүрээнд дагуу шалтгаан эсэх эсэхийг зэрэг зэргийг амьдрал амьдралын ертөнц орон нутаг газар газрын зам замын машин автобус сэтгэл сэтгэлээ хайр хайртай дуртай дургүй гунигтай бэлэн бэлтгэх бэлтгэсэн байгууллага компани ажилтан дарга захирал хурал уулзалт төсөл төлөвлөгөө тайлан шийдвэр асуудал асуудлыг монголчууд аймгийн аймагт сумын суманд засаг засгийн захиргаа захиргааны төр төрийн төрөл төрлийн газарт яам яамны сайд сайдын ерөнхий ерөнхийлөгч ерөнхийлөгчийн хурлын хуралдаан хуралдааны хууль хуулийн хуулиар хуульд журам журмын тогтоол тогтоолын шийдвэрийн захирамж захирамжийн тушаал тушаалын албан албаны алба ажилтны ажилтнууд ажилтнуудын ажилчид ажилчдын ажиллагаа ажиллагааны үйл үйлдвэр үйлдвэрийн үйлчилгээ үйлчилгээний үйлчлүүлэгч үйлчлүүлэгчид эцэг эхийн гэрээний сургуулиуд сургуулиудын сурагчид сурагчдын оюутны оюутнууд оюутнуудын багшийн нар боловсрол боловсролын эмчийн эмчилгээ эмчилгээний өвчний өвчтөн өвчтөний өвчтөнүүд эмийн тусламжийн үзлэг үзлэгийн шинжилгээ шинжилгээний хөгжил хөгжлийн хөгжүүлэх хөгжүүлэлт санхүү санхүүгийн төсөв төсвийн мөнгөний төгрөгийн үнийн татвар татварын банк банкны зээл зээлийн компанийн ахуй ахуйн нэгж нэгжийн байгууллагын байгууллагууд байгууллагуудын хэлтэс хэлтсийн төв төвийн хороо хорооны дүүрэг дүүргийн баг багийн оршин суугч суугчид иргэн иргэний иргэд иргэдийн нийгэм нийгмийн олон олны нийт нийтийн хамтын хамтран хамтрал хөтөлбөр хөтөлбөрийн төслийн арга хэмжээ хэмжээний зорилго зорилгоор зорилт үр дүн дүнгийн тайлангийн судалгаа судалгааны шинжлэх ухаан ухааны технологи технологийн компьютер цахим цахилгаан цахилгааны усны байгалийн орчин орчны нутгийн малчин малчид мал малын хөдөө хөдөөгийн хөдөлмөр хөдөлмөрийн тээвэр тээврийн барилга барилгын сууц байр байрны өрөө хүсэлтийн өргөдөл гомдол асуудлын саналын зөвлөгөө зөвлөмж зөвлөл зөвлөлийн уулзалтын ярилцлага сонин сэтгүүл сэтгүүлч телевиз радио хэвлэл хэвлэлийн сан түүх түүхийн соёл соёлын урлаг урлагийн спорт спортын тэмцээн тэмцээний баяр баярын наадам наадмын шинэчлэл шинэчлэлийн онцгой тусгай бүрэн хангалттай тодорхой байнга үргэлж заримдаа хэрхэн тэрбум жилийн сарын цагийн хугацаа хугацааны үе үеийн удаа хэсгийн хувиар хувь хүрээ шалтгаанаар түүнчлэн бичиг бичгийн суралцах суралцаж хамгаалах хамгаалалт хамгаалалтын хангах хангасан хэрэгжүүлэх хэрэгжүүлсэн хэрэгжилт зохион байгуулах байгуулсан байгуулалт батлах баталсан баталгаа баталгаажуулах шалгах шалгасан хянах хяналт хяналтын үнэлгээ үнэлгээний тооцоо тооцох төлбөрийн худалдаа худалдааны худалдан авалт үйлдвэрлэл үйлдвэрлэлийн хүнс хүнсний бараа барааны бүтээн оролцоо оролцох оролцогч оролцогчид хүлээн зөвшөөрөл зөвшөөрөх эрх эрхийн үүрэг үүргийн хариуцлага хариуцлагын аюулгүй гамшиг осол ослын гал түймэр цагдаа цагдаагийн шүүх шүүхийн прокурор өмгөөлөгч гэмт цэрэг цэргийн батлан бүтээгдэхүүний бүртгэл бүртгэлийн бүлэг бүхий гүйцэтгэл гүйцэтгэх гишүүн гишүүд гишүүдийн даргын захирлын менежер ажилгүйдэл хүндэтгэлтэй хүндэтгэсэн эрдэм эрдмийн эрдэмтэн эрдэмтэд коллеж ангийн хичээлийн шалгалт шалгалтын дүнгээр дархан эрдэнэт".Split(' '));

    static readonly char[] WS = { ' ', '\t' };

    string[] SplitFlags(string s)
    {
        if (string.IsNullOrEmpty(s)) return new string[0];
        if (!flagLong) return s.Select(c => c.ToString()).ToArray();
        var o = new List<string>();
        for (int i = 0; i + 1 < s.Length; i += 2) o.Add(s.Substring(i, 2));
        return o.ToArray();
    }

    public static bool HasFlag(string flags, string f)
    {
        if (flags == null || f == null) return false;
        for (int i = 0; i + 1 < flags.Length; i += 2) if (flags[i] == f[0] && flags[i + 1] == f[1]) return true;
        return false;
    }

    static Cond CompileCond(string c)
    {
        if (string.IsNullOrEmpty(c) || c == ".") return null;
        var sets = new List<string>(); var neg = new List<bool>();
        int i = 0;
        while (i < c.Length)
        {
            char ch = c[i];
            if (ch == '[')
            {
                int j = c.IndexOf(']', i);
                string body = c.Substring(i + 1, j - i - 1); bool n = false;
                if (body.Length > 0 && body[0] == '^') { n = true; body = body.Substring(1); }
                sets.Add(body); neg.Add(n);
                i = j + 1;
            }
            else if (ch == '.') { sets.Add(null); neg.Add(false); i++; }
            else { sets.Add(ch.ToString()); neg.Add(false); i++; }
        }
        return new Cond { Sets = sets.ToArray(), Neg = neg.ToArray() };
    }

    static bool CondOk(Cond c, string s)
    {
        if (c == null) return true;
        int n = c.Sets.Length;
        if (s.Length < n) return false;
        int off = s.Length - n;
        for (int i = 0; i < n; i++)
        {
            var set = c.Sets[i];
            if (set == null) continue;
            bool inSet = set.IndexOf(s[off + i]) >= 0;
            if (inSet == c.Neg[i]) return false;
        }
        return true;
    }

    static bool AllDigits(string s) { if (s.Length == 0) return false; foreach (char c in s) if (c < '0' || c > '9') return false; return true; }

    void ParseAff(string text)
    {
        bool keyDone = false;
        foreach (var raw in text.Split('\n'))
        {
            var line = raw.TrimEnd('\r');
            if (line.Length == 0 || line[0] == '#') continue;
            var p = line.Trim().Split(WS, StringSplitOptions.RemoveEmptyEntries);
            if (p.Length == 0) continue;
            switch (p[0])
            {
                case "FLAG": flagLong = p.Length > 1 && p[1] == "long"; break;
                case "FORBIDDENWORD": if (p.Length > 1) FORBID = p[1]; break;
                case "NOSUGGEST": if (p.Length > 1) NOSUG = p[1]; break;
                case "ONLYINCOMPOUND": if (p.Length > 1) ONLYCPD = p[1]; break;
                case "TRY": tryChars = p.Length > 1 ? p[1] : ""; break;
                case "KEY": if (!keyDone) { key = p.Length > 1 ? p[1] : ""; keyDone = true; } break;
                case "REP": if (p.Length >= 3) rep.Add(new[] { p[1], p[2] }); break;
                case "MAP":
                    if (p.Length >= 2 && !AllDigits(p[1]))
                    {
                        var g = new List<string>(); string s = p[1];
                        for (int i = 0; i < s.Length; i++)
                        {
                            if (s[i] == '(') { int j = s.IndexOf(')', i); g.Add(s.Substring(i + 1, j - i - 1)); i = j; }
                            else g.Add(s[i].ToString());
                        }
                        map.Add(g);
                    }
                    break;
                case "SFX":
                    {
                        if (p.Length == 4 && (p[2] == "Y" || p[2] == "N") && AllDigits(p[3])) break;
                        if (p.Length < 4) break;
                        string strip = p[2] == "0" ? "" : p[2];
                        var ac = p[3].Split('/');
                        string add = ac[0] == "0" ? "" : ac[0];
                        var e = new Sfx { Flag = p[1], Strip = strip, Add = add, Cont = ac.Length > 1 && ac[1].Length > 0 ? SplitFlags(ac[1]) : null, C = CompileCond(p.Length > 4 ? p[4] : null) };
                        if (e.Cont != null && ONLYCPD != null && Array.IndexOf(e.Cont, ONLYCPD) >= 0) e.OnlyCpd = true;
                        List<Sfx> l;
                        if (!sfxByAdd.TryGetValue(add, out l)) sfxByAdd[add] = l = new List<Sfx>();
                        l.Add(e);
                        if (add.Length > maxAdd) maxAdd = add.Length;
                        if (e.Cont != null) foreach (var cf in e.Cont)
                            {
                                Dictionary<string, List<Sfx>> m;
                                if (!contIndex.TryGetValue(cf, out m)) contIndex[cf] = m = new Dictionary<string, List<Sfx>>();
                                if (!m.TryGetValue(add, out l)) m[add] = l = new List<Sfx>();
                                l.Add(e);
                            }
                        break;
                    }
            }
        }
    }

    void ParseDic(string text)
    {
        int i = text.IndexOf('\n') + 1, len = text.Length;
        while (i < len)
        {
            int j = text.IndexOf('\n', i);
            if (j < 0) j = len;
            int end = j;
            if (end > i && text[end - 1] == '\r') end--;
            int ln = end - i;
            int start = i;
            i = j + 1;
            if (ln == 0 || text[start] == '#') continue;
            int sp = -1;
            for (int k = start; k < end; k++) if (text[k] == ' ' || text[k] == '\t') { sp = k; break; }
            if (sp >= 0) end = sp;
            int sl = -1;
            for (int k = start + 1; k < end; k++) if (text[k] == '/') { sl = k; break; }
            string w, f;
            if (sl > 0) { w = text.Substring(start, sl - start); f = text.Substring(sl + 1, end - sl - 1); }
            else { w = text.Substring(start, end - start); f = ""; }
            string prev;
            Words[w] = Words.TryGetValue(w, out prev) ? prev + f : f;
        }
    }

    string Root(string w)
    {
        string f;
        if (!Words.TryGetValue(w, out f)) return User.Contains(w) ? "" : null;
        if (HasFlag(f, FORBID) || (ONLYCPD != null && HasFlag(f, ONLYCPD))) return null;
        return f;
    }

    string Form(string w)
    {
        var r = Root(w);
        if (r != null) return r;
        int n = w.Length;
        for (int L = 0; L <= Math.Min(n, maxAdd); L++)
        {
            List<Sfx> list;
            if (!sfxByAdd.TryGetValue(w.Substring(n - L), out list)) continue;
            string stem = w.Substring(0, n - L);
            foreach (var e in list)
            {
                if (e.OnlyCpd) continue;
                string bs = stem + e.Strip;
                if (bs.Length == 0 || !CondOk(e.C, bs)) continue;
                string f;
                if (Words.TryGetValue(bs, out f) && HasFlag(f, e.Flag) && !HasFlag(f, FORBID)) return f;
                Dictionary<string, List<Sfx>> inner;
                if (!contIndex.TryGetValue(e.Flag, out inner)) continue;
                int m = bs.Length;
                for (int L1 = 0; L1 <= Math.Min(m, maxAdd); L1++)
                {
                    List<Sfx> l1;
                    if (!inner.TryGetValue(bs.Substring(m - L1), out l1)) continue;
                    string stem1 = bs.Substring(0, m - L1);
                    foreach (var e1 in l1)
                    {
                        string b1 = stem1 + e1.Strip;
                        if (b1.Length == 0 || !CondOk(e1.C, b1)) continue;
                        string f1;
                        if (Words.TryGetValue(b1, out f1) && HasFlag(f1, e1.Flag) && !HasFlag(f1, FORBID)) return f1;
                    }
                }
            }
        }
        return null;
    }

    static string Up(string s) { return s.ToUpperInvariant(); }
    static string Lo(string s) { return s.ToLowerInvariant(); }

    public static int CapType(string w)
    {
        string up = Up(w), lo = Lo(w);
        if (w == lo) return 0;
        if (w == up && w.Length > 1) return 2;
        if (w[0] == up[0] && w.Substring(1) == lo.Substring(1)) return 1;
        return 3;
    }
    public static string InitCap(string w) { return Up(w.Substring(0, 1)) + Lo(w.Substring(1)); }

    bool CheckCased(string w)
    {
        if (Form(w) != null) return true;
        int ct = CapType(w);
        if (ct == 1 || ct == 3) return Form(Lo(w)) != null;
        if (ct == 2) return Form(Lo(w)) != null || Form(InitCap(w)) != null;
        return false;
    }

    static readonly Regex LETTER = new Regex("[А-Яа-яЁёӨөҮү]");

    public bool Check(string word)
    {
        if (string.IsNullOrEmpty(word) || !LETTER.IsMatch(word)) return true;
        if (CheckCased(word)) return true;
        if (word.Contains("-"))
        {
            var parts = word.Split('-').Where(x => x.Length > 0).ToArray();
            if (parts.Length == 0) return true;
            if (CheckCased(parts[0])) return true;
        }
        return false;
    }

    bool Ok(string w)
    {
        var f = Form(w);
        return f != null && !(NOSUG != null && HasFlag(f, NOSUG));
    }

    public List<string> Suggest(string word, int max = 8)
    {
        int ct;
        var ranked = Ranked(word, out ct);
        var res = ranked.Take(max).Select(x => x.Item2).ToList();
        if (ct == 1) res = res.Select(s => s[0].ToString() == Up(s[0].ToString()) ? s : InitCap(s)).ToList();
        else if (ct == 2) res = res.Select(Up).ToList();
        return res.Distinct().ToList();
    }

    // Бичих явцад автоматаар засах (hunspell.js autoFix-тэй ижил): зөвхөн жижиг үсгийн, ≥3 үсэгтэй, толинд
    // байхгүй үг; эхний санал ойрхон бөгөөд дараагийнхаасаа тод давуу бол л буцаана, үгүй бол null.
    public const int AUTOFIX_MAX = 100, AUTOFIX_GAP = 30, AUTOFIX_GAP3 = 60;
    // Known: монгол бичгийн үгийн сангийн кирилл үгс. Зөв бичгийн толинд байхгүй ч зөв үг (домто, радиостанци) тул
    // өөрийг нь ч, нөхцөл залгасан хэлбэрийг нь ч төстэй үгээр солихгүй (доогуур зурах, санал болгоход нөлөөлөхгүй).
    public readonly HashSet<string> Known = new HashSet<string>(StringComparer.Ordinal);
    bool IsKnown(string w)
    {
        if (Known.Contains(w)) return true;
        for (int L = w.Length - 1; L >= Math.Max(4, w.Length - 6); L--)
        {
            string s = w.Substring(0, L);
            if (Known.Contains(s) && !Check(s)) return true;
        }
        return false;
    }
    public string AutoFix(string word)
    {
        if (string.IsNullOrEmpty(word) || word.Length < 3 || word != Lo(word) || Check(word) || IsKnown(word)) return null;
        int ct;
        var o = Ranked(word, out ct);
        if (o.Count == 0 || o[0].Item2.Contains(" ") || o[0].Item1 > AUTOFIX_MAX) return null;
        if (o.Count > 1 && o[1].Item1 - o[0].Item1 < (word.Length < 4 ? AUTOFIX_GAP3 : AUTOFIX_GAP)) return null;
        return o[0].Item2;
    }

    // Нэр дэвшигчид (оноо, үг) эрэмбээрээ
    List<Tuple<int, string>> Ranked(string word, out int ct)
    {
        ct = CapType(word);
        string w = ct == 0 ? word : Lo(word);
        var outl = new List<Tuple<int, int, string>>();
        var seen = new HashSet<string>(StringComparer.Ordinal) { w };
        int wt = 0;
        Action<string> add = c =>
        {
            if (!seen.Add(c)) return;
            if (c.Contains(" ")) { if (c.Split(' ').All(x => x.Length > 1 && Ok(x))) outl.Add(Tuple.Create(wt, outl.Count, c)); }
            else if (Ok(c)) outl.Add(Tuple.Create(wt, outl.Count, c));
        };
        if (ct != 0)
        {
            string ic = InitCap(w);
            if (ic != word && Ok(ic)) outl.Add(Tuple.Create(-1, -1, ic));
        }
        foreach (var r in rep)
        {
            string to = r[1].Replace('_', ' '), f = r[0];
            bool start = false, end = false;
            if (f.Length > 0 && f[0] == '^') { start = true; f = f.Substring(1); }
            if (f.EndsWith("$")) { end = true; f = f.Substring(0, f.Length - 1); }
            if (f.Length == 0) continue;
            if (start || end)
            {
                if (start && end) { if (w == f) add(to); }
                else if (start) { if (w.StartsWith(f, StringComparison.Ordinal)) add(to + w.Substring(f.Length)); }
                else if (w.EndsWith(f, StringComparison.Ordinal)) add(w.Substring(0, w.Length - f.Length) + to);
                continue;
            }
            int i = w.IndexOf(f, StringComparison.Ordinal);
            while (i >= 0) { add(w.Substring(0, i) + to + w.Substring(i + f.Length)); i = w.IndexOf(f, i + 1, StringComparison.Ordinal); }
        }
        wt = 1;
        foreach (var g in map) foreach (var a in g)
            {
                int i = w.IndexOf(a, StringComparison.Ordinal);
                while (i >= 0)
                {
                    foreach (var b in g) if (b != a) add(w.Substring(0, i) + b + w.Substring(i + a.Length));
                    i = w.IndexOf(a, i + 1, StringComparison.Ordinal);
                }
            }
        wt = 2;
        for (int i = 0; i + 1 < w.Length; i++) add(w.Substring(0, i) + w[i + 1] + w[i] + w.Substring(i + 2));
        var T = tryChars.Where(c => c.ToString() == Lo(c.ToString())).ToArray();
        wt = 3;
        for (int i = 0; i <= w.Length; i++) foreach (var c in T) add(w.Substring(0, i) + c + w.Substring(i));
        wt = 4;
        var groups = key.Split('|');
        for (int i = 0; i < w.Length; i++) foreach (var g in groups)
            {
                int k = g.IndexOf(w[i]);
                if (k < 0) continue;
                if (k > 0) add(w.Substring(0, i) + g[k - 1] + w.Substring(i + 1));
                if (k + 1 < g.Length) add(w.Substring(0, i) + g[k + 1] + w.Substring(i + 1));
            }
        wt = 5;
        for (int i = 0; i < w.Length; i++) add(w.Substring(0, i) + w.Substring(i + 1));
        wt = 6;
        for (int i = 0; i < w.Length; i++) foreach (var c in T) if (c != w[i]) add(w.Substring(0, i) + c + w.Substring(i + 1));
        wt = 7;
        for (int i = 2; i < w.Length - 1; i++) add(w.Substring(0, i) + " " + w.Substring(i));
        // Ойрын санал цөөн бол хоёр «хямд» засвар
        wt = 8;
        if (w.Length >= 3 && w.Length <= 12 && outl.Count(o => !o.Item3.Contains(" ") && Dist(w, o.Item3) <= 100) < 2)
            foreach (var a in Cheap(w, true)) foreach (var b in Cheap(a, false)) add(b);
        // Эрэмбэ: жинтэй засварын зай + эхний үсэг өөрчлөгдвөл торгууль − түгээмэл үгийн урамшуулал
        var scored = outl.Select(o =>
        {
            if (o.Item1 < 0) return Tuple.Create(-1000, o);
            int d = Dist(w, o.Item3);
            if (o.Item1 == 0 && d > 120) d = 120;
            if (o.Item3[0] != w[0]) d += 30;
            if (COMMON.Contains(o.Item3)) d -= 40;
            return Tuple.Create(d, o);
        }).ToList();
        return scored.OrderBy(x => x.Item1).ThenBy(x => x.Item2.Item1).ThenBy(x => x.Item2.Item2).Select(x => Tuple.Create(x.Item1, x.Item2.Item3)).ToList();
    }

    // Нэг хямд засвар (шалгалтгүй): хасах, эгшиг нэмэх, эгшиг↔эгшиг / ойролцоо авиа солих, байр солих
    // full=false (2 дахь шат): эгшиг нэмэхийн оронд зөвхөн үсэг давхарлана
    static List<string> Cheap(string w, bool full)
    {
        var r = new List<string>();
        for (int i = 0; i < w.Length; i++) r.Add(w.Substring(0, i) + w.Substring(i + 1));
        if (full) { for (int i = 0; i <= w.Length; i++) foreach (var c in SOFT) r.Add(w.Substring(0, i) + c + w.Substring(i)); }
        else for (int i = 0; i < w.Length; i++) r.Add(w.Substring(0, i) + w[i] + w.Substring(i));
        for (int i = 0; i < w.Length; i++)
        {
            char a = w[i];
            if (SOFT.IndexOf(a) >= 0) foreach (var c in SOFT) if (c != a) r.Add(w.Substring(0, i) + c + w.Substring(i + 1));
            foreach (var p in SIM)
            {
                char b = p[0] == a ? p[1] : p[1] == a ? p[0] : '\0';
                if (b != '\0' && !(SOFT.IndexOf(a) >= 0 && SOFT.IndexOf(b) >= 0)) r.Add(w.Substring(0, i) + b + w.Substring(i + 1));
            }
        }
        for (int i = 0; i + 1 < w.Length; i++) if (w[i] != w[i + 1]) r.Add(w.Substring(0, i) + w[i + 1] + w[i] + w.Substring(i + 2));
        return r;
    }

    // Жинтэй засварын зай (×100, бүхэл тоо)
    static int Cost1(string s, int k)
    {
        char c = s[k];
        if ((k > 0 && s[k - 1] == c) || (k + 1 < s.Length && s[k + 1] == c)) return 50;
        return SOFT.IndexOf(c) >= 0 ? 80 : 100;
    }
    int Sub(char a, char b)
    {
        foreach (var p in SIM) if ((p[0] == a && p[1] == b) || (p[0] == b && p[1] == a)) return 60;
        foreach (var g in key.Split('|')) { int i = g.IndexOf(a), j = g.IndexOf(b); if (i >= 0 && j >= 0 && Math.Abs(i - j) == 1) return 80; }
        return 100;
    }
    int Dist(string a, string b)
    {
        int n = a.Length, m = b.Length;
        var d = new int[n + 1, m + 1];
        for (int i = 1; i <= n; i++) d[i, 0] = d[i - 1, 0] + Cost1(a, i - 1);
        for (int j = 1; j <= m; j++) d[0, j] = d[0, j - 1] + Cost1(b, j - 1);
        for (int i = 1; i <= n; i++) for (int j = 1; j <= m; j++)
            {
                int v = Math.Min(Math.Min(d[i - 1, j] + Cost1(a, i - 1), d[i, j - 1] + Cost1(b, j - 1)),
                    d[i - 1, j - 1] + (a[i - 1] == b[j - 1] ? 0 : Sub(a[i - 1], b[j - 1])));
                if (i > 1 && j > 1 && a[i - 1] == b[j - 2] && a[i - 2] == b[j - 1] && a[i - 1] != a[i - 2]) v = Math.Min(v, d[i - 2, j - 2] + 70);
                d[i, j] = v;
            }
        return d[n, m];
    }

    public void AddWord(string w) { User.Add(w); User.Add(Lo(w)); }

    public class Token { public string Word; public int Start, End; }
    static readonly Regex TOK = new Regex("[А-Яа-яЁёӨөҮү]+(?:-[А-Яа-яЁёӨөҮү]+)*");
    static readonly Regex LATDIG = new Regex("[0-9A-Za-z]");
    static readonly Regex LATDIGUP = new Regex("[0-9A-Za-zА-ЯЁӨҮ]");

    public static List<Token> Tokenize(string text)
    {
        var o = new List<Token>();
        foreach (Match m in TOK.Matches(text))
        {
            int s = m.Index, e = s + m.Length;
            string before = s > 0 ? text[s - 1].ToString() : "", after = e < text.Length ? text[e].ToString() : "";
            if (LATDIG.IsMatch(before) || LATDIG.IsMatch(after)) continue;
            if (before == "-" && s >= 2 && LATDIGUP.IsMatch(text[s - 2].ToString())) continue;
            o.Add(new Token { Word = m.Value, Start = s, End = e });
        }
        return o;
    }
}

static class Program
{
    public static string AppDir { get { return Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location); } }
    public static string UserDictPath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"MongolBichig\userdict.txt"); } }

    public static string DictDir()
    {
        string d = Path.Combine(AppDir, "dict");
        if (File.Exists(Path.Combine(d, "mn_MN.dic"))) return d;
        // хөгжүүлэлт: repo-ийн third_party\mn_MN
        for (var p = new DirectoryInfo(AppDir); p != null; p = p.Parent)
        {
            d = Path.Combine(p.FullName, @"third_party\mn_MN");
            if (File.Exists(Path.Combine(d, "mn_MN.dic"))) return d;
        }
        throw new Exception("Зөв бичгийн толь (mn_MN.dic) олдсонгүй. Програмаа дахин суулгана уу.");
    }

    public static Speller Load()
    {
        string d = DictDir();
        var sp = new Speller(File.ReadAllText(Path.Combine(d, "mn_MN.aff"), Encoding.UTF8), File.ReadAllText(Path.Combine(d, "mn_MN.dic"), Encoding.UTF8));
        try
        {
            // Нэмэлт үгс (хэрэглэгчийн саналаар баталсан): суулгасан бол dict\extra-mn.txt, хөгжүүлэлтэд repo-ийн spell\extra-mn.txt
            string extra = Path.Combine(d, "extra-mn.txt");
            if (!File.Exists(extra)) extra = Path.GetFullPath(Path.Combine(d, @"..\..\spell\extra-mn.txt"));
            if (File.Exists(extra))
                foreach (var l in File.ReadAllLines(extra, Encoding.UTF8)) { var w = l.Trim(); if (w.Length > 0 && w[0] != '#') sp.AddWord(w); }
        }
        catch { }
        try
        {
            if (File.Exists(UserDictPath))
                foreach (var l in File.ReadAllLines(UserDictPath, Encoding.UTF8)) { var w = l.Trim(); if (w.Length > 0) sp.AddWord(w); }
        }
        catch { }
        // Автоматаар засахгүй зөв үгс: суулгасан бол програмын хавтсанд, хөгжүүлэлтэд dist\dict
        foreach (var n in new[] { "mongol-script.txt", "mongol-script-toli.txt" })
            try
            {
                string p = Path.Combine(AppDir, n);
                if (!File.Exists(p)) p = Path.GetFullPath(Path.Combine(AppDir, @"..\dict", n));
                if (!File.Exists(p)) continue;
                foreach (var l in File.ReadLines(p, Encoding.UTF8)) { int i = l.IndexOf('\t'); if (i > 0 && l[0] != '#') sp.Known.Add(l.Substring(0, i)); }
            }
            catch { }
        return sp;
    }

    public static void SaveUserWord(string w)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(UserDictPath));
        File.AppendAllText(UserDictPath, w + "\r\n", new UTF8Encoding(false));
    }

    [STAThread]
    static int Main(string[] args)
    {
        try
        {
            if (args.Length >= 3 && args[0] == "/batch")
            {
                var sp = Load();
                var sb = new StringBuilder();
                foreach (var l in File.ReadAllLines(args[1], Encoding.UTF8))
                {
                    if (l.Length == 0) continue;
                    bool ok = sp.Check(l);
                    sb.Append(l).Append('\t').Append(ok ? "1" : "0").Append('\t').Append(ok ? "" : string.Join("|", sp.Suggest(l))).Append('\t').Append(sp.AutoFix(l) ?? "").Append('\n');
                }
                File.WriteAllText(args[2], sb.ToString(), new UTF8Encoding(false));
                return 0;
            }
            if (args.Length >= 2 && args[0] == "/watch")
                return Underline.Run(int.Parse(args[1]));
            if (args.Length >= 3 && args[0] == "/suggest")
            {
                Underline.WriteSuggest(Load(), args[1], args[2]);
                return 0;
            }
            if (args.Length >= 1 && args[0].StartsWith("/lic-")) return Lic.Cli(args);
            if (args.Length >= 1 && (args[0] == "/daily" || args[0].StartsWith("/upd-"))) return Upd.Cli(args);
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            if (args.Length >= 1 && args[0] == "/license") { Application.Run(new LicenseForm()); return 0; }
            if (args.Length >= 2 && args[0] == "/review") { var rf = new ReviewForm(args[1]); Application.Run(rf); return rf.ExitCode; }
            if (args.Length < 2)
            {
                MessageBox.Show("Энэ програмыг Word/Excel-ийн «Зөв бичиг» товч дуудна.", SpellForm.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return 1;
            }
            string text = File.ReadAllText(args[0], Encoding.UTF8);
            var f = new SpellForm(text, args[1]);
            Application.Run(f);
            return f.ExitCode;
        }
        catch (Exception e)
        {
            MessageBox.Show(e.Message, SpellForm.Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }
}

// ------------------------------------------------------------------ Бичих явцад доогуур зурах
// Word-д монгол хэлний зөв бичгийн хэрэгсэл байхгүй тул өөрөө улаан долгион зурдаггүй, VBA-аас зурах арга ч
// байхгүй. Тиймээс Word-ын баримтын талбар (_WwG) дээр хулганы даралтыг нэвтрүүлдэг тунгалаг цонх тавьж,
// Word-ын object model-оор (AccessibleObjectFromWindow → Window) харагдаж буй хэсгийн алдаатай үгсийн
// байрлалыг (Window.GetPoint) авч зурна. Баримт, Undo, хадгалсан файлд юу ч нэмэгдэхгүй.
static class Underline
{
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
    [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] static extern int GetClassNameW(IntPtr h, StringBuilder s, int n);
    [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)] static extern IntPtr FindWindowExW(IntPtr p, IntPtr after, string cls, string title);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool IsWindow(IntPtr h);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern IntPtr SetWindowLongPtrW(IntPtr h, int i, IntPtr v);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint f);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool SetProcessDpiAwarenessContext(IntPtr v);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern uint GetDpiForWindow(IntPtr h);
    [System.Runtime.InteropServices.DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
    [System.Runtime.InteropServices.DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid, [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.IDispatch)] out object o);
    public struct RECT { public int L, T, R, B; }

    public static string OffFlag { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"MongolBichig\underline-off.txt"); } }
    public static string AfOffFlag { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"MongolBichig\autofix-off.txt"); } }

    // Бичих явцад засах: курсор үгийн төгсгөлд байсан (бичиж байсан) үгийн ард зай/цэг гарвал, AutoFix итгэлтэй
    // санал өгвөл солино. Хэрэглэгч Ctrl+Z-ээр буцаавал тэр үгийг толинд нэмж дахин засахгүй.
    static int lastC = -1, lastDocEnd, fixA = -1, fixTicks;
    static string fixFrom;
    static readonly List<int> seenC = new List<int>();   // тасралтгүй бичих явцад ажигласан курсорын байрлалууд
    static readonly HashSet<string> noFix = new HashSet<string>(StringComparer.Ordinal);

    static Speller sp;
    static readonly Dictionary<string, bool> cache = new Dictionary<string, bool>();
    static DateTime userDictTime;
    static System.Diagnostics.Process word;
    static Overlay ov;
    static IntPtr target, wwgCached;
    static dynamic winCached;
    static string lastKey;
    static float pxPerPt;
    static Ipc ipcWin;
    public static string LogPath, PngPath;   // тест: зурсан үгс (MB_UNDERLINE_LOG), Word + зураасны зураг (MB_UNDERLINE_PNG); фокусгүй ч шинэчилнэ

    public static int Run(int pid)
    {
        bool created;
        using (var mx = new Mutex(true, @"Local\MongolBichigUnderline_" + pid, out created))
        {
            if (!created) return 0;
            try { word = System.Diagnostics.Process.GetProcessById(pid); } catch { return 0; }
            try { if (!SetProcessDpiAwarenessContext(new IntPtr(-4))) SetProcessDPIAware(); } catch { try { SetProcessDPIAware(); } catch { } }
            LogPath = Environment.GetEnvironmentVariable("MB_UNDERLINE_LOG");
            PngPath = Environment.GetEnvironmentVariable("MB_UNDERLINE_PNG");
            sp = Program.Load();
            userDictTime = File.Exists(Program.UserDictPath) ? File.GetLastWriteTimeUtc(Program.UserDictPath) : DateTime.MinValue;
            ov = new Overlay();
            ipcWin = new Ipc(pid);
            var tm = new System.Windows.Forms.Timer { Interval = 400 };
            tm.Tick += delegate { Tick(); };
            tm.Start();
            Application.Run();
        }
        return 0;
    }

    static bool IsWordTop(IntPtr h)
    {
        if (h == IntPtr.Zero) return false;
        int p; GetWindowThreadProcessId(h, out p);
        if (p != word.Id) return false;
        var sb = new StringBuilder(64); GetClassNameW(h, sb, 64);
        return sb.ToString() == "OpusApp";
    }

    static bool Correct(string w)
    {
        bool ok;
        if (!cache.TryGetValue(w, out ok)) { ok = sp.Check(w); cache[w] = ok; }
        return ok;
    }

    static void ReloadUserDict()
    {
        try
        {
            if (!File.Exists(Program.UserDictPath)) return;
            var t = File.GetLastWriteTimeUtc(Program.UserDictPath);
            if (t == userDictTime) return;
            userDictTime = t;
            foreach (var l in File.ReadAllLines(Program.UserDictPath, Encoding.UTF8)) { var w = l.Trim(); if (w.Length > 0) sp.AddWord(w); }
            cache.Clear(); lastKey = null;
        }
        catch { }
    }

    static void Hide() { if (ov.Visible) ov.Hide(); lastKey = null; }
    static void Dbg(string s) { if (LogPath != null) try { File.AppendAllText(LogPath + ".dbg", DateTime.Now.ToString("HH:mm:ss.fff ") + s + "\r\n", new UTF8Encoding(false)); } catch { } }

    static void Tick()
    {
        word.Refresh();
        bool ulOn = !File.Exists(OffFlag), afOn = !File.Exists(AfOffFlag);
        if (word.HasExited || (!ulOn && !afOn)) { Application.Exit(); return; }
        if (!ulOn) Hide();
        ReloadUserDict();
        var fg = GetForegroundWindow();
        if (IsWordTop(fg)) target = fg;
        else if (LogPath != null) { word.Refresh(); if (IsWordTop(word.MainWindowHandle)) target = word.MainWindowHandle; }
        else if (fg == ov.Handle) { }
        else if (target != IntPtr.Zero && IsWindow(target) && ov.Visible) return;   // өөр програм идэвхтэй: зурсан хэвээр
        if (target == IntPtr.Zero || !IsWindow(target) || IsIconic(target) || !IsWindowVisible(target)) { Dbg("no target " + target); Hide(); return; }
        IntPtr wwf = FindWindowExW(target, IntPtr.Zero, "_WwF", null);
        IntPtr wwb = wwf == IntPtr.Zero ? IntPtr.Zero : FindWindowExW(wwf, IntPtr.Zero, "_WwB", null);
        IntPtr wwg = wwb == IntPtr.Zero ? IntPtr.Zero : FindWindowExW(wwb, IntPtr.Zero, "_WwG", null);
        if (wwg == IntPtr.Zero || !IsWindowVisible(wwg)) { Dbg("no _WwG wwf=" + wwf + " wwb=" + wwb + " wwg=" + wwg); Hide(); return; }
        RECT rc; GetWindowRect(wwg, out rc);
        try
        {
            if (wwg != wwgCached || winCached == null)
            {
                object o; var iid = new Guid("00020400-0000-0000-C000-000000000046");
                int hr = AccessibleObjectFromWindow(wwg, 0xFFFFFFF0, ref iid, out o);
                if (hr != 0 || o == null) { Dbg("AccessibleObjectFromWindow hr=" + hr); Hide(); return; }
                winCached = o; wwgCached = wwg;
            }
            if (afOn) AutoFixTick(winCached);
            if (ulOn) Scan(winCached, rc);
        }
        catch (Exception ex) { Dbg("scan: " + ex.GetType().Name + " " + ex.Message); winCached = null; }   // Word завгүй (RPC_E_CALL_REJECTED г.м.) — дараагийн удаа
    }

    static void AutoFixTick(dynamic win)
    {
        dynamic sel = win.Selection;
        if ((int)sel.StoryType != 1) { lastC = -1; return; }
        int c = (int)sel.Start;
        if ((int)sel.End != c) { lastC = -1; return; }
        dynamic doc = win.Document;
        if (fixA >= 0)
        {
            // засвар хийсний дараа ~10 сек: тэр байранд хуучин үг буцаж ирвэл (Ctrl+Z) — хэрэглэгч тэр үгийг хүсэж байна
            if (++fixTicks > 25) fixA = -1;
            else
            {
                string now = (string)doc.Range(fixA, fixA + fixFrom.Length).Text;
                if (now == fixFrom)
                {
                    noFix.Add(fixFrom); sp.AddWord(fixFrom); cache.Clear(); lastKey = null;
                    try { Program.SaveUserWord(fixFrom); userDictTime = File.GetLastWriteTimeUtc(Program.UserDictPath); } catch { }
                    Dbg("autofix undone: " + fixFrom);
                    fixA = -1;
                }
            }
        }
        int de = (int)doc.Content.End;
        int pc = lastC, pd = lastDocEnd;
        lastC = c; lastDocEnd = de;
        // зөвхөн бичсэн текст: курсорын урагшлалт = баримтын уртын өсөлт (сумаар явах, дарахыг алгасна)
        if (pc >= 0 && c == pc && de == pd) return;
        if (pc < 0 || c <= pc || c - pc > 40 || de - pd != c - pc) { seenC.Clear(); seenC.Add(c); return; }
        var seen = seenC.ToArray(); seenC.Add(c);
        int s0 = Math.Max(0, pc - 60);
        string t = (string)doc.Range(s0, c).Text ?? "";
        if (t.Length != c - s0) return;   // талбар г.м. — байрлал зөрнө
        var toks = Speller.Tokenize(t);
        bool any = false;
        // энэ хугацаанд дууссан үгс (төгсгөл нь өмнөх курсороос хойш, ард нь тусгаарлагч) — сүүлээс нь, байрлал хөдлөхгүй
        for (int i = toks.Count - 1; i >= 0; i--)
        {
            var k = toks[i];
            if (s0 + k.End >= c || s0 + k.End < pc) continue;
            char d = t[k.End];
            if (char.IsLetterOrDigit(d) || d == '-') continue;
            // Хуулж буулгасан үг бүтнээрээ нэг дор гарч ирдэг; гараар бичсэн үгийн ДУНД курсор ажиглагдсан байдаг.
            int ws = s0 + k.Start, we = s0 + k.End;
            if (!seen.Any(p => p > ws && p < we)) continue;
            if (TryFix(doc, s0 + k.Start, k.Word)) any = true;
        }
        if (any) { lastC = (int)win.Selection.Start; lastDocEnd = (int)doc.Content.End; seenC.Clear(); seenC.Add(lastC); }
    }

    static bool TryFix(dynamic doc, int a, string w)
    {
        if (noFix.Contains(w) || Correct(w)) return false;
        string f = sp.AutoFix(w);
        if (f == null) return false;
        dynamic r = doc.Range(a, a + w.Length);
        if ((string)r.Text != w) return false;
        r.Text = f;
        fixA = a; fixFrom = w; fixTicks = 0; lastKey = null;
        Dbg("autofix " + w + " -> " + f);
        if (LogPath != null) try { File.AppendAllText(LogPath + ".fix", w + "\t" + f + "\n", new UTF8Encoding(false)); } catch { }
        return true;
    }

    static dynamic PointRange(dynamic win, int x, int y)
    {
        try
        {
            dynamic r = win.RangeFromPoint(x, y);
            if (r != null && (int)r.StoryType == 1) return r;   // wdMainTextStory
        }
        catch { }
        return null;
    }

    static void Scan(dynamic win, RECT rc)
    {
        dynamic doc = win.Document;
        int docEnd = (int)doc.Content.End;
        dynamic sel = win.Selection;
        int selS = (int)sel.Start, selE = (int)sel.End, selStory = (int)sel.StoryType;
        // харагдаж буй хэсэг: дээд, доод талын цэгээс
        int s = -1, e = -1, cx = (rc.L + rc.R) / 2, h = rc.B - rc.T;
        dynamic top = null;
        for (int k = 0; k <= 8 && s < 0; k++) { var r = PointRange(win, cx, rc.T + 4 + k * h / 10); if (r != null) { s = (int)r.Start; top = r; } }
        for (int k = 0; k <= 8 && e < 0; k++) { var r = PointRange(win, cx, rc.B - 4 - k * h / 10); if (r != null) e = (int)r.End; }
        if (s < 0 || e < 0 || e < s) { int c = selStory == 1 ? selS : 0; s = c - 4000; e = c + 4000; }
        s = Math.Max(0, s - 300); e = Math.Min(docEnd, e + 600);
        if (e - s > 40000) e = s + 40000;
        string text = (string)doc.Range(s, e).Text ?? "";
        // гүйлгэлтийг дээд үгийн дэлгэц дээрх байрлалаар илрүүлнэ. ActivePane.Horizontal/VerticalPercentScrolled-ийг
        // БҮҮ уншаарай: курсор бичвэрийн хайрцагт байхад Word хэвтээ гүйлгэх зурвас гаргаж, цонх анивчдаг (_WwG хэмжээ өөрчлөгдөнө → дахин зурна → давтана).
        int al = 0, at = 0;
        if (top != null) try { int aw, ah; win.GetPoint(out al, out at, out aw, out ah, top); } catch { }
        string key = wwgCached.ToInt64() + "|" + rc.L + "," + rc.T + "," + rc.R + "," + rc.B + "|" + s + "|" + selS + "|" + al + "," + at + "|" + win.View.Zoom.Percentage + "|" + text.GetHashCode() + "|" + text.Length;
        if (key == lastKey && ov.Visible) return;
        var marks = new List<Rectangle>();
        pxPerPt = 0;
        var logw = LogPath != null ? new List<string>() : null;
        foreach (var t in Speller.Tokenize(text))
        {
            if (marks.Count >= 400) break;
            int a = s + t.Start, b = s + t.End;
            if (selStory == 1 && selS == selE && selS > a && selS <= b) continue;   // одоо бичиж буй үг (курсор дотор/төгсгөлд)
            if (Correct(t.Word)) continue;
            dynamic r = doc.Range(a, b);
            if ((string)r.Text != t.Word) continue;   // талбар (field) г.м.-ээс байрлал зөрвөл алгасна
            int l, tp, w, hh;
            win.GetPoint(out l, out tp, out w, out hh, r);
            if (w <= 0 || hh <= 0) continue;
            // догол мөрийн сүүлчийн мөрийн өндөрт «дараах зай» (SpaceAfter) орсон байдаг — хасна
            try
            {
                dynamic para = r.Paragraphs.Item(1);
                int pe = (int)para.Range.End;
                if ((int)doc.Range(pe - 1, pe - 1).Information(10) == (int)r.Information(10))
                {
                    if (pxPerPt == 0) { uint dpi = 96; try { dpi = GetDpiForWindow(wwgCached); } catch { } pxPerPt = dpi / 72f * (float)win.View.Zoom.Percentage / 100f; }
                    int sa = (int)Math.Round((float)para.SpaceAfter * pxPerPt);
                    if (sa > 0 && hh - sa >= 4) hh -= sa;
                }
            }
            catch { }
            var box = new Rectangle(l - rc.L, tp - rc.T, w, hh);
            if (box.Bottom < 0 || box.Top > rc.B - rc.T) continue;
            marks.Add(box);
            if (logw != null) logw.Add(t.Word);
        }
        lastKey = key;
        ov.Show(target, rc, marks);
        if (logw != null) try { File.WriteAllText(LogPath, string.Join("\n", logw), new UTF8Encoding(false)); } catch { }
        if (PngPath != null) try
        {
            using (var bmp = new Bitmap(rc.R - rc.L, rc.B - rc.T))
            {
                using (var g = Graphics.FromImage(bmp)) { var hdc = g.GetHdc(); PrintWindow(wwgCached, hdc, 2); g.ReleaseHdc(hdc); ov.PaintMarks(g); }
                bmp.Save(PngPath, System.Drawing.Imaging.ImageFormat.Png);
            }
        }
        catch { }
    }

    // "1"/"0" (зөв эсэх), дараа нь санал мөр бүрт
    public static void WriteSuggest(Speller s, string w, string outPath)
    {
        bool ok = s.Check(w);
        var sb = new StringBuilder(ok ? "1\n" : "0\n");
        if (!ok) foreach (var x in s.Suggest(w)) sb.Append(x).Append('\n');
        File.WriteAllText(outPath, sb.ToString(), new UTF8Encoding(false));
    }

    // Word (VBA) → WM_COPYDATA → санал. Хариуг файлд бичээд буцна (SendMessage синхрон тул VBA шууд уншина).
    class Ipc : NativeWindow
    {
        readonly int pid;
        public Ipc(int pid)
        {
            this.pid = pid;
            CreateHandle(new CreateParams { Caption = "MongolBichigSuggest_" + pid });
        }
        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)]
        struct COPYDATASTRUCT { public IntPtr dwData; public int cbData; public IntPtr lpData; }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x004A)
            {
                try
                {
                    var cds = (COPYDATASTRUCT)System.Runtime.InteropServices.Marshal.PtrToStructure(m.LParam, typeof(COPYDATASTRUCT));
                    string w = System.Runtime.InteropServices.Marshal.PtrToStringUni(cds.lpData, cds.cbData / 2).Trim();
                    long cmd = cds.dwData.ToInt64();
                    if (cmd == 1 && w.Length > 0) WriteSuggest(sp, w, Path.Combine(Path.GetTempPath(), "mb-sugg-" + pid + ".txt"));
                    else if (cmd == 2 && w.Length > 0)
                    {
                        Program.SaveUserWord(w); sp.AddWord(w); cache.Clear(); lastKey = null;
                        userDictTime = File.GetLastWriteTimeUtc(Program.UserDictPath);
                    }
                    m.Result = new IntPtr(1);
                }
                catch { m.Result = IntPtr.Zero; }
                return;
            }
            base.WndProc(ref m);
        }
    }

    class Overlay : Form
    {
        List<Rectangle> marks = new List<Rectangle>();
        IntPtr owner;
        RECT last;
        public Overlay()
        {
            FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; StartPosition = FormStartPosition.Manual;
            BackColor = Color.Magenta; TransparencyKey = Color.Magenta; DoubleBuffered = true;
            Text = "Монгол бичиг — доогуур зураас";
            var _ = Handle;
        }
        protected override CreateParams CreateParams
        {
            get { var cp = base.CreateParams; cp.ExStyle |= 0x80000 | 0x20 | 0x8000000 | 0x80; return cp; }   // LAYERED|TRANSPARENT|NOACTIVATE|TOOLWINDOW
        }
        protected override bool ShowWithoutActivation { get { return true; } }
        public void Show(IntPtr own, RECT rc, List<Rectangle> m)
        {
            if (own != owner) { SetWindowLongPtrW(Handle, -8, own); owner = own; }   // GWLP_HWNDPARENT: Word-ын дээр, бусад програмын доор
            marks = m;
            // байрлал өөрчлөгдөөгүй бол цонхыг хөдөлгөхгүй (хөдөлгөх бүрт Windows доорх Word руу хуурамч хулганы хөдөлгөөн илгээдэг)
            if (!Visible || rc.L != last.L || rc.T != last.T || rc.R != last.R || rc.B != last.B)
                SetWindowPos(Handle, IntPtr.Zero, rc.L, rc.T, rc.R - rc.L, rc.B - rc.T, 0x0010 | 0x0004 | 0x0040);   // NOACTIVATE|NOZORDER|SHOWWINDOW
            last = rc;
            if (!Visible) Visible = true;
            Invalidate();
        }
        protected override void OnPaint(PaintEventArgs pe) { PaintMarks(pe.Graphics); }
        public void PaintMarks(Graphics g)
        {
            float sc = g.DpiX / 96f;
            int amp = Math.Max(1, (int)Math.Round(1.5 * sc)), step = Math.Max(2, (int)Math.Round(2 * sc));
            using (var pen = new Pen(Color.FromArgb(230, 0, 0), Math.Max(1f, (float)Math.Floor(sc))))
                foreach (var b in marks)
                {
                    int y = b.Bottom - amp - 1;
                    var pts = new List<Point>();
                    bool up = true;
                    for (int x = b.Left; x <= b.Right; x += step, up = !up) pts.Add(new Point(x, up ? y - amp : y + amp));
                    if (pts.Count >= 2) g.DrawLines(pen, pts.ToArray());
                }
        }
    }
}

class SpellForm : Form
{
    public const string Title = "Монгол бичиг — зөв бичиг";
    public int ExitCode = 1;

    class Item { public string Word; public int Count, Pos; public string Repl; public bool Added; public List<string> Sugg; }

    readonly string text, outPath;
    Speller sp;
    readonly List<Item> items = new List<Item>();

    readonly ListView list;
    readonly RichTextBox ctx;
    readonly ListBox sugg;
    readonly TextBox repl;
    readonly CheckBox learn;
    readonly Button bReplace, bSkip, bAdd, bApply, bCancel;
    readonly Label status, head;
    static readonly Color Navy = Color.FromArgb(31, 42, 92);

    public SpellForm(string text, string outPath)
    {
        this.text = text; this.outPath = outPath;
        Text = Title;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9.5f);
        ClientSize = new Size(820, 500);
        MinimumSize = new Size(700, 420);
        BackColor = Color.White;
        KeyPreview = true;

        var band = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = Navy };
        head = new Label { Text = "Зөв бичиг шалгаж байна…", ForeColor = Color.White, Font = new Font("Segoe UI Semibold", 12f), AutoSize = true, Location = new Point(14, 11) };
        band.Controls.Add(head);
        Controls.Add(band);

        learn = new CheckBox { Name = "learn", Text = "Засварыг автомат засварт нэмэх (дараа бичихэд өөрөө засна)", Checked = true, AutoSize = true, Location = new Point(14, 428), ForeColor = Color.FromArgb(40, 44, 60), Anchor = AnchorStyles.Bottom | AnchorStyles.Left };
        Controls.Add(learn);
        list = new ListView { Name = "words", View = View.Details, FullRowSelect = true, HideSelection = false, MultiSelect = false, Location = new Point(14, 60), Size = new Size(300, 358), Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left };
        list.Columns.Add("Алдаатай үг", 130);
        list.Columns.Add("Тоо", 44, HorizontalAlignment.Right);
        list.Columns.Add("Засвар", 120);
        list.SelectedIndexChanged += (s, e) => ShowItem();
        Controls.Add(list);

        int x = 330;
        Controls.Add(new Label { Text = "Өгүүлбэр:", AutoSize = true, Location = new Point(x, 60), ForeColor = Color.FromArgb(91, 97, 120) });
        ctx = new RichTextBox { Name = "context", ReadOnly = true, BorderStyle = BorderStyle.FixedSingle, BackColor = Color.FromArgb(248, 249, 252), Location = new Point(x, 80), Size = new Size(476, 92), Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right, Font = new Font("Segoe UI", 10.5f), ScrollBars = RichTextBoxScrollBars.Vertical };
        Controls.Add(ctx);

        Controls.Add(new Label { Text = "Санал:", AutoSize = true, Location = new Point(x, 182), ForeColor = Color.FromArgb(91, 97, 120) });
        sugg = new ListBox { Name = "suggestions", Location = new Point(x, 202), Size = new Size(300, 170), Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left, Font = new Font("Segoe UI", 10.5f), IntegralHeight = false };
        sugg.SelectedIndexChanged += (s, e) => { if (sugg.SelectedItem != null) repl.Text = (string)sugg.SelectedItem; };
        sugg.DoubleClick += (s, e) => DoReplace();
        Controls.Add(sugg);

        Controls.Add(new Label { Text = "Солих үг:", AutoSize = true, Location = new Point(x, 380), ForeColor = Color.FromArgb(91, 97, 120), Anchor = AnchorStyles.Bottom | AnchorStyles.Left });
        repl = new TextBox { Name = "replacement", Location = new Point(x, 400), Size = new Size(300, 28), Anchor = AnchorStyles.Bottom | AnchorStyles.Left, Font = new Font("Segoe UI", 10.5f) };
        repl.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; DoReplace(); } };
        Controls.Add(repl);

        int bx = 646;
        bReplace = Btn("Солих", bx, 202, true); bReplace.Click += (s, e) => DoReplace(); bReplace.Name = "replace";
        bSkip = Btn("Алгасах", bx, 244, false); bSkip.Click += (s, e) => DoSkip(); bSkip.Name = "skip";
        bAdd = Btn("Толинд нэмэх", bx, 286, false); bAdd.Click += (s, e) => DoAdd(); bAdd.Name = "adddict";
        foreach (var b in new[] { bReplace, bSkip, bAdd }) b.Anchor = AnchorStyles.Top | AnchorStyles.Right;

        status = new Label { Text = "", AutoSize = false, Location = new Point(14, 456), Size = new Size(440, 30), ForeColor = Color.FromArgb(91, 97, 120), Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right, TextAlign = ContentAlignment.MiddleLeft };
        Controls.Add(status);
        bApply = Btn("Хэрэглэх", 562, 452, true); bApply.Click += (s, e) => DoApply(); bApply.Name = "apply";
        bCancel = Btn("Болих", 694, 452, false); bCancel.Click += (s, e) => Close(); bCancel.Name = "cancel";
        bApply.Anchor = bCancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
        bApply.Size = bCancel.Size = new Size(124, 36);
        CancelButton = bCancel;
        SetEnabled(false);

#if AUTOTEST
        // Тестийн хувилбар (tools/spell-office-test.ps1): цонх дэлгэцнээс гадуур, хэрэглэгчийн фокус авахгүй
        StartPosition = FormStartPosition.Manual; Location = new Point(-4000, -4000); ShowInTaskbar = false;
        Shown += (s, e) => StartCheck();
#else
        Shown += (s, e) => { TopMost = true; Activate(); TopMost = false; StartCheck(); };
#endif
    }

#if AUTOTEST
    // %TEMP%\mb-spell-autotest.txt мөр бүр: replace | skip | custom<TAB>үг — одоогийн үгэнд дарааллаар хийнэ.
    // Үр дүн: mb-spell-autotest.log (үгс, санал), .png (цонхны зураг), дараа нь «Хэрэглэх».
    void AutoTest()
    {
        string tmp = Path.GetTempPath();
        string f = Path.Combine(tmp, "mb-spell-autotest.txt");
        if (!File.Exists(f)) return;
        var log = new StringBuilder();
        foreach (ListViewItem li in list.Items) log.Append("word\t").Append(li.Text).Append('\n');
        foreach (var l in File.ReadAllLines(f, Encoding.UTF8))
        {
            var it = Cur;
            if (it == null || l.Length == 0) break;
            log.Append("sugg\t").Append(it.Word).Append('\t').Append(string.Join("|", it.Sugg ?? new List<string>())).Append('\n');
            var p = l.Split('\t');
            if (p[0] == "custom") repl.Text = p[1];
            if (p[0] == "skip") DoSkip(); else DoReplace();
        }
        Application.DoEvents();
        using (var bmp = new Bitmap(Width, Height)) { DrawToBitmap(bmp, new Rectangle(Point.Empty, Size)); bmp.Save(Path.Combine(tmp, "mb-spell-autotest.png")); }
        File.WriteAllText(Path.Combine(tmp, "mb-spell-autotest.log"), log.ToString(), new UTF8Encoding(false));
        DoApply();
    }
#endif

    Button Btn(string t, int x, int y, bool primary)
    {
        var b = new Button { Text = t, Location = new Point(x, y), Size = new Size(160, 36) };
        if (primary) { b.BackColor = Navy; b.ForeColor = Color.White; b.FlatStyle = FlatStyle.Flat; b.FlatAppearance.BorderColor = Navy; }
        else b.FlatStyle = FlatStyle.System;
        Controls.Add(b);
        return b;
    }

    void SetEnabled(bool on)
    {
        foreach (Control c in new Control[] { list, sugg, repl, bReplace, bSkip, bAdd, bApply, learn }) c.Enabled = on;
    }

    void StartCheck()
    {
        status.Text = "Толь ачаалж байна…";
        var th = new Thread(() =>
        {
            try
            {
                var s = Program.Load();
                var found = new Dictionary<string, Item>(StringComparer.Ordinal);
                var order = new List<Item>();
                foreach (var t in Speller.Tokenize(text))
                {
                    Item it;
                    if (found.TryGetValue(t.Word, out it)) { it.Count++; continue; }
                    if (s.Check(t.Word)) { found[t.Word] = new Item { Word = t.Word, Count = 1, Pos = -1 }; continue; }
                    it = new Item { Word = t.Word, Count = 1, Pos = t.Start };
                    found[t.Word] = it; order.Add(it);
                }
                BeginInvoke((Action)(() => Loaded(s, order)));
            }
            catch (Exception ex)
            {
                BeginInvoke((Action)(() => { MessageBox.Show(this, ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error); Close(); }));
            }
        });
        th.IsBackground = true;
        th.Start();
    }

    void Loaded(Speller s, List<Item> found)
    {
        sp = s;
        items.AddRange(found);
        if (items.Count == 0)
        {
            MessageBox.Show(this, "Зөв бичгийн алдаа олдсонгүй.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            ExitCode = 2;
            Close();
            return;
        }
        head.Text = "Алдаатай байж болох " + items.Count + " үг";
        foreach (var it in items)
        {
            var li = new ListViewItem(new[] { it.Word, it.Count.ToString(), "" }) { Tag = it };
            list.Items.Add(li);
        }
        SetEnabled(true);
        status.Text = "Засвараа сонгоод «Хэрэглэх» дарна уу. Сонгоогүй үг өөрчлөгдөхгүй.";
        list.Items[0].Selected = true;
        list.Focus();
#if AUTOTEST
        BeginInvoke((Action)AutoTest);
#endif
    }

    Item Cur { get { return list.SelectedItems.Count > 0 ? (Item)list.SelectedItems[0].Tag : null; } }

    void ShowItem()
    {
        var it = Cur;
        if (it == null) return;
        // Өгүүлбэр: үг орсон мөр (≈ 220 тэмдэгт)
        int a = it.Pos, b = it.Pos + it.Word.Length;
        int ls = a, le = b;
        while (ls > 0 && "\r\n\v\a\f".IndexOf(text[ls - 1]) < 0 && a - ls < 110) ls--;
        while (le < text.Length && "\r\n\v\a\f".IndexOf(text[le]) < 0 && le - b < 110) le++;
        string pre = (ls > 0 && "\r\n\v\a\f".IndexOf(text[ls - 1]) < 0 ? "…" : "") + text.Substring(ls, a - ls);
        string post = text.Substring(b, le - b) + (le < text.Length && "\r\n\v\a\f".IndexOf(text[le]) < 0 ? "…" : "");
        ctx.Clear();
        ctx.SelectionColor = Color.FromArgb(40, 44, 60);
        ctx.AppendText(pre);
        ctx.SelectionColor = Color.FromArgb(200, 30, 30);
        ctx.SelectionFont = new Font(ctx.Font, FontStyle.Bold | FontStyle.Underline);
        ctx.AppendText(it.Word);
        ctx.SelectionColor = Color.FromArgb(40, 44, 60);
        ctx.SelectionFont = ctx.Font;
        ctx.AppendText(post);

        if (it.Sugg == null) it.Sugg = sp.Suggest(it.Word);
        sugg.BeginUpdate();
        sugg.Items.Clear();
        foreach (var x in it.Sugg) sugg.Items.Add(x);
        sugg.EndUpdate();
        if (it.Repl != null) repl.Text = it.Repl;
        else if (sugg.Items.Count > 0) sugg.SelectedIndex = 0;
        else repl.Text = it.Word;
        if (sugg.Items.Count == 0) status.Text = "Санал олдсонгүй — «Солих үг»-д зөвийг нь бичиж болно.";
        else status.Text = "Засвараа сонгоод «Хэрэглэх» дарна уу. Сонгоогүй үг өөрчлөгдөхгүй.";
    }

    void Next()
    {
        int i = list.SelectedIndices.Count > 0 ? list.SelectedIndices[0] : -1;
        for (int k = i + 1; k < list.Items.Count; k++)
        {
            var it = (Item)list.Items[k].Tag;
            if (it.Repl == null && !it.Added) { list.Items[k].Selected = true; list.Items[k].EnsureVisible(); return; }
        }
        bApply.Focus();
        status.Text = "Бүх үгийг харлаа. «Хэрэглэх» дарж засварыг баримтад оруулна.";
    }

    void Mark(int idx, string text, Color c)
    {
        var li = list.Items[idx];
        li.SubItems[2].Text = text;
        li.ForeColor = c;
    }

    void DoReplace()
    {
        var it = Cur; if (it == null) return;
        string r = repl.Text.Trim();
        if (r.Length == 0 || r == it.Word) { DoSkip(); return; }
        if (r.IndexOf('\t') >= 0 || r.IndexOf('\n') >= 0) return;
        it.Repl = r; it.Added = false;
        Mark(list.SelectedIndices[0], "→ " + r, Color.FromArgb(29, 122, 70));
        Next();
    }

    void DoSkip()
    {
        var it = Cur; if (it == null) return;
        it.Repl = null;
        Mark(list.SelectedIndices[0], "алгассан", Color.FromArgb(120, 120, 120));
        Next();
    }

    void DoAdd()
    {
        var it = Cur; if (it == null) return;
        try { Program.SaveUserWord(it.Word); } catch (Exception ex) { MessageBox.Show(this, ex.Message, Title); return; }
        sp.AddWord(it.Word);
        it.Added = true; it.Repl = null;
        Mark(list.SelectedIndices[0], "толинд нэмсэн", Color.FromArgb(31, 42, 92));
        Next();
    }

    void DoApply()
    {
        var sb = new StringBuilder();
        int n = 0;
        foreach (var it in items) if (it.Repl != null) { sb.Append(it.Word).Append('\t').Append(it.Repl).Append(learn.Checked ? "\t1" : "").Append("\r\n"); n++; }
        File.WriteAllText(outPath, sb.ToString(), new UTF8Encoding(false));
        ExitCode = 0;
        Close();
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData == (Keys.Alt | Keys.S)) { DoReplace(); return true; }
        return base.ProcessCmdKey(ref msg, keyData);
    }
}
