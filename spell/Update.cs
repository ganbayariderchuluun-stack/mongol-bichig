// Монгол бичиг — автомат шинэчлэл (MongolSpell.exe-ийн хэсэг).
//   MongolSpell.exe /daily      — Word/Excel эхлэхэд (VBA MB_AutoRefresh) өдөрт нэг удаа, далд:
//                                 онлайн лицензийг шинэчилнэ, шинэ хувилбар байвал татаж, Word, Excel хоёулаа
//                                 хаагдахыг хүлээгээд суулгагчийг «/update» горимоор ажиллуулна.
//   MongolSpell.exe /upd-check <out>  — тест: манифест шалгаад үр дүнг бичнэ (татахгүй)
// Манифест (update.json, tools/release.js үүсгэнэ): {"payload": b64u("MBUPD|хувилбар|url|sha256|хэмжээ|тайлбар"), "sig": b64u(r||s)}
// Гарын үсэг нь ҮНДСЭН (офлайн, борлуулагчийн компьютерт л байдаг) түлхүүрээр — сервер, GitHub эвдэрсэн ч
// хуурамч суулгагч ажиллуулахгүй. Татсан файлын хэмжээ, SHA256 манифесттэй таарах ёстой.
// Манифестын хаяг: product.json updateManifest (тест: MB_UPDATE_URL орчны хувьсагч).
using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

static class Upd
{
    public static string ManifestUrl
    {
        get { var e = Environment.GetEnvironmentVariable("MB_UPDATE_URL"); return string.IsNullOrEmpty(e) ? SpellProduct.UpdateManifest : e; }
    }
    public static string Dir { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"MongolBichig\update"); } }
    static string PendingFile { get { return Path.Combine(Dir, "pending.txt"); } }

    public class Rel { public string V = "", Url = "", Sha = "", Notes = ""; public long Size; }

    // "1.2.10" > "1.2.9"
    public static int Cmp(string a, string b)
    {
        var x = (a ?? "").Split('.'); var y = (b ?? "").Split('.');
        for (int i = 0; i < Math.Max(x.Length, y.Length); i++)
        {
            int p = 0, q = 0;
            if (i < x.Length) int.TryParse(x[i], out p);
            if (i < y.Length) int.TryParse(y[i], out q);
            if (p != q) return p < q ? -1 : 1;
        }
        return 0;
    }

    static void Log(string s)
    {
        try { Directory.CreateDirectory(Dir); File.AppendAllText(Path.Combine(Dir, "update.log"), DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss ") + s + "\r\n", new UTF8Encoding(false)); } catch { }
    }

    static HttpWebRequest Req(string url)
    {
        try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { }   // TLS 1.2
        var req = (HttpWebRequest)WebRequest.Create(url);
        req.UserAgent = "MongolBichig/" + SpellProduct.Version;
        req.Timeout = 20000; req.ReadWriteTimeout = 60000;
        req.AllowAutoRedirect = true;   // GitHub releases → objects.githubusercontent.com
        return req;
    }

    // net = false бол сүлжээний алдаа (маргааш биш, дараагийн удаа дахин оролдоно)
    public static Rel Fetch(out bool net, out string err)
    {
        net = true; err = "";
        string url = ManifestUrl;
        if (string.IsNullOrEmpty(url)) { err = "manifest url алга"; return null; }
        string text;
        try
        {
            using (var resp = (HttpWebResponse)Req(url).GetResponse())
            using (var rd = new StreamReader(resp.GetResponseStream(), Encoding.UTF8)) text = rd.ReadToEnd();
        }
        catch (WebException we)
        {
            var hr = we.Response as HttpWebResponse;
            if (hr != null && (int)hr.StatusCode == 404) { err = "manifest 404 (хувилбар гаргаагүй)"; return null; }
            net = false; err = "сүлжээ: " + we.Message; return null;
        }
        catch (Exception e) { net = false; err = "сүлжээ: " + e.Message; return null; }
        return ParseManifest(text, out err);
    }

    public static Rel ParseManifest(string text, out string err)
    {
        err = "";
        try
        {
            var j = new JavaScriptSerializer().Deserialize<System.Collections.Generic.Dictionary<string, object>>(text);
            byte[] pay = Lic.B64u(Convert.ToString(j["payload"])), sig = Lic.B64u(Convert.ToString(j["sig"]));
            if (sig.Length != 64 || !Lic.Ecdsa(SpellProduct.MasterX, SpellProduct.MasterY, pay, sig)) { err = "гарын үсэг буруу"; return null; }
            var f = Encoding.UTF8.GetString(pay).Split(new[] { '|' }, 6);
            if (f.Length < 5 || f[0] != "MBUPD") { err = "манифестын хэлбэр буруу"; return null; }
            var r = new Rel { V = f[1], Url = f[2], Sha = f[3].ToLowerInvariant(), Size = long.Parse(f[4]), Notes = f.Length > 5 ? f[5] : "" };
            if (!r.Url.StartsWith("https://", StringComparison.OrdinalIgnoreCase) && Environment.GetEnvironmentVariable("MB_UPDATE_URL") == null) { err = "https биш"; return null; }
            if (r.Sha.Length != 64) { err = "sha256 буруу"; return null; }
            return r;
        }
        catch (Exception e) { err = "манифест: " + e.Message; return null; }
    }

    static string Sha256File(string path)
    {
        using (var sha = SHA256.Create())
        using (var s = File.OpenRead(path)) return string.Concat(sha.ComputeHash(s).Select(b => b.ToString("x2")));
    }

    // Татаж бэлэн болгосон шинэ хувилбар (файл нь бүтэн, одоогийнхоос шинэ) — үгүй бол null
    public static Rel Pending(out string file)
    {
        file = null;
        try
        {
            if (!File.Exists(PendingFile)) return null;
            var f = File.ReadAllText(PendingFile, Encoding.UTF8).Trim().Split('|');
            var r = new Rel { V = f[0], Sha = f[1] };
            file = Path.Combine(Dir, f[2]);
            if (Cmp(r.V, SpellProduct.Version) <= 0 || !File.Exists(file) || Sha256File(file) != r.Sha) { file = null; return null; }
            return r;
        }
        catch { file = null; return null; }
    }

    // Хуучирсан (суусан) эсвэл гэмтсэн татаалтыг цэвэрлэнэ
    static void Cleanup()
    {
        string file;
        if (Pending(out file) != null) return;
        try { foreach (var x in Directory.GetFiles(Dir, "MongolBichig-Setup-*")) File.Delete(x); File.Delete(PendingFile); } catch { }
    }

    static bool Download(Rel r, out string err)
    {
        err = "";
        Directory.CreateDirectory(Dir);
        string name = "MongolBichig-Setup-" + new string(r.V.Where(c => char.IsDigit(c) || c == '.').ToArray()) + ".exe";
        string dest = Path.Combine(Dir, name), tmp = dest + ".part";
        try
        {
            using (var resp = Req(r.Url).GetResponse())
            using (var s = resp.GetResponseStream())
            using (var o = File.Create(tmp))
            {
                var buf = new byte[81920]; long total = 0; int n;
                while ((n = s.Read(buf, 0, buf.Length)) > 0)
                {
                    total += n;
                    if (total > r.Size) throw new Exception("файл хэтэрхий том");
                    o.Write(buf, 0, n);
                }
            }
            if (new FileInfo(tmp).Length != r.Size) throw new Exception("хэмжээ таарахгүй");
            if (Sha256File(tmp) != r.Sha) throw new Exception("SHA256 таарахгүй");
            if (File.Exists(dest)) File.Delete(dest);
            File.Move(tmp, dest);
            File.WriteAllText(PendingFile, r.V + "|" + r.Sha + "|" + name, new UTF8Encoding(false));
            return true;
        }
        catch (Exception e) { err = e.Message; try { File.Delete(tmp); } catch { } return false; }
    }

    // Тест: MB_UPDATE_WAITFOR="нэр1,нэр2" — хүлээх процессуудын нэр (анхдагч WINWORD, EXCEL)
    static bool OfficeRunning()
    {
        var w = Environment.GetEnvironmentVariable("MB_UPDATE_WAITFOR");
        var names = string.IsNullOrEmpty(w) ? new[] { "WINWORD", "EXCEL" } : w.Split(',');
        return names.Any(n => Process.GetProcessesByName(n.Trim()).Length > 0);
    }

    public static int Daily()
    {
        bool own;
        using (var m = new Mutex(true, @"Local\MongolBichigDaily", out own))
        {
            if (!own) return 0;   // өөр /daily ажиллаж (хүлээж) байна
            bool netOk = true;
            string e;
            if (Lic.Refresh(out e) == 2) { netOk = false; Log("лиценз шинэчлэх: " + e); }

            Cleanup();
            string file;
            var pend = Pending(out file);
            if (!string.IsNullOrEmpty(ManifestUrl))
            {
                bool net;
                var rel = Fetch(out net, out e);
                if (!net) netOk = false;
                if (rel == null) Log("манифест: " + e);
                else if (Cmp(rel.V, SpellProduct.Version) > 0 && (pend == null || Cmp(rel.V, pend.V) > 0))
                {
                    Log("шинэ хувилбар " + rel.V + " татаж байна: " + rel.Url);
                    if (Download(rel, out e)) { Log("татлаа, шалгалт зөв"); pend = Pending(out file); }
                    else { Log("татаж чадсангүй: " + e); netOk = false; }
                }
            }
            if (netOk) Lic.Set("Daily", DateTime.Today.ToString("yyyy-MM-dd"));
            if (pend == null) return 0;

            // Word, Excel хоёулаа хаагдахыг хүлээнэ (10 сек дараалан нээлттэй програм байхгүй)
            Log(pend.V + ": Word, Excel хаагдахыг хүлээж байна");
            int quiet = 0;
            while (quiet < 2)
            {
                Thread.Sleep(5000);
                quiet = OfficeRunning() ? 0 : quiet + 1;
            }
            if (!File.Exists(file) || Sha256File(file) != pend.Sha) { Log("татсан файл өөрчлөгдсөн — болиулав"); return 1; }
            Log(pend.V + " суулгаж байна");
            // Суулгагч MongolSpell процессуудыг хаадаг тул эхлүүлээд шууд гарна
            Process.Start(new ProcessStartInfo(file, "/update") { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = Dir });
            return 0;
        }
    }

    public static int Cli(string[] a)
    {
        switch (a[0])
        {
            case "/daily": return Daily();
            case "/upd-check":
                {
                    bool net; string e;
                    var r = Fetch(out net, out e);
                    string pf; var p = Pending(out pf);
                    File.WriteAllText(a[1], "current=" + SpellProduct.Version + "\nurl=" + ManifestUrl + "\nnet=" + net + "\nerr=" + e +
                        "\nlatest=" + (r == null ? "" : r.V) + "\nnewer=" + (r != null && Cmp(r.V, SpellProduct.Version) > 0) +
                        "\npending=" + (p == null ? "" : p.V) + "\n", new UTF8Encoding(false));
                    return 0;
                }
        }
        return 1;
    }
}
