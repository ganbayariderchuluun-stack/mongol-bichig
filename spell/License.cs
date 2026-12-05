// Монгол бичиг — лиценз (MongolSpell.exe-ийн хэсэг).
//   MongolSpell.exe /license                 — «Лиценз» цонх: Gmail-ээр идэвхжүүлэх, шинэчлэх, түлхүүр оруулах
//   MongolSpell.exe /lic-refresh             — далд: онлайн түлхүүрийг серверээс шинэчилнэ (/daily ч дууддаг — Update.cs)
//   MongolSpell.exe /lic-info <out>          — тест: төхөөрөмжийн код, төлөв (UTF-8 мөрүүд)
//   MongolSpell.exe /lic-code <имэйл> <out>  — тест/тусламж: код илгээх
//   MongolSpell.exe /lic-activate <имэйл> <код> <out>
// Түлхүүр %APPDATA%\MongolBichig\license.txt-ийн «Key=» мөрөнд (VBA ижил файлыг уншина):
//   MB1 = офлайн (keygen.js, үндсэн түлхүүр), MB2 = онлайн (сервер, энэ компьютерт уясан, «хүчинтэй» огноо хүртэл офлайн ажиллана).
// Серверийн хаяг: product.json licenseServer (тест: MB_LICENSE_SERVER орчны хувьсагч).
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

static class Lic
{
    public static string CfgPath { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"MongolBichig\license.txt"); } }
    public static string Server
    {
        get
        {
            var e = Environment.GetEnvironmentVariable("MB_LICENSE_SERVER");
            return (string.IsNullOrEmpty(e) ? SpellProduct.LicenseServer : e).TrimEnd('/');
        }
    }

    // ---------------------------------------------------------------- license.txt («нэр=утга» мөрүүд)
    public static string Get(string k)
    {
        try
        {
            if (!File.Exists(CfgPath)) return "";
            string v = "";
            foreach (var l in File.ReadAllLines(CfgPath, Encoding.UTF8)) { int p = l.IndexOf('='); if (p > 0 && l.Substring(0, p) == k) v = l.Substring(p + 1).Trim(); }
            return v;
        }
        catch { return ""; }
    }
    public static void Set(params string[] kv)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(CfgPath));
        var lines = File.Exists(CfgPath) ? File.ReadAllLines(CfgPath, Encoding.UTF8).ToList() : new List<string>();
        for (int i = 0; i < kv.Length; i += 2)
        {
            string k = kv[i], v = kv[i + 1];
            lines.RemoveAll(l => l.Length == 0 || l.StartsWith(k + "="));
            if (!string.IsNullOrEmpty(v)) lines.Add(k + "=" + v);
        }
        File.WriteAllText(CfgPath, string.Join("\r\n", lines) + "\r\n", new UTF8Encoding(false));
    }

    // ---------------------------------------------------------------- компьютерийн код (VBA MB_DeviceId-тай ижил)
    [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
    static extern bool GetVolumeInformationW(string root, StringBuilder name, int nameLen, out uint serial, out uint maxComp, out uint flags, StringBuilder fs, int fsLen);
    public static string DeviceId()
    {
        string drive = (Environment.GetEnvironmentVariable("SystemDrive") ?? "C:") + "\\";
        uint serial = 0, a, b;
        GetVolumeInformationW(drive, null, 0, out serial, out a, out b, null, 0);
        string pc = new string((Environment.GetEnvironmentVariable("COMPUTERNAME") ?? "").ToUpperInvariant().Where(c => (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_').ToArray());
        using (var sha = SHA256.Create())
        {
            var h = sha.ComputeHash(Encoding.ASCII.GetBytes("MBDEV|" + serial + "|" + pc));
            return BitConverter.ToString(h, 0, 8).Replace("-", "");
        }
    }
    public static string DeviceName() { return Environment.MachineName; }

    // ---------------------------------------------------------------- гарын үсэг
    internal static byte[] B64u(string s) { s = s.Replace('-', '+').Replace('_', '/'); while (s.Length % 4 != 0) s += "="; return Convert.FromBase64String(s); }
    internal static bool Ecdsa(string x, string y, byte[] data, byte[] sig)
    {
        var blob = new List<byte>();
        blob.AddRange(BitConverter.GetBytes(0x31534345));   // ECS1 (P-256 public)
        blob.AddRange(BitConverter.GetBytes(32));
        blob.AddRange(B64u(x)); blob.AddRange(B64u(y));
        using (var k = CngKey.Import(blob.ToArray(), CngKeyBlobFormat.EccPublicBlob))
        using (var e = new ECDsaCng(k)) { e.HashAlgorithm = CngAlgorithm.Sha256; return e.VerifyData(data, sig); }
    }

    public class Info
    {
        public string Kind = "", Email = "", Expires = "", Device = "", ValidUntil = "";
        public bool Ok;
    }
    public static Info Parse(string key)
    {
        var r = new Info();
        try
        {
            key = new string((key ?? "").Where(c => char.IsLetterOrDigit(c) || c == '.' || c == '_' || c == '-').ToArray());
            var p = key.Split('.');
            if (p.Length != 2) return r;
            byte[] data = B64u(p[0]), sig = B64u(p[1]);
            if (sig.Length != 64) return r;
            var f = Encoding.UTF8.GetString(data).Split('|');
            if (f[0] == "MB1" && f.Length == 4 && Ecdsa(SpellProduct.MasterX, SpellProduct.MasterY, data, sig))
            { r.Kind = "MB1"; r.Email = f[2]; r.Expires = f[3]; r.Ok = true; }
            else if (f[0] == "MB2" && f.Length == 5 && Ecdsa(SpellProduct.ServerX, SpellProduct.ServerY, data, sig))
            { r.Kind = "MB2"; r.Email = f[1]; r.Expires = f[2]; r.Device = f[3]; r.ValidUntil = f[4]; r.Ok = true; }
        }
        catch { }
        return r;
    }

    static string Today { get { return DateTime.Today.ToString("yyyy-MM-dd"); } }
    static int Days(string ymd) { return (int)(DateTime.ParseExact(ymd, "yyyy-MM-dd", null) - DateTime.Today).TotalDays; }

    // Төлөв: licensed | stale (интернэт шаардлагатай) | expired | trial | trial-over
    public class State { public string Code, Text, Email = "", Expires = "", Kind = ""; public int DaysLeft; public bool CanUse; }
    public static State Status()
    {
        var s = new State();
        var k = Parse(Get("Key"));
        if (k.Ok && k.Kind == "MB2" && k.Device != DeviceId()) k.Ok = false;
        if (k.Ok)
        {
            s.Email = k.Email; s.Expires = k.Expires; s.Kind = k.Kind; s.DaysLeft = Days(k.Expires);
            if (s.DaysLeft < 0) { s.Code = "expired"; s.Text = "Лицензийн хугацаа " + k.Expires + "-нд дууссан."; return s; }
            if (k.Kind == "MB2" && string.CompareOrdinal(Today, k.ValidUntil) > 0)
            { s.Code = "stale"; s.Text = "Лицензээ шалгах шаардлагатай: интернэтэд холбогдоод «Шинэчлэх» дарна уу."; return s; }
            s.Code = "licensed"; s.CanUse = true;
            s.Text = "Лицензтэй: " + k.Email + "\n" + k.Expires + " хүртэл (" + s.DaysLeft + " хоног)";
            return s;
        }
        string st = Get("TrialStart");
        int used = 0;
        DateTime d;
        if (DateTime.TryParseExact(st, "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out d)) used = (int)(DateTime.Today - d).TotalDays;
        s.DaysLeft = SpellProduct.TrialDays - used;
        if (s.DaysLeft > 0) { s.Code = "trial"; s.CanUse = true; s.Text = "Үнэгүй туршилт: " + s.DaysLeft + " хоног үлдсэн."; }
        else { s.Code = "trial-over"; s.Text = "Үнэгүй туршилтын хугацаа дууссан."; }
        return s;
    }

    // ---------------------------------------------------------------- сервер
    public class Reply { public int Status; public Dictionary<string, object> J = new Dictionary<string, object>(); public string Error { get { object e; return J.TryGetValue("error", out e) ? Convert.ToString(e) : ""; } } public string Str(string k) { object e; return J.TryGetValue(k, out e) ? Convert.ToString(e) : ""; } }
    public static Reply Post(string path, object body)
    {
        var r = new Reply();
        if (string.IsNullOrEmpty(Server)) { r.Status = 0; r.J["error"] = "Онлайн идэвхжүүлэлт тохируулаагүй байна."; return r; }
        try { ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; } catch { }   // TLS 1.2
        var js = new JavaScriptSerializer();
        try
        {
            var req = (HttpWebRequest)WebRequest.Create(Server + path);
            req.Method = "POST"; req.ContentType = "application/json"; req.Timeout = 15000; req.ReadWriteTimeout = 15000;
            req.UserAgent = "MongolBichig/" + SpellProduct.Version;
            var bytes = Encoding.UTF8.GetBytes(js.Serialize(body));
            using (var s = req.GetRequestStream()) s.Write(bytes, 0, bytes.Length);
            HttpWebResponse resp;
            try { resp = (HttpWebResponse)req.GetResponse(); }
            catch (WebException we) { resp = we.Response as HttpWebResponse; if (resp == null) throw; }
            using (resp)
            using (var rd = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
            {
                r.Status = (int)resp.StatusCode;
                try { r.J = js.Deserialize<Dictionary<string, object>>(rd.ReadToEnd()) ?? r.J; } catch { }
                if (r.Status != 200 && r.Error == "") r.J["error"] = "Серверийн алдаа (" + r.Status + ").";
            }
        }
        catch (Exception)
        {
            r.Status = 0; r.J["error"] = "Лицензийн сервертэй холбогдож чадсангүй. Интернэтээ шалгана уу.";
        }
        return r;
    }

    public static Reply SendCode(string email) { return Post("/api/code", new Dictionary<string, object> { { "email", email.Trim() } }); }
    public static Reply Activate(string email, string code)
    {
        var r = Post("/api/activate", new Dictionary<string, object> { { "email", email.Trim() }, { "code", code.Trim() }, { "device", DeviceId() }, { "name", DeviceName() } });
        if (r.Status == 200) Save(r.Str("token"));
        return r;
    }
    static void Save(string token)
    {
        var k = Parse(token);
        if (!k.Ok || k.Kind != "MB2" || k.Device != DeviceId()) throw new Exception("Серверээс ирсэн түлхүүр буруу байна.");
        Set("Key", token, "Checked", Today);
    }
    // 0 = шинэчилсэн, 1 = онлайн түлхүүр алга, 2 = холбогдсонгүй, 3 = цуцлагдсан
    public static int Refresh(out string err)
    {
        err = "";
        string key = Get("Key");
        var k = Parse(key);
        if (!k.Ok || k.Kind != "MB2") return 1;
        var r = Post("/api/refresh", new Dictionary<string, object> { { "token", key } });
        if (r.Status == 200) { Save(r.Str("token")); return 0; }
        err = r.Error;
        object rv;
        if (r.Status == 403 && r.J.TryGetValue("revoked", out rv) && rv is bool && (bool)rv) { Set("Key", "", "Checked", Today); return 3; }
        return 2;
    }
    public static Reply Release()
    {
        string key = Get("Key");
        var r = Post("/api/release", new Dictionary<string, object> { { "token", key } });
        if (r.Status == 200) Set("Key", "", "Checked", "");
        return r;
    }

    // ---------------------------------------------------------------- командын мөр
    public static int Cli(string[] a)
    {
        switch (a[0])
        {
            case "/lic-refresh": { string e; return Refresh(out e); }
            case "/lic-info":
                {
                    var s = Status();
                    File.WriteAllText(a[1], "device=" + DeviceId() + "\nstate=" + s.Code + "\nkind=" + s.Kind + "\nemail=" + s.Email + "\nexpires=" + s.Expires + "\nserver=" + Server + "\n", new UTF8Encoding(false));
                    return 0;
                }
            case "/lic-code": { var r = SendCode(a[1]); File.WriteAllText(a[2], r.Status + "\n" + r.Error, new UTF8Encoding(false)); return r.Status == 200 ? 0 : 1; }
            case "/lic-activate": { var r = Activate(a[1], a[2]); File.WriteAllText(a[3], r.Status + "\n" + r.Error, new UTF8Encoding(false)); return r.Status == 200 ? 0 : 1; }
        }
        return 1;
    }
}

class LicenseForm : Form
{
    public const string Title = "Монгол бичиг — лиценз";
    static readonly Color Navy = Color.FromArgb(31, 42, 92), Green = Color.FromArgb(30, 142, 90), Red = Color.FromArgb(192, 57, 43);
    readonly Label status, msg;
    readonly TextBox email, code, keyBox;
    readonly Button bSend, bActivate, bRefresh, bRelease, bKey, bClose;
    readonly Panel online, offline;

    public LicenseForm()
    {
        Text = Title;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 10f);
        ClientSize = new Size(520, 470);
        FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; MinimizeBox = false;
        BackColor = Color.White;

        var band = new Panel { Dock = DockStyle.Top, Height = 50, BackColor = Navy };
        band.Controls.Add(new Label { Text = "Лиценз", ForeColor = Color.White, Font = new Font("Segoe UI Semibold", 13f), AutoSize = true, Location = new Point(16, 12) });
        band.Controls.Add(new Label { Text = "хувилбар " + SpellProduct.Version, ForeColor = Color.FromArgb(190, 198, 225), Font = new Font("Segoe UI", 9f), TextAlign = ContentAlignment.MiddleRight, Location = new Point(300, 16), Size = new Size(204, 20) });
        Controls.Add(band);

        status = new Label { Location = new Point(18, 64), Size = new Size(484, 52), Font = new Font("Segoe UI Semibold", 11f) };
        Controls.Add(status);

        online = new Panel { Location = new Point(0, 120), Size = new Size(520, 200) };
        online.Controls.Add(new Label { Text = "Gmail-ээр идэвхжүүлэх", Font = new Font("Segoe UI Semibold", 10f), ForeColor = Navy, AutoSize = true, Location = new Point(18, 4) });
        online.Controls.Add(new Label { Text = "Лиценз худалдан авахдаа өгсөн Gmail хаягаа бичнэ үү:", AutoSize = true, ForeColor = Color.DimGray, Location = new Point(18, 30) });
        email = new TextBox { Location = new Point(20, 56), Size = new Size(320, 27) };
        bSend = new Button { Text = "Код илгээх", Location = new Point(352, 54), Size = new Size(148, 31), FlatStyle = FlatStyle.System };
        online.Controls.Add(new Label { Text = "Имэйлд ирсэн 6 оронтой код:", AutoSize = true, ForeColor = Color.DimGray, Location = new Point(18, 96) });
        code = new TextBox { Location = new Point(20, 122), Size = new Size(160, 27), MaxLength = 8, Font = new Font("Segoe UI", 12f), Enabled = false };
        bActivate = new Button { Text = "Идэвхжүүлэх", Location = new Point(192, 120), Size = new Size(148, 33), Enabled = false, BackColor = Color.FromArgb(214, 218, 226), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
        bActivate.FlatAppearance.BorderSize = 0;
        // идэвхгүй үед бараан дэвсгэр дээр саарал бичиг уншигдахгүй — цайвар дэвсгэртэй болгоно
        bActivate.EnabledChanged += (s, e) => bActivate.BackColor = bActivate.Enabled ? Navy : Color.FromArgb(214, 218, 226);
        bRefresh = new Button { Text = "Шинэчлэх", Location = new Point(20, 162), Size = new Size(130, 31), FlatStyle = FlatStyle.System, Visible = false };
        bRelease = new Button { Text = "Энэ компьютерээс хасах", Location = new Point(160, 162), Size = new Size(230, 31), FlatStyle = FlatStyle.System, Visible = false };
        online.Controls.AddRange(new Control[] { email, bSend, code, bActivate, bRefresh, bRelease });
        Controls.Add(online);

        offline = new Panel { Location = new Point(0, 320), Size = new Size(520, 62) };
        offline.Controls.Add(new Label { Text = "Эсвэл борлуулагчаас авсан түлхүүрээ буулгана уу:", AutoSize = true, ForeColor = Color.DimGray, Location = new Point(18, 4) });
        keyBox = new TextBox { Location = new Point(20, 30), Size = new Size(320, 27) };
        bKey = new Button { Text = "Түлхүүр оруулах", Location = new Point(352, 28), Size = new Size(148, 31), FlatStyle = FlatStyle.System };
        offline.Controls.AddRange(new Control[] { keyBox, bKey });
        Controls.Add(offline);

        msg = new Label { Location = new Point(18, 384), Size = new Size(484, 44), ForeColor = Navy };
        Controls.Add(msg);
        if (SpellProduct.Contact.Length > 0)
            Controls.Add(new Label { Text = SpellProduct.Contact, Location = new Point(18, 436), Size = new Size(380, 24), ForeColor = Color.DimGray, Font = new Font("Segoe UI", 9f) });
        bClose = new Button { Text = "Хаах", Location = new Point(410, 430), Size = new Size(92, 31), FlatStyle = FlatStyle.System, DialogResult = DialogResult.OK };
        Controls.Add(bClose);
        CancelButton = bClose;

        bSend.Click += (s, e) => DoSend();
        bActivate.Click += (s, e) => DoActivate();
        bRefresh.Click += (s, e) => DoRefresh();
        bRelease.Click += (s, e) => DoRelease();
        bKey.Click += (s, e) => DoKey();
        email.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; DoSend(); } };
        code.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; DoActivate(); } };

        if (string.IsNullOrEmpty(Lic.Server))
        {
            online.Visible = false;
            offline.Location = new Point(0, 124);
            msg.Location = new Point(18, 204);
        }
        ShowStatus();
        string upFile;
        var up = Upd.Pending(out upFile);
        if (up != null) { msg.Text = "Шинэ хувилбар " + up.V + " бэлэн.\nWord, Excel-ээ хаахад автоматаар суулгагдана."; msg.ForeColor = Navy; }
#if AUTOTEST
        StartPosition = FormStartPosition.Manual; Location = new Point(-4000, -4000); ShowInTaskbar = false;
#else
        Shown += (s, e) => { TopMost = true; Activate(); TopMost = false; (email.Text.Length == 0 && online.Visible ? (Control)email : bClose).Focus(); };
#endif
    }

    void ShowStatus()
    {
        var s = Lic.Status();
        status.Text = s.Text;
        status.ForeColor = s.Code == "licensed" ? Green : s.Code == "trial" ? Navy : Red;
        bool mb2 = s.Kind == "MB2";
        bRefresh.Visible = bRelease.Visible = mb2;
        if (mb2 && email.Text.Length == 0) email.Text = s.Email;
    }
    void Say(string t, bool bad) { msg.Text = t; msg.ForeColor = bad ? Red : Green; }

    // Сүлжээний дуудлагыг арын урсгалд — цонх царцахгүй
    void Busy(Func<Lic.Reply> work, Action<Lic.Reply> done)
    {
        UseWaitCursor = true; Enabled = false; Say("Түр хүлээнэ үү…", false); msg.ForeColor = Navy;
        Task.Factory.StartNew(work).ContinueWith(t => BeginInvoke((Action)(() =>
        {
            UseWaitCursor = false; Enabled = true;
            if (t.Exception != null) { Say(t.Exception.InnerException.Message, true); return; }
            done(t.Result); ShowStatus();
        })));
    }

    void DoSend()
    {
        string em = email.Text.Trim();
        if (em.IndexOf('@') < 1) { Say("Gmail хаягаа бичнэ үү.", true); email.Focus(); return; }
        Busy(() => Lic.SendCode(em), r =>
        {
            if (r.Status != 200) { Say(r.Error, true); return; }
            code.Enabled = bActivate.Enabled = true; code.Text = ""; code.Focus();
            Say(em + " хаяг руу код илгээлээ. Имэйлээ (Spam хавтсыг ч) шалгана уу.", false);
        });
    }
    void DoActivate()
    {
        string em = email.Text.Trim(), c = code.Text.Trim();
        if (c.Length < 6) { Say("6 оронтой кодоо оруулна уу.", true); code.Focus(); return; }
        Busy(() => Lic.Activate(em, c), r =>
        {
            if (r.Status != 200) { Say(r.Error, true); return; }
            code.Text = ""; code.Enabled = bActivate.Enabled = false;
            Say("Идэвхжлээ. Баярлалаа!", false);
        });
    }
    void DoRefresh()
    {
        Busy(() => { string e; int rc = Lic.Refresh(out e); var r = new Lic.Reply { Status = rc == 0 ? 200 : 0 }; r.J["error"] = rc == 3 ? "Энэ компьютерийн лиценз цуцлагдсан байна." : e; return r; },
            r => { if (r.Status == 200) Say("Шинэчиллээ.", false); else Say(r.Error, true); });
    }
    void DoRelease()
    {
        if (MessageBox.Show(this, "Энэ компьютерийг лицензээс хасах уу?\nДараа нь өөр компьютерт ижил Gmail-ээр идэвхжүүлж болно.", Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        Busy(Lic.Release, r => { if (r.Status == 200) Say("Энэ компьютерийг хаслаа.", false); else Say(r.Error, true); });
    }
    void DoKey()
    {
        var k = Lic.Parse(keyBox.Text);
        if (!k.Ok || k.Kind != "MB1") { Say("Түлхүүр буруу байна.", true); return; }
        if (string.CompareOrdinal(k.Expires, DateTime.Today.ToString("yyyy-MM-dd")) < 0) { Say("Энэ түлхүүрийн хугацаа " + k.Expires + "-нд дууссан.", true); return; }
        Lic.Set("Key", new string(keyBox.Text.Where(c => char.IsLetterOrDigit(c) || c == '.' || c == '_' || c == '-').ToArray()));
        keyBox.Text = "";
        ShowStatus();
        Say("Түлхүүр идэвхжлээ: " + k.Email, false);
    }

#if AUTOTEST
    // Тест: цонхны зургийг %TEMP%\mb-license-autotest.png-д хадгалаад хаана
    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        var t = new Timer { Interval = 600 };
        t.Tick += (s, a) =>
        {
            t.Stop();
            using (var bmp = new Bitmap(Width, Height)) { DrawToBitmap(bmp, new Rectangle(0, 0, Width, Height)); bmp.Save(Path.Combine(Path.GetTempPath(), "mb-license-autotest.png")); }
            Close();
        };
        t.Start();
    }
#endif
}
