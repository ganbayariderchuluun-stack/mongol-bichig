// Монгол бичиг хөрвүүлэгч — Windows суулгагч (хэрэглэгч тус бүрд, админ эрхгүй).
// build/build-installer.ps1 нь .NET Framework-ийн csc.exe-ээр хөрвүүлж, нэмэлт файлуудыг resource болгон шингээнэ.
//   MongolBichig-Setup.exe              — суулгах (цонхтой)
//   MongolBichig-Setup.exe /S           — чимээгүй суулгах
//   uninstall.exe /uninstall [/S]       — устгах
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("Монгол бичиг хөрвүүлэгч — суулгагч")]
[assembly: AssemblyProduct("Монгол бичиг хөрвүүлэгч")]
[assembly: AssemblyCompany(Product.Publisher)]
[assembly: AssemblyVersion(Product.Version + ".0")]
[assembly: AssemblyFileVersion(Product.Version + ".0")]

static partial class Product { }

static class Setup
{
    const string AppKey = "MongolBichig";
    static readonly string AppData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
    static readonly string Local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
    static readonly string InstallDir = Path.Combine(Local, @"Programs\MongolBichig");
    static readonly string WordStartup = Path.Combine(AppData, @"Microsoft\Word\STARTUP");
    static readonly string ExcelAddins = Path.Combine(AppData, @"Microsoft\AddIns");
    static readonly string StartMenu = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), "Монгол бичиг");
    const string UninstKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\MongolBichig";
    const string WefKey = @"Software\Microsoft\Office\16.0\WEF\Developer";
    const string ExcelOptKey = @"Software\Microsoft\Office\16.0\Excel\Options";

    [STAThread]
    static int Main(string[] args)
    {
        bool silent = Has(args, "/S"), uninstall = Has(args, "/uninstall"), update = Has(args, "/update");
        if (update) silent = true;
        try
        {
            if (uninstall) return Uninstall(silent);
            // Автомат шинэчлэл (MongolSpell.exe /daily): Word/Excel нээлттэй бол юунд ч хүрэхгүй (дараа дахин оролдоно),
            // өмнө нь суулгасан бүрэлдэхүүнүүдийг (Components) хэвээр нь шинэчилнэ.
            if (update)
            {
                if (RunningOffice() != "") return 3;
                string comp = "word excel";
                using (var k = Registry.CurrentUser.OpenSubKey(UninstKey))
                    if (k != null) { var c = k.GetValue("Components") as string; if (!string.IsNullOrEmpty(c)) comp = c; }
                Install(comp.Contains("word"), comp.Contains("excel"), comp.Contains("addin"), null);
                return 0;
            }
            if (silent) { Install(true, true, false, null); return 0; }
            Application.EnableVisualStyles();
            if (args.Length == 2 && args[0] == "/screenshot")  // баримт бичигт зориулсан зураг
            {
                using (var f = new SetupForm())
                {
                    f.StartPosition = FormStartPosition.Manual;
                    f.Location = new Point(-5000, -5000);
                    f.ShowInTaskbar = false;
                    f.Show();
                    Application.DoEvents();
                    using (var bmp = new Bitmap(f.Width, f.Height))
                    {
                        f.DrawToBitmap(bmp, new Rectangle(Point.Empty, f.Size));
                        bmp.Save(args[1]);
                    }
                }
                return 0;
            }
            Application.Run(new SetupForm());
            return 0;
        }
        catch (Exception e)
        {
            if (!silent) MessageBox.Show(e.Message, Product.Name, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    static bool Has(string[] a, string s) { foreach (var x in a) if (string.Equals(x, s, StringComparison.OrdinalIgnoreCase)) return true; return false; }

    public static string RunningOffice()
    {
        string r = "";
        if (Process.GetProcessesByName("WINWORD").Length > 0) r += "Word ";
        if (Process.GetProcessesByName("EXCEL").Length > 0) r += "Excel ";
        return r.Trim();
    }

    static void Extract(string res, string dest)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(dest));
        using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(res))
        {
            if (s == null) throw new Exception("Суулгагч гэмтсэн байна: " + res);
            using (var f = File.Create(dest)) s.CopyTo(f);
        }
    }

    // build-installer.js толийг gzip-ээр шахаж шингээсэн — задлахад эх файл яг хэвээрээ гарна
    static void ExtractGz(string res, string dest)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(dest));
        using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(res))
        {
            if (s == null) throw new Exception("Суулгагч гэмтсэн байна: " + res);
            using (var z = new System.IO.Compression.GZipStream(s, System.IO.Compression.CompressionMode.Decompress))
            using (var f = File.Create(dest)) z.CopyTo(f);
        }
    }

    public static void Install(bool word, bool excel, bool addin, Action<string> log)
    {
        log = log ?? (_ => { });
        Directory.CreateDirectory(InstallDir);
        log("Файлуудыг хуулж байна…");
        Extract("help.html", Path.Combine(InstallDir, "help.html"));
        Extract("app.ico", Path.Combine(InstallDir, "app.ico"));
        File.Copy(Assembly.GetExecutingAssembly().Location, Path.Combine(InstallDir, "uninstall.exe"), true);
        if (word || excel)
        {
            log("Зөв бичгийн толь…");
            foreach (var p in Process.GetProcessesByName("MongolSpell")) { try { p.Kill(); p.WaitForExit(3000); } catch { } }
            Extract("MongolSpell.exe", Path.Combine(InstallDir, "MongolSpell.exe"));
            Extract("autocorrect.txt", Path.Combine(InstallDir, "autocorrect.txt"));
            Extract("mongol-script-toli.txt", Path.Combine(InstallDir, "mongol-script-toli.txt")); // нөөц сан (toli.query.mn, CC BY-NC-SA 3.0)
            Extract("mongol-script.txt", Path.Combine(InstallDir, "mongol-script.txt")); // монгол бичгийн үгийн сан (Wiktionary CC BY-SA 4.0 + гараар)
            foreach (var f in new[] { "mn_MN.aff", "mn_MN.dic", "README_mn_MN.txt", "lppl.txt" })
                ExtractGz("dict/" + f + ".gz", Path.Combine(InstallDir, @"dict\" + f));
            Extract("extra-mn.txt", Path.Combine(InstallDir, @"dict\extra-mn.txt")); // хэрэглэгчийн саналаар баталсан нэмэлт үгс
        }

        if (word)
        {
            log("Word-ийн нэмэлт…");
            Extract("MongolBichig.dotm", Path.Combine(WordStartup, "MongolBichig.dotm"));
        }
        if (excel)
        {
            log("Excel-ийн нэмэлт…");
            string xlam = Path.Combine(ExcelAddins, "MongolBichig.xlam");
            Extract("MongolBichig.xlam", xlam);
            RegisterExcel(xlam);
        }
        if (addin)
        {
            log("Office Add-in…");
            string mf = Path.Combine(InstallDir, "manifest.xml");
            Extract("manifest.xml", mf);
            using (var k = Registry.CurrentUser.CreateSubKey(WefKey)) k.SetValue(Product.AddinId, mf);
        }

        log("Бүртгэж байна…");
        using (var k = Registry.CurrentUser.CreateSubKey(UninstKey))
        {
            k.SetValue("DisplayName", Product.Name);
            k.SetValue("DisplayVersion", Product.Version);
            k.SetValue("Publisher", Product.Publisher);
            k.SetValue("DisplayIcon", Path.Combine(InstallDir, "app.ico"));
            k.SetValue("InstallLocation", InstallDir);
            k.SetValue("UninstallString", "\"" + Path.Combine(InstallDir, "uninstall.exe") + "\" /uninstall");
            k.SetValue("QuietUninstallString", "\"" + Path.Combine(InstallDir, "uninstall.exe") + "\" /uninstall /S");
            k.SetValue("NoModify", 1, RegistryValueKind.DWord);
            k.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            k.SetValue("EstimatedSize", 19000, RegistryValueKind.DWord);
            k.SetValue("Components", (word ? "word " : "") + (excel ? "excel " : "") + (addin ? "addin" : ""));
        }
        try
        {
            Directory.CreateDirectory(StartMenu);
            Shortcut(Path.Combine(StartMenu, "Монгол бичиг — тусламж, лиценз.lnk"), Path.Combine(InstallDir, "help.html"), "", Path.Combine(InstallDir, "app.ico"));
            Shortcut(Path.Combine(StartMenu, "Монгол бичиг — устгах.lnk"), Path.Combine(InstallDir, "uninstall.exe"), "/uninstall", Path.Combine(InstallDir, "app.ico"));
        }
        catch { /* товчлол заавал биш */ }
        log("Дууслаа.");
    }

    // Excel-ийн «Нэмэлтүүд»-д OPEN, OPEN1, … утгаар бүртгэнэ.
    static void RegisterExcel(string xlam)
    {
        using (var k = Registry.CurrentUser.CreateSubKey(ExcelOptKey))
        {
            string quoted = "\"" + xlam + "\"";
            for (int i = 0; i < 100; i++)
            {
                string n = i == 0 ? "OPEN" : "OPEN" + i;
                var v = k.GetValue(n) as string;
                if (v != null && v.IndexOf("MongolBichig.xlam", StringComparison.OrdinalIgnoreCase) >= 0) return;
            }
            for (int i = 0; i < 100; i++)
            {
                string n = i == 0 ? "OPEN" : "OPEN" + i;
                if (k.GetValue(n) == null) { k.SetValue(n, quoted); return; }
            }
        }
    }

    static void UnregisterExcel()
    {
        using (var k = Registry.CurrentUser.OpenSubKey(ExcelOptKey, true))
        {
            if (k == null) return;
            foreach (var n in k.GetValueNames())
            {
                if (!n.StartsWith("OPEN", StringComparison.OrdinalIgnoreCase)) continue;
                var v = k.GetValue(n) as string;
                if (v != null && v.IndexOf("MongolBichig.xlam", StringComparison.OrdinalIgnoreCase) >= 0) k.DeleteValue(n, false);
            }
        }
    }

    // IShellLinkW — WScript.Shell кирилл нэртэй замд товчлол хадгалж чаддаггүй.
    [ComImport, Guid("00021401-0000-0000-C000-000000000046")] class ShellLinkCo { }
    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("000214F9-0000-0000-C000-000000000046")]
    interface IShellLinkW
    {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder f, int cch, IntPtr fd, int flags);
        void GetIDList(out IntPtr ppidl);
        void SetIDList(IntPtr pidl);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string s);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string s);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string s);
        void GetHotkey(out short k);
        void SetHotkey(short k);
        void GetShowCmd(out int c);
        void SetShowCmd(int c);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder s, int cch, out int i);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string s, int i);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string s, int r);
        void Resolve(IntPtr hwnd, int flags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string s);
    }

    static void Shortcut(string lnk, string target, string args, string icon)
    {
        var sl = (IShellLinkW)new ShellLinkCo();
        sl.SetPath(target);
        sl.SetArguments(args);
        sl.SetIconLocation(icon, 0);
        sl.SetWorkingDirectory(InstallDir);
        ((IPersistFile)sl).Save(lnk, true);
    }

    static int Uninstall(bool silent)
    {
        if (!silent)
        {
            if (MessageBox.Show(Product.Name + "-ийг устгах уу?\n\nТаны лиценз хадгалагдана — дахин суулгахад идэвхтэй хэвээр байна.", Product.Name, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return 1;
            string run;
            while ((run = RunningOffice()) != "")
            {
                if (MessageBox.Show(run + " нээлттэй байна. Хаагаад «Retry» дарна уу.", Product.Name, MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning) != DialogResult.Retry) return 1;
            }
        }
        foreach (var p in Process.GetProcessesByName("MongolSpell")) { try { p.Kill(); } catch { } }
        TryDelete(Path.Combine(WordStartup, "MongolBichig.dotm"));
        TryDelete(Path.Combine(ExcelAddins, "MongolBichig.xlam"));
        UnregisterExcel();
        using (var k = Registry.CurrentUser.OpenSubKey(WefKey, true)) if (k != null) k.DeleteValue(Product.AddinId, false);
        try { if (Directory.Exists(StartMenu)) Directory.Delete(StartMenu, true); } catch { }
        Registry.CurrentUser.DeleteSubKeyTree(UninstKey, false);
        // Ажиллаж буй uninstall.exe-г өөрийг нь гарсны дараа устгана.
        Process.Start(new ProcessStartInfo("cmd.exe", "/c ping -n 3 127.0.0.1 >nul & rmdir /s /q \"" + InstallDir + "\"") { CreateNoWindow = true, UseShellExecute = false });
        if (!silent) MessageBox.Show(Product.Name + " устгагдлаа.", Product.Name, MessageBoxButtons.OK, MessageBoxIcon.Information);
        return 0;
    }

    static void TryDelete(string f) { try { if (File.Exists(f)) File.Delete(f); } catch { } }
}

class SetupForm : Form
{
    readonly CheckBox cbWord, cbExcel, cbAddin;
    readonly Button btnInstall, btnCancel;
    readonly Label status;

    public SetupForm()
    {
        Text = Product.Name + " " + Product.Version;
        Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9.5f);
        ClientSize = new Size(520, 400);
        BackColor = Color.White;

        var band = new Panel { Dock = DockStyle.Top, Height = 92, BackColor = Color.FromArgb(31, 42, 92) };
        band.Controls.Add(new Label { Text = Product.Name, ForeColor = Color.White, Font = new Font("Segoe UI Semibold", 15f), AutoSize = true, Location = new Point(20, 16) });
        band.Controls.Add(new Label { Text = "Кирилл → монгол бичиг, зөв бичиг шалгагч — Word, Excel-д.", ForeColor = Color.FromArgb(207, 212, 238), AutoSize = true, Location = new Point(22, 56) });
        Controls.Add(band);

        int y = 110;
        Controls.Add(new Label { Text = "Суулгах хэсгүүд:", Font = new Font("Segoe UI Semibold", 10f), AutoSize = true, Location = new Point(20, y) });
        cbWord = Check("Microsoft Word — «Монгол бичиг» таб, босоо, зөв бичиг", true, y += 30);
        cbExcel = Check("Microsoft Excel — товч, =MONGOL(A1) томьёо, зөв бичиг", true, y += 28);
        cbAddin = Check("Office Add-in (хажуугийн самбар, интернэт шаардлагатай)", false, y += 28);
        var note = new Label
        {
            Text = Product.TrialDays + " хоног үнэгүй туршина. Дараа нь жилийн лицензийн түлхүүрээ «Лиценз» товчоор оруулна."
                 + (Product.Contact.Length > 0 ? "\n" + Product.Contact : ""),
            ForeColor = Color.FromArgb(91, 97, 120), Location = new Point(22, y += 40), Size = new Size(476, 60)
        };
        Controls.Add(note);
        if (!FontInstalled("Mongolian Baiti"))
            Controls.Add(new Label { Text = "Анхаар: «Mongolian Baiti» фонт олдсонгүй — Windows-ийн тохиргооноос нэмнэ үү.", ForeColor = Color.FromArgb(179, 38, 30), Location = new Point(22, y + 60), Size = new Size(476, 20) });

        status = new Label { Text = "", ForeColor = Color.FromArgb(29, 122, 70), Location = new Point(22, 352), Size = new Size(260, 24) };
        btnInstall = new Button { Text = "Суулгах", Location = new Point(300, 346), Size = new Size(100, 34), BackColor = Color.FromArgb(31, 42, 92), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
        btnCancel = new Button { Text = "Болих", Location = new Point(408, 346), Size = new Size(92, 34), FlatStyle = FlatStyle.System };
        btnInstall.Click += (s, e) => DoInstall();
        btnCancel.Click += (s, e) => Close();
        Controls.AddRange(new Control[] { status, btnInstall, btnCancel });
        AcceptButton = btnInstall; CancelButton = btnCancel;
    }

    CheckBox Check(string text, bool on, int y)
    {
        var c = new CheckBox { Text = text, Checked = on, AutoSize = true, Location = new Point(24, y) };
        Controls.Add(c);
        return c;
    }

    static bool FontInstalled(string name)
    {
        using (var f = new Font(name, 10f)) return string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase);
    }

    void DoInstall()
    {
        if (!cbWord.Checked && !cbExcel.Checked && !cbAddin.Checked) { MessageBox.Show("Ядаж нэг хэсэг сонгоно уу.", Product.Name); return; }
        string run;
        while ((run = Setup.RunningOffice()) != "")
        {
            if (MessageBox.Show(run + " нээлттэй байна. Ажлаа хадгалаад хаасны дараа «Retry» дарна уу.", Product.Name, MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning) != DialogResult.Retry) return;
        }
        btnInstall.Enabled = btnCancel.Enabled = false;
        try
        {
            Setup.Install(cbWord.Checked, cbExcel.Checked, cbAddin.Checked, m => { status.Text = m; status.Refresh(); });
            MessageBox.Show("Суулгалаа!\n\nWord эсвэл Excel-ийг нээхэд дээд цэсэнд «Монгол бичиг» таб гарна. Текстээ сонгоод «Хөрвүүлэх» дарна уу.", Product.Name, MessageBoxButtons.OK, MessageBoxIcon.Information);
            Close();
        }
        catch (Exception e)
        {
            MessageBox.Show("Суулгаж чадсангүй: " + e.Message, Product.Name, MessageBoxButtons.OK, MessageBoxIcon.Error);
            btnInstall.Enabled = btnCancel.Enabled = true;
        }
    }
}
