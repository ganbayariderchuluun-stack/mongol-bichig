// «Шалгах үгс» цонх: MongolSpell.exe /review <файл>. Файлын мөр: кирилл<TAB>монгол бичиг<TAB>тоо (дүрмээр таамагласан үгс).
// Хадгалах → Documents\mongol_toli.txt («кирилл = монгол», VBA LoadUser уншина). Гаралтын код: 0 хадгалсан, 1 болих.
// «Хөрвүүлэх бүрт өөрөө нээх»-ийг болиулбал %APPDATA%\MongolBichig\review-off.txt үүснэ (VBA MB_ReviewAuto).
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows.Forms;

class ReviewForm : Form
{
    public const string Title = "Монгол бичиг — шалгах үгс";
    const string MVS = "\u180E", NB = "\u202F";
    public int ExitCode = 1;

    class Item { public string Cyr, Mn, Val; public int Count; public string Hint; }

    // VBA LoadUser-тэй ижил зам (Documents-ийг OneDrive руу шилжүүлсэн ч USERPROFILE-оор)
    public static string DictPath { get { return Path.Combine(Environment.GetEnvironmentVariable("USERPROFILE") ?? "", @"Documents\mongol_toli.txt"); } }
    public static string OffFlag { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"MongolBichig\review-off.txt"); } }

    static readonly Color Navy = Color.FromArgb(31, 42, 92), Mute = Color.FromArgb(91, 97, 120), Green = Color.FromArgb(29, 122, 70);
    static readonly string[,] Keys_ = {
        {"ᠠ","а"},{"ᠡ","э"},{"ᠢ","и"},{"ᠣ","о"},{"ᠤ","у"},{"ᠥ","ө"},{"ᠦ","ү"},{"ᠨ","н"},{"ᠩ","нг"},{"ᠪ","б"},
        {"ᠫ","п"},{"ᠬ","х"},{"ᠭ","г"},{"ᠮ","м"},{"ᠯ","л"},{"ᠰ","с"},{"ᠱ","ш"},{"ᠲ","т"},{"ᠳ","д"},{"ᠴ","ч"},
        {"ᠵ","ж"},{"ᠶ","й/я"},{"ᠷ","р"},{"ᠸ","в"},{"ᠹ","ф"},{"ᠺ","к"},{MVS + "ᠠ","сул а"},{MVS + "ᠡ","сул э"},{NB,"зай"},{"\b",""} };

    readonly List<Item> items = new List<Item>();
    readonly ListView list;
    readonly PictureBox view;
    readonly TextBox edit;
    readonly Label word, hint, status;
    readonly Button bOk, bSkip, bApply, bCancel;
    readonly CheckBox auto;
    readonly Font mong = new Font("Mongolian Baiti", 16f), mongBig = new Font("Mongolian Baiti", 26f);

    public ReviewForm(string inPath)
    {
        foreach (var l in File.ReadAllLines(inPath, Encoding.UTF8))
        {
            var f = l.TrimStart('\uFEFF').Split('\t');
            int n;
            if (f.Length < 3 || f[0].Length == 0 || f[1].Length == 0) continue;
            items.Add(new Item { Cyr = f[0], Mn = f[1], Count = int.TryParse(f[2], out n) ? n : 1 });
        }
        Text = Title;
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Segoe UI", 9.5f);
        ClientSize = new Size(820, 540);
        FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; MinimizeBox = false;
        BackColor = Color.White;

        var band = new Panel { Dock = DockStyle.Top, Height = 62, BackColor = Navy };
        band.Controls.Add(new Label { Text = "Алдаатай байж болох " + items.Count + " үг", ForeColor = Color.White, Font = new Font("Segoe UI Semibold", 12f), AutoSize = true, Location = new Point(14, 8) });
        band.Controls.Add(new Label { Text = "Үгийн сангаас олдоогүй тул дүрмээр таамагласан. Зөв эсэхийг хянаж, буруу бол засна уу.", ForeColor = Color.FromArgb(207, 212, 238), AutoSize = true, Location = new Point(14, 34) });
        Controls.Add(band);

        list = new ListView { Name = "words", View = View.Details, FullRowSelect = true, HideSelection = false, MultiSelect = false, Location = new Point(14, 74), Size = new Size(330, 384) };
        list.Columns.Add("Кирилл үг", 150);
        list.Columns.Add("Тоо", 44, HorizontalAlignment.Right);
        list.Columns.Add("Төлөв", 110);
        list.SelectedIndexChanged += (s, e) => ShowItem();
        Controls.Add(list);

        view = new PictureBox { Name = "preview", Location = new Point(358, 74), Size = new Size(76, 210), BackColor = Color.FromArgb(251, 248, 241), BorderStyle = BorderStyle.FixedSingle, SizeMode = PictureBoxSizeMode.CenterImage };
        Controls.Add(view);
        word = new Label { AutoSize = false, Location = new Point(446, 74), Size = new Size(360, 30), Font = new Font("Segoe UI Semibold", 14f), AutoEllipsis = true };
        Controls.Add(word);
        hint = new Label { AutoSize = false, Location = new Point(446, 106), Size = new Size(360, 58), ForeColor = Color.FromArgb(176, 60, 30) };
        Controls.Add(hint);
        Controls.Add(new Label { Text = "Монгол бичгээр (буруу бол засна уу):", AutoSize = true, Location = new Point(446, 168), ForeColor = Mute });
        edit = new TextBox { Name = "script", Location = new Point(446, 190), Size = new Size(360, 34), Font = mong };
        edit.TextChanged += (s, e) => { Preview(edit.Text); OkText(); };
        edit.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; DoOk(); } };
        Controls.Add(edit);
        bOk = Btn("Зөв", 446, 238, 174, true); bOk.Name = "ok"; bOk.Click += (s, e) => DoOk();
        bSkip = Btn("Алгасах", 632, 238, 174, false); bSkip.Name = "skip"; bSkip.Click += (s, e) => DoSkip();

        // Монгол гар байхгүй хүнд: үсэг дарж оруулна
        const int KW = 43, KH = 50;
        for (int i = 0; i < Keys_.GetLength(0); i++)
        {
            string ins = Keys_[i, 0], cap = Keys_[i, 1];
            var b = new KeyButton(ins == "\b" ? "⌫" : ins == NB ? "␣" : ins.Substring(ins.Length - 1), cap, mong) { Location = new Point(358 + (i % 10) * (KW + 2), 296 + (i / 10) * (KH + 4)), Size = new Size(KW, KH), TabStop = false };
            b.Click += (s, e) => Put(ins);
            Controls.Add(b);
        }

        auto = new CheckBox { Name = "auto", Text = "Хөрвүүлэх бүрт энэ цонхыг өөрөө нээх", Checked = !File.Exists(OffFlag), AutoSize = true, Location = new Point(14, 468) };
        Controls.Add(auto);
        status = new Label { AutoSize = false, Location = new Point(14, 496), Size = new Size(530, 32), ForeColor = Mute, TextAlign = ContentAlignment.MiddleLeft };
        Controls.Add(status);
        bApply = Btn("Хадгалах", 552, 494, 124, true); bApply.Name = "apply"; bApply.Click += (s, e) => DoApply();
        bCancel = Btn("Болих", 682, 494, 124, false); bCancel.Name = "cancel"; bCancel.Click += (s, e) => Close();
        CancelButton = bCancel;

        foreach (var it in items) list.Items.Add(new ListViewItem(new[] { it.Cyr, it.Count.ToString(), "" }) { Tag = it });
        Status();
        FormClosed += (s, e) => SaveFlag();
#if AUTOTEST
        StartPosition = FormStartPosition.Manual; Location = new Point(-4000, -4000); ShowInTaskbar = false;
        Shown += (s, e) => { if (list.Items.Count > 0) list.Items[0].Selected = true; BeginInvoke((Action)AutoTest); };
#else
        Shown += (s, e) => { TopMost = true; Activate(); TopMost = false; if (list.Items.Count > 0) { list.Items[0].Selected = true; list.Focus(); } LoadHints(); };
#endif
    }

#if AUTOTEST
    // %TEMP%\mb-review-autotest.txt мөр: ok | skip | set<TAB>монгол бичиг; сүүлд нь cancel байвал болино
    protected override bool ShowWithoutActivation { get { return true; } }
    void AutoTest()
    {
        string f = Path.Combine(Path.GetTempPath(), "mb-review-autotest.txt");
        var log = new StringBuilder();
        foreach (var it in items) log.Append(it.Cyr).Append('\t').Append(it.Mn).Append('\t').Append(it.Count).Append('\n');
        File.WriteAllText(Path.Combine(Path.GetTempPath(), "mb-review-autotest.log"), log.ToString(), new UTF8Encoding(false));
        bool cancel = !File.Exists(f);
        if (!cancel) foreach (var l in File.ReadAllLines(f, Encoding.UTF8))
        {
            var p = l.Split('\t');
            if (p[0] == "cancel") { cancel = true; break; }
            if (p[0] == "hints") { LoadHints(); for (int i = 0; i < 100 && !hintsDone; i++) { Thread.Sleep(100); Application.DoEvents(); } ShowItem(); }
            if (p[0] == "set") { edit.Text = p[1]; DoOk(); }
            if (p[0] == "ok") DoOk();
            if (p[0] == "skip") DoSkip();
            if (p[0] == "png") { Application.DoEvents(); using (var bmp = new Bitmap(Width, Height)) { DrawToBitmap(bmp, new Rectangle(Point.Empty, Size)); bmp.Save(Path.Combine(Path.GetTempPath(), "mb-review-autotest.png")); } }
        }
        if (cancel) Close(); else DoApply();
    }
#endif

    class KeyButton : Button
    {
        readonly string big, small; readonly Font f;
        public KeyButton(string big, string small, Font f)
        {
            this.big = big; this.small = small; this.f = f;
            SetStyle(ControlStyles.Selectable, false);   // фокус бичих талбарт үлдэнэ
            FlatStyle = FlatStyle.Flat; FlatAppearance.BorderColor = Color.FromArgb(215, 218, 230); BackColor = Color.White;
            AccessibleName = small;
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var r = ClientRectangle; int h = r.Height * 6 / 10;
            TextRenderer.DrawText(e.Graphics, big, big == "⌫" || big == "␣" ? Parent.Font : f, new Rectangle(0, 2, r.Width, h), Color.FromArgb(21, 24, 38), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            using (var sf = new Font("Segoe UI", 7.5f)) TextRenderer.DrawText(e.Graphics, small, sf, new Rectangle(0, h, r.Width, r.Height - h - 2), Mute, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }
    }

    Button Btn(string t, int x, int y, int w, bool primary)
    {
        var b = new Button { Text = t, Location = new Point(x, y), Size = new Size(w, 36) };
        if (primary) { b.BackColor = Navy; b.ForeColor = Color.White; b.FlatStyle = FlatStyle.Flat; b.FlatAppearance.BorderColor = Navy; }
        else b.FlatStyle = FlatStyle.System;
        Controls.Add(b);
        return b;
    }

    void Put(string s)
    {
        int a = edit.SelectionStart, n = edit.SelectionLength;
        if (s == "\b")
        {
            if (n == 0) { if (a == 0) return; a--; n = 1; }
            edit.Text = edit.Text.Remove(a, n); edit.SelectionStart = a;
        }
        else { edit.Text = edit.Text.Remove(a, n).Insert(a, s); edit.SelectionStart = a + s.Length; }
        edit.Focus();
    }

    // Босоо харагдац: хэвтээ зураад 90° эргүүлнэ (мөр дээрээс доош)
    void Preview(string s)
    {
        var old = view.Image; view.Image = null; if (old != null) old.Dispose();
        if (string.IsNullOrEmpty(s)) return;
        Font f = mongBig; bool own = false;
        var sz = TextRenderer.MeasureText(s, f, Size.Empty, TextFormatFlags.NoPadding);
        int room = view.ClientSize.Height - 12;
        if (sz.Width > room) { f = new Font("Mongolian Baiti", Math.Max(9f, 26f * room / sz.Width)); own = true; sz = TextRenderer.MeasureText(s, f, Size.Empty, TextFormatFlags.NoPadding); }
        var bmp = new Bitmap(Math.Max(1, sz.Width + 8), Math.Max(1, sz.Height + 4));
        using (var g = Graphics.FromImage(bmp)) { g.Clear(view.BackColor); TextRenderer.DrawText(g, s, f, new Point(4, 2), Color.FromArgb(21, 24, 38), view.BackColor, TextFormatFlags.NoPadding); }
        if (own) f.Dispose();
        bmp.RotateFlip(RotateFlipType.Rotate90FlipNone);
        view.Image = bmp;
    }

    Item Cur { get { return list.SelectedItems.Count > 0 ? (Item)list.SelectedItems[0].Tag : null; } }

    void ShowItem()
    {
        var it = Cur; if (it == null) return;
        word.Text = it.Cyr; hint.Text = it.Hint ?? "";
        edit.Text = it.Val ?? it.Mn;
        edit.SelectionStart = edit.Text.Length;
        OkText();
    }
    void OkText() { var it = Cur; if (it != null) bOk.Text = edit.Text.Trim() == it.Mn ? "Зөв" : "Зассаныг авах"; }

    static bool IsMong(string s)
    {
        if (s.Length == 0) return false;
        foreach (char c in s) if (!(c >= 0x1800 && c <= 0x18AF) && c != 0x202F && c != ' ') return false;
        return true;
    }

    void DoOk()
    {
        var it = Cur; if (it == null) return;
        string v = edit.Text.Trim();
        if (!IsMong(v)) { status.ForeColor = Color.FromArgb(192, 57, 43); status.Text = "Монгол бичгийн үсгээр бичнэ үү."; return; }
        it.Val = v;
        Mark(v == it.Mn ? "зөв" : "зассан", Green); Next();
    }
    void DoSkip() { var it = Cur; if (it == null) return; it.Val = null; Mark("алгассан", Color.Gray); Next(); }

    void Mark(string t, Color c) { var li = list.SelectedItems[0]; li.SubItems[2].Text = t; li.ForeColor = c; Status(); }
    void Next()
    {
        int i = list.SelectedIndices[0];
        for (int k = i + 1; k < list.Items.Count; k++) if (list.Items[k].SubItems[2].Text == "") { list.Items[k].Selected = true; list.Items[k].EnsureVisible(); return; }
        bApply.Focus();
    }
    void Status()
    {
        int n = items.Count(x => x.Val != null);
        status.ForeColor = Mute;
        status.Text = n == 0 ? "Үг бүрийг хянаад «Хадгалах» дарна уу. Алгассан үг хэвээр үлдэнэ." : n + " үг өөрийн үгийн санд хадгалагдаж, баримтад засагдана.";
        bApply.Enabled = n > 0;
    }

    void SaveFlag()
    {
        try
        {
            if (auto.Checked) { if (File.Exists(OffFlag)) File.Delete(OffFlag); }
            else if (!File.Exists(OffFlag)) { Directory.CreateDirectory(Path.GetDirectoryName(OffFlag)); File.WriteAllText(OffFlag, "off\r\n"); }
        }
        catch { }
    }

    // «кирилл = монгол» мөрүүд: байгаа үгийг солино, бусад мөрийг (сэтгэгдэл г.м.) хэвээр үлдээнэ
    public static void SaveWords(string path, IDictionary<string, string> add)
    {
        var o = new List<string>(); var left = new Dictionary<string, string>(add);
        if (File.Exists(path)) foreach (var l in File.ReadAllLines(path, Encoding.UTF8))
        {
            int p = l.IndexOf('='); string k = p > 0 ? l.Substring(0, p).Trim().ToLowerInvariant() : null;
            if (k == null || !add.ContainsKey(k)) { o.Add(l); continue; }
            if (left.ContainsKey(k)) { o.Add(k + " = " + add[k]); left.Remove(k); }
        }
        foreach (var kv in left) o.Add(kv.Key + " = " + kv.Value);
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        File.WriteAllLines(path + ".tmp", o.ToArray(), new UTF8Encoding(false));
        if (File.Exists(path)) File.Replace(path + ".tmp", path, null); else File.Move(path + ".tmp", path);
    }

    void DoApply()
    {
        try { SaveWords(DictPath, items.Where(x => x.Val != null).ToDictionary(x => x.Cyr, x => x.Val)); }
        catch (Exception ex) { MessageBox.Show(this, "Хадгалж чадсангүй: " + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
        ExitCode = 0;
        Close();
    }

    // Таамаг олонтаа кирилл алдаанаас болдог: толинд байхгүй бол санал харуулна
#pragma warning disable 0414   // зөвхөн AUTOTEST уншина
    bool hintsDone;
#pragma warning restore 0414
    void LoadHints()
    {
        var th = new Thread(() =>
        {
            try
            {
                var sp = Program.Load();
                foreach (var it in items)
                {
                    if (IsDisposed) return;
                    if (sp.Check(it.Cyr)) continue;
                    var s = sp.Suggest(it.Cyr).Take(3).ToArray();
                    it.Hint = "Кирилл нь өөрөө алдаатай байж магадгүй" + (s.Length > 0 ? ". Магадгүй: " + string.Join(", ", s) : "");
                    var cur = it;
                    BeginInvoke((Action)(() => { if (Cur == cur) hint.Text = cur.Hint; }));
                }
            }
            catch { }
            hintsDone = true;
        });
        th.IsBackground = true; th.Start();
    }
}
