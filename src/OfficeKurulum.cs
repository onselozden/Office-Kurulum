using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Office Kurulum")]
[assembly: AssemblyProduct("Office Kurulum")]
[assembly: AssemblyCompany("Önsel Özden")]
[assembly: AssemblyCopyright("Hazırlayan: Önsel Özden © 2026")]
[assembly: AssemblyVersion("1.4.0.0")]
[assembly: AssemblyFileVersion("1.4.0.0")]

class Program
{
    [STAThread]
    static void Main()
    {
        ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072; // TLS 1.2
        Application.ThreadException += (s, e) => Hata(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (s, e) => Hata(e.ExceptionObject as Exception);
        try
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new AnaForm());
        }
        catch (Exception ex) { Hata(ex); }
    }

    static void Hata(Exception ex)
    {
        string m = ex == null ? "Bilinmeyen hata" : ex.ToString();
        try { File.WriteAllText(Path.Combine(Path.GetTempPath(), "OfficeKurulum_hata.txt"), m); } catch { }
        MessageBox.Show(m, "Office Kurulum - Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}

class Tema
{
    public Color Zemin, Kart, Yazi, Soluk, Kutu, Vurgu;
    public static readonly Tema Acik = new Tema
    {
        Zemin = Color.White, Kart = Color.FromArgb(243, 245, 248), Yazi = Color.FromArgb(20, 24, 31),
        Soluk = Color.FromArgb(102, 112, 133), Kutu = Color.White, Vurgu = Color.FromArgb(10, 92, 255)
    };
    public static readonly Tema Koyu = new Tema
    {
        Zemin = Color.FromArgb(14, 17, 22), Kart = Color.FromArgb(23, 27, 34), Yazi = Color.FromArgb(233, 237, 243),
        Soluk = Color.FromArgb(152, 162, 179), Kutu = Color.FromArgb(30, 35, 44), Vurgu = Color.FromArgb(10, 92, 255)
    };
}

class MenuRenk : ProfessionalColorTable
{
    Tema t;
    public MenuRenk(Tema t) { this.t = t; UseSystemColors = false; }
    public override Color MenuStripGradientBegin { get { return t.Zemin; } }
    public override Color MenuStripGradientEnd { get { return t.Zemin; } }
    public override Color ToolStripDropDownBackground { get { return t.Kart; } }
    public override Color ImageMarginGradientBegin { get { return t.Kart; } }
    public override Color ImageMarginGradientMiddle { get { return t.Kart; } }
    public override Color ImageMarginGradientEnd { get { return t.Kart; } }
    public override Color MenuItemSelected { get { return t.Vurgu; } }
    public override Color MenuItemSelectedGradientBegin { get { return t.Vurgu; } }
    public override Color MenuItemSelectedGradientEnd { get { return t.Vurgu; } }
    public override Color MenuItemPressedGradientBegin { get { return t.Kart; } }
    public override Color MenuItemPressedGradientEnd { get { return t.Kart; } }
    public override Color MenuItemBorder { get { return t.Vurgu; } }
    public override Color MenuBorder { get { return t.Soluk; } }
    public override Color CheckBackground { get { return t.Vurgu; } }
    public override Color CheckSelectedBackground { get { return t.Vurgu; } }
    public override Color CheckPressedBackground { get { return t.Vurgu; } }
    public override Color SeparatorDark { get { return t.Soluk; } }
}

static class Logo
{
    static Image cache;
    public static Image Al()
    {
        if (cache != null) return cache;
        try
        {
            var s = Assembly.GetExecutingAssembly().GetManifestResourceStream("logo96.png");
            if (s != null) cache = Image.FromStream(s);
        }
        catch { }
        return cache;
    }
    public static Icon Ikon()
    {
        try { return Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { return null; }
    }
}

class Uygulama
{
    public string Id, Ad; public bool Varsayilan;
    public Uygulama(string id, string ad, bool v) { Id = id; Ad = ad; Varsayilan = v; }
}

class AnaForm : Form
{
    static readonly string AyarYolu = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeKurulum", "tema.txt");

    static readonly Uygulama[] Uygulamalar = {
        new Uygulama("Word", "Word", true),
        new Uygulama("Excel", "Excel", true),
        new Uygulama("PowerPoint", "PowerPoint", true),
        new Uygulama("Outlook", "Outlook", true),
        new Uygulama("OneNote", "OneNote", false),
        new Uygulama("Access", "Access", false),
        new Uygulama("Publisher", "Publisher", false),
        new Uygulama("Teams", "Teams", false),
        new Uygulama("OneDrive", "OneDrive", false),
    };
    static readonly string[] HepHaric = { "Groove", "Lync", "Bing" };

    readonly string klasor = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
    CheckBox[] kutular;
    Label lblImza, lblBaslik, lblAlt, lblSecim, lblKaynak, lblDurum;
    Button btnKur, btnIndir, btnGuncelle;
    ProgressBar bar;
    Panel pnlKart;
    MenuStrip menu;
    ToolStripMenuItem miAcik, miKoyu;
    Tema tema = Tema.Acik;
    bool calisiyor, hata, basari;

    public AnaForm()
    {
        Text = "Office Kurulum";
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(440, 460);
        Font = new Font("Segoe UI", 10f);
        var ik = Logo.Ikon(); if (ik != null) Icon = ik;

        // Menü
        menu = new MenuStrip();
        var mTema = new ToolStripMenuItem("Tema");
        miAcik = new ToolStripMenuItem("Beyaz (açık)", null, delegate { TemaUygula(Tema.Acik, true); });
        miKoyu = new ToolStripMenuItem("Siyah (koyu)", null, delegate { TemaUygula(Tema.Koyu, true); });
        mTema.DropDownItems.Add(miAcik);
        mTema.DropDownItems.Add(miKoyu);
        var mHak = new ToolStripMenuItem("Hakkında", null, delegate { using (var h = new HakkindaForm(tema)) h.ShowDialog(this); });
        menu.Items.Add(mTema);
        menu.Items.Add(mHak);
        MainMenuStrip = menu;

        int y0 = 34;

        // Başlık: logo + ad
        var pbLogo = new PictureBox { Image = Logo.Al(), SizeMode = PictureBoxSizeMode.Zoom, Location = new Point(20, y0 + 6), Size = new Size(48, 48) };
        Controls.Add(pbLogo);
        lblBaslik = new Label { Text = "Office Kurulum", Font = new Font("Segoe UI", 15f, FontStyle.Bold), Location = new Point(78, y0 + 4), AutoSize = true };
        lblAlt = new Label { Text = "Microsoft 365 ProPlus · 64 bit · Türkçe", Font = new Font("Segoe UI", 9f), Location = new Point(80, y0 + 34), AutoSize = true };
        Controls.Add(lblBaslik); Controls.Add(lblAlt);
        lblImza = new Label { Text = "Önsel", Font = new Font("Segoe UI", 11f, FontStyle.Bold | FontStyle.Italic), AutoSize = false, Size = new Size(120, 24), Location = new Point(300, y0 + 18), TextAlign = ContentAlignment.MiddleRight };
        Controls.Add(lblImza);

        // Program seçimi kartı
        pnlKart = new Panel { Location = new Point(20, y0 + 66), Size = new Size(400, 186) };
        lblSecim = new Label { Text = "Kurulacak programlar", Font = new Font("Segoe UI", 10f, FontStyle.Bold), Location = new Point(12, 10), AutoSize = true, BackColor = Color.Transparent };
        pnlKart.Controls.Add(lblSecim);
        kutular = new CheckBox[Uygulamalar.Length];
        for (int i = 0; i < Uygulamalar.Length; i++)
        {
            int sut = i % 2, sat = i / 2;
            kutular[i] = new CheckBox { Text = Uygulamalar[i].Ad, Checked = Uygulamalar[i].Varsayilan, AutoSize = true, Location = new Point(16 + sut * 190, 40 + sat * 28), BackColor = Color.Transparent };
            pnlKart.Controls.Add(kutular[i]);
        }
        Controls.Add(pnlKart);

        int y = y0 + 264;
        lblKaynak = new Label { Location = new Point(20, y), Size = new Size(400, 22), Font = new Font("Segoe UI", 9f) };
        Controls.Add(lblKaynak);

        btnKur = new Button { Text = "Kur", Location = new Point(20, y + 28), Size = new Size(188, 44), FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 13f, FontStyle.Bold), ForeColor = Color.White, Cursor = Cursors.Hand };
        btnKur.FlatAppearance.BorderSize = 0;
        btnKur.Click += delegate { Baslat(false, false); };
        Controls.Add(btnKur);

        btnIndir = new Button { Text = "İndir", Location = new Point(214, y + 28), Size = new Size(100, 44), FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 10f, FontStyle.Bold), Cursor = Cursors.Hand };
        btnIndir.FlatAppearance.BorderSize = 1;
        btnIndir.Click += delegate { Baslat(true, false); };
        Controls.Add(btnIndir);

        btnGuncelle = new Button { Text = "Güncelle", Location = new Point(320, y + 28), Size = new Size(100, 44), FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI", 10f, FontStyle.Bold), Cursor = Cursors.Hand };
        btnGuncelle.FlatAppearance.BorderSize = 1;
        btnGuncelle.Click += delegate { Baslat(true, true); };
        Controls.Add(btnGuncelle);

        bar = new ProgressBar { Location = new Point(20, y + 80), Size = new Size(400, 6), Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 0, Visible = false };
        Controls.Add(bar);

        lblDurum = new Label { Location = new Point(20, y + 92), Size = new Size(400, 40), Font = new Font("Segoe UI", 9f), Text = "Hazır." };
        Controls.Add(lblDurum);

        Controls.Add(menu);

        FormClosing += (s, e) =>
        {
            if (calisiyor && MessageBox.Show("Kurulum devam ediyor. Pencere kapansın mı? (Kurulum arka planda sürer)", "Office Kurulum",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No) e.Cancel = true;
        };

        TemaUygula(AyarOku() == "koyu" ? Tema.Koyu : Tema.Acik, false);
        DosyaKontrol();
    }

    // ---------- Tema ----------
    void TemaUygula(Tema t, bool kaydet)
    {
        tema = t;
        BackColor = t.Zemin;
        lblBaslik.ForeColor = t.Yazi;
        lblAlt.ForeColor = t.Soluk;
        lblImza.ForeColor = t.Vurgu;
        pnlKart.BackColor = t.Kart;
        lblSecim.ForeColor = t.Yazi;
        foreach (var k in kutular) k.ForeColor = t.Yazi;
        btnKur.BackColor = t.Vurgu;
        btnIndir.BackColor = t.Kart; btnIndir.ForeColor = t.Yazi;
        btnIndir.FlatAppearance.BorderColor = t.Vurgu;
        btnGuncelle.BackColor = t.Kart; btnGuncelle.ForeColor = t.Yazi;
        btnGuncelle.FlatAppearance.BorderColor = t.Vurgu;
        DurumRengi();
        KaynakRengi();

        menu.Renderer = new ToolStripProfessionalRenderer(new MenuRenk(t));
        menu.BackColor = t.Zemin;
        foreach (ToolStripMenuItem m in menu.Items)
        {
            m.ForeColor = t.Yazi;
            foreach (ToolStripItem a in m.DropDownItems) { a.ForeColor = t.Yazi; a.BackColor = t.Kart; }
        }
        miAcik.Checked = t == Tema.Acik;
        miKoyu.Checked = t == Tema.Koyu;
        if (kaydet) AyarYaz(t == Tema.Koyu ? "koyu" : "acik");
    }

    void DurumRengi()
    {
        lblDurum.ForeColor = hata ? Color.FromArgb(228, 0, 43) : basari ? Color.FromArgb(22, 163, 74) : tema.Soluk;
    }

    void KaynakRengi()
    {
        lblKaynak.ForeColor = (YerelVar && File.Exists(SetupYolu)) ? (Eski() ? Color.FromArgb(217, 119, 6) : Color.FromArgb(22, 163, 74)) : tema.Soluk;
    }

    static string AyarOku()
    {
        try { return File.Exists(AyarYolu) ? File.ReadAllText(AyarYolu).Trim() : ""; } catch { return ""; }
    }

    static void AyarYaz(string s)
    {
        try { Directory.CreateDirectory(Path.GetDirectoryName(AyarYolu)); File.WriteAllText(AyarYolu, s); } catch { }
    }

    // ---------- Dosyalar ----------
    bool YerelVar { get { return Directory.Exists(Path.Combine(klasor, "Office", "Data")); } }
    string SetupYolu { get { return Path.Combine(klasor, "setup.exe"); } }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    static extern bool DeleteFile(string path);

    void EngelKaldir()
    {
        try
        {
            DeleteFile(SetupYolu + ":Zone.Identifier");
            string off = Path.Combine(klasor, "Office");
            if (Directory.Exists(off))
                foreach (var f in Directory.GetFiles(off, "*", SearchOption.AllDirectories))
                    DeleteFile(f + ":Zone.Identifier");
        }
        catch { }
    }

    void Gizle()
    {
        try
        {
            if (File.Exists(SetupYolu)) File.SetAttributes(SetupYolu, File.GetAttributes(SetupYolu) | FileAttributes.Hidden);
            string off = Path.Combine(klasor, "Office");
            if (Directory.Exists(off)) { var di = new DirectoryInfo(off); di.Attributes |= FileAttributes.Hidden; }
            string cfg = Path.Combine(klasor, "configuration.xml");
            if (File.Exists(cfg)) File.SetAttributes(cfg, File.GetAttributes(cfg) | FileAttributes.Hidden);
        }
        catch { }
    }

    void DosyaKontrol()
    {
        EngelKaldir();
        Gizle();
        bool zipIci = klasor.IndexOf(Path.GetTempPath().TrimEnd('\\'), StringComparison.OrdinalIgnoreCase) >= 0
                      && !File.Exists(SetupYolu) && !YerelVar;
        if (zipIci)
        {
            lblKaynak.Text = "⚠ Zip'in içinden çalıştırılıyor";
            hata = true;
            lblDurum.Text = "Önce zip'i bir klasöre çıkarın, sonra programı oradan açın.";
            btnKur.Enabled = false; btnIndir.Enabled = false; btnGuncelle.Enabled = false;
            return;
        }
        else if (YerelVar && File.Exists(SetupYolu))
            lblKaynak.Text = KaynakMetni();
        else
            lblKaynak.Text = "● Office dosyaları internetten indirilecek, sonra kurulacak";
        if (!calisiyor) { btnIndir.Enabled = !YerelVar; btnGuncelle.Enabled = YerelVar; }
        KaynakRengi();
        DurumRengi();
    }

    string XmlOlustur(bool indirme)
    {
        var sb = new StringBuilder();
        sb.AppendLine("<Configuration>");
        sb.Append("  <Add OfficeClientEdition=\"64\" Channel=\"Current\"");
        if (indirme) sb.Append(" SourcePath=\"" + System.Security.SecurityElement.Escape(klasor) + "\"");
        else if (YerelVar) sb.Append(" SourcePath=\"" + System.Security.SecurityElement.Escape(klasor) + "\" AllowCdnFallback=\"TRUE\"");
        sb.AppendLine(">");
        sb.AppendLine("    <Product ID=\"O365ProPlusRetail\">");
        sb.AppendLine("      <Language ID=\"tr-tr\" />");
        for (int i = 0; i < Uygulamalar.Length; i++)
            if (!kutular[i].Checked) sb.AppendLine("      <ExcludeApp ID=\"" + Uygulamalar[i].Id + "\" />");
        foreach (var x in HepHaric) sb.AppendLine("      <ExcludeApp ID=\"" + x + "\" />");
        sb.AppendLine("    </Product>");
        sb.AppendLine("  </Add>");
        if (indirme) { sb.AppendLine("</Configuration>"); return sb.ToString(); }
        sb.AppendLine("  <Updates Enabled=\"TRUE\" />");
        sb.AppendLine("  <Display Level=\"Full\" AcceptEULA=\"TRUE\" />");
        sb.AppendLine("  <Property Name=\"FORCEAPPSHUTDOWN\" Value=\"TRUE\" />");
        sb.AppendLine("</Configuration>");
        return sb.ToString();
    }

    // ---------- Kurulum / İndirme ----------
    void Baslat(bool sadeceIndir, bool guncelle)
    {
        if (!sadeceIndir && !kutular.Any(k => k.Checked)) { MessageBox.Show("En az bir program seçin.", "Office Kurulum"); return; }
        hata = false; basari = false;
        btnKur.Enabled = true;
        DosyaKontrol();
        if (!btnKur.Enabled) return;

        if (!YerelVar && !KlasorUygun())
        {
            var c = MessageBox.Show(
                "Office dosyaları (yaklaşık 3-4 GB) bu programın bulunduğu klasöre indirilecek:\n\n" + klasor +
                "\n\nBu klasörde başka dosyalar da var. Dosyaların açıkta kalmaması için programı boş bir klasöre koyup oradan açmanız önerilir." +
                "\n(Örnek: C:\\Office Kurulum)\n\nYine de bu klasöre indirilsin mi?",
                "Office Kurulum - Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (c != DialogResult.Yes) return;
        }

        string calisma = Path.Combine(Path.GetTempPath(), "OfficeKurulum");
        Directory.CreateDirectory(calisma);
        string cfgIndir = Path.Combine(calisma, "indir.xml");
        string cfgKur = Path.Combine(calisma, "configuration.xml");

        calisiyor = true;
        btnKur.Enabled = false; btnIndir.Enabled = false; btnGuncelle.Enabled = false;
        foreach (var k in kutular) k.Enabled = false;
        bar.Visible = true; bar.MarqueeAnimationSpeed = 30;

        string setup = SetupYolu;
        new Thread(() =>
        {
            int kod = -1; string err = null;
            try
            {
                // 1) setup.exe: yoksa indir, "Güncelle"de yenile
                if (guncelle || !File.Exists(setup))
                {
                    Durum("setup.exe indiriliyor…");
                    try
                    {
                        using (var wc = new WebClient())
                        {
                            wc.Headers.Add("User-Agent", "Mozilla/5.0");
                            wc.DownloadFile("https://officecdn.microsoft.com/pr/wsus/setup.exe", setup + ".tmp");
                        }
                        if (File.Exists(setup)) { File.SetAttributes(setup, FileAttributes.Normal); File.Delete(setup); }
                        File.Move(setup + ".tmp", setup);
                        BeginInvoke((Action)Gizle);
                    }
                    catch
                    {
                        try { File.Delete(setup + ".tmp"); } catch { }
                        if (!File.Exists(setup)) throw;
                    }
                }

                // 2) Office dosyaları: yoksa indir, "Güncelle"de en yeni sürüme güncelle
                if (guncelle || !YerelVar)
                {
                    string onceki = SonSurum();
                    File.WriteAllText(cfgIndir, XmlOlusturUI(true), new UTF8Encoding(false));
                    string off = Path.Combine(klasor, "Office");
                    Durum(onceki == null ? "Office dosyaları indiriliyor… (yaklaşık 3-4 GB)" : "Yeni sürüm kontrol ediliyor…");
                    var psi = new ProcessStartInfo(setup, "/download \"" + cfgIndir + "\"") { UseShellExecute = false, WorkingDirectory = klasor, CreateNoWindow = true };
                    using (var p = Process.Start(psi))
                    {
                        while (!p.WaitForExit(2000))
                            Durum((onceki == null ? "Office dosyaları indiriliyor… " : "Güncelleme indiriliyor… ") + Boyut(off));
                        if (p.ExitCode != 0 || !YerelVar)
                        {
                            int ec = p.ExitCode;
                            BeginInvoke((Action)(() => Bitti(ec == 0 ? -1 : ec, ec == 0 ? "Office dosyaları indirilemedi." : null, true)));
                            return;
                        }
                    }
                    EskileriSil();
                    BeginInvoke((Action)(() => { EngelKaldir(); Gizle(); KaynakGuncelle(); }));
                    if (sadeceIndir)
                    {
                        string yeni = SonSurum();
                        string m = (onceki != null && onceki == yeni) ? "✔ Office dosyaları zaten güncel. Sürüm " + yeni
                                 : onceki == null ? "✔ Office dosyaları indirildi. Sürüm " + yeni
                                 : "✔ Güncellendi: " + onceki + " → " + yeni;
                        BeginInvoke((Action)(() => Bitti(0, null, true, m)));
                        return;
                    }
                }

                // 3) Kur
                File.WriteAllText(cfgKur, XmlOlusturUI(false), new UTF8Encoding(false));
                Durum("Kuruluyor (offline)… İlerleme Office penceresinde.");
                var psi2 = new ProcessStartInfo(setup, "/configure \"" + cfgKur + "\"") { UseShellExecute = false, WorkingDirectory = klasor, CreateNoWindow = true };
                using (var p = Process.Start(psi2)) { p.WaitForExit(); kod = p.ExitCode; }
            }
            catch (Exception ex) { err = ex.Message; }
            BeginInvoke((Action)(() => Bitti(kod, err, sadeceIndir)));
        }) { IsBackground = true }.Start();
    }

    // ---------- Sürüm ----------
    string VeriKlasoru { get { return Path.Combine(klasor, "Office", "Data"); } }

    string[] Surumler()
    {
        try
        {
            if (!Directory.Exists(VeriKlasoru)) return new string[0];
            return Directory.GetDirectories(VeriKlasoru)
                .Select(d => Path.GetFileName(d))
                .Where(n => { Version v; return Version.TryParse(n, out v); })
                .OrderBy(n => Version.Parse(n))
                .ToArray();
        }
        catch { return new string[0]; }
    }

    string SonSurum()
    {
        var s = Surumler();
        return s.Length == 0 ? null : s[s.Length - 1];
    }

    DateTime? SurumTarihi()
    {
        try
        {
            string s = SonSurum();
            if (s == null) return null;
            var fs = new DirectoryInfo(Path.Combine(VeriKlasoru, s)).GetFiles("*", SearchOption.AllDirectories);
            if (fs.Length == 0) return Directory.GetLastWriteTime(Path.Combine(VeriKlasoru, s));
            return fs.Max(f => f.LastWriteTime);
        }
        catch { return null; }
    }

    bool Eski()
    {
        var t = SurumTarihi();
        return t.HasValue && (DateTime.Now - t.Value).TotalDays > 45;
    }

    string KaynakMetni()
    {
        string s = SonSurum();
        var t = SurumTarihi();
        string m = "✔ Office dosyaları hazır" + (s != null ? " · " + s : "") + (t.HasValue ? " · " + t.Value.ToString("dd.MM.yyyy") : "");
        if (Eski()) m = "⚠ Office dosyaları eski (" + (t.HasValue ? t.Value.ToString("dd.MM.yyyy") : "") + ") · \"Güncelle\" ile yenileyin";
        return m;
    }

    void EskileriSil()
    {
        var s = Surumler();
        if (s.Length < 2) return;
        string son = s[s.Length - 1];
        Durum("Eski sürüm dosyaları siliniyor…");
        foreach (var v in s.Take(s.Length - 1))
        {
            try
            {
                var di = new DirectoryInfo(Path.Combine(VeriKlasoru, v));
                foreach (var f in di.GetFiles("*", SearchOption.AllDirectories)) f.Attributes = FileAttributes.Normal;
                di.Delete(true);
            }
            catch { }
            try
            {
                foreach (var f in Directory.GetFiles(VeriKlasoru, "*_" + v + ".cab"))
                { File.SetAttributes(f, FileAttributes.Normal); File.Delete(f); }
            }
            catch { }
        }
    }

    bool KlasorUygun()
    {
        try
        {
            string[] bizim = { "setup.exe", "setup.exe.tmp", "configuration.xml", "desktop.ini" };
            string exe = Path.GetFileName(Application.ExecutablePath).ToLowerInvariant();
            foreach (var f in Directory.GetFiles(klasor))
            {
                string n = Path.GetFileName(f).ToLowerInvariant();
                if (n != exe && Array.IndexOf(bizim, n) < 0) return false;
            }
            foreach (var d in Directory.GetDirectories(klasor))
                if (!string.Equals(Path.GetFileName(d), "Office", StringComparison.OrdinalIgnoreCase)) return false;
            return true;
        }
        catch { return true; }
    }

    string XmlOlusturUI(bool indirme)
    {
        return (string)Invoke((Func<string>)(() => XmlOlustur(indirme)));
    }

    void Durum(string m)
    {
        try { BeginInvoke((Action)(() => { lblDurum.Text = m; DurumRengi(); })); } catch { }
    }

    void KaynakGuncelle()
    {
        lblKaynak.Text = KaynakMetni();
        KaynakRengi();
    }

    static string Boyut(string yol)
    {
        try
        {
            if (!Directory.Exists(yol)) return "";
            long t = 0;
            foreach (var f in Directory.GetFiles(yol, "*", SearchOption.AllDirectories))
                try { t += new FileInfo(f).Length; } catch { }
            return (t / 1073741824.0).ToString("0.00") + " GB";
        }
        catch { return ""; }
    }

    void Bitti(int kod, string err, bool sadeceIndir, string mesaj = null)
    {
        calisiyor = false;
        bar.MarqueeAnimationSpeed = 0; bar.Visible = false;
        btnKur.Enabled = true;
        btnIndir.Enabled = !YerelVar; btnGuncelle.Enabled = YerelVar;
        foreach (var k in kutular) k.Enabled = true;
        if (err != null) { hata = true; lblDurum.Text = "Hata: " + err; }
        else if (kod == 0) { basari = true; lblDurum.Text = mesaj ?? (sadeceIndir ? "✔ İndirme tamamlandı." : "✔ Kurulum tamamlandı."); }
        else { hata = true; lblDurum.Text = "✖ " + (sadeceIndir ? "İndirme" : "Kurulum") + " hata verdi. Çıkış kodu: " + kod + "\nAyrıntı: %temp% içindeki en yeni .log dosyası"; }
        DurumRengi();
        KaynakRengi();
    }
}

class HakkindaForm : Form
{
    public HakkindaForm(Tema t)
    {
        Text = "Hakkında";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(340, 260);
        Font = new Font("Segoe UI", 10f);
        BackColor = t.Zemin;
        var ik = Logo.Ikon(); if (ik != null) Icon = ik;

        var pb = new PictureBox { Image = Logo.Al(), SizeMode = PictureBoxSizeMode.Zoom, Size = new Size(80, 80), Location = new Point(130, 20) };
        var ad = new Label { Text = "Office Kurulum", Font = new Font("Segoe UI", 13f, FontStyle.Bold), ForeColor = t.Yazi, TextAlign = ContentAlignment.MiddleCenter, Location = new Point(0, 108), Size = new Size(340, 28) };
        var sur = new Label { Text = "Sürüm 1.4", ForeColor = t.Soluk, TextAlign = ContentAlignment.MiddleCenter, Location = new Point(0, 136), Size = new Size(340, 22) };
        var haz = new Label { Text = "Hazırlayan: Önsel Özden", Font = new Font("Segoe UI", 11f, FontStyle.Bold), ForeColor = t.Yazi, TextAlign = ContentAlignment.MiddleCenter, Location = new Point(0, 166), Size = new Size(340, 24) };
        var tamam = new Button { Text = "Tamam", DialogResult = DialogResult.OK, Size = new Size(100, 32), Location = new Point(120, 210), FlatStyle = FlatStyle.Flat, BackColor = t.Vurgu, ForeColor = Color.White };
        tamam.FlatAppearance.BorderSize = 0;
        AcceptButton = tamam; CancelButton = tamam;
        Controls.AddRange(new Control[] { pb, ad, sur, haz, tamam });
    }
}
