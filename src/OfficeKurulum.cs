using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Collections.Generic;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Office Kurulum")]
[assembly: AssemblyProduct("Office Kurulum")]
[assembly: AssemblyCompany("Önsel Özden")]
[assembly: AssemblyCopyright("Hazırlayan: Önsel Özden © 2026")]
[assembly: AssemblyVersion("1.9.0.0")]
[assembly: AssemblyFileVersion("1.9.0.0")]

class Program
{
    [STAThread]
    static void Main()
    {
        Guncelleme.Basla();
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
        try
        {
            var s = Assembly.GetExecutingAssembly().GetManifestResourceStream("logo.ico");
            if (s != null) return new Icon(s);
        }
        catch { }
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
    YuvarlakButon btnKur, btnOnline, btnIndir, btnGuncelle, btnBastan, sekOnline, sekOffline;
    bool onlineMod;
    Anahtar chkOtomatik;
    Label lblOtomatik;
    Panel pnlDosya;
    Label lblDosya;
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
        ClientSize = new Size(440, 520);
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
        Guncelleme.Bagla(this, menu, () => calisiyor);
        MainMenuStrip = menu;

        int y0 = 34;

        // Başlık: logo + ad
        var pbLogo = new PictureBox { Image = Logo.Al(), SizeMode = PictureBoxSizeMode.Zoom, Location = new Point(20, y0 + 6), Size = new Size(48, 48) };
        Controls.Add(pbLogo);
        lblBaslik = new Label { Text = "Office Kurulum", Font = new Font("Segoe UI", 15f, FontStyle.Bold), Location = new Point(78, y0 + 4), AutoSize = true };
        lblAlt = new Label { Text = "Microsoft 365 ProPlus · 64 bit · Türkçe", Font = new Font("Segoe UI", 9f), Location = new Point(80, y0 + 34), AutoSize = true };
        Controls.Add(lblBaslik); Controls.Add(lblAlt);
        lblImza = new Label { Text = "Önsel", Font = new Font("Segoe UI", 9f, FontStyle.Bold), AutoSize = false, Size = new Size(110, 20), Location = new Point(310, y0 + 2), TextAlign = ContentAlignment.MiddleRight };
        Controls.Add(lblImza);

        // 1) Office dosyaları kartı
        // Sekmeler: Online kur | Offline kur
        sekOnline = new YuvarlakButon { Text = "Online kur", Location = new Point(20, y0 + 66), Size = new Size(196, 36), Font = new Font("Segoe UI", 10f, FontStyle.Bold) };
        sekOffline = new YuvarlakButon { Text = "Offline kur", Location = new Point(224, y0 + 66), Size = new Size(196, 36), Font = new Font("Segoe UI", 10f, FontStyle.Bold) };
        sekOnline.Click += delegate { if (!calisiyor) ModUygula(true, true); };
        sekOffline.Click += delegate { if (!calisiyor) ModUygula(false, true); };
        Controls.Add(sekOnline); Controls.Add(sekOffline);

        pnlDosya = new Panel { Location = new Point(20, y0 + 112), Size = new Size(400, 112) };
        lblDosya = new Label { Text = "1 · Office dosyaları", Font = new Font("Segoe UI", 10f, FontStyle.Bold), Location = new Point(12, 10), AutoSize = true, BackColor = Color.Transparent };
        lblKaynak = new Label { Location = new Point(14, 34), Size = new Size(376, 20), Font = new Font("Segoe UI", 9f), BackColor = Color.Transparent };
        btnIndir = IkincilButon("İndir", new Point(12, 62), 120);
        btnGuncelle = IkincilButon("Güncelle", new Point(140, 62), 120);
        btnBastan = IkincilButon("Kontrol et", new Point(268, 62), 120);
        btnIndir.Click += delegate { Baslat(true, false, false); };
        btnGuncelle.Click += delegate { Baslat(true, true, false); };
        btnBastan.Click += delegate { Kontrol(); };
        pnlDosya.Controls.AddRange(new Control[] { lblDosya, lblKaynak, btnIndir, btnGuncelle, btnBastan });
        Controls.Add(pnlDosya);

        // 2) Kurulum kartı
        pnlKart = new Panel { Location = new Point(20, y0 + 188), Size = new Size(400, 226) };
        lblSecim = new Label { Text = "2 · Kurulum", Font = new Font("Segoe UI", 10f, FontStyle.Bold), Location = new Point(12, 10), AutoSize = true, BackColor = Color.Transparent };
        pnlKart.Controls.Add(lblSecim);
        kutular = new CheckBox[Uygulamalar.Length];
        for (int i = 0; i < Uygulamalar.Length; i++)
        {
            int sut = i % 2, sat = i / 2;
            kutular[i] = new CheckBox { Text = Uygulamalar[i].Ad, Checked = Uygulamalar[i].Varsayilan, AutoSize = true, Location = new Point(16 + sut * 190, 38 + sat * 26), BackColor = Color.Transparent };
            pnlKart.Controls.Add(kutular[i]);
        }
        btnKur = AnaButon("Kur", new Point(12, 172), 130);
        btnKur.Click += delegate { Baslat(false, false, false); };
        btnOnline = AnaButon("Kur", new Point(12, 172), 376);
        btnOnline.Click += delegate { OnlineKur(); };
        chkOtomatik = new Anahtar { Location = new Point(160, 182), Checked = OtomatikOku() };
        lblOtomatik = new Label { Text = "İndirme / güncelleme bitince\notomatik kur", AutoSize = true, Location = new Point(204, 175), BackColor = Color.Transparent, Font = new Font("Segoe UI", 9f), Cursor = Cursors.Hand };
        lblOtomatik.Click += delegate { if (chkOtomatik.Enabled) chkOtomatik.Checked = !chkOtomatik.Checked; };
        chkOtomatik.CheckedChanged += delegate { OtomatikYaz(chkOtomatik.Checked); };
        pnlKart.Controls.AddRange(new Control[] { btnKur, btnOnline, chkOtomatik, lblOtomatik });
        Controls.Add(pnlKart);

        int y = y0 + 424;
        bar = new ProgressBar { Location = new Point(20, y), Size = new Size(400, 6), Style = ProgressBarStyle.Marquee, MarqueeAnimationSpeed = 0, Visible = false };
        Controls.Add(bar);

        lblDurum = new Label { Location = new Point(20, y + 12), Size = new Size(400, 40), Font = new Font("Segoe UI", 9f), Text = "Hazır." };
        Controls.Add(lblDurum);

        Controls.Add(menu);

        FormClosing += (s, e) =>
        {
            if (calisiyor && MessageBox.Show("Kurulum devam ediyor. Pencere kapansın mı? (Kurulum arka planda sürer)", "Office Kurulum",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No) e.Cancel = true;
        };

        TemaUygula(AyarOku() == "koyu" ? Tema.Koyu : Tema.Acik, false);
        DosyaKontrol();
        ModUygula(ModOku(), false);
        OnlineKontrolBaslat();
    }

    YuvarlakButon IkincilButon(string metin, Point yer, int gen)
    {
        var b = new YuvarlakButon { Text = metin, Location = yer, Size = new Size(gen, 36), Font = new Font("Segoe UI", 9.5f, FontStyle.Bold) };
        b.EnabledChanged += delegate { if (lblDurum != null) ButonRenkleri(); };
        return b;
    }

    YuvarlakButon AnaButon(string metin, Point yer, int gen)
    {
        var b = new YuvarlakButon { Text = metin, Location = yer, Size = new Size(gen, 40), Font = new Font("Segoe UI", 10f, FontStyle.Bold) };
        b.EnabledChanged += delegate { if (lblDurum != null) ButonRenkleri(); };
        return b;
    }

    void ButonRenkleri()
    {
        var t = tema;
        bool koyu = t == Tema.Koyu;
        Color pasifZemin = koyu ? Color.FromArgb(36, 41, 50) : Color.FromArgb(228, 231, 236);
        Color pasifYazi = koyu ? Color.FromArgb(95, 103, 117) : Color.FromArgb(155, 162, 175);
        Color ikinciZemin = koyu ? Color.FromArgb(27, 38, 58) : Color.FromArgb(226, 235, 255);
        Color ikinciYazi = koyu ? Color.FromArgb(90, 150, 255) : t.Vurgu;
        foreach (var b in new[] { btnKur, btnOnline })
        {
            b.Zemin = b.Enabled ? t.Vurgu : pasifZemin;
            b.Yazi = b.Enabled ? Color.White : pasifYazi;
            b.Invalidate();
        }
        foreach (var b in new[] { btnIndir, btnGuncelle, btnBastan })
        {
            b.Zemin = b.Enabled ? ikinciZemin : pasifZemin;
            b.Yazi = b.Enabled ? ikinciYazi : pasifYazi;
            b.Invalidate();
        }
    }

    YuvarlakButon[] Butonlar { get { return new[] { btnKur, btnOnline, btnIndir, btnGuncelle, btnBastan }; } }

    // ---------- Tema ----------
    void TemaUygula(Tema t, bool kaydet)
    {
        tema = t;
        BackColor = t.Zemin;
        lblBaslik.ForeColor = t.Yazi;
        lblAlt.ForeColor = t.Soluk;
        lblImza.ForeColor = t.Soluk;
        pnlKart.BackColor = t.Kart;
        lblSecim.ForeColor = t.Yazi;
        foreach (var k in kutular) k.ForeColor = t.Yazi;
        lblOtomatik.ForeColor = t.Yazi;
        chkOtomatik.Acik = t.Vurgu;
        chkOtomatik.Kapali = t == Tema.Koyu ? Color.FromArgb(60, 66, 78) : Color.FromArgb(200, 205, 214);
        chkOtomatik.Invalidate();
        pnlDosya.BackColor = t.Kart;
        lblDosya.ForeColor = t.Yazi;
        ButonRenkleri();
        SekmeRenkleri();
        DurumRengi();
        KaynakRengi();

        menu.Renderer = new ToolStripProfessionalRenderer(new MenuRenk(t));
        menu.BackColor = t.Zemin;
        foreach (ToolStripItem i_ in menu.Items)
        { var m = i_ as ToolStripMenuItem; if (m == null) continue;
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

    static readonly string OtoYolu = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeKurulum", "otomatik.txt");
    static bool OtomatikOku()
    {
        try { return !File.Exists(OtoYolu) || File.ReadAllText(OtoYolu).Trim() != "0"; } catch { return true; }
    }
    static void OtomatikYaz(bool v)
    {
        try { Directory.CreateDirectory(Path.GetDirectoryName(OtoYolu)); File.WriteAllText(OtoYolu, v ? "1" : "0"); } catch { }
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
            foreach (var b in Butonlar) b.Enabled = false;
            return;
        }
        else if (YerelVar && File.Exists(SetupYolu))
            lblKaynak.Text = KaynakMetni();
        else
            lblKaynak.Text = "● Office dosyaları henüz indirilmemiş";
        if (!calisiyor) SecenekDurumu();
        KaynakRengi();
        DurumRengi();
    }

    string XmlOlustur(bool indirme, string surum = null, bool cevrimici = false)
    {
        var sb = new StringBuilder();
        sb.AppendLine("<Configuration>");
        sb.Append("  <Add OfficeClientEdition=\"64\" Channel=\"Current\"");
        if (surum != null) sb.Append(" Version=\"" + surum + "\"");
        if (indirme) sb.Append(" SourcePath=\"" + System.Security.SecurityElement.Escape(klasor) + "\"");
        else if (YerelVar && !cevrimici) sb.Append(" SourcePath=\"" + System.Security.SecurityElement.Escape(klasor) + "\" AllowCdnFallback=\"TRUE\"");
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
    void SecenekDurumu()
    {
        bool var = YerelVar && File.Exists(SetupYolu);
        btnIndir.Enabled = !var;
        btnGuncelle.Enabled = var; btnBastan.Enabled = var;
        btnKur.Enabled = var;
        btnOnline.Enabled = true;
    }

    static readonly string ModYolu = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeKurulum", "mod.txt");
    static bool ModOku() { try { return File.Exists(ModYolu) && File.ReadAllText(ModYolu).Trim() == "online"; } catch { return false; } }
    static void ModYaz(bool o) { try { Directory.CreateDirectory(Path.GetDirectoryName(ModYolu)); File.WriteAllText(ModYolu, o ? "online" : "offline"); } catch { } }

    void ModUygula(bool online, bool kaydet)
    {
        onlineMod = online;
        int y0 = 34;
        pnlDosya.Visible = !online;
        btnKur.Visible = !online; chkOtomatik.Visible = !online; lblOtomatik.Visible = !online;
        btnOnline.Visible = online;
        pnlKart.Location = new Point(20, online ? y0 + 112 : y0 + 234);
        lblSecim.Text = online ? "Kurulacak programlar" : "2 · Kurulum";
        int y = pnlKart.Bottom + 10;
        bar.Location = new Point(20, y);
        lblDurum.Location = new Point(20, y + 12);
        ClientSize = new Size(440, y + 58);
        if (!calisiyor && !hata && !basari)
            lblDurum.Text = online ? "Office dosyaları saklanmadan internetten kurulur." : "Hazır.";
        SekmeRenkleri();
        if (kaydet) ModYaz(online);
    }

    void SekmeRenkleri()
    {
        if (sekOnline == null) return;
        var t = tema;
        bool koyu = t == Tema.Koyu;
        Color pasifZemin = koyu ? Color.FromArgb(30, 35, 44) : Color.FromArgb(234, 237, 242);
        Color pasifYazi = koyu ? Color.FromArgb(152, 162, 179) : Color.FromArgb(90, 98, 112);
        sekOnline.Zemin = onlineMod ? t.Vurgu : pasifZemin; sekOnline.Yazi = onlineMod ? Color.White : pasifYazi;
        sekOffline.Zemin = !onlineMod ? t.Vurgu : pasifZemin; sekOffline.Yazi = !onlineMod ? Color.White : pasifYazi;
        sekOnline.Invalidate(); sekOffline.Invalidate();
    }

    // Office dosyalarını saklamadan doğrudan internetten kurar
    void OnlineKur()
    {
        if (!kutular.Any(k => k.Checked)) { MessageBox.Show("En az bir program seçin.", "Office Kurulum"); return; }
        hata = false; basari = false;
        calisiyor = true;
        foreach (var b in Butonlar) b.Enabled = false;
        foreach (var k in kutular) k.Enabled = false;
        chkOtomatik.Enabled = false;
        bar.Visible = true; bar.MarqueeAnimationSpeed = 30;
        string calisma = Path.Combine(Path.GetTempPath(), "OfficeKurulum");
        Directory.CreateDirectory(calisma);
        string cfg = Path.Combine(calisma, "online.xml");
        File.WriteAllText(cfg, XmlOlustur(false, null, true), new UTF8Encoding(false));

        new Thread(() =>
        {
            int kod = -1; string err = null;
            try
            {
                string setup = SetupYolu;
                if (!File.Exists(setup))
                {
                    setup = Path.Combine(calisma, "setup.exe");
                    Durum("Hazırlanıyor…");
                    using (var wc = new WebClient())
                    {
                        wc.Headers.Add("User-Agent", "Mozilla/5.0");
                        wc.DownloadFile("https://officecdn.microsoft.com/pr/wsus/setup.exe", setup + ".tmp");
                    }
                    if (File.Exists(setup)) File.Delete(setup);
                    File.Move(setup + ".tmp", setup);
                }
                Durum("Kuruluyor (internetten)… İlerleme Office penceresinde.");
                var psi = new ProcessStartInfo(setup, "/configure \"" + cfg + "\"") { UseShellExecute = false, WorkingDirectory = calisma, CreateNoWindow = true };
                using (var p = Process.Start(psi)) { p.WaitForExit(); kod = p.ExitCode; }
            }
            catch (Exception ex) { err = ex.Message; }
            BeginInvoke((Action)(() => { Bitti(kod, err, false, kod == 0 && err == null ? "✔ Kurulum tamamlandı." : null); chkOtomatik.Enabled = true; }));
        }) { IsBackground = true }.Start();
    }

    void Baslat(bool sadeceIndir, bool guncelle, bool bastan)
    {
        if (bastan && YerelVar && MessageBox.Show("Mevcut Office dosyaları silinip baştan indirilecek (yaklaşık 3-4 GB). Devam edilsin mi?", "Office Kurulum",
            MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        if (!sadeceIndir && !kutular.Any(k => k.Checked)) { MessageBox.Show("En az bir program seçin.", "Office Kurulum"); return; }
        hata = false; basari = false;
        DosyaKontrol();
        if (!Butonlar.Any(b => b.Enabled)) return;

        if ((bastan || !YerelVar) && !KlasorUygun())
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
        foreach (var b in Butonlar) b.Enabled = false;
        if (!sadeceIndir)
        {
            foreach (var k in kutular) k.Enabled = false;
            chkOtomatik.Enabled = false;
        }
        bar.Visible = true; bar.MarqueeAnimationSpeed = 30;

        string setup = SetupYolu;
        new Thread(() =>
        {
            bool otomatik = false;
            int kod = -1; string err = null;
            try
            {
                // 0) Güncelle: önce Microsoft'taki son sürüme bak, aynıysa hiçbir şey indirme
                string online = null;
                bool atla = false;
                if (guncelle)
                {
                    Durum("Microsoft'taki son sürüm kontrol ediliyor…");
                    online = OnlineSurum();
                    string yerel = SonSurum();
                    if (online != null) onlineSurum = online;
                    if (online != null && yerel != null && Version.Parse(online) <= Version.Parse(yerel) && YerelVar && File.Exists(setup))
                        atla = true;
                }

                // 1) setup.exe: yoksa indir, güncellemede yenile
                if (!atla && (guncelle || bastan || !File.Exists(setup)))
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

                // 2) Office dosyaları: yoksa indir, güncellemede en yeni sürüme güncelle
                if (bastan)
                {
                    string offSil = Path.Combine(klasor, "Office");
                    if (Directory.Exists(offSil))
                    {
                        Durum("Eski Office dosyaları siliniyor…");
                        var di = new DirectoryInfo(offSil);
                        foreach (var f in di.GetFiles("*", SearchOption.AllDirectories)) f.Attributes = FileAttributes.Normal;
                        di.Attributes = FileAttributes.Directory;
                        di.Delete(true);
                    }
                }

                if (atla && sadeceIndir)
                {
                    bool anahtar = false, secim = false;
                    Invoke((Action)(() => { anahtar = chkOtomatik.Checked; secim = kutular.Any(k => k.Checked); }));
                    otomatik = anahtar && secim;
                    if (!otomatik)
                    {
                        string m = "✔ Office dosyaları zaten güncel (" + online + "). İndirme yapılmadı.";
                        if (anahtar) m += "\nProgram seçilmediği için kurulum yapılmadı.";
                        BeginInvoke((Action)(() => { KaynakGuncelle(); Bitti(0, null, true, m); }));
                        return;
                    }
                    Invoke((Action)(() => { foreach (var k in kutular) k.Enabled = false; chkOtomatik.Enabled = false; }));
                }

                if (!atla && (guncelle || bastan || !YerelVar))
                {
                    string onceki = SonSurum();
                    File.WriteAllText(cfgIndir, XmlOlusturUI(true, online), new UTF8Encoding(false));
                    string off = Path.Combine(klasor, "Office");
                    long ilk = BoyutByte(off);
                    Durum(onceki == null ? "Office dosyaları indiriliyor… (yaklaşık 3-4 GB)" : "Yeni sürüm indiriliyor: " + onceki + " → " + online);
                    var psi = new ProcessStartInfo(setup, "/download \"" + cfgIndir + "\"") { UseShellExecute = false, WorkingDirectory = klasor, CreateNoWindow = true };
                    using (var p = Process.Start(psi))
                    {
                        while (!p.WaitForExit(2000))
                            Durum((onceki == null ? "Office dosyaları indiriliyor… " : "Yeni sürüm indiriliyor… ") + GB(Math.Max(0, BoyutByte(off) - ilk)));
                        if (p.ExitCode != 0 || !YerelVar)
                        {
                            int ec = p.ExitCode;
                            BeginInvoke((Action)(() => Bitti(ec == 0 ? -1 : ec, ec == 0 ? "Office dosyaları indirilemedi." : null, true)));
                            return;
                        }
                    }
                    EskileriSil();
                    KayitYaz();
                    BeginInvoke((Action)(() => { EngelKaldir(); Gizle(); KaynakGuncelle(); }));
                    if (sadeceIndir)
                    {
                        // Karar indirme bittiği an verilir: anahtar o anda açıksa kurulum başlar
                        bool anahtar = false, secim = false;
                        Invoke((Action)(() => { anahtar = chkOtomatik.Checked; secim = kutular.Any(k => k.Checked); }));
                        otomatik = anahtar && secim;
                        if (otomatik)
                            Invoke((Action)(() => { foreach (var k in kutular) k.Enabled = false; chkOtomatik.Enabled = false; }));
                    }
                    if (sadeceIndir && !otomatik)
                    {
                        string yeni = SonSurum();
                        string m = (onceki != null && onceki == yeni) ? "✔ Office dosyaları zaten güncel. Sürüm " + yeni
                                 : onceki == null ? "✔ Office dosyaları indirildi. Sürüm " + yeni
                                 : "✔ Güncellendi: " + onceki + " → " + yeni;
                        bool anahtarAcik = false;
                        Invoke((Action)(() => anahtarAcik = chkOtomatik.Checked));
                        if (anahtarAcik) m += "\nProgram seçilmediği için kurulum yapılmadı.";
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
            BeginInvoke((Action)(() => Bitti(kod, err, sadeceIndir && !otomatik)));
        }) { IsBackground = true }.Start();
    }

    // ---------- Hash kontrolü ----------
    string KayitYolu { get { return Path.Combine(klasor, "Office", "kontrol.sha256"); } }

    static string Hash(string yol)
    {
        using (var sha = SHA256.Create())
        using (var f = File.OpenRead(yol))
            return BitConverter.ToString(sha.ComputeHash(f)).Replace("-", "").ToLowerInvariant();
    }

    List<string> OfficeDosyalari()
    {
        string off = Path.Combine(klasor, "Office");
        return Directory.GetFiles(off, "*", SearchOption.AllDirectories)
            .Where(f => !string.Equals(f, KayitYolu, StringComparison.OrdinalIgnoreCase))
            .Select(f => f.Substring(off.Length + 1))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList();
    }

    // Arka plan iş parçacığında çağrılır
    void KayitYaz()
    {
        string off = Path.Combine(klasor, "Office");
        var dosyalar = OfficeDosyalari();
        long toplam = dosyalar.Sum(f => new FileInfo(Path.Combine(off, f)).Length), biten = 0;
        var sb = new StringBuilder();
        foreach (var f in dosyalar)
        {
            string tam = Path.Combine(off, f);
            Durum("Doğrulama kaydı hazırlanıyor… %" + (toplam == 0 ? 100 : biten * 100 / toplam));
            sb.AppendLine(Hash(tam) + "  " + new FileInfo(tam).Length + "  " + f);
            biten += new FileInfo(tam).Length;
        }
        if (File.Exists(KayitYolu)) File.SetAttributes(KayitYolu, FileAttributes.Normal);
        File.WriteAllText(KayitYolu, sb.ToString(), new UTF8Encoding(false));
        File.SetAttributes(KayitYolu, FileAttributes.Hidden);
    }

    bool Sor(string metin)
    {
        return (bool)Invoke((Func<bool>)(() => MessageBox.Show(this, metin, "Office Kurulum", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes));
    }

    void Kontrol()
    {
        hata = false; basari = false;
        DosyaKontrol();
        if (!YerelVar) return;
        calisiyor = true;
        foreach (var b in Butonlar) b.Enabled = false;
        foreach (var k in kutular) k.Enabled = false;
        chkOtomatik.Enabled = false;
        bar.Visible = true; bar.MarqueeAnimationSpeed = 30;

        new Thread(() =>
        {
            try
            {
                string off = Path.Combine(klasor, "Office");
                var bozuk = new List<string>();
                int adet = 0;
                if (!File.Exists(KayitYolu))
                {
                    if (!Sor("Bu dosyalar için doğrulama kaydı yok (programın eski sürümüyle ya da elle indirilmiş).\n\nEksik dosyalar tamamlanıp doğrulama kaydı oluşturulsun mu?"))
                    { BeginInvoke((Action)(() => Bitti(0, null, true, "Kontrol iptal edildi."))); return; }
                }
                else
                {
                    var satirlar = File.ReadAllLines(KayitYolu).Where(l => l.Trim().Length > 0).ToList();
                    long toplam = 0;
                    foreach (var l in satirlar) { var p = l.Split(new[] { "  " }, 3, StringSplitOptions.None); long n; if (p.Length == 3 && long.TryParse(p[1], out n)) toplam += n; }
                    long biten = 0;
                    foreach (var l in satirlar)
                    {
                        var p = l.Split(new[] { "  " }, 3, StringSplitOptions.None);
                        if (p.Length != 3) continue;
                        adet++;
                        string tam = Path.Combine(off, p[2]);
                        Durum("Dosyalar kontrol ediliyor… %" + (toplam == 0 ? 100 : biten * 100 / toplam) + "  (" + adet + "/" + satirlar.Count + ")");
                        long boyut; long.TryParse(p[1], out boyut);
                        if (!File.Exists(tam) || new FileInfo(tam).Length != boyut || Hash(tam) != p[0]) bozuk.Add(p[2]);
                        biten += boyut;
                    }
                    if (bozuk.Count == 0)
                    {
                        string m = "✔ Tüm dosyalar sağlam (" + adet + " dosya).";
                        BeginInvoke((Action)(() => Bitti(0, null, true, m)));
                        return;
                    }
                    string liste = string.Join("\n", bozuk.Take(8).ToArray()) + (bozuk.Count > 8 ? "\n…" : "");
                    if (!Sor(bozuk.Count + " dosya bozuk ya da eksik:\n\n" + liste + "\n\nSadece bu dosyalar yeniden indirilsin mi?"))
                    {
                        string m = "✖ " + bozuk.Count + " dosya bozuk ya da eksik. Onarılmadı.";
                        BeginInvoke((Action)(() => { Bitti(0, null, true, m); hata = true; basari = false; DurumRengi(); }));
                        return;
                    }
                    foreach (var b in bozuk)
                    {
                        string tam = Path.Combine(off, b);
                        try { if (File.Exists(tam)) { File.SetAttributes(tam, FileAttributes.Normal); File.Delete(tam); } } catch { }
                    }
                }

                // Eksikleri aynı sürümden tamamla
                string surum = SonSurum();
                if (!File.Exists(SetupYolu)) throw new Exception("setup.exe bulunamadı.");
                string calisma = Path.Combine(Path.GetTempPath(), "OfficeKurulum");
                Directory.CreateDirectory(calisma);
                string cfg = Path.Combine(calisma, "onar.xml");
                File.WriteAllText(cfg, XmlOlusturUI(true, surum), new UTF8Encoding(false));
                Durum("Eksik dosyalar indiriliyor…");
                var psi = new ProcessStartInfo(SetupYolu, "/download \"" + cfg + "\"") { UseShellExecute = false, WorkingDirectory = klasor, CreateNoWindow = true };
                int kod;
                using (var p = Process.Start(psi)) { while (!p.WaitForExit(2000)) Durum("Eksik dosyalar indiriliyor… " + Boyut(off)); kod = p.ExitCode; }
                if (kod != 0) { BeginInvoke((Action)(() => Bitti(kod, null, true))); return; }
                KayitYaz();
                string son = bozuk.Count > 0 ? "✔ " + bozuk.Count + " dosya onarıldı, doğrulama kaydı güncellendi." : "✔ Eksikler tamamlandı, doğrulama kaydı oluşturuldu.";
                BeginInvoke((Action)(() => { EngelKaldir(); Gizle(); KaynakGuncelle(); Bitti(0, null, true, son); }));
            }
            catch (Exception ex) { string e = ex.Message; BeginInvoke((Action)(() => Bitti(-1, e, true))); }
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

    volatile string onlineSurum;

    bool Eski()
    {
        string s = SonSurum(), o = onlineSurum;
        if (s != null && o != null) return Version.Parse(o) > Version.Parse(s);
        var t = SurumTarihi();
        return t.HasValue && (DateTime.Now - t.Value).TotalDays > 45;
    }

    void OnlineKontrolBaslat()
    {
        new Thread(() =>
        {
            string o = OnlineSurum();
            if (o == null) return;
            onlineSurum = o;
            try { BeginInvoke((Action)(() => { if (!calisiyor && YerelVar && File.Exists(SetupYolu)) KaynakGuncelle(); })); } catch { }
        }) { IsBackground = true }.Start();
    }

    string KaynakMetni()
    {
        string s = SonSurum();
        var t = SurumTarihi();
        string m = "✔ Office dosyaları hazır" + (s != null ? " · " + s : "") + (t.HasValue ? " · " + t.Value.ToString("dd.MM.yyyy") : "");
        string o = onlineSurum;
        if (Eski())
            m = o != null && s != null && Version.Parse(o) > Version.Parse(s)
                ? "⚠ Yeni sürüm var: " + o + " (sizdeki " + s + ") · \"Güncelle\""
                : "⚠ Office dosyaları eski (" + (t.HasValue ? t.Value.ToString("dd.MM.yyyy") : "") + ") · \"Güncelle\" ile yenileyin";
        else if (o != null && s != null) m += " · güncel";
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

    string XmlOlusturUI(bool indirme, string surum = null)
    {
        return (string)Invoke((Func<string>)(() => XmlOlustur(indirme, surum)));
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

    static long BoyutByte(string yol)
    {
        long t = 0;
        try
        {
            if (!Directory.Exists(yol)) return 0;
            foreach (var f in Directory.GetFiles(yol, "*", SearchOption.AllDirectories))
                try { t += new FileInfo(f).Length; } catch { }
        }
        catch { }
        return t;
    }

    static string GB(long b) { return (b / 1073741824.0).ToString("0.00") + " GB"; }

    // Microsoft'taki en son sürüm (Current kanalı, 64 bit). Bulunamazsa null.
    static string OnlineSurum()
    {
        try
        {
            var r = (HttpWebRequest)WebRequest.Create("https://config.office.com/api/filelist?channel=Current&arch=x64");
            r.Timeout = 15000; r.ReadWriteTimeout = 15000; r.UserAgent = "Mozilla/5.0";
            using (var c = r.GetResponse())
            using (var sr = new StreamReader(c.GetResponseStream()))
            {
                var m = System.Text.RegularExpressions.Regex.Match(sr.ReadToEnd(), "\"version\"\\s*:\\s*\"([0-9.]+)\"");
                if (m.Success) { Version v; if (Version.TryParse(m.Groups[1].Value, out v)) return m.Groups[1].Value; }
            }
        }
        catch { }
        return null;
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
        foreach (var k in kutular) k.Enabled = true;
        chkOtomatik.Enabled = true;
        SecenekDurumu();
        if (err != null) { hata = true; lblDurum.Text = "Hata: " + err; }
        else if (kod == 0) { basari = true; lblDurum.Text = mesaj ?? (sadeceIndir ? "✔ İndirme tamamlandı." : "✔ Kurulum tamamlandı."); }
        else { hata = true; lblDurum.Text = "✖ " + (sadeceIndir ? "İndirme" : "Kurulum") + " hata verdi. Çıkış kodu: " + kod + "\nAyrıntı: %temp% içindeki en yeni .log dosyası"; }
        DurumRengi();
        KaynakRengi();
    }
}

class Anahtar : Control
{
    bool deger;
    public Color Acik = Color.FromArgb(10, 92, 255), Kapali = Color.FromArgb(200, 205, 214);
    public event EventHandler CheckedChanged;
    public bool Checked
    {
        get { return deger; }
        set { if (deger == value) return; deger = value; Invalidate(); if (CheckedChanged != null) CheckedChanged(this, EventArgs.Empty); }
    }

    public Anahtar()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        Size = new Size(38, 22);
        Cursor = Cursors.Hand;
    }

    protected override void OnClick(EventArgs e) { if (Enabled) Checked = !Checked; base.OnClick(e); }
    protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(Parent != null ? Parent.BackColor : BackColor);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        float w = Width - 1, h = Height - 1;
        Color z = deger ? Acik : Kapali;
        if (!Enabled) z = Color.FromArgb(120, z);
        using (var yol = new GraphicsPath())
        {
            yol.AddArc(0, 0, h, h, 90, 180);
            yol.AddArc(w - h, 0, h, h, 270, 180);
            yol.CloseFigure();
            using (var f = new SolidBrush(z)) g.FillPath(f, yol);
        }
        float d = h - 6, x = deger ? w - h + 3 : 3;
        using (var f = new SolidBrush(Color.White)) g.FillEllipse(f, x, 3, d, d);
    }
}

class YuvarlakButon : Button
{
    public Color Zemin = Color.FromArgb(10, 92, 255), Yazi = Color.White;
    public int Yaricap = 9;
    bool ustunde, basili;

    public YuvarlakButon()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        Cursor = Cursors.Hand;
    }

    protected override void OnMouseEnter(EventArgs e) { ustunde = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { ustunde = false; basili = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnMouseDown(MouseEventArgs e) { basili = true; Invalidate(); base.OnMouseDown(e); }
    protected override void OnMouseUp(MouseEventArgs e) { basili = false; Invalidate(); base.OnMouseUp(e); }

    static Color Ton(Color c, int d)
    {
        return Color.FromArgb(c.A, Math.Max(0, Math.Min(255, c.R + d)), Math.Max(0, Math.Min(255, c.G + d)), Math.Max(0, Math.Min(255, c.B + d)));
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(Parent != null ? Parent.BackColor : BackColor);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
        float d = Yaricap * 2;
        using (var yol = new GraphicsPath())
        {
            yol.AddArc(r.X, r.Y, d, d, 180, 90);
            yol.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            yol.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            yol.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            yol.CloseFigure();
            Color z = Zemin;
            if (Enabled && basili) z = Ton(z, -18);
            else if (Enabled && ustunde) z = Ton(z, 14);
            using (var f = new SolidBrush(z)) g.FillPath(f, yol);
        }
        TextRenderer.DrawText(g, Text, Font, ClientRectangle, Yazi, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
        if (Focused && ShowFocusCues)
        {
            var fr = ClientRectangle; fr.Inflate(-4, -4);
            ControlPaint.DrawFocusRectangle(g, fr);
        }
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
        var sur = new Label { Text = "Sürüm 1.9", ForeColor = t.Soluk, TextAlign = ContentAlignment.MiddleCenter, Location = new Point(0, 136), Size = new Size(340, 22) };
        var haz = new Label { Text = "Hazırlayan: Önsel Özden", Font = new Font("Segoe UI", 11f, FontStyle.Bold), ForeColor = t.Yazi, TextAlign = ContentAlignment.MiddleCenter, Location = new Point(0, 166), Size = new Size(340, 24) };
        var tamam = new Button { Text = "Tamam", DialogResult = DialogResult.OK, Size = new Size(100, 32), Location = new Point(120, 210), FlatStyle = FlatStyle.Flat, BackColor = t.Vurgu, ForeColor = Color.White };
        tamam.FlatAppearance.BorderSize = 0;
        AcceptButton = tamam; CancelButton = tamam;
        Controls.AddRange(new Control[] { pb, ad, sur, haz, tamam });
    }
}
