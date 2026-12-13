
#nullable disable
using System.Data;
using Npgsql;

namespace DiziFilmApp;

internal static class Program
{
    [STAThread]
    static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new AnaForm());
    }
}

public class AnaForm : Form
{
    // >>> SIFRENI BURAYA YAZ <<<
    const string ConnStr = "Host=localhost;Port=5432;Database=dizifilm;Username=postgres;Password=n101392";

    // ------------------------------------------------------------------
    // Ortak yardimcilar (veritabani erisimi)
    // ------------------------------------------------------------------
    static DataTable Sorgu(string sql, params (string ad, object deger)[] prm)
    {
        try
        {
            using var conn = new NpgsqlConnection(ConnStr);
            conn.Open();
            using var cmd = new NpgsqlCommand(sql, conn);
            foreach (var (ad, deger) in prm)
                cmd.Parameters.AddWithValue(ad, deger ?? DBNull.Value);
            var dt = new DataTable();
            dt.Load(cmd.ExecuteReader());
            return dt;
        }
        catch (PostgresException ex) { Hata(ex.MessageText); return null; }
        catch (Exception ex) { Hata(ex.Message); return null; }
    }

    static bool Calistir(string sql, params (string ad, object deger)[] prm)
    {
        try
        {
            using var conn = new NpgsqlConnection(ConnStr);
            conn.Open();
            using var cmd = new NpgsqlCommand(sql, conn);
            foreach (var (ad, deger) in prm)
                cmd.Parameters.AddWithValue(ad, deger ?? DBNull.Value);
            cmd.ExecuteNonQuery();
            return true;
        }
        catch (PostgresException ex) { Hata(ex.MessageText); return false; }   // trigger mesajlari burada gorunur
        catch (Exception ex) { Hata(ex.Message); return false; }
    }

    static void Hata(string m) => MessageBox.Show(m, "Veritabani Mesaji", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    static void Bilgi(string m) => MessageBox.Show(m, "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
    static bool Onay(string m) => MessageBox.Show(m, "Onay", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;

    // ------------------------------------------------------------------
    // Arayuz yardimcilari
    // ------------------------------------------------------------------
    static DataGridView YeniGrid() => new DataGridView
    {
        Dock = DockStyle.Fill,
        ReadOnly = true,
        AllowUserToAddRows = false,
        SelectionMode = DataGridViewSelectionMode.FullRowSelect,
        MultiSelect = false,
        AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
        RowHeadersVisible = false
    };
    static FlowLayoutPanel YeniPanel() => new FlowLayoutPanel
    {
        Dock = DockStyle.Top,
        AutoSize = true,
        AutoSizeMode = AutoSizeMode.GrowAndShrink,
        Padding = new Padding(6)
    };
    static Label Etiket(string t) => new Label { Text = t, AutoSize = true, Margin = new Padding(8, 8, 2, 0) };
    static TextBox Kutu(int w) => new TextBox { Width = w, Margin = new Padding(2, 4, 2, 0) };
    static ComboBox Kombo(int w) => new ComboBox { Width = w, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(2, 4, 2, 0) };
    static NumericUpDown Sayi(decimal min, decimal max, decimal deger, int ondalik = 0) => new NumericUpDown
    {
        Minimum = min,
        Maximum = max,
        Value = deger,
        DecimalPlaces = ondalik,
        Width = 80,
        Margin = new Padding(2, 4, 2, 0)
    };
    static Button Dugme(string t, EventHandler h)
    {
        var b = new Button { Text = t, AutoSize = true, Margin = new Padding(4, 2, 2, 0) };
        b.Click += h;
        return b;
    }
    static void Bagla(ComboBox c, DataTable dt, string gor, string deger)
    {
        c.DisplayMember = gor; c.ValueMember = deger; c.DataSource = dt;
    }
    static int Id(ComboBox c) => Convert.ToInt32(c.SelectedValue);
    static int? SeciliId(DataGridView g, string kolon)
    {
        try
        {
            if (g.CurrentRow == null) return null;
            return Convert.ToInt32(g.CurrentRow.Cells[kolon].Value);
        }
        catch { return null; }
    }

    // ------------------------------------------------------------------
    // Alanlar
    // ------------------------------------------------------------------
    readonly TabControl sekmeler = new TabControl { Dock = DockStyle.Fill };

    // Icerik sekmesi
    DataGridView gridIcerik;
    TextBox txtAra, txtAd;
    ComboBox cmbKatFiltre, cmbKatEkle, cmbYas, cmbTip;
    NumericUpDown nudYil, nudSure;

    // Favori sekmesi
    DataGridView gridFav;
    ComboBox cmbKulFav, cmbIcerikFav;

    // Izleme sekmesi
    DataGridView gridIzleme;
    ComboBox cmbKulIzl, cmbIcerikIzl;
    TextBox txtBolum;
    NumericUpDown nudIzlenen;
    CheckBox chkTamam;

    // Odeme sekmesi
    DataGridView gridOdeme;
    ComboBox cmbKulOdeme, cmbYontem, cmbDurum;
    NumericUpDown nudTutar;

    public AnaForm()
    {
        Text = "Dizi / Film Platformu";
        Width = 1150; Height = 700;
        StartPosition = FormStartPosition.CenterScreen;
        Controls.Add(sekmeler);

        IcerikSekmesi();
        FavoriSekmesi();
        IzlemeSekmesi();
        OdemeSekmesi();

        Load += (s, e) => { KombolariDoldur(); IcerikAra(); };
    }

    // ------------------------------------------------------------------
    // Combobox verileri
    // ------------------------------------------------------------------
    void KombolariDoldur()
    {
        var kat = Sorgu("SELECT kategori_id, kategori_adi FROM Kategori ORDER BY kategori_adi");
        var kul = Sorgu("SELECT kullanici_id, ad_soyad FROM Kullanici ORDER BY ad_soyad");
        if (kat == null || kul == null) return;

        Bagla(cmbKatEkle, kat.Copy(), "kategori_adi", "kategori_id");

        var filtre = kat.Copy();
        var satir = filtre.NewRow(); satir[0] = 0; satir[1] = "(Tümü)";
        filtre.Rows.InsertAt(satir, 0);
        Bagla(cmbKatFiltre, filtre, "kategori_adi", "kategori_id");

        Bagla(cmbKulFav, kul.Copy(), "ad_soyad", "kullanici_id");
        Bagla(cmbKulIzl, kul.Copy(), "ad_soyad", "kullanici_id");
        Bagla(cmbKulOdeme, kul.Copy(), "ad_soyad", "kullanici_id");

        IcerikComboYenile();
    }

    void IcerikComboYenile()
    {
        var ic = Sorgu("SELECT icerik_id, ad FROM Icerik ORDER BY ad");
        if (ic == null) return;
        Bagla(cmbIcerikFav, ic.Copy(), "ad", "icerik_id");
        Bagla(cmbIcerikIzl, ic.Copy(), "ad", "icerik_id");
    }

    // ==================================================================
    // SEKME 1: ICERIKLER  (Arama / Ekleme / Guncelleme / Silme)
    // ==================================================================
    void IcerikSekmesi()
    {
        var tab = new TabPage("Ýçerikler");
        gridIcerik = YeniGrid();
        gridIcerik.SelectionChanged += IcerikSecildi;

        txtAra = Kutu(160);
        cmbKatFiltre = Kombo(130);
        var p1 = YeniPanel();
        p1.Controls.AddRange(new Control[]
        {
            Etiket("Ad:"), txtAra, Etiket("Kategori:"), cmbKatFiltre,
            Dugme("Ara", (s, e) => IcerikAra()),
            Dugme("Seçili Dizinin Bölüm Sayýsý", BolumSayisiGoster)
        });

        txtAd = Kutu(170);
        cmbKatEkle = Kombo(120);
        nudYil = Sayi(1888, 2100, 2024);
        cmbYas = Kombo(50); cmbYas.Items.AddRange(new object[] { "0", "7", "13", "16", "18" }); cmbYas.SelectedIndex = 0;
        cmbTip = Kombo(70); cmbTip.Items.AddRange(new object[] { "Film", "Dizi" }); cmbTip.SelectedIndex = 0;
        nudSure = Sayi(1, 1000, 120);
        var p2 = YeniPanel();
        p2.Controls.AddRange(new Control[]
        {
            Etiket("Ad:"), txtAd, Etiket("Kategori:"), cmbKatEkle, Etiket("Yýl:"), nudYil,
            Etiket("Yaþ sýnýrý:"), cmbYas, Etiket("Tip:"), cmbTip, Etiket("Süre (dk, film):"), nudSure,
            Dugme("Ekle", IcerikEkle), Dugme("Güncelle", IcerikGuncelle), Dugme("Sil", IcerikSil)
        });

        tab.Controls.Add(gridIcerik);
        tab.Controls.Add(p2);
        tab.Controls.Add(p1);
        sekmeler.TabPages.Add(tab);
    }

    void IcerikAra()
    {
        int kat = cmbKatFiltre.SelectedValue == null ? 0 : Id(cmbKatFiltre);
        // FONKSIYON: fn_icerik_ara
        gridIcerik.DataSource = kat > 0
            ? Sorgu("SELECT * FROM fn_icerik_ara(@ad, @kat)", ("@ad", txtAra.Text), ("@kat", kat))
            : Sorgu("SELECT * FROM fn_icerik_ara(@ad)", ("@ad", txtAra.Text));
    }

    void IcerikSecildi(object s, EventArgs e)
    {
        try
        {
            var r = gridIcerik.CurrentRow;
            if (r == null || r.Cells["icerik_id"].Value == null) return;
            txtAd.Text = r.Cells["ad"].Value.ToString();
            nudYil.Value = Convert.ToDecimal(r.Cells["yayin_yili"].Value);
            cmbYas.Text = r.Cells["yas_siniri"].Value.ToString();
            cmbTip.Text = r.Cells["tip"].Value.ToString();
            cmbKatEkle.Text = r.Cells["kategori_adi"].Value.ToString();
        }
        catch { }
    }

    void IcerikEkle(object s, EventArgs e)
    {
        if (txtAd.Text.Trim() == "") { Hata("Ad boþ olamaz."); return; }
        if (cmbKatEkle.SelectedValue == null) { Hata("Kategori seçin."); return; }
        try
        {
            using var conn = new NpgsqlConnection(ConnStr);
            conn.Open();
            using var tx = conn.BeginTransaction();

            using var cmd = new NpgsqlCommand(
                "INSERT INTO Icerik (kategori_id, ad, yayin_yili, yas_siniri) VALUES (@k,@a,@y,@ys) RETURNING icerik_id", conn, tx);
            cmd.Parameters.AddWithValue("k", Id(cmbKatEkle));
            cmd.Parameters.AddWithValue("a", txtAd.Text.Trim());
            cmd.Parameters.AddWithValue("y", (int)nudYil.Value);
            cmd.Parameters.AddWithValue("ys", int.Parse(cmbYas.Text));
            int yeniId = Convert.ToInt32(cmd.ExecuteScalar());

            string altSql = cmbTip.Text == "Film"
                ? "INSERT INTO Film (icerik_id, sure) VALUES (@id, @s)"
                : "INSERT INTO Dizi (icerik_id, durum) VALUES (@id, 'Devam Ediyor')";
            using var cmd2 = new NpgsqlCommand(altSql, conn, tx);
            cmd2.Parameters.AddWithValue("id", yeniId);
            if (cmbTip.Text == "Film") cmd2.Parameters.AddWithValue("s", (int)nudSure.Value);
            cmd2.ExecuteNonQuery();

            tx.Commit();
            Bilgi("Ýçerik eklendi.");
            IcerikAra();
            IcerikComboYenile();
        }
        catch (PostgresException ex) { Hata(ex.MessageText); }
        catch (Exception ex) { Hata(ex.Message); }
    }

    void IcerikGuncelle(object s, EventArgs e)
    {
        int? id = SeciliId(gridIcerik, "icerik_id");
        if (id == null) { Hata("Önce listeden bir içerik seçin."); return; }
        if (Calistir("UPDATE Icerik SET kategori_id=@k, ad=@a, yayin_yili=@y, yas_siniri=@ys WHERE icerik_id=@id",
            ("@k", Id(cmbKatEkle)), ("@a", txtAd.Text.Trim()), ("@y", (int)nudYil.Value),
            ("@ys", int.Parse(cmbYas.Text)), ("@id", id.Value)))
        {
            Bilgi("Ýçerik güncellendi.");
            IcerikAra();
            IcerikComboYenile();
        }
    }

    void IcerikSil(object s, EventArgs e)
    {
        int? id = SeciliId(gridIcerik, "icerik_id");
        if (id == null) { Hata("Önce listeden bir içerik seçin."); return; }
        if (!Onay("Seçili içerik ve ona baðlý favori/izleme kayýtlarý silinecek. Emin misiniz?")) return;
        if (Calistir("DELETE FROM Icerik WHERE icerik_id=@id", ("@id", id.Value)))
        {
            IcerikAra();
            IcerikComboYenile();
        }
    }

    void BolumSayisiGoster(object s, EventArgs e)
    {
        int? id = SeciliId(gridIcerik, "icerik_id");
        if (id == null) { Hata("Önce bir içerik seçin."); return; }
        if (gridIcerik.CurrentRow.Cells["tip"].Value.ToString() != "Dizi") { Hata("Seçili içerik bir dizi deðil."); return; }
        // FONKSIYON: fn_dizi_bolum_sayisi
        var dt = Sorgu("SELECT fn_dizi_bolum_sayisi(@id)", ("@id", id.Value));
        if (dt != null) Bilgi("Bu dizinin toplam bölüm sayýsý: " + dt.Rows[0][0]);
    }

    // ==================================================================
    // SEKME 2: FAVORILER
    // ==================================================================
    void FavoriSekmesi()
    {
        var tab = new TabPage("Favoriler");
        gridFav = YeniGrid();

        cmbKulFav = Kombo(160);
        cmbKulFav.SelectedIndexChanged += (s, e) => FavoriListele();
        cmbIcerikFav = Kombo(200);

        var p = YeniPanel();
        p.Controls.AddRange(new Control[]
        {
            Etiket("Kullanýcý:"), cmbKulFav, Dugme("Listele", (s, e) => FavoriListele()),
            Etiket("Ýçerik:"), cmbIcerikFav,
            Dugme("Favoriye Ekle", FavoriEkle),
            Dugme("Seçiliyi Sil", FavoriSil)
        });

        tab.Controls.Add(gridFav);
        tab.Controls.Add(p);
        sekmeler.TabPages.Add(tab);
    }

    void FavoriListele()
    {
        if (cmbKulFav.SelectedValue == null) return;
        gridFav.DataSource = Sorgu(
            "SELECT f.favori_id, i.icerik_id, i.ad, f.ekleme_tarihi FROM Favoriler f " +
            "JOIN Icerik i ON i.icerik_id = f.icerik_id WHERE f.kullanici_id=@k ORDER BY f.ekleme_tarihi DESC",
            ("@k", Id(cmbKulFav)));
    }

    void FavoriEkle(object s, EventArgs e)
    {
        if (cmbKulFav.SelectedValue == null || cmbIcerikFav.SelectedValue == null) return;
        // SAKLI YORDAM: sp_favori_ekle
        if (Calistir("CALL sp_favori_ekle(@k, @i)", ("@k", Id(cmbKulFav)), ("@i", Id(cmbIcerikFav))))
        {
            Bilgi("Favorilere eklendi.");
            FavoriListele();
        }
    }

    void FavoriSil(object s, EventArgs e)
    {
        int? id = SeciliId(gridFav, "favori_id");
        if (id == null) { Hata("Önce listeden bir kayýt seçin."); return; }
        if (Calistir("DELETE FROM Favoriler WHERE favori_id=@id", ("@id", id.Value)))
            FavoriListele();
    }

    // ==================================================================
    // SEKME 3: IZLEME GECMISI
    // ==================================================================
    void IzlemeSekmesi()
    {
        var tab = new TabPage("Ýzleme Geçmiþi");
        gridIzleme = YeniGrid();

        cmbKulIzl = Kombo(160);
        cmbKulIzl.SelectedIndexChanged += (s, e) => IzlemeListele();
        cmbIcerikIzl = Kombo(200);
        txtBolum = Kutu(60);
        nudIzlenen = Sayi(0, 1000, 30);
        chkTamam = new CheckBox { Text = "Tamamlandý", AutoSize = true, Margin = new Padding(8, 8, 2, 0) };

        var p1 = YeniPanel();
        p1.Controls.AddRange(new Control[]
        {
            Etiket("Kullanýcý:"), cmbKulIzl, Dugme("Geçmiþi Göster", (s, e) => IzlemeListele())
        });

        var p2 = YeniPanel();
        p2.Controls.AddRange(new Control[]
        {
            Etiket("Ýçerik:"), cmbIcerikIzl,
            Etiket("Bölüm ID (film için boþ):"), txtBolum,
            Etiket("Ýzlenen süre (dk):"), nudIzlenen, chkTamam,
            Dugme("Seçili Dizinin Bölümlerini Göster", BolumleriGoster),
            Dugme("Ýzleme Kaydý Ekle", IzlemeEkle)
        });

        tab.Controls.Add(gridIzleme);
        tab.Controls.Add(p2);
        tab.Controls.Add(p1);
        sekmeler.TabPages.Add(tab);
    }

    void IzlemeListele()
    {
        if (cmbKulIzl.SelectedValue == null) return;
        // FONKSIYON: fn_kullanici_izleme_gecmisi
        gridIzleme.DataSource = Sorgu("SELECT * FROM fn_kullanici_izleme_gecmisi(@k)", ("@k", Id(cmbKulIzl)));
    }

    void BolumleriGoster(object s, EventArgs e)
    {
        if (cmbIcerikIzl.SelectedValue == null) return;
        gridIzleme.DataSource = Sorgu(
            "SELECT b.bolum_id, s.sezon_no, b.bolum_no, b.bolum_adi, b.sure FROM Bolum b " +
            "JOIN Sezon s ON s.sezon_id = b.sezon_id WHERE s.dizi_id=@d ORDER BY s.sezon_no, b.bolum_no",
            ("@d", Id(cmbIcerikIzl)));
    }

    void IzlemeEkle(object s, EventArgs e)
    {
        if (cmbKulIzl.SelectedValue == null || cmbIcerikIzl.SelectedValue == null) return;
        int? bolum = int.TryParse(txtBolum.Text, out int b) ? b : (int?)null;
        // Kontroller trigger'larda: trg_izleme (sure/bolum), trg_yas (yas siniri)
        if (Calistir(
            "INSERT INTO Izlenme_Gecmisi (kullanici_id, icerik_id, bolum_id, izlenen_sure, tamamlandi_mi) VALUES (@k,@i,@b,@s,@t)",
            ("@k", Id(cmbKulIzl)), ("@i", Id(cmbIcerikIzl)), ("@b", (object)bolum),
            ("@s", (int)nudIzlenen.Value), ("@t", chkTamam.Checked)))
        {
            Bilgi("Ýzleme kaydý eklendi.");
            IzlemeListele();
        }
    }

    // ==================================================================
    // SEKME 4: ODEMELER  (Ekleme / Guncelleme / Silme)
    // ==================================================================
    void OdemeSekmesi()
    {
        var tab = new TabPage("Ödemeler");
        gridOdeme = YeniGrid();
        gridOdeme.SelectionChanged += OdemeSecildi;

        cmbKulOdeme = Kombo(160);
        cmbKulOdeme.SelectedIndexChanged += (s, e) => OdemeListele();
        nudTutar = Sayi(-1000, 100000, 99.90m, 2); nudTutar.Width = 100;
        cmbYontem = Kombo(110); cmbYontem.Items.AddRange(new object[] { "Kredi Karti", "Havale", "Hediye Karti" }); cmbYontem.SelectedIndex = 0;
        cmbDurum = Kombo(100); cmbDurum.Items.AddRange(new object[] { "Basarili", "Beklemede", "Basarisiz" }); cmbDurum.SelectedIndex = 0;

        var p = YeniPanel();
        p.Controls.AddRange(new Control[]
        {
            Etiket("Kullanýcý:"), cmbKulOdeme, Dugme("Listele", (s, e) => OdemeListele()),
            Etiket("Tutar:"), nudTutar, Etiket("Yöntem:"), cmbYontem, Etiket("Durum:"), cmbDurum,
            Dugme("Ekle", OdemeEkle), Dugme("Güncelle", OdemeGuncelle), Dugme("Sil", OdemeSil)
        });

        tab.Controls.Add(gridOdeme);
        tab.Controls.Add(p);
        sekmeler.TabPages.Add(tab);
    }

    void OdemeListele()
    {
        if (cmbKulOdeme.SelectedValue == null) return;
        gridOdeme.DataSource = Sorgu(
            "SELECT odeme_id, odeme_tarihi, tutar, odeme_yontemi, odeme_durumu FROM Odeme WHERE kullanici_id=@k ORDER BY odeme_id",
            ("@k", Id(cmbKulOdeme)));
    }

    void OdemeSecildi(object s, EventArgs e)
    {
        try
        {
            var r = gridOdeme.CurrentRow;
            if (r == null || r.Cells["odeme_id"].Value == null) return;
            nudTutar.Value = Convert.ToDecimal(r.Cells["tutar"].Value);
            cmbYontem.Text = r.Cells["odeme_yontemi"].Value.ToString();
            cmbDurum.Text = r.Cells["odeme_durumu"].Value.ToString();
        }
        catch { }
    }

    void OdemeEkle(object s, EventArgs e)
    {
        if (cmbKulOdeme.SelectedValue == null) return;
        // Tutar <= 0 ise trg_odeme_tutar hata verir
        if (Calistir("INSERT INTO Odeme (kullanici_id, tutar, odeme_yontemi, odeme_durumu) VALUES (@k,@t,@y,@d)",
            ("@k", Id(cmbKulOdeme)), ("@t", nudTutar.Value), ("@y", cmbYontem.Text), ("@d", cmbDurum.Text)))
        {
            Bilgi("Ödeme eklendi.");
            OdemeListele();
        }
    }

    void OdemeGuncelle(object s, EventArgs e)
    {
        int? id = SeciliId(gridOdeme, "odeme_id");
        if (id == null) { Hata("Önce listeden bir ödeme seçin."); return; }
        if (Calistir("UPDATE Odeme SET tutar=@t, odeme_yontemi=@y, odeme_durumu=@d WHERE odeme_id=@id",
            ("@t", nudTutar.Value), ("@y", cmbYontem.Text), ("@d", cmbDurum.Text), ("@id", id.Value)))
        {
            Bilgi("Ödeme güncellendi.");
            OdemeListele();
        }
    }

    void OdemeSil(object s, EventArgs e)
    {
        int? id = SeciliId(gridOdeme, "odeme_id");
        if (id == null) { Hata("Önce listeden bir ödeme seçin."); return; }
        if (!Onay("Seçili ödeme silinecek. Emin misiniz?")) return;
        if (Calistir("DELETE FROM Odeme WHERE odeme_id=@id", ("@id", id.Value)))
            OdemeListele();
    }
}