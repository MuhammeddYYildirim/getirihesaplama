import csv
import io
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# matplotlib yüklüyse grafik özelliğini aktif et
try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.ticker import FuncFormatter
    MATPLOTLIB_VAR = True
except ImportError:
    MATPLOTLIB_VAR = False

# python-docx yüklüyse Word (.docx) rapor özelliğini aktif et
try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    DOCX_VAR = True
except ImportError:
    DOCX_VAR = False


# =============================================================================
# 1. MATEMATİKSEL VE FİNANSAL HESAPLAMA FONKSİYONLARI
# =============================================================================

def yilliktan_ayliga_oran(yillik_yuzde: float) -> float:
    """
    Yıllık bileşik oranı efektif aylık orana çevirir.
    Formül: (1 + r_yillik)^(1/12) - 1
    """
    return (1 + yillik_yuzde / 100.0) ** (1 / 12.0) - 1


def fisher_reel_oran(yillik_getiri: float, yillik_enflasyon: float) -> float:
    """
    Fisher denklemi ile yıllık reel getiri oranını (%) hesaplar.
    Formül: ((1 + r_nominal) / (1 + enflasyon)) - 1
    """
    r_nom = yillik_getiri / 100.0
    enf = yillik_enflasyon / 100.0
    return (((1 + r_nom) / (1 + enf)) - 1) * 100.0


def para_formatla(tutar: float) -> str:
    """Sayıyı Türkçe para formatında (ör. 125.450,75 TL) döndürür."""
    metin = f"{tutar:,.2f}"
    return metin.replace(",", "_").replace(".", ",").replace("_", ".") + " TL"


def simulasyon_hesapla(
    baslangic: float,
    aylik_ekleme: float,
    yillik_getiri: float,
    yillik_enflasyon: float,
    vade_yil: int,
):
    """
    Aylık bileşik getiri döngüsüyle portföy büyümesini hesaplar.
    Dönüş: (ozet_sozluk, yillik_projeksiyon_listesi)
    """
    aylik_getiri = yilliktan_ayliga_oran(yillik_getiri)
    aylik_enflasyon = yilliktan_ayliga_oran(yillik_enflasyon)

    nominal_bakiye = baslangic
    toplam_yatirilan = baslangic
    kumulatif_enflasyon = 1.0

    yillik_tablo = []
    toplam_ay = vade_yil * 12

    for ay in range(1, toplam_ay + 1):
        nominal_bakiye = nominal_bakiye * (1 + aylik_getiri) + aylik_ekleme
        toplam_yatirilan += aylik_ekleme

        kumulatif_enflasyon *= (1 + aylik_enflasyon)
        reel_bakiye = nominal_bakiye / kumulatif_enflasyon

        if ay % 12 == 0:
            yil = ay // 12
            nominal_kazanc = nominal_bakiye - toplam_yatirilan
            yillik_tablo.append({
                "yil": yil,
                "toplam_yatirilan": round(toplam_yatirilan, 2),
                "nominal_bakiye": round(nominal_bakiye, 2),
                "nominal_kazanc": round(nominal_kazanc, 2),
                "reel_bakiye": round(reel_bakiye, 2),
            })

    son_satir = yillik_tablo[-1]
    ozet = {
        "toplam_yatirilan": son_satir["toplam_yatirilan"],
        "nominal_bakiye": son_satir["nominal_bakiye"],
        "nominal_kazanc": son_satir["nominal_kazanc"],
        "reel_bakiye": son_satir["reel_bakiye"],
        "yillik_reel_oran": fisher_reel_oran(yillik_getiri, yillik_enflasyon),
    }
    return ozet, yillik_tablo


# =============================================================================
# 2. DOSYA RAPORLAMA FONKSİYONLARI (.CSV VE .DOCX)
# =============================================================================

def csv_kaydet(dosya_yolu: str, yillik_tablo: list):
    """Yıllık projeksiyon tablosunu Excel uyumlu UTF-8 BOM ile CSV olarak kaydeder."""
    alanlar = [
        "Yil",
        "Toplam_Yatirilan_TL",
        "Nominal_Bakiye_TL",
        "Nominal_Kazanc_TL",
        "Reel_Bakiye_Bugunku_Deger_TL",
    ]
    with open(dosya_yolu, mode="w", newline="", encoding="utf-8-sig") as dosya:
        yazici = csv.writer(dosya, delimiter=";")
        yazici.writerow(alanlar)
        for satir in yillik_tablo:
            yazici.writerow([
                satir["yil"],
                f"{satir['toplam_yatirilan']:.2f}",
                f"{satir['nominal_bakiye']:.2f}",
                f"{satir['nominal_kazanc']:.2f}",
                f"{satir['reel_bakiye']:.2f}",
            ])


def _hucre_arkaplan(hucre, renk_hex: str):
    """Word tablo hücresine arka plan rengi uygular."""
    golge = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{renk_hex}"/>')
    hucre._tc.get_or_add_tcPr().append(golge)


def _hucre_yaz(
    hucre,
    metin: str,
    kalin: bool = False,
    renk=None,
    hiza=None,
    boyut: float = 9.5,
):
    """Word tablo hücresine biçimlendirilmiş metin yazar."""
    paragraf = hucre.paragraphs[0]
    paragraf.paragraph_format.space_before = Pt(2)
    paragraf.paragraph_format.space_after = Pt(2)
    if hiza is not None:
        paragraf.alignment = hiza
    run = paragraf.add_run(metin)
    run.font.name = "Calibri"
    run.font.size = Pt(boyut)
    run.bold = kalin
    if renk is not None:
        run.font.color.rgb = renk


def word_rapor_kaydet(
    dosya_yolu: str,
    girdiler: dict,
    ozet: dict,
    yillik_tablo: list,
    grafik_fig=None,
):
    """Simülasyon parametreleri, özet, grafik ve yıllık tabloyu Word (.docx) olarak kaydeder."""
    belge = Document()

    # Sayfa kenar boşluklarını tablo rahat sığacak şekilde ayarla
    for bolum in belge.sections:
        bolum.top_margin = Inches(0.65)
        bolum.bottom_margin = Inches(0.65)
        bolum.left_margin = Inches(0.65)
        bolum.right_margin = Inches(0.65)

    lacivert = RGBColor(0x1A, 0x36, 0x5D)
    beyaz = RGBColor(0xFF, 0xFF, 0xFF)
    gri = RGBColor(0x55, 0x55, 0x55)

    # Başlık
    baslik_p = belge.add_paragraph()
    baslik_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    baslik_p.paragraph_format.space_after = Pt(2)
    baslik_run = baslik_p.add_run("KİŞİSEL PORTFÖY VE BİLEŞİK GETİRİ SİMÜLASYON RAPORU")
    baslik_run.font.name = "Calibri"
    baslik_run.font.size = Pt(15)
    baslik_run.bold = True
    baslik_run.font.color.rgb = lacivert

    tarih_p = belge.add_paragraph()
    tarih_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tarih_p.paragraph_format.space_after = Pt(12)
    tarih_run = tarih_p.add_run(f"Rapor Tarihi: {datetime.now().strftime('%d.%m.%Y %H:%M')}")
    tarih_run.font.name = "Calibri"
    tarih_run.font.size = Pt(9.5)
    tarih_run.font.color.rgb = gri

    # --- Bölüm 1: Girdi Parametreleri ---
    h1 = belge.add_heading("1. Simülasyon Parametreleri", level=2)
    h1.runs[0].font.color.rgb = lacivert

    girdi_verileri = [
        ("Başlangıç Sermayesi", para_formatla(girdiler["baslangic"])),
        ("Aylık Düzenli Ekleme", para_formatla(girdiler["aylik_ekleme"])),
        ("Yıllık Beklenen Getiri Oranı", f"%{girdiler['yillik_getiri']:.2f}"),
        ("Yıllık Beklenen Enflasyon Oranı", f"%{girdiler['yillik_enflasyon']:.2f}"),
        ("Vade Süresi", f"{girdiler['vade_yil']} Yıl"),
    ]
    girdi_tablo = belge.add_table(rows=len(girdi_verileri), cols=2)
    girdi_tablo.style = "Table Grid"
    girdi_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, (etiket, deger) in enumerate(girdi_verileri):
        satir = girdi_tablo.rows[i]
        _hucre_arkaplan(satir.cells[0], "F2F5F9")
        _hucre_yaz(satir.cells[0], etiket, kalin=True, boyut=10)
        _hucre_yaz(satir.cells[1], deger, hiza=WD_ALIGN_PARAGRAPH.RIGHT, boyut=10)

    # --- Bölüm 2: Vade Sonu Özeti ---
    h2 = belge.add_heading("2. Vade Sonu Özeti", level=2)
    h2.runs[0].font.color.rgb = lacivert

    ozet_verileri = [
        ("Toplam Yatırılan Ana Para", para_formatla(ozet["toplam_yatirilan"])),
        ("Vade Sonu Nominal Portföy Değeri", para_formatla(ozet["nominal_bakiye"])),
        ("Nominal Toplam Kazanç", para_formatla(ozet["nominal_kazanc"])),
        ("Reel Değer (Bugünkü Alım Gücü)", para_formatla(ozet["reel_bakiye"])),
        ("Yıllık Reel Getiri Oranı (Fisher)", f"%{ozet['yillik_reel_oran']:.2f}"),
    ]
    ozet_tablo = belge.add_table(rows=len(ozet_verileri), cols=2)
    ozet_tablo.style = "Table Grid"
    ozet_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, (etiket, deger) in enumerate(ozet_verileri):
        satir = ozet_tablo.rows[i]
        _hucre_arkaplan(satir.cells[0], "F2F5F9")
        _hucre_yaz(satir.cells[0], etiket, kalin=True, boyut=10)
        _hucre_yaz(
            satir.cells[1],
            deger,
            kalin=(i in (1, 3)),
            renk=lacivert if i in (1, 3) else None,
            hiza=WD_ALIGN_PARAGRAPH.RIGHT,
            boyut=10,
        )

    # --- Bölüm 3: Büyüme Grafiği (Varsa) ---
    if grafik_fig is not None:
        h3 = belge.add_heading("3. Büyüme Grafiği", level=2)
        h3.runs[0].font.color.rgb = lacivert

        tampon = io.BytesIO()
        grafik_fig.savefig(tampon, format="png", dpi=150, bbox_inches="tight")
        tampon.seek(0)

        grafik_p = belge.add_paragraph()
        grafik_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        grafik_p.add_run().add_picture(tampon, width=Inches(6.4))

    # --- Bölüm 4: Yıllık Projeksiyon Tablosu ---
    bolum_no = "4" if grafik_fig is not None else "3"
    h4 = belge.add_heading(f"{bolum_no}. Yıllık Projeksiyon Tablosu", level=2)
    h4.runs[0].font.color.rgb = lacivert

    basliklar = [
        "Yıl",
        "Toplam Yatırılan",
        "Nominal Bakiye",
        "Nominal Kazanç",
        "Reel Değer (Bugünkü TL)",
    ]
    proj_tablo = belge.add_table(rows=1, cols=5)
    proj_tablo.style = "Table Grid"
    proj_tablo.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Tablo başlık satırı
    for idx, metin in enumerate(basliklar):
        hucre = proj_tablo.rows[0].cells[idx]
        _hucre_arkaplan(hucre, "1A365D")
        hiza = WD_ALIGN_PARAGRAPH.CENTER if idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        _hucre_yaz(hucre, metin, kalin=True, renk=beyaz, hiza=hiza, boyut=9.5)

    # Veri satırları
    for i, s in enumerate(yillik_tablo):
        satir_hucreleri = proj_tablo.add_row().cells
        degerler = [
            str(s["yil"]),
            para_formatla(s["toplam_yatirilan"]),
            para_formatla(s["nominal_bakiye"]),
            para_formatla(s["nominal_kazanc"]),
            para_formatla(s["reel_bakiye"]),
        ]
        for idx, deger in enumerate(degerler):
            if i % 2 == 1:
                _hucre_arkaplan(satir_hucreleri[idx], "F2F5F9")
            hiza = WD_ALIGN_PARAGRAPH.CENTER if idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            _hucre_yaz(satir_hucreleri[idx], deger, hiza=hiza, boyut=9.0)

    belge.save(dosya_yolu)


# =============================================================================
# 3. TKINTER MASAÜSTÜ ARAYÜZÜ
# =============================================================================

class PortfoySimulatoruApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Kişisel Portföy ve Bileşik Getiri Simülatörü")
        self.root.geometry("1040x680")
        self.root.minsize(900, 600)

        self.son_girdiler = None
        self.son_ozet = None
        self.son_tablo = None
        self.grafik_canvas = None
        self.grafik_fig = None

        self._stil_ayarla()
        self._arayuz_olustur()
        self.hesapla()

    def _stil_ayarla(self):
        stil = ttk.Style()
        if "clam" in stil.theme_names():
            stil.theme_use("clam")
        stil.configure("Baslik.TLabel", font=("Segoe UI", 14, "bold"))
        stil.configure("KartBaslik.TLabel", font=("Segoe UI", 9), foreground="#555555")
        stil.configure("KartDeger.TLabel", font=("Segoe UI", 12, "bold"), foreground="#1a365d")
        stil.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def _arayuz_olustur(self):
        ana_cerceve = ttk.Frame(self.root, padding=14)
        ana_cerceve.pack(fill="both", expand=True)

        ttk.Label(
            ana_cerceve,
            text="Kişisel Portföy ve Bileşik Getiri Simülatörü",
            style="Baslik.TLabel",
        ).pack(anchor="w", pady=(0, 10))

        # --- Üst Bölüm: Girdi Alanları ---
        girdi_cerceve = ttk.LabelFrame(ana_cerceve, text="Simülasyon Parametreleri", padding=10)
        girdi_cerceve.pack(fill="x", pady=(0, 10))

        self.girdi_kutulari = {}
        alanlar = [
            ("baslangic", "Başlangıç Sermayesi (TL):", "50000"),
            ("aylik_ekleme", "Aylık Ekleme Tutarı (TL):", "5000"),
            ("yillik_getiri", "Yıllık Beklenen Getiri (%):", "45"),
            ("yillik_enflasyon", "Yıllık Beklenen Enflasyon (%):", "30"),
            ("vade_yil", "Vade Süresi (Yıl):", "10"),
        ]

        for indeks, (anahtar, etiket, varsayilan) in enumerate(alanlar):
            sutun_grubu = indeks % 3
            satir = indeks // 3
            ttk.Label(girdi_cerceve, text=etiket).grid(
                row=satir, column=sutun_grubu * 2, sticky="w", padx=(6, 4), pady=5
            )
            entry = ttk.Entry(girdi_cerceve, width=16)
            entry.insert(0, varsayilan)
            entry.grid(row=satir, column=sutun_grubu * 2 + 1, sticky="w", padx=(0, 16), pady=5)
            self.girdi_kutulari[anahtar] = entry

        # Butonlar
        buton_cerceve = ttk.Frame(girdi_cerceve)
        buton_cerceve.grid(row=1, column=4, columnspan=2, sticky="e", padx=6, pady=5)

        ttk.Button(buton_cerceve, text="Hesapla", command=self.hesapla).pack(side="left", padx=4)
        ttk.Button(buton_cerceve, text="CSV Kaydet", command=self.disa_aktar_csv).pack(side="left", padx=4)
        ttk.Button(buton_cerceve, text="Word Rapor (.docx)", command=self.disa_aktar_word).pack(side="left", padx=4)
        ttk.Button(buton_cerceve, text="Temizle", command=self.temizle).pack(side="left", padx=4)

        # --- Orta Bölüm: Özet Kartları ---
        ozet_cerceve = ttk.Frame(ana_cerceve)
        ozet_cerceve.pack(fill="x", pady=(0, 10))

        self.ozet_etiketleri = {}
        kart_tanimlari = [
            ("toplam_yatirilan", "Toplam Yatırılan Ana Para"),
            ("nominal_bakiye", "Vade Sonu Nominal Değer"),
            ("reel_bakiye", "Reel Değer (Bugünkü Alım Gücü)"),
            ("yillik_reel_oran", "Yıllık Reel Getiri (Fisher)"),
        ]

        for i, (anahtar, baslik) in enumerate(kart_tanimlari):
            kart = ttk.LabelFrame(ozet_cerceve, padding=8)
            kart.grid(row=0, column=i, sticky="ew", padx=4)
            ozet_cerceve.columnconfigure(i, weight=1)

            ttk.Label(kart, text=baslik, style="KartBaslik.TLabel").pack(anchor="w")
            deger_lbl = ttk.Label(kart, text="-", style="KartDeger.TLabel")
            deger_lbl.pack(anchor="w", pady=(3, 0))
            self.ozet_etiketleri[anahtar] = deger_lbl

        # --- Alt Bölüm: Sekmeli Tablo ve Grafik ---
        self.sekmeler = ttk.Notebook(ana_cerceve)
        self.sekmeler.pack(fill="both", expand=True)

        # Sekme 1: Yıllık Projeksiyon Tablosu
        tablo_sekmesi = ttk.Frame(self.sekmeler, padding=8)
        self.sekmeler.add(tablo_sekmesi, text="Yıllık Projeksiyon Tablosu")

        sutunlar = ("yil", "yatirilan", "nominal", "kazanc", "reel")
        self.tablo = ttk.Treeview(tablo_sekmesi, columns=sutunlar, show="headings")

        basliklar = {
            "yil": ("Yıl", 65, "center"),
            "yatirilan": ("Toplam Yatırılan", 190, "e"),
            "nominal": ("Nominal Portföy Değeri", 200, "e"),
            "kazanc": ("Nominal Kazanç", 190, "e"),
            "reel": ("Reel Değer (Bugünkü TL)", 210, "e"),
        }
        for kod, (metin, genislik, hiza) in basliklar.items():
            self.tablo.heading(kod, text=metin)
            self.tablo.column(kod, width=genislik, anchor=hiza)

        kaydirma = ttk.Scrollbar(tablo_sekmesi, orient="vertical", command=self.tablo.yview)
        self.tablo.configure(yscrollcommand=kaydirma.set)

        self.tablo.pack(side="left", fill="both", expand=True)
        kaydirma.pack(side="right", fill="y")

        # Sekme 2: Büyüme Grafiği
        self.grafik_sekmesi = ttk.Frame(self.sekmeler, padding=8)
        self.sekmeler.add(self.grafik_sekmesi, text="Büyüme Grafiği")

        if not MATPLOTLIB_VAR:
            ttk.Label(
                self.grafik_sekmesi,
                text=(
                    "Grafik görüntülemek için 'matplotlib' kütüphanesi gereklidir.\n"
                    "Kurmak için terminale şu komutu yazabilirsiniz:\n\n"
                    "pip install matplotlib"
                ),
                justify="center",
            ).pack(expand=True)

    def _sayiya_cevir(self, anahtar: str, tam_sayi: bool = False):
        ham = self.girdi_kutulari[anahtar].get().strip().replace(",", ".")
        if not ham:
            raise ValueError("Tüm alanları doldurmanız gerekiyor.")
        return int(ham) if tam_sayi else float(ham)

    def hesapla(self):
        try:
            baslangic = self._sayiya_cevir("baslangic")
            aylik_ekleme = self._sayiya_cevir("aylik_ekleme")
            yillik_getiri = self._sayiya_cevir("yillik_getiri")
            yillik_enflasyon = self._sayiya_cevir("yillik_enflasyon")
            vade_yil = self._sayiya_cevir("vade_yil", tam_sayi=True)

            if baslangic < 0 or aylik_ekleme < 0:
                raise ValueError("Başlangıç sermayesi ve aylık ekleme negatif olamaz.")
            if vade_yil <= 0 or vade_yil > 100:
                raise ValueError("Vade süresi 1 ile 100 yıl arasında olmalıdır.")
            if yillik_getiri <= -100 or yillik_enflasyon <= -100:
                raise ValueError("Getiri ve enflasyon oranları %-100'den büyük olmalıdır.")

        except ValueError as hata:
            messagebox.showerror("Geçersiz Giriş", str(hata))
            return

        ozet, yillik_tablo = simulasyon_hesapla(
            baslangic, aylik_ekleme, yillik_getiri, yillik_enflasyon, vade_yil
        )

        self.son_girdiler = {
            "baslangic": baslangic,
            "aylik_ekleme": aylik_ekleme,
            "yillik_getiri": yillik_getiri,
            "yillik_enflasyon": yillik_enflasyon,
            "vade_yil": vade_yil,
        }
        self.son_ozet = ozet
        self.son_tablo = yillik_tablo

        self.ozet_etiketleri["toplam_yatirilan"].config(text=para_formatla(ozet["toplam_yatirilan"]))
        self.ozet_etiketleri["nominal_bakiye"].config(text=para_formatla(ozet["nominal_bakiye"]))
        self.ozet_etiketleri["reel_bakiye"].config(text=para_formatla(ozet["reel_bakiye"]))
        self.ozet_etiketleri["yillik_reel_oran"].config(text=f"%{ozet['yillik_reel_oran']:.2f}")

        for kayit in self.tablo.get_children():
            self.tablo.delete(kayit)

        for satir in yillik_tablo:
            self.tablo.insert(
                "",
                "end",
                values=(
                    satir["yil"],
                    para_formatla(satir["toplam_yatirilan"]),
                    para_formatla(satir["nominal_bakiye"]),
                    para_formatla(satir["nominal_kazanc"]),
                    para_formatla(satir["reel_bakiye"]),
                ),
            )

        if MATPLOTLIB_VAR:
            self._grafik_ciz(baslangic, yillik_tablo)

    def _grafik_ciz(self, baslangic: float, yillik_tablo: list):
        if self.grafik_canvas is not None:
            self.grafik_canvas.get_tk_widget().destroy()
        if self.grafik_fig is not None:
            plt.close(self.grafik_fig)

        yillar = [0] + [s["yil"] for s in yillik_tablo]
        yatirilan = [baslangic] + [s["toplam_yatirilan"] for s in yillik_tablo]
        nominal = [baslangic] + [s["nominal_bakiye"] for s in yillik_tablo]
        reel = [baslangic] + [s["reel_bakiye"] for s in yillik_tablo]

        fig, ax = plt.subplots(figsize=(8.5, 4.2), dpi=100)
        ax.plot(yillar, nominal, marker="o", linewidth=2.2, color="#1f77b4", label="Nominal Portföy Değeri")
        ax.plot(yillar, reel, marker="s", linewidth=2.2, color="#2ca02c", label="Reel Değer (Bugünkü Alım Gücü)")
        ax.plot(yillar, yatirilan, linestyle="--", linewidth=1.8, color="#7f7f7f", label="Toplam Yatırılan Ana Para")

        ax.fill_between(yillar, yatirilan, nominal, color="#1f77b4", alpha=0.08)

        ax.set_title("Yıllara Göre Nominal ve Reel Portföy Büyümesi", fontsize=11, fontweight="bold")
        ax.set_xlabel("Yıl")
        ax.set_ylabel("Tutar (TL)")
        ax.grid(True, linestyle=":", alpha=0.6)
        ax.legend()

        def eksen_format(x, _pos):
            if abs(x) >= 1_000_000:
                return f"{x / 1_000_000:.1f}M"
            if abs(x) >= 1_000:
                return f"{x / 1_000:.0f}K"
            return f"{x:.0f}"

        ax.yaxis.set_major_formatter(FuncFormatter(eksen_format))
        fig.tight_layout()

        self.grafik_fig = fig
        self.grafik_canvas = FigureCanvasTkAgg(fig, master=self.grafik_sekmesi)
        self.grafik_canvas.draw()
        self.grafik_canvas.get_tk_widget().pack(fill="both", expand=True)

    def disa_aktar_csv(self):
        if not self.son_tablo:
            messagebox.showwarning("Uyarı", "Önce bir hesaplama yapmalısınız.")
            return
        dosya_yolu = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV Dosyası", "*.csv")],
            initialfile="portfoy_projeksiyonu.csv",
            title="CSV Olarak Kaydet",
        )
        if not dosya_yolu:
            return
        try:
            csv_kaydet(dosya_yolu, self.son_tablo)
            messagebox.showinfo("Başarılı", f"CSV raporu kaydedildi:\n{dosya_yolu}")
        except OSError as hata:
            messagebox.showerror("Dosya Hatası", f"Dosya kaydedilemedi:\n{hata}")

    def disa_aktar_word(self):
        if not DOCX_VAR:
            messagebox.showwarning(
                "Eksik Kütüphane",
                "Word raporu oluşturmak için 'python-docx' kütüphanesi gereklidir.\n\n"
                "Terminale şu komutu yazarak kurabilirsiniz:\n"
                "pip install python-docx",
            )
            return
        if not self.son_tablo:
            messagebox.showwarning("Uyarı", "Önce bir hesaplama yapmalısınız.")
            return
        dosya_yolu = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Belgesi", "*.docx")],
            initialfile="portfoy_raporu.docx",
            title="Word Raporu Olarak Kaydet",
        )
        if not dosya_yolu:
            return
        try:
            word_rapor_kaydet(
                dosya_yolu,
                self.son_girdiler,
                self.son_ozet,
                self.son_tablo,
                self.grafik_fig,
            )
            messagebox.showinfo("Başarılı", f"Word raporu kaydedildi:\n{dosya_yolu}")
        except OSError as hata:
            messagebox.showerror("Dosya Hatası", f"Dosya kaydedilemedi:\n{hata}")

    def temizle(self):
        for entry in self.girdi_kutulari.values():
            entry.delete(0, tk.END)
        for lbl in self.ozet_etiketleri.values():
            lbl.config(text="-")
        for kayit in self.tablo.get_children():
            self.tablo.delete(kayit)
        if self.grafik_canvas is not None:
            self.grafik_canvas.get_tk_widget().destroy()
            self.grafik_canvas = None
        if self.grafik_fig is not None:
            plt.close(self.grafik_fig)
            self.grafik_fig = None
        self.son_girdiler = None
        self.son_ozet = None
        self.son_tablo = None

if __name__ == "__main__":
    pencere = tk.Tk()
    uygulama = PortfoySimulatoruApp(pencere)
    pencere.mainloop()