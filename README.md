# Kişisel Portföy ve Bileşik Getiri Simülatörü

Başlangıç sermayesi, aylık düzenli ekleme tutarı, yıllık beklenen getiri oranı, yıllık beklenen enflasyon oranı ve vade süresi bilgilerini alarak portföyün **nominal** ve **enflasyondan arındırılmış (reel)** büyümesini aylık bileşik getiri mantığıyla hesaplayan masaüstü Python uygulamasıdır.

---

## Özellikler

- **Aylık Bileşik Getiri Simülasyonu:** Yıllık oranları efektif aylık oranlara çevirerek her ay için birikimli portföy değerini hesaplar.
- **Enflasyondan Arındırılmış (Reel) Analiz:** Vade sonundaki bakiyenin bugünkü satın alma gücünü ve Fisher denklemiyle yıllık reel getiri oranını hesaplar.
- **Masaüstü Arayüz (`tkinter`):** Özet kartları, yıllık projeksiyon tablosu ve grafik sekmesinden oluşan kullanıcı dostu pencere yapısı sunar.
- **Büyüme Grafiği (`matplotlib`):** Toplam yatırılan ana para, nominal portföy değeri ve reel alım gücünü yıllara göre aynı grafik üzerinde karşılaştırır. (`matplotlib` yüklü olmayan ortamlarda uygulama hata vermeden tablo ve raporlama modunda çalışmaya devam eder.)
- **Gelişmiş Raporlama (`.csv` ve `.docx`):**
  - **Excel Uyumlu `.csv`:** `UTF-8 BOM` kodlaması ve `;` ayracıyla Türkçe karakter sorunu olmadan doğrudan Excel'de açılır.
  - **Biçimlendirilmiş Word Raporu (`.docx`):** Parametreleri, özet tabloyu, yıllık projeksiyon tablosunu ve büyüme grafiğini görsel olarak tek bir Microsoft Word belgesine aktarır.
- **Girdi Doğrulama:** Boş girişleri, sayısal olmayan değerleri, negatif tutarları, mantıksız vade aralıklarını ve ondalık virgül kullanımını (ör. `42,5`) yakalar.

---

## Matematiksel Model

Uygulamada kullanılan temel finansal formüller şunlardır:

1. **Efektif Aylık Oran:**
   $$r_{\text{aylık}} = (1 + r_{\text{yıllık}})^{1/12} - 1$$

2. **Aylık Bakiye Güncellemesi (Dönem Sonu Ekleme):**
   $$B_t = B_{t-1} \cdot (1 + r_{\text{aylık}}) + E$$
   *(Burada $B_t$ $t$. ay sonundaki nominal bakiyeyi, $E$ aylık düzenli ekleme tutarını ifade eder.)*

3. **Bugünkü Alım Gücü (Reel Bakiye):**
   $$R_t = \frac{B_t}{(1 + i_{\text{aylık}})^t}$$
   *(Burada $i_{\text{aylık}}$ efektif aylık enflasyon oranıdır.)*

4. **Yıllık Reel Getiri Oranı (Fisher Denklemi):**
   $$r_{\text{reel}} = \frac{1 + r_{\text{nominal}}}{1 + i_{\text{yıllık}}} - 1$$

---

## Gereksinimler

- **Python 3.8+**
- `tkinter` *(Python ile standart olarak gelir)*
- `matplotlib` *(Büyüme grafiği sekmesi ve Word raporuna grafik ekleme için)*
- `python-docx` *(Microsoft Word `.docx` raporu oluşturmak için)*

Gerekli kütüphaneleri tek seferde kurmak için:
```bash
pip install matplotlib python-docx
```

---

## Kurulum ve Çalıştırma

### 1. Python ile Çalıştırma
Proje klasöründe terminal açarak aşağıdaki komutu çalıştırın:
```bash
python portfoy_simulatoru.py
```

### 2. Tek Dosya Masaüstü Uygulaması (`.exe`) Oluşturma
Uygulamayı Python veya kod editörü açmadan doğrudan çalıştırmak için `PyInstaller` ile paketleyebilirsiniz (`python-docx` şablon dosyalarının pakete dahil edilmesi için `--collect-data docx` parametresi gereklidir):
```bash
pip install pyinstaller
python -m PyInstaller --onefile --noconsole --collect-data docx portfoy_simulatoru.py
```
İşlem tamamlandığında çalıştırılabilir dosya `dist/portfoy_simulatoru.exe` konumunda oluşturulur.

---

## Kod Mimarisi

Proje, tek dosya (`portfoy_simulatoru.py`) içerisinde üç bağımsız katman halinde yapılandırılmıştır:

| Bölüm | Görevi | Temel Fonksiyon / Sınıf |
| :--- | :--- | :--- |
| **1. Hesaplama Katmanı** | Finansal formüller, aylık döngü ve Türkçe para formatlama | `yilliktan_ayliga_oran`, `fisher_reel_oran`, `simulasyon_hesapla`, `para_formatla` |
| **2. Raporlama Katmanı** | Sonuçları `.csv` ve grafikli `.docx` olarak diske yazma | `csv_kaydet`, `word_rapor_kaydet` |
| **3. Arayüz Katmanı** | `tkinter` bileşenleri, girdi kontrolü ve `matplotlib` entegrasyonu | `PortfoySimulatoruApp` |

---

## Kullanım Adımları

1. Uygulamayı açtığınızda örnek değerlerle ilk simülasyon otomatik olarak hesaplanır.
2. **Simülasyon Parametreleri** alanına kendi başlangıç sermayesi, aylık ekleme, getiri oranı, enflasyon oranı ve vade bilgilerinizi girip **Hesapla** butonuna tıklayın.
3. Üst bölümdeki özet kartlarından vade sonu sonuçlarını inceleyin; alt sekmelerden **Yıllık Projeksiyon Tablosu** ve **Büyüme Grafiği** arasında geçiş yapın.
4. Sonuçları saklamak için **CSV Kaydet** veya **Word Rapor (.docx)** butonlarını kullanın.

---

## Hazırlayan

- **Ad Soyad:** [Adınız Soyadınız]
- **Öğrenci No:** [Öğrenci Numaranız]
- **Ders:** Programlamaya Giriş