# Konya Ereğli Günlük Hava Durumu Arşivi

Bu depo, her gün otomatik olarak **MGM**, **Open-Meteo** ve **MET Norway** üzerinden Konya Ereğli verilerini çeker, karşılaştırır ve Excel dosyasında arşivler. Don riski tespit edilen günler ayrıca `don_riski_arsivi.xlsx` dosyasına kaydedilir.

> **Aktif Uyarılar:** DON RİSKİ (Bu Gece - Orta Şiddette Don), DON RİSKİ (Yarın - Orta Şiddette Don), YAĞIŞ

## Son Güncelleme (2026-12-28 17:57)
* **MGM Anlık:** 5.8 °C (Hafif Yağmurlu) — Ölçüm Saati: 17:54
* **Open-Meteo Anlık:** 6.1 °C
* **MET Norway Anlık:** 5.2 °C
* **Rüzgar:** 5.4 km/s — KB (Karayel) (298°)
* **Kalibre Yarınki En Yüksek Tahmin:** 5.5 °C *(50/50 Eşit Ağırlık)*

## Grafikler
![Sıcaklık Karşılaştırma Grafiği](sicaklik_karsilastirma.png)
![Nem ve Rüzgar Grafiği](nem_ruzgar_karsilastirma.png)
![Sapma Grafiği](kaynak_sapma_grafigi.png)

## Kendi Şehrin ve E-postan ile Kurulum

Bu projeyi kendi depona (Fork) alarak veya indirerek kullanabilirsin:

1. **Konum Değiştirme:** `eregli.py` dosyasındaki `EREGLI_LAT` ve `EREGLI_LON` koordinatlarını ve `mgm_veri_cek()` fonksiyonundaki `il=Konya&ilce=Ere%C4%9Fli` adresini kendi şehrindeki il/ilçe ile değiştir.
2. **Otomatik E-posta (İsteğe Bağlı):** GitHub deponda **Settings > Secrets and variables > Actions** yolunu izleyip aşağıdaki iki değişkeni ekle:
   * `GMAIL_USER`: Gmail adresin
   * `GMAIL_PASS`: Google hesabından alacağın 16 haneli **Uygulama Şifresi**
3. **Canlı Web Paneli:** Depo ayarlarından **Settings > Pages** kısmına girip **Branch: `main`** ve **`/ (root)`** seçerek `index.html` panelini ücretsiz yayınlayabilirsin.
4. **Yerel Çalıştırma:** Bilgisayarında `pip install requests pandas openpyxl matplotlib` komutunu çalıştırdıktan sonra `python eregli.py` ile anlık veri ve grafikleri üretebilirsin. *(E-posta ayarları yoksa script hata vermeden o adımı atlar.)*
