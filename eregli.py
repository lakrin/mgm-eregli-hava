import calendar
from datetime import datetime, timedelta
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import os
import smtplib
import matplotlib
import pandas as pd
import requests

matplotlib.use("Agg")
import matplotlib.pyplot as plt

HEADERS_MGM = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    ),
    "Origin": "https://www.mgm.gov.tr",
    "Referer": "https://www.mgm.gov.tr/",
}

HEADERS_MET = {
    "User-Agent": (
        "KonyaEregliHavaArsivi/1.0 (github.com/eregli-hava-otomasyonu)"
    )
}

EXCEL_DOSYASI = "konya_eregli_gunluk_veriler.xlsx"
GRAFIK_DOSYASI = "sicaklik_karsilastirma.png"
README_DOSYASI = "README.md"
HTML_PANEL_DOSYASI = "index.html"

EREGLI_LAT = 37.5133
EREGLI_LON = 34.0467

HADISE_SOZLUK = {
    "A": "Açık",
    "AB": "Az Bulutlu",
    "PB": "Parçalı Bulutlu",
    "CB": "Çok Bulutlu",
    "HY": "Hafif Yağmurlu",
    "Y": "Yağmurlu",
    "KY": "Kuvvetli Yağmurlu",
    "KKY": "Karla Karışık Yağmurlu",
    "HKY": "Hafif Kar Yağışlı",
    "K": "Kar Yağışlı",
    "YKY": "Yoğun Kar Yağışlı",
    "GSY": "Gökgürültülü Sağanak",
    "SY": "Sağanak Yağışlı",
    "S": "Sisli",
    "PUS": "Puslu",
    "R": "Rüzgarlı",
}


def temizle(deger):
  return None if deger == -9999 else deger


def mgm_veri_cek():
  try:
    merkez_url = (
        "https://servis.mgm.gov.tr/web/merkezler?il=Konya&ilce=Ere%C4%9Fli"
    )
    r_merkez = requests.get(merkez_url, headers=HEADERS_MGM, timeout=15)
    r_merkez.raise_for_status()
    merkez = r_merkez.json()[0]
    istasyon_id = merkez.get("merkezId")
    gunluk_istno = merkez.get("gunlukTahminIstNo")

    r_durum = requests.get(
        f"https://servis.mgm.gov.tr/web/sondurumlar?merkezid={istasyon_id}",
        headers=HEADERS_MGM,
        timeout=15,
    )
    r_durum.raise_for_status()
    veri = r_durum.json()[0]
    hadise_kodu = veri.get("hadiseKodu")

    en_dusuk, en_yuksek = None, None
    yarin_dusuk, yarin_yuksek = None, None
    if gunluk_istno:
      r_tahmin = requests.get(
          f"https://servis.mgm.gov.tr/web/tahminler/gunluk?istno={gunluk_istno}",
          headers=HEADERS_MGM,
          timeout=15,
      )
      if r_tahmin.ok and r_tahmin.json():
        t = r_tahmin.json()[0]
        en_dusuk = temizle(t.get("enDusukGun1"))
        en_yuksek = temizle(t.get("enYuksekGun1"))
        yarin_dusuk = temizle(t.get("enDusukGun2"))
        yarin_yuksek = temizle(t.get("enYuksekGun2"))

    return {
        "MGM_Anlik_C": temizle(veri.get("sicaklik")),
        "MGM_EnDusuk_C": en_dusuk,
        "MGM_EnYuksek_C": en_yuksek,
        "MGM_Yarin_EnDusuk_C": yarin_dusuk,
        "MGM_Yarin_EnYuksek_C": yarin_yuksek,
        "MGM_Hava_Durumu": HADISE_SOZLUK.get(hadise_kodu, hadise_kodu),
        "MGM_Nem": temizle(veri.get("nem")),
        "MGM_Ruzgar_kmh": temizle(veri.get("ruzgarHiz")),
        "MGM_Basinc_hPa": temizle(veri.get("aktuelBasinc")),
        "MGM_Yagis_24s_mm": temizle(veri.get("yagis24Saat")),
        "MGM_Kar_cm": temizle(veri.get("karYukseklik")),
        "MGM_Veri_Zamani": veri.get("veriZamani"),
    }
  except Exception as e:
    print(f"MGM hatası: {e}")
    return {
        "MGM_Anlik_C": None,
        "MGM_EnDusuk_C": None,
        "MGM_EnYuksek_C": None,
        "MGM_Yarin_EnDusuk_C": None,
        "MGM_Yarin_EnYuksek_C": None,
        "MGM_Hava_Durumu": f"Hata: {e}",
        "MGM_Nem": None,
        "MGM_Ruzgar_kmh": None,
        "MGM_Basinc_hPa": None,
        "MGM_Yagis_24s_mm": None,
        "MGM_Kar_cm": None,
        "MGM_Veri_Zamani": None,
    }


def open_meteo_veri_cek():
  try:
    url = (
        "https://api.open-meteo.com/v1/forecast"
        f"?latitude={EREGLI_LAT}&longitude={EREGLI_LON}"
        "&current=temperature_2m,relative_humidity_2m,wind_speed_10m,surface_pressure,precipitation"
        "&daily=temperature_2m_max,temperature_2m_min,precipitation_sum"
        "&forecast_days=2&timezone=Europe%2FIstanbul"
    )
    r = requests.get(url, timeout=15)
    r.raise_for_status()
    data = r.json()
    current = data.get("current", {})
    daily = data.get("daily", {})

    tmin = daily.get("temperature_2m_min", [])
    tmax = daily.get("temperature_2m_max", [])
    prec = daily.get("precipitation_sum", [])

    return {
        "OM_Anlik_C": current.get("temperature_2m"),
        "OM_EnDusuk_C": tmin[0] if len(tmin) > 0 else None,
        "OM_EnYuksek_C": tmax[0] if len(tmax) > 0 else None,
        "OM_Yarin_EnDusuk_C": tmin[1] if len(tmin) > 1 else None,
        "OM_Yarin_EnYuksek_C": tmax[1] if len(tmax) > 1 else None,
        "OM_Nem": current.get("relative_humidity_2m"),
        "OM_Ruzgar_kmh": current.get("wind_speed_10m"),
        "OM_Basinc_hPa": current.get("surface_pressure"),
        "OM_Yagis_Gunluk_mm": prec[0] if len(prec) > 0 else None,
    }
  except Exception as e:
    print(f"Open-Meteo hatası: {e}")
    return {
        "OM_Anlik_C": None,
        "OM_EnDusuk_C": None,
        "OM_EnYuksek_C": None,
        "OM_Yarin_EnDusuk_C": None,
        "OM_Yarin_EnYuksek_C": None,
        "OM_Nem": None,
        "OM_Ruzgar_kmh": None,
        "OM_Basinc_hPa": None,
        "OM_Yagis_Gunluk_mm": None,
    }


def met_norway_veri_cek():
  """3. bağımsız kaynak: Norveç Meteoroloji Enstitüsü (MET Norway)"""
  try:
    url = f"https://api.met.no/weatherapi/locationforecast/2.0/compact?lat={EREGLI_LAT}&lon={EREGLI_LON}"
    r = requests.get(url, headers=HEADERS_MET, timeout=15)
    r.raise_for_status()
    timeseries = r.json().get("properties", {}).get("timeseries", [])
    if not timeseries:
      raise ValueError("Boş veri döndü")

    inst = timeseries[0]["data"]["instant"]["details"]
    ruzgar_ms = inst.get("wind_speed")
    ruzgar_kmh = round(ruzgar_ms * 3.6, 1) if ruzgar_ms is not None else None

    return {
        "MET_Anlik_C": inst.get("air_temperature"),
        "MET_Nem": inst.get("relative_humidity"),
        "MET_Ruzgar_kmh": ruzgar_kmh,
        "MET_Basinc_hPa": inst.get("air_pressure_at_sea_level"),
    }
  except Exception as e:
    print(f"MET Norway hatası: {e}")
    return {
        "MET_Anlik_C": None,
        "MET_Nem": None,
        "MET_Ruzgar_kmh": None,
        "MET_Basinc_hPa": None,
    }


def uyarilari_tespit_et(kayit):
  uyarilar = []
  # Don riski
  sicakliklar = [
      kayit.get("MGM_Anlik_C"),
      kayit.get("MGM_EnDusuk_C"),
      kayit.get("MGM_Yarin_EnDusuk_C"),
      kayit.get("OM_EnDusuk_C"),
      kayit.get("OM_Yarin_EnDusuk_C"),
  ]
  gecerli_sic = [s for s in sicakliklar if isinstance(s, (int, float))]
  if gecerli_sic and min(gecerli_sic) <= 0:
    uyarilar.append("DON RİSKİ")

  # Fırtına / kuvvetli rüzgar
  ruzgarlar = [
      kayit.get("MGM_Ruzgar_kmh"),
      kayit.get("OM_Ruzgar_kmh"),
      kayit.get("MET_Ruzgar_kmh"),
  ]
  gecerli_ruz = [r for r in ruzgarlar if isinstance(r, (int, float))]
  if gecerli_ruz and max(gecerli_ruz) >= 40:
    uyarilar.append("KUVVETLİ RÜZGAR")

  # Yağış / Kar
  hava = str(kayit.get("MGM_Hava_Durumu") or "").lower()
  if "kar" in hava:
    uyarilar.append("KAR YAĞIŞI")
  elif "yağmur" in hava or "sağanak" in hava:
    uyarilar.append("YAĞIŞ")

  return uyarilar


def dogruluk_karnesi_hesapla(df):
  """Dünün 'yarınki en yüksek' tahmini ile bugünün gerçekleşen en yüksek değerini kıyaslar."""
  if len(df) < 2:
    return None, None, 0

  df_sirali = df.sort_values("Tarih").reset_index(drop=True)
  mgm_hatalar, om_hatalar = [], []

  for i in range(1, len(df_sirali)):
    onceki = df_sirali.iloc[i - 1]
    bugun = df_sirali.iloc[i]

    t_onceki = pd.to_datetime(onceki["Tarih"])
    t_bugun = pd.to_datetime(bugun["Tarih"])
    if (t_bugun - t_onceki).days != 1:
      continue

    if pd.notna(onceki.get("MGM_Yarin_EnYuksek_C")) and pd.notna(
        bugun.get("MGM_EnYuksek_C")
    ):
      mgm_hatalar.append(
          abs(
              float(onceki["MGM_Yarin_EnYuksek_C"])
              - float(bugun["MGM_EnYuksek_C"])
          )
      )
    if pd.notna(onceki.get("OM_Yarin_EnYuksek_C")) and pd.notna(
        bugun.get("OM_EnYuksek_C")
    ):
      om_hatalar.append(
          abs(
              float(onceki["OM_Yarin_EnYuksek_C"])
              - float(bugun["OM_EnYuksek_C"])
          )
      )

  mgm_mae = (
      round(sum(mgm_hatalar) / len(mgm_hatalar), 2) if mgm_hatalar else None
  )
  om_mae = round(sum(om_hatalar) / len(om_hatalar), 2) if om_hatalar else None
  return mgm_mae, om_mae, max(len(mgm_hatalar), len(om_hatalar))


def grafik_ve_panel_guncelle(df, son_kayit, uyarilar, mgm_mae, om_mae, gun_sayisi):
  son_30 = df.tail(30).copy()

  # 1. Statik PNG grafik (README ve E-posta için)
  plt.figure(figsize=(10, 5))
  if "MGM_Anlik_C" in son_30.columns:
    plt.plot(
        son_30["Tarih"],
        son_30["MGM_Anlik_C"],
        marker="o",
        label="MGM (°C)",
        color="#1f77b4",
    )
  if "OM_Anlik_C" in son_30.columns:
    plt.plot(
        son_30["Tarih"],
        son_30["OM_Anlik_C"],
        marker="s",
        label="Open-Meteo (°C)",
        color="#ff7f0e",
    )
  if "MET_Anlik_C" in son_30.columns and son_30["MET_Anlik_C"].notna().any():
    plt.plot(
        son_30["Tarih"],
        son_30["MET_Anlik_C"],
        marker="^",
        label="MET Norway (°C)",
        color="#2ca02c",
    )

  plt.title(
      "Konya Ereğli - Günlük Anlık Sıcaklık Karşılaştırması (Son 30 Gün)"
  )
  plt.xlabel("Tarih")
  plt.ylabel("Sıcaklık (°C)")
  plt.xticks(rotation=45, ha="right")
  plt.grid(True, linestyle="--", alpha=0.5)
  plt.legend()
  plt.tight_layout()
  plt.savefig(GRAFIK_DOSYASI, dpi=150)
  plt.close()

  # 2. Doğruluk karnesi metni
  if gun_sayisi > 0:
    karne_md = f"""| Kaynak | Ortalama Mutlak Hata (MAE) | Kıyaslanan Gün |
| :--- | :---: | :---: |
| **MGM** | {mgm_mae if mgm_mae is not None else '-'} °C | {gun_sayisi} |
| **Open-Meteo** | {om_mae if om_mae is not None else '-'} °C | {gun_sayisi} |"""
  else:
    karne_md = (
        "*İlk doğruluk kıyaslaması yarından itibaren (en az 2 ardışık gün"
        " biriktiğinde) otomatik hesaplanacaktır.*"
    )

  uyari_md = (
      f"\n> **Aktif Uyarılar:** {', '.join(uyarilar)}\n" if uyarilar else ""
  )

  # 3. README.md güncelle
  readme_icerik = f"""# Konya Ereğli Günlük Hava Durumu Arşivi

Bu depo, her gün otomatik olarak **MGM**, **Open-Meteo** ve **MET Norway** üzerinden Konya Ereğli verilerini çeker, karşılaştırır ve Excel dosyasında arşivler.
{uyari_md}
## Son Güncelleme ({son_kayit['Tarih']} {son_kayit['Saat']})
* **MGM Anlık:** {son_kayit['MGM_Anlik_C']} °C ({son_kayit['MGM_Hava_Durumu']})
* **Open-Meteo Anlık:** {son_kayit['OM_Anlik_C']} °C
* **MET Norway Anlık:** {son_kayit['MET_Anlik_C']} °C
* **Sıcaklık Farkı (MGM - OM):** {son_kayit['Sicaklik_Farki_C']} °C
* **Yarınki En Yüksek Tahmin:** MGM {son_kayit['MGM_Yarin_EnYuksek_C']} °C | Open-Meteo {son_kayit['OM_Yarin_EnYuksek_C']} °C

## Tahmin Doğruluk Karnesi
{karne_md}

## Sıcaklık Karşılaştırma Grafiği
![Sıcaklık Karşılaştırma Grafiği]({GRAFIK_DOSYASI})
"""
  with open(README_DOSYASI, "w", encoding="utf-8") as f:
    f.write(readme_icerik)

  # 4. Etkileşimli Web Paneli (GitHub Pages: index.html)
  tarihler_js = list(son_30["Tarih"].astype(str))
  mgm_js = [
      None if pd.isna(x) else float(x) for x in son_30.get("MGM_Anlik_C", [])
  ]
  om_js = [
      None if pd.isna(x) else float(x) for x in son_30.get("OM_Anlik_C", [])
  ]
  met_js = [
      None if pd.isna(x) else float(x)
      for x in son_30.get("MET_Anlik_C", [None] * len(son_30))
  ]

  html_icerik = f"""<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Konya Ereğli Hava Durumu Paneli</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
  <style>
    body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; max-width: 960px; margin: 0 auto; padding: 20px; background: #f4f6f9; color: #222; }}
    .card {{ background: #fff; border-radius: 10px; padding: 20px; margin-bottom: 20px; box-shadow: 0 2px 6px rgba(0,0,0,0.08); }}
    .grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 15px; }}
    .stat {{ background: #f8fafc; padding: 15px; border-radius: 8px; border-left: 4px solid #1f77b4; }}
    .stat.om {{ border-color: #ff7f0e; }}
    .stat.met {{ border-color: #2ca02c; }}
    .badge {{ display: inline-block; background: #d9534f; color: #fff; padding: 4px 10px; border-radius: 12px; font-size: 0.85em; margin-right: 6px; }}
    h1 {{ margin-top: 0; }}
  </style>
</head>
<body>
  <div class="card">
    <h1>Konya Ereğli Hava Durumu Paneli</h1>
    <p>Son güncelleme: <strong>{son_kayit['Tarih']} {son_kayit['Saat']}</strong></p>
    {''.join(f'<span class="badge">{u}</span>' for u in uyarilar)}
  </div>

  <div class="grid card">
    <div class="stat">
      <div>MGM (Yerel İstasyon)</div>
      <h2>{son_kayit['MGM_Anlik_C']} °C</h2>
      <small>{son_kayit['MGM_Hava_Durumu']} | Nem: %{son_kayit['MGM_Nem']}</small>
    </div>
    <div class="stat om">
      <div>Open-Meteo</div>
      <h2>{son_kayit['OM_Anlik_C']} °C</h2>
      <small>Nem: %{son_kayit['OM_Nem']} | Rüzgar: {son_kayit['OM_Ruzgar_kmh']} km/s</small>
    </div>
    <div class="stat met">
      <div>MET Norway</div>
      <h2>{son_kayit['MET_Anlik_C']} °C</h2>
      <small>Nem: %{son_kayit['MET_Nem']} | Rüzgar: {son_kayit['MET_Ruzgar_kmh']} km/s</small>
    </div>
  </div>

  <div class="card">
    <h3>Son 30 Gün Sıcaklık Karşılaştırması</h3>
    <canvas id="tempChart"></canvas>
  </div>

  <div class="card">
    <h3>Tahmin Doğruluk Karnesi (MAE - Düşük olan daha isabetli)</h3>
    <p>Kıyaslanan ardışık gün sayısı: <strong>{gun_sayisi}</strong></p>
    <ul>
      <li><strong>MGM Ortalama Sapma:</strong> {mgm_mae if mgm_mae is not None else 'Henüz veri yok'} °C</li>
      <li><strong>Open-Meteo Ortalama Sapma:</strong> {om_mae if om_mae is not None else 'Henüz veri yok'} °C</li>
    </ul>
  </div>

  <script>
    new Chart(document.getElementById('tempChart'), {{
      type: 'line',
      data: {{
        labels: {tarihler_js},
        datasets: [
          {{ label: 'MGM (°C)', data: {mgm_js}, borderColor: '#1f77b4', tension: 0.2 }},
          {{ label: 'Open-Meteo (°C)', data: {om_js}, borderColor: '#ff7f0e', tension: 0.2 }},
          {{ label: 'MET Norway (°C)', data: {met_js}, borderColor: '#2ca02c', tension: 0.2 }}
        ]
      }},
      options: {{ responsive: true, interaction: {{ mode: 'index', intersect: false }} }}
    }});
  </script>
</body>
</html>"""
  with open(HTML_PANEL_DOSYASI, "w", encoding="utf-8") as f:
    f.write(html_icerik)


def eposta_gonder(kayit, uyarilar, mgm_mae, om_mae, gun_sayisi):
  gmail_user = os.environ.get("GMAIL_USER")
  gmail_pass = os.environ.get("GMAIL_PASS")
  if not gmail_user or not gmail_pass:
    print("GMAIL_USER veya GMAIL_PASS tanımlı değil, e-posta atlandı.")
    return

  uyari_onek = f"[DİKKAT: {', '.join(uyarilar)}] " if uyarilar else ""
  msg = MIMEMultipart("related")
  msg["From"] = gmail_user
  msg["To"] = gmail_user
  msg["Subject"] = f"{uyari_onek}Ereğli Hava Durumu Özeti ({kayit['Tarih']})"

  html = f"""
    <html>
      <body style="font-family: Arial, sans-serif; color: #222;">
        <h2>Konya Ereğli Günlük Hava Durumu Özeti</h2>
        <p><strong>Tarih / Saat:</strong> {kayit['Tarih']} {kayit['Saat']}</p>
        {f'<p style="color:#d9534f;"><strong>Aktif Uyarılar:</strong> {", ".join(uyarilar)}</p>' if uyarilar else ''}
        <table border="1" cellpadding="8" cellspacing="0" style="border-collapse: collapse; width: 100%; max-width: 550px;">
          <tr style="background:#f0f0f0;">
            <th>Kaynak</th><th>Anlık</th><th>Nem</th><th>Rüzgar</th>
          </tr>
          <tr>
            <td><strong>MGM</strong> ({kayit['MGM_Hava_Durumu']})</td>
            <td>{kayit['MGM_Anlik_C']} °C</td><td>%{kayit['MGM_Nem']}</td><td>{kayit['MGM_Ruzgar_kmh']} km/s</td>
          </tr>
          <tr>
            <td><strong>Open-Meteo</strong></td>
            <td>{kayit['OM_Anlik_C']} °C</td><td>%{kayit['OM_Nem']}</td><td>{kayit['OM_Ruzgar_kmh']} km/s</td>
          </tr>
          <tr>
            <td><strong>MET Norway</strong></td>
            <td>{kayit['MET_Anlik_C']} °C</td><td>%{kayit['MET_Nem']}</td><td>{kayit['MET_Ruzgar_kmh']} km/s</td>
          </tr>
        </table>
        <p><strong>Anlık Sıcaklık Farkı (MGM - OM):</strong> {kayit['Sicaklik_Farki_C']} °C<br>
        <strong>Yarınki En Yüksek Tahmin:</strong> MGM {kayit['MGM_Yarin_EnYuksek_C']} °C | Open-Meteo {kayit['OM_Yarin_EnYuksek_C']} °C</p>
        {f'<p><strong>Tahmin Doğruluk Karnesi ({gun_sayisi} gün):</strong> MGM ±{mgm_mae} °C | OM ±{om_mae} °C</p>' if gun_sayisi > 0 else ''}
        <p><img src="cid:grafik" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>
      </body>
    </html>
    """
  msg.attach(MIMEText(html, "html", "utf-8"))

  if os.path.exists(GRAFIK_DOSYASI):
    with open(GRAFIK_DOSYASI, "rb") as img:
      mime_img = MIMEImage(img.read())
      mime_img.add_header("Content-ID", "<grafik>")
      mime_img.add_header(
          "Content-Disposition", "inline", filename=GRAFIK_DOSYASI
      )
      msg.attach(mime_img)

  try:
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
      server.login(gmail_user, gmail_pass)
      server.sendmail(gmail_user, gmail_user, msg.as_string())
    print("HTML özet e-postası gönderildi.")
  except Exception as e:
    print(f"E-posta hatası: {e}")


def aylik_ozet_gonder_gerekirse(df, simdi):
  """Ayın son günü çalışırsa ayrı bir aylık rapor maili gönderir."""
  son_gun = calendar.monthrange(simdi.year, simdi.month)[1]
  if simdi.day != son_gun:
    return

  gmail_user = os.environ.get("GMAIL_USER")
  gmail_pass = os.environ.get("GMAIL_PASS")
  if not gmail_user or not gmail_pass:
    return

  ay_etiket = simdi.strftime("%Y-%m")
  ay_df = df[df["Tarih"].astype(str).str.startswith(ay_etiket)]
  if ay_df.empty:
    return

  en_soguk = ay_df["MGM_Anlik_C"].min()
  en_sicak = ay_df["MGM_Anlik_C"].max()
  ort_fark = ay_df["Sicaklik_Farki_C"].mean()

  msg = MIMEMultipart()
  msg["From"] = gmail_user
  msg["To"] = gmail_user
  msg["Subject"] = f"Ereğli Aylık Hava Durumu Raporu ({ay_etiket})"
  icerik = f"""Konya Ereğli Aylık Özet Raporu ({ay_etiket})

Kayıtlı Gün Sayısı: {len(ay_df)}
En Soğuk Öğlen Ölçümü (MGM): {en_soguk} °C
En Sıcak Öğlen Ölçümü (MGM): {en_sicak} °C
Ortalama MGM - Open-Meteo Farkı: {round(ort_fark, 2) if pd.notna(ort_fark) else '-'} °C
"""
  msg.attach(MIMEText(icerik, "plain", "utf-8"))

  try:
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
      server.login(gmail_user, gmail_pass)
      server.sendmail(gmail_user, gmail_user, msg.as_string())
    print("Aylık özet e-postası gönderildi.")
  except Exception as e:
    print(f"Aylık e-posta hatası: {e}")


def excele_ekle(yeni_kayit):
  yeni_df = pd.DataFrame([yeni_kayit])
  if os.path.exists(EXCEL_DOSYASI):
    mevcut_df = pd.read_excel(EXCEL_DOSYASI)
    if yeni_kayit["Tarih"] in mevcut_df["Tarih"].astype(str).values:
      print(f"Bugünün ({yeni_kayit['Tarih']}) verisi zaten kayıtlı.")
      return mevcut_df
    birlesik_df = pd.concat([mevcut_df, yeni_df], ignore_index=True)
  else:
    birlesik_df = yeni_df

  birlesik_df.to_excel(EXCEL_DOSYASI, index=False)
  return birlesik_df


if __name__ == "__main__":
  simdi = datetime.now()
  mgm = mgm_veri_cek()
  om = open_meteo_veri_cek()
  met = met_norway_veri_cek()

  fark = None
  if mgm["MGM_Anlik_C"] is not None and om["OM_Anlik_C"] is not None:
    fark = round(mgm["MGM_Anlik_C"] - om["OM_Anlik_C"], 2)

  kayit = {
      "Tarih": simdi.strftime("%Y-%m-%d"),
      "Saat": simdi.strftime("%H:%M"),
      "Sicaklik_Farki_C": fark,
      **mgm,
      **om,
      **met,
  }
  df = excele_ekle(kayit)
  uyarilar = uyarilari_tespit_et(kayit)
  mgm_mae, om_mae, gun_sayisi = dogruluk_karnesi_hesapla(df)
  grafik_ve_panel_guncelle(df, kayit, uyarilar, mgm_mae, om_mae, gun_sayisi)
  eposta_gonder(kayit, uyarilar, mgm_mae, om_mae, gun_sayisi)
  aylik_ozet_gonder_gerekirse(df, simdi)
