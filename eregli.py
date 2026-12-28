from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import os
import smtplib
import matplotlib
import pandas as pd
import requests

matplotlib.use("Agg")
import matplotlib.pyplot as plt

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    ),
    "Origin": "https://www.mgm.gov.tr",
    "Referer": "https://www.mgm.gov.tr/",
}

EXCEL_DOSYASI = "konya_eregli_gunluk_veriler.xlsx"
GRAFIK_DOSYASI = "sicaklik_karsilastirma.png"
README_DOSYASI = "README.md"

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
    r_merkez = requests.get(merkez_url, headers=HEADERS, timeout=15)
    r_merkez.raise_for_status()
    merkez = r_merkez.json()[0]
    istasyon_id = merkez.get("merkezId")
    gunluk_istno = merkez.get("gunlukTahminIstNo")

    r_durum = requests.get(
        f"https://servis.mgm.gov.tr/web/sondurumlar?merkezid={istasyon_id}",
        headers=HEADERS,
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
          headers=HEADERS,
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
    print(f"MGM verisi çekilirken hata oluştu: {e}")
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
        f"https://api.open-meteo.com/v1/forecast"
        f"?latitude={EREGLI_LAT}&longitude={EREGLI_LON}"
        f"&current=temperature_2m,relative_humidity_2m,wind_speed_10m,surface_pressure,precipitation"
        f"&daily=temperature_2m_max,temperature_2m_min,precipitation_sum"
        f"&forecast_days=2"
        f"&timezone=Europe%2FIstanbul"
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
    print(f"Open-Meteo verisi çekilirken hata oluştu: {e}")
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


def grafik_ve_readme_guncelle(df, son_kayit):
  son_30 = df.tail(30).copy()
  plt.figure(figsize=(10, 5))
  plt.plot(
      son_30["Tarih"],
      son_30["MGM_Anlik_C"],
      marker="o",
      label="MGM (°C)",
      color="#1f77b4",
  )
  plt.plot(
      son_30["Tarih"],
      son_30["OM_Anlik_C"],
      marker="s",
      label="Open-Meteo (°C)",
      color="#ff7f0e",
  )
  plt.title("Konya Ereğli - Günlük Anlık Sıcaklık Karşılaştırması (Son 30 Gün)")
  plt.xlabel("Tarih")
  plt.ylabel("Sıcaklık (°C)")
  plt.xticks(rotation=45, ha="right")
  plt.grid(True, linestyle="--", alpha=0.5)
  plt.legend()
  plt.tight_layout()
  plt.savefig(GRAFIK_DOSYASI, dpi=150)
  plt.close()

  readme_icerik = f"""# Konya Ereğli Günlük Hava Durumu Arşivi

Bu depo, her gün otomatik olarak **MGM** ve **Open-Meteo** üzerinden Konya Ereğli verilerini çeker, karşılaştırır ve Excel dosyasında arşivler.

## Son Güncelleme ({son_kayit['Tarih']} {son_kayit['Saat']})
* **MGM Anlık:** {son_kayit['MGM_Anlik_C']} °C ({son_kayit['MGM_Hava_Durumu']})
* **Open-Meteo Anlık:** {son_kayit['OM_Anlik_C']} °C
* **Sıcaklık Farkı (MGM - OM):** {son_kayit['Sicaklik_Farki_C']} °C
* **Nem:** MGM %{son_kayit['MGM_Nem']} | Open-Meteo %{son_kayit['OM_Nem']}
* **Yarınki En Yüksek Tahmin:** MGM {son_kayit['MGM_Yarin_EnYuksek_C']} °C | Open-Meteo {son_kayit['OM_Yarin_EnYuksek_C']} °C

## Sıcaklık Karşılaştırma Grafiği
![Sıcaklık Karşılaştırma Grafiği]({GRAFIK_DOSYASI})
"""
  with open(README_DOSYASI, "w", encoding="utf-8") as f:
    f.write(readme_icerik)


def eposta_gonder(kayit):
  gmail_user = os.environ.get("GMAIL_USER")
  gmail_pass = os.environ.get("GMAIL_PASS")
  if not gmail_user or not gmail_pass:
    print("GMAIL_USER veya GMAIL_PASS tanımlı değil, e-posta atlandı.")
    return

  msg = MIMEMultipart()
  msg["From"] = gmail_user
  msg["To"] = gmail_user
  msg["Subject"] = f"Ereğli Hava Durumu Özeti ({kayit['Tarih']})"

  icerik = f"""Konya Ereğli Günlük Hava Durumu Özeti
Tarih / Saat: {kayit['Tarih']} {kayit['Saat']}

--- MGM (Yerel İstasyon) ---
Anlık Sıcaklık: {kayit['MGM_Anlik_C']} °C
Hava Durumu: {kayit['MGM_Hava_Durumu']}
En Düşük / En Yüksek: {kayit['MGM_EnDusuk_C']} °C / {kayit['MGM_EnYuksek_C']} °C
Nem: %{kayit['MGM_Nem']}
Rüzgar: {kayit['MGM_Ruzgar_kmh']} km/s

--- Open-Meteo (Küresel Model) ---
Anlık Sıcaklık: {kayit['OM_Anlik_C']} °C
En Düşük / En Yüksek: {kayit['OM_EnDusuk_C']} °C / {kayit['OM_EnYuksek_C']} °C
Nem: %{kayit['OM_Nem']}
Rüzgar: {kayit['OM_Ruzgar_kmh']} km/s

--- Karşılaştırma ---
Anlık Sıcaklık Farkı (MGM - OM): {kayit['Sicaklik_Farki_C']} °C

--- Yarınki En Yüksek Tahmin ---
MGM: {kayit['MGM_Yarin_EnYuksek_C']} °C
Open-Meteo: {kayit['OM_Yarin_EnYuksek_C']} °C
"""
  msg.attach(MIMEText(icerik, "plain", "utf-8"))

  try:
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
      server.login(gmail_user, gmail_pass)
      server.sendmail(gmail_user, gmail_user, msg.as_string())
    print("Günlük özet e-postası başarıyla gönderildi.")
  except Exception as e:
    print(f"E-posta gönderilirken hata oluştu: {e}")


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
  print(f"Veri eklendi: {EXCEL_DOSYASI}")
  return birlesik_df


if __name__ == "__main__":
  simdi = datetime.now()
  mgm = mgm_veri_cek()
  om = open_meteo_veri_cek()

  fark = None
  if mgm["MGM_Anlik_C"] is not None and om["OM_Anlik_C"] is not None:
    fark = round(mgm["MGM_Anlik_C"] - om["OM_Anlik_C"], 2)

  kayit = {
      "Tarih": simdi.strftime("%Y-%m-%d"),
      "Saat": simdi.strftime("%H:%M"),
      "Sicaklik_Farki_C": fark,
      **mgm,
      **om,
  }
  df = excele_ekle(kayit)
  grafik_ve_readme_guncelle(df, kayit)
  eposta_gonder(kayit)
