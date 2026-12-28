from datetime import datetime
import os
import pandas as pd
import requests

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    ),
    "Origin": "https://www.mgm.gov.tr",
    "Referer": "https://www.mgm.gov.tr/",
}

EXCEL_DOSYASI = "konya_eregli_gunluk_veriler.xlsx"

# Konya Ereğli koordinatları (Open-Meteo için)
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
  if gunluk_istno:
    r_tahmin = requests.get(
        f"https://servis.mgm.gov.tr/web/tahminler/gunluk?istno={gunluk_istno}",
        headers=HEADERS,
        timeout=15,
    )
    if r_tahmin.ok and r_tahmin.json():
      bugun_tahmin = r_tahmin.json()[0]
      en_dusuk = temizle(bugun_tahmin.get("enDusukGun1"))
      en_yuksek = temizle(bugun_tahmin.get("enYuksekGun1"))

  return {
      "MGM_Anlik_C": temizle(veri.get("sicaklik")),
      "MGM_EnDusuk_C": en_dusuk,
      "MGM_EnYuksek_C": en_yuksek,
      "MGM_Hava_Durumu": HADISE_SOZLUK.get(hadise_kodu, hadise_kodu),
      "MGM_Nem": temizle(veri.get("nem")),
      "MGM_Ruzgar_kmh": temizle(veri.get("ruzgarHiz")),
      "MGM_Basinc_hPa": temizle(veri.get("aktuelBasinc")),
      "MGM_Yagis_24s_mm": temizle(veri.get("yagis24Saat")),
      "MGM_Kar_cm": temizle(veri.get("karYukseklik")),
      "MGM_Veri_Zamani": veri.get("veriZamani"),
  }


def open_meteo_veri_cek():
  url = (
      f"https://api.open-meteo.com/v1/forecast"
      f"?latitude={EREGLI_LAT}&longitude={EREGLI_LON}"
      f"&current=temperature_2m,relative_humidity_2m,wind_speed_10m,surface_pressure,precipitation"
      f"&daily=temperature_2m_max,temperature_2m_min,precipitation_sum"
      f"&timezone=Europe%2FIstanbul"
  )
  r = requests.get(url, timeout=15)
  r.raise_for_status()
  data = r.json()

  current = data.get("current", {})
  daily = data.get("daily", {})

  return {
      "OM_Anlik_C": current.get("temperature_2m"),
      "OM_EnDusuk_C": (
          daily.get("temperature_2m_min", [None])[0]
          if daily.get("temperature_2m_min")
          else None
      ),
      "OM_EnYuksek_C": (
          daily.get("temperature_2m_max", [None])[0]
          if daily.get("temperature_2m_max")
          else None
      ),
      "OM_Nem": current.get("relative_humidity_2m"),
      "OM_Ruzgar_kmh": current.get("wind_speed_10m"),
      "OM_Basinc_hPa": current.get("surface_pressure"),
      "OM_Yagis_Gunluk_mm": (
          daily.get("precipitation_sum", [None])[0]
          if daily.get("precipitation_sum")
          else None
      ),
  }


def excele_ekle(yeni_kayit):
  yeni_df = pd.DataFrame([yeni_kayit])

  if os.path.exists(EXCEL_DOSYASI):
    mevcut_df = pd.read_excel(EXCEL_DOSYASI)
    if yeni_kayit["Tarih"] in mevcut_df["Tarih"].astype(str).values:
      print(f"Bugünün ({yeni_kayit['Tarih']}) verisi zaten kayıtlı.")
      return
    birlesik_df = pd.concat([mevcut_df, yeni_df], ignore_index=True)
  else:
    birlesik_df = yeni_df

  birlesik_df.to_excel(EXCEL_DOSYASI, index=False)
  print(f"Veri eklendi: {EXCEL_DOSYASI}")


if __name__ == "__main__":
  simdi = datetime.now()
  mgm = mgm_veri_cek()
  om = open_meteo_veri_cek()

  # MGM ve Open-Meteo anlık sıcaklık farkını hesapla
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
  excele_ekle(kayit)
