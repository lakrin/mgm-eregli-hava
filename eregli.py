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


def eregli_veri_cek():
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
      "Tarih": datetime.now().strftime("%Y-%m-%d"),
      "Saat": datetime.now().strftime("%H:%M"),
      "Anlik_Sicaklik_C": temizle(veri.get("sicaklik")),
      "Gun_En_Dusuk_C": en_dusuk,
      "Gun_En_Yuksek_C": en_yuksek,
      "Hava_Durumu": HADISE_SOZLUK.get(hadise_kodu, hadise_kodu),
      "Nem_Yuzde": temizle(veri.get("nem")),
      "Ruzgar_Hiz_kmh": temizle(veri.get("ruzgarHiz")),
      "Ruzgar_Yon": temizle(veri.get("ruzgarYon")),
      "Basinc_hPa": temizle(veri.get("aktuelBasinc")),
      "Yagis_24Saat_mm": temizle(veri.get("yagis24Saat")),
      "Kar_Yukseklik_cm": temizle(veri.get("karYukseklik")),
      "Gorus_m": temizle(veri.get("gorus")),
      "Veri_Zamani": veri.get("veriZamani"),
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
  veri = eregli_veri_cek()
  excele_ekle(veri)
