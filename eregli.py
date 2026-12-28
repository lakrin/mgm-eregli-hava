import calendar
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import math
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
DON_ARSIV_DOSYASI = "don_riski_arsivi.xlsx"
GRAFIK_SICAKLIK = "sicaklik_karsilastirma.png"
GRAFIK_NEM_RUZGAR = "nem_ruzgar_karsilastirma.png"
GRAFIK_SAPMA = "kaynak_sapma_grafigi.png"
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


def hissedilen_sicaklik(sicaklik, ruzgar_kmh):
  if sicaklik is None or ruzgar_kmh is None:
    return None
  if sicaklik <= 10 and ruzgar_kmh > 4.8:
    v = ruzgar_kmh**0.16
    return round(13.12 + 0.6215 * sicaklik - 11.37 * v + 0.3965 * sicaklik * v, 1)
  return round(sicaklik, 1)


def ciy_noktasi_hesapla(sicaklik, nem):
  """Magnus formülü ile çiy noktası (°C) hesaplar."""
  if sicaklik is None or nem is None or nem <= 0:
    return None
  a, b = 17.27, 237.7
  alpha = ((a * sicaklik) / (b + sicaklik)) + math.log(nem / 100.0)
  return round((b * alpha) / (a - alpha), 1)


def yas_termo_ve_delta_t(sicaklik, nem):
  """Stull yaklaşımı ile yaş termometre sıcaklığı ve Delta-T (ilaçlama göstergesi)."""
  if sicaklik is None or nem is None:
    return None
  t = float(sicaklik)
  rh = float(nem)
  tw = (
      t * math.atan(0.151977 * math.sqrt(rh + 8.313659))
      + math.atan(t + rh)
      - math.atan(rh - 1.676331)
      + 0.00391838 * (rh**1.5) * math.atan(0.023101 * rh)
      - 4.686035
  )
  return round(t - tw, 1)


def gdd_hesapla(t_min, t_max, baz=10.0):
  """Büyüme Derece Günleri (GDD) - varsayılan baz sıcaklık 10°C."""
  if t_min is None or t_max is None:
    return 0.0
  ort = (t_min + t_max) / 2.0
  return round(max(0.0, ort - baz), 1)


def soguklama_saati_tahmini(t_min, t_max):
  """Meyve ağaçları için günlük tahmini soğuklama süresi (0°C - 7.2°C arası saat)."""
  if t_min is None or t_max is None:
    return 0
  saat = 0
  for i in range(24):
    ort = (t_min + t_max) / 2.0
    genlik = (t_max - t_min) / 2.0
    t_saat = ort + genlik * math.sin((i - 8) * math.pi / 12.0)
    if 0.0 <= t_saat <= 7.2:
      saat += 1
  return saat


def kumulatif_gdd_hesapla(df, simdi):
  """1 Ocak'tan itibaren biriken toplam GDD değerini hesaplar."""
  if df.empty or "MGM_EnDusuk_C" not in df.columns or "MGM_EnYuksek_C" not in df.columns:
    return 0.0
  yil_basi = f"{simdi.year}-01-01"
  bu_yil = df[df["Tarih"].astype(str) >= yil_basi]
  toplam = 0.0
  for _, row in bu_yil.iterrows():
    t_min = row.get("MGM_EnDusuk_C") if pd.notna(row.get("MGM_EnDusuk_C")) else row.get("OM_EnDusuk_C")
    t_max = row.get("MGM_EnYuksek_C") if pd.notna(row.get("MGM_EnYuksek_C")) else row.get("OM_EnYuksek_C")
    if pd.notna(t_min) and pd.notna(t_max):
      toplam += max(0.0, ((float(t_min) + float(t_max)) / 2.0) - 10.0)
  return round(toplam, 1)


def kumulatif_soguklama_hesapla(df, simdi):
  """Sonbahar-kış sezonu için biriken toplam tahmini soğuklama saatini hesaplar."""
  if df.empty or "Soguklama_Saat" not in df.columns:
    return 0
  yil_basi = f"{simdi.year - 1}-10-01" if simdi.month < 6 else f"{simdi.year}-10-01"
  sezon = df[df["Tarih"].astype(str) >= yil_basi]
  return int(sezon["Soguklama_Saat"].fillna(0).sum())


def basinc_yorumu_uret(df, kayit):
  """Düne göre basınç değişimini yorumlar."""
  bugun_b = kayit.get("MGM_Basinc_hPa") or kayit.get("OM_Basinc_hPa")
  if bugun_b is None or len(df) < 2 or "MGM_Basinc_hPa" not in df.columns:
    return ""
  dun_b = df.sort_values("Tarih").iloc[-2].get("MGM_Basinc_hPa")
  if pd.isna(dun_b):
    return ""
  fark = round(float(bugun_b) - float(dun_b), 1)
  if fark <= -2:
    return f"Basınç düne göre düşüyor ({fark} hPa) — hava bozma eğiliminde olabilir."
  elif fark >= 2:
    return f"Basınç düne göre yükseliyor (+{fark} hPa) — hava açma eğiliminde."
  return f"Basınç stabil ({bugun_b} hPa)."


def haftalik_ozet_uret(df, simdi):
  """Sadece Pazar günleri (weekday == 6) son 7 günün özetini döndürür."""
  if simdi.weekday() != 6 or len(df) < 2:
    return ""
  son_7 = df.sort_values("Tarih").tail(7)
  ort_sic = round(son_7["MGM_Anlik_C"].mean(), 1) if son_7["MGM_Anlik_C"].notna().any() else "-"
  don_say = (son_7.get("Don_Riski_Var") == "Evet").sum() if "Don_Riski_Var" in son_7.columns else 0
  return (
      f"<b>Bu Haftanın Özeti (Son {len(son_7)} gün):</b> "
      f"Ortalama öğlen sıcaklığı <b>{ort_sic} °C</b>, "
      f"don riski görülen gün sayısı <b>{don_say}</b>."
  )


def gunluk_kisa_ozet_uret(kayit, hissedilen, don_bu_gece, don_yarin, basinc_yorum):
  """Mailin en üstü için ilgi çekici, insan dilinde tek paragraflık özet (TL;DR)."""
  hava = str(kayit.get("MGM_Hava_Durumu") or "değişken").lower()
  sic = kayit.get("MGM_Anlik_C") or kayit.get("OM_Anlik_C")
  yarin_max = kayit.get("MGM_Yarin_EnYuksek_C") or kayit.get("OM_Yarin_EnYuksek_C")

  if sic is None:
    return "Bugün Ereğli için güncel özet hazırlanıyor."

  if sic <= 2:
    giris = f"Bugün Ereğli'de oldukça soğuk ve {hava} bir gün var ({sic}°C, hissedilen {hissedilen}°C)."
  elif sic <= 12:
    giris = f"Ereğli'de bugün serin ve {hava} bir hava hakim ({sic}°C, hissedilen {hissedilen}°C)."
  else:
    giris = f"Bugün Ereğli'de ılıman ve {hava} bir gün yaşanıyor ({sic}°C)."

  if don_bu_gece and don_yarin:
    don_cumle = "Hem bu gece hem de yarın don riski kapıda; dışarı çıkarken ve bitkiler için önlem almayı unutma."
  elif don_bu_gece:
    don_cumle = "Bu gece don riski bekleniyor, sabaha karşı sıcaklık eksilere inebilir."
  elif don_yarin:
    don_cumle = "Yarın don riski görünüyor; özellikle sabah erken saatlerde kalın giyinmekte fayda var."
  else:
    don_cumle = f"Yarın en yüksek sıcaklığın {yarin_max}°C civarında olması bekleniyor." if yarin_max is not None else ""

  ek = f" {basinc_yorum}" if basinc_yorum else ""
  return f"{giris} {don_cumle}{ek}".strip()


def kiyafet_tavsiyesi_uret(kayit):
  t_min = kayit.get("MGM_Yarin_EnDusuk_C")
  if t_min is None:
    t_min = kayit.get("OM_Yarin_EnDusuk_C")
  t_max = kayit.get("MGM_Yarin_EnYuksek_C")
  if t_max is None:
    t_max = kayit.get("OM_Yarin_EnYuksek_C")

  if t_min is None or t_max is None:
    return "Yarın için yeterli sıcaklık tahmini alınamadı."

  def oner(temp):
    if temp <= 0:
      return f"Kalın kaban, atkı, bere ve eldiven ({temp}°C)"
    elif temp <= 7:
      return f"Kalın mont/kaban ve kazak ({temp}°C)"
    elif temp <= 14:
      return f"Orta kalınlıkta ceket veya hırka ({temp}°C)"
    elif temp <= 21:
      return f"İnce ceket veya uzun kollu tişört ({temp}°C)"
    else:
      return f"Kısa kollu ve ferah kıyafetler ({temp}°C)"

  t_aksam = round((t_min + t_max) / 2, 1)
  return (
      f"<b>Sabah:</b> {oner(t_min)}<br>"
      f"<b>Öğlen:</b> {oner(t_max)}<br>"
      f"<b>Akşam:</b> {oner(t_aksam)}"
  )


def tarim_notu_uret(kayit, ciy_noktasi, gdd, kumulatif_gdd, delta_t, soguklama, kum_soguklama):
  sicaklik = kayit.get("MGM_Anlik_C") if kayit.get("MGM_Anlik_C") is not None else kayit.get("OM_Anlik_C")
  ruzgar = kayit.get("MGM_Ruzgar_kmh") if kayit.get("MGM_Ruzgar_kmh") is not None else (kayit.get("OM_Ruzgar_kmh") or 0)
  nem = kayit.get("MGM_Nem") if kayit.get("MGM_Nem") is not None else (kayit.get("OM_Nem") or 0)

  mgm_yagis = kayit.get("MGM_Yagis_24s_mm")
  om_yagis = kayit.get("OM_Yagis_Gunluk_mm")
  yagis = (
      mgm_yagis if mgm_yagis is not None
      else (om_yagis if om_yagis is not None else 0)
  )
  yagis_detay = (
      f"MGM ölçümü: {mgm_yagis} mm (OM tahmini: {om_yagis} mm)"
      if mgm_yagis is not None and om_yagis is not None
      else f"yağış: {yagis} mm"
  )

  et0 = kayit.get("OM_ET0_mm")
  toprak_0 = kayit.get("OM_Toprak_0cm_C")
  toprak_6 = kayit.get("OM_Toprak_6cm_C")
  t_min = kayit.get("MGM_EnDusuk_C") if kayit.get("MGM_EnDusuk_C") is not None else kayit.get("OM_EnDusuk_C")
  t_max = kayit.get("MGM_EnYuksek_C") if kayit.get("MGM_EnYuksek_C") is not None else kayit.get("OM_EnYuksek_C")
  hava = str(kayit.get("MGM_Hava_Durumu") or "").lower()
  yagisli = ("yağmur" in hava) or ("kar" in hava) or ("sağanak" in hava) or (yagis > 0.5)

  # 1. İlaçlama ve Delta-T
  if sicaklik is not None and sicaklik < 5:
    ilac = "Uygun değil (sıcaklık düşük/don riski)."
  elif yagisli:
    ilac = "Uygun değil (yağış ilacı yıkayabilir)."
  elif ruzgar >= 15:
    ilac = f"Uygun değil (rüzgar {ruzgar} km/s, sürüklenme riski yüksek)."
  elif delta_t is not None and delta_t > 10:
    ilac = f"Dikkatli olun (Delta-T {delta_t}°C yüksek; damlacıklar yaprağa ulaşmadan buharlaşabilir)."
  elif delta_t is not None and delta_t < 2:
    ilac = f"Dikkatli olun (Delta-T {delta_t}°C çok düşük; sürüklenme/ters rüzgar riski var)."
  else:
    ilac = f"Uygun (rüzgar sakin, yağış yok{f', Delta-T {delta_t}°C ideal aralıkta' if delta_t is not None else ''})."

  # 2. Gübreleme
  if sicaklik is not None and sicaklik <= 2:
    gubre = "Toprak/yaprak gübrelemesi için soğuk; don geçene kadar ertelemek daha sağlıklı."
  elif yagisli and yagis < 10:
    gubre = "Taban/granül gübre için uygun (hafif yağış toprağa karışmasına yardımcı olur)."
  elif nem >= 80 and not yagisli:
    gubre = "Yüksek nem nedeniyle yaprak gübrelemesi öncesi mantar riskine dikkat edin."
  else:
    gubre = "Hava koşulları normal; bitkinin gelişim dönemine göre uygulanabilir."

  # 3. Sulama / Buharlaşma (ET0 destekli)
  if et0 is not None:
    su_dengesi = round(float(yagis) - float(et0), 1)
    if su_dengesi >= 2:
      sulama = f"Su dengesi belirgin şekilde artıda (+{su_dengesi} mm; {yagis_detay}, ET₀ {et0} mm). Genel olarak sulama ertelenebilir."
    elif su_dengesi >= 0:
      sulama = f"Su dengesi hafif artıda/dengede (+{su_dengesi} mm; {yagis_detay}, ET₀ {et0} mm), ancak yağış hafif olduğu için derin toprak nemi kontrol edilmeli."
    else:
      sulama = f"Su dengesi ekside ({su_dengesi} mm; {yagis_detay}, ET₀ buharlaşma {et0} mm). Nem kaybı artabilir."
  elif yagis >= 3 or (yagisli and nem >= 75):
    sulama = "Yağış desteği var; genel olarak sulama ertelenebilir (toprak nemi ve bitkiye göre kontrol edin)."
  elif ruzgar >= 20 and nem < 50:
    sulama = "Rüzgar ve düşük nem nedeniyle buharlaşma eğilimi yüksek; nem kaybı artabilir."
  else:
    sulama = "Buharlaşma normal seviyede; sulama kararı toprak nemi ve bitkinin dönemine göre verilebilir."

  # 4. Mantar Hastalığı Riski
  if sicaklik is not None and 10 <= sicaklik <= 25 and nem >= 80:
    mantar = "Yüksek (ılıman sıcaklık ve yüksek nem fungal hastalıklar için uygun)."
  elif sicaklik is not None and 8 <= sicaklik <= 28 and nem >= 70:
    mantar = "Orta (yaprak ıslaklığı ve havalanmaya dikkat edilebilir)."
  else:
    mantar = "Düşük"

  # 5. Isı Stresi / Gün İçi Sıcaklık Farkı
  stres_notu = ""
  if t_max is not None and t_min is not None:
    gun_fark = round(float(t_max) - float(t_min), 1)
    if float(t_max) >= 35:
      stres_notu = f"<br><b>Sıcaklık Stresi:</b> Yüksek ({t_max} °C) — bitkilerde su stresi görülebilir."
    elif gun_fark >= 15:
      stres_notu = f"<br><b>Gün İçi Fark Uyarısı:</b> Gece-gündüz farkı yüksek ({gun_fark} °C) — hassas bitkilerde stres oluşabilir."

  # 6. Toprak Sıcaklığı
  toprak_metni = (
      f"<b>Toprak Sıcaklığı:</b> Yüzey (0 cm) {toprak_0} °C | Kök (6 cm) {toprak_6} °C"
      if toprak_0 is not None and toprak_6 is not None else ""
  )

  # Çiy noktası yorumu
  if ciy_noktasi is not None and sicaklik is not None:
    fark_ciy = sicaklik - ciy_noktasi
    if fark_ciy <= 2:
      ciy_yorum = "yapraklarda çiy/kırağı ve mantar riski yüksek"
    elif fark_ciy <= 5:
      ciy_yorum = "hafif nemlenme olabilir"
    else:
      ciy_yorum = "hava nispeten kuru, çiy beklenmiyor"
    ciy_metni = f"{ciy_noktasi} °C ({ciy_yorum})"
  else:
    ciy_metni = "-"

  # GDD yorumu
  if gdd == 0:
    gdd_yorum = "soğuk nedeniyle bitki gelişimi durgun"
  elif gdd < 5:
    gdd_yorum = "yavaş gelişim"
  else:
    gdd_yorum = "aktif gelişim"

  return (
      f"<b>İlaçlama:</b> {ilac}<br>"
      f"<b>Gübreleme:</b> {gubre}<br>"
      f"<b>Sulama / Buharlaşma:</b> {sulama}<br>"
      f"<b>Mantar Hastalığı Riski:</b> {mantar}<br>"
      f"{f'{toprak_metni}<br>' if toprak_metni else ''}"
      f"<b>Çiy Noktası:</b> {ciy_metni}<br>"
      f"<b>GDD (Bitki Gelişim Isısı):</b> {gdd} ({gdd_yorum}) | <b>Yıl İçi Toplam:</b> {kumulatif_gdd}<br>"
      f"<b>Soğuklama Süresi (0–7.2°C):</b> Bugün ~{soguklama} saat | <b>Sezon Toplamı:</b> ~{kum_soguklama} saat"
      f"{stres_notu}"
  )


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
        "&current=temperature_2m,relative_humidity_2m,wind_speed_10m,surface_pressure,precipitation,soil_temperature_0cm,soil_temperature_6cm"
        "&daily=temperature_2m_max,temperature_2m_min,precipitation_sum,et0_fao_evapotranspiration"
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
    et0 = daily.get("et0_fao_evapotranspiration", [])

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
        "OM_ET0_mm": et0[0] if len(et0) > 0 else None,
        "OM_Toprak_0cm_C": current.get("soil_temperature_0cm"),
        "OM_Toprak_6cm_C": current.get("soil_temperature_6cm"),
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
        "OM_ET0_mm": None,
        "OM_Toprak_0cm_C": None,
        "OM_Toprak_6cm_C": None,
    }


def met_norway_veri_cek():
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
  don_bu_gece = any(
      isinstance(x, (int, float)) and x <= 0
      for x in [kayit.get("MGM_Anlik_C"), kayit.get("MGM_EnDusuk_C"), kayit.get("OM_EnDusuk_C")]
  )
  don_yarin = any(
      isinstance(x, (int, float)) and x <= 0
      for x in [kayit.get("MGM_Yarin_EnDusuk_C"), kayit.get("OM_Yarin_EnDusuk_C")]
  )

  if don_bu_gece:
    uyarilar.append("DON RİSKİ (Bu Gece)")
  if don_yarin:
    uyarilar.append("DON RİSKİ (Yarın)")

  ruzgarlar = [
      kayit.get("MGM_Ruzgar_kmh"),
      kayit.get("OM_Ruzgar_kmh"),
      kayit.get("MET_Ruzgar_kmh"),
  ]
  gecerli_ruz = [r for r in ruzgarlar if isinstance(r, (int, float))]
  if gecerli_ruz and max(gecerli_ruz) >= 40:
    uyarilar.append("KUVVETLİ RÜZGAR")

  hava = str(kayit.get("MGM_Hava_Durumu") or "").lower()
  if "kar" in hava:
    uyarilar.append("KAR YAĞIŞI")
  elif "yağmur" in hava or "sağanak" in hava:
    uyarilar.append("YAĞIŞ")

  return uyarilar, (don_bu_gece or don_yarin), don_bu_gece, don_yarin


def don_arsivine_ekle(kayit, don_bu_gece, don_yarin):
  """Don riski olan günleri gelecekteki çalışmalar için ayrı Excel dosyasına kaydeder."""
  if not (don_bu_gece or don_yarin):
    return

  en_dusukler = [
      x for x in [
          kayit.get("MGM_EnDusuk_C"),
          kayit.get("OM_EnDusuk_C"),
          kayit.get("MGM_Yarin_EnDusuk_C"),
          kayit.get("OM_Yarin_EnDusuk_C"),
      ]
      if isinstance(x, (int, float))
  ]
  zaman_etiket = (
      "Bu Gece ve Yarın" if (don_bu_gece and don_yarin)
      else ("Bu Gece" if don_bu_gece else "Yarın")
  )
  yeni_satir = {
      "Tarih": kayit["Tarih"],
      "Don_Donemi": zaman_etiket,
      "MGM_Anlik_C": kayit.get("MGM_Anlik_C"),
      "Beklenen_Min_C": min(en_dusukler) if en_dusukler else None,
      "MGM_Hava_Durumu": kayit.get("MGM_Hava_Durumu"),
      "MGM_Nem": kayit.get("MGM_Nem"),
  }
  yeni_df = pd.DataFrame([yeni_satir])

  if os.path.exists(DON_ARSIV_DOSYASI):
    mevcut = pd.read_excel(DON_ARSIV_DOSYASI)
    if kayit["Tarih"] in mevcut["Tarih"].astype(str).values:
      return
    birlesik = pd.concat([mevcut, yeni_df], ignore_index=True)
  else:
    birlesik = yeni_df

  birlesik.to_excel(DON_ARSIV_DOSYASI, index=False)


def tarihte_bugun_getir(df, simdi):
  """E-postayı şişirmemek için sadece 1 yıl önce bugün hava durumunun nasıl olduğunu getirir."""
  gecen_yil_tarih = f"{simdi.year - 1}-{simdi.strftime('%m-%d')}"
  gecmis = df[df["Tarih"].astype(str) == gecen_yil_tarih]
  if gecmis.empty:
    return ""

  row = gecmis.iloc[0]
  sic = row.get("MGM_Anlik_C", "-")
  hava = row.get("MGM_Hava_Durumu", "-")
  don_notu = (
      " (<b>Don riski vardı</b>)" if row.get("Don_Riski_Var") == "Evet" else ""
  )
  return (
      f"<b>1 yıl önce bugün ({gecen_yil_tarih}):</b> {sic} °C, {hava}{don_notu}"
  )


def trend_ve_rekor_hesapla(df, son_kayit):
  son_30 = df.tail(30)
  parcalar = []
  if len(df) >= 2 and "MGM_Anlik_C" in df.columns:
    dun = df.sort_values("Tarih").iloc[-2]["MGM_Anlik_C"]
    bugun = son_kayit.get("MGM_Anlik_C")
    if pd.notna(dun) and bugun is not None:
      fark = round(float(bugun) - float(dun), 1)
      yon = "arttı" if fark > 0 else "düştü"
      parcalar.append(f"Düne göre <b>{abs(fark)} °C {yon}</b>.")
  if "MGM_Anlik_C" in son_30.columns and son_30["MGM_Anlik_C"].notna().any():
    en_soguk = son_30["MGM_Anlik_C"].min()
    en_sicak = son_30["MGM_Anlik_C"].max()
    parcalar.append(
        f"Son 30 gün: en soğuk öğlen <b>{en_soguk} °C</b>, en sıcak <b>{en_sicak} °C</b>."
    )
  if len(df) >= 5 and "MGM_Anlik_C" in df.columns and son_kayit.get("MGM_Anlik_C") is not None:
    if float(son_kayit["MGM_Anlik_C"]) <= float(df["MGM_Anlik_C"].min()):
      parcalar.append("<b>Bugün arşivdeki en soğuk öğlen ölçümü kaydedildi!</b>")
    elif float(son_kayit["MGM_Anlik_C"]) >= float(df["MGM_Anlik_C"].max()):
      parcalar.append("<b>Bugün arşivdeki en sıcak öğlen ölçümü kaydedildi!</b>")
  return " ".join(parcalar)


def dogruluk_karnesi_hesapla(df):
  if len(df) < 2:
    return None, None, 0
  df_sirali = df.sort_values("Tarih").reset_index(drop=True)
  mgm_hatalar, om_hatalar = [], []
  for i in range(1, len(df_sirali)):
    onceki, bugun = df_sirali.iloc[i - 1], df_sirali.iloc[i]
    if (pd.to_datetime(bugun["Tarih"]) - pd.to_datetime(onceki["Tarih"])).days != 1:
      continue
    if pd.notna(onceki.get("MGM_Yarin_EnYuksek_C")) and pd.notna(bugun.get("MGM_EnYuksek_C")):
      mgm_hatalar.append(abs(float(onceki["MGM_Yarin_EnYuksek_C"]) - float(bugun["MGM_EnYuksek_C"])))
    if pd.notna(onceki.get("OM_Yarin_EnYuksek_C")) and pd.notna(bugun.get("OM_EnYuksek_C")):
      om_hatalar.append(abs(float(onceki["OM_Yarin_EnYuksek_C"]) - float(bugun["OM_EnYuksek_C"])))
  mgm_mae = round(sum(mgm_hatalar) / len(mgm_hatalar), 2) if mgm_hatalar else None
  om_mae = round(sum(om_hatalar) / len(om_hatalar), 2) if om_hatalar else None
  return mgm_mae, om_mae, max(len(mgm_hatalar), len(om_hatalar))


def grafikleri_ve_readme_guncelle(df, son_kayit, uyarilar):
  son_30 = df.tail(30).copy()

  # 1. Sıcaklık grafiği
  plt.figure(figsize=(10, 4.5))
  if "MGM_Anlik_C" in son_30.columns:
    plt.plot(son_30["Tarih"], son_30["MGM_Anlik_C"], marker="o", label="MGM (°C)", color="#1f77b4")
  if "OM_Anlik_C" in son_30.columns:
    plt.plot(son_30["Tarih"], son_30["OM_Anlik_C"], marker="s", label="Open-Meteo (°C)", color="#ff7f0e")
  if "MET_Anlik_C" in son_30.columns and son_30["MET_Anlik_C"].notna().any():
    plt.plot(son_30["Tarih"], son_30["MET_Anlik_C"], marker="^", label="MET Norway (°C)", color="#2ca02c")
  plt.title("Konya Ereğli - Günlük Anlık Sıcaklık Karşılaştırması (Son 30 Gün)")
  plt.xlabel("Tarih")
  plt.ylabel("Sıcaklık (°C)")
  plt.xticks(rotation=45, ha="right")
  plt.grid(True, linestyle="--", alpha=0.5)
  plt.legend()
  plt.tight_layout()
  plt.savefig(GRAFIK_SICAKLIK, dpi=150)
  plt.close()

  # 2. Nem ve Rüzgar grafiği
  fig, ax1 = plt.subplots(figsize=(10, 4.5))
  ax1.set_xlabel("Tarih")
  ax1.set_ylabel("Nem (%)", color="#17becf")
  if "MGM_Nem" in son_30.columns:
    ax1.plot(son_30["Tarih"], son_30["MGM_Nem"], marker="o", color="#17becf")
  ax1.tick_params(axis="y", labelcolor="#17becf")
  plt.xticks(rotation=45, ha="right")
  ax2 = ax1.twinx()
  ax2.set_ylabel("Rüzgar Hızı (km/s)", color="#9467bd")
  if "MGM_Ruzgar_kmh" in son_30.columns:
    ax2.plot(son_30["Tarih"], son_30["MGM_Ruzgar_kmh"], marker="s", linestyle="--", color="#9467bd")
  ax2.tick_params(axis="y", labelcolor="#9467bd")
  plt.title("Konya Ereğli - Nem (%) ve Rüzgar Hızı (km/s) (Son 30 Gün)")
  fig.tight_layout()
  plt.savefig(GRAFIK_NEM_RUZGAR, dpi=150)
  plt.close()

  # 3. Kaynaklar arası sapma grafiği (MGM - Open-Meteo)
  plt.figure(figsize=(10, 4))
  if "Sicaklik_Farki_C" in son_30.columns and son_30["Sicaklik_Farki_C"].notna().any():
    renkler = ["#d9534f" if x > 0 else "#1f77b4" for x in son_30["Sicaklik_Farki_C"].fillna(0)]
    plt.bar(son_30["Tarih"], son_30["Sicaklik_Farki_C"].fillna(0), color=renkler)
    plt.axhline(0, color="#333", linewidth=0.8)
  plt.title("Kaynaklar Arası Sapma (MGM - Open-Meteo, °C)")
  plt.xlabel("Tarih")
  plt.ylabel("Fark (°C)")
  plt.xticks(rotation=45, ha="right")
  plt.grid(True, axis="y", linestyle="--", alpha=0.5)
  plt.tight_layout()
  plt.savefig(GRAFIK_SAPMA, dpi=150)
  plt.close()

  uyari_md = f"\n> **Aktif Uyarılar:** {', '.join(uyarilar)}\n" if uyarilar else ""
  readme_icerik = f"""# Konya Ereğli Günlük Hava Durumu Arşivi

Bu depo, her gün otomatik olarak **MGM**, **Open-Meteo** ve **MET Norway** üzerinden Konya Ereğli verilerini çeker, karşılaştırır ve Excel dosyasında arşivler. Don riski tespit edilen günler ayrıca `{DON_ARSIV_DOSYASI}` dosyasına kaydedilir.
{uyari_md}
## Son Güncelleme ({son_kayit['Tarih']} {son_kayit['Saat']})
* **MGM Anlık:** {son_kayit['MGM_Anlik_C']} °C ({son_kayit['MGM_Hava_Durumu']})
* **Open-Meteo Anlık:** {son_kayit['OM_Anlik_C']} °C
* **MET Norway Anlık:** {son_kayit['MET_Anlik_C']} °C
* **Sıcaklık Farkı (MGM - OM):** {son_kayit['Sicaklik_Farki_C']} °C

## Grafikler
![Sıcaklık Karşılaştırma Grafiği]({GRAFIK_SICAKLIK})
![Nem ve Rüzgar Grafiği]({GRAFIK_NEM_RUZGAR})
![Sapma Grafiği]({GRAFIK_SAPMA})
"""
  with open(README_DOSYASI, "w", encoding="utf-8") as f:
    f.write(readme_icerik)


def eposta_gonder(
    kayit, uyarilar, mgm_mae, om_mae, gun_sayisi,
    trend_html, kiyafet_html, tarim_html, hissedilen, tarihte_bugun_html,
    kisa_ozet_html, haftalik_html
):
  gmail_user = os.environ.get("GMAIL_USER")
  gmail_pass = os.environ.get("GMAIL_PASS")
  if not gmail_user or not gmail_pass:
    return

  uyari_onek = f"[DİKKAT: {', '.join(uyarilar)}] " if uyarilar else ""
  msg = MIMEMultipart("related")
  msg["From"] = gmail_user
  msg["To"] = gmail_user
  msg["Subject"] = f"{uyari_onek}Ereğli Hava Durumu Özeti ({kayit['Tarih']})"

  tarih_kutusu = (
      f'<div style="background:#fff8e6; padding:12px; border-left:4px solid #f0ad4e; margin:12px 0; max-width:550px;">'
      f'<h3 style="margin-top:0;">Tarihte Bugün</h3>{tarihte_bugun_html}</div>'
      if tarihte_bugun_html else ""
  )

  haftalik_kutu = (
      f'<div style="background:#f5f0ff; padding:10px 14px; border-left:4px solid #6f42c1; margin:10px 0; max-width:550px;">'
      f'{haftalik_html}</div>'
      if haftalik_html else ""
  )

  html = f"""
    <html>
      <body style="font-family: Arial, sans-serif; color: #222; line-height: 1.5;">
        <h2>Konya Ereğli Günlük Hava Durumu Özeti</h2>

        <div style="background:#eef5ff; padding:12px 15px; border-left:4px solid #0d6efd; border-radius:4px; margin:12px 0; max-width:550px;">
          <strong>Günün Özeti:</strong> {kisa_ozet_html}
        </div>
        {haftalik_kutu}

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

        <p>
          <strong>Hissedilen Sıcaklık:</strong> {hissedilen if hissedilen is not None else '-'} °C<br>
          <strong>Anlık Fark (MGM - OM):</strong> {kayit['Sicaklik_Farki_C']} °C<br>
          <strong>Yarınki En Yüksek Tahmin:</strong> MGM {kayit['MGM_Yarin_EnYuksek_C']} °C | Open-Meteo {kayit['OM_Yarin_EnYuksek_C']} °C<br>
          {f'<strong>Trend:</strong> {trend_html}<br>' if trend_html else ''}
          {f'<strong>Tahmin Doğruluk Karnesi ({gun_sayisi} gün):</strong> MGM ±{mgm_mae} °C | OM ±{om_mae} °C' if gun_sayisi > 0 else ''}
        </p>

        {tarih_kutusu}

        <div style="background:#f8fafc; padding:12px; border-left:4px solid #1f77b4; margin:12px 0; max-width:550px;">
          <h3 style="margin-top:0;">Yarın İçin Kıyafet Tavsiyesi</h3>
          {kiyafet_html}
        </div>

        <div style="background:#f4fbf4; padding:12px; border-left:4px solid #2ca02c; margin:12px 0; max-width:550px;">
          <h3 style="margin-top:0;">Bugün İçin Tarımsal Not</h3>
          {tarim_html}
        </div>

        <p><img src="cid:grafik1" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>
        <p><img src="cid:grafik2" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>
        <p><img src="cid:grafik3" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>
      </body>
    </html>
    """
  msg.attach(MIMEText(html, "html", "utf-8"))

  for cid, dosya in [("grafik1", GRAFIK_SICAKLIK), ("grafik2", GRAFIK_NEM_RUZGAR), ("grafik3", GRAFIK_SAPMA)]:
    if os.path.exists(dosya):
      with open(dosya, "rb") as img:
        mime_img = MIMEImage(img.read())
        mime_img.add_header("Content-ID", f"<{cid}>")
        mime_img.add_header("Content-Disposition", "inline", filename=dosya)
        msg.attach(mime_img)

  try:
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
      server.login(gmail_user, gmail_pass)
      server.sendmail(gmail_user, gmail_user, msg.as_string())
  except Exception as e:
    print(f"E-posta hatası: {e}")


def aylik_ozet_gonder_gerekirse(df, simdi):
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

  msg = MIMEMultipart()
  msg["From"] = gmail_user
  msg["To"] = gmail_user
  msg["Subject"] = f"Ereğli Aylık Hava Durumu Raporu ve Yedekler ({ay_etiket})"
  icerik = f"""Konya Ereğli Aylık Özet Raporu ({ay_etiket})

Kayıtlı Gün Sayısı: {len(ay_df)}
En Soğuk Öğlen Ölçümü (MGM): {ay_df["MGM_Anlik_C"].min()} °C
En Sıcak Öğlen Ölçümü (MGM): {ay_df["MGM_Anlik_C"].max()} °C
Ortalama MGM - Open-Meteo Farkı: {round(ay_df["Sicaklik_Farki_C"].mean(), 2) if ay_df["Sicaklik_Farki_C"].notna().any() else '-'} °C

Güncel Excel arşivinizin ve (varsa) don riski arşivinizin yedeği bu e-postaya eklenmiştir.
"""
  msg.attach(MIMEText(icerik, "plain", "utf-8"))

  for dosya in [EXCEL_DOSYASI, DON_ARSIV_DOSYASI]:
    if os.path.exists(dosya):
      with open(dosya, "rb") as f:
        ek = MIMEApplication(f.read(), Name=dosya)
        ek["Content-Disposition"] = f'attachment; filename="{dosya}"'
        msg.attach(ek)

  try:
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
      server.login(gmail_user, gmail_pass)
      server.sendmail(gmail_user, gmail_user, msg.as_string())
  except Exception as e:
    print(f"Aylık e-posta hatası: {e}")


def excele_ekle(yeni_kayit):
  yeni_df = pd.DataFrame([yeni_kayit])
  if os.path.exists(EXCEL_DOSYASI):
    mevcut_df = pd.read_excel(EXCEL_DOSYASI)
    if yeni_kayit["Tarih"] in mevcut_df["Tarih"].astype(str).values:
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

  soguklama = soguklama_saati_tahmini(
      mgm.get("MGM_EnDusuk_C") if mgm.get("MGM_EnDusuk_C") is not None else om.get("OM_EnDusuk_C"),
      mgm.get("MGM_EnYuksek_C") if mgm.get("MGM_EnYuksek_C") is not None else om.get("OM_EnYuksek_C"),
  )

  kayit = {
      "Tarih": simdi.strftime("%Y-%m-%d"),
      "Saat": simdi.strftime("%H:%M"),
      "Sicaklik_Farki_C": fark,
      "Soguklama_Saat": soguklama,
      **mgm,
      **om,
      **met,
  }
  uyarilar, don_var, don_bu_gece, don_yarin = uyarilari_tespit_et(kayit)
  kayit["Don_Riski_Var"] = "Evet" if don_var else "Hayır"

  df = excele_ekle(kayit)
  don_arsivine_ekle(kayit, don_bu_gece, don_yarin)

  sic_anlik = kayit.get("MGM_Anlik_C") if kayit.get("MGM_Anlik_C") is not None else kayit.get("OM_Anlik_C")
  nem_anlik = kayit.get("MGM_Nem") if kayit.get("MGM_Nem") is not None else kayit.get("OM_Nem")

  ciy = ciy_noktasi_hesapla(sic_anlik, nem_anlik)
  delta_t = yas_termo_ve_delta_t(sic_anlik, nem_anlik)
  gdd = gdd_hesapla(
      kayit.get("MGM_EnDusuk_C") if kayit.get("MGM_EnDusuk_C") is not None else kayit.get("OM_EnDusuk_C"),
      kayit.get("MGM_EnYuksek_C") if kayit.get("MGM_EnYuksek_C") is not None else kayit.get("OM_EnYuksek_C"),
  )
  kumulatif_gdd = kumulatif_gdd_hesapla(df, simdi)
  kum_soguklama = kumulatif_soguklama_hesapla(df, simdi)
  mgm_mae, om_mae, gun_sayisi = dogruluk_karnesi_hesapla(df)
  trend_html = trend_ve_rekor_hesapla(df, kayit)
  tarihte_bugun_html = tarihte_bugun_getir(df, simdi)
  kiyafet_html = kiyafet_tavsiyesi_uret(kayit)
  tarim_html = tarim_notu_uret(kayit, ciy, gdd, kumulatif_gdd, delta_t, soguklama, kum_soguklama)
  hissedilen = hissedilen_sicaklik(
      sic_anlik,
      kayit.get("MGM_Ruzgar_kmh") if kayit.get("MGM_Ruzgar_kmh") is not None else kayit.get("OM_Ruzgar_kmh"),
  )
  basinc_yorum = basinc_yorumu_uret(df, kayit)
  haftalik_html = haftalik_ozet_uret(df, simdi)
  kisa_ozet_html = gunluk_kisa_ozet_uret(kayit, hissedilen, don_bu_gece, don_yarin, basinc_yorum)

  grafikleri_ve_readme_guncelle(df, kayit, uyarilar)
  eposta_gonder(
      kayit, uyarilar, mgm_mae, om_mae, gun_sayisi,
      trend_html, kiyafet_html, tarim_html, hissedilen, tarihte_bugun_html,
      kisa_ozet_html, haftalik_html
  )
  aylik_ozet_gonder_gerekirse(df, simdi)
