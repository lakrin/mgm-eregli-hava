import calendar
from datetime import datetime, timedelta
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import json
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
DATA_JSON_DOSYASI = "data.json"

EREGLI_LAT = 37.5133
EREGLI_LON = 34.0467

# "oto" = sadece çeyrek/yıl sonlarında çizer. İstersen "hepsi" yapabilirsin.
GRAFIK_MODU = "oto"

# sabah, oglen, aksam, gun_sonu (veya manuel)
RUN_SLOT = os.environ.get("RUN_SLOT", "manuel").strip().lower()

TOPLANABILIR_SUTUNLAR = [
    "MGM_Yagis_24s_mm",
    "OM_Yagis_Gunluk_mm",
    "OM_ET0_mm",
    "Soguklama_Saat",
]

ORTALAMA_SUTUNLAR = [
    "MGM_Anlik_C",
    "OM_Anlik_C",
    "MET_Anlik_C",
    "MGM_Nem",
    "OM_Nem",
    "MET_Nem",
    "MGM_Ruzgar_kmh",
    "OM_Ruzgar_kmh",
    "MET_Ruzgar_kmh",
    "MGM_Basinc_hPa",
    "OM_Basinc_hPa",
    "MET_Basinc_hPa",
    "OM_Toprak_0cm_C",
    "OM_Toprak_6cm_C",
]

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


def tr_simdi():
  return datetime.utcnow() + timedelta(hours=3)


def temizle(deger):
  return None if deger == -9999 else deger


def ruzgar_yonu_cevir(derece):
  if derece is None:
    return "-"
  try:
    d = float(derece) % 360
  except (ValueError, TypeError):
    return "-"
  yonler = [
      "K (Yıldız)", "KD (Poyraz)", "D (Gündoğusu)", "GD (Keşişleme)",
      "G (Kıble)", "GB (Lodos)", "B (Günbatısı)", "KB (Karayel)",
  ]
  idx = int((d + 22.5) // 45) % 8
  return f"{yonler[idx]} ({int(round(d))}°)"


def mgm_saat_tr(veri_zamani):
  if not veri_zamani:
    return "-"
  try:
    dt_utc = datetime.strptime(str(veri_zamani)[:19], "%Y-%m-%dT%H:%M:%S")
    dt_tr = dt_utc + timedelta(hours=3)
    return dt_tr.strftime("%H:%M")
  except Exception:
    return str(veri_zamani)


def yagis_saatlerini_grupla(
    saat_listesi, yagis_listesi, olasilik_listesi=None, hedef_tarih="", etiket="Bugün"
):
  yagisli_saatler = []
  for i, zaman in enumerate(saat_listesi):
    if not str(zaman).startswith(hedef_tarih):
      continue
    mm = yagis_listesi[i] if i < len(yagis_listesi) and yagis_listesi[i] is not None else 0
    ol = (
        olasilik_listesi[i]
        if olasilik_listesi and i < len(olasilik_listesi) and olasilik_listesi[i] is not None
        else 0
    )
    if mm >= 0.1 or ol >= 50:
      yagisli_saatler.append(int(str(zaman)[11:13]))

  if not yagisli_saatler:
    return f"{etiket} saatlik yağış beklenmiyor."

  araliklar = []
  bas = bit = yagisli_saatler[0]
  for s in yagisli_saatler[1:]:
    if s == bit + 1:
      bit = s
    else:
      araliklar.append(f"{bas:02d}:00–{bit + 1:02d}:00")
      bas = bit = s
  araliklar.append(f"{bas:02d}:00–{bit + 1:02d}:00")
  return f"{etiket} {' ve '.join(araliklar)} arası yağış bekleniyor."


def yarin_kaynak_notu_uret(yarin_yagis_saat, kaynak="Open-Meteo"):
  if not yarin_yagis_saat:
    return ""
  if "beklenmiyor" in yarin_yagis_saat.lower():
    return f"Yarın {kaynak} verilerine göre yağış beklenmiyor."
  aralik = yarin_yagis_saat
  if aralik.startswith("Yarın "):
    aralik = aralik[len("Yarın "):]
  if aralik.endswith(" arası yağış bekleniyor."):
    aralik = aralik[:-len(" arası yağış bekleniyor.")]
  return f"Yarın {aralik} arası {kaynak} verilerine göre yağış bekleniyor."


def hissedilen_sicaklik(sicaklik, ruzgar_kmh):
  if sicaklik is None or ruzgar_kmh is None:
    return None
  if sicaklik <= 10 and ruzgar_kmh > 4.8:
    v = ruzgar_kmh**0.16
    return round(13.12 + 0.6215 * sicaklik - 11.37 * v + 0.3965 * sicaklik * v, 1)
  return round(sicaklik, 1)


def ciy_noktasi_hesapla(sicaklik, nem):
  if sicaklik is None or nem is None or nem <= 0:
    return None
  a, b = 17.27, 237.7
  alpha = ((a * sicaklik) / (b + sicaklik)) + math.log(nem / 100.0)
  return round((b * alpha) / (a - alpha), 1)


def yas_termo_ve_delta_t(sicaklik, nem):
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
  if t_min is None or t_max is None:
    return 0.0
  return round(max(0.0, ((t_min + t_max) / 2.0) - baz), 1)


def soguklama_saati_tahmini(t_min, t_max):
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
  if df.empty or "Soguklama_Saat" not in df.columns:
    return 0
  yil_basi = f"{simdi.year - 1}-10-01" if simdi.month < 6 else f"{simdi.year}-10-01"
  sezon = df[df["Tarih"].astype(str) >= yil_basi]
  return int(pd.to_numeric(sezon["Soguklama_Saat"], errors="coerce").fillna(0).sum())


def basinc_yorumu_uret(df, kayit):
  bugun_b = kayit.get("MGM_Basinc_hPa") if kayit.get("MGM_Basinc_hPa") is not None else kayit.get("OM_Basinc_hPa")
  if bugun_b is None or len(df) < 2 or "MGM_Basinc_hPa" not in df.columns:
    return ""
  dun_b = df.sort_values("Tarih").iloc[-2].get("MGM_Basinc_hPa")
  if pd.isna(dun_b):
    return ""
  fark = round(float(bugun_b) - float(dun_b), 1)
  if fark <= -2:
    return f"Basınç düne göre düşüyor ({fark} hPa) — hava bozma eğiliminde olabilir."
  if fark >= 2:
    return f"Basınç düne göre yükseliyor (+{fark} hPa) — hava açma eğiliminde."
  return f"Basınç stabil ({bugun_b} hPa)."


def haftalik_ozet_uret(df, simdi):
  if simdi.weekday() != 6 or len(df) < 2:
    return ""
  son_7 = df.sort_values("Tarih").tail(7)
  ser = pd.to_numeric(son_7["MGM_Anlik_C"], errors="coerce")
  ort_sic = round(ser.mean(), 1) if ser.notna().any() else "-"
  don_say = (son_7.get("Don_Riski_Var") == "Evet").sum() if "Don_Riski_Var" in son_7.columns else 0
  return (
      f"<b>Bu Haftanın Özeti (Son {len(son_7)} gün):</b> "
      f"Ortalama sıcaklık <b>{ort_sic} °C</b>, "
      f"don riski görülen gün sayısı <b>{don_say}</b>."
  )


def gunluk_kisa_ozet_uret(kayit, hissedilen, don_bu_gece, don_yarin, don_siddet, basinc_yorum):
  hava = str(kayit.get("MGM_Hava_Durumu") or "değişken").lower()
  sic = kayit.get("MGM_Anlik_C") if kayit.get("MGM_Anlik_C") is not None else kayit.get("OM_Anlik_C")
  yarin_max = kayit.get("MGM_Yarin_EnYuksek_C") if kayit.get("MGM_Yarin_EnYuksek_C") is not None else kayit.get("OM_Yarin_EnYuksek_C")
  yagis_saat = kayit.get("OM_Yagis_Saatleri") or ""
  yarin_yagis_saat = kayit.get("OM_Yarin_Yagis_Saatleri") or ""

  if sic is None:
    return "Bugün Ereğli için güncel özet hazırlanıyor."

  if sic <= 2:
    giris = f"Bugün Ereğli'de oldukça soğuk ve {hava} bir gün var ({sic}°C, hissedilen {hissedilen}°C)."
  elif sic <= 12:
    giris = f"Ereğli'de bugün serin ve {hava} bir hava hakim ({sic}°C, hissedilen {hissedilen}°C)."
  else:
    giris = f"Bugün Ereğli'de ılıman ve {hava} bir gün yaşanıyor ({sic}°C)."

  siddet_metin = f" ({don_siddet})" if don_siddet and don_siddet != "Yok" else ""
  if don_bu_gece and don_yarin:
    don_cumle = f"Hem bu gece hem de yarın don riski kapıda{siddet_metin}; önlem almayı unutma."
  elif don_bu_gece:
    don_cumle = f"Bu gece don riski bekleniyor{siddet_metin}, sabaha karşı sıcaklık eksilere inebilir."
  elif don_yarin:
    don_cumle = f"Yarın don riski görünüyor{siddet_metin}; sabah erken saatlerde kalın giyinmekte fayda var."
  else:
    don_cumle = f"Yarın en yüksek sıcaklığın {yarin_max}°C civarında olması bekleniyor." if yarin_max is not None else ""

  yagis_ek = f" {yagis_saat}" if "beklenmiyor" not in yagis_saat and yagis_saat else ""
  ek = f" {basinc_yorum}" if basinc_yorum else ""
  son_not = ""
  if kayit.get("Slot") == "gun_sonu":
    not_metni = yarin_kaynak_notu_uret(yarin_yagis_saat, "Open-Meteo")
    if not_metni:
      son_not = f" {not_metni}"
  return f"{giris} {don_cumle}{yagis_ek}{ek}{son_not}".strip()


def kiyafet_tavsiyesi_uret(kayit):
  t_min = kayit.get("MGM_Yarin_EnDusuk_C") if kayit.get("MGM_Yarin_EnDusuk_C") is not None else kayit.get("OM_Yarin_EnDusuk_C")
  t_max = kayit.get("MGM_Yarin_EnYuksek_C") if kayit.get("MGM_Yarin_EnYuksek_C") is not None else kayit.get("OM_Yarin_EnYuksek_C")
  if t_min is None or t_max is None:
    return "Yarın için yeterli sıcaklık tahmini alınamadı."

  def oner(temp):
    if temp <= 0:
      return f"Kalın kaban, atkı, bere ve eldiven ({temp}°C)"
    if temp <= 7:
      return f"Kalın mont/kaban ve kazak ({temp}°C)"
    if temp <= 14:
      return f"Orta kalınlıkta ceket veya hırka ({temp}°C)"
    if temp <= 21:
      return f"İnce ceket veya uzun kollu tişört ({temp}°C)"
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
  yagis_saat = kayit.get("OM_Yagis_Saatleri") or "-"
  yagis = mgm_yagis if mgm_yagis is not None else (om_yagis if om_yagis is not None else 0)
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

  if sicaklik is not None and sicaklik <= 2:
    gubre = "Toprak/yaprak gübrelemesi için soğuk; don geçene kadar ertelemek daha sağlıklı."
  elif yagisli and yagis < 10:
    gubre = "Taban/granül gübre için uygun (hafif yağış toprağa karışmasına yardımcı olur)."
  elif nem >= 80 and not yagisli:
    gubre = "Yüksek nem nedeniyle yaprak gübrelemesi öncesi mantar riskine dikkat edin."
  else:
    gubre = "Hava koşulları normal; bitkinin gelişim dönemine göre uygulanabilir."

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

  if sicaklik is not None and 10 <= sicaklik <= 25 and nem >= 80:
    mantar = "Yüksek (ılıman sıcaklık ve yüksek nem fungal hastalıklar için uygun)."
  elif sicaklik is not None and 8 <= sicaklik <= 28 and nem >= 70:
    mantar = "Orta (yaprak ıslaklığı ve havalanmaya dikkat edilebilir)."
  else:
    mantar = "Düşük"

  stres_notu = ""
  if t_max is not None and t_min is not None:
    gun_fark = round(float(t_max) - float(t_min), 1)
    if float(t_max) >= 35:
      stres_notu = f"<br><b>Sıcaklık Stresi:</b> Yüksek ({t_max} °C) — bitkilerde su stresi görülebilir."
    elif gun_fark >= 15:
      stres_notu = f"<br><b>Gün İçi Fark Uyarısı:</b> Gece-gündüz farkı yüksek ({gun_fark} °C) — hassas bitkilerde stres oluşabilir."

  toprak_metni = (
      f"<b>Toprak Sıcaklığı:</b> Yüzey (0 cm) {toprak_0} °C | Kök (6 cm) {toprak_6} °C"
      if toprak_0 is not None and toprak_6 is not None else ""
  )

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

  if gdd == 0:
    gdd_yorum = "soğuk nedeniyle bitki gelişimi durgun"
  elif gdd < 5:
    gdd_yorum = "yavaş gelişim"
  else:
    gdd_yorum = "aktif gelişim"

  return (
      f"<b>Saatlik Yağış Tahmini:</b> {yagis_saat}<br>"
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
    merkez_url = "https://servis.mgm.gov.tr/web/merkezler?il=Konya&ilce=Ere%C4%9Fli"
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

    ruzgar_yon = temizle(veri.get("ruzgarYon"))
    return {
        "MGM_Anlik_C": temizle(veri.get("sicaklik")),
        "MGM_EnDusuk_C": en_dusuk,
        "MGM_EnYuksek_C": en_yuksek,
        "MGM_Yarin_EnDusuk_C": yarin_dusuk,
        "MGM_Yarin_EnYuksek_C": yarin_yuksek,
        "MGM_Hava_Durumu": HADISE_SOZLUK.get(hadise_kodu, hadise_kodu),
        "MGM_Nem": temizle(veri.get("nem")),
        "MGM_Ruzgar_kmh": temizle(veri.get("ruzgarHiz")),
        "MGM_Ruzgar_Yon": ruzgar_yonu_cevir(ruzgar_yon),
        "MGM_Basinc_hPa": temizle(veri.get("aktuelBasinc")),
        "MGM_Yagis_24s_mm": temizle(veri.get("yagis24Saat")),
        "MGM_Kar_cm": temizle(veri.get("karYukseklik")),
        "MGM_Veri_Zamani": veri.get("veriZamani"),
        "MGM_Olcum_Saati_TR": mgm_saat_tr(veri.get("veriZamani")),
    }
  except Exception as e:
    print(f"MGM hatası: {e}")
    return {
        "MGM_Anlik_C": None, "MGM_EnDusuk_C": None, "MGM_EnYuksek_C": None,
        "MGM_Yarin_EnDusuk_C": None, "MGM_Yarin_EnYuksek_C": None,
        "MGM_Hava_Durumu": f"Hata: {e}", "MGM_Nem": None,
        "MGM_Ruzgar_kmh": None, "MGM_Ruzgar_Yon": "-", "MGM_Basinc_hPa": None,
        "MGM_Yagis_24s_mm": None, "MGM_Kar_cm": None, "MGM_Veri_Zamani": None,
        "MGM_Olcum_Saati_TR": "-",
    }


def open_meteo_veri_cek(bugun_str):
  try:
    url = (
        "https://api.open-meteo.com/v1/forecast"
        f"?latitude={EREGLI_LAT}&longitude={EREGLI_LON}"
        "&current=temperature_2m,relative_humidity_2m,wind_speed_10m,surface_pressure,precipitation,soil_temperature_0cm,soil_temperature_6cm"
        "&hourly=precipitation,precipitation_probability"
        "&daily=temperature_2m_max,temperature_2m_min,precipitation_sum,et0_fao_evapotranspiration"
        "&forecast_days=2&timezone=Europe%2FIstanbul"
    )
    r = requests.get(url, timeout=15)
    r.raise_for_status()
    data = r.json()
    current = data.get("current", {})
    hourly = data.get("hourly", {})
    daily = data.get("daily", {})

    tmin = daily.get("temperature_2m_min", [])
    tmax = daily.get("temperature_2m_max", [])
    prec = daily.get("precipitation_sum", [])
    et0 = daily.get("et0_fao_evapotranspiration", [])

    yarin_str = (datetime.strptime(bugun_str, "%Y-%m-%d") + timedelta(days=1)).strftime("%Y-%m-%d")
    yagis_saat_metni = yagis_saatlerini_grupla(
        hourly.get("time", []),
        hourly.get("precipitation", []),
        hourly.get("precipitation_probability", []),
        bugun_str,
        etiket="Bugün",
    )
    yarin_yagis_saat_metni = yagis_saatlerini_grupla(
        hourly.get("time", []),
        hourly.get("precipitation", []),
        hourly.get("precipitation_probability", []),
        yarin_str,
        etiket="Yarın",
    )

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
        "OM_Yarin_Yagis_mm": prec[1] if len(prec) > 1 else None,
        "OM_ET0_mm": et0[0] if len(et0) > 0 else None,
        "OM_Toprak_0cm_C": current.get("soil_temperature_0cm"),
        "OM_Toprak_6cm_C": current.get("soil_temperature_6cm"),
        "OM_Yagis_Saatleri": yagis_saat_metni,
        "OM_Yarin_Yagis_Saatleri": yarin_yagis_saat_metni,
    }
  except Exception as e:
    print(f"Open-Meteo hatası: {e}")
    return {
        "OM_Anlik_C": None, "OM_EnDusuk_C": None, "OM_EnYuksek_C": None,
        "OM_Yarin_EnDusuk_C": None, "OM_Yarin_EnYuksek_C": None,
        "OM_Nem": None, "OM_Ruzgar_kmh": None, "OM_Basinc_hPa": None,
        "OM_Yagis_Gunluk_mm": None, "OM_Yarin_Yagis_mm": None,
        "OM_ET0_mm": None, "OM_Toprak_0cm_C": None, "OM_Toprak_6cm_C": None,
        "OM_Yagis_Saatleri": "", "OM_Yarin_Yagis_Saatleri": "",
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
    return {"MET_Anlik_C": None, "MET_Nem": None, "MET_Ruzgar_kmh": None, "MET_Basinc_hPa": None}


def uyarilari_tespit_et(kayit):
  uyarilar = []
  bugun_sic = [x for x in [kayit.get("MGM_Anlik_C"), kayit.get("MGM_EnDusuk_C"), kayit.get("OM_EnDusuk_C")] if isinstance(x, (int, float))]
  yarin_sic = [x for x in [kayit.get("MGM_Yarin_EnDusuk_C"), kayit.get("OM_Yarin_EnDusuk_C")] if isinstance(x, (int, float))]

  don_bu_gece = any(x <= 0 for x in bugun_sic)
  don_yarin = any(x <= 0 for x in yarin_sic)

  tum_min = bugun_sic + yarin_sic
  en_dusuk = min(tum_min) if tum_min else None
  if en_dusuk is None or en_dusuk > 0:
    don_siddet = "Yok"
  elif en_dusuk > -2:
    don_siddet = "Hafif Don"
  elif en_dusuk > -5:
    don_siddet = "Orta Şiddette Don"
  else:
    don_siddet = "Kuvvetli Don"

  if don_bu_gece:
    uyarilar.append(f"DON RİSKİ (Bu Gece - {don_siddet})")
  if don_yarin:
    uyarilar.append(f"DON RİSKİ (Yarın - {don_siddet})")

  ruzgarlar = [r for r in [kayit.get("MGM_Ruzgar_kmh"), kayit.get("OM_Ruzgar_kmh"), kayit.get("MET_Ruzgar_kmh")] if isinstance(r, (int, float))]
  if ruzgarlar and max(ruzgarlar) >= 40:
    uyarilar.append("KUVVETLİ RÜZGAR")

  hava = str(kayit.get("MGM_Hava_Durumu") or "").lower()
  if "kar" in hava:
    uyarilar.append("KAR YAĞIŞI")
  elif "yağmur" in hava or "sağanak" in hava:
    uyarilar.append("YAĞIŞ")

  if kayit.get("MGM_Anlik_C") is None or kayit.get("OM_Anlik_C") is None:
    uyarilar.append("VERİ EKSİK")

  return uyarilar, (don_bu_gece or don_yarin), don_bu_gece, don_yarin, don_siddet


def don_arsivine_ekle(kayit, don_bu_gece, don_yarin, don_siddet):
  if not (don_bu_gece or don_yarin):
    return
  en_dusukler = [
      x for x in [
          kayit.get("MGM_EnDusuk_C"), kayit.get("OM_EnDusuk_C"),
          kayit.get("MGM_Yarin_EnDusuk_C"), kayit.get("OM_Yarin_EnDusuk_C"),
      ]
      if isinstance(x, (int, float))
  ]
  zaman_etiket = "Bu Gece ve Yarın" if (don_bu_gece and don_yarin) else ("Bu Gece" if don_bu_gece else "Yarın")
  yeni_satir = {
      "Tarih": kayit["Tarih"],
      "Slot": kayit.get("Slot", "manuel"),
      "Don_Donemi": zaman_etiket,
      "Don_Siddeti": don_siddet,
      "MGM_Anlik_C": kayit.get("MGM_Anlik_C"),
      "Beklenen_Min_C": min(en_dusukler) if en_dusukler else None,
      "MGM_Hava_Durumu": kayit.get("MGM_Hava_Durumu"),
      "MGM_Nem": kayit.get("MGM_Nem"),
  }
  yeni_df = pd.DataFrame([yeni_satir])
  if os.path.exists(DON_ARSIV_DOSYASI):
    mevcut = pd.read_excel(DON_ARSIV_DOSYASI)
    mevcut = mevcut[mevcut["Tarih"].astype(str) != kayit["Tarih"]]
    birlesik = pd.concat([mevcut, yeni_df], ignore_index=True)
  else:
    birlesik = yeni_df
  birlesik.to_excel(DON_ARSIV_DOSYASI, index=False)


def excel_sayfalarini_oku():
  if not os.path.exists(EXCEL_DOSYASI):
    return pd.DataFrame(), pd.DataFrame()
  try:
    ham_df = pd.read_excel(EXCEL_DOSYASI, sheet_name="Ham_Kayitlar")
  except Exception:
    ham_df = pd.read_excel(EXCEL_DOSYASI)
  try:
    ozet_df = pd.read_excel(EXCEL_DOSYASI, sheet_name="Gun_Sonu")
  except Exception:
    ozet_df = pd.DataFrame()
  return ham_df, ozet_df


def onceki_gun_yagis_getir(ozet_df, ham_df, simdi):
  dun_str = (simdi - timedelta(days=1)).strftime("%Y-%m-%d")
  if not ozet_df.empty and "Tarih" in ozet_df.columns:
    satir = ozet_df[ozet_df["Tarih"].astype(str) == dun_str]
    if not satir.empty:
      row = satir.iloc[-1]
      mgm_d = row.get("MGM_Yagis_24s_mm")
      om_d = row.get("OM_Yagis_Gunluk_mm")
      return (
          None if pd.isna(mgm_d) else float(mgm_d),
          None if pd.isna(om_d) else float(om_d),
      )
  if not ham_df.empty and "Tarih" in ham_df.columns:
    satir = ham_df[ham_df["Tarih"].astype(str) == dun_str]
    if not satir.empty:
      row = satir.iloc[-1]
      mgm_d = row.get("MGM_Yagis_24s_mm")
      om_d = row.get("OM_Yagis_Gunluk_mm")
      return (
          None if pd.isna(mgm_d) else float(mgm_d),
          None if pd.isna(om_d) else float(om_d),
      )
  return None, None


def gun_sonu_ozeti_olustur(ham_df, ozet_df, tarih_str):
  if ham_df.empty:
    return None
  alt = ham_df[
      (ham_df["Tarih"].astype(str) == tarih_str)
      & (ham_df.get("Slot", pd.Series(dtype=str)).isin(["sabah", "oglen", "aksam"]))
  ]
  if alt.empty:
    alt = ham_df[ham_df["Tarih"].astype(str) == tarih_str]
  if alt.empty:
    return None

  dun_mgm_yagis, dun_om_yagis = onceki_gun_yagis_getir(
      ozet_df, ham_df, datetime.strptime(tarih_str, "%Y-%m-%d")
  )

  ozet = {
      "Tarih": tarih_str,
      "Saat": "23:45",
      "Slot": "gun_sonu",
      "Kayit_Sayisi": len(alt),
      "Dun_MGM_Yagis_mm": dun_mgm_yagis,
      "Dun_OM_Yagis_mm": dun_om_yagis,
  }

  for col in TOPLANABILIR_SUTUNLAR:
    if col in alt.columns:
      s = pd.to_numeric(alt[col], errors="coerce")
      ozet[col] = round(float(s.sum()), 2) if s.notna().any() else None

  for col in ORTALAMA_SUTUNLAR:
    if col in alt.columns:
      s = pd.to_numeric(alt[col], errors="coerce")
      ozet[col] = round(float(s.mean()), 1) if s.notna().any() else None

  for col in [
      "MGM_EnDusuk_C", "MGM_EnYuksek_C", "MGM_Yarin_EnDusuk_C", "MGM_Yarin_EnYuksek_C",
      "OM_EnDusuk_C", "OM_EnYuksek_C", "OM_Yarin_EnDusuk_C", "OM_Yarin_EnYuksek_C",
      "OM_Yarin_Yagis_mm",
  ]:
    if col in alt.columns:
      son_deger = alt[col].dropna()
      ozet[col] = son_deger.iloc[-1] if not son_deger.empty else None

  for col in [
      "MGM_Hava_Durumu", "MGM_Ruzgar_Yon", "MGM_Olcum_Saati_TR",
      "OM_Yagis_Saatleri", "OM_Yarin_Yagis_Saatleri",
  ]:
    if col in alt.columns:
      son_deger = alt[col].dropna()
      ozet[col] = son_deger.iloc[-1] if not son_deger.empty else "-"

  sic_cols = [c for c in ["MGM_Anlik_C", "OM_Anlik_C", "MET_Anlik_C"] if c in alt.columns]
  if sic_cols:
    tum_sic = pd.concat([pd.to_numeric(alt[c], errors="coerce") for c in sic_cols]).dropna()
    ozet["Gun_Min_C"] = round(float(tum_sic.min()), 1) if not tum_sic.empty else None
    ozet["Gun_Max_C"] = round(float(tum_sic.max()), 1) if not tum_sic.empty else None

  if ozet.get("MGM_Anlik_C") is not None and ozet.get("OM_Anlik_C") is not None:
    ozet["Sicaklik_Farki_C"] = round(float(ozet["MGM_Anlik_C"]) - float(ozet["OM_Anlik_C"]), 2)
  else:
    ozet["Sicaklik_Farki_C"] = None

  don_var = ("Don_Riski_Var" in alt.columns) and (alt["Don_Riski_Var"] == "Evet").any()
  ozet["Don_Riski_Var"] = "Evet" if don_var else "Hayır"
  if "Don_Siddeti" in alt.columns:
    siddetler = [x for x in alt["Don_Siddeti"].dropna().astype(str) if x != "Yok"]
    ozet["Don_Siddeti"] = siddetler[-1] if siddetler else "Yok"
  else:
    ozet["Don_Siddeti"] = "Yok"

  return ozet


def excel_kaydet(ham_df, ozet_df):
  with pd.ExcelWriter(EXCEL_DOSYASI, engine="openpyxl") as writer:
    if not ham_df.empty:
      ham_df.to_excel(writer, sheet_name="Ham_Kayitlar", index=False)
    if not ozet_df.empty:
      ozet_df.to_excel(writer, sheet_name="Gun_Sonu", index=False)


def tarihte_bugun_getir(df, simdi):
  if df.empty or "Tarih" not in df.columns:
    return ""
  gecen_yil_tarih = f"{simdi.year - 1}-{simdi.strftime('%m-%d')}"
  gecmis = df[df["Tarih"].astype(str) == gecen_yil_tarih]
  if gecmis.empty:
    return ""
  row = gecmis.iloc[0]
  sic = row.get("MGM_Anlik_C", "-")
  hava = row.get("MGM_Hava_Durumu", "-")
  don_notu = " (<b>Don riski vardı</b>)" if row.get("Don_Riski_Var") == "Evet" else ""
  return f"<b>1 yıl önce bugün ({gecen_yil_tarih}):</b> {sic} °C, {hava}{don_notu}"


def trend_ve_rekor_hesapla(df, son_kayit):
  if df.empty:
    return ""
  son_30 = df.tail(30)
  parcalar = []
  if len(df) >= 2 and "MGM_Anlik_C" in df.columns:
    dun = df.sort_values("Tarih").iloc[-2]["MGM_Anlik_C"]
    bugun = son_kayit.get("MGM_Anlik_C")
    if pd.notna(dun) and bugun is not None:
      fark = round(float(bugun) - float(dun), 1)
      yon = "arttı" if fark > 0 else "düştü"
      parcalar.append(f"Düne göre <b>{abs(fark)} °C {yon}</b>.")
  ser30 = pd.to_numeric(son_30["MGM_Anlik_C"], errors="coerce") if "MGM_Anlik_C" in son_30.columns else pd.Series(dtype=float)
  if ser30.notna().any():
    parcalar.append(f"Son 30 gün: en soğuk <b>{ser30.min()} °C</b>, en sıcak <b>{ser30.max()} °C</b>.")
  ser_all = pd.to_numeric(df["MGM_Anlik_C"], errors="coerce") if "MGM_Anlik_C" in df.columns else pd.Series(dtype=float)
  if len(df) >= 5 and ser_all.notna().any() and son_kayit.get("MGM_Anlik_C") is not None:
    if float(son_kayit["MGM_Anlik_C"]) <= float(ser_all.min()):
      parcalar.append("<b>Bugün arşivdeki en soğuk ölçüm kaydedildi!</b>")
    elif float(son_kayit["MGM_Anlik_C"]) >= float(ser_all.max()):
      parcalar.append("<b>Bugün arşivdeki en sıcak ölçüm kaydedildi!</b>")
  return " ".join(parcalar)


def dogruluk_karnesi_hesapla(df):
  if len(df) < 2:
    return None, None, 0, None, 0
  df_sirali = df.sort_values("Tarih").reset_index(drop=True)
  mgm_hatalar, om_hatalar = [], []
  yagis_dogru, yagis_toplam = 0, 0

  for i in range(1, len(df_sirali)):
    onceki, bugun = df_sirali.iloc[i - 1], df_sirali.iloc[i]
    try:
      if (pd.to_datetime(bugun["Tarih"]) - pd.to_datetime(onceki["Tarih"])).days != 1:
        continue
    except Exception:
      continue

    if pd.notna(onceki.get("MGM_Yarin_EnYuksek_C")) and pd.notna(bugun.get("MGM_EnYuksek_C")):
      mgm_hatalar.append(abs(float(onceki["MGM_Yarin_EnYuksek_C"]) - float(bugun["MGM_EnYuksek_C"])))
    if pd.notna(onceki.get("OM_Yarin_EnYuksek_C")) and pd.notna(bugun.get("OM_EnYuksek_C")):
      om_hatalar.append(abs(float(onceki["OM_Yarin_EnYuksek_C"]) - float(bugun["OM_EnYuksek_C"])))

    gercek_yagis = None
    if "Dun_MGM_Yagis_mm" in df_sirali.columns and pd.notna(bugun.get("Dun_MGM_Yagis_mm")):
      gercek_yagis = float(bugun["Dun_MGM_Yagis_mm"])
    elif pd.notna(bugun.get("MGM_Yagis_24s_mm")):
      gercek_yagis = float(bugun["MGM_Yagis_24s_mm"])

    if "OM_Yarin_Yagis_mm" in df_sirali.columns and pd.notna(onceki.get("OM_Yarin_Yagis_mm")) and gercek_yagis is not None:
      tahmin_var = float(onceki["OM_Yarin_Yagis_mm"]) >= 0.5
      gercek_var = gercek_yagis >= 0.1
      yagis_toplam += 1
      if tahmin_var == gercek_var:
        yagis_dogru += 1

  mgm_mae = round(sum(mgm_hatalar) / len(mgm_hatalar), 2) if mgm_hatalar else None
  om_mae = round(sum(om_hatalar) / len(om_hatalar), 2) if om_hatalar else None
  yagis_oran = round((yagis_dogru / yagis_toplam) * 100) if yagis_toplam > 0 else None
  return mgm_mae, om_mae, max(len(mgm_hatalar), len(om_hatalar)), yagis_oran, yagis_toplam


def kalibre_tahmin_hesapla(kayit, mgm_mae, om_mae):
  mgm_t = kayit.get("MGM_Yarin_EnYuksek_C")
  om_t = kayit.get("OM_Yarin_EnYuksek_C")
  if mgm_t is None and om_t is None:
    return None, "Veri yok"
  if mgm_t is None:
    return om_t, "Sadece Open-Meteo"
  if om_t is None:
    return mgm_t, "Sadece MGM"
  if not mgm_mae or not om_mae:
    return round((mgm_t + om_t) / 2, 1), "50/50 Eşit Ağırlık"

  w_mgm = 1.0 / max(mgm_mae, 0.1)
  w_om = 1.0 / max(om_mae, 0.1)
  toplam_w = w_mgm + w_om
  agirlik_mgm = round((w_mgm / toplam_w) * 100)
  agirlik_om = 100 - agirlik_mgm
  tahmin = round((mgm_t * w_mgm + om_t * w_om) / toplam_w, 1)
  return tahmin, f"MGM %{agirlik_mgm} / OM %{agirlik_om}"


def periodik_grafik_uret(df, simdi):
  uretilenler = []
  son_gun = calendar.monthrange(simdi.year, simdi.month)[1]
  hepsi = (GRAFIK_MODU == "hepsi")

  periyotlar = [
      (90, "grafik_90gun.png", "Son 90 Gün", hepsi or (simdi.day == son_gun and simdi.month in (3, 6, 9, 12))),
      (180, "grafik_180gun.png", "Son 180 Gün", hepsi or (simdi.day == son_gun and simdi.month in (6, 12))),
      (365, "grafik_365gun.png", "Son 1 Yıl (365 Gün)", hepsi or (simdi.day == 31 and simdi.month == 12)),
  ]

  for gun, dosya, etiket, kosul in periyotlar:
    if not kosul or len(df) < 2:
      continue
    alt = df.sort_values("Tarih").tail(gun).copy()
    plt.figure(figsize=(10, 4.5))
    if "MGM_Anlik_C" in alt.columns:
      plt.plot(alt["Tarih"], pd.to_numeric(alt["MGM_Anlik_C"], errors="coerce"), label="MGM (°C)", color="#1f77b4")
    if "OM_Anlik_C" in alt.columns:
      plt.plot(alt["Tarih"], pd.to_numeric(alt["OM_Anlik_C"], errors="coerce"), label="Open-Meteo (°C)", color="#ff7f0e", alpha=0.8)
    plt.title(f"Konya Ereğli - {etiket} Sıcaklık Özeti (Mevcut {len(alt)} gün)")
    plt.xlabel("Tarih")
    plt.ylabel("Sıcaklık (°C)")
    step = max(1, len(alt) // 10)
    plt.xticks(range(0, len(alt), step), alt["Tarih"].iloc[::step], rotation=45, ha="right")
    plt.grid(True, linestyle="--", alpha=0.5)
    plt.legend()
    plt.tight_layout()
    plt.savefig(dosya, dpi=150)
    plt.close()
    uretilenler.append((dosya, etiket))
  return uretilenler


def data_json_kaydet(son_kayit, uyarilar, kalibre_tahmin, kalibre_aciklama):
  veri = {
      "tarih": son_kayit["Tarih"],
      "saat": son_kayit["Saat"],
      "slot": son_kayit.get("Slot", RUN_SLOT),
      "mgm_sicaklik_c": son_kayit.get("MGM_Anlik_C"),
      "mgm_hava_durumu": son_kayit.get("MGM_Hava_Durumu"),
      "mgm_nem": son_kayit.get("MGM_Nem"),
      "mgm_ruzgar_kmh": son_kayit.get("MGM_Ruzgar_kmh"),
      "om_sicaklik_c": son_kayit.get("OM_Anlik_C"),
      "met_sicaklik_c": son_kayit.get("MET_Anlik_C"),
      "dun_mgm_yagis_mm": son_kayit.get("Dun_MGM_Yagis_mm"),
      "yagis_saatleri": son_kayit.get("OM_Yagis_Saatleri"),
      "yarin_yagis_saatleri": son_kayit.get("OM_Yarin_Yagis_Saatleri"),
      "yarin_yagis_mm": son_kayit.get("OM_Yarin_Yagis_mm"),
      "don_riski": son_kayit.get("Don_Riski_Var"),
      "don_siddeti": son_kayit.get("Don_Siddeti"),
      "uyarilar": uyarilar,
      "kalibre_yarin_max_c": kalibre_tahmin,
      "kalibre_agirlik": kalibre_aciklama,
  }
  with open(DATA_JSON_DOSYASI, "w", encoding="utf-8") as f:
    json.dump(veri, f, ensure_ascii=False, indent=2)


def grafikleri_readme_ve_panel_guncelle(df, son_kayit, uyarilar, kisa_ozet_html, kalibre_tahmin, kalibre_aciklama):
  son_30 = df.tail(30).copy()

  plt.figure(figsize=(10, 4.5))
  if "MGM_Anlik_C" in son_30.columns:
    plt.plot(son_30["Tarih"], pd.to_numeric(son_30["MGM_Anlik_C"], errors="coerce"), marker="o", label="MGM (°C)", color="#1f77b4")
  if "OM_Anlik_C" in son_30.columns:
    plt.plot(son_30["Tarih"], pd.to_numeric(son_30["OM_Anlik_C"], errors="coerce"), marker="s", label="Open-Meteo (°C)", color="#ff7f0e")
  if "MET_Anlik_C" in son_30.columns and son_30["MET_Anlik_C"].notna().any():
    plt.plot(son_30["Tarih"], pd.to_numeric(son_30["MET_Anlik_C"], errors="coerce"), marker="^", label="MET Norway (°C)", color="#2ca02c")
  plt.title("Konya Ereğli - Gün Sonu Sıcaklık Karşılaştırması (Son 30 Gün)")
  plt.xlabel("Tarih")
  plt.ylabel("Sıcaklık (°C)")
  plt.xticks(rotation=45, ha="right")
  plt.grid(True, linestyle="--", alpha=0.5)
  plt.legend()
  plt.tight_layout()
  plt.savefig(GRAFIK_SICAKLIK, dpi=150)
  plt.close()

  fig, ax1 = plt.subplots(figsize=(10, 4.5))
  ax1.set_xlabel("Tarih")
  ax1.set_ylabel("Nem (%)", color="#17becf")
  if "MGM_Nem" in son_30.columns:
    ax1.plot(son_30["Tarih"], pd.to_numeric(son_30["MGM_Nem"], errors="coerce"), marker="o", color="#17becf")
  ax1.tick_params(axis="y", labelcolor="#17becf")
  plt.xticks(rotation=45, ha="right")
  ax2 = ax1.twinx()
  ax2.set_ylabel("Rüzgar Hızı (km/s)", color="#9467bd")
  if "MGM_Ruzgar_kmh" in son_30.columns:
    ax2.plot(son_30["Tarih"], pd.to_numeric(son_30["MGM_Ruzgar_kmh"], errors="coerce"), marker="s", linestyle="--", color="#9467bd")
  ax2.tick_params(axis="y", labelcolor="#9467bd")
  plt.title("Konya Ereğli - Nem (%) ve Rüzgar Hızı (km/s) (Son 30 Gün)")
  fig.tight_layout()
  plt.savefig(GRAFIK_NEM_RUZGAR, dpi=150)
  plt.close()

  plt.figure(figsize=(10, 4))
  if "Sicaklik_Farki_C" in son_30.columns and son_30["Sicaklik_Farki_C"].notna().any():
    fark_s = pd.to_numeric(son_30["Sicaklik_Farki_C"], errors="coerce").fillna(0)
    renkler = ["#d9534f" if x > 0 else "#1f77b4" for x in fark_s]
    plt.bar(son_30["Tarih"], fark_s, color=renkler)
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
  kalibre_md = f"* **Kalibre Yarınki En Yüksek Tahmin:** {kalibre_tahmin} °C *({kalibre_aciklama})*\n" if kalibre_tahmin is not None else ""
  yarin_not_md = (
      f"* **Yarın Yağış Notu:** {yarin_kaynak_notu_uret(son_kayit.get('OM_Yarin_Yagis_Saatleri'), 'Open-Meteo')}\n"
      if son_kayit.get("Slot") == "gun_sonu" and son_kayit.get("OM_Yarin_Yagis_Saatleri")
      else ""
  )
  readme_icerik = f"""# Konya Ereğli Günlük Hava Durumu Arşivi

Sabah, öğlen ve akşam kayıtları `{EXCEL_DOSYASI}` içindeki **`Ham_Kayitlar`** sayfasına; gün sonu toplam ve ortalamaları **`Gun_Sonu`** sayfasına yazılır.
{uyari_md}
## Son Güncelleme ({son_kayit['Tarih']} {son_kayit['Saat']} — {son_kayit.get('Slot', RUN_SLOT)})
* **MGM:** {son_kayit.get('MGM_Anlik_C')} °C ({son_kayit.get('MGM_Hava_Durumu')})
* **Open-Meteo:** {son_kayit.get('OM_Anlik_C')} °C
* **MET Norway:** {son_kayit.get('MET_Anlik_C')} °C
* **Dünkü Yağış (MGM):** {son_kayit.get('Dun_MGM_Yagis_mm')} mm
{yarin_not_md}{kalibre_md}
## Grafikler
![Sıcaklık Karşılaştırma Grafiği]({GRAFIK_SICAKLIK})
![Nem ve Rüzgar Grafiği]({GRAFIK_NEM_RUZGAR})
![Sapma Grafiği]({GRAFIK_SAPMA})
"""
  with open(README_DOSYASI, "w", encoding="utf-8") as f:
    f.write(readme_icerik)

  panel_html = f"""<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Konya Ereğli Hava Durumu Paneli</title>
  <style>
    body {{ font-family: Arial, sans-serif; max-width: 820px; margin: 20px auto; padding: 0 16px; color: #222; background: #f8f9fa; }}
    .kart {{ background: #fff; padding: 16px; border-radius: 8px; box-shadow: 0 1px 4px rgba(0,0,0,0.08); margin-bottom: 16px; }}
    .ozet {{ background: #eef5ff; border-left: 4px solid #0d6efd; }}
    img {{ max-width: 100%; border-radius: 6px; border: 1px solid #ddd; margin-top: 8px; }}
    table {{ width: 100%; border-collapse: collapse; }}
    th, td {{ padding: 8px; border: 1px solid #ddd; text-align: left; }}
    th {{ background: #f0f0f0; }}
  </style>
</head>
<body>
  <h1>Konya Ereğli Hava Durumu Paneli</h1>
  <p>Son güncelleme: <strong>{son_kayit['Tarih']} {son_kayit['Saat']}</strong> ({son_kayit.get('Slot', RUN_SLOT)})</p>
  <div class="kart ozet"><strong>Günün Özeti:</strong> {kisa_ozet_html}</div>
  <div class="kart">
    <table>
      <tr><th>Kaynak</th><th>Sıcaklık</th><th>Nem</th><th>Rüzgar</th></tr>
      <tr><td>MGM ({son_kayit.get('MGM_Hava_Durumu')})</td><td>{son_kayit.get('MGM_Anlik_C')} °C</td><td>%{son_kayit.get('MGM_Nem')}</td><td>{son_kayit.get('MGM_Ruzgar_kmh')} km/s</td></tr>
      <tr><td>Open-Meteo</td><td>{son_kayit.get('OM_Anlik_C')} °C</td><td>%{son_kayit.get('OM_Nem')}</td><td>{son_kayit.get('OM_Ruzgar_kmh')} km/s</td></tr>
      <tr><td>MET Norway</td><td>{son_kayit.get('MET_Anlik_C')} °C</td><td>%{son_kayit.get('MET_Nem')}</td><td>{son_kayit.get('MET_Ruzgar_kmh')} km/s</td></tr>
    </table>
  </div>
  <div class="kart"><img src="{GRAFIK_SICAKLIK}" alt="Sıcaklık"></div>
  <div class="kart"><img src="{GRAFIK_NEM_RUZGAR}" alt="Nem ve Rüzgar"></div>
  <div class="kart"><img src="{GRAFIK_SAPMA}" alt="Kaynak Sapması"></div>
</body>
</html>"""
  with open(HTML_PANEL_DOSYASI, "w", encoding="utf-8") as f:
    f.write(panel_html)


def eposta_gonder(
    kayit, uyarilar, mgm_mae, om_mae, gun_sayisi, yagis_oran, yagis_toplam,
    trend_html, kiyafet_html, tarim_html, hissedilen, tarihte_bugun_html,
    kisa_ozet_html, haftalik_html, periyodik_grafikler, kalibre_tahmin, kalibre_aciklama
):
  gmail_user = os.environ.get("GMAIL_USER")
  gmail_pass = os.environ.get("GMAIL_PASS")
  if not gmail_user or not gmail_pass:
    return

  uyari_onek = f"[DİKKAT: {', '.join(uyarilar)}] " if uyarilar else ""
  msg = MIMEMultipart("related")
  msg["From"] = gmail_user
  msg["To"] = gmail_user
  msg["Subject"] = f"{uyari_onek}Ereğli ({kayit.get('Slot', RUN_SLOT)}): {kayit.get('MGM_Anlik_C')}°C ({kayit['Tarih']})"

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
  yagis_karne = f" | Yağış İsabeti ({yagis_toplam} gün): %{yagis_oran}" if yagis_oran is not None else ""
  kalibre_satir = (
      f"<strong>Ereğli Kalibre Tahmini (Yarın En Yüksek):</strong> {kalibre_tahmin} °C <small>({kalibre_aciklama})</small><br>"
      if kalibre_tahmin is not None else ""
  )
  ek_grafik_html = "".join(
      f'<p><strong>{etiket}</strong><br><img src="cid:pgrafik{idx}" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>'
      for idx, (_, etiket) in enumerate(periyodik_grafikler)
  )

  html = f"""
    <html>
      <body style="font-family: Arial, sans-serif; color: #222; line-height: 1.5;">
        <h2>Konya Ereğli Hava Durumu Raporu ({kayit.get('Slot', RUN_SLOT)})</h2>
        <div style="background:#eef5ff; padding:12px 15px; border-left:4px solid #0d6efd; border-radius:4px; margin:12px 0; max-width:550px;">
          <strong>Özet:</strong> {kisa_ozet_html}
        </div>
        {haftalik_kutu}
        <p><strong>Tarih / Saat:</strong> {kayit['Tarih']} {kayit['Saat']}</p>
        {f'<p style="color:#d9534f;"><strong>Aktif Uyarılar:</strong> {", ".join(uyarilar)}</p>' if uyarilar else ''}
        <table border="1" cellpadding="8" cellspacing="0" style="border-collapse: collapse; width: 100%; max-width: 550px;">
          <tr style="background:#f0f0f0;"><th>Kaynak</th><th>Sıcaklık</th><th>Nem</th><th>Rüzgar</th></tr>
          <tr><td><strong>MGM</strong> ({kayit.get('MGM_Hava_Durumu')})</td><td>{kayit.get('MGM_Anlik_C')} °C</td><td>%{kayit.get('MGM_Nem')}</td><td>{kayit.get('MGM_Ruzgar_kmh')} km/s</td></tr>
          <tr><td><strong>Open-Meteo</strong></td><td>{kayit.get('OM_Anlik_C')} °C</td><td>%{kayit.get('OM_Nem')}</td><td>{kayit.get('OM_Ruzgar_kmh')} km/s</td></tr>
          <tr><td><strong>MET Norway</strong></td><td>{kayit.get('MET_Anlik_C')} °C</td><td>%{kayit.get('MET_Nem')}</td><td>{kayit.get('MET_Ruzgar_kmh')} km/s</td></tr>
        </table>
        <p>
          <strong>Hissedilen:</strong> {hissedilen if hissedilen is not None else '-'} °C<br>
          <strong>Dünkü Yağış (MGM):</strong> {kayit.get('Dun_MGM_Yagis_mm')} mm<br>
          {kalibre_satir}
          {f'<strong>Trend:</strong> {trend_html}<br>' if trend_html else ''}
          {f'<strong>Tahmin Doğruluk Karnesi ({gun_sayisi} gün):</strong> MGM ±{mgm_mae} °C | OM ±{om_mae} °C{yagis_karne}' if gun_sayisi > 0 else ''}
        </p>
        {tarih_kutusu}
        <div style="background:#f8fafc; padding:12px; border-left:4px solid #1f77b4; margin:12px 0; max-width:550px;">
          <h3 style="margin-top:0;">Kıyafet Tavsiyesi</h3>{kiyafet_html}
        </div>
        <div style="background:#f4fbf4; padding:12px; border-left:4px solid #2ca02c; margin:12px 0; max-width:550px;">
          <h3 style="margin-top:0;">Tarımsal Not</h3>{tarim_html}
        </div>
        <p><img src="cid:grafik1" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>
        <p><img src="cid:grafik2" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>
        <p><img src="cid:grafik3" style="max-width:100%; border:1px solid #ddd; border-radius:6px;"></p>
        {ek_grafik_html}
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

  for idx, (dosya, _) in enumerate(periyodik_grafikler):
    if os.path.exists(dosya):
      with open(dosya, "rb") as img:
        mime_img = MIMEImage(img.read())
        mime_img.add_header("Content-ID", f"<pgrafik{idx}>")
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

  ser_sic = pd.to_numeric(ay_df["MGM_Anlik_C"], errors="coerce")
  ser_fark = pd.to_numeric(ay_df["Sicaklik_Farki_C"], errors="coerce")

  msg = MIMEMultipart()
  msg["From"] = gmail_user
  msg["To"] = gmail_user
  msg["Subject"] = f"Ereğli Aylık Hava Durumu Raporu ve Yedekler ({ay_etiket})"
  icerik = (
      f"Konya Ereğli Aylık Özet Raporu ({ay_etiket})\n\n"
      f"Kayıtlı Gün Sayısı: {len(ay_df)}\n"
      f"En Soğuk (MGM): {ser_sic.min()} °C\n"
      f"En Sıcak (MGM): {ser_sic.max()} °C\n"
      f"Ortalama MGM - Open-Meteo Farkı: {round(ser_fark.mean(), 2) if ser_fark.notna().any() else '-'} °C\n"
  )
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


def slot_belirle(simdi):
  if RUN_SLOT in {"sabah", "oglen", "aksam", "gun_sonu"}:
    return RUN_SLOT
  saat = simdi.hour
  if saat < 11:
    return "sabah"
  if saat < 17:
    return "oglen"
  if saat < 22:
    return "aksam"
  return "gun_sonu"


if __name__ == "__main__":
  simdi = tr_simdi()
  tarih_str = simdi.strftime("%Y-%m-%d")
  slot = slot_belirle(simdi)

  ham_df, ozet_df = excel_sayfalarini_oku()

  if slot == "gun_sonu":
    ozet_kayit = gun_sonu_ozeti_olustur(ham_df, ozet_df, tarih_str)
    if ozet_kayit is None:
      print("Gün sonu özeti için ham kayıt bulunamadı.")
      raise SystemExit(0)

    if not ozet_df.empty and "Tarih" in ozet_df.columns:
      ozet_df = ozet_df[ozet_df["Tarih"].astype(str) != tarih_str]
    ozet_df = pd.concat([ozet_df, pd.DataFrame([ozet_kayit])], ignore_index=True)
    excel_kaydet(ham_df, ozet_df)

    uyarilar, _, don_bu_gece, don_yarin, don_siddet = uyarilari_tespit_et(ozet_kayit)
    kayit = ozet_kayit
    referans_df = ozet_df
  else:
    mgm = mgm_veri_cek()
    om = open_meteo_veri_cek(tarih_str)
    met = met_norway_veri_cek()
    dun_mgm_yagis, dun_om_yagis = onceki_gun_yagis_getir(ozet_df, ham_df, simdi)

    fark = (
        round(mgm["MGM_Anlik_C"] - om["OM_Anlik_C"], 2)
        if mgm["MGM_Anlik_C"] is not None and om["OM_Anlik_C"] is not None
        else None
    )
    soguklama = soguklama_saati_tahmini(
        mgm.get("MGM_EnDusuk_C") if mgm.get("MGM_EnDusuk_C") is not None else om.get("OM_EnDusuk_C"),
        mgm.get("MGM_EnYuksek_C") if mgm.get("MGM_EnYuksek_C") is not None else om.get("OM_EnYuksek_C"),
    )

    kayit_anahtari = f"{tarih_str}_{slot}"
    kayit = {
        "Kayit_Anahtari": kayit_anahtari,
        "Tarih": tarih_str,
        "Saat": simdi.strftime("%H:%M"),
        "Slot": slot,
        "Sicaklik_Farki_C": fark,
        "Soguklama_Saat": soguklama,
        "Dun_MGM_Yagis_mm": dun_mgm_yagis,
        "Dun_OM_Yagis_mm": dun_om_yagis,
        **mgm,
        **om,
        **met,
    }
    uyarilar, don_var, don_bu_gece, don_yarin, don_siddet = uyarilari_tespit_et(kayit)
    kayit["Don_Riski_Var"] = "Evet" if don_var else "Hayır"
    kayit["Don_Siddeti"] = don_siddet

    if not ham_df.empty and "Kayit_Anahtari" in ham_df.columns:
      ham_df = ham_df[ham_df["Kayit_Anahtari"].astype(str) != kayit_anahtari]
    ham_df = pd.concat([ham_df, pd.DataFrame([kayit])], ignore_index=True)
    excel_kaydet(ham_df, ozet_df)
    don_arsivine_ekle(kayit, don_bu_gece, don_yarin, don_siddet)
    referans_df = ozet_df if not ozet_df.empty else ham_df

  sic_anlik = kayit.get("MGM_Anlik_C") if kayit.get("MGM_Anlik_C") is not None else kayit.get("OM_Anlik_C")
  nem_anlik = kayit.get("MGM_Nem") if kayit.get("MGM_Nem") is not None else kayit.get("OM_Nem")

  ciy = ciy_noktasi_hesapla(sic_anlik, nem_anlik)
  delta_t = yas_termo_ve_delta_t(sic_anlik, nem_anlik)
  gdd = gdd_hesapla(
      kayit.get("MGM_EnDusuk_C") if kayit.get("MGM_EnDusuk_C") is not None else kayit.get("OM_EnDusuk_C"),
      kayit.get("MGM_EnYuksek_C") if kayit.get("MGM_EnYuksek_C") is not None else kayit.get("OM_EnYuksek_C"),
  )
  kumulatif_gdd = kumulatif_gdd_hesapla(referans_df, simdi)
  kum_soguklama = kumulatif_soguklama_hesapla(referans_df, simdi)
  mgm_mae, om_mae, gun_sayisi, yagis_oran, yagis_toplam = dogruluk_karnesi_hesapla(ozet_df if not ozet_df.empty else referans_df)
  kalibre_tahmin, kalibre_aciklama = kalibre_tahmin_hesapla(kayit, mgm_mae, om_mae)
  trend_html = trend_ve_rekor_hesapla(referans_df, kayit)
  tarihte_bugun_html = tarihte_bugun_getir(referans_df, simdi)
  kiyafet_html = kiyafet_tavsiyesi_uret(kayit)

  soguklama_deger = kayit.get("Soguklama_Saat")
  if soguklama_deger is None or pd.isna(soguklama_deger):
    soguklama_deger = soguklama_saati_tahmini(
        kayit.get("MGM_EnDusuk_C") if kayit.get("MGM_EnDusuk_C") is not None else kayit.get("OM_EnDusuk_C"),
        kayit.get("MGM_EnYuksek_C") if kayit.get("MGM_EnYuksek_C") is not None else kayit.get("OM_EnYuksek_C"),
    )
  else:
    soguklama_deger = int(float(soguklama_deger))

  tarim_html = tarim_notu_uret(kayit, ciy, gdd, kumulatif_gdd, delta_t, soguklama_deger, kum_soguklama)
  hissedilen = hissedilen_sicaklik(
      sic_anlik,
      kayit.get("MGM_Ruzgar_kmh") if kayit.get("MGM_Ruzgar_kmh") is not None else kayit.get("OM_Ruzgar_kmh"),
  )
  basinc_yorum = basinc_yorumu_uret(referans_df, kayit)
  haftalik_html = haftalik_ozet_uret(referans_df, simdi)
  kisa_ozet_html = gunluk_kisa_ozet_uret(kayit, hissedilen, don_bu_gece, don_yarin, don_siddet, basinc_yorum)

  grafik_df = ozet_df if not ozet_df.empty else ham_df
  periyodik_grafikler = periodik_grafik_uret(grafik_df, simdi)
  data_json_kaydet(kayit, uyarilar, kalibre_tahmin, kalibre_aciklama)
  grafikleri_readme_ve_panel_guncelle(grafik_df, kayit, uyarilar, kisa_ozet_html, kalibre_tahmin, kalibre_aciklama)

  # Gecikmiş ara slotlarda gereksiz mail atma; gun_sonu her zaman gönderir
  gecikmeli_ara_slot = (
      slot == "sabah" and simdi.hour >= 12
  ) or (
      slot == "oglen" and simdi.hour >= 18
  ) or (
      slot == "aksam" and simdi.hour >= 23
  )

  if slot == "gun_sonu" or (uyarilar and not gecikmeli_ara_slot):
    eposta_gonder(
        kayit, uyarilar, mgm_mae, om_mae, gun_sayisi, yagis_oran, yagis_toplam,
        trend_html, kiyafet_html, tarim_html, hissedilen, tarihte_bugun_html,
        kisa_ozet_html, haftalik_html, periyodik_grafikler, kalibre_tahmin, kalibre_aciklama
    )

  if slot == "gun_sonu":
    aylik_ozet_gonder_gerekirse(grafik_df, simdi)
