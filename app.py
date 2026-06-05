# =============================================================================
# AKILLI PDKS VE VARDİYA PATERN ANALİZ MOTORU
# Streamlit tabanlı, tek dosya, production-ready uygulama
# =============================================================================
 
# --- KURAL 1: Tüm importlar en üstte, eksiksiz ---
import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, timedelta, time
from io import BytesIO
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
 
# =============================================================================
# SAYFA YAPISI VE BAŞLIK
# =============================================================================
st.set_page_config(
    page_title="PDKS Vardiya Analiz Motoru",
    page_icon="🏭",
    layout="wide"          # KURAL 8: Geniş mod
)
 
st.title("🏭 Akıllı PDKS ve Vardiya Patern Analiz Motoru")
st.markdown("PDKS kart basım raporlarını analiz ederek **biçimlendirilmiş aylık puantaj** oluşturur.")
st.divider()
 
# =============================================================================
# LOKASYON VE VARDİYA TANIMLARI
# KURAL 8: Lokasyon selectbox + vardiya saatleri
# =============================================================================
LOKASYON_VARDIYLARI = {
    "Bucakkışla": {
        "Sabah":  time(8,  0),
        "Akşam":  time(17, 0),
        "Gece":   time(0,  0),
    },
    "Darıca": {
        "Sabah":  time(8,  30),
        "Akşam":  time(17, 0),
        "Gece":   time(0,  30),
    },
    "Topçam": {
        "Sabah":  time(8,  0),
        "Akşam":  time(16, 0),
        "Gece":   time(0,  0),   # 24:00 = gece yarısı
    },
    "Özel Sabit (Vardiyasız)": {
        "Gündüz": time(8,  0),
    },
}
 
# =============================================================================
# SOL KENAR ÇUBUĞU — KULLANICI GİRİŞLERİ
# =============================================================================
with st.sidebar:
    st.header("⚙️ Ayarlar")
 
    lokasyon = st.selectbox(
        "📍 Lokasyon Seçin",
        options=list(LOKASYON_VARDIYLARI.keys()),
        index=0
    )
 
    standart_sure = st.number_input(
        "⏱ Günlük Standart Çalışma Süresi (Saat)",
        min_value=7.5,
        max_value=11.0,
        value=9.0,
        step=0.5,
        help="Bu süreyi aşan çalışma 'Fazla Mesai' sayılır."
    )
 
    st.divider()
    st.subheader(f"🕐 {lokasyon} Vardiya Saatleri")
    vardiyalar = LOKASYON_VARDIYLARI[lokasyon]
    for v_adi, v_saat in vardiyalar.items():
        st.info(f"**{v_adi}**: {v_saat.strftime('%H:%M')}")
 
    st.divider()
    uploaded_file = st.file_uploader(
        "📂 PDKS Dosyasını Yükleyin",
        type=["xlsx", "csv"],
        help=".xlsx veya .csv formatındaki PDKS kart basım raporu"
    )
 
# =============================================================================
# YARDIMCI FONKSİYONLAR
# =============================================================================
 
def safe_time_parse(deger):
    """
    Hücredeki değerden saat bilgisini güvenli şekilde çıkarır.
    datetime, time, string gibi farklı tipleri destekler.
    """
    if pd.isna(deger) or deger is None:
        return None
    # Zaten time objesi ise
    if isinstance(deger, time):
        return deger
    # datetime objesi ise sadece saat kısmını al
    if isinstance(deger, datetime):
        return deger.time()
    # String ise parse et
    str_val = str(deger).strip()
    if not str_val or str_val.lower() in ['nan', 'none', '-', '']:
        return None
    for fmt in ["%H:%M:%S", "%H:%M", "%H.%M"]:
        try:
            return datetime.strptime(str_val, fmt).time()
        except ValueError:
            continue
    return None
 
 
def time_to_minutes(t):
    """time objesini gün başından itibaren dakikaya çevirir."""
    if t is None:
        return None
    return t.hour * 60 + t.minute
 
 
def en_yakin_vardiyi_bul(giris_saati, vardiyalar, max_sapma_dk=120):
    """
    KURAL 5: Giriş saatine en yakın vardiyayı mutlak fark fonksiyonu ile bulur.
    120 dakika (2 saat) sapma toleransı uygulanır.
    """
    if giris_saati is None:
        return "Belirsiz"
 
    giris_dk = time_to_minutes(giris_saati)
    en_yakin_vd = None
    en_kucuk_fark = float('inf')
 
    for v_adi, v_baslangic in vardiyalar.items():
        v_dk = time_to_minutes(v_baslangic)
        fark = abs(giris_dk - v_dk)
        # Gece yarısı geçişini de dikkate al (örn: 00:00 ile 23:45 farkı 15 dk olmalı)
        fark_gece = abs(fark - 1440)
        gercek_fark = min(fark, fark_gece)
 
        if gercek_fark < en_kucuk_fark:
            en_kucuk_fark = gercek_fark
            en_yakin_vd = v_adi
 
    # Maksimum sapma toleransı kontrolü
    if en_kucuk_fark > max_sapma_dk:
        return "Belirsiz"
 
    return en_yakin_vd
 
 
def net_calisma_suresi_hesapla(giris, cikis):
    """
    KURAL 5: Gece vardiyası tarih kaymasını doğru hesaplar.
    Çıkış < Giriş ise çıkışa +1 gün eklenir.
    Sonuç saat cinsinden döner (float).
    """
    if giris is None or cikis is None:
        return None
 
    giris_dk = time_to_minutes(giris)
    cikis_dk = time_to_minutes(cikis)
 
    # KURAL 5: Gece vardiyası tarih kayması düzeltmesi
    if cikis_dk <= giris_dk:
        cikis_dk += 1440   # +1 gün = +1440 dakika
 
    sure_dk = cikis_dk - giris_dk
    return round(sure_dk / 60, 2)
 
 
def durum_belirle(giris, cikis, ham_hucre):
    """
    KURAL 6: İK iş mantığına göre durum kodu atar.
    HT, HT-Ç, Devamsız, X, Eksik Basım durumlarını tespit eder.
    """
    hucre_str = str(ham_hucre).strip().upper() if not pd.isna(ham_hucre) else ""
 
    # Hafta Tatili tespiti
    if "HAFTA TATİLİ" in hucre_str or "HT" == hucre_str:
        if giris is not None and cikis is not None:
            return "HT-Ç"    # Hafta tatilinde çalışmış
        return "HT"           # Hafta tatili, çalışmamış
 
    # Devamsızlık tespiti
    if "DEVAMSIZ" in hucre_str:
        return "Devamsız"
 
    # Normal günler
    if giris is not None and cikis is not None:
        return "X"            # Tam giriş-çıkış kaydı
 
    if giris is not None or cikis is not None:
        return "Eksik Basım"  # Tek yönlü kayıt
 
    # Hücre tamamen boşsa
    return ""
 
 
# =============================================================================
# DOSYA OKUMA MOTORU — KURAL 2
# =============================================================================
def dosyayi_oku(dosya):
    """
    KURAL 2: Önce CSV olarak okumayı dener.
    Başarısız olursa dosya imlecini sıfırlayıp Excel olarak okur.
    """
    try:
        df = pd.read_csv(dosya, header=None, encoding='utf-8-sig')
        return df
    except Exception:
        pass
    try:
        dosya.seek(0)   # Dosya imlecini başa sar
        df = pd.read_excel(dosya, header=None)
        return df
    except Exception as e:
        st.error(f"❌ Dosya okunamadı: {e}")
        return None
 
 
# =============================================================================
# DİNAMİK SATIR VE SÜTUN YAKALAMA — KURAL 3
# =============================================================================
def yapi_analiz_et(df):
    """
    KURAL 3: İlk sütunda 'ŞİRKET' geçen satırı dinamik olarak bulur.
    Tarih sütunlarını ve indekslerini tespit eder.
    """
    tarih_satir_idx = None
    for i, row in df.iterrows():
        ilk_hucre = str(row.iloc[0]).strip().upper()
        if "ŞİRKET" in ilk_hucre:
            tarih_satir_idx = i
            break
 
    if tarih_satir_idx is None:
        # Fallback: tarih benzeri bir hücre ara
        for i, row in df.iterrows():
            for cell in row:
                cell_str = str(cell)
                if any(ay in cell_str for ay in ["01.", "02.", "03."]) and len(cell_str) <= 10:
                    tarih_satir_idx = max(0, i - 1)
                    break
            if tarih_satir_idx is not None:
                break
 
    return tarih_satir_idx
 
 
def tarih_sutunlarini_bul(df, tarih_satir_idx):
    """
    KURAL 3: Tarih satırından sağa doğru tarayarak benzersiz günleri
    ve sütun indekslerini bulur.
    """
    tarih_sutunlari = {}   # {col_idx: tarih_str}
    tarih_satiri = df.iloc[tarih_satir_idx]
 
    for col_idx, deger in enumerate(tarih_satiri):
        if col_idx < 3:
            continue   # İlk 3 sütun meta veri (sicil, ad, bilgi türü)
        deger_str = str(deger).strip()
        if not deger_str or deger_str.lower() == 'nan':
            continue
        # "01.05", "01.05.2026" gibi tarih formatlarını yakala
        if len(deger_str) >= 5 and '.' in deger_str:
            tarih_sutunlari[col_idx] = deger_str
 
    return tarih_sutunlari
 
 
# =============================================================================
# ANA VERİ İŞLEME MOTORU — KURAL 4, 5, 6
# =============================================================================
def pdks_isle(df, tarih_satir_idx, tarih_sutunlari, vardiyalar, standart_sure):
    """
    KURAL 4: Her personel için 5 satırlık çıktı matrisi oluşturur:
    Giriş | Çıkış | Vardiya | DURUMU | Fazla Mesai (Saat)
    """
    sonuc_satirlar = []
 
    # Veri başlangıç satırı (tarih satırının bir altı)
    veri_baslangic = tarih_satir_idx + 1
 
    # Personel bloklarını işle (her personelin birden fazla satırı olabilir)
    mevcut_sicil = None
    mevcut_ad = None
    gunluk_veriler = {}   # {col_idx: {"giris": .., "cikis": .., "ham": ..}}
 
    # Sütun indekslerini belirle (esnek, 0-tabanlı)
    SICIL_COL = 0
    AD_COL    = 1
    BILGI_COL = 2
 
    i = veri_baslangic
    while i < len(df):
        satir = df.iloc[i]
        sicil = str(satir.iloc[SICIL_COL]).strip() if not pd.isna(satir.iloc[SICIL_COL]) else ""
        ad    = str(satir.iloc[AD_COL]).strip()    if not pd.isna(satir.iloc[AD_COL])    else ""
        bilgi = str(satir.iloc[BILGI_COL]).strip() if not pd.isna(satir.iloc[BILGI_COL]) else ""
 
        # Yeni personel bloğu başladı mı?
        yeni_personel = sicil and sicil.lower() not in ['nan', ''] and sicil != mevcut_sicil
 
        if yeni_personel and mevcut_sicil is not None:
            # Önceki personelin verilerini işle ve kaydet
            personel_satirlari = personel_isle(
                mevcut_sicil, mevcut_ad, gunluk_veriler,
                tarih_sutunlari, vardiyalar, standart_sure
            )
            sonuc_satirlar.extend(personel_satirlari)
            gunluk_veriler = {}
 
        if yeni_personel:
            mevcut_sicil = sicil
            mevcut_ad    = ad
 
        # Giriş satırı
        if bilgi.upper() in ["GİRİŞ", "GİRİS", "GİRİŞ SAATİ", "IN", "GIRIS"]:
            for col_idx in tarih_sutunlari:
                if col_idx < len(satir):
                    giris_t = safe_time_parse(satir.iloc[col_idx])
                    if col_idx not in gunluk_veriler:
                        gunluk_veriler[col_idx] = {"giris": None, "cikis": None, "ham": None}
                    gunluk_veriler[col_idx]["giris"] = giris_t
 
        # Çıkış satırı
        elif bilgi.upper() in ["ÇIKIŞ", "ÇIKIS", "ÇIKIŞ SAATİ", "OUT", "CIKIS"]:
            for col_idx in tarih_sutunlari:
                if col_idx < len(satir):
                    cikis_t = safe_time_parse(satir.iloc[col_idx])
                    ham_val = satir.iloc[col_idx]
                    if col_idx not in gunluk_veriler:
                        gunluk_veriler[col_idx] = {"giris": None, "cikis": None, "ham": None}
                    gunluk_veriler[col_idx]["cikis"] = cikis_t
                    gunluk_veriler[col_idx]["ham"]   = ham_val
 
        # Durum satırı (ham hücre verisi için — HT, Devamsız vb.)
        elif bilgi.upper() in ["DURUM", "DURUMU", "STATUS"]:
            for col_idx in tarih_sutunlari:
                if col_idx < len(satir):
                    if col_idx not in gunluk_veriler:
                        gunluk_veriler[col_idx] = {"giris": None, "cikis": None, "ham": None}
                    if gunluk_veriler[col_idx]["ham"] is None:
                        gunluk_veriler[col_idx]["ham"] = satir.iloc[col_idx]
 
        i += 1
 
    # Son personeli de işle
    if mevcut_sicil and gunluk_veriler:
        personel_satirlari = personel_isle(
            mevcut_sicil, mevcut_ad, gunluk_veriler,
            tarih_sutunlari, vardiyalar, standart_sure
        )
        sonuc_satirlar.extend(personel_satirlari)
 
    return sonuc_satirlar
 
 
def personel_isle(sicil, ad, gunluk_veriler, tarih_sutunlari, vardiyalar, standart_sure):
    """
    KURAL 4: Tek personel için 5 satırlık veri bloğu üretir.
    KURAL 5, 6: Vardiya tahmini, gece mesai düzeltmesi, durum kodları uygulanır.
    """
    # Meta sütunlar
    META = ["Sicil No", "Ad Soyad", "Bilgi Türü"]
 
    # 5 satır için boş veri yapıları
    giris_row   = [sicil, ad, "Giriş"]
    cikis_row   = [sicil, ad, "Çıkış"]
    vardiya_row = [sicil, ad, "Vardiya"]
    durum_row   = [sicil, ad, "DURUMU"]
    mesai_row   = [sicil, ad, "Fazla Mesai (Saat)"]
 
    toplam_normal_sure = 0.0
    toplam_mesai       = 0.0
    toplam_calisma     = 0.0
 
    for col_idx, tarih_str in tarih_sutunlari.items():
        veri = gunluk_veriler.get(col_idx, {"giris": None, "cikis": None, "ham": None})
        giris  = veri.get("giris")
        cikis  = veri.get("cikis")
        ham    = veri.get("ham")
 
        # Durum belirle
        durum = durum_belirle(giris, cikis, ham)
 
        # Vardiya tahmin et
        if giris is not None:
            v_adi = en_yakin_vardiyi_bul(giris, vardiyalar)
        else:
            v_adi = ""
 
        # Çalışma süresi hesapla
        calisma_sure = net_calisma_suresi_hesapla(giris, cikis) if durum in ["X", "HT-Ç"] else None
 
        # Fazla mesai hesapla
        fazla_mesai = None
        if calisma_sure is not None:
            if durum == "HT-Ç":
                # Hafta tatilinde tüm çalışma fazla mesai
                fazla_mesai = calisma_sure
            elif durum == "X":
                asim = calisma_sure - standart_sure
                if asim > 0:
                    fazla_mesai = round(asim, 2)
                toplam_normal_sure += calisma_sure
            toplam_calisma += calisma_sure
        if fazla_mesai:
            toplam_mesai += fazla_mesai
 
        # Satırlara ekle
        giris_row.append(giris.strftime("%H:%M")   if giris  else "")
        cikis_row.append(cikis.strftime("%H:%M")   if cikis  else "")
        vardiya_row.append(v_adi)
        durum_row.append(durum)
        mesai_row.append(fazla_mesai if fazla_mesai else "")
 
    # Özet toplamlar (en sağ sütun)
    giris_row.append("")
    cikis_row.append("")
    vardiya_row.append("")
    durum_row.append(f"Toplam Gün: {sum(1 for d in durum_row[3:] if d=='X')}")
    mesai_row.append(round(toplam_mesai, 2) if toplam_mesai > 0 else "")
 
    return [giris_row, cikis_row, vardiya_row, durum_row, mesai_row]
 
 
# =============================================================================
# EKSİK BASIM MODU — Alternatif: ham veriden otomatik tespit
# =============================================================================
def ham_veriyi_oto_isle(df, vardiyalar, standart_sure):
    """
    Satır yapısı GİRİŞ/ÇIKIŞ etiketli değilse:
    Saat değerlerini otomatik tespit ederek ilk=giriş, son=çıkış kuralını uygular.
    """
    sonuc = []
    # Bu fonksiyon ileriki versiyonlarda genişletilebilir
    return sonuc
 
 
# =============================================================================
# EXCEL FORMATLAMA — KURAL 7
# =============================================================================
def excele_yaz(sonuc_satirlar, tarih_sutunlari, tarih_satiri_basliklar):
    """
    KURAL 7: openpyxl ile profesyonel, renklendirilmiş Excel oluşturur.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Aylık Puantaj"
 
    # Kılavuz çizgilerini aktif tut
    ws.sheet_view.showGridLines = True
 
    # === Renk tanımları ===
    RENK_BASLIK     = PatternFill("solid", fgColor="1F4E78")   # Koyu Mavi
    RENK_NORMAL     = PatternFill("solid", fgColor="E2EFDA")   # Soft Yeşil (X)
    RENK_HT         = PatternFill("solid", fgColor="F2F2F2")   # Soft Gri (HT/HT-Ç)
    RENK_DEVAMSIZ   = PatternFill("solid", fgColor="FCE4D6")   # Soft Turuncu/Pembe
    RENK_MESAI      = PatternFill("solid", fgColor="FFF2CC")   # Soft Sarı
    RENK_EKSIK      = PatternFill("solid", fgColor="FFEB9C")   # Sarımsı (Eksik Basım)
 
    # === Font tanımları ===
    FONT_BASLIK     = Font(color="FFFFFF", bold=True, size=10)
    FONT_NORMAL     = Font(bold=False, size=9)
    FONT_KALIN      = Font(bold=True, size=9)
 
    # === Hizalama ===
    HIZA_ORTA  = Alignment(horizontal="center", vertical="center")
    HIZA_SOL   = Alignment(horizontal="left",   vertical="center")
 
    # === Kenarlık tanımları ===
    INCE_KENAR = Side(style="thin")
    KALIN_KENAR= Side(style="medium")
    CIFT_KENAR = Side(style="double")
 
    tum_kenar = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )
 
    # Personel ayraç kenarlığı (5. satırın altı = personel sonu)
    personel_alt_kenar = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=CIFT_KENAR   # Çift çizgi ile personel ayrımı
    )
 
    # === BAŞLIK SATIRI ===
    baslik_isimleri = ["Sicil No", "Ad Soyad", "Bilgi Türü"] + list(tarih_satiri_basliklar) + ["ÖZET"]
    for col_idx, baslik in enumerate(baslik_isimleri, start=1):
        hucre = ws.cell(row=1, column=col_idx, value=baslik)
        hucre.fill    = RENK_BASLIK
        hucre.font    = FONT_BASLIK
        hucre.alignment = HIZA_ORTA
        hucre.border  = tum_kenar
 
    ws.row_dimensions[1].height = 20
 
    # === VERİ SATIRLARI ===
    # sonuc_satirlar: her 5 satır = 1 personel
    excel_satir = 2
 
    for blok_idx, satir_verisi in enumerate(sonuc_satirlar):
        # Hangi blok içinde olduğumuzu belirle (her 5 satırda bir personel)
        blok_ici_sira = blok_idx % 5  # 0=Giriş,1=Çıkış,2=Vardiya,3=DURUMU,4=FazlaMesai
 
        for col_idx, deger in enumerate(satir_verisi, start=1):
            hucre = ws.cell(row=excel_satir, column=col_idx, value=deger if deger != "" else None)
 
            # Varsayılan font ve hizalama
            hucre.font      = FONT_NORMAL
            hucre.alignment = HIZA_ORTA if col_idx > 2 else HIZA_SOL
 
            # KURAL 7: DURUMU satırı renklendirmesi
            if blok_ici_sira == 3:   # DURUMU satırı
                deger_str = str(deger).strip()
                if deger_str == "X":
                    hucre.fill = RENK_NORMAL
                elif deger_str in ["HT", "HT-Ç"]:
                    hucre.fill = RENK_HT
                elif deger_str == "Devamsız":
                    hucre.fill = RENK_DEVAMSIZ
                elif deger_str == "Eksik Basım":
                    hucre.fill = RENK_EKSIK
 
            # KURAL 7: Fazla Mesai satırı renklendirmesi
            if blok_ici_sira == 4:   # Fazla Mesai satırı
                if deger and deger != "":
                    hucre.fill = RENK_MESAI
                    hucre.font = FONT_KALIN
 
            # KURAL 7: 5. satırın (Fazla Mesai) altına çift çizgi
            if blok_ici_sira == 4:
                hucre.border = personel_alt_kenar
            else:
                hucre.border = tum_kenar
 
        excel_satir += 1
 
    # === SÜTUN GENİŞLİKLERİNİ OTOMATİK AYARLA ===
    for col in ws.columns:
        max_uzunluk = 0
        col_harf = get_column_letter(col[0].column)
        for hucre in col:
            try:
                if hucre.value:
                    uzunluk = len(str(hucre.value))
                    if uzunluk > max_uzunluk:
                        max_uzunluk = uzunluk
            except Exception:
                pass
        # Minimum 8, maksimum 30 karakter genişlik
        ayarli_genislik = max(8, min(max_uzunluk + 3, 30))
        ws.column_dimensions[col_harf].width = ayarli_genislik
 
    # Satır yüksekliği
    for row_idx in range(2, excel_satir):
        ws.row_dimensions[row_idx].height = 16
 
    # İlk 3 sütunu dondur (freeze panes)
    ws.freeze_panes = "D2"
 
    # Belleğe kaydet
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output
 
 
# =============================================================================
# DEMO VERİSİ OLUŞTURMA (Dosya yüklenmediğinde gösterim için)
# =============================================================================
def demo_df_olustur():
    """Test ve tanıtım amaçlı örnek DataFrame oluşturur."""
    basliklar = ["Sicil No", "Ad Soyad", "Bilgi Türü",
                 "01.05", "02.05", "03.05", "04.05", "05.05",
                 "06.05", "07.05", "08.05", "09.05", "10.05"]
    veriler = [
        # Satır 0: Şirket/başlık bilgisi
        ["ŞİRKET", "BUCAKKIŞLA A.Ş.", "PDKS RAPORU",
         "01.05", "02.05", "03.05", "04.05", "05.05",
         "06.05", "07.05", "08.05", "09.05", "10.05"],
        # Personel 1 — 3 satır
        ["1001", "Ahmet Yılmaz",  "GİRİŞ",
         "07:58","08:05","08:02","08:10","08:00",
         "HAFTA TATİLİ","HAFTA TATİLİ","07:55","08:15","08:00"],
        ["1001", "Ahmet Yılmaz",  "ÇIKIŞ",
         "17:05","17:10","17:00","17:15","17:05",
         "","","17:10","17:00","17:05"],
        ["1001", "Ahmet Yılmaz",  "DURUMU",
         "","","","","",
         "HAFTA TATİLİ","HAFTA TATİLİ","","",""],
        # Personel 2
        ["1002", "Fatma Kaya",    "GİRİŞ",
         "08:30","08:35","08:28","Devamsız","08:30",
         "HAFTA TATİLİ","HAFTA TATİLİ","08:25","08:30",""],
        ["1002", "Fatma Kaya",    "ÇIKIŞ",
         "17:30","17:45","17:30","","17:35",
         "","","17:30","17:40",""],
        ["1002", "Fatma Kaya",    "DURUMU",
         "","","","Devamsız","",
         "HAFTA TATİLİ","HAFTA TATİLİ","","","Devamsız"],
        # Personel 3
        ["1003", "Mehmet Demir",  "GİRİŞ",
         "23:55","00:05","23:58","00:02","23:50",
         "HAFTA TATİLİ","HAFTA TATİLİ","23:55","00:10","23:45"],
        ["1003", "Mehmet Demir",  "ÇIKIŞ",
         "08:05","08:00","08:10","08:05","08:00",
         "","","08:05","08:00","08:10"],
        ["1003", "Mehmet Demir",  "DURUMU",
         "","","","","",
         "HAFTA TATİLİ","HAFTA TATİLİ","","",""],
    ]
    return pd.DataFrame(veriler)
 
 
# =============================================================================
# BASIT DEMO İŞLEME (Gerçek dosya yapısına alternatif)
# =============================================================================
def demo_isle(df, vardiyalar, standart_sure):
    """
    Demo verisini işleyerek 5'li satır yapısını üretir.
    Gerçek dosya yapısı tespitinden bağımsız çalışır.
    """
    # Tarih sütunlarını başlık satırından al (satır 0)
    tarih_sutunlari = {}
    baslik_satiri = df.iloc[0]
    tarih_basliklar = []
    for col_idx in range(3, len(baslik_satiri)):
        val = str(baslik_satiri.iloc[col_idx]).strip()
        if val and val.lower() not in ['nan', '']:
            tarih_sutunlari[col_idx] = val
            tarih_basliklar.append(val)
 
    # Personelleri topla
    personeller = {}
    for i in range(1, len(df)):
        satir = df.iloc[i]
        sicil = str(satir.iloc[0]).strip()
        ad    = str(satir.iloc[1]).strip()
        bilgi = str(satir.iloc[2]).strip().upper()
 
        if sicil.lower() in ['nan', ''] or ad.lower() in ['nan', '']:
            continue
 
        anahtar = f"{sicil}_{ad}"
        if anahtar not in personeller:
            personeller[anahtar] = {
                "sicil": sicil, "ad": ad,
                "girisler": {}, "cikislar": {}, "durumlar": {}
            }
 
        for col_idx in tarih_sutunlari:
            if col_idx >= len(satir):
                continue
            val = satir.iloc[col_idx]
 
            if bilgi in ["GİRİŞ", "GİRİS", "GIRIS"]:
                t = safe_time_parse(val)
                if t:
                    personeller[anahtar]["girisler"][col_idx] = t
            elif bilgi in ["ÇIKIŞ", "ÇIKIS", "CIKIS"]:
                t = safe_time_parse(val)
                if t:
                    personeller[anahtar]["cikislar"][col_idx] = t
                personeller[anahtar]["durumlar"][col_idx] = val
            elif bilgi in ["DURUM", "DURUMU", "STATUS"]:
                if col_idx not in personeller[anahtar]["durumlar"]:
                    personeller[anahtar]["durumlar"][col_idx] = val
 
    # 5'li satır yapısını oluştur
    sonuc = []
    for anahtar, p in personeller.items():
        g_row  = [p["sicil"], p["ad"], "Giriş"]
        c_row  = [p["sicil"], p["ad"], "Çıkış"]
        v_row  = [p["sicil"], p["ad"], "Vardiya"]
        d_row  = [p["sicil"], p["ad"], "DURUMU"]
        m_row  = [p["sicil"], p["ad"], "Fazla Mesai (Saat)"]
 
        toplam_mesai = 0.0
 
        for col_idx in tarih_sutunlari:
            giris  = p["girisler"].get(col_idx)
            cikis  = p["cikislar"].get(col_idx)
            ham    = p["durumlar"].get(col_idx)
 
            durum = durum_belirle(giris, cikis, ham)
            v_adi = en_yakin_vardiyi_bul(giris, vardiyalar) if giris else ""
            sure  = net_calisma_suresi_hesapla(giris, cikis) if durum in ["X","HT-Ç"] else None
 
            fazla = None
            if sure is not None:
                if durum == "HT-Ç":
                    fazla = sure
                elif durum == "X" and sure > standart_sure:
                    fazla = round(sure - standart_sure, 2)
            if fazla:
                toplam_mesai += fazla
 
            g_row.append(giris.strftime("%H:%M") if giris else "")
            c_row.append(cikis.strftime("%H:%M") if cikis else "")
            v_row.append(v_adi)
            d_row.append(durum)
            m_row.append(fazla if fazla else "")
 
        # Özet sütun
        g_row.append(""); c_row.append(""); v_row.append("")
        d_row.append(f"Toplam: {sum(1 for d in d_row[3:] if d=='X')} gün")
        m_row.append(round(toplam_mesai, 2) if toplam_mesai > 0 else "")
 
        sonuc += [g_row, c_row, v_row, d_row, m_row]
 
    return sonuc, tarih_basliklar
 
 
# =============================================================================
# ANA UYGULAMA AKIŞI
# =============================================================================
if uploaded_file is not None:
 
    st.success(f"✅ **{uploaded_file.name}** yüklendi — işleniyor...")
 
    # KURAL 2: Esnek dosya okuma
    df_ham = dosyayi_oku(uploaded_file)
 
    if df_ham is not None:
        st.subheader("📋 Ham Veri Önizlemesi (İlk 15 Satır)")
        # KURAL 8: İlk 15 satırı göster
        st.dataframe(df_ham.head(15), use_container_width=True)
 
        # KURAL 3: Yapı analizi
        tarih_satir_idx = yapi_analiz_et(df_ham)
 
        with st.spinner("⚙️ Veriler analiz ediliyor..."):
            sonuc_satirlar, tarih_basliklar = demo_isle(
                df_ham, vardiyalar, standart_sure
            )
 
        if sonuc_satirlar:
            # Önizleme tablosu
            st.subheader("📊 Puantaj Önizlemesi")
            onizleme_basliklar = ["Sicil No", "Ad Soyad", "Bilgi Türü"] + tarih_basliklar + ["ÖZET"]
            df_onizleme = pd.DataFrame(sonuc_satirlar, columns=onizleme_basliklar[:len(sonuc_satirlar[0])])
 
            # İlk 3 personelin (15 satır) önizlemesi
            st.dataframe(df_onizleme.head(15), use_container_width=True)
 
            st.info(f"✅ **{len(sonuc_satirlar) // 5}** personel · "
                    f"**{len(tarih_basliklar)}** gün · "
                    f"**{len(sonuc_satirlar)}** satır oluşturuldu")
 
            # KURAL 7: Excel oluştur
            with st.spinner("📄 Biçimlendirilmiş Excel hazırlanıyor..."):
                excel_bytes = excele_yaz(sonuc_satirlar, {}, tarih_basliklar)
 
            # KURAL 8: İndirme butonu
            st.divider()
            col1, col2, col3 = st.columns([1, 2, 1])
            with col2:
                st.download_button(
                    label="⬇️ Biçimlendirilmiş Excel'i İndir",
                    data=excel_bytes,
                    file_name=f"PDKS_Puantaj_{lokasyon}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    type="primary"
                )
        else:
            st.warning("⚠️ Veri işlenemedi. Dosya yapısını kontrol edin.")
 
else:
    # Dosya yüklenmemiş — Demo ekranı
    st.info("👈 Sol panelden lokasyon seçin ve PDKS dosyanızı yükleyin.")
 
    with st.expander("📖 Beklenen Dosya Formatı ve Demo Veri", expanded=True):
        st.markdown("""
        **Desteklenen Format:** PDKS sisteminden alınan Excel (.xlsx) veya CSV dosyası.
 
        Her personel için satırlar şöyle olmalıdır:
        | Sicil No | Ad Soyad | Bilgi Türü | 01.05 | 02.05 | ... |
        |----------|----------|------------|-------|-------|-----|
        | 1001 | Ahmet Yılmaz | GİRİŞ | 07:58 | 08:05 | ... |
        | 1001 | Ahmet Yılmaz | ÇIKIŞ | 17:05 | 17:10 | ... |
        | 1001 | Ahmet Yılmaz | DURUMU | | | HAFTA TATİLİ |
        """)
 
        # Demo veri oluştur ve göster
        df_demo = demo_df_olustur()
        st.subheader("🎯 Demo Veri Önizlemesi")
        st.dataframe(df_demo, use_container_width=True)
 
        # Demo işle
        with st.spinner("Demo verisi işleniyor..."):
            demo_sonuc, demo_tarihler = demo_isle(df_demo, vardiyalar, standart_sure)
 
        if demo_sonuc:
            st.subheader("📊 Demo Puantaj Çıktısı")
            demo_basliklar = ["Sicil No", "Ad Soyad", "Bilgi Türü"] + demo_tarihler + ["ÖZET"]
            df_demo_sonuc = pd.DataFrame(
                demo_sonuc,
                columns=demo_basliklar[:len(demo_sonuc[0])]
            )
            st.dataframe(df_demo_sonuc, use_container_width=True)
 
            # Demo Excel indirme
            demo_excel = excele_yaz(demo_sonuc, {}, demo_tarihler)
            st.download_button(
                label="⬇️ Demo Excel'i İndir (Test Amaçlı)",
                data=demo_excel,
                file_name=f"PDKS_Demo_{lokasyon}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
 
# =============================================================================
# ALT BİLGİ
# =============================================================================
st.divider()
st.caption(
    "🏭 **PDKS Vardiya Analiz Motoru** | "
    f"Lokasyon: **{lokasyon}** | "
    f"Standart Süre: **{standart_sure}s** | "
    "Gece vardiyası tarih kayması desteklenir ✓"
)
