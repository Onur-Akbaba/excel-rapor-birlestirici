"""
Excel Rapor Birleştirici
------------------------
Bir klasördeki tüm Excel dosyalarını okur, temizler, tek tabloda birleştirir
ve özet sayfaları + grafik içeren tek bir rapor dosyası üretir.

Kullanım:
    python rapor_olustur.py                       # varsayılan: girdi/ -> rapor.xlsx
    python rapor_olustur.py --girdi veriler --cikti ozet.xlsx
    python rapor_olustur.py --kopyalari-koru      # aynı satırları silme
"""

import argparse
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# 1) SÜTUN ADLARINI STANDARTLAŞTIRMA
# Her dosyada sütunlar farklı yazılmış olabilir ("TARİH", " tarih ", "Tarih").
# Hepsini sadeleştirip tek bir standart ada eşliyoruz.
# ---------------------------------------------------------------------------
SUTUN_ESLEME = {
    "tarih": "Tarih",
    "urun": "Ürün",
    "urun adi": "Ürün",
    "adet": "Adet",
    "miktar": "Adet",
    "birim fiyat": "Birim Fiyat",
    "birim_fiyat": "Birim Fiyat",
    "fiyat": "Birim Fiyat",
}

ZORUNLU_SUTUNLAR = ["Tarih", "Ürün", "Adet", "Birim Fiyat"]


def sadelestir(metin: str) -> str:
    """'  ÜRÜN Adı ' -> 'urun adi' : küçük harf, Türkçe karakter yok, boşluk kırpılmış."""
    metin = str(metin).strip().replace("İ", "i").replace("I", "ı").lower()
    # 'ü' -> 'u', 'ş' -> 's' gibi dönüşümler
    metin = unicodedata.normalize("NFKD", metin)
    metin = "".join(h for h in metin if not unicodedata.combining(h))
    return metin.replace("ı", "i")


def sutunlari_duzenle(df: pd.DataFrame, dosya_adi: str) -> pd.DataFrame:
    """Sütun adlarını standart hale getirir, eksik sütun varsa uyarır."""
    yeni_adlar = {}
    for sutun in df.columns:
        anahtar = sadelestir(sutun)
        if anahtar in SUTUN_ESLEME:
            yeni_adlar[sutun] = SUTUN_ESLEME[anahtar]
    df = df.rename(columns=yeni_adlar)

    eksik = [s for s in ZORUNLU_SUTUNLAR if s not in df.columns]
    if eksik:
        raise ValueError(f"'{dosya_adi}' dosyasında eksik sütun(lar): {eksik}")
    return df[ZORUNLU_SUTUNLAR]


# ---------------------------------------------------------------------------
# 2) VERİ TEMİZLEME
# ---------------------------------------------------------------------------
def fiyati_sayiya_cevir(deger):
    """'1.250,50' gibi metinleri 1250.50 sayısına çevirir. Zaten sayıysa dokunmaz."""
    if isinstance(deger, (int, float)):
        return deger
    if pd.isna(deger):
        return None
    metin = str(deger).strip().replace("TL", "").replace("₺", "").strip()
    metin = metin.replace(".", "").replace(",", ".")  # Türkçe format -> sayı
    try:
        return float(metin)
    except ValueError:
        return None


def temizle(df: pd.DataFrame, kopya_sil: bool = True) -> tuple[pd.DataFrame, dict]:
    """Boş ve kopya satırları atar, türleri düzeltir. Ne yaptığını da raporlar."""
    istatistik = {"baslangic": len(df)}

    df = df.dropna(how="all")  # tamamen boş satırlar
    istatistik["bos_silinen"] = istatistik["baslangic"] - len(df)

    df["Tarih"] = pd.to_datetime(df["Tarih"], errors="coerce")
    df["Adet"] = pd.to_numeric(df["Adet"], errors="coerce")
    df["Birim Fiyat"] = df["Birim Fiyat"].apply(fiyati_sayiya_cevir)
    df["Ürün"] = df["Ürün"].astype(str).str.strip()

    once = len(df)
    df = df.dropna(subset=ZORUNLU_SUTUNLAR)  # okunamayan değer içeren satırlar
    istatistik["hatali_silinen"] = once - len(df)

    # DİKKAT: Aynı gün aynı ürünün aynı adette iki kez satılması gerçek olabilir.
    # Bu yüzden kopya silme, --kopyalari-koru seçeneğiyle kapatılabilir.
    once = len(df)
    if kopya_sil:
        df = df.drop_duplicates()
    istatistik["kopya_silinen"] = once - len(df)

    istatistik["kalan"] = len(df)
    return df, istatistik


# ---------------------------------------------------------------------------
# 3) DOSYALARI OKUYUP BİRLEŞTİRME
# ---------------------------------------------------------------------------
def dosyalari_birlestir(klasor: Path, kopya_sil: bool = True) -> tuple[pd.DataFrame, list[dict]]:
    dosyalar = sorted(p for p in klasor.glob("*.xlsx") if not p.name.startswith("~$"))
    if not dosyalar:
        sys.exit(f"HATA: '{klasor}' klasöründe hiç .xlsx dosyası bulunamadı.")

    parcalar, kayitlar = [], []
    for dosya in dosyalar:
        # Kaynak adı dosya adından çıkarılır: 'Kadıköy_satislar.xlsx' -> 'Kadıköy'
        kaynak = dosya.stem.split("_")[0]
        try:
            df = pd.read_excel(dosya)
            df = sutunlari_duzenle(df, dosya.name)
            df, ist = temizle(df, kopya_sil)
        except Exception as hata:
            print(f"  ATLANDI: {dosya.name} -> {hata}")
            kayitlar.append({"Dosya": dosya.name, "Durum": f"Atlandı: {hata}"})
            continue

        df.insert(0, "Şube", kaynak)
        parcalar.append(df)
        kayitlar.append({
            "Dosya": dosya.name,
            "Durum": "Tamam",
            "Okunan Satır": ist["baslangic"],
            "Boş Satır (silindi)": ist["bos_silinen"],
            "Hatalı Satır (silindi)": ist["hatali_silinen"],
            "Kopya Satır (silindi)": ist["kopya_silinen"],
            "Kullanılan Satır": ist["kalan"],
        })
        print(f"  Okundu: {dosya.name} -> {ist['kalan']} temiz satır")

    if not parcalar:
        sys.exit("HATA: Okunabilen hiçbir dosya yok.")

    tum = pd.concat(parcalar, ignore_index=True)
    tum["Tutar"] = tum["Adet"] * tum["Birim Fiyat"]
    tum["Ay"] = tum["Tarih"].dt.to_period("M").astype(str)
    return tum.sort_values("Tarih"), kayitlar


# ---------------------------------------------------------------------------
# 4) ÖZETLER
# ---------------------------------------------------------------------------
def ozetleri_hesapla(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    sube = (df.groupby("Şube")
              .agg(**{"Satış Adedi": ("Adet", "sum"),
                      "Ciro (TL)": ("Tutar", "sum"),
                      "İşlem Sayısı": ("Tutar", "count")})
              .sort_values("Ciro (TL)", ascending=False)
              .reset_index())
    sube["Ort. Sepet (TL)"] = (sube["Ciro (TL)"] / sube["İşlem Sayısı"]).round(2)
    sube["Ciro Payı (%)"] = (sube["Ciro (TL)"] / sube["Ciro (TL)"].sum() * 100).round(1)

    urun = (df.groupby("Ürün")
              .agg(**{"Satış Adedi": ("Adet", "sum"), "Ciro (TL)": ("Tutar", "sum")})
              .sort_values("Ciro (TL)", ascending=False)
              .reset_index())

    # Aylık trend: satırlar ay, sütunlar şube
    aylik = df.pivot_table(index="Ay", columns="Şube", values="Tutar",
                           aggfunc="sum", fill_value=0)
    aylik["Toplam"] = aylik.sum(axis=1)
    aylik = aylik.reset_index()

    return {"Şube Özeti": sube, "Ürün Özeti": urun, "Aylık Trend": aylik}


# ---------------------------------------------------------------------------
# 5) EXCEL'E YAZMA VE BİÇİMLENDİRME
# ---------------------------------------------------------------------------
BASLIK_DOLGU = PatternFill("solid", fgColor="1F4E78")
BASLIK_YAZI = Font(bold=True, color="FFFFFF")


def sayfayi_bicimlendir(ws):
    """Başlık satırını renklendirir, sütun genişliklerini ayarlar, sayı formatı verir."""
    for hucre in ws[1]:
        hucre.fill = BASLIK_DOLGU
        hucre.font = BASLIK_YAZI
        hucre.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"  # başlık kaydırınca sabit kalsın

    for i, sutun in enumerate(ws.columns, start=1):
        baslik = str(sutun[0].value or "")
        para_sutunu = ("TL" in baslik or baslik in ("Tutar", "Birim Fiyat")
                       or (ws.title == "Aylık Trend" and i > 1))

        en_uzun = len(baslik)
        for hucre in sutun[1:]:
            if para_sutunu:
                hucre.number_format = '#,##0.00 "₺"'
                # Genişliği hücrenin EKRANDA görünen haline göre hesapla:
                # 23120 -> "23.120,00 ₺" (5 değil 11 karakter). Yoksa Excel ##### gösterir.
                gorunen = f"{hucre.value:,.2f} ₺" if isinstance(hucre.value, (int, float)) else str(hucre.value)
            elif baslik == "Tarih":
                hucre.number_format = "DD.MM.YYYY"
                gorunen = "00.00.0000"
            else:
                gorunen = "" if hucre.value is None else str(hucre.value)
            en_uzun = max(en_uzun, len(gorunen))

        ws.column_dimensions[get_column_letter(i)].width = min(en_uzun + 4, 45)


def eksenleri_goster(grafik):
    """openpyxl bazı Excel sürümlerinde eksen etiketlerini gizli bırakır; açıkça gösteriyoruz."""
    grafik.x_axis.delete = False
    grafik.y_axis.delete = False
    grafik.y_axis.number_format = '#,##0'
    grafik.y_axis.scaling.min = 0  # Eksen 0'dan başlamazsa küçük farklar dev gibi görünür


def grafikleri_ekle(wb):
    # Şube cirosu sütun grafiği
    ws = wb["Şube Özeti"]
    n = ws.max_row
    grafik = BarChart()
    grafik.title = "Şubelere Göre Ciro (TL)"
    grafik.add_data(Reference(ws, min_col=3, min_row=1, max_row=n), titles_from_data=True)
    grafik.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n))
    grafik.legend = None  # tek seri var, açıklama kutusuna gerek yok
    eksenleri_goster(grafik)
    grafik.height, grafik.width = 8, 16
    ws.add_chart(grafik, "I2")

    # Aylık trend çizgi grafiği (sadece şubeler; "Toplam" diğerlerini ezdiği için çizilmez)
    ws = wb["Aylık Trend"]
    n, m = ws.max_row, ws.max_column
    grafik = LineChart()
    grafik.title = "Aylık Ciro Trendi (TL)"
    grafik.add_data(Reference(ws, min_col=2, max_col=m - 1, min_row=1, max_row=n), titles_from_data=True)
    grafik.set_categories(Reference(ws, min_col=1, min_row=2, max_row=n))
    for seri in grafik.series:
        seri.smooth = False  # kavisli çizgi veriyi olduğundan farklı gösterir
    eksenleri_goster(grafik)
    grafik.legend.position = "b"
    grafik.height, grafik.width = 9, 18
    ws.add_chart(grafik, f"{get_column_letter(m + 2)}2")


def raporu_yaz(tum, ozetler, kayitlar, cikti: Path):
    with pd.ExcelWriter(cikti, engine="openpyxl") as yazici:
        for ad, tablo in ozetler.items():
            tablo.to_excel(yazici, sheet_name=ad, index=False)
        tum.drop(columns="Ay").to_excel(yazici, sheet_name="Tüm Veriler", index=False)
        pd.DataFrame(kayitlar).to_excel(yazici, sheet_name="İşlem Kaydı", index=False)

    wb = load_workbook(cikti)
    for ws in wb.worksheets:
        sayfayi_bicimlendir(ws)
    grafikleri_ekle(wb)
    wb.save(cikti)


# ---------------------------------------------------------------------------
# ANA AKIŞ
# ---------------------------------------------------------------------------
def main():
    ayrac = argparse.ArgumentParser(description="Excel dosyalarını birleştirip rapor üretir.")
    ayrac.add_argument("--girdi", default="girdi", help="Excel dosyalarının bulunduğu klasör")
    ayrac.add_argument("--cikti", default="rapor.xlsx", help="Oluşturulacak rapor dosyası")
    ayrac.add_argument("--kopyalari-koru", action="store_true",
                       help="Birebir aynı satırları silme (gerçek tekrar eden satışlar olabilir)")
    arg = ayrac.parse_args()

    print(f"'{arg.girdi}' klasörü okunuyor...")
    tum, kayitlar = dosyalari_birlestir(Path(arg.girdi), kopya_sil=not arg.kopyalari_koru)
    ozetler = ozetleri_hesapla(tum)
    raporu_yaz(tum, ozetler, kayitlar, Path(arg.cikti))

    print(f"\nRapor hazır: {arg.cikti}")
    print(f"Toplam {len(tum)} satış, toplam ciro: {tum['Tutar'].sum():,.2f} TL")


if __name__ == "__main__":
    main()
