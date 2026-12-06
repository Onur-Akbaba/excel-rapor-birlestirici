"""
Örnek veri oluşturucu
---------------------
Gerçek bir müşteri senaryosunu taklit etmek için 3 şubenin satış dosyalarını üretir.
Dosyalar bilerek "dağınık" hazırlanır (gerçek hayatta da öyle gelir):
  - Sütun adları şubeden şubeye farklı yazılmış (büyük/küçük harf, boşluk)
  - Boş satırlar var
  - Tekrarlanan (kopya) satırlar var
  - Bazı fiyatlar "1.250,50" gibi metin olarak girilmiş

Kullanım:
    python ornek_veri_olustur.py
"""

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

# Her çalıştırmada aynı verinin çıkması için rastgeleliği sabitliyoruz
random.seed(42)

# Dosyaların kaydedileceği klasör
CIKTI_KLASORU = Path("girdi")
CIKTI_KLASORU.mkdir(exist_ok=True)

# Ürünler ve birim fiyatları (TL)
URUNLER = {
    "Türk Kahvesi": 60,
    "Latte": 95,
    "Çay": 25,
    "Cheesecake": 140,
    "Simit": 20,
    "Sandviç": 120,
}

# Her şube sütun adlarını farklı yazmış (dağınıklık bilerek eklendi)
SUBELER = {
    "Kadıköy":  ["Tarih", "Ürün", "Adet", "Birim Fiyat"],
    "Beşiktaş": ["TARİH", "ürün adı", "adet", "fiyat"],
    "Üsküdar":  [" tarih ", "Urun", "Miktar", "Birim_Fiyat"],
}

BASLANGIC = date(2026, 1, 1)
GUN_SAYISI = 180  # yaklaşık 6 aylık veri


def fiyati_bozuk_yaz(fiyat: float) -> str:
    """Fiyatı Türkçe formatlı metin olarak yazar: 1250.5 -> '1.250,50'"""
    metin = f"{fiyat:,.2f}"  # '1,250.50'
    return metin.replace(",", "X").replace(".", ",").replace("X", ".")


for sube, sutunlar in SUBELER.items():
    satirlar = []
    for _ in range(400):
        urun = random.choice(list(URUNLER))
        tarih = BASLANGIC + timedelta(days=random.randint(0, GUN_SAYISI - 1))
        adet = random.randint(1, 8)
        fiyat = URUNLER[urun]

        # Satırların ~%10'unda fiyatı metin olarak yaz
        if random.random() < 0.10:
            fiyat = fiyati_bozuk_yaz(fiyat)

        satirlar.append([tarih, urun, adet, fiyat])

    df = pd.DataFrame(satirlar, columns=sutunlar)

    # Birkaç kopya satır ekle
    kopyalar = df.sample(10, random_state=1)
    df = pd.concat([df, kopyalar], ignore_index=True)

    # Birkaç tamamen boş satır ekle
    bos = pd.DataFrame([[None] * len(sutunlar)] * 5, columns=sutunlar)
    df = pd.concat([df, bos], ignore_index=True).sample(frac=1, random_state=2)

    dosya_adi = CIKTI_KLASORU / f"{sube}_satislar.xlsx"
    df.to_excel(dosya_adi, index=False)
    print(f"Oluşturuldu: {dosya_adi} ({len(df)} satır)")

print("\nÖrnek veriler hazır. Şimdi şunu çalıştır: python rapor_olustur.py")
