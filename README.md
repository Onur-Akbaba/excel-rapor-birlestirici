# Excel Rapor Birleştirici

Birden fazla Excel dosyasını (örneğin şubelerin ayrı ayrı tuttuğu satış listelerini) **tek komutla** birleştirip temizleyen ve özet sayfaları ile grafikler içeren hazır bir rapor üreten Python aracı.

> Her ay elle kopyala-yapıştır yapılarak saatler süren raporlama işi birkaç saniyeye iner.

## Ne yapar?

| Sorun (gerçek hayatta) | Aracın çözümü |
|---|---|
| Her şube sütun adını farklı yazıyor (`TARİH`, `ürün adı`, `Miktar`...) | Sütun adlarını otomatik tanıyıp standartlaştırır |
| Fiyatlar bazen `1.250,50` gibi metin olarak girilmiş | Türkçe sayı formatını sayıya çevirir |
| Boş ve tekrarlanan satırlar | Temizler, kaç satır silindiğini raporlar |
| Özet çıkarmak için pivot tablo uğraşı | Şube, ürün ve aylık özetleri hazır üretir |
| Grafik hazırlamak | Ciro ve aylık trend grafiklerini rapora ekler |

## Ekran görüntüleri

![Şube özeti ve ciro grafiği](gorseller/sube-ozeti.png)

![Aylık ciro trendi](gorseller/aylik-trend.png)

## Rapordaki sayfalar

- **Şube Özeti:** Satış adedi, ciro, işlem sayısı, ortalama sepet ve ciro payı, sütun grafiği ile
- **Ürün Özeti:** En çok ciro getiren ürünler
- **Aylık Trend:** Şube bazında aylık ciro, çizgi grafiği ile
- **Tüm Veriler:** Temizlenmiş ve birleştirilmiş tablo
- **İşlem Kaydı:** Her dosyadan kaç satır okunduğu ve neden kaç satır silindiği (şeffaflık için)

## Kurulum

```bash
pip install -r requirements.txt
```

## Kullanım

```bash
# 1) Deneme verisi oluştur (girdi/ klasörüne 3 şube dosyası)
python ornek_veri_olustur.py

# 2) Raporu üret
python rapor_olustur.py
```

Seçenekler:

```bash
python rapor_olustur.py --girdi veriler --cikti ozet.xlsx   # farklı klasör / dosya adı
python rapor_olustur.py --kopyalari-koru                     # birebir aynı satırları silme
```

Şube adı dosya adından alınır: `Kadıköy_satislar.xlsx` → `Kadıköy`.

Örnek çıktı: [`ornek_cikti/rapor.xlsx`](ornek_cikti/rapor.xlsx)

## Kendi verine uyarlamak

Farklı sütun adları kullanıyorsan `rapor_olustur.py` içindeki `SUTUN_ESLEME` sözlüğüne ekleme yapman yeterli:

```python
SUTUN_ESLEME = {
    "satis tarihi": "Tarih",   # yeni eşleme
    ...
}
```

## Kullanılan teknolojiler

Python, pandas, openpyxl
