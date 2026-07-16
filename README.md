# Kredi Verisi Raporlama Dashboard'u (Excel)

Aynı Kaggle kredi veri seti (20.000 kayıt) üzerinde, Excel'de formül tabanlı özet tablolar ve
grafiklerden oluşan bir raporlama dashboard'u hazırlanmıştır.

## İçerik
- `kredi_raporlama_dashboard.xlsx`: İki sekmeden oluşur:
  - **Veri**: Ham veri (20.000 satır, 22 sütun)
  - **Dashboard**: Formül tabanlı özet tablolar + grafikler
- `excel_dashboard_build.py`: Dashboard'u sıfırdan oluşturan Python script (openpyxl).

## Dashboard İçeriği
- **Kredi Puanı Aralığına Göre Geri Ödeme Oranı** — `COUNTIFS` / `AVERAGEIFS` formülleriyle
  hesaplanan özet tablo + bar chart
- **İstihdam Durumuna Göre Geri Ödeme Oranı** — `COUNTIF` / `AVERAGEIFS` formülleriyle
  hesaplanan özet tablo + bar chart
- **Kredi Amacına Göre Özet** (kişi sayısı, ortalama kredi miktarı, geri ödeme oranı)
- **Genel Özet kutusu** (toplam kayıt, genel geri ödeme oranı, ortalama kredi puanı)

## Kullanılan Teknikler
- `COUNTIFS`, `AVERAGEIFS`, `COUNTIF`, `AVERAGE` formülleriyle canlı (dinamik) hesaplama
  — veri değişirse tablolar otomatik güncellenir, sabit sayı yazılmamıştır.
- Excel native grafikler (`BarChart`) ile görsel raporlama.
- Profesyonel biçimlendirme: başlık renkleri, kenarlıklar, yüzde/sayı formatları.

## Nasıl Oluşturulur
```bash
python3 excel_dashboard_build.py
```

## Not
Bu dashboard, aynı repodaki EDA ve tahmin modeli çalışmalarının (bkz. ana proje) tamamlayıcısı
niteliğindedir — aynı veri, raporlama/dashboard açısından ele alınmıştır.
