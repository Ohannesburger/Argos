# Argos — Günlük E-Ticaret Satış Raporlama Otomasyonu

![Version](https://img.shields.io/badge/version-v1.4.1-1B365D?style=flat-square)
![Python](https://img.shields.io/badge/python-3.9%2B%20stdlib-2C5282?style=flat-square)
![Dependencies](https://img.shields.io/badge/dependencies-zero-15803D?style=flat-square)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20Linux-475569?style=flat-square)

**Argos**, birden fazla pazaryeri (3P), perakende (1P) ve kendi web sitelerinizden (D2C) indirilen ham Excel sipariş raporlarını **tek tıkla** birleştiren, temizleyen, kalıcı SQLite hafızasında saklayan ve **formüllü & filtreli Excel (`.xlsx`) + Outlook Web/Desktop uyumlu Mail Taslağı (`.eml` + `.html`)** üreten **sıfır bağımlılıklı** günlük raporlama aracıdır.

> **Yüz gözlü gözlemci:** İptal edilen siparişleri eler, `"Tanımsız."` model kodlarını mağaza ürün kodundan kurtarır, eksik kaynak dosyalarını (yalnızca 1P veya yalnızca 3P) uyarır ve KDV dahil gerçekleşen satış fiyatlarını (OSF) SRP referans dosyasıyla karşılaştırır.

---

## Özellikler

- **Sıfır Harici Paket Bağımlılığı:** `pip`, `pandas`, `openpyxl` veya `xlsxwriter` gerekmez; yalnızca Python standart kütüphanesi (`zipfile`, `xml.etree.ElementTree`, `sqlite3`, `email`, `json`) kullanılır.
- **Tek Tıkla Günlük Rapor (`Gunluk Rapor Olustur.bat`):**
  - `Ham\` içine bırakılan tek günlük veya çoklu gün dosyalarını satır tarihine göre gün gün dağıtır ve her gün için ayrı rapor üretir.
- **Formüllü & Filtreli Kurumsal Excel Çıktısı:**
  - Tüm toplamlar, ara toplamlar, kanal payları, OSF ve dinamik MTG değerleri gerçek Excel `SUM` / `IF` formülleriyle (`fullCalcOnLoad="1"`) üretilir; Excel içinde arama, filtreleme (`AutoFilter`) ve formül kontrolü yapılabilir.
  - `01_Yonetici_Ozeti` (4 KPI kartı, 1P / 3P / D2C kanal & satıcı özeti, marka performansı, Top 15 SKU)
  - `02_Marka_Kanal_Matrisi` (Net Ciro ve Adet çapraz matrisi)
  - `03_Aylik_Gunluk_Trend` (Ayın 1'inden rapor gününe günlük trend, MTD ve dinamik MTG)
  - `04_SRP_Karsilastirma` *(Referans SRP dosyası eklendiğinde otomatik açılır)* — 4 KPI özeti, eşleşme yöntemi (`SKU` / `Alias` / `Üretici Kodu` / `Model Kodu`), `Case 4U` atlama, KDV dahil OSF vs Regular / Kampanya SRP oransal fark ve `KAMPANYA ALTI` uyarısı
  - Sabit ana kanal sekmeleri (`HB_1P_Retail`, `Hepsiburada_3P`, `Trendyol_3P`, `Amazon_3P`, `N11_3P`, `Pazarama_3P`, `MediaMarkt_3P`, `PttAVM_3P`, `Beymen_3P`, `Idefix_3P`, `D2C_Siteler`) — opsiyonel `hide_empty_channel_sheets: true` ile 0 satışlı kanal sekmeleri gizlenebilir
  - `Kontrol_ve_Ham_Veri` (elenen iptaller, kurtarılan SKU'lar, portföy filtre logları ve filtreli temiz veri tablosu)
  - `Gecmis_2026`, `Gecmis_2025`, `Gecmis_2024` (yıllık aylık marka & kanal bazlı `Adet`, `Net Ciro`, `KDV Dahil Ciro` ve `KDV Dahil OSF` özetleri)
- **Outlook Web & Desktop Uyumlu `.eml` Taslağı:** `base64` + `CRLF` (RFC 5322) kodlamasıyla Türkçe karakter ve `₺` sembolü bozulmaz; `X-Unsent: 1` başlığı sayesinde gönderime hazır açılır. Kompakt kanal özeti, 1P/3P/D2C dağılım barı, Marka DoD (%) ve **Top 10 SKU** (`KAMPANYA ALTI` rozetli) içerir.
- **Sistem Sağlık Kontrolü (`doctor`):** `python _sistem/cli.py doctor` komutuyla `config.json` şeması, SQLite durumu ve SRP kataloğu tek seferde doğrulanır.
- **İdempotent SQLite Hafıza:** Aynı gün raporu defalarca çalıştırılsa bile mükerrer kayıt oluşmaz.

---

## Kurulum (3 Adım)

1. **Python 3.9+** kurulu olduğundan emin olun (`Add Python to PATH` işaretli).
2. **`_sistem/config.example.json`** dosyasını **`_sistem/config.json`** olarak kopyalayıp kendi kanal, marka, e-posta ve satıcı kurallarınızı girin.
3. *(Opsiyonel)* SRP karşılaştırması için referans dosyanızı **`_sistem/Referans/`** klasörüne bırakın (`Sayfa1` üzerinde `SKU`, `ÜRETİCİ KODU`, `MARKA`, `reg/kamp`, `ONLINE TESKF` kolonlarını otomatik okur).

## Günlük Kullanım

1. Ham Entegra ve Qlik `.xlsx` dosyalarını **`Ham\`** klasörüne bırakın.
2. **`Gunluk Rapor Olustur.bat`** dosyasına çift tıklayın.
3. Açılan klasördeki `.eml` taslağını Yeni Outlook'ta açıp gönderin *(veya `.html` dosyasını tarayıcıdan kopyalayıp Outlook Web'e yapıştırın)*.

## Gizlilik & Güvenlik

Bu repo **yalnızca kaynak kod ve boş yapılandırma şablonu** içerir. Tüm ham Excel raporları, üretilen çıktılar, SQLite veritabanı, SRP referans dosyaları ve gerçek `config.json` dosyası `.gitignore` ile repo dışında tutulur.
