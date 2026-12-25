# Argos — E-Ticaret Satış Raporlama Otomasyonu

![Version](https://img.shields.io/badge/version-v1.2.1-1B365D?style=flat-square)
![Python](https://img.shields.io/badge/python-3.9%2B%20stdlib-2C5282?style=flat-square)
![Dependencies](https://img.shields.io/badge/dependencies-zero-15803D?style=flat-square)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20Linux-475569?style=flat-square)

**Argos**, birden fazla pazaryeri (3P), perakende (1P) ve kendi web sitelerinizden (D2C) indirilen ham Excel sipariş raporlarını **tek tıkla** birleştiren, temizleyen, kalıcı SQLite hafızasında saklayan ve kurumsal **Excel (`.xlsx`) + Outlook Web/Desktop uyumlu Mail Taslağı (`.eml` + `.html`)** üreten **sıfır bağımlılıklı** bir raporlama aracıdır.

> **Yüz gözlü gözlemci:** İptal edilen siparişleri eler, `"Tanımsız."` model kodlarını mağaza ürün kodundan kurtarır, portföy dışı satırları raporlar ve KDV dahil gerçekleşen satış fiyatlarını (OSF) SRP referans dosyasıyla karşılaştırır.

---

## Özellikler

- **Sıfır Harici Paket Bağımlılığı:** `pip`, `pandas`, `openpyxl` veya `xlsxwriter` gerekmez; yalnızca Python standart kütüphanesi (`zipfile`, `xml.etree.ElementTree`, `sqlite3`, `email`, `json`) kullanılır.
- **Tek Tıkla 3 Rapor Modu (Windows `.bat`):**
  - `Gunluk Rapor Olustur.bat` — Günlük özet + çoklu gün (`Ham\` içine toplu bırakılan 2–3 günlük dosyaları otomatik gün gün dağıtır)
  - `Haftalik Rapor Olustur.bat` — Akıllı takvim haftası (**Pazartesi – Pazar**) + önceki haftayla kıyaslama (WoW)
  - `Aylik Rapor Olustur.bat` — Ay içi kümülatif (MTD) + dinamik ay sonu tahmini (MTG) + önceki ay kıyaslama (MoM)
- **Kurumsal 16 Sekmeli Excel Çıktısı:**
  - `01_Yonetici_Ozeti` (4 KPI kartı, 1P / 3P / D2C kanal & satıcı özeti, marka performansı, Top 15 SKU)
  - `02_Marka_Kanal_Matrisi` (Net Ciro ve Adet çapraz matrisi)
  - `03_Aylik_Gunluk_Trend` (Ayın 1'inden son güne günlük trend, MTD ve dinamik MTG)
  - `04_SRP_Karsilastirma` *(Referans SRP dosyası eklendiğinde otomatik açılır)* — KDV dahil OSF vs Regular / Kampanya SRP oransal fark ve `KAMPANYA ALTI` uyarısı
  - Sabit ana kanal sekmeleri (`HB_1P_Retail`, `Hepsiburada_3P`, `Trendyol_3P`, `Amazon_3P`, `N11_3P`, `Pazarama_3P`, `MediaMarkt_3P`, `PttAVM_3P`, `Beymen_3P`, `Idefix_3P`, `D2C_Siteler`)
  - `Kontrol_ve_Ham_Veri` (elenen iptaller, kurtarılan SKU'lar, portföy filtre logları ve temiz veri tablosu)
- **Outlook Web & Desktop Uyumlu `.eml` Taslağı:** `base64` + `CRLF` (RFC 5322) kodlamasıyla Türkçe karakter ve `₺` sembolü bozulmaz; `X-Unsent: 1` başlığı sayesinde gönderime hazır açılır.
- **İdempotent SQLite Hafıza:** Aynı gün raporu defalarca çalıştırılsa bile mükerrer kayıt oluşmaz.

---

## Mimari Akış

```text
  Ham/ (Entegra + Qlik .xlsx)
          │
          ▼  (satır tarihine göre otomatik dağıtım)
  YYYY-MM Ay/GG/Ham/
          │
          ├──► ingest.py       (dosya tanıma, iptal eleme, SKU kurtarma, marka/portföy filtresi)
          ├──► db.py           (SQLite kalıcı hafıza — idempotent upsert)
          ├──► srp.py          (opsiyonel: _sistem/Referans/SRP.xlsx ile KDV dahil sapma)
          │
          ├──► report_excel.py ──► Gunluk / Haftalik / Aylik .xlsx (OpenXML)
          └──► report_email.py ──► Mail Taslak .eml (base64 + CRLF) & Önizleme .html
```

---

## Klasör Yapısı

```text
argos-sanal-iletisim-satis-raporu/
├── Gunluk Rapor Olustur.bat
├── Haftalik Rapor Olustur.bat
├── Aylik Rapor Olustur.bat
├── VERSION.txt
├── CHANGELOG.md
├── Ham/                              # Gelen kutusu (gizli — gitignore)
├── YYYY-MM Ay/                       # Otomatik oluşur (gizli — gitignore)
│   ├── GG/
│   │   ├── Ham/                      # Arşivlenen ham dosyalar
│   │   └── Gunluk_Satis_Raporu_YYYY-MM-DD.{xlsx,eml,html}
│   ├── Haftalik Raporlar/
│   │   └── Haftalik_Satis_Raporu_YYYY-MM-DD_YYYY-MM-DD.{xlsx,eml,html}
│   └── Aylik Raporlar/
│       └── Aylik_Satis_Raporu_YYYY-MM.{xlsx,eml,html}
└── _sistem/
    ├── config.example.json           # Örnek yapılandırma şablonu (commit'li)
    ├── config.json                   # Gerçek ayarlarınız (gizli — gitignore)
    ├── satis_hafiza.sqlite           # Otomatik oluşur (gizli — gitignore)
    ├── Referans/                     # SRP Excel dosyasını buraya bırakın (gizli — gitignore)
    ├── cli.py
    ├── db.py
    ├── ingest.py
    ├── srp.py
    ├── report_excel.py
    ├── report_email.py
    └── xlsx_engine.py
```

---

## Kurulum (3 Adım)

1. **Python 3.9+** kurulu olduğundan emin olun (`Add Python to PATH` işaretli).
2. **`_sistem/config.example.json`** dosyasını **`_sistem/config.json`** olarak kopyalayıp kendi kanal, marka, e-posta ve satıcı kurallarınızı girin.
3. *(Opsiyonel)* SRP karşılaştırması için referans dosyanızı **`_sistem/Referans/`** klasörüne bırakın (`Sayfa1` üzerinde `SKU`, `ÜRETİCİ KODU`, `MARKA`, `reg/kamp`, `ONLINE TESKF` kolonlarını otomatik okur).

## Günlük Kullanım

1. Ham Entegra ve Qlik `.xlsx` dosyalarını **`Ham\`** klasörüne bırakın.
2. **`Gunluk Rapor Olustur.bat`** dosyasına çift tıklayın.
   - Hafta başında birden fazla günün dosyasını aynı anda bırakabilirsiniz; her dosya kendi gün klasörüne taşınır ve her gün için ayrı rapor üretilir.
3. Açılan klasördeki `.eml` taslağını Yeni Outlook'ta açıp gönderin *(veya `.html` dosyasını tarayıcıdan kopyalayıp Outlook Web'e yapıştırın)*.

## Gizlilik & Güvenlik

Bu repo **yalnızca kaynak kod ve boş yapılandırma şablonu** içerir. Tüm ham Excel raporları, üretilen çıktılar, SQLite veritabanı, SRP referans dosyaları ve gerçek `config.json` dosyası `.gitignore` ile repo dışında tutulur.
