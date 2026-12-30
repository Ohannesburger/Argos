# Sürüm Geçmişi (Changelog) — Argos

Format: `MAJOR.MINOR.PATCH`

## v1.5.2 — 2026-12-30
- **`01_Yonetici_Ozeti` Tablo 1 MTD Toplam Düzeltmesi (`report_excel.py`):** Ayın önceki günlerinde satışı olup rapor gününde 0 satış gösteren `Eski_Arsiv_3P` / `Diger_Kanallar` kanalları ile aynı kanalda önceki günlerde satışı bulunan satıcılar Tablo 1'de korunarak Excel `I32` MTD toplam formülünün eksik hesaplaması giderildi.

## v1.5.1 — 2026-12-30
- **`Gunluk Rapor Olustur.bat` Yol Kaçış Düzeltmesi:** `%~dp0` sonundaki `\` karakterinin `wt.exe -d "%~dp0"` içinde `\"` kaçış hatası üretmesi giderildi; `--` ayırıcı ve göreceli `_sistem\run_daily.ps1` yolu kullanıldı.
- **`_sistem/run_daily.ps1` UTF-8 BOM:** Windows PowerShell 5.1'de Türkçe karakterlerin ve kutu çizgilerinin doğru okunması için UTF-8 BOM eklendi.

## v1.5.0 — 2026-12-30
- **Modern PowerShell Çalıştırıcı (`_sistem/run_daily.ps1` + `Gunluk Rapor Olustur.bat`):** Windows Terminal (`wt.exe`) + PowerShell (`pwsh.exe` / `powershell.exe`) üzerinden UTF-8, ANSI renkli ve modern kutulu çalıştırma arayüzüne geçildi.
- **Akıllı Etkileşimli Akış (`cli.py daily --interactive`):**
  1. **Boş `Ham/` Menüsü:** Yeni ham dosya yoksa `[1]` son günü yenile, `[2]` bu ayın tüm raporlarını toplu güncelle, `[0]` çıkış seçenekleri sunulur.
  2. **Eksik Kaynak Onayı:** Yalnızca 1P veya yalnızca 3P verisi varsa 0 satış varsayarak `[D]` Devam / `[I]` İptal sorulur.
  3. **Yeni/Tanımsız 1P SKU Kararı:** Allowlist dışı SKU tespitinde `[E]` Portföye Ekle / `[H]` Hariç Tut (`excluded_skus`) / `[A]` Atla ile `config.json` otomatik güncellenir.
  4. **SRP Eşleşmeyen SKU Hızlı Giriş:** `SRP YOK` çıkan SKU'lar için `SNL...` kodu girilip `sku_aliases` tablosuna kaydedilebilir.
  5. **Rapor Sonu Hızlı Aksiyon Menüsü:** `[M]` Mail taslağını aç, `[E]` Excel'i aç, `[K]` Klasörü aç, `[Enter]` Kapat.

## v1.4.2 — 2026-12-30
- **HeroUI Tasarım Güncellemesi (Excel & Mail):**
  - `xlsx_engine.py` & `report_excel.py`: 59 stil indeksi korunarak HeroUI Zinc/Light paleti (`#18181B` banner, `#F4F4F5` açık tablo başlıkları, `#FFFFFF` KPI kartları, `#E4E4E7` ince ızgara, soft durum/grup dolguları) uygulandı.
  - `report_email.py`: `#F4F4F5` dış zemin, `12px` yuvarlak köşeli kart, üst renk şeritli 4 KPI kartı, pill (`9999px`) rozetler ve ferah tablo tipografisiyle Outlook & Gmail uyumlu HeroUI arayüzüne geçirildi.

## v1.4.1 — 2026-12-28
- **`sku_aliases` Tablosu & Stok Raporu Eşleştirmesi:** SQLite `sku_aliases` tablosu eklendi; `match_srp_with_method()` içinde `SKU` → `Alias` (HB 1P kodu, barkod, üretici kodu) → `Üretici Kodu` → `Model Kodu` (normalize kök) sırasıyla eşleşme sağlanıyor.
- **`Case 4U` SRP Hariç Tutma:** `build_srp_comparison()` varsayılan olarak `Case 4U` satırlarını SRP eşleştirmesinden atlar (`skip_brands=("case 4u", "case4u")`).
- **Global Qlik 1P `excluded_skus` Filtresi:** `config.json` içindeki `qlik_1p_rules.excluded_skus` listesi `_filter_qlik_row()` başında kontrol edilir; portföy dışı SKU'lar tüm raporlardan otomatik hariç tutulur.
- **Test Güncellemesi:** `test_argos.py` içine `sku_aliases` ve `Case 4U` atlama testleri eklendi.

## v1.4.0 — 2026-12-28
- **Yıllık Geçmiş Özet Sekmeleri (`Gecmis_2026`, `Gecmis_2025`, `Gecmis_2024`):** Her günlük Excel raporunun en sonunda varsayılan olarak aylık **Marka** ve **Kanal** bazlı `Adet`, `Net Ciro (KDV H.)`, `KDV Dahil Ciro` ve `KDV Dahil OSF` özetleri ile filtreli detay tablosu üretilir.
- **Canlı 2026 + `monthly_history` Tablosu:** `2024` ve `2025` Sanal Account verileri SQLite `monthly_history` tablosuna `cli.py import-history` komutuyla yüklenir; `2026` sekmesi canlı `daily_sales_lines` üzerinden her yeni günde otomatik güncellenir.

## v1.3.0 — 2026-12-25
- **Günlük Odaklı Sadeleştirme:** Haftalık ve aylık raporlama şimdilik kaldırıldı (`Gunluk Rapor Olustur.bat` tek akış).
- **Formüllü & Filtreli Excel:** Tüm özet, matris, trend, SRP, kanal ve ham veri tablolarında gerçek Excel `SUM`/`IF` formülleri (cached value + `fullCalcOnLoad="1"`), `AutoFilter` ve dinamik satır yüksekliği eklendi.
- **SRP Analiz Özeti:** `04_SRP_Karsilastirma` sekmesine 4 KPI kartı, eşleşme yöntemi (`SKU` / `Üretici Kodu`) ve `AutoFilter` eklendi.
- **Mail Tasarımı & Top 10:** Mail genişliği `740px` oldu; 0-satış kanalları kompakt özet satırına alındı; saf CSS 1P/3P/D2C dağılım barı, Marka tablosuna Pay (%) + Önceki Gün (DoD) ve **Top 10 SKU** (`KAMPANYA ALTI` rozetli) eklendi.
- **Veri Güvenilirliği & Kalite:** Eksik kaynak (Qlik veya Entegra tek taraflı) uyarısı, `cli.py doctor` sağlık kontrolü, `config.json` şema doğrulaması, tek günlük Qlik cache düzeltmesi, eski arşiv `Eski_Arsiv_3P` ayrımı ve `unittest` test paketi eklendi.

## v1.2.1 — 2026-12-25
- Marka ve SKU portföy kuralları yapılandırma tabanlı hale getirildi.
- `VERSION.txt`, `CHANGELOG.md` ve temiz `.gitignore` şablonu eklendi.

## v1.2.0 — 2026-12-25
- `_sistem/Referans/` altında SRP Excel dosyası desteği (`_sistem/srp.py`) eklendi.
- `04_SRP_Karsilastirma` sekmesi eklendi (KDV dahil OSF vs Regular / Kampanya SRP oransal fark).
- Mail özetine `KAMPANYA ALTI` fiyat sapma uyarısı eklendi.
- Tekrarlı başlık sütunlarında ilk sütun önceliği sağlandı.

## v1.1.0 — 2026-12-25
- `Ham/` klasörüne toplu bırakılan çoklu gün dosyalarını satır tarihlerine göre ayrı gün klasörlerine dağıtma ve her gün için ayrı rapor üretme eklendi.
- Haftalık rapor akıllı **Pazartesi – Pazar (ISO takvim haftası)** aralığına geçti.
- `Haftalik Raporlar/` ve `Aylik Raporlar/` ayrı alt klasörlere taşındı.

## v1.0.1 — 2026-12-25
- Outlook Web `.eml` uyumluluğu düzeltildi (`base64` + `CRLF` / `email.policy.SMTP`).

## v1.0.0 — 2026-12-25
- İlk sürüm: Sıfır harici bağımlılıklı OpenXML Excel üreticisi, SQLite kalıcı hafıza, Windows `.bat` çalıştırıcılar ve `X-Unsent: 1` `.eml` taslak üretimi.
