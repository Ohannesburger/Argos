# Sürüm Geçmişi (Changelog) — Argos

Format: `MAJOR.MINOR.PATCH`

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
