# -*- coding: utf-8 -*-
"""
Argos Gunluk E-Ticaret Satis Raporu CLI Orkestratoru.
Klasor yapisi:
  <root>/Ham/                         -> Gelen kutusu (otomatik Ay/Gun/Ham/ icine tasinir)
  <root>/<YYYY-MM AyAdi>/<GG>/Ham/    -> Gunluk ham dosyalar
  <root>/<YYYY-MM AyAdi>/<GG>/        -> Gunluk rapor ciktilari (.xlsx, .eml, .html)
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from db import SalesDB
from history_import import import_sanal_account_history
from ingest import (
    MONTH_MAP_TR,
    detect_file_dates,
    ingest_raw_folder,
    list_raw_xlsx_files,
    seed_legacy_tracker,
)
from report_email import generate_email_outputs
from report_excel import build_report_data, generate_excel_report
from srp import find_srp_file, load_srp_catalog
from xlsx_engine import tr_fold

MONTH_FOLDER_TR = {
    1: "Ocak",
    2: "Subat",
    3: "Mart",
    4: "Nisan",
    5: "Mayis",
    6: "Haziran",
    7: "Temmuz",
    8: "Agustos",
    9: "Eylul",
    10: "Ekim",
    11: "Kasim",
    12: "Aralik",
}


class ConfigError(RuntimeError):
    """Yapilandirma dosyasi eksik veya gecersiz oldugunda firlatilir."""


def validate_config(config: Dict[str, Any]) -> Tuple[List[str], List[str]]:
    """config.json semasini dogrular; (errors, warnings) dondurur."""
    errors: List[str] = []
    warnings: List[str] = []

    for req_key in ("fixed_channels", "core_active_brands", "qlik_1p_rules"):
        if req_key not in config:
            errors.append(f"Zorunlu anahtar eksik: '{req_key}'")

    if "fixed_channels" in config and not isinstance(config["fixed_channels"], list):
        errors.append("'fixed_channels' bir liste olmalidir.")

    if "entegra_brand_rules" not in config:
        warnings.append("'entegra_brand_rules' tanimli degil; Entegra marka eslestirmesi yalnizca 'brand_aliases' ile yapilacak.")

    qlik = config.get("qlik_1p_rules", {})
    if isinstance(qlik, dict):
        for legacy_key in ("ezviz_allow_skus", "ezviz_known_excluded_skus"):
            if legacy_key in qlik:
                warnings.append(
                    f"Eski sema anahtari tespit edildi ('qlik_1p_rules.{legacy_key}'). "
                    f"Guncel semada 'sku_allowlist_brands' kullanilmalidir."
                )
        if not any(k in qlik for k in ("full_owned_brands", "category_filtered_brands", "sku_allowlist_brands")):
            warnings.append(
                "'qlik_1p_rules' icinde marka portfoy kurallari ('full_owned_brands', "
                "'category_filtered_brands', 'sku_allowlist_brands') bos gorunuyor."
            )
    else:
        errors.append("'qlik_1p_rules' bir nesne (dict) olmalidir.")

    return errors, warnings


def load_config(root_dir: Path) -> Dict[str, Any]:
    cfg_path = root_dir / "_sistem" / "config.json"
    if not cfg_path.is_file():
        raise ConfigError(
            f"[HATA] Yapilandirma dosyasi bulunamadi: {cfg_path}\n"
            f"Cozum: '_sistem/config.example.json' dosyasini '_sistem/config.json' olarak kopyalayip "
            f"kendi marka, kanal ve e-posta ayarlarinizi girin."
        )
    try:
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
    except json.JSONDecodeError as exc:
        raise ConfigError(f"[HATA] config.json gecerli bir JSON degil ({exc}).") from exc

    errors, warnings = validate_config(cfg)
    for w in warnings:
        print(f"[UYARI] {w}")
    if errors:
        raise ConfigError("[HATA] config.json sema dogrulamasi basarisiz:\n  - " + "\n  - ".join(errors))
    return cfg


def find_or_create_month_dir(root_dir: Path, year: int, month: int) -> Path:
    """
    Mevcut 'Aralık', '2026-12 Aralik', '12' gibi bir ay klasoru varsa onu kullanir;
    yoksa 'YYYY-MM AyAdi' klasorunu olusturur.
    """
    month_ascii = MONTH_FOLDER_TR[month].lower()
    m_two = f"{month:02d}"
    for p in root_dir.iterdir():
        if not p.is_dir():
            continue
        if p.name.startswith("_") or tr_fold(p.name) == "ham":
            continue
        nf = tr_fold(p.name)
        if nf == f"{year}-{m_two} {month_ascii}" or nf == month_ascii or nf == m_two or nf == str(month):
            return p
        if re.match(rf"^{year}[-_ ]?{m_two}\b", nf):
            return p
    target = root_dir / f"{year}-{m_two} {MONTH_FOLDER_TR[month]}"
    target.mkdir(parents=True, exist_ok=True)
    return target


def find_or_create_day_dir(month_dir: Path, day: int) -> Path:
    d_two = f"{day:02d}"
    for p in month_dir.iterdir():
        if not p.is_dir():
            continue
        if p.name in (d_two, str(day)):
            return p
    target = month_dir / d_two
    target.mkdir(parents=True, exist_ok=True)
    return target


def _parse_month_dir(name: str, default_year: int) -> Optional[Tuple[int, int]]:
    nf = tr_fold(name)
    m = re.match(r"^(\d{4})[-_ ](\d{1,2})\b", nf)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return y, mo
    for m_name, m_num in MONTH_MAP_TR.items():
        if m_name in nf:
            ym = re.search(r"(20\d{2})", nf)
            y = int(ym.group(1)) if ym else default_year
            return y, m_num
    if nf.isdigit() and 1 <= int(nf) <= 12:
        return default_year, int(nf)
    return None


def _move_inbox_files_if_any(root_dir: Path, db: SalesDB, config: Dict[str, Any]) -> List[str]:
    """
    Ana dizindeki Ham/ klasorunde bulunan HER dosyayi kendi icindeki satis tarihine gore
    ilgili <Ay>/<Gun>/Ham/ altina tasir ve dokunulan tum tek gunluk tarihleri dondurur.
    Cok gunlu (MTD) Qlik dosyalari en son gunun Ham/ klasorune tasinir, icindeki tum gunler DB'ye yazilir.
    """
    inbox = root_dir / "Ham"
    inbox.mkdir(parents=True, exist_ok=True)
    files = list_raw_xlsx_files(inbox)
    if not files:
        return []

    print(f"[BİLGİ] Ham/ gelen kutusunda {len(files)} dosya bulundu. Tarihlere göre dağıtılıyor...")
    touched_day_dirs: Dict[dt.date, Path] = {}
    daily_target_dates: List[dt.date] = []
    unrecognized: List[str] = []

    for src in files:
        kind, dates = detect_file_dates(src)
        if kind == "unknown" or not dates:
            unrecognized.append(src.name)
            continue

        # Dosyanin gidecegi hedef gun: icindeki en son tarih
        dest_date = max(dates)
        # Cok gunlu dosya (orn. 1-27 Aralik Qlik) sadece en son gunu degil tum gunleri DB'ye yazar;
        # ancak "yeni gunluk rapor uretilecek gunler" listesine tek gunluk dosyalarin gunlerini ekle.
        if len(dates) <= 2:
            for d in dates:
                if d not in daily_target_dates:
                    daily_target_dates.append(d)
        elif dest_date not in daily_target_dates:
            daily_target_dates.append(dest_date)

        month_dir = find_or_create_month_dir(root_dir, dest_date.year, dest_date.month)
        day_dir = find_or_create_day_dir(month_dir, dest_date.day)
        dest_ham = day_dir / "Ham"
        dest_ham.mkdir(parents=True, exist_ok=True)

        dst = dest_ham / src.name
        if dst.exists():
            dst.unlink()
        shutil.move(str(src), str(dst))
        print(f"  Taşındı: Ham/{src.name} -> {month_dir.name}/{day_dir.name}/Ham/{src.name} ({kind}, {len(dates)} gün)")
        touched_day_dirs[dest_date] = dest_ham

    if unrecognized:
        print(f"[UYARI] Tanınmayan veya tarihsiz dosyalar Ham/ içinde bırakıldı: {', '.join(unrecognized)}")

    # Cok gunlu MTD dosyalari ONCE, tek gunluk dosyalar SONRA islensin (boylece gunluk dosyalar her zaman kazanir)
    for d_key in sorted(touched_day_dirs.keys()):
        ham_dir = touched_day_dirs[d_key]
        res = ingest_raw_folder(ham_dir, db, config, force=True)
        print(
            f"[BİLGİ] İşlendi ({d_key.isoformat()}): Qlik ({res.get('qlik_files', 0)} dosya, {len(res.get('qlik_written', []))} gün), "
            f"Entegra ({res.get('entegra_files', 0)} dosya, {len(res.get('entegra_written', []))} gün)"
        )

    return [d.isoformat() for d in sorted(set(daily_target_dates))]


def sync_all_day_ham_folders(root_dir: Path, db: SalesDB, config: Dict[str, Any]) -> int:
    """
    Tum <Ay>/<Gun>/Ham/ klasorlerini tarar; yeni veya degismis ham dosyalari veritabanina isler.
    """
    default_year = dt.date.today().year
    synced = 0
    for mp in sorted(root_dir.iterdir(), key=lambda x: x.name.lower()):
        if not mp.is_dir() or mp.name.startswith("_") or tr_fold(mp.name) == "ham":
            continue
        if _parse_month_dir(mp.name, default_year) is None:
            continue
        for dp in sorted(mp.iterdir(), key=lambda x: x.name.lower()):
            if not dp.is_dir() or not dp.name.isdigit():
                continue
            # Kullanici dosyalari dogrudan Gun/Ham veya Gun/ altina atabilir
            ham_dir = dp / "Ham"
            if ham_dir.is_dir() and list_raw_xlsx_files(ham_dir):
                res = ingest_raw_folder(ham_dir, db, config, force=False)
                if not res.get("skipped") and (res.get("qlik_written") or res.get("entegra_written")):
                    synced += 1
                    print(f"[SENKRON] {mp.name}/{dp.name}/Ham işlendi ({res['files']} dosya).")
    return synced


def _open_folder_if_requested(folder: Path, enabled: bool) -> None:
    if enabled and os.name == "nt":
        try:
            os.startfile(str(folder))  # type: ignore[attr-defined]
        except Exception:
            pass


def _print_console_summary(data: Dict[str, Any], xlsx_path: Path, eml_path: Path) -> None:
    def tl(v: float) -> str:
        return f"₺{v:,.0f}".replace(",", ".")

    print("\n" + "=" * 68)
    print(f"  {data['mode_tr'].upper()} SATIŞ RAPORU HAZIR  ({data['period_label']})")
    print("=" * 68)
    print(f"  Toplam Net Ciro (KDV H.) : {tl(data['tot_net'])}  ({data['tot_qty']:,.0f} adet)")
    print(f"  Toplam Ciro (KDV Dahil)  : {tl(data['tot_gross'])}")
    print(f"  1P Retail (HB 1P)        : {tl(data['net_1p'])}  (%{data['share_1p']*100:.1f} | {data['qty_1p']:,.0f} adet)")
    print(f"  3P Pazaryeri             : {tl(data['net_3p'])}  ({data['qty_3p']:,.0f} adet)")
    print(f"  D2C Web Siteleri         : {tl(data['net_d2c'])}  ({data['qty_d2c']:,.0f} adet)")
    print(f"  {data['month_label']} MTD / MTG : {tl(data['mtd_net'])} / {tl(data['mtg_net'])}")
    print("-" * 68)
    print(f"  Excel       : {xlsx_path}")
    print(f"  Mail Taslak : {eml_path}")
    for msg in data.get("missing_sources", []):
        print(f"  [UYARI]     : {msg}")
    print("=" * 68 + "\n")


def run_daily(root_dir: Path, date_arg: Optional[str], open_exp: bool) -> int:
    try:
        config = load_config(root_dir)
    except ConfigError as exc:
        print(str(exc))
        return 1
    db = SalesDB(root_dir / "_sistem" / "satis_hafiza.sqlite")
    try:
        moved_dates = _move_inbox_files_if_any(root_dir, db, config)
        sync_all_day_ham_folders(root_dir, db, config)

        if date_arg:
            target_list = [date_arg]
        elif moved_dates:
            target_list = moved_dates
        else:
            latest = db.get_latest_date(prefer_raw=True)
            target_list = [latest] if latest else []

        if not target_list:
            print("[HATA] Raporlanacak veri bulunamadı. Ham Excel dosyalarını 'Ham/' klasörüne veya 'Ay/Gün/Ham/' içine bırakın.")
            return 1

        last_day_dir: Optional[Path] = None
        for target_str in target_list:
            d_end = dt.date.fromisoformat(target_str)
            d_prev = d_end - dt.timedelta(days=1)
            month_dir = find_or_create_month_dir(root_dir, d_end.year, d_end.month)
            day_dir = find_or_create_day_dir(month_dir, d_end.day)
            (day_dir / "Ham").mkdir(parents=True, exist_ok=True)

            data = build_report_data("daily", d_end.isoformat(), d_end.isoformat(), d_prev.isoformat(), d_prev.isoformat(), db, config)
            stem = f"Gunluk_Satis_Raporu_{d_end.isoformat()}"
            xlsx_path = day_dir / f"{stem}.xlsx"
            eml_path = day_dir / f"{stem}_Mail_Taslak.eml"
            html_path = day_dir / f"{stem}_Onizleme.html"

            generate_excel_report(data, xlsx_path)
            generate_email_outputs(data, config, xlsx_path, eml_path, html_path)
            _print_console_summary(data, xlsx_path, eml_path)
            last_day_dir = day_dir

        if last_day_dir is not None:
            _open_folder_if_requested(last_day_dir, open_exp)
        return 0
    finally:
        db.close()


def run_doctor(root_dir: Path) -> int:
    print("\n=== ARGOS SİSTEM SAĞLIK KONTROLÜ (DOCTOR) ===")
    print(f"Python Sürümü : {sys.version.split()[0]}")
    print(f"Kök Dizin     : {root_dir}")
    ok = True

    # 1. Config
    cfg_path = root_dir / "_sistem" / "config.json"
    if not cfg_path.is_file():
        print(f"[EKSİK] config.json bulunamadı: {cfg_path}")
        print("        Çözüm: '_sistem/config.example.json' dosyasını '_sistem/config.json' olarak kopyalayın.")
        ok = False
    else:
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            errs, warns = validate_config(cfg)
            if errs:
                ok = False
                for e in errs:
                    print(f"[HATA] config.json: {e}")
            else:
                print(f"[OK] config.json şeması geçerli (Başlık: {cfg.get('report_title_prefix', 'Argos')})")
            for w in warns:
                print(f"[UYARI] config.json: {w}")
        except Exception as exc:
            ok = False
            print(f"[HATA] config.json okunamadı: {exc}")

    # 2. SQLite
    db_path = root_dir / "_sistem" / "satis_hafiza.sqlite"
    if not db_path.is_file():
        print(f"[BİLGİ] Veritabanı henüz oluşturulmamış ({db_path}); ilk raporda otomatik kurulacak.")
    else:
        db = SalesDB(db_path)
        try:
            row = db.conn.execute("SELECT COUNT(*), MIN(report_date), MAX(report_date) FROM daily_sales_lines").fetchone()
            latest_raw = db.get_latest_date(prefer_raw=True)
            print(f"[OK] SQLite: {row[0]} satır | Tarih aralığı: {row[1]} .. {row[2]} | Son ham veri: {latest_raw or '-'}")
        finally:
            db.close()

    # 3. SRP Referans
    srp_path = find_srp_file(root_dir)
    if srp_path is None:
        print("[BİLGİ] _sistem/Referans/ altında SRP dosyası bulunamadı (opsiyonel).")
    else:
        cat = load_srp_catalog(srp_path)
        print(f"[OK] SRP Referans: {srp_path.name} ({len(cat.get('by_sku', {}))} SKU)")

    # 4. Ham/ Gelen Kutusu
    inbox_files = list_raw_xlsx_files(root_dir / "Ham")
    print(f"[BİLGİ] Ham/ gelen kutusu: {len(inbox_files)} bekleyen .xlsx dosyası")
    print("============================================\n")
    return 0 if ok else 1


def run_seed_legacy(root_dir: Path, xlsx_arg: str, year: int) -> int:
    xlsx_path = Path(xlsx_arg)
    if not xlsx_path.exists():
        print(f"[HATA] Dosya bulunamadı: {xlsx_path}")
        return 1
    db = SalesDB(root_dir / "_sistem" / "satis_hafiza.sqlite")
    try:
        res = seed_legacy_tracker(xlsx_path, db, year=year)
        print(
            f"[SEED TAMAMLANDI] Sekme: {res['sheets_read']} | Okunan: {res['parsed']} | "
            f"Eklenen: {res['inserted']} | Atlanan (ham veri korundu): {res['skipped']}"
        )
        return 0
    finally:
        db.close()


def run_import_history(root_dir: Path, xlsx_arg: str, year: int) -> int:
    xlsx_path = Path(xlsx_arg)
    if not xlsx_path.exists():
        print(f"[HATA] Dosya bulunamadı: {xlsx_path}")
        return 1
    db = SalesDB(root_dir / "_sistem" / "satis_hafiza.sqlite")
    try:
        res = import_sanal_account_history(xlsx_path, year, db)
        print(
            f"[GEÇMİŞ YÜKLENDİ] Yıl: {res['year']} | Kanal: {res['channels']} | "
            f"SKU Satır: {res['rows_read']} | Aylık Kayıt: {res['records']} | "
            f"Toplam Adet: {res['qty']:,.0f} | Net Ciro: ₺{res['net']:,.0f}"
        )
        return 0
    finally:
        db.close()


def main() -> int:
    root_dir = SCRIPT_DIR.parent
    parser = argparse.ArgumentParser(description="Argos E-Ticaret Satış Raporlama Sistemi")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_d = sub.add_parser("daily", help="Günlük rapor oluştur")
    p_d.add_argument("--date", default=None, help="Rapor tarihi (YYYY-MM-DD)")
    p_d.add_argument("--open-explorer", action="store_true")

    sub.add_parser("doctor", help="Sistem, config, SQLite ve SRP sağlık kontrolü")

    p_s = sub.add_parser("seed-legacy", help="Eski 2026 Online Satış Aylık Takip.xlsx dosyasından geçmiş yükle")
    p_s.add_argument("xlsx_path", help="Eski takip Excel dosya yolu")
    p_s.add_argument("--year", type=int, default=2026)

    p_h = sub.add_parser("import-history", help="2024/2025 Sanal Account dosyasından aylık geçmişi yükle")
    p_h.add_argument("xlsx_path", help="Sanal Account Excel dosya yolu")
    p_h.add_argument("--year", type=int, required=True)

    args = parser.parse_args()
    if args.cmd == "daily":
        return run_daily(root_dir, args.date, args.open_explorer)
    if args.cmd == "doctor":
        return run_doctor(root_dir)
    if args.cmd == "seed-legacy":
        return run_seed_legacy(root_dir, args.xlsx_path, args.year)
    if args.cmd == "import-history":
        return run_import_history(root_dir, args.xlsx_path, args.year)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
