# -*- coding: utf-8 -*-
"""
Argos Gunluk / Haftalik / Aylik E-Ticaret Satis Raporu CLI Orkestratoru.
Klasor yapisi:
  <root>/Ham/                         -> Gelen kutusu (otomatik Ay/Gun/Ham/ icine tasinir)
  <root>/<YYYY-MM AyAdi>/<GG>/Ham/    -> Gunluk ham dosyalar
  <root>/<YYYY-MM AyAdi>/<GG>/        -> Gunluk rapor ciktilari (.xlsx, .eml, .html)
  <root>/<YYYY-MM AyAdi>/             -> Haftalik ve Aylik rapor ciktilari
"""
from __future__ import annotations

import argparse
import calendar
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
from ingest import (
    MONTH_MAP_TR,
    detect_file_dates,
    ingest_raw_folder,
    list_raw_xlsx_files,
    seed_legacy_tracker,
)
from report_email import generate_email_outputs
from report_excel import build_report_data, generate_excel_report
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


def load_config(root_dir: Path) -> Dict[str, Any]:
    cfg_path = root_dir / "_sistem" / "config.json"
    with open(cfg_path, "r", encoding="utf-8") as f:
        return json.load(f)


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
    print("=" * 68 + "\n")


def run_daily(root_dir: Path, date_arg: Optional[str], open_exp: bool) -> int:
    config = load_config(root_dir)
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


def run_weekly(root_dir: Path, end_date_arg: Optional[str], open_exp: bool) -> int:
    config = load_config(root_dir)
    db = SalesDB(root_dir / "_sistem" / "satis_hafiza.sqlite")
    try:
        moved_dates = _move_inbox_files_if_any(root_dir, db, config)
        sync_all_day_ham_folders(root_dir, db, config)

        ref_str = end_date_arg or (moved_dates[-1] if moved_dates else None) or db.get_latest_date(prefer_raw=True)
        if not ref_str:
            print("[HATA] Haftalık rapor için veri bulunamadı.")
            return 1

        # Akilli takvim haftasi: Pazartesi - Pazar (orn. 21-27 Aralik)
        d_ref = dt.date.fromisoformat(ref_str)
        d_start = d_ref - dt.timedelta(days=d_ref.weekday())   # Pazartesi
        d_end = d_start + dt.timedelta(days=6)                 # Pazar
        p_start = d_start - dt.timedelta(days=7)               # Onceki hafta Pazartesi
        p_end = d_start - dt.timedelta(days=1)                 # Onceki hafta Pazar

        month_dir = find_or_create_month_dir(root_dir, d_end.year, d_end.month)
        weekly_dir = month_dir / "Haftalik Raporlar"
        weekly_dir.mkdir(parents=True, exist_ok=True)

        data = build_report_data("weekly", d_start.isoformat(), d_end.isoformat(), p_start.isoformat(), p_end.isoformat(), db, config)
        stem = f"Haftalik_Satis_Raporu_{d_start.isoformat()}_{d_end.isoformat()}"
        xlsx_path = weekly_dir / f"{stem}.xlsx"
        eml_path = weekly_dir / f"{stem}_Mail_Taslak.eml"
        html_path = weekly_dir / f"{stem}_Onizleme.html"

        generate_excel_report(data, xlsx_path)
        generate_email_outputs(data, config, xlsx_path, eml_path, html_path)
        _print_console_summary(data, xlsx_path, eml_path)
        _open_folder_if_requested(weekly_dir, open_exp)
        return 0
    finally:
        db.close()


def run_monthly(root_dir: Path, month_arg: Optional[str], open_exp: bool) -> int:
    config = load_config(root_dir)
    db = SalesDB(root_dir / "_sistem" / "satis_hafiza.sqlite")
    try:
        moved_dates = _move_inbox_files_if_any(root_dir, db, config)
        sync_all_day_ham_folders(root_dir, db, config)

        if month_arg:
            y, mo = [int(x) for x in month_arg.split("-")]
            d_start = dt.date(y, mo, 1)
            max_day = calendar.monthrange(y, mo)[1]
            avail = db.get_available_dates(d_start.isoformat(), dt.date(y, mo, max_day).isoformat())
            d_end = dt.date.fromisoformat(avail[-1]) if avail else dt.date(y, mo, max_day)
        else:
            ref_str = (moved_dates[-1] if moved_dates else None) or db.get_latest_date(prefer_raw=True)
            if not ref_str:
                print("[HATA] Aylık rapor için veri bulunamadı.")
                return 1
            d_end = dt.date.fromisoformat(ref_str)
            d_start = dt.date(d_end.year, d_end.month, 1)

        # Onceki ay ayni donem (MoM kiyaslama)
        if d_start.month == 1:
            py, pm = d_start.year - 1, 12
        else:
            py, pm = d_start.year, d_start.month - 1
        p_max = calendar.monthrange(py, pm)[1]
        p_start = dt.date(py, pm, 1)
        p_end = dt.date(py, pm, min(d_end.day, p_max))

        month_dir = find_or_create_month_dir(root_dir, d_end.year, d_end.month)
        monthly_dir = month_dir / "Aylik Raporlar"
        monthly_dir.mkdir(parents=True, exist_ok=True)

        data = build_report_data("monthly", d_start.isoformat(), d_end.isoformat(), p_start.isoformat(), p_end.isoformat(), db, config)
        stem = f"Aylik_Satis_Raporu_{d_end.year}-{d_end.month:02d}"
        xlsx_path = monthly_dir / f"{stem}.xlsx"
        eml_path = monthly_dir / f"{stem}_Mail_Taslak.eml"
        html_path = monthly_dir / f"{stem}_Onizleme.html"

        generate_excel_report(data, xlsx_path)
        generate_email_outputs(data, config, xlsx_path, eml_path, html_path)
        _print_console_summary(data, xlsx_path, eml_path)
        _open_folder_if_requested(monthly_dir, open_exp)
        return 0
    finally:
        db.close()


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


def main() -> int:
    root_dir = SCRIPT_DIR.parent
    parser = argparse.ArgumentParser(description="Argos E-Ticaret Satış Raporlama Sistemi")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_d = sub.add_parser("daily", help="Günlük rapor oluştur")
    p_d.add_argument("--date", default=None, help="Rapor tarihi (YYYY-MM-DD)")
    p_d.add_argument("--open-explorer", action="store_true")

    p_w = sub.add_parser("weekly", help="Son 7 günlük haftalık rapor oluştur")
    p_w.add_argument("--end-date", default=None, help="Bitiş tarihi (YYYY-MM-DD)")
    p_w.add_argument("--open-explorer", action="store_true")

    p_m = sub.add_parser("monthly", help="Aylık rapor oluştur")
    p_m.add_argument("--month", default=None, help="Ay (YYYY-MM)")
    p_m.add_argument("--open-explorer", action="store_true")

    p_s = sub.add_parser("seed-legacy", help="Eski 2026 Online Satış Aylık Takip.xlsx dosyasından geçmiş yükle")
    p_s.add_argument("xlsx_path", help="Eski takip Excel dosya yolu")
    p_s.add_argument("--year", type=int, default=2026)

    args = parser.parse_args()
    if args.cmd == "daily":
        return run_daily(root_dir, args.date, args.open_explorer)
    if args.cmd == "weekly":
        return run_weekly(root_dir, args.end_date, args.open_explorer)
    if args.cmd == "monthly":
        return run_monthly(root_dir, args.month, args.open_explorer)
    if args.cmd == "seed-legacy":
        return run_seed_legacy(root_dir, args.xlsx_path, args.year)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
