# -*- coding: utf-8 -*-
"""
2024 ve 2025 Sanal Account Excel dosyalarinin 'Account Bazli' sekmesini okuyup
aylik (marka x kanal) bazda SQLite monthly_history tablosuna aktaran modul.
"""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Tuple

from xlsx_engine import read_xlsx_rows, tr_fold

# Account Bazli sekmesindeki 33 sutunluk sabit kanal bloklari
CHANNEL_BLOCKS_BY_HEADER = {
    "amazon": ("Amazon_Account", "Amazon"),
    "teknosa": ("Teknosa", "Teknosa"),
    "mm": ("MediaMarkt", "MediaMarkt"),
    "vatan": ("Vatan", "Vatan"),
    "hb": ("HB_1P_Retail", "Hepsiburada (1P)"),
    "marketplace": ("Marketplace_3P", "Marketplace (3P)"),
    "trendyol": ("Trendyol", "Trendyol"),
    "d&r": ("D_R", "D&R"),
    "vakko": ("Vakko", "Vakko"),
    "mi magaza": ("Mi_Magaza", "Mi Mağaza"),
    "anker tr": ("Anker_TR", "Anker TR"),
}

BRAND_NORM = {
    "acefast": "Acefast",
    "case 4u": "Case 4U",
    "case4u": "Case 4U",
    "earfun": "EarFun",
    "ezviz": "Ezviz",
    "elari": "Elari",
    "choetech": "Choetech",
    "yaber": "Yaber",
    "solix": "Solix",
    "tcl": "TCL",
    "plaud": "Plaud",
    "lipower": "Lipower",
    "urevo": "Urevo",
    "beans view": "BeansView",
    "beansview": "BeansView",
    "anker": "Anker",
}


def _to_float(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    try:
        return float(str(val).strip().replace(",", "."))
    except ValueError:
        return 0.0


def _normalize_brand(raw_brand: str, category: str, product_name: str) -> str:
    bf = tr_fold(raw_brand)
    cf = tr_fold(category)
    pf = tr_fold(product_name)
    # Anker icindeki Solix / PPS / PowerHouse urunlerini Solix olarak ayir (2026 uyumu)
    if bf == "anker" and (cf == "pps" or "solix" in pf or "powerhouse" in pf or "tasinabilir guc" in pf):
        return "Solix"
    if bf in BRAND_NORM:
        return BRAND_NORM[bf]
    return raw_brand.strip() or "Diğer"


def import_sanal_account_history(
    xlsx_path: Path,
    year: int,
    db,
    vat_rate: float = 0.20,
) -> Dict[str, Any]:
    rows = read_xlsx_rows(str(xlsx_path), "Account Bazlı")
    if len(rows) < 4:
        return {"year": year, "rows_read": 0, "records": 0, "qty": 0.0, "net": 0.0}

    r1 = rows[0][1]
    channels: List[Tuple[int, str, str]] = []
    for c_idx in sorted(r1.keys()):
        if c_idx < 8 or c_idx > 290:
            continue
        hf = tr_fold(r1[c_idx])
        if hf in CHANNEL_BLOCKS_BY_HEADER:
            ck, cl = CHANNEL_BLOCKS_BY_HEADER[hf]
            channels.append((c_idx, ck, cl))

    agg: Dict[Tuple[int, str, str, str], List[float]] = defaultdict(lambda: [0.0, 0.0])
    rows_read = 0
    for rnum, rd in rows[3:]:
        raw_brand = str(rd.get(3, "")).strip()
        if not raw_brand or tr_fold(raw_brand) in ("x", "marka", "toplam"):
            continue
        category = str(rd.get(4, "")).strip()
        pname = str(rd.get(6, "")).strip()
        brand = _normalize_brand(raw_brand, category, pname)
        rows_read += 1

        for c_start, ch_key, ch_label in channels:
            for m_idx in range(12):
                month = m_idx + 1
                q = _to_float(rd.get(c_start + m_idx, 0))
                net = _to_float(rd.get(c_start + 18 + m_idx, 0))
                if q != 0.0 or net != 0.0:
                    k = (month, brand, ch_key, ch_label)
                    agg[k][0] += q
                    agg[k][1] += net

    records: List[Dict[str, Any]] = []
    tot_q = 0.0
    tot_n = 0.0
    for (month, brand, ch_key, ch_label), (q, net) in sorted(agg.items()):
        tot_q += q
        tot_n += net
        records.append({
            "year": year,
            "month": month,
            "brand": brand,
            "channel_key": ch_key,
            "channel_label": ch_label,
            "qty": round(q, 2),
            "net_sales": round(net, 2),
            "gross_sales": round(net * (1.0 + vat_rate), 2),
            "source_file": xlsx_path.name,
        })

    db.replace_monthly_history(year, records)
    return {
        "year": year,
        "channels": len(channels),
        "rows_read": rows_read,
        "records": len(records),
        "qty": round(tot_q, 2),
        "net": round(tot_n, 2),
    }
