# -*- coding: utf-8 -*-
"""
Ham veri tanima, temizleme, yapilandirma tabanli is kurallari motoru ve eski aylik takip seed araci.
Tum marka, satici ve portfoy kurallari _sistem/config.json dosyasindan okunur.
"""
from __future__ import annotations

import calendar
import datetime as dt
import hashlib
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from xlsx_engine import (
    excel_serial_to_date,
    read_xlsx_rows,
    read_xlsx_sheets,
    tr_fold,
)

MONTH_MAP_TR = {
    "ocak": 1,
    "subat": 2,
    "mart": 3,
    "nisan": 4,
    "mayis": 5,
    "haziran": 6,
    "temmuz": 7,
    "agustos": 8,
    "eylul": 9,
    "ekim": 10,
    "kasim": 11,
    "aralik": 12,
}

_DATE_DMY_RE = re.compile(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})")
_DATE_YMD_RE = re.compile(r"(\d{4})[./-](\d{1,2})[./-](\d{1,2})")


def _to_float(val: Any, default: float = 0.0) -> float:
    if val is None or val == "":
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("\u00a0", "").replace("₺", "").replace("TL", "").strip()
    if not s:
        return default
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) <= 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        return float(s)
    except ValueError:
        return default


def _to_int(val: Any, default: int = 0) -> int:
    return int(round(_to_float(val, float(default))))


def _parse_date_value(raw: str) -> Optional[dt.date]:
    s = str(raw or "").strip()
    if not s:
        return None
    try:
        num = float(s.replace(",", "."))
        if 35000 <= num <= 65000:
            return excel_serial_to_date(num)
    except ValueError:
        pass
    m_ymd = _DATE_YMD_RE.search(s)
    if m_ymd:
        y, m, d = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        try:
            return dt.date(y, m, d)
        except ValueError:
            pass
    m_dmy = _DATE_DMY_RE.search(s)
    if m_dmy:
        d, m, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
        if y < 100:
            y += 2000
        try:
            return dt.date(y, m, d)
        except ValueError:
            pass
    return None


def file_signature(paths: Sequence[Path]) -> str:
    h = hashlib.sha256()
    for p in sorted(paths, key=lambda x: x.name.lower()):
        st = p.stat()
        h.update(f"{p.name}:{st.st_size}:{int(st.st_mtime)}|".encode("utf-8"))
    return h.hexdigest()[:20]


def list_raw_xlsx_files(folder: Path) -> List[Path]:
    if not folder.exists():
        return []
    out: List[Path] = []
    for p in sorted(folder.iterdir(), key=lambda x: x.name.lower()):
        if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() == ".xlsx":
            out.append(p)
    return out


def detect_file_kind(path: Path) -> Tuple[str, Dict[str, int]]:
    rows = read_xlsx_rows(str(path), max_rows=3)
    if not rows:
        return "unknown", {}
    hdr_row = rows[0][1]
    headers_folded = {tr_fold(v): c for c, v in hdr_row.items() if v}

    qlik_keys = {"brand name", "sku", "order date", "net sales", "net piece"}
    if len(qlik_keys & set(headers_folded.keys())) >= 4:
        return "qlik", headers_folded

    entegra_keys = {"siparis numarasi", "pazaryeri durumu", "kaynak", "toplam"}
    if len(entegra_keys & set(headers_folded.keys())) >= 3:
        return "entegra", headers_folded

    if "brand name" in headers_folded and "net sales" in headers_folded:
        return "qlik", headers_folded
    if "kaynak" in headers_folded and "adet" in headers_folded and "toplam" in headers_folded:
        return "entegra", headers_folded
    return "unknown", headers_folded


def _build_channel_lookup(config: Dict[str, Any]) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, str]]:
    source_map: Dict[str, Dict[str, Any]] = {}
    d2c_labels: Dict[str, str] = {}
    for ch in config.get("fixed_channels", []):
        for src in ch.get("sources", []):
            source_map[tr_fold(src)] = ch
        for k, v in ch.get("d2c_site_labels", {}).items():
            d2c_labels[tr_fold(k)] = v
    return source_map, d2c_labels


def _detect_seller(path: Path, config: Dict[str, Any]) -> str:
    fn = tr_fold(path.stem)
    seller_cfg = config.get("seller_rules", {})
    for rule in seller_cfg.get("keywords", []):
        if tr_fold(rule["keyword"]) in fn:
            return rule["label"]
    return seller_cfg.get("default_seller", "Ana Mağaza")


def _resolve_entegra_brand(seller: str, raw_brand: str, product_name: str, store_product: str, config: Dict[str, Any]) -> str:
    """Marka eslestirmesi tamamen config.json (brand_rules / brand_aliases) uzerinden yapilir."""
    rb = tr_fold(raw_brand)
    text_all = tr_fold(f"{product_name} {store_product} {raw_brand}")
    seller_f = tr_fold(seller)

    for rule in config.get("entegra_brand_rules", []):
        canonical = rule["brand"]
        if any(tr_fold(k) in seller_f for k in rule.get("seller_keywords", [])):
            return canonical
        if any(tr_fold(k) in text_all for k in rule.get("keywords", [])):
            return canonical
        if rb and rb in {tr_fold(k) for k in rule.get("raw_brands", [])}:
            return canonical

    aliases = config.get("brand_aliases", {})
    if rb in aliases:
        return aliases[rb]
    return raw_brand.strip() if raw_brand.strip() else "Diğer"


def _map_channel(raw_source: str, source_map: Dict[str, Dict[str, Any]], d2c_labels: Dict[str, str], default_seller: str) -> Tuple[str, str, str, str, bool]:
    sf = tr_fold(raw_source)
    ch = source_map.get(sf)
    if ch is not None:
        model = ch["model"]
        ch_key = ch["key"]
        if ch_key == "D2C_Siteler":
            site = d2c_labels.get(sf, raw_source.strip())
            return model, ch_key, site, site, True
        sub_ch = raw_source.strip() or ch["label"]
        return model, ch_key, sub_ch, default_seller, True
    for k, ch_cand in source_map.items():
        if k and (k in sf or sf in k) and sf != "":
            if ch_cand["key"] == "D2C_Siteler":
                site = d2c_labels.get(k, raw_source.strip())
                return ch_cand["model"], ch_cand["key"], site, site, True
            return ch_cand["model"], ch_cand["key"], raw_source.strip(), default_seller, True
    return "3P Pazaryeri", "Diger_Kanallar", raw_source.strip() or "Bilinmeyen", default_seller, False


def _filter_qlik_row(brand_raw: str, sub_cat: str, sku_name: str, sku_id: str, config: Dict[str, Any]) -> Tuple[bool, str, str]:
    """Qlik 1P portfoy filtresi — tamamen config.json kurallariyla calisir."""
    rules = config.get("qlik_1p_rules", {})
    bf = tr_fold(brand_raw)
    scf = tr_fold(sub_cat)
    snf = tr_fold(sku_name)
    sid = (sku_id or "").strip().upper()

    global_excl = {s.strip().upper() for s in rules.get("excluded_skus", []) if str(s).strip()}
    if sid and sid in global_excl:
        return False, f"{brand_raw.strip() or 'Diğer'} (Portföy Dışı)", "global_excluded_sku"

    owned = {tr_fold(k): v for k, v in rules.get("full_owned_brands", {}).items()}
    if bf in owned:
        return True, owned[bf], "full_owned"

    cat_rules = {tr_fold(k): v for k, v in rules.get("category_filtered_brands", {}).items()}
    if bf in cat_rules:
        cr = cat_rules[bf]
        canon = cr.get("canonical_brand", brand_raw.strip())
        if sid in {s.upper() for s in cr.get("deny_skus", [])}:
            return False, canon, "deny_sku"
        if sid in {s.upper() for s in cr.get("allow_skus", [])}:
            return True, canon, "allow_sku"
        if scf in {tr_fold(x) for x in cr.get("sub_categories", [])}:
            return True, canon, "category_match"
        if any(tr_fold(k) in scf for k in cr.get("sub_category_keywords", [])):
            return True, canon, "sub_category_kw_match"
        if any(tr_fold(k) in snf for k in cr.get("keywords", [])):
            return True, canon, "keyword_match"
        return False, f"{canon} (Filtre Dışı)", "category_excluded"

    allow_rules = {tr_fold(k): v for k, v in rules.get("sku_allowlist_brands", {}).items()}
    if bf in allow_rules:
        ar = allow_rules[bf]
        canon = ar.get("canonical_brand", brand_raw.strip())
        if sid in {s.upper() for s in ar.get("allow_skus", [])}:
            return True, canon, "allowlist_match"
        if sid in {s.upper() for s in ar.get("known_excluded_skus", [])}:
            return False, f"{canon} (Portföy Dışı)", "known_excluded"
        return False, f"{canon} (Tanımsız SKU)", "unlisted_sku"

    return False, brand_raw.strip() or "Diğer", "brand_not_in_portfolio"


def parse_qlik_file(path: Path, config: Dict[str, Any]) -> Tuple[Dict[str, List[Dict[str, Any]]], Dict[str, List[Dict[str, Any]]], int]:
    _, hdr = detect_file_kind(path)
    rows = read_xlsx_rows(str(path))
    if len(rows) <= 1:
        return {}, {}, 0

    c_cat = hdr.get("sub category")
    c_brand = hdr.get("brand name")
    c_sku = hdr.get("sku")
    c_skuid = hdr.get("sku id")
    c_date = hdr.get("order date")
    c_sales = hdr.get("net sales")
    c_piece = hdr.get("net piece")
    c_cart = hdr.get("add to cart")
    c_list = hdr.get("add to my list")
    vat_rate = float(config.get("qlik_1p_rules", {}).get("default_vat_rate", 0.20))

    by_date_lines: Dict[str, List[Dict[str, Any]]] = {}
    by_date_audits: Dict[str, List[Dict[str, Any]]] = {}
    filtered_stats: Dict[Tuple[str, str], List[Any]] = {}
    unlisted_skus: Dict[Tuple[str, str, str], str] = {}
    dates_seen = set()

    for _, rd in rows[1:]:
        d_obj = _parse_date_value(rd.get(c_date, "") if c_date else "")
        if not d_obj:
            continue
        ds = d_obj.isoformat()
        dates_seen.add(d_obj)

        sub_cat = rd.get(c_cat, "").strip() if c_cat else ""
        brand_raw = rd.get(c_brand, "").strip() if c_brand else ""
        sku_name = rd.get(c_sku, "").strip() if c_sku else ""
        sku_id = rd.get(c_skuid, "").strip() if c_skuid else ""
        net_sales = _to_float(rd.get(c_sales, 0) if c_sales else 0)
        net_piece = _to_float(rd.get(c_piece, 0) if c_piece else 0)
        add_cart = _to_int(rd.get(c_cart, 0) if c_cart else 0)
        add_list = _to_int(rd.get(c_list, 0) if c_list else 0)

        keep, norm_brand, reason = _filter_qlik_row(brand_raw, sub_cat, sku_name, sku_id, config)
        if not keep:
            key = (ds, f"{norm_brand} ({reason})")
            filtered_stats.setdefault(key, [0, 0.0])
            filtered_stats[key][0] += 1
            filtered_stats[key][1] += net_sales
            if reason == "unlisted_sku":
                unlisted_skus[(ds, brand_raw, sku_id)] = sku_name[:70]
            continue

        gross_sales = net_sales * (1.0 + vat_rate)
        is_ret = 1 if (net_piece < 0 or net_sales < 0) else 0
        line = {
            "report_date": ds,
            "model_group": "1P Retail",
            "channel_key": "HB_1P_Retail",
            "sub_channel": "Hepsiburada Retail (1P)",
            "seller": "Hepsiburada (1P)",
            "brand": norm_brand,
            "category": sub_cat,
            "sku": sku_id or sku_name[:24],
            "product_name": sku_name,
            "order_no": "",
            "qty": net_piece,
            "net_sales": round(net_sales, 4),
            "gross_sales": round(gross_sales, 4),
            "add_to_cart": add_cart,
            "add_to_list": add_list,
            "is_return": is_ret,
            "source_type": "raw_qlik",
            "source_file": path.name,
        }
        by_date_lines.setdefault(ds, []).append(line)
        if is_ret:
            by_date_audits.setdefault(ds, []).append({
                "report_date": ds,
                "event_type": "qlik_return",
                "detail": f"{norm_brand} | {sku_id} | {sku_name[:60]}",
                "row_count": int(abs(net_piece)) if net_piece else 1,
                "net_amount": round(net_sales, 2),
            })

    for d_obj in dates_seen:
        ds = d_obj.isoformat()
        by_date_audits.setdefault(ds, []).append({
            "report_date": ds,
            "event_type": "qlik_file",
            "detail": path.name,
            "row_count": len(by_date_lines.get(ds, [])),
            "net_amount": round(sum(x["net_sales"] for x in by_date_lines.get(ds, [])), 2),
        })
        by_date_lines.setdefault(ds, [])

    for (ds, label), (cnt, amt) in filtered_stats.items():
        by_date_audits.setdefault(ds, []).append({
            "report_date": ds,
            "event_type": "qlik_filtered",
            "detail": f"Portföy dışı elendi: {label}",
            "row_count": cnt,
            "net_amount": round(amt, 2),
        })

    for (ds, br, sid), sname in unlisted_skus.items():
        by_date_audits.setdefault(ds, []).append({
            "report_date": ds,
            "event_type": "qlik_new_sku",
            "detail": f"config.json allowlist dışında yeni SKU ({br}): {sid} - {sname}",
            "row_count": 1,
            "net_amount": 0.0,
        })

    span = (max(dates_seen) - min(dates_seen)).days + 1 if dates_seen else 0
    return by_date_lines, by_date_audits, span


def parse_entegra_file(path: Path, config: Dict[str, Any]) -> Tuple[Dict[str, List[Dict[str, Any]]], Dict[str, List[Dict[str, Any]]]]:
    _, hdr = detect_file_kind(path)
    rows = read_xlsx_rows(str(path))
    if len(rows) <= 1:
        return {}, {}

    source_map, d2c_labels = _build_channel_lookup(config)
    seller_default = _detect_seller(path, config)

    c_date = hdr.get("tarih")
    c_order = hdr.get("siparis numarasi")
    c_status = hdr.get("pazaryeri durumu")
    c_model = hdr.get("model no")
    c_pname = hdr.get("urun ismi")
    c_scode = hdr.get("magaza urun kodu")
    c_sname = hdr.get("magaza urunu")
    c_kdv = hdr.get("kdv")
    c_qty = hdr.get("adet")
    c_price = hdr.get("fiyat")
    c_total = hdr.get("toplam")
    c_tax = hdr.get("vergi")
    c_gross = hdr.get("siparis detay fiyat")
    c_barcode = hdr.get("barkod")
    c_source = hdr.get("kaynak")
    c_brand = hdr.get("marka")

    by_date_lines: Dict[str, List[Dict[str, Any]]] = {}
    by_date_audits: Dict[str, List[Dict[str, Any]]] = {}
    cancelled: Dict[str, List[Any]] = {}
    recovered: Dict[str, int] = {}
    unknown_ch: Dict[Tuple[str, str], List[Any]] = {}
    dates_seen = set()

    for _, rd in rows[1:]:
        d_obj = _parse_date_value(rd.get(c_date, "") if c_date else "")
        if not d_obj:
            continue
        ds = d_obj.isoformat()
        dates_seen.add(ds)

        status_f = tr_fold(rd.get(c_status, "") if c_status else "")
        net_val = _to_float(rd.get(c_total, 0) if c_total else 0)
        qty_val = _to_float(rd.get(c_qty, 0) if c_qty else 0)
        if net_val == 0 and c_price and qty_val:
            net_val = _to_float(rd.get(c_price, 0)) * qty_val

        if status_f in ("iptal edildi", "iptal", "cancelled", "canceled"):
            cancelled.setdefault(ds, [0, 0.0])
            cancelled[ds][0] += 1
            cancelled[ds][1] += net_val
            continue

        kdv_pct = _to_float(rd.get(c_kdv, 20) if c_kdv else 20, 20.0)
        gross_val = _to_float(rd.get(c_gross, 0) if c_gross else 0)
        if gross_val == 0:
            tax_val = _to_float(rd.get(c_tax, 0) if c_tax else 0)
            gross_val = (net_val + tax_val) if tax_val > 0 else net_val * (1.0 + (kdv_pct / 100.0))

        model_no = rd.get(c_model, "").strip() if c_model else ""
        store_code = rd.get(c_scode, "").strip() if c_scode else ""
        barcode = rd.get(c_barcode, "").strip() if c_barcode else ""
        pname = rd.get(c_pname, "").strip() if c_pname else ""
        sname = rd.get(c_sname, "").strip() if c_sname else ""

        if not model_no or "tanimsiz" in tr_fold(model_no):
            sku = store_code or barcode or "TANIMSIZ_SKU"
            recovered[ds] = recovered.get(ds, 0) + 1
        else:
            sku = model_no

        disp_name = sname if (not pname or "tanimsiz" in tr_fold(pname)) else pname
        raw_brand = rd.get(c_brand, "").strip() if c_brand else ""
        brand = _resolve_entegra_brand(seller_default, raw_brand, pname, sname, config)

        raw_src = rd.get(c_source, "").strip() if c_source else ""
        model_group, ch_key, sub_ch, seller_label, is_known = _map_channel(raw_src, source_map, d2c_labels, seller_default)
        if not is_known:
            uk = (ds, raw_src or "boş")
            unknown_ch.setdefault(uk, [0, 0.0])
            unknown_ch[uk][0] += 1
            unknown_ch[uk][1] += net_val

        by_date_lines.setdefault(ds, []).append({
            "report_date": ds,
            "model_group": model_group,
            "channel_key": ch_key,
            "sub_channel": sub_ch,
            "seller": seller_label,
            "brand": brand,
            "category": "",
            "sku": sku,
            "product_name": disp_name,
            "order_no": rd.get(c_order, "").strip() if c_order else "",
            "qty": qty_val,
            "net_sales": round(net_val, 4),
            "gross_sales": round(gross_val, 4),
            "add_to_cart": 0,
            "add_to_list": 0,
            "is_return": 1 if (qty_val < 0 or net_val < 0) else 0,
            "source_type": "raw_entegra",
            "source_file": path.name,
        })

    for ds in dates_seen:
        by_date_audits.setdefault(ds, []).append({
            "report_date": ds,
            "event_type": "entegra_file",
            "detail": f"{path.name} -> {seller_default}",
            "row_count": len(by_date_lines.get(ds, [])),
            "net_amount": round(sum(x["net_sales"] for x in by_date_lines.get(ds, [])), 2),
        })
        by_date_lines.setdefault(ds, [])

    for ds, (cnt, amt) in cancelled.items():
        by_date_audits.setdefault(ds, []).append({
            "report_date": ds,
            "event_type": "cancelled_order",
            "detail": f"{path.name} ({seller_default}) - İptal Edildi satırları elendi",
            "row_count": cnt,
            "net_amount": round(amt, 2),
        })

    for ds, cnt in recovered.items():
        by_date_audits.setdefault(ds, []).append({
            "report_date": ds,
            "event_type": "recovered_sku",
            "detail": f"{path.name} ({seller_default}) - 'Tanımsız.' Model No yerine Mağaza Ürün Kodu kullanıldı",
            "row_count": cnt,
            "net_amount": 0.0,
        })

    for (ds, src), (cnt, amt) in unknown_ch.items():
        by_date_audits.setdefault(ds, []).append({
            "report_date": ds,
            "event_type": "unknown_channel",
            "detail": f"Sabit listede olmayan yeni Entegra kaynağı: '{src}' -> Diger_Kanallar sekmesine alındı",
            "row_count": cnt,
            "net_amount": round(amt, 2),
        })

    return by_date_lines, by_date_audits


def ingest_raw_folder(folder: Path, db, config: Dict[str, Any], force: bool = False) -> Dict[str, Any]:
    files = list_raw_xlsx_files(folder)
    if not files:
        return {"files": 0, "qlik_dates": [], "entegra_dates": [], "skipped": True}

    qlik_files: List[Path] = []
    entegra_files: List[Path] = []
    for p in files:
        kind, _ = detect_file_kind(p)
        if kind == "qlik":
            qlik_files.append(p)
        elif kind == "entegra":
            entegra_files.append(p)

    qlik_sig = file_signature(qlik_files) if qlik_files else ""
    entegra_sig = file_signature(entegra_files) if entegra_files else ""

    qlik_chosen_lines: Dict[str, Tuple[int, List[Dict[str, Any]], List[Dict[str, Any]]]] = {}
    for p in qlik_files:
        by_d_lines, by_d_audits, span = parse_qlik_file(p, config)
        for ds, lines in by_d_lines.items():
            audits = by_d_audits.get(ds, [])
            prev = qlik_chosen_lines.get(ds)
            if prev is None or span < prev[0] or (span == prev[0] and len(lines) >= len(prev[1])):
                qlik_chosen_lines[ds] = (span, lines, audits)

    qlik_dates_written: List[str] = []
    for ds, (_, lines, audits) in sorted(qlik_chosen_lines.items()):
        if not force and db.get_batch_sig(ds, "raw_qlik") == qlik_sig:
            continue
        db.replace_qlik_day(ds, lines, audits, source_sig=qlik_sig)
        qlik_dates_written.append(ds)

    entegra_merged_lines: Dict[str, List[Dict[str, Any]]] = {}
    entegra_merged_audits: Dict[str, List[Dict[str, Any]]] = {}
    for p in entegra_files:
        by_d_lines, by_d_audits = parse_entegra_file(p, config)
        for ds, lines in by_d_lines.items():
            entegra_merged_lines.setdefault(ds, []).extend(lines)
        for ds, audits in by_d_audits.items():
            entegra_merged_audits.setdefault(ds, []).extend(audits)

    entegra_dates_written: List[str] = []
    for ds in sorted(set(entegra_merged_lines.keys()) | set(entegra_merged_audits.keys())):
        if not force and db.get_batch_sig(ds, "raw_entegra") == entegra_sig:
            continue
        db.replace_entegra_day(
            ds,
            entegra_merged_lines.get(ds, []),
            entegra_merged_audits.get(ds, []),
            source_sig=entegra_sig,
        )
        entegra_dates_written.append(ds)

    return {
        "files": len(qlik_files) + len(entegra_files),
        "qlik_files": len(qlik_files),
        "entegra_files": len(entegra_files),
        "qlik_dates": sorted(qlik_chosen_lines.keys()),
        "qlik_written": qlik_dates_written,
        "entegra_dates": sorted(entegra_merged_lines.keys()),
        "entegra_written": entegra_dates_written,
        "skipped": False,
    }


def detect_file_dates(path: Path) -> Tuple[str, List[dt.date]]:
    kind, hdr = detect_file_kind(path)
    if kind == "unknown":
        return "unknown", []
    rows = read_xlsx_rows(str(path))
    date_col = hdr.get("tarih") if kind == "entegra" else hdr.get("order date")
    dates = set()
    for _, rd in rows[1:]:
        d = _parse_date_value(rd.get(date_col, "") if date_col else "")
        if d:
            dates.add(d)
    return kind, sorted(dates)


def seed_legacy_tracker(xlsx_path: Path, db, year: int = 2026) -> Dict[str, Any]:
    sheets = read_xlsx_sheets(str(xlsx_path))
    parsed_lines: List[Dict[str, Any]] = []
    sheets_read = 0

    for sh_name, state in sheets:
        if state == "hidden":
            continue
        nf = tr_fold(sh_name)
        if "aylik ozet" in nf:
            continue
        matched_month: Optional[int] = None
        brand_prefix = ""
        for m_name, m_num in MONTH_MAP_TR.items():
            if nf.endswith(" " + m_name):
                matched_month = m_num
                brand_prefix = sh_name[: -(len(m_name) + 1)].strip()
                break
        if matched_month is None:
            continue

        brand = brand_prefix.strip()
        max_day = calendar.monthrange(year, matched_month)[1]
        rows = read_xlsx_rows(str(xlsx_path), sheet_name=sh_name, max_rows=40)
        sheets_read += 1

        for rnum, rd in rows:
            if rnum < 3 or rnum > 33:
                continue
            day = rnum - 2
            if day > max_day:
                continue
            ds = dt.date(year, matched_month, day).isoformat()
            mp_qty = _to_float(rd.get(2, 0))
            mp_net = _to_float(rd.get(3, 0))
            mp_gross = _to_float(rd.get(4, 0)) or (mp_net * 1.20)
            rt_qty = _to_float(rd.get(5, 0))
            rt_net = _to_float(rd.get(6, 0))
            rt_gross = _to_float(rd.get(7, 0)) or (rt_net * 1.20)

            if mp_qty != 0 or mp_net != 0:
                parsed_lines.append({
                    "report_date": ds,
                    "model_group": "3P Pazaryeri",
                    "channel_key": "Eski_Arsiv_3P",
                    "sub_channel": "Eski Takip (3P+D2C Toplam)",
                    "seller": "Eski Takip Arşivi",
                    "brand": brand,
                    "category": "",
                    "sku": f"LEGACY-3P-{brand}",
                    "product_name": f"{brand} (Eski Aylık Takip 3P+D2C)",
                    "order_no": "",
                    "qty": mp_qty,
                    "net_sales": round(mp_net, 4),
                    "gross_sales": round(mp_gross, 4),
                    "add_to_cart": 0,
                    "add_to_list": 0,
                    "is_return": 0,
                    "source_type": "legacy_tracker",
                    "source_file": xlsx_path.name,
                })
            if rt_qty != 0 or rt_net != 0:
                parsed_lines.append({
                    "report_date": ds,
                    "model_group": "1P Retail",
                    "channel_key": "HB_1P_Retail",
                    "sub_channel": "Hepsiburada Retail (1P)",
                    "seller": "Hepsiburada (1P)",
                    "brand": brand,
                    "category": "",
                    "sku": f"LEGACY-1P-{brand}",
                    "product_name": f"{brand} (Eski Aylık Takip 1P)",
                    "order_no": "",
                    "qty": rt_qty,
                    "net_sales": round(rt_net, 4),
                    "gross_sales": round(rt_gross, 4),
                    "add_to_cart": 0,
                    "add_to_list": 0,
                    "is_return": 0,
                    "source_type": "legacy_tracker",
                    "source_file": xlsx_path.name,
                })

    inserted, skipped = db.upsert_legacy_lines(parsed_lines)
    return {"sheets_read": sheets_read, "parsed": len(parsed_lines), "inserted": inserted, "skipped": skipped}
