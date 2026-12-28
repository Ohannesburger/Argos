# -*- coding: utf-8 -*-
"""
SRP - Tum Markalar.xlsx (Sayfa1) okuyucu ve KDV Dahil OSF vs Regular/Kampanya karsilastirma motoru.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from xlsx_engine import read_xlsx_rows, tr_fold

DEFAULT_SRP_NAME = "SRP - Tüm Markalar.xlsx"


def _to_float(val: Any) -> Optional[float]:
    if val is None or val == "":
        return None
    try:
        v = float(str(val).strip().replace(",", "."))
        return v if v > 0 else None
    except ValueError:
        return None


def find_srp_file(root_dir: Path) -> Optional[Path]:
    ref_dir = root_dir / "_sistem" / "Referans"
    if not ref_dir.is_dir():
        return None
    exact = ref_dir / DEFAULT_SRP_NAME
    if exact.is_file():
        return exact
    for p in sorted(ref_dir.iterdir(), key=lambda x: x.name.lower()):
        if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() == ".xlsx" and "srp" in tr_fold(p.name):
            return p
    return None


def load_srp_catalog(srp_path: Optional[Path]) -> Dict[str, Any]:
    """
    SRP katalogunu dondurur:
    {
      'path': Path | None,
      'by_sku': {SKU_UPPER: entry},
      'by_mfg': [(mfg_upper, entry), ...],  # uzun kod once (cakisma azaltmak icin)
      'entries': [entry, ...]
    }
    entry: {sku, mfg, brand, category, name, regular_srp, campaign_srp}
    """
    if srp_path is None or not srp_path.is_file():
        return {"path": None, "by_sku": {}, "by_mfg": [], "entries": []}

    rows = read_xlsx_rows(str(srp_path), "Sayfa1")
    if len(rows) <= 1:
        return {"path": srp_path, "by_sku": {}, "by_mfg": [], "entries": []}

    hdr_row = rows[0][1]
    hdr: Dict[str, int] = {}
    for c, v in sorted(hdr_row.items()):
        if v:
            hdr.setdefault(tr_fold(v), c)
    c_sku = hdr.get("sku", 1)
    c_mfg = hdr.get("uretici kodu", 2)
    c_brand = hdr.get("marka", 3)
    c_cat = hdr.get("kategori", 4)
    c_name = hdr.get("urun", 5)
    c_rk = hdr.get("reg/kamp", 10)
    c_onl = hdr.get("online teskf", 13)

    by_sku: Dict[str, Dict[str, Any]] = {}
    for _, rd in rows[1:]:
        sku = str(rd.get(c_sku, "")).strip()
        if not sku:
            continue
        price = _to_float(rd.get(c_onl))
        if price is None:
            continue
        key = sku.upper()
        entry = by_sku.setdefault(
            key,
            {
                "sku": sku,
                "mfg": str(rd.get(c_mfg, "")).strip(),
                "brand": str(rd.get(c_brand, "")).strip(),
                "category": str(rd.get(c_cat, "")).strip(),
                "name": str(rd.get(c_name, "")).strip(),
                "regular_srp": None,
                "campaign_srp": None,
            },
        )
        rk = tr_fold(rd.get(c_rk, ""))
        if "kamp" in rk:
            entry["campaign_srp"] = price
        else:
            entry["regular_srp"] = price

    # Uretici kodu fallback listesi (en az 4 karakterli, uzun -> kisa)
    by_mfg: List[Tuple[str, Dict[str, Any]]] = []
    seen_mfg = set()
    for ent in by_sku.values():
        mfg = ent["mfg"].strip().upper()
        if len(mfg) >= 4 and mfg not in seen_mfg and not mfg.startswith("#"):
            seen_mfg.add(mfg)
            by_mfg.append((mfg, ent))
    by_mfg.sort(key=lambda x: -len(x[0]))

    return {
        "path": srp_path,
        "by_sku": by_sku,
        "by_mfg": by_mfg,
        "entries": list(by_sku.values()),
    }


def _model_root(mfg_u: str) -> str:
    """Bolge/fis soneki (orn. AS220311 -> AS220, A1720311 -> A1720) atilmis model koku."""
    m = (mfg_u or "").strip().upper()
    if len(m) >= 7 and m[-3:].isdigit():
        root = m[:-3]
        if len(root) >= 4:
            return root
    return ""


def match_srp_with_method(
    catalog: Dict[str, Any],
    sku: str,
    product_name: str,
    brand: str = "",
    sku_aliases: Optional[Dict[str, str]] = None,
) -> Tuple[Optional[Dict[str, Any]], str]:
    by_sku = catalog.get("by_sku", {})
    if not by_sku:
        return None, ""

    sku_u = (sku or "").strip().upper()
    if sku_u in by_sku:
        return by_sku[sku_u], "SKU"

    # 1.5. Manuel / otomatik sku_aliases tablosu (orn. HBCV0000I7UGPD -> SNL010110047)
    if sku_aliases and sku_u in sku_aliases:
        target = sku_aliases[sku_u].strip().upper()
        if target in by_sku:
            return by_sku[target], "Alias"

    # 2. Tam uretici kodu ile eslestirme (Qlik HBCV... urunlerinde isimde A1723311 / 27G64 / DP2C gibi kodlar gecer)
    hay = tr_fold(f"{sku} {product_name}")
    bf = tr_fold(brand)
    for mfg_u, ent in catalog.get("by_mfg", []):
        if bf and tr_fold(ent.get("brand", "")) and tr_fold(ent.get("brand", "")) != bf:
            continue
        mf = tr_fold(mfg_u)
        if re.search(rf"(?<![a-z0-9]){re.escape(mf)}(?![a-z0-9])", hay):
            return ent, "Üretici Kodu"

    # 3. Normalize model koku fallback (orn. AS220311 -> AS220, yalnizca tekil aday varsa)
    root_hits: Dict[str, Dict[str, Any]] = {}
    for mfg_u, ent in catalog.get("by_mfg", []):
        if bf and tr_fold(ent.get("brand", "")) and tr_fold(ent.get("brand", "")) != bf:
            continue
        root = _model_root(mfg_u)
        if not root:
            continue
        rf = tr_fold(root)
        if re.search(rf"(?<![a-z0-9]){re.escape(rf)}(?![a-z0-9])", hay):
            root_hits[ent["sku"]] = ent
    if len(root_hits) == 1:
        return next(iter(root_hits.values())), "Model Kodu"

    return None, ""


def match_srp_entry(catalog: Dict[str, Any], sku: str, product_name: str, brand: str = "") -> Optional[Dict[str, Any]]:
    ent, _ = match_srp_with_method(catalog, sku, product_name, brand)
    return ent


def build_srp_comparison(
    period_lines: List[Dict[str, Any]],
    catalog: Dict[str, Any],
    ch_meta: Dict[str, Any],
    sku_aliases: Optional[Dict[str, str]] = None,
    skip_brands: Tuple[str, ...] = ("case 4u", "case4u"),
) -> List[Dict[str, Any]]:
    """
    Sadece KDV Dahil tutarlar uzerinden SKU x Kanal bazli Regular ve Kampanya SRP oransal fark tablosu uretir.
    """
    if not catalog.get("by_sku"):
        return []

    skip_set = {tr_fold(b) for b in skip_brands}
    agg: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
    for x in period_lines:
        if x["qty"] == 0:
            continue
        if tr_fold(x["brand"]) in skip_set:
            continue
        k = (x["brand"], x["channel_key"], x["seller"], x["sku"])
        rec = agg.setdefault(
            k,
            {
                "brand": x["brand"],
                "channel_key": x["channel_key"],
                "channel_label": ch_meta.get(x["channel_key"], {}).get("label", x["channel_key"]),
                "seller": x["seller"],
                "sku": x["sku"],
                "product_name": x["product_name"],
                "qty": 0.0,
                "gross_sales": 0.0,
            },
        )
        rec["qty"] += x["qty"]
        rec["gross_sales"] += x["gross_sales"]

    out: List[Dict[str, Any]] = []
    for rec in agg.values():
        if rec["qty"] <= 0 or rec["gross_sales"] <= 0:
            continue
        osf_gross = rec["gross_sales"] / rec["qty"]
        ent, method = match_srp_with_method(
            catalog, rec["sku"], rec["product_name"], rec["brand"], sku_aliases=sku_aliases
        )
        reg_srp = ent["regular_srp"] if ent else None
        camp_srp = ent["campaign_srp"] if ent else None
        reg_pct = ((osf_gross - reg_srp) / reg_srp) if reg_srp else None
        camp_pct = ((osf_gross - camp_srp) / camp_srp) if camp_srp else None

        if ent is None:
            status = "SRP YOK"
        elif camp_pct is not None and camp_pct < -0.02:
            status = "KAMPANYA ALTI"
        elif reg_pct is not None and reg_pct < -0.02:
            status = "KAMPANYA BANDINDA"
        elif reg_pct is not None or camp_pct is not None:
            status = "REGULAR / ÜSTÜ"
        else:
            status = "SRP YOK"

        out.append(
            {
                **rec,
                "osf_gross": osf_gross,
                "srp_sku": ent["sku"] if ent else "",
                "match_method": method if ent else "-",
                "regular_srp": reg_srp,
                "reg_pct": reg_pct,
                "campaign_srp": camp_srp,
                "camp_pct": camp_pct,
                "status": status,
            }
        )

    # Once kampanya alti (en buyuk sapma), sonra ciroya gore sirala
    order = {"KAMPANYA ALTI": 0, "KAMPANYA BANDINDA": 1, "REGULAR / ÜSTÜ": 2, "SRP YOK": 3}
    out.sort(key=lambda r: (order.get(r["status"], 9), r["camp_pct"] if r["camp_pct"] is not None else 999, -r["gross_sales"]))
    return out
