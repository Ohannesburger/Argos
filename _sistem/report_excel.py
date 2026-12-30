# -*- coding: utf-8 -*-
"""
Kurumsal cok sekmeli, formullu ve filtreli Excel rapor ureticisi (Gunluk Odak).
Tum sabit ana kanallar satis 0 olsa bile ozet tabloda yer alir; toplamlar ve oranlar gercek Excel formulleriyle yazilir.
"""
from __future__ import annotations

import calendar
import datetime as dt
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from srp import build_srp_comparison, find_srp_file, load_srp_catalog
from xlsx_engine import (
    ST_BADGE_1P,
    ST_BADGE_3P,
    ST_BADGE_D2C,
    ST_DATE,
    ST_DATE_ZEBRA,
    ST_DEFAULT,
    ST_GRP_1P,
    ST_GRP_3P,
    ST_GRP_D2C,
    ST_INFO_BAR,
    ST_INT,
    ST_INT_BOLD,
    ST_INT_MUTED,
    ST_INT_TOTAL,
    ST_INT_ZEBRA,
    ST_KPI_LABEL,
    ST_KPI_SUB,
    ST_KPI_VAL_INT,
    ST_KPI_VAL_PCT,
    ST_KPI_VAL_TL,
    ST_NEG_INT,
    ST_NEG_TEXT,
    ST_NEG_TL,
    ST_OK_TEXT,
    ST_PCT,
    ST_PCT_BOLD,
    ST_PCT_DELTA_NEG,
    ST_PCT_DELTA_POS,
    ST_PCT_DELTA_ZERO,
    ST_PCT_MUTED,
    ST_PCT_TOTAL,
    ST_PCT_ZEBRA,
    ST_SUBTOTAL_INT,
    ST_SUBTOTAL_PCT,
    ST_SUBTOTAL_TEXT,
    ST_SUBTOTAL_TL,
    ST_TEXT,
    ST_TEXT_BOLD,
    ST_TEXT_CENTER,
    ST_TEXT_CENTER_ZEBRA,
    ST_TEXT_MUTED,
    ST_TEXT_TOTAL,
    ST_TEXT_WRAP,
    ST_TEXT_WRAP_ZEBRA,
    ST_TEXT_ZEBRA,
    ST_TH_CENTER,
    ST_TH_LEFT,
    ST_TH_RIGHT,
    ST_TL,
    ST_TL_BOLD,
    ST_TL_MUTED,
    ST_TL_TOTAL,
    ST_TL_ZEBRA,
    ST_WARN_BAR,
    SheetBuilder,
    WorkbookWriter,
    auto_row_height,
    col_letter,
)

MONTH_NAMES_TR = {
    1: "Ocak",
    2: "Şubat",
    3: "Mart",
    4: "Nisan",
    5: "Mayıs",
    6: "Haziran",
    7: "Temmuz",
    8: "Ağustos",
    9: "Eylül",
    10: "Ekim",
    11: "Kasım",
    12: "Aralık",
}

WEEKDAY_TR = ["Pzt", "Sal", "Çar", "Per", "Cum", "Cmt", "Paz"]


def _safe_div(num: float, den: float) -> Optional[float]:
    if not den:
        return None
    return num / den


def _fmt_tl_short(val: float) -> str:
    sign = "-" if val < 0 else ""
    s = f"{abs(val):,.0f}".replace(",", ".")
    return f"{sign}₺{s}"


def _fmt_int_tr(val: float) -> str:
    return f"{val:,.0f}".replace(",", ".")


def _fmt_pct_tr(val: float, signed: bool = False) -> str:
    if signed:
        return f"{val * 100:+.1f}%".replace(".", ",")
    return f"%{val * 100:.1f}".replace(".", ",")


def _active_brands_list(config: Dict[str, Any], period_lines: Sequence[Dict[str, Any]], mtd_lines: Sequence[Dict[str, Any]]) -> List[str]:
    core = list(config.get("core_active_brands", []))
    seen = set(core)
    extras = set()
    for ln in list(period_lines) + list(mtd_lines):
        b = ln["brand"]
        if b not in seen and (ln["qty"] != 0 or ln["net_sales"] != 0):
            extras.add(b)
    return core + sorted(extras)


def build_report_data(
    mode: str,
    start_date: str,
    end_date: str,
    prev_start: str,
    prev_end: str,
    db,
    config: Dict[str, Any],
) -> Dict[str, Any]:
    """Excel ve HTML/EML ureticilerinin ortak kullanacagi tum agregasyonlari hesaplar."""
    d_start = dt.date.fromisoformat(start_date)
    d_end = dt.date.fromisoformat(end_date)
    month_start = dt.date(d_end.year, d_end.month, 1).isoformat()
    days_in_month = calendar.monthrange(d_end.year, d_end.month)[1]
    elapsed_days = d_end.day

    period_lines = db.get_lines(start_date, end_date)
    mtd_lines = db.get_lines(month_start, end_date)
    prev_totals = db.get_totals(prev_start, prev_end)
    prev_brand_nets = db.get_brand_totals(prev_start, prev_end) if hasattr(db, "get_brand_totals") else {}
    audits = db.get_audits(start_date, end_date)

    # Veri tamligi & kaynak kontrolu
    cov = db.get_source_coverage(end_date) if hasattr(db, "get_source_coverage") else {"raw_qlik": 0, "raw_entegra": 0, "legacy_tracker": 0, "batches": {}}
    has_raw_1p = cov["raw_qlik"] > 0 or ("raw_qlik" in cov.get("batches", {}))
    has_raw_3p = cov["raw_entegra"] > 0 or ("raw_entegra" in cov.get("batches", {}))
    has_legacy = cov["legacy_tracker"] > 0
    missing_sources: List[str] = []
    if has_raw_1p and not has_raw_3p and not has_legacy:
        missing_sources.append("Entegra (3P + D2C) ham dosyası bu gün için henüz işlenmedi — rakamlar yalnızca 1P Retail'i içerir.")
    elif has_raw_3p and not has_raw_1p and not has_legacy:
        missing_sources.append("Qlik (HB 1P Retail) ham dosyası bu gün için henüz işlenmedi — rakamlar yalnızca 3P + D2C'yi içerir.")

    if has_raw_1p and has_raw_3p:
        source_summary = "Ham Dosya (Qlik 1P + Entegra 3P/D2C)"
    elif has_raw_1p:
        source_summary = "Ham Dosya (Yalnızca Qlik 1P)"
    elif has_raw_3p:
        source_summary = "Ham Dosya (Yalnızca Entegra 3P/D2C)"
    elif has_legacy:
        source_summary = "Eski Takip Arşivi"
    else:
        source_summary = "Kayıt Yok"

    fixed_channels = config.get("fixed_channels", [])
    ch_meta = {ch["key"]: ch for ch in fixed_channels}
    ch_meta["Eski_Arsiv_3P"] = {"key": "Eski_Arsiv_3P", "label": "Eski Takip Arşivi (3P+D2C)", "short_label": "Arşiv 3P"}
    ch_meta["Diger_Kanallar"] = {"key": "Diger_Kanallar", "label": "Diğer Kanallar", "short_label": "Diğer"}
    brands = _active_brands_list(config, period_lines, mtd_lines)

    # Donem toplamlari
    tot_qty = sum(x["qty"] for x in period_lines)
    tot_net = sum(x["net_sales"] for x in period_lines)
    tot_gross = sum(x["gross_sales"] for x in period_lines)

    p_1p = [x for x in period_lines if x["model_group"] == "1P Retail"]
    p_3p = [x for x in period_lines if x["model_group"] == "3P Pazaryeri"]
    p_d2c = [x for x in period_lines if x["model_group"] == "D2C Online"]

    net_1p = sum(x["net_sales"] for x in p_1p)
    qty_1p = sum(x["qty"] for x in p_1p)
    gross_1p = sum(x["gross_sales"] for x in p_1p)

    net_3p = sum(x["net_sales"] for x in p_3p)
    qty_3p = sum(x["qty"] for x in p_3p)
    gross_3p = sum(x["gross_sales"] for x in p_3p)

    net_d2c = sum(x["net_sales"] for x in p_d2c)
    qty_d2c = sum(x["qty"] for x in p_d2c)
    gross_d2c = sum(x["gross_sales"] for x in p_d2c)

    # MTD toplamlari
    mtd_qty = sum(x["qty"] for x in mtd_lines)
    mtd_net = sum(x["net_sales"] for x in mtd_lines)
    mtd_gross = sum(x["gross_sales"] for x in mtd_lines)
    mtd_1p_net = sum(x["net_sales"] for x in mtd_lines if x["model_group"] == "1P Retail")
    mtd_3p_d2c_net = mtd_net - mtd_1p_net
    mtg_net = (mtd_net / elapsed_days) * days_in_month if elapsed_days > 0 else 0.0
    mtg_qty = (mtd_qty / elapsed_days) * days_in_month if elapsed_days > 0 else 0.0

    # Onceki donem degisim %
    delta_net = _safe_div(tot_net - prev_totals["net_sales"], abs(prev_totals["net_sales"])) if prev_totals["net_sales"] else None

    # Kanal ve satici satirlari (sabit sira, 0 satis olsa bile her zaman gorunur)
    ch_mtd_net: Dict[str, float] = defaultdict(float)
    ch_mtd_site_net: Dict[Tuple[str, str], float] = defaultdict(float)
    for ln in mtd_lines:
        ch_mtd_net[ln["channel_key"]] += ln["net_sales"]
        ch_mtd_site_net[(ln["channel_key"], ln["seller"])] += ln["net_sales"]

    has_other_channel = any(x["channel_key"] == "Diger_Kanallar" for x in mtd_lines) or any(x["channel_key"] == "Diger_Kanallar" for x in period_lines)
    has_legacy_channel = any(x["channel_key"] == "Eski_Arsiv_3P" for x in mtd_lines) or any(x["channel_key"] == "Eski_Arsiv_3P" for x in period_lines)
    channel_rows: List[Dict[str, Any]] = []
    for model_name in ("1P Retail", "3P Pazaryeri", "D2C Online"):
        group_chs = [ch for ch in fixed_channels if ch["model"] == model_name]
        if model_name == "3P Pazaryeri" and has_other_channel:
            group_chs.append({"key": "Diger_Kanallar", "label": "Diğer Kanallar", "model": "3P Pazaryeri", "sheet": "Diger_Kanallar"})
        if model_name == "3P Pazaryeri" and has_legacy_channel:
            group_chs.append({"key": "Eski_Arsiv_3P", "label": "Eski Takip Arşivi (3P+D2C)", "model": "3P Pazaryeri", "sheet": "Eski_Arsiv_3P"})
        for ch in group_chs:
            ck = ch["key"]
            c_lines = [x for x in period_lines if x["channel_key"] == ck]
            if ck == "D2C_Siteler":
                fixed_sites = ch.get("fixed_sites", ["magaza1.example.com", "magaza2.example.com"])
                seen_sites = list(fixed_sites)
                for x in c_lines:
                    if x["seller"] not in seen_sites:
                        seen_sites.append(x["seller"])
                for x in mtd_lines:
                    if x["channel_key"] == ck and x["seller"] not in seen_sites:
                        seen_sites.append(x["seller"])
                for site in seen_sites:
                    slines = [x for x in c_lines if x["seller"] == site]
                    q = sum(x["qty"] for x in slines)
                    n = sum(x["net_sales"] for x in slines)
                    g = sum(x["gross_sales"] for x in slines)
                    channel_rows.append({
                        "model": model_name,
                        "channel_key": ck,
                        "channel_label": ch["label"],
                        "seller": site,
                        "qty": q,
                        "net": n,
                        "gross": g,
                        "share": _safe_div(n, tot_net) or 0.0,
                        "osf": _safe_div(g, q),
                        "mtd_net": ch_mtd_site_net.get((ck, site), 0.0),
                        "is_zero": (q == 0 and n == 0),
                    })
                continue

            mtd_sellers = [s for (k, s), v in ch_mtd_site_net.items() if k == ck and abs(v) > 1e-9]
            if not c_lines and not mtd_sellers:
                channel_rows.append({
                    "model": model_name,
                    "channel_key": ck,
                    "channel_label": ch["label"],
                    "seller": "Hepsiburada (1P)" if model_name == "1P Retail" else "-",
                    "qty": 0.0,
                    "net": 0.0,
                    "gross": 0.0,
                    "share": 0.0,
                    "osf": None,
                    "mtd_net": ch_mtd_net.get(ck, 0.0),
                    "is_zero": True,
                })
                continue

            by_seller: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
            for x in c_lines:
                by_seller[x["seller"]].append(x)
            all_sellers = set(by_seller.keys()) | set(mtd_sellers)
            for seller_name in sorted(
                all_sellers,
                key=lambda s: (-sum(z["net_sales"] for z in by_seller.get(s, [])), -ch_mtd_site_net.get((ck, s), 0.0), s),
            ):
                slines = by_seller.get(seller_name, [])
                q = sum(x["qty"] for x in slines)
                n = sum(x["net_sales"] for x in slines)
                g = sum(x["gross_sales"] for x in slines)
                channel_rows.append({
                    "model": model_name,
                    "channel_key": ck,
                    "channel_label": ch["label"],
                    "seller": seller_name,
                    "qty": q,
                    "net": n,
                    "gross": g,
                    "share": _safe_div(n, tot_net) or 0.0,
                    "osf": _safe_div(g, q),
                    "mtd_net": ch_mtd_site_net.get((ck, seller_name), 0.0),
                    "is_zero": (q == 0 and n == 0),
                })

    # Marka ozeti (1P vs 3P+D2C + MTD + MTG + DoD)
    brand_rows: List[Dict[str, Any]] = []
    for b in brands:
        bl_p = [x for x in period_lines if x["brand"] == b]
        bl_m = [x for x in mtd_lines if x["brand"] == b]

        b_1p_q = sum(x["qty"] for x in bl_p if x["model_group"] == "1P Retail")
        b_1p_n = sum(x["net_sales"] for x in bl_p if x["model_group"] == "1P Retail")
        b_1p_g = sum(x["gross_sales"] for x in bl_p if x["model_group"] == "1P Retail")

        b_3p_q = sum(x["qty"] for x in bl_p if x["model_group"] != "1P Retail")
        b_3p_n = sum(x["net_sales"] for x in bl_p if x["model_group"] != "1P Retail")
        b_3p_g = sum(x["gross_sales"] for x in bl_p if x["model_group"] != "1P Retail")

        b_tot_q = b_1p_q + b_3p_q
        b_tot_n = b_1p_n + b_3p_n
        b_tot_g = b_1p_g + b_3p_g

        b_mtd_1p_n = sum(x["net_sales"] for x in bl_m if x["model_group"] == "1P Retail")
        b_mtd_3p_n = sum(x["net_sales"] for x in bl_m if x["model_group"] != "1P Retail")
        b_mtd_n = b_mtd_1p_n + b_mtd_3p_n
        b_mtd_q = sum(x["qty"] for x in bl_m)
        b_mtg_n = (b_mtd_n / elapsed_days) * days_in_month if elapsed_days > 0 else 0.0

        prev_b_n = prev_brand_nets.get(b, 0.0)
        b_delta = _safe_div(b_tot_n - prev_b_n, abs(prev_b_n)) if prev_b_n else None

        brand_rows.append({
            "brand": b,
            "qty_1p": b_1p_q,
            "net_1p": b_1p_n,
            "gross_1p": b_1p_g,
            "qty_3p": b_3p_q,
            "net_3p": b_3p_n,
            "gross_3p": b_3p_g,
            "qty_tot": b_tot_q,
            "net_tot": b_tot_n,
            "gross_tot": b_tot_g,
            "share": _safe_div(b_tot_n, tot_net) or 0.0,
            "share_1p": _safe_div(b_1p_n, b_tot_n) if b_tot_n > 0 else None,
            "osf": _safe_div(b_tot_g, b_tot_q),
            "prev_net": prev_b_n,
            "delta_net": b_delta,
            "mtd_1p_net": b_mtd_1p_n,
            "mtd_3p_net": b_mtd_3p_n,
            "mtd_net": b_mtd_n,
            "mtd_qty": b_mtd_q,
            "mtg_net": b_mtg_n,
        })
    brand_rows.sort(key=lambda r: (-r["net_tot"], -r["mtd_net"], r["brand"]))

    # SRP (KDV Dahil OSF vs Regular / Kampanya SRP oransal fark)
    ref_root = db.db_path.parent.parent if hasattr(db, "db_path") and db.db_path else Path(__file__).resolve().parent.parent
    srp_path = find_srp_file(ref_root)
    srp_catalog = load_srp_catalog(srp_path)
    sku_aliases = db.get_sku_aliases() if hasattr(db, "get_sku_aliases") else {}
    srp_rows = build_srp_comparison(period_lines, srp_catalog, ch_meta, sku_aliases=sku_aliases) if srp_catalog["by_sku"] else []
    srp_by_key = {(s["brand"], s["channel_key"], s["seller"], s["sku"]): s for s in srp_rows}

    # Top SKU (donem)
    sku_agg: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
    for x in period_lines:
        k = (x["brand"], x["channel_key"], x["seller"], x["sku"])
        if k not in sku_agg:
            srp_hit = srp_by_key.get(k)
            sku_agg[k] = {
                "brand": x["brand"],
                "channel_key": x["channel_key"],
                "channel_label": ch_meta.get(x["channel_key"], {}).get("label", x["channel_key"]),
                "seller": x["seller"],
                "sku": x["sku"],
                "product_name": x["product_name"],
                "qty": 0.0,
                "net": 0.0,
                "gross": 0.0,
                "srp_status": srp_hit["status"] if srp_hit else "",
                "camp_pct": srp_hit["camp_pct"] if srp_hit else None,
            }
        sku_agg[k]["qty"] += x["qty"]
        sku_agg[k]["net"] += x["net_sales"]
        sku_agg[k]["gross"] += x["gross_sales"]
    top_skus = sorted(sku_agg.values(), key=lambda z: -z["net"])

    # Gunluk trend (ayin 1'inden son rapor gunune)
    daily_trend: List[Dict[str, Any]] = []
    by_date_lines: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for ln in mtd_lines:
        by_date_lines[ln["report_date"]].append(ln)

    prev_day_net: Optional[float] = None
    for day_num in range(1, elapsed_days + 1):
        d_cur = dt.date(d_end.year, d_end.month, day_num)
        ds = d_cur.isoformat()
        dl = by_date_lines.get(ds, [])
        dq1 = sum(x["qty"] for x in dl if x["model_group"] == "1P Retail")
        dn1 = sum(x["net_sales"] for x in dl if x["model_group"] == "1P Retail")
        dq3 = sum(x["qty"] for x in dl if x["model_group"] != "1P Retail")
        dn3 = sum(x["net_sales"] for x in dl if x["model_group"] != "1P Retail")
        dqt = dq1 + dq3
        dnt = dn1 + dn3
        dgt = sum(x["gross_sales"] for x in dl)
        chg = _safe_div(dnt - prev_day_net, abs(prev_day_net)) if (prev_day_net is not None and prev_day_net != 0) else None
        brand_nets = {b: sum(x["net_sales"] for x in dl if x["brand"] == b) for b in brands}
        daily_trend.append({
            "date": ds,
            "date_disp": d_cur.strftime("%d.%m.%Y"),
            "weekday": WEEKDAY_TR[d_cur.weekday()],
            "qty_1p": dq1,
            "net_1p": dn1,
            "qty_3p": dq3,
            "net_3p": dn3,
            "qty_tot": dqt,
            "net_tot": dnt,
            "gross_tot": dgt,
            "delta": chg,
            "brand_nets": brand_nets,
        })
        if dnt != 0:
            prev_day_net = dnt

    month_label = f"{MONTH_NAMES_TR[d_end.month]} {d_end.year}"
    mode_tr = "Günlük"
    period_label = d_end.strftime("%d.%m.%Y")
    prev_label = "Önceki Gün"

    # Yillik gecmis veriler (en sonda 3 sayfa: 2026 canli, 2025 & 2024 monthly_history)
    yearly_history: Dict[int, List[Dict[str, Any]]] = {}
    if hasattr(db, "get_yearly_live_monthly"):
        yearly_history[2026] = db.get_yearly_live_monthly(2026)
        for rec in yearly_history[2026]:
            ck = rec["channel_key"]
            rec["channel_label"] = ch_meta.get(ck, {}).get("label", ck)
    if hasattr(db, "get_monthly_history"):
        for yr in (2025, 2024):
            yearly_history[yr] = db.get_monthly_history(yr)

    return {
        "mode": mode,
        "mode_tr": mode_tr,
        "report_title_prefix": config.get("report_title_prefix") or "Argos",
        "hide_empty_channel_sheets": bool(config.get("hide_empty_channel_sheets", False)),
        "period_label": period_label,
        "prev_label": prev_label,
        "month_label": month_label,
        "start_date": start_date,
        "end_date": end_date,
        "prev_start": prev_start,
        "prev_end": prev_end,
        "elapsed_days": elapsed_days,
        "days_in_month": days_in_month,
        "tot_qty": tot_qty,
        "tot_net": tot_net,
        "tot_gross": tot_gross,
        "qty_1p": qty_1p,
        "net_1p": net_1p,
        "gross_1p": gross_1p,
        "qty_3p": qty_3p,
        "net_3p": net_3p,
        "gross_3p": gross_3p,
        "qty_d2c": qty_d2c,
        "net_d2c": net_d2c,
        "gross_d2c": gross_d2c,
        "share_1p": _safe_div(net_1p, tot_net) or 0.0,
        "share_3p_d2c": _safe_div(net_3p + net_d2c, tot_net) or 0.0,
        "prev_totals": prev_totals,
        "delta_net": delta_net,
        "mtd_qty": mtd_qty,
        "mtd_net": mtd_net,
        "mtd_gross": mtd_gross,
        "mtd_1p_net": mtd_1p_net,
        "mtd_3p_d2c_net": mtd_3p_d2c_net,
        "mtg_net": mtg_net,
        "mtg_qty": mtg_qty,
        "channel_rows": channel_rows,
        "brand_rows": brand_rows,
        "brands": brands,
        "top_skus": top_skus,
        "daily_trend": daily_trend,
        "period_lines": period_lines,
        "mtd_lines": mtd_lines,
        "audits": audits,
        "fixed_channels": fixed_channels,
        "has_other_channel": has_other_channel,
        "has_legacy_channel": has_legacy_channel,
        "missing_sources": missing_sources,
        "source_summary": source_summary,
        "srp_rows": srp_rows,
        "srp_file_name": srp_path.name if srp_path else "",
        "yearly_history": yearly_history,
        "generated_sheets": [],
    }


def _write_kpi_card(sh: SheetBuilder, r_top: int, c_start: int, c_end: int, label: str, main_val: Any, val_style: int, sub_text: str) -> None:
    sh.write(r_top, c_start, label, ST_KPI_LABEL)
    sh.merge(r_top, c_start, r_top, c_end, ST_KPI_LABEL)
    sh.write(r_top + 1, c_start, main_val, val_style)
    sh.merge(r_top + 1, c_start, r_top + 1, c_end, val_style)
    sh.write(r_top + 2, c_start, sub_text, ST_KPI_SUB)
    sh.merge(r_top + 2, c_start, r_top + 2, c_end, ST_KPI_SUB)


def _tr_upper(text: str) -> str:
    return str(text).replace("i", "İ").replace("ı", "I").upper()


def _write_exec_summary_sheet(wb: WorkbookWriter, data: Dict[str, Any]) -> None:
    sh = wb.add_sheet("01_Yonetici_Ozeti", freeze_row=0, show_gridlines=False, tab_color="18181B")
    total_cols = 12
    prefix = _tr_upper(data.get("report_title_prefix") or "Argos")
    title = f"{prefix}  |  {data['mode_tr'].upper()} E-TİCARET SATIŞ RAPORU"
    subtitle = (
        f"Dönem: {data['period_label']}   •   Ay İçi Kapsam: {data['month_label']} ({data['elapsed_days']}/{data['days_in_month']} gün)"
        f"   •   Kaynak: {data.get('source_summary', '-')}   •   Oluşturma: {dt.datetime.now().strftime('%d.%m.%Y %H:%M')}"
    )
    r = sh.write_banner(title, subtitle, total_cols)

    # Eksik kaynak uyari bandi
    for msg in data.get("missing_sources", []):
        sh.write(r, 1, f"⚠ VERİ TAMLIK UYARISI: {msg}", ST_WARN_BAR)
        sh.merge(r, 1, r, total_cols, ST_WARN_BAR)
        sh.set_row_height(r, 24)
        r += 1

    # 4 KPI karti (her biri 3 sutun)
    sh.set_row_height(r, 18)
    sh.set_row_height(r + 1, 30)
    sh.set_row_height(r + 2, 19)
    delta_txt = ""
    if data["delta_net"] is not None:
        delta_txt = f"  •  {data['prev_label']}: {_fmt_pct_tr(data['delta_net'], signed=True)}"
    _write_kpi_card(
        sh, r, 1, 3,
        f"{data['mode_tr'].upper()} TOPLAM NET CİRO (KDV HARİÇ)",
        round(data["tot_net"], 2), ST_KPI_VAL_TL,
        f"KDV D.: {_fmt_tl_short(data['tot_gross'])}  •  {_fmt_int_tr(data['tot_qty'])} Adet{delta_txt}",
    )
    _write_kpi_card(
        sh, r, 4, 6,
        "1P RETAIL (HEPSİBURADA 1P)",
        round(data["net_1p"], 2), ST_KPI_VAL_TL,
        f"Pay: {_fmt_pct_tr(data['share_1p'])}  •  {_fmt_int_tr(data['qty_1p'])} Adet",
    )
    _write_kpi_card(
        sh, r, 7, 9,
        "3P PAZARYERİ + D2C ONLİNE",
        round(data["net_3p"] + data["net_d2c"], 2), ST_KPI_VAL_TL,
        f"Pay: {_fmt_pct_tr(data['share_3p_d2c'])}  •  3P: {_fmt_tl_short(data['net_3p'])}  |  D2C: {_fmt_tl_short(data['net_d2c'])}",
    )
    _write_kpi_card(
        sh, r, 10, 12,
        f"{data['month_label'].upper()} MTD  /  AY SONU TAHMİNİ (MTG)",
        round(data["mtd_net"], 2), ST_KPI_VAL_TL,
        f"MTG Tahmin: {_fmt_tl_short(data['mtg_net'])}  ({data['elapsed_days']}/{data['days_in_month']} gün bazlı)",
    )
    r += 4
    sh.set_row_height(r - 1, 10)

    # TABLO 1: KANAL & SATICI (1P / 3P / D2C)
    r = sh.write_section_header(r, "1. KANAL VE SATICI BAZLI SATIŞ ÖZETİ  (1P Retail  /  3P Pazaryeri  /  D2C Online)", 9)
    headers1 = [
        "İş Modeli", "Kanal", "Satıcı / Mağaza", "Adet",
        "Net Ciro (KDV H.)", "Ciro (KDV Dahil)", "Pay (%)", "OSF (KDV D.)", "MTD Net Ciro",
    ]
    sh.write_row(
        r, headers1,
        [ST_TH_CENTER, ST_TH_LEFT, ST_TH_LEFT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT],
        height=24,
    )
    r += 1

    group_defs = [
        ("1P Retail", "1P RETAIL", ST_GRP_1P, ST_BADGE_1P),
        ("3P Pazaryeri", "3P PAZARYERİ KANALLARI", ST_GRP_3P, ST_BADGE_3P),
        ("D2C Online", "D2C ONLİNE (WEB SİTELERİ)", ST_GRP_D2C, ST_BADGE_D2C),
    ]
    # Genel toplam satir numarasini onceden hesapla (Pay formulleri icin)
    grand_tot_row = r + sum(1 + len([x for x in data["channel_rows"] if x["model"] == gk]) + 1 for gk, _, _, _ in group_defs)
    subtotal_rows: List[int] = []

    for g_key, g_title, g_style, badge_style in group_defs:
        sh.write(r, 1, g_title, g_style)
        sh.merge(r, 1, r, 9, g_style)
        sh.set_row_height(r, 19)
        r += 1

        g_rows = [x for x in data["channel_rows"] if x["model"] == g_key]
        g_start = r
        for idx, cr in enumerate(g_rows):
            z = (idx % 2 == 1)
            if cr["is_zero"]:
                st_t, st_i, st_tl, st_p = ST_TEXT_MUTED, ST_INT_MUTED, ST_TL_MUTED, ST_PCT_MUTED
            else:
                st_t = ST_TEXT_ZEBRA if z else ST_TEXT
                st_i = ST_INT_ZEBRA if z else ST_INT
                st_tl = ST_TL_ZEBRA if z else ST_TL
                st_p = ST_PCT_ZEBRA if z else ST_PCT
            osf_cached = round(cr["osf"], 2) if cr["osf"] is not None else "-"
            sh.write_row(
                r,
                [cr["model"], cr["channel_label"], cr["seller"], cr["qty"], round(cr["net"], 2), round(cr["gross"], 2)],
                [badge_style if not cr["is_zero"] else ST_TEXT_MUTED, st_t, st_t, st_i, st_tl, st_tl],
                height=19,
            )
            sh.write_formula(r, 7, f"IF($E${grand_tot_row}=0,0,E{r}/$E${grand_tot_row})", st_p, cached_val=cr["share"])
            sh.write_formula(r, 8, f'IF(D{r}=0,"-",F{r}/D{r})', st_tl if osf_cached != "-" else ST_TEXT_MUTED, cached_val=osf_cached)
            sh.write(r, 9, round(cr["mtd_net"], 2), st_tl)
            r += 1

        g_end = r - 1
        gq = sum(x["qty"] for x in g_rows)
        gn = sum(x["net"] for x in g_rows)
        gg = sum(x["gross"] for x in g_rows)
        gm = sum(x["mtd_net"] for x in g_rows)
        g_share = _safe_div(gn, data["tot_net"]) or 0.0
        g_osf = _safe_div(gg, gq)
        g_osf_cached = round(g_osf, 2) if g_osf is not None else "-"

        sh.write_row(r, ["", f"{g_key} Ara Toplam", ""], [ST_SUBTOTAL_TEXT, ST_SUBTOTAL_TEXT, ST_SUBTOTAL_TEXT], height=20)
        if g_end >= g_start:
            sh.write_formula(r, 4, f"SUM(D{g_start}:D{g_end})", ST_SUBTOTAL_INT, cached_val=gq)
            sh.write_formula(r, 5, f"SUM(E{g_start}:E{g_end})", ST_SUBTOTAL_TL, cached_val=round(gn, 2))
            sh.write_formula(r, 6, f"SUM(F{g_start}:F{g_end})", ST_SUBTOTAL_TL, cached_val=round(gg, 2))
            sh.write_formula(r, 9, f"SUM(I{g_start}:I{g_end})", ST_SUBTOTAL_TL, cached_val=round(gm, 2))
        else:
            sh.write(r, 4, 0, ST_SUBTOTAL_INT)
            sh.write(r, 5, 0, ST_SUBTOTAL_TL)
            sh.write(r, 6, 0, ST_SUBTOTAL_TL)
            sh.write(r, 9, 0, ST_SUBTOTAL_TL)
        sh.write_formula(r, 7, f"IF($E${grand_tot_row}=0,0,E{r}/$E${grand_tot_row})", ST_SUBTOTAL_PCT, cached_val=g_share)
        sh.write_formula(r, 8, f'IF(D{r}=0,"-",F{r}/D{r})', ST_SUBTOTAL_TL if g_osf is not None else ST_SUBTOTAL_TEXT, cached_val=g_osf_cached)
        subtotal_rows.append(r)
        r += 1

    tot_osf = _safe_div(data["tot_gross"], data["tot_qty"])
    tot_osf_cached = round(tot_osf, 2) if tot_osf is not None else "-"
    sh.write_row(r, ["TOPLAM", "GENEL TOPLAM (1P + 3P + D2C)", ""], [ST_TEXT_TOTAL, ST_TEXT_TOTAL, ST_TEXT_TOTAL], height=23)
    for c_idx, c_let, c_st, c_val in (
        (4, "D", ST_INT_TOTAL, data["tot_qty"]),
        (5, "E", ST_TL_TOTAL, round(data["tot_net"], 2)),
        (6, "F", ST_TL_TOTAL, round(data["tot_gross"], 2)),
        (9, "I", ST_TL_TOTAL, round(data["mtd_net"], 2)),
    ):
        expr = "+".join(f"{c_let}{sr}" for sr in subtotal_rows)
        sh.write_formula(r, c_idx, expr, c_st, cached_val=c_val)
    sh.write_formula(r, 7, f"IF(E{r}=0,0,1)", ST_PCT_TOTAL, cached_val=1.0 if data["tot_net"] else 0.0)
    sh.write_formula(r, 8, f'IF(D{r}=0,"-",F{r}/D{r})', ST_TL_TOTAL if tot_osf is not None else ST_TEXT_TOTAL, cached_val=tot_osf_cached)
    r += 2

    # TABLO 2: MARKA PERFORMANSI (1P vs 3P+D2C + MTD + MTG)
    r = sh.write_section_header(r, f"2. MARKA PERFORMANSI  ({data['mode_tr']} 1P / 3P+D2C  •  {data['month_label']} MTD & Dinamik MTG)", 12)
    headers2 = [
        "Marka", "1P Adet", "1P Net Ciro", "3P+D2C Adet", "3P+D2C Net Ciro",
        "Toplam Adet", "Toplam Net Ciro", "KDV Dahil Ciro", "1P Payı (%)",
        "OSF (KDV D.)", "MTD Net Ciro", "MTG Tahmin (Net)",
    ]
    sh.write_row(r, headers2, [ST_TH_LEFT] + [ST_TH_RIGHT] * 11, height=26)
    r += 1

    el = max(data["elapsed_days"], 1)
    dim = data["days_in_month"]
    b_start = r
    for idx, br in enumerate(data["brand_rows"]):
        z = (idx % 2 == 1)
        is_zero = (br["qty_tot"] == 0 and br["net_tot"] == 0 and br["mtd_net"] == 0)
        st_i = ST_INT_MUTED if is_zero else (ST_INT_ZEBRA if z else ST_INT)
        st_tl = ST_TL_MUTED if is_zero else (ST_TL_ZEBRA if z else ST_TL)
        st_p = ST_PCT_MUTED if is_zero else (ST_PCT_ZEBRA if z else ST_PCT)
        sh_1p_val = br["share_1p"] if br["share_1p"] is not None else "-"
        osf_val = round(br["osf"], 2) if br["osf"] is not None else "-"

        sh.write_row(
            r,
            [br["brand"], br["qty_1p"], round(br["net_1p"], 2), br["qty_3p"], round(br["net_3p"], 2)],
            [ST_TEXT_BOLD if not is_zero else ST_TEXT_MUTED, st_i, st_tl, st_i, st_tl],
            height=19,
        )
        sh.write_formula(r, 6, f"B{r}+D{r}", ST_INT_BOLD if not is_zero else ST_INT_MUTED, cached_val=br["qty_tot"])
        sh.write_formula(r, 7, f"C{r}+E{r}", ST_TL_BOLD if not is_zero else ST_TL_MUTED, cached_val=round(br["net_tot"], 2))
        sh.write(r, 8, round(br["gross_tot"], 2), st_tl)
        sh.write_formula(r, 9, f'IF(G{r}=0,"-",C{r}/G{r})', st_p if sh_1p_val != "-" else ST_TEXT_MUTED, cached_val=sh_1p_val)
        sh.write_formula(r, 10, f'IF(F{r}=0,"-",H{r}/F{r})', st_tl if osf_val != "-" else ST_TEXT_MUTED, cached_val=osf_val)
        sh.write(r, 11, round(br["mtd_net"], 2), st_tl)
        sh.write_formula(r, 12, f"IF({el}=0,0,K{r}/{el}*{dim})", st_tl, cached_val=round(br["mtg_net"], 2))
        r += 1
    b_end = r - 1

    br_tot_1p_q = sum(x["qty_1p"] for x in data["brand_rows"])
    br_tot_1p_n = sum(x["net_1p"] for x in data["brand_rows"])
    br_tot_3p_q = sum(x["qty_3p"] for x in data["brand_rows"])
    br_tot_3p_n = sum(x["net_3p"] for x in data["brand_rows"])
    br_tot_q = sum(x["qty_tot"] for x in data["brand_rows"])
    br_tot_n = sum(x["net_tot"] for x in data["brand_rows"])
    br_tot_g = sum(x["gross_tot"] for x in data["brand_rows"])
    br_tot_mtd = sum(x["mtd_net"] for x in data["brand_rows"])
    br_tot_mtg = sum(x["mtg_net"] for x in data["brand_rows"])

    sh.write(r, 1, "GENEL TOPLAM", ST_TEXT_TOTAL)
    sh.set_row_height(r, 23)
    for c_idx, c_st, c_val in (
        (2, ST_INT_TOTAL, br_tot_1p_q),
        (3, ST_TL_TOTAL, round(br_tot_1p_n, 2)),
        (4, ST_INT_TOTAL, br_tot_3p_q),
        (5, ST_TL_TOTAL, round(br_tot_3p_n, 2)),
        (6, ST_INT_TOTAL, br_tot_q),
        (7, ST_TL_TOTAL, round(br_tot_n, 2)),
        (8, ST_TL_TOTAL, round(br_tot_g, 2)),
        (11, ST_TL_TOTAL, round(br_tot_mtd, 2)),
        (12, ST_TL_TOTAL, round(br_tot_mtg, 2)),
    ):
        cl = col_letter(c_idx)
        sh.write_formula(r, c_idx, f"SUM({cl}{b_start}:{cl}{b_end})" if b_end >= b_start else "0", c_st, cached_val=c_val)
    sh.write_formula(r, 9, f'IF(G{r}=0,"-",C{r}/G{r})', ST_PCT_TOTAL, cached_val=_safe_div(br_tot_1p_n, br_tot_n) or 0.0)
    sh.write_formula(r, 10, f'IF(F{r}=0,"-",H{r}/F{r})', ST_TL_TOTAL if br_tot_q else ST_TEXT_TOTAL, cached_val=round(_safe_div(br_tot_g, br_tot_q), 2) if br_tot_q else "-")
    r += 2

    # TABLO 3: TOP 15 SKU
    r = sh.write_section_header(r, "3. GÜNÜN EN ÇOK CİRO YAPAN İLK 15 ÜRÜNÜ (TOP 15 SKU)", 10)
    sh.write_row(
        r,
        ["#", "Marka", "Kanal", "Satıcı / Mağaza", "SKU / Model No", "Ürün Adı", "Adet", "Net Ciro", "KDV Dahil", "OSF (KDV D.)"],
        [ST_TH_CENTER, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT],
        height=23,
    )
    r += 1
    for idx, sk in enumerate(data["top_skus"][:15], start=1):
        z = (idx % 2 == 0)
        st_t = ST_TEXT_ZEBRA if z else ST_TEXT
        st_i = ST_INT_ZEBRA if z else ST_INT
        st_tl = ST_TL_ZEBRA if z else ST_TL
        osf_s = round(_safe_div(sk["gross"], sk["qty"]), 2) if sk["qty"] else "-"
        pname = sk["product_name"][:80]
        sh.write_row(
            r,
            [
                idx, sk["brand"], sk["channel_label"], sk["seller"],
                sk["sku"], pname, sk["qty"],
                round(sk["net"], 2), round(sk["gross"], 2),
            ],
            [ST_TEXT_CENTER_ZEBRA if z else ST_TEXT_CENTER, st_t, st_t, st_t, st_t, ST_TEXT_WRAP_ZEBRA if z else ST_TEXT_WRAP, st_i, st_tl, st_tl],
            height=auto_row_height(pname, 42.0),
        )
        sh.write_formula(r, 10, f'IF(G{r}=0,"-",I{r}/G{r})', st_tl if osf_s != "-" else ST_TEXT_MUTED, cached_val=osf_s)
        r += 1

    r += 1
    sh.write(
        r, 1,
        f"Metodoloji: OSF = KDV Dahil Ciro / Net Adet  •  MTG = (MTD / {el} gün) × {dim} gün  •  Veri Kaynağı: {data.get('source_summary', '-')}",
        ST_INFO_BAR,
    )
    sh.merge(r, 1, r, total_cols, ST_INFO_BAR)
    sh.set_row_height(r, 22)

    sh.set_col_widths({
        1: 15.0, 2: 24.0, 3: 20.0, 4: 18.0, 5: 19.0, 6: 42.0,
        7: 16.0, 8: 16.0, 9: 15.0, 10: 15.0, 11: 17.0, 12: 18.0,
    })


def _write_matrix_sheet(wb: WorkbookWriter, data: Dict[str, Any]) -> None:
    sh = wb.add_sheet("02_Marka_Kanal_Matrisi", freeze_row=5, show_gridlines=False, tab_color="2C5282")
    cols_chs = list(data["fixed_channels"])
    if data["has_other_channel"]:
        cols_chs.append({"key": "Diger_Kanallar", "short_label": "Diğer"})
    if data.get("has_legacy_channel"):
        cols_chs.append({"key": "Eski_Arsiv_3P", "short_label": "Arşiv 3P"})
    total_cols = 1 + len(cols_chs) + 3

    r = sh.write_banner(
        f"MARKA × KANAL ÇAPRAZ MATRİSİ ({data['mode_tr'].upper()})",
        f"Dönem: {data['period_label']}  •  Tüm sabit ana kanallar (0 satış dahil) listelenmiştir.",
        total_cols,
    )

    # Net Ciro Matrisi
    r = sh.write_section_header(r, "1. NET CİRO MATRİSİ (KDV HARİÇ, ₺)", total_cols)
    hdr = ["Marka"] + [ch.get("short_label", ch["key"]) for ch in cols_chs] + ["1P Toplam", "3P+D2C Toplam", "GENEL TOPLAM"]
    hdr_row1 = r
    sh.write_row(r, hdr, [ST_TH_LEFT] + [ST_TH_RIGHT] * (total_cols - 1), height=25)
    r += 1

    cell_net: Dict[Tuple[str, str], float] = defaultdict(float)
    cell_qty: Dict[Tuple[str, str], float] = defaultdict(float)
    for ln in data["period_lines"]:
        cell_net[(ln["brand"], ln["channel_key"])] += ln["net_sales"]
        cell_qty[(ln["brand"], ln["channel_key"])] += ln["qty"]

    ch_1p_cols = [2 + i for i, ch in enumerate(cols_chs) if ch["key"] == "HB_1P_Retail"]
    ch_3p_cols = [2 + i for i, ch in enumerate(cols_chs) if ch["key"] != "HB_1P_Retail"]
    c_1p_tot = 2 + len(cols_chs)
    c_3p_tot = 3 + len(cols_chs)
    c_grand = 4 + len(cols_chs)

    m1_start = r
    for idx, b in enumerate(data["brands"]):
        z = (idx % 2 == 1)
        vals: List[Any] = [b]
        sts = [ST_TEXT_BOLD]
        tot_1p = 0.0
        tot_3p = 0.0
        for ch in cols_chs:
            v = round(cell_net.get((b, ch["key"]), 0.0), 2)
            vals.append(v)
            sts.append(ST_TL_MUTED if v == 0 else (ST_TL_ZEBRA if z else ST_TL))
            if ch["key"] == "HB_1P_Retail":
                tot_1p += v
            else:
                tot_3p += v
        sh.write_row(r, vals, sts, height=19)
        expr_1p = "+".join(f"{col_letter(c)}{r}" for c in ch_1p_cols) if ch_1p_cols else "0"
        expr_3p = f"SUM({col_letter(ch_3p_cols[0])}{r}:{col_letter(ch_3p_cols[-1])}{r})" if ch_3p_cols else "0"
        sh.write_formula(r, c_1p_tot, expr_1p, ST_TL_BOLD if tot_1p else ST_TL_MUTED, cached_val=round(tot_1p, 2))
        sh.write_formula(r, c_3p_tot, expr_3p, ST_TL_BOLD if tot_3p else ST_TL_MUTED, cached_val=round(tot_3p, 2))
        sh.write_formula(r, c_grand, f"{col_letter(c_1p_tot)}{r}+{col_letter(c_3p_tot)}{r}", ST_TL_BOLD if (tot_1p + tot_3p) else ST_TL_MUTED, cached_val=round(tot_1p + tot_3p, 2))
        r += 1
    m1_end = r - 1
    if m1_end >= m1_start:
        sh.auto_filter = (hdr_row1, 1, m1_end, total_cols)

    sh.write(r, 1, "TOPLAM", ST_TEXT_TOTAL)
    sh.set_row_height(r, 22)
    for c_i in range(2, total_cols + 1):
        cl = col_letter(c_i)
        if c_i <= 1 + len(cols_chs):
            ck = cols_chs[c_i - 2]["key"]
            cv = round(sum(cell_net.get((b, ck), 0.0) for b in data["brands"]), 2)
        elif c_i == c_1p_tot:
            cv = round(sum(cell_net.get((b, "HB_1P_Retail"), 0.0) for b in data["brands"]), 2)
        elif c_i == c_3p_tot:
            cv = round(sum(cell_net.get((b, ch["key"]), 0.0) for b in data["brands"] for ch in cols_chs if ch["key"] != "HB_1P_Retail"), 2)
        else:
            cv = round(sum(cell_net.get((b, ch["key"]), 0.0) for b in data["brands"] for ch in cols_chs), 2)
        sh.write_formula(r, c_i, f"SUM({cl}{m1_start}:{cl}{m1_end})" if m1_end >= m1_start else "0", ST_TL_TOTAL, cached_val=cv)
    r += 2

    # Adet Matrisi
    r = sh.write_section_header(r, "2. ADET MATRİSİ (NET ADET)", total_cols)
    sh.write_row(r, hdr, [ST_TH_LEFT] + [ST_TH_RIGHT] * (total_cols - 1), height=25)
    r += 1
    m2_start = r
    for idx, b in enumerate(data["brands"]):
        z = (idx % 2 == 1)
        vals = [b]
        sts = [ST_TEXT_BOLD]
        tot_1p = 0.0
        tot_3p = 0.0
        for ch in cols_chs:
            v = cell_qty.get((b, ch["key"]), 0.0)
            vals.append(v)
            sts.append(ST_INT_MUTED if v == 0 else (ST_INT_ZEBRA if z else ST_INT))
            if ch["key"] == "HB_1P_Retail":
                tot_1p += v
            else:
                tot_3p += v
        sh.write_row(r, vals, sts, height=19)
        expr_1p = "+".join(f"{col_letter(c)}{r}" for c in ch_1p_cols) if ch_1p_cols else "0"
        expr_3p = f"SUM({col_letter(ch_3p_cols[0])}{r}:{col_letter(ch_3p_cols[-1])}{r})" if ch_3p_cols else "0"
        sh.write_formula(r, c_1p_tot, expr_1p, ST_INT_BOLD if tot_1p else ST_INT_MUTED, cached_val=tot_1p)
        sh.write_formula(r, c_3p_tot, expr_3p, ST_INT_BOLD if tot_3p else ST_INT_MUTED, cached_val=tot_3p)
        sh.write_formula(r, c_grand, f"{col_letter(c_1p_tot)}{r}+{col_letter(c_3p_tot)}{r}", ST_INT_BOLD if (tot_1p + tot_3p) else ST_INT_MUTED, cached_val=tot_1p + tot_3p)
        r += 1
    m2_end = r - 1

    sh.write(r, 1, "TOPLAM", ST_TEXT_TOTAL)
    sh.set_row_height(r, 22)
    for c_i in range(2, total_cols + 1):
        cl = col_letter(c_i)
        if c_i <= 1 + len(cols_chs):
            ck = cols_chs[c_i - 2]["key"]
            cv = sum(cell_qty.get((b, ck), 0.0) for b in data["brands"])
        elif c_i == c_1p_tot:
            cv = sum(cell_qty.get((b, "HB_1P_Retail"), 0.0) for b in data["brands"])
        elif c_i == c_3p_tot:
            cv = sum(cell_qty.get((b, ch["key"]), 0.0) for b in data["brands"] for ch in cols_chs if ch["key"] != "HB_1P_Retail")
        else:
            cv = sum(cell_qty.get((b, ch["key"]), 0.0) for b in data["brands"] for ch in cols_chs)
        sh.write_formula(r, c_i, f"SUM({cl}{m2_start}:{cl}{m2_end})" if m2_end >= m2_start else "0", ST_INT_TOTAL, cached_val=cv)

    widths = {1: 15.0}
    for i in range(2, total_cols + 1):
        widths[i] = 14.0 if i <= 1 + len(cols_chs) else 16.0
    sh.set_col_widths(widths)


def _write_monthly_trend_sheet(wb: WorkbookWriter, data: Dict[str, Any]) -> None:
    sh = wb.add_sheet("03_Aylik_Gunluk_Trend", freeze_row=5, show_gridlines=False, tab_color="0F766E")
    brands = data["brands"]
    total_cols = max(10, 2 + len(brands))
    r = sh.write_banner(
        f"AYLIK GÜNLÜK SATIŞ TRENDİ — {data['month_label'].upper()}",
        f"Kapsam: 1 - {data['elapsed_days']} {data['month_label']}  •  Dinamik MTG = (MTD / {data['elapsed_days']}) × {data['days_in_month']} gün",
        total_cols,
    )

    r = sh.write_section_header(r, "1. GÜNLÜK 1P / 3P+D2C SATIŞ TRENDİ", 10)
    hdr_r = r
    sh.write_row(
        r,
        ["Tarih", "Gün", "1P Adet", "1P Net Ciro", "3P+D2C Adet", "3P+D2C Net Ciro", "Toplam Adet", "Toplam Net Ciro", "KDV Dahil Ciro", "Günlük Değişim"],
        [ST_TH_CENTER, ST_TH_CENTER] + [ST_TH_RIGHT] * 8,
        height=24,
    )
    r += 1

    t_start = r
    for idx, dt_row in enumerate(data["daily_trend"]):
        z = (idx % 2 == 1)
        is_zero = (dt_row["qty_tot"] == 0 and dt_row["net_tot"] == 0)
        d_val = dt_row["delta"]
        if d_val is None:
            d_out, d_st = "-", ST_TEXT_MUTED
        else:
            d_out = d_val
            d_st = ST_PCT_DELTA_POS if d_val > 0 else (ST_PCT_DELTA_NEG if d_val < 0 else ST_PCT_DELTA_ZERO)
        sh.write_row(
            r,
            [
                dt_row["date_disp"], dt_row["weekday"],
                dt_row["qty_1p"], round(dt_row["net_1p"], 2),
                dt_row["qty_3p"], round(dt_row["net_3p"], 2),
            ],
            [
                ST_DATE_ZEBRA if z else ST_DATE,
                ST_TEXT_CENTER_ZEBRA if z else ST_TEXT_CENTER,
                ST_INT_MUTED if is_zero else (ST_INT_ZEBRA if z else ST_INT),
                ST_TL_MUTED if is_zero else (ST_TL_ZEBRA if z else ST_TL),
                ST_INT_MUTED if is_zero else (ST_INT_ZEBRA if z else ST_INT),
                ST_TL_MUTED if is_zero else (ST_TL_ZEBRA if z else ST_TL),
            ],
            height=19,
        )
        sh.write_formula(r, 7, f"C{r}+E{r}", ST_INT_BOLD if not is_zero else ST_INT_MUTED, cached_val=dt_row["qty_tot"])
        sh.write_formula(r, 8, f"D{r}+F{r}", ST_TL_BOLD if not is_zero else ST_TL_MUTED, cached_val=round(dt_row["net_tot"], 2))
        sh.write(r, 9, round(dt_row["gross_tot"], 2), ST_TL_MUTED if is_zero else (ST_TL_ZEBRA if z else ST_TL))
        sh.write(r, 10, d_out, d_st)
        r += 1
    t_end = r - 1
    if t_end >= t_start:
        sh.auto_filter = (hdr_r, 1, t_end, 10)

    el = max(data["elapsed_days"], 1)
    dim = data["days_in_month"]
    q1_m = sum(x["qty_1p"] for x in data["daily_trend"])
    n1_m = sum(x["net_1p"] for x in data["daily_trend"])
    q3_m = sum(x["qty_3p"] for x in data["daily_trend"])
    n3_m = sum(x["net_3p"] for x in data["daily_trend"])
    qt_m = q1_m + q3_m
    nt_m = n1_m + n3_m
    gt_m = sum(x["gross_tot"] for x in data["daily_trend"])

    mtd_row = r
    sh.write_row(r, ["MTD TOPLAM", f"{el} gün"], [ST_TEXT_TOTAL, ST_TEXT_TOTAL], height=22)
    cols_meta = [
        (3, ST_INT_TOTAL, ST_SUBTOTAL_INT, q1_m, 1),
        (4, ST_TL_TOTAL, ST_SUBTOTAL_TL, round(n1_m, 2), 2),
        (5, ST_INT_TOTAL, ST_SUBTOTAL_INT, q3_m, 1),
        (6, ST_TL_TOTAL, ST_SUBTOTAL_TL, round(n3_m, 2), 2),
        (7, ST_INT_TOTAL, ST_SUBTOTAL_INT, qt_m, 1),
        (8, ST_TL_TOTAL, ST_SUBTOTAL_TL, round(nt_m, 2), 2),
        (9, ST_TL_TOTAL, ST_SUBTOTAL_TL, round(gt_m, 2), 2),
    ]
    for ci, st_tot, _, cv, _ in cols_meta:
        cl = col_letter(ci)
        sh.write_formula(mtd_row, ci, f"SUM({cl}{t_start}:{cl}{t_end})" if t_end >= t_start else "0", st_tot, cached_val=cv)
    sh.write(mtd_row, 10, "", ST_TEXT_TOTAL)

    avg_row = r + 1
    sh.write_row(avg_row, ["GÜNLÜK ORT.", "-"], [ST_SUBTOTAL_TEXT, ST_SUBTOTAL_TEXT], height=20)
    for ci, _, st_sub, cv, dec in cols_meta:
        cl = col_letter(ci)
        sh.write_formula(avg_row, ci, f"IF({el}=0,0,{cl}{mtd_row}/{el})", st_sub, cached_val=round(cv / el, dec))
    sh.write(avg_row, 10, "", ST_SUBTOTAL_TEXT)

    mtg_row = r + 2
    sh.write_row(mtg_row, ["MTG TAHMİN", f"{dim} gün"], [ST_TEXT_TOTAL, ST_TEXT_TOTAL], height=22)
    for ci, st_tot, _, cv, dec in cols_meta:
        cl = col_letter(ci)
        c_mtg = round(cv / el * dim, 0 if dec == 1 else 2)
        sh.write_formula(mtg_row, ci, f"IF({el}=0,0,{cl}{mtd_row}/{el}*{dim})", st_tot, cached_val=c_mtg)
    sh.write(mtg_row, 10, "", ST_TEXT_TOTAL)
    r += 4

    # Gunluk Marka Net Ciro Matrisi
    btot_cols = 2 + len(brands)
    r = sh.write_section_header(r, "2. GÜNLÜK MARKA NET CİRO MATRİSİ (1P + 3P + D2C, KDV HARİÇ ₺)", btot_cols)
    sh.write_row(r, ["Tarih", "Gün"] + brands, [ST_TH_CENTER, ST_TH_CENTER] + [ST_TH_RIGHT] * len(brands), height=24)
    r += 1
    bm_start = r
    for idx, dt_row in enumerate(data["daily_trend"]):
        z = (idx % 2 == 1)
        vals = [dt_row["date_disp"], dt_row["weekday"]]
        sts = [ST_DATE_ZEBRA if z else ST_DATE, ST_TEXT_CENTER_ZEBRA if z else ST_TEXT_CENTER]
        for b in brands:
            bv = round(dt_row["brand_nets"].get(b, 0.0), 2)
            vals.append(bv)
            sts.append(ST_TL_MUTED if bv == 0 else (ST_TL_ZEBRA if z else ST_TL))
        sh.write_row(r, vals, sts, height=19)
        r += 1
    bm_end = r - 1

    bm_mtd_row = r
    bm_mtg_row = r + 1
    sh.write_row(bm_mtd_row, ["MTD TOPLAM", f"{el} gün"], [ST_TEXT_TOTAL, ST_TEXT_TOTAL], height=22)
    sh.write_row(bm_mtg_row, ["MTG TAHMİN", f"{dim} gün"], [ST_SUBTOTAL_TEXT, ST_SUBTOTAL_TEXT], height=20)
    for b_idx, b in enumerate(brands):
        ci = 3 + b_idx
        cl = col_letter(ci)
        bm = sum(x["brand_nets"].get(b, 0.0) for x in data["daily_trend"])
        sh.write_formula(bm_mtd_row, ci, f"SUM({cl}{bm_start}:{cl}{bm_end})" if bm_end >= bm_start else "0", ST_TL_TOTAL, cached_val=round(bm, 2))
        sh.write_formula(bm_mtg_row, ci, f"IF({el}=0,0,{cl}{bm_mtd_row}/{el}*{dim})", ST_SUBTOTAL_TL, cached_val=round(bm / el * dim, 2))

    widths = {1: 14.0, 2: 8.5}
    for i in range(3, max(10, btot_cols) + 1):
        widths[i] = 15.0
    sh.set_col_widths(widths)


def _write_hb_1p_sheet(wb: WorkbookWriter, data: Dict[str, Any]) -> None:
    sh = wb.add_sheet("HB_1P_Retail", freeze_row=0, show_gridlines=False, tab_color="1D4ED8")
    lines = [x for x in data["period_lines"] if x["channel_key"] == "HB_1P_Retail"]
    total_cols = 10
    r = sh.write_banner(
        "HEPSİBURADA 1P RETAIL SATIŞ DETAYI",
        f"Dönem: {data['period_label']}  •  Kaynak: Qlik (portföy filtreleri config.json kurallarıyla uygulanmış)",
        total_cols,
    )

    tq = sum(x["qty"] for x in lines)
    tn = sum(x["net_sales"] for x in lines)
    tg = sum(x["gross_sales"] for x in lines)
    tc = sum(x["add_to_cart"] for x in lines)
    tl_cnt = sum(x["add_to_list"] for x in lines)
    ret_q = sum(x["qty"] for x in lines if x["qty"] < 0)
    ret_n = sum(x["net_sales"] for x in lines if x["net_sales"] < 0)

    sh.set_row_height(r, 17); sh.set_row_height(r + 1, 26); sh.set_row_height(r + 2, 17)
    _write_kpi_card(sh, r, 1, 3, "1P NET ADET", tq, ST_KPI_VAL_INT, f"İade Satırları: {ret_q:.0f} adet")
    _write_kpi_card(sh, r, 4, 6, "1P NET CİRO (KDV HARİÇ)", round(tn, 2), ST_KPI_VAL_TL, f"İade Etkisi: {_fmt_tl_short(ret_n)}")
    _write_kpi_card(sh, r, 7, 8, "1P CİRO (KDV DAHİL)", round(tg, 2), ST_KPI_VAL_TL, f"OSF: {_fmt_tl_short(tg / tq) if tq else '-'}")
    _write_kpi_card(sh, r, 9, 10, "SEPET / FAVORİ", tc, ST_KPI_VAL_INT, f"Favori: {_fmt_int_tr(tl_cnt)}")
    r += 4

    if not lines:
        sh.write(r, 1, "Bu dönemde Hepsiburada Retail (1P) kanalında kayıtlı satış bulunmamaktadır (0 Adet / ₺0).", ST_INFO_BAR)
        sh.merge(r, 1, r, total_cols, ST_INFO_BAR)
        sh.set_row_height(r, 26)
        return

    # Blok 1: Marka Ozeti
    r = sh.write_section_header(r, "1. MARKA BAZLI 1P RETAIL ÖZETİ", 8)
    sh.write_row(
        r,
        ["Marka", "Net Adet", "Net Ciro (KDV H.)", "KDV Dahil Ciro", "OSF (KDV D.)", "Sepete Ekleme", "Favoriye Ekleme", "İade Adet"],
        [ST_TH_LEFT] + [ST_TH_RIGHT] * 7,
        height=23,
    )
    r += 1
    b_start = r
    by_b: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for x in lines:
        by_b[x["brand"]].append(x)
    for idx, (b, bl) in enumerate(sorted(by_b.items(), key=lambda kv: -sum(z["net_sales"] for z in kv[1]))):
        z = (idx % 2 == 1)
        bq = sum(x["qty"] for x in bl)
        bn = sum(x["net_sales"] for x in bl)
        bg = sum(x["gross_sales"] for x in bl)
        bc = sum(x["add_to_cart"] for x in bl)
        bf = sum(x["add_to_list"] for x in bl)
        brq = sum(x["qty"] for x in bl if x["qty"] < 0)
        sh.write_row(
            r,
            [b, bq, round(bn, 2), round(bg, 2)],
            [ST_TEXT_BOLD, ST_INT_ZEBRA if z else ST_INT, ST_TL_ZEBRA if z else ST_TL, ST_TL_ZEBRA if z else ST_TL],
            height=19,
        )
        sh.write_formula(r, 5, f'IF(B{r}=0,"-",D{r}/B{r})', ST_TL_ZEBRA if (z and bq) else (ST_TL if bq else ST_TEXT_MUTED), cached_val=round(bg / bq, 2) if bq else "-")
        sh.write_row(r, [bc, bf, brq], [ST_INT_ZEBRA if z else ST_INT, ST_INT_ZEBRA if z else ST_INT, ST_NEG_INT if brq < 0 else ST_INT_MUTED], start_col=6)
        r += 1
    b_end = r - 1

    sh.write(r, 1, "TOPLAM", ST_TEXT_TOTAL)
    sh.set_row_height(r, 22)
    for ci, st_c, cv in (
        (2, ST_INT_TOTAL, tq),
        (3, ST_TL_TOTAL, round(tn, 2)),
        (4, ST_TL_TOTAL, round(tg, 2)),
        (6, ST_INT_TOTAL, tc),
        (7, ST_INT_TOTAL, tl_cnt),
        (8, ST_NEG_INT if ret_q < 0 else ST_INT_TOTAL, ret_q),
    ):
        cl = col_letter(ci)
        sh.write_formula(r, ci, f"SUM({cl}{b_start}:{cl}{b_end})", st_c, cached_val=cv)
    sh.write_formula(r, 5, f'IF(B{r}=0,"-",D{r}/B{r})', ST_TL_TOTAL if tq else ST_TEXT_TOTAL, cached_val=round(tg / tq, 2) if tq else "-")
    r += 2

    # Blok 2: SKU Bazli Detay (AutoFilter)
    r = sh.write_section_header(r, "2. SKU BAZLI 1P SATIŞ DETAYI (İadeler kırmızı vurgulu • Filtreli)", total_cols)
    hdr_sku_r = r
    sh.write_row(
        r,
        ["Marka", "Kategori", "SKU ID", "Ürün Adı", "Net Adet", "Net Ciro (KDV H.)", "KDV Dahil Ciro", "OSF (KDV D.)", "Sepete Ekl.", "Favori"],
        [ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT] + [ST_TH_RIGHT] * 6,
        height=23,
    )
    r += 1
    sku_map: Dict[Tuple[str, str, str, str], List[float]] = {}
    for x in lines:
        k = (x["brand"], x["category"], x["sku"], x["product_name"])
        if k not in sku_map:
            sku_map[k] = [0.0, 0.0, 0.0, 0.0, 0.0]
        sku_map[k][0] += x["qty"]
        sku_map[k][1] += x["net_sales"]
        sku_map[k][2] += x["gross_sales"]
        sku_map[k][3] += x["add_to_cart"]
        sku_map[k][4] += x["add_to_list"]

    s_start = r
    for idx, ((b, cat, sid, pname), vals) in enumerate(sorted(sku_map.items(), key=lambda kv: (-kv[1][1], kv[0][0]))):
        q, n, g, cart, fav = vals
        is_neg = (q < 0 or n < 0)
        z = (idx % 2 == 1)
        pname_s = pname[:90]
        sh.write_row(
            r,
            [b, cat, sid, pname_s, q, round(n, 2), round(g, 2)],
            [
                ST_NEG_TEXT if is_neg else (ST_TEXT_ZEBRA if z else ST_TEXT),
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_WRAP_ZEBRA if z else ST_TEXT_WRAP,
                ST_NEG_INT if is_neg else (ST_INT_ZEBRA if z else ST_INT),
                ST_NEG_TL if is_neg else (ST_TL_ZEBRA if z else ST_TL),
                ST_NEG_TL if is_neg else (ST_TL_ZEBRA if z else ST_TL),
            ],
            height=auto_row_height(pname_s, 48.0),
        )
        sh.write_formula(r, 8, f'IF(E{r}=0,"-",G{r}/E{r})', ST_TL_ZEBRA if (z and q) else (ST_TL if q else ST_TEXT_MUTED), cached_val=round(g / q, 2) if q else "-")
        sh.write_row(r, [int(cart), int(fav)], [ST_INT_ZEBRA if z else ST_INT, ST_INT_ZEBRA if z else ST_INT], start_col=9)
        r += 1
    if r - 1 >= s_start:
        sh.auto_filter = (hdr_sku_r, 1, r - 1, total_cols)

    sh.set_col_widths({1: 13.0, 2: 24.0, 3: 17.0, 4: 48.0, 5: 11.0, 6: 16.0, 7: 16.0, 8: 14.0, 9: 11.0, 10: 10.0})


def _write_3p_or_d2c_channel_sheet(wb: WorkbookWriter, ch: Dict[str, Any], data: Dict[str, Any]) -> None:
    is_d2c = (ch["key"] == "D2C_Siteler")
    tab_color = "15803D" if is_d2c else "B45309"
    sh = wb.add_sheet(ch["sheet"], freeze_row=0, show_gridlines=False, tab_color=tab_color)
    lines = [x for x in data["period_lines"] if x["channel_key"] == ch["key"]]
    total_cols = 9

    title = "D2C WEB SİTELERİ" if is_d2c else f"{ch['label'].upper()} — KANAL SATIŞ RAPORU"
    sh.write_banner(title, f"Dönem: {data['period_label']}  •  İş Modeli: {ch['model']}", total_cols)

    tq = sum(x["qty"] for x in lines)
    tn = sum(x["net_sales"] for x in lines)
    tg = sum(x["gross_sales"] for x in lines)
    sh.set_row_height(4, 17); sh.set_row_height(5, 26); sh.set_row_height(6, 17)
    _write_kpi_card(sh, 4, 1, 2, "NET ADET", tq, ST_KPI_VAL_INT, f"{len(lines)} sipariş satırı")
    _write_kpi_card(sh, 4, 3, 5, "NET CİRO (KDV HARİÇ)", round(tn, 2), ST_KPI_VAL_TL, f"Pay: {_fmt_pct_tr((tn / data['tot_net']) if data['tot_net'] else 0.0)}")
    _write_kpi_card(sh, 4, 6, 7, "CİRO (KDV DAHİL)", round(tg, 2), ST_KPI_VAL_TL, f"OSF: {_fmt_tl_short(tg / tq) if tq else '-'}")
    _write_kpi_card(sh, 4, 8, 9, "DURUM", "SATIŞ VAR" if lines else "SATIŞ YOK (0)", ST_OK_TEXT if lines else ST_TEXT_MUTED, "Sabit ana kanal")
    r = 8

    # D2C icin sabit site kirilimi her zaman gosterilir
    if is_d2c:
        r = sh.write_section_header(r, "1. D2C WEB SİTESİ BAZLI ÖZET", 6)
        sh.write_row(r, ["Web Sitesi", "Adet", "Net Ciro (KDV H.)", "KDV Dahil Ciro", "OSF (KDV D.)", "Kanal Payı (%)"], [ST_TH_LEFT] + [ST_TH_RIGHT] * 5, height=23)
        r += 1
        sites = list(ch.get("fixed_sites", ["magaza1.example.com", "magaza2.example.com"]))
        for x in lines:
            if x["seller"] not in sites:
                sites.append(x["seller"])
        d_start = r
        d_tot_row = d_start + len(sites)
        for site in sites:
            sl = [x for x in lines if x["seller"] == site]
            sq = sum(x["qty"] for x in sl)
            sn = sum(x["net_sales"] for x in sl)
            sg = sum(x["gross_sales"] for x in sl)
            is_z = (sq == 0 and sn == 0)
            sh.write_row(
                r,
                [site, sq, round(sn, 2), round(sg, 2)],
                [ST_TEXT_MUTED if is_z else ST_TEXT_BOLD, ST_INT_MUTED if is_z else ST_INT, ST_TL_MUTED if is_z else ST_TL, ST_TL_MUTED if is_z else ST_TL],
                height=19,
            )
            sh.write_formula(r, 5, f'IF(B{r}=0,"-",D{r}/B{r})', ST_TL if sq else ST_TEXT_MUTED, cached_val=round(sg / sq, 2) if sq else "-")
            sh.write_formula(r, 6, f"IF($C${d_tot_row}=0,0,C{r}/$C${d_tot_row})", ST_PCT_MUTED if is_z else ST_PCT, cached_val=(sn / tn) if tn else 0.0)
            r += 1
        d_end = r - 1
        sh.write(r, 1, "D2C TOPLAM", ST_TEXT_TOTAL)
        sh.set_row_height(r, 22)
        for ci, st_c, cv in ((2, ST_INT_TOTAL, tq), (3, ST_TL_TOTAL, round(tn, 2)), (4, ST_TL_TOTAL, round(tg, 2))):
            cl = col_letter(ci)
            sh.write_formula(r, ci, f"SUM({cl}{d_start}:{cl}{d_end})" if d_end >= d_start else "0", st_c, cached_val=cv)
        sh.write_formula(r, 5, f'IF(B{r}=0,"-",D{r}/B{r})', ST_TL_TOTAL if tq else ST_TEXT_TOTAL, cached_val=round(tg / tq, 2) if tq else "-")
        sh.write_formula(r, 6, f"IF(C{r}=0,0,1)", ST_PCT_TOTAL, cached_val=1.0 if tn else 0.0)
        r += 2

    if not lines:
        sh.write(r, 1, f"Bu dönemde {ch['label']} kanalında gerçekleşen satış bulunmamaktadır (0 Adet / ₺0).", ST_INFO_BAR)
        sh.merge(r, 1, r, total_cols, ST_INFO_BAR)
        sh.set_row_height(r, 26)
        sh.set_col_widths({1: 18.0, 2: 18.0, 3: 16.0, 4: 16.0, 5: 16.0, 6: 16.0, 7: 16.0, 8: 16.0, 9: 16.0})
        return

    sec_no = 2 if is_d2c else 1
    # Blok: Satici x Marka Ozeti
    r = sh.write_section_header(r, f"{sec_no}. {'WEB SİTESİ' if is_d2c else 'SATICI (MAĞAZA)'} × MARKA ÖZETİ", 6)
    sh.write_row(r, ["Web Sitesi" if is_d2c else "Satıcı / Mağaza", "Marka", "Adet", "Net Ciro (KDV H.)", "KDV Dahil Ciro", "OSF (KDV D.)"], [ST_TH_LEFT, ST_TH_LEFT] + [ST_TH_RIGHT] * 4, height=23)
    r += 1
    sm_map: Dict[Tuple[str, str], List[float]] = {}
    for x in lines:
        k = (x["seller"], x["brand"])
        if k not in sm_map:
            sm_map[k] = [0.0, 0.0, 0.0]
        sm_map[k][0] += x["qty"]
        sm_map[k][1] += x["net_sales"]
        sm_map[k][2] += x["gross_sales"]
    for idx, ((sel, br), (q, n, g)) in enumerate(sorted(sm_map.items(), key=lambda kv: -kv[1][1])):
        z = (idx % 2 == 1)
        sh.write_row(
            r, [sel, br, q, round(n, 2), round(g, 2)],
            [ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_BOLD, ST_INT_ZEBRA if z else ST_INT, ST_TL_ZEBRA if z else ST_TL, ST_TL_ZEBRA if z else ST_TL],
            height=19,
        )
        sh.write_formula(r, 6, f'IF(C{r}=0,"-",E{r}/C{r})', ST_TL if q else ST_TEXT_MUTED, cached_val=round(g / q, 2) if q else "-")
        r += 1
    r += 1

    # Blok: SKU Ozeti
    sec_no += 1
    r = sh.write_section_header(r, f"{sec_no}. SKU BAZLI TOPLULAŞTIRILMIŞ SATIŞ TABLOSU", 8)
    sh.write_row(r, ["Satıcı / Site", "Marka", "SKU / Model No", "Ürün Adı", "Adet", "Net Ciro", "KDV Dahil", "OSF (KDV D.)"], [ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT] + [ST_TH_RIGHT] * 4, height=23)
    r += 1
    sku_map: Dict[Tuple[str, str, str, str], List[float]] = {}
    for x in lines:
        k = (x["seller"], x["brand"], x["sku"], x["product_name"])
        if k not in sku_map:
            sku_map[k] = [0.0, 0.0, 0.0]
        sku_map[k][0] += x["qty"]
        sku_map[k][1] += x["net_sales"]
        sku_map[k][2] += x["gross_sales"]
    for idx, ((sel, br, sku, pn), (q, n, g)) in enumerate(sorted(sku_map.items(), key=lambda kv: -kv[1][1])):
        z = (idx % 2 == 1)
        pn_s = pn[:85]
        sh.write_row(
            r, [sel, br, sku, pn_s, q, round(n, 2), round(g, 2)],
            [ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_WRAP_ZEBRA if z else ST_TEXT_WRAP, ST_INT_ZEBRA if z else ST_INT, ST_TL_ZEBRA if z else ST_TL, ST_TL_ZEBRA if z else ST_TL],
            height=auto_row_height(pn_s, 44.0),
        )
        sh.write_formula(r, 8, f'IF(E{r}=0,"-",G{r}/E{r})', ST_TL if q else ST_TEXT_MUTED, cached_val=round(g / q, 2) if q else "-")
        r += 1
    r += 1

    # Blok: Siparis Satir Detayi (Tum satirlar + AutoFilter)
    sec_no += 1
    r = sh.write_section_header(r, f"{sec_no}. SİPARİŞ SATIR DETAYI ({len(lines)} satır • Filtreli)", total_cols)
    hdr_det_r = r
    sh.write_row(
        r, ["Tarih", "Sipariş No", "Satıcı / Site", "Alt Kaynak", "Marka", "SKU", "Ürün Adı", "Adet", "Net Ciro (KDV H.)"],
        [ST_TH_CENTER, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_RIGHT, ST_TH_RIGHT],
        height=23,
    )
    r += 1
    det_start = r
    for idx, ln in enumerate(sorted(lines, key=lambda x: (-x["net_sales"], x["report_date"]))):
        z = (idx % 2 == 1)
        pn_s = ln["product_name"][:75]
        sh.write_row(
            r,
            [ln["report_date"], ln["order_no"], ln["seller"], ln["sub_channel"], ln["brand"], ln["sku"], pn_s, ln["qty"], round(ln["net_sales"], 2)],
            [ST_DATE_ZEBRA if z else ST_DATE, ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_ZEBRA if z else ST_TEXT, ST_TEXT_WRAP_ZEBRA if z else ST_TEXT_WRAP, ST_INT_ZEBRA if z else ST_INT, ST_TL_ZEBRA if z else ST_TL],
            height=auto_row_height(pn_s, 34.0),
        )
        r += 1
    if r - 1 >= det_start:
        sh.auto_filter = (hdr_det_r, 1, r - 1, total_cols)

    sh.set_col_widths({1: 15.0, 2: 20.0, 3: 20.0, 4: 44.0, 5: 13.0, 6: 16.0, 7: 34.0, 8: 11.0, 9: 16.0})


def _write_audit_and_raw_sheet(wb: WorkbookWriter, data: Dict[str, Any]) -> None:
    sh = wb.add_sheet("Kontrol_ve_Ham_Veri", freeze_row=0, show_gridlines=False, tab_color="475569")
    total_cols = 11
    r = sh.write_banner(
        "VERİ KALİTE KONTROLÜ VE BİRLEŞTİRİLMİŞ HAM VERİ",
        f"Dönem: {data['period_label']}  •  İptal eleme, 'Tanımsız.' SKU kurtarma ve portföy filtre logları aşağıdadır.",
        total_cols,
    )

    r = sh.write_section_header(r, "1. VERİ KALİTE VE DENETİM KAYITLARI", 5)
    sh.write_row(r, ["Tarih", "İşlem Türü", "Detay", "Satır / Adet", "Tutar (KDV H.)"], [ST_TH_CENTER, ST_TH_LEFT, ST_TH_LEFT, ST_TH_RIGHT, ST_TH_RIGHT], height=23)
    r += 1
    type_labels = {
        "qlik_file": "Okunan Qlik 1P Dosyası",
        "entegra_file": "Okunan Entegra Dosyası",
        "cancelled_order": "Elenen İptal Sipariş",
        "recovered_sku": "Kurtarılan 'Tanımsız.' SKU",
        "qlik_filtered": "Qlik Portföy Dışı Elenen",
        "qlik_new_sku": "UYARI: Yeni 1P SKU",
        "qlik_new_ezviz_sku": "UYARI: Yeni 1P SKU",
        "qlik_return": "1P İade Satırı",
        "unknown_channel": "UYARI: Yeni Kanal Kodu",
    }
    audits = data["audits"]
    if not audits:
        sh.write(r, 1, "Bu dönem için ham dosya denetim kaydı bulunmuyor (geçmiş arşiv verisi kullanıldı).", ST_INFO_BAR)
        sh.merge(r, 1, r, 5, ST_INFO_BAR)
        r += 2
    else:
        for idx, au in enumerate(audits):
            z = (idx % 2 == 1)
            et = au["event_type"]
            t_lbl = type_labels.get(et, et)
            is_warn = et in ("qlik_new_sku", "qlik_new_ezviz_sku", "unknown_channel", "qlik_return")
            sh.write_row(
                r,
                [au["report_date"], t_lbl, au["detail"], au["row_count"], round(au["net_amount"], 2)],
                [ST_DATE_ZEBRA if z else ST_DATE, ST_NEG_TEXT if is_warn else (ST_TEXT_ZEBRA if z else ST_TEXT), ST_TEXT_WRAP_ZEBRA if z else ST_TEXT_WRAP, ST_INT_ZEBRA if z else ST_INT, ST_TL_ZEBRA if z else ST_TL],
                height=auto_row_height(au["detail"], 48.0),
            )
            r += 1
        r += 1

    r = sh.write_section_header(r, f"2. BİRLEŞTİRİLMİŞ TEMİZ SATIŞ KAYITLARI ({len(data['period_lines'])} satır • Filtreli)", total_cols)
    hdr_raw_r = r
    sh.write_row(
        r,
        ["Tarih", "Model", "Kanal", "Satıcı / Site", "Marka", "SKU", "Ürün Adı", "Sipariş No", "Adet", "Net Ciro", "KDV Dahil"],
        [ST_TH_CENTER, ST_TH_CENTER, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT],
        height=23,
    )
    r += 1
    raw_start = r
    for idx, ln in enumerate(data["period_lines"]):
        z = (idx % 2 == 1)
        pn_s = ln["product_name"][:75]
        sh.write_row(
            r,
            [
                ln["report_date"], ln["model_group"], ln["channel_key"], ln["seller"], ln["brand"],
                ln["sku"], pn_s, ln["order_no"], ln["qty"],
                round(ln["net_sales"], 2), round(ln["gross_sales"], 2),
            ],
            [
                ST_DATE_ZEBRA if z else ST_DATE,
                ST_TEXT_CENTER_ZEBRA if z else ST_TEXT_CENTER,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_WRAP_ZEBRA if z else ST_TEXT_WRAP,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_INT_ZEBRA if z else ST_INT,
                ST_TL_ZEBRA if z else ST_TL,
                ST_TL_ZEBRA if z else ST_TL,
            ],
            height=auto_row_height(pn_s, 42.0, min_h=18.0),
        )
        r += 1
    raw_end = r - 1
    if raw_end >= raw_start:
        sh.auto_filter = (hdr_raw_r, 1, raw_end, total_cols)
        sh.write_row(r, ["TOPLAM", f"{len(data['period_lines'])} satır", "", "", "", "", "", ""], [ST_TEXT_TOTAL] * 8, height=22)
        sh.write_formula(r, 9, f"SUM(I{raw_start}:I{raw_end})", ST_INT_TOTAL, cached_val=data["tot_qty"])
        sh.write_formula(r, 10, f"SUM(J{raw_start}:J{raw_end})", ST_TL_TOTAL, cached_val=round(data["tot_net"], 2))
        sh.write_formula(r, 11, f"SUM(K{raw_start}:K{raw_end})", ST_TL_TOTAL, cached_val=round(data["tot_gross"], 2))

    sh.set_col_widths({1: 12.5, 2: 24.0, 3: 48.0, 4: 18.0, 5: 14.0, 6: 18.0, 7: 42.0, 8: 16.0, 9: 9.0, 10: 15.0, 11: 15.0})


def _write_srp_comparison_sheet(wb: WorkbookWriter, data: Dict[str, Any]) -> None:
    srp_rows = data.get("srp_rows", [])
    if not srp_rows:
        return
    sh = wb.add_sheet("04_SRP_Karsilastirma", freeze_row=8, show_gridlines=False, tab_color="7C3AED")
    total_cols = 14
    r = sh.write_banner(
        f"SRP vs GERÇEKLEŞEN FİYAT KARŞILAŞTIRMASI (SADECE KDV DAHİL) — {data['mode_tr'].upper()}",
        f"Dönem: {data['period_label']}  •  Referans: {data.get('srp_file_name', '')}  •  Fark % = (OSF KDV D. − SRP KDV D.) / SRP KDV D.",
        total_cols,
    )

    total_cnt = len(srp_rows)
    alert_cnt = sum(1 for s in srp_rows if s["status"] == "KAMPANYA ALTI")
    band_cnt = sum(1 for s in srp_rows if s["status"] == "KAMPANYA BANDINDA")
    miss_cnt = sum(1 for s in srp_rows if s["status"] == "SRP YOK")
    matched_cnt = total_cnt - miss_cnt
    match_pct = (matched_cnt / total_cnt) if total_cnt else 0.0

    sh.set_row_height(r, 17); sh.set_row_height(r + 1, 26); sh.set_row_height(r + 2, 17)
    _write_kpi_card(sh, r, 1, 3, "EŞLEŞEN SKU", matched_cnt, ST_KPI_VAL_INT, f"Toplam {total_cnt} kayıtta {_fmt_pct_tr(match_pct)} eşleşme")
    _write_kpi_card(sh, r, 4, 6, "KAMPANYA ALTI UYARI", alert_cnt, ST_KPI_VAL_INT, "Kampanya SRP'sinin >%2 altı")
    _write_kpi_card(sh, r, 7, 10, "KAMPANYA BANDINDA", band_cnt, ST_KPI_VAL_INT, "Kampanya ile Regular arası")
    _write_kpi_card(sh, r, 11, 14, "SRP EKSİK SKU", miss_cnt, ST_KPI_VAL_INT, "Referans dosyada bulunamadı")
    r += 4
    sh.set_row_height(r - 1, 8)

    hdr_r = r
    sh.write_row(
        r,
        [
            "Marka", "Kanal", "Satıcı / Mağaza", "SKU", "Ürün Adı", "Eşleşme", "Adet",
            "Ciro (KDV Dahil)", "OSF (KDV D.)", "Regular SRP (KDV D.)", "Reg Fark %",
            "Kampanya SRP (KDV D.)", "Kamp Fark %", "Durum",
        ],
        [ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_LEFT, ST_TH_CENTER] + [ST_TH_RIGHT] * 7 + [ST_TH_CENTER],
        height=26,
    )
    r += 1
    srp_start = r
    for idx, sr in enumerate(srp_rows):
        z = (idx % 2 == 1)
        st_name = sr["status"]
        is_alert = (st_name == "KAMPANYA ALTI")
        is_ok = (st_name == "REGULAR / ÜSTÜ")
        is_missing = (st_name == "SRP YOK")

        reg_p = sr["reg_pct"]
        camp_p = sr["camp_pct"]
        reg_p_st = ST_TEXT_MUTED if reg_p is None else (ST_PCT_DELTA_NEG if reg_p < -0.02 else (ST_PCT_DELTA_POS if reg_p > 0.01 else ST_PCT_DELTA_ZERO))
        camp_p_st = ST_TEXT_MUTED if camp_p is None else (ST_PCT_DELTA_NEG if camp_p < -0.02 else (ST_PCT_DELTA_POS if camp_p > 0.01 else ST_PCT_DELTA_ZERO))
        status_st = ST_NEG_TEXT if is_alert else (ST_OK_TEXT if is_ok else (ST_TEXT_MUTED if is_missing else (ST_TEXT_ZEBRA if z else ST_TEXT)))
        pname_s = sr["product_name"][:75]

        sh.write_row(
            r,
            [sr["brand"], sr["channel_label"], sr["seller"], sr["sku"], pname_s, sr.get("match_method", "-"), sr["qty"], round(sr["gross_sales"], 2)],
            [
                ST_TEXT_BOLD if is_alert else (ST_TEXT_ZEBRA if z else ST_TEXT),
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_WRAP_ZEBRA if z else ST_TEXT_WRAP,
                ST_TEXT_CENTER_ZEBRA if z else ST_TEXT_CENTER,
                ST_INT_ZEBRA if z else ST_INT,
                ST_TL_ZEBRA if z else ST_TL,
            ],
            height=auto_row_height(pname_s, 40.0),
        )
        sh.write_formula(r, 9, f'IF(G{r}=0,"-",H{r}/G{r})', ST_TL_BOLD if is_alert else (ST_TL_ZEBRA if z else ST_TL), cached_val=round(sr["osf_gross"], 2))
        sh.write(r, 10, round(sr["regular_srp"], 2) if sr["regular_srp"] is not None else "-", ST_TL_ZEBRA if (z and sr["regular_srp"] is not None) else (ST_TL if sr["regular_srp"] is not None else ST_TEXT_MUTED))
        sh.write_formula(r, 11, f'IF(ISNUMBER(J{r}),(I{r}-J{r})/J{r},"-")', reg_p_st, cached_val=reg_p if reg_p is not None else "-")
        sh.write(r, 12, round(sr["campaign_srp"], 2) if sr["campaign_srp"] is not None else "-", ST_TL_ZEBRA if (z and sr["campaign_srp"] is not None) else (ST_TL if sr["campaign_srp"] is not None else ST_TEXT_MUTED))
        sh.write_formula(r, 13, f'IF(ISNUMBER(L{r}),(I{r}-L{r})/L{r},"-")', camp_p_st, cached_val=camp_p if camp_p is not None else "-")
        sh.write(r, 14, st_name, status_st)
        r += 1
    if r - 1 >= srp_start:
        sh.auto_filter = (hdr_r, 1, r - 1, total_cols)

    sh.set_col_widths({
        1: 12.0, 2: 19.0, 3: 17.0, 4: 16.0, 5: 40.0, 6: 13.0, 7: 9.0,
        8: 16.0, 9: 15.0, 10: 16.0, 11: 12.0, 12: 16.0, 13: 12.0, 14: 19.0,
    })


def _write_yearly_history_sheet(wb: WorkbookWriter, year: int, records: List[Dict[str, Any]]) -> None:
    tab_colors = {2026: "0F766E", 2025: "4338CA", 2024: "64748B"}
    sh = wb.add_sheet(f"Gecmis_{year}", freeze_row=0, show_gridlines=False, tab_color=tab_colors.get(year, "475569"))
    total_cols = 15  # Etiket + Metrik + 12 ay + TOPLAM
    is_live = (year == 2026)
    src_note = (
        "Canlı satis_hafiza.sqlite (yeni gün eklendikçe otomatik güncellenir)"
        if is_live
        else f"{year} Sanal Account (Account Bazlı — KDV Dahil = Net × 1,20)"
    )
    r = sh.write_banner(
        f"{year} YILLIK AYLIK SATIŞ ÖZETİ (MARKA & KANAL BAZLI)",
        f"Kaynak: {src_note}  •  Metrikler: Adet, Net Ciro (KDV H.), KDV Dahil Ciro, KDV Dahil OSF",
        total_cols,
    )

    if not records:
        sh.write(r, 1, f"{year} yılı için kayıtlı aylık geçmiş veri bulunamadı.", ST_INFO_BAR)
        sh.merge(r, 1, r, total_cols, ST_INFO_BAR)
        sh.set_row_height(r, 26)
        return

    tot_q = sum(x["qty"] for x in records)
    tot_n = sum(x["net_sales"] for x in records)
    tot_g = sum(x["gross_sales"] for x in records)
    tot_osf = (tot_g / tot_q) if tot_q else 0.0

    sh.set_row_height(r, 17); sh.set_row_height(r + 1, 26); sh.set_row_height(r + 2, 17)
    _write_kpi_card(sh, r, 1, 3, f"{year} TOPLAM ADET", round(tot_q, 0), ST_KPI_VAL_INT, f"{len(records)} aylık marka×kanal kaydı")
    _write_kpi_card(sh, r, 4, 7, f"{year} NET CİRO (KDV HARİÇ)", round(tot_n, 2), ST_KPI_VAL_TL, "Ocak – Aralık kümülatif")
    _write_kpi_card(sh, r, 8, 11, f"{year} CİRO (KDV DAHİL)", round(tot_g, 2), ST_KPI_VAL_TL, "KDV dahil toplam")
    _write_kpi_card(sh, r, 12, 15, f"{year} KDV DAHİL OSF", round(tot_osf, 2), ST_KPI_VAL_TL, "Ağırlıklı ortalama satış fiyatı")
    r += 4
    sh.set_row_height(r - 1, 8)

    month_short = ["Oca", "Şub", "Mar", "Nis", "May", "Haz", "Tem", "Ağu", "Eyl", "Eki", "Kas", "Ara"]

    def _write_matrix_block(title: str, dim_label: str, key_field: str) -> None:
        nonlocal r
        r = sh.write_section_header(r, title, total_cols)
        sh.write_row(
            r,
            [dim_label, "Metrik"] + month_short + ["TOPLAM"],
            [ST_TH_LEFT, ST_TH_LEFT] + [ST_TH_RIGHT] * 13,
            height=24,
        )
        r += 1

        by_key: Dict[str, Dict[int, List[float]]] = defaultdict(lambda: defaultdict(lambda: [0.0, 0.0, 0.0]))
        key_totals: Dict[str, float] = defaultdict(float)
        for rec in records:
            kv = rec[key_field]
            mo = int(rec["month"])
            by_key[kv][mo][0] += rec["qty"]
            by_key[kv][mo][1] += rec["net_sales"]
            by_key[kv][mo][2] += rec["gross_sales"]
            key_totals[kv] += rec["net_sales"]

        for idx, kv in enumerate(sorted(by_key.keys(), key=lambda x: (-key_totals[x], x))):
            z = (idx % 2 == 1)
            st_lbl = ST_TEXT_BOLD
            st_m_i = ST_INT_ZEBRA if z else ST_INT
            st_m_tl = ST_TL_ZEBRA if z else ST_TL
            md = by_key[kv]

            r_qty, r_net, r_grs, r_osf = r, r + 1, r + 2, r + 3
            sh.write_row(r_qty, [kv, "Adet"], [st_lbl, ST_TEXT_ZEBRA if z else ST_TEXT], height=18)
            sh.write_row(r_net, ["", "Net Ciro (KDV H.)"], [ST_TEXT_MUTED, ST_TEXT_ZEBRA if z else ST_TEXT], height=18)
            sh.write_row(r_grs, ["", "KDV Dahil Ciro"], [ST_TEXT_MUTED, ST_TEXT_ZEBRA if z else ST_TEXT], height=18)
            sh.write_row(r_osf, ["", "KDV Dahil OSF"], [ST_TEXT_MUTED, ST_TEXT_ZEBRA if z else ST_TEXT], height=18)

            sum_q = sum_n = sum_g = 0.0
            for m in range(1, 13):
                col = 2 + m
                cl = col_letter(col)
                q, n, g = md[m][0], md[m][1], md[m][2]
                sum_q += q; sum_n += n; sum_g += g
                sh.write(r_qty, col, round(q, 0) if q else 0, ST_INT_MUTED if q == 0 else st_m_i)
                sh.write(r_net, col, round(n, 2) if n else 0, ST_TL_MUTED if n == 0 else st_m_tl)
                sh.write(r_grs, col, round(g, 2) if g else 0, ST_TL_MUTED if g == 0 else st_m_tl)
                osf_c = round(g / q, 2) if q else "-"
                sh.write_formula(r_osf, col, f'IF({cl}{r_qty}=0,"-",{cl}{r_grs}/{cl}{r_qty})', ST_TL if q else ST_TEXT_MUTED, cached_val=osf_c)

            sh.write_formula(r_qty, 15, f"SUM(C{r_qty}:N{r_qty})", ST_INT_BOLD, cached_val=round(sum_q, 0))
            sh.write_formula(r_net, 15, f"SUM(C{r_net}:N{r_net})", ST_TL_BOLD, cached_val=round(sum_n, 2))
            sh.write_formula(r_grs, 15, f"SUM(C{r_grs}:N{r_grs})", ST_TL_BOLD, cached_val=round(sum_g, 2))
            osf_tot_c = round(sum_g / sum_q, 2) if sum_q else "-"
            sh.write_formula(r_osf, 15, f'IF(O{r_qty}=0,"-",O{r_grs}/O{r_qty})', ST_TL_BOLD if sum_q else ST_TEXT_MUTED, cached_val=osf_tot_c)
            r += 4
        r += 1

    _write_matrix_block(f"1. MARKA BAZLI AYLIK ÖZET — {year}", "Marka", "brand")
    _write_matrix_block(f"2. KANAL BAZLI AYLIK ÖZET — {year}", "Kanal", "channel_label")

    # Bolum 3: Marka x Kanal x Ay Duz Detay Tablosu (AutoFilter)
    r = sh.write_section_header(r, f"3. MARKA × KANAL × AY DETAY TABLOSU — {year} ({len(records)} satır • Filtreli)", 8)
    hdr_det = r
    sh.write_row(
        r,
        ["Marka", "Kanal", "Ay No", "Ay", "Adet", "Net Ciro (KDV H.)", "KDV Dahil Ciro", "KDV Dahil OSF"],
        [ST_TH_LEFT, ST_TH_LEFT, ST_TH_CENTER, ST_TH_CENTER, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT, ST_TH_RIGHT],
        height=23,
    )
    r += 1
    det_start = r
    for idx, rec in enumerate(sorted(records, key=lambda x: (x["brand"], x["channel_label"], x["month"]))):
        z = (idx % 2 == 1)
        q, n, g = rec["qty"], rec["net_sales"], rec["gross_sales"]
        mo = int(rec["month"])
        sh.write_row(
            r,
            [rec["brand"], rec["channel_label"], mo, MONTH_NAMES_TR.get(mo, str(mo)), round(q, 0), round(n, 2), round(g, 2)],
            [
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_ZEBRA if z else ST_TEXT,
                ST_TEXT_CENTER_ZEBRA if z else ST_TEXT_CENTER,
                ST_TEXT_CENTER_ZEBRA if z else ST_TEXT_CENTER,
                ST_INT_ZEBRA if z else ST_INT,
                ST_TL_ZEBRA if z else ST_TL,
                ST_TL_ZEBRA if z else ST_TL,
            ],
            height=18,
        )
        sh.write_formula(r, 8, f'IF(E{r}=0,"-",G{r}/E{r})', ST_TL if q else ST_TEXT_MUTED, cached_val=round(g / q, 2) if q else "-")
        r += 1
    det_end = r - 1
    if det_end >= det_start:
        sh.auto_filter = (hdr_det, 1, det_end, 8)
        sh.write_row(r, ["TOPLAM", f"{len(records)} satır", "", ""], [ST_TEXT_TOTAL] * 4, height=22)
        sh.write_formula(r, 5, f"SUM(E{det_start}:E{det_end})", ST_INT_TOTAL, cached_val=round(tot_q, 0))
        sh.write_formula(r, 6, f"SUM(F{det_start}:F{det_end})", ST_TL_TOTAL, cached_val=round(tot_n, 2))
        sh.write_formula(r, 7, f"SUM(G{det_start}:G{det_end})", ST_TL_TOTAL, cached_val=round(tot_g, 2))
        sh.write_formula(r, 8, f'IF(E{r}=0,"-",G{r}/E{r})', ST_TL_TOTAL if tot_q else ST_TEXT_TOTAL, cached_val=round(tot_osf, 2) if tot_q else "-")

    widths = {1: 24.0, 2: 18.0}
    for i in range(3, 16):
        widths[i] = 14.5
    sh.set_col_widths(widths)


def generate_excel_report(data: Dict[str, Any], out_path: Path) -> Path:
    wb = WorkbookWriter()
    _write_exec_summary_sheet(wb, data)
    _write_matrix_sheet(wb, data)
    _write_monthly_trend_sheet(wb, data)
    _write_srp_comparison_sheet(wb, data)

    hide_empty = bool(data.get("hide_empty_channel_sheets", False))
    for ch in data["fixed_channels"]:
        has_sales = any(x["channel_key"] == ch["key"] for x in data["period_lines"])
        if hide_empty and not has_sales:
            continue
        if ch["key"] == "HB_1P_Retail":
            _write_hb_1p_sheet(wb, data)
        else:
            _write_3p_or_d2c_channel_sheet(wb, ch, data)

    if data["has_other_channel"]:
        _write_3p_or_d2c_channel_sheet(
            wb,
            {"key": "Diger_Kanallar", "sheet": "Diger_Kanallar", "model": "3P Pazaryeri", "label": "Diğer Kanallar"},
            data,
        )
    if data.get("has_legacy_channel"):
        _write_3p_or_d2c_channel_sheet(
            wb,
            {"key": "Eski_Arsiv_3P", "sheet": "Eski_Arsiv_3P", "model": "3P Pazaryeri", "label": "Eski Takip Arşivi (3P+D2C)"},
            data,
        )

    _write_audit_and_raw_sheet(wb, data)

    # En sonda 3 yillik gecmis sayfasi (default olarak her raporda olusur)
    yh = data.get("yearly_history", {})
    for yr in (2026, 2025, 2024):
        _write_yearly_history_sheet(wb, yr, yh.get(yr, []))

    data["generated_sheets"] = [s.name for s in wb.sheets]
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_path))
    return out_path
