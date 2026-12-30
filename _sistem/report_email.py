# -*- coding: utf-8 -*-
"""
Outlook Desktop (Word HTML) ve Gmail uyumlu Yonetici Ozeti HTML + X-Unsent:1 .eml taslak ureticisi.
"""
from __future__ import annotations

from email import policy as email_policy
from email.message import EmailMessage
from html import escape as html_esc
from pathlib import Path
from typing import Any, Dict, List, Optional


def _tl(val: float) -> str:
    sign = "-" if val < 0 else ""
    s = f"{abs(val):,.0f}".replace(",", ".")
    return f"{sign}₺{s}"


def _int_tr(val: float) -> str:
    return f"{val:,.0f}".replace(",", ".")


def _pct(val: float) -> str:
    return f"%{val * 100:.1f}".replace(".", ",")


def _delta_badge(delta: Optional[float], label: str = "") -> str:
    if delta is None:
        return '<span style="color:#a1a1aa;">-</span>' if not label else ""
    pct = f"{delta * 100:+.1f}%".replace(".", ",")
    color = "#047857" if delta >= 0 else "#dc2626"
    bg = "#ecfdf5" if delta >= 0 else "#fef2f2"
    border = "#a7f3d0" if delta >= 0 else "#fecaca"
    txt = f"{html_esc(label)}: {pct}" if label else pct
    mt = "margin-top:6px;" if label else ""
    return (
        f'<span style="display:inline-block;{mt}padding:2px 8px;'
        f'background:{bg};color:{color};border:1px solid {border};'
        f'font-size:10.5px;font-weight:bold;border-radius:9999px;white-space:nowrap;">'
        f'{txt}</span>'
    )


def _distribution_bar_html(data: Dict[str, Any]) -> str:
    tot = data["tot_net"]
    if tot <= 0:
        return ""
    p1 = max(0.0, data["net_1p"] / tot * 100.0)
    p3 = max(0.0, data["net_3p"] / tot * 100.0)
    pd = max(0.0, 100.0 - p1 - p3) if data["net_d2c"] > 0 else 0.0
    if pd == 0.0 and p1 + p3 > 0:
        p3 = max(0.0, 100.0 - p1)

    segs: List[str] = []
    if p1 >= 0.5:
        segs.append(f'<td width="{p1:.1f}%" style="background:#006fee;height:8px;font-size:1px;line-height:8px;">&nbsp;</td>')
    if p3 >= 0.5:
        segs.append(f'<td width="{p3:.1f}%" style="background:#f5a524;height:8px;font-size:1px;line-height:8px;">&nbsp;</td>')
    if pd >= 0.5:
        segs.append(f'<td width="{pd:.1f}%" style="background:#17c964;height:8px;font-size:1px;line-height:8px;">&nbsp;</td>')
    if not segs:
        return ""

    return (
        f'<div style="margin:10px 4px 2px 4px;">'
        f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;border-radius:9999px;overflow:hidden;">'
        f'<tr>{"".join(segs)}</tr>'
        f'</table>'
        f'<div style="font-size:10.5px;color:#71717a;margin-top:5px;">'
        f'<span style="color:#006fee;font-weight:bold;">&#9679; 1P Retail: {_pct(data["net_1p"] / tot)}</span> &nbsp;&bull;&nbsp; '
        f'<span style="color:#b45309;font-weight:bold;">&#9679; 3P Pazaryeri: {_pct(data["net_3p"] / tot)}</span> &nbsp;&bull;&nbsp; '
        f'<span style="color:#047857;font-weight:bold;">&#9679; D2C Web: {_pct(data["net_d2c"] / tot)}</span>'
        f'</div></div>'
    )


def build_email_subject(data: Dict[str, Any]) -> str:
    prefix = data.get("report_title_prefix") or "Argos"
    return (
        f"[{prefix} • {data['mode_tr']} Satış Raporu] {data['period_label']}  |  "
        f"Net: {_tl(data['tot_net'])}  "
        f"(1P: {_pct(data['share_1p'])} / 3P+D2C: {_pct(data['share_3p_d2c'])})"
    )


def build_plain_summary(data: Dict[str, Any]) -> str:
    prefix = data.get("report_title_prefix") or "Argos"
    lines = [
        f"{prefix} - {data['mode_tr']} E-Ticaret Satış Raporu ({data['period_label']})",
        "-" * 60,
        f"Toplam Net Ciro (KDV Hariç) : {_tl(data['tot_net'])} ({_int_tr(data['tot_qty'])} adet)",
        f"Toplam Ciro (KDV Dahil)     : {_tl(data['tot_gross'])}",
        f"1P Retail (HB 1P)           : {_tl(data['net_1p'])} ({_pct(data['share_1p'])}, {_int_tr(data['qty_1p'])} adet)",
        f"3P Pazaryeri + D2C          : {_tl(data['net_3p'] + data['net_d2c'])} ({_pct(data['share_3p_d2c'])}, {_int_tr(data['qty_3p'] + data['qty_d2c'])} adet)",
        f"{data['month_label']} MTD   : {_tl(data['mtd_net'])} ({data['elapsed_days']}/{data['days_in_month']} gün)",
        f"Ay Sonu Tahmini (MTG)       : {_tl(data['mtg_net'])}",
    ]
    for msg in data.get("missing_sources", []):
        lines.append(f"[UYARI] {msg}")
    lines.append("")
    lines.append("Aktif Kanal & Satıcı Özeti:")
    for cr in data["channel_rows"]:
        if cr["is_zero"]:
            continue
        lines.append(
            f"  - [{cr['model']}] {cr['channel_label']} ({cr['seller']}): "
            f"{_int_tr(cr['qty'])} ad | {_tl(cr['net'])} | Pay {_pct(cr['share'])}"
        )
    lines.append("")
    lines.append("Detaylı ürün, marka, formüllü ve filtreli tablolar ekteki Excel dosyasındadır.")
    return "\n".join(lines)


def _tr_upper(text: str) -> str:
    return str(text).replace("i", "İ").replace("ı", "I").upper()


def build_html_body(data: Dict[str, Any], xlsx_name: str) -> str:
    prefix = _tr_upper(data.get("report_title_prefix") or "Argos")

    # Eksik kaynak uyari kutusu
    warn_html = ""
    if data.get("missing_sources"):
        w_items = "".join(f"<div>&#9888; <b>Veri Tamlık Uyarısı:</b> {html_esc(m)}</div>" for m in data["missing_sources"])
        warn_html = (
            f'<tr><td style="padding:10px 18px 0 18px;">'
            f'<div style="background:#fef3c7;color:#92400e;border-left:4px solid #d97706;'
            f'border-top:1px solid #fde68a;border-right:1px solid #fde68a;border-bottom:1px solid #fde68a;'
            f'padding:8px 12px;font-size:11.5px;">{w_items}</div></td></tr>'
        )

    # 1. Kanal & Satici Tablosu Satirlari (yalnizca aktif kanallar, 0 olanlar kompakt ozet)
    ch_trs: List[str] = []
    for g_key, g_label, g_bg, g_fg in (
        ("1P Retail", "1P RETAIL", "#eff6ff", "#006fee"),
        ("3P Pazaryeri", "3P PAZARYERİ KANALLARI", "#fffbeb", "#b45309"),
        ("D2C Online", "D2C ONLİNE (WEB SİTELERİ)", "#ecfdf5", "#047857"),
    ):
        g_rows = [x for x in data["channel_rows"] if x["model"] == g_key]
        active_rows = [x for x in g_rows if not x["is_zero"]]
        zero_labels: List[str] = []
        for zr in g_rows:
            if zr["is_zero"]:
                lbl = zr["seller"] if g_key == "D2C Online" else zr["channel_label"]
                if lbl not in zero_labels:
                    zero_labels.append(lbl)

        ch_trs.append(
            f'<tr><td colspan="7" style="background:{g_bg};color:{g_fg};font-weight:bold;'
            f'font-size:10.5px;padding:6px 10px;border-top:1px solid #e4e4e7;border-bottom:1px solid #e4e4e7;letter-spacing:0.4px;">'
            f'{html_esc(g_label)}</td></tr>'
        )
        for idx, cr in enumerate(active_rows):
            bg = "#ffffff" if idx % 2 == 0 else "#fafafa"
            osf_txt = _tl(cr["osf"]) if cr["osf"] is not None else "-"
            ch_trs.append(
                f'<tr style="background:{bg};color:#18181b;font-size:11.5px;">'
                f'<td style="padding:5px 10px;border-bottom:1px solid #f4f4f5;">{html_esc(cr["channel_label"])}</td>'
                f'<td style="padding:5px 10px;border-bottom:1px solid #f4f4f5;color:#52525b;">{html_esc(cr["seller"])}</td>'
                f'<td align="right" style="padding:5px 10px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_int_tr(cr["qty"])}</td>'
                f'<td align="right" style="padding:5px 10px;border-bottom:1px solid #f4f4f5;font-weight:bold;white-space:nowrap;">{_tl(cr["net"])}</td>'
                f'<td align="right" style="padding:5px 10px;border-bottom:1px solid #f4f4f5;color:#52525b;white-space:nowrap;">{_tl(cr["gross"])}</td>'
                f'<td align="right" style="padding:5px 10px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_pct(cr["share"])}</td>'
                f'<td align="right" style="padding:5px 10px;border-bottom:1px solid #f4f4f5;color:#52525b;white-space:nowrap;">{osf_txt}</td>'
                f'</tr>'
            )
        if zero_labels:
            ch_trs.append(
                f'<tr style="background:#ffffff;color:#71717a;font-size:10.5px;">'
                f'<td colspan="7" style="padding:5px 10px;border-bottom:1px solid #f4f4f5;font-style:italic;">'
                f'Satış olmayan kanallar (0): {html_esc(", ".join(zero_labels))}</td></tr>'
            )

        gq = sum(x["qty"] for x in g_rows)
        gn = sum(x["net"] for x in g_rows)
        gg = sum(x["gross"] for x in g_rows)
        g_share = (gn / data["tot_net"]) if data["tot_net"] else 0.0
        g_osf = _tl(gg / gq) if gq else "-"
        ch_trs.append(
            f'<tr style="background:#fafafa;color:#18181b;font-weight:bold;font-size:11.5px;">'
            f'<td colspan="2" style="padding:6px 10px;border-top:1px solid #e4e4e7;border-bottom:1px solid #d4d4d8;">{html_esc(g_key)} Ara Toplam</td>'
            f'<td align="right" style="padding:6px 10px;border-top:1px solid #e4e4e7;border-bottom:1px solid #d4d4d8;white-space:nowrap;">{_int_tr(gq)}</td>'
            f'<td align="right" style="padding:6px 10px;border-top:1px solid #e4e4e7;border-bottom:1px solid #d4d4d8;white-space:nowrap;">{_tl(gn)}</td>'
            f'<td align="right" style="padding:6px 10px;border-top:1px solid #e4e4e7;border-bottom:1px solid #d4d4d8;white-space:nowrap;">{_tl(gg)}</td>'
            f'<td align="right" style="padding:6px 10px;border-top:1px solid #e4e4e7;border-bottom:1px solid #d4d4d8;white-space:nowrap;">{_pct(g_share)}</td>'
            f'<td align="right" style="padding:6px 10px;border-top:1px solid #e4e4e7;border-bottom:1px solid #d4d4d8;white-space:nowrap;">{g_osf}</td>'
            f'</tr>'
        )

    tot_osf = _tl(data["tot_gross"] / data["tot_qty"]) if data["tot_qty"] else "-"
    ch_trs.append(
        f'<tr style="background:#f4f4f5;color:#18181b;font-weight:bold;font-size:12px;">'
        f'<td colspan="2" style="padding:8px 10px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;">GENEL TOPLAM (1P + 3P + D2C)</td>'
        f'<td align="right" style="padding:8px 10px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_int_tr(data["tot_qty"])}</td>'
        f'<td align="right" style="padding:8px 10px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_tl(data["tot_net"])}</td>'
        f'<td align="right" style="padding:8px 10px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_tl(data["tot_gross"])}</td>'
        f'<td align="right" style="padding:8px 10px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">%100,0</td>'
        f'<td align="right" style="padding:8px 10px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{tot_osf}</td>'
        f'</tr>'
    )

    # 2. Marka Performans Tablosu (Pay % + DoD dahil)
    br_trs: List[str] = []
    for idx, br in enumerate(data["brand_rows"]):
        bg = "#ffffff" if idx % 2 == 0 else "#fafafa"
        is_z = (br["qty_tot"] == 0 and br["net_tot"] == 0 and br["mtd_net"] == 0)
        color = "#a1a1aa" if is_z else "#18181b"
        osf_s = _tl(br["osf"]) if br["osf"] is not None else "-"
        share_s = _pct(br.get("share", 0.0)) if br["net_tot"] > 0 else "-"
        dod_html = _delta_badge(br.get("delta_net"))
        br_trs.append(
            f'<tr style="background:{bg};color:{color};font-size:11.5px;">'
            f'<td style="padding:5px 8px;border-bottom:1px solid #f4f4f5;font-weight:bold;">{html_esc(br["brand"])}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_tl(br["net_1p"])}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_tl(br["net_3p"])}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_int_tr(br["qty_tot"])}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;font-weight:bold;white-space:nowrap;">{_tl(br["net_tot"])}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{share_s}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{dod_html}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;color:#52525b;white-space:nowrap;">{osf_s}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_tl(br["mtd_net"])}</td>'
            f'<td align="right" style="padding:5px 8px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_tl(br["mtg_net"])}</td>'
            f'</tr>'
        )
    bm_tot_1p = sum(x["net_1p"] for x in data["brand_rows"])
    bm_tot_3p = sum(x["net_3p"] for x in data["brand_rows"])
    bm_tot_q = sum(x["qty_tot"] for x in data["brand_rows"])
    bm_tot_n = sum(x["net_tot"] for x in data["brand_rows"])
    bm_tot_mtd = sum(x["mtd_net"] for x in data["brand_rows"])
    bm_tot_mtg = sum(x["mtg_net"] for x in data["brand_rows"])
    br_trs.append(
        f'<tr style="background:#f4f4f5;color:#18181b;font-weight:bold;font-size:11.5px;">'
        f'<td style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;">TOPLAM</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_tl(bm_tot_1p)}</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_tl(bm_tot_3p)}</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_int_tr(bm_tot_q)}</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_tl(bm_tot_n)}</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">%100,0</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_delta_badge(data["delta_net"])}</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{tot_osf}</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_tl(bm_tot_mtd)}</td>'
        f'<td align="right" style="padding:7px 8px;border-top:2px solid #18181b;border-bottom:2px solid #18181b;white-space:nowrap;">{_tl(bm_tot_mtg)}</td>'
        f'</tr>'
    )

    # 3. Top 10 SKU Tablosu
    top_trs: List[str] = []
    for idx, sk in enumerate(data["top_skus"][:10], start=1):
        bg = "#ffffff" if idx % 2 == 1 else "#fafafa"
        short_name = sk["product_name"][:52] + ("..." if len(sk["product_name"]) > 52 else "")
        srp_badge = ""
        if sk.get("srp_status") == "KAMPANYA ALTI":
            cp = sk.get("camp_pct")
            cp_txt = f" ({cp * 100:+.1f}%)".replace(".", ",") if cp is not None else ""
            srp_badge = (
                f' <span style="display:inline-block;padding:1px 7px;background:#fef2f2;color:#dc2626;'
                f'border:1px solid #fecaca;font-size:9.5px;font-weight:bold;border-radius:9999px;white-space:nowrap;">KAMPANYA ALTI{cp_txt}</span>'
            )
        osf_sku = _tl(sk["gross"] / sk["qty"]) if sk["qty"] else "-"
        top_trs.append(
            f'<tr style="background:{bg};color:#18181b;font-size:11px;">'
            f'<td align="center" style="padding:5px 6px;border-bottom:1px solid #f4f4f5;font-weight:bold;color:#71717a;">{idx}</td>'
            f'<td style="padding:5px 6px;border-bottom:1px solid #f4f4f5;font-weight:bold;">{html_esc(sk["brand"])}</td>'
            f'<td style="padding:5px 6px;border-bottom:1px solid #f4f4f5;color:#52525b;">{html_esc(sk["channel_label"])}</td>'
            f'<td style="padding:5px 6px;border-bottom:1px solid #f4f4f5;">{html_esc(short_name)}{srp_badge}</td>'
            f'<td align="right" style="padding:5px 6px;border-bottom:1px solid #f4f4f5;white-space:nowrap;">{_int_tr(sk["qty"])}</td>'
            f'<td align="right" style="padding:5px 6px;border-bottom:1px solid #f4f4f5;color:#52525b;white-space:nowrap;">{osf_sku}</td>'
            f'<td align="right" style="padding:5px 6px;border-bottom:1px solid #f4f4f5;font-weight:bold;white-space:nowrap;">{_tl(sk["net"])}</td>'
            f'</tr>'
        )

    # 4. Otomatik Operasyonel Notlar
    notes: List[str] = []
    canc_cnt = sum(a["row_count"] for a in data["audits"] if a["event_type"] == "cancelled_order")
    canc_amt = sum(a["net_amount"] for a in data["audits"] if a["event_type"] == "cancelled_order")
    if canc_cnt > 0:
        notes.append(f"<b>İptal Temizliği:</b> {canc_cnt} adet 'İptal Edildi' satırı ({_tl(canc_amt)}) rapordan otomatik çıkarılmıştır.")
    rec_cnt = sum(a["row_count"] for a in data["audits"] if a["event_type"] == "recovered_sku")
    if rec_cnt > 0:
        notes.append(f"<b>SKU Kurtarma:</b> Entegra'da 'Tanımsız.' gelen {rec_cnt} satır Mağaza Ürün Kodu ile eşleştirilmiştir.")
    rets = [a for a in data["audits"] if a["event_type"] == "qlik_return"]
    if rets:
        ret_tot = sum(a["net_amount"] for a in rets)
        notes.append(f"<b>1P İadeler:</b> HB Retail'de {len(rets)} SKU'da toplam {_tl(ret_tot)} net iade yansımıştır.")
    new_skus = [a for a in data["audits"] if a["event_type"] in ("qlik_new_sku", "qlik_new_ezviz_sku")]
    if new_skus:
        notes.append(f"<b>Dikkat:</b> config.json allowlist dışında tanımlı olmayan {len(new_skus)} yeni 1P SKU tespit edildi (Kontrol sekmesine bakınız).")
    unk_ch = [a for a in data["audits"] if a["event_type"] == "unknown_channel"]
    if unk_ch:
        notes.append("<b>Yeni Kanal:</b> Sabit listede olmayan Entegra kaynağı tespit edildi ve <i>Diger_Kanallar</i> sekmesine eklendi.")
    srp_alerts = [s for s in data.get("srp_rows", []) if s["status"] == "KAMPANYA ALTI"]
    if srp_alerts:
        top_a = srp_alerts[:3]
        sample = ", ".join(
            f"{html_esc(s['brand'])} ({html_esc(s['channel_label'])}): %{s['camp_pct']*100:.1f}".replace(".", ",")
            for s in top_a
        )
        notes.append(
            f"<b>SRP Fiyat Uyarısı (KDV Dahil):</b> Kampanya SRP'sinin %2'den fazla altında satılan <b>{len(srp_alerts)}</b> ürün/kanal kaydı var "
            f"({sample} — detay: <i>04_SRP_Karsilastirma</i>)."
        )

    notes_html = ""
    if notes:
        items = "".join(f'<li style="margin:3px 0;">{n}</li>' for n in notes)
        notes_html = (
            f'<div style="margin-top:16px;padding:12px 14px;background:#fafafa;border-left:4px solid #18181b;'
            f'border-top:1px solid #e4e4e7;border-right:1px solid #e4e4e7;border-bottom:1px solid #e4e4e7;'
            f'border-radius:8px;font-size:11.5px;color:#3f3f46;">'
            f'<div style="font-weight:bold;color:#18181b;margin-bottom:4px;">Operasyonel Notlar</div>'
            f'<ul style="margin:0;padding-left:18px;">{items}</ul></div>'
        )

    delta_html = _delta_badge(data["delta_net"], data["prev_label"])
    bar_html = _distribution_bar_html(data)

    # Dinamik sekme listesi
    sheets = data.get("generated_sheets") or [
        "01_Yonetici_Ozeti", "02_Marka_Kanal_Matrisi", "03_Aylik_Gunluk_Trend",
        *(["04_SRP_Karsilastirma"] if data.get("srp_rows") else []),
        "Kanal Sekmeleri", "Kontrol_ve_Ham_Veri",
    ]
    sheets_html = " &bull; ".join(f"<i>{html_esc(s)}</i>" for s in sheets)

    return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<title>{html_esc(build_email_subject(data))}</title>
</head>
<body style="margin:0;padding:16px;background:#f4f4f5;font-family:'Segoe UI',Inter,Arial,sans-serif;color:#18181b;">
  <table role="presentation" width="740" align="center" cellpadding="0" cellspacing="0" style="width:740px;max-width:100%;background:#ffffff;border:1px solid #e4e4e7;border-radius:12px;overflow:hidden;border-collapse:separate;">
    <!-- BASLIK BANDI -->
    <tr>
      <td style="background:#18181b;color:#ffffff;padding:18px 22px;">
        <div style="font-size:17px;font-weight:bold;letter-spacing:0.2px;">{prefix} &nbsp;|&nbsp; {html_esc(data['mode_tr'].upper())} SATIŞ RAPORU</div>
        <div style="font-size:11.5px;color:#a1a1aa;margin-top:6px;">
          <span style="display:inline-block;padding:2px 8px;background:#27272a;color:#f4f4f5;border:1px solid #3f3f46;border-radius:9999px;font-weight:bold;">{html_esc(data['period_label'])}</span>
          &nbsp;&bull;&nbsp; Ay İçi Kapsam: <b style="color:#e4e4e7;">{html_esc(data['month_label'])}</b> ({data['elapsed_days']}/{data['days_in_month']} gün)
          &nbsp;&bull;&nbsp; Ek: {html_esc(xlsx_name)}
        </div>
      </td>
    </tr>
    {warn_html}

    <!-- 4 KPI KARTI + DAGILIM BARI -->
    <tr>
      <td style="padding:16px 16px 8px 16px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate;border-spacing:6px 0;">
          <tr>
            <td width="25%" valign="top" style="background:#ffffff;border:1px solid #e4e4e7;border-top:3px solid #18181b;border-radius:10px;padding:11px 11px;">
              <div style="font-size:9.5px;font-weight:bold;color:#71717a;text-transform:uppercase;letter-spacing:0.4px;">Toplam Net Ciro (KDV H.)</div>
              <div style="font-size:19px;font-weight:bold;color:#18181b;margin-top:5px;white-space:nowrap;">{_tl(data['tot_net'])}</div>
              <div style="font-size:10px;color:#71717a;margin-top:3px;">KDV D.: {_tl(data['tot_gross'])} &bull; {_int_tr(data['tot_qty'])} ad</div>
              {delta_html}
            </td>
            <td width="25%" valign="top" style="background:#ffffff;border:1px solid #e4e4e7;border-top:3px solid #006fee;border-radius:10px;padding:11px 11px;">
              <div style="font-size:9.5px;font-weight:bold;color:#006fee;text-transform:uppercase;letter-spacing:0.4px;">1P Retail (HB 1P)</div>
              <div style="font-size:19px;font-weight:bold;color:#18181b;margin-top:5px;white-space:nowrap;">{_tl(data['net_1p'])}</div>
              <div style="font-size:10px;color:#71717a;margin-top:3px;">Pay: <b style="color:#18181b;">{_pct(data['share_1p'])}</b> &bull; {_int_tr(data['qty_1p'])} ad</div>
            </td>
            <td width="25%" valign="top" style="background:#ffffff;border:1px solid #e4e4e7;border-top:3px solid #f5a524;border-radius:10px;padding:11px 11px;">
              <div style="font-size:9.5px;font-weight:bold;color:#b45309;text-transform:uppercase;letter-spacing:0.4px;">3P Pazaryeri + D2C</div>
              <div style="font-size:19px;font-weight:bold;color:#18181b;margin-top:5px;white-space:nowrap;">{_tl(data['net_3p'] + data['net_d2c'])}</div>
              <div style="font-size:10px;color:#71717a;margin-top:3px;">Pay: <b style="color:#18181b;">{_pct(data['share_3p_d2c'])}</b> &bull; 3P: {_tl(data['net_3p'])}</div>
              <div style="font-size:10px;color:#047857;margin-top:1px;">D2C Web: {_tl(data['net_d2c'])}</div>
            </td>
            <td width="25%" valign="top" style="background:#ffffff;border:1px solid #e4e4e7;border-top:3px solid #17c964;border-radius:10px;padding:11px 11px;">
              <div style="font-size:9.5px;font-weight:bold;color:#047857;text-transform:uppercase;letter-spacing:0.4px;">{html_esc(data['month_label'])} MTD / MTG</div>
              <div style="font-size:19px;font-weight:bold;color:#18181b;margin-top:5px;white-space:nowrap;">{_tl(data['mtd_net'])}</div>
              <div style="font-size:10px;color:#047857;margin-top:3px;">Ay Sonu MTG: <b>{_tl(data['mtg_net'])}</b></div>
              <div style="font-size:9.5px;color:#71717a;margin-top:1px;">({data['elapsed_days']}/{data['days_in_month']} gün hızı)</div>
            </td>
          </tr>
        </table>
        {bar_html}
      </td>
    </tr>

    <!-- TABLO 1: KANAL & SATICI -->
    <tr>
      <td style="padding:12px 22px 6px 22px;">
        <div style="font-size:13px;font-weight:bold;color:#18181b;border-bottom:1px solid #e4e4e7;padding-bottom:6px;margin-bottom:8px;">
          1. Kanal ve Satıcı Bazlı Satış Özeti (1P / 3P / D2C)
        </div>
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;border:1px solid #e4e4e7;">
          <tr style="background:#f4f4f5;color:#52525b;font-size:10.5px;font-weight:bold;text-transform:uppercase;">
            <th align="left" style="padding:7px 10px;border-bottom:1px solid #e4e4e7;">Kanal</th>
            <th align="left" style="padding:7px 10px;border-bottom:1px solid #e4e4e7;">Satıcı / Mağaza</th>
            <th align="right" style="padding:7px 10px;border-bottom:1px solid #e4e4e7;">Adet</th>
            <th align="right" style="padding:7px 10px;border-bottom:1px solid #e4e4e7;">Net Ciro (KDV H.)</th>
            <th align="right" style="padding:7px 10px;border-bottom:1px solid #e4e4e7;">KDV Dahil</th>
            <th align="right" style="padding:7px 10px;border-bottom:1px solid #e4e4e7;">Pay</th>
            <th align="right" style="padding:7px 10px;border-bottom:1px solid #e4e4e7;">OSF (KDV D.)</th>
          </tr>
          {"".join(ch_trs)}
        </table>
      </td>
    </tr>

    <!-- TABLO 2: MARKA PERFORMANSI -->
    <tr>
      <td style="padding:16px 22px 6px 22px;">
        <div style="font-size:13px;font-weight:bold;color:#18181b;border-bottom:1px solid #e4e4e7;padding-bottom:6px;margin-bottom:8px;">
          2. Marka Performans Özeti ({html_esc(data['mode_tr'])} + {html_esc(data['month_label'])} MTD &amp; Dinamik MTG)
        </div>
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;border:1px solid #e4e4e7;">
          <tr style="background:#f4f4f5;color:#52525b;font-size:10px;font-weight:bold;text-transform:uppercase;">
            <th align="left" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">Marka</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">1P Net</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">3P+D2C Net</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">Adet</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">Toplam Net</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">Pay</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">Önceki Gün</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">OSF (KDV D.)</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">MTD Net</th>
            <th align="right" style="padding:7px 8px;border-bottom:1px solid #e4e4e7;">MTG Tahmin</th>
          </tr>
          {"".join(br_trs)}
        </table>
      </td>
    </tr>

    <!-- TABLO 3: TOP 10 SKU -->
    <tr>
      <td style="padding:16px 22px 6px 22px;">
        <div style="font-size:13px;font-weight:bold;color:#18181b;border-bottom:1px solid #e4e4e7;padding-bottom:6px;margin-bottom:8px;">
          3. Günün En Çok Ciro Yapan İlk 10 Ürünü
        </div>
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;border:1px solid #e4e4e7;">
          <tr style="background:#f4f4f5;color:#52525b;font-size:10.5px;font-weight:bold;text-transform:uppercase;">
            <th align="center" width="28" style="padding:6px 6px;border-bottom:1px solid #e4e4e7;">#</th>
            <th align="left" style="padding:6px 6px;border-bottom:1px solid #e4e4e7;">Marka</th>
            <th align="left" style="padding:6px 6px;border-bottom:1px solid #e4e4e7;">Kanal</th>
            <th align="left" style="padding:6px 6px;border-bottom:1px solid #e4e4e7;">Ürün Adı</th>
            <th align="right" style="padding:6px 6px;border-bottom:1px solid #e4e4e7;">Adet</th>
            <th align="right" style="padding:6px 6px;border-bottom:1px solid #e4e4e7;">OSF (KDV D.)</th>
            <th align="right" style="padding:6px 6px;border-bottom:1px solid #e4e4e7;">Net Ciro</th>
          </tr>
          {"".join(top_trs)}
        </table>
        {notes_html}
      </td>
    </tr>

    <!-- ALT BILGI -->
    <tr>
      <td style="padding:14px 22px 18px 22px;font-size:10.5px;color:#71717a;border-top:1px solid #e4e4e7;background:#fafafa;">
        <b>Ekteki Excel Sekmeleri ({html_esc(xlsx_name)}):</b> {sheets_html}.
        <div style="margin-top:4px;color:#a1a1aa;">
          Metodoloji: OSF = KDV Dahil Ciro / Adet &bull; MTG = (MTD / {data['elapsed_days']} gün) &times; {data['days_in_month']} gün &bull;
          Veri Kaynağı: {html_esc(data.get('source_summary', '-'))}. Tüm tutarlar aksi belirtilmedikçe KDV Hariç Net Satış bazındadır.
        </div>
      </td>
    </tr>
  </table>
</body>
</html>
"""


def generate_email_outputs(
    data: Dict[str, Any],
    config: Dict[str, Any],
    xlsx_path: Path,
    eml_path: Path,
    html_path: Path,
) -> Dict[str, Path]:
    html_body = build_html_body(data, xlsx_path.name)
    plain_body = build_plain_summary(data)
    subject = build_email_subject(data)

    html_path.parent.mkdir(parents=True, exist_ok=True)
    html_path.write_text(html_body, encoding="utf-8")

    email_cfg = config.get("email", {})
    msg = EmailMessage()
    msg["Subject"] = subject
    if email_cfg.get("from"):
        msg["From"] = email_cfg["from"]
    if email_cfg.get("to"):
        msg["To"] = ", ".join(email_cfg["to"])
    if email_cfg.get("cc"):
        msg["Cc"] = ", ".join(email_cfg["cc"])
    # Outlook'ta cift tiklandiginda dogrudan "Gonder" butonu aktif taslak olarak acar
    msg["X-Unsent"] = "1"

    msg.set_content(plain_body, subtype="plain", charset="utf-8", cte="base64")
    msg.add_alternative(html_body, subtype="html", charset="utf-8", cte="base64")

    with open(xlsx_path, "rb") as f:
        xlsx_bytes = f.read()
    msg.add_attachment(
        xlsx_bytes,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=xlsx_path.name,
    )

    eml_path.write_bytes(msg.as_bytes(policy=email_policy.SMTP))
    return {"html": html_path, "eml": eml_path}
