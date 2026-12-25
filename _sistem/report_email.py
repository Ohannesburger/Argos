# -*- coding: utf-8 -*-
"""
Outlook Desktop (Word HTML) ve Gmail uyumlu Yonetici Ozeti HTML + X-Unsent:1 .eml taslak ureticisi.
"""
from __future__ import annotations

from email import policy as email_policy
from email.message import EmailMessage
from html import escape as html_esc
from pathlib import Path
from typing import Any, Dict, List


def _tl(val: float) -> str:
    sign = "-" if val < 0 else ""
    s = f"{abs(val):,.0f}".replace(",", ".")
    return f"{sign}₺{s}"


def _int_tr(val: float) -> str:
    return f"{val:,.0f}".replace(",", ".")


def _pct(val: float) -> str:
    return f"%{val * 100:.1f}".replace(".", ",")


def _delta_badge(delta: Any, label: str) -> str:
    if delta is None:
        return ""
    pct = f"{delta * 100:+.1f}%".replace(".", ",")
    color = "#15803d" if delta >= 0 else "#b91c1c"
    bg = "#dcfce7" if delta >= 0 else "#fee2e2"
    return (
        f'<span style="display:inline-block;margin-top:4px;padding:1px 6px;'
        f'background:{bg};color:{color};font-size:10.5px;font-weight:bold;border-radius:3px;">'
        f'{html_esc(label)}: {pct}</span>'
    )


def build_email_subject(data: Dict[str, Any]) -> str:
    return (
        f"[{data['mode_tr']} Satış Raporu] {data['period_label']}  |  "
        f"Net: {_tl(data['tot_net'])}  "
        f"(1P: {_pct(data['share_1p'])} / 3P+D2C: {_pct(data['share_3p_d2c'])})"
    )


def build_plain_summary(data: Dict[str, Any]) -> str:
    lines = [
        f"Argos - {data['mode_tr']} E-Ticaret Satış Raporu ({data['period_label']})",
        "-" * 60,
        f"Toplam Net Ciro (KDV Hariç) : {_tl(data['tot_net'])} ({_int_tr(data['tot_qty'])} adet)",
        f"Toplam Ciro (KDV Dahil)     : {_tl(data['tot_gross'])}",
        f"1P Retail (HB 1P)           : {_tl(data['net_1p'])} ({_pct(data['share_1p'])}, {_int_tr(data['qty_1p'])} adet)",
        f"3P Pazaryeri + D2C          : {_tl(data['net_3p'] + data['net_d2c'])} ({_pct(data['share_3p_d2c'])}, {_int_tr(data['qty_3p'] + data['qty_d2c'])} adet)",
        f"{data['month_label']} MTD   : {_tl(data['mtd_net'])} ({data['elapsed_days']}/{data['days_in_month']} gün)",
        f"Ay Sonu Tahmini (MTG)       : {_tl(data['mtg_net'])}",
        "",
        "Kanal & Satıcı Özeti:",
    ]
    for cr in data["channel_rows"]:
        lines.append(
            f"  - [{cr['model']}] {cr['channel_label']} ({cr['seller']}): "
            f"{_int_tr(cr['qty'])} ad | {_tl(cr['net'])} | Pay {_pct(cr['share'])}"
        )
    lines.append("")
    lines.append("Detaylı ürün, marka ve kanal tabloları ekteki Excel dosyasındadır.")
    return "\n".join(lines)


def build_html_body(data: Dict[str, Any], xlsx_name: str) -> str:
    # 1. Kanal & Satici Tablosu Satirlari
    ch_trs: List[str] = []
    for g_key, g_label, g_bg, g_fg in (
        ("1P Retail", "1P RETAIL", "#dbeafe", "#1e3a8a"),
        ("3P Pazaryeri", "3P PAZARYERİ KANALLARI", "#fef3c7", "#92400e"),
        ("D2C Online", "D2C ONLİNE (WEB SİTELERİ)", "#dcfce7", "#14532d"),
    ):
        g_rows = [x for x in data["channel_rows"] if x["model"] == g_key]
        ch_trs.append(
            f'<tr><td colspan="7" style="background:{g_bg};color:{g_fg};font-weight:bold;'
            f'font-size:11px;padding:5px 8px;border:1px solid #cbd5e1;letter-spacing:0.3px;">'
            f'{html_esc(g_label)}</td></tr>'
        )
        for idx, cr in enumerate(g_rows):
            bg = "#ffffff" if idx % 2 == 0 else "#f8fafc"
            color = "#94a3b8" if cr["is_zero"] else "#1e293b"
            osf_txt = _tl(cr["osf"]) if cr["osf"] is not None else "-"
            ch_trs.append(
                f'<tr style="background:{bg};color:{color};font-size:11.5px;">'
                f'<td style="padding:4px 8px;border:1px solid #e2e8f0;">{html_esc(cr["channel_label"])}</td>'
                f'<td style="padding:4px 8px;border:1px solid #e2e8f0;">{html_esc(cr["seller"])}</td>'
                f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_int_tr(cr["qty"])}</td>'
                f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_tl(cr["net"])}</td>'
                f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_tl(cr["gross"])}</td>'
                f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_pct(cr["share"])}</td>'
                f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{osf_txt}</td>'
                f'</tr>'
            )
        gq = sum(x["qty"] for x in g_rows)
        gn = sum(x["net"] for x in g_rows)
        gg = sum(x["gross"] for x in g_rows)
        g_share = (gn / data["tot_net"]) if data["tot_net"] else 0.0
        g_osf = _tl(gg / gq) if gq else "-"
        ch_trs.append(
            f'<tr style="background:#f1f5f9;color:#0f172a;font-weight:bold;font-size:11.5px;">'
            f'<td colspan="2" style="padding:5px 8px;border:1px solid #cbd5e1;">{html_esc(g_key)} Ara Toplam</td>'
            f'<td align="right" style="padding:5px 8px;border:1px solid #cbd5e1;white-space:nowrap;">{_int_tr(gq)}</td>'
            f'<td align="right" style="padding:5px 8px;border:1px solid #cbd5e1;white-space:nowrap;">{_tl(gn)}</td>'
            f'<td align="right" style="padding:5px 8px;border:1px solid #cbd5e1;white-space:nowrap;">{_tl(gg)}</td>'
            f'<td align="right" style="padding:5px 8px;border:1px solid #cbd5e1;white-space:nowrap;">{_pct(g_share)}</td>'
            f'<td align="right" style="padding:5px 8px;border:1px solid #cbd5e1;white-space:nowrap;">{g_osf}</td>'
            f'</tr>'
        )

    tot_osf = _tl(data["tot_gross"] / data["tot_qty"]) if data["tot_qty"] else "-"
    ch_trs.append(
        f'<tr style="background:#e2e8f0;color:#0f172a;font-weight:bold;font-size:12px;">'
        f'<td colspan="2" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;">GENEL TOPLAM (1P + 3P + D2C)</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_int_tr(data["tot_qty"])}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_tl(data["tot_net"])}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_tl(data["tot_gross"])}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">%100,0</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{tot_osf}</td>'
        f'</tr>'
    )

    # 2. Marka Performans Tablosu
    br_trs: List[str] = []
    for idx, br in enumerate(data["brand_rows"]):
        bg = "#ffffff" if idx % 2 == 0 else "#f8fafc"
        is_z = (br["qty_tot"] == 0 and br["net_tot"] == 0 and br["mtd_net"] == 0)
        color = "#94a3b8" if is_z else "#1e293b"
        osf_s = _tl(br["osf"]) if br["osf"] is not None else "-"
        br_trs.append(
            f'<tr style="background:{bg};color:{color};font-size:11.5px;">'
            f'<td style="padding:4px 8px;border:1px solid #e2e8f0;font-weight:bold;">{html_esc(br["brand"])}</td>'
            f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_tl(br["net_1p"])}</td>'
            f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_tl(br["net_3p"])}</td>'
            f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_int_tr(br["qty_tot"])}</td>'
            f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;font-weight:bold;white-space:nowrap;">{_tl(br["net_tot"])}</td>'
            f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{osf_s}</td>'
            f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_tl(br["mtd_net"])}</td>'
            f'<td align="right" style="padding:4px 8px;border:1px solid #e2e8f0;white-space:nowrap;">{_tl(br["mtg_net"])}</td>'
            f'</tr>'
        )
    bm_tot_1p = sum(x["net_1p"] for x in data["brand_rows"])
    bm_tot_3p = sum(x["net_3p"] for x in data["brand_rows"])
    bm_tot_q = sum(x["qty_tot"] for x in data["brand_rows"])
    bm_tot_n = sum(x["net_tot"] for x in data["brand_rows"])
    bm_tot_mtd = sum(x["mtd_net"] for x in data["brand_rows"])
    bm_tot_mtg = sum(x["mtg_net"] for x in data["brand_rows"])
    br_trs.append(
        f'<tr style="background:#e2e8f0;color:#0f172a;font-weight:bold;font-size:11.5px;">'
        f'<td style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;">TOPLAM</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_tl(bm_tot_1p)}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_tl(bm_tot_3p)}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_int_tr(bm_tot_q)}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_tl(bm_tot_n)}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{tot_osf}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_tl(bm_tot_mtd)}</td>'
        f'<td align="right" style="padding:6px 8px;border-top:2px solid #1b365d;border-bottom:2px solid #1b365d;border-left:1px solid #cbd5e1;border-right:1px solid #cbd5e1;white-space:nowrap;">{_tl(bm_tot_mtg)}</td>'
        f'</tr>'
    )

    # 3. Top 8 SKU Tablosu
    top_trs: List[str] = []
    for idx, sk in enumerate(data["top_skus"][:8], start=1):
        bg = "#ffffff" if idx % 2 == 1 else "#f8fafc"
        short_name = sk["product_name"][:55] + ("..." if len(sk["product_name"]) > 55 else "")
        top_trs.append(
            f'<tr style="background:{bg};color:#1e293b;font-size:11px;">'
            f'<td align="center" style="padding:4px 6px;border:1px solid #e2e8f0;font-weight:bold;">{idx}</td>'
            f'<td style="padding:4px 6px;border:1px solid #e2e8f0;">{html_esc(sk["brand"])}</td>'
            f'<td style="padding:4px 6px;border:1px solid #e2e8f0;">{html_esc(sk["channel_label"])}</td>'
            f'<td style="padding:4px 6px;border:1px solid #e2e8f0;">{html_esc(short_name)}</td>'
            f'<td align="right" style="padding:4px 6px;border:1px solid #e2e8f0;white-space:nowrap;">{_int_tr(sk["qty"])}</td>'
            f'<td align="right" style="padding:4px 6px;border:1px solid #e2e8f0;font-weight:bold;white-space:nowrap;">{_tl(sk["net"])}</td>'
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
    new_skus = [a for a in data["audits"] if a["event_type"] == "qlik_new_sku"]
    if new_skus:
        notes.append(f"<b>Dikkat:</b> config.json allowlist dışında tanımlı olmayan {len(new_skus)} yeni 1P SKU tespit edildi (Kontrol sekmesine bakınız).")
    unk_ch = [a for a in data["audits"] if a["event_type"] == "unknown_channel"]
    if unk_ch:
        notes.append(f"<b>Yeni Kanal:</b> Sabit listede olmayan Entegra kaynağı tespit edildi ve <i>Diger_Kanallar</i> sekmesine eklendi.")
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
            f'<div style="margin-top:16px;padding:10px 14px;background:#f8fafc;border-left:4px solid #2c5282;'
            f'border-top:1px solid #e2e8f0;border-right:1px solid #e2e8f0;border-bottom:1px solid #e2e8f0;'
            f'font-size:11.5px;color:#334155;">'
            f'<div style="font-weight:bold;color:#1b365d;margin-bottom:4px;">Operasyonel Notlar</div>'
            f'<ul style="margin:0;padding-left:18px;">{items}</ul></div>'
        )

    delta_html = _delta_badge(data["delta_net"], data["prev_label"])

    return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<title>{html_esc(build_email_subject(data))}</title>
</head>
<body style="margin:0;padding:16px;background:#f1f5f9;font-family:'Segoe UI',Arial,sans-serif;color:#1e293b;">
  <table role="presentation" width="820" align="center" cellpadding="0" cellspacing="0" style="width:820px;max-width:100%;background:#ffffff;border:1px solid #cbd5e1;border-collapse:collapse;">
    <!-- BASLIK BANDI -->
    <tr>
      <td style="background:#1b365d;color:#ffffff;padding:18px 22px;">
        <div style="font-size:18px;font-weight:bold;letter-spacing:0.3px;">ARGOS  |  {html_esc(data['mode_tr'].upper())} SATIŞ RAPORU</div>
        <div style="font-size:12px;color:#d9e2ec;margin-top:4px;">
          Dönem: <b>{html_esc(data['period_label'])}</b> &nbsp;&bull;&nbsp;
          Ay İçi Kapsam: {html_esc(data['month_label'])} ({data['elapsed_days']}/{data['days_in_month']} gün) &nbsp;&bull;&nbsp;
          Ek: {html_esc(xlsx_name)}
        </div>
      </td>
    </tr>

    <!-- 4 KPI KARTI -->
    <tr>
      <td style="padding:16px 18px 8px 18px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:separate;border-spacing:8px 0;">
          <tr>
            <td width="25%" valign="top" style="background:#f0f4f8;border:1px solid #cbd5e1;padding:10px 12px;">
              <div style="font-size:10px;font-weight:bold;color:#475569;text-transform:uppercase;">Toplam Net Ciro (KDV H.)</div>
              <div style="font-size:19px;font-weight:bold;color:#1b365d;margin-top:4px;white-space:nowrap;">{_tl(data['tot_net'])}</div>
              <div style="font-size:10.5px;color:#64748b;margin-top:2px;">KDV D.: {_tl(data['tot_gross'])} &bull; {_int_tr(data['tot_qty'])} ad</div>
              {delta_html}
            </td>
            <td width="25%" valign="top" style="background:#eff6ff;border:1px solid #bfdbfe;padding:10px 12px;">
              <div style="font-size:10px;font-weight:bold;color:#1e40af;text-transform:uppercase;">1P Retail (HB 1P)</div>
              <div style="font-size:19px;font-weight:bold;color:#1e3a8a;margin-top:4px;white-space:nowrap;">{_tl(data['net_1p'])}</div>
              <div style="font-size:10.5px;color:#3b82f6;margin-top:2px;">Pay: <b>{_pct(data['share_1p'])}</b> &bull; {_int_tr(data['qty_1p'])} ad</div>
            </td>
            <td width="25%" valign="top" style="background:#fffbeb;border:1px solid #fde68a;padding:10px 12px;">
              <div style="font-size:10px;font-weight:bold;color:#92400e;text-transform:uppercase;">3P Pazaryeri + D2C</div>
              <div style="font-size:19px;font-weight:bold;color:#78350f;margin-top:4px;white-space:nowrap;">{_tl(data['net_3p'] + data['net_d2c'])}</div>
              <div style="font-size:10.5px;color:#b45309;margin-top:2px;">Pay: <b>{_pct(data['share_3p_d2c'])}</b> &bull; 3P: {_tl(data['net_3p'])}</div>
              <div style="font-size:10.5px;color:#15803d;margin-top:1px;">D2C Web: {_tl(data['net_d2c'])}</div>
            </td>
            <td width="25%" valign="top" style="background:#f0fdf4;border:1px solid #bbf7d0;padding:10px 12px;">
              <div style="font-size:10px;font-weight:bold;color:#166534;text-transform:uppercase;">{html_esc(data['month_label'])} MTD / MTG</div>
              <div style="font-size:19px;font-weight:bold;color:#14532d;margin-top:4px;white-space:nowrap;">{_tl(data['mtd_net'])}</div>
              <div style="font-size:10.5px;color:#15803d;margin-top:2px;">Ay Sonu MTG: <b>{_tl(data['mtg_net'])}</b></div>
              <div style="font-size:10px;color:#64748b;margin-top:1px;">({data['elapsed_days']}/{data['days_in_month']} gün hızı)</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>

    <!-- TABLO 1: KANAL & SATICI -->
    <tr>
      <td style="padding:10px 22px 6px 22px;">
        <div style="font-size:13px;font-weight:bold;color:#1b365d;border-bottom:2px solid #1b365d;padding-bottom:4px;margin-bottom:8px;">
          1. Kanal ve Satıcı Bazlı Satış Özeti (1P / 3P / D2C)
        </div>
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;">
          <tr style="background:#2c5282;color:#ffffff;font-size:11px;font-weight:bold;">
            <th align="left" style="padding:6px 8px;border:1px solid #2c5282;">Kanal</th>
            <th align="left" style="padding:6px 8px;border:1px solid #2c5282;">Satıcı / Mağaza</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">Adet</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">Net Ciro (KDV H.)</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">KDV Dahil</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">Pay</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">OSF (KDV D.)</th>
          </tr>
          {"".join(ch_trs)}
        </table>
      </td>
    </tr>

    <!-- TABLO 2: MARKA PERFORMANSI -->
    <tr>
      <td style="padding:14px 22px 6px 22px;">
        <div style="font-size:13px;font-weight:bold;color:#1b365d;border-bottom:2px solid #1b365d;padding-bottom:4px;margin-bottom:8px;">
          2. Marka Performans Özeti ({html_esc(data['mode_tr'])} + {html_esc(data['month_label'])} MTD &amp; Dinamik MTG)
        </div>
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;">
          <tr style="background:#2c5282;color:#ffffff;font-size:11px;font-weight:bold;">
            <th align="left" style="padding:6px 8px;border:1px solid #2c5282;">Marka</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">1P Net</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">3P+D2C Net</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">Adet</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">Toplam Net</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">OSF (KDV D.)</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">MTD Net</th>
            <th align="right" style="padding:6px 8px;border:1px solid #2c5282;">MTG Tahmin</th>
          </tr>
          {"".join(br_trs)}
        </table>
      </td>
    </tr>

    <!-- TABLO 3: TOP 8 SKU -->
    <tr>
      <td style="padding:14px 22px 6px 22px;">
        <div style="font-size:13px;font-weight:bold;color:#1b365d;border-bottom:2px solid #1b365d;padding-bottom:4px;margin-bottom:8px;">
          3. Dönemin En Çok Ciro Yapan İlk 8 Ürünü
        </div>
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;">
          <tr style="background:#2c5282;color:#ffffff;font-size:11px;font-weight:bold;">
            <th align="center" width="32" style="padding:5px 6px;border:1px solid #2c5282;">#</th>
            <th align="left" style="padding:5px 6px;border:1px solid #2c5282;">Marka</th>
            <th align="left" style="padding:5px 6px;border:1px solid #2c5282;">Kanal</th>
            <th align="left" style="padding:5px 6px;border:1px solid #2c5282;">Ürün Adı</th>
            <th align="right" style="padding:5px 6px;border:1px solid #2c5282;">Adet</th>
            <th align="right" style="padding:5px 6px;border:1px solid #2c5282;">Net Ciro</th>
          </tr>
          {"".join(top_trs)}
        </table>
        {notes_html}
      </td>
    </tr>

    <!-- ALT BILGI -->
    <tr>
      <td style="padding:14px 22px 18px 22px;font-size:11px;color:#64748b;border-top:1px solid #e2e8f0;">
        <b>Ekteki Excel Rehberi ({html_esc(xlsx_name)}):</b>
        <i>01_Yonetici_Ozeti</i> (1P/3P/D2C özet + marka + Top 15) &bull;
        <i>02_Marka_Kanal_Matrisi</i> &bull;
        <i>03_Aylik_Gunluk_Trend</i> &bull;
        <i>HB_1P_Retail</i> &bull;
        <i>Hepsiburada_3P, Trendyol_3P, Amazon_3P, N11_3P, Pazarama_3P, MediaMarkt_3P, PttAVM_3P, Beymen_3P, Idefix_3P</i> &bull;
        <i>D2C_Siteler</i> &bull;
        <i>Kontrol_ve_Ham_Veri</i>.
        <div style="margin-top:4px;color:#94a3b8;">Bu rapor otomatik olarak üretilmiştir. Tüm tutarlar aksi belirtilmedikçe KDV Hariç Net Satış bazındadır.</div>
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
