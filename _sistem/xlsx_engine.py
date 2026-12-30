# -*- coding: utf-8 -*-
"""
Sifir harici bagimlilikli (stdlib-only) OpenXML (.xlsx) okuyucu ve kurumsal stilli yazici.
Python 3.9+ / Windows / Linux tam uyumludur.
"""
from __future__ import annotations

import datetime as dt
import math
import re
import zipfile
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"main": NS_MAIN}

_TR_TRANS = str.maketrans("İIıŞşĞğÜüÖöÇç", "iiissgguuoocc")
_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_BAD_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")
_CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")


def tr_fold(text: Any) -> str:
    """Turkce karakter guvenli kucuk harf + aksan katlama."""
    if text is None:
        return ""
    return str(text).translate(_TR_TRANS).lower().strip()


def clean_xml_text(text: Any) -> str:
    if text is None:
        return ""
    return _CTRL_RE.sub("", str(text))


def sanitize_sheet_name(name: str, existing: Optional[set] = None) -> str:
    base = _BAD_SHEET_CHARS_RE.sub("_", clean_xml_text(name)).strip(" '")
    if not base:
        base = "Sayfa"
    base = base[:31]
    if existing is None:
        return base
    candidate = base
    idx = 2
    while candidate.lower() in existing:
        suffix = f"_{idx}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        idx += 1
    existing.add(candidate.lower())
    return candidate


def col_letter(col_idx: int) -> str:
    """1-based kolon indeksini Excel harfine cevirir (1->A, 27->AA)."""
    n = col_idx
    chars: List[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def col_index(col_str: str) -> int:
    """Excel harfini 1-based indeksine cevirir (A->1, AA->27)."""
    n = 0
    for ch in col_str:
        n = n * 26 + (ord(ch) - 64)
    return n


def excel_serial_to_date(serial: float) -> dt.date:
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(round(serial)))


# ---------------------------------------------------------------------------
# .xlsx Okuyucu
# ---------------------------------------------------------------------------

def _load_shared_strings(z: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    ss: List[str] = []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    for si in root.findall("main:si", NS):
        parts = [t.text or "" for t in si.findall(".//main:t", NS)]
        ss.append("".join(parts))
    return ss


def _normalize_target_path(target: str) -> str:
    t = target.lstrip("/")
    if not t.startswith("xl/"):
        t = "xl/" + t
    # Resolve relative ../ if present
    parts: List[str] = []
    for p in t.split("/"):
        if p == "..":
            if parts:
                parts.pop()
        elif p and p != ".":
            parts.append(p)
    return "/".join(parts)


def read_xlsx_sheets(path: str) -> List[Tuple[str, str]]:
    """[(sheet_name, state), ...] listesini dondurur."""
    with zipfile.ZipFile(path, "r") as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        out: List[Tuple[str, str]] = []
        for sh in wb.findall(".//main:sheet", NS):
            out.append((sh.attrib.get("name", ""), sh.attrib.get("state", "visible")))
        return out


def read_xlsx_rows(path: str, sheet_name: Optional[str] = None, max_rows: Optional[int] = None) -> List[Tuple[int, Dict[int, str]]]:
    """
    Secilen sayfayi [(row_num_1based, {col_idx_1based: str_value}), ...] olarak dondurur.
    sheet_name None ise ilk sayfa okunur.
    """
    with zipfile.ZipFile(path, "r") as z:
        ss = _load_shared_strings(z)
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_map: Dict[str, str] = {}
        for r in rels:
            rid = r.attrib.get("Id")
            tgt = r.attrib.get("Target")
            if rid and tgt:
                rid_map[rid] = tgt

        target_path: Optional[str] = None
        for sh in wb.findall(".//main:sheet", NS):
            name = sh.attrib.get("name", "")
            rid = sh.attrib.get(f"{{{NS_REL_OFFICE}}}id")
            if not rid or rid not in rid_map:
                continue
            cand = _normalize_target_path(rid_map[rid])
            if sheet_name is None:
                target_path = cand
                break
            if name == sheet_name:
                target_path = cand
                break

        if not target_path or target_path not in z.namelist():
            return []

        sroot = ET.fromstring(z.read(target_path))
        result: List[Tuple[int, Dict[int, str]]] = []
        row_elems = sroot.findall(".//main:sheetData/main:row", NS)
        for r_el in row_elems:
            rnum_str = r_el.attrib.get("r", "")
            rnum = int(rnum_str) if rnum_str.isdigit() else (len(result) + 1)
            row_d: Dict[int, str] = {}
            fallback_col = 1
            for c_el in r_el.findall("main:c", NS):
                ref = c_el.attrib.get("r", "")
                m = _CELL_REF_RE.match(ref)
                if m:
                    cidx = col_index(m.group(1))
                    fallback_col = cidx + 1
                else:
                    cidx = fallback_col
                    fallback_col += 1
                ctype = c_el.attrib.get("t", "")
                v_el = c_el.find("main:v", NS)
                val = ""
                if ctype == "s":
                    if v_el is not None and v_el.text is not None:
                        try:
                            idx = int(v_el.text)
                            val = ss[idx] if 0 <= idx < len(ss) else v_el.text
                        except ValueError:
                            val = v_el.text
                elif ctype == "inlineStr":
                    parts = [t.text or "" for t in c_el.findall(".//main:is//main:t", NS)]
                    val = "".join(parts)
                elif ctype == "b":
                    if v_el is not None and v_el.text is not None:
                        val = "TRUE" if v_el.text == "1" else "FALSE"
                else:
                    if v_el is not None and v_el.text is not None:
                        val = v_el.text
                if val != "":
                    row_d[cidx] = val
            if row_d:
                result.append((rnum, row_d))
                if max_rows is not None and len(result) >= max_rows:
                    break
        return result


# ---------------------------------------------------------------------------
# Kurumsal Stilli .xlsx Yazici
# ---------------------------------------------------------------------------

# Stil ID sabitleri (styles.xml icindeki cellXfs indeksleriyle birebir eslesir)
ST_DEFAULT = 0
ST_TITLE = 1
ST_SUBTITLE = 2
ST_SECTION = 3
ST_TH_LEFT = 4
ST_TH_CENTER = 5
ST_TH_RIGHT = 6

ST_TEXT = 7
ST_TEXT_ZEBRA = 8
ST_TEXT_BOLD = 9
ST_TEXT_MUTED = 10
ST_TEXT_CENTER = 11
ST_TEXT_CENTER_ZEBRA = 12
ST_TEXT_TOTAL = 13

ST_INT = 14
ST_INT_ZEBRA = 15
ST_INT_BOLD = 16
ST_INT_MUTED = 17
ST_INT_TOTAL = 18

ST_TL = 19
ST_TL_ZEBRA = 20
ST_TL_BOLD = 21
ST_TL_MUTED = 22
ST_TL_TOTAL = 23

ST_TL2 = 24
ST_TL2_ZEBRA = 25

ST_PCT = 26
ST_PCT_ZEBRA = 27
ST_PCT_BOLD = 28
ST_PCT_MUTED = 29
ST_PCT_TOTAL = 30

ST_PCT_DELTA_POS = 31
ST_PCT_DELTA_NEG = 32
ST_PCT_DELTA_ZERO = 33

ST_GRP_1P = 34
ST_GRP_3P = 35
ST_GRP_D2C = 36

ST_KPI_LABEL = 37
ST_KPI_VAL_TL = 38
ST_KPI_VAL_INT = 39
ST_KPI_SUB = 40

ST_NEG_INT = 41
ST_NEG_TL = 42
ST_INFO_BAR = 43

ST_SUBTOTAL_TEXT = 44
ST_SUBTOTAL_INT = 45
ST_SUBTOTAL_TL = 46
ST_SUBTOTAL_PCT = 47

ST_NEG_TEXT = 48
ST_TEXT_WRAP = 49
ST_TEXT_WRAP_ZEBRA = 50
ST_DATE = 51
ST_DATE_ZEBRA = 52
ST_KPI_VAL_PCT = 53
ST_BADGE_1P = 54
ST_BADGE_3P = 55
ST_BADGE_D2C = 56
ST_OK_TEXT = 57
ST_WARN_BAR = 58


def _build_styles_xml() -> str:
    """OpenXML sema sirasina tam uyumlu styles.xml uretir (Fill 0=none, Fill 1=gray125)."""
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="5">
    <numFmt numFmtId="164" formatCode="#,##0"/>
    <numFmt numFmtId="165" formatCode="&quot;₺&quot;#,##0"/>
    <numFmt numFmtId="166" formatCode="&quot;₺&quot;#,##0.00"/>
    <numFmt numFmtId="167" formatCode="0.0%"/>
    <numFmt numFmtId="168" formatCode="+0.0%;-0.0%;0.0%"/>
  </numFmts>
  <fonts count="13">
    <font><sz val="9.5"/><color rgb="FF18181B"/><name val="Segoe UI"/></font>
    <font><b/><sz val="15"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font>
    <font><sz val="9.5"/><color rgb="FFA1A1AA"/><name val="Segoe UI"/></font>
    <font><b/><sz val="10.5"/><color rgb="FF18181B"/><name val="Segoe UI"/></font>
    <font><b/><sz val="9"/><color rgb="FF3F3F46"/><name val="Segoe UI"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF18181B"/><name val="Segoe UI"/></font>
    <font><sz val="9"/><color rgb="FFA1A1AA"/><name val="Segoe UI"/></font>
    <font><b/><sz val="9.5"/><color rgb="FFDC2626"/><name val="Segoe UI"/></font>
    <font><b/><sz val="9.5"/><color rgb="FF047857"/><name val="Segoe UI"/></font>
    <font><b/><sz val="8.5"/><color rgb="FF71717A"/><name val="Segoe UI"/></font>
    <font><b/><sz val="15"/><color rgb="FF18181B"/><name val="Segoe UI"/></font>
    <font><sz val="8.5"/><color rgb="FF71717A"/><name val="Segoe UI"/></font>
    <font><b/><sz val="9.5"/><color rgb="FFB45309"/><name val="Segoe UI"/></font>
  </fonts>
  <fills count="13">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF18181B"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF4F4F5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFAFAFA"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFAFAFA"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF4F4F5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF4F4F5"/></patternFill></fill>
  </fills>
  <borders count="5">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE4E4E7"/></left>
      <right style="thin"><color rgb="FFE4E4E7"/></right>
      <top style="thin"><color rgb="FFE4E4E7"/></top>
      <bottom style="thin"><color rgb="FFE4E4E7"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FFE4E4E7"/></left>
      <right style="thin"><color rgb="FFE4E4E7"/></right>
      <top style="medium"><color rgb="FF18181B"/></top>
      <bottom style="double"><color rgb="FF18181B"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FFD4D4D8"/></left>
      <right style="thin"><color rgb="FFD4D4D8"/></right>
      <top style="thin"><color rgb="FFD4D4D8"/></top>
      <bottom style="thin"><color rgb="FFD4D4D8"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FFD4D4D8"/></left>
      <right style="thin"><color rgb="FFD4D4D8"/></right>
      <top style="thin"><color rgb="FFD4D4D8"/></top>
      <bottom style="thin"><color rgb="FFD4D4D8"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="59">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="6" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="6" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="6" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="5" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="6" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="5" fillId="6" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="5" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="6" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="5" fillId="6" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="168" fontId="8" fillId="11" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="168" fontId="7" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="168" fontId="6" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="10" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="11" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="9" fillId="7" borderId="4" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="165" fontId="10" fillId="7" borderId="4" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="164" fontId="10" fillId="7" borderId="4" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="11" fillId="7" borderId="4" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="164" fontId="7" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="7" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="11" fillId="12" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="12" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="12" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="5" fillId="12" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="5" fillId="12" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="167" fontId="10" fillId="7" borderId="4" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="12" fillId="10" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1" wrapText="1"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
"""


@dataclass
class CellItem:
    col: int
    value: Any
    style: int = ST_DEFAULT
    is_formula: bool = False
    formula_val: Any = None


def auto_row_height(text: Any, col_width: float, min_h: float = 19.0, line_h: float = 14.0) -> float:
    """Wrap edilen hucreler icin metin uzunluguna gore dinamik satir yuksekligi hesaplar."""
    s = str(text or "")
    if not s:
        return min_h
    chars_per_line = max(int(col_width * 0.92), 10)
    lines = 0
    for part in s.splitlines() or [""]:
        lines += max(1, math.ceil(len(part) / chars_per_line))
    return max(min_h, lines * line_h + 5.0)


class SheetBuilder:
    def __init__(self, name: str, freeze_row: int = 0, show_gridlines: bool = False, tab_color: Optional[str] = None):
        self.name = name
        self.freeze_row = freeze_row
        self.show_gridlines = show_gridlines
        self.tab_color = tab_color
        self.rows: Dict[int, List[CellItem]] = {}
        self.row_heights: Dict[int, float] = {}
        self.merges: List[Tuple[int, int, int, int]] = []  # (r1, c1, r2, c2) 1-based
        self.col_widths: Dict[int, float] = {}
        self.auto_filter: Optional[Tuple[int, int, int, int]] = None
        self._max_col_seen = 1

    def set_row_height(self, row: int, height: float) -> None:
        self.row_heights[row] = height

    def set_col_width(self, col: int, width: float) -> None:
        self.col_widths[col] = width

    def set_col_widths(self, widths: Dict[int, float]) -> None:
        self.col_widths.update(widths)

    def write(self, row: int, col: int, value: Any, style: int = ST_DEFAULT, is_formula: bool = False, formula_val: Any = None) -> None:
        if row not in self.rows:
            self.rows[row] = []
        # Replace if same col exists
        items = self.rows[row]
        for i, it in enumerate(items):
            if it.col == col:
                items[i] = CellItem(col=col, value=value, style=style, is_formula=is_formula, formula_val=formula_val)
                break
        else:
            items.append(CellItem(col=col, value=value, style=style, is_formula=is_formula, formula_val=formula_val))
        if col > self._max_col_seen:
            self._max_col_seen = col

    def write_formula(self, row: int, col: int, formula: str, style: int = ST_DEFAULT, cached_val: Any = None) -> None:
        self.write(row, col, formula, style=style, is_formula=True, formula_val=cached_val)

    @staticmethod
    def auto_row_height(text: Any, col_width: float, min_h: float = 19.0, line_h: float = 14.0) -> float:
        return auto_row_height(text, col_width, min_h=min_h, line_h=line_h)

    def merge(self, r1: int, c1: int, r2: int, c2: int, style: Optional[int] = None) -> None:
        if (r1, c1) == (r2, c2):
            return
        self.merges.append((r1, c1, r2, c2))
        if style is not None:
            for rr in range(r1, r2 + 1):
                for cc in range(c1, c2 + 1):
                    if not self._has_cell(rr, cc):
                        self.write(rr, cc, "", style)

    def _has_cell(self, row: int, col: int) -> bool:
        for it in self.rows.get(row, []):
            if it.col == col:
                return True
        return False

    def write_row(self, row: int, values: Sequence[Any], styles: Sequence[int], start_col: int = 1, height: Optional[float] = None) -> None:
        for idx, val in enumerate(values):
            st = styles[idx] if idx < len(styles) else ST_DEFAULT
            self.write(row, start_col + idx, val, st)
        if height is not None:
            self.set_row_height(row, height)

    def write_banner(self, title: str, subtitle: str, total_cols: int) -> int:
        c_end = max(total_cols, 6)
        self.write(1, 1, title, ST_TITLE)
        self.merge(1, 1, 1, c_end, ST_TITLE)
        self.set_row_height(1, 32)

        self.write(2, 1, subtitle, ST_SUBTITLE)
        self.merge(2, 1, 2, c_end, ST_SUBTITLE)
        self.set_row_height(2, 20)
        self.set_row_height(3, 10)
        return 4

    def write_section_header(self, row: int, title: str, total_cols: int) -> int:
        self.write(row, 1, title, ST_SECTION)
        if total_cols > 1:
            self.merge(row, 1, row, total_cols, ST_SECTION)
        self.set_row_height(row, 22)
        return row + 1

    def to_xml(self) -> str:
        # Otomatik genislik tahmini (explicit verilmemisse)
        auto_w: Dict[int, float] = {}
        merged_single_row_cells = set()
        for r1, c1, r2, c2 in self.merges:
            if c2 > c1:
                for rr in range(r1, r2 + 1):
                    for cc in range(c1, c2 + 1):
                        merged_single_row_cells.add((rr, cc))

        for rnum, items in self.rows.items():
            for it in items:
                if (rnum, it.col) in merged_single_row_cells:
                    continue
                v = it.value
                if v is None or v == "":
                    continue
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    disp_len = 13
                else:
                    disp_len = len(str(v))
                w = min(max(disp_len * 1.12 + 3.0, 9.0), 54.0)
                if w > auto_w.get(it.col, 0.0):
                    auto_w[it.col] = w

        all_cols = sorted(set(self.col_widths.keys()) | set(auto_w.keys()) | set(range(1, self._max_col_seen + 1)))

        parts: List[str] = []
        parts.append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        parts.append(f'<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_REL_OFFICE}">')

        if self.tab_color:
            parts.append(f'<sheetPr><tabColor rgb="FF{self.tab_color.lstrip("#")}"/></sheetPr>')

        # 1. sheetViews
        gl = "1" if self.show_gridlines else "0"
        if self.freeze_row > 0:
            tl = f"A{self.freeze_row + 1}"
            parts.append(
                f'<sheetViews><sheetView showGridLines="{gl}" workbookViewId="0">'
                f'<pane ySplit="{self.freeze_row}" topLeftCell="{tl}" activePane="bottomLeft" state="frozen"/>'
                f'</sheetView></sheetViews>'
            )
        else:
            parts.append(f'<sheetViews><sheetView showGridLines="{gl}" workbookViewId="0"/></sheetViews>')

        # 2. sheetFormatPr
        parts.append('<sheetFormatPr defaultRowHeight="18"/>')

        # 3. cols
        if all_cols:
            parts.append("<cols>")
            for c in all_cols:
                width = self.col_widths.get(c, auto_w.get(c, 12.0))
                parts.append(f'<col min="{c}" max="{c}" width="{width:.2f}" customWidth="1"/>')
            parts.append("</cols>")

        # 4. sheetData (kesin artan r ve col sirasi)
        parts.append("<sheetData>")
        for rnum in sorted(self.rows.keys()):
            items = sorted(self.rows[rnum], key=lambda x: x.col)
            h_attr = ""
            if rnum in self.row_heights:
                h_attr = f' ht="{self.row_heights[rnum]:.1f}" customHeight="1"'
            parts.append(f'<row r="{rnum}"{h_attr}>')
            for it in items:
                ref = f"{col_letter(it.col)}{rnum}"
                st = it.style
                v = it.value
                if it.is_formula:
                    ftext = xml_escape(clean_xml_text(v))
                    fv = it.formula_val
                    if fv is not None and isinstance(fv, (int, float)) and not isinstance(fv, bool):
                        if math.isnan(fv) or math.isinf(fv):
                            fv = 0
                        parts.append(f'<c r="{ref}" s="{st}"><f>{ftext}</f><v>{fv}</v></c>')
                    elif isinstance(fv, str):
                        fvs = xml_escape(clean_xml_text(fv))
                        parts.append(f'<c r="{ref}" s="{st}" t="str"><f>{ftext}</f><v>{fvs}</v></c>')
                    else:
                        parts.append(f'<c r="{ref}" s="{st}"><f>{ftext}</f></c>')
                elif v is None or v == "":
                    if st != ST_DEFAULT:
                        parts.append(f'<c r="{ref}" s="{st}"/>')
                elif isinstance(v, bool):
                    parts.append(f'<c r="{ref}" s="{st}" t="b"><v>{"1" if v else "0"}</v></c>')
                elif isinstance(v, (int, float)):
                    if math.isnan(v) or math.isinf(v):
                        parts.append(f'<c r="{ref}" s="{st}"><v>0</v></c>')
                    else:
                        parts.append(f'<c r="{ref}" s="{st}"><v>{v}</v></c>')
                else:
                    txt = xml_escape(clean_xml_text(v))
                    parts.append(f'<c r="{ref}" s="{st}" t="inlineStr"><is><t xml:space="preserve">{txt}</t></is></c>')
            parts.append("</row>")
        parts.append("</sheetData>")

        # 5. autoFilter
        if self.auto_filter:
            r1, c1, r2, c2 = self.auto_filter
            parts.append(f'<autoFilter ref="{col_letter(c1)}{r1}:{col_letter(c2)}{r2}"/>')

        # 6. mergeCells
        if self.merges:
            parts.append(f'<mergeCells count="{len(self.merges)}">')
            for r1, c1, r2, c2 in self.merges:
                parts.append(f'<mergeCell ref="{col_letter(c1)}{r1}:{col_letter(c2)}{r2}"/>')
            parts.append("</mergeCells>")

        # 7. pageSetup
        parts.append('<pageMargins left="0.35" right="0.35" top="0.45" bottom="0.45" header="0.2" footer="0.2"/>')
        parts.append('<pageSetup orientation="landscape" paperSize="9" fitToWidth="1" fitToHeight="0"/>')
        parts.append("</worksheet>")
        return "\n".join(parts)


class WorkbookWriter:
    def __init__(self) -> None:
        self.sheets: List[SheetBuilder] = []
        self._names_lower: set = set()

    def add_sheet(self, name: str, freeze_row: int = 0, show_gridlines: bool = False, tab_color: Optional[str] = None) -> SheetBuilder:
        safe = sanitize_sheet_name(name, self._names_lower)
        sb = SheetBuilder(safe, freeze_row=freeze_row, show_gridlines=show_gridlines, tab_color=tab_color)
        self.sheets.append(sb)
        return sb

    def save(self, out_path: str) -> None:
        with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
            # [Content_Types].xml
            ct_parts = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
                '<Default Extension="xml" ContentType="application/xml"/>',
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
            ]
            for i in range(1, len(self.sheets) + 1):
                ct_parts.append(
                    f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                    f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                )
            ct_parts.append("</Types>")
            z.writestr("[Content_Types].xml", "\n".join(ct_parts).encode("utf-8"))

            # _rels/.rels
            root_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>\n'
                '</Relationships>'
            )
            z.writestr("_rels/.rels", root_rels.encode("utf-8"))

            # xl/workbook.xml
            wb_parts = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL_OFFICE}">',
                "<sheets>",
            ]
            for i, sh in enumerate(self.sheets, start=1):
                wb_parts.append(f'<sheet name="{xml_escape(sh.name)}" sheetId="{i}" r:id="rId{i}"/>')
            wb_parts.append("</sheets>")
            wb_parts.append('<calcPr calcId="191029" fullCalcOnLoad="1"/>')
            wb_parts.append("</workbook>")
            z.writestr("xl/workbook.xml", "\n".join(wb_parts).encode("utf-8"))

            # xl/_rels/workbook.xml.rels
            wr_parts = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                f'<Relationships xmlns="{NS_PKG_REL}">',
            ]
            for i in range(1, len(self.sheets) + 1):
                wr_parts.append(
                    f'<Relationship Id="rId{i}" '
                    f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                    f'Target="worksheets/sheet{i}.xml"/>'
                )
            style_rid = len(self.sheets) + 1
            wr_parts.append(
                f'<Relationship Id="rId{style_rid}" '
                f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                f'Target="styles.xml"/>'
            )
            wr_parts.append("</Relationships>")
            z.writestr("xl/_rels/workbook.xml.rels", "\n".join(wr_parts).encode("utf-8"))

            # xl/styles.xml
            z.writestr("xl/styles.xml", _build_styles_xml().encode("utf-8"))

            # xl/worksheets/sheet*.xml
            for i, sh in enumerate(self.sheets, start=1):
                z.writestr(f"xl/worksheets/sheet{i}.xml", sh.to_xml().encode("utf-8"))
