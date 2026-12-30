# -*- coding: utf-8 -*-
"""
Argos sifir bagimlilikli unittest test paketi.
"""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

SISTEM_DIR = Path(__file__).resolve().parent.parent
if str(SISTEM_DIR) not in sys.path:
    sys.path.insert(0, str(SISTEM_DIR))

from cli import ConfigError, load_config, run_daily, validate_config
from db import SalesDB
from ingest import ingest_raw_folder, parse_entegra_file, parse_qlik_file, seed_legacy_tracker
from report_email import build_html_body, generate_email_outputs
from report_excel import build_report_data, generate_excel_report
from srp import build_srp_comparison, load_srp_catalog
from xlsx_engine import ST_INT_TOTAL, ST_TEXT_TOTAL, ST_TL, WorkbookWriter


def _sample_config() -> dict:
    return {
        "report_title_prefix": "Test Şirket",
        "hide_empty_channel_sheets": False,
        "email": {"from": "a@example.com", "to": ["b@example.com"], "cc": []},
        "fixed_channels": [
            {"key": "HB_1P_Retail", "sheet": "HB_1P_Retail", "model": "1P Retail", "label": "Hepsiburada Retail (1P)", "short_label": "HB 1P", "sources": ["qlik_hb_1p"]},
            {"key": "Hepsiburada_3P", "sheet": "Hepsiburada_3P", "model": "3P Pazaryeri", "label": "Hepsiburada MP", "short_label": "HB 3P", "sources": ["hb"]},
            {"key": "Trendyol_3P", "sheet": "Trendyol_3P", "model": "3P Pazaryeri", "label": "Trendyol", "short_label": "Trendyol", "sources": ["trendyol"]},
            {"key": "D2C_Siteler", "sheet": "D2C_Siteler", "model": "D2C Online", "label": "D2C Web Siteleri", "short_label": "D2C Web", "sources": ["shopify.store"], "d2c_site_labels": {"shopify.store": "shop.example.com"}, "fixed_sites": ["shop.example.com"]},
        ],
        "core_active_brands": ["MarkaA", "MarkaB"],
        "brand_aliases": {"markaa": "MarkaA", "markab": "MarkaB"},
        "entegra_brand_rules": [],
        "seller_rules": {"default_seller": "Ana Mağaza", "keywords": []},
        "qlik_1p_rules": {
            "default_vat_rate": 0.20,
            "full_owned_brands": {"markaa": "MarkaA", "markab": "MarkaB"},
            "category_filtered_brands": {},
            "sku_allowlist_brands": {},
        },
    }


def _write_simple_xlsx(path: Path, sheet_name: str, rows: list[list]) -> None:
    wb = WorkbookWriter()
    sh = wb.add_sheet(sheet_name)
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, val in enumerate(row, start=1):
            sh.write(r_idx, c_idx, val)
    wb.save(str(path))


class ArgosTestSuite(unittest.TestCase):
    def test_xlsx_engine_formulas_calcpr_autofilter(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "test.xlsx"
            wb = WorkbookWriter()
            sh = wb.add_sheet("Ozet", freeze_row=1)
            sh.write(1, 1, "Kalem", ST_TEXT_TOTAL)
            sh.write(1, 2, "Tutar", ST_TEXT_TOTAL)
            sh.write(2, 1, "A", ST_TEXT_TOTAL)
            sh.write(2, 2, 100.5, ST_TL)
            sh.write(3, 1, "B", ST_TEXT_TOTAL)
            sh.write(3, 2, 200.0, ST_TL)
            sh.write_formula(4, 2, "SUM(B2:B3)", ST_INT_TOTAL, cached_val=300.5)
            sh.auto_filter = (1, 1, 3, 2)
            wb.save(str(out))

            with zipfile.ZipFile(out, "r") as z:
                wb_xml = z.read("xl/workbook.xml").decode("utf-8")
                self.assertIn("fullCalcOnLoad=\"1\"", wb_xml)
                sh_xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
                self.assertIn("<f>SUM(B2:B3)</f><v>300.5</v>", sh_xml)
                self.assertIn('<autoFilter ref="A1:B3"/>', sh_xml)
                for name in z.namelist():
                    if name.endswith(".xml") or name.endswith(".rels"):
                        ET.fromstring(z.read(name))

    def test_ingest_single_day_qlik_cache_and_entegra_recovery(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            ham = root / "Ham"
            ham.mkdir()
            cfg = _sample_config()
            db = SalesDB(root / "test.sqlite")

            qlik_xlsx = ham / "qlik.xlsx"
            _write_simple_xlsx(
                qlik_xlsx,
                "Sheet1",
                [
                    ["Sub Category", "Brand Name", "SKU", "SKU ID", "Order Date", "Net Sales", "Net Piece", "Add To Cart", "Add To My List"],
                    ["Kamera", "MarkaA", "Cam Pro", "SKU-1", "2026-12-23", 1000, 2, 5, 1],
                ],
            )
            ent_xlsx = ham / "entegra.xlsx"
            _write_simple_xlsx(
                ent_xlsx,
                "Sheet1",
                [
                    ["Tarih", "Sipariş Numarası", "Pazaryeri Durumu", "Model No", "Ürün İsmi", "Mağaza Ürün Kodu", "Mağaza Ürünü", "KDV", "Adet", "Fiyat", "Toplam", "Kaynak", "Marka"],
                    ["23.12.2026", "ORD-1", "Onaylandı", "Tanımsız.", "Ürün X", "REC-99", "Ürün X", 20, 1, 500, 500, "trendyol", "MarkaB"],
                    ["23.12.2026", "ORD-2", "İptal Edildi", "SKU-C", "Ürün İptal", "SKU-C", "Ürün İptal", 20, 1, 900, 900, "trendyol", "MarkaB"],
                ],
            )

            res1 = ingest_raw_folder(ham, db, cfg, force=False)
            self.assertEqual(res1["qlik_written"], ["2026-12-23"])
            self.assertEqual(res1["entegra_written"], ["2026-12-23"])

            # Ikinci calistirmada tek gunluk Qlik ve Entegra dosyasi cache'ten atlanmali
            res2 = ingest_raw_folder(ham, db, cfg, force=False)
            self.assertEqual(res2["qlik_written"], [])
            self.assertEqual(res2["entegra_written"], [])

            lines = db.get_lines("2026-12-23", "2026-12-23")
            self.assertEqual(len(lines), 2)
            ent_line = [x for x in lines if x["channel_key"] == "Trendyol_3P"][0]
            self.assertEqual(ent_line["sku"], "REC-99")
            db.close()

    def test_legacy_tracker_uses_eski_arsiv_3p_and_source_coverage(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = SalesDB(root / "test.sqlite")
            legacy_xlsx = root / "legacy.xlsx"
            _write_simple_xlsx(
                legacy_xlsx,
                "MarkaA Aralik",
                [
                    ["Başlık"],
                    ["Gün", "3P Adet", "3P Net", "3P Brüt", "1P Adet", "1P Net", "1P Brüt"],
                    [1, 5, 1000, 1200, 2, 400, 480],
                ],
            )
            res = seed_legacy_tracker(legacy_xlsx, db, year=2026)
            self.assertEqual(res["inserted"], 2)
            lines = db.get_lines("2026-12-01", "2026-12-01")
            chs = {x["channel_key"] for x in lines}
            self.assertIn("Eski_Arsiv_3P", chs)
            self.assertNotIn("Hepsiburada_3P", chs)

            # Eksik kaynak tespiti (yalnizca raw_qlik var)
            db.replace_qlik_day(
                "2026-12-22",
                [{
                    "report_date": "2026-12-22", "model_group": "1P Retail", "channel_key": "HB_1P_Retail",
                    "sub_channel": "HB 1P", "seller": "Hepsiburada (1P)", "brand": "MarkaA",
                    "category": "", "sku": "S1", "product_name": "P1", "order_no": "",
                    "qty": 1, "net_sales": 100.0, "gross_sales": 120.0,
                    "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                    "source_type": "raw_qlik", "source_file": "q.xlsx",
                }],
                [],
                source_sig="sig1",
            )
            data = build_report_data("daily", "2026-12-22", "2026-12-22", "2026-12-21", "2026-12-21", db, _sample_config())
            self.assertTrue(len(data["missing_sources"]) == 1)
            self.assertIn("Entegra", data["missing_sources"][0])
            db.close()

    def test_srp_match_method_and_report_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            cfg = _sample_config()
            db = SalesDB(root / "test.sqlite")

            srp_xlsx = root / "srp.xlsx"
            _write_simple_xlsx(
                srp_xlsx,
                "Sayfa1",
                [
                    ["SKU", "Üretici Kodu", "Marka", "Kategori", "Ürün", "C6", "C7", "C8", "C9", "reg/kamp", "C11", "C12", "ONLINE TESKF"],
                    ["SKU-1", "MFG100", "MarkaA", "Cat", "Prod 1", "", "", "", "", "Regular", "", "", 1200],
                    ["SKU-1", "MFG100", "MarkaA", "Cat", "Prod 1", "", "", "", "", "Kampanya", "", "", 1000],
                ],
            )
            cat = load_srp_catalog(srp_xlsx)
            lines = [
                {
                    "report_date": "2026-12-23", "model_group": "1P Retail", "channel_key": "HB_1P_Retail",
                    "sub_channel": "HB 1P", "seller": "Hepsiburada (1P)", "brand": "MarkaA",
                    "category": "Cat", "sku": "HBCV99", "product_name": "Anker MFG100 Power",
                    "order_no": "", "qty": 1, "net_sales": 750.0, "gross_sales": 900.0,
                    "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                    "source_type": "raw_qlik", "source_file": "q.xlsx",
                }
            ]
            srp_rows = build_srp_comparison(lines, cat, {c["key"]: c for c in cfg["fixed_channels"]})
            self.assertEqual(len(srp_rows), 1)
            self.assertEqual(srp_rows[0]["match_method"], "Üretici Kodu")
            self.assertEqual(srp_rows[0]["status"], "KAMPANYA ALTI")

            # sku_aliases + skip_brands=("case 4u", "case4u") testi
            alias_lines = [
                {
                    "report_date": "2026-12-23", "model_group": "1P Retail", "channel_key": "HB_1P_Retail",
                    "sub_channel": "HB 1P", "seller": "Hepsiburada (1P)", "brand": "MarkaA",
                    "category": "Cat", "sku": "HBCV_ALIAS_1", "product_name": "Ürün Farklı İsim",
                    "order_no": "", "qty": 1, "net_sales": 750.0, "gross_sales": 900.0,
                    "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                    "source_type": "raw_qlik", "source_file": "q.xlsx",
                },
                {
                    "report_date": "2026-12-23", "model_group": "3P Pazaryeri", "channel_key": "Trendyol_3P",
                    "sub_channel": "Trendyol", "seller": "Ana Mağaza", "brand": "Case 4U",
                    "category": "Cat", "sku": "C4U-001", "product_name": "Kılıf",
                    "order_no": "O1", "qty": 1, "net_sales": 100.0, "gross_sales": 120.0,
                    "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                    "source_type": "raw_entegra", "source_file": "e.xlsx",
                },
            ]
            srp_alias_rows = build_srp_comparison(
                alias_lines,
                cat,
                {c["key"]: c for c in cfg["fixed_channels"]},
                sku_aliases={"HBCV_ALIAS_1": "SKU-1"},
            )
            self.assertEqual(len(srp_alias_rows), 1)
            self.assertEqual(srp_alias_rows[0]["match_method"], "Alias")
            self.assertEqual(srp_alias_rows[0]["srp_sku"], "SKU-1")

            # Uctan uca Excel + Email (Top 10 ve 0-satis kompakt)
            sample_lines = []
            for i in range(1, 13):
                sample_lines.append({
                    "report_date": "2026-12-23", "model_group": "3P Pazaryeri", "channel_key": "Trendyol_3P",
                    "sub_channel": "Trendyol", "seller": "Ana Mağaza", "brand": "MarkaA",
                    "category": "", "sku": f"SKU-{i}", "product_name": f"Ürün {i}",
                    "order_no": f"ORD-{i}", "qty": 1, "net_sales": float(100 * i), "gross_sales": float(120 * i),
                    "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                    "source_type": "raw_entegra", "source_file": "e.xlsx",
                })
            db.replace_entegra_day("2026-12-23", sample_lines, [], source_sig="e1")
            data = build_report_data("daily", "2026-12-23", "2026-12-23", "2026-12-22", "2026-12-22", db, cfg)
            xlsx_out = root / "rapor.xlsx"
            eml_out = root / "rapor.eml"
            html_out = root / "rapor.html"
            generate_excel_report(data, xlsx_out)
            generate_email_outputs(data, cfg, xlsx_out, eml_out, html_out)

            self.assertTrue(xlsx_out.is_file() and eml_out.is_file() and html_out.is_file())
            html_txt = html_out.read_text(encoding="utf-8")
            self.assertIn("İlk 10 Ürünü", html_txt)
            self.assertIn("Satış olmayan kanallar (0):", html_txt)
            self.assertIn("TEST ŞİRKET", html_txt)
            self.assertNotIn("+12.5%", html_txt)

            with zipfile.ZipFile(xlsx_out, "r") as z:
                s1 = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
                self.assertIn("<f>SUM(", s1)
                s2 = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
                self.assertIn("<autoFilter", s2)
            db.close()

    def test_validate_config_errors(self) -> None:
        errs, warns = validate_config({"qlik_1p_rules": {"ezviz_allow_skus": []}})
        self.assertTrue(len(errs) >= 2)
        self.assertTrue(any("ezviz_allow_skus" in w for w in warns))
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ConfigError):
                load_config(Path(tmp))

    def test_interactive_prompts_empty_inbox_missing_source_and_srp_alias(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sistem = root / "_sistem"
            ref_dir = sistem / "Referans"
            ham_dir = root / "Ham"
            sistem.mkdir(parents=True)
            ref_dir.mkdir(parents=True)
            ham_dir.mkdir(parents=True)

            cfg = _sample_config()
            (sistem / "config.json").write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")

            srp_xlsx = ref_dir / "SRP - Tüm Markalar.xlsx"
            _write_simple_xlsx(
                srp_xlsx,
                "Sayfa1",
                [
                    ["SKU", "Üretici Kodu", "Marka", "Kategori", "Ürün", "C6", "C7", "C8", "C9", "reg/kamp", "C11", "C12", "ONLINE TESKF"],
                    ["SKU-1", "MFG100", "MarkaA", "Cat", "Prod 1", "", "", "", "", "Regular", "", "", 1200],
                    ["SKU-1", "MFG100", "MarkaA", "Cat", "Prod 1", "", "", "", "", "Kampanya", "", "", 1000],
                ],
            )

            db = SalesDB(sistem / "satis_hafiza.sqlite")
            db.replace_qlik_day(
                "2026-12-23",
                [{
                    "report_date": "2026-12-23", "model_group": "1P Retail", "channel_key": "HB_1P_Retail",
                    "sub_channel": "HB 1P", "seller": "Hepsiburada (1P)", "brand": "MarkaA",
                    "category": "Cat", "sku": "HBCV_UNMATCHED", "product_name": "Bilinmeyen İsim",
                    "order_no": "", "qty": 1, "net_sales": 750.0, "gross_sales": 900.0,
                    "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                    "source_type": "raw_qlik", "source_file": "q.xlsx",
                }],
                [],
                source_sig="q1",
            )
            db.close()

            # 1) Bos Ham/ + "0" -> cikis, rapor uretmez
            with patch("builtins.input", side_effect=["0"]):
                rc = run_daily(root, None, False, interactive=True)
            self.assertEqual(rc, 0)
            self.assertFalse((root / "2026-12 Aralik" / "23" / "Gunluk_Satis_Raporu_2026-12-23.xlsx").exists())

            # 2) Tek kaynak eksik uyarisi + "I" -> iptal eder
            with patch("builtins.input", side_effect=["I"]):
                rc = run_daily(root, "2026-12-23", False, interactive=True)
            self.assertEqual(rc, 0)
            self.assertFalse((root / "2026-12 Aralik" / "23" / "Gunluk_Satis_Raporu_2026-12-23.xlsx").exists())

            # 3) Eksik kaynak "D" + SRP eslesmeyen SKU icin "SKU-1" + hizli aksiyon "" -> alias kaydeder ve rapor uretir
            with patch("builtins.input", side_effect=["D", "SKU-1", ""]):
                rc = run_daily(root, "2026-12-23", False, interactive=True)
            self.assertEqual(rc, 0)
            self.assertTrue((root / "2026-12 Aralik" / "23" / "Gunluk_Satis_Raporu_2026-12-23.xlsx").is_file())
            db2 = SalesDB(sistem / "satis_hafiza.sqlite")
            self.assertEqual(db2.get_sku_aliases().get("HBCV_UNMATCHED"), "SKU-1")
            db2.close()

    def test_mtd_channel_rows_include_previous_day_legacy_and_sellers(self) -> None:
        from report_excel import build_report_data

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = SalesDB(root / "satis_hafiza.sqlite")
            db.replace_entegra_day(
                "2026-12-28",
                [
                    {
                        "report_date": "2026-12-28", "model_group": "3P Pazaryeri", "channel_key": "Eski_Arsiv_3P",
                        "sub_channel": "Eski Arşiv", "seller": "Arşiv", "brand": "Solix",
                        "category": "Cat", "sku": "SKU-LEGACY", "product_name": "Legacy",
                        "order_no": "L1", "qty": 2, "net_sales": 5000.0, "gross_sales": 6000.0,
                        "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                        "source_type": "legacy", "source_file": "old.xlsx",
                    },
                    {
                        "report_date": "2026-12-28", "model_group": "3P Pazaryeri", "channel_key": "Hepsiburada_3P",
                        "sub_channel": "HB 3P", "seller": "Ezviz Mağaza", "brand": "Ezviz",
                        "category": "Cat", "sku": "SKU-EZ", "product_name": "Cam",
                        "order_no": "E1", "qty": 1, "net_sales": 1200.0, "gross_sales": 1440.0,
                        "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                        "source_type": "raw_entegra", "source_file": "e.xlsx",
                    },
                ],
                [],
                source_sig="s1",
            )
            db.replace_entegra_day(
                "2026-12-29",
                [
                    {
                        "report_date": "2026-12-29", "model_group": "3P Pazaryeri", "channel_key": "Hepsiburada_3P",
                        "sub_channel": "HB 3P", "seller": "Sanal İletişim", "brand": "Solix",
                        "category": "Cat", "sku": "SKU-SNL", "product_name": "Power",
                        "order_no": "S1", "qty": 1, "net_sales": 3000.0, "gross_sales": 3600.0,
                        "add_to_cart": 0, "add_to_list": 0, "is_return": 0,
                        "source_type": "raw_entegra", "source_file": "e2.xlsx",
                    },
                ],
                [],
                source_sig="s2",
            )
            cfg = json.loads((Path(__file__).resolve().parent.parent / "config.example.json").read_text(encoding="utf-8"))
            payload = build_report_data("daily", "2026-12-29", "2026-12-29", "2026-12-28", "2026-12-28", db, cfg)
            db.close()

            self.assertAlmostEqual(sum(r["mtd_net"] for r in payload["channel_rows"]), payload["mtd_net"], places=2)
            self.assertTrue(any(r["channel_key"] == "Eski_Arsiv_3P" and r["mtd_net"] == 5000.0 for r in payload["channel_rows"]))
            self.assertTrue(any(r["channel_key"] == "Hepsiburada_3P" and r["seller"] == "Ezviz Mağaza" and r["mtd_net"] == 1200.0 for r in payload["channel_rows"]))


if __name__ == "__main__":
    unittest.main()
