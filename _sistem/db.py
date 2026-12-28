# -*- coding: utf-8 -*-
"""
SQLite kalici satis hafizasi (idempotent upsert + gecmis seed + denetim kayitlari).
"""
from __future__ import annotations

import datetime as dt
import sqlite3
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple


class SalesDB:
    def __init__(self, db_path: str | Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path))
        self.conn.row_factory = sqlite3.Row
        self._init_schema()

    def close(self) -> None:
        self.conn.close()

    def _init_schema(self) -> None:
        cur = self.conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS daily_sales_lines (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                report_date TEXT NOT NULL,
                model_group TEXT NOT NULL,
                channel_key TEXT NOT NULL,
                sub_channel TEXT NOT NULL,
                seller TEXT NOT NULL,
                brand TEXT NOT NULL,
                category TEXT NOT NULL,
                sku TEXT NOT NULL,
                product_name TEXT NOT NULL,
                order_no TEXT NOT NULL,
                qty REAL NOT NULL,
                net_sales REAL NOT NULL,
                gross_sales REAL NOT NULL,
                add_to_cart INTEGER NOT NULL DEFAULT 0,
                add_to_list INTEGER NOT NULL DEFAULT 0,
                is_return INTEGER NOT NULL DEFAULT 0,
                source_type TEXT NOT NULL,
                source_file TEXT NOT NULL
            )
            """
        )
        cur.execute("CREATE INDEX IF NOT EXISTS idx_sales_date ON daily_sales_lines(report_date)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_sales_date_ch ON daily_sales_lines(report_date, channel_key)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_sales_date_src ON daily_sales_lines(report_date, source_type)")

        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS audit_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                report_date TEXT NOT NULL,
                event_type TEXT NOT NULL,
                detail TEXT NOT NULL,
                row_count INTEGER NOT NULL DEFAULT 0,
                net_amount REAL NOT NULL DEFAULT 0.0
            )
            """
        )
        cur.execute("CREATE INDEX IF NOT EXISTS idx_audit_date ON audit_events(report_date)")

        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS ingested_batches (
                report_date TEXT NOT NULL,
                batch_kind TEXT NOT NULL,
                source_sig TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL,
                PRIMARY KEY (report_date, batch_kind)
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS monthly_history (
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                brand TEXT NOT NULL,
                channel_key TEXT NOT NULL,
                channel_label TEXT NOT NULL,
                qty REAL NOT NULL DEFAULT 0.0,
                net_sales REAL NOT NULL DEFAULT 0.0,
                gross_sales REAL NOT NULL DEFAULT 0.0,
                source_file TEXT NOT NULL DEFAULT '',
                PRIMARY KEY (year, month, brand, channel_key)
            )
            """
        )
        cur.execute("CREATE INDEX IF NOT EXISTS idx_mhist_year ON monthly_history(year)")
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS sku_aliases (
                external_sku TEXT PRIMARY KEY,
                canonical_sku TEXT NOT NULL,
                mfg_code TEXT NOT NULL DEFAULT '',
                barcode TEXT NOT NULL DEFAULT '',
                brand TEXT NOT NULL DEFAULT '',
                source TEXT NOT NULL DEFAULT 'stock_report'
            )
            """
        )
        # Tek seferlik migrasyon: eski takip arsivindeki 3P+D2C kayitlarini Hepsiburada_3P'den ayir
        cur.execute(
            "UPDATE daily_sales_lines SET channel_key = 'Eski_Arsiv_3P' "
            "WHERE source_type = 'legacy_tracker' AND channel_key = 'Hepsiburada_3P'"
        )
        self.conn.commit()

    def replace_qlik_day(
        self,
        report_date: str,
        lines: Sequence[Dict[str, Any]],
        audits: Sequence[Dict[str, Any]],
        source_sig: str = "",
    ) -> None:
        """Bir gun icin HB 1P Retail kayitlarini idempotent olarak degistirir."""
        cur = self.conn.cursor()
        cur.execute(
            "DELETE FROM daily_sales_lines WHERE report_date = ? AND channel_key = 'HB_1P_Retail'",
            (report_date,),
        )
        cur.execute(
            "DELETE FROM audit_events WHERE report_date = ? AND event_type IN ('qlik_filtered', 'qlik_new_sku', 'qlik_file', 'qlik_return')",
            (report_date,),
        )
        self._insert_lines(cur, lines)
        self._insert_audits(cur, audits)
        now = dt.datetime.now().isoformat(timespec="seconds")
        cur.execute(
            """
            INSERT INTO ingested_batches(report_date, batch_kind, source_sig, updated_at)
            VALUES (?, 'raw_qlik', ?, ?)
            ON CONFLICT(report_date, batch_kind) DO UPDATE SET
              source_sig=excluded.source_sig, updated_at=excluded.updated_at
            """,
            (report_date, source_sig, now),
        )
        self.conn.commit()

    def replace_entegra_day(
        self,
        report_date: str,
        lines: Sequence[Dict[str, Any]],
        audits: Sequence[Dict[str, Any]],
        source_sig: str = "",
    ) -> None:
        """Bir gun icin 3P + D2C Entegra kayitlarini idempotent olarak degistirir."""
        cur = self.conn.cursor()
        cur.execute(
            "DELETE FROM daily_sales_lines WHERE report_date = ? AND channel_key != 'HB_1P_Retail'",
            (report_date,),
        )
        cur.execute(
            "DELETE FROM audit_events WHERE report_date = ? AND event_type IN ('cancelled_order', 'recovered_sku', 'entegra_file', 'unknown_channel')",
            (report_date,),
        )
        self._insert_lines(cur, lines)
        self._insert_audits(cur, audits)
        now = dt.datetime.now().isoformat(timespec="seconds")
        cur.execute(
            """
            INSERT INTO ingested_batches(report_date, batch_kind, source_sig, updated_at)
            VALUES (?, 'raw_entegra', ?, ?)
            ON CONFLICT(report_date, batch_kind) DO UPDATE SET
              source_sig=excluded.source_sig, updated_at=excluded.updated_at
            """,
            (report_date, source_sig, now),
        )
        self.conn.commit()

    def upsert_legacy_lines(self, lines: Sequence[Dict[str, Any]]) -> Tuple[int, int]:
        """
        Eski aylik takip dosyasindan gelen satirlari yalnizca ilgili (report_date, 1P/3P)
        icin ham veri yoksa ekler. Ham veriyi asla ezmez.
        Dondurulen: (eklenen_satir, atlanan_satir)
        """
        cur = self.conn.cursor()
        raw_qlik_dates = {
            r[0]
            for r in cur.execute("SELECT DISTINCT report_date FROM daily_sales_lines WHERE source_type = 'raw_qlik'")
        }
        raw_entegra_dates = {
            r[0]
            for r in cur.execute("SELECT DISTINCT report_date FROM daily_sales_lines WHERE source_type = 'raw_entegra'")
        }

        to_insert: List[Dict[str, Any]] = []
        skipped = 0
        dates_to_clear_1p = set()
        dates_to_clear_3p = set()
        for ln in lines:
            rd = ln["report_date"]
            is_1p = ln["channel_key"] == "HB_1P_Retail"
            if is_1p:
                if rd in raw_qlik_dates:
                    skipped += 1
                    continue
                dates_to_clear_1p.add(rd)
            else:
                if rd in raw_entegra_dates:
                    skipped += 1
                    continue
                dates_to_clear_3p.add(rd)
            to_insert.append(ln)

        for rd in dates_to_clear_1p:
            cur.execute(
                "DELETE FROM daily_sales_lines WHERE report_date = ? AND source_type = 'legacy_tracker' AND channel_key = 'HB_1P_Retail'",
                (rd,),
            )
        for rd in dates_to_clear_3p:
            cur.execute(
                "DELETE FROM daily_sales_lines WHERE report_date = ? AND source_type = 'legacy_tracker' AND channel_key != 'HB_1P_Retail'",
                (rd,),
            )
        self._insert_lines(cur, to_insert)
        self.conn.commit()
        return len(to_insert), skipped

    def _insert_lines(self, cur: sqlite3.Cursor, lines: Sequence[Dict[str, Any]]) -> None:
        if not lines:
            return
        cur.executemany(
            """
            INSERT INTO daily_sales_lines (
                report_date, model_group, channel_key, sub_channel, seller, brand,
                category, sku, product_name, order_no, qty, net_sales, gross_sales,
                add_to_cart, add_to_list, is_return, source_type, source_file
            ) VALUES (
                :report_date, :model_group, :channel_key, :sub_channel, :seller, :brand,
                :category, :sku, :product_name, :order_no, :qty, :net_sales, :gross_sales,
                :add_to_cart, :add_to_list, :is_return, :source_type, :source_file
            )
            """,
            lines,
        )

    def _insert_audits(self, cur: sqlite3.Cursor, audits: Sequence[Dict[str, Any]]) -> None:
        if not audits:
            return
        cur.executemany(
            """
            INSERT INTO audit_events (report_date, event_type, detail, row_count, net_amount)
            VALUES (:report_date, :event_type, :detail, :row_count, :net_amount)
            """,
            audits,
        )

    def get_batch_sig(self, report_date: str, batch_kind: str) -> Optional[str]:
        row = self.conn.execute(
            "SELECT source_sig FROM ingested_batches WHERE report_date = ? AND batch_kind = ?",
            (report_date, batch_kind),
        ).fetchone()
        return row[0] if row else None

    def get_lines(self, start_date: str, end_date: str) -> List[Dict[str, Any]]:
        rows = self.conn.execute(
            """
            SELECT report_date, model_group, channel_key, sub_channel, seller, brand,
                   category, sku, product_name, order_no, qty, net_sales, gross_sales,
                   add_to_cart, add_to_list, is_return, source_type, source_file
            FROM daily_sales_lines
            WHERE report_date >= ? AND report_date <= ?
            ORDER BY report_date, channel_key, brand, sku
            """,
            (start_date, end_date),
        ).fetchall()
        return [dict(r) for r in rows]

    def get_audits(self, start_date: str, end_date: str) -> List[Dict[str, Any]]:
        rows = self.conn.execute(
            """
            SELECT report_date, event_type, detail, row_count, net_amount
            FROM audit_events
            WHERE report_date >= ? AND report_date <= ?
            ORDER BY report_date, event_type, detail
            """,
            (start_date, end_date),
        ).fetchall()
        return [dict(r) for r in rows]

    def get_latest_date(self, prefer_raw: bool = True) -> Optional[str]:
        if prefer_raw:
            row = self.conn.execute(
                "SELECT MAX(report_date) FROM daily_sales_lines WHERE source_type IN ('raw_qlik', 'raw_entegra')"
            ).fetchone()
            if row and row[0]:
                return row[0]
        row = self.conn.execute("SELECT MAX(report_date) FROM daily_sales_lines").fetchone()
        return row[0] if row and row[0] else None

    def get_available_dates(self, start_date: str, end_date: str) -> List[str]:
        rows = self.conn.execute(
            "SELECT DISTINCT report_date FROM daily_sales_lines WHERE report_date >= ? AND report_date <= ? ORDER BY report_date",
            (start_date, end_date),
        ).fetchall()
        return [r[0] for r in rows]

    def get_totals(self, start_date: str, end_date: str) -> Dict[str, float]:
        row = self.conn.execute(
            """
            SELECT
                COALESCE(SUM(qty), 0) AS qty,
                COALESCE(SUM(net_sales), 0) AS net_sales,
                COALESCE(SUM(gross_sales), 0) AS gross_sales,
                COALESCE(SUM(CASE WHEN model_group = '1P Retail' THEN net_sales ELSE 0 END), 0) AS net_1p,
                COALESCE(SUM(CASE WHEN model_group = '3P Pazaryeri' THEN net_sales ELSE 0 END), 0) AS net_3p,
                COALESCE(SUM(CASE WHEN model_group = 'D2C Online' THEN net_sales ELSE 0 END), 0) AS net_d2c
            FROM daily_sales_lines
            WHERE report_date >= ? AND report_date <= ?
            """,
            (start_date, end_date),
        ).fetchone()
        return {
            "qty": float(row["qty"]),
            "net_sales": float(row["net_sales"]),
            "gross_sales": float(row["gross_sales"]),
            "net_1p": float(row["net_1p"]),
            "net_3p": float(row["net_3p"]),
            "net_d2c": float(row["net_d2c"]),
        }

    def get_source_coverage(self, report_date: str) -> Dict[str, Any]:
        rows = self.conn.execute(
            "SELECT source_type, COUNT(*) AS cnt FROM daily_sales_lines WHERE report_date = ? GROUP BY source_type",
            (report_date,),
        ).fetchall()
        counts = {r["source_type"]: int(r["cnt"]) for r in rows}
        batches = self.conn.execute(
            "SELECT batch_kind, updated_at FROM ingested_batches WHERE report_date = ?",
            (report_date,),
        ).fetchall()
        batch_map = {r["batch_kind"]: r["updated_at"] for r in batches}
        return {
            "raw_qlik": counts.get("raw_qlik", 0),
            "raw_entegra": counts.get("raw_entegra", 0),
            "legacy_tracker": counts.get("legacy_tracker", 0),
            "batches": batch_map,
        }

    def get_brand_totals(self, start_date: str, end_date: str) -> Dict[str, float]:
        rows = self.conn.execute(
            """
            SELECT brand, COALESCE(SUM(net_sales), 0) AS net_sales
            FROM daily_sales_lines
            WHERE report_date >= ? AND report_date <= ?
            GROUP BY brand
            """,
            (start_date, end_date),
        ).fetchall()
        return {r["brand"]: float(r["net_sales"]) for r in rows}

    def replace_monthly_history(self, year: int, records: Sequence[Dict[str, Any]]) -> None:
        """Bir yil icin monthly_history tablosunu idempotent olarak degistirir."""
        cur = self.conn.cursor()
        cur.execute("DELETE FROM monthly_history WHERE year = ?", (year,))
        if records:
            cur.executemany(
                """
                INSERT INTO monthly_history (
                    year, month, brand, channel_key, channel_label, qty, net_sales, gross_sales, source_file
                ) VALUES (
                    :year, :month, :brand, :channel_key, :channel_label, :qty, :net_sales, :gross_sales, :source_file
                )
                """,
                records,
            )
        self.conn.commit()

    def get_monthly_history(self, year: int) -> List[Dict[str, Any]]:
        rows = self.conn.execute(
            """
            SELECT year, month, brand, channel_key, channel_label, qty, net_sales, gross_sales, source_file
            FROM monthly_history
            WHERE year = ?
            ORDER BY brand, channel_key, month
            """,
            (year,),
        ).fetchall()
        return [dict(r) for r in rows]

    def get_yearly_live_monthly(self, year: int) -> List[Dict[str, Any]]:
        """Canli daily_sales_lines tablosundan secilen yilin aylik (marka x kanal) ozetini dondurur."""
        prefix = f"{year}-"
        rows = self.conn.execute(
            """
            SELECT
                CAST(substr(report_date, 6, 2) AS INTEGER) AS month,
                brand,
                channel_key,
                COALESCE(SUM(qty), 0) AS qty,
                COALESCE(SUM(net_sales), 0) AS net_sales,
                COALESCE(SUM(gross_sales), 0) AS gross_sales
            FROM daily_sales_lines
            WHERE report_date LIKE ?
            GROUP BY month, brand, channel_key
            ORDER BY brand, channel_key, month
            """,
            (prefix + "%",),
        ).fetchall()
        return [
            {
                "year": year,
                "month": int(r["month"]),
                "brand": r["brand"],
                "channel_key": r["channel_key"],
                "channel_label": r["channel_key"],
                "qty": float(r["qty"]),
                "net_sales": float(r["net_sales"]),
                "gross_sales": float(r["gross_sales"]),
                "source_file": "satis_hafiza.sqlite (Canlı)",
            }
            for r in rows
        ]

    def upsert_sku_aliases(self, aliases: Sequence[Dict[str, Any]]) -> int:
        if not aliases:
            return 0
        cur = self.conn.cursor()
        cur.executemany(
            """
            INSERT INTO sku_aliases (external_sku, canonical_sku, mfg_code, barcode, brand, source)
            VALUES (:external_sku, :canonical_sku, :mfg_code, :barcode, :brand, :source)
            ON CONFLICT(external_sku) DO UPDATE SET
              canonical_sku=excluded.canonical_sku,
              mfg_code=CASE WHEN excluded.mfg_code != '' THEN excluded.mfg_code ELSE sku_aliases.mfg_code END,
              barcode=CASE WHEN excluded.barcode != '' THEN excluded.barcode ELSE sku_aliases.barcode END,
              brand=CASE WHEN excluded.brand != '' THEN excluded.brand ELSE sku_aliases.brand END,
              source=excluded.source
            """,
            aliases,
        )
        self.conn.commit()
        return len(aliases)

    def get_sku_aliases(self) -> Dict[str, str]:
        rows = self.conn.execute("SELECT external_sku, canonical_sku FROM sku_aliases").fetchall()
        return {str(r["external_sku"]).strip().upper(): str(r["canonical_sku"]).strip().upper() for r in rows}
