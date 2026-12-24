"""SQLite tables for balcony cards. Independent of delivery-schedule migrations."""

from __future__ import annotations

import sqlite3


def init_balcony_card_schema(cur: sqlite3.Cursor) -> None:
    """Карточка балкона «Инд изд»: шапка, марки, кг по строкам шаблона, закладные."""
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS balcony_card (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            customer_name TEXT,
            comment TEXT,
            amo_deal_id TEXT,
            status TEXT NOT NULL DEFAULT 'draft'
                CHECK (status IN ('draft', 'on_review', 'confirmed')),
            concrete_class TEXT,
            concrete_label TEXT,
            drawing_filename TEXT,
            drawing_path TEXT,
            created_by INTEGER NOT NULL,
            updated_by INTEGER,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS balcony_card_item (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            card_id INTEGER NOT NULL REFERENCES balcony_card(id) ON DELETE CASCADE,
            sort_order INTEGER NOT NULL,
            mark_name TEXT NOT NULL,
            qty INTEGER NOT NULL CHECK (qty >= 0),
            concrete_m3 REAL NOT NULL CHECK (concrete_m3 > 0),
            UNIQUE (card_id, sort_order)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS balcony_card_qty (
            item_id INTEGER NOT NULL REFERENCES balcony_card_item(id) ON DELETE CASCADE,
            template_row INTEGER NOT NULL,
            qty_per_unit REAL NOT NULL DEFAULT 0 CHECK (qty_per_unit >= 0),
            PRIMARY KEY (item_id, template_row)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS balcony_card_embed (
            card_id INTEGER NOT NULL REFERENCES balcony_card(id) ON DELETE CASCADE,
            template_row INTEGER NOT NULL,
            name TEXT,
            unit_price REAL,
            PRIMARY KEY (card_id, template_row)
        )
        """
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_balcony_card_amo_deal_id ON balcony_card(amo_deal_id)"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_balcony_card_updated_at ON balcony_card(updated_at)"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_balcony_card_item_card ON balcony_card_item(card_id)"
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS balcony_card_crop (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            card_id INTEGER NOT NULL REFERENCES balcony_card(id) ON DELETE CASCADE,
            kind TEXT NOT NULL CHECK (kind IN ('spec', 'steel')),
            mark_hint TEXT,
            filename TEXT NOT NULL,
            path TEXT NOT NULL,
            content_type TEXT NOT NULL,
            created_by INTEGER NOT NULL,
            created_at TEXT NOT NULL
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS balcony_card_ocr_run (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            crop_id INTEGER NOT NULL REFERENCES balcony_card_crop(id) ON DELETE CASCADE,
            status TEXT NOT NULL CHECK (status IN ('ok', 'error')),
            engine TEXT NOT NULL,
            grid_json TEXT,
            error_text TEXT,
            created_at TEXT NOT NULL
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS balcony_card_ocr_draft (
            card_id INTEGER PRIMARY KEY REFERENCES balcony_card(id) ON DELETE CASCADE,
            payload_json TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            updated_by INTEGER
        )
        """
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_balcony_card_crop_card ON balcony_card_crop(card_id)"
    )
    cur.execute(
        "CREATE INDEX IF NOT EXISTS idx_balcony_card_ocr_run_crop ON balcony_card_ocr_run(crop_id)"
    )
