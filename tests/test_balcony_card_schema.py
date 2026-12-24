"""Аддитивная схема карточки балкона в plita.db."""

from __future__ import annotations

import sqlite3
from pathlib import Path

from core import kp_db_schema
from core.kp_db_common import _connect

_TS = "2026-12-22T12:00:00"


def _fresh_db(tmp_path: Path, name: str = "test.db") -> str:
    db_path = str(tmp_path / name)
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    return db_path


def _columns(conn: sqlite3.Connection, table: str) -> set[str]:
    return {row[1] for row in conn.execute(f"PRAGMA table_info({table})")}


def test_balcony_schema_init_is_separable_from_schedule_migrations(tmp_path: Path) -> None:
    """Balcony tables can be created without running delivery-schedule migrations."""
    from core.balcony_card_schema import init_balcony_card_schema
    from core.kp_db_common import _connect as connect

    db_path = str(tmp_path / "balcony-only.db")
    with connect(db_path) as conn:
        init_balcony_card_schema(conn.cursor())
        conn.commit()
        tables = {
            row[0]
            for row in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            )
        }
    assert {
        "balcony_card",
        "balcony_card_item",
        "balcony_card_qty",
        "balcony_card_embed",
        "balcony_card_crop",
        "balcony_card_ocr_run",
        "balcony_card_ocr_draft",
    } <= tables
    assert "delivery_batch_item" not in tables
    assert "origin_plate_id" not in tables


def test_ensure_schema_creates_balcony_tables(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path)
    with _connect(db_path) as conn:
        assert _columns(conn, "balcony_card") == {
            "id",
            "title",
            "customer_name",
            "comment",
            "amo_deal_id",
            "status",
            "concrete_class",
            "concrete_label",
            "drawing_filename",
            "drawing_path",
            "created_by",
            "updated_by",
            "created_at",
            "updated_at",
        }
        assert _columns(conn, "balcony_card_item") == {
            "id",
            "card_id",
            "sort_order",
            "mark_name",
            "qty",
            "concrete_m3",
        }
        assert _columns(conn, "balcony_card_qty") == {
            "item_id",
            "template_row",
            "qty_per_unit",
        }
        assert _columns(conn, "balcony_card_embed") == {
            "card_id",
            "template_row",
            "name",
            "unit_price",
        }
        assert _columns(conn, "balcony_card_crop") == {
            "id",
            "card_id",
            "kind",
            "mark_hint",
            "filename",
            "path",
            "content_type",
            "created_by",
            "created_at",
        }
        assert _columns(conn, "balcony_card_ocr_run") == {
            "id",
            "crop_id",
            "status",
            "engine",
            "grid_json",
            "error_text",
            "created_at",
        }
        assert _columns(conn, "balcony_card_ocr_draft") == {
            "card_id",
            "payload_json",
            "updated_at",
            "updated_by",
        }


def test_schema_init_is_idempotent(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "idem.db")
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    kp_db_schema._init_schema_impl(db_path)


def test_kp_tables_unchanged(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "kp.db")
    with _connect(db_path) as conn:
        offer_cols = _columns(conn, "KP_offers")
        plate_cols = _columns(conn, "kp_plates")
    assert "balcony_card_id" not in offer_cols
    assert "ind_izd" not in offer_cols
    assert "balcony_card_id" not in plate_cols


def test_qty_and_concrete_checks_and_cascade(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "checks.db")
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO balcony_card (
                title, status, created_by, created_at, updated_at
            ) VALUES ('Комплект', 'draft', 1, ?, ?)
            """,
            (_TS, _TS),
        )
        card_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO balcony_card_item (
                card_id, sort_order, mark_name, qty, concrete_m3
            ) VALUES (?, 1, 'БП-1-1', 0, 0.58)
            """,
            (card_id,),
        )
        item_id = int(cur.lastrowid)
        try:
            cur.execute(
                """
                INSERT INTO balcony_card_item (
                    card_id, sort_order, mark_name, qty, concrete_m3
                ) VALUES (?, 2, 'Плохо', -1, 0.5)
                """,
                (card_id,),
            )
            raise AssertionError("qty < 0 must fail CHECK")
        except sqlite3.IntegrityError:
            pass
        try:
            cur.execute(
                """
                INSERT INTO balcony_card_item (
                    card_id, sort_order, mark_name, qty, concrete_m3
                ) VALUES (?, 3, 'Плохо', 1, 0)
                """,
                (card_id,),
            )
            raise AssertionError("concrete_m3 > 0 must fail CHECK")
        except sqlite3.IntegrityError:
            pass
        try:
            cur.execute(
                """
                INSERT INTO balcony_card_item (
                    card_id, sort_order, mark_name, qty, concrete_m3
                ) VALUES (?, 1, 'Дубль', 1, 0.5)
                """,
                (card_id,),
            )
            raise AssertionError("UNIQUE (card_id, sort_order) must fail")
        except sqlite3.IntegrityError:
            pass
        cur.execute(
            "INSERT INTO balcony_card_qty (item_id, template_row, qty_per_unit) VALUES (?, 15, 2.36)",
            (item_id,),
        )
        cur.execute(
            "INSERT INTO balcony_card_embed (card_id, template_row, name) VALUES (?, 85, 'МН-1')",
            (card_id,),
        )
        conn.commit()
        cur.execute("DELETE FROM balcony_card WHERE id = ?", (card_id,))
        conn.commit()
        assert cur.execute("SELECT COUNT(*) FROM balcony_card_item").fetchone()[0] == 0
        assert cur.execute("SELECT COUNT(*) FROM balcony_card_qty").fetchone()[0] == 0
        assert cur.execute("SELECT COUNT(*) FROM balcony_card_embed").fetchone()[0] == 0


def test_amo_deal_id_is_not_unique(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "amo.db")
    with _connect(db_path) as conn:
        cur = conn.cursor()
        for title in ("A", "B"):
            cur.execute(
                """
                INSERT INTO balcony_card (
                    title, amo_deal_id, status, created_by, created_at, updated_at
                ) VALUES (?, '123', 'draft', 1, ?, ?)
                """,
                (title, _TS, _TS),
            )
        conn.commit()
        count = cur.execute(
            "SELECT COUNT(*) FROM balcony_card WHERE amo_deal_id = '123'"
        ).fetchone()[0]
        assert count == 2


def test_gitignore_covers_balcony_pdf_dir() -> None:
    text = Path(__file__).resolve().parents[1].joinpath(".gitignore").read_text(encoding="utf-8")
    assert ".app_data/balcony-cards/" in text


def test_status_check_rejects_unknown_value(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "status.db")
    with _connect(db_path) as conn:
        cur = conn.cursor()
        try:
            cur.execute(
                """
                INSERT INTO balcony_card (
                    title, status, created_by, created_at, updated_at
                ) VALUES ('Комплект', 'archived', 1, ?, ?)
                """,
                (_TS, _TS),
            )
            raise AssertionError("unknown status must fail CHECK")
        except sqlite3.IntegrityError:
            pass


def test_docker_compose_persists_balcony_cards_dir() -> None:
    root = Path(__file__).resolve().parents[1]
    for name in ("docker-compose.yml", "docker-compose.split.yml"):
        text = (root / name).read_text(encoding="utf-8")
        assert "BALCONY_CARDS_DIR: /data/balcony-cards" in text
    entrypoint = (root / "docker" / "entrypoint.sh").read_text(encoding="utf-8")
    assert "/data/balcony-cards" in entrypoint
