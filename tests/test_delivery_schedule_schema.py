"""Delivery schedule schema (T1): delivery_schedule / delivery_batch / delivery_batch_item."""

from __future__ import annotations

import sqlite3
from pathlib import Path

import pytest

from core import kp_db_schema
from core.kp_db_audit import audit_append
from core.kp_db_common import _connect

_TS = "2026-08-07T12:00:00"


def _fresh_db(tmp_path: Path, name: str = "test.db") -> str:
    db_path = str(tmp_path / name)
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    return db_path


def _seed_kp_with_plate(conn: sqlite3.Connection, kp_id: int = 1) -> int:
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO KP_offers (kp_id, creation_date) VALUES (?, '2026-08-07')",
        (kp_id,),
    )
    cur.execute(
        """
        INSERT INTO kp_plates (kp_id, position_number, plate_name, qty)
        VALUES (?, 1, 'ПБ 60-12-8п', 10)
        """,
        (kp_id,),
    )
    return int(cur.lastrowid)


def _seed_schedule(
    conn: sqlite3.Connection, kp_id: int, plate_id: int
) -> tuple[int, int, int]:
    """schedule → batch → item chain; returns (schedule_id, batch_id, item_id)."""
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO delivery_schedule (
            kp_id, invoice_number, contract_number, status, created_at, updated_at
        ) VALUES (?, 'СЧ-101', 'Д-5', 'draft', ?, ?)
        """,
        (kp_id, _TS, _TS),
    )
    schedule_id = int(cur.lastrowid)
    cur.execute(
        """
        INSERT INTO delivery_batch (
            schedule_id, name, deliver_from, deliver_to, produce_by, sort_order
        ) VALUES (?, '1 этаж', '2026-09-01', '2026-09-10', '2026-08-25', 1)
        """,
        (schedule_id,),
    )
    batch_id = int(cur.lastrowid)
    cur.execute(
        "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (?, ?, 3)",
        (batch_id, plate_id),
    )
    return schedule_id, batch_id, int(cur.lastrowid)


def _count(conn: sqlite3.Connection, table: str) -> int:
    return int(conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0])


def test_ensure_schema_idempotent_with_delivery_schedule(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "idem.db")
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)  # second pass must not fail
    kp_db_schema._init_schema_impl(db_path)  # direct re-init must not fail either


def test_delivery_tables_have_expected_columns(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "fresh.db")

    with _connect(db_path) as conn:
        cur = conn.cursor()

        cur.execute("PRAGMA table_info(delivery_schedule)")
        schedule_cols = {row[1]: row for row in cur.fetchall()}
        assert schedule_cols.keys() == {
            "id",
            "kp_id",
            "invoice_number",
            "contract_number",
            "status",
            "created_at",
            "updated_at",
        }
        assert schedule_cols["kp_id"][3] == 1  # NOT NULL
        assert schedule_cols["status"][4] == "'draft'"  # DEFAULT 'draft'

        cur.execute("PRAGMA table_info(delivery_batch)")
        batch_cols = {row[1]: row for row in cur.fetchall()}
        assert batch_cols.keys() == {
            "id",
            "schedule_id",
            "name",
            "deliver_from",
            "deliver_to",
            "produce_by",
            "sort_order",
        }
        assert batch_cols["schedule_id"][3] == 1  # NOT NULL
        assert batch_cols["sort_order"][4] == "0"  # DEFAULT 0

        cur.execute("PRAGMA table_info(delivery_batch_item)")
        item_cols = {row[1]: row for row in cur.fetchall()}
        assert item_cols.keys() == {"id", "batch_id", "plate_id", "qty"}
        assert item_cols["qty"][3] == 1  # NOT NULL


def test_delivery_schedule_unique_kp_id(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "unique.db")

    with _connect(db_path) as conn:
        _seed_kp_with_plate(conn, kp_id=1)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO delivery_schedule (kp_id, status, created_at, updated_at)
            VALUES (1, 'draft', ?, ?)
            """,
            (_TS, _TS),
        )
        conn.commit()

        with pytest.raises(sqlite3.IntegrityError):
            cur.execute(
                """
                INSERT INTO delivery_schedule (kp_id, status, created_at, updated_at)
                VALUES (1, 'active', ?, ?)
                """,
                (_TS, _TS),
            )
        conn.rollback()

        assert _count(conn, "delivery_schedule") == 1


def test_delivery_schedule_fk_requires_existing_kp(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "fk.db")

    with _connect(db_path) as conn:
        cur = conn.cursor()
        with pytest.raises(sqlite3.IntegrityError):
            cur.execute(
                """
                INSERT INTO delivery_schedule (kp_id, status, created_at, updated_at)
                VALUES (999, 'draft', ?, ?)
                """,
                (_TS, _TS),
            )
        conn.rollback()


def test_delivery_schedule_defaults(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "defaults.db")

    with _connect(db_path) as conn:
        _seed_kp_with_plate(conn, kp_id=1)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO delivery_schedule (kp_id, created_at, updated_at)
            VALUES (1, ?, ?)
            """,
            (_TS, _TS),
        )
        schedule_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by
            ) VALUES (?, 'партия', '2026-09-01', '2026-09-10', '2026-08-25')
            """,
            (schedule_id,),
        )
        conn.commit()

        cur.execute(
            "SELECT status, invoice_number, contract_number "
            "FROM delivery_schedule WHERE id = ?",
            (schedule_id,),
        )
        assert cur.fetchone() == ("draft", None, None)

        cur.execute(
            "SELECT sort_order FROM delivery_batch WHERE schedule_id = ?",
            (schedule_id,),
        )
        assert cur.fetchone() == (0,)


def test_delete_kp_cascades_to_schedule_batches_items(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "cascade_kp.db")

    with _connect(db_path) as conn:
        plate_id = _seed_kp_with_plate(conn, kp_id=1)
        _seed_schedule(conn, kp_id=1, plate_id=plate_id)
        conn.commit()
        assert _count(conn, "delivery_schedule") == 1
        assert _count(conn, "delivery_batch") == 1
        assert _count(conn, "delivery_batch_item") == 1

        conn.execute("DELETE FROM KP_offers WHERE kp_id = 1")
        conn.commit()

        assert _count(conn, "delivery_schedule") == 0
        assert _count(conn, "delivery_batch") == 0
        assert _count(conn, "delivery_batch_item") == 0


def test_delete_batch_cascades_only_to_own_items(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "cascade_batch.db")

    with _connect(db_path) as conn:
        plate_id = _seed_kp_with_plate(conn, kp_id=1)
        schedule_id, batch_id, _ = _seed_schedule(conn, kp_id=1, plate_id=plate_id)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by
            ) VALUES (?, '2 этаж', '2026-10-01', '2026-10-10', '2026-09-25')
            """,
            (schedule_id,),
        )
        other_batch_id = int(cur.lastrowid)
        cur.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (?, ?, 2)",
            (other_batch_id, plate_id),
        )
        conn.commit()

        conn.execute("DELETE FROM delivery_batch WHERE id = ?", (batch_id,))
        conn.commit()

        assert _count(conn, "delivery_schedule") == 1
        assert _count(conn, "delivery_batch") == 1
        assert _count(conn, "delivery_batch_item") == 1
        cur.execute("SELECT batch_id, qty FROM delivery_batch_item")
        assert cur.fetchone() == (other_batch_id, 2)


def test_delete_plate_does_not_wipe_batch_items(tmp_path: Path) -> None:
    """T38: ключ спроса позиции партии переживает удаление строки КП."""
    db_path = _fresh_db(tmp_path, "durable_plate.db")

    with _connect(db_path) as conn:
        plate_id = _seed_kp_with_plate(conn, kp_id=1)
        schedule_id, batch_id, _ = _seed_schedule(conn, kp_id=1, plate_id=plate_id)
        conn.commit()

        conn.execute("DELETE FROM kp_plates WHERE id = ?", (plate_id,))
        conn.commit()

        assert _count(conn, "delivery_batch_item") == 1
        cur = conn.cursor()
        cur.execute("SELECT plate_id, qty FROM delivery_batch_item")
        assert cur.fetchone() == (plate_id, 3)
        assert _count(conn, "delivery_batch") == 1
        assert _count(conn, "delivery_schedule") == 1
        assert schedule_id > 0
        assert batch_id > 0


@pytest.mark.parametrize("bad_qty", [0, -1, -100])
def test_delivery_batch_item_qty_check_rejects_non_positive(
    tmp_path: Path, bad_qty: int
) -> None:
    db_path = _fresh_db(tmp_path, f"check_qty_{bad_qty}.db")

    with _connect(db_path) as conn:
        plate_id = _seed_kp_with_plate(conn, kp_id=1)
        _, batch_id, _ = _seed_schedule(conn, kp_id=1, plate_id=plate_id)
        conn.commit()

        with pytest.raises(sqlite3.IntegrityError):
            conn.execute(
                "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) "
                "VALUES (?, ?, ?)",
                (batch_id, plate_id, bad_qty),
            )
        conn.rollback()


def test_delivery_batch_item_qty_allows_one(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "check_qty_ok.db")

    with _connect(db_path) as conn:
        plate_id = _seed_kp_with_plate(conn, kp_id=1)
        _, batch_id, _ = _seed_schedule(conn, kp_id=1, plate_id=plate_id)
        conn.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) "
            "VALUES (?, ?, 1)",
            (batch_id, plate_id),
        )
        conn.commit()

        assert _count(conn, "delivery_batch_item") == 2


def test_delivery_indexes_exist(tmp_path: Path) -> None:
    db_path = _fresh_db(tmp_path, "indexes.db")

    with _connect(db_path) as conn:
        cur = conn.cursor()

        def indexed_columns(table: str) -> dict[str, list[str]]:
            cur.execute(f"PRAGMA index_list({table})")
            result: dict[str, list[str]] = {}
            for row in cur.fetchall():
                index_name = row[1]
                cur.execute(f"PRAGMA index_info({index_name})")
                result[index_name] = [info[2] for info in cur.fetchall()]
            return result

        batch_indexes = indexed_columns("delivery_batch")
        assert batch_indexes.get("idx_delivery_batch_schedule") == ["schedule_id"]

        item_indexes = indexed_columns("delivery_batch_item")
        assert item_indexes.get("idx_delivery_batch_item_batch") == ["batch_id"]
        assert item_indexes.get("idx_delivery_batch_item_plate") == ["plate_id"]

        cur.execute("PRAGMA foreign_key_list(delivery_batch_item)")
        fk_tables = {row[2] for row in cur.fetchall()}
        assert "kp_plates" not in fk_tables
        assert "delivery_batch" in fk_tables

        cur.execute("PRAGMA table_info(kp_plates)")
        plate_cols = {row[1] for row in cur.fetchall()}
        assert "origin_plate_id" in plate_cols
        cur.execute("PRAGMA table_info(plate_status_log)")
        log_cols = {row[1] for row in cur.fetchall()}
        assert "origin_plate_id" in log_cols
        assert "position_number" in log_cols


def test_legacy_cascade_batch_item_migrates_and_survives_plate_delete(
    tmp_path: Path,
) -> None:
    """Старая таблица с CASCADE пересобирается; состав партии переживает purge."""
    db_path = str(tmp_path / "legacy_cascade.db")
    with sqlite3.connect(db_path) as conn:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute(
            "CREATE TABLE KP_offers (kp_id INTEGER PRIMARY KEY, creation_date TEXT NOT NULL)"
        )
        conn.execute(
            """
            CREATE TABLE kp_plates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                plate_name TEXT NOT NULL,
                qty INTEGER NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE delivery_schedule (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL UNIQUE,
                invoice_number TEXT,
                contract_number TEXT,
                status TEXT NOT NULL DEFAULT 'draft',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE delivery_batch (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                schedule_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                deliver_from TEXT NOT NULL,
                deliver_to TEXT NOT NULL,
                produce_by TEXT NOT NULL,
                sort_order INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE delivery_batch_item (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                batch_id INTEGER NOT NULL,
                plate_id INTEGER NOT NULL,
                qty INTEGER NOT NULL CHECK (qty >= 1),
                FOREIGN KEY (batch_id) REFERENCES delivery_batch(id) ON DELETE CASCADE,
                FOREIGN KEY (plate_id) REFERENCES kp_plates(id) ON DELETE CASCADE
            )
            """
        )
        conn.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        conn.execute(
            "INSERT INTO kp_plates (kp_id, plate_name, qty) VALUES (1, 'ПБ 60', 10)"
        )
        conn.execute(
            """
            INSERT INTO delivery_schedule (
                kp_id, status, created_at, updated_at
            ) VALUES (1, 'draft', ?, ?)
            """,
            (_TS, _TS),
        )
        conn.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by
            ) VALUES (1, '1 этаж', '2026-09-01', '2026-09-10', '2026-08-25')
            """
        )
        conn.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (1, 1, 3)"
        )
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        conn.execute("DELETE FROM kp_plates WHERE id = 1")
        conn.commit()
        assert _count(conn, "delivery_batch_item") == 1
        cur = conn.cursor()
        cur.execute("PRAGMA foreign_key_list(delivery_batch_item)")
        assert "kp_plates" not in {row[2] for row in cur.fetchall()}


def test_origin_backfill_links_legacy_split_remainder(tmp_path: Path) -> None:
    """T51: старый остаток разреза с origin NULL получает ключ исходной строки."""
    db_path = _fresh_db(tmp_path, "origin_backfill.db")
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (12, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, length_m, width_m,
                load_class, qty, status, origin_plate_id
            ) VALUES (12, 1, 'ПБ 60-12-8п', 6.0, 1.2, 800, 4, 'в плане', NULL)
            """
        )
        origin_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, length_m, width_m,
                load_class, qty, status, origin_plate_id
            ) VALUES (12, 1, 'ПБ 60-12-8п', 6.0, 1.2, 800, 2, 'в плане', NULL)
            """
        )
        remainder_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, length_m, width_m,
                load_class, qty, status, origin_plate_id
            ) VALUES (12, 2, 'ПБ 60-12-8п', 6.0, 1.2, 800, 8, 'в производстве', NULL)
            """
        )
        neighbor_id = int(cur.lastrowid)
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        rows = {
            int(row[0]): row[1]
            for row in conn.execute(
                "SELECT id, origin_plate_id FROM kp_plates WHERE kp_id = 12"
            )
        }
    assert rows[origin_id] is None
    assert int(rows[remainder_id]) == origin_id
    assert rows[neighbor_id] is None


def test_crash_after_drop_restores_batch_items_from_durable(tmp_path: Path) -> None:
    """T52: обрыв после DROP не должен создать пустую таблицу вместо состава."""
    db_path = _fresh_db(tmp_path, "crash_drop.db")
    with _connect(db_path) as conn:
        plate_id = _seed_kp_with_plate(conn, kp_id=1)
        _seed_schedule(conn, kp_id=1, plate_id=plate_id)
        conn.commit()
        conn.execute("PRAGMA foreign_keys = OFF")
        conn.execute(
            """
            CREATE TABLE delivery_batch_item_durable (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                batch_id INTEGER NOT NULL,
                plate_id INTEGER NOT NULL,
                qty INTEGER NOT NULL CHECK (qty >= 1),
                FOREIGN KEY (batch_id) REFERENCES delivery_batch(id) ON DELETE CASCADE
            )
            """
        )
        conn.execute(
            """
            INSERT INTO delivery_batch_item_durable (id, batch_id, plate_id, qty)
            SELECT id, batch_id, plate_id, qty FROM delivery_batch_item
            """
        )
        conn.execute("DROP TABLE delivery_batch_item")
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        assert _count(conn, "delivery_batch_item") == 1
        row = conn.execute(
            "SELECT plate_id, qty FROM delivery_batch_item"
        ).fetchone()
        assert row == (plate_id, 3)
        leftover = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' "
            "AND name='delivery_batch_item_durable'"
        ).fetchone()
        assert leftover is None


def test_crash_after_durable_copy_finishes_rebuild(tmp_path: Path) -> None:
    """T52: обрыв после копирования в durable не падает table already exists."""
    db_path = str(tmp_path / "crash_copy.db")
    with sqlite3.connect(db_path) as conn:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute(
            "CREATE TABLE KP_offers (kp_id INTEGER PRIMARY KEY, creation_date TEXT NOT NULL)"
        )
        conn.execute(
            """
            CREATE TABLE kp_plates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL,
                plate_name TEXT NOT NULL,
                qty INTEGER NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE delivery_schedule (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kp_id INTEGER NOT NULL UNIQUE,
                invoice_number TEXT,
                contract_number TEXT,
                status TEXT NOT NULL DEFAULT 'draft',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE delivery_batch (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                schedule_id INTEGER NOT NULL,
                name TEXT NOT NULL,
                deliver_from TEXT NOT NULL,
                deliver_to TEXT NOT NULL,
                produce_by TEXT NOT NULL,
                sort_order INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE delivery_batch_item (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                batch_id INTEGER NOT NULL,
                plate_id INTEGER NOT NULL,
                qty INTEGER NOT NULL CHECK (qty >= 1),
                FOREIGN KEY (batch_id) REFERENCES delivery_batch(id) ON DELETE CASCADE,
                FOREIGN KEY (plate_id) REFERENCES kp_plates(id) ON DELETE CASCADE
            )
            """
        )
        conn.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        conn.execute(
            "INSERT INTO kp_plates (kp_id, plate_name, qty) VALUES (1, 'ПБ 60', 10)"
        )
        conn.execute(
            """
            INSERT INTO delivery_schedule (
                kp_id, status, created_at, updated_at
            ) VALUES (1, 'draft', ?, ?)
            """,
            (_TS, _TS),
        )
        conn.execute(
            """
            INSERT INTO delivery_batch (
                schedule_id, name, deliver_from, deliver_to, produce_by
            ) VALUES (1, '1 этаж', '2026-09-01', '2026-09-10', '2026-08-25')
            """
        )
        conn.execute(
            "INSERT INTO delivery_batch_item (batch_id, plate_id, qty) VALUES (1, 1, 3)"
        )
        conn.execute(
            """
            CREATE TABLE delivery_batch_item_durable (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                batch_id INTEGER NOT NULL,
                plate_id INTEGER NOT NULL,
                qty INTEGER NOT NULL CHECK (qty >= 1),
                FOREIGN KEY (batch_id) REFERENCES delivery_batch(id) ON DELETE CASCADE
            )
            """
        )
        conn.execute(
            """
            INSERT INTO delivery_batch_item_durable (id, batch_id, plate_id, qty)
            SELECT id, batch_id, plate_id, qty FROM delivery_batch_item
            """
        )
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        assert _count(conn, "delivery_batch_item") == 1
        row = conn.execute(
            "SELECT plate_id, qty FROM delivery_batch_item"
        ).fetchone()
        assert row == (1, 3)
        cur = conn.cursor()
        cur.execute("PRAGMA foreign_key_list(delivery_batch_item)")
        assert "kp_plates" not in {item[2] for item in cur.fetchall()}


def test_durable_with_empty_batch_item_restores_composition(tmp_path: Path) -> None:
    """T52a: leftover durable и пустая delivery_batch_item без CASCADE не теряют состав."""
    db_path = _fresh_db(tmp_path, "durable_empty.db")
    with _connect(db_path) as conn:
        plate_id = _seed_kp_with_plate(conn, kp_id=1)
        _seed_schedule(conn, kp_id=1, plate_id=plate_id)
        conn.commit()
        conn.execute("PRAGMA foreign_keys = OFF")
        conn.execute(
            """
            CREATE TABLE delivery_batch_item_durable (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                batch_id INTEGER NOT NULL,
                plate_id INTEGER NOT NULL,
                qty INTEGER NOT NULL CHECK (qty >= 1),
                FOREIGN KEY (batch_id) REFERENCES delivery_batch(id) ON DELETE CASCADE
            )
            """
        )
        conn.execute(
            """
            INSERT INTO delivery_batch_item_durable (id, batch_id, plate_id, qty)
            SELECT id, batch_id, plate_id, qty FROM delivery_batch_item
            """
        )
        conn.execute("DELETE FROM delivery_batch_item")
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        assert _count(conn, "delivery_batch_item") == 1
        row = conn.execute(
            "SELECT plate_id, qty FROM delivery_batch_item"
        ).fetchone()
        assert row == (plate_id, 3)
        leftover = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' "
            "AND name='delivery_batch_item_durable'"
        ).fetchone()
        assert leftover is None


def _insert_legacy_sgp_send(
    conn: sqlite3.Connection,
    *,
    kp_id: int,
    plate_id: int,
    plate_name: str,
    plan_id: str,
    qty: int,
    length_m: float | None = None,
    width_m: float | None = None,
    load_class: int | None = None,
    origin_plate_id: int | None = None,
    position_number: int | None = None,
) -> None:
    cur = conn.cursor()
    cur.execute("PRAGMA table_info(plate_status_log)")
    log_cols = {row[1] for row in cur.fetchall()}
    if "position_number" in log_cols:
        conn.execute(
            """
            INSERT INTO plate_status_log (
                plate_id, kp_id, plate_name, plan_id, from_status, to_status,
                qty, reason, origin_plate_id, length_m, width_m, load_class,
                position_number
            ) VALUES (?, ?, ?, ?, 'в плане', 'on_sgp', ?, 'sgp_send', ?, ?, ?, ?, ?)
            """,
            (
                plate_id,
                kp_id,
                plate_name,
                plan_id,
                qty,
                origin_plate_id,
                length_m,
                width_m,
                load_class,
                position_number,
            ),
        )
        return
    conn.execute(
        """
        INSERT INTO plate_status_log (
            plate_id, kp_id, plate_name, plan_id, from_status, to_status,
            qty, reason, origin_plate_id, length_m, width_m, load_class
        ) VALUES (?, ?, ?, ?, 'в плане', 'on_sgp', ?, 'sgp_send', ?, ?, ?, ?)
        """,
        (
            plate_id,
            kp_id,
            plate_name,
            plan_id,
            qty,
            origin_plate_id,
            length_m,
            width_m,
            load_class,
        ),
    )


def _insert_legacy_warehouse_row(
    conn: sqlite3.Connection,
    *,
    kp_id: int,
    plate_name: str,
    length_m: float,
    width_m: float,
    load_class: int,
    qty: int,
    plan_id: str,
    origin_plate_id: int | None = None,
) -> int:
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO completed_plates (
            kp_id, plate_name, length_m, width_m, load_class,
            qty, completed_date, production_day, plan_id, origin_plate_id
        ) VALUES (?, ?, ?, ?, ?, ?, '07.08.2026', 1, ?, ?)
        """,
        (
            kp_id,
            plate_name,
            length_m,
            width_m,
            load_class,
            qty,
            plan_id,
            origin_plate_id,
        ),
    )
    return int(cur.lastrowid)


def test_backfill_unique_old_sgp_send_fills_journal_dims_and_warehouse_origin(
    tmp_path: Path,
) -> None:
    """Старая уникальная отправка: журнал получает размеры, склад — origin."""
    db_path = _fresh_db(tmp_path, "legacy_unique_send.db")
    plate_name = "ПБ 60-12-8п"
    plan_id = "plan-legacy"
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 1, ?, 8, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        plate_id = int(cur.lastrowid)
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=plate_id,
            plate_name=plate_name,
            plan_id=plan_id,
            qty=8,
        )
        warehouse_id = _insert_legacy_warehouse_row(
            conn,
            kp_id=1,
            plate_name=plate_name,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
            qty=8,
            plan_id=plan_id,
        )
        conn.execute("DELETE FROM kp_plates WHERE id = ?", (plate_id,))
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        journal = conn.execute(
            """
            SELECT length_m, width_m, load_class, origin_plate_id
            FROM plate_status_log
            WHERE plate_id = ? AND reason = 'sgp_send'
            """,
            (plate_id,),
        ).fetchone()
        origin = conn.execute(
            "SELECT origin_plate_id FROM completed_plates WHERE id = ?",
            (warehouse_id,),
        ).fetchone()
    assert journal is not None
    assert journal[0] == pytest.approx(6.0)
    assert journal[1] == pytest.approx(1.2)
    assert int(journal[2]) == 800
    assert origin is not None
    assert int(origin[0]) == plate_id


def test_backfill_does_not_glue_two_lengths_of_same_mark(tmp_path: Path) -> None:
    """Две длины одной марки: backfill не склеивает журнал и складской origin."""
    db_path = _fresh_db(tmp_path, "legacy_two_lengths.db")
    plate_name = "ПБ 60-12-8п"
    plan_id = "plan-legacy"
    length_a = 87.826
    length_b = 87.326
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 1, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, length_a),
        )
        plate_a = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 2, ?, 8, ?, 1.2, 800)
            """,
            (plate_name, length_b),
        )
        plate_b = int(cur.lastrowid)
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=plate_a,
            plate_name=plate_name,
            plan_id=plan_id,
            qty=8,
        )
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=plate_b,
            plate_name=plate_name,
            plan_id=plan_id,
            qty=8,
        )
        warehouse_a = _insert_legacy_warehouse_row(
            conn,
            kp_id=1,
            plate_name=plate_name,
            length_m=length_a,
            width_m=1.2,
            load_class=800,
            qty=8,
            plan_id=plan_id,
        )
        warehouse_b = _insert_legacy_warehouse_row(
            conn,
            kp_id=1,
            plate_name=plate_name,
            length_m=length_b,
            width_m=1.2,
            load_class=800,
            qty=8,
            plan_id=plan_id,
        )
        conn.execute("DELETE FROM kp_plates WHERE id IN (?, ?)", (plate_a, plate_b))
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        journal_rows = conn.execute(
            """
            SELECT plate_id, length_m, width_m, load_class
            FROM plate_status_log
            WHERE reason = 'sgp_send'
            ORDER BY plate_id
            """
        ).fetchall()
        origins = {
            int(row[0]): row[1]
            for row in conn.execute(
                "SELECT id, origin_plate_id FROM completed_plates"
            )
        }
    assert len(journal_rows) == 2
    for _plate_id, length_m, width_m, load_class in journal_rows:
        assert length_m is None
        assert width_m is None
        assert load_class is None
    assert origins[warehouse_a] is None
    assert origins[warehouse_b] is None


def test_backfill_journal_dims_from_live_plate_does_not_overwrite(
    tmp_path: Path,
) -> None:
    """Живая строка заполняет пустые размеры журнала и не затирает уже записанные."""
    db_path = _fresh_db(tmp_path, "legacy_live_dims.db")
    plate_name = "ПБ 60-12-8п"
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 1, ?, 8, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        live_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 2, ?, 8, 5.5, 1.2, 800)
            """,
            (plate_name,),
        )
        filled_id = int(cur.lastrowid)
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=live_id,
            plate_name=plate_name,
            plan_id="plan-live",
            qty=8,
        )
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=filled_id,
            plate_name=plate_name,
            plan_id="plan-live",
            qty=8,
            length_m=5.5,
            width_m=1.2,
            load_class=800,
        )
        conn.commit()

    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)

    with _connect(db_path) as conn:
        live_journal = conn.execute(
            """
            SELECT length_m, width_m, load_class
            FROM plate_status_log WHERE plate_id = ?
            """,
            (live_id,),
        ).fetchone()
        filled_journal = conn.execute(
            """
            SELECT length_m FROM plate_status_log WHERE plate_id = ?
            """,
            (filled_id,),
        ).fetchone()
    assert live_journal is not None
    assert live_journal[0] == pytest.approx(6.0)
    assert live_journal[1] == pytest.approx(1.2)
    assert int(live_journal[2]) == 800
    assert filled_journal is not None
    assert filled_journal[0] == pytest.approx(5.5)


def _reensure_schema(db_path: str) -> None:
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)


def _origins_by_id(conn: sqlite3.Connection, kp_id: int) -> dict[int, int | None]:
    return {
        int(row[0]): (int(row[1]) if row[1] is not None else None)
        for row in conn.execute(
            "SELECT id, origin_plate_id FROM kp_plates WHERE kp_id = ?",
            (kp_id,),
        )
    }


def test_plate_status_log_has_position_number(tmp_path: Path) -> None:
    """T69: журнал хранит position_number списанной строки."""
    db_path = _fresh_db(tmp_path, "log_position.db")
    with _connect(db_path) as conn:
        cols = {
            row[1]
            for row in conn.execute("PRAGMA table_info(plate_status_log)")
        }
    assert "position_number" in cols


def test_second_ensure_schema_does_not_glue_purged_neighbor_different_position(
    tmp_path: Path,
) -> None:
    """T71: purge одной строки не клеит живого соседа другой позиции."""
    db_path = _fresh_db(tmp_path, "purge_neighbor_pos.db")
    plate_name = "ПБ 60-12-8п"
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 77, ?, 2, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        purged_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 78, ?, 4, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        neighbor_id = int(cur.lastrowid)
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=purged_id,
            plate_name=plate_name,
            plan_id="plan-purge",
            qty=2,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
            origin_plate_id=purged_id,
            position_number=77,
        )
        conn.execute("DELETE FROM kp_plates WHERE id = ?", (purged_id,))
        conn.commit()

    _reensure_schema(db_path)

    with _connect(db_path) as conn:
        origins = _origins_by_id(conn, 1)
        live_ids = {
            int(row[0])
            for row in conn.execute("SELECT id FROM kp_plates WHERE kp_id = 1")
        }
    assert live_ids == {neighbor_id}
    assert origins[neighbor_id] is None


def test_second_ensure_schema_glues_split_remainder_same_position(
    tmp_path: Path,
) -> None:
    """T72: остаток той же позиции получает origin удалённого исходного ключа."""
    db_path = _fresh_db(tmp_path, "split_remainder.db")
    plate_name = "ПБ 60-12-8п"
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class, origin_plate_id
            ) VALUES (1, 1, ?, 4, 6.0, 1.2, 800, NULL)
            """,
            (plate_name,),
        )
        source_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class, origin_plate_id
            ) VALUES (1, 1, ?, 2, 6.0, 1.2, 800, NULL)
            """,
            (plate_name,),
        )
        remainder_id = int(cur.lastrowid)
        _seed_schedule(conn, kp_id=1, plate_id=source_id)
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=source_id,
            plate_name=plate_name,
            plan_id="plan-split",
            qty=4,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
            origin_plate_id=source_id,
            position_number=1,
        )
        conn.execute("DELETE FROM kp_plates WHERE id = ?", (source_id,))
        conn.commit()

    _reensure_schema(db_path)

    with _connect(db_path) as conn:
        origins = _origins_by_id(conn, 1)
    assert origins[remainder_id] == source_id


def test_second_ensure_schema_does_not_glue_remainder_when_source_position_unknown(
    tmp_path: Path,
) -> None:
    """T73: неизвестная позиция исходного ключа не заполняет origin остатка."""
    db_path = _fresh_db(tmp_path, "split_unknown_pos.db")
    plate_name = "ПБ 60-12-8п"
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class, origin_plate_id
            ) VALUES (1, 1, ?, 4, 6.0, 1.2, 800, NULL)
            """,
            (plate_name,),
        )
        source_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class, origin_plate_id
            ) VALUES (1, 1, ?, 2, 6.0, 1.2, 800, NULL)
            """,
            (plate_name,),
        )
        remainder_id = int(cur.lastrowid)
        _seed_schedule(conn, kp_id=1, plate_id=source_id)
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=source_id,
            plate_name=plate_name,
            plan_id="plan-split",
            qty=4,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
            origin_plate_id=source_id,
        )
        conn.execute("DELETE FROM kp_plates WHERE id = ?", (source_id,))
        conn.commit()

    _reensure_schema(db_path)

    with _connect(db_path) as conn:
        origins = _origins_by_id(conn, 1)
        journal_pos = conn.execute(
            """
            SELECT position_number FROM plate_status_log
            WHERE plate_id = ? AND reason = 'sgp_send'
            """,
            (source_id,),
        ).fetchone()
    assert origins[remainder_id] is None
    if journal_pos is not None:
        assert journal_pos[0] is None


def test_second_ensure_schema_keeps_already_written_foreign_origin(
    tmp_path: Path,
) -> None:
    """T74: уже записанный чужой origin повторный ensure_schema не чинит."""
    db_path = _fresh_db(tmp_path, "foreign_origin.db")
    plate_name = "ПБ 60-12-8п"
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 77, ?, 2, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        purged_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class, origin_plate_id
            ) VALUES (1, 78, ?, 4, 6.0, 1.2, 800, ?)
            """,
            (plate_name, purged_id),
        )
        neighbor_id = int(cur.lastrowid)
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=purged_id,
            plate_name=plate_name,
            plan_id="plan-purge",
            qty=2,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
            origin_plate_id=purged_id,
            position_number=77,
        )
        conn.execute("DELETE FROM kp_plates WHERE id = ?", (purged_id,))
        conn.commit()

    _reensure_schema(db_path)

    with _connect(db_path) as conn:
        origins = _origins_by_id(conn, 1)
    assert origins[neighbor_id] == purged_id


def test_backfill_journal_position_from_live_plate_does_not_overwrite(
    tmp_path: Path,
) -> None:
    """T75: пустая позиция журнала копируется с живой строки и не затирает заполненную."""
    db_path = _fresh_db(tmp_path, "journal_position.db")
    plate_name = "ПБ 60-12-8п"
    with _connect(db_path) as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO KP_offers (kp_id, creation_date) VALUES (1, '2026-08-07')"
        )
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 5, ?, 8, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        live_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 6, ?, 8, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        filled_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 9, ?, 8, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        purged_id = int(cur.lastrowid)
        cur.execute(
            """
            INSERT INTO kp_plates (
                kp_id, position_number, plate_name, qty,
                length_m, width_m, load_class
            ) VALUES (1, 11, ?, 8, 6.0, 1.2, 800)
            """,
            (plate_name,),
        )
        sent_id = int(cur.lastrowid)
        audit_append(
            cur,
            plate_id=sent_id,
            kp_id=1,
            plate_name=plate_name,
            plan_id="plan-live",
            day_number=1,
            from_status="в плане",
            to_status="on_sgp",
            qty=8,
            reason="sgp_send",
            actor="test",
        )
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=live_id,
            plate_name=plate_name,
            plan_id="plan-live",
            qty=8,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
        )
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=filled_id,
            plate_name=plate_name,
            plan_id="plan-live",
            qty=8,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
            position_number=99,
        )
        _insert_legacy_sgp_send(
            conn,
            kp_id=1,
            plate_id=purged_id,
            plate_name=plate_name,
            plan_id="plan-live",
            qty=8,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
        )
        _insert_legacy_warehouse_row(
            conn,
            kp_id=1,
            plate_name=plate_name,
            length_m=6.0,
            width_m=1.2,
            load_class=800,
            qty=8,
            plan_id="plan-live",
        )
        conn.execute("DELETE FROM kp_plates WHERE id = ?", (purged_id,))
        conn.commit()

    _reensure_schema(db_path)

    with _connect(db_path) as conn:
        live_pos = conn.execute(
            "SELECT position_number FROM plate_status_log WHERE plate_id = ?",
            (live_id,),
        ).fetchone()
        filled_pos = conn.execute(
            "SELECT position_number FROM plate_status_log WHERE plate_id = ?",
            (filled_id,),
        ).fetchone()
        purged_pos = conn.execute(
            "SELECT position_number FROM plate_status_log WHERE plate_id = ?",
            (purged_id,),
        ).fetchone()
        sent_pos = conn.execute(
            """
            SELECT position_number FROM plate_status_log
            WHERE plate_id = ? AND reason = 'sgp_send'
            """,
            (sent_id,),
        ).fetchone()
    assert live_pos is not None
    assert int(live_pos[0]) == 5
    assert filled_pos is not None
    assert int(filled_pos[0]) == 99
    assert purged_pos is not None
    assert purged_pos[0] is None
    assert sent_pos is not None
    assert int(sent_pos[0]) == 11
