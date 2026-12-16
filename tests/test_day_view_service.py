"""Unit-тесты для :mod:`app.services.day_view_service` (агрегация plates_info)."""
from __future__ import annotations

import sqlite3
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from app.schemas.production import DayPlateInfo
from app.services.day_view_service import (
    _load_db_rows_for_plan_day,
    aggregate_plates_for_track,
    aggregate_plates_for_track_from_db,
)


def test_aggregate_plates_for_track_from_db_write_off_completed_follows_snapshot_flag():
    """``write_off_completed`` зеркалит ``is_completed_snapshot`` в строке БД-агрегации."""
    track = {
        "items": [
            {
                "kp_plate_id": 101,
                "secondary_cuts": [],
            },
        ],
    }
    row_live = {
        "kp_id": 1,
        "plate_name": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "length_dm_raw": "",
        "customer": "Клиент",
        "kp_date": "21.04.2026",
        "reinforcement": 0,
        "is_completed_snapshot": False,
    }
    plates = aggregate_plates_for_track_from_db(
        track,
        {101: row_live},
    )
    assert len(plates) == 1
    assert plates[0]["kp_plate_id"] == 101
    assert plates[0]["write_off_completed"] is False

    row_snap = {**row_live, "is_completed_snapshot": True}
    plates_done = aggregate_plates_for_track_from_db(track, {101: row_snap})
    assert plates_done[0]["write_off_completed"] is True


def test_day_plate_info_accepts_write_off_completed_field():
    """Схема API дня принимает флаг списания для фронта."""
    m = DayPlateInfo(
        customer="X",
        plate_name="ПБ 60-12-8п",
        kp_date="d",
        kp_id=1,
        length_m=6.0,
        width_mm=1200,
        qty=2,
        write_off_completed=True,
    )
    assert m.write_off_completed is True

    m_default = DayPlateInfo(
        plate_name="ПБ 60-12-8п",
        length_m=6.0,
        width_mm=1200,
        qty=1,
    )
    assert m_default.write_off_completed is False
    assert m_default.concrete_grade == "—"
    assert m_default.order_number_1c is None


def test_day_plate_info_keeps_invoice_number():
    plate = DayPlateInfo(
        plate_name="ПБ 60-12-8п",
        length_m=6.0,
        width_mm=1200,
        qty=1,
        kp_id=31,
        order_number_1c="469",
    )
    assert plate.order_number_1c == "469"


def _lookup_with_grade(grade: str, *, kp_id: int | None = 1, order_number_1c: str | None = None):
    def lookup(_length_m: float, _width_mm: int) -> dict:
        return {
            "kp_id": kp_id,
            "kp_date": "21.04.2026",
            "customer": "Клиент",
            "plate_name": "ПБ 60-12-8п",
            "reinforcement": 8.0,
            "concrete_grade": grade,
            "order_number_1c": order_number_1c,
        }

    return lookup


def _solid_track() -> dict:
    return {
        "items": [
            {
                "mode": "solid",
                "length": 6.0,
                "width": 1.2,
                "load_code": 8,
            }
        ],
    }


def test_aggregate_plates_legacy_missing_grade_is_dash():
    track = _solid_track()
    plates = aggregate_plates_for_track(track, _lookup_with_grade(""))
    assert len(plates) == 1
    assert plates[0]["concrete_grade"] == "—"


def test_aggregate_plates_uses_real_grade_from_lookup():
    track = _solid_track()
    plates = aggregate_plates_for_track(track, _lookup_with_grade("М500"))
    assert plates[0]["concrete_grade"] == "М500"


def test_aggregate_plates_rescue_falls_back_to_parent_item_grade():
    track = {
        "label": "РЕСКЬЮ",
        "items": [
            {
                "mode": "solid",
                "length": 6.0,
                "width": 1.2,
                "load_code": 8,
                "plate_name": "ПБ 60-12-8п",
                "concrete_grade": "М500",
            }
        ],
    }
    plates = aggregate_plates_for_track(track, _lookup_with_grade(""))
    assert plates[0]["concrete_grade"] == "М500"


def test_aggregate_plates_trims_invoice_number_and_drops_blank():
    track = _solid_track()
    numbered = aggregate_plates_for_track(
        track, _lookup_with_grade("", kp_id=31, order_number_1c="  469  ")
    )
    assert numbered[0]["order_number_1c"] == "469"
    assert numbered[0]["kp_id"] == 31

    blank = aggregate_plates_for_track(
        track, _lookup_with_grade("", kp_id=31, order_number_1c="   ")
    )
    assert blank[0]["order_number_1c"] is None
    assert blank[0]["kp_id"] == 31

    missing_kp = aggregate_plates_for_track(
        track, _lookup_with_grade("", kp_id=None, order_number_1c="469")
    )
    assert missing_kp[0]["kp_id"] is None
    assert missing_kp[0]["order_number_1c"] is None


def test_aggregate_plates_from_db_uses_the_same_invoice_rule():
    track = {"items": [{"kp_plate_id": 101, "secondary_cuts": []}]}
    row = {
        "kp_id": 31,
        "plate_name": "ПБ 60-12-8п",
        "length_m": 6.0,
        "width_m": 1.2,
        "load_class": 800,
        "qty": 1,
        "length_dm_raw": "",
        "customer": "Клиент",
        "kp_date": "21.04.2026",
        "reinforcement": 0,
        "is_completed_snapshot": False,
        "order_number_1c": "  469  ",
    }
    plates = aggregate_plates_for_track_from_db(track, {101: row})
    assert plates[0]["order_number_1c"] == "469"

    blank = aggregate_plates_for_track_from_db(
        track, {101: {**row, "order_number_1c": "  "}}
    )
    assert blank[0]["order_number_1c"] is None
    assert blank[0]["kp_id"] == 31

    no_kp = aggregate_plates_for_track_from_db(
        track, {101: {**row, "kp_id": None, "order_number_1c": "469"}}
    )
    assert no_kp[0]["order_number_1c"] is None

    written_off = aggregate_plates_for_track_from_db(
        track,
        {101: {**row, "is_completed_snapshot": True, "order_number_1c": "469"}},
    )
    assert written_off[0]["write_off_completed"] is True
    assert written_off[0]["order_number_1c"] == "469"


def test_load_db_rows_reads_invoice_for_live_and_written_off_plates(tmp_path, monkeypatch):
    """Живой JOIN и снимок списанной плиты берут одну колонку KP_offers.order_number_1c."""
    monkeypatch.setattr(
        "app.services.day_view_service.resolve_concrete_grade_from_order",
        lambda *_args, **_kwargs: "М400",
    )
    db_path = tmp_path / "plita.db"
    conn = sqlite3.connect(db_path)
    conn.executescript(
        """
        CREATE TABLE KP_offers (
            kp_id INTEGER PRIMARY KEY,
            customer_name TEXT,
            execution_terms TEXT,
            order_number_1c TEXT
        );
        CREATE TABLE kp_plates (
            id INTEGER PRIMARY KEY,
            kp_id INTEGER,
            plate_name TEXT,
            length_m REAL,
            width_m REAL,
            load_class INTEGER,
            qty INTEGER,
            length_dm_raw TEXT,
            concrete_grade TEXT,
            plan_id TEXT,
            day_number INTEGER,
            status TEXT
        );
        CREATE TABLE plate_status_log (
            plate_id INTEGER,
            kp_id INTEGER,
            plate_name TEXT,
            qty INTEGER,
            plan_id TEXT,
            day_number INTEGER,
            to_status TEXT,
            reason TEXT
        );
        CREATE TABLE completed_plates (
            kp_id INTEGER,
            plate_name TEXT,
            production_day INTEGER,
            length_m REAL,
            width_m REAL,
            load_class INTEGER
        );
        """
    )
    conn.executemany(
        "INSERT INTO KP_offers (kp_id, customer_name, execution_terms, order_number_1c) VALUES (?, ?, ?, ?)",
        [
            (31, "Север", "21.04.2026", "  469  "),
            (32, "Юг", "21.04.2026", "   "),
        ],
    )
    conn.executemany(
        """
        INSERT INTO kp_plates (
            id, kp_id, plate_name, length_m, width_m, load_class, qty,
            length_dm_raw, concrete_grade, plan_id, day_number, status
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        [
            (1, 31, "ПБ 60-12-8п", 6.0, 1.2, 800, 1, "", "М500", "plan-1", 2, "в плане"),
            (2, 32, "ПБ 45-12-8п", 4.5, 1.2, 800, 1, "", "М400", "plan-1", 2, "в плане"),
            (3, 99, "ПБ 30-12-8п", 3.0, 1.2, 800, 1, "", "М400", "plan-1", 2, "в плане"),
        ],
    )
    conn.executemany(
        """
        INSERT INTO plate_status_log (
            plate_id, kp_id, plate_name, qty, plan_id, day_number, to_status, reason
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        [
            (11, 31, "ПБ 60-12-8п", 1, "plan-1", 2, "completed", "completed"),
            (12, 32, "ПБ 45-12-8п", 1, "plan-1", 2, "completed", "completed"),
            (13, 77, "ПБ 20-12-8п", 1, "plan-1", 2, "completed", "completed"),
        ],
    )
    conn.execute(
        """
        INSERT INTO completed_plates (
            kp_id, plate_name, production_day, length_m, width_m, load_class
        ) VALUES (?, ?, ?, ?, ?, ?)
        """,
        (31, "ПБ 60-12-8п", 2, 6.0, 1.2, 800),
    )
    conn.commit()
    conn.close()

    rows = _load_db_rows_for_plan_day(str(db_path), "plan-1", 2)
    assert rows[1]["order_number_1c"] == "469"
    assert rows[1]["is_completed_snapshot"] is False
    assert rows[2]["order_number_1c"] is None
    assert rows[3]["order_number_1c"] is None
    assert rows[11]["order_number_1c"] == "469"
    assert rows[11]["is_completed_snapshot"] is True
    assert rows[12]["order_number_1c"] is None
    assert rows[13]["order_number_1c"] is None

    live = aggregate_plates_for_track_from_db(
        {"items": [{"kp_plate_id": 1, "secondary_cuts": []}]},
        rows,
    )
    written_off = aggregate_plates_for_track_from_db(
        {"items": [{"kp_plate_id": 11, "secondary_cuts": []}]},
        rows,
    )
    assert live[0]["order_number_1c"] == "469"
    assert written_off[0]["order_number_1c"] == "469"
    assert written_off[0]["write_off_completed"] is True
