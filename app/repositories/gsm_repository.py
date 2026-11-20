"""SQL persistence for GSM module tables (vehicles, cards, transactions, waybills)."""

from __future__ import annotations

import sqlite3
from datetime import date, datetime
from typing import Any, Union

from core.kp_db_common import _connect
from core.kp_db_schema import ensure_schema

DateLike = Union[date, str]

_DRIVER_UPDATE_FIELDS = frozenset(
    {
        "full_name",
        "license_number",
        "license_issued_at",
        "personnel_number",
        "snils",
        "is_active",
    }
)
_VEHICLE_UPDATE_FIELDS = frozenset(
    {
        "name",
        "plate_number",
        "tank_volume_liters",
        "norm_summer",
        "norm_winter",
        "primary_driver_id",
        "is_active",
    }
)
_CARD_UPDATE_FIELDS = frozenset({"vehicle_id", "assigned_at", "archived_at"})
_STATION_UPDATE_FIELDS = frozenset(
    {"address", "brand", "lat", "lon", "geocode_source"}
)


class GsmRepository:
    """CRUD for ``gsm_*`` tables; cards are archived, never deleted."""

    def __init__(self, *, db_path: str) -> None:
        self.db_path = db_path

    def _connect(self) -> sqlite3.Connection:
        ensure_schema(self.db_path)
        conn = _connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    @staticmethod
    def _to_iso_date(value: DateLike) -> str:
        if isinstance(value, date):
            return value.isoformat()
        return date.fromisoformat(str(value)).isoformat()

    @staticmethod
    def _row_to_dict(row: sqlite3.Row | None) -> dict[str, Any] | None:
        if row is None:
            return None
        return dict(row)

    # ------------------------------------------------------------------
    # Drivers
    # ------------------------------------------------------------------

    def create_driver(
        self,
        *,
        full_name: str,
        license_number: str,
        license_issued_at: str | None = None,
        personnel_number: str | None = None,
        snils: str | None = None,
        is_active: int = 1,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_driver (
                    full_name, license_number, license_issued_at,
                    personnel_number, snils, is_active
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    full_name,
                    license_number,
                    license_issued_at,
                    personnel_number,
                    snils,
                    int(is_active),
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def get_driver(self, driver_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_driver WHERE id = ?",
                (driver_id,),
            ).fetchone()
        return self._row_to_dict(row)

    def list_drivers(self, *, active_only: bool = True) -> list[dict[str, Any]]:
        with self._connect() as conn:
            if active_only:
                rows = conn.execute(
                    "SELECT * FROM gsm_driver WHERE is_active = 1 ORDER BY id"
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM gsm_driver ORDER BY id"
                ).fetchall()
        return [dict(row) for row in rows]

    def update_driver(self, driver_id: int, **fields: Any) -> None:
        unknown = set(fields) - _DRIVER_UPDATE_FIELDS
        if unknown:
            raise ValueError(f"Unknown driver fields: {sorted(unknown)}")
        if not fields:
            return
        assignments = ", ".join(f"{col} = ?" for col in fields)
        values = list(fields.values()) + [driver_id]
        with self._connect() as conn:
            conn.execute(
                f"UPDATE gsm_driver SET {assignments} WHERE id = ?",
                values,
            )
            conn.commit()

    # ------------------------------------------------------------------
    # Vehicles
    # ------------------------------------------------------------------

    def create_vehicle(
        self,
        *,
        name: str,
        plate_number: str,
        tank_volume_liters: float,
        norm_summer: float,
        norm_winter: float,
        primary_driver_id: int | None = None,
        is_active: int = 1,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_vehicle (
                    name, plate_number, tank_volume_liters,
                    norm_summer, norm_winter, primary_driver_id, is_active
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    name,
                    plate_number,
                    float(tank_volume_liters),
                    float(norm_summer),
                    float(norm_winter),
                    primary_driver_id,
                    int(is_active),
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def get_vehicle(self, vehicle_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_vehicle WHERE id = ?",
                (vehicle_id,),
            ).fetchone()
        return self._row_to_dict(row)

    def list_vehicles(self, *, active_only: bool = True) -> list[dict[str, Any]]:
        with self._connect() as conn:
            if active_only:
                rows = conn.execute(
                    "SELECT * FROM gsm_vehicle WHERE is_active = 1 ORDER BY id"
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM gsm_vehicle ORDER BY id"
                ).fetchall()
        return [dict(row) for row in rows]

    def update_vehicle(self, vehicle_id: int, **fields: Any) -> None:
        unknown = set(fields) - _VEHICLE_UPDATE_FIELDS
        if unknown:
            raise ValueError(f"Unknown vehicle fields: {sorted(unknown)}")
        if not fields:
            return
        assignments = ", ".join(f"{col} = ?" for col in fields)
        values = list(fields.values()) + [vehicle_id]
        with self._connect() as conn:
            conn.execute(
                f"UPDATE gsm_vehicle SET {assignments} WHERE id = ?",
                values,
            )
            conn.commit()

    # ------------------------------------------------------------------
    # Stations
    # ------------------------------------------------------------------

    def create_station(
        self,
        *,
        address: str,
        brand: str | None = None,
        lat: float | None = None,
        lon: float | None = None,
        geocode_source: str | None = None,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_station (address, brand, lat, lon, geocode_source)
                VALUES (?, ?, ?, ?, ?)
                """,
                (address, brand, lat, lon, geocode_source),
            )
            conn.commit()
            return int(cur.lastrowid)

    def get_station(self, station_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_station WHERE id = ?",
                (station_id,),
            ).fetchone()
        return self._row_to_dict(row)

    def get_station_by_address(self, address: str) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_station WHERE address = ?",
                (address,),
            ).fetchone()
        return self._row_to_dict(row)

    def get_or_create_station(
        self,
        *,
        address: str,
        brand: str | None = None,
    ) -> int:
        existing = self.get_station_by_address(address)
        if existing is not None:
            return int(existing["id"])
        return self.create_station(address=address, brand=brand)

    def list_stations(self) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM gsm_station ORDER BY id"
            ).fetchall()
        return [dict(row) for row in rows]

    def fill_station_coords_if_empty(
        self,
        station_id: int,
        lat: float,
        lon: float,
    ) -> None:
        """Write lat/lon and geocode_source='gpn' only when at least one coordinate is NULL.

        A station that already has both numbers is left untouched, including
        ``geocode_source``. If only one of the two is set, both are overwritten.
        """
        station = self.get_station(station_id)
        if station is None:
            return
        if station.get("lat") is not None and station.get("lon") is not None:
            return
        self.update_station(
            station_id,
            lat=lat,
            lon=lon,
            geocode_source="gpn",
        )

    def update_station(self, station_id: int, **fields: Any) -> None:
        unknown = set(fields) - _STATION_UPDATE_FIELDS
        if unknown:
            raise ValueError(f"Unknown station fields: {sorted(unknown)}")
        if not fields:
            return
        assignments = ", ".join(f"{col} = ?" for col in fields)
        values = list(fields.values()) + [station_id]
        with self._connect() as conn:
            conn.execute(
                f"UPDATE gsm_station SET {assignments} WHERE id = ?",
                values,
            )
            conn.commit()

    # ------------------------------------------------------------------
    # Fuel cards
    # ------------------------------------------------------------------

    def create_card(
        self,
        *,
        card_number: str,
        vehicle_id: int | None,
        assigned_at: str,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_fuel_card (card_number, vehicle_id, assigned_at)
                VALUES (?, ?, ?)
                """,
                (card_number, vehicle_id, assigned_at),
            )
            conn.commit()
            return int(cur.lastrowid)

    def get_card(self, card_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_fuel_card WHERE id = ?",
                (card_id,),
            ).fetchone()
        return self._row_to_dict(row)

    def get_card_by_number(self, card_number: str) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_fuel_card WHERE card_number = ?",
                (card_number,),
            ).fetchone()
        return self._row_to_dict(row)

    def list_cards(self, *, include_archived: bool = False) -> list[dict[str, Any]]:
        with self._connect() as conn:
            if include_archived:
                rows = conn.execute(
                    "SELECT * FROM gsm_fuel_card ORDER BY id"
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM gsm_fuel_card "
                    "WHERE archived_at IS NULL ORDER BY id"
                ).fetchall()
        return [dict(row) for row in rows]

    def archive_card(self, card_id: int) -> None:
        archived_at = datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                "UPDATE gsm_fuel_card SET archived_at = ? WHERE id = ?",
                (archived_at, card_id),
            )
            conn.commit()

    def update_card(self, card_id: int, **fields: Any) -> None:
        unknown = set(fields) - _CARD_UPDATE_FIELDS
        if unknown:
            raise ValueError(f"Unknown card fields: {sorted(unknown)}")
        if not fields:
            return
        assignments = ", ".join(f"{col} = ?" for col in fields)
        values = list(fields.values()) + [card_id]
        with self._connect() as conn:
            conn.execute(
                f"UPDATE gsm_fuel_card SET {assignments} WHERE id = ?",
                values,
            )
            conn.commit()

    # ------------------------------------------------------------------
    # Import batches + transactions
    # ------------------------------------------------------------------

    def create_import_batch(
        self,
        *,
        filename: str,
        uploaded_at: str,
        uploaded_by: str | None = None,
        period_from: str | None = None,
        period_to: str | None = None,
        rows_total: int | None = None,
        sum_liters: float | None = None,
        sum_amount: float | None = None,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_import_batch (
                    filename, period_from, period_to, rows_total,
                    sum_liters, sum_amount, uploaded_by, uploaded_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    filename,
                    period_from,
                    period_to,
                    rows_total,
                    sum_liters,
                    sum_amount,
                    uploaded_by,
                    uploaded_at,
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def insert_transaction(
        self,
        *,
        card_id: int,
        ts: str,
        service_type: str,
        amount: float,
        raw_address: str,
        batch_id: int,
        qty_liters: float | None = None,
        fuel_grade: str | None = None,
        station_id: int | None = None,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_transaction (
                    card_id, ts, service_type, fuel_grade, qty_liters,
                    amount, station_id, raw_address, batch_id
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    card_id,
                    ts,
                    service_type,
                    fuel_grade,
                    qty_liters,
                    float(amount),
                    station_id,
                    raw_address,
                    batch_id,
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def list_transactions(
        self,
        *,
        period_from: DateLike,
        period_to: DateLike,
        vehicle_id: int | None = None,
        service_type: str | None = None,
    ) -> list[dict[str, Any]]:
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        clauses = [
            "substr(t.ts, 1, 10) >= ?",
            "substr(t.ts, 1, 10) <= ?",
        ]
        params: list[Any] = [from_iso, to_iso]
        if vehicle_id is not None:
            clauses.append("c.vehicle_id = ?")
            params.append(vehicle_id)
        if service_type is not None:
            clauses.append("t.service_type = ?")
            params.append(service_type)
        where = " AND ".join(clauses)
        with self._connect() as conn:
            rows = conn.execute(
                f"""
                SELECT t.*, c.card_number, c.vehicle_id
                FROM gsm_transaction t
                JOIN gsm_fuel_card c ON c.id = t.card_id
                WHERE {where}
                ORDER BY t.ts, t.id
                """,
                params,
            ).fetchall()
        return [dict(row) for row in rows]

    def fleet_overview(
        self,
        *,
        period_from: DateLike,
        period_to: DateLike,
    ) -> list[dict[str, Any]]:
        """Per-active-vehicle aggregates for the period (no status computation)."""
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        sql = """
            SELECT
                v.id AS vehicle_id,
                v.name,
                v.plate_number,
                v.tank_volume_liters AS tank_volume_liters,
                COALESCE(tx.tx_count, 0) AS tx_count,
                ROUND(COALESCE(tx.tx_liters, 0), 2) AS tx_liters,
                ROUND(COALESCE(tx.tx_amount, 0), 2) AS tx_amount,
                tx.tx_last_date,
                COALESCE(wb.wb_count, 0) AS wb_count,
                COALESCE(wb.wb_km, 0) AS wb_km,
                ROUND(COALESCE(wb.wb_fuel_issued, 0), 2) AS wb_fuel_issued,
                wb.wb_last_date,
                last_wb.fuel_end AS fuel_end_last,
                COALESCE(wb.draft_count, 0) AS draft_count,
                COALESCE(wb.confirmed_count, 0) AS confirmed_count,
                COALESCE(wb.exported_count, 0) AS exported_count,
                COALESCE(wb.red_days, 0) AS red_days,
                COALESCE(ob.open_before, 0) AS open_before,
                ob.open_before_month AS open_before_month,
                chain_prev.fuel_end AS chain_prev_fuel_end,
                chain_prev.odometer_end AS chain_prev_odometer_end,
                chain_first.fuel_start AS chain_first_fuel_start,
                chain_first.odometer_start AS chain_first_odometer_start
            FROM gsm_vehicle v
            LEFT JOIN (
                SELECT
                    c.vehicle_id,
                    COUNT(*) AS tx_count,
                    SUM(
                        CASE WHEN t.service_type = 'fuel' THEN t.qty_liters ELSE 0 END
                    ) AS tx_liters,
                    SUM(t.amount) AS tx_amount,
                    MAX(substr(t.ts, 1, 10)) AS tx_last_date
                FROM gsm_transaction t
                JOIN gsm_fuel_card c ON c.id = t.card_id
                WHERE c.vehicle_id IS NOT NULL
                  AND substr(t.ts, 1, 10) >= ?
                  AND substr(t.ts, 1, 10) <= ?
                GROUP BY c.vehicle_id
            ) tx ON tx.vehicle_id = v.id
            LEFT JOIN (
                SELECT
                    vehicle_id,
                    COUNT(*) AS wb_count,
                    SUM(
                        CASE
                            WHEN odometer_end IS NOT NULL AND odometer_start IS NOT NULL
                            THEN odometer_end - odometer_start
                            ELSE 0
                        END
                    ) AS wb_km,
                    SUM(fuel_issued) AS wb_fuel_issued,
                    MAX(date) AS wb_last_date,
                    SUM(CASE WHEN status = 'draft' THEN 1 ELSE 0 END) AS draft_count,
                    SUM(CASE WHEN status = 'confirmed' THEN 1 ELSE 0 END)
                        AS confirmed_count,
                    SUM(CASE WHEN status = 'exported' THEN 1 ELSE 0 END)
                        AS exported_count,
                    SUM(
                        CASE
                            WHEN warnings_json LIKE '%manual_intervention%'
                              OR warnings_json LIKE '%no_available_driver%' THEN 1
                            ELSE 0
                        END
                    ) AS red_days
                FROM gsm_waybill
                WHERE date >= ? AND date <= ?
                GROUP BY vehicle_id
            ) wb ON wb.vehicle_id = v.id
            LEFT JOIN gsm_waybill last_wb
                ON last_wb.vehicle_id = v.id
               AND last_wb.date = wb.wb_last_date
            LEFT JOIN (
                SELECT
                    vehicle_id,
                    COUNT(*) AS open_before,
                    strftime('%Y-%m', MAX(date)) AS open_before_month
                FROM gsm_waybill
                WHERE status IN ('draft', 'confirmed')
                  AND date < ?
                GROUP BY vehicle_id
            ) ob ON ob.vehicle_id = v.id
            LEFT JOIN gsm_waybill chain_prev
                ON chain_prev.id = (
                    SELECT w.id FROM gsm_waybill w
                    WHERE w.vehicle_id = v.id AND w.date < ?
                    ORDER BY w.date DESC, w.id DESC
                    LIMIT 1
                )
            LEFT JOIN gsm_waybill chain_first
                ON chain_first.id = (
                    SELECT w.id FROM gsm_waybill w
                    WHERE w.vehicle_id = v.id AND w.date >= ? AND w.date <= ?
                    ORDER BY w.date ASC, w.id ASC
                    LIMIT 1
                )
            WHERE v.is_active = 1
            ORDER BY v.id
        """
        with self._connect() as conn:
            rows = conn.execute(
                sql,
                (
                    from_iso,
                    to_iso,
                    from_iso,
                    to_iso,
                    from_iso,
                    from_iso,
                    from_iso,
                    to_iso,
                ),
            ).fetchall()
        return [dict(row) for row in rows]

    def next_fuel_day_rows(
        self,
        *,
        after: DateLike,
        vehicle_id: int | None = None,
    ) -> dict[int, list[dict[str, Any]]]:
        """Fuel rows of the earliest later fuel day, keyed by vehicle.

        Loads that one calendar day only, not the rest of the next month.
        """
        after_iso = self._to_iso_date(after)
        vehicle_clause = ""
        params: list[Any] = [after_iso]
        if vehicle_id is not None:
            vehicle_clause = " AND c.vehicle_id = ?"
            params.append(vehicle_id)
        with self._connect() as conn:
            day_rows = conn.execute(
                f"""
                SELECT c.vehicle_id AS vehicle_id, MIN(substr(t.ts, 1, 10)) AS day
                FROM gsm_transaction t
                JOIN gsm_fuel_card c ON c.id = t.card_id
                WHERE t.service_type = 'fuel'
                  AND t.qty_liters IS NOT NULL
                  AND c.vehicle_id IS NOT NULL
                  AND substr(t.ts, 1, 10) > ?
                  {vehicle_clause}
                GROUP BY c.vehicle_id
                """,
                params,
            ).fetchall()
            if not day_rows:
                return {}
            pair_sql = " OR ".join(
                "(c.vehicle_id = ? AND substr(t.ts, 1, 10) = ?)" for _ in day_rows
            )
            load_params: list[Any] = []
            for row in day_rows:
                load_params.extend([int(row["vehicle_id"]), str(row["day"])])
            rows = conn.execute(
                f"""
                SELECT t.*, c.vehicle_id AS vehicle_id
                FROM gsm_transaction t
                JOIN gsm_fuel_card c ON c.id = t.card_id
                WHERE t.service_type = 'fuel'
                  AND t.qty_liters IS NOT NULL
                  AND ({pair_sql})
                ORDER BY t.ts, t.id
                """,
                load_params,
            ).fetchall()
        grouped: dict[int, list[dict[str, Any]]] = {}
        for row in rows:
            grouped.setdefault(int(row["vehicle_id"]), []).append(dict(row))
        return grouped

    # ------------------------------------------------------------------
    # Routes
    # ------------------------------------------------------------------

    def create_route(
        self,
        *,
        vehicle_id: int,
        addr_a: str,
        addr_b: str,
        km: int,
        frequency: int = 1,
        typical_station_ids: str | None = None,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_route (
                    vehicle_id, addr_a, addr_b, km, frequency, typical_station_ids
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    vehicle_id,
                    addr_a,
                    addr_b,
                    int(km),
                    int(frequency),
                    typical_station_ids,
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def list_routes(
        self,
        *,
        vehicle_id: int | None = None,
    ) -> list[dict[str, Any]]:
        with self._connect() as conn:
            if vehicle_id is None:
                rows = conn.execute(
                    "SELECT * FROM gsm_route ORDER BY id"
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM gsm_route WHERE vehicle_id = ? ORDER BY id",
                    (vehicle_id,),
                ).fetchall()
        return [dict(row) for row in rows]

    # ------------------------------------------------------------------
    # Waybills
    # ------------------------------------------------------------------

    def upsert_waybill(
        self,
        *,
        vehicle_id: int,
        date: DateLike,
        driver_id: int,
        status: str = "draft",
        source: str = "auto",
        odometer_start: int | None = None,
        odometer_end: int | None = None,
        fuel_start: float | None = None,
        fuel_issued: float | None = None,
        fuel_end: float | None = None,
        route_json: str = "[]",
        warnings_json: str | None = None,
        acceptance: tuple[str | None, str | None] | None = None,
    ) -> int:
        """Insert or replace a waybill.

        ``acceptance`` is ``(accepted_by, accepted_at)``. ``None`` leaves an
        existing acceptance in place and stores NULL on insert. A tuple,
        including ``(None, None)``, writes those values.
        """
        day_iso = self._to_iso_date(date)
        accepted_by, accepted_at = acceptance if acceptance is not None else (None, None)
        write_acceptance = 1 if acceptance is not None else 0
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_waybill (
                    vehicle_id, date, driver_id, status, source,
                    odometer_start, odometer_end,
                    fuel_start, fuel_issued, fuel_end,
                    route_json, warnings_json,
                    accepted_by, accepted_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(vehicle_id, date) DO UPDATE SET
                    driver_id = excluded.driver_id,
                    status = excluded.status,
                    source = excluded.source,
                    odometer_start = excluded.odometer_start,
                    odometer_end = excluded.odometer_end,
                    fuel_start = excluded.fuel_start,
                    fuel_issued = excluded.fuel_issued,
                    fuel_end = excluded.fuel_end,
                    route_json = excluded.route_json,
                    warnings_json = excluded.warnings_json,
                    accepted_by = CASE
                        WHEN ? = 1 THEN excluded.accepted_by
                        ELSE gsm_waybill.accepted_by
                    END,
                    accepted_at = CASE
                        WHEN ? = 1 THEN excluded.accepted_at
                        ELSE gsm_waybill.accepted_at
                    END
                """,
                (
                    vehicle_id,
                    day_iso,
                    driver_id,
                    status,
                    source,
                    odometer_start,
                    odometer_end,
                    fuel_start,
                    fuel_issued,
                    fuel_end,
                    route_json,
                    warnings_json,
                    accepted_by,
                    accepted_at,
                    write_acceptance,
                    write_acceptance,
                ),
            )
            conn.commit()
            if cur.lastrowid:
                return int(cur.lastrowid)
            row = conn.execute(
                "SELECT id FROM gsm_waybill WHERE vehicle_id = ? AND date = ?",
                (vehicle_id, day_iso),
            ).fetchone()
            return int(row["id"])

    def get_waybill(
        self,
        vehicle_id: int,
        day: DateLike,
    ) -> dict[str, Any] | None:
        day_iso = self._to_iso_date(day)
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_waybill WHERE vehicle_id = ? AND date = ?",
                (vehicle_id, day_iso),
            ).fetchone()
        return self._row_to_dict(row)

    def get_waybill_by_id(self, waybill_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM gsm_waybill WHERE id = ?",
                (waybill_id,),
            ).fetchone()
        return self._row_to_dict(row)

    def list_waybills(
        self,
        *,
        period_from: DateLike,
        period_to: DateLike,
        vehicle_id: int | None = None,
    ) -> list[dict[str, Any]]:
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        if vehicle_id is None:
            sql = """
                SELECT * FROM gsm_waybill
                WHERE date >= ? AND date <= ?
                ORDER BY vehicle_id, date, id
            """
            params: tuple[Any, ...] = (from_iso, to_iso)
        else:
            sql = """
                SELECT * FROM gsm_waybill
                WHERE vehicle_id = ?
                  AND date >= ?
                  AND date <= ?
                ORDER BY date, id
            """
            params = (vehicle_id, from_iso, to_iso)
        with self._connect() as conn:
            rows = conn.execute(sql, params).fetchall()
        return [dict(row) for row in rows]

    def list_waybills_after(
        self,
        *,
        vehicle_id: int,
        after_date: DateLike,
    ) -> list[dict[str, Any]]:
        """Waybills strictly after ``after_date``, ascending by date."""
        after_iso = self._to_iso_date(after_date)
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM gsm_waybill
                WHERE vehicle_id = ?
                  AND date > ?
                ORDER BY date, id
                """,
                (vehicle_id, after_iso),
            ).fetchall()
        return [dict(row) for row in rows]

    def get_last_waybill(
        self,
        vehicle_id: int,
        *,
        before: DateLike,
    ) -> dict[str, Any] | None:
        """Latest waybill of any status strictly before ``before``."""
        before_iso = self._to_iso_date(before)
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT * FROM gsm_waybill
                WHERE vehicle_id = ?
                  AND date < ?
                ORDER BY date DESC, id DESC
                LIMIT 1
                """,
                (vehicle_id, before_iso),
            ).fetchone()
        return self._row_to_dict(row)

    def get_last_confirmed_waybill(
        self,
        vehicle_id: int,
        *,
        before: DateLike | None = None,
    ) -> dict[str, Any] | None:
        """Latest confirmed/exported waybill for vehicle, optionally before a date."""
        with self._connect() as conn:
            if before is None:
                row = conn.execute(
                    """
                    SELECT * FROM gsm_waybill
                    WHERE vehicle_id = ?
                      AND status IN ('confirmed', 'exported')
                    ORDER BY date DESC, id DESC
                    LIMIT 1
                    """,
                    (vehicle_id,),
                ).fetchone()
            else:
                before_iso = self._to_iso_date(before)
                row = conn.execute(
                    """
                    SELECT * FROM gsm_waybill
                    WHERE vehicle_id = ?
                      AND status IN ('confirmed', 'exported')
                      AND date < ?
                    ORDER BY date DESC, id DESC
                    LIMIT 1
                    """,
                    (vehicle_id, before_iso),
                ).fetchone()
        return self._row_to_dict(row)

    def delete_waybills_in_period(
        self,
        *,
        vehicle_id: int,
        period_from: DateLike,
        period_to: DateLike,
        statuses: tuple[str, ...] | None = None,
    ) -> int:
        """Delete waybills in period; optionally filter by status. Returns deleted count."""
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        with self._connect() as conn:
            if statuses is None:
                cur = conn.execute(
                    """
                    DELETE FROM gsm_waybill
                    WHERE vehicle_id = ? AND date >= ? AND date <= ?
                    """,
                    (vehicle_id, from_iso, to_iso),
                )
            else:
                placeholders = ",".join("?" for _ in statuses)
                cur = conn.execute(
                    f"""
                    DELETE FROM gsm_waybill
                    WHERE vehicle_id = ? AND date >= ? AND date <= ?
                      AND status IN ({placeholders})
                    """,
                    (vehicle_id, from_iso, to_iso, *statuses),
                )
            conn.commit()
            return int(cur.rowcount)

    # ------------------------------------------------------------------
    # Settings
    # ------------------------------------------------------------------

    def get_setting(self, key: str) -> str | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM gsm_setting WHERE key = ?",
                (key,),
            ).fetchone()
        if row is None:
            return None
        return str(row["value"])

    def set_setting(self, key: str, value: str) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO gsm_setting (key, value) VALUES (?, ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
                """,
                (key, value),
            )
            conn.commit()

    # ------------------------------------------------------------------
    # Timesheet (Т-13)
    # ------------------------------------------------------------------

    def insert_timesheet_batch(
        self,
        *,
        filename: str,
        period_from: DateLike,
        period_to: DateLike,
        rows_total: int | None = None,
        matched: int | None = None,
        uploaded_by: str | None = None,
        uploaded_at: str,
    ) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO gsm_timesheet_batch (
                    filename, period_from, period_to, rows_total, matched,
                    uploaded_by, uploaded_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    filename,
                    self._to_iso_date(period_from),
                    self._to_iso_date(period_to),
                    rows_total,
                    matched,
                    uploaded_by,
                    uploaded_at,
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def replace_timesheet_days(
        self,
        *,
        period_from: DateLike,
        period_to: DateLike,
        batch_id: int,
        rows: list[dict[str, Any]],
    ) -> None:
        """Drop every attendance day in the period, then insert ``rows``."""
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        with self._connect() as conn:
            conn.execute(
                """
                DELETE FROM gsm_timesheet_day
                WHERE date >= ? AND date <= ?
                """,
                (from_iso, to_iso),
            )
            self._insert_timesheet_day_rows(conn, batch_id, rows)
            conn.commit()

    def add_timesheet_days(
        self,
        *,
        batch_id: int,
        rows: list[dict[str, Any]],
    ) -> None:
        """Insert days without deleting the period (test seeding, not import)."""
        with self._connect() as conn:
            self._insert_timesheet_day_rows(conn, batch_id, rows)
            conn.commit()

    def list_timesheet_days(
        self,
        *,
        period_from: DateLike,
        period_to: DateLike,
    ) -> list[dict[str, Any]]:
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT
                    d.id, d.batch_id, d.driver_id, d.date, d.code,
                    g.full_name, g.personnel_number
                FROM gsm_timesheet_day d
                JOIN gsm_driver g ON g.id = d.driver_id
                WHERE d.date >= ? AND d.date <= ?
                ORDER BY g.full_name, d.date, d.id
                """,
                (from_iso, to_iso),
            ).fetchall()
        return [dict(row) for row in rows]

    def list_timesheet_batches(self) -> list[dict[str, Any]]:
        with self._connect() as conn:
            found = conn.execute(
                "SELECT * FROM gsm_timesheet_batch ORDER BY id"
            ).fetchall()
        return [dict(row) for row in found]

    def timesheet_period_covered(
        self,
        period_from: DateLike,
        period_to: DateLike,
    ) -> bool:
        """True when the union of batch periods covers every day of the range."""
        start = date.fromisoformat(self._to_iso_date(period_from))
        end = date.fromisoformat(self._to_iso_date(period_to))
        ranges: list[tuple[date, date]] = []
        for batch in self.list_timesheet_batches():
            ranges.append(
                (
                    date.fromisoformat(str(batch["period_from"])),
                    date.fromisoformat(str(batch["period_to"])),
                )
            )
        if not ranges:
            return False
        day = start
        while day <= end:
            if not any(left <= day <= right for left, right in ranges):
                return False
            day = date.fromordinal(day.toordinal() + 1)
        return True

    def get_timesheet_code(self, driver_id: int, day: DateLike) -> str | None:
        day_iso = self._to_iso_date(day)
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT code FROM gsm_timesheet_day
                WHERE driver_id = ? AND date = ?
                ORDER BY id DESC
                LIMIT 1
                """,
                (driver_id, day_iso),
            ).fetchone()
        if row is None:
            return None
        return str(row["code"])

    def busy_drivers_by_date(
        self,
        *,
        period_from: DateLike,
        period_to: DateLike,
        exclude_vehicle_id: int | None = None,
    ) -> dict[str, set[int]]:
        """Driver ids already on a waybill that day, any status.

        Days of ``exclude_vehicle_id`` are omitted: that vehicle's period
        is about to be rewritten.
        """
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        sql = """
            SELECT date, driver_id
            FROM gsm_waybill
            WHERE date >= ? AND date <= ?
        """
        params: list[Any] = [from_iso, to_iso]
        if exclude_vehicle_id is not None:
            sql += " AND vehicle_id != ?"
            params.append(int(exclude_vehicle_id))
        busy: dict[str, set[int]] = {}
        with self._connect() as conn:
            for row in conn.execute(sql, params):
                busy.setdefault(str(row["date"]), set()).add(int(row["driver_id"]))
        return busy

    def driver_busy_conflict(
        self,
        *,
        driver_id: int,
        day: DateLike,
        exclude_vehicle_id: int,
    ) -> dict[str, Any] | None:
        """Another vehicle's waybill that already has this driver on ``day``."""
        day_iso = self._to_iso_date(day)
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT w.id, w.vehicle_id, w.date, w.driver_id, v.plate_number
                FROM gsm_waybill w
                JOIN gsm_vehicle v ON v.id = w.vehicle_id
                WHERE w.driver_id = ?
                  AND w.date = ?
                  AND w.vehicle_id != ?
                ORDER BY w.id
                LIMIT 1
                """,
                (int(driver_id), day_iso, int(exclude_vehicle_id)),
            ).fetchone()
        return self._row_to_dict(row)

    def substitute_counts(
        self,
        *,
        period_from: DateLike,
        period_to: DateLike,
    ) -> dict[int, int]:
        """Waybill days in the period where the driver is not that vehicle's primary."""
        from_iso = self._to_iso_date(period_from)
        to_iso = self._to_iso_date(period_to)
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT w.driver_id AS driver_id, COUNT(*) AS n
                FROM gsm_waybill w
                JOIN gsm_vehicle v ON v.id = w.vehicle_id
                WHERE w.date >= ? AND w.date <= ?
                  AND v.primary_driver_id IS NOT NULL
                  AND w.driver_id != v.primary_driver_id
                GROUP BY w.driver_id
                """,
                (from_iso, to_iso),
            ).fetchall()
        return {int(row["driver_id"]): int(row["n"]) for row in rows}

    @staticmethod
    def _insert_timesheet_day_rows(
        conn: sqlite3.Connection,
        batch_id: int,
        rows: list[dict[str, Any]],
    ) -> None:
        payload = [
            (
                int(batch_id),
                int(row["driver_id"]),
                GsmRepository._to_iso_date(row["date"]),
                str(row["code"]),
            )
            for row in rows
        ]
        if not payload:
            return
        conn.executemany(
            """
            INSERT INTO gsm_timesheet_day (batch_id, driver_id, date, code)
            VALUES (?, ?, ?, ?)
            """,
            payload,
        )
