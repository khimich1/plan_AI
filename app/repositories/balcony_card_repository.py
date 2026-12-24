"""SQLite persistence for balcony cards."""

from __future__ import annotations

import sqlite3
from typing import Any

from core.kp_db_common import _connect
from core.kp_db_schema import ensure_schema


class BalconyCardRepository:
    def __init__(self, db_path: str) -> None:
        self.db_path = db_path
        ensure_schema(db_path)

    def create(
        self,
        *,
        title: str,
        customer_name: str | None,
        comment: str | None,
        amo_deal_id: str | None,
        created_by: int,
        now: str,
    ) -> int:
        with _connect(self.db_path) as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO balcony_card (
                    title, customer_name, comment, amo_deal_id, status,
                    created_by, updated_by, created_at, updated_at
                ) VALUES (?, ?, ?, ?, 'draft', ?, ?, ?, ?)
                """,
                (
                    title,
                    customer_name,
                    comment,
                    amo_deal_id,
                    created_by,
                    created_by,
                    now,
                    now,
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def list_cards(self, amo_deal_id: str | None = None) -> list[dict[str, Any]]:
        sql = """
            SELECT id, title, customer_name, amo_deal_id, status, updated_at,
                   drawing_path
            FROM balcony_card
        """
        params: tuple[Any, ...] = ()
        if amo_deal_id:
            sql += " WHERE amo_deal_id = ?"
            params = (amo_deal_id,)
        sql += " ORDER BY updated_at DESC, id DESC"
        with _connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            rows = conn.execute(sql, params).fetchall()
        return [dict(row) for row in rows]

    def get_card(self, card_id: int) -> dict[str, Any] | None:
        with _connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute(
                "SELECT * FROM balcony_card WHERE id = ?",
                (card_id,),
            ).fetchone()
            if row is None:
                return None
            card = dict(row)
            items = conn.execute(
                """
                SELECT id, sort_order, mark_name, qty, concrete_m3
                FROM balcony_card_item
                WHERE card_id = ?
                ORDER BY sort_order
                """,
                (card_id,),
            ).fetchall()
            qty_rows = conn.execute(
                """
                SELECT q.item_id, q.template_row, q.qty_per_unit
                FROM balcony_card_qty q
                JOIN balcony_card_item i ON i.id = q.item_id
                WHERE i.card_id = ?
                """,
                (card_id,),
            ).fetchall()
            embeds = conn.execute(
                """
                SELECT template_row, name, unit_price
                FROM balcony_card_embed
                WHERE card_id = ?
                ORDER BY template_row
                """,
                (card_id,),
            ).fetchall()
        qty_by_item: dict[int, dict[int, float]] = {}
        for qty_row in qty_rows:
            qty_by_item.setdefault(int(qty_row["item_id"]), {})[
                int(qty_row["template_row"])
            ] = float(qty_row["qty_per_unit"])
        card["items"] = [
            {
                "id": int(item["id"]),
                "sort_order": int(item["sort_order"]),
                "mark_name": item["mark_name"],
                "qty": int(item["qty"]),
                "concrete_m3": float(item["concrete_m3"]),
                "qty_by_row": qty_by_item.get(int(item["id"]), {}),
            }
            for item in items
        ]
        card["embeds"] = [
            {
                "template_row": int(embed["template_row"]),
                "name": embed["name"],
                "unit_price": (
                    None if embed["unit_price"] is None else float(embed["unit_price"])
                ),
            }
            for embed in embeds
        ]
        return card

    def update_header(
        self,
        card_id: int,
        *,
        fields: dict[str, Any],
        updated_by: int,
        now: str,
        status: str | None = None,
    ) -> None:
        assignments = [f"{key} = ?" for key in fields]
        values: list[Any] = list(fields.values())
        assignments.extend(["updated_by = ?", "updated_at = ?"])
        values.extend([updated_by, now])
        if status is not None:
            assignments.append("status = ?")
            values.append(status)
        values.append(card_id)
        with _connect(self.db_path) as conn:
            conn.execute(
                f"UPDATE balcony_card SET {', '.join(assignments)} WHERE id = ?",
                values,
            )
            conn.commit()

    def replace_composition(
        self,
        card_id: int,
        *,
        header: dict[str, Any],
        items: list[dict[str, Any]],
        embeds: list[dict[str, Any]],
        updated_by: int,
        now: str,
        status: str,
    ) -> None:
        with _connect(self.db_path) as conn:
            cur = conn.cursor()
            assignments = [f"{key} = ?" for key in header]
            values: list[Any] = list(header.values())
            assignments.extend(["status = ?", "updated_by = ?", "updated_at = ?"])
            values.extend([status, updated_by, now, card_id])
            cur.execute(
                f"UPDATE balcony_card SET {', '.join(assignments)} WHERE id = ?",
                values,
            )
            cur.execute("DELETE FROM balcony_card_item WHERE card_id = ?", (card_id,))
            cur.execute("DELETE FROM balcony_card_embed WHERE card_id = ?", (card_id,))
            for item in items:
                cur.execute(
                    """
                    INSERT INTO balcony_card_item (
                        card_id, sort_order, mark_name, qty, concrete_m3
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        card_id,
                        item["sort_order"],
                        item["mark_name"],
                        item["qty"],
                        item["concrete_m3"],
                    ),
                )
                item_id = int(cur.lastrowid)
                for template_row, qty_per_unit in item["qty_by_row"].items():
                    cur.execute(
                        """
                        INSERT INTO balcony_card_qty (
                            item_id, template_row, qty_per_unit
                        ) VALUES (?, ?, ?)
                        """,
                        (item_id, int(template_row), float(qty_per_unit)),
                    )
            for embed in embeds:
                cur.execute(
                    """
                    INSERT INTO balcony_card_embed (
                        card_id, template_row, name, unit_price
                    ) VALUES (?, ?, ?, ?)
                    """,
                    (
                        card_id,
                        embed["template_row"],
                        embed["name"],
                        embed["unit_price"],
                    ),
                )
            conn.commit()

    def set_drawing(
        self,
        card_id: int,
        *,
        drawing_filename: str,
        drawing_path: str,
        updated_by: int,
        now: str,
        status: str | None = None,
    ) -> None:
        fields = {
            "drawing_filename": drawing_filename,
            "drawing_path": drawing_path,
        }
        self.update_header(
            card_id,
            fields=fields,
            updated_by=updated_by,
            now=now,
            status=status,
        )

    def set_status(
        self,
        card_id: int,
        *,
        status: str,
        updated_by: int,
        now: str,
    ) -> None:
        self.update_header(
            card_id,
            fields={},
            updated_by=updated_by,
            now=now,
            status=status,
        )

    def insert_crop(
        self,
        *,
        card_id: int,
        kind: str,
        mark_hint: str | None,
        filename: str,
        path: str,
        content_type: str,
        created_by: int,
        now: str,
    ) -> int:
        with _connect(self.db_path) as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO balcony_card_crop (
                    card_id, kind, mark_hint, filename, path, content_type,
                    created_by, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    card_id,
                    kind,
                    mark_hint,
                    filename,
                    path,
                    content_type,
                    created_by,
                    now,
                ),
            )
            conn.commit()
            return int(cur.lastrowid)

    def set_crop_path(self, crop_id: int, path: str) -> None:
        with _connect(self.db_path) as conn:
            conn.execute(
                "UPDATE balcony_card_crop SET path = ? WHERE id = ?",
                (path, crop_id),
            )
            conn.commit()

    def list_crops(self, card_id: int) -> list[dict[str, Any]]:
        with _connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            rows = conn.execute(
                """
                SELECT id, card_id, kind, mark_hint, filename, path, content_type,
                       created_by, created_at
                FROM balcony_card_crop
                WHERE card_id = ?
                ORDER BY id
                """,
                (card_id,),
            ).fetchall()
        return [dict(row) for row in rows]

    def get_crop(self, card_id: int, crop_id: int) -> dict[str, Any] | None:
        with _connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute(
                """
                SELECT id, card_id, kind, mark_hint, filename, path, content_type,
                       created_by, created_at
                FROM balcony_card_crop
                WHERE card_id = ? AND id = ?
                """,
                (card_id, crop_id),
            ).fetchone()
        return None if row is None else dict(row)

    def insert_ocr_run(
        self,
        *,
        crop_id: int,
        status: str,
        engine: str,
        grid_json: str | None,
        error_text: str | None,
        now: str,
    ) -> int:
        with _connect(self.db_path) as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO balcony_card_ocr_run (
                    crop_id, status, engine, grid_json, error_text, created_at
                ) VALUES (?, ?, ?, ?, ?, ?)
                """,
                (crop_id, status, engine, grid_json, error_text, now),
            )
            conn.commit()
            return int(cur.lastrowid)

    def delete_crop(self, card_id: int, crop_id: int) -> bool:
        with _connect(self.db_path) as conn:
            cur = conn.cursor()
            cur.execute(
                "DELETE FROM balcony_card_crop WHERE card_id = ? AND id = ?",
                (card_id, crop_id),
            )
            conn.commit()
            return cur.rowcount > 0

    def list_latest_ok_grids(self, card_id: int) -> list[dict[str, Any]]:
        with _connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            rows = conn.execute(
                """
                SELECT r.id, r.crop_id, r.grid_json, c.kind, c.mark_hint
                FROM balcony_card_ocr_run r
                JOIN balcony_card_crop c ON c.id = r.crop_id
                JOIN (
                    SELECT crop_id, MAX(id) AS max_id
                    FROM balcony_card_ocr_run
                    WHERE status = 'ok'
                    GROUP BY crop_id
                ) latest ON latest.max_id = r.id
                WHERE c.card_id = ? AND r.status = 'ok'
                ORDER BY c.id
                """,
                (card_id,),
            ).fetchall()
        return [dict(row) for row in rows]

    def latest_ok_grid(self, card_id: int, kind: str) -> dict[str, Any] | None:
        with _connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute(
                """
                SELECT r.id, r.crop_id, r.grid_json, c.kind, c.mark_hint
                FROM balcony_card_ocr_run r
                JOIN balcony_card_crop c ON c.id = r.crop_id
                WHERE c.card_id = ? AND c.kind = ? AND r.status = 'ok'
                ORDER BY r.id DESC
                LIMIT 1
                """,
                (card_id, kind),
            ).fetchone()
        return None if row is None else dict(row)

    def save_ocr_draft(
        self,
        card_id: int,
        *,
        payload_json: str,
        updated_by: int | None,
        now: str,
    ) -> None:
        with _connect(self.db_path) as conn:
            conn.execute(
                """
                INSERT INTO balcony_card_ocr_draft (
                    card_id, payload_json, updated_at, updated_by
                ) VALUES (?, ?, ?, ?)
                ON CONFLICT(card_id) DO UPDATE SET
                    payload_json = excluded.payload_json,
                    updated_at = excluded.updated_at,
                    updated_by = excluded.updated_by
                """,
                (card_id, payload_json, now, updated_by),
            )
            conn.commit()

    def get_ocr_draft(self, card_id: int) -> dict[str, Any] | None:
        with _connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute(
                """
                SELECT card_id, payload_json, updated_at, updated_by
                FROM balcony_card_ocr_draft
                WHERE card_id = ?
                """,
                (card_id,),
            ).fetchone()
        return None if row is None else dict(row)
