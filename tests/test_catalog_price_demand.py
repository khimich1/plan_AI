"""Спрос на цену из сохранённого КП."""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import pytest

from app.core.settings import get_settings
from app.domain.models.optimization_context import OptimizationContext
from app.domain.models.plate_order import PlateOrder
from core.commercial_pricing import has_unpriced_lines
from core.domain.enums import KpStatus
from core.exceptions import UnpricedPlatesError
from core.guid_demand import FIELD_GUID, STATE_OPEN, ensure_schema
from core.guid_demand_reconcile import ACTION_NARROWED, reconcile_guid_demand
from core.kp.offers_read import get_all_kp_list
from core.kp_db_schema import init_schema
from core.kp_order_data import order_data_from_kp_info
from core.kp_persistence_service import KpPersistenceService
from tests.helpers import kp_db_fixtures as fx


def _plate_line(**overrides: object) -> dict:
    base = {
        "line_id": "ln_plate_1",
        "product_type": "plates",
        "name": "ПБ 13-2,6-8п",
        "length_m": 1.3,
        "width_m": 0.26,
        "load_class": 800,
        "qty": 1,
        "unit_price": 0.0,
        "concrete_grade": "М500",
    }
    base.update(overrides)
    return base


def _kind_line(kind: str, *, unit_price: float | None) -> dict:
    common = {"qty": 1, "unit_price": unit_price, "mark": "М-1", "concrete_grade": "B25"}
    if kind == "plate":
        return {
            "length_m": 1.3,
            "width_m": 0.26,
            "load_class": 800,
            "qty": 1,
            "unit_price": unit_price,
        }
    return {"product_kind": kind, **common}


@pytest.mark.parametrize(
    "kind",
    ["plate", "pile", "step", "march", "fbs", "bridge_pile", "composite_pile"],
)
def test_awaiting_status_has_unpriced_lines_for_every_kind(
    tmp_path: Path, kind: str
) -> None:
    db_path = str(tmp_path / "pb.db")

    assert has_unpriced_lines([_kind_line(kind, unit_price=None)], db_path=db_path)
    assert has_unpriced_lines([_kind_line(kind, unit_price=0.0)], db_path=db_path)
    assert not has_unpriced_lines([_kind_line(kind, unit_price=10.0)], db_path=db_path)


def test_awaiting_status_catalog_price_closes_the_line(tmp_path: Path) -> None:
    db_path = str(tmp_path / "pb.db")
    from core.pile_price_db import init_pile_prices_schema

    init_pile_prices_schema(db_path)
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            "INSERT INTO pile_prices (mark, concrete_grade, price) VALUES (?, ?, ?)",
            ("М-1", "B25", 1500.0),
        )
        conn.commit()

    line = _kind_line("pile", unit_price=None)
    assert not has_unpriced_lines([line], db_path=db_path)


def test_awaiting_status_is_listed_with_archive(tmp_path: Path) -> None:
    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)
    waiting_id = KpPersistenceService.save_kp_to_db(
        "01.03.2026",
        [_plate_line()],
        customer_name="Ждёт",
        status=KpStatus.AWAITING_PRICE.value,
        product_type="plates",
        db_path=db_path,
    )
    archived_id = KpPersistenceService.save_kp_to_db(
        "01.03.2026",
        [_plate_line(line_id="ln_priced", unit_price=1000.0)],
        customer_name="Архив",
        status=KpStatus.ARCHIVED.value,
        product_type="plates",
        db_path=db_path,
    )
    working_id = KpPersistenceService.save_kp_to_db(
        "01.03.2026",
        [_plate_line(line_id="ln_work", unit_price=1000.0)],
        customer_name="Работа",
        status=KpStatus.IN_WORK.value,
        product_type="plates",
        db_path=db_path,
    )

    grouped = get_all_kp_list(db_path)
    archived_ids = {row["kp_id"] for row in grouped["archived"]}
    production_ids = {row["kp_id"] for row in grouped["in_production"]}

    assert waiting_id in archived_ids
    assert archived_id in archived_ids
    assert working_id not in archived_ids
    assert working_id in production_ids
    waiting = next(row for row in grouped["archived"] if row["kp_id"] == waiting_id)
    assert waiting["status"] == KpStatus.AWAITING_PRICE.value


def test_awaiting_status_constructor_update(tmp_path: Path) -> None:
    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)
    kp_id = KpPersistenceService.save_kp_to_db(
        "01.03.2026",
        [_plate_line()],
        customer_name="Ждёт",
        status=KpStatus.AWAITING_PRICE.value,
        product_type="plates",
        db_path=db_path,
    )

    updated = KpPersistenceService.update_kp_from_order_data(
        kp_id,
        [_plate_line(qty=2)],
        customer_name="Ждёт",
        product_type="plates",
        db_path=db_path,
    )

    assert updated == kp_id
    with sqlite3.connect(db_path) as conn:
        status = conn.execute(
            "SELECT status FROM kp_meta WHERE kp_id = ?", (kp_id,)
        ).fetchone()[0]
        qty = conn.execute(
            "SELECT qty FROM kp_plates WHERE kp_id = ?", (kp_id,)
        ).fetchone()[0]
    assert status == KpStatus.AWAITING_PRICE.value
    assert qty == 2


def test_in_work_status_still_blocks_constructor_update(tmp_path: Path) -> None:
    db_path = str(tmp_path / "plita.db")
    init_schema(db_path)
    kp_id = KpPersistenceService.save_kp_to_db(
        "01.03.2026",
        [_plate_line(unit_price=1000.0)],
        customer_name="Работа",
        status=KpStatus.IN_WORK.value,
        product_type="plates",
        db_path=db_path,
    )

    with pytest.raises(ValueError, match="в архиве"):
        KpPersistenceService.update_kp_from_order_data(
            kp_id,
            [_plate_line(unit_price=1000.0, qty=2)],
            customer_name="Работа",
            product_type="plates",
            db_path=db_path,
        )


def test_awaiting_status_order_data_unit_price_is_none() -> None:
    kp_info = {
        "status": KpStatus.AWAITING_PRICE.value,
        "product_type": "plates",
        "discount_percent": 0,
        "plates": [
            {
                "plate_name": "ПБ 13-2,6-8п",
                "length_m": 1.3,
                "width_m": 0.26,
                "qty": 1,
                "load_class": 800,
                "unit_price": 0.0,
                "discounted_price": 0.0,
            },
            {
                "plate_name": "ПБ 13-12-8п",
                "length_m": 1.3,
                "width_m": 1.2,
                "qty": 1,
                "load_class": 800,
                "unit_price": 900.0,
                "discounted_price": 900.0,
            },
        ],
    }

    rows = order_data_from_kp_info(kp_info)

    assert rows[0]["unit_price"] is None
    assert rows[1]["unit_price"] == 900.0


def test_archived_status_order_data_keeps_zero_price() -> None:
    kp_info = {
        "status": KpStatus.ARCHIVED.value,
        "product_type": "piles",
        "discount_percent": 0,
        "piles": [
            {
                "mark": "С60.30-6",
                "concrete_grade": "B25",
                "qty": 1,
                "unit_price": 0.0,
                "discounted_price": 0.0,
            }
        ],
    }

    rows = order_data_from_kp_info(kp_info)

    assert rows[0]["unit_price"] == 0.0


def test_guid_index_excludes_awaiting_status(tmp_path: Path) -> None:
    plita = fx.make_iso_db(tmp_path)
    pb_path = tmp_path / "pb.db"
    fx.seed_kp_offer(plita, 1, status=KpStatus.AWAITING_PRICE.value)
    fx.seed_kp_offer(plita, 2, status=KpStatus.ARCHIVED.value)
    with sqlite3.connect(plita) as conn:
        conn.execute(
            "INSERT INTO kp_piles "
            "(kp_id, position_number, mark, concrete_grade, qty, unit_price, discounted_price) "
            "VALUES (1, 1, 'С60.30-6', 'B25', 1, 0, 0)"
        )
        conn.execute(
            "INSERT INTO kp_piles "
            "(kp_id, position_number, mark, concrete_grade, qty, unit_price, discounted_price) "
            "VALUES (2, 1, 'С60.30-6', 'B25', 1, 100, 100)"
        )
        conn.commit()

    pb = sqlite3.connect(pb_path)
    try:
        ensure_schema(pb)
        pb.execute(
            "INSERT INTO guid_demand (product_kind, mark, field, reason, hint, state, "
            "kp_ids_json, opened_at) VALUES (?, ?, ?, 'нет GUID 1С', "
            "'заведите карточку в 1С', ?, ?, '2026-11-01T00:00:00Z')",
            ("pile", "С60.30-6", FIELD_GUID, STATE_OPEN, json.dumps([1, 2])),
        )
        pb.commit()
        plita_conn = sqlite3.connect(f"file:{plita}?mode=ro", uri=True)
        try:
            report = reconcile_guid_demand(pb, plita_conn)
        finally:
            plita_conn.close()
        row = pb.execute(
            "SELECT state, kp_ids_json FROM guid_demand WHERE mark = ?",
            ("С60.30-6",),
        ).fetchone()
    finally:
        pb.close()

    assert [change.action for change in report.changes] == [ACTION_NARROWED]
    assert json.loads(row[1]) == [2]


@pytest.fixture()
def save_env(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> dict[str, str]:
    monkeypatch.setenv("APP_SECRET_KEY", "test-secret-key-for-pytest-must-be-32-chars-min")
    monkeypatch.setenv("DRAFTS_DIR", str(tmp_path / "drafts"))
    monkeypatch.setenv("OUTPUTS_DIR", str(tmp_path / "outputs"))
    plita = tmp_path / "plita.db"
    pb = tmp_path / "pb.db"
    monkeypatch.setenv("PLITA_DB_PATH", str(plita))
    monkeypatch.setenv("PB_DB_PATH", str(pb))
    (tmp_path / "drafts").mkdir()
    (tmp_path / "outputs").mkdir()
    get_settings.cache_clear()
    init_schema(str(plita))
    pb.touch()
    monkeypatch.setattr("app.services.commercial_export_service.DB_PATH", pb)
    yield {"plita": str(plita), "pb": str(pb)}
    get_settings.cache_clear()


def _unpriced_plate() -> dict:
    return {
        "line_id": "ln_plate",
        "product_type": "plates",
        "name": "Плиты ПБ 13-2,6-8п",
        "length_m": 1.3,
        "width_m": 0.26,
        "load_class": 800,
        "qty": 2,
        "unit_price": None,
        "concrete_grade": "М500",
    }


def _unpriced_pile() -> dict:
    return {
        "line_id": "ln_pile",
        "product_type": "piles",
        "product_kind": "pile",
        "name": "С110.30-6",
        "mark": "С110.30-6",
        "concrete_grade": "B25",
        "qty": 1,
        "unit_price": None,
    }


def _priced_plate() -> dict:
    line = _unpriced_plate()
    line["unit_price"] = 1000.0
    return line


def _workflow_and_draft(lines: list[dict]):
    from app.services.commercial_workflow_service import CommercialWorkflowService

    workflow = CommercialWorkflowService()
    order = PlateOrder()
    draft_id = workflow.draft_store.save_preview(
        order=order,
        optimization_context=OptimizationContext(order=order),
        order_data=lines,
        metadata={
            "client_name": "ООО Тест",
            "product_type": "mixed",
            "discount_percent": 0,
            "current_step": "result",
        },
    )
    return workflow, draft_id


def _kp_status(plita: str, kp_id: int) -> str:
    with sqlite3.connect(plita) as conn:
        row = conn.execute(
            "SELECT status FROM kp_meta WHERE kp_id = ?", (kp_id,)
        ).fetchone()
    assert row is not None
    return str(row[0])


def test_save_offer_unpriced_plate_and_pile_awaits_with_file_notice(
    save_env: dict[str, str],
) -> None:
    workflow, draft_id = _workflow_and_draft([_unpriced_plate(), _unpriced_pile()])

    result = workflow.save_draft(draft_id, mode="archive")

    kp_id = int(result["saved_offer"]["kp_id"])
    assert result["saved_offer"]["status"] == KpStatus.AWAITING_PRICE.value
    assert result["file_notice"] == "файл появится после цены"
    assert _kp_status(save_env["plita"], kp_id) == KpStatus.AWAITING_PRICE.value
    with sqlite3.connect(save_env["plita"]) as conn:
        plate_price = conn.execute(
            "SELECT unit_price FROM kp_plates WHERE kp_id = ?", (kp_id,)
        ).fetchone()[0]
        pile_price = conn.execute(
            "SELECT unit_price FROM kp_piles WHERE kp_id = ?", (kp_id,)
        ).fetchone()[0]
    assert plate_price == 0.0
    assert pile_price == 0.0
    with pytest.raises(UnpricedPlatesError):
        workflow.generate_files(draft_id)


def test_save_offer_database_mode_rejects_unpriced(save_env: dict[str, str]) -> None:
    workflow, draft_id = _workflow_and_draft([_unpriced_plate()])

    with pytest.raises(ValueError, match="сначала цена завода"):
        workflow.save_draft(
            draft_id, mode="database", execution_terms_input="05.06.2026"
        )

    with sqlite3.connect(save_env["plita"]) as conn:
        count = conn.execute("SELECT COUNT(*) FROM KP_offers").fetchone()[0]
    assert count == 0


def test_save_offer_on_approval_rejects_unpriced_line(save_env: dict[str, str]) -> None:
    priced = _priced_plate()
    kp_id = KpPersistenceService.save_kp_to_db(
        "01.03.2026",
        [priced],
        customer_name="ООО Тест",
        status="на согласовании",
        product_type="plates",
        db_path=save_env["plita"],
    )
    workflow, draft_id = _workflow_and_draft([priced, _unpriced_pile()])
    workflow.draft_store.update_metadata(
        draft_id,
        saved_offer={
            "kp_id": kp_id,
            "status": "на согласовании",
            "mode": "archive",
            "execution_terms": "",
            "saved_at": "2026-03-01T00:00:00",
        },
        resume_kp_id=kp_id,
    )

    with pytest.raises(ValueError, match="сначала цена завода"):
        workflow.save_draft(draft_id, mode="archive")

    assert _kp_status(save_env["plita"], kp_id) == "на согласовании"


def test_save_offer_removing_unpriced_line_archives_and_runs_guid_hooks(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    notes = {"notify": 0, "sync": 0}
    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: notes.__setitem__("notify", notes["notify"] + 1),
    )
    monkeypatch.setattr(
        "app.services.commercial_draft_lifecycle.sync_guid_queue_with_kp",
        lambda *_args, **_kwargs: notes.__setitem__("sync", notes["sync"] + 1),
    )
    workflow, draft_id = _workflow_and_draft([_unpriced_plate(), _unpriced_pile()])
    first = workflow.save_draft(draft_id, mode="archive")
    assert first["saved_offer"]["status"] == KpStatus.AWAITING_PRICE.value
    assert notes == {"notify": 0, "sync": 0}

    payload = workflow.draft_store.load_preview(draft_id)
    assert payload is not None
    workflow.draft_store.replace_preview(
        draft_id,
        order=payload["order"],
        optimization_context=payload["optimization_context"],
        order_data=[_priced_plate()],
        metadata=payload["metadata"],
    )
    monkeypatch.setattr(
        workflow,
        "generate_files",
        lambda *_args, **_kwargs: [],
    )

    second = workflow.save_draft(draft_id, mode="archive")

    assert second["saved_offer"]["status"] == KpStatus.ARCHIVED.value
    assert second["file_notice"] is None
    assert notes == {"notify": 1, "sync": 1}
    assert _kp_status(save_env["plita"], int(second["saved_offer"]["kp_id"])) == (
        KpStatus.ARCHIVED.value
    )


def test_save_offer_priced_lines_still_save_and_build_file(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    workflow, draft_id = _workflow_and_draft([_priced_plate()])
    called: list[str] = []

    def fake_generate(*_args, **_kwargs):
        called.append("generate")
        return [{"kind": "xlsx", "filename": "kp.xlsx"}]

    monkeypatch.setattr(workflow, "generate_files", fake_generate)

    result = workflow.save_draft(draft_id, mode="archive")

    assert result["saved_offer"]["status"] == KpStatus.ARCHIVED.value
    assert result["file_notice"] is None
    assert called == ["generate"]


def test_save_offer_other_file_errors_still_propagate(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    workflow, draft_id = _workflow_and_draft([_priced_plate()])

    def boom(*_args, **_kwargs):
        raise RuntimeError("сбой файла")

    monkeypatch.setattr(workflow, "generate_files", boom)

    with pytest.raises(RuntimeError, match="сбой файла"):
        workflow.save_draft(draft_id, mode="archive")

    with sqlite3.connect(save_env["plita"]) as conn:
        status = conn.execute("SELECT status FROM kp_meta").fetchone()[0]
    assert status == KpStatus.ARCHIVED.value


def test_demand_cell_appends_kp_and_does_not_reopen_priced_or_refused(tmp_path: Path) -> None:
    from core.catalog_price_demand import (
        STATE_PRICED,
        STATE_REFUSED,
        cell_for_item,
        connect,
        mark_priced,
        mark_refused,
        open_cell,
    )

    pb = str(tmp_path / "pb.db")
    plate = {"length_m": 1.3, "width_m": 0.26, "load_class": 800}
    kind, key, label = cell_for_item(plate)
    assert label == "13 дм, 8п"
    assert json.loads(key) == {"length_dm": 13, "load_code": 8}
    other_width = {"length_m": 1.3, "width_m": 1.2, "load_class": 800}
    assert cell_for_item(other_width)[1] == key

    pile = {"product_kind": "pile", "mark": "С60.30-6", "concrete_grade": "B25"}
    pile_kind, pile_key, pile_label = cell_for_item(pile)
    assert pile_kind == "pile"
    assert json.loads(pile_key) == {"concrete_grade": "B25", "mark": "С60.30-6"}
    assert "С60.30-6" in pile_label

    step = {"product_kind": "step", "mark": "лс 11"}
    step_kind, step_key, step_label = cell_for_item(step)
    assert step_kind == "step"
    assert step_label == "ЛС11"
    assert json.loads(step_key) == {"mark": "ЛС11"}

    conn = connect(pb)
    try:
        assert open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=1)
        assert open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=2)
        assert open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=2)
        conn.commit()
        rows = conn.execute("SELECT COUNT(*) FROM catalog_price_demand").fetchone()[0]
        ids = json.loads(
            conn.execute("SELECT kp_ids_json FROM catalog_price_demand").fetchone()[0]
        )
        assert rows == 1
        assert ids == [1, 2]
        mark_priced(conn, kind, key, 1200)
        conn.commit()
        assert not open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=3)
        state = conn.execute("SELECT state FROM catalog_price_demand").fetchone()[0]
        assert state == STATE_PRICED

        assert open_cell(
            conn, product_kind=step_kind, cell_key=step_key, label=step_label, kp_id=4
        )
        mark_refused(conn, step_kind, step_key)
        conn.commit()
        assert not open_cell(
            conn, product_kind=step_kind, cell_key=step_key, label=step_label, kp_id=5
        )
        refused = conn.execute(
            "SELECT state FROM catalog_price_demand WHERE product_kind = ?",
            (step_kind,),
        ).fetchone()[0]
        assert refused == STATE_REFUSED
    finally:
        conn.close()


def test_save_offer_opens_plate_demand_and_drops_it_when_line_is_removed(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    workflow, draft_id = _workflow_and_draft([_unpriced_plate()])
    first = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(first["saved_offer"]["kp_id"])

    with sqlite3.connect(save_env["pb"]) as conn:
        row = conn.execute(
            "SELECT label, kp_ids_json, state FROM catalog_price_demand"
        ).fetchone()
    assert row[0] == "13 дм, 8п"
    assert json.loads(row[1]) == [kp_id]
    assert row[2] == "open"

    payload = workflow.draft_store.load_preview(draft_id)
    assert payload is not None
    other = _priced_plate()
    other["length_m"] = 2.0
    other["name"] = "ПБ 20-12-8п"
    other["line_id"] = "ln_other"
    workflow.draft_store.replace_preview(
        draft_id,
        order=payload["order"],
        optimization_context=payload["optimization_context"],
        order_data=[other],
        metadata=payload["metadata"],
    )
    monkeypatch.setattr(workflow, "generate_files", lambda *_a, **_k: [])
    workflow.save_draft(draft_id, mode="archive")

    with sqlite3.connect(save_env["pb"]) as conn:
        left = conn.execute("SELECT COUNT(*) FROM catalog_price_demand").fetchone()[0]
        price_row = conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'table' AND name = 'prices'"
        ).fetchone()
    assert left == 0
    assert price_row is None


def test_save_offer_does_not_open_refused_cell(save_env: dict[str, str]) -> None:
    from core.catalog_price_demand import cell_for_item, connect, mark_refused, open_cell

    plate = _unpriced_plate()
    kind, key, label = cell_for_item(plate)
    conn = connect(save_env["pb"])
    try:
        open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=99)
        mark_refused(conn, kind, key)
        conn.commit()
    finally:
        conn.close()

    workflow, draft_id = _workflow_and_draft([plate])
    result = workflow.save_draft(draft_id, mode="archive")
    assert result["saved_offer"]["status"] == KpStatus.AWAITING_PRICE.value
    with sqlite3.connect(save_env["pb"]) as conn:
        rows = conn.execute(
            "SELECT state, kp_ids_json FROM catalog_price_demand"
        ).fetchall()
    assert len(rows) == 1
    assert rows[0][0] == "refused"
    assert  int(result["saved_offer"]["kp_id"]) not in json.loads(rows[0][1])


def test_economist_pile_price_archives_kp_and_builds_file(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services.catalog_price_demand_service import apply_catalog_price
    from core.catalog_price_demand import cell_for_item

    notes = {"notify": 0, "sync": 0}
    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: notes.__setitem__("notify", notes["notify"] + 1),
    )
    monkeypatch.setattr(
        "app.services.catalog_price_demand_service.sync_guid_queue_with_kp",
        lambda *_a, **_k: notes.__setitem__("sync", notes["sync"] + 1),
    )
    workflow, draft_id = _workflow_and_draft([_unpriced_pile()])
    saved = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(saved["saved_offer"]["kp_id"])
    kind, key, _label = cell_for_item(_unpriced_pile())

    apply_catalog_price(
        product_kind=kind,
        cell_key=key,
        price=5000,
        pb_db_path=save_env["pb"],
        plita_db_path=save_env["plita"],
    )

    with sqlite3.connect(save_env["pb"]) as conn:
        catalog = conn.execute(
            "SELECT price FROM pile_prices WHERE mark = ? AND concrete_grade = ?",
            ("С110.30-6", "B25"),
        ).fetchone()[0]
        state = conn.execute(
            "SELECT state FROM catalog_price_demand"
        ).fetchone()[0]
    with sqlite3.connect(save_env["plita"]) as conn:
        unit = conn.execute(
            "SELECT unit_price FROM kp_piles WHERE kp_id = ?", (kp_id,)
        ).fetchone()[0]
    assert catalog == 5000
    assert unit == 5000
    assert state == "priced"
    assert _kp_status(save_env["plita"], kp_id) == KpStatus.ARCHIVED.value
    assert notes == {"notify": 1, "sync": 1}
    draft = workflow.draft_store.load_preview(draft_id)
    assert draft is not None
    assert draft["order_data"][0]["unit_price"] == 5000
    files = workflow.generate_files(draft_id)
    assert any(item["kind"] == "xlsx" for item in files)


def test_economist_plate_price_uses_width_share_and_keeps_second_hole(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services.catalog_price_demand_service import apply_catalog_price
    from core.catalog_price_demand import cell_for_item
    from core.config.constants import LONG_CUT_PRICE_PER_M

    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: None,
    )
    monkeypatch.setattr(
        "app.services.catalog_price_demand_service.sync_guid_queue_with_kp",
        lambda *_a, **_k: None,
    )
    narrow = _unpriced_plate()
    wide = _unpriced_plate()
    wide["line_id"] = "ln_wide"
    wide["width_m"] = 1.2
    wide["name"] = "Плиты ПБ 13-12-8п"
    oneoff = _unpriced_plate()
    oneoff["line_id"] = "ln_oneoff"
    oneoff["width_m"] = 0.32
    oneoff["unit_price"] = 777.0
    oneoff["price_source"] = "oneoff"
    workflow, draft_id = _workflow_and_draft([narrow, wide, oneoff, _unpriced_pile()])
    saved = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(saved["saved_offer"]["kp_id"])
    with sqlite3.connect(save_env["plita"]) as conn:
        conn.execute(
            "INSERT INTO kp_files (kp_id, xlsx_file) VALUES (?, ?)",
            (kp_id, b"SENT-FILE"),
        )
        conn.commit()
    kind, key, _label = cell_for_item(narrow)

    apply_catalog_price(
        product_kind=kind,
        cell_key=key,
        price=1200,
        pb_db_path=save_env["pb"],
        plita_db_path=save_env["plita"],
    )

    with sqlite3.connect(save_env["plita"]) as conn:
        prices = dict(
            conn.execute(
                "SELECT line_id, unit_price FROM kp_plates WHERE kp_id = ?",
                (kp_id,),
            ).fetchall()
        )
        blob = conn.execute(
            "SELECT xlsx_file FROM kp_files WHERE kp_id = ?", (kp_id,)
        ).fetchone()[0]
    narrow_expected = 1200 * (0.26 / 1.2) + LONG_CUT_PRICE_PER_M * 1.3
    wide_expected = 1200.0
    assert prices["ln_plate"] == pytest.approx(narrow_expected)
    assert prices["ln_wide"] == pytest.approx(wide_expected)
    assert prices["ln_plate"] != pytest.approx(prices["ln_wide"])
    assert prices["ln_oneoff"] == pytest.approx(777.0)
    assert blob == b"SENT-FILE"
    assert _kp_status(save_env["plita"], kp_id) == KpStatus.AWAITING_PRICE.value
    with sqlite3.connect(save_env["pb"]) as conn:
        plate_price = conn.execute(
            "SELECT price FROM prices WHERE length_dm = 13 AND load_code = 8"
        ).fetchone()[0]
    assert plate_price == 1200


def test_refuse_does_not_price_and_removed_line_archives(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services.catalog_price_demand_service import refuse_catalog_cell
    from app.services.commercial_pile_service import CommercialPileService
    from core.catalog_price_demand import cell_for_item

    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: None,
    )
    monkeypatch.setattr(
        "app.services.catalog_price_demand_service.sync_guid_queue_with_kp",
        lambda *_a, **_k: None,
    )
    workflow, draft_id = _workflow_and_draft([_unpriced_plate()])
    saved = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(saved["saved_offer"]["kp_id"])
    kind, key, _label = cell_for_item(_unpriced_plate())
    refuse_catalog_cell(product_kind=kind, cell_key=key, pb_db_path=save_env["pb"])

    with sqlite3.connect(save_env["pb"]) as conn:
        state = conn.execute("SELECT state, price FROM catalog_price_demand").fetchone()
        prices = conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'table' AND name = 'prices'"
        ).fetchone()
    assert state[0] == "refused"
    assert state[1] is None
    assert prices is None
    assert _kp_status(save_env["plita"], kp_id) == KpStatus.AWAITING_PRICE.value

    again, again_id = _workflow_and_draft([_unpriced_plate()])
    again_saved = again.save_draft(again_id, mode="archive")
    with sqlite3.connect(save_env["pb"]) as conn:
        count = conn.execute("SELECT COUNT(*) FROM catalog_price_demand").fetchone()[0]
        states = [row[0] for row in conn.execute("SELECT state FROM catalog_price_demand")]
    assert count == 1
    assert states == ["refused"]
    assert again_saved["saved_offer"]["status"] == KpStatus.AWAITING_PRICE.value

    preview = CommercialPileService().generate_preview(
        "С110.30-6 B25 1",
        db_path=save_env["pb"],
    )
    # Плита отказана выше; для сваи отказ отдельный — проверяем подпись на той же функции.
    from app.services.catalog_price_demand_service import annotate_refused_notices

    noticed = annotate_refused_notices(
        [{"length_m": 1.3, "width_m": 0.26, "load_class": 800, "unit_price": None, "qty": 1}],
        save_env["pb"],
    )
    assert noticed[0]["price_notice"] == "завод не производит"
    assert noticed[0]["unit_price"] is None
    assert preview.order_data[0].get("price_notice") is None

    payload = workflow.draft_store.load_preview(draft_id)
    assert payload is not None
    workflow.draft_store.replace_preview(
        draft_id,
        order=payload["order"],
        optimization_context=payload["optimization_context"],
        order_data=[_priced_plate()],
        metadata=payload["metadata"],
    )
    # Прайсовая строка той же ячейки: отказ не должен мешать цене, которая уже в строке.
    priced_other = _priced_plate()
    priced_other["length_m"] = 2.0
    priced_other["line_id"] = "ln_other"
    priced_other["name"] = "ПБ 20-12-8п"
    workflow.draft_store.replace_preview(
        draft_id,
        order=payload["order"],
        optimization_context=payload["optimization_context"],
        order_data=[priced_other],
        metadata=payload["metadata"],
    )
    monkeypatch.setattr(workflow, "generate_files", lambda *_a, **_k: [])
    finished = workflow.save_draft(draft_id, mode="archive")
    assert finished["saved_offer"]["status"] == KpStatus.ARCHIVED.value


def test_awaiting_save_notifies_economist_once(save_env: dict[str, str]) -> None:
    from app.repositories.auth_repository import AuthRepository
    from app.repositories.promise_repository import PromiseRepository

    user, _created = AuthRepository(db_path=save_env["plita"]).create_or_update_user(
        username="econ",
        password="StrongPassword123!",
        role="economist",
        is_active=True,
    )
    workflow, draft_id = _workflow_and_draft([_unpriced_plate()])
    first = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(first["saved_offer"]["kp_id"])
    repo = PromiseRepository(db_path=save_env["plita"])
    notes = repo.list_notifications(
        user_id=int(user["id"]), kind="kp_catalog_price_demand"
    )
    assert len(notes) == 1
    payload = json.loads(notes[0]["payload_json"])
    assert payload["kp_id"] == kp_id
    assert payload["label"] == "13 дм, 8п"
    assert payload["link"] == "/prices?view=queue"
    assert (
        repo.list_notifications(user_id=int(user["id"]), kind="kp_guid_missing") == []
    )
    with sqlite3.connect(save_env["plita"]) as conn:
        conn.execute(
            "UPDATE notifications SET read_at = ? WHERE id = ?",
            ("2026-11-16 12:00:00", notes[0]["id"]),
        )
        conn.commit()
    second = workflow.save_draft(draft_id, mode="archive")
    assert int(second["saved_offer"]["kp_id"]) == kp_id
    again = repo.list_notifications(
        user_id=int(user["id"]), kind="kp_catalog_price_demand"
    )
    assert len(again) == 1


def test_catalog_price_demand_api_roles(save_env: dict[str, str], monkeypatch: pytest.MonkeyPatch) -> None:
    from app.main import create_app
    from core.catalog_price_demand import cell_for_item, connect, open_cell
    from tests.helpers.auth_fixtures import patch_auth_users
    from tests.helpers.csrf import CsrfAwareTestClient
    from tests.helpers.production_api_fixtures import session_cookie

    pile = cell_for_item(_unpriced_pile())
    plate = cell_for_item(_unpriced_plate())
    assert pile is not None and plate is not None
    kind, key, label = pile
    plate_kind, plate_key, plate_label = plate
    conn = connect(save_env["pb"])
    try:
        assert open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=4)
        assert open_cell(
            conn,
            product_kind=plate_kind,
            cell_key=plate_key,
            label=plate_label,
            kp_id=4,
        )
        conn.commit()
    finally:
        conn.close()
    patch_auth_users(
        monkeypatch,
        [
            {"id": 1, "username": "admin", "role": "admin", "is_active": 1, "session_version": 0},
            {"id": 2, "username": "econ", "role": "economist", "is_active": 1, "session_version": 0},
            {"id": 3, "username": "mgr", "role": "manager", "is_active": 1, "session_version": 0},
        ],
    )
    client = CsrfAwareTestClient(create_app())
    denied = client.get(
        "/api/v1/nomenclature/catalog-price-demand",
        cookies=session_cookie(3, "manager", "mgr"),
    )
    assert denied.status_code == 403
    listed = client.get(
        "/api/v1/nomenclature/catalog-price-demand",
        cookies=session_cookie(2, "economist", "econ"),
    )
    assert listed.status_code == 200, listed.text
    body = listed.json()
    labels = {item["label"] for item in body["items"]}
    assert labels == {label, plate_label}
    priced = client.post(
        "/api/v1/nomenclature/catalog-price-demand/price",
        json={"product_kind": plate_kind, "cell_key": plate_key, "price": 1200},
        cookies=session_cookie(2, "economist", "econ"),
    )
    assert priced.status_code == 200, priced.text
    assert priced.json()["state"] == "priced"
    missing = client.post(
        "/api/v1/nomenclature/catalog-price-demand/price",
        json={"product_kind": kind, "cell_key": "missing", "price": 10},
        cookies=session_cookie(1, "admin", "admin"),
    )
    assert missing.status_code == 404
    refused = client.post(
        "/api/v1/nomenclature/catalog-price-demand/refuse",
        json={"product_kind": kind, "cell_key": key},
        cookies=session_cookie(1, "admin", "admin"),
    )
    assert refused.status_code == 200, refused.text
    assert refused.json()["state"] == "refused"
    gone = client.get(
        "/api/v1/nomenclature/catalog-price-demand",
        cookies=session_cookie(1, "admin", "admin"),
    )
    assert gone.json()["items"] == []


def test_lines_without_positive_price_counts_row_not_catalog() -> None:
    from core.commercial_pricing import lines_without_positive_price

    oneoff = {"line_id": "one", "unit_price": 777.0, "price_source": "oneoff"}
    blank = {"line_id": "blank", "unit_price": None}
    zero = {"line_id": "zero", "unit_price": 0.0}
    text = {"line_id": "text", "unit_price": "777"}
    flag = {"line_id": "flag", "unit_price": True}

    missing = lines_without_positive_price([oneoff, blank, zero, text, flag])

    assert [item["line_id"] for item in missing] == ["blank", "zero", "text", "flag"]


def _offer_count(plita: str) -> int:
    with sqlite3.connect(plita) as conn:
        return int(conn.execute("SELECT COUNT(*) FROM KP_offers").fetchone()[0])


def _seed_catalog_price(pb: str, line: dict, price: float) -> None:
    from core.catalog_price_demand import cell_for_item, write_kind_price

    identity = cell_for_item(line)
    assert identity is not None
    kind, key, _label = identity
    write_kind_price(pb, kind, json.loads(key), price)


@pytest.mark.parametrize("unit_price", [None, 0.0])
def test_save_offer_rejects_line_without_price_when_catalog_already_has_it(
    save_env: dict[str, str],
    unit_price: float | None,
) -> None:
    plate = _unpriced_plate()
    plate["unit_price"] = unit_price
    _seed_catalog_price(save_env["pb"], plate, 1200.0)
    workflow, draft_id = _workflow_and_draft([plate])

    with pytest.raises(
        ValueError,
        match="Пересчитайте позицию и сохраните снова",
    ):
        workflow.save_draft(draft_id, mode="archive")

    assert _offer_count(save_env["plita"]) == 0
    with sqlite3.connect(save_env["plita"]) as conn:
        stored = conn.execute("SELECT unit_price FROM kp_plates").fetchall()
    assert stored == []


def test_save_offer_positive_oneoff_counts_as_line_price(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    line = _unpriced_plate()
    line["unit_price"] = 777.0
    line["price_source"] = "oneoff"
    workflow, draft_id = _workflow_and_draft([line])
    monkeypatch.setattr(workflow, "generate_files", lambda *_args, **_kwargs: [])

    result = workflow.save_draft(draft_id, mode="archive")

    kp_id = int(result["saved_offer"]["kp_id"])
    assert result["saved_offer"]["status"] == KpStatus.ARCHIVED.value
    assert _kp_status(save_env["plita"], kp_id) == KpStatus.ARCHIVED.value
    with sqlite3.connect(save_env["plita"]) as conn:
        stored = conn.execute(
            "SELECT unit_price FROM kp_plates WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()[0]
    assert stored == pytest.approx(777.0)


def test_reprice_stays_awaiting_when_other_line_is_zero_but_catalog_has_price(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services.catalog_price_demand_service import apply_catalog_price
    from core.catalog_price_demand import cell_for_item

    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: None,
    )
    monkeypatch.setattr(
        "app.services.catalog_price_demand_service.sync_guid_queue_with_kp",
        lambda *_args, **_kwargs: None,
    )
    plate = _unpriced_plate()
    pile = _unpriced_pile()
    workflow, draft_id = _workflow_and_draft([plate, pile])
    saved = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(saved["saved_offer"]["kp_id"])
    _seed_catalog_price(save_env["pb"], plate, 1200.0)
    kind, key, _label = cell_for_item(pile)

    apply_catalog_price(
        product_kind=kind,
        cell_key=key,
        price=5000,
        pb_db_path=save_env["pb"],
        plita_db_path=save_env["plita"],
    )

    assert _kp_status(save_env["plita"], kp_id) == KpStatus.AWAITING_PRICE.value
    with sqlite3.connect(save_env["plita"]) as conn:
        plate_price = conn.execute(
            "SELECT unit_price FROM kp_plates WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()[0]
        pile_price = conn.execute(
            "SELECT unit_price FROM kp_piles WHERE kp_id = ?",
            (kp_id,),
        ).fetchone()[0]
    assert pile_price == pytest.approx(5000.0)
    assert plate_price == pytest.approx(0.0)


def test_reprice_keeps_plate_identity_fields_and_prices_only_matching_line(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services.catalog_price_demand_service import apply_catalog_price
    from core.catalog_price_demand import cell_for_item
    from core.config.constants import LONG_CUT_PRICE_PER_M

    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: None,
    )
    monkeypatch.setattr(
        "app.services.catalog_price_demand_service.sync_guid_queue_with_kp",
        lambda *_args, **_kwargs: None,
    )
    priced_cell = _unpriced_plate()
    priced_cell["nomenclature_id"] = "nom-13"
    priced_cell["length_dm_raw"] = "13"
    priced_cell["concrete_grade"] = "М500"
    other = _unpriced_plate()
    other.update(
        {
            "line_id": "ln_other",
            "name": "Плиты ПБ 60-12-10п",
            "length_m": 6.0,
            "width_m": 1.2,
            "load_class": 1000,
            "nomenclature_id": "nom-60",
            "length_dm_raw": "60",
            "concrete_grade": "М400",
        }
    )
    workflow, draft_id = _workflow_and_draft([priced_cell, other])
    saved = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(saved["saved_offer"]["kp_id"])
    kind, key, _label = cell_for_item(priced_cell)

    apply_catalog_price(
        product_kind=kind,
        cell_key=key,
        price=1200,
        pb_db_path=save_env["pb"],
        plita_db_path=save_env["plita"],
    )

    with sqlite3.connect(save_env["plita"]) as conn:
        rows = {
            line_id: (unit_price, nomenclature_id, length_dm_raw, concrete_grade)
            for line_id, unit_price, nomenclature_id, length_dm_raw, concrete_grade in conn.execute(
                "SELECT line_id, unit_price, nomenclature_id, length_dm_raw, concrete_grade "
                "FROM kp_plates WHERE kp_id = ?",
                (kp_id,),
            )
        }
    expected = 1200 * (0.26 / 1.2) + LONG_CUT_PRICE_PER_M * 1.3
    assert rows["ln_plate"][0] == pytest.approx(expected)
    assert rows["ln_plate"][1:] == ("nom-13", "13", "М500")
    assert rows["ln_other"][0] == pytest.approx(0.0)
    assert rows["ln_other"][1:] == ("nom-60", "60", "М400")


@pytest.mark.parametrize(
    "raw_price",
    ["0", "-150", "NaN", "Infinity", "-Infinity", "1e308", "10000000.01", '"abc"'],
)
def test_catalog_price_demand_rejects_invalid_prices(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
    raw_price: str,
) -> None:
    from app.main import create_app
    from core.catalog_price_demand import cell_for_item, connect, get_cell, open_cell
    from tests.helpers.auth_fixtures import patch_auth_users
    from tests.helpers.csrf import CsrfAwareTestClient
    from tests.helpers.production_api_fixtures import session_cookie

    pile = cell_for_item(_unpriced_pile())
    assert pile is not None
    kind, key, label = pile
    conn = connect(save_env["pb"])
    try:
        assert open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=4)
        conn.commit()
    finally:
        conn.close()
    patch_auth_users(
        monkeypatch,
        [{"id": 2, "username": "econ", "role": "economist", "is_active": 1, "session_version": 0}],
    )
    client = CsrfAwareTestClient(create_app())
    import json as _json
    raw_body = (
        f'{{"product_kind": {_json.dumps(kind)}, "cell_key": {_json.dumps(key)}, "price": {raw_price}}}'
    ).encode("utf-8")
    resp = client.post(
        "/api/v1/nomenclature/catalog-price-demand/price",
        content=raw_body,
        headers={"Content-Type": "application/json"},
        cookies=session_cookie(2, "economist", "econ"),
    )
    assert resp.status_code == 422, f"raw_price={raw_price}: {resp.status_code} {resp.text}"
    conn = connect(save_env["pb"])
    try:
        cell = get_cell(conn, kind, key)
        assert cell is not None
        assert cell.state == "open"
    finally:
        conn.close()


@pytest.mark.parametrize("bad_price", [float("inf"), float("-inf"), float("nan"), 10_000_000.01])
def test_apply_catalog_price_direct_rejects_inf_nan_and_huge(
    save_env: dict[str, str],
    bad_price: float,
) -> None:
    from app.services.catalog_price_demand_service import CatalogPriceDemandError, apply_catalog_price
    from core.catalog_price_demand import cell_for_item, connect, open_cell, write_kind_price

    pile = cell_for_item(_unpriced_pile())
    assert pile is not None
    kind, key, label = pile
    conn = connect(save_env["pb"])
    try:
        open_cell(conn, product_kind=kind, cell_key=key, label=label, kp_id=4)
        conn.commit()
    finally:
        conn.close()

    with pytest.raises(CatalogPriceDemandError) as exc_info:
        apply_catalog_price(
            product_kind=kind,
            cell_key=key,
            price=bad_price,
            pb_db_path=save_env["pb"],
            plita_db_path=save_env["plita"],
        )
    assert exc_info.value.status_code == 422

    with pytest.raises(ValueError):
        write_kind_price(save_env["pb"], kind, {"mark": "С60.30-6", "concrete_grade": "B15"}, bad_price)


def test_concurrent_apply_catalog_price_serializes_without_divergence(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import threading
    from app.services.catalog_price_demand_service import CatalogPriceDemandError, apply_catalog_price
    from core.catalog_price_demand import cell_for_item, connect, get_cell

    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: None,
    )
    monkeypatch.setattr(
        "app.services.catalog_price_demand_service.sync_guid_queue_with_kp",
        lambda *_args, **_kwargs: None,
    )
    workflow, draft_id = _workflow_and_draft([_unpriced_pile()])
    saved = workflow.save_draft(draft_id, mode="archive")
    kp_id = int(saved["saved_offer"]["kp_id"])
    pile = cell_for_item(_unpriced_pile())
    assert pile is not None
    kind, key, _label = pile

    barrier = threading.Barrier(2)
    results: list[tuple[str, object]] = []
    lock = threading.Lock()

    def worker(price: float) -> None:
        barrier.wait()
        try:
            res = apply_catalog_price(
                product_kind=kind,
                cell_key=key,
                price=price,
                pb_db_path=save_env["pb"],
                plita_db_path=save_env["plita"],
            )
            with lock:
                results.append(("ok", (price, res)))
        except CatalogPriceDemandError as exc:
            with lock:
                results.append(("err", (price, exc.status_code, str(exc))))
        except Exception as exc:  # pragma: no cover - diagnostic for race failure
            with lock:
                results.append(("boom", (price, type(exc).__name__, str(exc))))

    t1 = threading.Thread(target=worker, args=(5000.0,))
    t2 = threading.Thread(target=worker, args=(7000.0,))
    t1.start()
    t2.start()
    t1.join(timeout=15)
    t2.join(timeout=15)

    ok_items = [item for tag, item in results if tag == "ok"]
    err_items = [item for tag, item in results if tag == "err"]
    boom_items = [item for tag, item in results if tag == "boom"]
    assert not boom_items, f"Unexpected exceptions: {boom_items}"
    assert len(ok_items) == 1, f"Expected 1 winner, got results={results}"
    assert len(err_items) == 1, f"Expected 1 conflict, got results={results}"
    winner_price = ok_items[0][0]
    assert err_items[0][1] == 409, f"Loser should get 409, got {err_items[0]}"

    conn = connect(save_env["pb"])
    try:
        cell = get_cell(conn, kind, key)
        assert cell is not None
        assert cell.state == "priced"
        assert cell.price == pytest.approx(winner_price)
        pile_row = conn.execute(
            "SELECT price FROM pile_prices WHERE mark = ? AND concrete_grade = ?",
            (cell.parts()["mark"], cell.parts()["concrete_grade"]),
        ).fetchone()
        assert pile_row is not None
        assert pile_row[0] == pytest.approx(winner_price)
    finally:
        conn.close()

    with sqlite3.connect(save_env["plita"]) as pconn:
        kp_price = pconn.execute(
            "SELECT unit_price FROM kp_piles WHERE kp_id = ?", (kp_id,)
        ).fetchone()
        kp_status = pconn.execute(
            "SELECT status FROM kp_meta WHERE kp_id = ?", (kp_id,)
        ).fetchone()
        assert kp_price is not None and kp_price[0] == pytest.approx(winner_price)
        assert kp_status is not None and kp_status[0] == "в архиве"


def test_apply_catalog_price_releases_claim_on_write_failure(
    save_env: dict[str, str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from app.services import catalog_price_demand_service as svc
    from core.catalog_price_demand import cell_for_item, connect, get_cell

    monkeypatch.setattr(
        "app.services.kp_guid_notify.notify_kp_guid_missing",
        lambda **_kwargs: None,
    )
    monkeypatch.setattr(
        "app.services.catalog_price_demand_service.sync_guid_queue_with_kp",
        lambda *_args, **_kwargs: None,
    )
    workflow, draft_id = _workflow_and_draft([_unpriced_pile()])
    workflow.save_draft(draft_id, mode="archive")
    pile = cell_for_item(_unpriced_pile())
    assert pile is not None
    kind, key, _label = pile

    real_write = svc.write_kind_price
    called = {"fail": True}

    def flaky_write(*args, **kwargs):
        if called["fail"]:
            called["fail"] = False
            raise RuntimeError("simulated disk error")
        return real_write(*args, **kwargs)

    monkeypatch.setattr(svc, "write_kind_price", flaky_write)

    with pytest.raises(RuntimeError, match="simulated disk error"):
        svc.apply_catalog_price(
            product_kind=kind,
            cell_key=key,
            price=5500.0,
            pb_db_path=save_env["pb"],
            plita_db_path=save_env["plita"],
        )

    conn = connect(save_env["pb"])
    try:
        cell = get_cell(conn, kind, key)
        assert cell is not None
        assert cell.state == "open"
    finally:
        conn.close()

    res = svc.apply_catalog_price(
        product_kind=kind,
        cell_key=key,
        price=5500.0,
        pb_db_path=save_env["pb"],
        plita_db_path=save_env["plita"],
    )
    assert res.state == "priced"
    assert res.price == pytest.approx(5500.0)
