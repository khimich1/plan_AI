"""GPN .xlsx import: parser, preview, commit bindings, and the two new endpoints.

Uses a temporary sqlite file only. October workbooks under ``ГСМ/октябрь`` are
read as fixtures and are not imported into the live database.
"""

from __future__ import annotations

import json
import sqlite3
from datetime import date, datetime, time
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest
from pydantic import ValidationError

from app.core.settings import get_settings
from app.main import create_app
from app.repositories.gsm_repository import GsmRepository
from app.schemas.gsm import FileImportReport, ImportPreviewReport
from app.services.gsm_transaction_service import GsmTransactionError, GsmTransactionService
from core import kp_db_schema
from core.gsm.gpn_report import GpnParseError, parse_gpn_xlsx
from tests.helpers.auth_fixtures import patch_auth_users
from tests.helpers.csrf import CsrfAwareTestClient
from tests.helpers.production_api_fixtures import VALID_APP_SECRET_KEY, session_cookie

PROJECT_ROOT = Path(__file__).resolve().parents[1]
OCTOBER = PROJECT_ROOT / "ГСМ" / "октябрь"

FILE_0919 = "Report_гпн окт 0919.xlsx"
FILE_0927 = "Report_гпн окт 0927.xlsx"
FILE_0935 = "Report_гпн окт 0935.xlsx"
FILE_0943 = "Report_гпн окт 0943.xlsx"
FILE_4263 = "transactions окт 4263.xls"
FILE_4266 = "transactions окт 4266.xls"
FILE_4269 = "transactions окт 4269.xls"
FILE_4271 = "transactions окт 4271.xls"

CARD_0919 = "7005830027170919"
CARD_0927 = "7005830027170927"
CARD_0935 = "7005830027170935"
CARD_0943 = "7005830027170943"

PREVIEW_API = "/api/v1/gsm/transactions/import/preview"
COMMIT_API = "/api/v1/gsm/transactions/import/commit"
XLSX_MEDIA = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

GPN_HEADER = [
    "Номер карты",
    "Дата транзакции",
    "Время транзакции",
    "Тип транзакции",
    "Товар",
    "Количество",
    "Единица измерения",
    "Сумма к оплате",
    "Адрес АЗС",
    "Принадлежность АЗС",
    "Координаты",
    "Город АЗС",
]

TEST_USERS = [
    {
        "id": 5,
        "username": "accountant_user",
        "role": "accountant",
        "manager_id": None,
        "is_active": 1,
        "session_version": 0,
        "created_at": "2026-01-01 00:00:00",
    },
    {
        "id": 3,
        "username": "manager_a",
        "role": "manager",
        "manager_id": None,
        "is_active": 1,
        "session_version": 0,
        "created_at": "2026-01-01 00:00:00",
    },
]

# File totals from the objective table. 4263 and 4271 include one wash with qty 1,
# which the journal stores as NULL liters, so fuel in gsm_transaction is 1.00 less.
FILE_LITERS = {
    FILE_4263: 108.07,
    FILE_4271: 285.96,
    FILE_4266: 90.42,
    FILE_4269: 311.48,
    FILE_0919: 203.35,
    FILE_0927: 175.89,
    FILE_0935: 36.08,
    FILE_0943: 21.15,
}
JOURNAL_FUEL = {
    "3005454263": 107.07,
    "3005454271": 284.96,
    "3005454266": 90.42,
    "3005454269": 311.48,
    CARD_0919: 203.35,
    CARD_0927: 175.89,
    CARD_0935: 36.08,
    CARD_0943: 21.15,
}


def _fresh_db(tmp_path: Path, name: str = "gsm_gpn.db") -> str:
    db_path = str(tmp_path / name)
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(db_path)
    return db_path


def _count(db_path: str, table: str) -> int:
    with sqlite3.connect(db_path) as conn:
        row = conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()
    return int(row[0])


def _counts(db_path: str) -> dict[str, int]:
    return {
        table: _count(db_path, table)
        for table in (
            "gsm_fuel_card",
            "gsm_transaction",
            "gsm_station",
            "gsm_import_batch",
        )
    }


def _oct(name: str) -> tuple[str, bytes]:
    path = OCTOBER / name
    return path.name, path.read_bytes()


def _xlsx(rows: list[list[object]], *, header: bool = True) -> bytes:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    if header:
        sheet.append(GPN_HEADER)
    for row in rows:
        sheet.append(row)
    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _gpn_row(
    card: object,
    when: object,
    *,
    product: str = "Аи-95",
    qty: float = 10,
    amount: float = 100,
    address: str = "Адрес 1",
    brand: str = "Газпромнефть",
    coords: object = "57.1,39.2",
    tx_type: str = "Покупка",
    time_cell: object | None = None,
) -> list[object]:
    return [
        card,
        when,
        when if time_cell is None else time_cell,
        tx_type,
        product,
        qty,
        "Литры",
        amount,
        address,
        brand,
        coords,
        "Ярославль",
    ]


def _vehicle(repo: GsmRepository, name: str, plate: str) -> int:
    driver_id = repo.create_driver(full_name=name, license_number=f"lic-{plate}")
    return repo.create_vehicle(
        name=name,
        plate_number=plate,
        tank_volume_liters=70,
        norm_summer=10,
        norm_winter=12,
        primary_driver_id=driver_id,
    )


def _fuel_by_card(db_path: str) -> dict[str, float]:
    with sqlite3.connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT c.card_number, SUM(t.qty_liters)
            FROM gsm_transaction t
            JOIN gsm_fuel_card c ON c.id = t.card_id
            WHERE t.service_type = 'fuel'
            GROUP BY c.card_number
            """
        ).fetchall()
    return {str(row[0]): float(row[1]) for row in rows}


@pytest.fixture()
def db_path(tmp_path: Path) -> str:
    return _fresh_db(tmp_path)


@pytest.fixture()
def repo(db_path: str) -> GsmRepository:
    return GsmRepository(db_path=db_path)


@pytest.fixture()
def service(repo: GsmRepository) -> GsmTransactionService:
    return GsmTransactionService(repo=repo)


@pytest.fixture()
def api_client(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> tuple[CsrfAwareTestClient, str]:
    db = tmp_path / "plita.db"
    monkeypatch.setenv("APP_SECRET_KEY", VALID_APP_SECRET_KEY)
    monkeypatch.setenv("PLITA_DB_PATH", str(db))
    monkeypatch.setenv("PB_DB_PATH", str(db))
    get_settings.cache_clear()
    kp_db_schema._schema_ready.clear()
    kp_db_schema.ensure_schema(str(db))
    patch_auth_users(monkeypatch, TEST_USERS)
    return CsrfAwareTestClient(create_app()), str(db)


# ---------------------------------------------------------------------------
# Schemas
# ---------------------------------------------------------------------------


def test_schema_old_import_report_without_ok_still_validates() -> None:
    report = FileImportReport.model_validate(
        {
            "filename": "a.xls",
            "rows_total": 1,
            "rows_inserted": 1,
            "rows_duplicate": 0,
            "sum_liters": 10,
            "sum_amount": 100,
        }
    )
    assert report.ok is True
    assert report.error is None


def test_schema_preview_spec_sample_and_rejects_extra() -> None:
    payload = {
        "files": [
            {
                "filename": "Report_гпн окт 0935.xlsx",
                "ok": True,
                "error": None,
                "rows_total": 4,
                "sum_liters": 36.08,
                "sum_amount": 2485.19,
                "footer_liters": 36.08,
                "footer_amount": 2485.19,
                "warnings": [],
                "cards": [
                    {
                        "card_number": "7005830027170935",
                        "tx_count": 4,
                        "liters": 36.08,
                        "amount": 2485.19,
                        "known": False,
                        "vehicle_id": None,
                        "archived": False,
                    }
                ],
            }
        ]
    }
    parsed = ImportPreviewReport.model_validate(payload)
    assert parsed.files[0].cards[0].card_number == CARD_0935
    broken = dict(payload["files"][0])
    broken["extra"] = 1
    with pytest.raises(ValidationError):
        ImportPreviewReport.model_validate({"files": [broken]})


# ---------------------------------------------------------------------------
# Parser
# ---------------------------------------------------------------------------


def test_parse_0935_keeps_storno_rows_and_payable_amount() -> None:
    parsed = parse_gpn_xlsx(_oct(FILE_0935)[1], filename=FILE_0935)
    assert len(parsed.rows) == 4
    assert parsed.rows[0].card_number == CARD_0935
    assert parsed.sum_liters == pytest.approx(36.08)
    assert parsed.sum_amount == pytest.approx(2485.19)
    assert parsed.footer_amount == pytest.approx(2485.19)
    assert parsed.warnings == ()
    oct26 = [row for row in parsed.rows if row.ts.date() == date(2026, 10, 26)]
    assert [row.qty_liters for row in oct26] == pytest.approx([20.66, -20.66, 20.66])
    assert sum(row.qty_liters or 0 for row in oct26) == pytest.approx(20.66)
    storno = parsed.rows[1]
    assert storno.service_type == "fuel"
    assert storno.qty_liters == pytest.approx(-20.66)
    assert storno.amount == pytest.approx(-1423.06)
    assert parsed.rows[0].amount == pytest.approx(1423.06)
    assert parsed.rows[0].ts == datetime(2026, 10, 26, 9, 55, 47)
    assert parsed.rows[0].raw_address.startswith("Ярославская область")
    assert parsed.rows[0].brand == "Газпромнефть"
    assert parsed.rows[0].lat == pytest.approx(57.54064)
    assert parsed.rows[0].lon == pytest.approx(39.993492)


def test_parse_0927_locks_card_text_and_liters() -> None:
    parsed = parse_gpn_xlsx(_oct(FILE_0927)[1], filename=FILE_0927)
    assert len(parsed.rows) == 5
    assert {row.card_number for row in parsed.rows} == {CARD_0927}
    assert parsed.rows[0].card_number == CARD_0927
    assert parsed.sum_liters == pytest.approx(175.89)
    assert parsed.sum_amount == pytest.approx(13284.91)
    assert parsed.warnings == ()


def test_parse_whole_numeric_card_and_skips_fraction() -> None:
    content = _xlsx(
        [
            _gpn_row(1234567890, datetime(2026, 10, 1, 8, 0, 0), qty=5, amount=50),
            _gpn_row(100.0, datetime(2026, 10, 1, 8, 5, 0), qty=2, amount=20),
            _gpn_row(10.5, datetime(2026, 10, 1, 8, 10, 0), qty=1, amount=10),
        ]
    )
    parsed = parse_gpn_xlsx(content, filename="numeric.xlsx")
    assert [row.card_number for row in parsed.rows] == ["1234567890", "100"]
    assert any("не целое" in warning for warning in parsed.warnings)


def test_parse_bad_coordinates_keep_the_row() -> None:
    content = _xlsx(
        [_gpn_row("42", datetime(2026, 10, 3, 12, 0, 0), coords="не пара")]
    )
    parsed = parse_gpn_xlsx(content, filename="coords.xlsx")
    assert len(parsed.rows) == 1
    assert parsed.rows[0].lat is None
    assert parsed.rows[0].lon is None
    assert parsed.rows[0].qty_liters == pytest.approx(10)
    assert any("координат" in warning for warning in parsed.warnings)


def test_parse_time_column_fills_only_a_dateless_clock() -> None:
    content = _xlsx(
        [
            _gpn_row("42", date(2026, 10, 1), time_cell=time(8, 30, 0)),
            _gpn_row(
                "42",
                datetime(2026, 10, 2, 10, 15, 0),
                time_cell=datetime(2026, 10, 2, 23, 0, 0),
            ),
        ]
    )
    parsed = parse_gpn_xlsx(content, filename="clock.xlsx")
    assert parsed.rows[0].ts == datetime(2026, 10, 1, 8, 30, 0)
    assert parsed.rows[1].ts == datetime(2026, 10, 2, 10, 15, 0)


def test_parse_footer_mismatch_warns_and_keeps_rows() -> None:
    content = _xlsx(
        [
            _gpn_row("42", datetime(2026, 10, 1, 8, 0, 0), qty=10, amount=100),
            ["Итого:", None, None, None, None, 999, None, 1, None, None, None, None],
        ]
    )
    parsed = parse_gpn_xlsx(content, filename="footer.xlsx")
    assert len(parsed.rows) == 1
    assert any("≠" in warning for warning in parsed.warnings)


def test_parse_storno_product_stays_fuel() -> None:
    content = _xlsx(
        [
            _gpn_row(
                "42",
                datetime(2026, 10, 5, 9, 0, 0),
                product="Аи-95",
                qty=-3.5,
                amount=-200,
                tx_type="Сторнирование",
            )
        ]
    )
    parsed = parse_gpn_xlsx(content, filename="storno.xlsx")
    assert parsed.rows[0].service_type == "fuel"
    assert parsed.rows[0].qty_liters == pytest.approx(-3.5)


def test_parse_wash_product() -> None:
    content = _xlsx(
        [
            _gpn_row(
                "42",
                datetime(2026, 10, 4, 11, 0, 0),
                product="Мойка",
                qty=1,
                amount=400,
            )
        ]
    )
    parsed = parse_gpn_xlsx(content, filename="wash.xlsx")
    assert parsed.rows[0].service_type == "wash"
    assert parsed.rows[0].fuel_grade is None


def test_parse_missing_header_and_unreadable_bytes_raise() -> None:
    with pytest.raises(GpnParseError):
        parse_gpn_xlsx(_xlsx([["привет"]], header=False), filename="no-header.xlsx")
    with pytest.raises(GpnParseError):
        parse_gpn_xlsx(b"not-a-workbook", filename="broken.xlsx")


# ---------------------------------------------------------------------------
# Preview
# ---------------------------------------------------------------------------


def test_preview_october_new_cards_writes_nothing(
    service: GsmTransactionService,
    db_path: str,
) -> None:
    before = _counts(db_path)
    preview = service.preview_files(
        [_oct(name) for name in (FILE_0919, FILE_0927, FILE_0935, FILE_0943)]
    )
    assert _counts(db_path) == before
    cards = [card for file in preview.files for card in file.cards]
    assert {card.card_number for card in cards} == {CARD_0919, CARD_0927, CARD_0935, CARD_0943}
    assert all(file.ok and file.error is None for file in preview.files)
    assert all(card.known is False and card.vehicle_id is None for card in cards)
    by_name = {file.filename: file for file in preview.files}
    assert by_name[FILE_0935].sum_liters == pytest.approx(36.08)
    assert by_name[FILE_0935].cards[0].liters == pytest.approx(36.08)
    assert by_name[FILE_0935].cards[0].tx_count == 4


def test_preview_known_card_includes_archived_vehicle(
    service: GsmTransactionService,
    repo: GsmRepository,
    db_path: str,
) -> None:
    vehicle_id = _vehicle(repo, "Тугела 952", "А952АА76")
    card_id = repo.create_card(
        card_number=CARD_0927,
        vehicle_id=vehicle_id,
        assigned_at="2025-01-01",
    )
    repo.archive_card(card_id)
    before = _counts(db_path)
    preview = service.preview_files([_oct(FILE_0927)])
    assert _counts(db_path) == before
    card = preview.files[0].cards[0]
    assert card.known is True
    assert card.archived is True
    assert card.vehicle_id == vehicle_id
    assert card.card_number == CARD_0927


def test_preview_bad_file_does_not_drop_sibling(
    service: GsmTransactionService,
) -> None:
    preview = service.preview_files(
        [
            ("broken.xlsx", b"this is not a workbook"),
            _oct(FILE_0935),
        ]
    )
    assert preview.files[0].ok is False
    assert preview.files[0].error
    assert preview.files[0].cards == []
    assert preview.files[1].ok is True
    assert preview.files[1].rows_total == 4
    assert preview.files[1].cards[0].card_number == CARD_0935


def test_preview_fractional_card_is_not_a_failed_file(
    service: GsmTransactionService,
) -> None:
    content = _xlsx(
        [
            _gpn_row(1234567890, datetime(2026, 10, 1, 8, 0, 0)),
            _gpn_row(10.5, datetime(2026, 10, 1, 9, 0, 0)),
        ]
    )
    preview = service.preview_files([("numeric.xlsx", content)])
    assert preview.files[0].ok is True
    assert preview.files[0].error is None
    assert [card.card_number for card in preview.files[0].cards] == ["1234567890"]
    assert any("не целое" in warning for warning in preview.files[0].warnings)


# ---------------------------------------------------------------------------
# Commit
# ---------------------------------------------------------------------------


def test_commit_without_gpn_key_writes_nothing_even_with_xls(
    service: GsmTransactionService,
    db_path: str,
) -> None:
    before = _counts(db_path)
    with pytest.raises(GsmTransactionError) as caught:
        service.commit_files([_oct(FILE_4263), _oct(FILE_0935)], {})
    assert caught.value.code == "gsm_card_binding_required"
    assert _counts(db_path) == before


def test_commit_unknown_vehicle_writes_nothing(
    service: GsmTransactionService,
    db_path: str,
) -> None:
    before = _counts(db_path)
    with pytest.raises(GsmTransactionError) as caught:
        service.commit_files([_oct(FILE_0935)], {CARD_0935: 99999})
    assert caught.value.code == "gsm_vehicle_not_found"
    assert _counts(db_path) == before


def test_commit_null_binding_creates_unbound_card(
    service: GsmTransactionService,
    repo: GsmRepository,
) -> None:
    report = service.commit_files([_oct(FILE_0935)], {CARD_0935: None})
    assert report.rows_inserted == 4
    card = repo.get_card_by_number(CARD_0935)
    assert card is not None
    assert card["vehicle_id"] is None
    assert CARD_0935 in report.files[0].unmatched_cards


def test_commit_old_xls_without_key_stays_unmatched(
    service: GsmTransactionService,
    repo: GsmRepository,
) -> None:
    report = service.commit_files([_oct(FILE_4263)], {})
    assert report.files[0].ok is True
    assert report.rows_inserted > 0
    assert "3005454263" in report.files[0].unmatched_cards
    card = repo.get_card_by_number("3005454263")
    assert card is not None
    assert card["vehicle_id"] is None


def test_commit_old_xls_uses_binding_when_present(
    service: GsmTransactionService,
    repo: GsmRepository,
) -> None:
    vehicle_id = _vehicle(repo, "Монджаро", "А263АА76")
    report = service.commit_files([_oct(FILE_4263)], {"3005454263": vehicle_id})
    assert report.files[0].unmatched_cards == []
    card = repo.get_card_by_number("3005454263")
    assert card is not None
    assert card["vehicle_id"] == vehicle_id


def test_commit_known_card_ignores_bindings(
    service: GsmTransactionService,
    repo: GsmRepository,
) -> None:
    vehicle_id = _vehicle(repo, "Палисад", "А927АА76")
    other_id = _vehicle(repo, "Чужая", "А000АА76")
    repo.create_card(card_number=CARD_0927, vehicle_id=vehicle_id, assigned_at="2025-01-01")
    before = repo.get_card_by_number(CARD_0927)
    report = service.commit_files([_oct(FILE_0927)], {CARD_0927: other_id})
    assert report.rows_inserted == 5
    card = repo.get_card_by_number(CARD_0927)
    assert card is not None
    assert card["vehicle_id"] == vehicle_id
    assert card["archived_at"] == before["archived_at"]
    again = service.commit_files([_oct(FILE_0927)], {CARD_0927: 99999})
    assert again.rows_inserted == 0
    assert again.rows_duplicate == 5
    assert repo.get_card_by_number(CARD_0927)["vehicle_id"] == vehicle_id


def test_commit_does_not_call_resolve_card(
    service: GsmTransactionService,
    repo: GsmRepository,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def _boom(*_args: object, **_kwargs: object) -> tuple[int, bool]:
        raise AssertionError("_resolve_card must not create GPN cards")

    monkeypatch.setattr(service, "_resolve_card", _boom)
    vehicle_id = _vehicle(repo, "Палисад", "А919АА76")
    report = service.commit_files([_oct(FILE_0919)], {CARD_0919: vehicle_id})
    assert report.rows_inserted > 0
    assert repo.get_card_by_number(CARD_0919)["vehicle_id"] == vehicle_id


def test_commit_wash_persists_null_liters(
    service: GsmTransactionService,
    db_path: str,
) -> None:
    content = _xlsx(
        [
            _gpn_row(
                "42",
                datetime(2026, 10, 4, 11, 0, 0),
                product="Мойка",
                qty=1,
                amount=400,
            )
        ]
    )
    service.commit_files([("wash.xlsx", content)], {"42": None})
    with sqlite3.connect(db_path) as conn:
        row = conn.execute(
            "SELECT service_type, qty_liters FROM gsm_transaction"
        ).fetchone()
    assert row == ("wash", None)


def test_commit_bad_sibling_still_writes_good_file(
    service: GsmTransactionService,
    repo: GsmRepository,
    db_path: str,
) -> None:
    report = service.commit_files(
        [("broken.xlsx", b"this is not a workbook"), _oct(FILE_0935)],
        {CARD_0935: None},
    )
    by_name = {file.filename: file for file in report.files}
    assert by_name["broken.xlsx"].ok is False
    assert by_name["broken.xlsx"].error
    assert by_name[FILE_0935].ok is True
    assert by_name[FILE_0935].rows_inserted == 4
    assert _count(db_path, "gsm_transaction") == 4
    assert repo.get_card_by_number(CARD_0935) is not None


def test_commit_empty_station_gets_gpn_coords_filled_pair_does_not(
    service: GsmTransactionService,
    repo: GsmRepository,
) -> None:
    parsed = parse_gpn_xlsx(_oct(FILE_0935)[1], filename=FILE_0935)
    row = parsed.rows[0]
    service.commit_files([_oct(FILE_0935)], {CARD_0935: None})
    station = repo.get_station_by_address(row.raw_address)
    assert station is not None
    assert station["lat"] == pytest.approx(row.lat)
    assert station["lon"] == pytest.approx(row.lon)
    assert station["geocode_source"] == "gpn"

    kept = repo.create_station(
        address="уже с парой",
        lat=1.0,
        lon=2.0,
        geocode_source="manual",
    )
    repo.update_station(station["id"], lat=1.0, lon=2.0, geocode_source="manual")
    service.commit_files([_oct(FILE_0935)], {CARD_0935: None})
    again = repo.get_station(station["id"])
    assert again["lat"] == pytest.approx(1.0)
    assert again["lon"] == pytest.approx(2.0)
    assert again["geocode_source"] == "manual"
    untouched = repo.get_station(kept)
    assert untouched["geocode_source"] == "manual"


def test_commit_october_liters_and_repeat_does_not_move_cards(
    service: GsmTransactionService,
    repo: GsmRepository,
    db_path: str,
) -> None:
    old_vehicles: dict[str, int] = {}
    for number, name in (
        ("3005454263", "Монджаро"),
        ("3005454271", "Палисад"),
        ("3005454266", "Тугела 848"),
        ("3005454269", "Тугела 952"),
    ):
        vehicle_id = _vehicle(repo, name, number[-4:])
        repo.create_card(card_number=number, vehicle_id=vehicle_id, assigned_at="2025-01-01")
        old_vehicles[number] = vehicle_id
    vehicle_0919 = _vehicle(repo, "Новая 0919", "А919АА76")
    vehicle_0927 = _vehicle(repo, "Новая 0927", "А927АА76")
    bindings = {
        CARD_0919: vehicle_0919,
        CARD_0927: vehicle_0927,
        CARD_0935: None,
        CARD_0943: None,
        "3005454269": 99999,
    }
    payload = [
        _oct(name)
        for name in (
            FILE_4263,
            FILE_4266,
            FILE_4269,
            FILE_4271,
            FILE_0919,
            FILE_0927,
            FILE_0935,
            FILE_0943,
        )
    ]
    report = service.commit_files(payload, bindings)
    assert all(file.ok for file in report.files)
    by_name = {file.filename: file for file in report.files}
    for filename, liters in FILE_LITERS.items():
        assert by_name[filename].sum_liters == pytest.approx(liters, abs=0.01)

    fuels = _fuel_by_card(db_path)
    for number, liters in JOURNAL_FUEL.items():
        assert fuels[number] == pytest.approx(liters, abs=0.01)

    with sqlite3.connect(db_path) as conn:
        rows = conn.execute(
            """
            SELECT t.ts, t.qty_liters, t.service_type
            FROM gsm_transaction t
            JOIN gsm_fuel_card c ON c.id = t.card_id
            WHERE c.card_number = ?
            ORDER BY t.ts, t.id
            """,
            (CARD_0935,),
        ).fetchall()
    assert len(rows) == 4
    assert [row[2] for row in rows] == ["fuel", "fuel", "fuel", "fuel"]
    oct26 = [row[1] for row in rows if str(row[0]).startswith("2026-10-26")]
    assert oct26 == pytest.approx([20.66, -20.66, 20.66])
    assert sum(oct26) == pytest.approx(20.66)
    assert sum(row[1] for row in rows) == pytest.approx(36.08)

    card_0927 = repo.get_card_by_number(CARD_0927)
    assert card_0927 is not None
    assert card_0927["card_number"] == CARD_0927
    assert card_0927["vehicle_id"] == vehicle_0927
    parsed_0927 = parse_gpn_xlsx(_oct(FILE_0927)[1], filename=FILE_0927)
    assert card_0927["assigned_at"] == min(row.ts for row in parsed_0927.rows).date().isoformat()
    assert len(parsed_0927.rows) == 5
    assert repo.get_card_by_number("3005454269")["vehicle_id"] == old_vehicles["3005454269"]
    assert repo.get_card_by_number(CARD_0935)["vehicle_id"] is None
    assert repo.get_card_by_number(CARD_0919)["vehicle_id"] == vehicle_0919

    inserted = report.rows_inserted
    again = service.commit_files(payload, bindings)
    assert again.rows_inserted == 0
    assert again.rows_duplicate == inserted
    assert _count(db_path, "gsm_transaction") == inserted
    assert repo.get_card_by_number("3005454269")["vehicle_id"] == old_vehicles["3005454269"]
    assert repo.get_card_by_number(CARD_0927)["vehicle_id"] == vehicle_0927
    assert repo.get_card_by_number(CARD_0935)["vehicle_id"] is None


# ---------------------------------------------------------------------------
# HTTP
# ---------------------------------------------------------------------------


def test_preview_and_commit_require_accounting(
    api_client: tuple[CsrfAwareTestClient, str],
) -> None:
    client, db_path = api_client
    repo = GsmRepository(db_path=db_path)
    vehicle_id = _vehicle(repo, "Палисад", "А935АА76")
    filename, content = _oct(FILE_0935)
    upload = ("files", (filename, content, XLSX_MEDIA))
    manager = session_cookie(3, "manager", "manager_a")
    forbidden = client.post(PREVIEW_API, files=[upload], cookies=manager)
    assert forbidden.status_code == 403
    forbidden_commit = client.post(
        COMMIT_API,
        files=[upload],
        data={"bindings": json.dumps({CARD_0935: vehicle_id})},
        cookies=manager,
    )
    assert forbidden_commit.status_code == 403

    accountant = session_cookie(5, "accountant", "accountant_user")
    preview = client.post(PREVIEW_API, files=[upload], cookies=accountant)
    assert preview.status_code == 200, preview.text
    body = preview.json()
    assert body["files"][0]["ok"] is True
    assert body["files"][0]["cards"][0]["card_number"] == CARD_0935
    assert body["files"][0]["cards"][0]["known"] is False
    assert body["files"][0]["sum_liters"] == pytest.approx(36.08)

    missing = client.post(COMMIT_API, files=[upload], cookies=accountant)
    assert missing.status_code == 422
    assert missing.json()["detail"]["code"] == "gsm_card_binding_required"
    assert _count(db_path, "gsm_transaction") == 0
    assert _count(db_path, "gsm_fuel_card") == 0

    committed = client.post(
        COMMIT_API,
        files=[upload],
        data={"bindings": json.dumps({CARD_0935: vehicle_id})},
        cookies=accountant,
    )
    assert committed.status_code == 200, committed.text
    assert committed.json()["rows_inserted"] == 4
    card = repo.get_card_by_number(CARD_0935)
    assert card is not None
    assert card["vehicle_id"] == vehicle_id
