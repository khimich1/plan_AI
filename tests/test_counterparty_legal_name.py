"""Legal-name shape checks and directory identifier lookup."""

from __future__ import annotations

from pathlib import Path

import pytest

from app.domain.counterparty_legal_name import (
    is_rejected_legal_name,
    stripped_name,
)
from app.repositories.counterparties_repository import CounterpartiesRepository
from tests.helpers import kp_db_fixtures as fx

_REJECTED_SHAPES = (
    "",
    "   ",
    "2926011099",
    "  2926011099  ",
    "００１２３",
    "00-00003532",
    "Б00000077",
    "БП0000193",
    "0Б-000001",
    "0В-000389",
    "0B-000001",
    "0V-000389",
    "TU-000014",
    "UZ-000028",
    "SU-000001",
    "УТ-00000001",
    "UT-00000001",
    "TEST-14c593bc94",
    "TEST-POOL-21",
)

_ACCEPTED_NAMES = (
    "АЗК212",
    "21 ВЕК ООО",
    "ДОРОЖНЫЙ АРСЕНАЛ ООО",
    "АВАНГАРД ООО",
)


@pytest.mark.parametrize("name", _REJECTED_SHAPES)
def test_shape_rejects_empty_inn_and_1c_code_forms(name: str) -> None:
    assert is_rejected_legal_name(name) is True


@pytest.mark.parametrize("name", _ACCEPTED_NAMES)
def test_shape_accepts_legal_names_with_few_digits(name: str) -> None:
    assert is_rejected_legal_name(name) is False


def test_lookup_rejects_existing_code_and_inn_case_insensitive(tmp_path: Path) -> None:
    db = fx.make_iso_db(tmp_path)
    CounterpartiesRepository(db_path=db).insert(
        code_1c="00-client",
        name="РОМАШКА ООО",
        inn="7701000001",
        is_client=True,
        source="import",
    )

    assert is_rejected_legal_name("00-CLIENT", db_path=db) is True
    assert is_rejected_legal_name("7701000001", db_path=db) is True
    assert is_rejected_legal_name("АЗК212", db_path=db) is False
    assert stripped_name("  АЗК212  ") == "АЗК212"
