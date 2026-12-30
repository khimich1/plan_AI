"""Тесты единого каталога статей сырья для 6 групп себестоимости (P1-01)."""

from __future__ import annotations

import re

from core.cost_catalog import (
    ARTICLES,
    ARTICLES_BY_CODE,
    COST_GROUPS,
    GROUP_SOURCE_FILES,
    VALID_CATEGORIES,
    VALID_UNITS,
    ArticleDef,
)
from core.pile_cost_inputs import _DEFAULT_ARTICLE_PRICES
from core.price_validation import validate_unit_price

_SNAKE_CASE = re.compile(r"^[a-z][a-z0-9_]*$")


def test_catalog_has_48_articles_with_units() -> None:
    assert len(ARTICLES) == 48
    assert len(ARTICLES_BY_CODE) == 48

    pcs_codes = {"clamp", "embed_mn4", "embed_mn5", "embed_mn6", "embed_mn7", "embed_mn8"}
    m3_codes = {"lumber"}

    for item in ARTICLES:
        assert isinstance(item, ArticleDef)
        assert item.category in VALID_CATEGORIES
        assert item.unit in VALID_UNITS
        assert item.display_name.strip() != ""
        assert item.price_date == "2026-12-29"
        if item.code in pcs_codes:
            assert item.unit == "pcs", f"{item.code} must be pcs"
        elif item.code in m3_codes:
            assert item.unit == "m3", f"{item.code} must be m3"
        else:
            assert item.unit == "kg", f"{item.code} must be kg"


def test_catalog_contains_all_pile_default_articles() -> None:
    assert len(_DEFAULT_ARTICLE_PRICES) == 29
    for code, expected_price in _DEFAULT_ARTICLE_PRICES.items():
        assert code in ARTICLES_BY_CODE, f"missing pile default article {code}"
        assert ARTICLES_BY_CODE[code].default_price == expected_price


def test_catalog_prices_are_valid() -> None:
    for item in ARTICLES:
        validated = validate_unit_price(item.default_price, label=item.code)
        assert validated == item.default_price


def test_catalog_codes_are_unique_and_snake_case() -> None:
    codes = [item.code for item in ARTICLES]
    assert len(codes) == len(set(codes))
    for code in codes:
        assert _SNAKE_CASE.fullmatch(code), f"bad code: {code}"


def test_cost_groups_and_source_files() -> None:
    assert COST_GROUPS == (
        "fbs",
        "march",
        "step",
        "bridge_pile",
        "composite_pile",
        "pile",
    )
    assert set(GROUP_SOURCE_FILES) == set(COST_GROUPS)
    for fname in GROUP_SOURCE_FILES.values():
        assert fname.endswith(".xlsx")
