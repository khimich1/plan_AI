"""Тесты формата снимков норм и снимка цельных свай pile.json (P1-06)."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from core.cost_catalog import ARTICLES_BY_CODE
from core.cost_norm import load_cost_norm_snapshot, parse_cost_norm_snapshot

_LEGACY_PILE_NORM = Path(__file__).resolve().parents[1] / "core" / "pile_cost_norm.json"


def test_pile_snapshot_matches_legacy_norm() -> None:
    legacy = json.loads(_LEGACY_PILE_NORM.read_text(encoding="utf-8"))["rows"]
    snap = load_cost_norm_snapshot("pile")

    assert snap.schema_version == 1
    assert snap.group_kind == "pile"
    assert snap.source_file == "06_svai_celnye.xlsx"
    assert len(snap.rows) == len(legacy) == 1585

    for row, old in zip(snap.rows, legacy):
        assert row.display_mark == old["mark"]
        assert row.concrete_grade == old["concrete_grade"]
        assert row.volume_m3 == pytest.approx(old["volume_m3"])
        assert [(ln.article, ln.qty) for ln in row.lines] == [
            (ln["article"], ln["kg"]) for ln in old["lines"]
        ]
        for ln in row.lines:
            assert ln.unit == ARTICLES_BY_CODE[ln.article].unit


def test_pile_50cm_marks_have_section_50() -> None:
    snap = load_cost_norm_snapshot("pile")
    found = {}
    for row in snap.rows:
        if row.display_mark in ("С5.50-ТАIII-1", "С7.50-ТАIII-1"):
            assert row.section_cm == 50
            assert row.surcharge_applies is True
            found.setdefault(row.display_mark, 0)
            found[row.display_mark] += 1
    assert found == {"С5.50-ТАIII-1": 5, "С7.50-ТАIII-1": 5}


def test_pile_small_sections_have_no_surcharge() -> None:
    snap = load_cost_norm_snapshot("pile")
    small = [r for r in snap.rows if r.section_cm in (15, 20)]
    large = [r for r in snap.rows if r.section_cm not in (15, 20)]
    assert len(small) == 55
    assert all(not r.surcharge_applies for r in small)
    assert len(large) == 1530
    assert all(r.surcharge_applies for r in large)


def test_pile_additive_overrides_kept() -> None:
    snap = load_cost_norm_snapshot("pile")
    with_add = [r for r in snap.rows if r.additive_kg is not None]
    assert len(with_add) == 40
    assert len({r.display_mark for r in with_add}) == 8


def test_snapshot_loader_rejects_unknown_article() -> None:
    bad = {
        "schema_version": 1,
        "group_kind": "pile",
        "source_file": "06_svai_celnye.xlsx",
        "source_sha256": "",
        "grades": ["B15"],
        "rows": [
            {
                "mark": "С60.30-6",
                "display_mark": "С60.30-6",
                "occurrence": 1,
                "concrete_grade": "B15",
                "section_cm": 30,
                "volume_m3": 0.54,
                "excel_overhead_volume_m3": None,
                "lines": [{"article": "no_such_metal", "qty": 10.0, "unit": "kg"}],
                "additive_kg": None,
                "surcharge_applies": True,
                "excel_price": None,
                "anomalies": [],
            }
        ],
        "warnings": [],
    }
    with pytest.raises(ValueError, match="неизвестн"):
        parse_cost_norm_snapshot(bad)

    bad_unit = json.loads(json.dumps(bad))
    bad_unit["rows"][0]["lines"] = [{"article": "clamp", "qty": 40.0, "unit": "kg"}]
    with pytest.raises(ValueError, match="единиц"):
        parse_cost_norm_snapshot(bad_unit)
