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


def test_fbs_snapshot_counts_and_golden() -> None:
    snap = load_cost_norm_snapshot("fbs")
    assert snap.source_file == "01_fbs.xlsx"
    assert snap.grades == ("B7_5", "B20", "B22_5", "B25")
    assert len(snap.rows) == 56
    assert len({r.mark for r in snap.rows}) == 14
    assert any(w.code == "overhead_only_first_grade" for w in snap.warnings)

    golden = next(r for r in snap.rows if r.mark == "ФБС 9.3.6-Т" and r.concrete_grade == "B7_5")
    assert golden.volume_m3 == pytest.approx(0.146)
    by_art = {ln.article: ln for ln in golden.lines}
    assert by_art["lumber"].qty == pytest.approx(0.02)
    assert by_art["lumber"].unit == "m3"
    assert golden.excel_price == pytest.approx(1683.33, abs=0.01)


def test_march_snapshot_counts() -> None:
    snap = load_cost_norm_snapshot("march")
    assert snap.source_file == "02_lm_marches.xlsx"
    assert snap.grades == ("B15", "B20", "B22_5", "B25", "B30")
    assert len(snap.rows) == 35
    assert len({r.mark for r in snap.rows}) == 7
    assert any(w.code == "label_mismatch" for w in snap.warnings)

    golden = next(r for r in snap.rows if r.mark == "1ЛМ 27-11-14-4" and r.concrete_grade == "B15")
    assert golden.volume_m3 == pytest.approx(0.59)
    assert any(ln.article == "strip_40x5" for ln in golden.lines)
    assert golden.excel_price == pytest.approx(14146.28, abs=0.01)


def test_step_snapshot_counts() -> None:
    snap = load_cost_norm_snapshot("step")
    assert snap.source_file == "03_ls_steps.xlsx"
    assert snap.grades == ("B15",)
    assert len(snap.rows) == 42
    assert len({r.mark for r in snap.rows}) == 42

    golden = next(r for r in snap.rows if r.mark == "ЛС11")
    assert golden.volume_m3 == pytest.approx(0.046)
    assert golden.excel_price == pytest.approx(1424.55, abs=0.01)


def test_bridge_snapshot_counts() -> None:
    snap = load_cost_norm_snapshot("bridge_pile")
    assert snap.source_file == "04_svai_t_series.xlsx"
    assert snap.grades == ("B25", "B30")
    assert len(snap.rows) == 64
    assert sum(1 for r in snap.rows if r.concrete_grade == "B25") == 33
    assert sum(1 for r in snap.rows if r.concrete_grade == "B30") == 31

    golden = next(r for r in snap.rows if r.display_mark == "C8-35T1")
    assert golden.concrete_grade == "B25"
    assert golden.volume_m3 == pytest.approx(1.0)
    assert golden.excel_price == pytest.approx(35293.12, abs=0.01)

    mixed_rows = [r for r in snap.rows if "mixed_script" in r.anomalies]
    assert len(mixed_rows) >= 25


def test_all_snapshot_articles_exist_in_catalog_with_same_unit() -> None:
    for kind in ("pile", "fbs", "march", "step", "bridge_pile", "composite_pile"):
        snap = load_cost_norm_snapshot(kind)
        for row in snap.rows:
            for ln in row.lines:
                assert ln.article in ARTICLES_BY_CODE
                assert ln.unit == ARTICLES_BY_CODE[ln.article].unit


def test_composite_snapshot_counts() -> None:
    snap = load_cost_norm_snapshot("composite_pile")
    assert snap.source_file == "05_svai_sostavnye_vs.xlsx"
    assert snap.grades == ("B15", "B20", "B22_5", "B25", "B30")
    assert len(snap.rows) == 510
    assert len({r.mark for r in snap.rows}) == 101
    assert any(w.code == "label_mismatch" for w in snap.warnings)

    total_all = sum(
        len(load_cost_norm_snapshot(k).rows)
        for k in ("fbs", "march", "step", "bridge_pile", "composite_pile", "pile")
    )
    assert total_all == 2292


def test_composite_40x40_uses_volume_from_rashod_40() -> None:
    snap = load_cost_norm_snapshot("composite_pile")
    rows_40 = [r for r in snap.rows if r.section_cm == 40]
    rows_other = [r for r in snap.rows if r.section_cm in (30, 35)]

    assert len(rows_40) == 36 * 5
    for r in rows_40:
        assert "volume_mismatch" in r.anomalies
        assert r.excel_overhead_volume_m3 is not None
        assert r.excel_overhead_volume_m3 < r.volume_m3

    for r in rows_other:
        assert "volume_mismatch" not in r.anomalies
        assert r.excel_overhead_volume_m3 is None

    s60 = next(r for r in rows_40 if r.mark == "С 60.40-ВС.2" and r.concrete_grade == "B15")
    assert s60.volume_m3 == pytest.approx(0.94)
    assert s60.excel_overhead_volume_m3 == pytest.approx(0.72)


def test_composite_duplicate_nsv4_keeps_both_variants() -> None:
    snap = load_cost_norm_snapshot("composite_pile")
    dups_b15 = [
        r for r in snap.rows if r.mark == "С 120.40-НСв.4" and r.concrete_grade == "B15"
    ]
    assert len(dups_b15) == 2
    assert [r.occurrence for r in dups_b15] == [1, 2]
    assert all("duplicate_mark" in r.anomalies for r in dups_b15)

    lines1 = {ln.article: ln.qty for ln in dups_b15[0].lines}
    lines2 = {ln.article: ln.qty for ln in dups_b15[1].lines}
    assert lines1 != lines2
    # Первая строка: 77.132 кг (16 мм), вторая: 120.54 кг (20 мм)
    assert any(abs(q - 77.132) < 0.01 for q in lines1.values())
    assert any(abs(q - 120.54) < 0.01 for q in lines2.values())


def test_composite_golden_50_30_vs_1() -> None:
    snap = load_cost_norm_snapshot("composite_pile")
    row = next(r for r in snap.rows if r.mark == "С 50.30-ВС.1" and r.concrete_grade == "B15")
    assert row.section_cm == 30
    assert row.volume_m3 == pytest.approx(0.44)
    by_art = {ln.article: ln for ln in row.lines}
    assert by_art["clamp"].qty == pytest.approx(40.0)
    assert by_art["clamp"].unit == "pcs"
    assert by_art["lumber"].qty == pytest.approx(0.02)
    assert by_art["lumber"].unit == "m3"
    assert row.excel_price == pytest.approx(12743.54, abs=0.01)
