"""Замер: факт дорожек минус ceil(сумма метров / 101) по окнам.

Синтетический кэш. Боевой ``data/kz_tracks_cache.json`` только читается.
"""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

import pytest

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SCRIPT_PATH = PROJECT_ROOT / "scripts" / "validate_estimate_vs_tracks.py"
CACHE_PATH = PROJECT_ROOT / "data" / "kz_tracks_cache.json"
BUCKETS = PROJECT_ROOT / "core" / "production" / "promise_buckets.py"

BATCH_SIZES = (5, 10, 21, 30, 60)


def _load_script():
    spec = importlib.util.spec_from_file_location(
        "validate_estimate_vs_tracks", SCRIPT_PATH
    )
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def _records() -> list[dict]:
    """Пять дорожек с длиной и одна без: неделя, месяц и пачка 5 считаются."""
    rows = [
        {"date": "2026-01-05", "total_len": 101.0, "plates": []},
        {"date": "2026-01-06", "total_len": 101.0, "plates": []},
        {"date": "2026-01-07", "total_len": 101.0, "plates": []},
        {"date": "2026-01-08", "total_len": None, "plates": []},
        {"date": "2026-01-12", "total_len": 40.0, "plates": []},
        {"date": "2026-01-12", "total_len": 40.0, "plates": []},
    ]
    return rows


def test_script_module_exposes_window_analysis() -> None:
    module = _load_script()
    assert hasattr(module, "analyze_records")
    assert hasattr(module, "render_report")


def test_windows_exclude_null_length_with_a_note() -> None:
    module = _load_script()
    report = module.analyze_records(_records())

    assert report.total_records == 6
    assert report.excluded_null_len == 1
    assert report.included == 5
    assert "total_len" in report.null_note
    assert "1" in report.null_note

    week_keys = {row.key for row in report.weeks}
    assert "2026-01-05" in week_keys
    assert "2026-01-12" in week_keys
    first = next(row for row in report.weeks if row.key == "2026-01-05")
    assert first.fact == 3
    assert first.estimate == 3
    assert first.delta == 0
    second = next(row for row in report.weeks if row.key == "2026-01-12")
    assert second.fact == 2
    assert second.estimate == 1
    assert second.delta == 1

    january = next(row for row in report.months if row.key == "2026-01")
    assert january.fact == 5
    assert january.estimate == 4
    assert january.delta == 1

    assert set(report.batches) == set(BATCH_SIZES)
    pack5 = report.batches[5]
    assert len(pack5) == 1
    assert pack5[0].fact == 5
    assert pack5[0].delta == 1
    assert report.batches[10] == []
    assert report.batches[60] == []

    assert report.delta_counts["week"][0] == 1
    assert report.delta_counts["week"][1] == 1
    assert report.delta_counts["month"][1] == 1


def test_render_mentions_windows_and_nulls(tmp_path: Path) -> None:
    module = _load_script()
    report = module.analyze_records(_records())
    text = module.render_report(report)
    for title in ("Неделя", "Месяц", "Пачка 5", "Пачка 10", "Пачка 21", "Пачка 30", "Пачка 60"):
        assert title in text
    assert "null" in text.lower() or "total_len" in text
    out = tmp_path / "estimate.md"
    module.write_report(report, out)
    assert out.read_text(encoding="utf-8") == text


def test_pool_margin_is_not_changed_by_the_script() -> None:
    source = SCRIPT_PATH.read_text(encoding="utf-8")
    assert "POOL_MARGIN_TRACKS =" not in source
    buckets = BUCKETS.read_text(encoding="utf-8")
    assert "POOL_MARGIN_TRACKS" not in buckets


def test_real_cache_is_read_only_and_nulls_are_marked() -> None:
    if not CACHE_PATH.is_file():
        pytest.skip("data/kz_tracks_cache.json is not present")
    module = _load_script()
    before = CACHE_PATH.read_bytes()
    report = module.analyze_cache(CACHE_PATH)
    assert CACHE_PATH.read_bytes() == before
    assert report.total_records == 418
    assert report.excluded_null_len == 9
    assert report.included == 409
    assert "9" in report.null_note
    assert "418" in report.null_note
