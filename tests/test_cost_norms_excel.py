"""Сверка JSON-снимков норм против 6 эталонных книг Excel (P1-09).

Пропускается, если переменная окружения COST_EXCEL_DIR не задана или каталог отсутствует.
"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from core.cost_catalog import COST_GROUPS, GROUP_SOURCE_FILES
from scripts.extract_cost_norms import (
    main as extractor_main,
    reconcile_group,
)


def _excel_dir_or_skip() -> Path:
    raw = os.environ.get("COST_EXCEL_DIR", "").strip()
    if not raw:
        pytest.skip("COST_EXCEL_DIR не задан")
    path = Path(raw)
    if not path.is_dir():
        pytest.skip(f"каталог COST_EXCEL_DIR не найден: {path}")
    for kind in COST_GROUPS:
        if not (path / GROUP_SOURCE_FILES[kind]).is_file():
            pytest.skip(f"в COST_EXCEL_DIR отсутствует {GROUP_SOURCE_FILES[kind]}")
    return path


@pytest.mark.parametrize("group_kind", COST_GROUPS)
def test_snapshots_reproduce_excel_material_cost(group_kind: str) -> None:
    excel_dir = _excel_dir_or_skip()
    result = reconcile_group(group_kind, excel_dir)
    assert result.rows_checked > 0
    assert result.material_mismatches == [], (
        f"{group_kind}: расхождения по материалам > 0.01 руб: "
        f"{result.material_mismatches[:5]}"
    )
    assert result.max_material_diff <= 0.01
    if group_kind == "march":
        assert any(
            c.article == "lubricant" and abs(c.excel_price - 130.0) < 0.01
            for c in result.price_conflicts
        )


@pytest.mark.parametrize("group_kind", COST_GROUPS)
def test_snapshot_excel_price_matches_price_sheet(group_kind: str) -> None:
    excel_dir = _excel_dir_or_skip()
    result = reconcile_group(group_kind, excel_dir)
    assert result.price_mismatches == [], (
        f"{group_kind}: расхождения excel_price с листом Прайс: "
        f"{result.price_mismatches[:5]}"
    )
    assert result.max_price_diff <= 0.01


def test_extractor_check_mode_reports_known_anomalies(tmp_path: Path) -> None:
    excel_dir = _excel_dir_or_skip()
    report_path = tmp_path / "cost_norms_report.md"
    rc = extractor_main(
        ["--excel-dir", str(excel_dir), "--check", "--report", str(report_path)]
    )
    assert rc == 0
    text = report_path.read_text(encoding="utf-8")
    assert "volume_mismatch" in text
    assert "36" in text
    assert "duplicate_mark" in text
    assert "120.40-НСв.4" in text
    assert "lubricant" in text
    assert "130" in text and "131.67" in text
    assert "label_mismatch" in text
    assert "overhead_only_first_grade" in text
    assert "mixed_script" in text
