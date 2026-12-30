#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Извлечение JSON-снимков норм расхода сырья из эталонных Excel экономиста.

Статьи определяются по ссылкам формул листов «Стоимость*» на лист «Цены»
(а не по позициям колонок). Скрипт запускается вручную, из API не вызывается.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from openpyxl.workbook.workbook import Workbook

PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from core.cost_catalog import ARTICLES_BY_CODE, COST_GROUPS, GROUP_SOURCE_FILES  # noqa: E402
from core.cost_inputs import DEFAULT_COST_GROUP_PARAMS, DEFAULT_COST_RECIPES  # noqa: E402
from core.cost_norm import COST_NORMS_DIR, normalize_mark, parse_cost_norm_snapshot  # noqa: E402

_TERM_RE = re.compile(
    r"(?:(?:'([^']+)'|([A-Za-zА-Яа-яЁё0-9_]+))!)?\$?([A-Z]+)\$?(\d+)\s*\*\s*Цены!\$?C\$?(\d+)"
)

_GRADE_BY_NUM: dict[float, str] = {
    7.5: "B7_5",
    15.0: "B15",
    20.0: "B20",
    22.5: "B22_5",
    25.0: "B25",
    30.0: "B30",
}

_RECIPE_ONLY_ARTICLES = frozenset({"cement", "sand", "crushed_20", "crushed_5"})

_GROUP_RECIPES_MAP = {
    (r.group_kind, r.concrete_grade): r for r in DEFAULT_COST_RECIPES
}
_GROUP_PARAMS_MAP = {g.group_kind: g for g in DEFAULT_COST_GROUP_PARAMS}


def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _label_to_article(raw_label: Any) -> str | None:
    """Сопоставляет подпись строки листа «Цены» с кодом статьи каталога."""
    if not isinstance(raw_label, str):
        return None
    s = " ".join(raw_label.strip().split())
    # Заменяем латинскую C на кириллическую С (например, «Cмазка» в 02_lm_marches.xlsx)
    s_norm = s.replace("C", "С").replace("c", "с").replace("x", "х").replace("X", "Х")
    low = s_norm.lower()

    if low == "цемент":
        return "cement"
    if low.startswith("щебень 20"):
        return "crushed_20"
    if low == "щебень" or raw_label == "Щебень ":
        return "crushed_5"
    if low == "песок":
        return "sand"
    if low.startswith("добавка"):
        return "additive"
    if low.startswith("смазка"):
        return "lubricant"
    if low.startswith("фиксаторы"):
        return "clamp"
    if low.startswith("пиломатериал"):
        return "lumber"
    if low.startswith("электроды"):
        return "electrodes"
    if low.startswith("полоса ст3 40*5"):
        return "strip_40x5"
    if low.startswith("лист ст 4*1500*6000"):
        return "sheet_4"
    if low.startswith("лист ст 10*1500*6000"):
        return "sheet_10"
    if low.startswith("труба 273х7"):
        return "pipe_273x7"
    if low.startswith("труба 325х8"):
        return "pipe_325x8"
    if low.startswith("труба 377х9"):
        return "pipe_377x9"

    m = re.match(r"закладная деталь мн-(\d+)", low)
    if m:
        code = f"embed_mn{m.group(1)}"
        return code if code in ARTICLES_BY_CODE else None

    m = re.match(r"проволока вр 1\s*-\s*([\d,]+)", low)
    if m:
        diam = m.group(1).replace(",0", "").replace(",", "_")
        code = f"wire_{diam}"
        return code if code in ARTICLES_BY_CODE else None

    m = re.match(r"арматура а500с\s+(\d+)", low)
    if m:
        code = f"a500c_{m.group(1)}"
        return code if code in ARTICLES_BY_CODE else None

    m = re.match(r"арматура аiii\s+(\d+)", low)
    if m:
        code = f"aiii_{m.group(1)}"
        return code if code in ARTICLES_BY_CODE else None

    m = re.match(r"арматура аi\s+(\d+)", low)
    if m:
        code = f"ai_{m.group(1)}"
        return code if code in ARTICLES_BY_CODE else None

    return None


def _build_price_row_map(wb_v: Workbook) -> tuple[dict[int, str], dict[int, float]]:
    ws = wb_v["Цены"]
    code_by_row: dict[int, str] = {}
    val_by_row: dict[int, float] = {}
    for r in range(1, ws.max_row + 1):
        # Пропускаем дубли строк 9-12 (устаревшие цены бетонных компонентов)
        if 9 <= r <= 13:
            continue
        label = ws.cell(r, 2).value
        val = ws.cell(r, 3).value
        code = _label_to_article(label)
        if code is not None and isinstance(val, (int, float)):
            code_by_row[r] = code
            val_by_row[r] = float(val)
    return code_by_row, val_by_row


def _parse_grade_header(val: Any) -> str | None:
    if isinstance(val, (int, float)):
        return _GRADE_BY_NUM.get(float(val))
    if isinstance(val, str):
        s = val.strip().lower().replace(",", ".")
        if "30" in s:
            return "B30"
        if "22.5" in s:
            return "B22_5"
        if "25" in s:
            return "B25"
        if "20" in s:
            return "B20"
        if "15" in s:
            return "B15"
        if "7.5" in s:
            return "B7_5"
    return None


def _read_price_sheet(wb_v: Workbook) -> dict[tuple[str, str], float]:
    """Читает лист «Прайс» в словарь {(display_mark_stripped_or_raw, grade): price}."""
    ws = wb_v["Прайс"]
    # Ищем строку заголовка с 'Наименование'
    header_row = None
    name_col = 2
    for r in range(1, 10):
        for c in range(1, 5):
            v = ws.cell(r, c).value
            if isinstance(v, str) and "Наименование" in v:
                header_row = r
                name_col = c
                break
        if header_row is not None:
            break
    if header_row is None:
        raise ValueError("Не найдена строка заголовка на листе «Прайс»")

    grade_cols: list[tuple[int, str]] = []
    for c in range(name_col + 1, ws.max_column + 1):
        g = _parse_grade_header(ws.cell(header_row, c).value)
        if g is not None:
            grade_cols.append((c, g))

    prices: dict[tuple[str, str], float] = {}
    for r in range(header_row + 1, ws.max_row + 1):
        raw_mark = ws.cell(r, name_col).value
        if not isinstance(raw_mark, str) or not raw_mark.strip():
            continue
        if "СЕЧЕНИЕ" in raw_mark.upper():
            continue
        for c, g in grade_cols:
            v = ws.cell(r, c).value
            if isinstance(v, (int, float)) and float(v) > 0:
                key = (raw_mark, g)
                if key not in prices:
                    prices[key] = float(v)
    return prices


def _extract_row_lines(
    wb_f: Workbook,
    wb_v: Workbook,
    stoim_sheet: str,
    row_idx: int,
    max_col: int,
    price_row_map: dict[int, str],
    group_kind: str,
    concrete_grade: str,
    volume_m3: float,
) -> tuple[list[dict[str, Any]], float | None]:
    ws_f = wb_f[stoim_sheet]
    qty_by_article: dict[str, float] = defaultdict(float)

    for c in range(1, max_col + 1):
        formula = ws_f.cell(row_idx, c).value
        if not isinstance(formula, str) or "Цены!" not in formula:
            continue
        for m in _TERM_RE.finditer(formula):
            sh_quoted, sh_plain, col_let, ref_row_str, price_row_str = m.groups()
            price_row = int(price_row_str)
            if price_row not in price_row_map:
                raise ValueError(
                    f"{stoim_sheet}!R{row_idx}C{c}: нераспознанная строка Цены!C{price_row} в формуле {formula}"
                )
            article = price_row_map[price_row]
            target_sheet = sh_quoted or sh_plain or stoim_sheet
            ref_col = column_index_from_string(col_let)
            ref_row = int(ref_row_str)
            val = wb_v[target_sheet].cell(ref_row, ref_col).value
            if isinstance(val, (int, float)) and float(val) != 0.0:
                qty_by_article[article] += float(val)

    # Убираем бетонные компоненты рецепта
    recipe = _GROUP_RECIPES_MAP[(group_kind, concrete_grade)]
    params = _GROUP_PARAMS_MAP[group_kind]

    additive_override: float | None = None
    lines: list[dict[str, Any]] = []
    for article, qty in qty_by_article.items():
        if qty <= 0:
            continue
        if article in _RECIPE_ONLY_ARTICLES:
            continue
        if article == "additive":
            expected_add = recipe.cement_kg_m3 * volume_m3 * params.additive_pct_of_cement
            if abs(qty - expected_add) > 1e-4:
                additive_override = round(qty, 6)
            continue
        unit = ARTICLES_BY_CODE[article].unit
        lines.append({"article": article, "qty": round(qty, 6), "unit": unit})

    return lines, additive_override


def _extract_simple_book(
    excel_path: Path,
    group_kind: str,
    *,
    stoim_sheet: str,
    mark_col: int,
    vol_col: int,
    grade_col: int,
    max_col: int,
    grades: list[str],
    warnings: list[dict[str, str]],
) -> dict[str, Any]:
    wb_f = load_workbook(excel_path, data_only=False)
    wb_v = load_workbook(excel_path, data_only=True)
    try:
        price_row_map, _ = _build_price_row_map(wb_v)
        price_sheet = _read_price_sheet(wb_v)
        ws_v = wb_v[stoim_sheet]
        ws_f = wb_f[stoim_sheet]

        rows_out: list[dict[str, Any]] = []
        seen_count: dict[tuple[str, str], int] = defaultdict(int)

        for r in range(1, ws_v.max_row + 1):
            raw_mark = ws_v.cell(r, mark_col).value
            raw_vol = ws_v.cell(r, vol_col).value
            raw_grade = ws_v.cell(r, grade_col).value
            if not isinstance(raw_mark, str) or not raw_mark.strip():
                continue
            if not isinstance(raw_vol, (int, float)) or float(raw_vol) <= 0:
                continue
            if not isinstance(raw_grade, (int, float)):
                continue
            # Должна быть хотя бы одна формула с Цены! в этой строке
            has_price_formula = any(
                isinstance(ws_f.cell(r, c).value, str) and "Цены!" in str(ws_f.cell(r, c).value)
                for c in range(1, max_col + 1)
            )
            if not has_price_formula:
                continue

            grade = _GRADE_BY_NUM.get(float(raw_grade))
            if grade is None or grade not in grades:
                continue

            vol = round(float(raw_vol), 6)
            norm_mark, had_mixed = normalize_mark(raw_mark)
            seen_count[(norm_mark, grade)] += 1
            occ = seen_count[(norm_mark, grade)]

            lines, add_override = _extract_row_lines(
                wb_f, wb_v, stoim_sheet, r, max_col, price_row_map, group_kind, grade, vol
            )

            anomalies: list[str] = []
            if had_mixed:
                anomalies.append("mixed_script")

            excel_price = price_sheet.get((raw_mark, grade))
            rows_out.append(
                {
                    "mark": norm_mark,
                    "display_mark": raw_mark,
                    "occurrence": occ,
                    "concrete_grade": grade,
                    "section_cm": None,
                    "volume_m3": vol,
                    "excel_overhead_volume_m3": None,
                    "lines": lines,
                    "additive_kg": add_override,
                    "surcharge_applies": True,
                    "excel_price": excel_price,
                    "anomalies": anomalies,
                }
            )

        snap = {
            "schema_version": 1,
            "group_kind": group_kind,
            "source_file": excel_path.name,
            "source_sha256": _file_sha256(excel_path),
            "grades": grades,
            "rows": rows_out,
            "warnings": warnings,
        }
        parse_cost_norm_snapshot(snap)
        return snap
    finally:
        wb_f.close()
        wb_v.close()



def _extract_composite_pile(excel_path: Path) -> dict[str, Any]:
    wb_f = load_workbook(excel_path, data_only=False)
    wb_v = load_workbook(excel_path, data_only=True)
    try:
        price_row_map, _ = _build_price_row_map(wb_v)
        price_sheet = _read_price_sheet(wb_v)
        grades = ["B15", "B20", "B22_5", "B25", "B30"]
        sections = (
            (30, "Стоимость30х30", "Себест 30х30", 22),
            (35, "Стоимость35х35", "Себест 35х35", 22),
            (40, "Стоимость 40х40", "Себест 40х40", 28),
        )

        rows_out: list[dict[str, Any]] = []
        seen_count: dict[tuple[str, str], int] = defaultdict(int)

        for section_cm, stoim_sheet, sebest_sheet, max_col in sections:
            ws_v = wb_v[stoim_sheet]
            ws_f = wb_f[stoim_sheet]
            ws_seb = wb_v[sebest_sheet]

            # Читаем объёмы, используемые для накладных на листе «Себест*» (колонка P = 16)
            sebest_vols: list[float] = []
            for sr in range(5, ws_seb.max_row + 1):
                sm = ws_seb.cell(sr, 2).value
                sv = ws_seb.cell(sr, 16).value
                if isinstance(sm, str) and sm.strip() and isinstance(sv, (int, float)) and float(sv) > 0:
                    sebest_vols.append(float(sv))

            # Собираем строки по блокам классов, чтобы позиционно сопоставить с Себест*
            pos_by_grade: dict[str, int] = defaultdict(int)

            for r in range(1, ws_v.max_row + 1):
                raw_mark = ws_v.cell(r, 3).value
                raw_vol = ws_v.cell(r, 4).value
                raw_grade = ws_v.cell(r, 5).value
                if not isinstance(raw_mark, str) or not raw_mark.strip():
                    continue
                if not isinstance(raw_vol, (int, float)) or float(raw_vol) <= 0:
                    continue
                if not isinstance(raw_grade, (int, float)):
                    continue
                has_price_formula = any(
                    isinstance(ws_f.cell(r, c).value, str) and "Цены!" in str(ws_f.cell(r, c).value)
                    for c in range(1, max_col + 1)
                )
                if not has_price_formula:
                    continue

                grade = _GRADE_BY_NUM.get(float(raw_grade))
                if grade is None or grade not in grades:
                    continue

                idx = pos_by_grade[grade]
                pos_by_grade[grade] += 1

                vol = round(float(raw_vol), 6)
                ov_vol_raw = sebest_vols[idx] if idx < len(sebest_vols) else vol
                ov_vol: float | None = None
                anomalies: list[str] = []
                if abs(vol - ov_vol_raw) / vol > 0.02:
                    ov_vol = round(ov_vol_raw, 6)
                    anomalies.append("volume_mismatch")

                norm_mark, had_mixed = normalize_mark(raw_mark)
                if had_mixed:
                    anomalies.append("mixed_script")

                seen_count[(norm_mark, grade)] += 1
                occ = seen_count[(norm_mark, grade)]

                lines, add_override = _extract_row_lines(
                    wb_f, wb_v, stoim_sheet, r, max_col, price_row_map, "composite_pile", grade, vol
                )

                excel_price = price_sheet.get((raw_mark, grade))
                rows_out.append(
                    {
                        "mark": norm_mark,
                        "display_mark": raw_mark,
                        "occurrence": occ,
                        "concrete_grade": grade,
                        "section_cm": section_cm,
                        "volume_m3": vol,
                        "excel_overhead_volume_m3": ov_vol,
                        "lines": lines,
                        "additive_kg": add_override,
                        "surcharge_applies": True,
                        "excel_price": excel_price,
                        "anomalies": anomalies,
                    }
                )

        # Помечаем все вхождения дубликатов марок (occurrence 1 и 2)
        dup_keys = {k for k, cnt in seen_count.items() if cnt > 1}
        for row in rows_out:
            if (row["mark"], row["concrete_grade"]) in dup_keys:
                if "duplicate_mark" not in row["anomalies"]:
                    row["anomalies"].append("duplicate_mark")

        snap = {
            "schema_version": 1,
            "group_kind": "composite_pile",
            "source_file": excel_path.name,
            "source_sha256": _file_sha256(excel_path),
            "grades": grades,
            "rows": rows_out,
            "warnings": [
                {
                    "code": "label_mismatch",
                    "detail": "Колонка прайса подписана «30 на граните», формула блока B30 берёт crushed_20 (Цены!$C$5 = 2.07)",
                },
                {
                    "code": "volume_mismatch",
                    "detail": "Себест 40х40!P5:P40 (все 36 строк) берут объём из 'Расход 35х35' вместо 'Расход 40х40'",
                },
                {
                    "code": "duplicate_mark",
                    "detail": "С 120.40-НСв.4 встречается дважды с разным армированием (АIII 16 = 77.132 кг против АIII 20 = 120.54 кг); Прайс через MATCH берёт первую строку",
                },
            ],
        }
        parse_cost_norm_snapshot(snap)
        return snap
    finally:
        wb_f.close()
        wb_v.close()


def extract_group(group_kind: str, excel_dir: Path) -> dict[str, Any]:
    excel_path = excel_dir / GROUP_SOURCE_FILES[group_kind]
    if group_kind == "fbs":
        return _extract_simple_book(
            excel_path,
            "fbs",
            stoim_sheet="Стоимость",
            mark_col=3,
            vol_col=4,
            grade_col=5,
            max_col=13,
            grades=["B7_5", "B20", "B22_5", "B25"],
            warnings=[
                {
                    "code": "overhead_only_first_grade",
                    "detail": "В 01_fbs.xlsx накладные (+O5) прибавляются только в колонке B7.5; сейчас накладные = 0",
                }
            ],
        )
    if group_kind == "march":
        return _extract_simple_book(
            excel_path,
            "march",
            stoim_sheet="Стоимость",
            mark_col=2,
            vol_col=3,
            grade_col=4,
            max_col=21,
            grades=["B15", "B20", "B22_5", "B25", "B30"],
            warnings=[
                {
                    "code": "label_mismatch",
                    "detail": "Колонка прайса подписана «30 на граните», формула блока B30 берёт crushed_20 (Цены!$C$5 = 2.07)",
                },
                {
                    "code": "price_conflict",
                    "detail": "Смазка в 02_lm_marches.xlsx стоит 130 руб/кг против 131.67 в каталоге и книгах 01/03/04/05",
                },
            ],
        )
    if group_kind == "step":
        return _extract_simple_book(
            excel_path,
            "step",
            stoim_sheet="Стоимость",
            mark_col=3,
            vol_col=4,
            grade_col=5,
            max_col=17,
            grades=["B15"],
            warnings=[
                {
                    "code": "unused_block_errors",
                    "detail": "Латентные #REF! в неактивных ветках IF на Расход!F8:H49 (126 формул), кэшированные значения валидны",
                }
            ],
        )
    if group_kind == "bridge_pile":
        return _extract_simple_book(
            excel_path,
            "bridge_pile",
            stoim_sheet="Стоимость30х30",
            mark_col=3,
            vol_col=4,
            grade_col=5,
            max_col=26,
            grades=["B25", "B30"],
            warnings=[],
        )
    if group_kind == "composite_pile":
        return _extract_composite_pile(excel_path)
    raise ValueError(f"Группа {group_kind} пока не поддерживается экстрактором")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Извлечение снимков норм 6 групп из Excel")
    parser.add_argument(
        "--excel-dir",
        type=Path,
        default=Path(os.environ.get("COST_EXCEL_DIR", "")),
        help="Каталог с 01_fbs.xlsx .. 06_svai_celnye.xlsx (или переменная COST_EXCEL_DIR)",
    )
    parser.add_argument(
        "--groups",
        nargs="+",
        default=["fbs", "march", "step", "bridge_pile", "composite_pile"],
        choices=list(COST_GROUPS),
    )
    args = parser.parse_args(argv)
    if not args.excel_dir or not args.excel_dir.is_dir():
        print("Укажите --excel-dir или COST_EXCEL_DIR", file=sys.stderr)
        return 2

    for kind in args.groups:
        snap = extract_group(kind, args.excel_dir)
        out_path = COST_NORMS_DIR / f"{kind}.json"
        out_path.write_text(
            json.dumps(snap, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print(f"{kind}: {len(snap['rows'])} rows -> {out_path.relative_to(PROJECT_ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
