"""Загрузка и валидация JSON-снимков норм расхода сырья (core/cost_norms/*.json)."""

from __future__ import annotations

import json
import math
import re
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path

from core.cost_catalog import ARTICLES_BY_CODE, COST_GROUPS

COST_NORMS_DIR = Path(__file__).resolve().parent / "cost_norms"

_LATIN_TO_CYRILLIC = str.maketrans(
    {
        "C": "С",
        "T": "Т",
        "B": "В",
        "H": "Н",
        "M": "М",
        "A": "А",
        "E": "Е",
        "K": "К",
        "O": "О",
        "P": "Р",
        "X": "Х",
        "c": "с",
        "t": "т",
        "b": "в",
        "h": "н",
        "m": "м",
        "a": "а",
        "e": "е",
        "k": "к",
        "o": "о",
        "p": "р",
        "x": "х",
    }
)

_STRIP_PREFIXES = (
    "Лестничные марши ",
    "Лестничные ступени ",
    "Сваи ",
)

_RE_LATIN = re.compile(r"[A-Za-z]")
_RE_CYRILLIC = re.compile(r"[А-Яа-яЁё]")


def normalize_mark(raw: str) -> tuple[str, bool]:
    """Нормализует марку в ключ и сообщает, была ли смесь латиницы и кириллицы.

    Правила:
    - trim и схлопывание пробелов;
    - удаление префиксов «Сваи », «Лестничные марши », «Лестничные ступени »
      (префикс «ФБС » сохраняется);
    - замена букв-двойников латиницы на кириллицу.
    """
    collapsed = " ".join(str(raw).split())
    for prefix in _STRIP_PREFIXES:
        if collapsed.startswith(prefix):
            collapsed = collapsed[len(prefix) :].strip()
            break
    had_mixed = bool(_RE_LATIN.search(collapsed) and _RE_CYRILLIC.search(collapsed))
    normalized = collapsed.translate(_LATIN_TO_CYRILLIC)
    return normalized, had_mixed


@dataclass(frozen=True, slots=True)
class CostNormLine:
    article: str
    qty: float
    unit: str


@dataclass(frozen=True, slots=True)
class CostNormRow:
    mark: str
    display_mark: str
    occurrence: int
    concrete_grade: str
    section_cm: int | None
    volume_m3: float
    excel_overhead_volume_m3: float | None
    lines: tuple[CostNormLine, ...]
    additive_kg: float | None
    surcharge_applies: bool
    excel_price: float | None
    anomalies: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class CostNormWarning:
    code: str
    detail: str


@dataclass(frozen=True, slots=True)
class CostNormSnapshot:
    schema_version: int
    group_kind: str
    source_file: str
    source_sha256: str
    grades: tuple[str, ...]
    rows: tuple[CostNormRow, ...]
    warnings: tuple[CostNormWarning, ...]


def _positive_finite(label: str, value: object) -> float:
    if isinstance(value, bool):
        raise ValueError(f"{label} должно быть числом")
    num = float(value)  # type: ignore[arg-type]
    if not math.isfinite(num) or num <= 0:
        raise ValueError(f"{label} должно быть положительным конечным числом")
    return num


def parse_cost_norm_snapshot(data: Mapping[str, object]) -> CostNormSnapshot:
    """Валидирует словарь JSON-снимка и возвращает CostNormSnapshot."""
    schema_version = int(data["schema_version"])  # type: ignore[arg-type]
    if schema_version != 1:
        raise ValueError(f"неподдерживаемая версия схемы снимка: {schema_version}")

    group_kind = str(data["group_kind"])
    if group_kind not in COST_GROUPS:
        raise ValueError(f"неизвестная группа в снимке: {group_kind}")

    source_file = str(data["source_file"])
    source_sha256 = str(data.get("source_sha256") or "")
    grades = tuple(str(g) for g in data["grades"])  # type: ignore[union-attr]
    grades_set = set(grades)

    parsed_rows: list[CostNormRow] = []
    for raw_row in data["rows"]:  # type: ignore[union-attr]
        grade = str(raw_row["concrete_grade"])
        if grade not in grades_set:
            raise ValueError(f"класс {grade} отсутствует в grades снимка {group_kind}")

        occ = int(raw_row.get("occurrence", 1))
        if occ < 1:
            raise ValueError(f"occurrence должен быть >= 1, получено {occ}")

        vol = _positive_finite("volume_m3", raw_row["volume_m3"])
        raw_ov_vol = raw_row.get("excel_overhead_volume_m3")
        ov_vol = None if raw_ov_vol is None else _positive_finite("excel_overhead_volume_m3", raw_ov_vol)

        raw_add = raw_row.get("additive_kg")
        add_kg = None if raw_add is None else float(raw_add)

        raw_price = raw_row.get("excel_price")
        excel_price = None if raw_price is None else float(raw_price)

        raw_sec = raw_row.get("section_cm")
        section_cm = None if raw_sec is None else int(raw_sec)

        parsed_lines: list[CostNormLine] = []
        for ln in raw_row["lines"]:
            art = str(ln["article"])
            if art not in ARTICLES_BY_CODE:
                raise ValueError(f"неизвестный код статьи в снимке {group_kind}: {art}")
            unit = str(ln["unit"])
            expected_unit = ARTICLES_BY_CODE[art].unit
            if unit != expected_unit:
                raise ValueError(
                    f"несоответствие единицы измерения для {art}: {unit} != {expected_unit}"
                )
            qty = _positive_finite(f"qty({art})", ln["qty"])
            parsed_lines.append(CostNormLine(article=art, qty=qty, unit=unit))

        anomalies = tuple(str(a) for a in raw_row.get("anomalies", ()))
        parsed_rows.append(
            CostNormRow(
                mark=str(raw_row["mark"]),
                display_mark=str(raw_row["display_mark"]),
                occurrence=occ,
                concrete_grade=grade,
                section_cm=section_cm,
                volume_m3=vol,
                excel_overhead_volume_m3=ov_vol,
                lines=tuple(parsed_lines),
                additive_kg=add_kg,
                surcharge_applies=bool(raw_row["surcharge_applies"]),
                excel_price=excel_price,
                anomalies=anomalies,
            )
        )

    parsed_warnings = tuple(
        CostNormWarning(code=str(w["code"]), detail=str(w["detail"]))
        for w in data.get("warnings", ())  # type: ignore[union-attr]
    )

    return CostNormSnapshot(
        schema_version=schema_version,
        group_kind=group_kind,
        source_file=source_file,
        source_sha256=source_sha256,
        grades=grades,
        rows=tuple(parsed_rows),
        warnings=parsed_warnings,
    )


def load_cost_norm_snapshot(
    group_kind: str,
    *,
    path: Path | None = None,
) -> CostNormSnapshot:
    """Читает и валидирует JSON-снимок норм указанной группы."""
    if group_kind not in COST_GROUPS:
        raise ValueError(f"неизвестная группа себестоимости: {group_kind}")
    target = path or (COST_NORMS_DIR / f"{group_kind}.json")
    raw = json.loads(target.read_text(encoding="utf-8"))
    snap = parse_cost_norm_snapshot(raw)
    if snap.group_kind != group_kind:
        raise ValueError(f"ожидалась группа {group_kind}, в файле {snap.group_kind}")
    return snap
