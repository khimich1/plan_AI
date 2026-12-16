#!/usr/bin/env python3
"""Замер: факт дорожек минус ceil(сумма метров / 101) по окнам.

Окна: неделя (с понедельника), месяц, пачки 5/10/21/30/60.
Записи с ``total_len = null`` в суммы и в факт не входят и помечаются в отчёте.
Скрипт кэш не меняет и ``POOL_MARGIN_TRACKS`` не задаёт.

Запуск:
    python scripts/validate_estimate_vs_tracks.py \\
      --cache data/kz_tracks_cache.json \\
      --report ai_docs/develop/reports/2026-12-01-estimate-vs-tracks.md
"""

from __future__ import annotations

import argparse
import json
import math
import sys
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from core.production_capacity import MAX_TRACK_LENGTH_M

BATCH_SIZES = (5, 10, 21, 30, 60)


@dataclass(frozen=True, slots=True)
class WindowStat:
    key: str
    fact: int
    length_m: float
    estimate: int
    delta: int


@dataclass(slots=True)
class EstimateReport:
    total_records: int
    excluded_null_len: int
    included: int
    null_note: str
    weeks: list[WindowStat]
    months: list[WindowStat]
    batches: dict[int, list[WindowStat]]
    delta_counts: dict[str, dict[int, int]] = field(default_factory=dict)
    included_length_m: float = 0.0
    included_estimate: int = 0
    included_delta: int = 0


def estimate_tracks(length_m: float) -> int:
    if length_m <= 0:
        return 0
    raw = float(length_m) / float(MAX_TRACK_LENGTH_M)
    return max(0, int(math.ceil(raw - 1e-12)))


def _window(fact: int, length_m: float, key: str) -> WindowStat:
    estimate = estimate_tracks(length_m)
    return WindowStat(
        key=key,
        fact=fact,
        length_m=length_m,
        estimate=estimate,
        delta=fact - estimate,
    )


def _monday(iso: str) -> str:
    day = date.fromisoformat(str(iso)[:10])
    return (day - timedelta(days=day.weekday())).isoformat()


def _counts(rows: list[WindowStat]) -> dict[int, int]:
    return dict(sorted(Counter(row.delta for row in rows).items()))


def analyze_records(records: list[dict]) -> EstimateReport:
    total = len(records)
    indexed = list(enumerate(records))
    missing = [row for row in records if row.get("total_len") is None]
    included_rows = [
        (index, row)
        for index, row in indexed
        if row.get("total_len") is not None
    ]
    included_rows.sort(key=lambda pair: (str(pair[1].get("date") or ""), pair[0]))

    by_week: dict[str, list[float]] = {}
    by_month: dict[str, list[float]] = {}
    lengths: list[float] = []
    for _index, row in included_rows:
        length = float(row["total_len"])
        lengths.append(length)
        day = str(row.get("date") or "")[:10]
        by_week.setdefault(_monday(day), []).append(length)
        by_month.setdefault(day[:7], []).append(length)

    weeks = [
        _window(len(values), sum(values), key)
        for key, values in sorted(by_week.items())
    ]
    months = [
        _window(len(values), sum(values), key)
        for key, values in sorted(by_month.items())
    ]
    batches: dict[int, list[WindowStat]] = {}
    for size in BATCH_SIZES:
        packs: list[WindowStat] = []
        full = (len(lengths) // size) * size
        for start in range(0, full, size):
            chunk = lengths[start : start + size]
            packs.append(_window(size, sum(chunk), f"{start + 1}-{start + size}"))
        batches[size] = packs

    excluded = len(missing)
    note = (
        f"Записи с total_len = null исключены из сумм и из факта: "
        f"{excluded} из {total}."
    )
    included_length = sum(lengths)
    included_estimate = estimate_tracks(included_length)
    return EstimateReport(
        total_records=total,
        excluded_null_len=excluded,
        included=len(lengths),
        null_note=note,
        weeks=weeks,
        months=months,
        batches=batches,
        delta_counts={
            "week": _counts(weeks),
            "month": _counts(months),
            **{f"batch_{size}": _counts(batches[size]) for size in BATCH_SIZES},
        },
        included_length_m=included_length,
        included_estimate=included_estimate,
        included_delta=len(lengths) - included_estimate,
    )


def analyze_cache(path: Path) -> EstimateReport:
    payload = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(payload, list):
        raise ValueError("кэш дорожек должен быть списком")
    return analyze_records(payload)


def _fmt_dist(counts: dict[int, int]) -> str:
    if not counts:
        return "нет полных окон"
    return ", ".join(f"{delta}: {count}" for delta, count in counts.items())


def _fmt_rows(rows: list[WindowStat]) -> list[str]:
    if not rows:
        return ["Полных окон нет.", ""]
    lines = [
        "| окно | факт | метры | ceil(Σ / 101) | факт − оценка |",
        "|---|---:|---:|---:|---:|",
    ]
    for row in rows:
        lines.append(
            f"| {row.key} | {row.fact} | {row.length_m:.2f} | "
            f"{row.estimate} | {row.delta} |"
        )
    lines.append("")
    return lines


def render_report(report: EstimateReport) -> str:
    lines = [
        "# Замер оценки дорожек против факта",
        "",
        report.null_note,
        "",
        f"В сравнении {report.included} дорожек с длиной, "
        f"сумма {report.included_length_m:.2f} м, "
        f"оценка {report.included_estimate}, "
        f"дельта {report.included_delta}.",
        "",
        "Число `POOL_MARGIN_TRACKS` этим прогоном не меняется.",
        "",
        "## Неделя",
        "",
        f"Распределение дельты: {_fmt_dist(report.delta_counts.get('week', {}))}.",
        "",
        *_fmt_rows(report.weeks),
        "## Месяц",
        "",
        f"Распределение дельты: {_fmt_dist(report.delta_counts.get('month', {}))}.",
        "",
        *_fmt_rows(report.months),
    ]
    for size in BATCH_SIZES:
        lines.extend(
            [
                f"## Пачка {size}",
                "",
                "Пачка — подряд идущие дорожки с длиной, в порядке даты. "
                "Хвост короче пачки в распределение не входит.",
                "",
                f"Распределение дельты: {_fmt_dist(report.delta_counts.get(f'batch_{size}', {}))}.",
                "",
                *_fmt_rows(report.batches.get(size, [])),
            ]
        )
    return "\n".join(lines).rstrip() + "\n"


def write_report(report: EstimateReport, path: Path) -> None:
    destination = Path(path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(render_report(report), encoding="utf-8")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--cache", required=True, type=Path)
    parser.add_argument("--report", required=True, type=Path)
    args = parser.parse_args(argv)
    report = analyze_cache(args.cache)
    write_report(report, args.report)
    print(report.null_note)
    print(
        f"included={report.included} estimate={report.included_estimate} "
        f"delta={report.included_delta} report={args.report}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
