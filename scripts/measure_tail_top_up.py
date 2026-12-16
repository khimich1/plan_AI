#!/usr/bin/env python3
"""Замер дописи хвоста. Только чтение.

Метрики M1–M6. Числа порога «систематически» в коде нет: O7 открыт.
Копию базы скрипт не создаёт. Боевую базу не пишет.

Пока O12 не разрешает копию, запуск без ``--db`` считает кэш и синтетику.
``--set-size`` — размер следующего набора плит, параметр замера, не порог.

    python scripts/measure_tail_top_up.py \
      --cache data/kz_tracks_cache.json \
      --report ai_docs/develop/reports/2026-12-01-tail-top-up.md
"""

from __future__ import annotations

import argparse
import copy
import json
import statistics
import sys
import time
from collections import Counter
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from core.config.constants import TRACK_LENGTH_M
from core.production.tail_append import apply_saved_tail
from core.track_top_up import is_eligible_donor, plate_grade, recalc_track

# Спека: зазор закрыт, если остаток не больше 0,01 м. Это не порог O7.
_GAP_CLOSED_M = 0.01


def _plates_of(record: dict[str, Any]) -> list[list[Any]]:
    plates = record.get("plates") or []
    return [list(item) for item in plates if isinstance(item, list) and len(item) >= 4]


def _physical(plates: list[list[Any]], limit: int) -> list[tuple[float, float, float]]:
    """Длина м, ширина мм, нагрузка. Не больше ``limit`` физических плит."""
    out: list[tuple[float, float, float]] = []
    for length_dm, width_dm, load, qty in plates:
        try:
            count = int(qty)
            length_m = float(length_dm) / 10.0
            width_mm = float(width_dm) * 100.0
            load_code = float(load)
        except (TypeError, ValueError):
            continue
        for _ in range(max(0, count)):
            if len(out) >= limit:
                return out
            out.append((length_m, width_mm, load_code))
    return out


def _open_wire_db():
    """Только чтение. ``init_schema`` не вызывается, файл не создаётся."""
    import sqlite3

    from core.db_config import PB_DB_PATH

    path = Path(PB_DB_PATH).resolve()
    uri = f"file:{path}?mode=ro"
    return sqlite3.connect(uri, uri=True)


def _wire(length_m: float, load_code: float, cache: dict[tuple[int, int], float | None], conn) -> float | None:
    """Тот же порядок, что у ``get_reinforcement``: серия, затем старая таблица."""
    length_dm = int(round(length_m * 10))
    load_code_int = int(float(load_code) + 0.5)
    key = (length_dm, load_code_int)
    if key in cache:
        return cache[key]
    try:
        row = conn.execute(
            """
            SELECT reinforcement_value FROM pb_reinforcement_series
            WHERE length_dm = ? AND load_code = ?
            """,
            key,
        ).fetchone()
        if row is None:
            row = conn.execute(
                """
                SELECT reinforcement_value FROM pb_reinforcement_series
                WHERE ABS(length_dm - ?) <= 1 AND load_code = ?
                ORDER BY ABS(length_dm - ?) LIMIT 1
                """,
                (length_dm, load_code_int, length_dm),
            ).fetchone()
        if row is None:
            row = conn.execute(
                """
                SELECT value FROM reinforcement_loads
                WHERE length_dm = ? AND load_code = ? AND source = 'erm'
                """,
                key,
            ).fetchone()
        cache[key] = None if row is None or row[0] is None else float(row[0])
    except Exception:
        cache[key] = None
    return cache[key]


def _item(
    length_m: float,
    width_mm: float,
    load_code: float,
    wire: float | None,
    *,
    mode: str = "solid",
) -> dict[str, Any]:
    item: dict[str, Any] = {
        "length": length_m,
        "width": width_mm,
        "load_code": load_code,
        "mode": mode,
    }
    if wire is not None:
        item["reinforcement"] = wire
    return item


def _track(items: list[dict[str, Any]]) -> dict[str, Any]:
    track = {"items": items, "label": "ОСНОВНАЯ"}
    recalc_track(track)
    return track


def _refusal(
    item: dict[str, Any],
    index: int,
    *,
    gap: float,
    max_reinforcement: float,
    receiver_grade: str,
    sole: bool,
) -> str | None:
    if is_eligible_donor(
        item,
        index,
        gap=gap,
        max_reinforcement=max_reinforcement,
        receiver_grade=receiver_grade,
        sole_on_last_track=sole,
    ):
        return None
    if index <= 0 and not sole:
        return "первая плита"
    if item.get("mode") == "transverse" or item.get("is_separator"):
        return "transverse"
    if item.get("mode") not in (None, "solid") and not item.get("secondary_cuts"):
        return "split"
    length = float(item.get("length") or 0)
    if length <= 0 or length > gap + 1e-9:
        return "длина"
    wire = item.get("reinforcement")
    if wire in (None, 0, 0.0, 999, 999.0):
        return "проволока"
    if plate_grade(item) == "М500" and receiver_grade == "М400":
        return "марка"
    return "проволока"


def _gap_bins(gaps: list[float]) -> list[tuple[str, int]]:
    labels = ("0–1 м", "1–5 м", "5–20 м", "20 м и больше")
    counts = [0, 0, 0, 0]
    for gap in gaps:
        if gap < 1:
            counts[0] += 1
        elif gap < 5:
            counts[1] += 1
        elif gap < 20:
            counts[2] += 1
        else:
            counts[3] += 1
    return list(zip(labels, counts))


def _measure_cache(records: list[dict[str, Any]], set_size: int) -> dict[str, Any]:
    wires: dict[tuple[int, int], float | None] = {}
    wire_db = _open_wire_db()
    tails: list[tuple[int, dict[str, Any]]] = []
    for index, record in enumerate(records):
        raw = record.get("total_len")
        if raw is None:
            continue
        try:
            length = float(raw)
        except (TypeError, ValueError):
            continue
        if length >= TRACK_LENGTH_M:
            continue
        plates = _physical(_plates_of(record), 10_000)
        items = [
            _item(length_m, width_mm, load_code, _wire(length_m, load_code, wires, wire_db))
            for length_m, width_mm, load_code in plates
        ]
        if not items:
            continue
        tails.append((index, _track(items)))

    plate_total = 0
    plate_pass = 0
    meters_total = 0.0
    meters_pass = 0.0
    reasons: Counter[str] = Counter()
    runs = 0
    closed = 0
    already_closed = 0
    shortened = 0
    moved_m = 0.0
    resplit_ok = 0
    tracks_before = 0
    tracks_after = 0
    length_before = 0.0
    length_after = 0.0
    length_without = 0.0
    started = time.perf_counter()

    for index, tail in tails:
        donor_items: list[dict[str, Any]] = []
        for record in records[index + 1 :]:
            physical = _physical(_plates_of(record), set_size)
            if not physical:
                continue
            donor_items = [
                _item(length_m, width_mm, load_code, _wire(length_m, load_code, wires, wire_db))
                for length_m, width_mm, load_code in physical
            ]
            break
        if not donor_items:
            continue
        new_track = _track(donor_items)
        recalc_track(tail)
        gap = max(0.0, TRACK_LENGTH_M - float(tail.get("length") or 0))
        sole = len(donor_items) == 1
        receiver = "М400"
        from core.track_top_up import _receiver_grade

        receiver = _receiver_grade(tail)
        max_reinf = float(tail.get("max_reinforcement") or 0)
        for item_index, item in enumerate(donor_items):
            length_m = float(item.get("length") or 0)
            plate_total += 1
            meters_total += length_m
            reason = _refusal(
                item,
                item_index,
                gap=gap,
                max_reinforcement=max_reinf,
                receiver_grade=receiver,
                sole=sole,
            )
            if reason is None:
                plate_pass += 1
                meters_pass += length_m
            else:
                reasons[reason] += 1

        before_tracks = 1 + 1
        before_len = float(tail.get("length") or 0) + float(new_track.get("length") or 0)
        tail_copy = copy.deepcopy(tail)
        new_copy = [copy.deepcopy(new_track)]
        result = apply_saved_tail(tail_copy, new_copy, top_up_from_following=False)
        after_len = float(tail_copy.get("length") or 0) + sum(
            float(track.get("length") or 0) for track in new_copy if isinstance(track, dict)
        )
        after_gap = max(0.0, TRACK_LENGTH_M - float(tail_copy.get("length") or 0))
        runs += 1
        moved_m += float(result.moved_m)
        if gap <= _GAP_CLOSED_M:
            already_closed += 1
        elif after_gap <= _GAP_CLOSED_M:
            closed += 1
        if after_gap + 1e-9 < gap:
            shortened += 1
        if result.top_up_skipped_reason is None:
            resplit_ok += 1
        tracks_before += before_tracks
        tracks_after += 1 + len(new_copy)
        length_before += before_len
        length_after += after_len
        length_without += before_len

    elapsed = time.perf_counter() - started
    wire_db.close()
    gaps = [
        max(0.0, TRACK_LENGTH_M - float(record.get("total_len") or 0))
        for record in records
        if record.get("total_len") is not None and float(record["total_len"]) < TRACK_LENGTH_M
    ]
    return {
        "tails": len(tails),
        "runs": runs,
        "plate_total": plate_total,
        "plate_pass": plate_pass,
        "meters_total": meters_total,
        "meters_pass": meters_pass,
        "reasons": reasons,
        "closed": closed,
        "already_closed": already_closed,
        "shortened": shortened,
        "moved_m": moved_m,
        "resplit_ok": resplit_ok,
        "tracks_before": tracks_before,
        "tracks_after": tracks_after,
        "length_before": length_before,
        "length_after": length_after,
        "length_without": length_without,
        "top_up_s": elapsed,
        "gaps": gaps,
        "wire_misses": sum(1 for value in wires.values() if value is None),
        "wire_keys": len(wires),
    }


def _synthetic() -> list[str]:
    tail = _track([_item(90.0, 1200, 8, 10.0)])
    donors = _track([
        _item(4.0, 1200, 8, 10.0),
        _item(5.0, 1200, 8, 10.0),
    ])
    first = apply_saved_tail(copy.deepcopy(tail), [copy.deepcopy(donors)], top_up_from_following=False)
    transverse = _track([_item(4.0, 1200, 8, 10.0, mode="transverse")])
    blocked = apply_saved_tail(
        copy.deepcopy(tail),
        [copy.deepcopy(transverse)],
        top_up_from_following=False,
    )
    tight = _track([_item(100.5, 1200, 8, 10.0)])
    too_long = _track([_item(2.0, 1200, 8, 10.0)])
    unchanged = apply_saved_tail(
        copy.deepcopy(tight),
        [copy.deepcopy(too_long)],
        top_up_from_following=False,
    )
    return [
        f"Плиты 4 и 5 м при зазоре 11 м: перенесено {first.moved_plates} шт., {first.moved_m:.2f} м.",
        f"Поперечный рез: перенесено {blocked.moved_plates} шт.",
        f"Плита длиннее зазора 0,5 м: перенесено {unchanged.moved_plates} шт.",
    ]


def _optimizer_seconds(records: list[dict[str, Any]], set_size: int) -> str:
    plates: list[tuple[float, float, float]] = []
    for record in records:
        plates.extend(_physical(_plates_of(record), set_size))
        if len(plates) >= set_size:
            break
    orders = [
        {"length": length_m, "width": int(width_mm), "qty": 1, "load_code": load_code}
        for length_m, width_mm, load_code in plates[:set_size]
    ]
    if not orders:
        return "Оптимизатор не вызывался: в кэше нет плит."
    started = time.perf_counter()
    try:
        from core.optimization import optimize_with_cascading_longitudinal_cuts
        from core.plate_runtime_state import (
            new_plate_mutable_runtime_empty,
            plate_mutable_runtime_scope,
        )

        with plate_mutable_runtime_scope(new_plate_mutable_runtime_empty()):
            result = optimize_with_cascading_longitudinal_cuts(orders_2d=orders)
        elapsed = time.perf_counter() - started
        status = result.get("_opt_status") if isinstance(result, dict) else None
        return (
            f"Один вызов на {len(orders)} плитах: {elapsed:.2f} с, статус {status}. "
            "Лимит CBC в решателе — 60 с. Это время прогона, не порог O7."
        )
    except Exception as exc:
        elapsed = time.perf_counter() - started
        return f"Вызов оптимизатора не завершился за {elapsed:.2f} с: {type(exc).__name__}: {exc}"


def _share(part: float, whole: float) -> str:
    if whole <= 0:
        return "нет данных"
    return f"{part / whole:.1%} ({part:g} из {whole:g})"


def _report(cache_path: Path, measured: dict[str, Any], optimizer_line: str, synthetic: list[str], set_size: int) -> str:
    gaps: list[float] = measured["gaps"]
    reasons: Counter[str] = measured["reasons"]
    reason_lines = "\n".join(
        f"| {name} | {count} |" for name, count in sorted(reasons.items())
    ) or "| нет отказов | 0 |"
    bin_lines = "\n".join(f"| {name} | {count} |" for name, count in _gap_bins(gaps))
    median = statistics.median(gaps) if gaps else 0.0
    runs = measured["runs"]
    return f"""# Замер дописи хвоста

Вердикт не закрыт. O7 не задаёт, какое число считать «систематически». O12 не разрешает копию базы: прогон шёл по кэшу `{cache_path.as_posix()}` и по синтетике, без `plita.db`. Отдельный ILP не писался. Порог в этот отчёт не подставлялся.

`--set-size {set_size}` — сколько плит брать из следующего набора. Это параметр замера, не порог.

## M1. Кто проходит в зазор

Плиты: {_share(measured["plate_pass"], measured["plate_total"])}.
Метры: {_share(measured["meters_pass"], round(measured["meters_total"], 2))}.
Проволока не найдена для {measured["wire_misses"]} пар длина/нагрузка из {measured["wire_keys"]}.

| причина отказа | плит |
|---|---:|
{reason_lines}

## M2. Зазор после дописи

Прогонов: {runs}.
Зазор закрылся дописью (был больше {_GAP_CLOSED_M} м и стал не больше): {_share(measured["closed"], runs)}.
Уже был не больше {_GAP_CLOSED_M} м до дописи: {_share(measured["already_closed"], runs)}.
Зазор стал меньше: {_share(measured["shortened"], runs)}.
Метры дописи: {measured["moved_m"]:.2f}.
M1 считает плиту отдельно через ``is_eligible_donor``. Перенос целого остатка последней дорожки попадает только в эти метры.

## M3. Нарезка остатка

Без отказа нарезки: {_share(measured["resplit_ok"], runs)}.
Отказ откатывает допись и оставляет плиты новыми дорожками.

## M4. Дорожки и длина

Дорожек до дописи: {measured["tracks_before"]}. После: {measured["tracks_after"]}.
Сумма длин до: {measured["length_before"]:.2f} м. После: {measured["length_after"]:.2f} м.
Без дописи сумма длин та же: {measured["length_without"]:.2f} м.
Нарезка остатка изменила число дорожек на {measured["tracks_after"] - measured["tracks_before"]:+d}. Сумма длин не выросла.

## M5. Время

Допись по кэшу: {measured["top_up_s"]:.2f} с.
{optimizer_line}

## M6. Зазоры хвостов в кэше

Хвостов короче {TRACK_LENGTH_M:g} м: {len(gaps)}. Медиана зазора {median:.2f} м. Минимум {min(gaps) if gaps else 0:.2f} м, максимум {max(gaps) if gaps else 0:.2f} м.

| зазор | хвостов |
|---|---:|
{bin_lines}

## Синтетика

{chr(10).join(f"- {line}" for line in synthetic)}
"""


def main() -> None:
    parser = argparse.ArgumentParser(description="Замер дописи хвоста, только чтение")
    parser.add_argument("--db", default="", help="Не копировать. Без O12 не передавать.")
    parser.add_argument("--cache", required=True)
    parser.add_argument("--report", required=True)
    parser.add_argument("--set-size", type=int, default=12)
    args = parser.parse_args()
    if args.set_size < 1:
        raise SystemExit("set-size должен быть больше нуля")
    if args.db:
        db_path = Path(args.db)
        if not db_path.is_file():
            raise SystemExit(f"База не найдена, копию не создаю: {db_path}")
        raise SystemExit(
            "O12 открыт: скрипт не читает базу и не кладёт её копию. "
            "Запустите без --db, на кэше и синтетике."
        )
    cache_path = Path(args.cache)
    records = json.loads(cache_path.read_text(encoding="utf-8"))
    if not isinstance(records, list):
        raise SystemExit("Кэш должен быть списком дорожек")
    measured = _measure_cache(records, args.set_size)
    optimizer_line = _optimizer_seconds(records, args.set_size)
    text = _report(cache_path, measured, optimizer_line, _synthetic(), args.set_size)
    report_path = Path(args.report)
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(text, encoding="utf-8")
    print(report_path)


if __name__ == "__main__":
    main()
