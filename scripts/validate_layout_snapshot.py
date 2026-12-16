#!/usr/bin/env python3
"""A1: снимок укладки против суммы плит на прошлых плитных КП.

БД открывается только read-only. Оптимизатор / ILP не вызываются.
Пустой план резов в черновике — это «нет плана резов», не пустой снимок.

Запуск:
    python scripts/validate_layout_snapshot.py --db plita.db \\
      --report ai_docs/develop/reports/2026-11-23-layout-snapshot.md
"""

from __future__ import annotations

import argparse
import copy
import json
import logging
import sqlite3
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from core.production.layout_snapshot import (  # noqa: E402
    build_layout_snapshot,
    plate_fingerprint,
    plate_rows_from_order,
    sum_plate_length_m,
)
from core.production.promise_buckets import estimate_tracks  # noqa: E402

MIN_BUILT = 5
EMPTY_SHARE_STOP = 1 / 3
BEYOND_ONE_SHARE = 1 / 3
_CUT_KEYS = ("primary_cuts", "secondary_cuts", "plate_assignments")


@dataclass(slots=True)
class PlateKp:
    kp_id: int
    customer: str


@dataclass(slots=True)
class SampleRow:
    kp_id: int
    customer: str
    kind: str  # built | empty | no_plan
    plate_sum_m: float | None
    packed_m: float | None
    tracks_plate_sum: int | None
    tracks_layout: int | None
    track_count: int | None
    fingerprint: str | None
    note: str
    draft_name: str


def connect_readonly(db_path: Path) -> sqlite3.Connection:
    resolved = db_path.resolve()
    if not resolved.is_file():
        raise FileNotFoundError(f"БД не найдена: {resolved}")
    conn = sqlite3.connect(f"file:{resolved}?mode=ro", uri=True)
    conn.row_factory = sqlite3.Row
    return conn


def resolve_db(raw: str) -> Path:
    given = Path(raw)
    if given.is_file():
        return given.resolve()
    name = given.name
    for candidate in (PROJECT_ROOT / raw, PROJECT_ROOT / name, PROJECT_ROOT / "data" / name):
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError(f"БД не найдена: {raw}")


def load_plate_kps(conn: sqlite3.Connection) -> list[PlateKp]:
    rows = conn.execute(
        """
        SELECT p.kp_id, COALESCE(o.customer_name, '') AS customer
        FROM kp_plates p
        JOIN kp_meta m ON m.kp_id = p.kp_id
        JOIN KP_offers o ON o.kp_id = p.kp_id
        WHERE p.qty > 0
          AND COALESCE(m.product_type, 'plates') = 'plates'
        GROUP BY p.kp_id
        ORDER BY p.kp_id
        """
    ).fetchall()
    return [PlateKp(int(row["kp_id"]), str(row["customer"] or "")) for row in rows]


def _plan_has_cuts(plan: object) -> bool:
    if not isinstance(plan, dict):
        return False
    if plan.get("_opt_status") == "error" and not any(plan.get(key) for key in _CUT_KEYS):
        return False
    return any(plan.get(key) for key in _CUT_KEYS)


def has_cut_plan(optimization: object) -> bool:
    if not isinstance(optimization, dict):
        return False
    if _plan_has_cuts(optimization.get("optimization_result")):
        return True
    plan_by_load = optimization.get("plan_by_load")
    if not isinstance(plan_by_load, dict):
        return False
    return any(_plan_has_cuts(plan) for plan in plan_by_load.values())


def index_latest_drafts(
    drafts_dir: Path,
    kp_ids: set[int],
) -> tuple[dict[int, tuple[dict[str, Any], str]], set[int], int]:
    """Последний по saved_at черновик каждого КП. Битый JSON пропускается.

    ``had_plan`` — КП, у которых план резов есть хотя бы в одном сохранении,
    не обязательно в последнем.
    """
    latest: dict[int, tuple[tuple[str, float], dict[str, Any], str]] = {}
    had_plan: set[int] = set()
    corrupt = 0
    for path in drafts_dir.glob("*.json"):
        try:
            payload = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            corrupt += 1
            continue
        if not isinstance(payload, dict):
            continue
        saved = (payload.get("metadata") or {}).get("saved_offer") or {}
        raw_kp = saved.get("kp_id")
        if raw_kp is None:
            continue
        try:
            kp_id = int(raw_kp)
        except (TypeError, ValueError):
            continue
        if kp_id not in kp_ids:
            continue
        if has_cut_plan(payload.get("optimization")):
            had_plan.add(kp_id)
        stamp = (str(saved.get("saved_at") or ""), path.stat().st_mtime)
        current = latest.get(kp_id)
        if current is None or stamp > current[0]:
            latest[kp_id] = (stamp, payload, path.name)
    found = {kp_id: (payload, name) for kp_id, (_stamp, payload, name) in latest.items()}
    return found, had_plan, corrupt


def _paint_concrete_grade(node: object, grade: str) -> None:
    if isinstance(node, dict):
        if "concrete_grade" in node or "lengths" in node:
            node["concrete_grade"] = grade
        for value in node.values():
            _paint_concrete_grade(value, grade)
        return
    if isinstance(node, list):
        for item in node:
            _paint_concrete_grade(item, grade)


def _snapshot_moved(baseline_packed: float, baseline_tracks: int, packed: float | None, tracks: int | None) -> bool:
    if packed is None or tracks is None:
        return True
    return tracks != baseline_tracks or abs(packed - baseline_packed) > 0.01


def probe_same_fingerprint(
    order: dict[str, Any],
    optimization: dict[str, Any],
    *,
    packed_m: float,
    track_count: int,
    fingerprint: str,
) -> str | None:
    """Чем подмена марки или карты армирования меняет дорожки при том же отпечатке."""
    graded = copy.deepcopy(optimization)
    _paint_concrete_grade(graded, "М200")
    graded_snap = build_layout_snapshot(order, graded)
    if graded_snap.fingerprint not in (None, fingerprint):
        return "подмена марки изменила отпечаток — проверка некорректна"
    if _snapshot_moved(packed_m, track_count, graded_snap.packed_m, graded_snap.track_count):
        return "марка бетона меняет число дорожек при том же отпечатке v1"

    remapped = copy.deepcopy(optimization)
    remapped["load_to_reinforcement_map"] = {"6": ["probe"], "16": ["probe"]}
    remap_snap = build_layout_snapshot(order, remapped)
    if remap_snap.fingerprint not in (None, fingerprint):
        return "подмена карты армирования изменила отпечаток — проверка некорректна"
    if _snapshot_moved(packed_m, track_count, remap_snap.packed_m, remap_snap.track_count):
        return "карта армирования меняет число дорожек при том же отпечатке v1"
    return None


def build_sample(
    kps: list[PlateKp],
    drafts: dict[int, tuple[dict[str, Any], str]],
    had_plan: set[int],
) -> tuple[list[SampleRow], list[str]]:
    rows: list[SampleRow] = []
    probe_hits: list[str] = []
    for kp in kps:
        found = drafts.get(kp.kp_id)
        if found is None:
            rows.append(_no_plan(kp, "", "черновика с сохранением нет"))
            continue
        payload, draft_name = found
        optimization = payload.get("optimization")
        if not has_cut_plan(optimization):
            note = "нет плана резов"
            if kp.kp_id in had_plan:
                note = "нет плана резов в последнем сохранении; более ранний черновик не подставлялся"
            rows.append(_no_plan(kp, draft_name, note))
            continue
        order = payload.get("order") or {}
        plate_rows = plate_rows_from_order(order)
        plate_sum = sum_plate_length_m(plate_rows)
        snapshot = build_layout_snapshot(order, optimization)
        if snapshot.packed_m is None or snapshot.track_count is None:
            rows.append(
                SampleRow(
                    kp_id=kp.kp_id,
                    customer=kp.customer,
                    kind="empty",
                    plate_sum_m=plate_sum,
                    packed_m=None,
                    tracks_plate_sum=estimate_tracks(plate_sum),
                    tracks_layout=None,
                    track_count=None,
                    fingerprint=None,
                    note=snapshot.empty_reason or "пустой снимок",
                    draft_name=draft_name,
                )
            )
            continue
        live = plate_fingerprint(plate_rows)
        probe = probe_same_fingerprint(
            order,
            optimization,
            packed_m=snapshot.packed_m,
            track_count=snapshot.track_count,
            fingerprint=live,
        )
        if probe:
            probe_hits.append(f"КП {kp.kp_id}: {probe}")
        rows.append(
            SampleRow(
                kp_id=kp.kp_id,
                customer=kp.customer,
                kind="built",
                plate_sum_m=plate_sum,
                packed_m=snapshot.packed_m,
                tracks_plate_sum=estimate_tracks(plate_sum),
                tracks_layout=estimate_tracks(snapshot.packed_m),
                track_count=snapshot.track_count,
                fingerprint=snapshot.fingerprint,
                note="",
                draft_name=draft_name,
            )
        )
    return rows, probe_hits


def _no_plan(kp: PlateKp, draft_name: str, note: str) -> SampleRow:
    return SampleRow(
        kp_id=kp.kp_id,
        customer=kp.customer,
        kind="no_plan",
        plate_sum_m=None,
        packed_m=None,
        tracks_plate_sum=None,
        tracks_layout=None,
        track_count=None,
        fingerprint=None,
        note=note,
        draft_name=draft_name,
    )


def same_fingerprint_conflicts(rows: list[SampleRow]) -> list[str]:
    grouped: dict[str, list[SampleRow]] = {}
    for row in rows:
        if row.kind != "built" or not row.fingerprint:
            continue
        grouped.setdefault(row.fingerprint, []).append(row)
    conflicts: list[str] = []
    for group in grouped.values():
        if len(group) < 2:
            continue
        tracks = {row.tracks_layout for row in group}
        counts = {row.track_count for row in group}
        if len(tracks) > 1 or len(counts) > 1:
            ids = ", ".join(str(row.kp_id) for row in group)
            conflicts.append(f"один отпечаток v1, разное число дорожек: КП {ids}")
    return conflicts


def decide_verdict(
    rows: list[SampleRow],
    probe_hits: list[str],
    conflicts: list[str],
) -> tuple[str, str]:
    built = [row for row in rows if row.kind == "built"]
    empty = [row for row in rows if row.kind == "empty"]
    with_plan = built + empty
    if len(built) < MIN_BUILT:
        return (
            "остановить",
            f"непустых снимков {len(built)} — меньше {MIN_BUILT}, выборка слишком мала для вывода",
        )
    if with_plan and len(empty) / len(with_plan) > EMPTY_SHARE_STOP:
        share = len(empty) / len(with_plan)
        return (
            "остановить",
            f"снимки часто пустые: {len(empty)} из {len(with_plan)} планов резов ({share:.0%})",
        )
    if probe_hits or conflicts:
        detail = "; ".join([*conflicts, *probe_hits])
        return ("расширить отпечаток", detail)
    beyond = [
        row
        for row in built
        if row.tracks_layout is not None
        and row.tracks_plate_sum is not None
        and abs(row.tracks_layout - row.tracks_plate_sum) > 1
    ]
    if not beyond:
        return (
            "остановить",
            "расхождение редкое и в пределах одной дорожки: "
            "ни у одного КП |tracks_layout − tracks_plate_sum| не больше 1. "
            "Калибровка 2026-09-03 уже давала ±1 на сумме плит",
        )
    share = len(beyond) / len(built)
    if share < BEYOND_ONE_SHARE:
        return (
            "остановить",
            f"сдвиг больше одной дорожки редкий: {len(beyond)} из {len(built)} ({share:.0%})",
        )
    return (
        "подключать",
        f"у {len(beyond)} из {len(built)} КП укладка сдвигает дорожки больше чем на 1, "
        "отпечаток v1 на подмене марки и карты армирования число дорожек не меняет",
    )


def render_report(
    *,
    db_path: Path,
    drafts_dir: Path,
    rows: list[SampleRow],
    verdict: str,
    reason: str,
    probe_hits: list[str],
    conflicts: list[str],
    corrupt_drafts: int,
) -> str:
    built = [row for row in rows if row.kind == "built"]
    empty = [row for row in rows if row.kind == "empty"]
    no_plan = [row for row in rows if row.kind == "no_plan"]
    with_plan = len(built) + len(empty)
    beyond = sum(
        1
        for row in built
        if row.tracks_layout is not None
        and row.tracks_plate_sum is not None
        and abs(row.tracks_layout - row.tracks_plate_sum) > 1
    )
    empty_share = (len(empty) / with_plan) if with_plan else 0.0
    beyond_share = (beyond / len(built)) if built else 0.0
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = [
        "# A1: снимок укладки против суммы плит",
        "",
        f"Дата: {now}",
        f"База: `{db_path}` (read-only)",
        f"Черновики: `{drafts_dir}` — последнее сохранение каждого плитного КП",
        "ILP не запускался. КП без плана резов в этот прогон не достраивались.",
        "",
        "Дорожки суммы (`tracks_plate_sum`) = `ceil(Σ length×qty / 101)` через `estimate_tracks`.",
        "Дорожки укладки (`tracks_layout`) = та же формула от `packed_m`.",
        "Число дорожек снимка — `len(tracks)`, включая короткие. В корзину оно не входит.",
        "Сумма плит — по строкам заказа в том черновике, откуда взят план, не по остатку `kp_plates`.",
        "",
        "## Метрики",
        "",
        "| Метрика | Значение |",
        "|---------|----------|",
        f"| Плитных КП в базе | {len(rows)} |",
        f"| Нет плана резов | {len(no_plan)} |",
        f"| Был план резов | {with_plan} |",
        f"| Пустой снимок | {len(empty)} |",
        f"| Доля пустых среди планов | {empty_share:.0%} |",
        f"| Снимок собран | {len(built)} |",
        f"| КП, где дорожки укладки и суммы расходятся больше чем на 1 | {beyond} |",
        f"| Доля таких среди собранных | {beyond_share:.0%} |",
        f"| Битых JSON черновиков (пропущены) | {corrupt_drafts} |",
        f"| Уникальных отпечатков среди собранных | {len({row.fingerprint for row in built})} |",
        f"| Максимум расхождения числа дорожек снимка и суммы | {_max_physical_gap(built)} |",
        "",
        "## Выборка",
        "",
        "| КП | Заказчик | Сумма плит, м | Укладка, м | Дорожки суммы | Дорожки укладки | Дорожек в снимке | Расхождение | Заметка |",
        "|----|----------|---------------|------------|---------------|-----------------|------------------|-------------|---------|"
    ]
    for row in rows:
        lines.append(_table_line(row))
    lines.extend(["", "## Пустые снимки", ""])
    if not empty:
        lines.append("Пустых снимков нет.")
    else:
        lines.append(
            "Это не «нет плана резов»: план в черновике был, сборка дорожек вернула пустой снимок."
        )
        for row in empty:
            lines.append(f"- КП {row.kp_id} (`{row.draft_name}`): {row.note}")
    lines.extend(["", "## Нет плана резов", ""])
    if not no_plan:
        lines.append("У всех плитных КП в последнем сохранении есть план резов.")
    else:
        lines.append("Укладку для них не собирали и оптимизатор не запускали.")
        for row in no_plan:
            draft = f"`{row.draft_name}`" if row.draft_name else "черновика нет"
            lines.append(f"- КП {row.kp_id}, {draft}: {row.note}")
    lines.extend(["", "## Отпечаток v1", ""])
    lines.append(
        "На каждом собранном снимке план резов прогнан ещё два раза: "
        "с другой маркой бетона на резах и с другой `load_to_reinforcement_map`. "
        "Строки заказа не менялись, отпечаток v1 тот же. ILP не запускался."
    )
    lines.append(
        "Диаметр армирования сборка берёт из `pb.db` по длине и нагрузке. "
        "Оба поля уже входят в отпечаток, отдельной подмены базы армирования нет."
    )
    if probe_hits:
        lines.append("")
        lines.append("Подмена меняет дорожки:")
        for hit in probe_hits:
            lines.append(f"- {hit}")
    else:
        lines.append("")
        lines.append("Подмена марки и карты армирования число дорожек не изменила.")
    if conflicts:
        lines.append("")
        lines.append("Одинаковый отпечаток у разных КП дал разное число дорожек:")
        for item in conflicts:
            lines.append(f"- {item}")
    else:
        lines.append("")
        lines.append("Среди собранных КП одинаковый отпечаток не расходился по числу дорожек.")
    lines.extend(
        [
            "",
            "## Вердикт",
            "",
            f"**{verdict}**",
            "",
            reason + ".",
            "",
            "Правило прогона: «подключать», только если непустых снимков не меньше 5, "
            "пустых не больше трети планов, доля сдвигов больше одной дорожки не меньше трети "
            "собранных, и отпечаток v1 не путает нарезку. "
            "Иначе «остановить», а если путает марка или армирование — «расширить отпечаток».",
            "",
            "Задачи 4–9 этим вердиктом не начинаются. Котировка остаётся на сумме плит.",
            "",
            _sample_note(built),
            "",
        ]
    )
    return "\n".join(lines)


def _max_physical_gap(built: list[SampleRow]) -> str:
    gaps = [
        abs(row.track_count - row.tracks_plate_sum)
        for row in built
        if row.track_count is not None and row.tracks_plate_sum is not None
    ]
    if not gaps:
        return "—"
    return str(max(gaps))


def _sample_note(built: list[SampleRow]) -> str:
    if not built:
        return "Собранных снимков нет."
    distinct = len({row.fingerprint for row in built})
    widest = max(built, key=lambda row: abs((row.packed_m or 0) - (row.plate_sum_m or 0)))
    meters = abs((widest.packed_m or 0) - (widest.plate_sum_m or 0))
    text = (
        f"Уникальных составов {distinct} из {len(built)}: повторы оставлены как есть, "
        "выборка не дополнялась несохранёнными черновиками. "
        f"Самый большой сдвиг метров — КП {widest.kp_id}: {meters:.1f} м."
    )
    if _max_physical_gap(built) in {"0", "1"}:
        text += (
            " Число дорожек снимка, включая короткие, от дорожек суммы тоже не уходит дальше одной."
        )
    return text


def _table_line(row: SampleRow) -> str:
    customer = (row.customer or "—").replace("|", "/")
    note = (row.note or "—").replace("|", "/").replace("\n", " ")
    if len(note) > 120:
        note = note[:117] + "..."
    plate = "—" if row.plate_sum_m is None else f"{row.plate_sum_m:.1f}"
    packed = "—" if row.packed_m is None else f"{row.packed_m:.1f}"
    left = "—" if row.tracks_plate_sum is None else str(row.tracks_plate_sum)
    right = "—" if row.tracks_layout is None else str(row.tracks_layout)
    count = "—" if row.track_count is None else str(row.track_count)
    if row.tracks_layout is None or row.tracks_plate_sum is None:
        delta = "—"
    else:
        delta = str(abs(row.tracks_layout - row.tracks_plate_sum))
    return (
        f"| {row.kp_id} | {customer} | {plate} | {packed} | {left} | {right} | "
        f"{count} | {delta} | {note} |"
    )


def _quiet_loggers() -> None:
    for name in ("viz_modules", "core.visualization", "core.production.layout_snapshot"):
        logging.getLogger(name).setLevel(logging.ERROR)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--db", default="plita.db")
    parser.add_argument("--drafts", default=str(PROJECT_ROOT / ".app_data" / "drafts"))
    parser.add_argument(
        "--report",
        default="ai_docs/develop/reports/2026-11-23-layout-snapshot.md",
    )
    args = parser.parse_args()
    _quiet_loggers()

    db_path = resolve_db(args.db)
    drafts_dir = Path(args.drafts)
    if not drafts_dir.is_dir():
        raise FileNotFoundError(f"Каталог черновиков не найден: {drafts_dir}")

    print("=" * 60)
    print("A1: снимок укладки против суммы плит")
    print("=" * 60)
    print(f"БД: {db_path}")
    print(f"Черновики: {drafts_dir}")

    conn = connect_readonly(db_path)
    try:
        kps = load_plate_kps(conn)
    finally:
        conn.close()

    drafts, had_plan, corrupt = index_latest_drafts(drafts_dir, {kp.kp_id for kp in kps})
    rows, probe_hits = build_sample(kps, drafts, had_plan)
    conflicts = same_fingerprint_conflicts(rows)
    verdict, reason = decide_verdict(rows, probe_hits, conflicts)

    print(f"\nПлитных КП: {len(rows)}")
    print(f"Собрано: {sum(1 for row in rows if row.kind == 'built')}")
    print(f"Пустой снимок: {sum(1 for row in rows if row.kind == 'empty')}")
    print(f"Нет плана резов: {sum(1 for row in rows if row.kind == 'no_plan')}")
    for row in rows:
        if row.kind != "built":
            print(f"  КП {row.kp_id}: {row.note}")
            continue
        print(
            f"  КП {row.kp_id}: сумма {row.plate_sum_m:.1f} м, укладка {row.packed_m:.1f} м, "
            f"дорожки {row.tracks_plate_sum} → {row.tracks_layout}, в снимке {row.track_count}"
        )
    print(f"\nВердикт: {verdict}")
    print(reason)

    report_path = Path(args.report)
    if not report_path.is_absolute():
        report_path = PROJECT_ROOT / report_path
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(
        render_report(
            db_path=db_path,
            drafts_dir=drafts_dir,
            rows=rows,
            verdict=verdict,
            reason=reason,
            probe_hits=probe_hits,
            conflicts=conflicts,
            corrupt_drafts=corrupt,
        ),
        encoding="utf-8",
    )
    print(f"\nОтчёт: {report_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
