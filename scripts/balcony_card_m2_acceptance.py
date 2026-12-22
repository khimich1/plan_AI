#!/usr/bin/env python3
"""m2 acceptance for balcony cards: LibreOffice recalc, then compare prices.

pytest cannot evaluate Excel formulas. This script lives outside pytest.

Each kit directory must contain:
  card.json     — composition in the same shape as PATCH /balcony-cards/{id}
  etalon.xlsx   — official 04.08.2026 template filled by hand with the same inputs

The script writes the card into a copy of the template, recalculates both
workbooks with ``libreoffice --headless --convert-to xlsx``, then compares
mark prices ``{qty_col}124`` for qty > 0 and ``'КП 1 вид бетона'!C67``
within 0.01 RUB.

Live kits are not stored in git. Pass a local directory:

  python scripts/balcony_card_m2_acceptance.py --kits-dir /path/to/kits
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from core.balcony_card_xlsx import (  # noqa: E402
    SHEET_CALC,
    SHEET_KP,
    BalconyCardExport,
    BalconyExportEmbed,
    BalconyExportItem,
    fill_balcony_template,
    mark_columns,
)

TOLERANCE = 0.01
REQUIRED_KITS = ("МКД11", "Берг", "Ярпрофит", "ЯСЗ", "Стройтех")


def _libreoffice_bin() -> str:
    for name in ("libreoffice", "soffice"):
        path = shutil.which(name)
        if path:
            return path
    raise SystemExit("Не найден libreoffice/soffice для пересчёта книги.")


def _recalc_xlsx(source: Path, output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            _libreoffice_bin(),
            "--headless",
            "--convert-to",
            "xlsx",
            "--outdir",
            str(output_dir),
            str(source),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    converted = output_dir / f"{source.stem}.xlsx"
    if not converted.is_file():
        raise SystemExit(f"LibreOffice не собрал {converted}")
    return converted


def _card_from_json(path: Path) -> BalconyCardExport:
    payload = json.loads(path.read_text(encoding="utf-8"))
    items = [
        BalconyExportItem(
            mark_name=item["mark_name"],
            qty=int(item["qty"]),
            concrete_m3=float(item["concrete_m3"]),
            qty_by_row={int(row): float(qty) for row, qty in (item.get("qty_by_row") or {}).items()},
        )
        for item in payload.get("items") or []
    ]
    embeds = [
        BalconyExportEmbed(
            template_row=int(embed["template_row"]),
            name=embed.get("name"),
            unit_price=embed.get("unit_price"),
        )
        for embed in payload.get("embeds") or []
    ]
    return BalconyCardExport(
        title=payload.get("title") or path.parent.name,
        customer_name=payload.get("customer_name"),
        concrete_class=payload.get("concrete_class"),
        concrete_label=payload.get("concrete_label"),
        items=items,
        embeds=embeds,
    )


def _as_float(value: object) -> float:
    if value is None or value == "":
        return 0.0
    return float(value)


def _compare_kit(kit_dir: Path, work: Path) -> list[str]:
    card_path = kit_dir / "card.json"
    etalon_path = kit_dir / "etalon.xlsx"
    if not card_path.is_file() or not etalon_path.is_file():
        return [f"{kit_dir.name}: нужны card.json и etalon.xlsx"]
    card = _card_from_json(card_path)
    export_path = work / f"{kit_dir.name}-export.xlsx"
    export_path.write_bytes(fill_balcony_template(card))
    export_calc = _recalc_xlsx(export_path, work / f"{kit_dir.name}-export")
    etalon_calc = _recalc_xlsx(etalon_path, work / f"{kit_dir.name}-etalon")
    export_wb = load_workbook(export_calc, data_only=True)
    etalon_wb = load_workbook(etalon_calc, data_only=True)
    errors: list[str] = []
    export_calc_sheet = export_wb[SHEET_CALC]
    etalon_calc_sheet = etalon_wb[SHEET_CALC]
    for index, item in enumerate(card.items, start=1):
        if item.qty <= 0:
            continue
        _value_col, qty_col = mark_columns(index)
        export_price = _as_float(export_calc_sheet[f"{qty_col}124"].value)
        etalon_price = _as_float(etalon_calc_sheet[f"{qty_col}124"].value)
        if abs(export_price - etalon_price) > TOLERANCE:
            errors.append(
                f"{kit_dir.name}: {item.mark_name} {qty_col}124 "
                f"{export_price} != {etalon_price}"
            )
    export_total = _as_float(export_wb[SHEET_KP]["C67"].value)
    etalon_total = _as_float(etalon_wb[SHEET_KP]["C67"].value)
    if abs(export_total - etalon_total) > TOLERANCE:
        errors.append(f"{kit_dir.name}: C67 {export_total} != {etalon_total}")
    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description="Приёмка m2 карточки балкона")
    parser.add_argument("--kits-dir", required=True, type=Path)
    args = parser.parse_args()
    kits_dir = args.kits_dir
    if not kits_dir.is_dir():
        print(f"Каталог комплектов не найден: {kits_dir}", file=sys.stderr)
        return 2
    missing = [name for name in REQUIRED_KITS if not (kits_dir / name).is_dir()]
    if missing:
        print("Нет каталогов комплектов: " + ", ".join(missing), file=sys.stderr)
        return 2
    failures: list[str] = []
    with tempfile.TemporaryDirectory(prefix="balcony-m2-") as tmp:
        work = Path(tmp)
        for name in REQUIRED_KITS:
            failures.extend(_compare_kit(kits_dir / name, work))
    if failures:
        print("m2 не пройдена:")
        for line in failures:
            print(" -", line)
        return 1
    print("m2 пройдена: H124 и C67 совпали с эталоном до 0,01 руб. на 5 комплектах.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
