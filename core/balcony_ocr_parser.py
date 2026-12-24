"""Map Yandex table grids to a balcony composition draft. Flags only; never writes saved composition."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Iterable

CONCRETE_DENSITY_KG_M3 = 2500.0
MASS_MISMATCH_RATIO = 0.20
STEEL_SUM_TOLERANCE_KG = 0.05
# Embed noise only. Global source_conflict stays well below 0.15–0.20; 26 vs 35.56 remains a conflict.
EMBED_SOURCE_TOLERANCE_KG = 0.10
SWAP_MASS_LIKE_MIN = 20.0

# Template rows of the 04.08.2026 workbook.
_STEEL_TEMPLATE_ROWS: dict[tuple[str, int], int] = {
    ("A240", 6): 13,
    ("A240", 8): 14,
    ("A240", 10): 15,
    ("A240", 12): 16,
    ("A240", 14): 17,
    ("A240", 16): 18,
    ("A240", 18): 19,
    ("A240", 20): 20,
    ("A240", 22): 21,
    ("A240", 28): 22,
    ("A500C", 6): 24,
    ("A500C", 8): 25,
    ("A500C", 10): 26,
    ("A500C", 12): 27,
    ("A500C", 14): 28,
    ("A500C", 16): 29,
    ("A500C", 18): 30,
    ("A500C", 20): 31,
    ("A500C", 22): 32,
    ("A500C", 25): 33,
    ("A500C", 28): 34,
    ("A500C", 32): 35,
    ("AIII", 10): 37,
    ("AIII", 12): 38,
    ("AIII", 14): 39,
    ("AIII", 16): 40,
    ("AIII", 18): 41,
    ("AIII", 20): 42,
    ("AIII", 22): 43,
    ("AIII", 25): 44,
    ("AIII", 28): 45,
    ("AIII", 32): 46,
    ("AIII", 36): 47,
}

_GOST_DIAMETERS = frozenset({6, 8, 10, 12, 14, 16, 18, 20, 22, 25, 28, 32, 36})
_MARK_RE = re.compile(
    r"\b((?:БП|ПБ|ПВ|ИП|ПМ|КР)[-–]?\d+(?:[-–]\d+)?)\b",
    re.IGNORECASE,
)
# OCR may read the digit 3 as the letter З. Keep the raw token; never rewrite to ПБ3 here.
_SUSPECT_MARK_RE = re.compile(
    r"((?:БП|ПБ|ПВ)[-–]?[ЗзZz])",
    re.IGNORECASE,
)
_NUMBER_RE = re.compile(r"[-+]?\d+(?:[.,]\d+)?")
_CELL_NUMBER_RE = re.compile(r"[-+]?\d+(?:[.,]\d+)?")
_QTY_CELL_RE = re.compile(
    r"^[\s│|]*([-+]?\d+(?:[.,]\d+)?)\s*(?:кг|kg|т|t|м3|м³)?\s*$",
    re.IGNORECASE,
)
_MASS_EQ_RE = re.compile(
    r"(?:m|м)\s*=\s*([-+]?\d+(?:[.,]\d+)?)\s*(т|t|кг|kg)?",
    re.IGNORECASE,
)
_MASS_UNIT_RE = re.compile(
    r"([-+]?\d+(?:[.,]\d+)?)\s*(т|t|кг|kg)\b",
    re.IGNORECASE,
)
_DIAMETER_RE = re.compile(
    r"(?:ø|Ø|ф|Ф|©|\$|d|⌀|#|<unk>)\s*0*(\d{1,2})",
    re.IGNORECASE,
)
_TONNE_UNITS = frozenset({"т", "t"})
_KG_UNITS = frozenset({"кг", "kg"})


@dataclass
class OcrFlag:
    code: str
    message: str
    suggested_value: Any = None
    details: dict[str, Any] = field(default_factory=dict)

    def as_dict(self) -> dict[str, Any]:
        return {
            "code": self.code,
            "message": self.message,
            "suggested_value": self.suggested_value,
            "details": self.details,
        }


@dataclass
class SpecPosition:
    name: str
    qty: float | None
    unit_mass_kg: float | None
    total_kg: float | None
    steel_class: str | None = None
    diameter_mm: int | None = None
    is_embed: bool = False
    is_concrete: bool = False
    is_product: bool = False


@dataclass
class SpecDraft:
    mark_name: str | None = None
    mark_raw: str | None = None
    mark_suspect: bool = False
    mark_candidate: str | None = None
    concrete_m3: float | None = None
    mass_kg_ocr: float | None = None
    mass_raw: str | None = None
    positions: list[SpecPosition] = field(default_factory=list)
    steel_kg_by_row: dict[int, float] = field(default_factory=dict)
    embed_kg: float | None = None
    diameters: set[tuple[str, int]] = field(default_factory=set)
    merged_rows: list[dict[str, Any]] = field(default_factory=list)


@dataclass
class SteelDraft:
    mark_name: str | None = None
    mark_raw: str | None = None
    mark_suspect: bool = False
    mark_candidate: str | None = None
    qty_by_row: dict[int, float] = field(default_factory=dict)
    unmapped_kg: list[dict[str, Any]] = field(default_factory=list)
    total_kg: float | None = None
    armature_total_kg: float | None = None
    header_total_kg: float | None = None
    embed_kg: float | None = None
    mapped_diameters: set[tuple[str, int]] = field(default_factory=set)
    mapped_diameter_columns: list[dict[str, Any]] = field(default_factory=list)
    a500c_raw_headers: list[str] = field(default_factory=list)
    a500c_raw_weights: list[str] = field(default_factory=list)
    a500c_has_empty_header: bool = False


@dataclass
class MarkDraft:
    mark_name: str
    concrete_m3: float | None = None
    qty_by_row: dict[int, float] = field(default_factory=dict)
    suggested_qty_by_row: dict[int, float] = field(default_factory=dict)
    mass_kg_ocr: float | None = None

    def as_dict(self) -> dict[str, Any]:
        return {
            "mark_name": self.mark_name,
            "concrete_m3": self.concrete_m3,
            "qty_by_row": {str(row): qty for row, qty in sorted(self.qty_by_row.items())},
            "suggested_qty_by_row": {
                str(row): qty for row, qty in sorted(self.suggested_qty_by_row.items())
            },
            "mass_kg_ocr": self.mass_kg_ocr,
        }


@dataclass
class OcrDraft:
    items: list[MarkDraft] = field(default_factory=list)
    flags: list[OcrFlag] = field(default_factory=list)
    steel_grid: list[list[str]] | None = None
    spec_grid: list[list[str]] | None = None

    def as_dict(self) -> dict[str, Any]:
        return {
            "items": [item.as_dict() for item in self.items],
            "flags": [flag.as_dict() for flag in self.flags],
            "steel_grid": self.steel_grid,
            "spec_grid": self.spec_grid,
        }


def parse_number(text: str | None) -> float | None:
    """Extract a number from mixed OCR text such as 'Итого 132,7'."""
    if text is None:
        return None
    raw = str(text).strip().replace("\xa0", " ")
    if not raw:
        return None
    match = _NUMBER_RE.search(raw.replace(",", ".").replace(" ", ""))
    if match is None:
        match = _NUMBER_RE.search(str(text).replace(",", "."))
    if match is None:
        return None
    try:
        return float(match.group(0).replace(",", "."))
    except ValueError:
        return None


def cell_number_tokens(text: str | None) -> list[str]:
    """Split numeric tokens without gluing '1 1' into 11."""
    if text is None:
        return []
    raw = str(text).strip().replace("\xa0", " ")
    if not raw:
        return []
    return _CELL_NUMBER_RE.findall(raw)


def cell_has_merged_numbers(text: str | None) -> bool:
    return len(cell_number_tokens(text)) > 1


def parse_qty_cell(text: str | None) -> float | None:
    """Read a quantity/kg cell. Class names like A240 and marks like C1 are not numbers."""
    if text is None:
        return None
    raw = str(text).strip().replace("\xa0", " ")
    if not raw:
        return None
    match = _QTY_CELL_RE.match(raw.replace(" ", ""))
    if match is None:
        match = _QTY_CELL_RE.match(raw)
    if match is None:
        return None
    try:
        return float(match.group(1).replace(",", "."))
    except ValueError:
        return None


def parse_spec_qty_cell(text: str | None) -> float | None:
    """Read a specification quantity. Several numbers separated by space stay unparsed."""
    if cell_has_merged_numbers(text):
        return None
    return parse_qty_cell(text)


def parse_mass_kg(text: str | None) -> float | None:
    """Parse product mass. 'т' counts only as a unit token, never as a letter inside a word."""
    if not text:
        return None
    raw = str(text).strip()
    if not raw:
        return None
    eq = _MASS_EQ_RE.search(raw)
    if eq:
        return _mass_value_to_kg(eq.group(1), eq.group(2), default_tonnes_if_small=True)
    unit = _MASS_UNIT_RE.search(raw)
    if unit:
        return _mass_value_to_kg(unit.group(1), unit.group(2), default_tonnes_if_small=False)
    qty = parse_qty_cell(raw)
    if qty is None:
        return None
    return qty


def _mass_value_to_kg(raw_value: str, unit: str | None, *, default_tonnes_if_small: bool) -> float | None:
    try:
        value = float(raw_value.replace(",", "."))
    except ValueError:
        return None
    token = (unit or "").strip().lower()
    if token in _TONNE_UNITS:
        return value * 1000.0
    if token in _KG_UNITS:
        return value
    if default_tonnes_if_small and value < SWAP_MASS_LIKE_MIN:
        return value * 1000.0
    return value


def classify_grid(grid: list[list[str]]) -> str:
    blob = _grid_blob(grid)
    if any(token in blob for token in ("ведомост", "расход стали", "изделия арматур")):
        return "steel"
    if any(token in blob for token in ("наименование", "масса ед", "спецификац")):
        return "spec"
    if "а500" in blob or "а240" in blob or "ø" in blob or "©" in blob:
        return "steel"
    return "unknown"


def pick_steel_grid(grids: Iterable[list[list[str]]]) -> list[list[str]] | None:
    ranked: list[tuple[int, list[list[str]]]] = []
    for grid in grids:
        if not grid:
            continue
        score = 0
        blob = _grid_blob(grid)
        if classify_grid(grid) == "steel":
            score += 5
        if _MARK_RE.search(blob):
            score += 2
        if "итого" in blob or "всего" in blob:
            score += 1
        ranked.append((score, grid))
    if not ranked:
        return None
    ranked.sort(key=lambda item: item[0], reverse=True)
    best_score, best = ranked[0]
    return best if best_score > 0 else ranked[0][1]


def pick_spec_grid(grids: Iterable[list[list[str]]]) -> list[list[str]] | None:
    for grid in grids:
        if classify_grid(grid) == "spec":
            return grid
    grids_list = [grid for grid in grids if grid]
    return grids_list[0] if grids_list else None


def parse_steel_schedule(grid: list[list[str]]) -> SteelDraft:
    """Map steel-schedule cells by header. Empty diameter headers stay unmapped."""
    draft = SteelDraft()
    if not grid:
        return draft
    header_rows, data_rows = _split_header_and_data(grid)
    columns = _steel_columns(grid, header_rows)
    mark_col = next((col.index for col in columns if col.kind == "mark"), 0)
    for row in data_rows:
        confirmed, raw_mark, candidate = _row_mark_info(row, mark_col)
        mark = confirmed or raw_mark
        if not mark:
            continue
        draft.mark_name = draft.mark_name or mark
        draft.mark_raw = draft.mark_raw or raw_mark or mark
        if raw_mark and not confirmed:
            draft.mark_suspect = True
            draft.mark_candidate = draft.mark_candidate or candidate
        embed_total: float | None = None
        embed_parts = 0.0
        saw_embed_part = False
        for col in columns:
            cell = row[col.index] if col.index < len(row) else ""
            value = parse_qty_cell(cell)
            if col.kind == "diameter" and col.steel_class and col.diameter_mm:
                template_row = _STEEL_TEMPLATE_ROWS.get((col.steel_class, col.diameter_mm))
                if template_row is not None and value is not None:
                    draft.qty_by_row[template_row] = value
                    draft.mapped_diameters.add((col.steel_class, col.diameter_mm))
                    draft.mapped_diameter_columns.append(
                        {
                            "column": col.index,
                            "steel_class": col.steel_class,
                            "diameter_mm": col.diameter_mm,
                        }
                    )
            elif col.kind == "empty_diameter" and value is not None:
                draft.unmapped_kg.append(
                    {
                        "column": col.index,
                        "steel_class": col.steel_class,
                        "qty": value,
                    }
                )
            elif col.kind == "armature_total" and value is not None:
                draft.armature_total_kg = value
            elif col.kind == "embed_total" and value is not None:
                embed_total = value
            elif col.kind == "embed" and value is not None:
                embed_parts += value
                saw_embed_part = True
            elif col.kind == "grand_total" and value is not None:
                draft.total_kg = value
        if embed_total is not None:
            draft.embed_kg = embed_total
        elif saw_embed_part:
            draft.embed_kg = embed_parts
        if draft.total_kg is None and draft.armature_total_kg is not None:
            draft.total_kg = draft.armature_total_kg
        _capture_a500c_raw_columns(draft, grid, header_rows, columns, row)
        break
    draft.header_total_kg = _header_total(grid, header_rows, columns)
    return draft


def parse_specification(grid: list[list[str]]) -> SpecDraft:
    draft = SpecDraft()
    if not grid:
        return draft
    header_idx, cols = _spec_columns(grid)
    mass_col = cols.get("mass")
    for row in grid[header_idx + 1 :]:
        name = _cell(row, cols.get("name"))
        if not name:
            continue
        qty_raw = _cell(row, cols.get("qty"))
        qty = parse_spec_qty_cell(qty_raw)
        unit_mass_raw = _cell(row, cols.get("unit_mass"))
        note_raw = _cell(row, cols.get("note"))
        total_raw = _cell(row, cols.get("total"))
        if (
            cell_has_merged_numbers(qty_raw)
            or cell_has_merged_numbers(unit_mass_raw)
            or cell_has_merged_numbers(total_raw)
        ):
            draft.merged_rows.append(
                {
                    "name": name,
                    "qty_raw": qty_raw,
                    "unit_mass_raw": unit_mass_raw,
                    "total_raw": total_raw,
                }
            )
        total = _position_total(row, cols)
        unit_mass = None if cell_has_merged_numbers(unit_mass_raw) else parse_mass_kg(unit_mass_raw)
        position = SpecPosition(
            name=name,
            qty=qty,
            unit_mass_kg=unit_mass,
            total_kg=total,
        )
        lowered = name.lower()
        mark = _extract_mark(name)
        suspect_raw, suspect_candidate = _extract_suspect_mark(name)
        if mark and draft.mark_name is None:
            draft.mark_name = mark
            draft.mark_raw = mark
            position.is_product = True
        elif suspect_raw and draft.mark_name is None:
            # Keep the OCR token. Candidate is only a hint for admin.
            draft.mark_name = suspect_raw
            draft.mark_raw = suspect_raw
            draft.mark_suspect = True
            draft.mark_candidate = suspect_candidate
            position.is_product = True
        if "бетон" in lowered or (unit_mass_raw or "").lower().replace(" ", "") in {"м3", "м³"}:
            position.is_concrete = True
            concrete = qty if qty is not None else parse_qty_cell(unit_mass_raw)
            if concrete is not None and concrete < SWAP_MASS_LIKE_MIN:
                draft.concrete_m3 = concrete
            note_mass = parse_mass_kg(note_raw)
            if note_mass is not None and note_mass >= SWAP_MASS_LIKE_MIN:
                draft.mass_kg_ocr = note_mass
                draft.mass_raw = note_raw
        if mass_col is not None and draft.mass_kg_ocr is None:
            column_mass = parse_mass_kg(_cell(row, mass_col))
            # Explicit «Масса» column keeps 14,50 the same way as the product row.
            if column_mass is not None and not position.is_concrete:
                draft.mass_kg_ocr = column_mass
                draft.mass_raw = _cell(row, mass_col)
        if position.is_product and draft.mass_kg_ocr is None:
            mass = parse_mass_kg(unit_mass_raw) or parse_mass_kg(note_raw)
            # Keep OCR mass even below 20 kg so 14,50 still flags against 1450.
            if mass is not None:
                draft.mass_kg_ocr = mass
                draft.mass_raw = unit_mass_raw or note_raw
        steel_class, diameter = _class_and_diameter_from_name(name)
        if steel_class and diameter:
            position.steel_class = steel_class
            position.diameter_mm = diameter
            draft.diameters.add((steel_class, diameter))
        if _is_embed_name(name) and qty is not None:
            position.is_embed = True
            kg = _position_kg(qty, unit_mass, total)
            if kg is not None:
                draft.embed_kg = (draft.embed_kg or 0.0) + kg
        draft.positions.append(position)
    _attach_assembly_group_totals(draft)
    _fill_spec_steel_from_positions(draft)
    if draft.mass_kg_ocr is None:
        draft.mass_kg_ocr = _mass_from_notes(grid, cols)
        if draft.mass_kg_ocr is not None:
            draft.mass_raw = "note"
    return draft


def _position_total(row: list[str], cols: dict[str, int]) -> float | None:
    total_raw = _cell(row, cols.get("total"))
    if cell_has_merged_numbers(total_raw):
        return None
    total = parse_qty_cell(total_raw)
    if total is not None:
        return total
    note = _cell(row, cols.get("note"))
    if not note or _MASS_EQ_RE.search(note) or _MASS_UNIT_RE.search(note):
        return None
    if cell_has_merged_numbers(note):
        return None
    return parse_qty_cell(note)


def _position_kg(qty: float | None, unit_mass: float | None, total: float | None) -> float | None:
    if total is not None:
        return total
    if qty is not None and unit_mass is not None:
        return qty * unit_mass
    return None


def _attach_assembly_group_totals(draft: SpecDraft) -> None:
    """Copy exploded-group totals onto assemblies. Quantity stays empty until admin accepts."""
    groups = _exploded_groups(draft.positions)
    for assembly in _assembly_positions(draft.positions):
        if assembly.total_kg is not None:
            continue
        group = _matching_group(assembly.name, groups)
        if group is not None and group.total_kg is not None:
            assembly.total_kg = group.total_kg


def _fill_spec_steel_from_positions(draft: SpecDraft) -> None:
    """Collect armature kg from the specification without double-counting assemblies."""
    groups = _exploded_groups(draft.positions)
    consumed: set[int] = set()
    for assembly in _assembly_positions(draft.positions):
        group = _matching_group(assembly.name, groups)
        qty = assembly.qty
        unit = assembly.unit_mass_kg
        total = assembly.total_kg
        if group is not None:
            if total is None:
                total = group.total_kg
            for index in group.member_indexes:
                consumed.add(index)
            if qty is not None and unit is not None:
                kg_total = qty * unit
            else:
                kg_total = _position_kg(qty, unit, total)
            if kg_total is None:
                continue
            _add_group_steel(draft, group, kg_total, as_embed=assembly.is_embed)
            continue
        if assembly.is_embed:
            continue
    for index, position in enumerate(draft.positions):
        if index in consumed:
            continue
        if position.steel_class is None or position.diameter_mm is None:
            continue
        if _position_belongs_to_embed_group(index, groups):
            continue
        kg = _position_kg(position.qty, position.unit_mass_kg, position.total_kg)
        template_row = _STEEL_TEMPLATE_ROWS.get((position.steel_class, position.diameter_mm))
        if template_row is not None and kg is not None:
            draft.steel_kg_by_row[template_row] = draft.steel_kg_by_row.get(template_row, 0.0) + kg


@dataclass
class _ExplodedGroup:
    title: str
    member_indexes: list[int] = field(default_factory=list)
    total_kg: float | None = None
    steel_parts: list[tuple[str, int, float]] = field(default_factory=list)


def _assembly_positions(positions: list[SpecPosition]) -> list[SpecPosition]:
    """Top-of-spec assemblies only. Exploded section titles are not a second copy."""
    found: list[SpecPosition] = []
    for position in positions:
        lowered = position.name.lower()
        if "материал" in lowered:
            break
        if position.is_concrete or position.is_product:
            continue
        if _is_assembly_name(position.name):
            found.append(position)
    return found


def _is_assembly_name(name: str) -> bool:
    lowered = name.lower()
    return any(token in lowered for token in ("сетк", "петл", "закладн", "каркас"))


def _exploded_groups(positions: list[SpecPosition]) -> list[_ExplodedGroup]:
    groups: list[_ExplodedGroup] = []
    current: _ExplodedGroup | None = None
    materials_seen = False
    for index, position in enumerate(positions):
        lowered = position.name.lower()
        if "материал" in lowered:
            materials_seen = True
            current = None
            continue
        if not materials_seen:
            continue
        if _is_group_header(position):
            current = _ExplodedGroup(title=position.name, total_kg=position.total_kg)
            groups.append(current)
            continue
        if current is None:
            continue
        current.member_indexes.append(index)
        kg = _position_kg(position.qty, position.unit_mass_kg, position.total_kg)
        if position.steel_class and position.diameter_mm and kg is not None:
            current.steel_parts.append((position.steel_class, position.diameter_mm, kg))
        if current.total_kg is None and position.total_kg is not None and "итого" in lowered:
            current.total_kg = position.total_kg
    if groups:
        for group in groups:
            if group.total_kg is None and group.steel_parts:
                group.total_kg = sum(part[2] for part in group.steel_parts)
    return groups


def _is_group_header(position: SpecPosition) -> bool:
    if position.steel_class or position.diameter_mm:
        return False
    if position.qty is not None:
        return False
    return _is_assembly_name(position.name) or position.name.strip().upper() in {"C1", "C2", "C3", "C4", "ЗД1", "П1"}


def _matching_group(assembly_name: str, groups: list[_ExplodedGroup]) -> _ExplodedGroup | None:
    key = _assembly_key(assembly_name)
    for group in groups:
        if _assembly_key(group.title) == key:
            return group
    return None


def _assembly_key(name: str) -> str:
    compact = (
        name.upper()
        .replace(" ", "")
        .replace("С", "C")
        .replace("П", "P")
    )
    for token in ("C1", "C2", "C3", "C4", "P1", "ZD1", "ЗД1"):
        latin = token.replace("З", "Z").replace("Д", "D")
        if token in compact or latin in compact:
            return latin if token.startswith("З") else token
    return compact


def _add_group_steel(
    draft: SpecDraft,
    group: _ExplodedGroup,
    kg_total: float,
    *,
    as_embed: bool,
) -> None:
    if as_embed or not group.steel_parts:
        return
    parts_sum = sum(part[2] for part in group.steel_parts)
    if parts_sum <= 0:
        return
    scale = kg_total / parts_sum
    for steel_class, diameter, part_kg in group.steel_parts:
        template_row = _STEEL_TEMPLATE_ROWS.get((steel_class, diameter))
        if template_row is None:
            continue
        draft.steel_kg_by_row[template_row] = (
            draft.steel_kg_by_row.get(template_row, 0.0) + part_kg * scale
        )
        draft.diameters.add((steel_class, diameter))


def _position_belongs_to_embed_group(index: int, groups: list[_ExplodedGroup]) -> bool:
    for group in groups:
        if index in group.member_indexes and _is_embed_name(group.title):
            return True
    return False


def build_ocr_draft(
    *,
    steel_grid: list[list[str]] | None = None,
    spec_grid: list[list[str]] | None = None,
    mark_hint: str | None = None,
    steel_link_failed: bool = False,
    unlinked_steel_candidates: list[str] | None = None,
) -> OcrDraft:
    """Build suggested composition and flags. Does not choose conflict winners."""
    draft = OcrDraft(steel_grid=steel_grid, spec_grid=spec_grid)
    if not steel_grid and not spec_grid:
        draft.flags.append(
            OcrFlag("empty_grid", "Сетка ячеек пустая. Форма состава не очищается.")
        )
        return draft

    steel = parse_steel_schedule(steel_grid) if steel_grid else SteelDraft()
    spec = parse_specification(spec_grid) if spec_grid else SpecDraft()
    mark_name = _resolve_mark_name(draft, steel, spec, mark_hint)
    item = MarkDraft(mark_name=mark_name, concrete_m3=spec.concrete_m3, mass_kg_ocr=spec.mass_kg_ocr)

    if steel_grid:
        item.qty_by_row.update(steel.qty_by_row)
        _flag_steel_sum(draft, steel)
        _flag_header_total(draft, steel)
        _flag_shifted_diameter_header(draft, steel, spec)
        _flag_empty_diameter(draft, item, steel, spec)
        _flag_unmapped_steel_parts(draft, steel)
        if steel_link_failed:
            _flag_mark_link_failed(draft, steel, spec)
    elif spec_grid:
        item.qty_by_row.update(spec.steel_kg_by_row)
        if steel_link_failed:
            _flag_mark_link_failed(draft, steel, spec)
        else:
            draft.flags.append(
                OcrFlag(
                    "no_steel_schedule",
                    "Ведомости стали нет: кг собраны из спецификации.",
                )
            )
        if spec.embed_kg is not None:
            draft.flags.append(
                OcrFlag(
                    "embed_suggested",
                    "Закладные прочитаны из спецификации. В строки шаблона сами не пишутся.",
                    suggested_value=spec.embed_kg,
                    details={"spec_kg": spec.embed_kg},
                )
            )

    _flag_mark_ocr_suspect(draft, steel, spec)
    _flag_unlinked_candidate(draft, spec, unlinked_steel_candidates)
    _flag_merged_spec_row(draft, spec)
    _flag_empty_qty(draft, spec)
    _flag_mass(draft, spec)
    _flag_concrete_mass_swap(draft, spec)
    _flag_source_conflict(draft, steel, spec, has_steel=bool(steel_grid), has_spec=bool(spec_grid))
    draft.items.append(item)
    return draft


def normalize_mark(mark: str | None) -> str | None:
    text = (mark or "").strip()
    if not text:
        return None
    extracted = _extract_mark(text)
    if extracted:
        return extracted
    return text.replace("–", "-").upper()


def is_suspect_mark(mark: str | None) -> bool:
    raw, _candidate = _extract_suspect_mark(mark or "")
    if raw:
        return True
    text = (mark or "").strip()
    return bool(text) and _extract_suspect_mark(text)[0] is not None


def confirmed_mark_of(mark: str | None) -> str | None:
    """Confirmed digit mark only. Suspect OCR tokens are not link keys."""
    if not mark or is_suspect_mark(mark):
        return None
    return normalize_mark(mark) if _extract_mark(mark) else None


def table_mark_of(*, steel_grid: list[list[str]] | None, spec_grid: list[list[str]] | None) -> str | None:
    """Confirmed table mark for linking. ПБЗ is not returned as ПБ3."""
    if steel_grid:
        steel = parse_steel_schedule(steel_grid)
        if steel.mark_suspect:
            return None
        if steel.mark_name and not is_suspect_mark(steel.mark_name):
            return steel.mark_name
    if spec_grid:
        spec = parse_specification(spec_grid)
        if spec.mark_suspect:
            return None
        if spec.mark_name and not is_suspect_mark(spec.mark_name):
            return spec.mark_name
    return None


def suspect_mark_of(*, steel_grid: list[list[str]] | None, spec_grid: list[list[str]] | None) -> str | None:
    if steel_grid:
        steel = parse_steel_schedule(steel_grid)
        if steel.mark_suspect:
            return steel.mark_raw or steel.mark_name
    if spec_grid:
        spec = parse_specification(spec_grid)
        if spec.mark_suspect:
            return spec.mark_raw or spec.mark_name
    return None


def _resolve_mark_name(
    draft: OcrDraft,
    steel: SteelDraft,
    spec: SpecDraft,
    mark_hint: str | None,
) -> str:
    table_mark = steel.mark_name or spec.mark_name
    hint = normalize_mark(mark_hint)
    if table_mark:
        if hint and hint != table_mark:
            draft.flags.append(
                OcrFlag(
                    "mark_hint_mismatch",
                    "Подсказка марки не совпала с маркой таблицы. Марка взята из таблицы, штамп марку не назначает.",
                    details={"table_mark": table_mark, "mark_hint": hint},
                )
            )
        return table_mark
    # Hint may label an otherwise unmarked crop, but it does not confirm ПБЗ as ПБ3.
    if hint and not is_suspect_mark(hint):
        return hint
    return hint or "Марка"


def _armature_expected_kg(steel: SteelDraft) -> float | None:
    if steel.armature_total_kg is not None:
        return steel.armature_total_kg
    if steel.header_total_kg is not None:
        return steel.header_total_kg
    if steel.total_kg is not None and steel.embed_kg is not None:
        return steel.total_kg - steel.embed_kg
    if steel.total_kg is not None:
        return steel.total_kg
    return None


def _flag_steel_sum(draft: OcrDraft, steel: SteelDraft) -> None:
    expected = _armature_expected_kg(steel)
    if expected is None:
        return
    mapped = sum(steel.qty_by_row.values()) + sum(item["qty"] for item in steel.unmapped_kg)
    if abs(mapped - expected) > STEEL_SUM_TOLERANCE_KG:
        draft.flags.append(
            OcrFlag(
                "steel_sum_mismatch",
                "Сумма диаметров не сходится с итогом ведомости.",
                details={"mapped_kg": mapped, "schedule_total_kg": expected},
            )
        )


def _flag_shifted_diameter_header(draft: OcrDraft, steel: SteelDraft, spec: SpecDraft) -> None:
    if not steel.a500c_raw_headers:
        return
    mapped_a500 = {diameter for steel_class, diameter in steel.mapped_diameters if steel_class == "A500C"}
    shifted = steel.a500c_has_empty_header or (10 in mapped_a500 and 8 not in mapped_a500)
    if not shifted:
        return
    spec_a500 = sorted(diameter for steel_class, diameter in spec.diameters if steel_class == "A500C")
    draft.flags.append(
        OcrFlag(
            "shifted_diameter_header",
            "Шапка A500C сдвинута или колонка без диаметра. Сырые заголовки и веса не перекладываются.",
            details={
                "steel_class": "A500C",
                "raw_headers": list(steel.a500c_raw_headers),
                "raw_weights": list(steel.a500c_raw_weights),
                "spec_diameters_mm": spec_a500,
            },
        )
    )


def _flag_mark_ocr_suspect(draft: OcrDraft, steel: SteelDraft, spec: SpecDraft) -> None:
    raw = None
    candidate = None
    if steel.mark_suspect:
        raw = steel.mark_raw or steel.mark_name
        candidate = steel.mark_candidate
    elif spec.mark_suspect:
        raw = spec.mark_raw or spec.mark_name
        candidate = spec.mark_candidate
    if not raw:
        return
    draft.flags.append(
        OcrFlag(
            "mark_ocr_suspect",
            "Марка OCR сомнительная. Сырое чтение не нормализуется само, связь ждёт подтверждения.",
            suggested_value=candidate,
            details={"raw_mark": raw, "candidate_mark": candidate},
        )
    )


def _flag_unlinked_candidate(
    draft: OcrDraft,
    spec: SpecDraft,
    unlinked_steel_candidates: list[str] | None,
) -> None:
    if not draft.spec_grid or spec.mark_name or spec.mark_suspect:
        return
    details: dict[str, Any] = {"spec_mark": None}
    if spec.embed_kg is not None:
        details["spec_embed_kg"] = spec.embed_kg
    if unlinked_steel_candidates:
        details["steel_candidates"] = list(unlinked_steel_candidates)
    draft.flags.append(
        OcrFlag(
            "unlinked_candidate",
            "В спецификации нет марки. Таблицы не склеиваются по странице или штампу.",
            details=details,
        )
    )


def _flag_merged_spec_row(draft: OcrDraft, spec: SpecDraft) -> None:
    for row in spec.merged_rows:
        draft.flags.append(
            OcrFlag(
                "merged_spec_row",
                "В ячейке спецификации несколько чисел через пробел. Количество не склеивается.",
                details=row,
            )
        )


def _flag_mark_link_failed(draft: OcrDraft, steel: SteelDraft, spec: SpecDraft) -> None:
    raw = steel.mark_raw or spec.mark_raw or steel.mark_name or spec.mark_name
    if not raw:
        draft.flags.append(
            OcrFlag(
                "table_mark_missing",
                "Марка таблицы не прочитана. Ведомость стали на карточке есть, связь не собрана.",
            )
        )
    draft.flags.append(
        OcrFlag(
            "mark_link_failed",
            "Спецификация и ведомость не связаны по марке. Ложного отсутствия ведомости нет.",
            details={"raw_mark": raw},
        )
    )


def _flag_header_total(draft: OcrDraft, steel: SteelDraft) -> None:
    if steel.header_total_kg is not None:
        draft.flags.append(
            OcrFlag(
                "header_total",
                "Итог арматуры стоит в шапке, ячейка данных пустая.",
                suggested_value=steel.header_total_kg,
            )
        )


def _flag_empty_diameter(
    draft: OcrDraft,
    item: MarkDraft,
    steel: SteelDraft,
    spec: SpecDraft,
) -> None:
    if not steel.unmapped_kg:
        return
    leftover = [
        pair for pair in sorted(spec.diameters) if pair not in steel.mapped_diameters
    ]
    column_sum = sum(steel.qty_by_row.values()) + sum(
        item_kg["qty"] for item_kg in steel.unmapped_kg
    )
    expected = _armature_expected_kg(steel)
    sum_ok = expected is None or abs(column_sum - expected) <= STEEL_SUM_TOLERANCE_KG
    for unmapped in steel.unmapped_kg:
        suggested_row = None
        suggested_diameter = None
        steel_class = unmapped.get("steel_class")
        qty = float(unmapped["qty"])
        class_leftover = [pair for pair in leftover if pair[0] == steel_class]
        if spec.diameters and len(class_leftover) == 1 and sum_ok:
            candidate = class_leftover[0][1]
            if _diameter_fits_neighbors(steel, unmapped.get("column"), steel_class, candidate):
                suggested_diameter = candidate
                suggested_row = _STEEL_TEMPLATE_ROWS.get((steel_class, suggested_diameter))
                if suggested_row is not None:
                    item.suggested_qty_by_row[suggested_row] = qty
        draft.flags.append(
            OcrFlag(
                "empty_diameter",
                "Заголовок диаметра пустой. Число остаётся в колонке, диаметр не назначается сам.",
                suggested_value=(
                    {"template_row": suggested_row, "diameter_mm": suggested_diameter, "qty": qty}
                    if suggested_row is not None
                    else None
                ),
                details={
                    "column": unmapped["column"],
                    "qty": qty,
                    "steel_class": steel_class,
                    "mark_name": item.mark_name,
                },
            )
        )


def _diameter_fits_neighbors(
    steel: SteelDraft,
    column: Any,
    steel_class: str | None,
    diameter_mm: int,
) -> bool:
    if column is None or not steel_class:
        return True
    same = [
        item
        for item in steel.mapped_diameter_columns
        if item.get("steel_class") == steel_class
    ]
    left = [item for item in same if int(item["column"]) < int(column)]
    right = [item for item in same if int(item["column"]) > int(column)]
    if left and diameter_mm <= int(left[-1]["diameter_mm"]):
        return False
    if right and diameter_mm >= int(right[0]["diameter_mm"]):
        return False
    return True


def _flag_unmapped_steel_parts(draft: OcrDraft, steel: SteelDraft) -> None:
    if steel.embed_kg is not None:
        draft.flags.append(
            OcrFlag(
                "embed_suggested",
                "Закладные и прокат ведомости прочитаны. Строки шаблона и цены сами не назначаются.",
                suggested_value=steel.embed_kg,
                details={"steel_kg": steel.embed_kg},
            )
        )


def _skip_empty_qty_position(position: SpecPosition) -> bool:
    if position.qty is not None or position.is_concrete or position.is_product:
        return True
    lowered = position.name.lower().strip()
    if lowered in {"сборочные единицы", "материалы", "материалы:"} or lowered.startswith("материалы"):
        return True
    if _is_group_header(position) and position.unit_mass_kg is None:
        return True
    if (
        position.unit_mass_kg is None
        and position.total_kg is None
        and position.steel_class is None
        and not _is_assembly_name(position.name)
    ):
        return True
    return False


def _flag_empty_qty(draft: OcrDraft, spec: SpecDraft) -> None:
    for position in spec.positions:
        if _skip_empty_qty_position(position):
            continue
        if position.unit_mass_kg and position.unit_mass_kg > 0 and position.total_kg is not None:
            ratio = position.total_kg / position.unit_mass_kg
            nearest = round(ratio)
            if nearest >= 1 and abs(ratio - nearest) <= 0.05:
                draft.flags.append(
                    OcrFlag(
                        "empty_qty",
                        "Количество позиции пустое.",
                        suggested_value=nearest,
                        details={
                            "name": position.name,
                            "unit_mass_kg": position.unit_mass_kg,
                            "total_kg": position.total_kg,
                        },
                    )
                )
            else:
                draft.flags.append(
                    OcrFlag(
                        "empty_qty",
                        "Количество позиции пустое, целое частное не получилось.",
                        details={"name": position.name},
                    )
                )
        else:
            draft.flags.append(
                OcrFlag(
                    "empty_qty",
                    "Количество позиции пустое.",
                    details={"name": position.name},
                )
            )


def _flag_mass(draft: OcrDraft, spec: SpecDraft) -> None:
    if spec.concrete_m3 is None or spec.mass_kg_ocr is None:
        return
    expected = spec.concrete_m3 * CONCRETE_DENSITY_KG_M3
    if expected <= 0:
        return
    ocr_mass = spec.mass_kg_ocr
    suggested = expected
    scaled = ocr_mass * 1000.0
    if abs(scaled - expected) / expected <= MASS_MISMATCH_RATIO:
        suggested = scaled if abs(ocr_mass - expected) / expected > MASS_MISMATCH_RATIO else expected
    if abs(ocr_mass - expected) / expected > MASS_MISMATCH_RATIO:
        draft.flags.append(
            OcrFlag(
                "mass_mismatch",
                "Масса с чертежа не сходится с объёмом × 2500. В состав не записывается.",
                suggested_value=round(suggested, 3) if suggested != expected else round(expected, 3),
                details={
                    "ocr_mass_kg": ocr_mass,
                    "concrete_m3": spec.concrete_m3,
                    "expected_kg": round(expected, 3),
                },
            )
        )


def _flag_concrete_mass_swap(draft: OcrDraft, spec: SpecDraft) -> None:
    concrete = spec.concrete_m3
    mass = spec.mass_kg_ocr
    if concrete is None or mass is None:
        return
    if concrete > SWAP_MASS_LIKE_MIN or (mass < SWAP_MASS_LIKE_MIN and concrete < SWAP_MASS_LIKE_MIN):
        if concrete > SWAP_MASS_LIKE_MIN or mass < SWAP_MASS_LIKE_MIN:
            draft.flags.append(
                OcrFlag(
                    "concrete_mass_swap",
                    "Бетон похож на массу или масса похожа на объём. Поля местами не меняются.",
                    details={"concrete_m3": concrete, "mass_kg_ocr": mass},
                )
            )


def _flag_source_conflict(
    draft: OcrDraft,
    steel: SteelDraft,
    spec: SpecDraft,
    *,
    has_steel: bool,
    has_spec: bool,
) -> None:
    if not (has_steel and has_spec):
        return
    if steel.embed_kg is None or spec.embed_kg is None:
        return
    if abs(steel.embed_kg - spec.embed_kg) > EMBED_SOURCE_TOLERANCE_KG:
        draft.flags.append(
            OcrFlag(
                "source_conflict",
                "Закладные в ведомости и спецификации расходятся. Сторона не выбирается.",
                details={"steel_kg": steel.embed_kg, "spec_kg": spec.embed_kg},
            )
        )


@dataclass
class _SteelColumn:
    index: int
    kind: str
    steel_class: str | None = None
    diameter_mm: int | None = None
    header: str = ""


def _steel_columns(grid: list[list[str]], header_rows: list[int]) -> list[_SteelColumn]:
    width = max((len(row) for row in grid), default=0)
    columns: list[_SteelColumn] = []
    current_class: str | None = None
    section = "armature"
    embed_total_index: int | None = None
    armature_total_index: int | None = None
    armature_closed = False
    seen_product_a500 = False
    for index in range(width):
        texts = [_cell(grid[row], index) for row in header_rows]
        joined = " ".join(texts)
        lowered = joined.lower()
        if "закладн" in lowered or "прокат" in lowered:
            section = "embed"
            current_class = None
        elif "арматурн" in lowered and "издел" in lowered:
            section = "armature"
        if "всего" in lowered:
            section = "grand"
        found_class = _steel_class_from_text(joined)
        is_armature_total = _is_armature_total_column(grid, header_rows, index)
        # After the armature total, a second A500C / «Арматура класса» block is embed steel.
        # Merged «Изделия закладные» may sit several columns later on 23-col schedules.
        if (
            section == "armature"
            and armature_closed
            and not is_armature_total
            and (
                ("арматур" in lowered and "класс" in lowered)
                or (found_class == "A500C" and seen_product_a500)
            )
        ):
            section = "embed"
            current_class = None
        if found_class and section == "armature":
            current_class = found_class
            if found_class == "A500C":
                seen_product_a500 = True
        diameter = _diameter_from_header(_diameter_header_text(texts))
        if index == 0 or "марка" in lowered:
            columns.append(_SteelColumn(index, "mark"))
            continue
        if section == "grand" or ("всего" in lowered and diameter is None):
            columns.append(_SteelColumn(index, "grand_total"))
            continue
        if "итого" in lowered and diameter is None:
            if section == "embed":
                columns.append(_SteelColumn(index, "embed_subtotal"))
                embed_total_index = index
            elif is_armature_total:
                columns.append(_SteelColumn(index, "armature_total"))
                armature_total_index = index
                armature_closed = True
            else:
                columns.append(_SteelColumn(index, "subtotal", current_class, None))
            continue
        if section == "embed":
            columns.append(_SteelColumn(index, "embed", current_class, diameter))
            continue
        if diameter is not None and current_class:
            columns.append(_SteelColumn(index, "diameter", current_class, diameter))
            continue
        if current_class and _column_has_numeric_data(grid, header_rows, index) and diameter is None:
            columns.append(_SteelColumn(index, "empty_diameter", current_class, None))
            continue
        columns.append(_SteelColumn(index, "other", current_class, diameter))
    if embed_total_index is None:
        embed_cols = [col.index for col in columns if col.kind in {"embed", "embed_subtotal"}]
        if embed_cols:
            last = max(embed_cols)
            for col in columns:
                if col.index == last:
                    col.kind = "embed_total"
    else:
        for col in columns:
            if col.index == embed_total_index:
                col.kind = "embed_total"
    if armature_total_index is None:
        # Fallback: last armature 'Итого' before embeds.
        pass
    return columns


def _diameter_header_text(texts: list[str]) -> str:
    unit_tokens = {"кг", "kg"}
    for text in reversed(texts):
        if _diameter_from_header(text) is not None:
            return text
        stripped = (text or "").strip()
        if stripped and stripped.lower() not in unit_tokens:
            return stripped
    return " ".join(texts)


def _is_armature_total_column(grid: list[list[str]], header_rows: list[int], index: int) -> bool:
    # The armature total sits in its own column and is labelled Итого above the diameter row.
    labels = [_cell(grid[row], index).lower() for row in header_rows]
    if not any(label.strip() == "итого" or label.strip().startswith("итого") for label in labels):
        return False
    upper = labels[:-1]
    last = (labels[-1] if labels else "").strip()
    return any("итого" in label for label in upper) and last in {"", "итого"}


def _header_total(
    grid: list[list[str]],
    header_rows: list[int],
    columns: list[_SteelColumn],
) -> float | None:
    total_cols = [col.index for col in columns if col.kind in {"armature_total", "grand_total"}]
    # Also look at columns whose header contains Итого even if classified otherwise.
    for col in columns:
        texts = " ".join(_cell(grid[row], col.index) for row in header_rows)
        if col.kind == "armature_total" and col.index not in total_cols:
            total_cols.append(col.index)
        elif "итого" in texts.lower() and col.kind == "armature_total" and col.index not in total_cols:
            total_cols.append(col.index)
    data_start = (max(header_rows) + 1) if header_rows else 0
    for col in total_cols:
        data_empty = True
        for row in grid[data_start:]:
            if parse_qty_cell(_cell(row, col)) is not None:
                data_empty = False
                break
        if not data_empty:
            continue
        for row_idx in header_rows:
            value = parse_number(_cell(grid[row_idx], col))
            if value is not None:
                return value
            # Number may sit in a neighbouring header cell of the same band.
            for neighbour in (col - 1, col + 1):
                if neighbour < 0:
                    continue
                neighbour_text = _cell(grid[row_idx], neighbour).lower()
                if "итого" in neighbour_text or parse_number(_cell(grid[row_idx], neighbour)):
                    value = parse_number(_cell(grid[row_idx], neighbour))
                    if value is not None and "итого" in (
                        _cell(grid[row_idx], col) + " " + neighbour_text
                    ).lower():
                        return value
        # Combined header cell "Итого 132,7"
        for row_idx in header_rows:
            text = _cell(grid[row_idx], col)
            if "итого" in text.lower():
                value = parse_number(text)
                if value is not None:
                    return value
    # Search any header cell with Итого + number.
    for row_idx in header_rows:
        for cell in grid[row_idx]:
            if "итого" in cell.lower():
                value = parse_number(cell)
                if value is not None:
                    # Confirm the data cell under a total-like column is empty if possible.
                    return value
    return None


def _split_header_and_data(grid: list[list[str]]) -> tuple[list[int], list[list[str]]]:
    header_rows: list[int] = []
    data_rows: list[list[str]] = []
    seen_data = False
    for index, row in enumerate(grid):
        if not seen_data and _row_is_data(row):
            seen_data = True
        if seen_data:
            data_rows.append(row)
        else:
            header_rows.append(index)
    if not header_rows:
        header_rows = [0]
        data_rows = grid[1:]
    return header_rows, data_rows


def _row_is_data(row: list[str]) -> bool:
    if not row:
        return False
    if _row_is_header(row):
        return False
    if _extract_mark(" ".join(row)):
        return True
    numbers = sum(1 for cell in row[1:] if parse_qty_cell(cell) is not None)
    return numbers >= 3 and not any("итого" in (cell or "").lower() for cell in row)


def _row_is_header(row: list[str]) -> bool:
    blob = " ".join(cell or "" for cell in row)
    lowered = blob.lower()
    if any(
        token in lowered
        for token in (
            "марка элемента",
            "изделия арматур",
            "изделия закладн",
            "арматура класса",
            "гост",
        )
    ):
        return True
    if _extract_mark(blob):
        return False
    if _steel_class_from_text(blob) and not any(parse_qty_cell(cell) is not None for cell in row):
        return True
    diameter_headers = sum(1 for cell in row if _diameter_from_header(cell or "") is not None)
    return diameter_headers >= 2


def _spec_columns(grid: list[list[str]]) -> tuple[int, dict[str, int]]:
    for index, row in enumerate(grid[:4]):
        lowered = [cell.lower() for cell in row]
        joined = " ".join(lowered)
        if "наимен" in joined or "кол" in joined:
            cols: dict[str, int] = {}
            for col, text in enumerate(lowered):
                compact = text.replace(" ", "")
                if "наимен" in text:
                    cols["name"] = col
                elif compact.startswith("кол") or "кол." in text or "кол-" in compact:
                    cols["qty"] = col
                elif "массаед" in compact or "масса ед" in text:
                    cols["unit_mass"] = col
                elif "массаобщ" in compact or "общ" in text:
                    cols["total"] = col
                elif "примеч" in text:
                    cols["note"] = col
                elif compact in {"масса", "масса,кг", "масса,кг.", "массакг"} or (
                    "масса" in text and "ед" not in text and "общ" not in text and "примеч" not in text
                ):
                    cols["mass"] = col
            if "name" not in cols:
                # OCR sometimes shifts names into the extra column after designation.
                for col, text in enumerate(lowered):
                    if text.strip() == "" and col > 0:
                        cols.setdefault("name", col)
            if "name" not in cols:
                cols["name"] = 2 if len(row) > 2 else 0
            return index, cols
    return 0, {"name": 0, "qty": 1, "unit_mass": 2, "total": 3}


def _diameter_from_header(text: str) -> int | None:
    compact = text.replace(" ", "")
    if re.search(r"(?:\$66|066)\b", compact) or compact in {"$66", "066"}:
        return 6
    match = _DIAMETER_RE.search(text)
    if match:
        value = int(match.group(1))
        if value in _GOST_DIAMETERS:
            return value
        if value == 66:
            return 6
    # Bare diameter number in a short header cell, e.g. "10"
    stripped = text.strip()
    if stripped.isdigit() and int(stripped) in _GOST_DIAMETERS:
        return int(stripped)
    return None


def _steel_class_from_text(text: str) -> str | None:
    compact = (
        text.upper()
        .replace(" ", "")
        .replace("А", "A")
        .replace("С", "C")
        .replace("-", "")
    )
    if "A500" in compact:
        return "A500C"
    if "A240" in compact or "AI" == compact or compact.startswith("AI(") or "A1(" in compact:
        return "A240"
    if "A240" in compact or "АI" in text.upper() or "A-I" in text.upper() or "А-I" in text.upper():
        return "A240"
    if "25Г2С" in text.upper() or "25G2C" in compact or "AIII" in compact or "A400" in compact:
        return "AIII"
    if "BP1" in compact or "ВР1" in text.upper() or "ВР-1" in text.upper():
        return "VR1"
    if "A240" in compact:
        return "A240"
    # Cyrillic А240 after failed latin replace of mixed glyphs
    if "240" in compact and ("A" in compact or "А" in text):
        if "500" not in compact:
            return "A240"
    return None


def _class_and_diameter_from_name(name: str) -> tuple[str | None, int | None]:
    return _steel_class_from_text(name), _diameter_from_header(name)


def _extract_mark(text: str) -> str | None:
    match = _MARK_RE.search(text or "")
    if not match:
        return None
    mark = match.group(1).replace("–", "-").upper()
    # OCR often reads ПБ as ПВ on balcony schedules.
    if mark.startswith("ПВ"):
        mark = "ПБ" + mark[2:]
    return mark


def _extract_suspect_mark(text: str) -> tuple[str | None, str | None]:
    if _extract_mark(text or ""):
        return None, None
    match = _SUSPECT_MARK_RE.search(text or "")
    if not match:
        return None, None
    raw = match.group(1).replace("–", "-").upper()
    candidate = (
        raw.replace("З", "3")
        .replace("з", "3")
        .replace("Z", "3")
        .replace("z", "3")
    )
    if raw.startswith("ПВ"):
        raw = "ПБ" + raw[2:]
        candidate = "ПБ" + candidate[2:]
    return raw, candidate


def _row_mark_info(
    row: list[str], mark_col: int
) -> tuple[str | None, str | None, str | None]:
    cells = []
    if mark_col < len(row):
        cells.append(row[mark_col])
    cells.extend(cell for cell in row if cell not in cells)
    for cell in cells:
        found = _extract_mark(cell)
        if found:
            return found, found, None
    for cell in cells:
        raw, candidate = _extract_suspect_mark(cell)
        if raw:
            return None, raw, candidate
    return None, None, None


def _mark_from_row(row: list[str], mark_col: int) -> str | None:
    confirmed, raw, _candidate = _row_mark_info(row, mark_col)
    return confirmed or raw


def _capture_a500c_raw_columns(
    draft: SteelDraft,
    grid: list[list[str]],
    header_rows: list[int],
    columns: list[_SteelColumn],
    data_row: list[str],
) -> None:
    headers: list[str] = []
    weights: list[str] = []
    has_empty = False
    for col in columns:
        if col.kind not in {"diameter", "empty_diameter"}:
            continue
        if col.steel_class != "A500C":
            continue
        header_cells = [_cell(grid[row], col.index) for row in header_rows]
        header = header_cells[-1] if header_cells else ""
        headers.append(header)
        weights.append(_cell(data_row, col.index))
        if col.kind == "empty_diameter" or not (header or "").strip():
            has_empty = True
    draft.a500c_raw_headers = headers
    draft.a500c_raw_weights = weights
    draft.a500c_has_empty_header = has_empty


def _is_embed_name(name: str) -> bool:
    lowered = name.lower()
    return any(token in lowered for token in ("закладн", "мн ", "мн-", "зд"))


def _mass_from_notes(grid: list[list[str]], cols: dict[str, int] | None = None) -> float | None:
    note_col = None if cols is None else cols.get("note")
    mass_col = None if cols is None else cols.get("mass")
    rows = grid
    if note_col is not None or mass_col is not None:
        for row in rows:
            for col in (note_col, mass_col):
                mass = parse_mass_kg(_cell(row, col))
                if mass is not None and mass >= SWAP_MASS_LIKE_MIN and _cell_looks_like_mass_note(_cell(row, col)):
                    return mass
    for row in rows:
        for cell in row:
            if not _cell_looks_like_mass_note(cell):
                continue
            mass = parse_mass_kg(cell)
            if mass is not None and mass >= SWAP_MASS_LIKE_MIN:
                return mass
    return None


def _cell_looks_like_mass_note(text: str | None) -> bool:
    if not text:
        return False
    if _MASS_EQ_RE.search(text) or _MASS_UNIT_RE.search(text):
        return True
    return False


def _column_has_numeric_data(grid: list[list[str]], header_rows: list[int], index: int) -> bool:
    start = (max(header_rows) + 1) if header_rows else 0
    for row in grid[start:]:
        if parse_qty_cell(_cell(row, index)) is not None:
            return True
    return False


def _grid_blob(grid: list[list[str]]) -> str:
    return " ".join(cell.lower() for row in grid for cell in row)


def _cell(row: list[str], index: int | None) -> str:
    if index is None or index < 0 or index >= len(row):
        return ""
    return row[index] or ""
