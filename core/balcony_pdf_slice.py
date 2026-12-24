"""Classify balcony PDF pages and crop spec/steel tables. Stamp does not assign a mark."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Literal

from pdfminer.high_level import extract_pages
from pdfminer.layout import LTLine, LTRect, LTTextContainer
from PIL import Image

PageRole = Literal["spec", "steel", "both", "no_steel", "skip"]
CropKind = Literal["spec", "steel"]

RENDER_DPI = 120
RENDER_TIMEOUT_SECONDS = 30
_PAD_PT = 10.0
_MIN_CROP_PX = 8


class BalconyPdfSliceError(Exception):
    """PDF layout or crop failed."""


class BalconyPdfRenderError(BalconyPdfSliceError):
    """Page rasterizer is missing or failed."""


@dataclass(frozen=True)
class PdfBox:
    x0: float
    y0: float
    x1: float
    y1: float

    def padded(self, pad: float, page_w: float, page_h: float) -> PdfBox:
        return PdfBox(
            max(0.0, self.x0 - pad),
            max(0.0, self.y0 - pad),
            min(page_w, self.x1 + pad),
            min(page_h, self.y1 + pad),
        )

    def intersects(self, other: PdfBox) -> bool:
        return not (
            self.x1 <= other.x0
            or other.x1 <= self.x0
            or self.y1 <= other.y0
            or other.y1 <= self.y0
        )

    def as_dict(self) -> dict[str, float]:
        return {"x0": self.x0, "y0": self.y0, "x1": self.x1, "y1": self.y1}


@dataclass
class TextItem:
    text: str
    box: PdfBox


@dataclass
class PageCrop:
    kind: CropKind
    box: PdfBox


@dataclass
class PageLayout:
    page_number: int
    role: PageRole
    width: float
    height: float
    crops: list[PageCrop] = field(default_factory=list)
    stamp_box: PdfBox | None = None
    stamp_excluded: bool = True


def classify_pdf_pages(pdf_path: Path) -> list[PageLayout]:
    """Assign a role to each page from the text layer. Stamp is not a mark source."""
    layouts: list[PageLayout] = []
    try:
        pages = list(extract_pages(str(pdf_path)))
    except Exception as exc:  # pdfminer raises many parse errors
        raise BalconyPdfSliceError("Не удалось прочитать PDF комплекта.") from exc
    if not pages:
        raise BalconyPdfSliceError("В PDF нет страниц.")
    for index, page in enumerate(pages, start=1):
        layouts.append(_layout_page(index, page))
    return layouts


def render_pdf_page_png(pdf_path: Path, page_number: int, *, dpi: int = RENDER_DPI) -> bytes:
    """Rasterize one PDF page with system pdftoppm. No new pip dependency."""
    binary = shutil.which("pdftoppm")
    if not binary:
        raise BalconyPdfRenderError(
            "Нарезка PDF требует pdftoppm. Ручной кроп PNG/JPEG остаётся доступен."
        )
    with tempfile.TemporaryDirectory(prefix="balcony-pdf-") as tmp:
        prefix = Path(tmp) / "page"
        command = [
            binary,
            "-png",
            "-r",
            str(int(dpi)),
            "-f",
            str(int(page_number)),
            "-l",
            str(int(page_number)),
            "-singlefile",
            str(pdf_path),
            str(prefix),
        ]
        try:
            completed = subprocess.run(
                command,
                check=False,
                capture_output=True,
                timeout=RENDER_TIMEOUT_SECONDS,
            )
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise BalconyPdfRenderError("Не удалось отрисовать страницу PDF.") from exc
        png_path = prefix.with_suffix(".png")
        if completed.returncode != 0 or not png_path.is_file():
            raise BalconyPdfRenderError("Не удалось отрисовать страницу PDF.")
        return png_path.read_bytes()


def crop_png_bytes(page_png: bytes, box: PdfBox, *, page_w: float, page_h: float, dpi: int) -> bytes:
    """Cut a table crop from a rendered page. Coordinates are PDF points, origin bottom-left."""
    image = Image.open(BytesIO(page_png))
    scale = float(dpi) / 72.0
    left = int(round(box.x0 * scale))
    right = int(round(box.x1 * scale))
    top = int(round((page_h - box.y1) * scale))
    bottom = int(round((page_h - box.y0) * scale))
    left = max(0, min(left, image.width - 1))
    right = max(left + 1, min(right, image.width))
    top = max(0, min(top, image.height - 1))
    bottom = max(top + 1, min(bottom, image.height))
    if right - left < _MIN_CROP_PX or bottom - top < _MIN_CROP_PX:
        raise BalconyPdfSliceError("Рамка таблицы слишком мала для кропа.")
    cropped = image.crop((left, top, right, bottom))
    buffer = BytesIO()
    cropped.save(buffer, format="PNG")
    return buffer.getvalue()


def layout_as_dict(pages: list[PageLayout]) -> dict:
    return {
        "pages": [
            {
                "page_number": page.page_number,
                "role": page.role,
                "stamp_excluded": page.stamp_excluded,
                "stamp_box": None if page.stamp_box is None else page.stamp_box.as_dict(),
                "crops": [
                    {"kind": crop.kind, "box": crop.box.as_dict()}
                    for crop in page.crops
                ],
            }
            for page in pages
        ]
    }


def _layout_page(page_number: int, page: object) -> PageLayout:
    width = float(page.bbox[2] - page.bbox[0])  # type: ignore[attr-defined]
    height = float(page.bbox[3] - page.bbox[1])  # type: ignore[attr-defined]
    items = _text_items(page)
    role = _page_role(items)
    stamp_items = [item for item in items if _is_stamp_text(item.text)]
    stamp_box = _union_boxes([item.box for item in stamp_items]) if stamp_items else None
    crops: list[PageCrop] = []
    if role in {"spec", "both", "no_steel"}:
        spec_box = _table_box(items, kind="spec", page_w=width, page_h=height, stamp_box=stamp_box)
        if spec_box is not None:
            crops.append(PageCrop("spec", spec_box))
    if role in {"steel", "both"}:
        steel_box = _table_box(items, kind="steel", page_w=width, page_h=height, stamp_box=stamp_box)
        if steel_box is not None:
            crops.append(PageCrop("steel", steel_box))
    # Drawing sheets of a KJ kit are often vectors without a text layer.
    if role == "skip" and not crops and _looks_like_drawing_sheet(width, height, items):
        role, crops, stamp_box = _vector_page_layout(page, width, height)
    stamp_excluded = all(
        stamp_box is None or not crop.box.intersects(stamp_box) for crop in crops
    )
    return PageLayout(
        page_number=page_number,
        role=role,
        width=width,
        height=height,
        crops=crops,
        stamp_box=stamp_box,
        stamp_excluded=stamp_excluded,
    )


def _text_items(page: object) -> list[TextItem]:
    items: list[TextItem] = []
    for element in page:  # type: ignore[attr-defined]
        if not isinstance(element, LTTextContainer):
            continue
        text = " ".join(element.get_text().split())
        if not text:
            continue
        x0, y0, x1, y1 = element.bbox
        items.append(TextItem(text=text, box=PdfBox(float(x0), float(y0), float(x1), float(y1))))
    return items


def _page_role(items: list[TextItem]) -> PageRole:
    blob = " ".join(item.text for item in items).lower()
    has_spec = "спецификац" in blob
    has_steel = "расхода стали" in blob or "ведомость расхода стали" in blob
    if has_spec and has_steel:
        return "both"
    if has_spec:
        return "no_steel"
    if has_steel:
        return "steel"
    return "skip"


def _is_stamp_text(text: str) -> bool:
    lowered = text.lower()
    markers = ("штамп", "разраб", "н.контр", "н. контр", "инв. №", "инв.№")
    return any(marker in lowered for marker in markers)


def _is_spec_text(text: str) -> bool:
    return "спецификац" in text.lower()


def _is_steel_text(text: str) -> bool:
    lowered = text.lower()
    return "расхода стали" in lowered or "ведомость расхода стали" in lowered


def _table_box(
    items: list[TextItem],
    *,
    kind: CropKind,
    page_w: float,
    page_h: float,
    stamp_box: PdfBox | None,
) -> PdfBox | None:
    seeds = [
        item
        for item in items
        if (_is_spec_text(item.text) if kind == "spec" else _is_steel_text(item.text))
    ]
    if not seeds:
        return None
    seed_box = _union_boxes([item.box for item in seeds])
    if seed_box is None:
        return None
    cluster = [
        item
        for item in items
        if not _is_stamp_text(item.text) and _belongs_to_cluster(item, seed_box, kind, page_w)
    ]
    box = _union_boxes([item.box for item in cluster]) or seed_box
    box = box.padded(_PAD_PT, page_w, page_h)
    if stamp_box is not None:
        box = _clip_away_from_stamp(box, stamp_box)
    if box.x1 - box.x0 < 4 or box.y1 - box.y0 < 4:
        return None
    return box


def _belongs_to_cluster(item: TextItem, seed: PdfBox, kind: CropKind, page_w: float) -> bool:
    cx = (item.box.x0 + item.box.x1) / 2.0
    cy = (item.box.y0 + item.box.y1) / 2.0
    seed_cx = (seed.x0 + seed.x1) / 2.0
    if kind == "spec":
        same_side = (seed_cx >= page_w * 0.5 and cx >= page_w * 0.5) or (
            seed_cx < page_w * 0.5 and cx < page_w * 0.5
        )
        return same_side and abs(cx - seed_cx) <= page_w * 0.45
    # Steel schedule sits in a horizontal band near its title.
    return abs(cy - ((seed.y0 + seed.y1) / 2.0)) <= 80.0 or (
        item.box.y0 <= seed.y1 + 24.0 and item.box.y1 >= seed.y0 - 24.0
    )


def _union_boxes(boxes: list[PdfBox]) -> PdfBox | None:
    if not boxes:
        return None
    return PdfBox(
        min(box.x0 for box in boxes),
        min(box.y0 for box in boxes),
        max(box.x1 for box in boxes),
        max(box.y1 for box in boxes),
    )


def _clip_away_from_stamp(box: PdfBox, stamp: PdfBox) -> PdfBox:
    if not box.intersects(stamp):
        return box
    box_cx = (box.x0 + box.x1) / 2.0
    stamp_cx = (stamp.x0 + stamp.x1) / 2.0
    # Spec sits above the stamp: cut the bottom, do not shrink the table to a sliver.
    if stamp.y1 <= box.y0 + (box.y1 - box.y0) * 0.45 and abs(stamp_cx - box_cx) < (box.x1 - box.x0) * 0.6:
        return PdfBox(box.x0, max(box.y0, stamp.y1 + 2.0), box.x1, box.y1)
    clipped = box
    if stamp.x0 > box.x0 and stamp.x0 < box.x1:
        clipped = PdfBox(clipped.x0, clipped.y0, min(clipped.x1, stamp.x0 - 2.0), clipped.y1)
    if stamp.y1 > clipped.y0 and stamp.y1 < clipped.y1 and clipped.intersects(stamp):
        clipped = PdfBox(clipped.x0, max(clipped.y0, stamp.y1 + 2.0), clipped.x1, clipped.y1)
    return clipped


def _looks_like_drawing_sheet(width: float, height: float, items: list[TextItem]) -> bool:
    blob = " ".join(item.text for item in items).lower()
    if "просим вас" in blob or "коммерческое предложение" in blob:
        return False
    return min(width, height) >= 800.0 and width > height


def _vector_page_layout(
    page: object,
    width: float,
    height: float,
) -> tuple[PageRole, list[PageCrop], PdfBox | None]:
    hs, vs = _axis_lines(page)
    spec_box = _vector_spec_box(vs, width, height, stamp_box=None)
    stamp_box = _vector_stamp_box(hs, vs, width, height, spec_box)
    if spec_box is not None and stamp_box is not None:
        spec_box = _clip_away_from_stamp(spec_box, stamp_box)
        if spec_box.y1 - spec_box.y0 < height * 0.2:
            spec_box = None
    steel_box = _vector_steel_box(hs, width, height, stamp_box, spec_box)
    crops: list[PageCrop] = []
    if spec_box is not None:
        crops.append(PageCrop("spec", spec_box))
    if steel_box is not None:
        crops.append(PageCrop("steel", steel_box))
    if spec_box is not None and steel_box is not None:
        role: PageRole = "both"
    elif spec_box is not None:
        role = "no_steel"
    elif steel_box is not None:
        role = "steel"
    else:
        role = "skip"
    return role, crops, stamp_box


def _axis_lines(page: object) -> tuple[list[tuple[float, float, float, float]], list[tuple[float, float, float, float]]]:
    hs: list[tuple[float, float, float, float]] = []
    vs: list[tuple[float, float, float, float]] = []
    for element in page:  # type: ignore[attr-defined]
        if isinstance(element, LTLine):
            x0, y0, x1, y1 = (float(v) for v in element.bbox)
            if abs(y1 - y0) <= 1.5 and abs(x1 - x0) >= 8:
                hs.append((min(x0, x1), max(x0, x1), (y0 + y1) / 2.0, abs(x1 - x0)))
            elif abs(x1 - x0) <= 1.5 and abs(y1 - y0) >= 8:
                vs.append(((x0 + x1) / 2.0, min(y0, y1), max(y0, y1), abs(y1 - y0)))
        elif isinstance(element, LTRect):
            x0, y0, x1, y1 = (float(v) for v in element.bbox)
            if x1 - x0 >= 8:
                hs.append((x0, x1, y0, x1 - x0))
                hs.append((x0, x1, y1, x1 - x0))
            if y1 - y0 >= 8:
                vs.append((x0, y0, y1, y1 - y0))
                vs.append((x1, y0, y1, y1 - y0))
    return hs, vs


def _vector_stamp_box(
    hs: list[tuple[float, float, float, float]],
    vs: list[tuple[float, float, float, float]],
    width: float,
    height: float,
    spec_box: PdfBox | None,
) -> PdfBox | None:
    left = spec_box.x0 - 8.0 if spec_box is not None else width * 0.72
    band_v = [v for v in vs if v[0] >= left and v[2] < height * 0.16 and v[0] < width - 12]
    band_h = [h for h in hs if h[2] < height * 0.16 and h[0] >= left - 4]
    if len(band_v) < 3 or len(band_h) < 2:
        return None
    return PdfBox(
        min(v[0] for v in band_v),
        min(min(v[1] for v in band_v), min(h[2] for h in band_h)),
        max(max(v[0] for v in band_v), max(h[1] for h in band_h)),
        max(max(v[2] for v in band_v), max(h[2] for h in band_h)),
    ).padded(4.0, width, height)


def _vector_spec_box(
    vs: list[tuple[float, float, float, float]],
    width: float,
    height: float,
    stamp_box: PdfBox | None,
) -> PdfBox | None:
    inner = [v for v in vs if width * 0.66 < v[0] < width - 12]
    if len(inner) < 4:
        return None
    columns = _dense_or_tall_columns(inner, height)
    columns = _rightmost_column_cluster(columns)
    if not columns:
        return None
    spec_x0 = float(min(columns))
    spec_x1 = min(width - 8.0, float(max(columns) + 12))
    spec_vs = [v for v in inner if spec_x0 - 6 <= v[0] <= spec_x1 + 6]
    stamp_top = stamp_box.y1 if stamp_box is not None else height * 0.11
    above = [v for v in spec_vs if v[2] > stamp_top + 8]
    if len(above) < 4:
        return None
    box = PdfBox(
        spec_x0,
        max(stamp_top + 2.0, min(v[1] for v in above)),
        spec_x1,
        max(v[2] for v in above),
    ).padded(6.0, width, height)
    if stamp_box is not None:
        box = _clip_away_from_stamp(box, stamp_box)
    if box.y1 - box.y0 < height * 0.2 or box.x1 - box.x0 < width * 0.12:
        return None
    return box


def _dense_or_tall_columns(
    lines: list[tuple[float, float, float, float]],
    page_h: float,
) -> list[int]:
    bins: dict[int, list[tuple[float, float, float, float]]] = {}
    for line in lines:
        bins.setdefault(int(line[0] // 10) * 10, []).append(line)
    if not bins:
        return []
    peak = max(len(group) for group in bins.values())
    chosen: list[int] = []
    for x, group in bins.items():
        coverage = sum(item[3] for item in group)
        if len(group) >= max(8, int(peak * 0.4)) or coverage >= page_h * 0.28:
            chosen.append(x)
    return chosen


def _rightmost_column_cluster(columns: list[int]) -> list[int]:
    if not columns:
        return []
    ordered = sorted(columns)
    cluster = [ordered[-1]]
    for x in reversed(ordered[:-1]):
        if cluster[0] - x <= 190:
            cluster.insert(0, x)
        else:
            break
    return cluster


def _vector_steel_box(
    hs: list[tuple[float, float, float, float]],
    width: float,
    height: float,
    stamp_box: PdfBox | None,
    spec_box: PdfBox | None,
) -> PdfBox | None:
    if spec_box is None:
        return None
    steel_h = [
        line
        for line in hs
        if line[2] < height * 0.18
        and line[3] > width * 0.25
        and line[3] < width * 0.7
        and line[1] < width * 0.80
        and line[0] < width * 0.45
        and line[0] > 40
    ]
    if stamp_box is not None:
        steel_h = [line for line in steel_h if line[0] < stamp_box.x0 - 4.0]
    if len(steel_h) < 3:
        return None
    box = PdfBox(
        min(line[0] for line in steel_h),
        min(line[2] for line in steel_h),
        max(line[1] for line in steel_h),
        max(line[2] for line in steel_h),
    ).padded(6.0, width, height)
    if stamp_box is not None:
        box = _clip_away_from_stamp(box, stamp_box)
    if box.intersects(spec_box):
        box = PdfBox(box.x0, box.y0, min(box.x1, spec_box.x0 - 2.0), box.y1)
    if box.x1 - box.x0 < width * 0.18 or box.y1 - box.y0 < 12:
        return None
    return box
