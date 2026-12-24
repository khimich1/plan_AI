"""PDF page roles and table crops on a synthetic kit. Stamp does not assign a mark."""

from __future__ import annotations

from pathlib import Path

import pytest

from core.balcony_pdf_slice import classify_pdf_pages, crop_png_bytes, render_pdf_page_png
from tests.helpers.balcony_pdf_synth import (
    build_synthetic_balcony_pdf,
    build_vector_balcony_pdf,
    dejavu_available,
)

pytestmark = pytest.mark.skipif(not dejavu_available(), reason="DejaVuSans.ttf is required")


@pytest.fixture()
def kit_pdf(tmp_path: Path) -> Path:
    return build_synthetic_balcony_pdf(tmp_path / "kit.pdf")


def test_page_roles_letter_both_and_no_steel(kit_pdf: Path) -> None:
    pages = classify_pdf_pages(kit_pdf)
    assert [page.role for page in pages] == ["skip", "both", "no_steel"]
    letter, both, no_steel = pages
    assert letter.crops == []
    assert {crop.kind for crop in both.crops} == {"spec", "steel"}
    assert [crop.kind for crop in no_steel.crops] == ["spec"]
    assert all(page.stamp_excluded for page in pages)


def test_stamp_box_stays_outside_table_crops(kit_pdf: Path) -> None:
    pages = classify_pdf_pages(kit_pdf)
    both = pages[1]
    assert both.stamp_box is not None
    for crop in both.crops:
        assert not crop.box.intersects(both.stamp_box)


def test_vector_sheet_without_text_layer_finds_tables(tmp_path: Path) -> None:
    pdf = build_vector_balcony_pdf(tmp_path / "vector.pdf")
    pages = classify_pdf_pages(pdf)
    assert [page.role for page in pages] == ["both", "no_steel"]
    both, no_steel = pages
    assert {crop.kind for crop in both.crops} == {"spec", "steel"}
    assert [crop.kind for crop in no_steel.crops] == ["spec"]
    assert all(page.stamp_excluded for page in pages)
    assert both.stamp_box is not None
    for crop in both.crops:
        assert not crop.box.intersects(both.stamp_box)


def test_slice_png_does_not_need_ocr(kit_pdf: Path) -> None:
    pages = classify_pdf_pages(kit_pdf)
    both = pages[1]
    page_png = render_pdf_page_png(kit_pdf, both.page_number)
    spec = next(crop for crop in both.crops if crop.kind == "spec")
    png = crop_png_bytes(
        page_png,
        spec.box,
        page_w=both.width,
        page_h=both.height,
        dpi=120,
    )
    assert png.startswith(b"\x89PNG")
