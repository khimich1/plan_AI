"""Mark up a balcony card PDF and cut spec/steel crops. Does not run OCR or save composition."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from app.schemas.balcony_card import (
    BalconyPdfLayoutOut,
    BalconyPdfPageOut,
)
from app.services.balcony_card_ocr_service import BalconyCardOcrService
from app.services.balcony_card_service import (
    BalconyCardForbiddenError,
    BalconyCardNotFoundError,
    BalconyCardService,
)
from core.balcony_pdf_slice import (
    RENDER_DPI,
    BalconyPdfRenderError,
    BalconyPdfSliceError,
    classify_pdf_pages,
    crop_png_bytes,
    layout_as_dict,
    render_pdf_page_png,
)


class BalconyCardPdfSliceService:
    def __init__(
        self,
        cards: BalconyCardService,
        *,
        render_page=None,
        classify=None,
    ) -> None:
        self.cards = cards
        self.ocr = BalconyCardOcrService(cards)
        self._render_page = render_page or render_pdf_page_png
        self._classify = classify or classify_pdf_pages

    def get_layout(self, card_id: int) -> BalconyPdfLayoutOut:
        self.cards.get(card_id)
        stored = self._read_layout(card_id)
        if stored is not None:
            crops = self.ocr.list_crops(card_id)
            return BalconyPdfLayoutOut(
                pages=stored,
                crops=crops,
                composition_unchanged=True,
            )
        pdf_path = self._require_pdf(card_id)
        pages = self._classify_pages(pdf_path)
        return BalconyPdfLayoutOut(
            pages=[_page_out(page) for page in pages],
            crops=self.ocr.list_crops(card_id),
            composition_unchanged=True,
        )

    def slice_pdf(self, card_id: int, user: dict[str, Any]) -> BalconyPdfLayoutOut:
        self._require_admin(user)
        self.cards.get(card_id)
        pdf_path = self._require_pdf(card_id)
        pages = self._classify_pages(pdf_path)
        for page in pages:
            if not page.crops:
                continue
            page_png = self._render_page(pdf_path, page.page_number, dpi=RENDER_DPI)
            for crop in page.crops:
                png = crop_png_bytes(
                    page_png,
                    crop.box,
                    page_w=page.width,
                    page_h=page.height,
                    dpi=RENDER_DPI,
                )
                self.ocr.save_crop(
                    card_id,
                    content=png,
                    image_format="png",
                    kind=crop.kind,
                    mark_hint=None,
                    filename=f"p{page.page_number:02d}_{crop.kind}.png",
                    user=user,
                )
        self._write_layout(card_id, pages)
        # Saved composition stays independent of markup and crops.
        _ = self.cards.get(card_id)
        return BalconyPdfLayoutOut(
            pages=[_page_out(page) for page in pages],
            crops=self.ocr.list_crops(card_id),
            composition_unchanged=True,
        )

    def _classify_pages(self, pdf_path: Path):
        try:
            return self._classify(pdf_path)
        except BalconyPdfSliceError:
            raise
        except Exception as exc:
            raise BalconyPdfSliceError("Не удалось разметить страницы PDF.") from exc

    def _require_pdf(self, card_id: int) -> Path:
        try:
            path, _filename = self.cards.drawing_file(card_id)
        except BalconyCardNotFoundError as exc:
            raise BalconyCardNotFoundError("PDF не найден.") from exc
        return path

    def _layout_path(self, card_id: int) -> Path:
        root = self.cards.storage_dir.resolve()
        path = (self.cards.storage_dir / str(int(card_id)) / "pdf_layout.json").resolve()
        if not path.is_relative_to(root):
            raise BalconyPdfSliceError("Путь разметки выходит из каталога карточки.")
        return path

    def _write_layout(self, card_id: int, pages) -> None:
        path = self._layout_path(card_id)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(
            json.dumps(layout_as_dict(pages), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def _read_layout(self, card_id: int) -> list[BalconyPdfPageOut] | None:
        path = self._layout_path(card_id)
        if not path.is_file():
            return None
        payload = json.loads(path.read_text(encoding="utf-8"))
        return [BalconyPdfPageOut.model_validate(page) for page in payload.get("pages", [])]

    def _require_admin(self, user: dict[str, Any]) -> None:
        if user.get("role") != "admin":
            raise BalconyCardForbiddenError("Нарезка PDF доступна только администратору.")


def _page_out(page) -> BalconyPdfPageOut:
    return BalconyPdfPageOut(
        page_number=page.page_number,
        role=page.role,
        stamp_excluded=page.stamp_excluded,
        stamp_box=None if page.stamp_box is None else page.stamp_box.as_dict(),
        crops=[{"kind": crop.kind, "box": crop.box.as_dict()} for crop in page.crops],
    )


# Re-export render error for endpoint mapping.
PdfRenderError = BalconyPdfRenderError
PdfSliceError = BalconyPdfSliceError
