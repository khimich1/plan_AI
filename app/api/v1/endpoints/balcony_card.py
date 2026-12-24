"""HTTP API карточки балкона «Инд изд»."""

from __future__ import annotations

from json import JSONDecodeError
from urllib.parse import quote

from fastapi import (
    APIRouter,
    Depends,
    File,
    Form,
    HTTPException,
    Query,
    Request,
    UploadFile,
    status,
)
from fastapi.responses import FileResponse, Response
from pydantic import ValidationError

from app.core.http_errors import (
    MSG_NOT_FOUND,
    MSG_VALIDATION,
    raise_not_found_client_error,
    raise_unprocessable_client_error,
)
from app.core.settings import get_settings
from app.dependencies.auth import REQUIRE_ADMIN_OR_MANAGER, require_roles
from app.dependencies.services import get_balcony_card_service
from app.schemas.balcony_card import (
    BalconyCardAdminPatch,
    BalconyCardCreate,
    BalconyCardDetail,
    BalconyCardListItem,
    BalconyCardManagerPatch,
    BalconyCardStatusIn,
    BalconyCropOut,
    BalconyOcrApplyOut,
    BalconyOcrDraftOut,
    BalconyOcrStoredIn,
    BalconyPdfLayoutOut,
)
from app.services.balcony_card_ocr_service import (
    BalconyCardOcrService,
    BalconyOcrDisabledError,
    BalconyOcrKeyMissingError,
    BalconyOcrUpstreamError,
    BalconyOcrValidationError,
)
from app.services.balcony_card_pdf_slice_service import (
    BalconyCardPdfSliceService,
    PdfRenderError,
    PdfSliceError,
)
from app.services.balcony_card_service import (
    BalconyCardForbiddenError,
    BalconyCardNotFoundError,
    BalconyCardService,
    BalconyCardValidationError,
)
from app.services.commercial_upload_validation import (
    detect_upload_format,
    read_upload_file_capped,
    require_pdf_bytes,
)

router = APIRouter(prefix="/balcony-cards", tags=["balcony-cards"])

_XLSX_MEDIA = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_PDF_MEDIA = "application/pdf"
_MANAGER_PATCH_KEYS = frozenset({"amo_deal_id"})


def _raise_ocr_http(exc: Exception, *, where: str) -> None:
    if isinstance(exc, BalconyCardNotFoundError):
        raise_not_found_client_error(
            exc,
            where=where,
            detail=str(exc) or MSG_NOT_FOUND,
        )
    if isinstance(exc, BalconyCardForbiddenError):
        raise HTTPException(status_code=status.HTTP_403_FORBIDDEN, detail=str(exc)) from None
    if isinstance(exc, (BalconyOcrDisabledError, BalconyOcrKeyMissingError)):
        raise HTTPException(
            status_code=status.HTTP_503_SERVICE_UNAVAILABLE,
            detail=str(exc),
        ) from None
    if isinstance(exc, BalconyOcrValidationError):
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail=str(exc) or MSG_VALIDATION,
        ) from None
    if isinstance(exc, PdfRenderError):
        raise HTTPException(
            status_code=status.HTTP_503_SERVICE_UNAVAILABLE,
            detail=str(exc),
        ) from None
    if isinstance(exc, PdfSliceError):
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail=str(exc) or MSG_VALIDATION,
        ) from None
    if isinstance(exc, BalconyOcrUpstreamError):
        raise HTTPException(
            status_code=status.HTTP_502_BAD_GATEWAY,
            detail=str(exc),
        ) from None
    raise exc


def _read_crop_bytes(raw: bytes) -> str:
    if not raw:
        raise HTTPException(status_code=status.HTTP_400_BAD_REQUEST, detail="Пустой файл.")
    image_format = detect_upload_format(raw)
    if image_format not in {"png", "jpeg"}:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Нужен кроп PNG или JPEG.",
        )
    return image_format


@router.get("", response_model=list[BalconyCardListItem])
def list_balcony_cards(
    amo_deal_id: str | None = Query(default=None),
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> list[BalconyCardListItem]:
    del user
    return service.list_cards(amo_deal_id)


@router.post("", response_model=BalconyCardDetail, status_code=status.HTTP_201_CREATED)
def create_balcony_card(
    payload: BalconyCardCreate,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyCardDetail:
    return service.create(payload, user)


@router.get("/{card_id}", response_model=BalconyCardDetail)
def get_balcony_card(
    card_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyCardDetail:
    del user
    try:
        return service.get(card_id)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.get_balcony_card",
            detail=str(exc) or MSG_NOT_FOUND,
        )


@router.patch("/{card_id}", response_model=BalconyCardDetail)
async def patch_balcony_card(
    card_id: int,
    request: Request,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyCardDetail:
    try:
        body = await request.json()
    except JSONDecodeError:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail=MSG_VALIDATION,
        ) from None
    if not isinstance(body, dict):
        raise HTTPException(status_code=status.HTTP_422_UNPROCESSABLE_ENTITY, detail=MSG_VALIDATION)
    try:
        if user.get("role") == "manager":
            extra = set(body) - _MANAGER_PATCH_KEYS
            if extra:
                raise BalconyCardForbiddenError("Менеджер может менять только номер сделки.")
            payload = BalconyCardManagerPatch.model_validate(body)
            return service.patch_manager(card_id, payload, user)
        payload_admin = BalconyCardAdminPatch.model_validate(body)
        return service.patch_admin(card_id, payload_admin, user)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.patch_balcony_card",
            detail=str(exc) or MSG_NOT_FOUND,
        )
    except BalconyCardForbiddenError as exc:
        raise HTTPException(status_code=status.HTTP_403_FORBIDDEN, detail=str(exc)) from None
    except BalconyCardValidationError as exc:
        raise_unprocessable_client_error(
            exc,
            where="balcony_card.patch_balcony_card",
            detail=str(exc) or MSG_VALIDATION,
        )
    except ValidationError as exc:
        raise HTTPException(
            status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
            detail=MSG_VALIDATION,
        ) from exc


@router.post("/{card_id}/drawing", response_model=BalconyCardDetail)
async def upload_balcony_drawing(
    card_id: int,
    file: UploadFile = File(...),
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyCardDetail:
    raw = await read_upload_file_capped(file, max_bytes=get_settings().commercial_upload_max_bytes)
    require_pdf_bytes(raw)
    try:
        return service.save_drawing(
            card_id,
            filename=file.filename or "drawing.pdf",
            content=raw,
            user=user,
        )
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.upload_balcony_drawing",
            detail=str(exc) or MSG_NOT_FOUND,
        )
    except BalconyCardForbiddenError as exc:
        raise HTTPException(status_code=status.HTTP_403_FORBIDDEN, detail=str(exc)) from None
    except BalconyCardValidationError as exc:
        raise_unprocessable_client_error(
            exc,
            where="balcony_card.upload_balcony_drawing",
            detail=str(exc) or MSG_VALIDATION,
        )


@router.get("/{card_id}/drawing")
def download_balcony_drawing(
    card_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> FileResponse:
    del user
    try:
        path, filename = service.drawing_file(card_id)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.download_balcony_drawing",
            detail=str(exc) or MSG_NOT_FOUND,
        )
    except BalconyCardValidationError as exc:
        raise_unprocessable_client_error(
            exc,
            where="balcony_card.download_balcony_drawing",
            detail=str(exc) or MSG_VALIDATION,
        )
    quoted = quote(filename)
    return FileResponse(
        path,
        media_type=_PDF_MEDIA,
        filename=filename,
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quoted}"},
    )


@router.post("/{card_id}/status", response_model=BalconyCardDetail)
def change_balcony_status(
    card_id: int,
    payload: BalconyCardStatusIn,
    user: dict = Depends(require_roles("admin")),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyCardDetail:
    try:
        return service.change_status(card_id, payload.status, user)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.change_balcony_status",
            detail=str(exc) or MSG_NOT_FOUND,
        )
    except BalconyCardForbiddenError as exc:
        raise HTTPException(status_code=status.HTTP_403_FORBIDDEN, detail=str(exc)) from None
    except BalconyCardValidationError as exc:
        raise_unprocessable_client_error(
            exc,
            where="balcony_card.change_balcony_status",
            detail=str(exc) or MSG_VALIDATION,
        )


@router.get("/{card_id}/xlsx")
def download_balcony_xlsx(
    card_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> Response:
    del user
    try:
        payload, filename = service.export_xlsx(card_id)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.download_balcony_xlsx",
            detail=str(exc) or MSG_NOT_FOUND,
        )
    except BalconyCardValidationError as exc:
        raise_unprocessable_client_error(
            exc,
            where="balcony_card.download_balcony_xlsx",
            detail=str(exc) or MSG_VALIDATION,
        )
    quoted = quote(filename)
    return Response(
        content=payload,
        media_type=_XLSX_MEDIA,
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quoted}"},
    )


@router.get("/{card_id}/pdf-layout", response_model=BalconyPdfLayoutOut)
def get_balcony_pdf_layout(
    card_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyPdfLayoutOut:
    del user
    slicer = BalconyCardPdfSliceService(service)
    try:
        return slicer.get_layout(card_id)
    except (
        BalconyCardNotFoundError,
        PdfSliceError,
        PdfRenderError,
    ) as exc:
        _raise_ocr_http(exc, where="balcony_card.get_balcony_pdf_layout")
        raise


@router.post("/{card_id}/pdf-slice", response_model=BalconyPdfLayoutOut)
def slice_balcony_pdf(
    card_id: int,
    user: dict = Depends(require_roles("admin")),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyPdfLayoutOut:
    slicer = BalconyCardPdfSliceService(service)
    try:
        return slicer.slice_pdf(card_id, user)
    except (
        BalconyCardNotFoundError,
        BalconyCardForbiddenError,
        PdfSliceError,
        PdfRenderError,
    ) as exc:
        _raise_ocr_http(exc, where="balcony_card.slice_balcony_pdf")
        raise


@router.post("/{card_id}/crops", response_model=BalconyCropOut, status_code=status.HTTP_201_CREATED)
async def upload_balcony_crop(
    card_id: int,
    file: UploadFile = File(...),
    kind: str = Form(...),
    mark_hint: str | None = Form(default=None),
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyCropOut:
    raw = await read_upload_file_capped(file, max_bytes=get_settings().commercial_upload_max_bytes)
    image_format = _read_crop_bytes(raw)
    ocr = BalconyCardOcrService(service)
    try:
        return ocr.save_crop(
            card_id,
            content=raw,
            image_format=image_format,
            kind=kind,
            mark_hint=mark_hint,
            filename=file.filename,
            user=user,
        )
    except (
        BalconyCardNotFoundError,
        BalconyCardForbiddenError,
        BalconyOcrValidationError,
    ) as exc:
        _raise_ocr_http(exc, where="balcony_card.upload_balcony_crop")
        raise


@router.get("/{card_id}/crops", response_model=list[BalconyCropOut])
def list_balcony_crops(
    card_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> list[BalconyCropOut]:
    del user
    ocr = BalconyCardOcrService(service)
    try:
        return ocr.list_crops(card_id)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.list_balcony_crops",
            detail=str(exc) or MSG_NOT_FOUND,
        )


@router.get("/{card_id}/crops/{crop_id}")
def download_balcony_crop(
    card_id: int,
    crop_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> FileResponse:
    del user
    ocr = BalconyCardOcrService(service)
    try:
        path, filename, media_type = ocr.crop_file(card_id, crop_id)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.download_balcony_crop",
            detail=str(exc) or MSG_NOT_FOUND,
        )
    quoted = quote(filename)
    return FileResponse(
        path,
        media_type=media_type,
        filename=filename,
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quoted}"},
    )


@router.delete("/{card_id}/crops/{crop_id}", status_code=status.HTTP_204_NO_CONTENT)
def delete_balcony_crop(
    card_id: int,
    crop_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> Response:
    ocr = BalconyCardOcrService(service)
    try:
        ocr.delete_crop(card_id, crop_id, user)
    except (
        BalconyCardNotFoundError,
        BalconyCardForbiddenError,
    ) as exc:
        _raise_ocr_http(exc, where="balcony_card.delete_balcony_crop")
        raise
    return Response(status_code=status.HTTP_204_NO_CONTENT)


@router.post("/{card_id}/ocr", response_model=BalconyOcrDraftOut)
async def recognize_balcony_crop(
    card_id: int,
    file: UploadFile = File(...),
    kind: str = Form(...),
    mark_hint: str | None = Form(default=None),
    user: dict = Depends(require_roles("admin")),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyOcrDraftOut:
    raw = await read_upload_file_capped(file, max_bytes=get_settings().commercial_upload_max_bytes)
    image_format = _read_crop_bytes(raw)
    ocr = BalconyCardOcrService(service)
    try:
        return ocr.recognize_crop(
            card_id,
            content=raw,
            image_format=image_format,
            kind=kind,  # type: ignore[arg-type]
            mark_hint=mark_hint,
            user=user,
            filename=file.filename,
        )
    except (
        BalconyCardNotFoundError,
        BalconyCardForbiddenError,
        BalconyOcrDisabledError,
        BalconyOcrKeyMissingError,
        BalconyOcrValidationError,
        BalconyOcrUpstreamError,
    ) as exc:
        _raise_ocr_http(exc, where="balcony_card.recognize_balcony_crop")
        raise


@router.post("/{card_id}/ocr-stored", response_model=BalconyOcrDraftOut)
def recognize_stored_balcony_crops(
    card_id: int,
    payload: BalconyOcrStoredIn = BalconyOcrStoredIn(),
    user: dict = Depends(require_roles("admin")),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyOcrDraftOut:
    ocr = BalconyCardOcrService(service)
    crop_ids = None if payload is None else payload.crop_ids
    try:
        return ocr.recognize_stored(card_id, crop_ids=crop_ids, user=user)
    except (
        BalconyCardNotFoundError,
        BalconyCardForbiddenError,
        BalconyOcrDisabledError,
        BalconyOcrKeyMissingError,
        BalconyOcrValidationError,
        BalconyOcrUpstreamError,
    ) as exc:
        _raise_ocr_http(exc, where="balcony_card.recognize_stored_balcony_crops")
        raise


@router.get("/{card_id}/ocr-draft", response_model=BalconyOcrDraftOut)
def get_balcony_ocr_draft(
    card_id: int,
    user: dict = Depends(REQUIRE_ADMIN_OR_MANAGER),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyOcrDraftOut:
    del user
    ocr = BalconyCardOcrService(service)
    try:
        return ocr.get_draft(card_id)
    except BalconyCardNotFoundError as exc:
        raise_not_found_client_error(
            exc,
            where="balcony_card.get_balcony_ocr_draft",
            detail=str(exc) or MSG_NOT_FOUND,
        )


@router.post("/{card_id}/ocr-draft/apply", response_model=BalconyOcrApplyOut)
def apply_balcony_ocr_draft(
    card_id: int,
    user: dict = Depends(require_roles("admin")),
    service: BalconyCardService = Depends(get_balcony_card_service),
) -> BalconyOcrApplyOut:
    ocr = BalconyCardOcrService(service)
    try:
        return ocr.apply_draft(card_id, user)
    except (BalconyCardNotFoundError, BalconyCardForbiddenError) as exc:
        _raise_ocr_http(exc, where="balcony_card.apply_balcony_ocr_draft")
        raise
