"""HTTP API карточки балкона «Инд изд»."""

from __future__ import annotations

from json import JSONDecodeError
from urllib.parse import quote

from fastapi import APIRouter, Depends, File, HTTPException, Query, Request, UploadFile, status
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
)
from app.services.balcony_card_service import (
    BalconyCardForbiddenError,
    BalconyCardNotFoundError,
    BalconyCardService,
    BalconyCardValidationError,
)
from app.services.commercial_upload_validation import (
    read_upload_file_capped,
    require_pdf_bytes,
)

router = APIRouter(prefix="/balcony-cards", tags=["balcony-cards"])

_XLSX_MEDIA = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
_PDF_MEDIA = "application/pdf"
_MANAGER_PATCH_KEYS = frozenset({"amo_deal_id"})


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
