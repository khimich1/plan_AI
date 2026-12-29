"""Safe HTTP error responses: log server-side, generic client-facing messages."""

from __future__ import annotations

import logging
import math
from typing import NoReturn

from fastapi import HTTPException, Request, status
from fastapi.encoders import jsonable_encoder
from fastapi.exception_handlers import request_validation_exception_handler
from fastapi.exceptions import RequestValidationError
from fastapi.responses import JSONResponse

from app.schemas.errors import ApiErrorBody, ERROR_CODE_UNPRICED_PLATES

_log = logging.getLogger("app.api.commercial")

MSG_PARSE_FAILED = "Не удалось обработать ввод. Проверьте формат данных."
MSG_VALIDATION = "Проверьте введённые данные."
MSG_INTERNAL = "Внутренняя ошибка сервера. Повторите попытку позже."
MSG_AI_PROVIDER_UNAVAILABLE = (
    "Не удалось обратиться к помощнику. Проверьте OCR_PROVIDER и доступ к API."
)
MSG_NOT_FOUND = "Запрошенный ресурс не найден."
MSG_ARCHIVE_NOT_FOUND = "КП не найдено."
MSG_DAY_NOT_FOUND = "Данные за указанную дату не найдены."
MSG_PLAN_VERSION_CONFLICT = "План был изменён другим запросом. Обновите страницу и повторите."
MSG_UNPROCESSABLE = "Не удалось выполнить операцию. Проверьте введённые данные."
MSG_DESTRUCTIVE_DB_BLOCKED = "Операция обнуления базы данных запрещена в текущем окружении."
MSG_TRACK_REMOVAL_FAILED = "Не удалось удалить дорожку из плана."

_TRACK_REMOVAL_CLIENT_MESSAGES: dict[str, str] = {
    "plan_not_found": "План не найден.",
    "day_not_found": MSG_DAY_NOT_FOUND,
    "day_already_completed": "День уже завершён — удаление дорожки невозможно.",
    "invalid_track_index": "Недопустимый номер дорожки.",
    "no_plate_identity": "В дорожке не найдено плит для возврата в производство.",
    "incomplete_return": "Не удалось полностью вернуть плиты в производство.",
    "db_return_failed": "Не удалось вернуть плиты в производство.",
    "plan_save_failed": "Не удалось сохранить план после удаления дорожки.",
}


def raise_parse_client_error(exc: BaseException, *, where: str) -> NoReturn:
    _log.warning("%s: parse error", where, exc_info=exc)
    raise HTTPException(
        status_code=status.HTTP_400_BAD_REQUEST,
        detail=MSG_PARSE_FAILED,
    ) from None


def raise_validation_client_error(
    exc: BaseException,
    *,
    where: str,
    detail: str | None = None,
) -> NoReturn:
    if detail is not None:
        _log.warning("%s: validation error (%s)", where, detail, exc_info=exc)
    else:
        _log.warning("%s: validation error", where, exc_info=exc)
    raise HTTPException(
        status_code=status.HTTP_400_BAD_REQUEST,
        detail=MSG_VALIDATION,
    ) from None


def raise_unexpected_server_error(_exc: BaseException, *, where: str) -> NoReturn:
    _log.exception("%s: unexpected error", where)
    raise HTTPException(
        status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
        detail=MSG_INTERNAL,
    ) from None


def is_ai_provider_error(exc: BaseException) -> bool:
    """True for external OCR/AI assistant provider failures (OpenAI, GigaChat, network)."""
    if isinstance(exc, (TimeoutError, ConnectionError)):
        return True
    try:
        from openai import APIError as OpenAIAPIError

        if isinstance(exc, OpenAIAPIError):
            return True
    except ImportError:
        pass
    try:
        from gigachat.exceptions import GigaChatException

        if isinstance(exc, GigaChatException):
            return True
    except ImportError:
        pass
    try:
        import httpx

        if isinstance(exc, httpx.HTTPError):
            return True
    except ImportError:
        pass
    return False


def raise_ai_provider_unavailable_error(exc: BaseException, *, where: str) -> NoReturn:
    _log.exception("%s: AI provider unavailable", where)
    raise HTTPException(
        status_code=status.HTTP_502_BAD_GATEWAY,
        detail=MSG_AI_PROVIDER_UNAVAILABLE,
    ) from None


def raise_client_error(
    exc: BaseException,
    *,
    status_code: int,
    detail: str,
    where: str,
) -> NoReturn:
    if status_code >= status.HTTP_500_INTERNAL_SERVER_ERROR:
        _log.error("%s: client error %s", where, detail, exc_info=exc)
    else:
        _log.warning("%s: client error %s", where, detail, exc_info=exc)
    raise HTTPException(status_code=status_code, detail=detail) from None


def raise_not_found_client_error(
    exc: BaseException,
    *,
    where: str,
    detail: str = MSG_NOT_FOUND,
) -> NoReturn:
    raise_client_error(
        exc,
        status_code=status.HTTP_404_NOT_FOUND,
        detail=detail,
        where=where,
    )


def raise_bad_request_client_error(
    exc: BaseException,
    *,
    where: str,
    detail: str = MSG_VALIDATION,
) -> NoReturn:
    raise_client_error(
        exc,
        status_code=status.HTTP_400_BAD_REQUEST,
        detail=detail,
        where=where,
    )


def raise_unprocessable_client_error(
    exc: BaseException,
    *,
    where: str,
    detail: str = MSG_UNPROCESSABLE,
) -> NoReturn:
    raise_client_error(
        exc,
        status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
        detail=detail,
        where=where,
    )


def raise_structured_error(
    *,
    status_code: int,
    code: str,
    message: str,
    details: dict | None = None,
    where: str,
) -> NoReturn:
    body = ApiErrorBody(code=code, message=message, details=details)
    payload = body.model_dump(exclude_none=True)
    if status_code >= status.HTTP_500_INTERNAL_SERVER_ERROR:
        _log.error("%s: structured error %s — %s", where, code, message)
    else:
        _log.warning("%s: structured error %s — %s", where, code, message)
    raise HTTPException(status_code=status_code, detail=payload) from None


def raise_destructive_db_blocked_error(exc: BaseException, *, where: str) -> NoReturn:
    _log.warning("%s: destructive db reset blocked", where, exc_info=exc)
    raise HTTPException(
        status_code=status.HTTP_403_FORBIDDEN,
        detail=MSG_DESTRUCTIVE_DB_BLOCKED,
    ) from None


def raise_track_removal_client_error(
    exc: BaseException,
    *,
    where: str,
    status_code: int,
    code: str | None = None,
) -> NoReturn:
    detail = _TRACK_REMOVAL_CLIENT_MESSAGES.get(code or "", MSG_TRACK_REMOVAL_FAILED)
    raise_client_error(exc, status_code=status_code, detail=detail, where=where)


def format_validation_errors(exc: RequestValidationError) -> str:
    """Поле, текст проверки и короткое отклонённое значение. Тело запроса целиком не пишется."""
    parts = []
    for err in exc.errors():
        loc = ".".join(str(item) for item in err.get("loc", ())) or "?"
        msg = str(err.get("msg") or "")
        parts.append(f"{loc}: {msg} (input={_short_validation_input(err.get('input'))})")
    return " | ".join(parts) if parts else "empty"


def _short_validation_input(raw: object) -> str:
    if raw is None:
        return "null"
    text = raw if isinstance(raw, str) else repr(raw)
    text = " ".join(text.split())
    if len(text) > 80:
        text = text[:77] + "..."
    return repr(text)


def _sanitize_non_finite(value: object) -> object:
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    if isinstance(value, dict):
        return {k: _sanitize_non_finite(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_sanitize_non_finite(item) for item in value]
    if isinstance(value, tuple):
        return [_sanitize_non_finite(item) for item in value]
    return value


async def handle_request_validation(request: Request, exc: RequestValidationError) -> JSONResponse:
    _log.warning(
        "request validation %s %s: %s",
        request.method,
        request.url.path,
        format_validation_errors(exc),
    )
    return JSONResponse(
        status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
        content={"detail": _sanitize_non_finite(jsonable_encoder(exc.errors()))},
    )


def raise_unpriced_plates_error(exc: BaseException, *, where: str) -> NoReturn:
    from core.exceptions import UnpricedPlatesError

    if not isinstance(exc, UnpricedPlatesError):
        raise TypeError("expected UnpricedPlatesError") from exc
    raise_structured_error(
        status_code=status.HTTP_422_UNPROCESSABLE_ENTITY,
        code=ERROR_CODE_UNPRICED_PLATES,
        message="Нет цен для части позиций",
        details={"positions": exc.positions},
        where=where,
    )
