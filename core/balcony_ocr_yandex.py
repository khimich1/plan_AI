"""Yandex Vision OCR client for balcony table crops. Key comes from settings only."""

from __future__ import annotations

import base64
import logging
import time
from typing import Any

import requests

from core.config.settings import get_settings

_logger = logging.getLogger(__name__)

RECOGNIZE_URL = "https://ai.api.cloud.yandex.net/ocr/v1/recognizeText"
OCR_MODEL = "table"
REQUEST_TIMEOUT_SECONDS = 60
RETRY_429_ATTEMPTS = 3
RETRY_429_PAUSE_SECONDS = 1.0
_MIME_BY_FORMAT = {"png": "PNG", "jpeg": "JPEG"}


class YandexTableOcrError(Exception):
    """Yandex table OCR failed. Message never contains the API key."""


def recognize_table_image(
    image_bytes: bytes,
    *,
    image_format: str,
    api_key: str | None = None,
    folder_id: str | None = None,
    session: requests.Session | None = None,
) -> dict[str, Any]:
    """Send a cropped PNG/JPEG to Yandex ``recognizeText`` with ``model=table``."""
    settings = get_settings()
    key = (api_key if api_key is not None else settings.yandex_api_key) or ""
    key = key.strip()
    if not key:
        raise YandexTableOcrError("Ключ Yandex OCR не задан.")
    mime = _MIME_BY_FORMAT.get(image_format)
    if mime is None:
        raise YandexTableOcrError("Для OCR таблицы нужен PNG или JPEG.")
    folder = folder_id if folder_id is not None else settings.yandex_folder_id
    folder = (folder or "").strip() or None

    headers = {
        "Authorization": f"Api-Key {key}",
        "Content-Type": "application/json",
    }
    if folder:
        headers["x-folder-id"] = folder
    body = {
        "mimeType": mime,
        "languageCodes": ["ru", "en"],
        "model": OCR_MODEL,
        "content": base64.b64encode(image_bytes).decode("ascii"),
    }
    http = session or requests
    response = None
    for attempt in range(1, RETRY_429_ATTEMPTS + 1):
        try:
            response = http.post(
                RECOGNIZE_URL,
                json=body,
                headers=headers,
                timeout=REQUEST_TIMEOUT_SECONDS,
            )
        except requests.RequestException as exc:
            _logger.warning("Yandex table OCR request failed: %s", type(exc).__name__)
            raise YandexTableOcrError("Не удалось вызвать Yandex OCR.") from None
        if response.status_code != 429:
            break
        _logger.warning("Yandex table OCR HTTP 429, attempt %s", attempt)
        if attempt < RETRY_429_ATTEMPTS:
            time.sleep(RETRY_429_PAUSE_SECONDS)
    if response is None or response.status_code != 200:
        status = None if response is None else response.status_code
        _logger.warning("Yandex table OCR HTTP %s", status)
        raise YandexTableOcrError("Yandex OCR вернул ошибку.")
    try:
        payload = response.json()
    except ValueError:
        raise YandexTableOcrError("Yandex OCR вернул не JSON.") from None
    if not isinstance(payload, dict):
        raise YandexTableOcrError("Yandex OCR вернул неожиданный ответ.")
    return payload


def extract_tables(payload: dict[str, Any]) -> list[dict[str, Any]]:
    result = payload.get("result") if isinstance(payload.get("result"), dict) else payload
    annotation = {}
    if isinstance(result, dict):
        annotation = result.get("textAnnotation") or result.get("text_annotation") or {}
    if not isinstance(annotation, dict):
        annotation = {}
    tables = annotation.get("tables") or (result.get("tables") if isinstance(result, dict) else None)
    if tables is None:
        tables = payload.get("tables") or []
    return tables if isinstance(tables, list) else []


def table_to_grid(table: dict[str, Any]) -> list[list[str]]:
    """Rebuild a dense grid. Empty cells stay empty so columns do not shift."""
    cells = table.get("cells") or []
    if not isinstance(cells, list) or not cells:
        return []
    parsed: list[tuple[int, int, int, int, str]] = []
    max_row = 0
    max_col = 0
    for cell in cells:
        if not isinstance(cell, dict):
            continue
        row = _to_int(cell.get("rowIndex"), 0)
        col = _to_int(cell.get("columnIndex"), 0)
        row_span = max(1, _to_int(cell.get("rowSpan"), 1))
        col_span = max(1, _to_int(cell.get("columnSpan"), 1))
        text = str(cell.get("text") or "").replace("\n", " ").strip()
        parsed.append((row, col, row_span, col_span, text))
        max_row = max(max_row, row + row_span)
        max_col = max(max_col, col + col_span)
    rows = max(max_row, _to_int(table.get("rowCount"), 0))
    cols = max(max_col, _to_int(table.get("columnCount"), 0))
    if rows <= 0 or cols <= 0:
        return []
    grid = [["" for _ in range(cols)] for _ in range(rows)]
    for row, col, _row_span, _col_span, text in parsed:
        if 0 <= row < rows and 0 <= col < cols:
            grid[row][col] = text
    return grid


def grids_from_payload(payload: dict[str, Any]) -> list[list[list[str]]]:
    return [table_to_grid(table) for table in extract_tables(payload) if isinstance(table, dict)]


def _to_int(value: object, default: int) -> int:
    try:
        return int(value)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return default
