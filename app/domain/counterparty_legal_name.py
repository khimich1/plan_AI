"""Проверка юридического имени контрагента и сломанной строки справочника."""

from __future__ import annotations

import re
from typing import Any, Mapping

_ASCII_DIGITS_ONLY = re.compile(r"^[0-9]+$")
_CODE_TWO_DIGITS_DASH = re.compile(r"^[0-9]{2}-[0-9]+$")
_CODE_0B_0V = re.compile(r"^0[бвbv]-[0-9]+$")
_CODE_PREFIX_DASH = re.compile(r"^(?:tu|uz|su|ут|ut)-[0-9]+$")
_LETTERS_THEN_SIX_DIGITS = re.compile(r"^[^\W\d_]+[0-9]{6,}$")

MSG_NAME_NOT_LEGAL = "Укажите юридическое наименование, а не ИНН или код 1С"
MSG_PATCH_BROKEN_DIRECTORY_NAME = (
    "В справочнике вместо юридического наименования записан ИНН или код 1С. "
    "Введите юридическое наименование и код 1С."
)


def stripped_name(value: Any) -> str:
    return str(value or "").strip()


def _digits_only(text: str) -> bool:
    if _ASCII_DIGITS_ONLY.fullmatch(text):
        return True
    return bool(text) and all(ch.isdecimal() for ch in text)


def _matches_known_1c_code_form(text: str) -> bool:
    folded = text.casefold()
    if _CODE_TWO_DIGITS_DASH.fullmatch(text):
        return True
    if _CODE_0B_0V.fullmatch(folded):
        return True
    if _CODE_PREFIX_DASH.fullmatch(folded):
        return True
    if folded.startswith("test-") and len(folded) > 5:
        return True
    if " " not in text and _LETTERS_THEN_SIX_DIGITS.fullmatch(text):
        return True
    return False


def _matches_directory_inn_or_code(text: str, db_path: str) -> bool:
    from app.repositories.counterparties_repository import CounterpartiesRepository

    return CounterpartiesRepository(db_path=db_path).matches_inn_or_code_1c(text)


def is_rejected_legal_name(name: Any, *, db_path: str | None = None) -> bool:
    """True, если после strip имя пустое, ИНН или код 1С, а не юрлицо."""
    text = stripped_name(name)
    if not text:
        return True
    if _digits_only(text):
        return True
    if _matches_known_1c_code_form(text):
        return True
    if db_path and _matches_directory_inn_or_code(text, db_path):
        return True
    return False


def is_broken_directory_name(
    name: Any,
    *,
    inn: Any = None,
    code_1c: Any = None,
) -> bool:
    """Сломанное имя справочника: цифры, ИНН этой строки или её код 1С."""
    text = stripped_name(name)
    if not text:
        return False
    if _digits_only(text):
        return True
    inn_text = stripped_name(inn)
    if inn_text and text == inn_text:
        return True
    code = stripped_name(code_1c)
    if code and text.casefold() == code.casefold():
        return True
    return False


def directory_row_name_broken(
    row: Mapping[str, Any] | None,
    *,
    db_path: str | None = None,
) -> bool:
    if not row:
        return False
    if is_broken_directory_name(
        row.get("name"),
        inn=row.get("inn"),
        code_1c=row.get("code_1c"),
    ):
        return True
    name = stripped_name(row.get("name"))
    return bool(name) and is_rejected_legal_name(name, db_path=db_path)


def kp_snapshot_name_broken(
    raw: Mapping[str, Any],
    party: Mapping[str, Any] | None = None,
    *,
    db_path: str | None = None,
) -> bool:
    """Снимок КП хранит ИНН или код вместо юридического имени."""
    inn = stripped_name(raw.get("customer_inn"))
    code = ""
    if party is not None:
        if not inn:
            inn = stripped_name(party.get("inn"))
        code = stripped_name(party.get("code_1c"))
    if is_broken_directory_name(
        raw.get("customer_name"),
        inn=inn,
        code_1c=code,
    ):
        return True
    name = stripped_name(raw.get("customer_name"))
    return bool(name) and is_rejected_legal_name(name, db_path=db_path)
