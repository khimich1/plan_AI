"""Единый модуль валидации цен и сигнатур Excel-файлов для модуля экономиста."""

from __future__ import annotations

import math

UNIT_PRICE_MAX = 10_000_000.0


class PriceValidationError(ValueError):
    """Доменная ошибка валидации цены или формата файла прайса."""


def validate_unit_price(value: float, *, label: str = "Цена") -> float:
    """Проверяет, что цена — конечное число в диапазоне (0, UNIT_PRICE_MAX]."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise PriceValidationError(f"{label} должна быть числом")
    num = float(value)
    if not math.isfinite(num) or num <= 0:
        raise PriceValidationError(f"{label} должна быть конечным числом больше нуля")
    if num > UNIT_PRICE_MAX:
        limit_str = f"{int(UNIT_PRICE_MAX):,}".replace(",", " ")
        raise PriceValidationError(f"{label} не может превышать {limit_str}")
    return num
