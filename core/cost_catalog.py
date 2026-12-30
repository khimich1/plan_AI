"""Единый каталог статей сырья и перечень 6 групп расчёта себестоимости.

Плиты ПБ отложены и в COST_GROUPS не входят.
Код гранитного щебня остаётся crushed_5 ради совместимости с core/pile_cost.py
и core/pile_cost_norm.json.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from types import MappingProxyType

DEFAULT_PRICE_DATE = "2026-12-29"

VALID_CATEGORIES: tuple[str, ...] = ("concrete", "metal", "consumable", "embed")
VALID_UNITS: tuple[str, ...] = ("kg", "pcs", "m3")

COST_GROUPS: tuple[str, ...] = (
    "fbs",
    "march",
    "step",
    "bridge_pile",
    "composite_pile",
    "pile",
)

GROUP_SOURCE_FILES: Mapping[str, str] = MappingProxyType(
    {
        "fbs": "01_fbs.xlsx",
        "march": "02_lm_marches.xlsx",
        "step": "03_ls_steps.xlsx",
        "bridge_pile": "04_svai_t_series.xlsx",
        "composite_pile": "05_svai_sostavnye_vs.xlsx",
        "pile": "06_svai_celnye.xlsx",
    }
)


@dataclass(frozen=True, slots=True)
class ArticleDef:
    """Описание статьи сырья в едином каталоге."""

    code: str
    display_name: str
    category: str
    unit: str
    default_price: float
    price_date: str = DEFAULT_PRICE_DATE


ARTICLES: tuple[ArticleDef, ...] = (
    # Бетон и добавка (5)
    ArticleDef("cement", "Цемент", "concrete", "kg", 7.75),
    ArticleDef("crushed_20", "Щебень 20", "concrete", "kg", 2.07),
    ArticleDef("crushed_5", "Щебень гранитный", "concrete", "kg", 2.32),
    ArticleDef("sand", "Песок", "concrete", "kg", 0.71),
    ArticleDef("additive", "Добавка / Оптима-гранд", "concrete", "kg", 61.95),
    # Металл (31)
    ArticleDef("a500c_8", "Арматура А500С 8", "metal", "kg", 65.15),
    ArticleDef("a500c_10", "Арматура А500С 10", "metal", "kg", 63.86),
    ArticleDef("a500c_12", "Арматура А500С 12", "metal", "kg", 66.87),
    ArticleDef("a500c_14", "Арматура А500С 14", "metal", "kg", 59.98770491803279),
    ArticleDef("a500c_16", "Арматура А500С 16", "metal", "kg", 59.98770491803279),
    ArticleDef("a500c_18", "Арматура А500С 18", "metal", "kg", 59.98770491803279),
    ArticleDef("a500c_20", "Арматура А500С 20", "metal", "kg", 59.98770491803279),
    ArticleDef("a500c_22", "Арматура А500С 22", "metal", "kg", 59.98770491803279),
    ArticleDef("a500c_25", "Арматура А500С 25", "metal", "kg", 59.98770491803279),
    ArticleDef("a500c_28", "Арматура А500С 28", "metal", "kg", 59.98770491803279),
    ArticleDef("ai_6", "Арматура АI 6", "metal", "kg", 66.87295081967214),
    ArticleDef("ai_8", "Арматура АI 8", "metal", "kg", 64.29098360655738),
    ArticleDef("ai_10", "Арматура АI 10", "metal", "kg", 64.29098360655738),
    ArticleDef("ai_12", "Арматура АI 12", "metal", "kg", 66.44262295081968),
    ArticleDef("ai_14", "Арматура АI 14", "metal", "kg", 63.860655737704924),
    ArticleDef("ai_16", "Арматура АI 16", "metal", "kg", 63.860655737704924),
    ArticleDef("ai_18", "Арматура АI 18", "metal", "kg", 63.860655737704924),
    ArticleDef("ai_20", "Арматура АI 20", "metal", "kg", 63.860655737704924),
    ArticleDef("ai_22", "Арматура АI 22", "metal", "kg", 63.860655737704924),
    ArticleDef("ai_25", "Арматура АI 25", "metal", "kg", 63.860655737704924),
    ArticleDef("aiii_10", "Арматура АIII 10", "metal", "kg", 71.26229508196721),
    ArticleDef("aiii_20", "Арматура АIII 20", "metal", "kg", 69.19672131147541),
    ArticleDef("aiii_25", "Арматура АIII 25", "metal", "kg", 69.19672131147541),
    ArticleDef("aiii_28", "Арматура АIII 28", "metal", "kg", 69.19672131147541),
    ArticleDef("aiii_32", "Арматура АIII 32", "metal", "kg", 69.19672131147541),
    ArticleDef("wire_3", "Проволока Вр 1 - 3", "metal", "kg", 78.06),
    ArticleDef("wire_4_8", "Проволока Вр 1 - 4,8", "metal", "kg", 78.06),
    ArticleDef("wire_5", "Проволока Вр 1 - 5,0", "metal", "kg", 78.06),
    ArticleDef("strip_40x5", "Полоса Ст3 40*5", "metal", "kg", 81.59),
    ArticleDef("sheet_4", "Лист Ст 4*1500*6000", "metal", "kg", 65.67),
    ArticleDef("sheet_10", "Лист Ст 10*1500*6000", "metal", "kg", 67.13),
    # Закладные и стыковые детали (8)
    ArticleDef("pipe_273x7", "Труба 273х7 L=320", "embed", "kg", 68.94),
    ArticleDef("pipe_325x8", "Труба 325х8 L=370", "embed", "kg", 69.35),
    ArticleDef("pipe_377x9", "Труба 377х9 L=420", "embed", "kg", 76.00),
    ArticleDef("embed_mn4", "Закладная деталь МН-4", "embed", "pcs", 2100.0),
    ArticleDef("embed_mn5", "Закладная деталь МН-5", "embed", "pcs", 2500.0),
    ArticleDef("embed_mn6", "Закладная деталь МН-6", "embed", "pcs", 2800.0),
    ArticleDef("embed_mn7", "Закладная деталь МН-7", "embed", "pcs", 3100.0),
    ArticleDef("embed_mn8", "Закладная деталь МН-8", "embed", "pcs", 3500.0),
    # Расходники (4). Конфликт смазки: в 02_lm_marches.xlsx = 130, в 01/03/04/05 = 131.67
    ArticleDef("lubricant", "Смазка", "consumable", "kg", 131.67),
    ArticleDef("clamp", "Фиксаторы", "consumable", "pcs", 4.0),
    ArticleDef("lumber", "Пиломатериал", "consumable", "m3", 10750.0),
    ArticleDef("electrodes", "Электроды", "consumable", "kg", 200.0),
)

ARTICLES_BY_CODE: Mapping[str, ArticleDef] = MappingProxyType(
    {item.code: item for item in ARTICLES}
)
