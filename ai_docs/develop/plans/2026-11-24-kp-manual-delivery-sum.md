# Implementation Plan: КП — сумма доставки вместо цены рейса

**Created:** 2026-11-24  
**Status:** IMPLEMENT  
**Spec:** [`ai_docs/specs/kp-manual-delivery-sum.md`](../../specs/kp-manual-delivery-sum.md)  
**Idea:** [`ai_docs/ideas/kp-manual-delivery-sum.md`](../../ideas/kp-manual-delivery-sum.md)

## Overview

Галочка «Ввести сумму доставки» подменяет сумму котлов одним числом. Флаг выключен по умолчанию, в том числе у нового черновика. Оба поля живут в `kp_meta`: `delivery_sum_enabled` и `delivery_sum_rub`. Снятие галочки число не стирает и возвращает расчёт по рейсам. В PDF и Excel одна строка «Услуга по доставке грузов», количество 1, колонка «Ед.» пустая. Счёт и файл «доставка в цене» раскладывают ту же сумму по своим строкам.

После Task 2 математика и строка документа проверяются без базы и UI. После Task 6 сохранённое КП с флагом и без флага даёт разный `total_amount`. Task 7–8 проводят это число в файлы и в доли счёта. Task 9–10 только экраны.

## Architecture Decisions

- **A1. Старый расчёт не переписывается.** `calculate_total_cost` без новых аргументов считает котлы как сейчас. Новые аргументы: `delivery_sum_enabled: bool = False`, `delivery_sum_rub: float = 0`.
- **A2. При флаге деньги котлов в ответе равны 0.** `plate_delivery_total`, `pile_delivery_total`, `fbs_lm_delivery_total`, `long_pile_delivery_total` не входят в `delivery_total`. Тарифы рейсов, overrides и JSON длин остаются в своих полях и в расчёт при флаге не читаются как деньги. `delivery_total = round(max(0, delivery_sum_rub), 2)`. Отрицательное до вызова отсекается до 0 тем же `max`, что у цены рейса.
- **A3. Одна строка документа.** `kp_delivery_export_lines` при флаге и сумме > 0 возвращает только `{"label": "Услуга по доставке грузов", "trips": 1, "unit_price": сумма, "amount": сумма, "unit": ""}`. Сумма 0 — пустой список, даже если тарифы рейса дали бы строки. Флаг выкл — прежние подписи, ключ `unit` у старых строк не обязателен: генератор плит подставляет «рейс».
- **A4. НДС прежний.** Новая строка попадает в тот же список, из которого `calculate_total_cost` уже считает `round(сумма × 22/122)` для нового `kp_id`. Для id ниже порога НДС по-прежнему только с изделий, сумма прибавляется к итогу сверху.
- **A5. Колонки только в `kp_meta`.** `delivery_sum_enabled INTEGER NOT NULL DEFAULT 0`, `delivery_sum_rub REAL NOT NULL DEFAULT 0`. В `KP_offers` колонок нет. Чтение рядом с `long_pile_delivery_json`. Снятие галочки пишет флаг 0 и не трогает `delivery_sum_rub`.
- **A6. Неготовый котёл при флаге не блокирует счёт.** `_unready_delivery_reason` сразу возвращает `None`, если флаг включён. Вопросы про машины и списки марок без веса UI прячет по флагу, из totals их можно не чистить.
- **A7. Доли — отдельный аргумент.** `allocate_line_delivery_kopecks(..., order_delivery_total=0)`. Ноль сохраняет нынешние котлы. Положительная сумма делится поровну на все переданные строки с `qty > 0`, включая типы вне плит, свай и ФБС. Лишние копейки — на первые штуки. Вызывающий передаёт котлы нулями, чтобы не сложить сумму дважды. Состав строк счёта не расширяется: составные сваи в JSON счёта не появляются. Сумма долей внутри одного документа равна введённой сумме.
- **A8. Новый черновик флаг не включает.** `product_draft_handler._create_empty` не ставит `delivery_sum_enabled: True`. Отсутствие ключа читается как выкл.

```
delivery_sum_enabled?
        │
        ├─ нет → котлы как сегодня → «Доставка плит / свай / …»
        │
        └─ да → delivery_total = delivery_sum_rub
                котлы в деньгах = 0
                │
                ├── PDF/XLSX: одна строка, количество 1, «Ед.» пустая
                └── allocate_line_delivery_kopecks(order_delivery_total)
                        ├── XLSX «доставка в цене» — строки файла
                        └── счёт — строки, которые JSON уже выгружает
```

## Implementation order

| Phase | Focus | Depends |
|-------|-------|---------|
| 1 | Деньги, строка документа, делёж копеек | — |
| 2 | `kp_meta`, сохранение, архивный пересчёт | 1 |
| 3 | PDF, Excel, доли счёта и вшитого файла | 2 |
| 4 | Галочка в конструкторе и в карточке | 2 |

UI можно вести параллельно с фазой 3, как только Task 6 отдаёт флаг и сумму в metadata и в PATCH.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| Какой-то вызов `calculate_total_cost` не получит флаг | Сохранённая сумма пропадёт, итог снова посчитается по рейсам | В Task 6 список вызовов из этого плана. Тест save → read → `total_amount` |
| В документ попадут и ручная строка, и строки котлов | Итог удвоится | A3: при флаге `kp_delivery_export_lines` возвращает только одну строку. Тест на смешанный заказ |
| Доли счёта и доли XLSX разойдутся с суммой | 1С или файл «доставка в цене» не сойдётся с итогом | A7. Отдельный тест: сумма копеек = `round(сумма × 100)` на каждом из двух наборов строк |
| В таблице плит останется «рейс» | Заказчик прочитает количество 1 как одну машину | Генератор берёт `unit` из строки. Тест ячейки «Ед.» |
| Снятие галочки затрёт введённую сумму | Повторное включение потребует ввода заново | UPDATE пишет только флаг. Тест: rub на месте, итог из котлов |

## Task List

### Phase 1: Математика

## Task 1: RED — итог и одна строка

**Description:** Тесты в `tests/test_manual_delivery_sum.py` до кода. Заказ: плиты 20 000 ₽ и сваи 10 000 ₽. Флаг выкл — котлы считаются как сегодня, новые ключи нулевые и на `total_with_vat` не влияют. Флаг и 500 000 ₽ — итог = изделия после скидки + 500 000, четыре котла в деньгах равны 0. Скидка 23 % снимается только с изделий. Явный 0 — доставка 0, строк экспорта нет. Смешанный заказ с тарифами рейса при флаге не получает строк «Доставка плит» и «Доставка свай». Строка при сумме > 0: подпись «Услуга по доставке грузов», `trips = 1`, `unit = ""`, цена и сумма равны введённому числу. Вызов без новых аргументов компилируется и считает по рейсам.

**Acceptance criteria:**
- [x] Кейсы красные: аргументов ещё нет
- [x] Существующие тесты рейсов не переписаны под новый режим

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py -q` — fail import или fail assert, не skip

**Dependencies:** None

**Files likely touched:**
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** S

## Task 2: GREEN — `calculate_total_cost` и строка

**Description:** Kwarg-и со значениями по умолчанию. При флаге `delivery_total` равен округлённой сумме, котлы в деньгах 0, НДС для нового `kp_id` включает эту строку через уже существующий список `kp_delivery_export_lines`. Для `kp_id` ниже порога НДС только с изделий. Флаг выкл не читает `delivery_sum_rub`.

**Acceptance criteria:**
- [x] Тесты Task 1 зелёные
- [x] `test_commercial_logistics_cost.py`, `test_commercial_fbs_lm_delivery.py`, `test_long_pile_delivery.py`, `test_vat_included.py` зелёные без смены ожиданий

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py tests/test_commercial_logistics_cost.py tests/test_commercial_fbs_lm_delivery.py tests/test_long_pile_delivery.py tests/test_vat_included.py -q`

**Dependencies:** Task 1

**Files likely touched:**
- `core/commercial_pricing.py`
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** M

## Task 3: Делёж суммы по строкам

**Description:** `order_delivery_total` в `allocate_line_delivery_kopecks`. Ноль не меняет котлы плит, свай, ФБС и длин. Положительная сумма делится на все строки с количеством больше нуля, лишние копейки на первые штуки. Строка составной сваи долю получает, если вызывающий её передал. Тесты в `tests/test_manual_delivery_sum.py`. Старые тесты `test_embed_delivery_in_unit_price.py` без нового аргумента остаются зелёными.

**Acceptance criteria:**
- [x] 10,01 ₽ на количества 2 и 1 → копейки 668 и 333, сумма 1001
- [x] Вызов только со старыми котлами не меняет прежние доли
- [x] При `order_delivery_total` и нулевых котлах сумма долей равна этой сумме

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py tests/test_embed_delivery_in_unit_price.py -q`

**Dependencies:** Task 2

**Files likely touched:**
- `core/embed_delivery_in_unit_price.py`
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** S

### Checkpoint: Core

- [x] Флаг выкл не меняет котлы и старые тесты доставки
- [x] Флаг вкл даёт одну строку и не печатает котлы
- [x] Не идти в схему, пока скидка 23 % не оставляет 500 000 целиком

---

### Phase 2: Хранение

## Task 4: Колонки `kp_meta`

**Description:** Аддитивная миграция `delivery_sum_enabled INTEGER NOT NULL DEFAULT 0` и `delivery_sum_rub REAL NOT NULL DEFAULT 0` рядом с `long_pile_delivery_json`. Повторный `ensure_schema` не падает. `offers_read` кладёт оба поля в словарь КП. Старая база без колонок читается как флаг 0 и сумма 0.

**Acceptance criteria:**
- [x] Миграция идемпотентна
- [x] `SELECT` КП без новых колонок не падает и отдаёт нули
- [x] В `KP_offers` колонок суммы нет

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py -q`

**Dependencies:** Task 2

**Files likely touched:**
- `core/kp_db_schema.py`
- `core/kp/offers_read.py`
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** S

## Task 5: Запись при сохранении

**Description:** `kp_persistence_service` и `offers_write` передают флаг и сумму в `calculate_total_cost` и пишут обе колонки в `kp_meta`. `total_amount` включает сумму только при флаге. Снятие флага обновляет `delivery_sum_enabled` и не выполняет `delivery_sum_rub = 0`. `kp_repository` прокидывает поля, как сейчас прокидывает флаг длинных свай.

**Acceptance criteria:**
- [x] Save с флагом и 500 000 → чтение raw видит оба поля, `total_amount` = изделия после скидки + 500 000
- [x] Повторное сохранение с флагом 0 оставляет `delivery_sum_rub = 500 000`, итог считается по рейсам
- [x] Тарифы `logistics_cost` и `pile_logistics_cost` при включении флага не затираются

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py tests/test_kp_db_update_logistics_cost.py -q`

**Dependencies:** Task 4

**Files likely touched:**
- `core/kp_persistence_service.py`
- `core/kp/offers_write.py`
- `app/repositories/kp_repository.py`
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** M

## Task 6: Черновик, PATCH архива, окно GUID

**Description:** Новый черновик не ставит флаг. `commercial_calculation_service.compute_totals_from_metadata` и `commercial_draft_lifecycle` читают оба поля из metadata. Архивный PATCH логистики принимает флаг и сумму, пересчитывает итог сразу, PDF по кнопке, как у цены рейса. `guid_replace` передаёт оба поля в расчёт окна, чтобы «было / станет» совпало с записью.

**Acceptance criteria:**
- [x] У только что созданного черновика флаг выключен
- [x] PATCH включает 500 000 и меняет `total_amount`; следующее чтение карточки отдаёт флаг и сумму
- [x] PATCH с флагом 0 не обнуляет сумму
- [x] Окно замены GUID на КП с флагом совпадает с `total_amount` в пределах 0,01

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py tests/test_archive_endpoints.py tests/test_guid_replace.py -q`

**Dependencies:** Task 5

**Files likely touched:**
- `app/services/commercial_calculation_service.py`
- `app/services/commercial_draft_lifecycle.py`
- `app/schemas/commercial.py`
- `app/schemas/archive.py`
- `app/services/archive_service.py`
- `core/guid_replace.py`
- `app/services/guid_replace_service.py`
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** L. Если файлов станет больше пяти, резать на «черновик» и «архив + GUID», контракт Task 2 не менять. `product_draft_handler` в этот разрез не входит: он флаг не включает, отдельная правка не нужна, пока тест нового черновика зелёный без него.

### Checkpoint: Persistence

- [x] Одно и то же КП с флагом и без флага даёт разный `total_amount`
- [x] `delivery_sum_rub` после снятия галочки на месте
- [x] Не идти в PDF, пока PATCH не крутит оба поля туда-обратно

---

### Phase 3: Документы и доли

## Task 7: PDF и Excel

**Description:** Обёртки `commercial_offer.py` и `commercial_offer_xlsx.py` принимают флаг и сумму с дефолтом выкл и передают их в `calculate_total_cost`. Ветка таблицы плит пишет в «Ед.» значение `line["unit"]`, если ключ есть, иначе «рейс». Вес строки доставки остаётся 0. `commercial_export_service` и `archive_service.generate_document` берут поля из metadata или из КП. XLSX «доставка в цене» передаёт в `allocate_line_delivery_kopecks` `order_delivery_total` и нулевые котлы, когда флаг включён.

**Acceptance criteria:**
- [x] PDF и Excel с флагом: одна строка, количество 1, сумма как ввели, ячейка «Ед.» пустая
- [x] Сумма 0 — строки доставки нет
- [x] Документ без флага по-прежнему пишет «рейс» у плит
- [x] Вшитый XLSX: сумма строк = прежний итог, строк доставки нет, сумма долей = введённой сумме
- [x] `test_embed_delivery_in_unit_price.py` и `test_commercial_offer_xlsx.py` без флага зелёные без смены ожиданий

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py tests/test_embed_delivery_in_unit_price.py tests/test_commercial_offer_xlsx.py -q`

**Dependencies:** Task 3, Task 6

**Files likely touched:**
- `core/commercial_offer.py`
- `core/commercial_offer_xlsx.py`
- `app/services/commercial_export_service.py`
- `app/services/archive_service.py`
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** M

## Task 8: Доли счёта

**Description:** `_invoice_delivery_kopecks` при флаге не вызывает `_unready_delivery_reason` как блокировку. В `allocate_line_delivery_kopecks` уходит `order_delivery_total`, котлы нулями, строки — те же группы, что счёт выгружает сейчас. Ожидаемая сумма копеек равна введённой сумме. Составные сваи в список строк счёта не добавляются.

**Acceptance criteria:**
- [x] Счёт при флаге, неготовой свае и сумме 500 000 не бросает `ArchiveValidationError` про котёл
- [x] Сумма долей по строкам счёта = 50 000 000 копеек
- [x] Составные сваи по-прежнему отсутствуют в JSON товаров
- [x] Флаг выкл и неготовый котёл по-прежнему блокируют счёт

**Verification:**
- [x] `pytest tests/test_manual_delivery_sum.py tests/test_delivery_invoice_parity.py tests/test_archive_service.py -q`

**Dependencies:** Task 3, Task 6

**Files likely touched:**
- `app/services/archive_service.py`
- `tests/test_manual_delivery_sum.py`

**Estimated scope:** S

### Checkpoint: Documents

- [x] Обычный PDF содержит одну строку с пустой «Ед.»
- [x] Вшитый файл и счёт сходятся с `total_amount` по сумме долей
- [x] Не включать галочку в UI, пока эти два файла не проверены

---

### Phase 4: Экраны

## Task 9: Конструктор

**Description:** На шаге итогов галочка «Ввести сумму доставки». Выключена — тарифы, счётчики рейсов и вопросы про машины как сейчас. Включена — эти поля скрыты, видно одно поле суммы. Пустое и отрицательное не сохраняются. OK пишет флаг и сумму через тот же путь, что цену рейса. Новый черновик открывается с выключенной галочкой.

**Acceptance criteria:**
- [x] Заказ только из свай: без галочки поле «Стоимость рейса» и «Рейсов свай» на месте
- [x] С галочкой этих полей нет, ввод 500 000 уходит в metadata и попадает в итог
- [x] Снятие галочки возвращает тарифы, не стирая введённую сумму на сервере
- [x] Черновик сразу после создания не включает галочку

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx`

**Dependencies:** Task 6

**Files likely touched:**
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.tsx`
- `frontend/src/features/commercial-offer/components/CommercialOfferWizard.tsx`
- `frontend/src/features/commercial-offer/types/commercialOffer.ts`
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx`

**Estimated scope:** M

## Task 10: Карточка архива

**Description:** Та же галочка и то же поле в `OfferDetailsDrawer`. При флаге плашка «Услуга по доставке грузов» показывает только сумму: подсказка `clientTrips` (`ceil(общий вес / 18 600)`) не дописывается. Счётчики «Рейсов свай» и «Рейсов ФБС/ЛС/ЛМ», тарифы и вопросы про машины скрыты. Снятие галочки возвращает их и подсказку.

**Acceptance criteria:**
- [x] КП с флагом и 500 000 показывает сумму без «N рейсов»
- [x] Поля тарифа и счётчики рейсов скрыты
- [x] КП без флага показывает подсказку рейсов, как сейчас
- [x] OK с галочкой вызывает PATCH с флагом и суммой

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Dependencies:** Task 6

**Files likely touched:**
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-archive/types/archive.ts`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Estimated scope:** M

### Checkpoint: Complete

- [x] Конструктор и карточка включают и снимают одну и ту же галочку
- [x] Снятая галочка возвращает рейсы, сумма в `kp_meta` сохранена
- [x] Регрессионный набор из спеки зелёный

## Not Doing

- Своя сумма на каждый вид изделий
- Деление введённой суммы на число рейсов и запись частного в `logistics_cost`
- Колонки суммы в `KP_offers`
- Автопересчёт суммы при добавлении позиций
- Строки составных свай в JSON счёта
- Отгрузки и график поставки

## Open Questions

Нет.
