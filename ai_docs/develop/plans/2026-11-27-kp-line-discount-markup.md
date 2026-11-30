# Implementation Plan: Скидка и наценка на позиции КП

**Created:** 2026-11-27  
**Status:** IMPLEMENT локально готов, не закоммичен. Задачи 1–11 закрыты. Follow-up (задача 12) закрыт локально 2026-11-30, не закоммичен.  
**Spec:** [`ai_docs/specs/kp-line-discount-markup.md`](../../specs/kp-line-discount-markup.md)  
**Idea:** [`ai_docs/ideas/kp-line-discount-markup.md`](../../ideas/kp-line-discount-markup.md)

## Overview

У каждой позиции появляется свой процент. Пустая колонка значит «как в шапке», старые КП не переписываются. Плюс — скидка, минус — наценка, границы −100…100. «Применить скидку» и целевая сумма записывают один процент во все строки. PDF, Excel и JSON берут процент строки. Пока у всех строк один неотрицательный процент, JSON и «доставка в цене» остаются сегодняшними. В списке архива при разных процентах пишется «разная».

После Task 2 чистая математика проверяется без базы. После Task 5 сохранённое КП с пустой колонкой даёт прежний итог, а три плиты 10 / 0 / −5 дают 233 966,40 ₽. Task 6–8 проводят это в файлы и в замену марки. Task 9–11 только экраны.

## Architecture Decisions

- **A1. Один резолвер.** `line_discount_percent(raw, header)` в `core/kp_order_data.py`. `None` и `""` — процент шапки. Иначе число строки, без обрезки знака. Обрезка −100…100 только на записи.
- **A2. Колонка без значения по умолчанию.** `discount_percent REAL` в семи таблицах позиций, тем же `PRAGMA table_info` + `ALTER TABLE`, что и соседние колонки. Миграция строки не обновляет.
- **A3. «Применить ко всем» пишет число, не NULL.** `update_kp_discount` принимает −100…100, пишет его в `KP_offers.discount_percent` и в `discount_percent` каждой существующей строки, затем `discounted_price = unit_price * (1 − процент / 100)`. Вне границ — отказ, база не меняется.
- **A4. Новая и правленая строка.** В `order_data` ключ `discount_percent` есть и не `None` — в колонку пишется это число. Ключа нет или значение `None` — в колонку пишется `NULL`. Так новая позиция при разных строках наследует шапку.
- **A5. Итог читает резолвер.** `calculate_total_cost` больше не обрезает процент до 0…100. Множитель строки: `1 − line_discount_percent(item, header) / 100`. Вызов без процента на позициях считает как раньше, от аргумента шапки. Доставка в множитель не входит.
- **A6. Ветвь файла для 1С.** Все разрешённые проценты равны и ни один не меньше нуля — сегодняшний `build_invoice_document` и `delivery_invoice_lines`, включая заказ 481. Иначе цель строки = товар после своего процента + её доля доставки; `СуммаСкидки` = округлённый прайс × количество − цель; `ПроцентСкидки` строки согласован с этой суммой; шапка = сумма скидок / сумма баз, два знака. Доли доставки считает прежний `allocate_line_delivery_kopecks`.
- **A7. «Доставка в цене» на той же ветви.** `embed_delivery_in_unit_price` получает процент по индексу. Равные неотрицательные проценты оставляют нынешние цены файла. Иначе цена файла = цель строки / количество, сумма строки = цель.
- **A8. Снимок.** `card_offer_from_kp` кладёт в строку резолвнутый процент. Формула `invoice_snapshot_hash` не меняется. Сохранение КП файл `delta_` не пишет.
- **A9. Архив правит одну строку отдельным PATCH.** Карточка сейчас только показывает строки. `PATCH /commercial/archive/{kp_id}/lines/{line_id}/discount` пишет процент одной строки и пересчитывает итог. Общий `PATCH /discount` остаётся «применить ко всем».
- **A10. Окно 16 % удаляется.** `requiresHighDiscountConfirmation` и диалог `ПОДТВЕРЖДАЮ` уходят из конструктора и карточки. Серверной проверки не было.

```
процент строки NULL?
        │
        ├─ да → процент шапки
        └─ нет → число строки (−100…100)
                │
                ├── итог, PDF, обычный Excel
                │
                └── все строки равны и ≥ 0?
                        ├─ да → сегодняшний JSON и «доставка в цене»
                        └─ нет → своя СуммаСкидки = прайс×кол-во − (товар после своего % + доля доставки)
```

## Implementation order

| Phase | Focus | Depends |
|-------|-------|---------|
| 1 | Резолвер, итог, ветвь денег файла | — |
| 2 | Колонка, запись, чтение, «применить ко всем» | 1 |
| 3 | PDF, Excel, JSON, замена марки | 2 |
| 4 | Конструктор и карточка архива | 2 |

Task 9 можно вести параллельно с фазой 3, как только Task 5 отдаёт процент строки в `order_data` и в карточку.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| Вызов `calculate_total_cost` не видит процент на позиции | Строка со своим процентом посчитается процентом шапки | A5: отсутствие ключа и есть шапка. Task 5 проверяет и ключ, и его отсутствие |
| Равный неотрицательный процент уедет в новую ветвь | Заказ 481 и самовывоз со скидкой 13 % разъедутся | A6. Старые тесты `test_archive_invoice_export.py` и `test_delivery_invoice_parity.py` не переписываются |
| «Применить» оставит NULL | Следующая правка шапки тихо изменит строки, которые менеджер считал зафиксированными | A3. Тест: после применения колонка равна числу, не NULL |
| Карточка архива останется без правки строки | US-5 не выполнен, процент меняется только в конструкторе | A9. Отдельный PATCH, не расширение общего `/discount` |
| Фронт округлит цену штуки иначе, чем итог | Сумма на экране не сойдётся с PDF | Экран показывает ту же квантованную сумму строки, что `calculate_total_cost`. Цену штуки не округлять отдельно до умножения на количество |

## Task List

### Phase 1: Математика

## Task 1: RED — резолвер, три плиты, ветвь файла

**Description:** Тесты в `tests/test_line_discount.py` до кода. `NULL` и пустая строка равны проценту шапки. Три плиты 31 517×2 при 10 %, 25 851×3 при 0 %, 23 734×4 при −5 % дают изделия 233 966,40 ₽, доставка в эту сумму не входит. −100 и 100 проходят границу записи, −100,01 и 100,01 — нет. Все проценты равны и не меньше нуля — признак старой ветви файла. Хотя бы один меньше нуля или проценты различаются — признак новой. В новой ветви без доставки сумма скидки строки = прайс × количество × процент / 100 до копеек, со знаком. С долей доставки сумма скидки = округлённый прайс × количество − (товар после своего процента + доля).

**Acceptance criteria:**
- [x] Кейсы красные: функций ещё нет
- [x] Существующие тесты счёта и доставки в цене не изменены

**Verification:**
- [x] `pytest tests/test_line_discount.py -q` — fail import или fail assert, не skip

**Dependencies:** None

**Files likely touched:**
- `tests/test_line_discount.py`

**Estimated scope:** S

## Task 2: GREEN — резолвер и деньги строки

**Description:** Реализовать резолвер, проверку границ и расчёт суммы строки так, чтобы Task 1 прошёл. `calculate_total_cost` берёт множитель строки и не обрезает его до 0…100. Вызов со старым одним процентом шапки и без ключа на позициях даёт прежний итог. Доставка считается прежними котлами.

**Acceptance criteria:**
- [x] Три плиты дают 233 966,40 ₽ плюс прежняя доставка
- [x] Заказ только с процентом шапки 23 % не меняет сумму относительно текущего теста ручной доставки
- [x] Признак ветви файла совпадает с Task 1

**Verification:**
- [x] `pytest tests/test_line_discount.py tests/test_manual_delivery_sum.py -q`

**Dependencies:** Task 1

**Files likely touched:**
- `core/kp_order_data.py`
- `core/commercial_pricing.py`
- `tests/test_line_discount.py`

**Estimated scope:** M

### Phase 2: Хранение

## Task 3: Колонка в семи таблицах

**Description:** Добавить `discount_percent REAL` без `DEFAULT` в `kp_plates`, `kp_piles`, `kp_steps`, `kp_marches`, `kp_bridge_piles`, `kp_composite_piles`, `kp_fbs`. Повторный запуск миграции не падает и не заполняет существующие строки.

**Acceptance criteria:**
- [x] У новой таблицы колонка есть и допускает NULL
- [x] Повторный вызов схемы не делает UPDATE по строкам

**Verification:**
- [x] `pytest tests/test_line_discount.py -q` — кейс миграции на временной базе

**Dependencies:** Task 2

**Files likely touched:**
- `core/kp_db_schema.py`
- `tests/test_line_discount.py`

**Estimated scope:** S

## Task 4: Запись и чтение процента

**Description:** Создание КП и обновление состава пишут колонку по A4 и пересчитывают `discounted_price`. Чтение в `order_data` отдаёт процент строки наружу и восстанавливает прайс по проценту строки, а не шапки. `update_kp_discount` работает по A3.

**Acceptance criteria:**
- [x] После сохранения трёх плит в базе три разных числа, прайс не изменился
- [x] Строка без ключа хранит NULL и читается как процент шапки
- [x] `update_kp_discount(−6.14674575)` заполняет все строки этим числом, итог изделий 250 000 ₽ на базе 235 523 ₽ без доставки
- [x] −100,01 не меняет ни шапку, ни строки

**Verification:**
- [x] `pytest tests/test_line_discount.py tests/test_kp_persistence_mixed.py tests/test_commercial_draft_line_edit.py -q`

Старый тест `test_update_kp_discount_rejects_percent_outside_0_100` ждал отказ на −1. Спека разрешает −100…100, поэтому проверка границ перенесена на −100,01 и 100,01, а −1 сохраняется как наценка. Заказ 481 и старый JSON счёта не менялись.

**Dependencies:** Task 3

**Files likely touched:**
- `core/kp_persistence_service.py`
- `core/kp_order_data.py`
- `core/kp/offers_write.py`
- `tests/test_line_discount.py`

**Estimated scope:** M

## Task 5: PATCH одной строки архива

**Description:** `PATCH /commercial/archive/{kp_id}/lines/{line_id}/discount` записывает процент одной строки всех семи видов, пересчитывает её `discounted_price` и итог КП. Чужой `line_id` и процент вне −100…100 не пишут файл и не меняют базу. Общий `PATCH /discount` по-прежнему затирает все строки.

**Acceptance criteria:**
- [x] Смена одной плиты с 0 на 10 меняет только её сумму и итог
- [x] Остальные колонки процентов на месте
- [x] Ответ карточки содержит процент у каждой позиции

**Verification:**
- [x] `pytest tests/test_line_discount.py tests/test_archive_endpoints.py -q`

**Dependencies:** Task 4

**Files likely touched:**
- `app/api/v1/endpoints/archive.py`
- `app/services/archive_service.py`
- `app/schemas/archive.py`
- `core/kp/offers_write.py`
- `tests/test_line_discount.py`

**Estimated scope:** M

### Checkpoint: After Tasks 1–5

- [x] `pytest tests/test_line_discount.py tests/test_manual_delivery_sum.py tests/test_kp_persistence_mixed.py tests/test_archive_invoice_export.py -q`
- [x] Старый JSON счёта в `test_archive_invoice_export.py` зелёный без правки ожиданий

### Phase 3: Файлы

## Task 6: PDF и обычный Excel

**Description:** Цена и сумма строки в PDF и обычном Excel берутся из процента строки. Строка доставки процента не имеет. Три плиты печатают 56 730,60, 77 553,00 и 99 682,80.

**Acceptance criteria:**
- [x] Сумма изделий в файле равна итогу Task 2
- [x] КП с пустой колонкой печатает ту же цену, что и до этой задачи

**Verification:**
- [x] `pytest tests/test_line_discount.py tests/test_commercial_offer_xlsx.py -q`

**Dependencies:** Task 4

**Files likely touched:**
- `core/commercial_offer.py`
- `core/commercial_offer_xlsx.py`
- `app/services/archive_service.py`
- `tests/test_line_discount.py`

**Estimated scope:** M

## Task 7: JSON для 1С и «доставка в цене»

**Description:** Подключить A6 и A7. `card_offer_from_kp` кладёт резолвнутый процент в строку снимка. Самовывоз с 10 % и 25 % на строках заказа 874 даёт суммы скидки 1 789,86 и 3 328,00, шапку 16,40 и 5 117,86, документ 26 092,71. Заказ 481 и самовывоз с одним неотрицательным процентом не меняются. Смесь или минус при доставке не вызывает `delivery_invoice_lines`.

**Acceptance criteria:**
- [x] Заказ 481 совпадает с уже сохранённым JSON по цене, проценту, суммам и доле доставки
- [x] Три плиты с разными процентами и долей доставки: сумма документа = изделия после своих процентов + доставка
- [x] Хеш снимка меняется при смене процента одной строки и не меняется при том же проценте в шапке и в NULL-колонке

**Verification:**
- [x] `pytest tests/test_archive_invoice_export.py tests/test_delivery_invoice_parity.py tests/test_embed_delivery_in_unit_price.py tests/test_line_discount.py -q`

**Dependencies:** Task 4

**Files likely touched:**
- `core/invoice_export.py`
- `core/embed_delivery_in_unit_price.py`
- `core/commercial_offer_xlsx.py`
- `app/services/archive_service.py`
- `tests/test_line_discount.py`
- `tests/test_archive_invoice_export.py`

**Estimated scope:** L

## Task 8: Замена марки

**Description:** `guid_replace` берёт процент заменяемой строки. Новый прайс записывается в `unit_price`, `discounted_price` считается от этого процента. Процент строки не заменяется процентом шапки.

**Acceptance criteria:**
- [x] Строка с −5 % после замены марки остаётся с −5 %, итог пересчитан от нового прайса
- [x] Строка с NULL по-прежнему считается процентом шапки

**Verification:**
- [x] `pytest tests/test_guid_replace.py tests/test_line_discount.py -q`

**Dependencies:** Task 4

**Files likely touched:**
- `core/guid_replace.py`
- `app/services/guid_replace_service.py`
- `tests/test_guid_replace.py`

**Estimated scope:** S

### Checkpoint: After Tasks 6–8

- [x] Команды Task 6, Task 7 и Task 8 зелёные одним прогоном
- [x] `pytest tests/test_archive_invoice_export.py tests/test_delivery_invoice_parity.py -q` без падений на старых ожиданиях

### Phase 4: Экраны

## Task 9: Конструктор — столбец и целевая сумма

**Description:** В трёх вариантах таблицы «Позиции» столбец «Скидка, %». Правка строки сохраняет процент через черновик. Цена и сумма на экране совпадают с квантованием Task 2. «Применить скидку» и целевая сумма зовут общий процент и затирают строки. Цель выше суммы изделий даёт минус. Окно 16 % удалено. Процент вне −100…100 показывает ошибку и не сохраняется.

**Acceptance criteria:**
- [x] Столбец есть у плит, у марки с классом и у ступеней
- [x] Целевая сумма 250 000 ₽ на базе 235 523 ₽ без доставки подставляет один отрицательный процент
- [x] Тест, который ждал окно «ПОДТВЕРЖДАЮ», теперь ждёт сохранение без окна

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx src/features/commercial-offer/lib/lineDiscountDisplay.test.ts`

**Dependencies:** Task 5

**Files likely touched:**
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.tsx`
- `frontend/src/features/commercial-offer/components/LineRowActions.tsx`
- `frontend/src/features/commercial-offer/lib/lineDiscountDisplay.ts`
- `frontend/src/features/commercial-offer/lib/discountFromTargetSum.ts`
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx`
- `app/schemas/commercial.py`

**Estimated scope:** M

## Task 10: Карточка архива

**Description:** Блок «Скидка» показывает одно число, включая минус, или «разная». Поле ввода при разных строках пустое, подсказка «разная». Общее применение затирает строки. У каждой позиции в карточке можно ввести свой процент; сохранение идёт в PATCH из Task 5. Окно 16 % удалено.

**Acceptance criteria:**
- [x] Три разных процента дают подпись «разная» и пустое поле
- [x] Ввод 5 в поле и применение ставит 5 всем строкам
- [x] Правка одной строки не меняет остальные

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Dependencies:** Task 5

**Files likely touched:**
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`
- `frontend/src/features/commercial-archive/types/archive.ts`

**Estimated scope:** M

## Task 11: Список архива

**Description:** В разделах «в архиве» и «на согласовании» подпись строки списка — одно число с процентом, если разрешённые проценты равны, иначе «разная». Минус показывается как «−5%». Разделы «в производстве» и «завершённые» эту подпись не получают.

**Acceptance criteria:**
- [x] Список из пяти процентов показывает «5%»
- [x] Список из 10 и 0 показывает «разная»
- [x] Список из −5 и −5 показывает «−5%»

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-archive/components/ArchiveOfferList.test.tsx`

**Dependencies:** Task 5

**Files likely touched:**
- `frontend/src/features/commercial-archive/components/ArchiveOfferList.tsx`
- `frontend/src/features/commercial-archive/components/ArchiveOfferList.test.tsx`
- `app/schemas/archive.py`
- `app/services/archive_service.py`

**Estimated scope:** S

### Checkpoint: After Tasks 9–11

- [x] Команды из спеки, блок Commands, зелёные целиком
- [x] Окно «ПОДТВЕРЖДАЮ» больше не ищется тестами конструктора и карточки

## Task 12: После разных процентов строк «Применить скидку» и целевая сумма работают

**Description:** Когда проценты строк отличаются от шапки, остаток «итог сервера минус изделия по проценту шапки» — не доставка. Экран конструктора восстанавливает доставку как итог сервера минус сумма `unit_price × (1 − процент строки / 100) × qty` без округления каждой строки. Поле целевой суммы открывается на фактическом итоге: в конструкторе это `totals.total_with_vat`, в карточке архива — `finance.total_amount`. Черновик, где каждая строка следует шапке, считается как раньше.

**Acceptance criteria:**
- [x] Три плиты 10 / 0 / −5, шапка 0, доставка 0, итог 233 966,40: «Применить» 5 не показывает ошибку доставки и отправляет 5
- [x] Цель 250 000 отправляет процент около −6,14674575 и не блокируется
- [x] Черновик, где каждая строка следует шапке, ведёт себя как прежний тест
- [x] Поле цели открывается на фактическом итоге документа, не на реконструкции из шапки

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Dependencies:** Task 9, Task 10

**Files likely touched:**
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.tsx`
- `frontend/src/features/commercial-offer/lib/discountFromTargetSum.ts`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Estimated scope:** S

## Not in this plan

- Проверочный JSON со смесью плюса и минуса для живой 1С. Допущение 7 спеки, на задачи не влияет.
- Замок строки от целевой суммы.
- Отдельное поле наценки.
- Отправка `delta_` при сохранении КП.
