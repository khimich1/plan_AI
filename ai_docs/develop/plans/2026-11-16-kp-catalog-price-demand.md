# Implementation Plan: Спрос на цену из сохранённого КП

**Created:** 2026-11-16
**Status:** к ревью, код не начат
**Spec:** [`ai_docs/specs/kp-plate-price-demand.md`](../../specs/kp-plate-price-demand.md)
**Idea:** [`ai_docs/ideas/kp-plate-price-demand.md`](../../ideas/kp-plate-price-demand.md)

## Overview

Сохранённое КП с пустой ценой плиты, сваи, ступени, марша, ФБС, мостовой или составной сваи получает статус «ждёт цену». Статус прячет КП от счёта, договора и производства без правки таблиц `kp_*`. Экономист пишет число в прайс этого изделия или закрывает ячейку «не производим». После цены строки и итог КП пересчитываются, статус сам становится «в архиве», срабатывает обычный колокольчик ГУИДа.

Локально. `./run+logs.sh` не останавливать. Деплой не входит. Коммит только по просьбе.

## Что проверено по коду

Точки врезки. Остальное не переписывать.

- **Мастер не доводит до сохранения.** `enforce_calculate_prerequisites` (`commercial_calculation_service.py`) вызывает `ensure_order_priced`. `infer_can_proceed_to` и `collect_wizard_validation_errors` (`commercial_wizard_step_service.py`) блокируют по `unpriced_position_labels` у всех видов. Сохранение стоит после «Результата».
- **Хранение.** `unit_price` и `discounted_price` — `NOT NULL` у шести таблиц `kp_*`, `NULL` допускает только `kp_plates.unit_price`. Запись — `float(... or 0.0)`. `_restore_unit_price` при чтении возвращает `0.0`, а `collect_unpriced_positions` считает `0.0` ценой. Поэтому цена «нет» хранится не числом, а статусом.
- **Что уже закрыто статусом.** `move_to_production`, выгрузка счёта, договор поставки и индекс GUID берут только «в архиве». Список архива (`core/kp/offers_read.py`) раскладывает по статусу в четыре вкладки, неизвестный статус не попадает ни в одну.
- **Что не закрыто.** `archive_service.generate_document` не смотрит ни на статус, ни на цену. `hydrate_draft_from_saved_kp` строит черновик из `order_data_from_kp_info`, где цена `0.0` выглядит оценённой.
- **Правка.** «в архиве» и «на согласовании» зашиты в `_CONSTRUCTOR_STATUSES` (`kp_persistence_service.py`), в `hydrate_draft_from_saved_kp` и `save_offer` (`commercial_draft_lifecycle.py`), во фронте в `CONSTRUCTOR_STATUSES` и `DELIVERY_SCHEDULE_HIDDEN_STATUSES` (`OfferDetailsDrawer.tsx`).
- **Статус КП.** Запись статуса — `KpRepository.update_offer_status` (`kp_repository.py:177`). В режиме обновления `save_offer` статус не пишет, оставляет прежний.
- **Хуки ГУИДа.** `notify_kp_guid_missing` и `_sync_guid_queue` в `save_offer` идут только при «в архиве». Их надо повторить при переходе в «в архиве» после цены.
- **Не трогать:** `price_queue`, `guid_demand`, `get_price`, `build_price_rows_production`, схему `kp_*`, `offers_service.create_offer`, файл «Обновить цены».

## Architecture Decisions

- **A1. Статус вместо флажка.** `KpStatus.AWAITING_PRICE = "ждёт цену"`. Признак «строка без цены» — статус плюс ячейка спроса по ключу, а не число в колонке. Уточнение Phase 4: ценой строки считается только положительная `unit_price`; число в прайсе её не заменяет. См. спеку, «Строка с ценой» и D-stale.
- **A2. Один хелпер.** `has_unpriced_lines(order_data, db_path)` в `core/commercial_pricing.py` рядом с `collect_unpriced_positions`. Он остаётся для спроса и проверки «прайс закрывает ячейку». Статус `save_offer` и флип с Phase 4 выбираются по положительной `unit_price` строки, не через этот хелпер.
- **A3. Спрос в `catalog_price_demand`** в `pb.db`. Ключ — вид и ячейка. `open`, `priced`, `refused`. Номера КП — список.
- **A4. Куда пишется число:** плита → `prices`, свая → `pile_prices`, ступень → `step_prices`, марш → `march_prices`, ФБС → `fbs_prices`, мостовая → `bridge_pile_prices`, составная → `composite_pile_prices`.
- **A5. Пересчёт.** Плита: клиентская формула одной позиции, без оптимизации. Остальные: цена штуки. Строки и итог пишет `update_offer_from_order_data` так, чтобы у плит сохранились `nomenclature_id`, `length_dm_raw` и `concrete_grade` (Task 14). Затем `update_offer_status` и хуки ГУИДа.
- **A6. Сохранение отвечает успехом.** `UnpricedPlatesError` из `generate_files` ловится после записи КП, в ответе `file_notice`.
- **A7. Вкладка.** «ждёт цену» живёт во вкладке «В архиве». Кнопки счёта и «В производство» скрыты по статусу.

## Task List

### Phase 1: Статус и мастер

## Task 1: Статус «ждёт цену» и его защита

**Description:** Значение статуса и все места, где КП по статусу должно вести себя как архивное, но без действий счёта и производства. Статус вводится только в коде, ничего его пока не ставит.

**Acceptance criteria:**
- [x] `KpStatus.AWAITING_PRICE` есть, КП в этом статусе попадает во вкладку «В архиве».
- [x] `_CONSTRUCTOR_STATUSES`, `hydrate_draft_from_saved_kp` и проверка в `save_offer` принимают новый статус.
- [x] `generate_document` из архива отклоняет КП в «ждёт цену». `move_to_production` и счёт его не берут (проверить тестом).
- [x] `order_data_from_kp_info` для этого статуса отдаёт `unit_price = None` у строк с ценой ≤ 0. Для остальных статусов чтение не меняется.
- [x] Хелпер `has_unpriced_lines` возвращает ответ по всем семи видам.

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py tests/test_archive_service.py -q -k "awaiting or status or archive"`

**Dependencies:** нет

**Files likely touched:**
- `core/domain/enums.py`
- `core/commercial_pricing.py`
- `core/kp/offers_read.py`
- `core/kp_order_data.py`
- `core/kp_persistence_service.py`

**Estimated scope:** M

## Task 2: Мастер пускает до сохранения

**Description:** Пустая цена перестаёт блокировать расчёт, шаги и результат у всех видов. Запрет сборки файла остаётся. Широкая плита и неверная ширина блокируют как раньше.

**Acceptance criteria:**
- [x] `enforce_calculate_prerequisites` не вызывает `ensure_order_priced`.
- [x] `infer_can_proceed_to` не режет шаг по `unpriced_position_labels`. `ERR_UNPRICED_PLATES` не возвращается как запрет.
- [x] «Нет цен для позиций» остаётся предупреждением. Итог на «Результате» помечен как сумма без этих позиций.
- [x] `generate_files` по-прежнему падает на пустой цене любого вида.
- [x] Во фронте «Готово, далее» у плиты и у остальных видов не зависит от `hasUnresolvedUnpricedPlates`. Широкая плита и неверная ширина по-прежнему блокируют.

**Verification:**
- [x] `pytest tests/test_commercial_unpriced_plates_resolve.py tests/test_commercial_service_order_data.py tests/test_commercial_web_flow.py -q`
- [x] `cd frontend && npm test -- --run src/features/commercial-offer/components/steps/PlateInputStep.test.tsx`

**Dependencies:** нет

**Files likely touched:**
- `app/services/commercial_calculation_service.py`
- `app/services/commercial_wizard_step_service.py`
- `frontend/src/features/commercial-offer/components/steps/PlateInputStep.tsx`
- `frontend/src/features/commercial-offer/components/CommercialOfferWizard.tsx`
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.tsx`

**Estimated scope:** M

## Task 3: Сохранение в «ждёт цену»

**Description:** `save_offer` определяет статус по `has_unpriced_lines`. Режим `database` и КП «на согласовании» с пустой ценой отклоняются. Обновление существующего КП пишет статус через `update_offer_status`. Файл не валит сохранение, в ответе `file_notice`. `notify_kp_guid_missing` и `_sync_guid_queue` идут только если итоговый статус «в архиве».

**Acceptance criteria:**
- [x] КП с пустой ценой плиты и сваи сохраняется в статусе «ждёт цену», ответ — успех с `file_notice`.
- [x] `generate_files` на этом черновике по-прежнему бросает `UnpricedPlatesError`.
- [x] Режим `database` с пустой ценой возвращает понятную ошибку.
- [x] Повторное сохранение того же КП после удаления строки переводит его в «в архиве» и запускает хуки ГУИДа.
- [x] КП без пустых цен сохраняется и собирает файл, как сейчас.

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py tests/test_commercial_web_flow.py -q -k "save or unpriced or awaiting"`

**Dependencies:** Task 1, Task 2

**Files likely touched:**
- `app/services/commercial_draft_lifecycle.py`
- `app/schemas/commercial.py`
- `frontend/src/features/commercial-offer/components/SaveOfferSection.tsx`
- `frontend/src/features/commercial-offer/types/commercialOffer.ts`
- `tests/test_catalog_price_demand.py`

**Estimated scope:** M

### Checkpoint: КП ждёт цену

- [x] Мастер доводит до сохранения, КП лежит в «В архиве» со статусом «ждёт цену», файла нет.
- [x] Счёт, договор, «В производство» и скачивание из архива для него недоступны.
- [x] Обычное КП с ценами по-прежнему сохраняется с файлом.
- [ ] `pytest tests/ -q` зелёный.

### Phase 2: Спрос и цена экономиста

## Task 4: Таблица спроса

**Description:** `catalog_price_demand` и функции: открыть, дописать `kp_id`, снять `kp_id`, отметить `priced`, отметить `refused`, перечислить открытые. Ключ по таблице видов из спеки. Если свой `lookup_*` уже находит цену больше нуля, ячейка не открывается. Допуск ±1 дм у плиты не меняется.

**Acceptance criteria:**
- [x] Повторное открытие той же ячейки дописывает `kp_id`, второй строки нет.
- [x] `priced` и `refused` повторно не открываются.
- [x] Плита 1,3 м × нагрузка 8 даёт ключ 13 дм и 8. Две ширины одной плиты — одна ячейка.
- [x] Свая даёт марку и класс бетона. Ступень — нормализованную марку.

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py -q`

**Dependencies:** Task 1

**Files likely touched:**
- `core/catalog_price_demand.py`
- `tests/test_catalog_price_demand.py`

**Estimated scope:** S

## Task 5: Сохранение пишет и снимает спрос

**Description:** `save_offer` после записи открывает ячейки для строк без цены и снимает КП с ячеек, строки которых ушли. Закрывает задачу без цены, если ждущих не осталось.

**Acceptance criteria:**
- [x] Сохранение КП с ПБ 13-2,6-8п открывает ячейку 13 дм × 8п с этим `kp_id`.
- [x] Пересохранение после удаления строки снимает `kp_id`. Последняя ждущая строка — задача закрывается без записи в прайс.
- [x] Ячейка `refused` строку в спрос не открывает.

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py -q`

**Dependencies:** Task 3, Task 4

**Files likely touched:**
- `app/services/commercial_draft_lifecycle.py`
- `app/services/catalog_price_demand_service.py`
- `tests/test_catalog_price_demand.py`

**Estimated scope:** S

## Task 6: Цена экономиста

**Description:** Число больше нуля пишется в таблицу прайса вида. Ячейка становится `priced`. У каждого ждущего КП строки этой ячейки с ценой 0 получают `unit_price` (плита — доля ширины и рез, остальные — цена штуки), пересохраняются строки и итог. Привязанный черновик получает то же. Если у КП не осталось строк без цены, `update_offer_status` → «в архиве», затем `notify_kp_guid_missing` и `_sync_guid_queue`.

**Acceptance criteria:**
- [x] Цена сваи записана в `pile_prices`, `unit_price` строки равен ей, статус «в архиве», файл собирается.
- [x] Цена плиты 1,2 м записана в `prices`. Узкая плита получает долю `ширина / 1,2` и рез. Две ширины — две разные суммы.
- [x] Если у КП осталась другая пустая ячейка, статус остаётся «ждёт цену».
- [x] Уже собранный файл сам не заменяется.

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py tests/test_price_rows_missing_base.py -q`

**Dependencies:** Task 5

**Files likely touched:**
- `app/services/catalog_price_demand_service.py`
- `core/catalog_price_demand.py`
- `core/kp_price_recalc.py`
- `app/repositories/kp_repository.py`
- `tests/test_catalog_price_demand.py`

**Estimated scope:** M

## Task 7: «Не производим»

**Description:** Закрытие без числа ставит `refused`, прайс не пишет, КП не пересчитывает. Предпросмотр той же ячейки показывает «завод не производит». КП остаётся «ждёт цену», пока строка не убрана.

**Acceptance criteria:**
- [x] Повтор «ПБ 13-2,6-8п» после отказа не создаёт задачу.
- [x] В прайсе строки 13×8 нет.
- [x] Удаление строки и пересохранение переводят КП в «в архиве».

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py -q`

**Dependencies:** Task 5

**Files likely touched:**
- `core/catalog_price_demand.py`
- `app/services/catalog_price_demand_service.py`
- `app/services/commercial_service.py`
- `tests/test_catalog_price_demand.py`

**Estimated scope:** S

### Checkpoint: экономист без экрана

- [x] Цена и отказ проходят в тестах сервиса.
- [x] Очередь ГУИДа и `price_queue` теми же тестами не меняются.
- [ ] `pytest tests/ -q` зелёный.

### Phase 3: API и экраны

## Task 8: API задач

**Description:** Эндпоинты списка открытых ячеек, ввода цены и «не производим». Права admin и economist. Ответ списка — вид, подпись, ячейка, номера КП.

**Acceptance criteria:**
- [x] Список возвращает открытые ячейки с номерами КП.
- [x] Ввод цены и отказ вызывают сервис задач 6 и 7. Ошибки как у соседних эндпоинтов номенклатуры.
- [x] Менеджер список не получает.

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py tests/test_nomenclature_import.py -q`

**Dependencies:** Task 6, Task 7

**Files likely touched:**
- `app/api/v1/endpoints/nomenclature.py`
- `app/schemas/nomenclature.py`
- `app/services/nomenclature_queue_service.py`
- `tests/test_catalog_price_demand.py`

**Estimated scope:** M

## Task 9: Колокольчик

**Description:** Новый kind рядом с `kp_guid_missing`, те же получатели-экономисты. Дедуп по `(kp_id, вид, ячейка)`. Колокольчик ГУИДа не меняется. Текст и ссылка `/prices?view=queue` во фронте.

**Acceptance criteria:**
- [x] После сохранения КП в «ждёт цену» у экономиста есть непрочитанное уведомление.
- [x] Клик ведёт на `/prices?view=queue`.
- [x] Повтор той же ячейки того же КП второе непрочитанное не создаёт.

**Verification:**
- [x] `pytest tests/test_catalog_price_demand.py tests/test_notifications.py -q`
- [x] `cd frontend && npm test -- --run src/features/notifications`

**Dependencies:** Task 5

**Files likely touched:**
- `app/schemas/notifications.py`
- `app/services/kp_guid_notify.py`
- `frontend/src/features/notifications/api/notifications.ts`
- `tests/test_catalog_price_demand.py`

**Estimated scope:** S

## Task 10: Список «Нет в прайсе»

**Description:** Блок на виде очереди `/prices`: вид, ячейка, номера КП, поле цены, «Не производим». У плиты подпись «цена плиты 1,2 м». «задач нет» учитывает и этот список.

**Acceptance criteria:**
- [x] Открытые ячейки плиты и сваи видны в одном списке с номерами КП.
- [x] Ввод цены и «Не производим» вызывают API, строка уходит.
- [x] При всех пустых списках «задач нет». Ссылки «Себестоимость» и «Обновить цены» на месте.

**Verification:**
- [x] `cd frontend && npm test -- --run src/features/price-desk/components/PricesView.test.tsx`
- [ ] Ручная проверка: `/prices` показывает новый блок и не прячет старые. Сервер на 5173/8000 не запущен, `./run+logs.sh` не трогал.

**Dependencies:** Task 8

**Files likely touched:**
- `frontend/src/features/price-desk/components/CatalogPriceDemandSection.tsx`
- `frontend/src/features/price-desk/components/PricesView.tsx`
- `frontend/src/features/nomenclature/hooks/useNomenclatureQueries.ts`
- `frontend/src/features/price-desk/components/PricesView.test.tsx`

**Estimated scope:** M

## Task 11: Статус в архиве

**Description:** Карточка и список архива показывают статус «ждёт цену» с отдельной иконкой. Правка из этого статуса разрешена. Кнопки счёта и «В производство» скрыты. График доставки скрыт.

**Acceptance criteria:**
- [x] `statusEmoji` возвращает значок для «ждёт цену».
- [x] `CONSTRUCTOR_STATUSES` и `DELIVERY_SCHEDULE_HIDDEN_STATUSES` включают его.
- [x] Кнопки счёта и «В производство» для него не видны.

**Verification:**
- [x] `cd frontend && npm test -- --run src/features/commercial-archive`

**Dependencies:** Task 1

**Files likely touched:**
- `frontend/src/features/commercial-archive/lib/format.ts`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Estimated scope:** S

## Task 12: Договорная не закрывает пустой прайс

**Description:** На строке без цены завода поле договорной цены не показывается. Сервер отклоняет такую установку. Строка с уже стоящей договорной остаётся.

**Acceptance criteria:**
- [x] У сваи без цены нет поля «Договорная цена», на экране «нет в прайсе».
- [x] Прямой вызов установки договорной на строку без прайса возвращает ошибку, `unit_price` остаётся пустым.
- [x] Строка с уже стоящей договорной ценой файл по-прежнему выпускает.

**Verification:**
- [x] `cd frontend && npm test -- --run src/features/commercial-offer/components/KpGradedPreviewPanel.test.tsx`
- [x] `pytest tests/test_commercial_draft_oneoff_price.py -q`

**Dependencies:** Task 2

**Files likely touched:**
- `frontend/src/features/commercial-offer/components/KpGradedPreviewPanel.tsx`
- `app/services/commercial_draft_lifecycle.py`
- `tests/test_commercial_draft_oneoff_price.py`

**Estimated scope:** S

### Checkpoint: готово к ревью

- [ ] `pytest tests/ -q` зелёный. Повторный прогон 2026-11-16: 29 failed, 4256 passed, 9 skipped, 1 error. Два падения из‑за старого запрета пустой цены сняты. `tests/test_price_rows_missing_base.py` в полном прогоне дал цену 598 вместо 0, отдельно файл зелёный (4 passed). Остальные падения есть и на HEAD без этой фичи. Утверждение «остальные падения есть и на HEAD» не проверено прогоном чистого HEAD, сравнение вынесено в чекпоинт Phase 4.
- [x] `cd frontend && npm run build` зелёный.
- [ ] На `/prices` виден «Нет в прайсе», старые три списка на месте. Живой экран не открывался: порты 8000 и 5173 пустые. Vitest `PricesView.test.tsx` показывает заголовок «Нет в прайсе» рядом с «Выгрузка из 1С», «Себестоимость» и «Обновить цены».
- [x] КП с пустой ценой сохраняется, после цены экономиста становится «в архиве» и скачивается с суммой.

### Phase 4: Исправления после ревью

## Task 13: Строка без положительной цены не уходит в архив

**Description:** Статус сохранения и флип смотрят на положительную `unit_price` самой строки, а не на наличие числа в прайсе. `has_unpriced_lines` остаётся для спроса и проверки «прайс закрывает ячейку». Если цены в строке нет, а в прайсе она уже есть, сохранение возвращает ошибку «пересчитайте позицию» и не пишет ноль. Флип в «в архиве» только когда все строки с положительной ценой. Защиту `generate_document` и счёта по статусу не расширять на все старые КП: новых нулей после этой задачи быть не должно.

**Acceptance criteria:**
- [x] Прайс уже содержит цену, в черновике `unit_price` пустая или 0. Сохранение не ставит «в архиве» и не пишет 0.0.
- [x] Две ячейки, оценена одна. Статус остаётся «ждёт цену», даже если вторая ячейка уже есть в прайсе.
- [x] Договорная положительная цена по-прежнему считается ценой строки.
- [x] pytest целевой: `tests/test_catalog_price_demand.py` и тесты сохранения КП.

## Task 14: Пересчёт не стирает поля плиты

**Description:** При записи цены экономиста меняются только цены подходящих строк и итог КП. `nomenclature_id`, `length_dm_raw` и `concrete_grade` сохраняются. Незатронутые строки не меняются. Предпочтительный способ — дописать недостающие поля плит из сырых строк КП перед существующим сохранением, не меняя общие билдеры `order_data`. Общие `order_data_from_kp_plates` и точечный SQL не обязательны.

**Acceptance criteria:**
- [x] Две плиты с заполненными `nomenclature_id`, `length_dm_raw`, `concrete_grade`. После оценки одной ячейки у обеих поля на месте, цена изменилась только у подходящей строки.
- [x] pytest целевой в `tests/test_catalog_price_demand.py`.

## Task 15: Ошибка списка спроса видна

**Description:** `CatalogPriceDemandSection` при `isError` показывает текст ошибки через `getErrorMessage`, в том же стиле, что соседние секции цен. Загрузка и пустой список остаются как сейчас.

**Acceptance criteria:**
- [x] Витест: мок запроса с ошибкой показывает текст, формы цен нет.

### Checkpoint: исправления после ревью

- [x] Целевой pytest задач 13–14 и vitest задачи 15 зелёные.
- [ ] Полный `pytest tests/ -q` сравнен с чистым HEAD: новых падений от фичи нет. Прежний чекпоинт «29 failed, 1 error, есть и на HEAD» подтверждён только словами исполнителя; здесь записать факт сравнения.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| `0.0` в `kp_*` читается как цена и файл уходит с нулём | Высокий | Статус «ждёт цену», `D-shield`, отказ в `generate_document`, тест на возврат в мастер |
| Потребитель КП берёт строки в обход статуса | Высокий | Проверка в Task 1: счёт, договор, «В производство», индекс GUID. Если найдётся ещё потребитель без фильтра по статусу — добавить в Task 1 |
| Ослабление мастера отпустит широкую плиту или неверную ширину | Средний | Убирается только ветка пустой цены. Тесты на широкую плиту и ширину остаются красными, если шаг пустили |
| Переход в «в архиве» после цены не запустит хуки ГУИДа | Средний | Хуки вызываются в одном месте задачи 6 и покрыты тестом |
| Итог КП остаётся старым, а файл считает новый | Средний | Пересчёт строк и итога одним вызовом `update_offer_from_order_data` |
| Пересчёт плиты случайно запускает оптимизацию или производственную смету | Высокий | Только клиентская формула одной позиции. `build_price_rows_production` не вызывать |
| Менеджер не видит, чего ждёт КП | Низкий | Иконка и статус в карточке, `file_notice` в ответе сохранения |
| Запись цены в прайс идёт до пересчёта | Средний | Если пересчёт упадёт, КП остаётся «ждёт цену». Повторная запись той же цены допустима |

## Open Questions

Нет.
