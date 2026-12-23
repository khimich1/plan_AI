# Implementation Plan: Партия графика — устойчивый учёт остатка (срез A)

**Created:** 2026-12-22
**Status:** срез A дополнен оставшимися правками учёта: PUT после СГП, возврат `unlink` на исходный ключ конкретной списанной строки, размеры identity после purge, повторное открытие лота при `relink`, net-журнал `sgp_send − sgp_unlink + sgp_relink`, backfill `origin_plate_id`, размеров журнала и origin склада, GET identity до unlink, crash-safe пересборка items, ключ спроса на фронте, срочные остатка после разреза до СГП. Срез B не открывался. Срез A целиком не закрыт: вне этой правки остаются D14 без журнала, потолок фронта `Math.max`, чекбоксы плана и смесь балкона.
**Spec:** [`ai_docs/specs/partiya-grafika-ustoychivyy-uchet.md`](../../specs/partiya-grafika-ustoychivyy-uchet.md)
**Idea:** [`ai_docs/ideas/partiya-grafika-ustoychivyy-uchet.md`](../../ideas/partiya-grafika-ustoychivyy-uchet.md)

## Overview

Срез A чинит учёт уже существующих партий графика. Повторный PUT обновляет партию и сохраняет `delivery_batch.id`. Выпуск марки разносится по партиям один раз: раньше `produce_by`, при равенстве меньший `id`. Срочные позиции и срок подложки читают остаток и дату конкретной партии; хвост строки раннюю дату не получает.

Мастер плана, видимость графика, `paid_at` и документы графика не меняются. Число остатка на карточке партии не добавляется. Схема меняется минимально: позиции партий переживают purge строки КП, разрез плана сохраняет ключ спроса.

## Подтверждённые решения

1. Импорт XLSX поверх живого графика после сохранения создаёт новые партии — оставляем.
2. Число остатка на карточке партии не добавляем; менеджер видит цвет, прогноз и подсказку.
3. Пока факт не привязан к партии, выпуск закрывает раннюю партию (`produce_by`, затем `id`) — для среза A приемлемо.

Открытых блокирующих вопросов нет.

## Architecture Decisions

- **A1. PUT = полный набор + upsert.** Партия с `id` обновляется, без `id` создаётся, отсутствующая в теле удаляется. `_replace_batches` больше не делает `DELETE` всех партий графика.
- **A2. `BatchIn.id` необязателен.** `null`/нет поля → создать. Чужой, повторный или `< 1` → 422. Принадлежность проверяется по текущему `schedule_id`.
- **A3. Один разнос выпуска.** Чистая `allocate_produced_to_batches` в `core/delivery_schedule_check.py`. Её читают светофор GET и гейт PUT. Срочные используют тот же порядок ключей.
- **A4. Гейт видит настоящий `id`.** Сохранённая партия передаёт серверный номер. Новая карточка без номера идёт после сохранённых, между собой — по индексу в теле. Подмена `id=idx` для всех партий снимается.
- **A5. Два остатка не сливаются.** Светофор вычитает `on_sgp`. Срочные режут `get_plate_qty_remaining`. Разрез срочных сначала разносит `produced` по полным `batch.qty`, потом режет пул.
- **A6. Несколько срезов на строку.** `collect_urgent_positions` может вернуть несколько `UrgentPosition` на один `plate_id`. `_deadline_by_plate_id` берёт `min` срок открытых срезов.
- **A7. Живые сервисы передают `produced`.** Источник факта тот же (`on_sgp` через `KpReadinessService`). Ключ спроса склада хранится в `completed_plates.origin_plate_id`; журнал после purge хранит ключ и размеры identity. Вес ключа = `max(0, Σ sgp_send − Σ sgp_unlink + Σ sgp_relink)`. Контуры разные: светофор/гейт после разноса режут produced текущим живым qty потребности; срочные и подложки передают фактический выпуск без этого потолка. Без словаря unit-тесты считают `produced = 0`. Сбой readiness на сроке подложки — `ProductionSubstrateError`, не `produced=0`. Если журнал марки есть, веса текущего qty не используются.
- **A8. Мастер не трогаем.** `analyze_substrates` по-прежнему собирает срочные из отмеченных плит и `execution_terms`.
- **A9. Устойчивый ключ спроса.** `delivery_batch_item.plate_id` больше не FK с CASCADE. Разрез плана не переписывает items: остаток получает `origin_plate_id`. GET, светофор, срочные и подложки читают остаток по этому ключу после purge и после разреза.
- **A10. Потолок PUT после СГП.** Σ qty ключа ≤ живой qty + текущий `on_sgp` того же ключа. Состав GET после частичного выпуска сохраняется.
- **A11. Возврат с СГП.** `unlink` сажает qty на исходный ключ спроса конкретной списанной строки. Ключ склада хранится явно. После purge размеры берутся из журнала или складской строки этой отправки; неизвестные размеры не совпадают. FIFO по `id` ключом не является. Живая строка потребности или новая строка с `origin_plate_id`. Fallback без журнала не склеивает две независимые строки одной марки.
- **A16. Две строки одной марки после unlink.** Вернули одну складскую строку: GET возвращаемой потребности снова 3 и 5, сосед на СГП не меняется, PUT состава GET проходит. То же при разных длинах и одном `plan_id`.
- **A17. Relink открывает лот.** `relink` пишет ключ спроса в журнал и на складскую строку. Повторный `unlink` возвращает qty на исходный ключ и не создаёт независимую потребность.
- **A12. Backfill origin.** Миграция заполняет старые остатки разреза по `(kp_id, position_number, identity марки)`. `NULL` только у строки-ключа. Пустые размеры журнала и пустой origin склада заполняются только при однозначной identity; две длины одной марки не склеиваются.
- **A18. GET identity после purge.** Размеры берутся из журнала, иначе со складской строки того же origin, иначе из единственной известной складской identity марки. Две identity не выбираются по первому имени.
- **A13. Crash-safe items.** Leftover `delivery_batch_item_durable` восстанавливает состав; пустой CREATE не затирает незавершённую пересборку.
- **A14. Фронт ключа спроса.** UI агрегирует строки одной потребности; overflow, карточка, шаблон, импорт и PUT говорят ключом GET.
- **A15. Срочные до СГП.** После разреза объём в плане закрывает раннюю партию; остаток 5 целиком поздний.

## Implementation order

| Phase | Focus | Depends |
|-------|-------|---------|
| 1 | Красные тесты T1–T23 и перепись старых ожиданий | — |
| 2 | Схема `BatchIn.id`, upsert партий, фронт хранит `id` | 1 |
| 3 | Честный разнос в `check_batches`, гейт с реальными `id` | 2 |
| 4 | `batch_id` в выборке, разрез срочных, `produced` в сервисах, `min` срок подложки | 3 |
| 5 | Регрессия мастера и полный прогон | 4 |
| 6 | Устойчивая идентичность: схема, разрез, живой СГП | 5 |
| 7 | Оставшиеся правки среза A: PUT после СГП, unlink, backfill, crash-safe, фронт, срочные до СГП | 6 |
| 8 | Unlink двух строк одной марки и net-журнал `sgp_send − sgp_unlink` | 7 |
| 9 | Unlink разных длин, неизвестные размеры не совпадают, relink открывает лот | 8 |
| 10 | Срез A cleanup: снять debug, GET/PUT до unlink, backfill журнала и склада | 9 |

## Task List

### Phase 1: Красные тесты

## Task 1: RED — устойчивый номер, остаток, срочные, фронт

**Description:** Сначала падающие проверки T1–T23. Старые сценарии не удалять: где тест закрепляет ложный остаток или один срок на всю строку — переписать ожидание.

**Acceptance criteria:**
- [ ] T1–T5, T10–T11, T22 описаны до правки upsert
- [ ] T6–T9 описаны до правки `check_batches`
- [ ] T12–T20 описаны до правки срочных и подложек
- [ ] T21 описан до правки `scheduleDraft`
- [ ] T23 не меняет ожидания `analyze_substrates`

**Verification:**
- [ ] Целевые pytest и vitest красные на новых/переписанных ожиданиях

**Dependencies:** None

**Files likely touched:**
- `tests/test_delivery_schedule_service.py`
- `tests/test_delivery_schedule_check.py`
- `tests/test_delivery_schedule_endpoints.py`
- `tests/test_production_urgent.py`
- `tests/test_production_urgent_service.py`
- `tests/test_production_substrate_service.py`
- `frontend/src/features/delivery-schedule/lib/scheduleDraft.test.ts`

**Estimated scope:** Medium

### Phase 2: Устойчивый номер партии

## Task 2: PUT upsert и контракт `id`

**Description:** `BatchIn.id` optional `ge=1`. Сервис обновляет партии текущего графика, создаёт новые, удаляет снятые. Повторный PUT без `id` создаёт партии заново (R7). Фронт хранит серверный `id` отдельно от React-`key` и отправляет его в PUT. Импорт и новая карточка остаются без номера.

**Acceptance criteria:**
- [ ] R1–R13
- [ ] T1–T5, T21, T22 зелёные
- [ ] Импорт поверх сохранённого графика после сохранения создаёт новые партии

**Verification:**
- [ ] `pytest tests/test_delivery_schedule_service.py tests/test_delivery_schedule_endpoints.py -q`
- [ ] `cd frontend && npm run test && npm run typecheck`

**Dependencies:** Task 1

**Files likely touched:**
- `app/schemas/delivery_schedule.py`
- `app/services/delivery_schedule_service.py`
- `frontend/src/features/delivery-schedule/types/deliverySchedule.ts`
- `frontend/src/features/delivery-schedule/lib/scheduleDraft.ts`
- тестовые литералы `BatchDraft` (`id: null`)

**Estimated scope:** Medium

### Checkpoint: номер партии
- [ ] Два PUT с возвращёнными `id` оставляют те же `delivery_batch.id`
- [ ] Чужой `id` → 422, старые партии на месте

### Phase 3: Честный остаток светофора и гейта

## Task 3: Разнос `produced` по партиям

**Description:** Выпуск марки закрывает партии этой `plate_id` один раз. Остаток позиции = `qty − allocated`. `check_batches` считает `remaining_qty` и дорожки после разноса. Формула дорожек, пороги и симуляция ёмкости прежние. Гейт PUT передаёт серверный `id`, если он есть.

**Acceptance criteria:**
- [ ] R14–R21
- [ ] Партии 3+5, `produced=3` → остатки 0 и 5
- [ ] GET и гейт считают один остаток
- [ ] T6–T11 зелёные

**Verification:**
- [ ] `pytest tests/test_delivery_schedule_check.py tests/test_delivery_schedule_service.py -q`

**Dependencies:** Task 2

**Files likely touched:**
- `core/delivery_schedule_check.py`
- `app/services/delivery_schedule_service.py`
- `tests/test_delivery_schedule_check.py`
- `tests/test_delivery_schedule_service.py`

**Estimated scope:** Medium

### Checkpoint: светофор
- [ ] Поздняя партия после выпуска 3 не выглядит закрытой
- [ ] Одиночная партия по-прежнему `qty − produced`

### Phase 4: Срок и количество по партии

## Task 4: Разрез срочных и срок подложки

**Description:** Выборка партий отдаёт `batch_id`. `collect_urgent_positions` режет срок и количество по открытому остатку партии; хвост без ранней даты. Живые сервисы передают `batch_id` и фактический `on_sgp` на списанный `plate_id` без потолка текущего qty. `_deadline_by_plate_id` пишет самый ранний срок открытых срезов. `analyze_substrates` не меняется.

**Acceptance criteria:**
- [x] R22–R32, R31a, R31b
- [x] T12–T20, T23–T26, T31–T32 зелёные
- [x] Правило №831: ранняя дата не садится на хвост строки
- [x] `needed_by` подложки читает новый разрез
- [x] Живой СГП: партии 3+5, выпуск 6 → только поздний срез qty 2
- [x] Две строки одной марки: выпуск остаётся на списанной `plate_id`

**Verification:**
- [ ] `pytest tests/test_production_urgent.py tests/test_production_urgent_service.py tests/test_production_substrate_service.py tests/test_production_api_integration.py -q`

**Dependencies:** Task 3

**Files likely touched:**
- `app/repositories/kp_repository.py`
- `core/production/urgent.py`
- `app/services/production_urgent_service.py`
- `app/services/production_substrate_service.py`
- `app/services/delivery_schedule_service.py` (два загрузчика: потолок светофора и фактический выпуск для срочных)

**Estimated scope:** Medium

### Checkpoint: Complete
- [x] Целевые pytest из спеки зелёные (включая T24–T37 после повторного ревью)
- [ ] `pytest tests/ -q` — полный прогон в этой правке ревью не повторялся
- [ ] `cd frontend && npm run test && npm run typecheck` — фронт в правках ревью не менялся
- [x] Мастер плана: `deadline_source` срочных остаётся `execution_terms`
- [x] Документы графика, видимость кнопки, `paid_at` не менялись

### Phase 6: Устойчивая идентичность спроса

## Task 5: RED — живой СГП, purge, разрез плана

**Description:** Падающие проверки T38–T44. Тесты вызывают живой `move_plates_to_completed` / `send_to_sgp`, не только `UPDATE qty`. Старый schema-тест CASCADE переписать: items должны пережить удаление строки КП.

**Acceptance criteria:**
- [ ] T38–T44 описаны до правки схемы и загрузчиков
- [ ] Сценарии 3+5 после живого СГП и после разреза 3 из 8

**Verification:**
- [ ] Целевые pytest красные на новых ожиданиях

**Dependencies:** Task 4

**Files likely touched:**
- `tests/test_delivery_schedule_schema.py`
- `tests/test_delivery_schedule_service.py`
- `tests/test_production_urgent_service.py`
- `tests/test_production_substrate_service.py`

**Estimated scope:** Medium

## Task 6: Схема, origin, загрузчики

**Description:** Снять CASCADE. Добавить `origin_plate_id` на `kp_plates` и `plate_status_log`. Остаток разреза копирует ключ спроса. GET и загрузчики читают items после purge. Срочные и подложки вешают партии на живой остаток той же потребности. Журнал марки запрещает fallback на текущий qty.

**Acceptance criteria:**
- [ ] R21b–R21d, D15–D17
- [ ] T38–T44 зелёные
- [ ] Два сохранения по-прежнему держат `delivery_batch.id`

**Verification:**
- [ ] `pytest tests/test_delivery_schedule_schema.py tests/test_delivery_schedule_service.py tests/test_production_urgent_service.py tests/test_production_substrate_service.py tests/test_production_completion_service.py tests/test_kp_db_move_plates_to_completed.py -q`

**Dependencies:** Task 5

**Files likely touched:**
- `core/kp_db_schema.py`
- `core/kp_db_plates_common.py`
- `core/kp_db_audit.py`
- `app/services/delivery_schedule_service.py`
- `app/repositories/kp_repository.py`
- `app/services/production_urgent_service.py`
- `app/services/production_substrate_service.py`

**Estimated scope:** Medium

### Phase 7: Оставшиеся правки среза A

## Task 7: RED — PUT после СГП, unlink, backfill, crash-safe, фронт, срочные до СГП

**Description:** Падающие проверки T45–T52. Живые тесты вызывают `send_to_sgp` / `move_plates_to_completed`, `unlink`, `mark_plates_as_planned`.

**Acceptance criteria:**
- [x] T45–T54 описаны до правки кода
- [x] Сценарии: PUT после СГП; unlink после полного и частичного СГП; разрез до СГП; UI ключ спроса; backfill; leftover durable; шаблон и импорт после разреза

**Verification:**
- [x] Целевые pytest и vitest красные на новых ожиданиях

**Dependencies:** Task 6

## Task 8: PUT, unlink, origin, crash-safe, фронт, срочные остатка

**Description:** Потолок PUT = живой qty + текущий `on_sgp` ключа. `unlink` возвращает qty на исходный ключ. Миграция backfill origin и crash-safe rebuild. UI агрегирует потребность. Срочные и подложки после разреза до СГП видят остаток 5 как позднюю партию.

**Acceptance criteria:**
- [x] R21e–R21g, R31c, D18–D23
- [x] T45–T54 зелёные
- [x] Уже закрытые сценарии среза A не регрессируют

**Verification:**
- [x] `pytest tests/test_delivery_schedule_schema.py tests/test_delivery_schedule_service.py tests/test_production_urgent_service.py tests/test_production_substrate_service.py tests/test_sgp_service.py tests/test_production_completion_service.py -q`
- [x] `cd frontend && npm run test -- src/features/delivery-schedule src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx && npm run typecheck`

**Files likely touched:**
- `core/kp_db_schema.py`
- `app/services/sgp_service.py`
- `app/services/delivery_schedule_service.py`
- `app/services/production_urgent_service.py`
- `app/services/production_substrate_service.py`
- `app/schemas/archive.py`
- `app/services/archive_service.py`
- `frontend/src/features/delivery-schedule/lib/scheduleDraft.ts`
- `frontend/src/features/delivery-schedule/lib/scheduleTemplateRows.ts`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-archive/types/archive.ts`

**Estimated scope:** Medium

### Phase 8: Unlink двух строк одной марки

## Task 9: RED — две строки одной марки, unlink одной

**Description:** Падающая живая проверка T55. Две строки одной марки, обе уходят на СГП, возвращается первая складская строка. T46/T47 с одной строкой этот путь не ловят.

**Acceptance criteria:**
- [x] T55 описан до правки unlink и весов журнала
- [x] T52a описан, если добавляется schema-проверка durable + пустой items

**Verification:**
- [x] Целевой pytest красный на T55

**Dependencies:** Task 8

## Task 10: Unlink конкретной строки и net-веса журнала

**Description:** `unlink` возвращает qty на ключ спроса списанной строки. Загрузчик `on_sgp` берёт `Σ sgp_send − Σ sgp_unlink`. Fallback без журнала не склеивает две независимые строки одной марки.

**Acceptance criteria:**
- [x] R21d, R21f, R21h, D17, D19
- [x] T55 зелёный
- [x] T45–T54 и однострочные сценарии не регрессируют

**Verification:**
- [x] `pytest tests/test_delivery_schedule_service.py tests/test_delivery_schedule_schema.py tests/test_sgp_service.py tests/test_production_urgent_service.py tests/test_production_substrate_service.py -q`

**Files likely touched:**
- `app/services/sgp_service.py`
- `app/services/delivery_schedule_service.py`
- `tests/test_delivery_schedule_service.py`
- `tests/test_delivery_schedule_schema.py`

**Estimated scope:** Medium

### Phase 9: Разные длины, размеры после purge, relink

## Task 11: RED — разные длины и unlink после relink

**Description:** Падающие живые проверки T56–T58. T55 с одинаковыми размерами эти пути не ловит.

**Acceptance criteria:**
- [x] T56–T58 описаны до правки unlink/relink/журнала
- [x] Сценарии: разные длины и один `plan_id`; две одинаковые строки unlink→relink→unlink; одна строка unlink→relink→unlink без маскировки backfill

**Verification:**
- [x] Целевой pytest красный на T56–T58

**Dependencies:** Task 10

## Task 12: Явный ключ склада, размеры журнала, relink открывает лот

**Description:** Складская строка хранит ключ спроса. После purge identity сверяется по известным размерам. `relink` открывает лот того же ключа. Повторный `unlink` не создаёт независимую потребность и не крадёт соседа.

**Acceptance criteria:**
- [x] R21d, R21f, R21h, R21i, D17, D19
- [x] T56–T58 зелёные
- [x] T55 и однострочные T45–T47 не регрессируют

**Verification:**
- [x] `pytest tests/test_delivery_schedule_service.py tests/test_delivery_schedule_schema.py tests/test_sgp_service.py tests/test_sgp_qty_balance.py tests/test_production_urgent_service.py tests/test_production_substrate_service.py tests/test_production_completion_service.py tests/test_kp_db_move_plates_to_completed.py tests/test_delivery_schedule_check.py tests/test_delivery_schedule_endpoints.py tests/test_production_urgent.py -q` — 204 passed

**Files likely touched:**
- `app/services/sgp_service.py`
- `app/services/delivery_schedule_service.py`
- `core/kp_db_schema.py`
- `core/kp_db_audit.py`
- `core/kp_db_plates_common.py`
- `tests/test_delivery_schedule_service.py`

**Estimated scope:** Medium

### Phase 10: Cleanup среза A

## Task 13: Снять debug, проверить GET до unlink, backfill старых ключей

**Description:** Убрать отладочные логи. Зафиксировать GET/PUT двух длин одной марки после полного СГП до unlink. Миграция заполняет пустые размеры журнала и origin склада без склейки разных длин.

**Acceptance criteria:**
- [x] Debug-логи и временные repro-файлы сняты
- [x] GET/PUT до unlink для двух длин и одной строки полного СГП 8
- [x] Backfill уникальной старой отправки; две длины одной марки не склеиваются
- [x] GET fallback: уникальная складская identity марки допустима, две identity не выбираются по имени

**Verification:**
- [x] Целевой pytest графика, СГП, срочных, подложек и production API — 216 passed

**Files likely touched:**
- `app/services/delivery_schedule_service.py`
- `app/services/kp_readiness_service.py`
- `core/kp_db_schema.py`
- `tests/test_delivery_schedule_service.py`
- `tests/test_delivery_schedule_schema.py`

**Estimated scope:** Medium

## Tests T1–T33

| # | Где | Проверка |
|---|---|---|
| T1 | `test_delivery_schedule_service.py` | два PUT с возвращёнными `id` оставляют те же `delivery_batch.id` |
| T2 | тот же | второй PUT без `id` создаёт новые номера (R7) |
| T3 | тот же | PUT с чужим `id` → ошибка, старые партии на месте |
| T4 | тот же | удалили одну из двух партий, сохранили с `id` оставшейся → в БД одна партия, номер оставшейся тот же |
| T5 | тот же | новая партия без `id` рядом с сохранённой: старый `id` жив, у новой другой номер |
| T6 | `test_delivery_schedule_check.py` | партии 3+5 одной `plate_id`, `produced=3` → `remaining_qty` 0 и 5 |
| T7 | тот же | одинаковый `produce_by`, id 1 qty 3 и id 2 qty 5, `produced=3` → 0 и 5 |
| T8 | тот же | `produced` больше суммы партий → остатки 0 и 0 |
| T9 | тот же | одиночная партия по-прежнему `qty − produced` |
| T10 | `test_delivery_schedule_service.py` | GET после seed `completed_plates` на 3 при партиях 3+5: поздняя партия не считается закрытой. Qty строки seed не уменьшает — живой СГП закрывает T27 |
| T11 | тот же | гейт PUT с теми же `id` использует тот же остаток, что GET |
| T12 | `test_production_urgent.py` | две партии 2+3, пул 5, без выпуска → два среза qty 2 и 3 с разными сроками |
| T13 | тот же | партия qty 2, пул 5, есть `execution_terms` → срез 2 с датой партии и хвост 3 со сроком КП |
| T14 | тот же | №831-подобное: ранний срез не назначает свою дату хвосту; `deadline_until` раньше срока КП отрезает только ранний срез |
| T15 | тот же | партии 3+5, `produced=3`, пул 5 → один срез поздней партии qty 5, ранней даты нет. Явный `produced` в чистой функции; живой загрузчик — T24 |
| T16 | тот же | нет партий — поведение как текущие `test_terms_only_urgent` / fallback +14 |
| T17 | `test_production_urgent_service.py` | партия 2 при строке 5 больше не ждёт `qty_remaining == 5` на одном сроке партии; появляются срез партии и хвост |
| T18 | тот же | выборка партий доносит `batch_id`; после seed СГП сервис передаёт ненулевой `produced` |
| T19 | `test_production_substrate_service.py` | `_deadline_by_plate_id` при двух срезах берёт ранний срок; после закрытия раннего среза — срок хвоста |
| T20 | тот же | `test_needed_by_uses_produce_by_over_execution_terms` остаётся зелёным, мок выборки дополнен `batch_id` |
| T21 | `scheduleDraft.test.ts` | `viewToDrafts` / `batchOutToDraft` сохраняют `id`; `draftsToPut` отправляет его; импорт даёт `id: null` |
| T22 | `test_delivery_schedule_endpoints.py` | PUT с `id` возвращает тот же `id` |
| T23 | регрессия мастера | существующие `test_analyze_substrates_*` без смены ожиданий срока: `deadline_source` срочных мастера остаётся `execution_terms` |
| T24 | `test_production_urgent_service.py` | живой СГП: qty уменьшен, `completed_plates` и `plate_status_log.sgp_send` записаны; 3+5 и выпуск 6 → только поздний срез qty 2 |
| T25 | `test_production_substrate_service.py` | срок подложки без заглушки produced после того же живого СГП |
| T26 | тот же | сбой readiness → `ProductionSubstrateError` |
| T27 | `test_delivery_schedule_service.py` | GET после живого СГП: потолок светофора сохраняется, поздний остаток не закрыт повторно |
| T28 | тот же | повтор `id` в одном PUT → ошибка, старые партии на месте |
| T29 | `test_delivery_schedule_endpoints.py` | PUT с `id < 1` → 422 |
| T30 | `test_delivery_schedule_service.py` | гейт: новая партия без `id` первая в теле, сохранённая вторая, один `produce_by` — выпуск закрывает сохранённую первой |
| T31 | `test_production_urgent.py` | хвост без разбираемого срока КП получает +14 |
| T32 | тот же | одинаковый `produce_by`: меньший `batch_id` закрывается первым |
| T33 | `test_delivery_schedule_service.py` | UPDATE чужой партии не стирает её items |
| T34 | `test_production_urgent_service.py` | две строки одной марки, партии 3+5 на первой, живой СГП 6 → выпуск 6 на первой строке, только поздний срез |
| T35 | `test_delivery_schedule_service.py` | тот же двухстрочный СГП: светофор не закрывает позднюю партию чужим выпуском |
| T36 | `test_production_substrate_service.py` | тот же двухстрочный СГП: срок первой строки — поздняя партия |
| T37 | `test_production_api_integration.py` | сбой readiness через `analyze_substrates` → `optimization_status=error` |
| T38 | `test_delivery_schedule_schema.py` | DELETE `kp_plates` не удаляет `delivery_batch_item` |
| T39 | `test_delivery_schedule_service.py` | живой СГП 3 при партиях 3+5 → поздний остаток 5, items на месте |
| T40 | тот же | разрез 3 из 8 + живой СГП 3 → поздний остаток 5 |
| T41 | тот же | полное закрытие плановой строки не опустошает GET и не красит соседа |
| T42 | тот же | две строки одной марки: выпуск первой не меняет остаток соседа |
| T43 | `test_production_urgent_service.py` | живой СГП: срок открытого позднего среза, в том числе после разреза |
| T44 | `test_production_substrate_service.py` | срок подложки после живого СГП — поздняя партия |
| T45 | `test_delivery_schedule_service.py` | PUT после живого СГП 3 из 8 принимает состав GET 3+5 |
| T46 | `test_delivery_schedule_service.py` / `test_sgp_service.py` | полный СГП 8 + unlink 8: qty на исходном ключе, GET 3 и 5, PUT проходит. Одна строка марки |
| T47 | тот же | частичный СГП 3 из 8 без разреза + unlink: нет новой строки с пустым origin. Одна строка марки |
| T55 | `test_delivery_schedule_service.py` | две строки одной марки, обе на СГП, unlink первой: возврат на исходный ключ, GET 3 и 5, PUT проходит, сосед не меняется |
| T56a | тот же | две строки одной марки, разные длины, send B затем A, до unlink: длины GET различны, produced 8+8, PUT 3+5+8 проходит |
| T56 | тот же | две строки одной марки, разные длины, один plan_id, send B затем A, unlink A: возврат на A, B без изменений, GET честный, PUT проходит |
| T59 | тот же | одна строка, полный СГП 8 до unlink: produced 8, PUT 3+5 проходит |
| T60 | `test_delivery_schedule_schema.py` | уникальная старая отправка заполняет размеры журнала и origin склада |
| T61 | тот же | две длины одной марки не склеиваются backfill журнала и склада |
| T57 | тот же | две одинаковые строки: unlink A, relink, unlink снова: возврат на A, сосед не меняется, PUT проходит |
| T58 | тот же | одна строка: полный СГП, unlink, relink, unlink: origin сохранён, GET снова открывает партии, PUT проходит |
| T48 | `test_production_urgent_service.py` | разрез 3 из 8 до СГП: остаток 5 целиком поздний |
| T49 | `test_production_substrate_service.py` | тот же разрез до СГП: срок остатка — поздняя партия |
| T50 | `scheduleDraft.test.ts` | две живые строки одной потребности → ключ спроса qty 8, состав 3+5 без overflow |
| T51 | `test_delivery_schedule_schema.py` | backfill origin у старого остатка разреза |
| T52 | тот же | leftover durable восстанавливает состав партий |
| T52a | тот же | leftover durable + пустая `delivery_batch_item` без CASCADE восстанавливает состав |
| T53 | `test_delivery_schedule_service.py` | шаблон после разреза не считает остаток 5 неразбитым |
| T54 | тот же | импорт после разреза и живого СГП кладёт исходный ключ спроса |

Старые тесты, которые нужно переписать, не удаляя сценарий:

- `test_replace_creates_schedule_and_is_idempotent_by_content` — после среза A живой клиент шлёт `id`; равенство номеров проверяет T1. Повтор без `id` остаётся допустимым входом R7 (T2).
- `test_batch_only_urgent` — два среза вместо одной позиции на весь пул.
- `test_batches_win_as_primary_details_include_both` — партия 4 из пула 7 даёт срез партии и хвост.
- `test_batch_driven_urgent_included` — срез партии qty 2 и хвост, не `qty_remaining == 5` на сроке партии.
- `test_needed_by_uses_produce_by_over_execution_terms` — мок дополнить `batch_id`.

## Files

Трогать:

```
app/schemas/delivery_schedule.py
app/services/delivery_schedule_service.py
core/delivery_schedule_check.py
core/production/urgent.py
app/repositories/kp_repository.py
app/services/production_urgent_service.py
app/services/production_substrate_service.py
frontend/src/features/delivery-schedule/types/deliverySchedule.ts
frontend/src/features/delivery-schedule/lib/scheduleDraft.ts
frontend/src/features/delivery-schedule/lib/scheduleDraft.test.ts
frontend/src/features/delivery-schedule/lib/scheduleTemplateRows.ts
frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx
frontend/src/features/commercial-archive/types/archive.ts
frontend тестовые литералы BatchDraft
app/services/sgp_service.py
app/schemas/archive.py
app/services/archive_service.py
tests/test_delivery_schedule_check.py
tests/test_delivery_schedule_service.py
tests/test_delivery_schedule_endpoints.py
tests/test_production_urgent.py
tests/test_production_urgent_service.py
tests/test_production_substrate_service.py
tests/test_delivery_schedule_schema.py
core/kp_db_schema.py
core/kp_db_plates_common.py
core/kp_db_audit.py
```

Не трогать:

```
app/services/production_service.py
frontend/src/features/production/**
core/delivery_schedule_xlsx.py
документы XLSX/PDF графика
paid_at, kp_promise, execution_terms
```

`DeliveryScheduleDialog.tsx` не обязателен, если `viewToDrafts` / `draftsToPut` уже носят `id`.

## Success Criteria

1. Два одинаковых сохранения с серверными `id` оставляют те же `delivery_batch.id`.
2. Партии 3+5 одной марки, `produced=3` → остатки светофора 0 и 5.
3. Гейт PUT и GET считают этот остаток одинаково.
4. Ранняя партия не делает срочным весь остаток строки.
5. Хвост без партии при отсутствии разбираемого срока КП получает запасной +14.
6. Импорт до сохранения работает без номеров; после сохранения GET отдаёт номера.
7. Живой мастер плана совпадает с поведением до среза A.
8. Подложка читает срок из нового разреза.
9. Даты в БД не размножены, новых таблиц потребности нет.
10. Родительские сценарии графика не сломаны.
11. Живой СГП не опустошает состав партий и не обнуляет поздний остаток.
12. PUT после СГП принимает состав GET.
13. Unlink не создаёт новую потребность. Две строки одной марки после возврата одной сохраняют честные GET и PUT, в том числе при разных длинах. Relink открывает лот; повторный unlink возвращает qty на исходный ключ.
14. Backfill заполняет origin старых остатков.
15. Обрыв пересборки items не теряет состав.
16. UI после разреза говорит ключом спроса.
17. После разреза до СГП остаток 5 целиком поздний.
18. Шаблон и импорт после разреза говорят ключом спроса.

## Out of scope

Срезы B и C, мастер плана, обещание партии, график на «на согласовании», `paid_at`, привязка факта к партии, показ номера или остатка на карточке, сверка импорта со старыми `id`.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| Гейт оставит `id=idx` | При равных `produce_by` запрет сохранения разъедется с GET | A4, T11 |
| Срочные не разнесут `produced` | После СГП ранняя дата снова сядет на закрытую партию | A5, T15, T24 |
| Сервисы возьмут потолок светофора | После живого СГП `produced` занижен, ранняя партия откроется | A7, D14, T24, T25 |
| Разнос identity по текущему qty | После СГП две строки одной марки меняются весами, выпуск уезжает на соседнюю строку | D14, T34–T36 |
| Сервисы не передадут `produced` | Unit-тесты зелёные, живой разрез соврёт | A7, T18 |
| Сбой readiness на подложках | «Найти подложки» отвечает 500 | R31b, T26 |
| UPDATE без rowcount | чужой `id` сотрёт items другого графика | R4, T33 |
| `_deadline_by_plate_id` перезапишет ранний срок поздним | Подложка получит чужой срок | A6, T19 |
| Литералы `BatchDraft` без `id` | `typecheck` упадёт | Добавить `id: null` только в тестовые литералы |
| Мок подложек без `batch_id` | T20 покраснеет | Дополнить мок, ожидание `needed_by` не менять |
| CASCADE + purge | GET пустеет, сосед зеленеет | D15, T38, T41 |
| Разрез без origin | остаток 5 невидим партиям | D16, T40 |
| Fallback на qty при журнале | выпуск садится на соседа | D17, T42 |
| PUT после СГП сравнивает с живым qty | сохранение состава GET даёт 422 | A10, T45 |
| Unlink без origin | возврат становится новой потребностью | A11, T46, T47 |
| Unlink берёт последний sgp_send по имени | возврат первой строки садится на соседнюю той же марки | A11, T55 |
| После purge размеры неизвестны и считаются совпадением | возврат строки одной длины садится на соседнюю той же марки с другой длиной | A11, T56 |
| FIFO склада по id | частичный unlink и порядок отправки расходятся, ключ уезжает на соседа | A11, T56 |
| Relink не открывает лот | повторный unlink создаёт origin NULL или садится на соседа | A17, T57, T58 |
| Веса on_sgp без вычитания unlink | после возврата одной строки выпуск делится по историческим отправкам, PUT 422 | A7, D17, T55 |
| Backfill D20 при одном position_number | две независимые живые строки одной марки с одним `position_number` эвристика остатка всё ещё может склеить; missing-key путь больше не ищет только по имени | D20 |
| Старый журнал без размеров и склад без origin | после purge GET теряет длину, produced 0, PUT 422 | A12, A18, T60, T61 |
| Backfill не заполняет старые остатки | исторический разрез читается как две потребности | A12, T51 |
| CREATE пустой items после обрыва | состав партий теряется | A13, T52 |
| UI ключ = live plate.id | после разреза клиент блокирует 8>3 | A14, T50 |
| Импорт после purge исходной строки | черновик несёт живой id остатка, PUT 422 | A14, T53, T54 |
| Срочные до СГП на остатке | ранняя дата садится на поздние 5 | A15, T48, T49 |

## Open Questions

Блокирующих вопросов для среза A нет.
