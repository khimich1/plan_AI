# Implementation Plan: Смена юрлица на том же счёте

**Created:** 2026-11-30
**Status:** IMPLEMENT
**Spec:** [`ai_docs/specs/smena-yurlica-na-tom-zhe-schete.md`](../../specs/smena-yurlica-na-tom-zhe-schete.md)
**Idea:** [`ai_docs/ideas/smena-yurlica-na-tom-zhe-schete.md`](../../ideas/smena-yurlica-na-tom-zhe-schete.md)
**Порядок записи заменён:** [`2026-11-30-knopka-ispravleniya-posle-smeny-yurlica.md`](2026-11-30-knopka-ispravleniya-posle-smeny-yurlica.md).

## Overview

Кнопка «Сменить юрлицо» на карточке меняет уже привязанного клиента. В статусе «в архиве» пишется только `KP_offers`. В статусе «на согласовании» сначала файл `delta_{kp_id}_….json` в тот же заказ, и только потом карточка. Нет действующего договора, номера или любого УИД — карточка остаётся прежней. Первый занос при пустом `counterparty_id` не меняется.

После Task 2 смена в архиве проверяется без 1С. После Task 4 дельта и карточка расходятся только если файл уже записан, а запись карточки упала. Task 5 показывает кнопку и не вызывает API без договора и без номера.

## Architecture Decisions

- **A1. Те же `PATCH` и `POST /archive/{kp_id}/counterparty`.** Нового URL нет. Первый занос — статус «в архиве» и пустой `counterparty_id` — идёт сегодняшним путём без договора и без файла.
- **A2. Смена требует договор.** `get_active_by_counterparty`, статус не «отмена не будем работать», номер не пустой. Иначе `ArchiveValidationError` с текстом «Нет действующего договора поставки». `KP_offers` не обновляется.
- **A3. Новый код живёт в справочнике раньше договора.** `resolve_active_client_for_bind` вставляет строку `source="manual"` до проверки договора. Отказ из-за договора эту строку не удаляет.
- **A4. Тот же `counterparty_id` — пустой успех.** Карточка возвращается как есть, файла нет, имя не переписывается.
- **A5. Файл раньше карточки.** В «на согласовании» документ собирается в памяти тем же путём, что исправление: `action="update"`, `order_number_1c`, `uid_order_1c`, `uid_kp_1c`, сохранённый `invoice_warehouse`, клиент и договор нового юрлица. Затем `_write_invoice_file(..., "update")`. Затем `update_kp_counterparty`. Сбой файла карточку не меняет. Сбой карточки после файла файл не удаляет и карточку не откатывает.
- **A6. Нет номера или любого УИД.** Текст «Дождитесь номера счёта». Файла нет, карточка прежняя. Склад не спрашивается: нет или неизвестен — существующий отказ исправления, тоже без записи.
- **A7. Хеш состава не начинает учитывать клиента.** Если сохранённый хеш уже отличался, после успешной карточки он коммитится без смены статуса. Если состав тот же, хеш не трогается. `paid_at`, `specification_json`, номер и УИД не меняются.
- **A8. Поиск на карточке — `GET /archive/directory`.** У строки уже есть `contract.number`. «Подтвердить смену» активно только когда номер виден и выбранный id не равен текущему. Код вне выдачи уходит в существующий POST.

```
counterparty_id пуст и статус «в архиве»
        → сегодняшний занос, без договора и без файла

клиент уже есть
        ├─ нет договора → 400, KP_offers прежняя
        │                 новый код остаётся в counterparties
        ├─ тот же id → 200, файла нет
        ├─ «в архиве» → только KP_offers
        └─ «на согласовании»
                ├─ нет номера или УИД → 400 «Дождитесь номера счёта»
                └─ документ в памяти → delta_ → KP_offers
```

## Implementation order

| Phase | Focus | Depends |
|-------|-------|---------|
| 1 | Смена в «в архиве»: договор, тот же id, новый код | — |
| 2 | Дельта: файл до карточки, хеш только если состав уже ждал исправления | 1 |
| 3 | Кнопка на карточке | 2 |

UI не начинается, пока Task 4 не отдаёт те же тексты отказа, которые рисует карточка.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| `test_rebind_in_archive_replaces_card` ждёт смену без договора | Тест покраснеет не из-за поломки первого заноса | Task 1 меняет ожидание: без договора имя прежнее, с договором имя меняется. Тесты пустого `counterparty_id` не трогать |
| Сборка дельты упирается в GUID строк | Смена клиента падает там, где счёт уже ушёл | Task 3 подменяет `assert_invoice_guids` и договор так же, как `_patch_gates` в `tests/test_archive_invoice_export.py` |
| Карточку обновили раньше файла | Повтор видит тот же id и дельту уже не пишет | A5. Тест: исключение из `_write_invoice_file` оставляет `customer_name` |
| Хеш закоммитили при той же сумме | «Отправить исправление» погасло зря или загорелось зря | A7. Два теста: снимок равен текущему составу и снимок отличается количеством |
| Форма КП 276 переключится на поиск справочника договоров | Первый занос начнёт требовать договор | Task 5 оставляет нынешний блок при пустом `counterparty_id`. Отдельный vitest это фиксирует |

## Task List

### Phase 1: Карточка без 1С

## Task 1: RED — смена в архиве

**Description:** Тесты в `tests/test_archive_party_swap.py` до новой логики. КП «в архиве» с уже заполненным `counterparty_id`. С договором смена пишет имя, ИНН и КПП нового клиента, каталог обмена пуст. Без договора имя прежнее, ответ `ArchiveValidationError` с текстом «Нет действующего договора поставки». Тот же id возвращает карточку и не меняет строку. Новый код без договора создаёт строку в `counterparties` и не меняет `customer_name`. Пустой код по-прежнему не создаёт строку. Существующий `test_bind_active_client_overwrites_snapshot` остаётся про первый занос.

**Acceptance criteria:**
- [x] Кейсы смены красные: договор ещё не проверяется, повторная привязка проходит без него
- [x] Тесты первого заноса в `tests/test_archive_counterparty_bind.py` не переписаны

**Verification:**
- [x] `pytest tests/test_archive_party_swap.py tests/test_archive_counterparty_bind.py -q` — новые кейсы падают на assert, старые зелёные

**Dependencies:** None

**Files likely touched:**
- `tests/test_archive_party_swap.py`

**Estimated scope:** S

## Task 2: GREEN — договор на смене

**Description:** `bind_counterparty` и `create_and_bind_counterparty` отличают первый занос от смены. Смена в «в архиве» вызывает `update_kp_counterparty` только после договора с непустым номером. Тот же id выходит до записи. Новый код вставляется через `resolve_active_client_for_bind` до этой проверки. Статусы «на согласовании», «в производстве», «выполнено», «в работе» и «ждёт цену» на этом шаге ещё отвечают прежним отказом «только у КП в статусе в архиве», кроме случая, который Task 4 откроет.

**Acceptance criteria:**
- [x] Тесты Task 1 зелёные
- [x] `tests/test_archive_counterparty_bind.py` зелёный без смены ожиданий первого заноса

**Verification:**
- [x] `pytest tests/test_archive_party_swap.py tests/test_archive_counterparty_bind.py -q`

**Dependencies:** Task 1

**Files likely touched:**
- `app/services/archive_service.py`
- `tests/test_archive_party_swap.py`

**Estimated scope:** M

## Checkpoint: After Tasks 1–2

- [x] Смена в «в архиве» с договором меняет карточку и не пишет файл
- [x] Без договора карточка прежняя
- [x] Первый занос на пустом `counterparty_id` проходит без договора

### Phase 2: Дельта

## Task 3: RED — файл до карточки

**Description:** В том же тестовом модуле КП «на согласовании» с номером, обоими УИД и складом. Подмена GUID и договора как `_patch_gates` в `tests/test_archive_invoice_export.py`. Удачная смена: в каталоге обмена один `delta_{kp_id}_*.json`, в начале три идентификатора, `Клиент` и `НомерДоговора` нового юрлица, `СуммаДокумента` прежняя, затем в базе новое имя. Нет номера или любого УИД — «Дождитесь номера счёта», каталог пуст, имя прежнее. Нет склада — существующий текст отказа, каталог пуст. Исключение из `_write_invoice_file` оставляет прежнее имя и пустой каталог. Исключение из `update_kp_counterparty` после записи оставляет файл и прежнее имя. Состав не менялся — `invoice_snapshot_hash` тот же. Состав уже другой — после удачной смены хеш равен текущему, статус остаётся «на согласовании».

**Acceptance criteria:**
- [x] Кейсы красные: «на согласовании» всё ещё отклоняется отказом про статус «в архиве»
- [x] Тесты Task 1 остаются зелёными

**Verification:**
- [x] `pytest tests/test_archive_party_swap.py -q` — новые кейсы падают, архивные зелёные

**Dependencies:** Task 2

**Files likely touched:**
- `tests/test_archive_party_swap.py`

**Estimated scope:** M

## Task 4: GREEN — дельта и хеш

**Description:** Для «на согласовании» собрать документ в памяти из нового клиента и его договора, записать `delta_`, затем обновить карточку. Неполный идентификатор и пустой или неизвестный склад выходят до файла. Хеш коммитится только когда сохранённый снимок уже не совпадал с текущим составом, и только после успешной карточки. Статус, оплата, спецификация, номер и УИД не пишутся этой операцией. Если у нового клиента ИНН или КПП пустые, в `delta_` и в `KP_offers` эти поля пустые, реквизиты прежнего клиента туда не попадают.

**Acceptance criteria:**
- [x] Тесты Task 3 зелёные
- [x] `tests/test_archive_invoice_export.py` зелёный без смены ожиданий: обычное исправление по-прежнему требует другой состав

**Verification:**
- [x] `pytest tests/test_archive_party_swap.py tests/test_archive_invoice_export.py tests/test_archive_counterparty_bind.py -q`

**Dependencies:** Task 3

**Files likely touched:**
- `app/services/archive_service.py`
- `tests/test_archive_party_swap.py`

**Estimated scope:** M

## Checkpoint: After Tasks 3–4

- [x] Дельта КП 302-подобного заказа несёт три идентификатора и номер договора нового клиента
- [x] Сбой файла не меняет `customer_name`
- [x] Повтор при старом `counterparty_id` может записать вторую дельту
- [x] Смена без правки состава не зажигает «Отправить исправление»

### Phase 3: Карточка

## Task 5: Кнопка «Сменить юрлицо»

**Description:** В `OfferDetailsDrawer` при заполненном `counterparty_id` и статусе «в архиве» или «на согласовании» кнопка «Сменить юрлицо». Поиск через `useDirectoryQuery`. «Подтвердить смену» активно, когда у выбранной строки есть `contract.number` и id не равен текущему. Вызов — существующие `bindCounterparty` и `createAndBindCounterparty`. Нет номера или УИД в «на согласовании» — кнопка неактивна, текст «Дождитесь номера счёта», API не вызывается. Нет договора — текст «Нет действующего договора поставки», API не вызывается. Блок «Занести контрагента» остаётся только при пустом `counterparty_id` и статусе «в архиве».

**Acceptance criteria:**
- [x] Vitest: кнопка есть в обоих статусах при заполненном клиенте
- [x] Vitest: форма КП 276 на пустом клиенте не ищет справочник договоров и не требует договор
- [x] Vitest: без номера и без договора мутация не вызывается

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Dependencies:** Task 4

**Files likely touched:**
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Estimated scope:** M

## Checkpoint: After Task 5

- [x] Менеджер подтверждает смену только с видимым номером договора
- [x] До отправки в 1С файл не появляется
- [x] После номера и УИД подтверждение пишет дельту и то же имя на карточке
