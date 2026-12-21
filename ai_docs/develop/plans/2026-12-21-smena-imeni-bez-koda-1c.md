# Implementation Plan: Смена имени без кода 1С в архиве

**Created:** 2026-12-21
**Status:** IMPLEMENT локально готов, не закоммичен. Задачи 1–6 закрыты. Pytest focused: 215 passed, 2 failed — `test_bind_then_move_to_production` и `test_create_and_bind_then_move_to_production` на дате `15.12.2026`. Vitest `OfferDetailsDrawer`: 86 passed.
**Spec:** [`ai_docs/specs/smena-imeni-bez-koda-1c.md`](../../specs/smena-imeni-bez-koda-1c.md)
**Idea:** [`ai_docs/ideas/smena-imeni-bez-koda-1c.md`](../../ideas/smena-imeni-bez-koda-1c.md)
**Сужает** D8 «Отвязать нельзя» только для архивного имени без кода. Выбор из справочника и имя+код, включая архив без договора, не меняются.

## Overview

Менеджер на карточке «в архиве» с уже привязанным контрагентом вписывает новое юридическое имя без кода 1С. Следующее скачивание PDF/XLSX сразу несёт это имя. Карточка возвращается в состояние без 1С. На «на согласовании» имя без кода карточку не пишет.

После Task 2 сервер принимает имя без кода на том же `POST` и снимает привязку SQL NULL. После Task 4 форма в архиве подтверждает одно имя. Первый занос, `export_invoice`, спецификация, производство, поиск и конструктор не меняются.

## Architecture Decisions

- **A1. Тот же `POST /archive/{kp_id}/counterparty`.** `code_1c` становится необязательным. Новый маршрут не нужен: тело уже несёт имя, отсутствие кода выражает этот случай.
- **A2. Условие сервера.** Имя без кода пишет карточку только когда статус «в архиве», `counterparty_id` заполнен и имя после `strip` непустое. Иначе пустой код — отказ. Первый занос без кода не проходит. Согласование не пишет карточку.
- **A3. Узкая запись NULL.** `update_kp_counterparty` по-прежнему требует целый id. Отдельный writer ставит `counterparty_id`, `customer_inn`, `customer_kpp` в SQL NULL и пишет `customer_name`.
- **A4. Не `_record_party_swap`.** Метод ждёт строку справочника и может запомнить отправленного клиента. Здесь новой карточки нет, счёт не уходил как исправление. Файлы `new_`/`delta_` не пишутся. Пустая `invoice_sent_counterparty_id` не заполняется.
- **A5. После записи — существующее состояние без 1С.** `invoice_export_block` «Сначала занесите контрагента». Позже первый занос с настоящим кодом. Договор нужен только на «Отправить в 1С».
- **A6. Общая `PartySwapForm`.** В архиве подтверждение активно при другом клиенте справочника, или имени с кодом, или непустом имени без выбора и без кода. На согласовании имя без кода API не зовёт.
- **A7. Конструктор не механизм.** Сохранение «Редактировать» не меняется.
- **A8. Условная запись.** `unbind_kp_counterparty` обновляет строку только при `counterparty_id IS NOT NULL` и `kp_meta.status = 'в архиве'`. `rowcount = 0` — перечитать карточку и отказать, не снимая привязку и не называя существующую карточку «не найдено». Последовательная проверка «на согласовании» остаётся.
- **A9. То же имя — пустая операция.** Совпавшее после `strip` имя без кода не пишет карточку, как `_same_party` для того же клиента справочника. Форма знает текущее `customer_name` и не шлёт разрушающий `POST`. Сервер остаётся источником истины.

```
POST имя, кода нет
        ├─ «в архиве», counterparty_id есть, имя непустое
        │     ├─ то же имя после strip → карточка прежняя
        │     └─ другое имя → UPDATE только если статус ещё «в архиве» и привязка ещё есть
        │           → customer_name, FK и реквизиты NULL
        │           → invoice_export_block «Сначала занесите контрагента»
        ├─ «в архиве», counterparty_id пуст → отказ, первый занос как сегодня
        └─ «на согласовании» → отказ, карточка прежняя

POST имя+код / PATCH id → как сегодня
```

## Implementation order

| Phase | Focus | Depends |
|-------|-------|---------|
| 1 | Красные тесты сервера | — |
| 2 | Сервер: имя без кода снимает привязку | 1 |
| 3 | Красные тесты формы | 2 |
| 4 | Форма: в архиве подтверждение одного имени | 3 |

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| Сделать `code_1c` необязательным и открыть первый занос без кода | КП без 1С получит выдуманную привязку или пустой отказ сломается иначе | A2. Тест: пустой `counterparty_id` без кода отказ |
| Позвать `_record_party_swap` | Метод ждёт party row; можно запомнить клиента без файла | A4. Отдельный метод, колонка памяти не заполняется |
| Записать `counterparty_id = 0` | FK и бейдж «нет 1С» разъедутся | A3. SQL NULL, тест читает `IS NULL` |
| Форма общая для архива и согласования | Имя без кода откроется на согласовании | A6. Vitest: архив шлёт `POST`, согласование API не зовёт |
| Оставить ИНН после снятия id | `_invoice_client_id` может снова найти клиента по ИНН | Вместе с id снимать ИНН и КПП |
| Устаревшее чтение «в архиве» | Пока `UPDATE` шёл только по `kp_id`, смена статуса успевала снять привязку уже после ухода из архива | A8. Условие в самой записи, повторное чтение при нуле строк |
| Подтвердить текущее имя без кода | Карточка отвязывалась без смены имени | A9. Сервер no-op, форма не шлёт тот же `customer_name` |

Открытых вопросов нет.

## Task List

### Phase 1: Красные тесты сервера

## Task 1: RED — архив пишет имя и снимает привязку

**Description:** В `tests/test_archive_party_swap.py` добавить кейсы до правки сервиса. КП «в архиве» с заполненным `counterparty_id`. `POST`/`create_and_bind_counterparty` с новым именем и без кода пишет `customer_name`, ставит `counterparty_id`, ИНН, КПП в NULL, не растит `counterparties`, не пишет файл, не заполняет пустую `invoice_sent_counterparty_id`. `invoice_export_block` = «Сначала занесите контрагента», `export_invoice` отказ. На «на согласовании» имя без кода отказ, карточка прежняя. Пустое имя отказ. После отвязки первый занос с кодом проходит. `PATCH` смены и `POST` имя+код остаются. В `tests/test_archive_counterparty_bind.py` пустой `counterparty_id` без кода по-прежнему отказ.

**Acceptance criteria:**
- [x] Архивный кейс имени без кода красный: сервер ещё отказывает или не снимает привязку
- [x] Отказ на согласовании и первый занос с кодом не переписаны в ложное ожидание
- [x] Выбор из справочника и имя+код не сломаны ожиданиями новых тестов

**Verification:**
- [x] `pytest tests/test_archive_party_swap.py tests/test_archive_counterparty_bind.py -q` — новый архивный кейс падает, старые отказы зелёные

**Dependencies:** None

**Files likely touched:**
- `tests/test_archive_party_swap.py`
- `tests/test_archive_counterparty_bind.py`

**Estimated scope:** M

## Task 2: GREEN — сервер снимает привязку по имени без кода

**Description:** Сделать `code_1c` необязательным в `CreateAndBindCounterpartyRequest`. В `create_and_bind_counterparty` при условии A2 писать имя и SQL NULL отдельным методом, без `_record_party_swap` и без вставки в справочник. Иначе пустой код — отказ. `PATCH`, имя+код, `_is_first_bind`, `export_invoice`, спецификация, производство и поиск не трогать.

**Acceptance criteria:**
- [x] Тесты Task 1 зелёные
- [x] Первый занос без кода отказ
- [x] На «на согласовании» карточка прежняя

**Verification:**
- [x] `pytest tests/test_archive_party_swap.py tests/test_archive_counterparty_bind.py tests/test_archive_invoice_export.py tests/test_archive_directory_contracts.py -q` — 103 passed; 2 failed на чужой дате перевода в производство

**Dependencies:** Task 1

**Files likely touched:**
- `app/schemas/archive.py`
- `app/api/v1/endpoints/archive.py`
- `app/services/archive_service.py`
- `app/repositories/kp_archive_repository.py`
- `core/kp/offers_write.py`

**Estimated scope:** M

## Checkpoint: After Tasks 1–2

- [x] Архив: имя без кода пишет карточку и снимает привязку
- [x] Согласование: карточка прежняя
- [x] Счёт закрыт текстом «Сначала занесите контрагента»
- [x] Последующий первый занос с кодом проходит

### Phase 2: Форма

## Task 3: RED — архив подтверждает одно имя

**Description:** В `OfferDetailsDrawer.test.tsx` кейс архива: в «Сменить юрлицо» ввести только имя, без выбора и без кода. «Подтвердить смену» активна, уходит `POST` с именем. На «на согласовании» только имя кнопку не включает и API не зовёт. Существующие кейсы выбора и кода не ломать.

**Acceptance criteria:**
- [x] Архивный кейс одного имени красный: кнопка ещё серая или `POST` не уходит
- [x] Кейс согласования с одним именем можно добавить сразу с ожиданием «API не звать»

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx` — архивный кейс одного имени падает

**Dependencies:** Task 2

**Files likely touched:**
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Estimated scope:** S

## Task 4: GREEN — `PartySwapForm` в архиве принимает имя без кода

**Description:** В архиве `canCreate` истинен при непустом имени без выбора, даже без кода. Клик шлёт `POST` с именем и пустым или отсутствующим `code_1c`. На согласовании имя без кода кнопку не включает, обработчик API не зовёт. Типы `archiveApi` и мутации допускают пустой код. Конструктор не трогать.

**Acceptance criteria:**
- [x] Vitest: в архиве только имя вызывает API
- [x] Vitest: на согласовании только имя API не вызывает
- [x] Vitest: выбор из справочника и имя+код остаются

**Verification:**
- [x] `cd frontend && npm run test -- --run src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Dependencies:** Task 3

**Files likely touched:**
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-archive/api/archiveApi.ts`
- `frontend/src/features/commercial-archive/hooks/useArchiveQueries.ts`

**Estimated scope:** S

## Checkpoint: After Tasks 3–4

- [x] Менеджер в архиве подтверждает смену одним именем
- [x] На «на согласовании» одно имя по-прежнему закрыто
- [x] Vitest карточки зелёный
- [x] Спека в статусе IMPLEMENT

### Phase 3: Условная запись и то же имя

## Task 5: Условный `UPDATE` снятия привязки

**Description:** Запись `unbind_kp_counterparty` проходит только если `kp_meta.status` ещё «в архиве» и `counterparty_id IS NOT NULL`. При нуле строк сервис перечитывает карточку и отказывает, не снимая привязку. Существующую карточку не называть «КП не найдено». Последовательное имя без кода на «на согласовании» по-прежнему отказ без записи.

**Acceptance criteria:**
- [x] Устаревшее чтение «в архиве» не снимает привязку после смены статуса
- [x] Уже пустой `counterparty_id` не переписывает имя
- [x] Другое имя без кода в архиве по-прежнему снимает привязку
- [x] Последовательное имя без кода на согласовании отказ

**Verification:**
- [x] `pytest tests/test_archive_party_swap.py tests/test_archive_counterparty_bind.py tests/test_archive_endpoints.py -q`

**Dependencies:** Task 2

**Files likely touched:**
- `core/kp/offers_write.py`
- `app/services/archive_service.py`
- `tests/test_archive_party_swap.py`

**Estimated scope:** S

## Task 6: То же имя без кода — пустая операция

**Description:** Если имя после `strip` совпало с текущим `customer_name`, сервис возвращает details и карточку не пишет. Форма получает текущее имя и не шлёт разрушающий `POST`. Сервер остаётся источником истины.

**Acceptance criteria:**
- [x] То же имя без кода: `counterparty_id`, ИНН, КПП, имя прежние
- [x] `invoice_export_block` не «Сначала занесите контрагента»
- [x] Vitest: текущее имя без кода API не зовёт

**Verification:**
- [x] pytest архивной смены и Vitest `OfferDetailsDrawer`

**Dependencies:** Task 5

**Files likely touched:**
- `app/services/archive_service.py`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`

**Estimated scope:** S

## Out

- `export_invoice`, спецификация, «В производство»
- Поиск справочника, первый занос, `_is_first_bind`
- Конструктор «Редактировать»
- Новые маршруты и колонки
- Коммит
