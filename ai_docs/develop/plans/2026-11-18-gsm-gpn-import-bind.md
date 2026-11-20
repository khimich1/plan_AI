# Implementation Plan: ГСМ — импорт отчёта ГПН с вопросом машины до записи

Дата: 2026-11-18. Статус: принят, три правки от 2026-11-18 внесены в спеку и план.
Спека: [`../../specs/gsm-gpn-import-bind.md`](../../specs/gsm-gpn-import-bind.md).
Идея: [`../../ideas/gsm-gpn-import-bind.md`](../../ideas/gsm-gpn-import-bind.md).
Оркестрация: `orch-2026-11-18-10-51-gsm-gpn-import`.

## Overview

Бухгалтер в окне «Импорт транзакций» кладёт старые `.xls` и отчёты ГПН `.xlsx`.
Сервер сначала только разбирает файлы. Для каждого нового номера она выбирает
машину или «Не привязывать». Запись идёт отдельным запросом: известные карты
не перевешиваются, сторно остаётся тремя строками, координаты дописываются
на АЗС только если широты или долготы ещё нет. Июнь–сентябрь не пересчитываются.

## Architecture Decisions

- **Парсер ГПН — чистый модуль** `core/gsm/gpn_report.py`. Он возвращает
  уже существующий `ParsedTxFile` / `ParsedTxRow`, чтобы запись, дедуп и
  обнуление литров мойки остались в одном цикле. У `ParsedTxRow` два новых
  поля с умолчанием `None`: `lat`, `lon`. Старые вызовы с именованными
  аргументами не ломаются. Старый `parse_transactions_xls` не меняет правил.
- **Целый числовой номер карты приводим через `norm_card`.** Если ячейка —
  число и оно целое, это строка цифр, как `norm_card` снимает `.0`. Если
  число не целое — предупреждение по строке, номер не выдумываем, строка
  не попадает в сохранённые. Файл из-за этого не становится `ok: false`.
- **Координаты — метод репозитория** `fill_station_coords_if_empty`.
  Пишет `lat`, `lon` и `geocode_source = "gpn"` только когда хотя бы одно
  из двух пустое. Заполненную пару не трогает. Чужие написания адреса не сливает.
- **`preview` только читает.** Карты классифицирует через
  `get_card_by_number`. Ни `INSERT`, ни `UPDATE`.
- **Проверка привязок до первой записи.** Все файлы разбираются в память.
  Новый номер из успешно разобранного ГПН `.xlsx` без ключа в `bindings`
  (`vehicle_id` или JSON `null`), или `vehicle_id`, которого нет в
  `gsm_vehicle`, — 422 и ноль записей по всему запросу, включая `.xls`
  той же пачки. Неизвестный номер только из старого `.xls` ключа не
  требует: карта с `vehicle_id = NULL` и номер в `unmatched_cards`, как
  `POST /transactions/import`. Если ключ для такого номера всё же прислан,
  он применяется. Битый файл в проверку обязательных ключей не входит и
  не отменяет остальные.
- **Известная карта любого формата.** Ключ в `bindings` игнорируется.
  `vehicle_id` и `archived_at` не меняются. Новая карта с `null` создаётся
  без машины; с id — с этой машиной и `assigned_at` = дата первой операции.
- **Старый `POST /transactions/import` не трогаем.** Новое окно зовёт только
  `preview` и `commit`. Незнакомый номер на старом методе по-прежнему
  создаёт карту без машины сразу.
- **`ok` и `error` на `FileImportReport` — необязательные**, со значениями
  по умолчанию. Старый отчёт и его тесты остаются валидными. У preview
  отдельная схема со списком карт.
- **Неактивная машина.** Экран показывает только активные. Если в `commit`
  прислали существующий id неактивной машины, это не 422: id есть.
  422 `gsm_vehicle_not_found` только когда строки нет.

## Dependency Graph

```
GPN-001 парсер xlsx          GPN-002 координаты АЗС          GPN-003 схемы
        │                              │                          │
        └────────── GPN-004 preview (чтение) ────────────────────┘
                              │
                    GPN-005 commit (запись)
                              │
                    GPN-006 два endpoint
                              │
                    GPN-007 клиент API
                              │
                    GPN-008 окно импорта
```

GPN-001, GPN-002 и GPN-003 не зависят друг от друга. Дальше строго по цепочке.

GPN-004 и GPN-005 делает один исполнитель, строго по порядку: оба правят
`app/services/gsm_transaction_service.py` и `tests/test_gsm_gpn_import.py`.
Параллелить их нельзя. В оркестрации у обоих `parallelSafe: false`.

## Task List

### Phase 1: Разбор и схемы

- [x] **GPN-001: Парсер отчёта ГПН** `(type: feat-be)` (✅ Done)
  - **Description:** `parse_gpn_xlsx(content, filename) -> ParsedTxFile`.
    Шапка — строка «Номер карты». Данные до «Итого:». Товар на `Аи-` / `АИ-`
    — fuel, даже если тип «Сторнирование» и литры отрицательные. «Мойка» —
    wash. Сумма — «Сумма к оплате». Адрес и бренд станции — в
    `raw_address` и `brand`. Координаты `lat,lon` — в новые поля строки;
    нечисловая пара даёт warning, строка остаётся. Дата берётся из
    «Дата транзакции»; «Время транзакции» дополняет её, только если времени
    в дате нет. Нет шапки, не xlsx или исключение чтения — файл без строк
    и с ошибкой, которую сервис поднимает как `ok: false`. Целое число в
    ячейке номера становится строкой через `norm_card`. Нецелое число —
    warning, строка не сохраняется, файл при этом не `ok: false`.
  - **Acceptance criteria:**
    - [x] `ГСМ/октябрь/Report_гпн окт 0935.xlsx`: 4 строки, литры 26 октября `20.66, -20.66, 20.66`, итог 36.08 л и 2485.19 ₽.
    - [x] `Report_гпн окт 0927.xlsx`: карта `7005830027170927`, 5 строк, 175.89 л.
    - [x] Целое число в ячейке номера становится строкой цифр через `norm_card`; нецелое даёт warning и строка не пишется. Файл из-за этого не `ok: false`.
  - **Verification:**
    - [x] `.venv/bin/python -m pytest tests/test_gsm_gpn_import.py -q`
  - **Dependencies:** нет
  - **Files likely touched:**
    - `core/gsm/transactions.py`
    - `core/gsm/gpn_report.py`
    - `tests/test_gsm_gpn_import.py`
  - **Estimated scope:** M

- [x] **GPN-002: Координаты только на пустую АЗС** `(type: feat-be)` (✅ Done)
  - **Description:** `GsmRepository.fill_station_coords_if_empty(station_id, lat, lon)`.
    Если `lat` и `lon` уже оба заданы — ноль обновлений. Иначе пишет оба
    числа и `geocode_source = "gpn"`.
  - **Acceptance criteria:**
    - [x] Пустая АЗС получает пару и источник `gpn`.
    - [x] АЗС с уже заполненной парой остаётся прежней, включая `geocode_source`.
    - [x] Заполнена только широта — пара перезаписывается целиком.
  - **Verification:**
    - [x] `.venv/bin/python -m pytest tests/test_gsm_repository.py -q -k station`
  - **Dependencies:** нет
  - **Files likely touched:**
    - `app/repositories/gsm_repository.py`
    - `tests/test_gsm_repository.py`
  - **Estimated scope:** S

- [x] **GPN-003: Схемы preview и commit** `(type: api)` (✅ Done)
  - **Description:** Pydantic-модели preview: файл, карта (`known`, текущий
    `vehicle_id`, `archived`, литры, сумма, число операций), общий ответ.
    На `FileImportReport` добавить `ok: bool = True` и `error: str | None = None`.
  - **Acceptance criteria:**
    - [x] Старый JSON импорта без `ok`/`error` валидируется.
    - [x] Preview-ответ из спеки валидируется и отвергает лишние поля.
  - **Verification:**
    - [x] `.venv/bin/python -m pytest tests/test_gsm_gpn_import.py -q -k schema`
  - **Dependencies:** нет
  - **Files likely touched:**
    - `app/schemas/gsm.py`
    - `tests/test_gsm_gpn_import.py`
  - **Estimated scope:** S

### Checkpoint: после GPN-001…003

- [x] Парсер читает октябрьские xlsx и не пишет в базу.
- [x] Старые тесты импорта `.xls` зелёные: `.venv/bin/python -m pytest tests/test_gsm_transaction_import.py -q`

### Phase 2: Запись на сервере

- [x] **GPN-004: Preview без записи** `(type: feat-be, dependsOn: GPN-001, GPN-003)` (✅ Done)
  - **Description:** `GsmTransactionService.preview_files`. `.xlsx` идёт в
    парсер ГПН, `.xls` — в `parse_transactions_content`. По каждой карте
    успешных строк читает `gsm_fuel_card` и отдаёт `known` и текущую машину.
    Ошибка разбора файла — `ok: false`, соседей не роняет. После вызова
    число карт и транзакций то же. Этот шаг и GPN-005 делает один
    исполнитель, строго по порядку, без параллели.
  - **Acceptance criteria:**
    - [x] Preview четырёх новых номеров октября помечает их `known: false` и не создаёт карты.
    - [x] Уже существующий номер приходит с его `vehicle_id`, архивный тоже.
    - [x] Файл без шапки не обнуляет разбор соседнего файла.
  - **Verification:**
    - [x] `.venv/bin/python -m pytest tests/test_gsm_gpn_import.py -q -k preview`
  - **Dependencies:** GPN-001, GPN-003
  - **Files likely touched:**
    - `app/services/gsm_transaction_service.py`
    - `tests/test_gsm_gpn_import.py`
  - **Estimated scope:** M

- [x] **GPN-005: Commit с привязками** `(type: feat-be, dependsOn: GPN-002, GPN-004)` (✅ Done)
  - **Description:** `commit_files(files, bindings)`. Сначала разбор всех
    файлов, затем проверка до первой записи. Каждый новый номер из
    успешно разобранного ГПН `.xlsx` есть в `bindings` (`vehicle_id` или
    `null`); такой id машины существует. Иначе `GsmTransactionError` с
    кодом `gsm_card_binding_required` или `gsm_vehicle_not_found` и без
    единой записи, включая `.xls` той же пачки. Неизвестный номер только
    из старого `.xls` без ключа создаётся с `vehicle_id = NULL` и попадает
    в `unmatched_cards`, без 422. Если ключ для него прислан — применяется.
    Дальше тот же цикл, что `_import_parsed`, но новая карта берёт машину
    из `bindings` (для ГПН — обязательно, для старого `.xls` — если ключ
    есть), известная не обновляется. Старый `_resolve_card` внутри commit
    карты ГПН не создаёт. После станции, если на строке есть годная пара
    координат, вызывается `fill_station_coords_if_empty`. Повтор тех же
    `card_id + ts + qty + amount` — `rows_duplicate`.
    Делается тем же исполнителем, что GPN-004, строго после него.
  - **Acceptance criteria:**
    - [x] Commit без ключа новой карты ГПН не пишет ни строки, ни карты.
    - [x] Старый `.xls` с неизвестной картой без ключа записывается: карта без машины, номер в `unmatched_cards`.
    - [x] Несуществующий `vehicle_id` — тоже ноль записей.
    - [x] Четыре новых номера с привязками дают литры из таблицы Objective спеки; `3005454269` остаётся на прежней машине.
    - [x] Повтор того же commit не добавляет строк и не меняет `vehicle_id`.
    - [x] Битый файл в пачке не мешает записать годный.
    - [x] АЗС без координат получает пару; АЗС с парой — нет.
  - **Verification:**
    - [x] `.venv/bin/python -m pytest tests/test_gsm_gpn_import.py tests/test_gsm_transaction_import.py -q`
  - **Dependencies:** GPN-002, GPN-004
  - **Files likely touched:**
    - `app/services/gsm_transaction_service.py`
    - `tests/test_gsm_gpn_import.py`
  - **Estimated scope:** M

- [x] **GPN-006: Endpoint preview и commit** `(type: api, dependsOn: GPN-005)` (✅ Done)
  - **Description:** `POST /api/v1/gsm/transactions/import/preview` и
    `POST /api/v1/gsm/transactions/import/commit`. Оба `multipart`, поле
    `files`, у commit ещё текстовое поле `bindings` (JSON). Роль
    `REQUIRE_ACCOUNTING`. Ошибки привязки — 422 через `raise_structured_error`.
    Старый `POST /transactions/import` остаётся.
  - **Acceptance criteria:**
    - [x] Бухгалтер получает preview и commit. Менеджер — 403.
    - [x] Commit без ключа новой карты ГПН — 422 `gsm_card_binding_required` и пустая таблица транзакций.
    - [x] Старый import-тест девяти `.xls` зелёный.
  - **Verification:**
    - [x] `.venv/bin/python -m pytest tests/test_gsm_gpn_import.py tests/test_gsm_transaction_import.py -q`
  - **Dependencies:** GPN-005
  - **Files likely touched:**
    - `app/api/v1/endpoints/gsm.py`
    - `tests/test_gsm_gpn_import.py`
  - **Estimated scope:** S

### Checkpoint: после GPN-004…006

- [x] `.venv/bin/python -m pytest tests/test_gsm_gpn_import.py tests/test_gsm_transaction_import.py tests/test_gsm_repository.py -q`
- [ ] Просмотр с человеком до экрана: контракт preview/commit совпадает со спекой.

### Phase 3: Окно бухгалтера

- [x] **GPN-007: Клиент preview и commit** `(type: feat-fe, dependsOn: GPN-006)` (✅ Done)
  - **Description:** Типы preview и поля `ok`/`error` в отчёте. `gsmApi.previewTransactions`
    и `gsmApi.commitTransactions(files, bindings)`. Старый
    `importTransactions` не удалять. Хуки рядом с текущей мутацией импорта.
  - **Acceptance criteria:**
    - [x] Preview шлёт `POST /transactions/import/preview` с полем `files`.
    - [x] Commit шлёт те же файлы и строку `bindings`.
    - [x] Старый тест `importTransactions` остаётся зелёным.
  - **Verification:**
    - [x] `cd frontend && npx vitest run src/features/gsm/api/gsmApi.test.ts`
  - **Dependencies:** GPN-006
  - **Files likely touched:**
    - `frontend/src/features/gsm/types/gsm.ts`
    - `frontend/src/features/gsm/api/gsmApi.ts`
    - `frontend/src/features/gsm/api/gsmApi.test.ts`
    - `frontend/src/features/gsm/hooks/useGsmQueries.ts`
  - **Estimated scope:** S

- [x] **GPN-008: Два шага в окне импорта** `(type: ui, dependsOn: GPN-007)` (✅ Done)
  - **Description:** Диалог принимает `.xls` и `.xlsx`. «Разобрать» вызывает
    preview. Битый файл — строка ошибки. У карты с `known: false` список
    активных машин (`listVehicles`) и пункт «Не привязывать». Пока выбор не
    сделан, «Записать» выключена и сеть не зовётся. «Записать» вызывает
    commit. Известный номер списка не показывает, машина в отчёте — текущая.
    Итог вставки и дублей остаётся через `summarizeImportReport`.
  - **Acceptance criteria:**
    - [x] Новый номер без выбора не отправляет commit.
    - [x] После выбора «Не привязывать» commit уходит с `null` для этого номера.
    - [x] Известный номер не показывает выпадающий список.
    - [x] `.xlsx` не отбрасывается фильтром «только .xls».
  - **Verification:**
    - [x] `cd frontend && npx vitest run src/features/gsm/components/TransactionsImportDialog.test.tsx src/features/gsm/api/gsmApi.test.ts`
  - **Dependencies:** GPN-007
  - **Files likely touched:**
    - `frontend/src/features/gsm/components/TransactionsImportDialog.tsx`
    - `frontend/src/features/gsm/components/TransactionsImportDialog.test.tsx`
  - **Estimated scope:** M

### Checkpoint: готово

- [x] Backend: `.venv/bin/python -m pytest tests/test_gsm_gpn_import.py tests/test_gsm_transaction_import.py -q`
- [x] Frontend: `cd frontend && npx vitest run src/features/gsm/components/TransactionsImportDialog.test.tsx src/features/gsm/api/gsmApi.test.ts`
- [x] В срезе нет вызовов генерации, табеля и `reset-to-anchors`.
- [x] Живая `plita.db` не открывалась.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| 16-значный float Excel уже мог округлить номер карты | High | Октябрьские фикстуры — текст, тесты фиксируют точную строку `7005830027170927`. |
| Общий `_import_parsed` случайно создаёт карту без вопроса | High | Старый метод остаётся на своём пути. Commit резолвит карту только из `bindings` и существующей строки. Тест «без ключа — ноль записей» стоит до экрана. |
| Новый адрес ГПН не совпадёт со старой АЗС, и координаты лягут на дубль | Med | Так и задумано: ключ — строка адреса. Литры от координат не зависят. |
| Заливка 71,36 л на Палисад при баке 70 л | Low | Не этот срез. День всплывёт на генерации октября как ручной. |

## Open Questions

Нет. План принят 2026-11-18 вместе с тремя правками: целый числовой номер через `norm_card`, GPN-004 и GPN-005 одним исполнителем по порядку, старый `.xls` на `commit` без обязательного ключа.
