# Plan: Справочник контрагентов 1С и выбор клиента в КП

**Created:** 2026-09-08 15:58  
**Спека:** [../../specs/counterparties-1c.md](../../specs/counterparties-1c.md) (D1–D8 locked)  
**Идея:** [../../ideas/counterparties-1c.md](../../ideas/counterparties-1c.md)  
**Goal:** Справочник контрагентов в `plita.db` (все 4405, подсказки — только клиенты), обязательный выбор в мастере КП с автокомплитом, ручное добавление после заведения в 1С, снапшот `counterparty_id`+ИНН/КПП в `KP_offers`.  
**Total Tasks:** 10  
**Priority:** High  
**Handoff (новое окно):** [`../handoffs/2026-09-08-counterparties-1c.md`](../handoffs/2026-09-08-counterparties-1c.md)  
**Status:** PLAN ✅ · IMPLEMENT ✅ (CTR-001…010)

## Progress (updated by orchestrator)

- ✅ CTR-001: Схема `counterparties` + миграции `KP_offers` `(feat-be)` (Completed)
- ✅ CTR-002: Repository + Service `(feat-be)` (Completed)
- ✅ CTR-003: CLI-импорт xlsx `(feat-be)` (Completed)
- ✅ CTR-004: API search + create `(api)` (Completed)
- ✅ CTR-005: Persistence/read-модели `KP_offers` `(feat-be)` (Completed)
- ✅ CTR-006: Валидация + threading `counterparty_id` `(feat-be)` (Completed)
- ✅ CTR-007: `CounterpartyAutocomplete` `(feat-fe)` (Completed)
- ✅ CTR-008: Интеграция в мастер КП `(feat-fe)` (Completed)
- ✅ CTR-009: Диалог + empty-state + архив `(feat-fe)` (Completed)
- ✅ CTR-010: Verify + боевой импорт + статусы `(chore)` (Completed)
- ✅ CTR-009 follow-up: баннер дубля ИНН не закрывается родителем `(feat-fe)` (Completed)

**После CTR-010 (человек, не агент):**
- ⬜ Ручной smoke мастера КП (поиск, обязательность, диалог, архив ИНН/КПП)
- ⬜ Прод-импорт по ранбуку (scp xlsx → `docker compose exec web python scripts/import_counterparties.py …`)
- ⬜ Коммит (только по явной просьбе)

## Overview

Четыре слоя по порядку: данные (схема+репозиторий+импорт) → HTTP API → поток сохранения КП (оба пути: draft-save и `POST /offers`) → фронт (автокомплит, мастер, диалог). Каждая задача TDD, ≤5 файлов. Фронт-автокомплит (CTR-007) можно вести параллельно с backend-потоком сохранения (CTR-005/006) — контракт поиска фиксируется в CTR-004.

## Architecture Decisions

- **Два write-пути в `KP_offers`, одна точка валидации.** Wizard: `CommercialDraftLifecycle.save_offer` (create-branch) → `KpRepository.save_offer` → `KpPersistenceService.save_kp_to_db`. Direct: `OffersService.create_offer` → `save_kp_to_db`. Фронт wizard использует только draft-путь (`/commercial/drafts/{id}/meta|save`); `POST /offers` фронтом не вызывается (проверено grep по `frontend/src`) — поэтому `CreateOfferRequest.counterparty_id` делаем обязательным без промежуточной ломки. Валидация (exists + `is_client` + `is_active` → ValueError→422) — в обоих сервисах перед persistence; снапшот (name/inn/kpp) снимается со справочника **в момент сохранения**, не из payload.
- **Update-путь архива не трогаем** (`update_offer_from_order_data`, решение «старые КП не трогаем»): сигнатура без контрагента, привязка не перетирается.
- **Поиск — один SQL с вычисляемым rank** (префикс имени → подстрока → префикс ИНН по цифрам), `casefold` уже зарегистрирован в `core/kp_db_common._connect`. `name_normalized` хранит `casefold(trim(name))` (паттерн `carriers`).
- **Репозиторий — единственная точка доступа** к `counterparties` (замена источника на JSON-регламент ТЗ п.2 без правок API/фронта).
- **Импорт и тесты — без реальных данных в репо**: тесты генерируют синтетический xlsx в `tmp_path`; реальный файл гоняем только локально (`--dry-run` затем боевой прогон), выгрузки и живые БД не коммитим.
- **`shouldSkipClientStep`**: новые КП — по `counterpartyId`; ветки `resumeKpId`/`appendBatches` без изменений (дефект старых черновиков, зафиксирован в спеке).
- **Legacy-вход `POST /web/offers/new` не меняем.** Он создаёт только draft со свободным `client_name` и редиректит в SPA (`legacy_routes.py:130-178`) — прямой записи в `KP_offers` нет. Такой драфт остановится на шаге «Клиент» благодаря skip-fix (CTR-008); валидация на save (CTR-006) — страховка.
- **Семантика meta-update:** `counterparty_id` в `update_draft_meta` валидируется, **если передан** (ранняя обратная связь), но обязателен только на save — иначе промежуточное состояние «бэкенд новый, фронтенд старый» ломало бы мастер.
- **Сообщения ошибок (RU):** «Контрагент не найден в справочнике», «Контрагент не отмечен как клиент в 1С», «Контрагент с таким кодом 1С уже есть».

## Tasks Overview

1. **CTR-001** Схема БД: `counterparties` + колонки `KP_offers` `(feat-be)` — dependsOn: []
2. **CTR-002** Repository + Service + доменные ошибки `(feat-be)` — dependsOn: [CTR-001]
3. **CTR-003** CLI-импорт xlsx (upsert, dry-run, отчёт) `(feat-be)` — dependsOn: [CTR-002]
4. **CTR-004** API: search + create + регистрация роутера `(api)` — dependsOn: [CTR-002]
5. **CTR-005** Persistence/read-модели `KP_offers` `(feat-be)` — dependsOn: [CTR-001]
6. **CTR-006** Валидация + threading `counterparty_id` в оба пути сохранения `(feat-be)` — dependsOn: [CTR-002, CTR-005]
7. **CTR-007** `CounterpartyAutocomplete` + api-client + shared debounce `(feat-fe)` — dependsOn: [CTR-004]
8. **CTR-008** Интеграция в мастер: шаг «Клиент», zod, стор, skip-fix `(feat-fe)` — dependsOn: [CTR-007]
9. **CTR-009** Диалог «Новый контрагент» + empty-state + ИНН/КПП в архиве `(feat-fe)` — dependsOn: [CTR-008]
10. **CTR-010** Verify: полные прогоны + импорт боевого файла + статусы доков `(chore)` — dependsOn: [CTR-003, CTR-006, CTR-009]

## Dependencies Graph

```
CTR-001 ──► CTR-002 ──┬──► CTR-003 (import) ────────────────────────────┐
            │         └──► CTR-004 (API) ──► CTR-007 ──► CTR-008 ──► CTR-009 ──┤
            └──► CTR-005 ──► CTR-006 (save flow, нужен repo из CTR-002) ───────┤
                                                                               ▼
                                                                            CTR-010
```

Параллельно безопасны: `CTR-003` ∥ `CTR-004` ∥ `CTR-005`; `CTR-006` ∥ `CTR-007` (разные слои).  
Checkpoint после CTR-003/004/005/006: backend green + dry-run импорта боевого файла → ok human → фронт.

---

## Task List

### Phase 1 — Data layer (TDD)

#### Task CTR-001: Схема `counterparties` + миграции `KP_offers`

**Type:** `feat-be`  
**Priority:** Critical  
**Complexity:** Simple  
**dependsOn:** []  
**parallelSafe:** true  
**needsExplore:** false  

**Description:** RED→GREEN: `tests/test_counterparties_schema.py` — таблица `counterparties` создаётся со всеми колонками (`code_1c` UNIQUE, `guid_1c` UNIQUE NULL, `name`, `name_normalized`, `inn`, `kpp`, `is_client`, `is_active`, `source`, `created_at`, `updated_at`), индексы по `name_normalized` и `inn`; `KP_offers` получает `counterparty_id`/`customer_inn`/`customer_kpp`; повторный `ensure_schema` идемпотентен; legacy-БД (без таблицы) мигрируется ALTER'ами. Implement: `_init_counterparties_schema(cur)` в `core/kp_db_schema.py` (паттерн `_init_gsm_schema`), вызов из `_init_schema_impl` рядом с `_init_gsm_schema`.

**Acceptance criteria:**
- [ ] Свежая БД: все колонки/индексы/UNIQUE на месте
- [ ] Legacy-БД (CREATE старого shape вручную → ensure_schema): колонки добавлены, данные сохранены
- [ ] Двойной `ensure_schema` не падает и не дублирует

**Verification:**
```bash
pytest tests/test_counterparties_schema.py -q
pytest tests/test_kp_db_schema_boundary.py -q   # регресс существующей схемы
```

**Files likely touched:**
- `core/kp_db_schema.py`
- `tests/test_counterparties_schema.py` (new)

---

#### Task CTR-002: `CounterpartiesRepository` + `CounterpartiesService`

**Type:** `feat-be`  
**Priority:** Critical  
**Complexity:** Moderate  
**dependsOn:** [CTR-001]  
**parallelSafe:** false  
**needsExplore:** true (посмотреть `carrier_service`/`manager_repository` для паттернов)  

**Description:** RED→GREEN: тесты поиска (только клиенты+активные по умолчанию; `clients_only=false` видит всех; ранжирование префикс→подстрока→ИНН; регистр/пробелы; limit), `get_by_id`/`get_by_code_1c`, `upsert` (insert новых, update изменённых, unchanged без касаний), `create` (дубль кода → `DuplicateCodeError` с existing; дубль ИНН → warning-флаг в результате). Implement: `app/repositories/counterparties_repository.py` (SQL, `_connect` из `core/kp_db_common`), `app/services/counterparties_service.py` (доменные ошибки, trim/casefold нормализация на входе).

**Acceptance criteria:**
- [ ] Ранк: `«сто»` → сначала `СТОЛИЦА…`, потом `ТРЕСТ СТО…`, потом совпадения по ИНН
- [ ] `Клиент=Нет` не возвращается при `clients_only=true`
- [ ] upsert повторного одинакового батча → 0 updated
- [ ] `create` с дублем кода → ошибка + существующая запись; с дублем ИНН → ok + warning

**Verification:**
```bash
pytest tests/test_counterparties_repository.py tests/test_counterparties_service.py -q
```

**Files likely touched:**
- `app/repositories/counterparties_repository.py` (new)
- `app/services/counterparties_service.py` (new)
- `tests/test_counterparties_repository.py` (new)
- `tests/test_counterparties_service.py` (new)

---

#### Task CTR-003: CLI-импорт xlsx

**Type:** `feat-be`  
**Priority:** High  
**Complexity:** Moderate  
**dependsOn:** [CTR-002]  
**parallelSafe:** true (∥ CTR-004, CTR-005)  
**needsExplore:** false  

**Description:** `scripts/import_counterparties.py`: `FILE.xlsx [--db PATH] [--dry-run]`. Читает новый 5-колоночный формат (Наименование/Клиент/Код/ИНН/КПП) через openpyxl read_only; upsert по `code_1c` через репозиторий из CTR-002; trim/casefold; `source='import'`; записи, исчезнувшие из файла, не трогаем (счётчик в отчёт); конфликты «один ИНН — разные коды» → WARNING-строки. Отчёт stdout: `added/updated/unchanged/missing_in_file/inn_conflicts`. Тесты генерируют **синтетический** xlsx в `tmp_path` (реальные выгрузки не коммитим). Кейс-дельта в тесте: «файл2 = файл1 + 1 запись» → ровно +1 added, 0 removed.

**Acceptance criteria:**
- [ ] Повторный импорт того же файла → `added=0 updated=0`
- [ ] Дельта-файл → +1 запись, ничего не удалено
- [ ] Пробелы в имени тримятся; пустой ИНН/КПП → NULL
- [ ] `--dry-run` не пишет в БД
- [ ] INN-конфликт виден в отчёте, импорт не падает

**Verification:**
```bash
pytest tests/test_counterparties_import.py -q
venv/bin/python scripts/import_counterparties.py "/home/username/Загрузки/Контрагенты на 08.09.2026.xlsx" --dry-run
```

**Files likely touched:**
- `scripts/import_counterparties.py` (new)
- `tests/test_counterparties_import.py` (new)

---

### Phase 2 — HTTP API

#### Task CTR-004: Эндпоинты `/counterparties` + схемы + регистрация

**Type:** `api`  
**Priority:** Critical  
**Complexity:** Moderate  
**dependsOn:** [CTR-002]  
**parallelSafe:** true (∥ CTR-003, CTR-005)  
**needsExplore:** false  

**Description:** `app/schemas/counterparties.py`: `CounterpartyShort {id, code_1c, name, inn, kpp}`, `CounterpartySearchResponse {items, count}`, `CounterpartyCreateRequest {name*, code_1c*, inn?, kpp?, is_client=true}`, `CounterpartyCreateResponse {item, warning?}`. `app/api/v1/endpoints/counterparties.py`: `GET /search` (`q` min_length=2, `limit` 1..50 default 10, `clients_only` default true; роли admin+manager), `POST ""` (409 `{detail, existing}` на `DuplicateCodeError`). DI: `get_counterparties_service` в `app/dependencies/services.py`. Регистрация в `app/api/v1/router.py`. Тесты HTTP: 200/пусто/422 (q<2)/403 (роль)/409/201+warning.

**Acceptance criteria:**
- [ ] `GET /api/v1/counterparties/search?q=сто` → ≤10 клиентов, ранжирование из CTR-002
- [ ] `q` из 1 символа → 422; не-менеджер/не-админ → 403
- [ ] POST дубль кода → 409 + `existing`; POST ok → 201, запись сразу находится search'ем
- [ ] OpenAPI (`/docs`) показывает оба эндпоинта

**Verification:**
```bash
pytest tests/test_counterparties_api.py -q
```

**Files likely touched:**
- `app/schemas/counterparties.py` (new)
- `app/api/v1/endpoints/counterparties.py` (new)
- `app/api/v1/router.py`
- `app/dependencies/services.py`
- `tests/test_counterparties_api.py` (new)

---

### Phase 3 — KP save flow

#### Task CTR-005: Persistence + read-модели `KP_offers`

**Type:** `feat-be`  
**Priority:** Critical  
**Complexity:** Moderate  
**dependsOn:** [CTR-001]  
**parallelSafe:** true (∥ CTR-003, CTR-004)  
**needsExplore:** true (`KpRepository.save_offer` — обёртка над `save_kp_to_db`)  

**Description:** RED→GREEN: `tests/test_kp_counterparty_snapshot.py` — `save_kp_to_db(..., counterparty_id=…, customer_inn=…, customer_kpp=…)` пишет три колонки; без них — NULL (обратная совместимость). `KpRepository.save_offer` проксирует параметры; `get_offer`/list-запросы возвращают новые поля; `OfferDetails`/`OfferSummary` в `app/schemas/offers.py` + `counterparty_id/customer_inn/customer_kpp` (nullable); маппинг в `OffersService._to_offer_details/_to_offer_summary`.

**Acceptance criteria:**
- [ ] INSERT со снапшотом → SELECT возвращает те же значения
- [ ] INSERT без контрагента → NULL, ничего не ломается (старые тесты зелёные без правок)
- [ ] `GET /offers/{id}` отдаёт новые поля

**Verification:**
```bash
pytest tests/test_kp_counterparty_snapshot.py -q
pytest tests/test_offers_service.py -q 2>/dev/null || true   # какие есть offers-тесты
```

**Files likely touched:**
- `core/kp_persistence_service.py`
- `app/repositories/kp_repository.py`
- `app/schemas/offers.py`
- `app/services/offers_service.py`
- `tests/test_kp_counterparty_snapshot.py` (new)

---

#### Task CTR-006: Валидация + threading `counterparty_id` (оба пути)

**Type:** `feat-be`  
**Priority:** Critical  
**Complexity:** Moderate  
**dependsOn:** [CTR-002, CTR-005]  
**parallelSafe:** true (∥ CTR-007 — разные слои)  
**needsExplore:** true (`create_draft_from_form` Form-параметры в `commercial.py`)  

**Description:** RED→GREEN: `tests/test_offer_counterparty_validation.py`. (1) `CreateOfferRequest.counterparty_id: int` — **обязателен**; `OffersService.create_offer`: resolve через `CounterpartiesService` (нет → 422 «не найден»; не клиент/неактивен → 422), снапшот из справочника в `save_kp_to_db`. (2) Draft-путь: `update_draft_meta(..., counterparty_id)` — если передан, валидируем (422 на невалидный) и пишем в metadata; отсутствие на meta-update — не ошибка (обязателен только на save); `create_draft_from_form` + Form-параметр `counterparty_id` (опционален; legacy-роут его не передаёт — ок); `save_offer` create-branch: при `metadata.resume_kp_id is None` требует валидный `counterparty_id`, снапшот в `kp_repository.save_offer`; update-branch (архив) — без изменений. (3) `CommercialDraftMetaUpdateRequest` + `counterparty_id`.

**Acceptance criteria:**
- [ ] Новое КП без `counterparty_id` → 422 (оба пути)
- [ ] `counterparty_id` не-клиента/неактивного/несуществующего → 422 с RU-сообщением
- [ ] В сохранённом КП: `customer_name` = имя из справочника (не из формы), ИНН/КПП снапшотом
- [ ] Archive-update (`resume_kp_id`) проходит без `counterparty_id`, привязка не перетирается
- [ ] `POST /offers` без поля → 422 (фронт его не вызывает — подтверждено)

**Verification:**
```bash
pytest tests/test_offer_counterparty_validation.py -q
pytest tests/test_commercial_draft_append.py -q -k "save_offer or resume"   # регресс archive-flow
pytest tests/test_commercial_multi_append_flow.py -q                        # регресс append
```

**Files likely touched:**
- `app/schemas/offers.py`
- `app/services/offers_service.py`
- `app/services/commercial_draft_lifecycle.py`
- `app/api/v1/endpoints/commercial.py`
- `tests/test_offer_counterparty_validation.py` (new)

---

### Checkpoint: Backend

- [x] `pytest` focused suites green (CTR-001…006) — 53 passed
- [x] Dry-run импорта боевого файла показан human (отчёт: 4405 added / 0 updated / 46 inn_conflicts)
- [x] Поиск на полной выгрузке (sidecar `/tmp/counterparties-check-2026-09-08.db`, 4405 записей): `q=сто` → префикс «СТОЛИЧНЫЙ…», «СТОУН…»; live `curl` `/api/v1/counterparties/search` на :8000 → 401 без сессии; OpenAPI содержит оба эндпоинта
- [x] Human: ok to proceed FE

---

### Phase 4 — Frontend (TDD)

#### Task CTR-007: `CounterpartyAutocomplete` + api-client + shared debounce

**Type:** `feat-fe`  
**Priority:** High  
**Complexity:** Moderate  
**dependsOn:** [CTR-004]  
**parallelSafe:** true (∥ CTR-006)  
**needsExplore:** true (импортеры `logistics/lib/useDebouncedValue`)  

**Description:** Перенести `useDebouncedValue` в `frontend/src/shared/lib/` (обновить импорты в logistics). Новый `features/commercial-offer/api/counterpartiesApi.ts` (`searchCounterparties(q)`, `createCounterparty(payload)`; типы `CounterpartyShort`). Компонент `CounterpartyAutocomplete` (кастомный combobox, aria `combobox/listbox/option`): debounce ~300мс, минимум 2 символа, TanStack Query `['counterparties', q]`; строки «имя / ИНН · КПП»; ↑↓/Enter/Esc; автовыбор при точном совпадении (casefold/trim); правка текста после выбора → сброс. TDD в `.test.tsx`: ввод→варианты→выбор, сброс при правке, автовыбор, loading, пусто (без диалога — он в CTR-009).

**Acceptance criteria:**
- [ ] Дубликаты имён различимы по ИНН в строке варианта
- [ ] Точное совпадение выбирает без клика
- [ ] Правка после выбора сбрасывает `onSelect(null)`
- [ ] logistics-тесты зелёные после переноса debounce

**Verification:**
```bash
cd frontend && npm run test -- src/features/commercial-offer/components/CounterpartyAutocomplete
cd frontend && npm run test -- src/features/logistics
```

**Files likely touched:**
- `frontend/src/shared/lib/useDebouncedValue.ts` (new; удалить `features/logistics/lib/useDebouncedValue.ts`)
- `frontend/src/features/logistics/components/CarrierAutocomplete.tsx` (импорт)
- `frontend/src/features/commercial-offer/api/counterpartiesApi.ts` (new)
- `frontend/src/features/commercial-offer/components/CounterpartyAutocomplete.tsx` (new)
- `frontend/src/features/commercial-offer/components/CounterpartyAutocomplete.test.tsx` (new)

---

#### Task CTR-008: Шаг «Клиент» мастера — замена Input, обязательный выбор

**Type:** `feat-fe`  
**Priority:** Critical  
**Complexity:** Moderate  
**dependsOn:** [CTR-007]  
**parallelSafe:** false  
**needsExplore:** true (`CommercialOfferWizard` onSubmit-цепочка, hydrate из драфта)  

**Description:** TDD. `ClientConditionsStep`: `Input` → `CounterpartyAutocomplete`; под полем карточка выбранного (`ИНН · КПП · код 1С`). zod `clientConditionsSchema`: + `counterpartyId` (int>0, обязателен) — кнопка «Рассчитать КП» disabled без него. `wizardDraftStore`: + `counterpartyId` (default null; hydrate из metadata; reset). `wizardStepOrder.shouldSkipClientStep`: новые КП — skip только при `counterpartyId != null` (ветки resume/append без изменений). `commercialOfferApi.updateDraftMeta`/create-from-form: + `counterparty_id` в payload. Типы `types/commercialOffer.ts`. Обновить существующие тесты шага/стора/skip.

**Acceptance criteria:**
- [ ] Без выбора из списка сабмит невозможен (даже при заполненном тексте)
- [ ] Draft-hydrate подхватывает `counterparty_id` и показывает карточку
- [ ] Старый черновик (clientName без id) → шаг клиента показывается (skip-fix)
- [ ] resume/append flows пропускают шаг как раньше

**Verification:**
```bash
cd frontend && npm run test -- src/features/commercial-offer
cd frontend && npm run typecheck
```

**Files likely touched:**
- `frontend/src/features/commercial-offer/components/steps/ClientConditionsStep.tsx` (+test)
- `frontend/src/features/commercial-offer/schemas/commercialOffer.ts`
- `frontend/src/features/commercial-offer/store/wizardDraftStore.tsx` (+test)
- `frontend/src/features/commercial-offer/lib/wizardStepOrder.ts` (+test)
- `frontend/src/features/commercial-offer/api/commercialOfferApi.ts` + `types/commercialOffer.ts`

---

#### Task CTR-009: Диалог «Новый контрагент» + empty-state + ИНН/КПП в архиве

**Type:** `feat-fe`  
**Priority:** High  
**Complexity:** Moderate  
**dependsOn:** [CTR-008]  
**parallelSafe:** false  
**needsExplore:** true (существующие Dialog-компоненты в `shared/ui`)  

**Description:** TDD. Empty-state автокомплита: «Не найдено среди клиентов» + кнопка «Добавить контрагента». `NewCounterpartyDialog`: поля Наименование*/Код 1С*/ИНН/КПП + чекбокс «Клиент» (вкл.), подсказка «Сначала заведите контрагента в 1С и скопируйте код»; submit → `createCounterparty`; 201 → запись выбрана в форме; 409 → показать `existing` + кнопка «Выбрать её»; дубль-ИНН warning → info-баннер, не блокирует. Архив: `OfferDetailsDrawer` — строка «ИНН …/КПП …» рядом с клиентом, если поля есть (read-only).

**Acceptance criteria:**
- [ ] Пустой поиск → кнопка → диалог → создание → автовыбор
- [ ] 409 → видна существующая запись, «Выбрать её» выбирает
- [ ] Архивное КП без привязки — без новых строк; с привязкой — ИНН/КПП видны

**Verification:**
```bash
cd frontend && npm run test -- src/features/commercial-offer src/features/commercial-archive
cd frontend && npm run typecheck
```

**Files likely touched:**
- `frontend/src/features/commercial-offer/components/NewCounterpartyDialog.tsx` (new + test)
- `frontend/src/features/commercial-offer/components/CounterpartyAutocomplete.tsx`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx` (+test)
- `frontend/src/features/commercial-archive/types/archive.ts`

---

### Phase 5 — Verify

#### Task CTR-010: Полные прогоны + боевой импорт + статусы доков

**Type:** `chore`  
**Priority:** High  
**Complexity:** Simple  
**dependsOn:** [CTR-003, CTR-006, CTR-009]  
**parallelSafe:** false  

**Description:** Полный `pytest` + `npm run test` + `npm run typecheck` + `npm run build`. Боевой импорт локально: сначала `--dry-run` (показать отчёт), затем реальный прогон по локальной `plita.db` (живые БД и выгрузки НЕ коммитим). Ручной smoke по чеклисту acceptance criteria спеки §1 (поиск, обязательность, диалог, 422, архив). Прод-наполнение — **ранбук без кода** (решение 2026-09-08): `scp` xlsx на VPS → `docker cp` в контейнер → `docker compose exec web python scripts/import_counterparties.py /tmp/<file>.xlsx --dry-run`, затем без `--dry-run`; тот же путь для будущих редких переимпортов. Обновить статусы: idea/spec → IMPLEMENT ✅, план → прогресс. Не коммитить без явной просьбы. Не убивать `./run+logs.sh`.

**Acceptance criteria:**
- [x] Все suites green; typecheck/build green
- [x] Боевой файл импортирован: 4405 записей (локальная `plita.db`: 4405 / 2246 клиентов); повторный прогон — 0/0
- [x] Acceptance criteria спеки §1 — все галочки
- [x] Доки согласованы (Progress без дублей ⬜ CTR-009/010)
- [ ] Ручной smoke мастера КП — остаётся человеку (нет Chrome DevTools MCP в этой сессии; нужен логин)

**Verification:**
```bash
pytest
cd frontend && npm run test && npm run typecheck && npm run build
venv/bin/python scripts/import_counterparties.py "/home/username/Загрузки/Контрагенты на 08.09.2026.xlsx"
```

**Files likely touched:**
- `ai_docs/specs/counterparties-1c.md`
- `ai_docs/ideas/counterparties-1c.md`
- `ai_docs/develop/plans/2026-09-08-counterparties-1c.md`

---

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| Строгая валидация ломает неучтённый вызов create-пути (кроме wizard и POST /offers) | High | CTR-006: регресс-прогон `test_commercial_*` целиком; grep всех вызывателей `save_offer`/`create_offer` до RED |
| Legacy-БД у пользователя: миграция ALTER на живой `plita.db` | Med | CTR-001 идемпотентные миграции + тест legacy-shape; бэкап файла перед первым запуском |
| Дубли имён (104) → менеджер выбирает не того | Med | ИНН/КПП в строке варианта (CTR-007) + карточка выбранного (CTR-008) |
| Опечатка в коде 1С при ручном добавлении → дубль при следующем импорте | Low | Импорт репортит INN-конфликты (CTR-003); 409 на дубль кода (CTR-004) |
| Старые черновики без `counterpartyId` падают на save | Med | Skip-fix в CTR-008 + AC в CTR-006/008; тест именно этого сценария |
| Drag live-стека `./run+logs.sh` при ручном smoke | Low | Не убивать процесс; HMR переживает правки |

## Out of scope (remind)

- PDF/XLSX документы КП (ИНН/КПП не выводим) — D5
- Договоры контрагентов — D6
- Админка справочника, кнопка переимпорта — решено: переимпорт не нужен
- Бэкфилл старых КП — опциональный отдельный скрипт, не блокер
- JSON-регламент 1С → app (фаза B ТЗ) — отдельная спека; здесь только `guid_1c`-колонка на будущее

## Open Questions

_Нет блокирующих._ Неблокирующие — в спеке §13 (деактивация исчезнувших, актуальность флага «Клиент»). Вопрос про `code` в JSON вынесен в чеклист встречи с 1С (вопрос №8).

## Implementation Notes for workers

- Inject `plan-web-context` skill. Спека: `ai_docs/specs/counterparties-1c.md`.
- TDD: failing test first на каждое изменение поведения.
- ≤5 файлов на задачу; scope не расширять; новых зависимостей нет (openpyxl уже в venv).
- Реальные выгрузки контрагентов и живые БД (`plita.db`, `pb.db`) **не коммитить**; тесты — синтетические xlsx в `tmp_path`.
- Сообщения ошибок — RU, в духе существующих.
- No commit unless user asks; `./run+logs.sh` не трогать.
- После approve checkpoint — выполнять задачи в порядке DAG.
