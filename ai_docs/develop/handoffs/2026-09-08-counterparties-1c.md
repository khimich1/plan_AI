# Handoff: Справочник контрагентов 1С (CTR-001…010 ✅ → human smoke / прод / коммит)

> **Дата:** 2026-09-08  
> **Ветка:** текущая рабочая · **весь срез в working tree, не закоммичен**  
> **Статус:** SPECIFY ✅ · PLAN ✅ · IMPLEMENT ✅ (код CTR-001…010; follow-up баннер дубля ИНН)  
> **Цель файла:** не начинать CTR-007 заново. Дальше — человек: smoke мастера, прод-импорт, коммит.  
> **Не коммитить** без явной просьбы.  
> **Не убивать** `./run+logs.sh` (уже запущен, HMR живой).

---

## Как стартовать новую сессию (скопируй в первый промпт)

```
Справочник контрагентов 1С: CTR-001…010 в working tree, не переimplementируй. Не коммить. Не убивать ./run+logs.sh.

Код готов. Дальше человек:
- smoke мастера КП (нужен логин)
- прод-импорт по ранбуку (не выдумывать)
- коммит по явной просьбе

Контекст: ai_docs/develop/handoffs/2026-09-08-counterparties-1c.md
Спека: ai_docs/specs/counterparties-1c.md (D1–D8 locked)
План: ai_docs/develop/plans/2026-09-08-counterparties-1c.md (CTR-001…010 ✅)
Чужие FE-диффы kp-archive-edit-reliable-save не ревертить.
```

### Чеклист агента в новом окне

1. Прочитать **этот** handoff целиком.  
2. `.cursor/skills/plan-web-context/SKILL.md` и `project-shishov`.  
3. Спека + план (пути выше). Progress не сбрасывать.  
4. **Не** `/idea-refine`, **не** переписывать CTR-001…006.  
5. Стартовать **CTR-007** (TDD). Затем 008 → 009 → 010 по DAG.  
6. Чужие FE-диффы (см. ниже) не откатывать.  
7. После CTR-010: полный pytest + `npm run test/typecheck/build`, боевой импорт в локальную `plita.db` (сначала `--dry-run`), статусы idea/spec/plan → IMPLEMENT ✅.  
8. Не коммитить без просьбы. Не убивать `./run+logs.sh`.

**Режим:** продолжение плана · не полный orchestration с нуля · бэк уже зелёный.

---

## Артефакты

| Артефакт | Путь | Статус |
|----------|------|--------|
| **Idea** | [`ai_docs/ideas/counterparties-1c.md`](../../ideas/counterparties-1c.md) | IMPLEMENT ✅ |
| **Spec** | [`ai_docs/specs/counterparties-1c.md`](../../specs/counterparties-1c.md) | SPECIFY ✅ · IMPLEMENT ✅ |
| **Plan** | [`ai_docs/develop/plans/2026-09-08-counterparties-1c.md`](../plans/2026-09-08-counterparties-1c.md) | CTR-001…010 ✅ · дальше человек |
| ТЗ 1С | `docs/specs/1c-integration-tz-v2.md` п.1–3 | фон; JSON-регламент не этот срез |
| Чеклист встречи 1С | `docs/specs/1c-integration-meeting-checklist.md` вопрос №8 | уже +1 строка (code в JSON) |

---

## Состояние задач

```
CTR-001 ✅ схема counterparties + KP_offers snapshot columns
CTR-002 ✅ repository + service (search rank, upsert, DuplicateCodeError)
CTR-003 ✅ CLI import xlsx (synthetic tests; dry-run боевого файла 4405)
CTR-004 ✅ GET /search + POST /counterparties (admin+manager)
CTR-005 ✅ persistence + OfferDetails/Summary nullable fields
CTR-006 ✅ валидация обоих save-путей; snapshot имени/ИНН/КПП из справочника
         ── checkpoint ── human ok (это окно)
CTR-007 ✅ CounterpartyAutocomplete + counterpartiesApi + shared debounce
CTR-008 ✅ ClientConditionsStep, zod, wizardDraftStore.counterpartyId, skip-fix
CTR-009 ✅ NewCounterpartyDialog + empty-state + ИНН/КПП в архиве
CTR-010 ✅ полный pytest/npm + боевой импорт в plita.db + статусы доков
         follow-up ✅ баннер дубля ИНН остаётся видимым (диалог не закрывает родитель)
         ── дальше человек: smoke мастера / прод-импорт / коммит ──
```

---

## Что уже сделано (не переделывать)

### Контракт API (CTR-004)

- `GET /api/v1/counterparties/search?q=&limit=10&clients_only=true`  
  `q` min 2 → иначе 422; только `is_client=1 AND is_active=1` по умолчанию; rank: префикс имени → подстрока → префикс ИНН (если `q` цифры).  
  Ответ: `{ items: CounterpartyShort[], count }`.  
  `CounterpartyShort = { id, code_1c, name, inn, kpp }`.
- `POST /api/v1/counterparties` `{ name*, code_1c*, inn?, kpp?, is_client=true }`  
  201 `{ item, warning? }`; дубль кода → **409** `{ detail, existing }` (JSONResponse, не обёртка FastAPI); дубль ИНН → 201 + warning.
- Роли: `admin`, `manager`. OpenAPI: оба пути есть (`/docs`).

### Save-flow (CTR-006)

- Новое КП **требует** валидный `counterparty_id` (exists + client + active).  
  Ошибки RU: «Контрагент не найден в справочнике», «Контрагент не отмечен как клиент в 1С».  
  Класс: `CounterpartyValidationError` → HTTP 422.
- `customer_name` / `customer_inn` / `customer_kpp` снимаются **со справочника в момент save**, не из формы.
- `update_draft_meta(counterparty_id=)` валидирует **если передан**; обязателен только на create-save.
- Archive-update (`resume_kp_id` / `saved_offer.kp_id`) **без** контрагента, привязку не трогает.
- `CreateOfferRequest.counterparty_id: int` (ge=1) обязателен — фронт `POST /offers` не вызывает.

### Импорт

```bash
venv/bin/python scripts/import_counterparties.py "/home/username/Загрузки/Контрагенты на 08.09.2026.xlsx" --dry-run
# DRY-RUN added=4405 updated=0 unchanged=0 missing_in_file=0 inn_conflicts=46
```

Локальная `plita.db` наполнена: **4405** записей, **2246** клиентов (`is_client=1`). Sidecar `/tmp/counterparties-check-2026-09-08.db` можно не трогать. Прод-импорт — ранбук ниже, не этот срез.

### Тесты (уже зелёные)

```
pytest tests/test_counterparties_*.py tests/test_kp_counterparty_snapshot.py tests/test_offer_counterparty_validation.py tests/test_kp_db_schema_boundary.py -q
# 53 passed

pytest tests/test_offer_counterparty_validation.py tests/test_commercial_draft_append.py tests/test_commercial_multi_append_flow.py -q
# 69 passed
```

Хелпер для FE/BE тестов, которые сохраняют драфт: `tests.helpers.kp_db_fixtures.seed_test_counterparty` / `bind_draft_counterparty`. Flow-тесты (pile/step/march/bridge/multi-append) уже патчат `counterparty_id` в meta перед save.

---

## Ключевые файлы бэка (уже есть)

| Файл | Зачем |
|------|--------|
| `core/kp_db_schema.py` | `_init_counterparties_schema` |
| `app/repositories/counterparties_repository.py` | SQL, upsert, search rank |
| `app/services/counterparties_service.py` | create, `require_active_client`, `DuplicateCodeError` |
| `app/api/v1/endpoints/counterparties.py` | HTTP |
| `app/schemas/counterparties.py` | Pydantic |
| `scripts/import_counterparties.py` | CLI |
| `app/services/commercial_draft_lifecycle.py` | meta + create-save snapshot |
| `app/services/offers_service.py` | `POST /offers` |
| `core/kp_persistence_service.py` | INSERT трёх колонок |

Паттерн автокомплита для CTR-007: `frontend/src/features/logistics/components/CarrierAutocomplete.tsx`. Debounce сейчас в `features/logistics/lib/useDebouncedValue` — **вынести** в `shared/lib/` (план CTR-007).

---

## Дальше (CTR-007…010) — кратко из плана

### CTR-007

Кастомный combobox (не datalist): имя + вторая строка `ИНН · КПП`; debounce ~300мс; TanStack Query `['counterparties', q]`; автовыбор точного совпадения; правка текста → `onSelect(null)`. Тесты vitest рядом.

### CTR-008

`ClientConditionsStep`: Input → autocomplete + карточка выбранного. Zod: `counterpartyId` int>0. Store: `counterpartyId`. **`shouldSkipClientStep` для новых КП — по `counterpartyId`, не по `clientName`** (старый черновик с именем без id должен остановиться на шаге «Клиент»). resume/append skip как сейчас. Payload draft meta: `counterparty_id`.

### CTR-009

Empty-state «Не найдено среди клиентов» + «Добавить контрагента». Диалог: имя*, код 1С*, ИНН, КПП, чекбокс Клиент; 201 → выбрать; 409 → «Выбрать её». Архив: ИНН/КПП read-only если есть. **Не** менять PDF/XLSX (D5).

### CTR-010

`pytest` + `cd frontend && npm run test && npm run typecheck && npm run build`.  
Боевой импорт в локальную `plita.db` (сначала `--dry-run`). Статусы idea/spec/plan → IMPLEMENT ✅. Прод-ранбук без кода: scp xlsx → `docker compose exec web python scripts/import_counterparties.py /tmp/<file>.xlsx --dry-run` затем без флага; БД `/data/plita.db`.

---

## Чужие диффы в том же working tree (не трогать)

Параллельный план **kp-archive-edit-reliable-save** (idea/spec/plan тоже untracked):

- `frontend/src/features/commercial-offer/store/wizardDraftStore.tsx` (+ `lastSaveResult: null` на hydrate)
- `…/store/wizardDraftStore.test.tsx`
- `…/components/SaveOfferSection.test.tsx`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx` (`set-save-result` перед hydrate при landing=result)
- `…/OfferDetailsDrawer.test.tsx`

CTR-008/009 будут править **те же** `wizardDraftStore` и `OfferDetailsDrawer` — мержить, не overwrite. Также `D test_kp.pdf` — не коммитить.

Ещё untracked (другие планы, не этот срез):  
`ai_docs/*/kp-archive-edit-reliable-save.md`

---

## Правила (коротко)

- TDD, ≤5 файлов/задача, без новых зависимостей (openpyxl уже в venv).
- Сообщения ошибок — RU, в духе существующих.
- Не коммитить `plita.db`, `pb.db`, выгрузку «Контрагенты на 08.09.2026.xlsx».
- Не деактивировать/удалять контрагентов; не менять документы КП.

## Прод после CTR-010 (напомнить в финальном отчёте)

`scp` xlsx на VPS → в контейнер →  
`docker compose exec web python scripts/import_counterparties.py /tmp/<file>.xlsx --dry-run`  
затем без `--dry-run`. Volume `web_data`, путь `/data/plita.db`.
