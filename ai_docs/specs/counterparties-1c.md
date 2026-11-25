# Spec: Справочник контрагентов 1С и выбор клиента в КП

> **Источник идеи:** [`ai_docs/ideas/counterparties-1c.md`](../ideas/counterparties-1c.md) (ideation 2026-09-08, 10 decisions locked)
> **Фаза SDD:** SPECIFY ✅ → PLAN ✅ → TASKS ✅ → IMPLEMENT ✅
> **План:** [`ai_docs/develop/plans/2026-09-08-counterparties-1c.md`](../develop/plans/2026-09-08-counterparties-1c.md)
> **Дата:** 2026-09-08
> **Статус:** IMPLEMENT ✅ (CTR-001…010)
> **Связанные:** [`docs/specs/1c-integration-tz-v2.md`](../../docs/specs/1c-integration-tz-v2.md) (ТЗ интеграции, п.1–3), `core/kp_db_schema.py`, `core/kp_persistence_service.py`, `ClientConditionsStep.tsx`, паттерн `carriers` + `CarrierAutocomplete`

---

## Decisions locked

| # | Тема | Решение |
|---|------|---------|
| D1 | Состав справочника | Храним **всех** контрагентов выгрузки (4405 на 08.09), не только клиентов |
| D2 | Подсказки в форме КП | Только `is_client = 1` (2246 записей); фильтр на бэке по умолчанию |
| D3 | Свободный ввод клиента | Запрещён для новых КП; валидация на фронте (zod) и на бэке (422) |
| D4 | Новый контрагент | Сначала заводится в 1С → затем вручную добавляется в нашу БД из формы КП; `code_1c` обязателен |
| D5 | Документы КП (PDF/XLSX) | Не изменяются; ИНН/КПП хранятся в БД для будущей отправки в 1С |
| D6 | Договоры | Не закладываем; отдельная миграция, когда интеграция потребует |
| D7 | Ключ синхронизации | `code_1c` (уникален в обеих выгрузках; у имён 104 дубля, у ИНН 46) |
| D8 | Удаление записей | Никогда физически; перспектива — `is_active = 0` |

---

## 1. Objective

Каждое новое КП должно быть однозначно привязано к контрагенту из справочника 1С (код, ИНН, КПП), чтобы:

1. Исключить рассинхрон написания клиента между app и 1С (сейчас `customer_name` — свободный текст).
2. Подготовить данные для п.3 ТЗ интеграции: «Счёт на оплату» app → 1С содержит контрагента (GUID, ИНН, КПП).
3. Ускорить ввод клиента: автокомплит вместо ручного набора.

**Пользователь:** менеджер (создаёт КП), вторично — 1С-интегратор (получает консистентные данные).

### User stories

| # | Как… | Я хочу… | Чтобы… |
|---|------|---------|--------|
| US-1 | менеджер | при вводе клиента видеть подсказки из актуального справочника 1С | не набирать название вручную и не ошибаться |
| US-2 | менеджер | отличать одноимённых контрагентов по ИНН в списке | выбрать «нашу» «Ромашку», а не чужую (104 имени-дубля) |
| US-3 | менеджер | при отсутствии клиента — добавить его из той же формы (после заведения в 1С) | не прерывать оформление КП |
| US-4 | менеджер | найти клиента по ИНН, если не помню точное написание | не листать справочник |
| US-5 | владелец продукта | чтобы каждое КП хранило код 1С + ИНН/КПП снапшотом | интеграция п.3 собралась без доработок данных |
| US-6 | 1С-интегратор | чтобы дельта-выгрузки xlsx применялись идемпотентно | переимпорт не плодил дубли |

### Acceptance criteria

- [x] Импорт `Контрагенты на 08.09.2026.xlsx` создаёт 4405 записей; повторный импорт того же файла — 0 добавлено / 0 обновлено (идемпотентность).
- [x] Дельта-импорт (файл 08.09 поверх 07.09) добавляет ровно 1 запись (`00-00003431` СУХОНАИНВЕСТСТРОЙ ООО), ничего не удаляет.
- [x] `GET /api/v1/counterparties/search?q=…` возвращает ≤10 записей, **только** `is_client=1 AND is_active=1`, ранжирование: префикс имени → подстрока имени → префикс ИНН.
- [x] Поиск регистронезависим и игнорирует хвостовые пробелы (нормализация при импорте + `casefold` из `_connect`).
- [x] В мастере КП нельзя перейти к расчёту без выбранного контрагента из списка (фронт) и нельзя создать КП с невалидным/«не клиентом» `counterparty_id` (бэк, 422).
- [x] В `KP_offers` сохраняются `counterparty_id`, `customer_inn`, `customer_kpp`; `customer_name` заполняется снапшотом имени из справочника.
- [x] Ручное добавление: `POST /api/v1/counterparties` с дублем `code_1c` → 409 + существующая запись в ответе; созданная запись сразу доступна в поиске.
- [x] Старые КП (без `counterparty_id`) открываются и работают без изменений; правка архивного КП не требует выбора контрагента (шаг клиента пропускается, привязка не трогается).
- [x] Черновик, созданный до фичи (есть `clientName`, нет `counterpartyId`), при продолжении останавливается на шаге «Клиент» для выбора из списка, а не падает с 422.

---

## 2. Входные данные

### Формат выгрузки (актуальный, 08.09)

Один лист, 5 колонок, ~4400 строк. **Формат 07.09 (6 колонок, «Поставщик»/«Прочие отношения») не поддерживаем.**

| Колонка | Тип | Обязательность | Примечание |
|---------|-----|----------------|------------|
| Наименование | str | да | trim при импорте (в файле 6 записей с пробелами) |
| Клиент | «Да»/«Нет» | да | → `is_client` |
| Код | str | да, unique | ключ синхронизации; форматы `00-00003431`, `Б00000002`, `UZ…`, `УТ…` (кириллица и латиница — хранить as-is) |
| ИНН | str | нет | 312 пустых; 10 знаков — юрлица, 12 — ИП; 6 аномальных (1/5/9 знаков) — сохранять as-is |
| КПП | str | нет | пусто у ИП (норма) |

### Известные дефекты данных (не блокируют)

- 104 дубля имён → в подсказках показываем ИНН для различения.
- 46 дублей ИНН → дубль ИНН не блокирует импорт/создание; импорт логирует конфликт «один ИНН — разные коды».
- 1 запись с наименованием = ИНН (`7606117480`) — мусор в 1С, импортируем как есть.

---

## 3. Модель данных (`plita.db`)

Инициализация — в `core/kp_db_schema.py` функцией `_init_counterparties_schema(cur)` (паттерн `_init_gsm_schema`), миграции идемпотентны (`ALTER TABLE … try/except`).

```sql
CREATE TABLE IF NOT EXISTS counterparties (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    code_1c         TEXT NOT NULL UNIQUE,        -- ключ синхронизации с 1С
    guid_1c         TEXT UNIQUE,                 -- заполнится при JSON-обмене (ТЗ п.1–2); пока NULL
    name            TEXT NOT NULL,               -- как в 1С (после trim)
    name_normalized TEXT NOT NULL,               -- trim + casefold, для поиска
    inn             TEXT,
    kpp             TEXT,
    is_client       INTEGER NOT NULL DEFAULT 1,
    is_active       INTEGER NOT NULL DEFAULT 1,  -- вместо удаления
    source          TEXT NOT NULL DEFAULT 'import',  -- import | manual | json_sync
    created_at      TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at      TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX idx_counterparties_name_norm ON counterparties(name_normalized);
CREATE INDEX idx_counterparties_inn ON counterparties(inn);
```

`KP_offers` (миграция, всё nullable — старые КП не трогаем):

```sql
ALTER TABLE KP_offers ADD COLUMN counterparty_id INTEGER REFERENCES counterparties(id);
ALTER TABLE KP_offers ADD COLUMN customer_inn TEXT;   -- снапшот на момент создания КП
ALTER TABLE KP_offers ADD COLUMN customer_kpp TEXT;   -- снапшот
```

**Почему снапшот + FK:** изменение реквизитов в 1С не должно переписывать историю КП; для отправки в 1С (п.3) нужны именно снапшоты ИНН/КПП + код/GUID для маппинга.

---

## 4. Импорт (CLI)

`scripts/import_counterparties.py` (openpyxl уже в `venv`):

```
usage: import_counterparties.py [--db PATH] FILE.xlsx [--dry-run]
```

- Upsert по `code_1c`: новые → INSERT, существующие → UPDATE при расхождении полей (`name/inn/kpp/is_client`), с обновлением `updated_at`.
- `name_normalized = casefold(trim(name))` при записи.
- Записи, исчезнувшие из выгрузки, **не удаляются и не деактивируются** — только счётчик в отчёте (D8; деактивация — отдельное решение позже).
- Конфликты «один ИНН — разные коды» — WARNING в отчёте, не блокируют.
- Отчёт в stdout: `added / updated / unchanged / missing_in_file / inn_conflicts`.
- `--dry-run` печатает дельту без записи.

**Применение на проде (ранбук, без нового кода):** `scp` xlsx на VPS → `docker compose exec web python scripts/import_counterparties.py /tmp/<file>.xlsx --dry-run` → проверить отчёт → без `--dry-run`. Прод-БД — `/data/plita.db` в контейнере (volume `web_data`), скрипт идёт туда по умолчанию.

Ручное добавление (`POST`) эквивалентно upsert'у одной записи с `source='manual'`; при следующем импорте xlsx запись обновится по `code_1c` (1С — источник истины). Опечатка в коде → конфликт ИНН в отчёте импорта → ручная разруливка.

---

## 5. API

Новый роутер `app/api/v1/endpoints/counterparties.py`, prefix `/counterparties`, роли `admin`, `manager` (оба эндпоинта). Слои: `CounterpartiesRepository` (`app/repositories/`) → `CounterpartiesService` (`app/services/`) → тонкий роутер; схемы в `app/schemas/counterparties.py`. Репозиторий — единственная точка доступа к таблице (при переходе на JSON-регламент источник подменяется здесь).

### `GET /counterparties/search`

| Параметр | По умолчанию | Описание |
|----------|--------------|----------|
| `q` | — | строка поиска, min 2 символа (422 при короче) |
| `limit` | 10 | max 50 |
| `clients_only` | `true` | `false` — для будущей админки/синхронизации, форма КП не использует |

Ответ: `{ "items": [CounterpartyShort], "count": n }`, `CounterpartyShort = { id, code_1c, name, inn, kpp }`.

Ранжирование (один SQL-запрос, `rank` вычисляемым столбцом):

1. `name_normalized LIKE :prefix || '%'` — префикс имени;
2. `name_normalized LIKE '%' || :q || '%'` — подстрока;
3. `inn LIKE :digits || '%'` — префикс ИНН (только если запрос — цифры).

Фильтр всегда: `is_active = 1` (+ `is_client = 1` при `clients_only`). Сортировка: `rank, name_normalized`. LIMIT.

### `POST /counterparties`

Тело: `{ name*, code_1c*, inn?, kpp?, is_client = true }`.

- `code_1c` trim; дубль → **409** `{ detail, existing: CounterpartyShort }`.
- `name` trim, обязательно; `inn`/`kpp` опциональны.
- Дубль по непустому ИНН → **201**, но с `warning` в ответе (фронт покажет «похожий уже есть»).
- Созданная запись валидна для немедленного выбора в форме КП.

### Изменения существующих контрактов

- `CreateOfferRequest` (`app/schemas/offers.py`): + `counterparty_id: int` (обязателен для новых КП), ИНН/КПП **не** принимаем от клиента — бэк сам снимает снапшот со справочника.
- Метаданные черновика (`update_draft_meta`, `create_draft_from_form` в `commercial.py`): + `counterparty_id: int | None`.
- Валидация при создании КП: контрагент существует, `is_active = 1`, `is_client = 1` — иначе 422.
- `OfferDetails`/`OfferListResponse`: + `counterparty_id`, `customer_inn`, `customer_kpp` (nullable, read-only).

---

## 6. Фронтенд

### Компонент `CounterpartyAutocomplete`

`frontend/src/features/commercial-offer/components/CounterpartyAutocomplete.tsx`. **Кастомный combobox, не нативный `<datalist>`**: нужна вторая строка с ИНН для различения 104 дублей имён (образец механики ввода — `CarrierAutocomplete.tsx`, но рендер списка свой; aria: `role=combobox/listbox/option`).

Механика:

1. Ввод ≥2 символов → debounce ~300 мс (`useDebouncedValue` из `features/logistics/lib` — вынести в `shared/lib`) → TanStack Query `['counterparties', q]`.
2. Список: имя (совпадение можно подсвечивать) + строка `ИНН … · КПП …`; навигация ↑↓, Enter/клик — выбор, Esc — закрыть.
3. Точное совпадение (casefold/trim) → автовыбор без клика (паттерн `resolveCarrierMatch`).
4. Выбор → поле = точное имя, под полем карточка `ИНН · КПП · код 1С`; правка текста после выбора → сброс привязки.
5. Пустой результат → состояние «Не найдено среди клиентов» + кнопка **«Добавить контрагента»**.

### Диалог «Новый контрагент»

Поля: Наименование*, Код 1С*, ИНН, КПП, чекбокс «Клиент» (вкл. по умолчанию). Текст-подсказка: «Сначала заведите контрагента в 1С и скопируйте код». После 201 — запись выбрана в форме; после 409 — показать существующую запись с кнопкой «Выбрать её».

### Интеграция в мастер КП

- `ClientConditionsStep.tsx`: `Input` «Клиент» → `CounterpartyAutocomplete`; zod-схема `clientConditionsSchema` требует `counterpartyId` (число > 0) — кнопка «Рассчитать КП» неактивна без него.
- `wizardDraftStore`: + `counterpartyId` (рядом с `clientName`); `shouldSkipClientStep` для **новых** КП смотрит на `counterpartyId`, а не на `clientName` — иначе черновик, созданный до фичи (есть имя, нет привязки), пропустит шаг и упадёт на 422 при сохранении. Ветки `resumeKpId`/`appendBatches` (правка архива) не меняются: шаг клиента там пропускается, как сейчас.
- `commercialOfferApi.ts`: `client_name` + `counterparty_id` в payload `create_draft_from_form` / `update_draft_meta`.
- Архив/детали КП: отображать ИНН/КПП, если есть (read-only; документы не трогаем — D5).

---

## 7. Сохранение в КП (flow)

```
форма КП ──> draft.metadata { client_name, counterparty_id }        (pb.db, как сейчас)
   │
   ▼ сохранение КП (CommercialWorkflowService → KpPersistenceService)
   │
   ├─ контрагент = repo.get(counterparty_id)          -- 422 если нет / не клиент / не активен
   ├─ INSERT INTO KP_offers (customer_name = контрагент.name,       -- снапшот имени
   │                         counterparty_id, customer_inn, customer_kpp, …)
   └─ далее без изменений (позиции, meta, файлы)
```

Снапшот снимается **в момент сохранения КП** из справочника, а не из payload формы — устраняет протухание между черновиком и сохранением.

Опциональный разовый бэкфилл старых КП (отдельный скрипт, не блокер MVP): матчинг `KP_offers.customer_name` → `counterparties.name_normalized` точным совпадением; неоднозначные (104 дубля имён) пропускаются с отчётом.

---

## 8. Команды

```bash
# Backend
source venv/bin/activate
pytest                                    # весь прогон из корня
pytest tests/test_counterparties*.py -v   # точечно
uvicorn app.main:app --reload

# Импорт справочника
venv/bin/python scripts/import_counterparties.py "Контрагенты на 08.09.2026.xlsx" --dry-run
venv/bin/python scripts/import_counterparties.py "Контрагенты на 08.09.2026.xlsx"

# Frontend
cd frontend && npm run test
cd frontend && npm run typecheck
cd frontend && npm run dev

# Full stack
./run+logs.sh
```

## 9. Структура кода (затронутые места)

| Слой | Файлы |
|------|-------|
| Схема БД | `core/kp_db_schema.py` (`_init_counterparties_schema`, миграции `KP_offers`) |
| Импорт | `scripts/import_counterparties.py` (новый) |
| Backend | `app/api/v1/endpoints/counterparties.py` (новый), `app/repositories/counterparties_repository.py` (новый), `app/services/counterparties_service.py` (новый), `app/schemas/counterparties.py` (новый), `app/schemas/offers.py`, `app/api/v1/endpoints/commercial.py` (meta), `core/kp_persistence_service.py` (INSERT), `app/main.py` (роутер) |
| Frontend | `features/commercial-offer/components/CounterpartyAutocomplete.tsx` (новый), `…/NewCounterpartyDialog.tsx` (новый), `…/steps/ClientConditionsStep.tsx`, `…/schemas/commercialOffer.ts`, `…/store/wizardDraftStore.tsx`, `…/api/commercialOfferApi.ts`, `shared/lib/useDebouncedValue.ts` (перенос из logistics) |
| Тесты | `tests/test_counterparties_*.py`, `frontend/src/features/commercial-offer/**/*.test.tsx` |

## 10. Стиль и тестирование

- Backend: sqlite3 без ORM, идемпотентные миграции `try/except OperationalError`, тонкие роутеры, логика в сервисах — по существующим паттернам `kp_db_schema.py` / `logistics.py`.
- Frontend: React 19 + TS, react-hook-form + zod, TanStack Query; тесты vitest + Testing Library рядом с компонентом.
- Покрытие (pytest): схема идемпотентна; импорт создаёт/обновляет/не дублирует; дельта 07→08 = +1 запись; поиск только среди клиентов + ранжирование + `q<2` → 422; POST: 409 на дубль кода, warning на дубль ИНН; сохранение КП пишет снапшот; КП без контрагента → 422; старое КП без `counterparty_id` читается.
- Покрытие (vitest): автокомплит — ввод/выбор/сброс/автовыбор; обязательность выбора в шаге; пустой результат → диалог; 409 → «Выбрать её».

## 11. Boundaries

- **Always:** прогонять `pytest` и `npm run test`+`typecheck` перед коммитом; trim/casefold нормализация при любом входе; только идемпотентные миграции.
- **Ask first:** изменение формата обмена с 1С (колонки, ключи); любая деактивация/удаление записей справочника; изменение документов КП (PDF/XLSX).
- **Never:** физическое удаление контрагентов; свободный текст клиента в новых КП; коммит живых БД (`plita.db`, `pb.db`) и выгрузок с контрагентами; правки справочника минуя 1С (кроме `POST /counterparties` для новых, D4).

## 12. Риски и митигации

| Риск | Митигация |
|------|-----------|
| Протухший справочник × строгий режим = КП выставить нельзя | Ручное добавление из формы (D4) — менеджер не блокируется |
| ТЗ п.1–2: контрагенты в JSON по GUID, а xlsx даёт код | Колонка `guid_1c` заложена (NULL); open question интегратору — включить `code` в JSON |
| Слияние дублей в 1С убирает код | FK nullable + снапшоты — старые КП не ломаются |
| Менеджеры выбирают «похожего» клиента вместо заведения в 1С | Мониторинг `source='manual'` и КП без кода в первые недели пилота |

## 13. Open questions

- [x] ~~Кто владеет переимпортом xlsx~~ → **решено 2026-09-08: переимпорт почти не нужен.** xlsx — разовый бутстрэп; новые контрагенты добавляются вручную (D4); реальная синхронизация — JSON-регламент (фаза B ТЗ). CLI-скрипт остаётся для повторной первичной загрузки при необходимости. Следствие-риск: до JSON-регламента зеркало расходится с 1С при *переименованиях* существующих контрагентов (код при этом совпадает, для интеграции не критично).
- [ ] Попросить 1С-интегратора включить `code` справочника и флаг «Клиент» в JSON контрагентов (ТЗ п.1–2 описывают только GUID, имя, ИНН, КПП) — иначе стыковка xlsx→JSON по ИНН с ручной разруливкой 46 дублей. → добавлено в [чеклист встречи](../../docs/specs/1c-integration-meeting-checklist.md) (вопрос №8).
- [ ] Деактивация исчезнувших из выгрузки записей (`is_active=0`) — нужна ли, и по чьей команде?
- [ ] 2159 не-клиентов в выгрузке — флаг «Клиент» в 1С актуален? Сверить на пилоте.

## 14. Не входит (Not doing)

См. одноимённый раздел в [идее](../ideas/counterparties-1c.md#not-doing-and-why): документы КП, договоры, админка справочника, JSON-регламент (фаза B ТЗ), синхронизация app → 1С контрагентов, бэкфилл как блокер.
