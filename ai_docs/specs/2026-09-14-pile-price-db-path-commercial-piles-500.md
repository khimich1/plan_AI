# Spec: Commercial piles 500 — pile price DB path

> **Тип:** bugfix (production)  
> **Фаза SDD:** SPECIFY (этот документ) → PLAN ⏳ → TASKS ⏳ → IMPLEMENT ⏳  
> **Дата:** 2026-09-14  
> **Статус:** на реализацию после review спеки  
> **Прод:** himweb, контейнер `plan_zavod-backend-1`, UI https://zavodstart.ru/commercial-offer/new  
> **UI-репро:** `/home/username/Загрузки/bug-repro-zavodstart-package.tar.gz` (`REPRO.md` + скриншоты)  
> **Связанные спеки:** [`kp-piles.md`](./kp-piles.md), [`kp-bridge-piles.md`](./kp-bridge-piles.md), [`kp-fbs.md`](./kp-fbs.md), [`kp-stair-marches.md`](./kp-stair-marches.md), [`kp-stair-steps.md`](./kp-stair-steps.md)

---

## ASSUMPTIONS I'M MAKING

1. **Канонический путь прайса уже есть.** Не заводим новый env / settings field. Docker уже задаёт `PB_DB_PATH=/data/pb.db`. Резолвер плит/ILP — `core.project_paths.PRICE_DB_PATH` (`PRICE_DB_PATH` env, иначе `PB_DB_PATH`, иначе `PROJECT_ROOT/pb.db`). `settings.pb_db_path` / `core.db_config.PB_DB_PATH` читают тот же `PB_DB_PATH`. В прод-контейнере они должны указывать на один файл `/data/pb.db`.
2. **Правильный фикс — сменить резолв пути**, не копировать `pb.db` в `/app/pb.db` и не менять volume layout.
3. **OCR и GigaChat исправны.** Логи `[OCR] ✅` (15 или 2 строки) — не баг. Падает следующий шаг: preview прайса после распознавания.
4. **Локально баг не виден**, потому что в корне репозитория лежит `pb.db` = `PROJECT_ROOT/pb.db`. В образе файла `/app/pb.db` нет; живая БД на томе `/data/pb.db`.
5. **Плиты «работают» не потому что у них другой SQLite-константный путь в `commercial_offer_xlsx.DB_PATH`.** Preview плит считает цену из XLSX (`PRICE_XLSX_PATH` / procurement). `lookup_plate_price` ещё и глотает ошибку открытия SQLite в `PriceNotFoundError`. Сваи на каждую строку зовут `get_pile_price` → `init_pile_prices_schema` → `sqlite3.connect` без такого глотания.
6. **Тот же hardcoded `DB_PATH` используют все не-плитные типы** (сваи, мостовые сваи, ФБС, марши, ступени) и более поздние шаги КП (calculate / PDF / XLSX). Чинить только `_preview_piles` недостаточно: 500 уедет на расчёт/экспорт.
7. **Маппинг `OperationalError` → отдельное клиентское сообщение не является фиксом.** Сейчас это `MSG_INTERNAL`; это нужно задокументировать. Менять текст 500 / фронт «залипшего OCR» в этом тикете не надо, если путь к БД исправлен и `POST /drafts` проходит.

→ Если пункт 1 (источник пути: `PRICE_DB_PATH` vs только `settings.pb_db_path`) неверен — поправьте до PLAN.

---

## Objective

Менеджер на конструкторе КП загружает фото таблицы **свай**. GigaChat OCR отрабатывает, но создание черновика падает с HTTP 500 и текстом «Внутренняя ошибка сервера. Повторите попытку позже.» UI при этом показывает и ошибку, и спиннер «Идёт распознавание».

**Пользователь:** менеджер / admin на шаге «Сваи» (`/commercial-offer/new`).

**Успех:** после OCR (и при текстовом вводе) preview свай читает прайс из той же `pb.db`, что и плиты в Docker (`/data/pb.db` через `PB_DB_PATH` / `PRICE_DB_PATH`). Черновик создаётся. Соседние типы изделий с тем же hardcoded путём не падают по той же причине. Копировать БД в `/app` не нужно.

### User stories

| # | Как менеджер… | Я хочу… | Чтобы… |
|---|---------------|---------|--------|
| US-1 | загружаю фото таблицы свай и жду распознавание | получить список с ценами из прайса | закрыть КП, а не красный 500 |
| US-2 | ввожу сваи текстом без фото | получить тот же preview из `/data/pb.db` | OCR не был единственным рабочим путём |
| US-3 | создаю КП на мостовые сваи / ФБС / марши / ступени | не поймать тот же `unable to open database file` | фикс покрыл класс бага, не одну кнопку |

### Reframed success criteria

| Требование | Измеримый критерий |
|------------|-------------------|
| «Сваи как плиты по БД» | `core.commercial_offer_xlsx.DB_PATH` (и дубль в `commercial_offer.py`) == `str(core.project_paths.PRICE_DB_PATH)` при старте процесса |
| «Прод Docker» | При `PB_DB_PATH=/data/pb.db` и отсутствии `/app/pb.db` `get_pile_price` открывает `/data/pb.db`, не `/app/pb.db` |
| «OCR не виноват» | Тот же payload после успешного OCR создаёт draft 200, без правки GigaChat / OCR prompts |
| «Соседи» | `_preview_piles` / `_preview_bridge_piles` / `_preview_fbs` / `_preview_marches` / `_preview_steps` получают env-резолвленный путь |
| «Не маскировать копией файла» | В образе по-прежнему нет обязательного `/app/pb.db`; entrypoint копирует сид только на `$PB_DB_PATH` |

---

## Problem (symptoms)

### UI (bash report)

На `https://zavodstart.ru/commercial-offer/new`, тип «Сваи», загрузка `input-piles-table.png` → «Распознать фото»:

1. Красный текст: «Внутренняя ошибка сервера. Повторите попытку позже.» (`MSG_INTERNAL`).
2. Оранжевый: «Удалите страницу с ошибкой и добавьте фото в конец».
3. Синий спиннер: «Идёт распознавание, подождите 1–2 минуты».

Распознавание «не завершается»; UI противоречит сам себе.

### API / prod traceback (verified, himweb, `plan_zavod-backend-1`)

1. GigaChat OCR succeeds (`[OCR] ✅`, 15 или 2 строки).
2. `POST /api/v1/commercial/drafts` → **500** `Внутренняя ошибка сервера`.
3. Traceback:

```
create_commercial_draft
  → workflow.create_draft
  → product_draft_handler.create
  → _preview_piles  (app/services/product_draft_config.py)
  → CommercialPileService.generate_preview
  → lookup_pile_price
  → get_pile_price
  → init_pile_prices_schema
  → sqlite3.connect(db_path)
sqlite3.OperationalError: unable to open database file
```

4. Факты контейнера:
   - `PB_DB_PATH=/data/pb.db` существует и используется как `PRICE_DB_PATH`.
   - Pile preview: `from core.commercial_offer_xlsx import DB_PATH` → **`/app/pb.db` — файла нет**.
   - Локально ок: в корне репо есть `pb.db`.

### Error swallowing (must call out, not the fix)

`create_commercial_draft` ловит любой `Exception` и через `_raise_draft_http` → `raise_unexpected_server_error` отдаёт **500 + `MSG_INTERNAL`**. `sqlite3.OperationalError` не `PlateParseError` / `ValueError` / AI-provider error, поэтому клиент **не видит** «не удалось открыть прайс». Первый кадр OCR выглядит как «сломался распознаватель», хотя OCR уже успешен. Менять этот маппинг в данном тикете **не обязательно**, если путь к БД исправлен; не маскировать 500 отдельным UX-тикетом вместо фикса пути.

---

## Root cause

Два разных резолвера `pb.db`:

| Источник | Как резолвится | Прод (Docker) |
|----------|----------------|---------------|
| `core.project_paths.PRICE_DB_PATH` | `PRICE_DB_PATH` \|\| `PB_DB_PATH` \|\| `BASE_DIR/pb.db` | `/data/pb.db` |
| `settings.pb_db_path` / `core.db_config.PB_DB_PATH` | env `PB_DB_PATH`, иначе `PROJECT_ROOT/pb.db` | `/data/pb.db` |
| `core.commercial_offer_xlsx.DB_PATH` | **hardcoded** `os.path.join(PROJECT_ROOT, "pb.db")` | **`/app/pb.db` (нет файла)** |
| `core.commercial_offer.DB_PATH` | тот же hardcoded | `/app/pb.db` |
| `core.price_db.DEFAULT_DB` | тот же hardcoded | `/app/pb.db` |

`docker-compose.yml` / `docker-compose.split.yml` задают `PB_DB_PATH: /data/pb.db`. `docker/entrypoint.sh` сидит БД **только** в `$PB_DB_PATH`, не в `/app/pb.db`.

Цепочка свай:

```
_preview_piles(..., db_path=str(DB_PATH))   # /app/pb.db
  CommercialPileService.generate_preview
    lookup_pile_price(..., db_path=)
      get_pile_price → init_pile_prices_schema → sqlite3.connect
```

`init_*_schema` делает `CREATE TABLE IF NOT EXISTS` (нужна возможность создать файл/WAL в каталоге). Каталог `/app` в контейнере не содержит `pb.db` и не является томом прайса → `unable to open database file`.

Почему плиты не стреляют тем же 500 на OCR-create: `_preview_plates` идёт в `CommercialService.generate_preview` → XLSX/procurement (`PRICE_XLSX_PATH`). SQLite через `DB_PATH` там побочный (`unpriced` / `invalid_width`); `lookup_plate_price` ловит generic `Exception` и превращает в `PriceNotFoundError`. Сваи (и соседи) на **каждую** распарсенную строку зовут `init_*_prices_schema(db_path)`.

---

## Affected code paths

### Must-fix (один константный баг, несколько импортёров)

| Файл | Что |
|------|-----|
| `core/commercial_offer_xlsx.py` | `DB_PATH = os.path.join(PROJECT_ROOT, "pb.db")` — источник для preview/calc/xlsx |
| `core/commercial_offer.py` | дубль `DB_PATH` для PDF / `lookup_*` |
| `core/price_db.py` | `DEFAULT_DB` — default у `get_pile_price` / sibling `*_price_db.py` |

### Consumers of `commercial_offer_xlsx.DB_PATH` (починятся сами, если константа станет `str(PRICE_DB_PATH)`)

| Файл | Использование |
|------|----------------|
| `app/services/product_draft_config.py` | `_preview_piles`, `_preview_marches`, `_preview_steps`, `_preview_bridge_piles`, `_preview_fbs` |
| `app/services/commercial_calculation_service.py` | `ensure_order_priced` / unpriced |
| `app/services/commercial_export_service.py` | export pricing |
| `app/services/commercial_service.py` | unpriced / invalid-width plates (тот же wrong path, мягче из-за swallow) |
| `app/services/commercial_workflow_service.py` | re-export для monkeypatch тестов |

### Sibling lookups (тот же `db_path`, тот же `init_*_schema`)

- `core/pile_price_db.py` — `get_pile_price`
- `core/bridge_pile_price_db.py` — `get_bridge_pile_price`, `list_available_grades`
- `core/fbs_price_db.py` — `get_fbs_price`
- `core/march_price_db.py` — `get_march_price`
- `core/step_price_db.py` — `get_step_price`

### HTTP surface (не менять контракт, только перестанет 500)

- `POST /api/v1/commercial/drafts` (`create_commercial_draft`) — прод-репро
- `PATCH .../piles|bridge_piles|fbs|marches|steps` — тот же preview path
- calculate / generate PDF+XLSX — тот же `DB_PATH` на более позднем шаге

`core/kp_persistence_service.py` уже берёт `PB_DB_PATH` из `db_config` — не трогать.

---

## Smallest correct fix

**Сделать коммерческий `DB_PATH` тем же объектом, что `PRICE_DB_PATH`.**

В `core/commercial_offer_xlsx.py` и `core/commercial_offer.py` заменить hardcoded join на существующий резолвер (модуль уже импортирует `core.project_paths` для логотипа):

```python
from core.project_paths import PRICE_DB_PATH

DB_PATH = str(PRICE_DB_PATH)
```

В `core/price_db.py` выровнять default, чтобы вызовы без `db_path=` не откатывались на `/app/pb.db`:

```python
from core.project_paths import PRICE_DB_PATH

DEFAULT_DB = str(PRICE_DB_PATH)
```

Не вводить `get_pile_db_path()`, не дублировать чтение env, не подставлять `settings.pb_db_path` отдельно от `PRICE_DB_PATH` (в Docker они совпадают через `PB_DB_PATH`; `PRICE_DB_PATH` — тот резолвер, который уже используют плиты/ILP/procurement).

`product_draft_config._preview_*` можно не трогать: они уже передают `str(DB_PATH)`.

Тесты, которые `monkeypatch.setattr(commercial_offer_xlsx, "DB_PATH", ...)` (pile/fbs/march/step/bridge flows), остаются валидными.

Импорт-тайм снимок — как у нынешнего `PRICE_DB_PATH` («immutable после импорта»). В контейнере env задан до старта процесса. Не делать runtime-функцию без нужды.

---

## Tech Stack

Без изменений: Python 3, FastAPI, Pydantic Settings, SQLite `pb.db`, pytest. Env как сейчас: `PB_DB_PATH`, опционально `PRICE_DB_PATH`.

---

## Commands

```bash
# Регрессия пути прайса + сваи (после реализации)
pytest tests/test_commercial_price_db_path.py tests/test_commercial_pile_flow.py tests/test_commercial_pile_pricing.py -q

# Соседи, тот же DB_PATH
pytest tests/test_commercial_bridge_pile_flow.py tests/test_commercial_fbs_flow.py tests/test_commercial_march_flow.py tests/test_commercial_step_flow.py -q

# Шире по коммерции, если тронули константу
pytest tests/ -q -k "commercial_pile or commercial_bridge or commercial_fbs or commercial_march or commercial_step or price_db_path"

# Не гонять OCR / GigaChat
# Не деплоить, не копировать pb.db в образ как «фикс»
```

---

## Project Structure

```
core/
  project_paths.py          # PRICE_DB_PATH ← канон (уже есть)
  db_config.py              # PB_DB_PATH = settings.pb_db_path
  config/settings.py        # pb_db_path из env PB_DB_PATH
  commercial_offer_xlsx.py  # DB_PATH — выровнять
  commercial_offer.py       # DB_PATH — выровнять
  price_db.py               # DEFAULT_DB — выровнять
  pile_price_db.py          # get_pile_price / init_pile_prices_schema
  bridge_pile_price_db.py
  fbs_price_db.py
  march_price_db.py
  step_price_db.py
app/services/
  product_draft_config.py   # _preview_* передают str(DB_PATH)
  product_draft_handler.py  # create → generate_preview
  commercial_pile_service.py
app/api/v1/endpoints/commercial.py  # POST /drafts → MSG_INTERNAL
app/core/http_errors.py     # MSG_INTERNAL (не цель фикса)
docker-compose.yml          # PB_DB_PATH=/data/pb.db
docker/entrypoint.sh        # сид в $PB_DB_PATH, не в /app/pb.db
tests/                      # новый регресс + существующие flow
ai_docs/specs/              # эта спека
```

---

## Code Style

Один резолвер, строка для sqlite:

```python
from core.project_paths import PRICE_DB_PATH

DB_PATH = str(PRICE_DB_PATH)
```

Не:

```python
DB_PATH = os.path.join(PROJECT_ROOT, "pb.db")
# и не:
os.environ.get("PB_DB_PATH") or os.path.join(PROJECT_ROOT, "pb.db")  # второй парсер env
```

Не глотать `OperationalError` в `get_pile_price` как «цену не нашли» — это спрячет будущие поломки тома. Плитный swallow в `lookup_plate_price` не копировать на сваи.

---

## Testing Strategy

Framework: pytest, `tests/`. Новый файл предпочтителен: `tests/test_commercial_price_db_path.py`.

Существующие `test_commercial_pile_flow.py` и аналоги **не ловят этот баг**: они `monkeypatch` и `commercial_offer.DB_PATH`, и `commercial_offer_xlsx.DB_PATH` на tmp, поэтому hardcoded `/app/pb.db` никогда не проявляется.

### Tests to add

1. **Import-time alignment.** При `PB_DB_PATH` (и/или `PRICE_DB_PATH`) на tmp-файл, **до** импорта/после явного присвоения `project_paths.PRICE_DB_PATH` как в `test_commercial_draft_append.py`:  
   `Path(commercial_offer_xlsx.DB_PATH) == Path(PRICE_DB_PATH)`  
   и то же для `commercial_offer.DB_PATH`, `price_db.DEFAULT_DB`.  
   Не равны `PROJECT_ROOT / "pb.db"`, если env указывает в другое место.

2. **Production mismatch regression (главный).**  
   - tmp `data/pb.db` с импортированным `pile_prices` (как в `test_commercial_pile_pricing.py`).  
   - **Нет** файла по `PROJECT_ROOT/pb.db` (не создавать; не копировать).  
   - Выставить `PRICE_DB_PATH` / `PB_DB_PATH` на tmp; выровнять module bindings (`project_paths.PRICE_DB_PATH`, затем `DB_PATH = str(PRICE_DB_PATH)` — так же, как должен работать фикс).  
   - `CommercialPileService.generate_preview("С120.35-12 2", db_path=str(commercial_offer_xlsx.DB_PATH))`  
   - **Не** `pytest.raises(sqlite3.OperationalError)`.  
   - Строка с `unit_price` из tmp БД.

3. **Sibling smoke (parameterized, один тест).** Для `piles` + хотя бы одного соседа с `init_*_schema` на lookup (`bridge_piles` или `fbs`): preview с `db_path=str(DB_PATH)` при отсутствии `PROJECT_ROOT/pb.db` не падает на connect. Достаточно пустой/минимальной таблицы, цель — путь, не полнота прайса.

4. **API-level (желательно).** `POST /api/v1/commercial/drafts` `product_type=piles`, text известной марки, **без** отдельного monkeypatch `DB_PATH` мимо `PRICE_DB_PATH`. Ожидание: не 500 `MSG_INTERNAL` из-за sqlite open. Можно опереться на фикстуры `test_commercial_pile_flow.py`, убрав раздельный setattr `DB_PATH`.

Не требуется: e2e GigaChat, браузер, загрузка `input-piles-table.png` в CI.

---

## Boundaries

- **Always:** править путь через существующий `PRICE_DB_PATH`; добавить регресс, который падает на текущем hardcoded `PROJECT_ROOT/pb.db`; прогнать pile + sibling flow тесты; не коммитить живые `*.db` / секреты.
- **Ask first:** менять `lookup_plate_price` swallow; менять `MSG_INTERNAL` / клиентский текст 500; трогать OCR rate limits, GigaChat, фронт спиннера; менять Docker volume / entrypoint seed policy.
- **Never:** копировать `pb.db` в `/app` как «решение»; править промпты OCR / `ocr_gpt`; менять GigaChat credentials/model; «фиксить» залипший спиннер отдельно, игнорируя sqlite; вводить второй env только для свай; коммитить без просьбы; деплоить из этой спеки.

### Out of scope

- Копирование / bind-mount `pb.db` → `/app/pb.db`.
- Любые изменения OCR, GigaChat, verify, prompts, `OCR_PROVIDER`.
- Frontend: противоречие «ошибка + идёт распознавание» (симптом 500 на первом кадре; после 200 create должно уйти само).
- Замена `MSG_INTERNAL` на детальный sqlite message (можно follow-up).
- Рефактор `init_*_schema` на каждый lookup, WAL, схема `pile_prices`.
- Выравнивание всех остальных hardcoded `pb.db` в скриптах/`kp_db_nomenclature._PB_DB_PATH`, если они не на пути commercial preview (отдельный долг, не этот 500).
- Пересчёт исторических КП.

---

## Success Criteria

- [ ] `DB_PATH` в `commercial_offer_xlsx.py` и `commercial_offer.py` и `DEFAULT_DB` в `price_db.py` берутся из `PRICE_DB_PATH`, не из `os.path.join(PROJECT_ROOT, "pb.db")`.
- [ ] При `PB_DB_PATH=/data/pb.db` и отсутствии `/app/pb.db` preview свай открывает `/data/pb.db`.
- [ ] `POST /api/v1/commercial/drafts` для `product_type=piles` после успешного OCR (и на чистом тексте) не отдаёт 500 из-за `unable to open database file`.
- [ ] Те же preview-хелперы для `bridge_piles`, `fbs`, `marches`, `steps` используют выровненный путь.
- [ ] Новый pytest из раздела Testing Strategy зелёный; существующие pile/sibling flow зелёные.
- [ ] Образ/entrypoint не начинают требовать `/app/pb.db`.
- [ ] OCR/GigaChat/UI-спиннер код не изменены.

---

## Delta vs bash report

UI-пакет описывает **симптом**, не sqlite.

| | Bash report (`REPRO.md`) | Verified prod (предпочитать для root cause) |
|--|--------------------------|---------------------------------------------|
| Среда | zavodstart.ru, admin, 2026-09-14 | himweb, `plan_zavod-backend-1` |
| Шаги | логин → сваи → фото → распознать | то же пользовательское действие |
| OCR | «распознавание не завершается» | `[OCR] ✅`, 15 или 2 строки — **успех** |
| Сбой | красный `MSG_INTERNAL` + оранжевый + спиннер | `POST /drafts` 500, `OperationalError` на `/app/pb.db` |
| Ожидание в отчёте | успех **или** корректная ошибка без залипшего спиннера | успех за счёт правильного `pb.db`; не «улучшить» ошибку OCR |
| Root cause | не указан | hardcoded `DB_PATH` ≠ `PB_DB_PATH` |
| Соседи / плиты | не указаны | плиты через XLSX + swallow; соседи — тот же `DB_PATH` |

Спека **не** копирует пароль из `REPRO.md`. Скриншоты отчёта подтверждают текст `MSG_INTERNAL` и залипший статус; они не заменяют traceback.

---

## Open Questions

Нет блокирующих. Единственное предпочтение на review: подтвердить `PRICE_DB_PATH` как единственный резолвер (а не отдельно `settings.pb_db_path` в `_preview_*` без правки `DB_PATH` у calculate/export).

Follow-up (не этот тикет): логировать `db_path` при sqlite open failure; не отдавать путь клиенту.

---

## Proposed implementation tasks (после approve спеки; не делать в SPECIFY)

- [ ] **PILE-001:** Выровнять `DB_PATH` / `DEFAULT_DB` на `PRICE_DB_PATH`
  - Acceptance: нет hardcoded `PROJECT_ROOT/pb.db` в трёх модулях выше; Docker-path совпадает с плитами
  - Verify: `python -c` в контейнере или unit на env; grep
  - Files: `core/commercial_offer_xlsx.py`, `core/commercial_offer.py`, `core/price_db.py`
- [ ] **PILE-002:** Регресс «есть `/data/pb.db`, нет `/app/pb.db`»
  - Acceptance: тесты из Testing Strategy зелёные без GigaChat
  - Verify: команды из Commands
  - Files: `tests/test_commercial_price_db_path.py` (+ точечно flow, если нужно убрать ложный monkeypatch)
