# Plan: Карточка балкона «Инд изд» (срез s1)

**Created:** 2026-12-22 15:37
**Orchestration:** orch-2026-12-22-15-37-balcony-s1
**Status:** 🔄 In Progress (код s1 написан; BAL-014 не закрыт: полный pytest/frontend/build красные из‑за чужих поломок, m2 на комплектах не гонялся)
**Spec:** [`ai_docs/specs/kartochka-balkona-ind-izd.md`](../../specs/kartochka-balkona-ind-izd.md)
**Idea:** [`ai_docs/ideas/kartochka-balkona-ind-izd.md`](../../ideas/kartochka-balkona-ind-izd.md)
**Goal:** Карточка балкона в текущем приложении: менеджер создаёт черновик и кладёт PDF, admin заполняет входные поля шаблона, статусы `draft` / `on_review` / `confirmed`, одна текущая версия, выгрузка копирует шаблон 04.08.2026 и пишет только входные ячейки.
**Total Tasks:** 13
**Priority:** High
**Slice:** s1 only

План подтверждён 2026-12-22. Реализация s1 начата.

## BAL-010

Проверка 2026-12-22: задачи **BAL-010 нет** ни в этом плане, ни в `tasks.json` оркестрации, ни в спеке. Нумерация идёт BAL-009 → BAL-011. Это пропуск номера при составлении плана, а не потерянная задача. Восстанавливать BAL-010 и выдумывать содержание не нужно. В срезе s1 по-прежнему 13 задач.

## Overview

Новый контур рядом с мастером КП. Мастер `/new`, архив `/archive`, типы изделий, OCR, `KP_offers`, `pb.db` и прайсы плит не расширяются. Цена на s1 живёт в формулах официальной книги. Приложение цену не считает и на экране не показывает. Успех m2: на 5–6 комплектах скачанный Excel после пересчёта даёт ту же цену марки (`qty > 0`) и ту же `C67`, что ручное заполнение того же шаблона, допуск 0,01 руб.

Пилот заполняет состав роль `admin`. Роли инженера нет. `manager` создаёт карточку, кладёт PDF только в `draft`, правит `amo_deal_id` только в `draft`, смотрит список и скачивает Excel. Остальные роли получают 403.

## Confirmed decisions (из спеки)

| # | Решение |
|---|---------|
| D1–D18 | Как в спеке: ручной ввод, Excel считает цену, одна версия, PDF обязателен для confirm, `qty >= 0`, `SUM(qty) >= 1` для review/confirm/export, PDF менеджера только в `draft`, `amo_deal_id` без API amoCRM, цена закладной — число или пусто, формулу `E{row}` не затирать |
| Потолок | 50 марок; 51-я → 422 |
| Шаблон | Только книга 04.08.2026; листы двух видов бетона не заполняются |
| Изоляция | `frontend/src/features/commercial-offer/**`, `app/api/v1/endpoints/commercial.py`, `core/ocr/**`, `core/commercial_offer*.py` не трогать |

Открытых блокирующих вопросов нет.

## Facts from codebase (planning inspect, 2026-12-22)

- Роутера `/api/v1/balcony-cards` нет. Регистрация — `app/api/v1/router.py`. Роли: `REQUIRE_ADMIN_OR_MANAGER` в `app/dependencies/auth.py`. CSRF уже стоит в `app/main.py`; тесты — `CsrfAwareTestClient`.
- Схема `plita.db`: `core/kp_db_schema.py` → `_init_schema_impl`, рядом с `_init_delivery_schedule_schema`. Старт приложения вызывает `ensure_schema`. FK включены в `core.kp_db_common._connect`.
- Загрузка: `read_upload_file_capped` и сигнатура `%PDF` в `app/services/commercial_upload_validation.py`. `require_magic_image_or_pdf` принимает JPEG/PNG — для карточки нужна отдельная PDF-only проверка. OCR-лимит и `prepare_commercial_ocr_upload` не вызывать.
- Образец книги: `core/specification_xlsx.py` грузит `templates/specification.xlsx`, пишет значения, формулы бланка оставляет. Сейчас в `templates/` нет книги инд. изделий.
- Исходник шаблона лежит в `банк знаний/` (каталог в `.gitignore` и `.dockerignore`). Размер ~378 КБ. Листы совпадают со спекой. Входные ячейки карты на листе `1 вид бетона` не содержат формул. `E85:E100` пустые. `H124` = формула. `G5:H5`, `I5:J5` … объединены: имя писать в левую ячейку пары.
- В текущем файле шаблона на листе `КП 1 вид бетона` остались `A9` = `№ 1190 от 28.10.2025` и `A12` = клиент прошлого заполнения. Копия в `templates/` должна быть без клиентских данных. `A9` на s1 не выдумывать: очистить номер КП, не подставлять новый.
- Кроме `A9` и `A12` на листе КП, копия в `templates/` очищает чужие марки и закладные: диапазон колонок `G..DF` на листе `1 вид бетона` и блок `B85:E100`. Таблицу рецептов бетона справа `FM16:FP84` **не очищать**: если её стереть, плотность и цена бетона обнуляются.
- 50-я марка занимает колонки `DA`/`DB` (спека указывает `FI`/`FJ` как 80-ю пару листа; потолок s1 — 50).
- PDF договоров уже лежат в `.app_data/supply-contract-scans/`; черновики КП — `.app_data/drafts/`. `.dockerignore` не копирует `.app_data/` и `банк знаний/` в образ. Шаблон обязан попасть в `templates/`, иначе Docker-сборка выгрузку не найдёт.
- UI: `AppRouter.tsx` + `RequireRole`, `ROUTE_ACCESS` в `roleRoutes.ts`. Неизвестный путь `canAccessRoute` сейчас пропускает; для `/balcony-cards/:id` нужна явная проверка префикса. Скачивание файлов — `httpClient.download` / `saveBlobAs`. Вход в балконы — карточка на `ProductTypePicker` экрана `/new`, без отдельной вкладки в `AppHeader.tsx`.
- Страницы живут в `frontend/src/pages/`, фичи — в `frontend/src/features/<name>/`. Общие кнопки: `Button`, `Card`, `Field`, `Alert`.

## Architecture Decisions

- **A1. Отдельный контур.** Новые таблицы, роутер, сервис, репозиторий, фича UI. Мастер КП не получает тип `ind_izd`. Строка `KP_offers` не создаётся.
- **A2. Слои.** Роутер тонкий → `balcony_card_service` → `balcony_card_repository` / диск. Сборка xlsx в `core/balcony_card_xlsx.py` без импорта `app.*`.
- **A3. Схема аддитивная.** `_init_balcony_card_schema` внутри `_init_schema_impl` до `conn.commit()`. `KP_offers` / `kp_plates` не меняются.
- **A4. Шаблон в репозитории.** `templates/ind_izd_calc_2026-08-04.xlsx` — очищенная копия. Живые комплекты и `банк знаний/` не коммитятся.
- **A5. PDF на диске.** `.app_data/balcony-cards/{card_id}/drawing.pdf`. В БД относительный путь и исходное имя. Каталог в `.gitignore`. Перед записью путь резолвить и проверять, что он остаётся внутри каталога карточки.
- **A6. PDF-only.** Лимит `COMMERCIAL_UPLOAD_MAX_BYTES`, чтение `read_upload_file_capped`, отказ если нет `%PDF`. JPEG/PNG/DWG/пустой файл → 400. Больше лимита → 413.
- **A7. Одна текущая версия.** `PATCH` admin заменяет состав целиком. Правка состава или PDF admin на `confirmed` (и PDF admin на `on_review`) возвращает `draft`.
- **A8. Excel.** Копия шаблона, запись только входных ячеек. Перед записью ячейка не должна начинаться с `=`. Если `E{row}` уже формула — не затирать. Пустая цена закладной — ячейку `E` не трогать. Пустая сталь пишется как 0. Имя файла из `title`, без путей и `..`. `Content-Disposition: filename*=UTF-8''...` как у архивных документов с кириллицей.
- **A9. Цена закладной и расходники.** Закладные 85–100 общие на карточку (`balcony_card_embed`). Расходники `G103/G104/G105/G108/G109` хранятся на марке в `balcony_card_qty`.
- **A10. Список.** Все карточки видны `admin` и `manager`. Фильтр `amo_deal_id` — точное совпадение после `strip`. Пустой query фильтр не включает. Уникальность номера сделки на s1 не требуется.
- **A11. UI ролей.** Карточка «Балконы» на экране выбора изделий и маршруты `/balcony-cards` только `admin`/`manager`. Отдельной вкладки в шапке нет. Выбор карточки открывает список карточек балкона, не мастер КП. Скрытие входа — UX; 403 даёт сервер. Менеджер видит состав read-only. Сумма стали считается на клиенте по строкам 13–22, 24–35, 37–47, 49–50; сохранение из‑за расхождения с чертежом не блокируется.
- **A12. Имена HTTP.** Префикс `/api/v1/balcony-cards`, методы как в спеке. Контракт поведения спеки не менять.

## Out of scope (s1)

OCR, Yandex, автонарезка A3, формулы цены в коде, цена на экране, другие изделия, агент, API amoCRM, DWG, роль расчётчика, история версий, лист «2 вида бетона», связь с `KP_offers`, запись поля «Расчет».

## Implementation order

| Phase | Focus | Tasks |
|-------|--------|-------|
| 0 | Шаблон и схема | BAL-001, BAL-002 |
| 1 | Создание и список | BAL-003, BAL-004, BAL-011 |
| 2 | PDF | BAL-005 |
| 3 | Состав и статусы | BAL-006, BAL-007 |
| 4 | Excel | BAL-008, BAL-009 |
| 5 | Карточка UI | BAL-012, BAL-013 |
| 6 | Регрессия изоляции | BAL-014 |

Первый исполнимый срез после «да» на план: **BAL-001 ∥ BAL-002**, затем цепочка создания карточки. Полный s1 закрывается после BAL-014. Ручная приёмка m2 на комплектах МКД11, Берг, Ярпрофит, ЯСЗ, Стройтех идёт после кода и в git фикстурами не кладётся.

## Dependencies Graph

```
BAL-001 (шаблон) ──────────────────────────────► BAL-008 (xlsx core) ──► BAL-009 (xlsx HTTP)
                                                      ▲
BAL-002 (схема) ──► BAL-003 (сервис карточки) ──► BAL-004 (HTTP create/list/get)
                         │                              │
                         ├──────────────► BAL-005 (PDF) ┤
                         │                              │
                         └──────────────► BAL-006 (состав PATCH)
                                              │
                                              ▼
                                         BAL-007 (статусы) ──► BAL-009
BAL-004 ──► BAL-011 (UI список)
BAL-005 + BAL-007 + BAL-009 + BAL-011 ──► BAL-012 (UI карточка)
BAL-006 + BAL-012 ──► BAL-013 (форма admin + сумма стали)
BAL-009 + BAL-013 ──► BAL-014 (регрессия КП)
```

Параллельно безопасно: BAL-001 с BAL-002; BAL-008 с BAL-003…BAL-007 (разные файлы); BAL-011 с серверными BAL-005…BAL-009. BAL-005 и BAL-006 оба трогают сервис, роутер и тесты карточки — их вести последовательно.

## Tasks Overview

1. **BAL-001** Шаблон 04.08.2026 в `templates/` `(spike)` — dependsOn: []
2. **BAL-002** Таблицы карточки в `plita.db` `(arch)` — dependsOn: []
3. **BAL-003** Создание, список, чтение, фильтр `amo_deal_id` `(feat-be)` — dependsOn: [BAL-002]
4. **BAL-004** HTTP create/list/get и роли `(api)` — dependsOn: [BAL-003]
5. **BAL-005** PDF: диск, права, скачивание `(api)` — dependsOn: [BAL-003, BAL-004]
6. **BAL-006** Сохранение состава и правки `amo_deal_id` `(feat-be)` — dependsOn: [BAL-003, BAL-004]
7. **BAL-007** Статусы и откат в `draft` `(feat-be)` — dependsOn: [BAL-005, BAL-006]
8. **BAL-008** Заполнение входных ячеек шаблона `(feat-be)` — dependsOn: [BAL-001]
9. **BAL-009** HTTP выгрузки Excel `(api)` — dependsOn: [BAL-007, BAL-008]
10. **BAL-011** UI: карточка на выборе изделий, маршруты, список, создание `(feat-fe)` — dependsOn: [BAL-004]
11. **BAL-012** UI карточки: статусы, PDF, Excel `(ui)` — dependsOn: [BAL-005, BAL-007, BAL-009, BAL-011]
12. **BAL-013** UI формы состава и сумма стали `(ui)` — dependsOn: [BAL-006, BAL-012]
13. **BAL-014** Регрессия мастера КП и архива `(chore)` — dependsOn: [BAL-009, BAL-013]

## Task List

### Phase 0: Foundation

## Task BAL-001: Положить очищенный шаблон 04.08.2026

**Type:** spike
**Priority:** Critical
**Complexity:** Moderate
**dependsOn:** []
**pipeline:** ["explore", "worker", "test-runner"]
**securitySensitive:** false
**needsExplore:** true
**needsArchitectureReview:** false
**parallelSafe:** true

**Description:** Скопировать официальную книгу в репозиторий без клиентских данных и зафиксировать карту входных ячеек автотестом T16. Код заполнения ещё не пишется.

**Acceptance criteria:**
- [ ] Файл `templates/ind_izd_calc_2026-08-04.xlsx` открывается openpyxl; листы `Цены`, `Вес 1 шт`, `1 вид бетона`, `КП 1 вид бетона`, `2 вида бетона`, `КП 2 вида бетона` на месте
- [ ] На копии нет клиентского имени в `'КП 1 вид бетона'!A12` и нет чужого номера КП в `A9`; `A9` не заполняется выдуманным номером
- [ ] В копии очищены чужие марки и закладные в `G..DF` и `B85:E100`; рецепты `FM16:FP84` сохранены (не очищать: иначе плотность и цена бетона станут нулём)
- [ ] Тест T16: ни одна входная ячейка карты s1 не начинается с `=`; `E85:E100` пустые; `G5:H5` объединены
- [ ] `банк знаний/` и живые расчёты комплектов в git не попадают
- [ ] `.dockerignore` по-прежнему пускает `templates/` в образ

**Verification:**
- [ ] `pytest tests/test_balcony_card_xlsx.py -q` (пока только T16 / наличие файла)
- [ ] Файл шаблона не содержит персональных данных комплекта

**Files likely touched:**
- `templates/ind_izd_calc_2026-08-04.xlsx` (новый)
- `tests/test_balcony_card_xlsx.py` (новый, карта)
- `core/balcony_card_xlsx.py` (только константы карты, без записи книги — либо карта живёт в тесте до BAL-008)

**Estimated scope:** Small

---

## Task BAL-002: Аддитивная схема карточки

**Type:** arch
**Priority:** Critical
**Complexity:** Moderate
**dependsOn:** []
**pipeline:** ["explore", "senior-reviewer", "worker", "test-writer", "test-runner", "reviewer", "senior-reviewer"]
**securitySensitive:** true
**needsExplore:** true
**needsArchitectureReview:** true
**parallelSafe:** true

**Description:** Добавить таблицы спеки в `plita.db` тем же способом, что график поставки. Существующие таблицы КП не менять.

**Acceptance criteria:**
- [ ] После `ensure_schema` есть `balcony_card`, `balcony_card_item`, `balcony_card_qty`, `balcony_card_embed` с полями спеки
- [ ] `CHECK (qty >= 0)`, `CHECK (concrete_m3 > 0)`, `UNIQUE (card_id, sort_order)`, каскад от карточки
- [ ] Повторный `ensure_schema` / `_init_schema_impl` не падает
- [ ] `KP_offers` и `kp_plates` без новых колонок
- [ ] `.gitignore` содержит `.app_data/balcony-cards/`
- [ ] Индекс списка по `amo_deal_id` и `updated_at` допустим, уникальность `amo_deal_id` не вводится

**Verification:**
- [ ] `pytest tests/test_balcony_card_schema.py -q`
- [ ] Существующий `tests/test_delivery_schedule_schema.py` зелёный

**Files likely touched:**
- `core/kp_db_schema.py`
- `.gitignore`
- `tests/test_balcony_card_schema.py`

**Estimated scope:** Small

---

### Checkpoint: Foundation
- [ ] Шаблон в `templates/` без клиентских данных
- [ ] Схема поднимается на пустой БД и на повторном init
- [ ] Мастер КП ещё не менялся

---

### Phase 1: Create and list

## Task BAL-003: Сервис создания, списка и чтения

**Type:** feat-be
**Priority:** High
**Complexity:** Moderate
**dependsOn:** [BAL-002]
**securitySensitive:** false
**needsExplore:** true
**parallelSafe:** false

**Description:** Репозиторий и сервис: создать черновик, отдать список и карточку, фильтр по `amo_deal_id`. Состав на этом шаге пустой.

**Acceptance criteria:**
- [ ] `POST`-смысл: непустое `title` после `strip`, статус `draft`, `created_by` = текущий пользователь
- [ ] Пустой `title` — ошибка валидации
- [ ] `amo_deal_id` после `strip` либо пустой/`NULL`, либо непустая строка
- [ ] Список отдаёт id, title, customer, amo_deal_id, status, updated_at, признак PDF
- [ ] Фильтр `amo_deal_id` — точное совпадение после `strip`; пустой query не фильтрует (T19 на уровне сервиса)
- [ ] Нет карточки — not found
- [ ] Удаление карточки не реализуется

**Verification:**
- [ ] `pytest tests/test_balcony_card_service.py -q`

**Files likely touched:**
- `app/repositories/balcony_card_repository.py`
- `app/services/balcony_card_service.py`
- `app/schemas/balcony_card.py`
- `tests/test_balcony_card_service.py`

**Estimated scope:** Medium

---

## Task BAL-004: HTTP create/list/get и роли

**Type:** api
**Priority:** High
**Complexity:** Moderate
**dependsOn:** [BAL-003]
**securitySensitive:** true
**needsExplore:** true
**parallelSafe:** false

**Description:** Тонкий роутер `/api/v1/balcony-cards` для списка, создания и чтения. Сервер проверяет роль сам.

**Acceptance criteria:**
- [ ] Роутер включён в `app/api/v1/router.py`
- [ ] Фабрика сервиса в `app/dependencies/services.py`
- [ ] `admin` и `manager` проходят; `production` на список → 403 (T10); без сессии → 401
- [ ] Контракт ошибок спеки: 404 нет карточки
- [ ] CSRF на POST как у остальных mutating API
- [ ] Мастер `/commercial` не меняется

**Verification:**
- [ ] `pytest tests/test_balcony_card_endpoints.py -q` (T10, T19, создание manager)

**Files likely touched:**
- `app/api/v1/endpoints/balcony_card.py`
- `app/api/v1/router.py`
- `app/dependencies/services.py`
- `tests/test_balcony_card_endpoints.py`

**Estimated scope:** Medium

---

## Task BAL-011: UI списка и создания

**Type:** feat-fe
**Priority:** High
**Complexity:** Moderate
**dependsOn:** [BAL-004]
**securitySensitive:** false
**needsExplore:** true
**parallelSafe:** true

**Description:** Раздел «Балконы» для `admin` и `manager`: вход карточкой на экране выбора изделий конструктора, список, фильтр по номеру сделки, форма создания. Карточка состава — позже.

**Acceptance criteria:**
- [ ] Карточка «Балконы» на сетке `/new` видна `admin` и `manager`; отдельной вкладки в шапке нет. Production/logistics/accountant/economist раздел не открывают (R27)
- [ ] Выбор «Балконы» ведёт на `/balcony-cards`, не в мастер КП и не в `KP_offers`. В дополнении уже собранного КП карточка не показывается
- [ ] Маршруты `/balcony-cards` и `/balcony-cards/:id` закрыты `RequireRole` для `admin`/`manager`
- [ ] `ROUTE_ACCESS` и `canAccessRoute` учитывают префикс `/balcony-cards`, иначе `/balcony-cards/1` останется «неизвестным путём»
- [ ] Создание: title обязателен, клиент / комментарий / `amo_deal_id` необязательны
- [ ] Список показывает статус, дату, признак PDF, фильтр `amo_deal_id` (R1, R32)
- [ ] Типы КП в `commercialOffer.ts` не меняются

**Verification:**
- [ ] `cd frontend && npm run test` по новым тестам списка/роутов
- [ ] `cd frontend && npm run typecheck`

**Files likely touched:**
- `frontend/src/app/router/AppRouter.tsx`
- `frontend/src/shared/lib/roleRoutes.ts`
- `frontend/src/shared/lib/roleRoutes.test.ts`
- `frontend/src/features/commercial-offer/components/ProductTypePicker.tsx`
- `frontend/src/pages/commercial-offer-create/CommercialOfferCreatePage.tsx`
- `frontend/src/pages/balcony-cards/BalconyCardListPage.tsx`
- `frontend/src/features/balcony-card/**`

**Estimated scope:** Medium (не больше ~5–6 файлов фичи + точечные правки роутера/меню)

---

### Checkpoint: Manager can create a draft
- [ ] Manager создаёт карточку и видит её в списке
- [ ] Production получает 403 на API и не открывает раздел
- [ ] «Балконы» выбираются с сетки изделий конструктора, без отдельной вкладки
- [ ] `/new` и `/archive` открываются как раньше

---

### Phase 2: PDF

## Task BAL-005: PDF чертежа

**Type:** api
**Priority:** High
**Complexity:** Moderate
**dependsOn:** [BAL-003, BAL-004]
**securitySensitive:** true
**needsExplore:** true
**parallelSafe:** false

**Description:** Загрузка, замена и скачивание PDF. OCR не вызывать. Права менеджера зависят от статуса.

**Acceptance criteria:**
- [ ] Принимается только `%PDF`; JPEG → 400 (T11); пустой файл → 400; сверх лимита → 413
- [ ] Файл пишется в `.app_data/balcony-cards/{card_id}/drawing.pdf`; в БД путь и исходное имя
- [ ] Повторная загрузка заменяет файл
- [ ] Manager кладёт и меняет PDF только в `draft`; на `on_review` и `confirmed` → 403, статус не меняется (T18)
- [ ] Admin может заменить PDF в любом статусе; если был `on_review` или `confirmed`, статус становится `draft`
- [ ] `GET` drawing отдаёт исходное имя и `application/pdf` (R9)
- [ ] `prepare_commercial_ocr_upload` и OCR-лимит не вызываются (R10)
- [ ] Имя файла клиента не используется как путь на диске

**Verification:**
- [ ] pytest T11, T18 и скачивание PDF
- [ ] security-auditor: upload, path traversal, role checks

**Files likely touched:**
- `app/services/balcony_card_service.py`
- `app/api/v1/endpoints/balcony_card.py`
- `app/services/commercial_upload_validation.py` (только если выделяется PDF-only helper без смены OCR-пути)
- `tests/test_balcony_card_endpoints.py`

**Estimated scope:** Medium

---

### Phase 3: Composition and statuses

## Task BAL-006: Сохранение состава

**Type:** feat-be
**Priority:** High
**Complexity:** Complex
**dependsOn:** [BAL-003, BAL-004]
**securitySensitive:** true
**needsExplore:** true
**parallelSafe:** false

**Description:** Admin сохраняет шапку бетона и полный текущий состав. Manager может править только `amo_deal_id` в `draft`.

**Acceptance criteria:**
- [ ] Admin `PATCH` пишет `concrete_class`, `concrete_label`, марки, кг по `template_row`, закладные 85–100, расходники
- [ ] Класс только из `15`, `20`, `22.5`, `25`, `30Р`, `30Г`, `40Г`; иное → 422 (R14)
- [ ] Марка: непустое имя, целый `qty >= 0`, `concrete_m3 > 0`; `qty = 0` сохраняется; `qty < 0` → 422 (T17)
- [ ] Числа стали/проката/закладных/расходников `>= 0`; пустое = 0
- [ ] Цена закладной — число `>= 0` или пусто (R17a)
- [ ] Больше 50 марок → 422 (R15)
- [ ] Manager `PATCH` состава → 403; `PATCH` только `amo_deal_id` в `draft` проходит; вне `draft` → 403 (T8)
- [ ] Сохранение состава после `confirmed` ставит `draft` (T13, R16)
- [ ] Черновик может содержать марки с нулевым количеством

**Verification:**
- [ ] pytest T8, T9, T13, T17

**Files likely touched:**
- `app/schemas/balcony_card.py`
- `app/services/balcony_card_service.py`
- `app/repositories/balcony_card_repository.py`
- `app/api/v1/endpoints/balcony_card.py`
- `tests/test_balcony_card_service.py`
- `tests/test_balcony_card_endpoints.py`

**Estimated scope:** Medium/Large — если выходит за одну сессию, резать на сервис и HTTP, не расширять контракт

---

## Task BAL-007: Статусы draft / on_review / confirmed

**Type:** feat-be
**Priority:** High
**Complexity:** Moderate
**dependsOn:** [BAL-005, BAL-006]
**securitySensitive:** true
**needsExplore:** true
**parallelSafe:** false

**Description:** Переходы статусов только admin, по таблице спеки. Confirm требует PDF и сумму количеств.

**Acceptance criteria:**
- [ ] Разрешены только переходы спеки; иной переход → 422 (R18)
- [ ] `draft` → `on_review` и `on_review` → `confirmed`: есть PDF и `SUM(qty) >= 1` (R19)
- [ ] `confirmed` без PDF → 422 (T12)
- [ ] `on_review` / `confirmed` при сумме количеств 0 → 422 (T17)
- [ ] Для `confirmed` у каждой марки непустое имя и бетон > 0; `qty` может быть 0
- [ ] Manager `POST /status` → 403 (R20)
- [ ] `on_review` → `draft` отдельной командой admin — возврат на доработку
- [ ] `confirmed` → `on_review` отдельной кнопкой не требуется

**Verification:**
- [ ] pytest T12, T17, T18 (статус после отказа PDF)

**Files likely touched:**
- `app/services/balcony_card_service.py`
- `app/api/v1/endpoints/balcony_card.py`
- `app/schemas/balcony_card.py`
- `tests/test_balcony_card_service.py`
- `tests/test_balcony_card_endpoints.py`

**Estimated scope:** Medium

---

### Checkpoint: Card lifecycle without Excel
- [ ] Manager создаёт карточку и кладёт PDF в draft
- [ ] Admin сохраняет состав, в том числе марку с qty 0
- [ ] Статусы ходят по графу; правка confirmed возвращает draft

---

### Phase 4: Excel export

## Task BAL-008: Заполнение входных ячеек шаблона

**Type:** feat-be
**Priority:** Critical
**Complexity:** Complex
**dependsOn:** [BAL-001]
**securitySensitive:** false
**needsExplore:** true
**needsArchitectureReview:** false
**parallelSafe:** true

**Description:** `core/balcony_card_xlsx.py` копирует шаблон и пишет только входы. Формулы, лист `Цены`, рецепты и расчётные ячейки не трогать. Можно делать параллельно с API карточки после BAL-001.

**Acceptance criteria:**
- [ ] Марка 1 пишет `G5`, `H4`, `G10`; `H124` остаётся формулой (T2)
- [ ] Числа ориентира БП-1-1 садятся в `G15/G25/G26/G27/G30/G10/H4` (T3)
- [ ] `G51`, `E10`, `FR13` остаются формулами (T4)
- [ ] `FM7` и `B10` пишутся с карточки; пустая подпись оставляет `Бетон В ` (T5)
- [ ] Вторая марка занимает `I5`/`J4`/`I10`, первая не затирается (T6)
- [ ] 50 марок проходят, 51 → ошибка (T7); 50-я пара колонок — `DA`/`DB`
- [ ] Имя марки пишется в левую ячейку объединения (`G5`, не `H5`)
- [ ] Если в тестовой книге `E85` формула, выгрузка её не затирает (T21)
- [ ] Пустая цена закладной не пишет `E{row}`
- [ ] `customer_name` пишется в `'КП 1 вид бетона'!A12` только если не пусто
- [ ] `amo_deal_id` в книгу не пишется; `A9` не выдумывается
- [ ] Модуль не импортирует `app.*`
- [ ] Цена в Python не считается (R25)

**Verification:**
- [ ] `pytest tests/test_balcony_card_xlsx.py -q` (T2–T7, T16, T21)
- [ ] Скачанная/собранная книга открывается openpyxl, лист `1 вид бетона` на месте

**Files likely touched:**
- `core/balcony_card_xlsx.py`
- `tests/test_balcony_card_xlsx.py`

**Estimated scope:** Medium

---

## Task BAL-009: HTTP выгрузки Excel

**Type:** api
**Priority:** High
**Complexity:** Moderate
**dependsOn:** [BAL-007, BAL-008]
**securitySensitive:** true
**needsExplore:** true
**parallelSafe:** false

**Description:** `GET /{id}/xlsx` собирает книгу текущей версии и отдаёт файл. Без марок или при `SUM(qty) < 1` — отказ.

**Acceptance criteria:**
- [ ] `admin` и `manager` скачивают xlsx при `SUM(qty) >= 1`
- [ ] Пустой состав или сумма количеств 0 → 422 (T1, R23)
- [ ] Марка с `qty = 0` пишется в книгу, если есть хотя бы одна марка с положительным количеством
- [ ] Ответ открывается openpyxl, лист `1 вид бетона` на месте (T14)
- [ ] Имя файла из `title`, без путей и `..` (R24); кириллица через `filename*=UTF-8''`
- [ ] Остальные роли → 403
- [ ] Цена в JSON не возвращается

**Verification:**
- [ ] pytest T1, T14
- [ ] Существующие тесты спецификации `tests/test_specification_xlsx.py` зелёные

**Files likely touched:**
- `app/services/balcony_card_service.py`
- `app/api/v1/endpoints/balcony_card.py`
- `tests/test_balcony_card_endpoints.py`
- `tests/test_balcony_card_service.py`

**Estimated scope:** Small

---

### Checkpoint: Excel bytes
- [ ] Выгрузка сохраняет формулы цены
- [ ] Отказы 422 на пустой сумме количеств работают
- [ ] m2 на живых комплектах ещё ручной, после UI

---

### Phase 5: Card UI

## Task BAL-012: Экран карточки для менеджера и admin

**Type:** ui
**Priority:** High
**Complexity:** Moderate
**dependsOn:** [BAL-005, BAL-007, BAL-009, BAL-011]
**securitySensitive:** false
**needsExplore:** true
**parallelSafe:** false

**Description:** Страница `/balcony-cards/:id`: статус, автор правки, PDF, `amo_deal_id`, кнопки Excel и статусов. Состав менеджер видит read-only.

**Acceptance criteria:**
- [ ] На карточке видны статус по-русски, кто и когда правил, имя PDF, `amo_deal_id` (R31)
- [ ] PDF открывается/скачивается из карточки (US-7)
- [ ] Manager в `draft` может заменить PDF и поправить `amo_deal_id`; вне `draft` эти действия скрыты и сервер всё равно даст 403
- [ ] Кнопка Excel доступна при `SUM(qty) >= 1` (R30)
- [ ] Кнопки смены статуса видит только admin
- [ ] Manager не видит кнопку сохранения состава (T15)
- [ ] Цены и формулы Excel на экране нет

**Verification:**
- [ ] vitest T15
- [ ] `npm run typecheck`
- [ ] Ручной проход: manager открывает карточку, качает PDF

**Files likely touched:**
- `frontend/src/pages/balcony-cards/BalconyCardPage.tsx`
- `frontend/src/features/balcony-card/api/balconyCardApi.ts`
- `frontend/src/features/balcony-card/hooks/*`
- `frontend/src/features/balcony-card/components/*`

**Estimated scope:** Medium

---

## Task BAL-013: Форма состава admin и сумма стали

**Type:** ui
**Priority:** High
**Complexity:** Complex
**dependsOn:** [BAL-006, BAL-012]
**securitySensitive:** false
**needsExplore:** true
**parallelSafe:** false

**Description:** Admin заполняет поля как на листе `1 вид бетона`. На каждой марке видна сумма введённой арматуры в кг, без цен.

**Acceptance criteria:**
- [ ] Форма: класс и подпись бетона, таблица марок, строки стали/проката, закладные, расходники (R29)
- [ ] Количество марки 0 допускается вводом
- [ ] Не больше 50 марок на клиенте с понятной ошибкой; сервер остаётся источником отказа
- [ ] Сумма арматуры = строки 13–22, 24–35, 37–47, 49–50; прокат, закладные, проволока, цены не входят (R33, T20)
- [ ] Сохранение не блокируется из‑за расхождения суммы с чертежом
- [ ] Manager видит те же числа read-only и не видит сохранение состава (T15)
- [ ] Admin сохраняет черновик и возвращается позже (US-3)

**Verification:**
- [ ] vitest T15, T20
- [ ] `npm run typecheck` и `npm run build`
- [ ] Ручной ввод контрольных чисел БП-1-1: 2,36 / 6,94 / 11,80 / 93,44 / 18,40, бетон 0,58

**Files likely touched:**
- `frontend/src/features/balcony-card/components/BalconyCardCompositionForm.tsx`
- `frontend/src/features/balcony-card/lib/steelSum.ts`
- `frontend/src/features/balcony-card/lib/steelSum.test.ts`
- `frontend/src/features/balcony-card/lib/templateRows.ts`
- `frontend/src/pages/balcony-cards/BalconyCardPage.tsx`

**Estimated scope:** Medium/Large — держать карту строк шаблона в одном модуле, не размазывать по мастер КП

---

### Checkpoint: UI s1
- [ ] Manager создаёт карточку, кладёт PDF, находит по `amo_deal_id`
- [ ] Admin заполняет состав, видит сумму стали, переводит статусы
- [ ] Excel скачивается и открывается как шаблон 04.08.2026

---

### Phase 6: Isolation

## Task BAL-014: Регрессия изоляции КП

**Type:** chore
**Priority:** High
**Complexity:** Simple
**dependsOn:** [BAL-009, BAL-013]
**pipeline:** ["test-runner", "reviewer"]
**securitySensitive:** false
**needsExplore:** false
**parallelSafe:** false

**Description:** Подтвердить, что срез не сломал мастер КП, архив, загрузку коммерческих файлов и OCR-политику. Продуктовый код в этой задаче не расширять; чинить только регрессии среза.

**Acceptance criteria:**
- [ ] `pytest tests/ -q` зелёный, включая коммерческие тесты и новые `test_balcony_card_*`
- [ ] `cd frontend && npm run test && npm run typecheck && npm run build`
- [ ] Типы мастера по-прежнему без `ind_izd`
- [ ] Роли без коммерческого доступа раздел не открывают
- [ ] В репозитории нет клиентских PDF комплектов и нет файла из `банк знаний/`

**Verification:**
- [ ] Полный pytest и frontend test/typecheck/build
- [ ] pytest формулы Excel не считает. Приёмка m2 — отдельный скрипт вне pytest: выгрузка → `libreoffice --headless --convert-to xlsx` → автоматическое сравнение `H124` и `'КП 1 вид бетона'!C67` с эталонами до 0,01 руб. на 5 комплектах (МКД11, Берг, Ярпрофит с ПБ10 qty 0, ЯСЗ, Стройтех). Эталон — ручное заполнение шаблона 04.08.2026, не книга «08.10.2026 ЯСЗ балконы». Живые комплекты в git не кладутся.

**Files likely touched:**
- нет продуктовых правок, если регрессий нет
- при падении — только минимальный фикс среза

**Estimated scope:** Small

---

### Checkpoint: Complete
- [ ] Все acceptance criteria задач закрыты
- [ ] Success criteria спеки 1–4 и 6–8 закрыты автотестами и UI
- [ ] Критерий 5 (m2) закрывается скриптом приёмки вне pytest после LibreOffice-пересчёта на пилотных комплектах
- [ ] Мастер КП, архив, прайсы и OCR марок работают как до среза

## First implementation slice

После подтверждения плана выполнять **не весь s1 сразу**, а первый вертикальный кусок:

1. BAL-001 и BAL-002 параллельно
2. BAL-003 → BAL-004 → BAL-011

**Готово, когда:** manager и admin открывают «Конструктор КП», выбирают карточку «Балконы», создают карточку с названием и необязательным `amo_deal_id`, видят её в списке и находят по номеру сделки. PDF, состав, статусы и Excel в этот первый кусок не входят.

Дальше по DAG: PDF (BAL-005) → состав (BAL-006) → статусы (BAL-007) → Excel (BAL-008 уже мог идти параллельно после BAL-001, HTTP — BAL-009) → карточка UI (BAL-012, BAL-013) → регрессия (BAL-014).

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| В исходном шаблоне остались клиент `A12` и номер КП `A9`, плюс возможные чужие марки/закладные в `G..DF` и `B85:E100` | High: клиентские данные попадут в git и в каждую выгрузку | BAL-001 очищает копию, включая `G..DF` и `B85:E100`; тест проверяет пустые клиентские поля; `A9` на s1 не выдумывать |
| Очистка рецептов `FM16:FP84` вместе с чужими марками | High: плотность `FP13` и цена бетона `E10`/`FR13` обнуляются | BAL-001 не трогает `FM16:FP84`; тест сверяет, что рецепт на месте |
| Запись в объединённую ячейку `H5` вместо `G5` | High: имя марки не попадёт в книгу | Карта пишет левую ячейку пары; T2 проверяет `G5` |
| Затирание формул (`H124`, `G51`, `E10`, `E85` если формула) | High: цена m2 разъедется | T4, T16, T21; перед записью отказ, если значение начинается с `=` |
| Карта строк чужой книги (сдвиг Ярпрофит/ЯСЗ) | High: числа сядут не в те ячейки | Писать только карту 04.08.2026; старые комплекты переносить по смыслу строки |
| Docker не видит `банк знаний/` | High: на сервере нет шаблона | Файл только в `templates/`; `.dockerignore` уже копирует `templates/` |
| PDF path traversal / чужое имя файла | High | Хранить как `drawing.pdf` внутри каталога карточки; исходное имя только в БД и в Content-Disposition |
| Случайный вызов OCR upload helper | Medium: JPEG пройдёт или включится OCR-лимит | PDF-only проверка; не вызывать `prepare_commercial_ocr_upload` |
| `canAccessRoute("/balcony-cards/1")` сейчас true для любой роли | Medium: UI-утечка раздела | Префикс в `roleRoutes` + `RequireRole`; сервер всё равно 403 |
| Правка `core/kp_db_schema.py` | Medium: общий init всей БД | Только аддитивный helper; тест идемпотентности; не трогать `KP_offers` |
| Форма на 50 марок × десятки строк | Medium: UI раздуется | Карта строк в одном модуле; не тащить виджеты мастера КП |
| m2 нельзя закрыть pytest: openpyxl формулы не считает | Medium: ложное «готово» | Автотесты проверяют входы и живые формулы. Отдельный скрипт приёмки вне pytest гоняет выгрузку через `libreoffice --headless --convert-to xlsx` и автоматически сравнивает `H124` и `'КП 1 вид бетона'!C67` с эталонами до 0,01 руб. на 5 комплектах |
| Комплект ЯСЗ «08.10.2026» со сдвигом формул | Medium: ложный эталон | Цену сверять на шаблоне 04.08.2026; числа состава можно взять из комплекта |
| Сумма стали не ловит перестановку диаметров | Low: известное ограничение спеки | На форме сумма есть; сохранение не блокировать; диаметры сверяет admin глазами |

## Open Questions

Блокирующих вопросов для s1 нет. Не блокируют реализацию:

1. Показывать ли имя клиента в `A12`, если менеджер его не указал. План: писать только непустое, иначе оставить текст шаблона.
2. Нужен ли менеджеру комментарий длиннее одной строки. План: обычное текстовое поле, без отдельного лимита сверх здравого `strip`.
3. Когда после удачного m2 сажать черновик Yandex в ту же карточку. Вне s1.

## Progress (updated by orchestrator)

- ✅ BAL-001: Шаблон 04.08.2026 в templates/ `(spike)` (Completed)
- ✅ BAL-002: Таблицы карточки в plita.db `(arch)` (Completed)
- ✅ BAL-003: Создание, список, чтение, фильтр amo_deal_id `(feat-be)` (Completed)
- ✅ BAL-004: HTTP create/list/get и роли `(api)` (Completed)
- ✅ BAL-005: PDF: диск, права, скачивание `(api)` (Completed)
- ✅ BAL-006: Сохранение состава и правки amo_deal_id `(feat-be)` (Completed)
- ✅ BAL-007: Статусы и откат в draft `(feat-be)` (Completed)
- ✅ BAL-008: Заполнение входных ячеек шаблона `(feat-be)` (Completed)
- ✅ BAL-009: HTTP выгрузки Excel `(api)` (Completed)
- ✅ BAL-011: UI: карточка на выборе изделий, маршруты, список, создание `(feat-fe)` (Completed)
- ✅ BAL-012: UI карточки: статусы, PDF, Excel `(ui)` (Completed)
- ✅ BAL-013: UI формы состава и сумма стали `(ui)` (Completed)
- 🔄 BAL-014: Регрессия изоляции КП `(chore)` (In Progress: `test_balcony_card_*` зелёные; полный pytest 22 failed + 1 collection error вне среза; frontend 6 чужих падений; `npm run build` падает на `launchBasket.ts`; m2-скрипт готов, комплекты не гонялись)

## Orchestrator notes

- Перед каждой задачей воркеру передавать краткий контекст `plan-web-context` / `project-shishov`.
- План подтверждён; реализация начата 2026-12-22.
- BAL-010 отсутствует: нумерация пропустила 010, отдельной задачи не было.
- Команды проверки: `pytest tests/test_balcony_card_*.py -q`, затем полный `pytest tests/ -q`; frontend `npm run test`, `typecheck`, `build`.
- Новых pip/npm зависимостей нет.
- Секреты, живые БД, клиентские PDF и `банк знаний/` не коммитить.
