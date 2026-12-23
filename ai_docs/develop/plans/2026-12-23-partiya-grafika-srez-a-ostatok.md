# Plan: Срез A — оставшиеся правки устойчивого учёта партий

**Created:** 2026-12-23 11:23
**Orchestration:** orch-2026-12-23-11-23-srez-a-ostatok
**Status:** ready, ждёт подтверждения пользователя
**Goal:** Закрыть срез A: UI, шаблон и импорт говорят тем же потолком спроса, что PUT, включая ключи после purge.
**Spec:** [`ai_docs/specs/partiya-grafika-ustoychivyy-uchet.md`](../../specs/partiya-grafika-ustoychivyy-uchet.md)
**Previous plan:** [`2026-12-22-partiya-grafika-ustoychivyy-uchet.md`](2026-12-22-partiya-grafika-ustoychivyy-uchet.md) — журнал реализации; чекбоксы и «216 passed» устарели.
**Total Tasks:** 9
**Priority:** High

Этот файл — план **остатка**. Код продукта в этой задаче планирования не менялся. Срез B не открывается. Живая `plita.db` не мутировалась.

## Текущий статус среза A

Серверный учёт среза A в основном держится: устойчивые `delivery_batch.id`, FIFO-остаток 3+5, ключ спроса `COALESCE(origin_plate_id, id)`, живой СГП, две строки одной марки, PUT после СГП, unlink/relink, разрез срочных и подложек. Целевой pytest среза A снова дал **211 passed** (не 216). Vitest графика и drawer: **108 passed**.

Не закрыто: UI и импорт всё ещё смотрят на живой `kp_plates.qty` / `offer.plates`. После частичного СГП потолок фронта = `Math.max(live, promised)`, а не `live + on_sgp`. После полного СГП живая строка purge, архив отдаёт склад без `id`, карточка партии пишет «Нет позиций КП с id», импорт не видит марку. Если соседняя строка той же марки ещё жива, импорт сажает обе партии на соседа.

Живая БД (read-only): `completed_plates=0`, `sgp_send=0`, график только у КП 12. Сценарий менеджера 3+5 на живой базе без записи не проверить. Рабочее дерево смешано: срез A + балкон + юрлицо + мусор.

## Перепроверка пунктов прошлого аудита

| # | Утверждение | Вердикт | Якорь |
|---|-------------|---------|--------|
| 1 | Потолок drawer `Math.max(live, promised)` вместо `live + on_sgp` | Подтверждено | `OfferDetailsDrawer.tsx:748-771`. После СГП 3 из 10 и партий 3+5: UI 8, сервер 10. Для полностью разложенных 3+5 из 8 после СГП 3 оба дают 8 — расхождение видно, когда есть неразложенный хвост. |
| 2 | Fallback без журнала делит `on_sgp` по текущему qty | Подтверждено, спека разрешает для seed | `delivery_schedule_service.py:708-718`. Если журнал марки есть, веса qty не используются (`:704-707`). |
| 3 | Смешанное дерево | Подтверждено | `git status`: 148 строк porcelain. Срез A, балкон, юрлицо, мусор. Секреты не печатались. |
| 4 | Полный pytest и сценарий менеджера 3+5 не закрыты; живой СГП пуст | Подтверждено | Целевой набор 211 passed. `pytest tests/` ломается на collection `SupplyContractForbiddenError`. Живой СГП пуст, mtime `plita.db` 2026-12-23 10:56:02. |
| 5 | D20 склеивает две независимые строки одной марки с одним `position_number` | Подтверждено, остаточный риск спеки | `kp_db_schema.py:1690-1766`, ключ группы через `_mark_identity_key` (`:1434-1448`, NULL→0). |
| 6 | «216 passed» не воспроизводится | Подтверждено: 211 | Тот же целевой набор, что в прошлом плане. |
| 7 | Косметика `fetched = cur.fetchall()` | Подтверждено | `kp_readiness_service.py:128`. |
| 8 | Чекбоксы старого плана устарели | Подтверждено | В `2026-12-22-...md` фазы 1–4 ещё с `[ ]`, Task 13 пишет 216 passed. |

## Дефекты, которые прошлый аудит не закрыл

1. **UI теряет ключ после полного purge.** `schedulePlates` строится только из `offer.plates` с числовым `id`. После полного СГП 8 `get_kp_by_id` отдаёт складскую свёртку без `id` (`plates_resolve.py:45-58`, `aggregate_completed_plates` без `id`). Drawer фильтрует `typeof plate.id === "number"` → пустой список → `BatchCard.tsx:128-129` «Нет позиций КП с id». Серверный GET/PUT при этом состав 3+5 сохраняет.
2. **Импорт после полного СГП одной строки:** `_load_kp_plates_for_import` (`delivery_schedule_service.py:1153-1185`) читает только живые `kp_plates`. После purge список пуст, `parse_template` (`delivery_schedule_xlsx.py:412-416`) даёт `unknown mark`.
3. **Импорт после полного СГП строки A при живом соседе B той же марки:** обе партии импорта получают `plate_id` соседа B. Это кража ключа спроса, не косметика.
4. **Шаблон остатка считает leftover от живого qty.** Серверный шаблон партий после СГП 3+5 ещё показывает сохранённый состав (имена берутся из GET). Клиентский шаблон в открытом редакторе (`ScheduleDocumentButtons.tsx`, `scheduleTemplateRows.ts:51-66`) после полного purge пропускает позиции без марки. Хвост 2 из 10 после СГП 3 не виден: leftover = 7 − 8 < 0.
5. **GET `changed=True` после СГП**, когда живой qty < qty партии (`delivery_schedule_service.py:458-463`, `BatchCard.tsx:79-80`). После СГП 6 из 8 обе партии помечены. R21 спеки сохраняет старое правило `changed`. Для закрытия среза A это остаточный UX, если PUT состава GET проходит. Не блокирует сервер.
6. **Светофор после полного СГП даёт остаток 0/0** из‑за потолка живого qty (D14) и `check_qty = min(item.qty, live)` (`:463`). Для полностью закрытой строки остаток 0 честный. Соседняя партия в T41 не зеленеет. Не чинить потолок светофора ради UI.

Серверный потолок PUT уже верный: `_demand_save_ceiling` = live + uncapped `on_sgp` (`:928-943`). Исторические ключи после purge есть в `_load_plates_meta` (`:561-642`) и в `_load_plate_qty_map` (`:1134-1149`, qty 0). Их нет в импорте, шаблоне и UI.

## Что уже держится (не переделывать)

- Устойчивый `id` партии, upsert PUT.
- FIFO 3+5, поздний остаток после живого СГП 3 и 6.
- Ключ спроса после разреза и purge на GET/PUT.
- Две строки одной марки не крадут выпуск на светофоре.
- Unlink/relink на исходный ключ, в том числе разные длины.
- Срочные/подложки без потолка светофора.
- PUT после СГП принимает состав GET.

## Tasks Overview

1. **SA-001** Красные тесты потолка спроса, purge и импорта → `(spike)` dependsOn `[]`
2. **SA-002** Серверный список спроса для шаблона и импорта → `(feat-be)` dependsOn `[SA-001]`
3. **SA-003** GET отдаёт позиции спроса с потолком → `(api)` dependsOn `[SA-002]`
4. **SA-004** UI графика берёт позиции GET, потолок `live + on_sgp` → `(ui)` dependsOn `[SA-003]`
5. **SA-005** Импорт не сажает purge-ключ на соседа той же марки → `(feat-be)` dependsOn `[SA-002]`
6. **SA-006** Прогон среза A, vitest и разбор полного pytest → `(chore)` dependsOn `[SA-004, SA-005]`
7. **SA-007** Сценарий менеджера 3+5 на tmp/копии БД → `(spike)` dependsOn `[SA-006]`
8. **SA-008** Обновить статусы плана остатка → `(docs)` dependsOn `[SA-007]`
9. **SA-009** Убрать `fetched = cur.fetchall()` → `(chore)` dependsOn `[SA-006]`

SA-005 можно начинать после SA-002 параллельно с SA-003/SA-004 только если нет пересечения по `delivery_schedule_service.py`. Пока сервис общий — выполнять последовательно. SA-009 параллелен SA-007/SA-008: файл `kp_readiness_service.py` больше никто не трогает.

## Dependencies Graph

```
SA-001 → SA-002 → SA-003 → SA-004 → SA-006 → SA-007 → SA-008
              └──────────→ SA-005 ─┘
SA-006 → SA-009
```

## Progress

- ⏳ SA-001: Красные тесты потолка спроса, purge и импорта `(spike)` (Pending)
- ⏳ SA-002: Серверный список спроса для шаблона и импорта `(feat-be)` (Pending)
- ⏳ SA-003: GET отдаёт позиции спроса с потолком `(api)` (Pending)
- ⏳ SA-004: UI графика берёт позиции GET `(ui)` (Pending)
- ⏳ SA-005: Импорт не сажает purge-ключ на соседа `(feat-be)` (Pending)
- ⏳ SA-006: Прогон среза A и разбор полного pytest `(chore)` (Pending)
- ⏳ SA-007: Сценарий менеджера 3+5 на tmp/копии `(spike)` (Pending)
- ⏳ SA-008: Обновить статусы плана остатка `(docs)` (Pending)
- ⏳ SA-009: Косметика readiness `(chore)` (Pending)

---

## Must-do до закрытия среза A

### SA-001: Красные тесты потолка спроса, purge и импорта

- **Type:** spike
- **Priority:** Critical
- **dependsOn:** []
- **pipeline:** ["explore", "worker", "test-runner"]
- **securitySensitive:** false
- **needsExplore:** true
- **needsArchitectureReview:** false
- **parallelSafe:** false
- **Complexity:** Moderate
- **Time:** 1.5 h

**Зачем:** текущие T45/T54/T59 зелёные на сервере и не ловят UI/импорт после СГП.

**Файлы:**
- `tests/test_delivery_schedule_service.py`
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`
- `frontend/src/features/delivery-schedule/lib/scheduleDraft.test.ts`
- `frontend/src/features/delivery-schedule/lib/scheduleTemplateRows.test.ts`

**Сделать:** сначала падающие проверки, без правки продукта.

**Acceptance:**
- Спрос 10, партии 3+5, живой СГП 3: потолок UI/шаблона/импорта = 10, не 8 и не 7.
- Полный СГП 8 одной строки: позиции графика сохраняют ключ спроса и имя; импорт 3+5 не `unknown mark`.
- Две строки одной марки, полный СГП первой: импорт не назначает обе партии ключу соседа.
- UI после полного СГП не показывает «Нет позиций КП с id», если GET вернул состав.
- Тесты красные на текущем коде.

### SA-002: Серверный список спроса для шаблона и импорта

- **Type:** feat-be
- **Priority:** Critical
- **dependsOn:** [SA-001]
- **pipeline:** ["explore", "worker", "test-writer", "test-runner", "reviewer"]
- **securitySensitive:** false
- **needsExplore:** true
- **needsArchitectureReview:** true
- **parallelSafe:** false
- **Complexity:** Moderate
- **Time:** 2 h

**Зачем:** D18/D22. Шаблон и импорт должны видеть тот же ключ и потолок, что PUT.

**Файлы:**
- `app/services/delivery_schedule_service.py` (`_load_kp_plates_for_import`, `build_template_bytes`, `import_draft`, `_demand_save_ceiling`, `_ensure_historical_demand_meta`)
- `core/delivery_schedule_xlsx.py` только если списку нужен устойчивый `id` ключа
- `tests/test_delivery_schedule_service.py`

**Сделать:**
- Список позиций = живые ключи спроса ∪ исторические ключи партий/журнала после purge.
- `qty` позиции = живой qty ключа + текущий `on_sgp` того же ключа.
- `id` позиции = ключ спроса, не живой id остатка.
- Остаток шаблона = потолок − сумма партий, не живой qty − сумма партий.

**Acceptance:**
- После разреза T53/T54 остаются зелёными.
- После СГП 3 из 10 шаблон показывает хвост 2, если партии 3+5.
- После полного СГП 8 импорт 3+5 кладёт исходный ключ; PUT проходит.
- Соседняя живая строка не получает чужой ключ только из‑за purge первой.

### SA-003: GET отдаёт позиции спроса с потолком

- **Type:** api
- **Priority:** Critical
- **dependsOn:** [SA-002]
- **pipeline:** ["explore", "worker", "test-writer", "test-runner", "reviewer", "security-auditor"]
- **securitySensitive:** true
- **needsExplore:** true
- **needsArchitectureReview:** true
- **parallelSafe:** false
- **Complexity:** Moderate
- **Time:** 1.5 h

**Зачем:** UI сейчас берёт `offer.plates`. После полного СГП у склада нет `id`, после частичного qty уже уменьшен. GET уже умеет историческую мету.

**Файлы:**
- `app/schemas/delivery_schedule.py` (`DeliveryScheduleView`)
- `app/services/delivery_schedule_service.py` (`get` / `_build_view`)
- `frontend/src/features/delivery-schedule/types/deliverySchedule.ts`
- `tests/test_delivery_schedule_endpoints.py`
- `tests/test_delivery_schedule_service.py`

**Сделать:** добавить в GET список позиций спроса: `id` ключа, имя, `qty` = live + `on_sgp`. Поле аддитивное. Старые клиенты не ломать.

**Acceptance:**
- GET после частичного и полного СГП возвращает ключ из `delivery_batch_item.plate_id` и потолок D18.
- Две строки одной марки остаются двумя позициями.
- Схемы Pydantic и типы фронта совпадают.
- Роли чтения графика не расширяются.

### SA-004: UI графика берёт позиции GET, потолок live + on_sgp

- **Type:** ui
- **Priority:** Critical
- **dependsOn:** [SA-003]
- **pipeline:** ["explore", "worker", "test-writer", "test-runner", "reviewer"]
- **securitySensitive:** false
- **needsExplore:** true
- **needsArchitectureReview:** false
- **parallelSafe:** false
- **Complexity:** Moderate
- **Time:** 2 h

**Зачем:** убрать `Math.max(live, promised)` и зависимость от живых `offer.plates`.

**Файлы:**
- `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx:748-771`
- `frontend/src/features/delivery-schedule/lib/scheduleDraft.ts`
- `frontend/src/features/delivery-schedule/lib/scheduleTemplateRows.ts`
- `frontend/src/features/delivery-schedule/components/BatchCard.tsx`
- соответствующие `*.test.ts(x)`

**Сделать:**
- `schedulePlates` строить из позиций GET, не из архивных live-строк.
- Переполнение, карточка, клиентский шаблон считают потолок спроса.
- Не смешивать правки юрлица в том же проходе, кроме неизбежного соседства в drawer.

**Acceptance:**
- После СГП 3 из 10 и партий 3+5 редактор позволяет добрать хвост 2 и не орёт overflow на 8.
- После полного СГП карточка показывает позиции GET, не «Нет позиций КП с id».
- Клиентский шаблон после полного СГП сохраняет строки партий.
- T50 агрегации origin остаётся зелёным.
- Проверка в браузере на tmp/копии: открыть график после частичного СГП, сохранить состав GET.

### SA-005: Импорт не сажает purge-ключ на соседа той же марки

- **Type:** feat-be
- **Priority:** High
- **dependsOn:** [SA-002]
- **pipeline:** ["explore", "worker", "test-writer", "test-runner", "reviewer"]
- **securitySensitive:** false
- **needsExplore:** true
- **needsArchitectureReview:** false
- **parallelSafe:** false
- **Complexity:** Moderate
- **Time:** 1.5 h

**Зачем:** `parse_template` берёт первую позицию с тем же `plate_name`. После purge A живой остаётся только B.

**Файлы:**
- `core/delivery_schedule_xlsx.py:412-448`
- `app/services/delivery_schedule_service.py` (`import_draft`)
- `tests/test_delivery_schedule_service.py`

**Сделать:** если у марки несколько ключей спроса, не выбирать первого соседа молча. Для одной марки с одним ключом поведение имени сохранить. Колонки шаблона не расширять без отдельного решения: неоднозначную строку лучше вернуть unmatched, чем посадить на чужой ключ.

**Acceptance:**
- Полный СГП строки A, сосед B той же марки: импорт не пишет обе партии на B.
- Одна строка марки после полного СГП импортируется на исходный ключ.
- T54 после разреза одной потребности остаётся зелёным.
- Родительский матчинг уникального имени не ломается.

**Ask first, если всплывёт:** добавлять в шаблон ключ спроса / длину. В этом плане колонки не добавляем.

### SA-006: Прогон среза A, vitest и разбор полного pytest

- **Type:** chore
- **Priority:** High
- **dependsOn:** [SA-004, SA-005]
- **pipeline:** ["worker", "test-runner"]
- **securitySensitive:** false
- **needsExplore:** false
- **parallelSafe:** false
- **Complexity:** Moderate
- **Time:** 1.5 h

**Зачем:** закрыть срез цифрами текущего дерева, не старой цифрой 216.

**Команды:**
```bash
.venv/bin/pytest tests/test_delivery_schedule_service.py tests/test_delivery_schedule_schema.py tests/test_sgp_service.py tests/test_sgp_qty_balance.py tests/test_production_urgent_service.py tests/test_production_substrate_service.py tests/test_production_completion_service.py tests/test_kp_db_move_plates_to_completed.py tests/test_delivery_schedule_check.py tests/test_delivery_schedule_endpoints.py tests/test_production_urgent.py -q
cd frontend && npm test -- --run src/features/delivery-schedule src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx
.venv/bin/pytest tests/ -q
```

**Acceptance:**
- Целевой набор среза A зелёный; в отчёте фактическое число, не 216.
- Новые тесты SA-001 зелёные.
- Vitest графика и drawer зелёный.
- Полный `pytest tests/`: collection `tests/test_archive_counterparty_cards.py` (`SupplyContractForbiddenError`) — вне среза A, не чинить в этом плане.
- 22 падения прошлого полного прогона не чинить внутри среза A, если они вне файлов графика/СГП/срочных: admin reset completed_plates, юрлицо/контрагент, сваи, guid gate, split `status is None` (HEAD тоже пишет `status NULL`), `unit_price` в resolve, plate_audit `sgp_send` vs `completed` (уже на HEAD), sandbox/prod security.
- Если упадёт тест среза A — чинить в срезе A.

### SA-007: Сценарий менеджера 3+5 на tmp/копии БД

- **Type:** spike
- **Priority:** High
- **dependsOn:** [SA-006]
- **pipeline:** ["explore", "worker", "test-runner"]
- **securitySensitive:** false
- **needsExplore:** false
- **parallelSafe:** false
- **Complexity:** Simple
- **Time:** 1 h

**Зачем:** спека требует ручную проверку. Живая `plita.db` пуста по СГП; писать в неё нельзя.

**Сделать:** на tmp DB или копии `plita.db` (не live): сохранить график дважды, сверить `id`; марка 8 → партии 3+5 → живой СГП 3 → открыть график, поздний остаток 5, PUT состава GET, шаблон/импорт. Отдельно полный СГП одной строки при живом соседе той же марки.

**Acceptance:**
- `id` партий после второго сохранения те же.
- Поздняя партия должна 5, не 2.
- UI не блокирует сохранение состава GET.
- Live `plita.db` не менялась: сверить mtime до/после.

### SA-008: Обновить статусы плана остатка

- **Type:** docs
- **Priority:** Medium
- **dependsOn:** [SA-007]
- **pipeline:** ["documenter"]
- **Complexity:** Simple
- **Time:** 0.5 h

**Файлы:**
- `ai_docs/develop/plans/2026-12-23-partiya-grafika-srez-a-ostatok.md`
- при необходимости короткая пометка в `2026-12-22-partiya-grafika-ustoychivyy-uchet.md`, что остаток ведётся здесь

**Acceptance:** чекбоксы остатка совпадают с фактом; цифра 216 не выдаётся за текущий прогон.

### SA-009: Убрать `fetched = cur.fetchall()`

- **Type:** chore
- **Priority:** Low
- **dependsOn:** [SA-006]
- **pipeline:** ["worker", "test-runner"]
- **parallelSafe:** true
- **Complexity:** Simple
- **Time:** 0.2 h

**Файл:** `app/services/kp_readiness_service.py:128`

**Acceptance:** цикл читает `cur.fetchall()` напрямую; readiness-тесты зелёные. На закрытие учёта не влияет.

---

## Остаточные риски, которые срез A может принять

- Fallback разноса `on_sgp` по текущему qty, если журнала марки нет (`delivery_schedule_service.py:708-718`). Спека это оставляет для seed.
- D20: две независимые живые строки одной марки с одним `position_number` backfill может склеить (`kp_db_schema.py:1752-1766`). На текущей live уже 18 split-like групп с заполненным origin; новые независимые дубли `position_number` не чинить в остатке, пока нет отдельного решения.
- GET `changed=True` после СГП: R21 сравнивает qty партии с живым остатком. PUT состава GET проходит. Менять правило `changed` только отдельным решением.
- Импорт двух **живых** строк одной марки по-прежнему first-by-name — родительская спека. SA-005 закрывает кражу после purge, не полный identity-матчинг импорта.
- Relink пишет `plate_id=None`, только если `deducted` пуст (`sgp_service.py:1187-1200`). До этого `open_demand <= 0` уже даёт ошибку. Живой путь T57/T58 закрыт.
- `_load_sgp_net_qty_by_demand_id` игнорирует журнал с `plate_id IS NULL` (`:738`). Имеет смысл только вместе с пустым relink; сейчас не must-do.

## Вне этого плана

- Срез B: обещание партии, `paid_at`, факт к партии, график клиенту, автоплан.
- Балкон, OCR, юрлицо/контрагент, правки `offers_service.py`.
- Починка полного pytest вне среза A.
- Коммит, запись в live `plita.db`, сценарий менеджера на живой базе.
- Показ остатка числом на карточке (D13).
- Смена мастера `analyze_substrates`.

## Рабочее дерево (не смешивать при закрытии)

**Срез A:** `delivery_schedule_*`, `sgp_service.py`, `kp_db_schema.py`, `kp_db_audit.py`, `kp_db_plates_common.py`, `core/production/urgent.py`, `production_urgent_service.py`, `production_substrate_service.py`, `kp_repository.py` (batch_id/origin), `kp_readiness_service.py`, график фронта, тесты графика/срочных/подложек. В `OfferDetailsDrawer.tsx` / `.test.tsx`, `archive.py`, `archive_service.py`, `commercial-archive/types/archive.ts` есть и срез A (`origin_plate_id`, агрегация), и юрлицо.

**Балкон:** `balcony_card*`, OCR, `.env.example` / `settings.py` (имена ключей, без значений).

**Юрлицо:** counterparties, legal-name, commercial draft, часть drawer/archive.

**Мусор:** `test_kp.pdf`, `frontend/tsconfig.app.tsbuildinfo`, `_tmp_*`, `.analysis_tmp/`, `*.bak*`, `prodakt/`, `reports/`, локальные csv/json.

Закрывать срез A отдельным набором файлов. Балкон и юрлицо в тот же close не класть.

## Suggested close sequence

1. Подтвердить этот план.
2. SA-001 красные тесты.
3. SA-002 серверный список спроса.
4. SA-003 GET позиции спроса.
5. SA-004 UI.
6. SA-005 импорт без кражи соседа.
7. SA-006 прогоны и разбор полного pytest без чужих фиксов.
8. SA-007 менеджерский сценарий на tmp/копии.
9. SA-009 по желанию.
10. SA-008 отметить план.
11. Не коммитить, пока пользователь явно не попросит и пока дерево не разделено.

## Architecture Decisions

- Потолок UI/шаблона/импорта = серверный D18: live + текущий `on_sgp` ключа.
- Источник позиций UI после СГП — GET графика, не архивный `offer.plates`.
- Исторический ключ после purge остаётся в импорте и шаблоне.
- Неоднозначное имя при импорте не сажается на первого живого соседа.
- Fallback без журнала и D20 остаются остаточными рисками спеки.
- `changed` после СГП не блокер закрытия, пока PUT состава GET проходит.

## Implementation Notes

Контекст воркерам: skill `plan-web-context` / `project-shishov`. Не мутировать live `plita.db`. Не открывать срез B. Минимальный diff. Юрлицо в drawer не развивать в задачах среза A.
