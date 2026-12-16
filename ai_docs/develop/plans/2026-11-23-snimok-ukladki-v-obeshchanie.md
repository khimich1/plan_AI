# Implementation Plan: Снимок укладки в обещание КП

**Created:** 2026-11-23
**Status:** фаза 1 сделана, вердикт «остановить», задачи 4–9 не начаты
**Spec:** [`ai_docs/specs/snimok-ukladki-v-obeshchanie.md`](../../specs/snimok-ukladki-v-obeshchanie.md)
**Idea:** [`ai_docs/ideas/snimok-ukladki-v-obeshchanie.md`](../../ideas/snimok-ukladki-v-obeshchanie.md)

## Overview

Котировка обещания начинает брать метры одиночной укладки, если отпечаток строк ещё совпадает с живыми плитами. Число коротких дорожек пишется рядом и в корзину не идёт. Снимок собирается из плана резов в JSON черновика: `POST /drafts/{id}/save` контекст заказа не передаёт. Оптимизатор заново не запускается. Присутствие КП в уже собранном плане показывается отдельно и дату не двигает.

Локально. `./run+logs.sh` не останавливать. Деплой не входит. Коммит только по просьбе. Сначала сборка дорожек и отчёт A1. Котировку, запись в `kp_meta` и экраны не начинать, если снимок часто пустой или расхождение с суммой плит редкое и в пределах одной дорожки.

## Что проверено по коду

- **Сохранение.** `save_draft_offer` в `app/api/v1/endpoints/commercial.py` вызывает `workflow.save_draft` без `plate_order_ctx`. Черновик к этому моменту уже содержит `order` и `optimization` (`optimization_result`, `plan_by_load`, `load_to_reinforcement_map`) — это пишет `draft_store.replace_preview`.
- **Сборка дорожек.** `build_layout_sequence(*, runtime=...)` принимает явный снимок и не требует TLS. Дальше `split_sequence_into_tracks`. `visualize_plan` для чисел не нужен: он рисует PDF и трогает прайс.
- **Котировка.** `PromiseService._compute_quote` считает метры через `_total_length_m` по `kp_plates` и отдаёт их в `build_quote` → `estimate_tracks`. Формулу `ceil(метры / 101 × buffer)` не менять.
- **Пересчёт обещания.** `recalc_promise_after_edit` вызывается из `save_offer` после записи состава. Смена ручки идёт через `set_promise_tracks_per_day` и журнал обещаний не переписывает.
- **Шаг «Результат».** `CalculationResultStep` считает `ceil(сумма плит / 101)` на клиенте и дни делит на зашитые 3. В ответе черновика упакованных метров нет.
- **Блок планировщика.** `PromisedWeekBlock` показывает обещанные КП. Числа задетых дорожек плана там нет. `commit_plan_plates` гасит обещания и колонку присутствия не пишет.
- **Не трогать:** `estimate_tracks`, буфер, ручку, `estimate_production` архива, погашение обещаний в `core/plan_commit.py`, кнопку схемы.

## Architecture Decisions

- **A1. Источник — JSON черновика.** `save_offer` собирает `LayoutRuntimeSnapshot` из `order` + `optimization` и передаёт его в `build_layout_sequence(runtime=...)`. `Depends(get_plate_order_context)` не добавлять.
- **A2. Два места, одни числа.** Расчёт черновика кладёт тройку в `metadata` черновика, чтобы шаг «Результат» увидел её до сохранения. `save_offer` пересчитывает из того же JSON и пишет `kp_meta`. Расхождение metadata и состава ломает отпечаток, в КП уходит пересчёт или NULL.
- **A3. A1 — ворота.** Сначала сборка из живого плана резов, потом отчёт. Котировка читает снимок только если вердикт «подключать»: укладка двигает число дорожек заметно чаще, чем ±1 из калибровки 2026-09-03, и отпечаток v1 это не путает. Иначе срез останавливается на отчёте.
- **A4. Присутствие не хранится.** Поле ответа блока «Обещано» считается по сохранённым дорожкам плана: дорожка засчитывается, если среди item есть этот `kp_id`.

## Task List

Сначала задачи 1–3. Задачи 4–9 только после вердикта A1 «подключать».

### Phase 1: Сборка и отчёт

## Task 1: Отпечаток и выбор метров

**Description:** Чистые функции без БД и без раскладки: отпечаток живых плитных строк и выбор, какие метры идут в котировку.

**Acceptance criteria:**
- [x] Отпечаток одинаков при другом порядке строк и не включает марку бетона, сваи, ФБС, ступени, марши.
- [x] Смена длины, ширины, количества или нагрузки меняет отпечаток.
- [x] Совпавший отпечаток и `packed_m > 0` возвращают эти метры и источник `snapshot`.
- [x] Пустой снимок, битый отпечаток и `packed_m <= 0` возвращают сумму плит и источник `plate_sum`.

**Verification:**
- [x] `pytest tests/test_layout_snapshot.py -q`

**Dependencies:** нет

**Files likely touched:**
- `core/production/layout_snapshot.py`
- `tests/test_layout_snapshot.py`

**Estimated scope:** S

## Task 2: Сборка дорожек из черновика

**Description:** По `order` и `optimization` черновика собрать runtime, вызвать `build_layout_sequence(runtime=...)` и `split_sequence_into_tracks`. Вернуть метры, число дорожек и отпечаток. Ошибка раскладки возвращает пустой снимок, наружу исключение не летит. `visualize_plan` не вызывать. До скрипта A1 прогнать сборку на одном живом плане резов из `plita.db` (read-only): снимок должен быть непустым. Если на живом плане он пустой, Phase 2 не начинать — чинить сборку, а не писать колонки.

**Acceptance criteria:**
- [x] Успешный план резов даёт `packed_m == сумма track["length"]` и `track_count == len(tracks)`.
- [x] Пустой или битый план даёт пустой снимок без исключения.
- [x] ILP в этом пути не вызывается.
- [x] На одном реальном плитном КП из базы сборка вернула метры и число дорожек, не пустой снимок.

**Verification:**
- [x] `pytest tests/test_layout_snapshot.py -q`
- [x] Ручной прогон сборки на одном КП из `plita.db`, без записи

**Dependencies:** Task 1

**Files likely touched:**
- `core/production/layout_snapshot.py`
- `tests/test_layout_snapshot.py`

**Estimated scope:** M

## Task 3: Скрипт A1

**Description:** Read-only прогон по прошлым плитным КП: сумма `length × qty` против метров укладки и числа дорожек. Отчёт пишет долю пустых снимков, долю КП, где число дорожек отличается больше чем на 1, и двигает ли нарезку марка бетона или карта армирования при том же отпечатке v1. Вердикт явный: «подключать» или «остановить». Котировку не подключает.

**Acceptance criteria:**
- [x] Скрипт открывает БД только на чтение и не вызывает ILP.
- [x] Отчёт лежит в `ai_docs/develop/reports/` и по каждой выборке показывает оба числа.
- [x] Вердикт «подключать» только если расхождение чаще, чем редкий ±1, и отпечаток v1 не путает нарезку. Иначе «остановить».

**Verification:**
- [x] `python scripts/validate_layout_snapshot.py --db plita.db --report ai_docs/develop/reports/2026-11-23-layout-snapshot.md`

**Dependencies:** Task 1, Task 2

**Files likely touched:**
- `scripts/validate_layout_snapshot.py`

**Estimated scope:** M

### Checkpoint: отчёт A1

Факт прогона 2026-11-23: отчёт прочитан, вердикт «остановить». Это не разрешение начинать фазу 2.

- [x] Отчёт прочитан, вердикт записан.
- [x] Вердикт «остановить» — задачи 4–9 не начинать. Котировка остаётся на сумме плит.
- [ ] Вердикт «расширить отпечаток» — сначала правка спеки, потом снова A1. Task 7 не начинать.
- [ ] Вердикт «подключать» — можно Phase 2.

### Phase 2: Запись снимка, котировка ещё старая

Только после вердикта «подключать».

## Task 4: Колонки kp_meta

**Description:** Три пустых колонки на существующую строку `kp_meta`. Чтение и запись снимка рядом с репозиторием КП.

**Acceptance criteria:**
- [ ] Повторный запуск схемы не падает, если колонки уже есть.
- [ ] У старого КП все три поля пустые.
- [ ] Запись тройки читается обратно той же тройкой.

**Verification:**
- [ ] `pytest tests/test_kp_db_schema_boundary.py tests/test_layout_snapshot.py -q`

**Dependencies:** checkpoint A1 «подключать», Task 2

**Files likely touched:**
- `core/kp_db_schema.py`
- репозиторий, который уже пишет `kp_meta`

**Estimated scope:** S

## Task 5: Расчёт черновика кладёт тройку в metadata

**Description:** После успешной оптимизации расчёт черновика пишет в metadata `layout_packed_m`, `layout_track_count`, `layout_fingerprint`. Шаг «Результат» эти поля уже может прочитать. В `kp_meta` ещё ничего нет.

**Acceptance criteria:**
- [ ] Успешный расчёт плитного черновика отдаёт три поля в деталях черновика.
- [ ] Сбой сборки оставляет поля пустыми, расчёт черновика успешен.
- [ ] КП без плит поля не получает.

**Verification:**
- [ ] `pytest tests/test_commercial_draft_lifecycle.py -q -k "layout or snapshot"`

**Dependencies:** Task 2, checkpoint A1 «подключать»

**Files likely touched:**
- `app/services/commercial_draft_lifecycle.py`
- тест черновика рядом с существующими тестами расчёта

**Estimated scope:** M

## Task 6: save_offer пишет kp_meta

**Description:** `save_offer` заново собирает снимок из JSON черновика и пишет три колонки. Контекст запроса не используется. Сбой сборки не откатывает сохранение. Затем, как сейчас, вызывается `recalc_promise_after_edit`. Котировка поля не читает.

**Acceptance criteria:**
- [ ] Сохранение с живым планом резов пишет три поля, совпадающие с metadata черновика.
- [ ] Сбой сборки оставляет колонки NULL, КП и строки плит сохранены.
- [ ] `POST /drafts/{id}/save` не получает `plate_order_ctx`.

**Verification:**
- [ ] `pytest tests/test_commercial_draft_lifecycle.py tests/test_archive_endpoints.py -q -k "save and layout or snapshot"`

**Dependencies:** Task 2, Task 4, checkpoint A1 «подключать»

**Files likely touched:**
- `app/services/commercial_draft_lifecycle.py`
- тест сохранения КП

**Estimated scope:** M

### Checkpoint: снимок пишется, обещание старое

- [ ] Новое КП после сохранения имеет три поля либо осознанный NULL.
- [ ] `GET promise-quote` на нём всё ещё считает сумму плит.

### Phase 3: Котировка и экраны

## Task 7: Котировка читает метры снимка

**Description:** `_compute_quote` подставляет `layout_packed_m`, если отпечаток совпал. Иначе сумма плит. `layout_track_count` уходит в ответ как справка и не влияет на `tracks`, `solo_days` и аллокации. В ответ добавляются `layout_packed_m`, `layout_track_count`, `layout_source`.

**Acceptance criteria:**
- [ ] Живой снимок меняет `tracks` относительно суммы плит на фикстуре с парными ширинами или поперечным резом.
- [ ] Битый отпечаток возвращает сумму плит и `layout_source = plate_sum`.
- [ ] Два разных `layout_track_count` при тех же метрах дают одни `solo_days`.
- [ ] Смена ручки не стирает снимок и не переписывает чужое обещание.

**Verification:**
- [ ] `pytest tests/test_promise_service.py tests/test_promise_buckets.py -q`

**Dependencies:** Task 4, Task 6, вердикт A1 «подключать»

**Files likely touched:**
- `app/services/promise_service.py`
- `app/schemas/archive.py`
- `tests/test_promise_service.py`

**Estimated scope:** M

## Task 8: Шаг «Результат»

**Description:** Для плитного КП ~N дорожек берётся из `layout_packed_m` черновика. Дни остаются `ceil(N / 3)`. Если полей нет, остаётся нынешняя сумма плит.

**Acceptance criteria:**
- [ ] При `layout_packed_m` на экране N равно `ceil(метры / 101)`, а не сумме длин строк.
- [ ] Без полей поведение экрана как сейчас.
- [ ] КП без плит строку оценки не показывает.

**Verification:**
- [ ] `cd frontend && npm test -- --run src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx`

**Dependencies:** Task 5

**Files likely touched:**
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.tsx`
- `frontend/src/features/commercial-offer/components/steps/CalculationResultStep.test.tsx`
- тип черновика, если поля ещё не проброшены

**Estimated scope:** S

## Task 9: «В плане задето N дорожек»

**Description:** Ответ блока «Обещано на эту неделю» получает число дорожек сохранённых планов, где есть item этого `kp_id`. Блок показывает подпись и пояснение, что общая дорожка считается целиком. `promised_date` и выбор КП в план не меняются.

**Acceptance criteria:**
- [ ] Дорожка с плитой КП и чужой подложкой даёт +1 к N.
- [ ] Дорожка без этого КП не считается.
- [ ] Поле не пишется в `kp_meta` и не меняет дату обещания.

**Verification:**
- [ ] `pytest` по сервису блока обещания, имя теста добавить в задаче рядом с существующим тестом promised-block
- [ ] `cd frontend && npm test -- --run src/features/production/components/create-plan-wizard/PromisedWeekBlock.test.tsx`

**Dependencies:** вердикт A1 «подключать»

**Files likely touched:**
- сервис, который собирает блок «Обещано»
- `frontend/src/features/production/components/create-plan-wizard/PromisedWeekBlock.tsx`
- его тест

**Estimated scope:** M

### Checkpoint: конец среза

- [ ] Критерии успеха спеки 1–5 закрыты тестами или отчётом A1.
- [ ] `estimate_production` архива не менялся.
- [ ] Схема PDF по-прежнему отдельная кнопка.

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| На живом плане резов снимок часто пустой | High | Остановиться на Task 2, колонки и котировку не писать |
| A1: расхождение редкое, в пределах ±1 дорожки | High | Вердикт «остановить», задачи 4–9 не начинать |
| A1: марка бетона меняет нарезку при том же отпечатке | High | Сначала расширить отпечаток в спеке, потом снова A1 |
| Сборка на сохранении падает точечно | Med | Пустой снимок, сохранение КП успешно, котировка на сумме плит |
| Шаг «Результат» и котировка разъедутся | Med | Оба читают одну тройку; save пересчитывает из того же JSON |
| «Задето N» прочитают как ошибку обещания | Med | Подпись, что общая дорожка считается целиком; дату не двигать |

## Open Questions

Нет.
