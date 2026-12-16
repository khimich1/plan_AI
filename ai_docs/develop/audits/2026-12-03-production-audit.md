# Аудит: производство (кнопка «в производство» и модуль)

**Дата**: 2026-12-03
**Скоуп**: кнопка «в производство» и цепочка вызовов — `OfferDetailsDrawer` → `MoveToProductionDialog` → канонический `POST /archive/{kp_id}/move-to-production` (`archive.py:1247-1274`) → `ArchiveService.move_to_production` (`archive_service.py:1098-1140`) → `PromiseService.commit_move_with_gate` (`promise_service.py:932-960`) → `commit_move_to_production` (`offers_write.py:1030-1071`), плюс legacy `PATCH /offers/{kp_id}/move-to-production`; модуль производства — `app/api/v1/endpoints/production.py`, сервисы `production_*`, `sgp_service`, `day_view_service`, `plan_distribution_service`, `production_completion_service`, `production_capacity_service`; `app/schemas/production.py`; `app/repositories/plan_repository.py`; `app/planning/`; `core/production/`; `frontend/src/features/production/**`; `frontend/src/pages/production/ProductionPage.tsx`. Вне скоупа: бот, GSM, конструктор КП, весь архив кроме handoff, график поставки, ILP.
**Реестр**: [FINDINGS.md](./FINDINGS.md)
**Прогон 0**: [2026-10-26-production-audit.md](./2026-10-26-production-audit.md) (кнопка «в производство» тогда была вне скоупа). Реестр на входе: снимок 2026-11-17.
**Модель**: субагенты `composer-2.5-fast`

## Дельта

| ID | Было | Стало | Суть |
|----|------|-------|------|
| A4 | open High P1 | open High P1 | `production.py` 819 строк, 29 маршрутов. Журнал исключений после сборки глотается (`:190-193`). Документы дня из роутера (`:543-631`). |
| A5 | open High P1 | open High P1 | partial: `sgp_service.py:5`, `:729-734`; `day_view_service.py:231-240`. delivery/readiness не открывали — ID не сужать. |
| A6 | open High P1 | open High P1 | `core/production/planning.py:41-46` импортирует `core.visualization`; `matplotlib.use` `core/visualization/__init__.py:16-18`. |
| A8 | open Medium | open Medium | Два календаря: `plan_calendar.py:71` и `plan_distribution_service.py:151`. Живой HTTP: `production_service.py:486-488`. Действия на неделю нет. |
| A22 | open High P1 | open High P1 | `production_completion_service.py` ~715 строк, `sqlite3` `:4`, `connect` `:127-128`. |
| A29 | resolved | resolved | Повторно: один commit план+СГП `planning.py:342-385`. Тест `test_sgp_reserve_fail_after_build_compensates_no_plan_plates_not_in_plan`. |
| A30 | resolved | resolved | Повторно: плиты и документ плана в одном conn `planning.py:346-385`. Тест `test_plan_save_fail_after_plate_mark_rolls_back_no_plan_plates_stay_in_production`. |
| S8 | open Medium | open Medium | `production.py` `detail=str(exc)`: `:155`, `:188`, `:222`, `:228`, `:272`, `:278`, `:312`, `:318`, `:817`. Архив в этом прогоне не перечитывали. Severity не повышать. |
| S20 | resolved | resolved | Повторно: `BuildPlanRequest.expected_version` `schemas/production.py:232`, `production.py:147`. Тест `test_append_stale_expected_version_returns_409_plan_and_plates_unchanged`. |
| S21 | resolved | resolved | Повторно: DELETE → `commit_plan_deletion` `production.py:363-369`, `production_service.py:156-163`, `plan_storage.py:167-195`. Тест `test_activate_and_delete_plan`. |
| S22 | — | open High P1 NEW | Legacy `PATCH /offers/{kp_id}/move-to-production` переводит из «в архиве» без `paid_at`, `order_number_1c` и спецификации. Канонический POST требует «на согласовании» и все три гейта. |
| Q6 | open Medium | open Medium | partial: две `get_global_calendar_info` — `plan_calendar.py:71`, `plan_distribution_service.py:151`. |
| Q8 | open Medium | open Medium | `useCreatePlanWizardState.ts` **1300** строк. Split: state+queries / basket / exclusions / build-submit. В тело P1 не входит. |
| Q10 | open Medium | open Medium | 29 маршрутов, 16 с `response_model`, **9 JSON dict** без него. Ещё 3 `FileResponse` и 1 binary `Response` без `response_model` — тот же ID, severity не повышать, FileResponse не считать новым багом. |
| Q12 | open Medium | open Medium | partial: список глотает `archive_service.py:1428-1461`. `move_to_production` рейзит `:1103-1138` — ID не закрывать. |
| Q18 | open Low | open Low | partial: `MoveToProductionDialog.tsx:92`. В `frontend/src/features/production/**` suppressions нет. Глобально не закрывать. Новых Low не добавлять. |
| Q23 | open Medium | open Medium | partial: production `Math.ceil` — `productionEstimate.ts:24-25`, `launchBasket.ts:135`, `dueColumn.ts:120`. Archive `round` `archive_service.py:1174-1175` (файл целиком не перечитывали). |
| Q24 | open Medium | open Medium | Мёртвый raise после `raise_not_found` `production.py:595-598`, `:622-625`. |
| Q40 | open High P1 | open High P1 | Пустой актор: `production.py:399`, `:501`, `:682`, `:702`; `production_capacity_service.py:25-35`. Сессия — id/username `auth_repository.py:84-85`. Уже верно: build `:118-119`, exclusions `:750`. |
| Q41 | open Medium | open Medium | Спека обязательна сверх on-approval: `archive_service.py:1111-1113`. FE `OfferDetailsDrawer.tsx:138-143`, `:178-184`. Тест `test_move_to_production_keeps_payment_and_number_and_requires_specification` (`tests/test_specification_archive.py:508-526`). |

- Закрыто: 0
- Открыто (подтверждено): 15
- Новое: 1
- Не воспроизвелось: 0

**Открытые P0 / P1 в скоупе**: 0 / 6

## Действия (максимум 8)

1. **[S22]** Выровнять legacy `PATCH /offers/{kp_id}/move-to-production` с гейтом archive POST: статус «на согласовании», `paid_at`, `order_number_1c`, сохранённая спецификация. Либо убрать legacy-маршрут.
2. **[Q40]** Актор аудита брать из `username`/`id` на `complete_day`, `remove_track`, SGP unlink/relink и в `_extract_updated_by` — как уже сделано для сборки и журнала исключений.
3. **[A4]** Вынести из `production.py` журнал исключений и документы дня в сервисы; сбой журнала не глотать.
4. **[A22]** Разрезать `ProductionCompletionService` и убрать прямой sqlite3 в репозиторий.
5. **[A5]** `SgpService` и сырой SQL дневного вида провести через репозиторий. delivery/readiness в этом прогоне не смотрели — ID не сужать.
6. **[A6]** Планирование не должно импортировать пакет `core.visualization` (matplotlib на загрузке модуля).
7. **[Q24]** Удалить два недостижимых `raise` после `raise_not_found` в разбивке и формовке дня.
8. **[Q41]** Решить явно: обязательная спецификация сверх on-approval — это правило продукта (тогда обновить спеку) или лишний гейт (тогда снять). В этом аудите не чинить.

## Открытые P0 / P1

### [S22] Legacy PATCH обходит гейты handoff «в производство»
**Статус**: open
**Улика**: `app/services/offers_service.py:151-158`; `app/services/archive_service.py:1103-1113`; `app/api/v1/endpoints/offers.py:73-77`; `app/api/v1/endpoints/archive.py:1251-1255`. Тесты: `tests/test_move_to_production_atomicity.py::test_offers_service_move_to_production_freezes_m` (seed «в архиве», без on-approval) против `tests/test_specification_archive.py::test_move_to_production_keeps_payment_and_number_and_requires_specification`. Роли: admin, manager.
**Зачем**: Два HTTP-пути меняют статус КП на «в производстве» с разными предусловиями: канонический POST архива требует «на согласовании», оплату, номер 1С и сохранённую спецификацию; legacy PATCH через offers позволяет стартовать из «в архиве» без этих гейтов. Риск рассогласования данных и обхода бизнес-правил при вызове старого API.

### [Q40] Пустой актор аудита производства
**Статус**: open
**Улика**: `app/api/v1/endpoints/production.py:399`, `:501`, `:682`, `:702`; `app/services/production_capacity_service.py:25-35`; сессия `app/repositories/auth_repository.py:84-85`. Сборка и журнал исключений уже пишут actor: `production.py:118-119`, `:750`.
**Зачем**: Часть маршрутов и `_extract_updated_by` ищут email/login/user_id, которых нет в сессии — в аудите остаётся пустая строка. Без исправления нельзя восстановить, кто завершил день, снял дорожку или менял привязку СГП.

### [A4] Толстый роутер производства
**Статус**: open
**Улика**: `app/api/v1/endpoints/production.py` — 819 строк, 29 маршрутов; журнал исключений `:190-193` (сбой глотается); документы дня `:543-631` из HTTP.
**Зачем**: Журнал исключений и генерация дневных документов остаются в роутере, а сбой журнала после успешной сборки не пробрасывается клиенту. Усложняет тестирование и скрывает частичные сбои.

### [A22] God-сервис завершения дня и прямой sqlite3
**Статус**: open
**Улика**: `app/services/production_completion_service.py` ~715 строк; `import sqlite3` `:4`; `connect` `:127-128`.
**Зачем**: Монолит завершения дня обходит слой репозитория и держит сырой SQLite в сервисе. Это дублирует паттерн доступа к БД и затрудняет единые транзакции с остальным производством.

### [A5] Сырой SQL в обход репозитория
**Статус**: open
**Улика**: `app/services/sgp_service.py:5`, `:729-734`; `app/services/day_view_service.py:231-240`.
**Зачем**: В скоупе подтверждены `SgpService` и дневной вид с прямым SQL. delivery/readiness/shipment в этом прогоне не перечитывали — находку не сужать до одного файла.

### [A6] Matplotlib на загрузке планирования
**Статус**: open
**Улика**: `core/production/planning.py:41-46` импортирует `core.visualization`; `core/visualization/__init__.py:16-18` — `matplotlib.use` на импорте.
**Зачем**: Любой импорт модуля планирования тянет matplotlib и backend Agg, что утяжеляет воркеры API и смешивает домен планирования с визуализацией.

## Приложение

Medium и повторно подтверждённые resolved. Low — одной строкой. Без Health Score.

**Handoff (кнопка «в производство»)**: одна SQLite-транзакция по цепочке archive POST → `ArchiveService.move_to_production` → promise gate → `commit_move_to_production`. Ошибки move не глотаются. GSM в `production_service` / `core/production` не импортируется. **S1** shared archive — by-design, не IDOR, не переоткрывался.

### Medium

**[A8]** Два календаря: `plan_calendar.py:71` и `plan_distribution_service.py:151`. Живой HTTP: `production_service.py:486-488`. Действия на эту неделю нет.

**[S8]** `production.py` `detail=str(exc)`: `:155`, `:188`, `:222`, `:228`, `:272`, `:278`, `:312`, `:318`, `:817`. Цитаты `archive.py` в реестре сохранены; архив в этом прогоне не перечитывали. Severity не повышать.

**[Q6]** Две `get_global_calendar_info`: `plan_calendar.py:71`, `plan_distribution_service.py:151`. Partial.

**[Q8]** `useCreatePlanWizardState.ts` 1300 строк. Split: state+queries / basket / exclusions / build-submit. В тело P1 не входит.

**[Q10]** 29 маршрутов, 16 с `response_model`, 9 JSON dict без него; 3 `FileResponse` и 1 binary `Response` без `response_model` — примечание, не отдельная находка.

**[Q12]** Список архива глотает частичные сбои `archive_service.py:1428-1461`; `move_to_production` рейзит `:1103-1138`. То, что move рейзит, **не закрывает** ID — глотание списка остаётся.

**[Q23]** Production FE `Math.ceil`: `productionEstimate.ts:24-25`, `launchBasket.ts:135`, `dueColumn.ts:120`. Archive `round` `archive_service.py:1174-1175` (файл целиком не перечитывали). Partial.

**[Q24]** Мёртвый `raise` после `raise_not_found` `production.py:595-598`, `:622-625`.

**[Q41]** Обязательная спецификация сверх on-approval: `archive_service.py:1111-1113`; FE `OfferDetailsDrawer.tsx:138-143`, `:178-184`; тест `tests/test_specification_archive.py:508-526`. Продуктовое решение — в действии #8, не в этом прогоне.

### Повторно resolved (не закрытие скоупа)

**[A29]** Один commit план+СГП `planning.py:342-385`; тест `test_sgp_reserve_fail_after_build_compensates_no_plan_plates_not_in_plan`.

**[A30]** Плиты и документ плана в одном conn `planning.py:346-385`; тест `test_plan_save_fail_after_plate_mark_rolls_back_no_plan_plates_stay_in_production`.

**[S20]** `BuildPlanRequest.expected_version` `schemas/production.py:232`, `production.py:147`; тест `test_append_stale_expected_version_returns_409_plan_and_plates_unchanged`.

**[S21]** DELETE → `commit_plan_deletion` `production.py:363-369`, `production_service.py:156-163`, `plan_storage.py:167-195`; тест `test_activate_and_delete_plan`.

### Low

**[Q18]** `MoveToProductionDialog.tsx:92`; в `frontend/src/features/production/**` подавлений нет. Глобально не закрывать.