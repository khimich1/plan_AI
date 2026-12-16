# Реестр находок аудита

Стабильные ID для `/audit`. Один ID = одна проблема навсегда. Строки **не удалять**.
Новый ID — только если нет совпадения; следующий свободный номер в серии A / S / Q.

Статусы: `open` | `resolved` | `wontfix` | `by-design` | `unreproduced`

- `unreproduced` ≠ `resolved` (не нашли в этом прогоне ≠ закрыто)
- Не упомянули в отчёте ≠ закрыто
- P0 = open + Critical; P1 = open + High

Источник прогона 0: [2026-08-28-full-project-audit.md](./2026-08-28-full-project-audit.md).
Прогон 1 (сверка реестра): [2026-08-28-full-registry-sweep-audit.md](./2026-08-28-full-registry-sweep-audit.md).
KP (конструктор КП): [2026-09-04-kp-audit.md](./2026-09-04-kp-audit.md).
Архив + производство: [2026-09-04-archive-production-audit.md](./2026-09-04-archive-production-audit.md).
DS (график поставки): [2026-09-21-delivery-schedule-audit.md](./2026-09-21-delivery-schedule-audit.md).
Прогон 2 (--full): [2026-09-21-full-audit.md](./2026-09-21-full-audit.md).
Договор поставки (архив): [2026-09-27-supply-contract-audit.md](./2026-09-27-supply-contract-audit.md).
KP + архив (конструктор): [2026-10-01-kp-audit.md](./2026-10-01-kp-audit.md).
Производство: [2026-10-19-production-audit.md](./2026-10-19-production-audit.md).
Производство (план → СГП): [2026-10-26-production-audit.md](./2026-10-26-production-audit.md).
Прогон 3 (--full): [2026-10-26-full-audit.md](./2026-10-26-full-audit.md).
Прогон 4 (--full): [2026-11-17-full-audit.md](./2026-11-17-full-audit.md).
Производство + кнопка «в производство»: [2026-12-03-production-audit.md](./2026-12-03-production-audit.md).
Архив + на согласовании + контрагенты: [2026-11-03-archive-approval-counterparties-audit.md](./2026-11-03-archive-approval-counterparties-audit.md).
KP (КП, архив, договор поставки): [2026-11-13-kp-audit.md](./2026-11-13-kp-audit.md).
Форензик целостности плана (A24–A26): [идея](../../ideas/целостность-плана-производства.md) — логи + `plita.db`, 2026-09-21.
GSM High с [2026-08-26-gsm-audit.md](./2026-08-26-gsm-audit.md) перенумерованы (там были свои A1…, конфликт с этим реестром) — колонка Legacy.

Последнее обновление: 2026-12-03 (аудит производство + кнопка «в производство»).

| ID | Scope | Sev | Status | P | Summary | Evidence / notes | Last seen | Legacy |
|----|-------|-----|--------|---|---------|------------------|-----------|--------|
| A1 | layout | Critical | open | P0 | Неявное мутабельное глобальное состояние заказа плит (`PlateMutableRuntime`, `config_and_data`, PEP 562) | Partial, не resolved. `PLATE_RUNTIME_STRICT=raise` по умолчанию `core/plate_runtime_state.py:37-38`, `:171-172`. HTTP isolation `app/middleware/plate_runtime_isolation.py:14-17`. Режим `warn` всё ещё создаёт TLS-пустышку `plate_runtime_state.py:177-188`. `get_current_plate_order()` deprecated, но жив `core/domain/plate_order.py:325`. `core/config_and_data.py:22-28` тянет `get_plate_mutable_runtime`. PEP 562-прокси `PLATES_*` / `apply_to_globals` нет (grep по `config_and_data.py`) | 2026-11-17 | |
| A2 | platform | Critical | open | P0 | In-process state (rate limit, counters) блокирует несколько воркеров | `_SlidingWindowRateLimiter` в памяти `app/security/login_rate_limit.py:49-50`, `:84-85`. Fail-fast только production+single_instance+явный workers>1 `:179-191`. `app/main.py:87-92` — warn, не блок. OCR-двойник `commercial_upload_validation.py:23-28`, `:45` (см. S3) | 2026-11-17 | |
| A3 | kp | High | resolved | — | God-module `CommercialWorkflowService` | 2026-11-13: фасад **907** LOC; `calculate_draft` делегирует `commercial_workflow_service.py:721-722` (было 873) | 2026-11-13 | |
| A4 | kp | High | open | P1 | Толстый API-слой: `commercial.py` разобран; remainder `production.py`. Журнал исключений и дневные документы в роутере | `production.py` **819** LOC, **29** маршрутов. Журнал исключений после сборки глотается `:190-193`. Дневные документы из роутера `:543-631` | 2026-12-03 | |
| A5 | kp | High | open | P1 | Сервисы обходят repository, raw SQL | partial 2026-12-03. `sgp_service.py:5`, SQL `:729-734`. `day_view_service.py` sqlite3 `:231-240`. `delivery_schedule_service.py:6`, `:91-95`, **878** LOC, **24** метода, своего repo нет (`PlanRepository()` `:604`). `shipment_service.py` **1001** LOC, `import sqlite3` `:11`. delivery/readiness/shipment в этом прогоне не смотрели — ID не сужать | 2026-12-03 | |
| A6 | layout | High | open | P1 | Planning импортирует visualization / matplotlib at load | `core/production/planning.py:41-46` импортирует `core.visualization`. `matplotlib.use` `core/visualization/__init__.py:16-18`. Порт `core/ports/visualization.py` есть, обход пакета жив | 2026-12-03 | |
| A7 | platform | High | open | P1 | Неполный DI в FastAPI (фабрики без constructor injection) | `app/dependencies/services.py:123-124` только `db_path`. Репозитории создаёт сам сервис `supply_contract_service.py:159-160` | 2026-11-17 | |
| A8 | layout | Medium | open | — | Параллельные подсистемы планирования | Два календаря: `plan_calendar.py:71` и `plan_distribution_service.py:151`. Живой HTTP: `production_service.py:486-488`. В тело P0/P1 не входит; действия на эту неделю нет | 2026-12-03 | |
| A9 | platform | Medium | open | — | Пустые app-сервисы-реэкспорты | `kp_persistence_service.py`, `rest_matching_service.py` | 2026-08-28 | |
| A10 | bot | Medium | open | — | Legacy-пути бота в persistence планов | `plan_storage.py`; не живой продукт | 2026-08-28 | |
| A11 | kp | Medium | open | — | ArchiveService god-orchestrator | `archive_service.py` **2028** LOC, **64** метода. Split: invoice `:382-686`, specification `:694-911`. Raw SQL в том же ID `:1287-1294`, `:1440-1445`. Не дробить ID | 2026-11-13 | |
| A12 | kp | Medium | open | — | Frontend god-hook мастера КП | `useCommercialOfferWizard.ts` **382** строки, **19** `useMutation` `:68-340`. Split: draft `:68-282` vs plate `:149-209` | 2026-11-13 | |
| A13 | — | — | — | — | **дырка** в нумерации 2026-08-28 — не занимать | | | |
| A14 | layout | Low | open | — | Монолит `core/visualization`, matplotlib `use('Agg')` at import | `core/visualization/__init__.py` | 2026-08-28 | |
| A15 | kp | Low | by-design | — | `owner_user_id` не в policy доступа КП | `offer_access.py:26–32`; [offer-access-policy.md](../architecture/offer-access-policy.md); связано с S1 | 2026-11-13 | |
| A16 | gsm | High | open | P1 | God-сервис жизненного цикла ПЛ (CRUD + confirm + rechain) | `gsm_generation_service.py` **1177** LOC. `:70` generate, `:328` list, `:352` patch, `:455` create, `:538` confirm, `:727` `_rechain_downstream` | 2026-11-17 | gsm-audit A1 |
| A17 | gsm | High | open | P1 | God-модуль `core/gsm/generator.py` | `core/gsm/generator.py` **1533** LOC, **51** top-level `def` (grep). Прежние «59 функций» могли считать вложенные — это не закрытие | 2026-11-17 | gsm-audit A2 |
| A18 | gsm | High | open | P1 | Блокирующий LibreOffice/`soffice` в HTTP (и DoS) | Не плодить второй ID. GSM `gsm_export_service.py:54-70` timeout 120с, `gsm.py:662-672`. Договор `supply_contract_service.py:905-936` timeout 60с. Архив синхронно `archive.py:810-824`, `:844-876`, `:1103-1113` | 2026-11-17 | gsm-audit A3, S1 |
| A19 | gsm | High | open | P1 | Сезонная логика дублируется на фронте, расхождение контракта | `core/gsm/season.py:21-32`. Генерация `gsm_generation_service.py:850-856`. API хвост `gsm_registry_service.py:293-303`. Схема `app/schemas/gsm.py:279-280`. FE `frontend/src/features/gsm/lib/downstreamPreview.ts:33-44` — хвост, не журнал переключений | 2026-11-17 | gsm-audit A4 |
| A20 | gsm | High | open | P1 | Импорт транзакций без unit-of-work | Цикл `gsm_transaction_service.py:82-114`. Commit на строку `gsm_repository.py:388`, `:404-424` | 2026-11-17 | gsm-audit A5 |
| A21 | gsm | Medium | open | — | `gsm_kit_gate` импортирует private `_chain_broken` из overview | `gsm_kit_gate.py:10` import, `:120` use | 2026-09-21 | |
| A22 | kp | High | open | P1 | God-сервис `ProductionCompletionService` + raw sqlite3 | `production_completion_service.py` **~715** LOC. sqlite3 `:4`, `connect` `:127-128`. `complete_day` `:281` | 2026-12-03 | |
| A23 | kp | High | open | P1 | God-module `DeliveryScheduleService` ~878 LOC, ~24 methods | `delivery_schedule_service.py` **878** LOC, **24** метода, `sqlite3.connect` `:75-93`, своего repository нет | 2026-11-17 | |
| A24 | layout | High | open | P1 | `concrete_grade` теряется в пайплайне планирования | Partial, **не закрывать**. Копия марки с реза `viz_modules/layout_sequence/from_plan.py:690`, `:758`, `:962`. Backfill `core/plate_attribution.py:128-130`, `:224`. Тест `test_golden_root_items_carry_cut_grade_not_resolver_default` (`tests/test_layout_hash.py:106-122`). Skip/rescue legacy `day_view` в этом прогоне не читали | 2026-11-17 | |
| A25 | layout | Critical | open | P0 | Сироты/призраки: двойная атрибуция одной геометрии к разным КП (assignment-side vs track-side, нешаренные consumed) | В этом прогоне код открыт (в отличие от 2026-10-26). `core/plate_attribution.py:171-174` и `:431-433`: consumed не шарится между assignment-side и track-side. Два `_pick_best_order` `:67-87`, `:218`, `:350`. Mitigation не снимает корень: `unit_id` `:102-134`, `:478-483` и `from_plan.py:691`; `reconcile_track_items_to_orders` `:575-643`, вызов `core/production/planning.py:217`. `plan_commit.py` pro-rated `:773-776`, orphan pool `:884-895`, rescue silent continue `:646-656`. Тесты `tests/test_plate_attribution_backfill.py`, `tests/test_repair_plan_orphan_197.py` | 2026-11-17 | |
| A26 | layout | High | open | P1 | Слепота детекции surplus: coverage игнорирует пере-покрытие (ILP невиновен — доказано) | **Не закрывать**, но прежняя оговорка «extract_cuts и rescue не открывали» снята: их открыли, дефект на месте. `coverage_verify.py:60` `ok = not missing and not surplus`. ILP по-прежнему `==`. `extract_cuts.py:247-254` только логирует missing. `plan_commit.py:646-656` rescue → warning, commit продолжается | 2026-11-17 | |
| A27 | kp | Medium | open | — | `update_contract_date` пишет в БД в обход `_assert_writer` (supply-contract) | `supply_contract_service.py:529-548` пишет без `_assert_writer`. HTTP-роута нет. Test happy-path ADMIN `tests/test_supply_contract.py:390-394` | 2026-11-13 | |
| A28 | kp | Medium | open | — | ArchiveService обходит SupplyContractService, зовёт SupplyContractRepository | `archive_service.py:543-556`, `:821-823` прямой `SupplyContractRepository` | 2026-11-13 | |
| A29 | production | High | resolved | — | Сборка плана и резерв СГП коммитятся разными соединениями; ошибка компенсации глотается | повторно подтверждено 2026-12-03. Один commit план+СГП `core/production/planning.py:342-385`. Тест `test_sgp_reserve_fail_after_build_compensates_no_plan_plates_not_in_plan`. `set_active` после commit — в A29/A30 не возвращать | 2026-12-03 | |
| A30 | production | High | resolved | — | Переход «плиты в производстве → в плане» не атомарен: `persist` коммитит пометку плит, затем отдельным соединением пишет документ плана; ошибка `return_plan_plates_to_production` глотается | повторно подтверждено 2026-12-03. Плиты и документ плана в одном conn `planning.py:346-385`. `commit_plan_deletion` `plan_storage.py:167-195`. Тест `test_plan_save_fail_after_plate_mark_rolls_back_no_plan_plates_stay_in_production` | 2026-12-03 | |
| A31 | kp | High | open | P1 | Толстый HTTP `archive.py`: карточка КП + договор + promise inline | `archive.py` **1450** LOC, **51** `@router`. Inline supply-contract с `:197`. Promise `:1235-1432` | 2026-11-17 | |
| S1 | kp | High | by-design | — | Менеджер видит чужие КП — общий архив (не IDOR для fix) | `offer_access.py:26-32`; ADR offer-access-policy.md; не IDOR. Связано с A15 | 2026-11-13 | |
| S2 | platform | High | resolved | — | CVE Starlette/FastAPI | `requirements.txt` fastapi==0.141.1; starlette 1.6.0 (`pip show`); `.venv/bin/pip-audit -r requirements.txt` — No known vulnerabilities found, EXIT 0. Регрессии нет | 2026-11-17 | |
| S3 | platform | High | open | P1 | Rate limiting in-process (см. A2) | `commercial_upload_validation.py:23-57`, `:141-142`. Default 0 выключает проверку `core/config/settings.py:150-154`. Вызовы `commercial.py:134`, `:154`, `:250`, `:399`, `:641`. Login limiter — строки A2 | 2026-11-17 | |
| S4 | platform | High | open | P1 | npm audit high | Не повышать до Critical. `npm audit --json` в `frontend/`: critical=0, high=5, moderate=4, total=9. Аудитор зафиксировал exit 0 при наличии advisories (в отчёте 2026-10-26 было exit 1 — счётчики те же, exit записать как в этом прогоне). Прямые: `zod` 4.3.6 (`frontend/package.json:23`, `<4.6.6`), `vite` 8.0.16 (`package.json:34`, `8.0.0–8.1.5`). Транзитивные high: undici `7.0.0–7.30.0`, brace-expansion `<=1.1.20 || 2.0.0–2.1.6`, source-map-js `1.0.0–1.2.1` | 2026-11-17 | |
| S5 | kp | High | open | P1 | OCR / vision во внешние LLM; supply-contract parse обходит `ensure_external_ocr_enabled` и rate limit | `grep ensure_external_ocr|check_commercial_ocr` в `supply_contract_service.py` = 0. HTTP `archive.py:441-447`, `:784-790`, `:923`. Сервис `_parse_upload` → `_recognize_image` → `vision.complete_vision_json` `supply_contract_service.py:449-464`, `:511-524`, `:1352-1356`. Контраст `commercial_upload_validation.py:60-66`, `:141-142`. Логистика по-прежнему без financial aggregate: `tests/test_logistics_api.py:454-489` (403) | 2026-11-17 | |
| S6 | platform | Medium | open | — | SQLite без шифрования at rest | локальный завод | 2026-09-21 | |
| S7 | auth | Medium | open | — | CSP Report-Only + unsafe-inline | `security_headers.py:11–36` | 2026-09-21 | |
| S8 | platform | Medium | open | — | Утечка деталей ошибок в HTTP | `archive.py` голый `detail=str(exc)` напр. `:742`, `:873`, `:908`, `:1130` (архив в прогоне 2026-12-03 не перечитывали). `production.py` `:155`, `:188`, `:222`, `:228`, `:272`, `:278`, `:312`, `:318`, `:817`. Часть 500 — `raise_unexpected_server_error` `app/core/http_errors.py:67-71`. Severity не повышать | 2026-12-03 | |
| S9 | auth | Medium | open | — | CSRF парсит multipart до проверки токена | `app/middleware/csrf.py:41-47`. Загрузки `archive.py:196-202`, `:434-441`, `:777-784`, `:914-921` | 2026-11-13 | |
| S10 | auth | Medium | open | — | Сессия 12ч без refresh-ротации | TTL 12ч `core/config/settings.py:63-67`, без ротации | 2026-10-26 | |
| S11 | auth | Low | by-design | — | CSRF-cookie не HttpOnly (double-submit) | `app/security/csrf.py:21-28`. CSRF-cookie не HttpOnly — ожидаемо | 2026-10-26 | |
| S12 | auth | Low | open | — | Password policy messages на английском | auth schemas | 2026-09-21 | |
| S13 | auth | Low | open | — | `/health` метаданные вне production | `/health` в production без метаданных `health.py:16-19` | 2026-10-26 | |
| S14 | bot | Low | open | — | Legacy bot auth bypass при `BOT_AUTH_ENABLED=false` | `bot_archived/`; не живой контур | 2026-08-28 | |
| S15 | kp | Low | open | — | Draft в sessionStorage (XSS-вектор черновика) | `draftStorage.ts:8`, `:22` sessionStorage. Статус open; severity не повышать | 2026-11-13 | |
| S16 | gsm | High | open | P1 | Импорт без лимита файлов (DoS); per-file 50MB есть | `gsm.py:189-208` список файлов без cap числа. 50 МБ на файл `settings.py:145-148`. Строки без cap `core/gsm/transactions.py:199-202`. Commit строки `gsm_repository.py:404-424` | 2026-11-17 | gsm-audit S2 |
| S17 | kp | Medium | open | — | XLSX import: no magic bytes / no row cap | **supply-contract**: `supply_contract_import.py:35-47`; вход `archive.py:196-202` только cap размера. **DS-половина delivery-schedule не пересматривалась** | 2026-11-13 | |
| S18 | kp | Medium | open | — | Formula injection в генерируемом XLSX | `core/delivery_schedule_xlsx.py` export — значения с `=`, `+`, `-`, `@` | 2026-09-21 | |
| S19 | kp | Medium | open | — | Unbounded PUT batches/items/name | `app/schemas/delivery_schedule.py` — нет `max_length` / `max_items` на PUT payload | 2026-09-21 | |
| S20 | production | High | resolved | — | Клиент сборки плана шлёт `expected_version`, схема `BuildPlanRequest` его отбрасывает; `persist` берёт version из БД | повторно подтверждено 2026-12-03. `BuildPlanRequest.expected_version` `app/schemas/production.py:232`, `production.py:147`. Тест `test_append_stale_expected_version_returns_409_plan_and_plates_unchanged`. `fill_targets` без проверки версии — не переоткрывает S20 | 2026-12-03 | |
| S21 | production | High | resolved | — | `DELETE /plans/{plan_id}` не возвращает плиты в производство; `kp_plates` остаются «в плане». `plan_storage.delete_plan` вызывает `return_plan_plates_to_production`; HTTP-путь — нет. Два commit | повторно подтверждено 2026-12-03. DELETE → `commit_plan_deletion` `production.py:363-369`, `production_service.py:156-163`, `plan_storage.py:167-195`. Тест `test_activate_and_delete_plan` | 2026-12-03 | |
| S22 | kp | High | open | P1 | Legacy PATCH `/offers/{kp_id}/move-to-production` переводит из «в архиве» без оплаты, номера 1С и спецификации; канонический POST архива требует «на согласовании» и все три гейта | `app/services/offers_service.py:151-158`; `app/services/archive_service.py:1103-1113`; `app/api/v1/endpoints/offers.py:73-77`; `app/api/v1/endpoints/archive.py:1251-1255`. Тесты: `tests/test_move_to_production_atomicity.py::test_offers_service_move_to_production_freezes_m` vs `tests/test_specification_archive.py::test_move_to_production_keeps_payment_and_number_and_requires_specification`. Найден в аудите производства+кнопки | 2026-12-03 | |
| Q1 | kp | High | resolved | — | Шесть копий product-type pipeline | `product_draft_config.py:186-353`; `product_draft_handler.py:37` | 2026-11-13 | |
| Q2 | kp | High | resolved | — | Copy-paste HTTP-обработчиков КП | Тонкие handlers `commercial.py:130-176` | 2026-11-13 | |
| Q3 | layout | High | resolved | — | ~720 строк мёртвого кода `build_layout_sequence` | 2026-10-26: builder ~265 строк, хеш `tests/test_layout_hash.py:30-37` | 2026-10-26 | |
| Q4 | kp | Medium | open | — | Пять копий `build_*_preview_metadata` | Семь сборщиков: `commercial_draft_service.py:197`, `:281`, `:354`, `:427`, `:500`, `:570`, `:643`. Свести до следующего типа изделия | 2026-11-13 | |
| Q5 | kp | Medium | resolved | — | Дублирование resolve_wide/unpriced plates | `commercial_plate_resolve.py` `resolve_wide_plates` / `resolve_unpriced_plates`; workflow делегирует | 2026-11-13 | |
| Q6 | layout | Medium | open | — | Две реализации `get_global_calendar_info` | partial 2026-12-03: `plan_calendar.py:71`, `plan_distribution_service.py:151`. **Не закрывать** | 2026-12-03 | |
| Q7 | kp | Medium | open | — | Product-type duplication на фронте | partial `productTypeConfig.ts`; остаток `CalculationResultStep.tsx:55-93` | 2026-11-13 | |
| Q8 | kp | Medium | open | — | God-hook `useCreatePlanWizardState` | `useCreatePlanWizardState` **1300** строк. Split: state+queries / basket / exclusions / build-submit. В тело P1 не входит | 2026-12-03 | |
| Q9 | kp | Medium | open | — | God-component `OfferDetailsDrawer` | **~1783** LOC (было 1773). Split на эту неделю нет | 2026-11-13 | |
| Q10 | kp | Medium | open | — | Слабая типизация production API | `production.py`: 29 маршрутов, 16 с `response_model`, **9** JSON dict без него. Примечание: 3 `FileResponse` и 1 binary `Response` без `response_model` — тот же ID, не новая находка; severity не повышать | 2026-12-03 | |
| Q11 | kp | Medium | open | — | preview: `Any` / `dict[str, Any]` | `commercial_draft_service.py:200-211`, `:284+`; `schemas/commercial.py:321-322` | 2026-11-13 | |
| Q12 | kp | Medium | open | — | ArchiveService скрывает частичные сбои | partial 2026-12-03: список глотает `archive_service.py:1428-1461`; `move_to_production` рейзит `:1103-1138` — ID не закрывать | 2026-12-03 | |
| Q13 | layout | Medium | open | — | Нет прямых тестов `get_global_calendar_info` | mocks в `test_delivery_schedule_service.py`; после консолидации Q6 | 2026-09-21 | |
| Q14 | platform | Low | open | — | Однострочные delegate-обёртки | services | 2026-08-28 | |
| Q15 | layout | Low | open | — | Имя `_merge_plate_texts` вводит в заблуждение | layout utils | 2026-08-28 | |
| Q16 | kp | Low | open | — | `/parse` без `response_model` | `commercial.py:205-210` `/parse` → dict, без `response_model` | 2026-11-13 | |
| Q17 | gsm | Low | open | — | `GsmGenerationError` messages на английском | Свежие строки, раз файл открывали для Q20: `gsm_generation_service.py:121-122`, `:855-856` — `GsmGenerationError` на английском | 2026-11-17 | |
| Q18 | kp | Low | open | — | Подавление `react-hooks/exhaustive-deps` в 10 файлах | partial 2026-12-03: `MoveToProductionDialog.tsx:92`. В `frontend/src/features/production/**` suppressions нет. `CounterpartyAutocomplete.tsx:151`, `:163`. Глобально не закрыто | 2026-12-03 | |
| Q19 | gsm | High | open | P1 | Расхождение округления литров: `Math.round` vs banker's round | FE `downstreamPreview.ts:23` `Math.round(n * 100) / 100`. BE `core/gsm/balance.py:15-17`, `:31-32` `round(..., 2)`. Тест BE `test_burn_for_km_rounds_to_two_decimals` `tests/test_gsm_balance.py:73-77`. FE `downstreamPreview.test.ts:54-55` только `burnForKm(190, 9.4) === 17.86`, границы `*.xx5` нет | 2026-11-17 | gsm-audit Q1 |
| Q20 | gsm | High | open | P1 | Несогласованная обработка битого `season_switches` | Registry глотает `gsm_registry_service.py:356-361`; `switch_season` читает `:343` и пишет `:353`. Генерация рейзит `gsm_generation_service.py:850-858`. Экспорт `gsm_export_service.py:208-215`. Отчёт `gsm_report_service.py:294-301`. Тест только generate: `test_service_generate_invalid_season_switches_setting` `tests/test_gsm_season.py:358-371`. Теста corrupt JSON → switch_season → overwrite нет | 2026-11-17 | gsm-audit Q2 |
| Q21 | gsm | Low | open | — | Две реализации `formatLiters` на фронте GSM | `importReport.ts:28–29` vs `waybillWarnings.ts:80–84` | 2026-08-28 | |
| Q22 | kp | Medium | open | — | Дублирование `is_*_draft` в трёх модулях | Канон `commercial_calculation_service.py:44-64`; копия `commercial_export_service.py:212-234` без `composite_piles`; delegate `commercial_wizard_step_service.py:54-70`. Следствие: `_default_file_types` → `DEFAULT_FILE_TYPES` с `breakdown` вместо `PILE_FILE_TYPES` | 2026-11-13 | |
| Q23 | kp | Medium | open | — | Расхождение оценки дорожек: archive `round` vs production FE `ceil` | partial 2026-12-03: production `Math.ceil` — `productionEstimate.ts:24-25`, `launchBasket.ts:135`, `dueColumn.ts:120`. Archive `round` `archive_service.py:1174-1175` (файл целиком не перечитывали) | 2026-12-03 | |
| Q24 | kp | Medium | open | — | Copy-paste day-document handlers: мёртвый raise после raise_not_found | Мёртвый raise после `raise_not_found` `production.py:595-598`, `:622-625`. Удалить два недостижимых блока | 2026-12-03 | |
| Q25 | kp | Medium | open | — | `has_delivery_schedule` FE badge; list API не отдаёт поле | `ArchiveOfferList.tsx:179`; `types/archive.ts:45`; `schemas/archive.py:29-61` поля нет; grep `app/` `has_delivery_schedule` = 0 | 2026-11-13 | |
| Q27 | kp | Medium | open | — | `produce_by ≤ deliver_from` warning не реализован | schema: только `deliver_from ≤ deliver_to` (`schemas/delivery_schedule.py:55–64`); спека §215–216 | 2026-09-21 | |
| Q28 | kp | Medium | open | — | Три дублирующих SELECT из `kp_plates` | `delivery_schedule_service.py:496–500,682–686,703–707` | 2026-09-21 | |
| Q29 | kp | Medium | open | — | Нет service-тестов import_draft happy-path + GET red | gaps в `test_delivery_schedule_*` | 2026-09-21 | |
| Q30 | kp | Medium | open | — | Unmatched reasons на английском в UI | `delivery_schedule_xlsx.py:65–68`; `DeliveryScheduleEditor.tsx:160–161` | 2026-09-21 | |
| Q31 | kp | Medium | resolved | — | Форма договора: «доверенность» без `poa_number` / `poa_date` (supply-contract) | `SupplyContractFields.tsx:92-110`; тест `SupplyContractDrawer.test.tsx:341-355`. Не переоткрывать | 2026-11-13 | |
| Q32 | kp | Medium | open | — | Мёртвый verify-путь OCR карточки договора | `apply_contract_verify` `core/supply_contract_card_ocr.py:65`; `get_contract_card_verify_prompt` `core/ocr/prompts.py:153`; `already_exists_message` `supply_contract_service.py:1000`; вызовов 0 | 2026-11-13 | |
| Q33 | kp | Medium | open | — | Дубли `extract_contract_fields` / `reread_contract_fields` | `supply_contract_service.py:1345-1371` | 2026-11-13 | |
| Q34 | kp | Medium | open | — | God-component `SupplyContractDrawer` (~741 LOC) | **594** LOC | 2026-11-13 | |
| Q35 | kp | Medium | open | — | FE `SupplyContract` слабее `SupplyContractOut` | `types/supplyContract.ts:21` `status: string` vs `schemas/supply_contract.py:13-19` | 2026-11-13 | |
| Q36 | kp | Medium | resolved | — | Формат даты договора: ISO в drawer vs DD.MM.YYYY в реестре | `formatContractDate` — `SupplyContractDrawer.tsx:349`, `SupplyContractRegistry.tsx:81`. Не переоткрывать | 2026-11-13 | |
| Q37 | kp | Medium | open | — | Нет теста отказа non-writer для `update_contract_date` | `tests/test_supply_contract.py:390-394` только ADMIN; пара A27 | 2026-11-13 | |
| Q38 | kp | Medium | open | — | Enum статусов/скана договора в трёх местах | `core/supply_contract.py:12-19`; `schemas/supply_contract.py:13-20`; `types/supplyContract.ts:1-11` | 2026-11-13 | |
| Q39 | kp | Medium | open | — | Enum kind спецификации (payment/term/delivery) triplicated | `core/specification_text.py:10-12`; `schemas/archive.py:308-309`; `types/archive.ts:239-248`; `SpecificationPanel.tsx:16-33` | 2026-11-13 | |
| Q40 | production | High | open | P1 | Актор аудита производства всегда пустой: код ищет email/login/user_id, в сессии только username и id | Сессия: id/username `auth_repository.py:84-85`. Уже пишут: build `production.py:118-119`; exclusions `:750`. Пустые: `production.py:399`, `:501`, `:682`, `:702`. `production_capacity_service.py:25-35` `_extract_updated_by`. **Не закрывать** | 2026-12-03 | |
| Q41 | kp | Medium | open | — | `move_to_production` требует сохранённую спецификацию сверх спеки on-approval | `archive_service.py:1111-1113`; FE `OfferDetailsDrawer.tsx:138-143`, `:178-184`; тест `tests/test_specification_archive.py:508-526`; on-approval — только `paid_at` + `order_number_1c` | 2026-12-03 | |

## Счётчики (прогон 2 — --full, 2026-09-21)

| Scope | Open P0 | Open P1 |
|-------|---------|---------|
| layout | 1 (A1) | 1 (A6) |
| platform | 1 (A2) | 2 (A7, S3) |
| kp | 0 | 4 (A4, A5, A22, A23) |
| gsm | 0 | 8 (A16–A20, S16, Q19, Q20) |
| auth | 0 | 0 |
| **все open Critical/High** | **2 P0** | **15 P1** (A4, A5, A6, A7, S3, A16–A20, S16, Q19, Q20, A22, A23) |

*После [supply-contract 2026-09-27](./2026-09-27-supply-contract-audit.md): S5 Medium→High P1 → глобально **2 P0 / 16 P1** (+S5); scope **kp** **0 P0 / 5 P1** (A4, A5, A22, A23, S5).*

### Счётчики (supply-contract, 2026-09-27)

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 0 |
| Open P0 / P1 в скоупе | **0 / 2** (A7 platform, S5 kp) |
| Новые ID | A27, Q31–Q38 (Medium) |

### Счётчики (KP + архив, 2026-10-01)

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 0 |
| Подтверждено open | 28 |
| Новые ID | A28, Q39 (Medium) |
| Open P0 / P1 в скоупе | **0 / 3** (A7 platform, S3 platform, S5 kp) |

*Глобальный P0/P1 из прогона 2 и [supply-contract 2026-09-27](./2026-09-27-supply-contract-audit.md) **не пересчитывался**; новых Critical/High нет. A4, A5, A22, A23 остаются open P1 kp без изменения статуса (не проверялись). S5 остаётся High P1 (kp).*

### Счётчики (производство, 2026-10-19)

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 0 |
| Подтверждено open | 12 |
| Новые ID | A29, S20, S21, Q40 |
| Open P0 / P1 в скоупе | **0 / 8** (A4, A5, A6, A22, A29, S20, S21, Q40) |

*Глобальный P0/P1 из прогона 2 и последующих модульных аудитов не пересчитывался. Новые High этого прогона: A29, S20, S21, Q40.*

### Счётчики (производство, план → СГП, 2026-10-26)

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 0 |
| Подтверждено open | 16 |
| Новые ID | A30 (High, P1) |
| Open P0 / P1 в скоупе | **0 / 9** (A4, A5, A6, A22, A29, A30, S20, S21, Q40) |

*Глобальный P0/P1 не пересчитывался; в скоупе новый High A30.*

A18 = gsm LibreOffice+DoS (старые gsm A3+S1). Не плодить второй ID.
A21 (Medium), Q21 (Low) — не входят в P1.
Q26 не занят (пропущен).

Следующий свободный ID: **A31**, **S22**, **Q41**.

### Счётчики (--full, 2026-10-26)

Пересчёт по колонке Status таблицы после правки S4: open + Critical = P0, open + High = P1. Исторические блоки выше не переписывались. Блок «производство, план → СГП» всё ещё перечисляет A29, A30, S20, S21 как open P1; в таблице они resolved и в этот счётчик не входят.

| Scope | Open P0 | Open P1 |
|-------|---------|---------|
| layout | 2 (A1, A25) | 3 (A6, A24, A26) |
| platform | 1 (A2) | 3 (A7, S3, S4) |
| kp | 0 | 5 (A4, A5, A22, A23, S5) |
| gsm | 0 | 8 (A16, A17, A18, A19, A20, S16, Q19, Q20) |
| production | 0 | 1 (Q40) |
| auth | 0 | 0 |
| **все open Critical/High** | **3 P0** | **20 P1** |

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 0 |
| Переоткрыто | 1 (S4, High, P1) |
| Подтверждено open | 35 |
| Без изменения (last_seen не сдвигался) | 6 (A8, A9, A12, A21, A27, A28) |
| Не открывали | 34, включая A25 (open P0) |
| Новые ID | 0 |
| Open P0 / P1 в скоупе | **3 / 20** |

P0: A1, A2, A25. P1: A4, A5, A6, A7, A16, A17, A18, A19, A20, A22, A23, A24, A26, S3, S4, S5, S16, Q19, Q20, Q40.

Прогон 0 ([2026-09-21-full-audit.md](./2026-09-21-full-audit.md)) считал 2 P0 / 15 P1 и не включал A24–A26, S5 и Q40. Сейчас 3 / 20: в реестре учтены A25 (P0), A24 и A26 (P1), S5, Q40, и S4 снова open.

Подтверждено open (35): A1, A2, A4, A5, A6, A7, A11, A16, A17, A18, A19, A20, A22, A23, A24, A26, S3, S5, S8, S9, S10, S13, S15, S16, Q4, Q6, Q8, Q10, Q12, Q17, Q19, Q20, Q23, Q24, Q40.

Отчёт: [2026-10-26-full-audit.md](./2026-10-26-full-audit.md).

Следующий свободный ID: **A31**, **S22**, **Q41**. A13 и Q26 не занимать.

### Счётчики (архив + на согласовании + контрагенты, 2026-11-03)

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 2 (Q31, Q36) |
| Подтверждено open | 20 |
| Новые ID | 2 (A31 High P1, Q41 Medium) |
| Не воспроизвелось | 0 |
| Open P0 / P1 в скоупе | **0 / 3** (S5, A18, A31) |

*Глобальный P0/P1 из прогона --full **не пересчитывался**. A18 scope gsm сохранён (дефект общий); в скоупе kp добавлен High **A31**. S15: note-only, last_seen без смены.*

Подтверждено open (20): A11, A18, A27, A28, S5, S8, S9, S17, Q9, Q12, Q18, Q23, Q25, Q32, Q33, Q34, Q35, Q37, Q38, Q39.

Отчёт: [2026-11-03-archive-approval-counterparties-audit.md](./2026-11-03-archive-approval-counterparties-audit.md).

### Счётчики (kp, 2026-11-13)

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 0 |
| Подтверждено open | 33 |
| Новые ID | 0 |
| Не проверялось | 27 |
| Open P0 / P1 в скоупе | **0 / 6** (A4, A7, A18, A31, S3, S5) |

*Глобальный P0/P1 из прогона --full (2026-10-26) **не пересчитывался** (3 P0 / 20 P1). **A31** (добавлен 2026-11-03) остаётся дополнительным High вне того снимка.*

Подтверждено open (33): A4, A7, A11, A12, A18, A27, A28, A31, S3, S5, S8, S9, S15, S17, Q4, Q7, Q9, Q11, Q12, Q16, Q18, Q22, Q23, Q24, Q25, Q32, Q33, Q34, Q35, Q37, Q38, Q39, Q41.

Отчёт: [2026-11-13-kp-audit.md](./2026-11-13-kp-audit.md).

Следующий свободный ID: **A32**, **S22**, **Q42**. A13 и Q26 не занимать.

### Счётчики (--full, 2026-11-17)

| Scope | Open P0 | Open P1 |
|-------|---------|---------|
| layout | 2 (A1, A25) | 3 (A6, A24, A26) |
| platform | 1 (A2) | 3 (A7, S3, S4) |
| kp | 0 | 6 (A4, A5, A22, A23, A31, S5) |
| gsm | 0 | 8 (A16, A17, A18, A19, A20, S16, Q19, Q20) |
| production | 0 | 1 (Q40) |
| auth | 0 | 0 |
| **все open Critical/High** | **3 P0** | **21 P1** |

| Метрика | Значение |
|---------|----------|
| Закрыто | 0 |
| Открыто (подтверждено) | 25 |
| Новое | 0 |
| Смотрели и не воспроизвели | 0 |
| Не открывали (last_seen без смены) | 51 |
| Open P0 / P1 в скоупе | **3 / 21** |

P0: A1, A2, A25. P1: A4, A5, A6, A7, A16, A17, A18, A19, A20, A22, A23, A24, A26, A31, S3, S4, S5, S16, Q19, Q20, Q40.

Относительно [прогона 3 (2026-10-26)](./2026-10-26-full-audit.md): P1 **20 → 21** — в живой реестр уже входил **A31** (добавлен 2026-11-03); этот прогон подтвердил. **A25** в прогоне 3 код не открывали; здесь подтверждён P0. Новых ID нет. S1 High by-design — не в P1.

Подтверждено open (25): A1, A2, A4, A5, A6, A7, A16, A17, A18, A19, A20, A22, A23, A24, A25, A26, A31, S3, S4, S5, S16, Q17, Q19, Q20, Q40. Плюс **S2** — status `resolved`, last_seen обновлён.

Отчёт: [2026-11-17-full-audit.md](./2026-11-17-full-audit.md).

Следующий свободный ID: **A32**, **S22**, **Q42**. A13 и Q26 не занимать.

### Счётчики (производство + кнопка «в производство», 2026-12-03)

| Метрика | Значение |
|---------|----------|
| Закрыто в скоупе | 0 |
| Подтверждено open | 15 |
| Новые ID | 1 (S22 High P1) |
| Не воспроизвелось | 0 |
| Повторно resolved (не закрытие) | 4 (A29, A30, S20, S21) |
| Open P0 / P1 в скоупе | **0 / 6** (A4, A5, A6, A22, Q40, S22) |

Note: глобальный 3 P0 / 21 P1 от 2026-11-17 не пересчитывался. S22 — новый open High сверх того снимка.

Подтверждено open (15): A4, A5, A6, A8, A22, S8, Q6, Q8, Q10, Q12, Q18, Q23, Q24, Q40, Q41.

Отчёт: [2026-12-03-production-audit.md](./2026-12-03-production-audit.md).

Следующий свободный ID: **A32**, **S23**, **Q42**. A13 и Q26 не занимать.
