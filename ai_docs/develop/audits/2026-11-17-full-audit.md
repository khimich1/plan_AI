# Аудит: --full / весь проект

**Дата**: 2026-11-17
**Скоуп**: живой код `app/`, `core/`, `frontend/src/`, `viz_modules/`; контуры GSM, auth, КП, производство, layout. Не живые и в прогон не входили: `bot/`, `bot_archived/`, `tests/archived/`. Доменные чеклисты применили ревьюеры. Отчёт собран из дельты координатора; код продукта на шаге документации не перечитывался.
**Реестр**: [FINDINGS.md](./FINDINGS.md)
**Прогон 0**: [2026-10-26-full-audit.md](./2026-10-26-full-audit.md)

## Дельта

| ID | Было | Стало | Суть |
|----|------|-------|------|
| A1 | open | open | Partial, не resolved: strict raise по умолчанию, TLS в `warn`, deprecated `get_current_plate_order`, `config_and_data` тянет mutable runtime. `plate_runtime_state.py:37-38`, `:171-188`; isolation `:14-17`; `plate_order.py:325`; `config_and_data.py:22-28` |
| A2 | open | open | In-memory limiter; fail-fast узкий; `main.py:87-92` warn. OCR-двойник `commercial_upload_validation.py:23-28`, `:45` |
| A4 | open | open | `production.py` **705** LOC, **26** `@router`; журнал `:175-186`; дневные документы `:441-528` |
| A5 | open | open | Raw SQL / без repo: `sgp_service`, `day_view_service`, `delivery_schedule_service`, `shipment_service` — строки в реестре. ID не дробить |
| A6 | open | open | `planning.py:42-46` → `core.visualization` at load; `matplotlib.use` `__init__.py:16-18`; порт обойден |
| A7 | open | open | `services.py:123-124` только `db_path`; repos в `supply_contract_service.py:159-160` |
| A16 | open | open | `gsm_generation_service.py` **1177** LOC; generate/list/patch/create/confirm/rechain |
| A17 | open | open | `generator.py` **1533** LOC, **51** top-level `def` (не закрытие) |
| A18 | open | open | `soffice` в HTTP: GSM 120с, договор 60с, архив синхронно — один ID |
| A19 | open | open | Сезон дублирован BE/FE; хвост на фронте не журнал переключений |
| A20 | open | open | Импорт без UoW: цикл `gsm_transaction_service.py:82-114`; commit по строкам |
| A22 | open | open | `production_completion_service.py` **702** LOC + sqlite3 |
| A23 | open | open | `delivery_schedule_service.py` **878** LOC, **24** метода, без repository |
| A24 | open | open | Partial, **не закрывать**. `from_plan.py:690`, `:758`, `:962`; backfill; тест `test_layout_hash.py:106-122`. legacy `day_view` skip/rescue не читали |
| A25 | open | open | **Код открыт в этом прогоне** (в 2026-10-26 не открывали). Нешаренный consumed assignment vs track; корень `plate_attribution.py`, симптомы `plan_commit` |
| A26 | open | open | **Не закрывать**. `extract_cuts` и rescue в `plan_commit` прочитаны — дефект на месте |
| A31 | open | open | `archive.py` **1450** LOC, **51** `@router`; inline supply-contract и promise |
| S3 | open | open | OCR limiter in-process; default 0 выключает; вызовы в `commercial.py` |
| S4 | open | open | npm: critical=0, high=5; exit **0** в этом прогоне; `zod`, `vite` — direct. **До Critical не повышать** |
| S5 | open | open | Договор: нет `ensure_external_ocr`; vision через `archive.py` → сервис; логистика 403 без aggregate |
| S16 | open | open | Импорт GSM: cap на размер файла, не на число файлов |
| Q17 | open | open | Low: `GsmGenerationError` на английском `:121-122`, `:855-856`. В P1 не входит |
| Q19 | open | open | FE Math.round vs BE `round(..., 2)`; нет теста на границе `*.xx5` |
| Q20 | open | open | Битый `season_switches` глотается в registry; нет теста corrupt JSON → overwrite |
| Q40 | open | open | Partial: build/exclusions пишут username; complete/remove/unlink/relink/capacity — пусто. `production_service`/`sgp_service` строки не перечитывали |
| S2 | resolved | resolved | `pip-audit` — No known vulnerabilities, EXIT 0; fastapi 0.141.1 / starlette 1.6.0 |
| *51 ID* | open | open | Код не открывали: статус и `last_seen` не менялись (см. приложение). Это не «unreproduced» |

- Закрыто: 0
- Открыто (подтверждено): 25
- Новое: 0
- Не воспроизвелось: 0 (смотрели и не нашли — таких нет)
- Не открывали: 51 (статус open и last_seen не менялись)

**Открытые P0 / P1 в скоупе**: 3 / 21

| Scope | Open P0 | Open P1 |
|-------|---------|---------|
| layout | 2 (A1, A25) | 3 (A6, A24, A26) |
| platform | 1 (A2) | 3 (A7, S3, S4) |
| kp | 0 | 6 (A4, A5, A22, A23, A31, S5) |
| gsm | 0 | 8 (A16, A17, A18, A19, A20, S16, Q19, Q20) |
| production | 0 | 1 (Q40) |
| auth | 0 | 0 |
| **все open Critical/High** | **3** | **21** |

P0: A1, A2, A25. P1: A4, A5, A6, A7, A16, A17, A18, A19, A20, A22, A23, A24, A26, A31, S3, S4, S5, S16, Q19, Q20, Q40.

Относительно прогона 2026-10-26 счётчик P1 вырос с 20 до 21 только потому, что в живой реестр уже входил A31 (с 2026-11-03), и этот прогон его подтвердил. Новых ID нет. A25 раньше был «не открывали», теперь подтверждённый P0; в старом счётчике 3 P0 он уже был (как open без свежей улики).

## Действия (максимум 8)

1. **[A25]** Снять двойную атрибуцию одной геометрии (assignment-side vs track-side, нешаренный consumed). Корень в `plate_attribution.py`, не в симптомах `plan_commit`.
2. **[A1]** Убрать чтение заказа через TLS/`get_plate_mutable_runtime` и deprecated `get_current_plate_order`. Strict raise уже по умолчанию — этого мало.
3. **[A2]/[S3]** Общий store для rate limit или жёсткий запрет нескольких воркеров во всех окружениях. OCR-limiter при default 0 выключен.
4. **[S5]** `ensure_external_ocr_enabled` и rate limit на parse карточки договора.
5. **[A18]** Вынести `soffice` из потока HTTP (ГСМ, timeout 120с, и PDF договора, timeout 60с).
6. **[S4]** Закрыть npm high, в первую очередь runtime `zod`.
7. **[S16]** Лимит числа файлов в одном импорте ГСМ.
8. **[Q19]** Одно правило округления литров на фронте и в `balance.py`, плюс тест на границе `*.xx5`.

Одной фразой: Q40, A24, A26 и остальные открытые P1 в эти восемь не входят и остаются open.

## Открытые P0 / P1

### [A1] Мутабельное глобальное состояние заказа плит
**Статус**: open
**Улика**: `PLATE_RUNTIME_STRICT=raise` по умолчанию `core/plate_runtime_state.py:37-38`, `:171-172`. HTTP isolation `app/middleware/plate_runtime_isolation.py:14-17`. Режим `warn` — TLS-пустышка `:177-188`. `get_current_plate_order()` жив `core/domain/plate_order.py:325`. `core/config_and_data.py:22-28` → `get_plate_mutable_runtime`. PEP 562-прокси нет.
**Зачем**: Заказ плит всё ещё читается через mutable runtime и deprecated getter, несмотря на strict по умолчанию.

### [A2] In-process rate limit и воркеры
**Статус**: open
**Улика**: `_SlidingWindowRateLimiter` `app/security/login_rate_limit.py:49-50`, `:84-85`; fail-fast `:179-191`; `app/main.py:87-92` warn; OCR `commercial_upload_validation.py:23-28`, `:45`.
**Зачем**: Лимиты и счётчики не переживают несколько процессов; отказ multi-worker срабатывает не везде.

### [A25] Двойная атрибуция одной геометрии
**Статус**: open
**Улика**: В прошлом полном прогоне код не открывали; сейчас открыт. `core/plate_attribution.py:171-174`, `:431-433` — consumed не шарится; два `_pick_best_order` `:67-87`, `:218`, `:350`; mitigation `unit_id`, `reconcile_track_items_to_orders`; `plan_commit.py` pro-rated/rescue/orphan pool; тесты `test_plate_attribution_backfill.py`, `test_repair_plan_orphan_197.py`.
**Зачем**: Одна геометрия может породить сирот и призраков КП из-за раздельной атрибуции.

### [A4] Толстый `production.py`
**Статус**: open
**Улика**: **705** LOC, **26** `@router`; журнал исключений `:175-186`; дневные документы `:441-528`.
**Зачем**: Оркестрация и обработка ошибок сидят в HTTP-слое.

### [A5] Сервисы мимо repository
**Статус**: open
**Улика**: `sgp_service.py` **884+** LOC, SQL `:729-734`; `day_view_service.py` **615**; `delivery_schedule_service.py` **878**, **24** метода, `PlanRepository()` `:604`; `shipment_service.py` **1001**, sqlite3 `:11`.
**Зачем**: Слой доступа к данным размазан по god-сервисам; один ID на связку.

### [A6] Planning тянет matplotlib at import
**Статус**: open
**Улика**: `core/production/planning.py:42-46`; `core/visualization/__init__.py:16-18`; порт `core/ports/visualization.py` обойден.
**Зачем**: Загрузка планирования тащит тяжёлую визуализацию.

### [A7] Неполный DI (договор поставки)
**Статус**: open
**Улика**: `app/dependencies/services.py:123-124` только `db_path`; репозитории в `supply_contract_service.py:159-160`.
**Зачем**: Сервис сам собирает зависимости, тестировать и подменять сложнее.

### [A16] God-сервис жизненного цикла ПЛ
**Статус**: open
**Улика**: `gsm_generation_service.py` **1177** LOC; `:70`, `:328`, `:352`, `:455`, `:538`, `:727`.
**Зачем**: CRUD, confirm и rechain в одном модуле.

### [A17] God-модуль генератора ПЛ
**Статус**: open
**Улика**: `core/gsm/generator.py` **1533** LOC, **51** top-level `def`.
**Зачем**: Монолит генерации без декомпозиции.

### [A18] Блокирующий `soffice` в HTTP
**Статус**: open
**Улика**: GSM `gsm_export_service.py:54-70` (120с), `gsm.py:662-672`; договор `supply_contract_service.py:905-936` (60с); архив `archive.py` синхронные участки.
**Зачем**: Долгие subprocess в request-thread — риск DoS и таймаутов.

### [A19] Сезон: расхождение BE/FE
**Статус**: open
**Улика**: `core/gsm/season.py:21-32`; генерация `:850-856`; API `:293-303`; схема `app/schemas/gsm.py:279-280`; FE `downstreamPreview.ts:33-44` — хвост, не журнал.
**Зачем**: Контракт сезона размазан; фронт не отражает переключения как журнал.

### [A20] Импорт транзакций ГСМ без UoW
**Статус**: open
**Улика**: `gsm_transaction_service.py:82-114`; commit на строку `gsm_repository.py:388`, `:404-424`.
**Зачем**: Частичный commit при сбое середины импорта.

### [A22] God `ProductionCompletionService`
**Статус**: open
**Улика**: **702** LOC; sqlite3 `:4`, `:125`; `complete_day` `:281`.
**Зачем**: Завершение дня и SQL в одном сервисе.

### [A23] God `DeliveryScheduleService`
**Статус**: open
**Улика**: **878** LOC, **24** метода; `sqlite3.connect` `:75-93`; repository нет.
**Зачем**: График поставки — монолит без слоя persistence.

### [A24] Потеря `concrete_grade` в пайплайне
**Статус**: open
**Улика**: `from_plan.py:690`, `:758`, `:962`; backfill `plate_attribution.py:128-130`, `:224`; тест `tests/test_layout_hash.py:106-122`. **day_view skip/rescue не читали; не закрывать.**
**Зачем**: Марка бетона с реза не доходит стабильно до атрибуции/хеша.

### [A26] Surplus и слепота coverage
**Статус**: open
**Улика**: `coverage_verify.py:60`; ILP `==`; `extract_cuts.py:247-254` только missing; `plan_commit.py:646-656` rescue → warning, commit идёт. **extract_cuts и plan_commit rescue прочитаны; дефект на месте; не закрывать.**
**Зачем**: Пере-покрытие не останавливает commit плана.

### [A31] Толстый HTTP `archive.py`
**Статус**: open
**Улика**: **1450** LOC, **51** `@router`; supply-contract с `:197`; promise `:1235-1432`.
**Зачем**: Архив, договор и promise inline в одном роутере.

### [S3] OCR rate limit in-process
**Статус**: open
**Улика**: `commercial_upload_validation.py:23-57`, `:141-142`; settings default 0 `core/config/settings.py:150-154`; вызовы `commercial.py`; связь с A2.
**Зачем**: Лимит выключен по умолчанию и не shared между воркерами.

### [S4] npm audit high
**Статус**: open
**Улика**: critical=0, high=5, moderate=4, total=9, exit 0; прямые `zod`, `vite` в `frontend/package.json`. **До Critical не повышать.**
**Зачем**: Известные high в runtime-зависимостях фронта.

### [S5] OCR договора без guard/limit
**Статус**: open
**Улика**: grep в `supply_contract_service.py` = 0; `archive.py` → vision; контраст с `commercial_upload_validation`; логистика `tests/test_logistics_api.py:454-489` (403).
**Зачем**: Внешний vision на карточке договора без тех же ограничений, что у КП.

### [S16] Импорт ГСМ без cap числа файлов
**Статус**: open
**Улика**: `gsm.py:189-208`; 50 МБ/файл `settings.py:145-148`; строки `transactions.py:199-202`; commit `gsm_repository.py:404-424`.
**Зачем**: Много файлов в одном запросе — DoS.

### [Q19] Округление литров FE vs BE
**Статус**: open
**Улика**: FE `downstreamPreview.ts:23`; BE `balance.py:15-17`, `:31-32`; тесты без границы `*.xx5`.
**Зачем**: Разные правила округления дают расхождение в UI и отчётах.

### [Q20] Битый `season_switches`
**Статус**: open
**Улика**: Registry глотает `gsm_registry_service.py:356-361`; generate рейзит; нет теста corrupt JSON → switch_season → overwrite.
**Зачем**: Тихое перезаписывание настроек при битом JSON.

### [Q40] Пустой актор аудита производства
**Статус**: open
**Улика**: Сессия id/username only; build `production.py:111-113`, exclusions `:648-652` пишут; complete/remove/unlink/relink и capacity — пустые `:297`, `:399`, `:580`, `:600`, `production_capacity_service.py:25-35`. **Partial; `production_service.py` / `sgp_service.py` в этом прогоне не перечитывали.**
**Зачем**: Журнал изменений производства без актора на большинстве операций.

## Приложение

- **Q17** Low: `gsm_generation_service.py:121-122`, `:855-856` — `GsmGenerationError` на английском. В P1 не входит.
- **Не открывали (51)**, status open, `last_seen` без смены: A8, A9, A10, A11, A12, A14, A21, A27, A28, S6, S7, S8, S9, S10, S12, S13, S14, S15, S17, S18, S19, Q4, Q6, Q7, Q8, Q9, Q10, Q11, Q12, Q13, Q14, Q15, Q16, Q18, Q21, Q22, Q23, Q24, Q25, Q27, Q28, Q29, Q30, Q32, Q33, Q34, Q35, Q37, Q38, Q39, Q41.
- **S2**: `pip-audit` чистый, `resolved`, last_seen 2026-11-17.
- **A3, A29, A30**, **S20, S21**, **Q1, Q2, Q3, Q5, Q31, Q36** и прочие `resolved` из списка «не трогать» не переоткрывались.
- **S1, A15, S11**: by-design; last_seen не двигали. Общий архив КП — не IDOR.
- Без Health Score. Без предложения чинить в этом чате.