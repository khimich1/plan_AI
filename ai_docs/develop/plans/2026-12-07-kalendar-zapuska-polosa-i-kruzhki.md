# Implementation Plan: Календарь запуска — полоса и кружки

**Created:** 2026-12-07
**Status:** код готов, коммит не сделан
**Spec:** [`kalendar-zapuska-polosa-i-kruzhki.md`](../../specs/kalendar-zapuska-polosa-i-kruzhki.md)
**Idea:** [`kalendar-zapuska-polosa-i-kruzhki.md`](../../ideas/kalendar-zapuska-polosa-i-kruzhki.md)
**Total tasks:** 6 (CAL-00 … CAL-05)

Вид ячейки календаря запуска. Корзина, «хватает», допись и карточка дня не переписываются. Коммит — только по просьбе пользователя.

## 1. Цель

Инженер видит дни этого запуска синим фоном и свободные дорожки кружками. В покое в ячейке нет фраз и номеров. Подсказка показывает номер счёта как в `Номер_ЗК` (`469 · 17 м`). Клик по ячейке ставит или снимает старт. Ёмкость открывается из подсказки.

## 2. Что не входит

- `DayDrawer` и подпись «КП {id}» в карточке дня.
- `buildLaunchBasket`, `launchCellPreview`, плашка «хватает», предупреждения, кнопка «Запустить».
- Строка резерва под ячейкой: текст и цвет от даты обещания остаются.
- Новая колонка базы, `delivery_schedule.invoice_number`, приставка к номеру.
- Лента горизонта вместо месяца.

## 3. Факты кода, от которых режутся задачи

Проверено по коду 2026-12-07.

**Номера в дне нет.** `DayPlateInfo` в `app/schemas/production.py` и `frontend/src/features/production/types/production.ts` не содержит `order_number_1c`. Список КП слева это поле уже показывает. `platesOfTrack` в `recordedDayLayers.ts` оставляет только `kpId` и метры. Подпись сетки: `КП ${kpId} · ${meters} м`.

**Откуда взять номер.** Живые плиты дня уже джойнят `KP_offers` в `_load_db_rows_for_plan_day` (`customer_name`, `execution_terms`). Списанные плиты добираются вторым запросом и мета КП читается через `_kp_offer_meta`. Второй сборщик — `aggregate_plates_for_track`. Оба должны положить одно и то же поле, иначе часть дней останется без номера. Пустая строка и отсутствие КП — `null`. Новой колонки нет: в SELECT добавляется существующая `KP_offers.order_number_1c`.

**Полоса шире пунктира.** `launchPreview` пуст без отметок и в режиме дозаполнения, и на день кладётся только `volumeTracks`, пока объём не кончился. Дни корзины без объёма в этот объект не попадают, а по спеке они всё равно синие. Даты нельзя вывести из ключей превью. Хук уже возвращает `launchFillTargets`. Наружу нужна отдельная производная: даты `fillTargets`, и только когда есть отмеченные плиты и это не режим дозаполнения. Иначе пустой список.

**Жест сейчас другой.** Клик по цифре открывает ёмкость и старт не ставит. Кнопка «день старта» висит на каждом допустимом дне. Спека это заменяет: клик по ячейке — старт, «Ёмкость» в подсказке — прежний редактор и тот же `PUT /production/day-capacity`.

**Подсказка должна быть в дереве.** `title` тестом не читается и кнопки в него не положить. Подсказка — состояние ячейки по наведению и по фокусу, с теми же строками, что соберёт чистая функция.

## 4. Порядок

```
CAL-00 номер на плите дня ──► CAL-01 слой хранит номер ──┐
CAL-02 расчёт кружков и строк ──────────────────────────┼──► CAL-03 сетка ──► CAL-05 даты и подзаголовок
CAL-04 даты из хука ────────────────────────────────────┘
```

CAL-00, CAL-02 и CAL-04 друг от друга не зависят. CAL-01 после CAL-00. CAL-03 после CAL-01 и CAL-02. CAL-05 после CAL-03 и CAL-04. `MonthCalendarGrid.tsx` открывает только CAL-03. `useCreatePlanWizardState.ts` открывает только CAL-04.

## 5. Задачи

- [x] **CAL-00.** Номер счёта в плите дня `(type: feat-be, dependsOn: —)`
- [x] **CAL-01.** Слой календаря хранит этот номер `(type: feat-fe, dependsOn: CAL-00)`
- [x] **CAL-02.** Расчёт кружков и строк подсказки `(type: feat-fe, dependsOn: —)`
- [x] **CAL-03.** Ячейка: фон, кружки, клик-старт, подсказка `(type: ui, dependsOn: CAL-01, CAL-02)`
- [x] **CAL-04.** Даты запуска из хука `(type: feat-fe, dependsOn: —)`
- [x] **CAL-05.** Даты до сетки и подзаголовок карточки `(type: ui, dependsOn: CAL-03, CAL-04)`

### CAL-00. Номер счёта в плите дня

**Зачем:** Подсказка не имеет права подставлять `kp_id`. Номер должен приехать с плитой дня из той же колонки, что колонка «Счёт 1С».

**Type:** feat-be. **Scope:** M. **dependsOn:** нет. **parallelSafe:** да, с CAL-02 и CAL-04. **securitySensitive:** нет.

**Приёмка:**
- [x] `DayPlateInfo` на бэкенде и на фронте имеет `order_number_1c: string | null`.
- [x] Оба сборщика `plates_info` заполняют поле из `KP_offers.order_number_1c`. Пробелы обрезаны. Пусто и нет КП — `null`.
- [x] Живой путь (`kp_plates`) и путь списанной плиты отдают одно и то же правило.
- [x] Новой колонки базы нет.

**Проверка:** `pytest tests/test_day_view_service.py -q`

**Файлы:** `app/schemas/production.py`, `app/services/day_view_service.py`, `tests/test_day_view_service.py`, `frontend/src/features/production/types/production.ts`

### CAL-01. Слой календаря хранит этот номер

**Зачем:** Сетка читает уже сжатый слой, не сырой день. Пока в слое только `kpId`, подсказка номер счёта не увидит.

**Type:** feat-fe. **Scope:** S. **dependsOn:** CAL-00. **parallelSafe:** да, с CAL-02 и CAL-04.

**Приёмка:**
- [x] Плита слоя несёт `orderNumber: string | null` рядом с `kpId` и `meters`.
- [x] Пустой `order_number_1c` не заменяется на `kpId`.
- [x] Метры по-прежнему складываются внутри одной дорожки для одного `kpId`.
- [x] Текст ячейки этим шагом не меняется.

**Проверка:** `cd frontend && npm run test -- src/features/production/lib/recordedDayLayers.test.tsx`

**Файлы:** `frontend/src/features/production/lib/recordedDayLayers.ts`, `frontend/src/features/production/lib/recordedDayLayers.test.tsx`, `frontend/src/features/production/components/MonthCalendarGrid.tsx` (тип `LaidPlate`)

### CAL-02. Расчёт кружков и строк подсказки

**Зачем:** Правила S3 и S5 проверяются без сетки. Компонент только рисует результат.

**Type:** feat-fe. **Scope:** S. **dependsOn:** нет. **parallelSafe:** да, с CAL-00 и CAL-04.

**Приёмка:**
- [x] Занято = выполненные + запланированные. Свободно = `max(0, ёмкость − занято)`. Пунктир = `min(volumeTracks, свободно)`, без записи предпросмотра пунктир 0.
- [x] Порядок кружков: зелёные, жёлтые, пунктир, пустые. Пустые добивают ряд до ёмкости.
- [x] Занятых больше ёмкости — все занятые на месте, пустых и пунктира нет. Ёмкость 0 и занято 0 — тире, не кружки. Нерабочий день без записанных дорожек — ни кружков, ни тире. Нерабочий с записью — только эти кружки.
- [x] В одном слое один непустой номер — одна строка, метры сложены. Два пустых номера разных `kpId` — две строки с «—». Строка вида `469 · 17 м` и `— · 3,4 м`. `kp_id` в текст не входит.
- [x] Слова «хватает» и «не хватает» функция не возвращает.

**Проверка:** `cd frontend && npm run test -- src/features/production/lib/calendarCellReadout.test.ts`

**Файлы:** `frontend/src/features/production/lib/calendarCellReadout.ts`, `frontend/src/features/production/lib/calendarCellReadout.test.ts`

### CAL-03. Ячейка: фон, кружки, клик-старт, подсказка

**Зачем:** Это картинка спеки. Расчёт берётся из CAL-02, номер — из слоя CAL-01.

**Type:** ui. **Scope:** M. **dependsOn:** CAL-01, CAL-02. **parallelSafe:** нет.

**Приёмка:**
- [x] В покое нет текста «день старта», «день уже позади заливки», «КП», «дор.», метров и номера. Нет кнопки «i». Нет высоты 8,5 rem и прокрутки списка дорожек.
- [x] День раньше хвоста — фон `#f2f4f7`. День из переданного списка запуска — `#e7f3ff`. Прочий день месяца — белый. Рамка `#175cd3` только у старта. Список дат сетка не вычисляет: пустой список — синего нет.
- [x] Один поздний день в списке не красит промежуток до него.
- [x] Клик по допустимой ячейке ставит и повторно снимает старт. Клик по «Ёмкость» открывает прежний редактор 0–5 и старт не меняет. Сохранение по-прежнему через `onSaveDayCapacity`.
- [x] Подсказка в дереве по наведению и по фокусу. Строки и кнопки — S5 спеки. «Подробнее» вызывает `onOpenDay`. Раньше хвоста кнопки старта нет.
- [x] Доступное имя ячейки содержит дату; у старта — «старт»; раньше хвоста — «день уже позади заливки».
- [x] Строка резерва под ячейкой остаётся.
- [x] Легенда под сеткой — текст S7.

**Проверка:** `cd frontend && npm run test -- src/features/production/components/MonthCalendarGrid.test.tsx src/features/production/lib/recordedDayLayers.test.tsx src/features/production/components/GlobalCalendarView.test.tsx`

**Файлы:** `frontend/src/features/production/components/MonthCalendarGrid.tsx`, `frontend/src/index.css`, `frontend/src/features/production/components/MonthCalendarGrid.test.tsx`, `frontend/src/features/production/lib/recordedDayLayers.test.tsx`, `frontend/src/features/production/components/GlobalCalendarView.test.tsx`

### CAL-04. Даты запуска из хука

**Зачем:** Синяя полоса — дни корзины, включая те, куда объём не дошёл. Ключи `launchPreview` этот набор не покрывают.

**Type:** feat-fe. **Scope:** S. **dependsOn:** нет. **parallelSafe:** да, с CAL-00 и CAL-02.

**Приёмка:**
- [x] Хук отдаёт `launchDates`: даты `launchBasket.fillTargets` по возрастанию, когда отмечены плиты и режим не дозаполнение.
- [x] Без отметок, в режиме дозаполнения и при пустой корзине массив пустой.
- [x] `launchPreview` и состав корзины не меняются.

**Проверка:** `cd frontend && npm run test -- src/features/production/hooks/useCreatePlanWizardState.launchBasket.test.ts`

**Файлы:** `frontend/src/features/production/hooks/useCreatePlanWizardState.ts`, `frontend/src/features/production/hooks/useCreatePlanWizardState.launchBasket.test.ts`

### CAL-05. Даты до сетки и подзаголовок карточки

**Зачем:** Хук уже знает даты, сетка уже умеет их красить. Остаётся проводка и старая фраза карточки.

**Type:** ui. **Scope:** M. **dependsOn:** CAL-03, CAL-04. **parallelSafe:** нет.

**Приёмка:**
- [x] `CreatePlanWizard` сообщает родителю `launchDates` тем же эффектом, что и превью. В режиме дозаполнения уходит пустой список.
- [x] `ProductionPage` держит список и передаёт его в `GlobalCalendarView`, оттуда в сетку.
- [x] Подзаголовок карточки: «Синий день входит в этот запуск. Кружок — дорожка. Рамка — старт.»
- [x] Плашка «хватает» на месте. `buildLaunchBasket` не вызывается из сетки.

**Проверка:** `cd frontend && npm run test -- src/features/production/components/GlobalCalendarView.test.tsx src/features/production/components/CreatePlanWizard.test.tsx` и `cd frontend && npm run typecheck`

Если теста мастера на этот эффект нет, проверка добавляется рядом с уже существующим тестом мастера, без нового сценария запуска.

**Файлы:** `frontend/src/features/production/components/CreatePlanWizard.tsx`, `frontend/src/pages/production/ProductionPage.tsx`, `frontend/src/features/production/components/GlobalCalendarView.tsx`, `frontend/src/features/production/components/GlobalCalendarView.test.tsx`, тест мастера, который уже покрывает превью запуска

## 6. Контрольные точки

### После CAL-00, CAL-01, CAL-02, CAL-04

- [x] `pytest tests/test_day_view_service.py -q` зелёный.
- [x] Тесты слоя, расчёта ячейки и корзины запуска зелёные.
- [x] Промежуточная точка пройдена: ячейка уже новая, синяя полоса приходит списком дат.

### После CAL-03

- [x] Ячейка в тестах сетки совпадает с S1–S5 и S7, кроме подзаголовка карточки.
- [x] Резерв и редактор ёмкости живы.

### После CAL-05

- [x] `cd frontend && npm run typecheck` зелёный.
- [x] Отмеченные плиты красят дни корзины, день без объёма тоже синий, без отметок синего нет.
- [x] Готово к просмотру на странице производства. Код в коммит сам не идёт.

## 7. Риски

| Риск | Влияние | Что делать |
|---|---|---|
| Номер заполнен только на живых плитах, списанные остаются `null` | В подсказке залитого дня тире вместо `469` | CAL-00 закрывает оба сборщика одним правилом и тестом на списанную плиту |
| Ключи превью принимают за дни запуска | Дни корзины без объёма белые | CAL-04 отдаёт даты корзины отдельно. CAL-03 красит только полученный список |
| Подсказка на `title` | Кнопки «Ёмкость» и «Подробнее» некуда положить, тест их не видит | CAL-03 рисует подсказку узлом по наведению и фокусу |
| Клик по ячейке и клик по редактору ёмкости срабатывают вместе | Старт сбрасывается в момент правки ёмкости | Приёмка CAL-03: контрол подсказки и редактор старт не переключают |

## 8. Открытые вопросы

Нет.
