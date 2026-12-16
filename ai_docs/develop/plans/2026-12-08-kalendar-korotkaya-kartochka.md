# Implementation Plan: Короткая карточка дня календаря

**Created:** 2026-12-08
**Status:** код готов, коммит не сделан
**Spec:** [`kalendar-zapuska-polosa-i-kruzhki.md`](../../specs/kalendar-zapuska-polosa-i-kruzhki.md) (S5)
**Idea:** [`kalendar-zapuska-polosa-i-kruzhki.md`](../../ideas/kalendar-zapuska-polosa-i-kruzhki.md)
**Total tasks:** 2 (TIP-01 … TIP-02)

Карточка ячейки месяца слишком высокая и открывается сразу. Этот план только укорачивает её и ставит сбоку. Полоса, кружки и жест старта уже сделаны планом 2026-12-07.

## 1. Цель

Карточка показывает дату, строку закрытого дня, «этот запуск займёт K», счета и прежние кнопки. Указатель открывает её после около 300 мс. Фокус клавиатуры открывает сразу. Карточка стоит сбоку от ячейки и не закрывает ряд недели ниже.

## 2. Что не входит

- Математика корзины: `buildLaunchBasket`, `launchCellPreview`, строки резерва.
- Поле счёта `order_number_1c` и его сборка.
- Клик по ячейке, который ставит или снимает старт.
- Подписи `DayDrawer`.
- `PUT /production/day-capacity`.

## 3. Задачи

- [x] **TIP-01.** Строки карточки без лишних фраз `(type: feat-fe, dependsOn: —)`
- [x] **TIP-02.** Показ сбоку: задержка указателя, сразу по фокусу `(type: ui, dependsOn: TIP-01)`

### TIP-01. Строки карточки без лишних фраз

**Зачем:** «День уже позади заливки», «выходной» и «свободно сейчас N из M» дублируют серый фон, пустые кружки и легенду и растягивают карточку.

**Type:** feat-fe. **Scope:** S. **dependsOn:** нет. **parallelSafe:** нет. **securitySensitive:** нет.

**Приёмка:**
- [x] В тексте карточки есть дата, при старте — « · старт этого запуска».
- [x] «День закрыт, ёмкость 0» есть только при ёмкости 0 и нуле занятых.
- [x] «Этот запуск займёт K» есть только при пунктире больше нуля.
- [x] Строк «день уже позади заливки», «выходной» и «свободно сейчас N из M» в карточке нет.
- [x] Счета, слои «залито» / «в плане» и кнопки те же. Доступное имя ячейки по-прежнему содержит «день уже позади заливки» у дня раньше хвоста, и это имя не рисуется.

**Проверка:** `cd frontend && npm run test -- src/features/production/lib/calendarCellReadout.test.ts src/features/production/components/MonthCalendarGrid.test.tsx`

**Файлы:** `frontend/src/features/production/lib/calendarCellReadout.ts`, `frontend/src/features/production/lib/calendarCellReadout.test.ts`, `frontend/src/features/production/components/MonthCalendarGrid.tsx`

### TIP-02. Показ сбоку: задержка указателя, сразу по фокусу

**Зачем:** Карточка всплывает от случайного движения и, стоя под ячейкой, закрывает следующую неделю. Абсолютный блок шириной ячейки переносит каждое слово.

**Type:** ui. **Scope:** S. **dependsOn:** TIP-01. **parallelSafe:** нет. **securitySensitive:** нет.

**Приёмка:**
- [x] Указатель: карточка монтируется примерно через 300 мс покоя на этой ячейке. Уход раньше срока её не открывает. Уход с ячейки и с карточки прячет сразу.
- [x] Переход указателя с ячейки на карточку её не прячет и старт не переключает.
- [x] Фокус клавиатуры показывает ту же карточку сразу.
- [x] Это узел DOM, не атрибут `title`. Ширина около 16 rem. Строка счёта не переносится. Кнопки в один ряд.
- [x] Карточка сбоку: `left: calc(100% + 6px)`, `top: 0`. У последних колонок — с левой стороны ячейки.

**Проверка:** `cd frontend && npm run test -- src/features/production/components/MonthCalendarGrid.test.tsx src/features/production/components/GlobalCalendarView.test.tsx src/features/production/lib/recordedDayLayers.test.tsx` и `cd frontend && npm run typecheck`

**Файлы:** `frontend/src/features/production/components/MonthCalendarGrid.tsx`, `frontend/src/features/production/components/MonthCalendarGrid.test.tsx`, `frontend/src/index.css`
