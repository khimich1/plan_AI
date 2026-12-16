# Spec: Ёмкость рядом с переводом

> **Источник:** [`ai_docs/ideas/emkost-ryadom-s-perevodom.md`](../ideas/emkost-ryadom-s-perevodom.md)
> **План:** [`ai_docs/develop/plans/2026-12-09-emkost-ryadom-s-perevodom.md`](../develop/plans/2026-12-09-emkost-ryadom-s-perevodom.md)
> **Дата:** 2026-12-09
> **Статус:** accepted
> **Снимает** для `MoveToProductionDialog` открытие по кнопке из
> [`zavod-emkost-left-drawer.md`](zavod-emkost-left-drawer.md).
> График поставок живёт по той спеке.
> Клетки календаря не пересматривает:
> [`obschaya-data-plit-v-proizvodstvo.md`](obschaya-data-plit-v-proizvodstvo.md),
> [`kalendar-periodov-v-proizvodstvo.md`](kalendar-periodov-v-proizvodstvo.md).

---

## Objective

Менеджер открывает «В производство» и сразу видит слева загрузку завода,
справа срок и список КП. Оба слоя кликабельны. Отдельной кнопки «Ёмкость» нет.

### User stories

| # | Как менеджер… | Я хочу… | Чтобы… |
|---|----------------|---------|--------|
| US-1 | открыл «В производство» | видеть календарь завода сразу | не нажимать отдельную кнопку перед датой |
| US-2 | календарь уже открыт | править срок, галочки, «Закрепить срок» и «Перевести в производство» | дата и свободные дорожки были одним экраном |
| US-3 | закрываю крестиком, «Отмена», Escape или затемнением | закрыть и календарь, и форму | не закрывать их по очереди |
| US-4 | кликнул день в календаре | увидеть жильцов недели | поле «Срок выполнения» не переписалось |

### Acceptance criteria

- [x] При `open` календарь `promise-period-calendar`, жильцы и ручка уже на экране. Кнопки с именем «Ёмкость» нет.
- [x] Пока котировка считается, слева короткий статус, справа прежний спиннер формы.
- [x] Поле, «Закрепить срок», «Отмена» и «Перевести в производство» нажимаются, пока календарь виден.
- [x] Escape, крестик карточки, «Отмена» и клик по затемнению вызывают закрытие всей сцены. Крестика у колонки календаря нет.
- [x] Если открыто окно «Поставить», Escape и его «Отмена» закрывают только его.
- [x] Клик по дню не меняет значение поля срока.
- [x] `DeliveryScheduleDialog` и `Drawer` без изменений: кнопка «Ёмкость» там остаётся.

---

## Commands

```bash
cd frontend && npm run test -- --run \
  src/features/commercial-archive/components/MoveToProductionDialog.test.tsx
cd frontend && npm run typecheck
```

---

## Project Structure

```
frontend/src/features/commercial-archive/components/MoveToProductionDialog.tsx
frontend/src/index.css                         # сцена .move-prod-stage
frontend/src/features/delivery-schedule/       # не менять
frontend/src/shared/ui/Drawer.tsx              # не менять
```

Колонка 420px, как прежний drawer этого диалога. Карточка формы — те же
ширина 560px, скругление и тень, что у `Modal`. Одна подложка на всю сцену,
`z-index` сцены 1000. Окно «Поставить» остаётся выше, у него `z-index` 1100.

---

## Boundaries

**Always:** клик по дню не пишет срок; график поставок не трогать; общий `Drawer` не менять.

**Ask first:** тот же жест в графике поставок; запись даты кликом по дню.

**Never:** оставлять второй полноэкранный слой drawer поверх формы.

---

## Success Criteria

1. Открытый диалог показывает календарь и форму одновременно, оба кликабельны.
2. Кнопки «Ёмкость» в этом диалоге нет.
3. Vitest `MoveToProductionDialog.test.tsx` зелёный.
