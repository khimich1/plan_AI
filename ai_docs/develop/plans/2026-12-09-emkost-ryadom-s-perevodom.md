# Implementation Plan: Ёмкость рядом с переводом

> **Spec:** [`ai_docs/specs/emkost-ryadom-s-perevodom.md`](../../specs/emkost-ryadom-s-perevodom.md)
> **Idea:** [`ai_docs/ideas/emkost-ryadom-s-perevodom.md`](../../ideas/emkost-ryadom-s-perevodom.md)
> **Снимает для «В производство»:** [`ai_docs/specs/zavod-emkost-left-drawer.md`](../../specs/zavod-emkost-left-drawer.md)
> **Дата:** 2026-12-09
> **Статус:** реализовано, vitest и typecheck зелёные. Живой экран в этой сессии не открыт: браузер остановился на входе.
> **Не коммитить** без явной просьбы

## Overview

Календарь «Ёмкость завода» в `MoveToProductionDialog` открывается вместе
с формой. Кнопка «Ёмкость» и второй слой `Drawer` из этого диалога уходят.
График поставок, общий `Drawer`, клетки календаря и бэкенд не меняются.

## Tasks

1. Документы: идея, спека, этот план. Строка-ссылка в шапке
   `zavod-emkost-left-drawer.md`, `obschaya-data-plit-v-proizvodstvo.md`,
   `kalendar-periodov-v-proizvodstvo.md`.
2. Сцена в `MoveToProductionDialog.tsx`: колонка 420px слева, карточка
   формы справа, одна подложка, один Escape. `capacityOpen` убрать.
3. Тесты диалога: календарь виден без клика; Escape закрывает всю сцену;
   клик по дню не пишет срок.

## Out

- `DeliveryScheduleDialog` и `frontend/src/shared/ui/Drawer.tsx`
- Закраска, пулы, жильцы, ручка, запись даты кликом
- Коммит
