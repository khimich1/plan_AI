# Spec: Архив КП — «Редактировать» всегда сохраняема (reliable edit)

**Статус**: SPECIFY ✅ · PLAN 🔄  
**Дата**: 2026-09-08  
**Тип**: hotfix поверх [kp-archive-edit-in-constructor.md](./kp-archive-edit-in-constructor.md) + [kp-archive-edit-land-on-result.md](./kp-archive-edit-land-on-result.md)  
**Related**: [kp-multi-nomenclature-append.md](./kp-multi-nomenclature-append.md), [kp-archive-only-save.md](./kp-archive-only-save.md)

## Objective

**Проблема.** После сохранения КП в архив в той же вкладке кнопка **«Сохранить изменения»** становится серой («Сохранено») и больше не включается, даже если менеджер меняет скидку, целевую сумму, рейс или состав. Обновление страницы не помогает — флаг `lastSaveResult` лежит в `sessionStorage`. «Редактировать» из архива в такой вкладке открывает конструктор с уже заблокированным сохранением. Дополнительно, если конструктор стоял на шаге ввода, `hydrate` не поднимает его на `result` — менеджер застревает на шаге 1 с ошибкой «Нельзя перейти дальше…».

**Цель.** Для любого архивного КП кнопка «Редактировать» должна давать предсказуемый путь: **открыть → изменить → сохранить** — в любой момент, независимо от истории вкладки. Повторное сохранение на той же странице возможно, если есть несохранённые правки.

**Пользователь:** менеджер в Archive → drawer КП «в архиве» → конструктор.

**Успех:** менеджер вносит правки в уже сохранённое КП и сохраняет их в **тот же** `kp_id` без перезагрузки вкладки и без обхода через «(+ Добавить)».

---

## ASSUMPTIONS I'M MAKING

1. **Hotfix-only.** Не redesign мастера, не новые API, не правка КП «в работе».
2. **Два входа сохраняются.** «Редактировать» → итог; «(+ Добавить)» → picker / допись.
3. **После save из правки** — возврат в архив и сброс конструктора (как сейчас). Повторный save нужен на случай правки **до** ухода со страницы (или если пользователь остаётся на итоге после создания КП).
4. **Dirty-флаг по действиям.** MVP не делает deep-equality `order_data`. `lastSaveResult` сбрасывается при `hydrate-draft` и при явных действиях, меняющих содержимое (скидка, рейс, строки, целевая сумма).
5. **Без новых npm/pip.** Коммиты только по просьбе. Не убивать `./run+logs.sh`.
6. **Mixed / non-plates.** Логика не зависит от `product_type`; работает для всех шести типов и смешанного КП.

→ Locked для PLAN.

---

## Decisions locked

| # | Тема | Решение |
|---|------|---------|
| **D-hydrate** | `hydrate-draft` | Всегда сбрасывает `lastSaveResult` |
| **D-set-save** | `set-save-result` | Как сейчас: записывает результат успешного save |
| **D-inputs** | Локальные `Input` поля | Не влияют на disabled; флагируем dirty только после успешной мутации (hydrate) |
| **D-drawer** | «Редактировать» | Добавить `dispatch({ type: "set-save-result", payload: null })` до/после hydrate для явного сброса |
| **D-save-ui** | `SaveOfferSection` | `isSubmitDisabled = isPending \|\| (isResumeEdit && savedThisSession) \|\| createAlreadySaved` — без изменений формулы; лечим состояние store |
| **D-landing** | Шаг при входе | Принудительно `result` (hotfix land-on-result) — не переоткрываем |
| **D-mixed** | Смешанное КП | `product_type` последней номенклатуры остаётся; итог и save работают для любого состава |

---

## Problem — current vs desired

### Current flow (broken)

```
Менеджер создал КП → «В архив»
  → saveDraftMutation.onSuccess: dispatch(set-save-result)
  → lastSaveResult != null

Тут же: drawer → «Редактировать»
  → hydrate-draft
  → lastSaveResult НЕ сбрасывается
  → SaveOfferSection:
      isResumeEdit = true
      savedThisSession = true
      isSubmitDisabled = true
      label = "Сохранено" (серое)
  → меняет скидку → кнопка всё ещё серая

F5 → draftStorage.load() → lastSaveResult снова есть → кнопка серая.
```

### Desired flow

```
Drawer → «Редактировать»
  → reset / set-save-result null
  → hydrate-draft (landing result)
  → SaveOfferSection: "Сохранить изменения" (фиолетовая)

Правка скидки → updateMeta + calculate → hydrate-draft
  → lastSaveResult = null
  → кнопка активна

«Сохранить изменения» → saveDraft → set-save-result →
  → если остаёмся на итоге: кнопка "Сохранено" до следующей правки
  → если уходим в архив: reset, следующий вход чистый
```

---

## Root cause chain

| Уровень | Причина | Файл |
|---------|---------|------|
| UI | `SaveOfferSection` блокирует кнопку по `lastSaveResult` / `saved_offer` | `frontend/src/features/commercial-offer/components/SaveOfferSection.tsx` |
| Store | `hydrate-draft` не очищает `lastSaveResult`; `set-save-result` только пишет | `frontend/src/features/commercial-offer/store/wizardDraftStore.tsx` |
| Persistence | `draftStorage` сохраняет `lastSaveResult` в `sessionStorage` | `frontend/src/features/commercial-offer/store/draftStorage.ts` |
| Entry | «Редактировать» делает `hydrate-draft` без сброса флага | `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx` |

---

## User Stories

- Как **менеджер**, после «В архив» могу сразу открыть то же КП через «Редактировать», поменять скидку и сохранить — кнопка не серая.
- Как **менеджер**, могу править состав (добавить/удалить/переименовать строки) и сохранять несколько раз подряд, пока не вышел из конструктора.
- Как **менеджер**, после F5 на итоге архивного КП кнопка «Сохранить изменения» активна, если черновик отличается от сохранённого.
- Как **менеджер**, для смешанного КП (плиты + сваи) «Редактировать» открывает общий итог и сохраняет весь документ.

---

## Tech Stack

| Слой | Стек |
|------|------|
| Frontend | React 19, TypeScript, Vite, Vitest + Testing Library, TanStack Query |
| Store | `wizardDraftStore` (`hydrate-draft`, `set-save-result`, `start-append-cycle`) |
| API | Существующий `POST /api/v1/commercial/archive/{kp_id}/resume`, `POST /api/v1/commercial/drafts/{draft_id}/save` — без изменений |

Backend не трогаем.

## Commands

```bash
cd frontend && npm run test -- \
  src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx \
  src/features/commercial-offer/components/SaveOfferSection.test.tsx \
  src/features/commercial-offer/store/wizardDraftStore.test.tsx \
  src/features/commercial-offer/store/draftStorage.test.ts
cd frontend && npm run typecheck
```

Ручной smoke (на живом `./run+logs.sh`):

1. Создать КП → «В архив» → drawer → «Редактировать» → поменять скидку → «Сохранить изменения» (кнопка активна).
2. На итоге поменять целевую сумму → «Применить скидку» → «Сохранить изменения» (повторно активна).
3. F5 на итоге после save → поменять скидку → кнопка активна.
4. «Создать новое КП» → drawer → «Редактировать» → сразу шаг 3, кнопка активна.
5. Mixed КП (плиты + сваи) → «Редактировать» → итог со всеми строками → save.

## Project Structure

```
frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx
  → openInConstructor: сброс set-save-result при landing === "result"
frontend/src/features/commercial-offer/store/wizardDraftStore.tsx
  → hydrate-draft: lastSaveResult: null
frontend/src/features/commercial-offer/components/SaveOfferSection.tsx
  → без изменений формулы (или точечный комментарий why)
frontend/src/features/commercial-offer/store/draftStorage.test.ts
  → регрессия: round-trip state, lastSaveResult не блокирует после hydrate
frontend/src/features/commercial-offer/components/SaveOfferSection.test.tsx
  → тест: после правки (hydrate) кнопка снова активна
```

## Code Style

- Минимальный diff. Один reducer-чейндж (`hydrate-draft` → `lastSaveResult: null`) + один dispatch в drawer.
- Не менять `mergeWizardStepWithServer` (pin на input-step остаётся).
- Не менять `SaveOfferSection` логику, если достаточно сброса store; если нужно — только комментарий why.
- Русские UI-тексты не менять.

## Testing Strategy

| Уровень | Что проверяем |
|---------|----------------|
| Vitest `wizardDraftStore.test.tsx` | `hydrate-draft` сбрасывает `lastSaveResult` |
| Vitest `SaveOfferSection.test.tsx` | После `hydrate-draft` (или `set-save-result null`) кнопка «Сохранить изменения» активна |
| RTL `OfferDetailsDrawer.test.tsx` | «Редактировать» dispatch: `set-save-result null`, `hydrate-draft`, `set-step result` |
| RTL `CommercialOfferWizard` / `CalculationResultStep` | После `handleDiscountSubmit` → `hydrate-draft` кнопка не disabled |
| Manual | Сценарии 1–5 из Commands |

## Boundaries

- **Always:** `hydrate-draft` очищает `lastSaveResult`; «Редактировать» даёт активную кнопку при наличии правок; save в тот же `kp_id`, статус «в архиве».
- **Ask first:** менять `mergeWizardStepWithServer`; вводить deep-equality diff; менять поведение после save (оставаться на итоге vs уходить в архив); трогать backend.
- **Never:** править КП «в работе»; убирать «(+ Добавить)»; делать инлайн-редактор в drawer; коммитить `pb.db` / `plita.db` / `.env`; убивать `./run+logs.sh`.

## Success Criteria

| # | Критерий |
|---|----------|
| S1 | После «В архив» → «Редактировать» кнопка «Сохранить изменения» активна (не «Сохранено») |
| S2 | После правки скидки / целевой суммы / рейса / строки кнопка остаётся активной или снова становится активной |
| S3 | F5 на итоге архивного КП не приводит к вечно серой кнопке после внесения правок |
| S4 | «Создать новое КП» → «Редактировать» из архива → шаг `result`, кнопка активна |
| S5 | Смешанное КП и mono non-plates (сваи, ФБС, марши, ступени, мостовые) открываются на итоге и сохраняются |
| S6 | После успешного save из правки — возврат в архив, тот же номер КП |
| S7 | `mergeWizardStepWithServer` и глобальный hydrate не ослаблены |
| S8 | Все focused vitest зелёные, `npm run typecheck` чистый |

## Edge cases

| Кейс | Ожидание |
|------|----------|
| Resume error | Ошибка в drawer, dispatch не зовётся, кнопки снова активны |
| Пустой состав | Итог открывается, кнопка активна (backend решит, что писать) |
| Смешанное КП, `product_type = "piles"` | Итог общий, save пишет весь `order_data` |
| Повторный save без изменений | Кнопка «Сохранено» (disabled) — опционально; MVP допускает активную, backend идемпотентно перезапишет то же |
| Параллельная правка в другой вкладке | MVP не блокирует; последний save перезаписывает (как сейчас) |
| F5 после `handleDiscountSubmit`, но до save | `lastSaveResult` сброшен; кнопка активна |

## Out of Scope

- Deep-equality / checksum diff для точного dirty-флага.
- Изменение поведения после save (остаться на итоге вместо архива).
- Правка КП «в работе» / производство.
- Инлайн-редактор в drawer архива.
- Backend: optimistic locking, версии, конфликты.
- UI-редизайн кнопок / новые подписи.

## Open Questions

_Нет блокирующих._ Если потребуется точный dirty-флаг (например, чтобы disabled при повторном save без правок), добавим позже как follow-up.

---

## Связь с предыдущими спеками

- [kp-archive-edit-in-constructor.md](./kp-archive-edit-in-constructor.md) — родительская фича: два входа, read-only итоги, save в тот же `kp_id`.
- [kp-archive-edit-land-on-result.md](./kp-archive-edit-land-on-result.md) — hotfix: принудительный шаг `result` при входе.

Эта спека закрывает **вторую** половину проблемы: не только попасть на итог, но и **сохранить** оттуда в любой момент.
