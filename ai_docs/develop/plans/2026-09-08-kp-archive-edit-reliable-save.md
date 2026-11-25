# Plan: Архив КП — «Редактировать» всегда сохраняема

**Дата**: 2026-09-08  
**Spec**: [../../specs/kp-archive-edit-reliable-save.md](../../specs/kp-archive-edit-reliable-save.md)  
**Idea**: [../../ideas/kp-archive-edit-reliable-save.md](../../ideas/kp-archive-edit-reliable-save.md)  
**Статус**: PLAN ✅ · IMPLEMENT 🔄 (остановлено перед кодом)

## Overview

Hotfix: кнопка «Сохранить изменения» в конструкторе КП блокируется после первого сохранения в архив, потому что `lastSaveResult` не сбрасывается при правках, F5 или повторном входе через «Редактировать». План: сбрасывать флаг в store при `hydrate-draft` и явно при входе из архива. Без изменений backend, без redesign мастера.

## Architecture Decisions

- **D1.** `hydrate-draft` — единая точка входа данных черновика. Сброс `lastSaveResult` там лечит F5, повторный вход и любые правки, которые заканчиваются hydrate.
- **D2.** «Редактировать» в drawer дополнительно dispatch `set-save-result: null` — явный сброс до/после hydrate, чтобы не зависеть от порядка reducer’ов.
- **D3.** `SaveOfferSection` не меняем: формула disabled остаётся, лечим состояние store.
- **D4.** После save из правки — как сейчас: `reset` + navigate в `/archive`. Повторный save на той же странице возможен только если пользователь не ушёл и снова изменил данные (hydrate сбросит флаг).
- **D5.** Dirty-флаг по действиям, не deep-equality. Локальные `Input` не влияют на disabled; флагируем dirty только после успешной мутации.

## Task List

### Phase 1: Store — сброс флага при hydrate

- [x] **Task 1: `hydrate-draft` сбрасывает `lastSaveResult`**
  - **Description:** В `wizardDraftStore.tsx` в case `"hydrate-draft"` добавить `lastSaveResult: null`. Это лечит F5, повторный вход после save и любые правки, которые приводят к hydrate (скидка, рейс, строки, undo, append).
  - **Acceptance criteria:**
    - [x] После `set-save-result` → `hydrate-draft` state.lastSaveResult === null
    - [x] Существующие тесты hydrate-draft не падают
  - **Verification:**
    - [x] `cd frontend && npm run test -- src/features/commercial-offer/store/wizardDraftStore.test.tsx`
  - **Dependencies:** None
  - **Files likely touched:**
    - `frontend/src/features/commercial-offer/store/wizardDraftStore.tsx`
    - `frontend/src/features/commercial-offer/store/wizardDraftStore.test.tsx`
  - **Estimated scope:** XS

### Phase 2: Entry — явный сброс при входе из архива

- [x] **Task 2: «Редактировать» в drawer сбрасывает save-флаг**
  - **Description:** В `OfferDetailsDrawer.tsx` в `openInConstructor` при `landing === "result"` добавить `dispatch({ type: "set-save-result", payload: null })` до/после `hydrate-draft`. Порядок: сброс → hydrate → set-step result.
  - **Acceptance criteria:**
    - [x] После клика «Редактировать» dispatch вызывается с `set-save-result: null`
    - [x] Порядок dispatch: `set-save-result` → `hydrate-draft` → `set-step result`
    - [x] «(+ Добавить)» не dispatch `set-save-result`
  - **Verification:**
    - [x] `cd frontend && npm run test -- src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`
  - **Dependencies:** Task 1
  - **Files likely touched:**
    - `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx`
    - `frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx`
  - **Estimated scope:** XS

### Phase 3: UI — регрессионный тест кнопки

- [x] **Task 3: `SaveOfferSection` показывает активную кнопку после правки**
  - **Description:** Добавить тест: resume-draft с `resume_kp_id` + `saved_offer`, `lastSaveResult: null` → кнопка «Сохранить изменения» не disabled. После `set-save-result` → disabled. После повторного `hydrate-draft` → снова активна.
  - **Acceptance criteria:**
    - [x] Тест «после hydrate кнопка снова активна» зелёный
    - [x] Существующие тесты SaveOfferSection не падают
  - **Verification:**
    - [x] `cd frontend && npm run test -- src/features/commercial-offer/components/SaveOfferSection.test.tsx`
  - **Dependencies:** Task 1
  - **Files likely touched:**
    - `frontend/src/features/commercial-offer/components/SaveOfferSection.test.tsx`
  - **Estimated scope:** XS

### Checkpoint: после Tasks 1–3

- [x] `cd frontend && npm run test -- src/features/commercial-offer/store/wizardDraftStore.test.tsx src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx src/features/commercial-offer/components/SaveOfferSection.test.tsx`
- [x] `cd frontend && npm run typecheck`
- [ ] Ручной smoke: сценарии 1–5 из спеки

## Risks and Mitigations

| Risk | Impact | Mitigation |
|------|--------|------------|
| Сброс `lastSaveResult` при hydrate скроет карточку результата после save, если пользователь остаётся на итоге | Low | После save из правки уже есть `reset` + navigate в архив. Для create-save карточка результата остаётся до первого hydrate (правки). |
| Локальные правки в Input (скидка, рейс) не включают кнопку до нажатия «Применить» | Low | Так и задумано: dirty только после успешной мутации. Пользователь привыкает к «Применить» → «Сохранить изменения». |
| Смешанное КП с `product_type = "piles"` после hydrate может не попасть на result, если локальный шаг — plates | Med | Hotfix land-on-result уже добавляет `set-step: result` в drawer. Не переоткрываем. |
| Параллельная правка в другой вкладке | Low | MVP не блокирует; последний save перезаписывает (как сейчас). |

## Open Questions

_Нет._ Если потребуется точный dirty-флаг (disabled при повторном save без правок), добавим follow-up.

## Verification Commands

```bash
cd frontend && npm run test -- \
  src/features/commercial-offer/store/wizardDraftStore.test.tsx \
  src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx \
  src/features/commercial-offer/components/SaveOfferSection.test.tsx
cd frontend && npm run typecheck
```

Ручной smoke на живом `./run+logs.sh`:

1. Создать КП → «В архив» → drawer → «Редактировать» → поменять скидку → «Сохранить изменения» (кнопка активна).
2. На итоге поменять целевую сумму → «Применить скидку» → «Сохранить изменения» (повторно активна).
3. F5 на итоге после save → поменять скидку → кнопка активна.
4. «Создать новое КП» → drawer → «Редактировать» → сразу шаг 3, кнопка активна.
5. Mixed КП (плиты + сваи) → «Редактировать» → итог со всеми строками → save.
