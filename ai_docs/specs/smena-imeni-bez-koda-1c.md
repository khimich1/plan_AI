# Spec: Смена имени без кода 1С в архиве

> **Источник идеи:** [`ai_docs/ideas/smena-imeni-bez-koda-1c.md`](../ideas/smena-imeni-bez-koda-1c.md)
> **Фаза SDD:** SPECIFY ✅ → PLAN ✅ → IMPLEMENT ✅
> **Статус:** IMPLEMENT. Локально готов 2026-12-21, не закоммичен. План [`../develop/plans/2026-12-21-smena-imeni-bez-koda-1c.md`](../develop/plans/2026-12-21-smena-imeni-bez-koda-1c.md), задачи 1–6 закрыты. D16 условная запись, D17 то же имя — пустая операция.
> **План:** [`ai_docs/develop/plans/2026-12-21-smena-imeni-bez-koda-1c.md`](../develop/plans/2026-12-21-smena-imeni-bez-koda-1c.md)
> **Дата:** 2026-12-21
> **Сужает** D8 «Отвязать нельзя» в [`archive-counterparty-create-and-bind.md`](archive-counterparty-create-and-bind.md) и [`kp-counterparty-bind-on-production.md`](kp-counterparty-bind-on-production.md) только для архивной смены имени без кода. Остальные случаи D8 не переписываются.
> **Рядом, не это:** [`smena-yurlica-v-arhive-bez-dogovora.md`](smena-yurlica-v-arhive-bez-dogovora.md) (смена на другого клиента справочника или с кодом, в том числе без договора), первый занос «Занести контрагента», конструктор «Редактировать»
> **Связанные модули:** `app/services/archive_service.py` (`create_and_bind_counterparty`), `app/schemas/archive.py` (`CreateAndBindCounterpartyRequest`), `core/kp/offers_write.py`, `OfferDetailsDrawer` (`PartySwapForm`)

---

## Assumptions I'm Making

1. **Клиент уже привязан, статус «в архиве».** Кнопка «Сменить юрлицо» есть. Роли те же, что у смены: `admin` и `manager`, запись через `assert_offer_write_access`.
2. **Текущий `POST` без кода не выражает этот случай.** `CreateAndBindCounterpartyRequest.code_1c` сейчас `min_length=1`, пустой код даёт 422. Новый маршрут не нужен: достаточно сделать `code_1c` необязательным и на сервере отличить архивное имя без кода от заноса с кодом.
3. **Первый занос остаётся с кодом.** `_is_first_bind` истинен при «в архиве» и пустом `counterparty_id`. Имя без кода на пустой привязке по-прежнему отказ, строка справочника не появляется.
4. **`update_kp_counterparty` требует целый `counterparty_id`.** Снятие привязки — отдельная узкая запись: SQL NULL, не 0.
5. **`_record_party_swap` рассчитан на новую строку справочника** и при пустой `invoice_sent_counterparty_id` запоминает прежнего клиента, как обычная архивная смена. Имя без кода — не смена на новую карточку, счёт ещё не уходил как исправление. Этот метод не зовём, `new_` и `delta_` не пишем, пустую колонку отправленного клиента не заполняем.
6. **После NULL карточка уже умеет состояние без 1С.** `get_details` отдаёт `invoice_export_block` «Сначала занесите контрагента», экран показывает бейдж и «Занести контрагента». PDF/XLSX при скачивании читают `customer_name`.
7. **Конструктор не трогаем.** Сохранение из «Редактировать» может сменить имя, не снимая `counterparty_id`.
8. **Пустое имя нельзя.** Пробелы после `strip` считаются пустыми. Позже [`kp-ispravlenie-yuridicheskogo-imeni.md`](kp-ispravlenie-yuridicheskogo-imeni.md) отвергает ИНН и код 1С как имя, включая настоящие коды справочника вроде `0Б-000001`: такой POST даёт 422 и не снимает `counterparty_id`. Имя `АЗК212` остаётся допустимым.

→ Если что-то из этого неверно — править spec до кода.

---

## Decisions locked (ideation 2026-12-21)

| # | Тема | Решение |
|---|------|---------|
| D1 | Кто | Менеджер и admin, `assert_offer_write_access` |
| D2 | Где | Только статус «в архиве» |
| D3 | Ввод | Непустое имя, нет выбора из справочника, нет кода |
| D4 | Запись | `customer_name` = имя; `counterparty_id`, `customer_inn`, `customer_kpp` = SQL NULL |
| D5 | Справочник | Не вставлять строку, не выдумывать `code_1c` |
| D6 | После записи | Существующее состояние без 1С: «нет 1С», «Занести контрагента», «Сначала занесите контрагента» |
| D7 | «на согласовании» | Имя без кода не пишет карточку |
| D8 | Первый занос | Путь с настоящим кодом без изменений |
| D9 | Справочник и код | `PATCH` по id и `POST` имя+код как сегодня, включая архив без договора (`d6e6e02`) |
| D10 | Файлы КП | Следующее скачивание читает `customer_name`. Уже скачанные не пересобирать |
| D11 | Счёт, спецификация, производство | Гейты как у любого КП с пустым `counterparty_id` |
| D12 | API | Тот же `POST /archive/{kp_id}/counterparty`, `code_1c` можно не передавать |
| D13 | Конструктор | Не механизм этой смены |
| D14 | Память отправленного клиента | Не звать `_record_party_swap`, не заполнять пустую `invoice_sent_counterparty_id` |
| D15 | Старое D8 | «Отвязать нельзя» сужается только для этого архивного случая |
| D16 | Условная запись | `UPDATE` проходит только если в момент записи статус ещё «в архиве» и `counterparty_id IS NOT NULL`. При `rowcount = 0` карточку перечитывают и отказывают, не снимая привязку. Если карточка есть, а статус или привязка уже другие, это не «КП не найдено». Последовательная проверка сервиса остаётся: имя без кода на «на согласовании» по-прежнему отказ без записи |
| D17 | То же имя | Если имя после `strip` совпало с текущим `KP_offers.customer_name` после `strip`, привязку не снимать и карточку не менять. Вернуть текущие details, как `_same_party` при выборе того же клиента справочника. Отвязка только когда имя действительно сменилось |

---

## Objective

Менеджер на карточке «в архиве» с уже привязанным контрагентом вписывает новое юридическое имя без кода 1С. Следующее скачивание PDF/XLSX коммерческого предложения сразу несёт это имя. Клиента ещё нет в 1С, ждать код не нужно. После записи КП снова без привязки: счёт, спецификация и производство ждут настоящего контрагента.

### User stories

| # | Как менеджер… | Я хочу… | Чтобы… |
|---|---------------|---------|--------|
| US-1 | КП «в архиве», клиент уже есть, нового ещё нет в 1С | вписать имя без кода и подтвердить | следующее КП ушло заказчику с новым именем |
| US-2 | после такой записи | увидеть «нет 1С» и «Занести контрагента» | позже привязать клиента настоящим кодом |
| US-3 | КП «на согласовании» | не сменить имя без кода | карточка не отвязалась после ушедшего счёта |
| US-4 | клиент есть в справочнике или код уже известен | сменить юрлицо как сейчас | выбор и занос с кодом не сломались |
| US-5 | `counterparty_id` пуст | занести клиента как сейчас | первый занос не начал принимать имя без кода |

### Reframed success criteria

Пример ниже — КП «в архиве», `counterparty_id` заполнен. Состав не меняется.

| Требование | Критерий |
|------------|----------|
| «в архиве», имя без кода, без выбора | Ответ 200. `customer_name` новое. `counterparty_id`, `customer_inn`, `customer_kpp` SQL NULL. Число строк `counterparties` то же. Файла `new_` и `delta_` нет. Пустая `invoice_sent_counterparty_id` остаётся пустой |
| После такой записи | `invoice_export_block` = «Сначала занесите контрагента». `export_invoice` 400 с тем же текстом. Статус «в архиве» |
| Потом первый занос с кодом | Как сегодня: карточка привязана, бейдж «нет 1С» снимается |
| «на согласовании», имя без кода | Отказ. Имя, `counterparty_id`, ИНН, КПП прежние. Справочник не растёт. Файла нет |
| «в архиве», то же имя без кода | 200. Карточка прежняя: имя, `counterparty_id`, ИНН, КПП. `invoice_export_block` не «Сначала занесите контрагента» |
| Устаревшее чтение «в архиве» | Если к записи статус уже не «в архиве» или `counterparty_id` уже NULL, привязка и имя не снимаются. Отказ, не «КП не найдено», пока карточка есть |
| Первый занос, `counterparty_id` пуст, кода нет | Отказ. Карточка без привязки, справочник не растёт |
| Пустое имя | Отказ. Карточка прежняя |
| Имя = ИНН или код 1С, код пустой | 422. `counterparty_id`, ИНН, КПП на месте. См. [`kp-ispravlenie-yuridicheskogo-imeni.md`](kp-ispravlenie-yuridicheskogo-imeni.md) |
| `PATCH` по другому `counterparty_id` в архиве | Как сегодня, в том числе без договора |
| `POST` имя+код в архиве | Как сегодня: строка справочника при новом коде, карточка привязана. Сломанное имя справочника чинится по [`kp-ispravlenie-yuridicheskogo-imeni.md`](kp-ispravlenie-yuridicheskogo-imeni.md) |
| Форма в архиве, только имя | «Подтвердить смену» активна, уходит `POST` с именем и без кода |
| Форма в архиве, текущее имя без кода | Кнопка серая, разрушающий `POST` не уходит. Сервер всё равно источник истины |
| Форма на «на согласовании», только имя | Кнопка серая, API не зовётся |
| Форма, имя+код или выбор из справочника | Как сегодня |
| Конструктор «Редактировать» | Не меняется |

---

## Tech Stack

| Слой | Стек |
|------|------|
| Backend | Python 3, FastAPI, Pydantic v2, SQLite |
| Domain | `ArchiveService.create_and_bind_counterparty`, узкая запись снятия привязки |
| Data | Существующие `KP_offers.customer_name`, `counterparty_id`, `customer_inn`, `customer_kpp`. Новых колонок нет |
| Frontend | React 19, TypeScript, Vitest. Карточка `OfferDetailsDrawer`, форма `PartySwapForm` |
| Tests | pytest `tests/`, Vitest карточки |

---

## Commands

```bash
source .venv/bin/activate

pytest tests/test_archive_party_swap.py tests/test_archive_counterparty_bind.py \
  tests/test_archive_invoice_export.py tests/test_archive_directory_contracts.py -q

cd frontend && npm run test -- --run \
  src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx
```

---

## Project Structure

```
ai_docs/ideas/smena-imeni-bez-koda-1c.md
ai_docs/specs/smena-imeni-bez-koda-1c.md     # этот файл

app/schemas/archive.py                        # EXTEND: code_1c необязателен
app/api/v1/endpoints/archive.py               # тот же POST
app/services/archive_service.py               # EXTEND: архив, имя без кода → снять привязку
app/repositories/kp_archive_repository.py     # EXTEND: запись NULL
core/kp/offers_write.py                       # EXTEND: узкая запись снятия привязки

frontend/src/features/commercial-archive/api/archiveApi.ts
frontend/src/features/commercial-archive/hooks/useArchiveQueries.ts
frontend/src/features/commercial-archive/components/OfferDetailsDrawer.tsx
                                              # PartySwapForm: в архиве имя без кода

tests/test_archive_party_swap.py              # EXTEND: архив пишет имя и NULL
tests/test_archive_counterparty_bind.py       # первый занос без кода по-прежнему отказ
frontend/src/features/commercial-archive/components/OfferDetailsDrawer.test.tsx
```

`export_invoice`, спецификация, производство, первый занос, `_is_first_bind` и сохранение конструктора не меняются. Поиск справочника в этой поставке не менялся; точный код 1С добавлен в [`kp-ispravlenie-yuridicheskogo-imeni.md`](kp-ispravlenie-yuridicheskogo-imeni.md).

---

## Data / API impact

Новых маршрутов и колонок нет. Поле ответа не добавляется.

| Вызов | Сейчас | После |
|-------|--------|-------|
| `POST /archive/{kp_id}/counterparty` имя без `code_1c`, «в архиве», клиент привязан | 422 | 200, имя новое, привязка NULL |
| Тот же вызов, то же имя без кода | 422 | 200, карточка прежняя, привязка на месте |
| Тот же вызов на «на согласовании» | 422 | 400, карточка прежняя |
| Тот же вызов, `counterparty_id` пуст | 422 | отказ, первый занос без кода не проходит |
| `POST` имя+код | как сегодня | как сегодня |
| `PATCH` `{ "counterparty_id": … }` | как сегодня | как сегодня |
| `GET` карточки после архивного имени без кода | смена не проходила | `counterparty_id` null, `invoice_export_block` = «Сначала занесите контрагента» |

Тело `POST`: `name` обязателен. `code_1c` можно опустить или передать пустым. ИНН и КПП при имени без кода на карточку не пишутся: реквизиты снимаются вместе с привязкой.

Ключевое условие сервера:

```python
status == "в архиве"
and counterparty_id is not None
and name.strip()
and not (code_1c or "").strip()
```

Тогда пишется имя и SQL NULL, если имя после `strip` отличается от текущего `customer_name`. Совпавшее имя — пустая операция, карточка прежняя. Иначе пустой код — отказ «Наименование и код 1С обязательны», кроме случаев, которые уже отсекает статус.

Запись снятия привязки:

```sql
UPDATE KP_offers
SET counterparty_id = NULL,
    customer_name = ?,
    customer_inn = NULL,
    customer_kpp = NULL
WHERE kp_id = ?
  AND counterparty_id IS NOT NULL
  AND EXISTS (
    SELECT 1 FROM kp_meta
    WHERE kp_meta.kp_id = KP_offers.kp_id
      AND kp_meta.status = 'в архиве'
  )
```

Если строка не обновилась, сервис перечитывает карточку. Нет карточки — «не найдено». Карточка есть, статус или привязка уже другие — отказ без снятия привязки: на «на согласовании» тот же текст «Наименование и код 1С обязательны», иначе `MSG_BIND_ONLY_ARCHIVE` или отказ первого заноса без кода.

---

## Code Style

Снятие привязки живёт рядом с заносом, не внутри `_record_party_swap`.

```python
trimmed_name = (name or "").strip()
trimmed_code = (code_1c or "").strip()
if (
    raw.get("status") == STATUS_ARCHIVE
    and raw.get("counterparty_id") is not None
    and trimmed_name
    and not trimmed_code
):
    current_name = str(raw.get("customer_name") or "").strip()
    if trimmed_name == current_name:
        return self.get_details(kp_id, user=user)
    self._unbind_keeping_customer_name(kp_id, trimmed_name)
    return self.get_details(kp_id, user=user)
```

Запись проходит только при `counterparty_id IS NOT NULL` и статусе `kp_meta` «в архиве».

На экране в архиве подтверждение активно, когда выбран другой клиент справочника, или есть имя и код, или есть непустое имя без выбора и без кода, если оно после `trim` не совпало с текущим `customer_name`. На «на согласовании» имя без кода кнопку не включает и API не зовёт.

---

## Testing Strategy

| Уровень | Что проверяет |
|---------|----------------|
| pytest, архив | Имя без кода пишет `customer_name` и NULL, справочник не растёт, файла нет, `invoice_export_block` «Сначала занесите контрагента», `export_invoice` отказ |
| pytest, согласование | Имя без кода отказ, карточка прежняя |
| pytest, первый занос | После отвязки занос с кодом проходит. Пустой `counterparty_id` без кода по-прежнему отказ |
| pytest, регресс | `PATCH` смены и `POST` имя+код в архиве как сегодня |
| pytest, пустое имя | Отказ, карточка прежняя |
| pytest, то же имя | Имя без кода, совпавшее с текущим, не снимает привязку |
| pytest, устаревшее чтение | `UPDATE` не снимает привязку, если статус уже не архив или `counterparty_id` уже NULL |
| Vitest, архив | Только имя активирует «Подтвердить смену» и вызывает `POST` |
| Vitest, то же имя | Текущее имя без кода кнопку не включает и API не зовёт |
| Vitest, согласование | Только имя API не вызывает |
| Vitest, регресс | Выбор без договора в архиве и ввод кода остаются |

Чужие тесты перевода в производство с датой `15.12.2026` не чинить, если эта правка их не ломала.

---

## Boundaries

- **Always:** в архиве имя без кода пишет имя и снимает привязку SQL NULL; запись только пока статус «в архиве» и `counterparty_id` ещё заполнен; то же имя без кода карточку не меняет; на «на согласовании» имя без кода карточку не пишет; пустое имя отказ; справочник не растёт; код не выдумывается; первый занос с кодом после отвязки работает; выбор из справочника и имя+код как сегодня; сервер проверяет правило без UI; следующее скачивание PDF/XLSX читает `customer_name`.
- **Ask first:** новый маршрут вместо расширения `POST`; заполнять `invoice_sent_counterparty_id` при этой записи; разрешить имя без кода на согласовании.
- **Never:** конструктор как механизм; `counterparty_id = 0`; вставка в `counterparties`; выдуманный `code_1c`; `_record_party_swap` на этом пути; файлы `new_`/`delta_`; правка `export_invoice`, спецификации, производства, поиска, первого заноса, `_is_first_bind`, сохранения конструктора.

Код по этой спеке пишется после плана [`../develop/plans/2026-12-21-smena-imeni-bez-koda-1c.md`](../develop/plans/2026-12-21-smena-imeni-bez-koda-1c.md).

---

## How it works

```
в архиве, counterparty_id заполнен
  → «Сменить юрлицо»
  → выбор другого клиента справочника → сегодняшний PATCH
  → имя и код 1С → сегодняшний POST имя+код
  → имя без выбора и без кода
        → POST с именем, code_1c пуст или нет
        → то же имя после strip: карточка прежняя
        → другое имя: customer_name новое
        → counterparty_id, ИНН, КПП = NULL, только если статус ещё «в архиве» и привязка ещё есть
        → справочник не меняется, файла нет
        → карточка как КП без 1С
        → следующее скачивание PDF/XLSX читает customer_name
        → позже «Занести контрагента» с настоящим кодом

на согласовании
  → имя без кода: форма не шлёт, сервер отказывает, карточка прежняя
  → выбор и имя+код как сегодня
```

Правило включения кнопки в архиве:

```
выбран другой клиент справочника
OR (нет выбора AND непустое имя AND есть код)
OR (в архиве AND нет выбора AND непустое имя AND нет кода AND имя после trim не равно текущему customer_name)
```

На «на согласовании» третья ветка ложна.

---

## Open Questions

Нет.
