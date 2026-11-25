# Handoff: миграция завода + химии NL → РФ VPS himych

> **Дата:** 2026-09-15  
> **Чат:** переезд после майнера на ChemistryBots (см. `2026-09-14-vps-miner-incident.md` в zip `2026-09-14-vps-miner-handoff.zip`)  
> **Статус:** оба сайта **подняты на новом VPS** и проверены по HTTPS с ноутбука через `/etc/hosts`. **DNS ещё старый.** Боты Telegram **не** переносились. Старый NL **не** выключать.  
> **Цель файла:** продолжить cutover (DNS, боты, certbot, выключение NL) без повторной диагностики.  
> **Не коммитить** `.env`, дампы, приватные ключи. Этот handoff секретов не содержит.  
> **Не** клонировать диск ChemistryBots. **Не** `docker compose down -v`. **Не** публиковать `5432`.

Доказательства: [`evidence-2026-09-15-vps-migration/`](evidence-2026-09-15-vps-migration/).

---

## Как стартовать новую сессию

```
Продолжай миграцию VPS himych. Не коммить секреты.

Прочитай:
ai_docs/develop/handoffs/2026-09-15-vps-migration-himych.md
и каталог
ai_docs/develop/handoffs/evidence-2026-09-15-vps-migration/

Контекст завода: .cursor/skills/plan-web-context/SKILL.md
Химия ВНЕ этого репо: локально ~/Code/chim_web, на сервере /opt/chim_web

Уже сделано: чистый Ubuntu на himych, код в /opt, дампы залиты,
завод и химия Up, 5432 закрыт, SSL скопирован, секреты ротированы.
DNS A-записи ещё на 72.56.66.237.

Дальше (уточни у пользователя):
1) переключить A-записи zavodstart.ru и himych.ru на 5.129.200.30
2) проверить с телефона (без /etc/hosts)
3) боты ChemistryBots + interior-studio — отдельным шагом
4) не удалять старый VPS 2–3 дня
```

---

## Инвентарь

| Имя | IP | Hostname | Роль сейчас |
|-----|-----|----------|-------------|
| **ChemistryBots** (NL, старый) | `72.56.66.237` | `5693991-up46917` | прод по DNS; заражён майнером 10 сен; после kill ещё отдаёт сайты |
| **himych** (РФ, новый) | `5.129.200.30` | `msk-1-vm-vbf8` | оба сайта уже крутятся; интернет без hosts сюда не ходит |

SSH с ноутбука (`~/.ssh/config`):

- `ssh timeweb` → старый NL, ключ `id_ed25519_tymeweb_LINUX`
- `ssh himweb` → новый РФ, ключ `id_ed25519_himweb`

Outline VPN ломал SSH на РФ (banner timeout). Для NL VPN может быть нужен; для himweb — прямой маршрут / VPN выкл.

Ресурсы himych: 2 CPU / 4 GB / 50 GB, swap 2G, ufw 22/80/443. Диск после деплоя был ~6.5G/48G.

Домены:

| Домен | Назначение | TLS |
|-------|------------|-----|
| `zavodstart.ru` | завод, SPA `/commercial-offer/` | `/etc/ssl/zavodstart.ru` (Timeweb, до **2026-12-02**) |
| `himych.ru` | химия | Let's Encrypt live, до **2026-11-13**, ECDSA P-256 |
| `химия.рф` | не на регистраторе | не трогали |

Почта `mail@himych.ru`: если MX был на NL — отдельно.

---

## Карта на новом сервере (как сейчас)

```
Интернет :80/:443  (пока DNS старый — трафик на NL)
    └── plan_zavod-frontend (nginx в Docker, порты 80/443)
            ├── zavodstart.ru  → SPA + backend:8000
            └── himych.ru      → chim-nginx:80 (Docker DNS, delayed)
                                      └── chim-frontend:3000 + chim-backend:8000
                                            └── chim-postgres  (только внутри Docker)
```

Пути:

| Что | Новый himych | Старый NL |
|-----|--------------|-----------|
| Завод | `/opt/plan_zavod` | `/plan_zavod` |
| Химия | `/opt/chim_web` | `/opt/chim_web` |
| Данные завода | том `plan_zavod_web_split_data` | тот же имя тома |
| Дамп на сервере | `/root/migrate/` | `/root/migrate/` (источник) |
| Дамп на ноутбуке | `~/migrate-2026-09-15/` | — |

Химия **только** так:

```bash
cd /opt/chim_web
docker compose -f docker-compose.yml -f docker-compose.prod.yml up -d
```

Без `docker-compose.prod.yml` Postgres снова сядет на `0.0.0.0:5432` — вектор майнера.

---

## Что уже сделано

### 1. Новый VPS

- Ubuntu 26.04, reboot, Docker 29.8.0, swap 2G, ufw 22/80/443, fail2ban, sqlite3.
- Каталоги `/opt/plan_zavod`, `/opt/chim_web`, `/etc/ssl/zavodstart.ru`, `/etc/letsencrypt/live/himych.ru`.

### 2. Код с ноутбука (не rsync со старого диска)

```
rsync … ~/Code/plan_web/  himweb:/opt/plan_zavod/
rsync … ~/Code/chim_web/  himweb:/opt/chim_web/
```

Образы Docker собраны заново на himych. `/var/lib/docker` со старого **не** копировали.

### 3. Дампы со старого (не том Postgres)

Снято на NL, скачано на ноутбук, залито на himych `/root/migrate/`:

- завод: `web_split_data.tgz` (~45 МБ) — есть `plita.db`, `pb.db`, `drafts/`, `outputs/`, `plans/`
- химия: `chemistry.sql` (pg_dump `--no-owner --clean --if-exists`, ~1.4 МБ)
- `test_ege.db`, `test_oge.db`, `prepared_lectures.db`, `uploads/`, `backend_data.tgz`
- SSL завода из `/etc/ssl/zavodstart.ru`
- SSL химии: `cp -L` из `/etc/letsencrypt/live/himych.ru` (не симлинки)
- `nginx.himych.conf` (в git завода его не было)
- `.env` обоих проектов (на сервере секреты **ротированы**)

Том Postgres химии **не** копировали: в data dir был бинарь майнера `tool`.

### 4. Завод на himych

- Том восстановлен **до** первого рабочего `up` (`pb.db` 4.6 МБ, `plita.db` 3.8 МБ).
- `APP_SECRET_KEY` сгенерирован скриптом (старые cookie завода недействительны).
- Backend сначала падал: `exec /entrypoint.sh: no such file or directory` из‑за **CRLF** в `docker/entrypoint.sh`. Починили LF, **пересобрали** образ.
- Frontend падал: `host not found in upstream "backend:8000"` и отдельно `chim-nginx`. Nginx переведён на Docker DNS `resolver 127.0.0.11` + `set $api` / `$chim_edge`.
- `APP_SECRET_KEY` добавлен в `docker-compose.split.yml` (`env_file` + `${APP_SECRET_KEY}`), иначе ключ с хоста в контейнер не попадал.

Итог: `GET https://zavodstart.ru/health` → `{"status":"ok"}`. HEAD даёт 405 — так и должно.

### 5. Химия на himych

- `.env` с дампа, `JWT_SECRET` новый, `NEXT_PUBLIC_API_URL=https://himych.ru`, `COOKIE_SECURE=true`.
- Пароль Postgres в `docker-compose.yml` сгенерирован скриптом (не печатался). SQL восстанавливается в **новый** кластер с этим паролем.
- `chim-postgres` → wait healthy → `psql < chemistry.sql` → `up --build` всего стека.
- `5432` на хосте закрыт (`ss` пустой; в `ps` у postgres только `5432/tcp` без HostPort).
- Health: content DBs ege/oge/lectures `exists: true`.
- Лендинг и `/login` открываются через nginx завода (скриншоты в evidence).

### 6. Проверка с ноутбука

В `/etc/hosts` добавлено (пока DNS не сменён):

```
5.129.200.30  zavodstart.ru www.zavodstart.ru himych.ru www.himych.ru
```

Браузер (инкогнито): логин завода, лендинг и логин химии — см. скрины.

---

## Чего не делать

- Не snapshot/rsync `/` и не копировать `/var/lib/docker` со старого.
- Не `docker compose up` химии **только** с `docker-compose.yml`.
- Не `docker compose down -v` / `volume prune` — сотрёт живые данные.
- Не открывать `5432` «на минутку».
- Не считать NL чистым после kill майнера.
- Не оставлять единственную копию дампа только на NL (`~/migrate-2026-09-15` на ноутбуке — держать).

---

## Открыто (следующий чат)

### P0 — DNS cutover

В панели доменов A-записи `zavodstart.ru`, `www`, `himych.ru`, `www` → **`5.129.200.30`**.

После пропагации проверить **с телефона / LTE** (не с ноутбука с hosts):

- `https://zavodstart.ru/commercial-offer/` — логин, архив КП, прайс
- `https://himych.ru/` — лендинг, `/login`, `/zapis`

Затем убрать строки himych/zavodstart из `/etc/hosts` на ноутбуке.

Откат до удаления NL: A-записи снова на `72.56.66.237`. Данные, появившиеся только на РФ, при откате пропадут.

### P1 — боты (когда NL будете гасить)

На старом ещё: `chemistrybots-prepod_bot`, `parent_bot`, `govr_bot` (restart loop, битая SQLite), `interior-studio-bot`.

Порядок: stop на NL → up на himych. Два long-polling с одним токеном конфликтуют. Токены лучше перевыпустить в BotFather. `govr_bot` не поднимать в loop без recover `test_answers.db`.

### P1 — TLS renew

- `himych.ru` Let’s Encrypt до **13 ноября 2026**. На новом сервере нет живого certbot-renew (файлы скопированы как PEM). После DNS — поставить certbot/webroot `/var/www/certbot` или перевыпустить.
- `zavodstart.ru` до **2 декабря 2026** (панель Timeweb).

### P2 — старый сервер

2–3 дня не удалять. Когда DNS и (если нужно) боты стабильны: stop compose на NL, в панели выключить/удалить ChemistryBots. Snapshot NL как «бэкап прода» не использовать.

### P2b — аудит безопасности (скрипты в архиве)

Папка [`evidence-2026-09-15-vps-migration/security-audit/`](evidence-2026-09-15-vps-migration/security-audit/):

```bash
# на himweb
scp …/security-audit/audit-host-security.sh himweb:/root/
ssh himweb bash /root/audit-host-security.sh

# на ноутбуке
bash …/security-audit/audit-app-security.sh
```

Хостовый скрипт — проверки из снимка майнера (5432, PortBindings, процессы) + ufw/fail2ban/SSL.  
Приложенческий — существующие pytest завода/химии. Чеклист химии и серия S из `FINDINGS.md` лежат рядом. Код-аудит агентом: `/audit auth`.

### P3 — код

Локально в `plan_web` **не закоммичено**: `docker-compose.split.yml`, `frontend/nginx.himych.conf`, правки nginx delayed DNS, LF `docker/entrypoint.sh`. Имеет смысл `.gitattributes`: `*.sh text eol=lf`.

`chim_web` `docker-compose.yml` на сервере с **новым** паролем Postgres — в git ноутбука может остаться `pass`. На прод смотреть серверный файл, не коммитить пароли.

---

## Хронология сессии (сжато)

| Когда (MSK) | Что |
|-------------|-----|
| 10:43 | Задача: майнер, переезд на РФ; скрин двух VPS в панели |
| 10:51–11:02 | SSH: `Host` вставили в bash; IP himweb; Outline рвал banner |
| 11:05–11:15 | Подготовка himych (Docker, swap, ufw), проекты в `/opt` |
| 12:11 | rsync кода |
| 12:48–13:04 | Дампы на NL; SSL himych из Let's Encrypt; rsync на ноутбук |
| 13:14 | Дампы на himych |
| 13:16–13:20 | Завод: секрет ротирован, том залит; crashloop frontend+backend |
| 13:25–13:31 | Логи: CRLF entrypoint + nginx upstream; rebuild; health ok |
| 13:36 | Химия Up, 5432 закрыт, content DBs ok |
| 13:39 | curl --resolve оба домена ok |
| 13:47+ | hosts на ноутбуке; скрины логина/лендинга; этот handoff |

---

## Зачем так, а не «перенёс диск»

Майнер зашёл через открытый Postgres (`user`/`pass` на `0.0.0.0:5432`). Бинарь лежал в каталоге данных Postgres. SQL-дамп его не содержит; копия Docker-тома — может. Поэтому химия = `pg_dump`/`psql` в пустой том, завод = tar SQLite, образы собраны из кода с ноутбука.
