# Evidence pack — миграция завода + химии на VPS himych

Снято **2026-09-15** (MSK). Источник истины по шагам: `../2026-09-15-vps-migration-himych.md`.

Секреты (`.env`, пароли Postgres/JWT, приватные ключи, CSRF cookie) **не** входят в этот каталог.

| Файл | Что внутри |
|------|------------|
| `00-timeweb-panel-two-vps.png` | Скрин панели Timeweb: старый NL `ChemistryBots` и новый РФ `himych` (старт сессии) |
| `01-zavodstart-login.png` | `https://zavodstart.ru/commercial-offer/login` с ноутбука через `/etc/hosts` → `5.129.200.30` |
| `02-himych-landing.png` | `https://himych.ru/` лендинг на новом VPS |
| `03-himych-login.png` | `https://himych.ru/login` кабинет ученика на новом VPS |
| `04-curl-health-sanitized.txt` | curl health/HTTPS с `himweb` без Set-Cookie |
| `05-docker-ps-new-vps.txt` | Итоговое состояние контейнеров на `msk-1-vm-vbf8` |
| `06-code-changes.txt` | Файлы в `plan_web`, которые правили в этой сессии |
| `security-audit/` | Скрипты и чеклисты аудита безопасности (хост + pytest + реестр S) |
