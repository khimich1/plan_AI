# Security audit pack (из того, что уже было в проектах)

Скрипты **не** эксплойты: только проверки. Не делают `down -v`, prune, не открывают порты.

## 1. Хост (майнер / 5432 / ufw) — на VPS `himweb`

Скопировать на сервер и запустить:

```bash
scp ai_docs/develop/handoffs/evidence-2026-09-15-vps-migration/security-audit/audit-host-security.sh himweb:/root/
ssh himweb bash /root/audit-host-security.sh
```

Это те же проверки, что в `evidence-2026-09-14-vps/00-live-snapshot.txt` плюс ufw/fail2ban/SSL/health с миграции.

Ожидаемо на himych: `5432 not listening`, PortBindings `{}`, prod overlay в labels, ufw active, health ok.

## 2. Приложения (pytest, уже в репо)

С ноутбука:

```bash
bash ai_docs/develop/handoffs/evidence-2026-09-15-vps-migration/security-audit/audit-app-security.sh
```

Завод: headers, APP_SECRET_KEY, rate-limit, CSRF, RBAC archive/offers.  
Химия: `backend/tests/test_security.py`, `test_auth.py`.  
Плюс статика: `5432:5432` в base compose обязан перекрываться `docker-compose.prod.yml`.

## 3. Чеклисты и агент

| Файл | Откуда |
|------|--------|
| `security-checklist-chim.md` | `chim_web/.cursor/rules/references/security-checklist.md` |
| `findings-S-registry.txt` | серия S из `plan_web/ai_docs/develop/audits/FINDINGS.md` |
| `/audit auth` | skill `audit-workflow` + агент `security-auditor` |

Код-аудит агентом (не скрипт): в Cursor `/audit auth` по skill `audit-workflow`. Не путать с хостовым bash.
