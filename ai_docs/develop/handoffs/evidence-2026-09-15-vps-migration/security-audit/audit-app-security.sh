#!/usr/bin/env bash
# Аудит приложений: существующие pytest security-сюиты завода и химии.
# Источник: tests/test_security_headers.py, test_*auth*, test_*csrf*, test_*rate_limit*
#          chim_web/backend/tests/test_security.py, test_auth.py
#
# С ноутбука:
#   bash audit-app-security.sh
#   PLAN_WEB=/path/to/plan_web CHIM_WEB=/path/to/chim_web bash audit-app-security.sh

set -u
PLAN_WEB="${PLAN_WEB:-$HOME/Code/plan_web}"
CHIM_WEB="${CHIM_WEB:-$HOME/Code/chim_web}"
fail=0

run_py() {
  local dir="$1"
  shift
  echo
  echo "=== pytest in $dir ==="
  if [ ! -d "$dir" ]; then
    echo "SKIP  missing $dir"
    return 0
  fi
  (
    cd "$dir" || exit 1
    if [ -x .venv/bin/pytest ]; then
      .venv/bin/pytest "$@"
    elif [ -x venv/bin/pytest ]; then
      venv/bin/pytest "$@"
    else
      pytest "$@"
    fi
  )
}

echo "=== app security tests $(date -Is) ==="

if [ -d "$PLAN_WEB" ]; then
  run_py "$PLAN_WEB" -q --tb=line \
    tests/test_security_headers.py \
    tests/test_settings_app_secret_key.py \
    tests/test_rate_limit_deployment.py \
    tests/test_auth_login_rate_limit.py \
    tests/test_web_login_rate_limit.py \
    tests/test_password_change_rate_limit.py \
    tests/test_csrf.py \
    tests/test_web_logout_csrf.py \
    tests/test_auth_dependencies.py \
    tests/test_offers_authorization.py \
    tests/test_archive_authorization.py \
    tests/test_offers_production_authorization.py \
    tests/test_gsm_auth.py
  rc=$?
  if [ "$rc" -ne 0 ]; then
    fail=$((fail + 1))
  fi
else
  echo "SKIP  PLAN_WEB=$PLAN_WEB"
fi

if [ -d "$CHIM_WEB" ]; then
  run_py "$CHIM_WEB/backend" -q --tb=line \
    tests/test_security.py \
    tests/test_auth.py
  rc=$?
  if [ "$rc" -ne 0 ]; then
    fail=$((fail + 1))
  fi
else
  echo "SKIP  CHIM_WEB=$CHIM_WEB"
fi

echo
echo "=== compose static: Postgres must not be published without prod overlay ==="
for yml in "$CHIM_WEB/docker-compose.yml" /opt/chim_web/docker-compose.yml; do
  [ -f "$yml" ] || continue
  echo "-- $yml"
  if grep -n '5432:5432' "$yml"; then
    echo "INFO  base compose still has 5432:5432 — MUST start with docker-compose.prod.yml (ports: !override [])"
  fi
done
for yml in "$CHIM_WEB/docker-compose.prod.yml" /opt/chim_web/docker-compose.prod.yml; do
  [ -f "$yml" ] || continue
  echo "-- $yml"
  if grep -q 'ports: !override \[\]' "$yml" || grep -q 'ports: !override []' "$yml"; then
    echo "PASS  prod overlay overrides postgres ports to empty"
  else
    echo "FAIL  prod overlay missing ports: !override []"
    fail=$((fail + 1))
  fi
done

echo
if [ "$fail" -gt 0 ]; then
  echo "=== app audit FAILED ($fail groups) ==="
  exit 2
fi
echo "=== app audit OK ==="
exit 0
