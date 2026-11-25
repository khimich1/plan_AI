#!/usr/bin/env bash
# Аудит хоста после майнера / миграции himych.
# Источник: evidence 2026-09-14 (ss 5432, docker inspect, процессы майнера)
#          + чеклист миграции 2026-09-15 (ufw, prod overlay, SSL).
#
# Запуск на VPS:  bash audit-host-security.sh
# Не делает down -v, prune, не открывает порты.

set -u
fail=0
warn=0
pass=0

ok()   { echo "PASS  $*"; pass=$((pass + 1)); }
bad()  { echo "FAIL  $*"; fail=$((fail + 1)); }
note() { echo "WARN  $*"; warn=$((warn + 1)); }

echo "=== host security audit $(date -Is) $(hostname) ==="

echo
echo "--- listening TCP (host) ---"
if command -v ss >/dev/null 2>&1; then
  ss -tlnp 2>/dev/null || ss -tln
else
  note "ss not installed"
fi

echo
echo "--- Postgres 5432 must NOT be on 0.0.0.0 ---"
if ss -tln 2>/dev/null | grep -E '(:|.)5432' | grep -Eq '0\.0\.0\.0:5432|\*:5432|:::5432'; then
  bad "5432 published on all interfaces — vector of 2026-09-10 miner"
elif ss -tln 2>/dev/null | grep -q ':5432'; then
  note "5432 listening but not 0.0.0.0 (check bind address)"
  ss -tln | grep 5432 || true
else
  ok "5432 not listening on host"
fi

echo
echo "--- chim-postgres PortBindings (must be empty) ---"
if command -v docker >/dev/null 2>&1 && docker inspect chim-postgres >/dev/null 2>&1; then
  bindings=$(docker inspect chim-postgres --format '{{json .HostConfig.PortBindings}}')
  echo "PortBindings=$bindings"
  if [ "$bindings" = "{}" ] || [ "$bindings" = "null" ] || [ -z "$bindings" ]; then
    ok "chim-postgres has no host port publish"
  else
    bad "chim-postgres HostConfig.PortBindings not empty: $bindings"
  fi
else
  note "container chim-postgres not found (ok if chemistry is down)"
fi

echo
echo "--- chim compose must include prod overlay in running labels ---"
if command -v docker >/dev/null 2>&1 && docker inspect chim-postgres >/dev/null 2>&1; then
  cfg=$(docker inspect chim-postgres --format '{{index .Config.Labels "com.docker.compose.project.config_files"}}')
  echo "config_files=$cfg"
  if echo "$cfg" | grep -q 'docker-compose.prod.yml'; then
    ok "running stack includes docker-compose.prod.yml"
  else
    bad "prod overlay not in running compose files — 5432 may be published"
  fi
fi

echo
echo "--- ufw ---"
if command -v ufw >/dev/null 2>&1; then
  ufw status | sed -n '1,20p'
  if ufw status 2>/dev/null | grep -qi 'Status: active'; then
    ok "ufw active"
  else
    bad "ufw not active"
  fi
  if ufw status 2>/dev/null | grep -q '5432'; then
    bad "ufw mentions 5432 — should not be allowed from WAN"
  else
    ok "ufw has no 5432 allow rule"
  fi
else
  note "ufw not installed"
fi

echo
echo "--- fail2ban ---"
if command -v fail2ban-client >/dev/null 2>&1; then
  if fail2ban-client status >/dev/null 2>&1; then
    ok "fail2ban responding"
    fail2ban-client status 2>/dev/null | head -20
  else
    note "fail2ban installed but not running"
  fi
else
  note "fail2ban not installed"
fi

echo
echo "--- miner-like processes (names from 2026-09-14 incident) ---"
if pgrep -a -f 'upowerd|xmrig|minerd|kdevtmpfsi|kthreaddw' 2>/dev/null | grep -v grep; then
  bad "suspicious process names present"
else
  ok "no known miner process names"
fi

echo
echo "--- docker ps ---"
if command -v docker >/dev/null 2>&1; then
  docker ps --format 'table {{.Names}}\t{{.Status}}\t{{.Ports}}'
else
  note "docker not installed"
fi

echo
echo "--- SSL private keys not world-readable ---"
for f in /etc/ssl/zavodstart.ru/privkey.pem /etc/letsencrypt/live/himych.ru/privkey.pem; do
  if [ -f "$f" ]; then
    mode=$(stat -c '%a' "$f" 2>/dev/null || stat -f '%OLp' "$f")
    echo "$f mode=$mode"
    case "$mode" in
      600|400) ok "$f permissions $mode" ;;
      *) bad "$f permissions $mode (want 600 or 400)" ;;
    esac
  else
    note "missing $f"
  fi
done

echo
echo "--- sshd: password login ---"
if [ -r /etc/ssh/sshd_config ]; then
  if grep -E '^PasswordAuthentication[[:space:]]+yes' /etc/ssh/sshd_config >/dev/null; then
    note "PasswordAuthentication yes — after keys work, set no"
  else
    ok "PasswordAuthentication is not explicitly yes"
  fi
fi

echo
echo "--- health (local) ---"
if curl -sk --max-time 5 https://127.0.0.1/health 2>/dev/null | grep -q 'status'; then
  ok "zavod https://127.0.0.1/health responds"
else
  note "zavod /health not reachable on 127.0.0.1:443 (stack down or still starting)"
fi
if curl -sf --max-time 5 http://127.0.0.1:8080/health 2>/dev/null | grep -q 'status'; then
  ok "chim http://127.0.0.1:8080/health responds"
else
  note "chim :8080/health not reachable"
fi

echo
echo "=== summary pass=$pass warn=$warn fail=$fail ==="
if [ "$fail" -gt 0 ]; then
  exit 2
fi
exit 0
