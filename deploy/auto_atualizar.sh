#!/usr/bin/env bash
# Atualização automática do Sistema Iniciais na VPS.
# Roda de 5 em 5 minutos (cron): se o GitHub (branch master) tem versão nova,
# baixa, reconstrói só o sistema e confere se subiu. Se não subir, volta
# sozinho para a versão anterior. Não mexe nos outros containers da VPS.
# Log: /var/log/sistema-iniciais-update.log
set -uo pipefail

DIR=/opt/sistema-iniciais
LOG=/var/log/sistema-iniciais-update.log

exec 9>/var/lock/sistema-iniciais-update.lock
flock -n 9 || exit 0   # já tem uma atualização em andamento

cd "$DIR" || exit 1
git fetch -q origin master || exit 0

LOCAL=$(git rev-parse HEAD)
REMOTO=$(git rev-parse origin/master)
[ "$LOCAL" = "$REMOTO" ] && exit 0

log() { echo "$(date '+%F %T') $*" >> "$LOG"; }

PERFIL=""
grep -q '^SITE_ADDRESS=.' .env 2>/dev/null && PERFIL="--profile https"
PORTA=$(grep '^APP_PORT=' .env 2>/dev/null | cut -d= -f2)
PORTA=${PORTA:-8090}

subir() { docker compose $PERFIL up -d --build app redis >> "$LOG" 2>&1; }
saudavel() { sleep 25; curl -fsS -m 20 -o /dev/null "http://localhost:$PORTA/login"; }

log "versão nova: ${LOCAL:0:7} -> ${REMOTO:0:7}; atualizando"
git reset -q --hard origin/master
if subir && saudavel; then
  log "ok: no ar em $(cat VERSION 2>/dev/null)"
else
  log "FALHOU: voltando para ${LOCAL:0:7}"
  git reset -q --hard "$LOCAL"
  subir
  saudavel && log "voltou para a versão anterior" || log "ATENÇÃO: sistema fora do ar, veja 'docker logs sistema-iniciais-app-1'"
fi
