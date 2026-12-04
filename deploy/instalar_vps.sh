#!/usr/bin/env bash
# Instala o Sistema Iniciais numa VPS Ubuntu/Debian. Rode como root:
#   curl -fsSL https://raw.githubusercontent.com/FolhaTech/sistema-iniciais/master/deploy/instalar_vps.sh | bash
# Os segredos são digitados AQUI, no terminal da VPS (nada passa por chat).
set -euo pipefail

DIR=/opt/sistema-iniciais
REPO=https://github.com/FolhaTech/sistema-iniciais.git

if [ "$(id -u)" -ne 0 ]; then echo "Rode como root."; exit 1; fi

echo "==> Instalando Docker e git..."
apt-get update -y
apt-get install -y git curl ca-certificates
if ! command -v docker >/dev/null 2>&1; then curl -fsSL https://get.docker.com | sh; fi

echo "==> Baixando o sistema em $DIR..."
if [ -d "$DIR/.git" ]; then git -C "$DIR" pull --ff-only; else git clone "$REPO" "$DIR"; fi
cd "$DIR"

if [ ! -f .env ]; then
  echo "==> Configuração (digite os valores; a senha não aparece na tela)"
  read -r -p "GEMINI_API_KEY: " GEMINI_API_KEY < /dev/tty
  read -r -p "Usuário administrador (APP_USERNAME): " APP_USERNAME < /dev/tty
  read -r -s -p "Senha do administrador (APP_PASSWORD): " APP_PASSWORD < /dev/tty; echo
  read -r -p "Domínio do site (ex: peticoes.seudominio.com.br) ou Enter para usar só o IP: " SITE_ADDRESS < /dev/tty
  SECRET_KEY=$(head -c 32 /dev/urandom | od -An -tx1 | tr -d ' \n')
  umask 077
  {
    echo "GEMINI_API_KEY=$GEMINI_API_KEY"
    echo "APP_USERNAME=$APP_USERNAME"
    echo "APP_PASSWORD=$APP_PASSWORD"
    echo "SECRET_KEY=$SECRET_KEY"
    # cookie "Secure" só funciona em HTTPS: sem domínio (acesso por http://IP) o login nunca "pega"
    if [ -n "$SITE_ADDRESS" ]; then echo "APP_ENV=production"; else echo "APP_ENV=http"; fi
    [ -n "$SITE_ADDRESS" ] && echo "SITE_ADDRESS=$SITE_ADDRESS"
  } > .env
  echo ".env criado."
else
  echo "==> .env já existe; mantido."
fi

echo "==> Subindo o sistema..."
set -a; . ./.env; set +a
if [ -n "${SITE_ADDRESS:-}" ]; then
  # com domínio: liga também o Caddy (HTTPS automático; precisa das portas 80/443 livres)
  docker compose --profile https up -d --build
  echo "Pronto. Abra: https://$SITE_ADDRESS"
else
  docker compose up -d --build
  echo "Pronto. Abra: http://$(curl -fsS https://api.ipify.org || echo SEU-IP):${APP_PORT:-8090}"
fi
echo "Para atualizar depois: cd $DIR && git pull && docker compose up -d --build"
