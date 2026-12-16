#!/usr/bin/env bash
# SamDPI sifat botini serverning o'zida (Ubuntu/Debian) to'liq avtomatik deploy qiladi.
#
# Loyiha papkasida:
#   ./deploy.sh
#
# Yangilash ham shu buyruq: papka git repo bo'lsa, kodni avval GitHub'dan tortadi.
#
# Barcha sozlamalar .env dan olinadi. .env bo'lmasa, skript shablonini yaratib to'xtaydi:
# BOT_TOKEN va ADMIN_IDS ni to'ldirib, qayta ishga tushiring.

set -euo pipefail

main() {
  APP_NAME="sifatbot"
  APP_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
  RUN_USER="$(id -un)"
  TIMEZONE="Asia/Tashkent"
  SUDO=""; [[ $(id -u) -ne 0 ]] && SUDO="sudo"

  cd "$APP_DIR"

  # ---------- tizim paketlari ----------
  info "Tizim paketlari"
  local need=()
  command -v curl >/dev/null || need+=(curl ca-certificates)
  command -v git  >/dev/null || need+=(git)
  [[ -e "/usr/share/zoneinfo/$TIMEZONE" ]] || need+=(tzdata)
  if [[ ${#need[@]} -gt 0 ]]; then
    $SUDO apt-get update -qq
    $SUDO env DEBIAN_FRONTEND=noninteractive apt-get install -y -qq "${need[@]}" >/dev/null
  fi
  ok "Paketlar tayyor"

  # ---------- uv ----------
  info "uv"
  UV="$(command -v uv || true)"
  if [[ -z "$UV" ]]; then
    [[ -x "$HOME/.local/bin/uv" ]] || curl -LsSf https://astral.sh/uv/install.sh | sh >/dev/null
    UV="$HOME/.local/bin/uv"
  fi
  ok "uv: $("$UV" --version)"

  # ---------- kodni yangilash ----------
  if [[ -d .git ]]; then
    info "GitHub'dan yangilanishlarni tortish"
    git pull --ff-only || warn "git pull bajarilmadi, mavjud kod bilan davom etaman"
  fi

  # ---------- .env ----------
  info ".env sozlamalari"
  setup_env
  ok ".env tayyor"

  # ---------- kutubxonalar ----------
  info "Kutubxonalarni o'rnatish"
  "$UV" sync --frozen --no-dev -q
  ok "Kutubxonalar o'rnatildi"

  # ---------- systemd ----------
  info "systemd xizmati"
  $SUDO tee "/etc/systemd/system/${APP_NAME}.service" >/dev/null <<EOF
[Unit]
Description=SamDPI talim sifati Telegram bot
After=network-online.target
Wants=network-online.target

[Service]
User=${RUN_USER}
WorkingDirectory=${APP_DIR}
ExecStart=${UV} run --frozen --no-dev bot.py
Restart=always
RestartSec=5
Environment=PYTHONUNBUFFERED=1
Environment=TZ=${TIMEZONE}

[Install]
WantedBy=multi-user.target
EOF
  $SUDO systemctl daemon-reload
  $SUDO systemctl enable "$APP_NAME" >/dev/null 2>&1
  $SUDO systemctl restart "$APP_NAME"

  sleep 4
  if ! $SUDO systemctl is-active --quiet "$APP_NAME"; then
    $SUDO journalctl -u "$APP_NAME" -n 30 --no-pager
    die "Bot ishga tushmadi (yuqoridagi loglarga qarang)"
  fi

  ok "Bot ishlayapti!"
  cat <<EOF

Foydali buyruqlar:
  Loglar:      ${SUDO:+sudo }journalctl -u $APP_NAME -f
  Holat:       ${SUDO:+sudo }systemctl status $APP_NAME
  To'xtatish:  ${SUDO:+sudo }systemctl stop $APP_NAME
  Yangilash:   cd $APP_DIR && ./deploy.sh

Ma'lumotlar bazasi: $APP_DIR/data/sifat.db (zaxiralab turing)
EOF
}

# Sozlamalarni .env dan tekshiradi. Faqat bo'sh SECRET_SALT ni o'zi to'ldiradi.
setup_env() {
  local created=""
  if [[ ! -f .env ]]; then
    (umask 077; cp .env.example .env)
    set_env BOT_TOKEN ""
    set_env ADMIN_IDS ""
    set_env SECRET_SALT ""
    created=1
  fi
  chmod 600 .env

  if [[ -z "$(get_env SECRET_SALT)" ]]; then
    set_env SECRET_SALT "$(od -An -N32 -tx1 /dev/urandom | tr -d ' \n')"
    warn "SECRET_SALT yaratildi. Uni keyin O'ZGARTIRMANG"
  fi

  [[ -z "$created" ]] || die ".env yaratildi. BOT_TOKEN va ADMIN_IDS ni to'ldirib, qayta ishga tushiring: nano $APP_DIR/.env"
  [[ "$(get_env BOT_TOKEN)" =~ ^[0-9]+:[A-Za-z0-9_-]+$ ]] \
    || die ".env da BOT_TOKEN yo'q yoki formati noto'g'ri: nano $APP_DIR/.env"
  [[ "$(get_env ADMIN_IDS)" =~ ^[0-9]+(,[[:space:]]*[0-9]+)*$ ]] \
    || die ".env da ADMIN_IDS yo'q yoki formati noto'g'ri (masalan 111,222): nano $APP_DIR/.env"
}

get_env() { sed -n "s/^$1=//p" .env | tail -n 1 | tr -d '\r'; }

set_env() {
  local rest
  rest="$(grep -v "^$1=" .env || true)"
  printf '%s\n%s=%s\n' "$rest" "$1" "$2" > .env
}

info() { printf '\033[1;34m==>\033[0m %s\n' "$*"; }
ok()   { printf '\033[1;32m✔\033[0m %s\n' "$*"; }
warn() { printf '\033[1;33m!\033[0m %s\n' "$*"; }
die()  { printf '\033[1;31m✘ %s\033[0m\n' "$*" >&2; exit 1; }

# Hammasi funksiya ichida: git pull skriptning o'zini yangilasa ham ishlash buzilmaydi.
main "$@"
