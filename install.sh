#!/usr/bin/env bash
set -euo pipefail

# Outlook 组邮箱别名管理工具 — VPS 一键安装 / 更新 / 卸载脚本
# 支持 Debian / Ubuntu / CentOS / Rocky / AlmaLinux (systemd)

REPO_URL="${REPO_URL:-https://github.com/zijin-c/outlook-group-mail.git}"
BRANCH="${BRANCH:-main}"
INSTALL_DIR="${INSTALL_DIR:-/opt/outlook-group-mail}"
SERVICE_NAME="${SERVICE_NAME:-outlook-group-mail}"
PORT="${PORT:-5005}"
HOST="${HOST:-0.0.0.0}"
ADMIN_USER="${ADMIN_USER:-admin}"
ADMIN_PASSWORD="${ADMIN_PASSWORD:-}"
ALLOW_REGISTER="${ALLOW_REGISTER:-false}"
ENABLE_BROWSER_FALLBACK="${ENABLE_BROWSER_FALLBACK:-false}"

ACTION="install"
PURGE="false"

usage() {
  cat <<'EOF'
Outlook 组邮箱管理工具 — VPS 一键部署脚本

用法:
  install.sh [选项]

选项:
  --port PORT          监听端口（默认: 5005）
  --user USERNAME      初始管理员用户名（默认: admin）
  --password PASSWORD  初始管理员密码（默认: 自动生成强密码）
  --dir PATH           安装目录（默认: /opt/outlook-group-mail）
  --with-browser       同时安装 Playwright + Chromium（用于特殊 MFA/SSO 回退）
  --uninstall          卸载 systemd 服务（保留安装目录与 data 数据）
  --purge              配合 --uninstall 使用，同时删除安装目录及所有数据
  -h, --help           显示本帮助信息

也支持通过环境变量传参:
  PORT, HOST, ADMIN_USER, ADMIN_PASSWORD, ALLOW_REGISTER,
  ENABLE_BROWSER_FALLBACK, INSTALL_DIR, SERVICE_NAME, REPO_URL, BRANCH
EOF
}

while [ $# -gt 0 ]; do
  case "$1" in
    --port)
      PORT="${2:?--port 需要参数}"
      shift 2
      ;;
    --user)
      ADMIN_USER="${2:?--user 需要参数}"
      shift 2
      ;;
    --password)
      ADMIN_PASSWORD="${2:?--password 需要参数}"
      shift 2
      ;;
    --dir)
      INSTALL_DIR="${2:?--dir 需要参数}"
      shift 2
      ;;
    --with-browser)
      ENABLE_BROWSER_FALLBACK="true"
      shift
      ;;
    --uninstall)
      ACTION="uninstall"
      shift
      ;;
    --purge)
      PURGE="true"
      shift
      ;;
    -h|--help)
      usage
      exit 0
      ;;
    *)
      echo "[错误] 未知参数: $1"
      usage
      exit 1
      ;;
  esac
done

echo "=========================================="
echo "  Outlook 组邮箱工具 — VPS 一键部署脚本"
echo "=========================================="

if [ "$(id -u)" -ne 0 ]; then
  echo "[错误] 请使用 root 用户或 sudo 运行此脚本"
  exit 1
fi

if ! command -v systemctl >/dev/null 2>&1; then
  echo "[错误] 未检测到 systemctl，本脚本仅支持使用 systemd 的 Linux 发行版"
  exit 1
fi

SERVICE_FILE="/etc/systemd/system/${SERVICE_NAME}.service"

# ── 卸载流程 ────────────────────────────────────────────────────
if [ "$ACTION" = "uninstall" ]; then
  echo "[*] 正在停止并卸载服务: ${SERVICE_NAME} ..."
  systemctl stop "$SERVICE_NAME" >/dev/null 2>&1 || true
  systemctl disable "$SERVICE_NAME" >/dev/null 2>&1 || true
  if [ -f "$SERVICE_FILE" ]; then
    rm -f "$SERVICE_FILE"
    systemctl daemon-reload
  fi
  if [ "$PURGE" = "true" ]; then
    if [ -n "$INSTALL_DIR" ] && [ "$INSTALL_DIR" != "/" ] && [ -d "$INSTALL_DIR" ]; then
      echo "[*] 正在删除安装目录及数据: ${INSTALL_DIR} ..."
      rm -rf "$INSTALL_DIR"
    fi
    echo "[OK] 已彻底卸载并删除所有数据"
  else
    echo "[OK] systemd 服务已卸载"
    echo "    数据和配置仍保留在: ${INSTALL_DIR}"
    echo "    如需彻底删除，请执行: rm -rf ${INSTALL_DIR}"
  fi
  exit 0
fi

# ── 1. 安装基础依赖 ──────────────────────────────────────────────
echo "[*] 检查并安装系统依赖..."
if command -v apt-get >/dev/null 2>&1; then
  export DEBIAN_FRONTEND=noninteractive
  apt-get update -y
  apt-get install -y git curl ca-certificates python3 python3-venv python3-pip
elif command -v dnf >/dev/null 2>&1; then
  dnf install -y git curl ca-certificates python3 python3-pip
elif command -v yum >/dev/null 2>&1; then
  yum install -y git curl ca-certificates python3 python3-pip
else
  echo "[错误] 不支持的包管理器，请先手动安装: git curl ca-certificates python3 python3-venv python3-pip"
  exit 1
fi

if ! command -v python3 >/dev/null 2>&1; then
  echo "[错误] 未找到 python3"
  exit 1
fi

if ! python3 -c 'import sys; raise SystemExit(0 if sys.version_info >= (3, 8) else 1)'; then
  echo "[错误] Python 版本过低，需要 Python 3.8+，当前版本: $(python3 --version)"
  exit 1
fi
echo "[OK] 检测到 $(python3 --version)"

# ── 2. 克隆或更新仓库（保留 .env 和 data/） ─────────────────────
IS_UPGRADE="false"
if [ -d "$INSTALL_DIR/.git" ]; then
  IS_UPGRADE="true"
  echo "[*] 检测到已安装目录，正在更新代码（保留 .env 与 data 数据）..."
  git -C "$INSTALL_DIR" fetch origin "$BRANCH"
  git -C "$INSTALL_DIR" reset --hard "origin/$BRANCH"
else
  echo "[*] 正在克隆仓库到 ${INSTALL_DIR} ..."
  mkdir -p "$(dirname "$INSTALL_DIR")"
  if [ -d "$INSTALL_DIR" ] && [ -n "$(ls -A "$INSTALL_DIR" 2>/dev/null || true)" ]; then
    echo "[错误] 目标目录 ${INSTALL_DIR} 已存在且不是 git 仓库，请先备份或通过 --dir 指定其他目录"
    exit 1
  fi
  rm -rf "$INSTALL_DIR"
  git clone --branch "$BRANCH" --depth 1 "$REPO_URL" "$INSTALL_DIR"
fi

# ── 3. 配置 Python 虚拟环境与依赖 ────────────────────────────────
VENV_DIR="${INSTALL_DIR}/.venv"
if [ ! -x "${VENV_DIR}/bin/python" ]; then
  echo "[*] 正在创建 Python 虚拟环境..."
  python3 -m venv "$VENV_DIR"
fi

echo "[*] 正在安装 Python 依赖（含 gunicorn）..."
"${VENV_DIR}/bin/pip" install --upgrade pip -q
"${VENV_DIR}/bin/pip" install -q -r "${INSTALL_DIR}/requirements.txt" gunicorn

if [ "${ENABLE_BROWSER_FALLBACK,,}" = "true" ]; then
  echo "[*] 正在安装可选浏览器回退依赖（Playwright + Chromium）..."
  "${VENV_DIR}/bin/pip" install -q playwright
  "${VENV_DIR}/bin/playwright" install chromium
  "${VENV_DIR}/bin/playwright" install-deps chromium || true
fi

# ── 4. 生成或保留 .env ───────────────────────────────────────────
ENV_FILE="${INSTALL_DIR}/.env"
GENERATED_PW="false"
DISPLAY_PW=""
ACTIVE_PORT="$PORT"
ACTIVE_HOST="$HOST"

if [ ! -f "$ENV_FILE" ]; then
  SECRET_KEY="$("${VENV_DIR}/bin/python" -c 'import secrets; print(secrets.token_hex(32))')"
  if [ -z "$ADMIN_PASSWORD" ]; then
    ADMIN_PASSWORD="$("${VENV_DIR}/bin/python" -c 'import secrets; print(secrets.token_urlsafe(12))')"
    GENERATED_PW="true"
  fi
  DISPLAY_PW="$ADMIN_PASSWORD"
  cat > "$ENV_FILE" <<EOF
GROUP_MAIL_HOST=${HOST}
GROUP_MAIL_PORT=${PORT}
GROUP_MAIL_ADMIN_USER=${ADMIN_USER}
GROUP_MAIL_PASSWORD=${ADMIN_PASSWORD}
GROUP_MAIL_ALLOW_REGISTER=${ALLOW_REGISTER}
GROUP_MAIL_SECRET_KEY=${SECRET_KEY}
GROUP_MAIL_SESSION_DAYS=7
GROUP_MAIL_SECURE_COOKIE=false
GROUP_MAIL_TRUST_PROXY=false
HEADLESS=true
ENABLE_BROWSER_FALLBACK=${ENABLE_BROWSER_FALLBACK}
EOF
  chmod 600 "$ENV_FILE"
  echo "[OK] 已生成配置文件: ${ENV_FILE}"
else
  echo "[OK] 检测到已有配置文件，保留原有 .env 与 data 数据: ${ENV_FILE}"
  PARSED_PORT="$(grep -E '^GROUP_MAIL_PORT=' "$ENV_FILE" | tail -n1 | cut -d= -f2- | tr -d '[:space:]\r' || true)"
  PARSED_HOST="$(grep -E '^GROUP_MAIL_HOST=' "$ENV_FILE" | tail -n1 | cut -d= -f2- | tr -d '[:space:]\r' || true)"
  [ -n "$PARSED_PORT" ] && ACTIVE_PORT="$PARSED_PORT"
  [ -n "$PARSED_HOST" ] && ACTIVE_HOST="$PARSED_HOST"
fi

mkdir -p "${INSTALL_DIR}/data/outlook_sessions"

# ── 5. 写入 systemd 服务 ─────────────────────────────────────────
# 注意：app.py 在进程内存中维护工作区(_workspaces)、登录任务(_jobs)与限流状态，
# 因此必须使用 --workers 1 + 多线程 (gthread)；
# 且 /api/v1/messages/wait 最长阻塞 120 秒，因此设置 --timeout 180。
cat > "$SERVICE_FILE" <<EOF
[Unit]
Description=Outlook Group Mail Tool
After=network-online.target
Wants=network-online.target

[Service]
Type=simple
WorkingDirectory=${INSTALL_DIR}
Environment=PYTHONUNBUFFERED=1
Environment=GROUP_MAIL_HOST=${ACTIVE_HOST}
Environment=GROUP_MAIL_PORT=${ACTIVE_PORT}
EnvironmentFile=-${ENV_FILE}
ExecStart=${VENV_DIR}/bin/gunicorn --workers 1 --worker-class gthread --threads 16 --timeout 180 --bind \${GROUP_MAIL_HOST}:\${GROUP_MAIL_PORT} --access-logfile - --error-logfile - app:app
Restart=always
RestartSec=3

[Install]
WantedBy=multi-user.target
EOF

# ── 6. 自动放行防火墙端口（若已启用 ufw / firewalld） ────────────
if command -v ufw >/dev/null 2>&1; then
  if ufw status 2>/dev/null | grep -qi "Status: active"; then
    echo "[*] 检测到 ufw 已启用，放行端口 ${ACTIVE_PORT}/tcp ..."
    ufw allow "${ACTIVE_PORT}/tcp" >/dev/null 2>&1 || true
  fi
fi

if command -v firewall-cmd >/dev/null 2>&1; then
  if firewall-cmd --state >/dev/null 2>&1; then
    echo "[*] 检测到 firewalld 已启用，放行端口 ${ACTIVE_PORT}/tcp ..."
    firewall-cmd --permanent --add-port="${ACTIVE_PORT}/tcp" >/dev/null 2>&1 || true
    firewall-cmd --reload >/dev/null 2>&1 || true
  fi
fi

# ── 7. 启动服务并做健康检查 ──────────────────────────────────────
echo "[*] 正在启动服务 ${SERVICE_NAME} ..."
systemctl daemon-reload
systemctl enable "$SERVICE_NAME" >/dev/null 2>&1
systemctl restart "$SERVICE_NAME"

HEALTH_URL="http://127.0.0.1:${ACTIVE_PORT}/api/auth/status"
HEALTH_OK="false"
for _ in $(seq 1 15); do
  if curl -fsS --max-time 2 "$HEALTH_URL" >/dev/null 2>&1; then
    HEALTH_OK="true"
    break
  fi
  sleep 1
done

if [ "$HEALTH_OK" != "true" ]; then
  echo "[错误] 服务启动失败或健康检查未通过: ${HEALTH_URL}"
  echo "--- systemctl status ---"
  systemctl status "$SERVICE_NAME" --no-pager || true
  echo "--- recent logs ---"
  journalctl -u "$SERVICE_NAME" -n 40 --no-pager || true
  exit 1
fi

# ── 8. 获取公网 IP 并输出汇总信息 ────────────────────────────────
PUBLIC_IP="$(curl -fsS --max-time 3 https://api.ipify.org 2>/dev/null || curl -fsS --max-time 3 https://ifconfig.me 2>/dev/null || true)"
PUBLIC_IP="$(echo "$PUBLIC_IP" | tr -d '[:space:]')"
if [ -z "$PUBLIC_IP" ]; then
  PUBLIC_IP="<VPS_IP>"
fi

echo ""
echo "=========================================="
if [ "$IS_UPGRADE" = "true" ]; then
  echo "  更新完成！服务已正常运行"
else
  echo "  部署完成！服务已正常运行"
fi
echo "=========================================="
echo "  访问地址:   http://${PUBLIC_IP}:${ACTIVE_PORT}"
echo "  健康检查:   ${HEALTH_URL}"
echo "  安装目录:   ${INSTALL_DIR}"
echo "  配置文件:   ${ENV_FILE}"
echo "  服务名称:   ${SERVICE_NAME}"
if [ -n "$DISPLAY_PW" ]; then
  echo "  管理员账号: ${ADMIN_USER}"
  if [ "$GENERATED_PW" = "true" ]; then
    echo "  管理员密码: ${DISPLAY_PW}  (自动生成，请妥善保存)"
  else
    echo "  管理员密码: ${DISPLAY_PW}"
  fi
else
  echo "  管理员凭证: 已保留原有配置（可在 ${ENV_FILE} 或 data/users.db 中查看）"
fi
echo "------------------------------------------"
echo "  常用命令:"
echo "    查看状态: systemctl status ${SERVICE_NAME}"
echo "    查看日志: journalctl -u ${SERVICE_NAME} -f"
echo "    重启服务: systemctl restart ${SERVICE_NAME}"
echo "    停止服务: systemctl stop ${SERVICE_NAME}"
echo "    一键更新: curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/${BRANCH}/install.sh | bash"
echo "    卸载服务: curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/${BRANCH}/install.sh | bash -s -- --uninstall"
echo "    彻底卸载: curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/${BRANCH}/install.sh | bash -s -- --uninstall --purge"
echo "------------------------------------------"
echo "  提示: 若云服务器有外部安全组/防火墙，请同时放行 TCP ${ACTIVE_PORT} 端口。"
echo "=========================================="
