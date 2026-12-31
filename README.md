# Outlook 组邮箱别名管理工具

基于 `outlook.cloud.microsoft` HTTP API 的多用户 Outlook 组邮箱与别名管理工具，支持轻量无浏览器 VPS 部署。

## 核心特性

- **多用户严格隔离**：SQLite 存储账号，签名 HttpOnly Cookie 鉴权，改密自动失效，防爆破限流；每个用户的内存工作区与磁盘会话（`data/outlook_sessions/u_<id>/`）完全隔离。
- **纯 HTTP 登录与自动续期**：默认使用纯 HTTP OAuth2 PKCE 登录 + `refresh_token` 自动续期，轻量 VPS 无需安装 Chromium；也可按需开启 Playwright 浏览器回退。
- **组邮箱与别名管理**：一键创建/删除允许外部收信的组、随机或自定义切换组别名、开关主邮箱接收副本。
- **邮件收取与智能提取**：支持收取邮件列表、长轮询阻塞等待新邮件、读后自动删除，以及验证码与验证链接智能提取。
- **组邮箱分享链接（`/s/<token>`）**：可为任意单个组生成独立分享链接（支持有效期、访问密码、默认只读及按需开启删信/换别名），他人无需登录账号即可直接用该组收信与复制验证码。
- **REST API（`/api/v1`）**：每个账号拥有独立 API Key（`ogm_...`），便于自动化脚本调用，详见 [API.md](./API.md)。

---

## VPS 一键部署

支持 Debian / Ubuntu / CentOS / Rocky / AlmaLinux（systemd），自动完成依赖安装、虚拟环境创建、Gunicorn 配置、防火墙放行、服务启动与健康检查。

### 1. 默认一键安装（自动生成强管理员密码）

```bash
curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/main/install.sh | sudo bash
```

### 2. 自定义端口 / 管理员账号与密码

```bash
curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/main/install.sh | sudo PORT=5005 ADMIN_USER=admin ADMIN_PASSWORD='YourStrongPassword' bash
```

### 3. 安装并启用 Playwright 浏览器回退（可选）

仅在遇到特殊强制 MFA / 自定义 SSO 租户时才需要：

```bash
curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/main/install.sh | sudo bash -s -- --with-browser
```

### 4. 一键更新（自动保留 `.env` 与 `data/`）

重新执行安装命令即可：

```bash
curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/main/install.sh | sudo bash
```

### 5. 卸载

```bash
# 仅卸载 systemd 服务（保留数据与配置）
curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/main/install.sh | sudo bash -s -- --uninstall

# 彻底卸载（同时删除安装目录与所有数据）
curl -fsSL https://raw.githubusercontent.com/zijin-c/outlook-group-mail/main/install.sh | sudo bash -s -- --uninstall --purge
```

### 6. 常用管理命令

```bash
systemctl status outlook-group-mail       # 查看状态
journalctl -u outlook-group-mail -f       # 实时日志
systemctl restart outlook-group-mail      # 重启服务
systemctl stop outlook-group-mail         # 停止服务
```

> **架构说明**：后端在进程内存中维护登录任务与活跃邮箱工作区，因此部署脚本默认使用 Gunicorn 单 worker 多线程模式（`--workers 1 --worker-class gthread --threads 16 --timeout 180`），以兼容 `/api/v1/messages/wait` 最长 120 秒阻塞轮询。

### 7. 配合 HTTPS 反向代理（Nginx / Caddy，可选）

如果通过域名 + HTTPS 反向代理访问，建议编辑 `/opt/outlook-group-mail/.env`：

```ini
GROUP_MAIL_SECURE_COOKIE=true
GROUP_MAIL_TRUST_PROXY=true
```

然后执行 `systemctl restart outlook-group-mail` 生效。

---

## 本地运行（Windows / macOS / Linux）

```bash
pip install -r requirements.txt
cp .env.example .env   # Windows 可直接复制并按需修改
python run.py
```

Windows 也可以直接双击 `启动组邮箱.bat`。默认访问地址：`http://127.0.0.1:5005`。

## API 文档

完整的 `/api/v1` 接口说明与 Python 自动化示例见 [API.md](./API.md)。
