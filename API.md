# Outlook 组邮箱 API 文档（`/api/v1`）

本 API 允许脚本或外部程序直接操控本服务完成：**多邮箱连接、组创建 / 删除 / 别名切换、邮件收取与长轮询等待、验证码与验证链接智能提取**。所有接口均按 **平台用户严格隔离**。

## 1. 认证方式

登录控制台后，点击左下角 **代码图标（`API 密钥与接口`）** 获取当前账号专属的 `API Key`（形如 `ogm_...`）。

每次调用 `/api/v1/*` 时在请求头携带以下任意一种：

```http
X-API-Key: ogm_your_api_key
```

或：

```http
Authorization: Bearer ogm_your_api_key
```

> 若重置 API Key，旧密钥会立即失效。所有接口返回 JSON，成功时 `ok: true`，失败时 `ok: false` 并带中文 `error`。

---

## 2. 邮箱参数通用说明

大部分接口支持以下可选参数（可通过 Query 或 JSON Body 传递）：

- `mailbox`：要操作的 Outlook 邮箱（如 `your_account@mju.ac.th`）。不传时自动使用当前活跃邮箱，或自动从本用户隔离缓存中恢复第一个可用邮箱。
- `group_id`：指定组 ID。
- `group_email`：指定组邮箱地址（完整地址如 `mjustu1234567890@mju.ac.th`，或仅传前缀 `mjustu1234567890`）。与 `group_id` 都不传时，默认操作当前活跃组（或第一个组）。

> **多邮箱自动路由**：同一个 API Key 下挂载了多个 Outlook 邮箱时，只要传入了 `group_id` 或 `group_email`，即使省略 `mailbox`，服务端也会自动定位并路由到真正拥有该组的邮箱。调用 `POST /api/v1/groups` 创建新组或 `GET /api/v1/groups` 拉列表时，建议显式指定 `mailbox`。

---

## 3. 接口列表

### 3.1 查看已连接与可恢复邮箱
`GET /api/v1/mailboxes`

返回当前用户隔离空间下所有已连接或本地有可续期缓存的 Outlook 邮箱。

### 3.2 连接 / 恢复 Outlook 邮箱
`POST /api/v1/mailboxes/connect`

```json
{
  "email": "your_account@mju.ac.th",
  "password": "可选（已有缓存会话可留空）",
  "totp_secret": "可选（2FA TOTP 密钥 / otpauth:// 链接 / 6 位动态验证码）",
  "auto_create_group": true
}
```

- 默认纯 HTTP 登录（约 2 秒完成），缓存有效期到期后自动用 `refresh_token` 无感续期。
- 若账号开启了 2FA（Authenticator / PhoneAppOTP），传入 `totp_secret`（亦兼容字段名 `totp` / `mfa_secret` / `otp`）即可纯 HTTP 自动完成双重验证。
- 若账号没有任何组且 `auto_create_group=true`，会自动创建允许外部收信的组（`mjustu` + 10 位随机数字）。

---

### 3.3 获取组列表
`GET /api/v1/groups?mailbox=&refresh=0`

- `refresh=1` 时强制向微软重新拉取列表。

### 3.4 创建别名组
`POST /api/v1/groups`

```json
{
  "mailbox": "",
  "alias": "random",
  "display_name": "",
  "allow_external": true,
  "auto_subscribe": false
}
```

- `alias` 留空或传 `"random"` 时自动生成 `mjustu` + 10 位随机数字。
- `allow_external=true`：自动开启允许外部发件人（用于接收网站验证码/验证链接）。
- `auto_subscribe=false`：自动关闭主邮箱接收副本。

### 3.5 修改组邮箱别名
`POST /api/v1/groups/alias`（同时支持 `PATCH`）

```json
{
  "mailbox": "",
  "group_id": "",
  "group_email": "",
  "alias": "random"
}
```

- `alias` 留空或传 `"random"` 时自动随机生成 `mjustu` + 10 位数字；也可传具体前缀或同域名完整邮箱。
- 返回：
```json
{
  "ok": true,
  "mailbox": "your_account@mju.ac.th",
  "group_id": "...",
  "email": "mjustu8392014475@mju.ac.th",
  "unchanged": false
}
```

### 3.6 删除组
`DELETE /api/v1/groups` 或 `POST /api/v1/groups/delete`

```json
{
  "mailbox": "",
  "group_id": "",
  "group_email": ""
}
```

### 3.7 查询 / 切换主邮箱接收副本
`GET /api/v1/groups/subscription?mailbox=&group_email=`  
`POST /api/v1/groups/subscription`

```json
{
  "mailbox": "",
  "group_email": "",
  "subscribed": false
}
```

---

### 3.8 收取组邮箱邮件列表
`GET /api/v1/messages`

Query 参数：
| 参数 | 默认 | 说明 |
|---|---|---|
| `mailbox` | 自动 | 目标 Outlook 邮箱 |
| `group_id` / `group_email` | 自动 | 目标组 |
| `top` | `10` | 拉取数量（1–30） |
| `include_body` | `1` | `1` 时返回完整正文、验证码及验证链接 |
| `include_html` | `0` | `1` 时额外返回 `body_html` |
| `sender` | 空 | 按发件人名称或邮箱包含匹配 |
| `subject` | 空 | 按主题包含匹配 |
| `since` | 空 | 只返回该时间之后的邮件（Unix 秒级时间戳或 ISO-8601 UTC 字符串） |
| `auto_delete` | `0` | `1` 时读取后自动删除该邮件 |

每封邮件对象会自动包含：
- `code`：最匹配的单个验证码（没有则为 `null`）
- `codes`：提取出的验证码数组
- `verify_link`：评分最高的验证/激活链接（已过滤图片、`w3.org`、退订/隐私链接；没有则为 `null`）
- `verify_links`：按相关性排序的验证链接数组
- `links`：正文中的所有原始链接

### 3.9 阻塞等待新邮件 / 验证码 / 验证链接（自动化推荐）
`GET /api/v1/messages/wait`

在 `GET /api/v1/messages` 的筛选参数基础上额外支持：
| 参数 | 默认 | 说明 |
|---|---|---|
| `timeout` | `30` | 最长等待秒数（1–120） |
| `interval` | `3` | 轮询间隔秒数（2–15） |
| `require` | `any` | `any`（任意匹配邮件）、`code`（必须含验证码）、`verify_link`（必须含验证链接） |

返回示例：
```json
{
  "ok": true,
  "found": true,
  "mailbox": "your_account@mju.ac.th",
  "group_id": "...",
  "group_email": "mjustu8392014475@mju.ac.th",
  "code": "482910",
  "codes": ["482910"],
  "verify_link": "https://example.com/verify?token=abc",
  "verify_links": ["https://example.com/verify?token=abc"],
  "message": { "...": "..." }
}
```

### 3.10 查看单封邮件 / 删除邮件
- `GET /api/v1/message?id=<msg_id>&mailbox=&group_email=&include_html=0`
- `DELETE /api/v1/message` 或 `POST /api/v1/message/delete`（传 `id`）

---

## 4. Python 自动化示例

```python
import time
import requests

BASE = "http://YOUR_VPS_IP:5005/api/v1"
HEADERS = {"X-API-Key": "ogm_你的API_KEY"}

# 1. 随机切换组别名
since_ts = time.time()
r = requests.post(
    f"{BASE}/groups/alias",
    headers=HEADERS,
    json={"mailbox": "your_account@mju.ac.th", "alias": "random"},
)
new_email = r.json()["email"]
print("新别名邮箱:", new_email)

# 2. ……用 new_email 去目标网站触发发送验证邮件……

# 3. 等待验证链接并读后自动删除
w = requests.get(
    f"{BASE}/messages/wait",
    headers=HEADERS,
    params={
        "mailbox": "your_account@mju.ac.th",
        "group_email": new_email,
        "since": since_ts,
        "require": "verify_link",
        "timeout": 60,
        "auto_delete": 1,
    },
).json()

if w["found"]:
    print("验证链接:", w["verify_link"])
    print("验证码:", w["code"])
else:
    print("等待超时，未收到验证邮件")
```
