# 模型接入配置

> 记录本机已配置的模型服务，以及如何验证它是否支持 Agent 工作流。
> 最后更新：2026-12-02

---

## 当前已配置

| 项 | 值 |
|---|---|
| Provider ID | `sheapi` |
| 名称 | SheAPI deepseek-v4-pro |
| Base URL | `https://cf.sheapi.cc/v1` |
| 模型 | `deepseek-v4-pro` |
| 是否本地 | 否（需数据外发授权） |
| 密钥存储 | `%LOCALAPPDATA%\WordAgent\secrets.json`（ACL 仅当前用户） |

**能力（实测 `source: "probed"`，非声明）**：

| 能力 | 值 |
|---|---|
| streaming | ✅ true |
| functionCalling | ✅ true |
| parallelToolCalls | ✅ true |
| structuredOutput | ✅ true |
| strictToolSchema | ✅ true |
| contextWindow | 64000 |
| maxOutputTokens | 8192 |
| visionInput | ❌ false |

`functionCalling=true` 是**能改文档的前提**——没有它，AI 只能聊天。

---

## 在任务窗格里填写

| 字段 | 值 |
|---|---|
| Gateway 地址 | `http://127.0.0.1:5178` |
| Gateway Token | `Get-Content "$env:LOCALAPPDATA\WordAgent\gateway.token"` |
| Provider ID | `sheapi` |
| 模型 | `deepseek-v4-pro` |

---

## 为什么不用 deepseek-v4.1-flash

同一个接口下有两个模型，实测差异很大：

| 模型 | 结果 |
|---|---|
| `deepseek-v4-pro` | ✅ `finish_reason=tool_calls`，正确返回 `get_weather({"city":"北京"})` |
| `deepseek-v4.1-flash` | ❌ HTTP 502（上游网关错误，非本地问题） |

复现方式：

```powershell
$env:WAI_API_KEY = '<你的密钥>'
node tools/dev/probe-function-calling.mjs deepseek-v4-pro
```

---

## 端到端验证（真实工具定义）

用**真实的 Word 工具**（从 `@word-agent/tools` 取，不是玩具工具）跑一次：

```powershell
node tools/dev/e2e-tool-call.mjs
```

预期输出：

```
tools exposed: get_outline, read_paragraphs, search_text, format_text, set_superscript
http=200
--- 事件类型 ---
start, delta, usage, tool-call, done
--- 工具调用 ---
  get_outline {}
    → 参数是合法 JSON
```

说明模型拿到真实工具清单后能正确选工具、且参数是合法 JSON。

---

## 重新注册 / 换模型

```powershell
$env:WAI_API_KEY  = '<密钥>'
$env:WAI_BASE_URL = 'https://cf.sheapi.cc/v1'
$env:WAI_MODEL    = 'deepseek-v4-pro'
$env:WAI_PROVIDER_ID = 'sheapi'
node tools/dev/register-provider.mjs
```

脚本会：注册 Provider → 立即探测能力 → 打印 `streaming / functionCalling / parallelToolCalls`。
探测结果是**真实打上游**得到的，不是声明的默认值。

---

## 安全说明

- 密钥**只**写进 `secrets.json`，`providers.json` 里只有 `hasSecret: true`。
  已实测：在 `providers.json` 里搜不到密钥明文。
- 远程模型需要 `vendorConsent`（数据外发授权）。任务窗格在 `isLocalProvider=false` 时自动带上；
  Gateway 侧未带会返回 403 `VendorConsentRequired`。
- 日志脱敏：Gateway 的 JSONL 日志不记录 messages 正文与 Authorization 头。

---

## 故障排查

| 现象 | 原因 |
|---|---|
| `ProviderNotFound` | Provider ID 拼错，或 Gateway 重启后换了状态目录 |
| 403 `VendorConsentRequired` | 远程模型未带 vendorConsent |
| 502 | 上游网关错误；换 `deepseek-v4-pro` 试 |
| `functionCalling=false` | 该模型不支持工具调用，只能聊天 |
| 400 `invalid JSON request body` | 用 PowerShell 拼 JSON 时中文被转成 GBK；改用 Node 脚本 |
