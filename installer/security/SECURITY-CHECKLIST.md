# 安全自查清单（Phase 6 / 计划第 9 章）

> 对照 `development-plan.md` 第 9 章（安全与隐私）逐条核对。
> 状态只有三种：**已做**（有代码且本机可验证）、**部分**（有代码但覆盖不全）、**未做**（含原因）。
> 本清单不采信"计划写了"——只采信仓库里的实际代码与实测输出。

审计时间：2026-12-02　　最近对账：2026-12-26（M1–M4 重构后更新实现位置与状态；**未重新做渗透测试**）
审计范围：`apps/gateway`、`apps/addin`、`services/word-bridge`、`services/pdf-analyzer`、`services/host`、`installer/`、`packages/*`

---

## 1. 威胁模型（9.1）

| # | 威胁 | 控制措施 | 实现位置 | 状态 |
|---|---|---|---|---|
| 1.1 | 提示注入（文档含"忽略之前指令"） | 文档内容作为数据而非指令；工具参数白名单；Policy Engine 语义校验；注入扫描在裁剪之前 | `packages/engine/src/policy/policyEngine.ts`（九步判定，失败关闭）、`packages/engine/src/context/contextBudget.ts`、`packages/intel/src/security/injection.ts`、`packages/tools/src/validate.ts` | ✅ 已做（纯逻辑层有测试覆盖）<br>⚠️ 真机行为未单独做红队验证 |
| 1.2 | 修改错文档（多文档/切窗口） | 非侵入式绑定、`doc-fp-v1` 内容指纹、写前版本校验、计划哈希授权、失败关闭 | `services/word-bridge/Com/DocumentResolver.cs`、`packages/protocol/src/fingerprint.ts`、`packages/engine/src/plan/authorization.ts`、`packages/engine/src/execution/planExecutor.ts`、`apps/addin/src/office/session.ts` | ✅ 已做<br>⚠️ 真实跨端指纹对拍不可用（Bridge ROT 枚举为空）；3 文档 20 次绑定未验证 |
| 1.3 | 越权修改（调用未授权工具） | 工具权限、EditPlan 范围、Policy 检查 | `policyEngine.ts` 的 `DenyOutOfScope` / `DenyRiskCeiling`；`packages/engine/src/plan/planBuilder.ts` 的 ScopeAuthorization | ✅ 已做 |
| 1.4 | 敏感数据外发（文档发给第三方模型） | 任务级授权、供应商白名单、本地模型模式 | `apps/gateway/src/config.ts` 的 `requireVendorConsent`（默认 **true**）、`providers/store.ts` 记录 `vendorConsent`、`routes/chat.ts` 校验 | ✅ 已做（默认拒绝未授权供应商）<br>⚠️ "仅本地 Ollama 模式"没有强制开关，靠配置 baseUrl 实现 |
| 1.5 | API Key 泄露（前端/日志） | 密钥独立文件 + ACL 收紧；日志字段白名单 + 内容打码；不随 Provider 列表返回 | `apps/gateway/src/providers/secrets.ts`（`restrictFileToCurrentUser`）；`logging/logger.ts` 字段白名单 + 内容脱敏 | ⚠️ **部分**：未接 Windows Credential Manager，密钥是明文 JSON + ACL（`secrets.ts` 已注明取舍）。见第 5 节 |
| 1.6 | 本地桥被任意本机进程调用 | token、Origin、nonce、时间戳、ACL、幂等键 | `services/word-bridge/Security/BridgeSecurity.cs`、`services/pdf-analyzer/pdf_analyzer/security.py`、`apps/gateway/src/security.ts`、`apps/gateway/src/routes/` | ✅ 已做（C#/Python 安全负例测试覆盖 401/403；Gateway 全局 preHandler 鉴权） |
| 1.7 | 恶意 MCP / Skills | 权限清单、签名/来源提示、默认只读 | `packages/engine/src/skills/parse.ts`（frontmatter 白名单校验、`SKILL_PERMISSIONS`、对 imported 来源默认清空 `allowedTools`/`permissions`）、`packages/engine/skills/*.md`（仅 3 份内置 Skill，经 Vite `?raw` 内联） | ⚠️ **部分**：内置 Skills 只读、随提示注入，无外部导入入口、无签名/来源 UI；MCP 未实现 |
| 1.8 | OOXML 损坏 | 局部修改、XML 片段校验、写后读回、回滚/撤销 | `apps/addin/src/office/ooxml.ts` 的 `validateOoxmlFragment`；各 writer 的读回校验；`packages/engine/src/execution/planExecutor.ts` 回滚；`packages/intel/src/verification/` 与 `diffOoxml` 已删除 | ✅ 已做（本地校验与读回）；真实 Word 中的损坏率未做专项验证 |
| 1.9 | 重放请求 | `operationKey` + `nonce` + 服务端幂等记录 | `services/word-bridge/Http/OperationStore.cs`、`pdf_analyzer/security.py` 的 `NonceCache`（5 分钟窗口）、`apps/gateway/src/limits/` | ✅ 已做 |

## 2. 数据与隐私（9.2）

| # | 要求 | 实现 | 状态 |
|---|---|---|---|
| 2.1 | 默认本地索引；正文仅在任务需要时外发 | `packages/intel` 全本地；`packages/engine/src/context/contextBudget.ts` 裁剪后才进请求；`scanForInjection` 在裁剪前扫原始内容 | ✅ 已做 |
| 2.2 | 首次使用某供应商需明确授权 | `requireVendorConsent` 默认 true，未声明 `vendorConsent` 的远程 Provider 返回 `VendorConsentRequired` | ✅ 已做 |
| 2.3 | 支持"仅本地 Ollama"模式 | 通过 `baseUrl=http://127.0.0.1:11434` + 不配置远程 Provider 实现 | ⚠️ **部分**：无 UI 开关，无"禁止远程 Provider"的强制模式 |
| 2.4 | **日志不记录正文**，只记节点 ID、哈希、工具名、耗时 | Gateway：`logger.ts` 字段白名单（`messages`/`content`/`text`/`body`/`prompt` 等一律 `[redacted]`）+ 字符串内容脱敏 + 截断；<br>Bridge：`Http/AuditLog.cs` 的 `RequestAudit` 字段刻意不含正文；<br>Analyzer：`server.py` 只记 method/route/status/durationMs | ✅ 已做（2026-12-02 审查修复两处，见第 4 节） |
| 2.5 | 快照 AES-256 加密，密钥存 Credential Manager / DPAPI | `packages/tools/src/snapshots/encryptedSnapshotStore.ts`：AES-256-GCM；Gateway `routes/snapshots.ts` 以 `DerivedKeyProvider(undefined, ctx.token)` 派生 32 字节密钥（scrypt，材料=机器名+用户名+固定盐+Gateway token） | ✅ **已做（有偏差）**：加密落盘与仅当前用户可读的 token 已实现；但**不是** DPAPI/Credential Manager，同机同用户且能读到 token 文件的进程仍可解密；文件头已声明 |
| 2.6 | 快照目录 ACL 仅当前用户 | `installer/security/Set-Acl.ps1`：去继承 + 只留当前用户（保留 SYSTEM 与 Administrators，理由见脚本注释）；Gateway `security.ts` 的 `restrictFileToCurrentUser` 对 token / secrets 逐文件收紧 | ✅ 已做（ACL 层）<br>⚠️ 保留 SYSTEM/Administrators 与"仅当前用户"字面要求有偏差；快照子目录依赖安装期 ACL 收紧，未逐文件收紧 |
| 2.7 | 快照保留 7 天、磁盘上限 2GB、完成后清理、一键擦除 | `EncryptedSnapshotStore` 默认 7 天过期 / 2048MB 上限（`cleanupExpired`、`enforceDiskLimit`、`purgeAll`）；Gateway `/v1/snapshots` 路由调用；写入时也触发配额清理 | ✅ 已做（存储层 + Gateway API）；⚠️ 任务窗格无独立数据管理页面 |
| 2.8 | 用户可清除历史、索引、日志、缓存、快照 | 任务窗格历史可单条删除/清除全部（IndexedDB 消息、会话、操作记录）；快照可 `DELETE /v1/snapshots`；`Uninstall.ps1 -PurgeData` 整体删除数据目录 | ⚠️ **部分**：会话历史与快照分别可清；索引/日志/缓存没有分项 UI，只有卸载时整体清除 |
| 2.9 | 企业模式：数据保留策略与审计导出 | — | ❌ **未做**：超出当前 Beta 范围 |

## 3. 本地桥安全（9.3）

| # | 要求 | 实现 | 状态 |
|---|---|---|---|
| 3.1 | 仅绑定 loopback | Gateway：`config.ts` 的 `LOOPBACK_HOST` 写死 `127.0.0.1`；<br>Bridge：`Program.cs` 默认 `127.0.0.1`；<br>Analyzer：`create_server(host='127.0.0.1')`；<br>打包的加载项服务 `installer/package/serve-addin.mjs` 同样只监听 `127.0.0.1` | ✅ 已做 |
| 3.2 | token 文件 ACL 当前用户 | `security.ts` 的 `ensureToken` → `restrictFileToCurrentUser`（`icacls /inheritance:r /grant:r <user>:F`）；`pdf_analyzer/security.py` 的 `restrict_acl` 同规则；Bridge `StateFiles` 同 | ✅ 已做（PROGRESS 记录 Bridge token ACL 实测为 `MY-DESKTOP\<user> FullControl`） |
| 3.3 | Origin 白名单：`https://localhost:*` 与打包后的 add-in 源 | Gateway：`ALLOWED_ORIGIN_PATTERNS`（localhost / 127.0.0.1，http 与 https，任意端口）；<br>Bridge：`BridgeSecurity.cs`；Analyzer：`ALLOWED_ORIGIN_PREFIXES` | ✅ 已做<br>⚠️ 允许 `http://127.0.0.1:*` 是为 Phase 0 混合内容验证留的，仅限 loopback |
| 3.4 | 请求带 timestamp、nonce、HMAC；拒绝过期请求 | timestamp 与 nonce：Bridge 与 Analyzer 均实现（60s 时钟偏差、5 分钟 nonce 窗口）；<br>**HMAC**： | ⚠️ **部分**：timestamp + nonce + token 已做；**HMAC 签名未做**，当前只靠共享 token（loopback + ACL 保护）。见第 5 节 |
| 3.5 | PDF 导出路径限制到临时目录 | `pdf_analyzer/paths.py`：拒绝 UNC、必须是绝对路径、必须是 `.pdf`、必须位于 `TEMP`/state dir/显式 `--allow-root` 之内（按路径分段比较）；Bridge `ExportPdfCommand` 同样限制输出目录 | ✅ 已做（有负例测试） |
| 3.6 | 只接受 JSON Schema 定义的命令，禁止任意 COM ProgID / 方法名 | `services/word-bridge/Com/Commands/` 是**固定命令集**（measure / format / export-pdf / omath / save-copy / undo-record / fingerprint 等），每条实现 `IWordCommand`；无"按名字反射调用 COM 方法"的入口 | ✅ 已做 |
| 3.7 | 加载项静态服务：路径穿越防护 + 同源反向代理白名单 | `installer/package/serve-addin.mjs`：只允许 GET/HEAD（代理前缀除外）、解析后必须仍在根目录内（分隔符比较）、不列目录、带 CSP；M4 增加 `/__gw` `/__pdf` `/__bridge` 仅转发到固定回环目标（bridge 端口按 `bridge.port` 每次读取），不代理任意主机 | ✅ 已做（M4 更新，行为以 `installer/package/serve-addin.mjs` 与其测试为准） |

## 4. 2026-12-02 审查发现并修复的问题（历史记录）

| # | 问题 | 风险 | 修复 |
|---|---|---|---|
| 4.1 | `pdf_analyzer/server.py` 未捕获异常时把 `str(exc)` 放进响应体 `detail` 返回给调用方 | 异常文本可能含文件路径、PDF 内容片段，等于绕过"日志脱敏"从 HTTP 侧泄漏 | 改为只返回异常类型名（`type(exc).__name__`），完整堆栈仍进服务端日志 |
| 4.2 | Gateway `logger.ts` 只按**字段名**白名单脱敏，`msg` 与普通字符串字段里的明文密钥不会被处理 | 调用方把上游异常 message 拼进 `msg` 时，`sk-...` / `Bearer ...` 会原样落盘 | 新增 `sanitizeString`：对 `msg`、所有字符串字段、`Error.message` 统一做密钥形态打码 + 截断；新增回归测试 |
| 4.3 | `AuditLog.cs` 用 `_logger.LogInformation("{Line}", line)` 把整行 JSON 当日志消息 | 审计行里若出现 `{}` 会被日志框架当作格式占位符，导致内容截断或错位（不是泄漏，是完整性） | 改为固定模板 + 参数化：`"audit {Method} {Route} {Status}"` |

## 5. 未完成项（含原因）

| 项 | 状态 | 原因 | 影响 |
|---|---|---|---|
| API Key 存 Windows Credential Manager / DPAPI | ❌ 未做 | 无第三方依赖的前提下调用 `CredWrite` 需要 P/Invoke；当前用"独立文件 + ACL 收紧 + 不入日志 + 不出现在 API 响应"作为等效防线（`secrets.ts` 注释已说明） | 能读到用户文件系统的本机进程可以读到明文密钥 |
| 快照密钥 DPAPI / Credential Manager 绑定 | ❌ 未做 | 纯 TS 无法调用 DPAPI；当前用 scrypt(机器名+用户名+盐+Gateway token) 派生 32 字节密钥；token 文件 ACL 仅当前用户 | 能同时读到 token 文件与机器信息的同用户进程可解密快照；不等同于硬件/DPAPI 绑定 |
| 快照文件级 ACL | ⚠️ 部分 | 依赖安装期对整个 `%LOCALAPPDATA%\WordAgent` 的 `Set-Acl.ps1`；Gateway 运行期未对每个快照文件逐个 `icacls` | 未安装/未收紧 ACL 的开发机上，快照目录权限取决于默认用户目录 ACL |
| 请求 HMAC 签名 | ⚠️ 部分 | timestamp + nonce 已能挡住重放与过期；HMAC 主要防"token 已泄漏但攻击者不知道签名密钥"，在当前 loopback-only + ACL 模型下收益有限 | token 泄漏即等于完全访问 |
| 代码签名（exe / ps1 / zip） | ❌ 未做 | 无代码签名证书。打包产出 `SHA256SUMS.txt`，只能防传输损坏，**不能防篡改** | 用户无法验证分发包来源 |
| MCP 权限隔离 / 外部 Skill 导入 | ❌ 未做 | MCP 从未实现；Skills 目前只有仓库内置 Markdown（Vite `?raw` 内联），没有外部导入入口；解析器虽对 `imported` 来源默认清空工具/权限，但没有签名、来源提示 UI 或独立权限沙箱 | 不存在外部导入面（也就没有相应防护）；不能宣称"MCP/Skills 权限隔离已完成" |
| 遥测开关与匿名崩溃报告 | ⚠️ 部分 | 默认不外发，无上传崩溃报告代码 | 默认不外发，符合"默认不上传" |
| 分项一键擦除（历史/索引/日志/缓存/快照） | ⚠️ 部分 | 会话历史与操作记录可在任务窗格删除/清除全部；快照有 `DELETE /v1/snapshots`；索引/日志/缓存无分项 UI，只有 `Uninstall.ps1 -PurgeData` 整体删除 | 用户无法只清某一类数据（除历史/快照外） |

## 6. 与计划的已知偏差

| 偏差 | 原因 | 影响 |
|---|---|---|
| 快照密钥为 scrypt 软件派生，非 DPAPI/Credential Manager | 纯 TS 无法调用 DPAPI，且无 native addon | 防"快照文件被拷走后直接读取"，不防同机同用户且能读到 Gateway token 的进程；`encryptedSnapshotStore.ts` 头部已声明 |
| ACL 保留 SYSTEM 与 Administrators | Windows 的备份/还原、组策略、杀软需要它们；去掉会导致难排查的失败（例如系统还原后目录不可读） | 与"仅当前用户"的字面要求有偏差；实际风险限于本机管理员，而管理员本就能读任何文件 |
| Origin 白名单允许 `http://127.0.0.1:*` | Phase 0 需验证 https→http 混合内容；开发 Vite 代理与打包反向代理均走同源 | 仅限 loopback，且需同时持有 token |
| Bridge `/health` 不需要鉴权 | 探活必须先于鉴权可用 | `/health` 不返回任何文档内容或密钥（M4 的 Host 健康探测依赖端口文件，不降低鉴权要求） |
| Analyzer 未捕获异常的 `detail` 只给异常类型 | 见 4.1 | 排障时需看服务端日志，不能只看响应体 |

## 7. 复核方法

```powershell
# 1) 网关日志脱敏 / 鉴权 / 限流回归
pnpm --filter @word-agent/gateway run test

# 2) 检查磁盘上真实日志是否含正文或密钥形态（应无输出）
Select-String -Path "$env:LOCALAPPDATA\WordAgent\logs\*.jsonl" -Pattern 'messages|content|sk-|Bearer' -SimpleMatch

# 3) 目录 ACL 自查（应只剩当前用户 / SYSTEM / Administrators）
powershell -ExecutionPolicy Bypass -File installer\security\Set-Acl.ps1 -Verify -Recurse

# 4) 桥安全负例（需先启动服务；预期全部 401/403）
#    无 token / 错 token / 错 Origin / 过期 timestamp / 重放 nonce

# 5) 快照加密/保留/清除
pnpm --filter @word-agent/tools run test src/snapshots/encryptedSnapshotStore.test.ts
pnpm --filter @word-agent/gateway run test
```
