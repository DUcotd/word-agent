# 安全自查清单（Phase 6 / 计划第 9 章）

> 对照 `development-plan.md` 第 9 章（安全与隐私）逐条核对。
> 状态只有三种：**已做**（有代码且本机可验证）、**部分**（有代码但覆盖不全）、**未做**（含原因）。
> 本清单不采信"计划写了"——只采信仓库里的实际代码与实测输出。

审计时间：2026-12-02　　审计范围：`apps/gateway`、`apps/addin`、`services/word-bridge`、
`services/pdf-analyzer`、`services/host`、`installer/`

---

## 1. 威胁模型（9.1）

| # | 威胁 | 控制措施 | 实现位置 | 状态 |
|---|---|---|---|---|
| 1.1 | 提示注入（文档含"忽略之前指令"） | 文档内容作为数据而非指令；工具参数白名单；Policy Engine 语义校验 | `packages/engine/src/policy/policyEngine.ts`（九条判定，失败关闭）、`packages/tools` 的 `validateToolInput` | ✅ 已做（纯逻辑层有 127+130 测试覆盖）<br>⚠️ 真机行为待验证 |
| 1.2 | 修改错文档（多文档/切窗口） | 非侵入式绑定、内容指纹、写前版本校验、失败关闭 | `services/word-bridge/Com/DocumentResolver.cs`、`packages/engine/src/transaction/transactionManager.ts`（三版本模型） | ✅ 已做<br>⚠️ 3 文档 20 次绑定正确率待真机验证（PROGRESS.md 已标注） |
| 1.3 | 越权修改（调用未授权工具） | 工具权限、EditPlan 范围、Policy 检查 | `policyEngine.ts` 第 4/5 条判定（`DenyOutOfScope` / `DenyRiskCeiling`） | ✅ 已做 |
| 1.4 | 敏感数据外发（文档发给第三方模型） | 任务级授权、供应商白名单、本地模型模式 | `apps/gateway/src/config.ts` 的 `requireVendorConsent`（默认 **true**）、`providers/store.ts` 记录 `vendorConsent` | ✅ 已做（默认拒绝未授权供应商）<br>⚠️ "仅本地 Ollama 模式"未做专门开关，靠配置 baseUrl 实现 |
| 1.5 | API Key 泄露（前端/日志） | Windows Credential Manager；不写日志 | `apps/gateway/src/providers/secrets.ts`（密钥独立文件 + ACL 收紧）；`logging/logger.ts` 字段白名单 + 内容打码 | ⚠️ **部分**：未接 Credential Manager，密钥是明文 JSON + ACL（`secrets.ts` 注释已说明取舍：密钥最终要发给上游，本机加密只能防"顺手一看"）。见第 5 节未完成项。 |
| 1.6 | 本地桥被任意本机进程调用 | token、Origin、nonce、ACL、幂等键 | `services/word-bridge/Security/BridgeSecurity.cs`、`services/pdf-analyzer/pdf_analyzer/security.py`、`apps/gateway/src/security.ts` | ✅ 已做（PROGRESS.md 记录：无 token / 错 token / 错 Origin / 过期时间戳 / nonce 重放 → 全部 401/403） |
| 1.7 | 恶意 MCP / Skills | 权限清单、签名/来源提示、默认只读 | — | ❌ **未做**：MCP 与 Skills 尚未实现（Phase 6 任务 6） |
| 1.8 | OOXML 损坏 | 局部修改、XML/关系校验、快照回滚 | `packages/intel/src/verification/` 的 `validateOoxmlFragment` / `diffOoxml`（检查未闭合标签、缺命名空间、悬空 `r:embed`） | ✅ 已做 |
| 1.9 | 重放请求 | `operationKey` + `nonce` + 服务端幂等记录 | `services/word-bridge/Http/OperationStore.cs`、`pdf_analyzer/security.py` 的 `NonceCache`（5 分钟窗口） | ✅ 已做 |

## 2. 数据与隐私（9.2）

| # | 要求 | 实现 | 状态 |
|---|---|---|---|
| 2.1 | 默认本地索引；正文仅在任务需要时外发 | `packages/intel` 全本地；`contextBudgeter` 按预算裁剪后才进请求 | ✅ 已做 |
| 2.2 | 首次使用某供应商需明确授权 | `requireVendorConsent` 默认 true，未声明 `vendorConsent` 的远程 Provider 返回 `VendorConsentRequired` | ✅ 已做 |
| 2.3 | 支持"仅本地 Ollama"模式 | 通过 `baseUrl=http://127.0.0.1:11434` + 不配置远程 Provider 实现 | ⚠️ **部分**：无 UI 开关，无"禁止远程 Provider"的强制模式 |
| 2.4 | **日志不记录正文**，只记节点 ID、哈希、工具名、耗时 | Gateway：`logger.ts` 字段白名单（`messages`/`content`/`text`/`body`/`prompt` 等一律 `[redacted]`）+ 字符串内容打码 + 512 字符截断；<br>Bridge：`AuditLog.cs` 的 `RequestAudit` 字段刻意不含正文；<br>Analyzer：`server.py` 只记 method/route/status/durationMs | ✅ 已做（本次审查**修复了两处**，见第 4 节） |
| 2.5 | 快照 AES-256 加密，密钥存 Credential Manager / DPAPI | — | ❌ **未做**：`SnapshotStore` 只有接口与内存/文件实现，无加密层（PHASE-PLAN 0.15 亦为"未开始"） |
| 2.6 | 快照目录 ACL 仅当前用户 | `installer/security/Set-Acl.ps1`：去继承 + 只留当前用户（保留 SYSTEM 与 Administrators，理由见该脚本注释）；Gateway `security.ts` 的 `restrictFileToCurrentUser` 对 token / secrets 逐文件收紧 | ✅ 已做（ACL 层）<br>⚠️ 保留 SYSTEM/Administrators 与"仅当前用户"的字面要求有偏差，见第 6 节 |
| 2.7 | 快照保留 7 天、磁盘上限 2GB、完成后清理、一键擦除 | `packages/engine` 设置项 `snapshotRetentionDays` / `snapshotDiskLimitMb` 已建模 | ❌ **未做**：策略已建模，但清理任务与"一键擦除"入口未实现（`Uninstall.ps1 -PurgeData` 可整体删除，粒度不够） |
| 2.8 | 用户可清除历史、索引、日志、缓存、快照 | `Uninstall.ps1 -PurgeData` 删除 `%LOCALAPPDATA%\WordAgent` 全部子项 | ⚠️ **部分**：只有"全删"，没有 UI 内的分项清除 |
| 2.9 | 企业模式：数据保留策略与审计导出 | — | ❌ **未做**：超出当前 Beta 范围 |

## 3. 本地桥安全（9.3）

| # | 要求 | 实现 | 状态 |
|---|---|---|---|
| 3.1 | 仅绑定 loopback | Gateway：`config.ts` 的 `LOOPBACK_HOST` 写死 `127.0.0.1`，**不提供配置项**；<br>Bridge：`Program.cs` 默认 `127.0.0.1`；<br>Analyzer：`create_server(host='127.0.0.1')`；<br>新增的 `installer/package/serve-addin.mjs` 同样写死 `127.0.0.1` | ✅ 已做 |
| 3.2 | token 文件 ACL 当前用户 | `security.ts` 的 `ensureToken` → `restrictFileToCurrentUser`（`icacls /inheritance:r /grant:r <user>:F`）；`pdf_analyzer/security.py` 的 `restrict_acl` 同规则 | ✅ 已做（PROGRESS.md 记录 Bridge token ACL 实测为 `MY-DESKTOP\<user> FullControl`） |
| 3.3 | Origin 白名单：`https://localhost:*` 与打包后的 add-in 源 | Gateway：`ALLOWED_ORIGIN_PATTERNS`（localhost / 127.0.0.1，http 与 https，任意端口）；<br>Bridge：`BridgeSecurity.cs`；Analyzer：`ALLOWED_ORIGIN_PREFIXES` | ✅ 已做<br>⚠️ 允许 `http://127.0.0.1:*` 是为 Phase 0 混合内容验证留的，仅限 loopback（已在 PROGRESS.md 记为偏差） |
| 3.4 | 请求带 timestamp、nonce、HMAC；拒绝过期请求 | timestamp 与 nonce：Bridge 与 Analyzer 均实现（60s 时钟偏差、5 分钟 nonce 窗口）；<br>**HMAC**： | ⚠️ **部分**：timestamp + nonce + token 已做；**HMAC 签名未做**，当前只靠共享 token（loopback + ACL 保护）。见第 5 节 |
| 3.5 | PDF 导出路径限制到临时目录 | `pdf_analyzer/paths.py`：拒绝 UNC、必须是绝对路径、必须是 `.pdf`、必须位于 `TEMP`/`state dir`/显式 `--allow-root` 之内（按路径分段比较，避免 `C:\temp2` 误判为 `C:\temp` 子路径） | ✅ 已做（PROGRESS.md：`/analyze` 非法路径 → 403 `PathNotAllowed`） |
| 3.6 | 只接受 JSON Schema 定义的命令，禁止任意 COM ProgID / 方法名 | `services/word-bridge/Com/Commands/` 是**固定命令集**（`doc.measure`/`doc.format`/`doc.exportPdf`/`doc.omath`/`doc.saveCopy`/`doc.undoRecord`），每条实现 `IWordCommand`；无"按名字反射调用 COM 方法"的入口 | ✅ 已做 |
| 3.7 | 新增：加载项静态服务的路径穿越防护 | `installer/package/serve-addin.mjs`：只允许 GET/HEAD、解析后必须仍在根目录内（用分隔符比较）、不列目录、带 CSP | ✅ 已做（本次新增） |

## 4. 本次审查发现并修复的问题

| # | 问题 | 风险 | 修复 |
|---|---|---|---|
| 4.1 | `pdf_analyzer/server.py` 未捕获异常时把 `str(exc)` 放进响应体 `detail` 返回给调用方 | 异常文本可能含文件路径、PDF 内容片段，等于绕过"日志脱敏"从 HTTP 侧泄漏 | 改为只返回异常类型名（`type(exc).__name__`），完整堆栈仍进服务端日志 |
| 4.2 | Gateway `logger.ts` 只按**字段名**白名单脱敏，`msg` 与普通字符串字段里的明文密钥不会被处理 | 调用方把上游异常 message 拼进 `msg` 时，`sk-...` / `Bearer ...` 会原样落盘 | 新增 `sanitizeString`：对 `msg`、所有字符串字段、`Error.message` 统一做密钥形态打码（`sk-`、`Bearer`、`x-wai-token`、`api_key=` 等）+ 512 字符截断；新增 2 条回归测试 |
| 4.3 | `AuditLog.cs` 用 `_logger.LogInformation("{Line}", line)` 把整行 JSON 当日志消息 | 审计行里若出现 `{}` 会被日志框架当作格式占位符，导致内容截断或错位（不是泄漏，是完整性） | 改为固定模板 + 参数化：`"audit {Method} {Route} {Status}"` |

## 5. 未完成项（含原因）

| 项 | 状态 | 原因 | 影响 |
|---|---|---|---|
| API Key 存 Windows Credential Manager / DPAPI | ❌ 未做 | 无第三方依赖的前提下调用 `CredWrite` 需要 P/Invoke；当前用"独立文件 + ACL 收紧 + 不入日志 + 不出现在 API 响应"作为等效防线（`secrets.ts` 注释已说明） | 能读到用户文件系统的本机进程可以读到明文密钥 |
| 快照 AES-256 加密 | ❌ 未做 | 依赖快照存储实现（PHASE-PLAN 0.15 亦为"未开始"）；加密密钥本身也需要 Credential Manager，与上一条耦合 | 快照以明文落盘（受 ACL 保护） |
| 请求 HMAC 签名 | ⚠️ 部分 | timestamp + nonce 已能挡住重放与过期；HMAC 主要防"token 已泄漏但攻击者不知道签名密钥"，在当前 loopback-only + ACL 模型下收益有限 | token 泄漏即等于完全访问 |
| 代码签名（exe / ps1 / zip） | ❌ 未做 | 无代码签名证书。打包产出 `SHA256SUMS.txt`，只能防传输损坏，**不能防篡改** | 用户无法验证分发包来源 |
| MCP / Skills 权限隔离 | ❌ 未做 | 功能本身未实现（Phase 6 任务 6） | — |
| 遥测开关与匿名崩溃报告 | ⚠️ 部分 | `Settings.telemetry` 默认 false 且无上传代码；崩溃报告未做 | 默认不外发，符合"默认不上传" |
| 一键擦除（分项：历史/索引/日志/缓存/快照） | ⚠️ 部分 | 只有 `Uninstall.ps1 -PurgeData` 整体删除 | 用户无法只清某一类数据 |

## 6. 与计划的已知偏差

| 偏差 | 原因 | 影响 |
|---|---|---|
| ACL 保留 SYSTEM 与 Administrators | Windows 的备份/还原、组策略、杀软需要它们；去掉会导致难排查的失败（例如系统还原后目录不可读） | 与"仅当前用户"的字面要求有偏差；实际风险限于本机管理员，而管理员本就能读任何文件 |
| Origin 白名单允许 `http://127.0.0.1:*` | Phase 0 需验证 https→http 混合内容 | 仅限 loopback，且需同时持有 token |
| Bridge `/health` 不需要鉴权 | 探活必须先于鉴权可用 | `/health` 不返回任何文档内容或密钥 |
| Analyzer 未捕获异常的 `detail` 只给异常类型 | 见 4.1 | 排障时需看服务端日志，不能只看响应体 |

## 7. 复核方法

```powershell
# 1) 日志脱敏回归（含本次新增的两条用例）
pnpm --filter @word-agent/gateway run test

# 2) 检查磁盘上真实日志是否含正文（应无输出）
Select-String -Path "$env:LOCALAPPDATA\WordAgent\logs\*.jsonl" -Pattern 'messages|content|sk-|Bearer' -SimpleMatch

# 3) 目录 ACL 自查（应只剩当前用户 / SYSTEM / Administrators）
powershell -ExecutionPolicy Bypass -File installer\security\Set-Acl.ps1 -Verify -Recurse

# 4) 桥安全负例（需先启动服务；预期全部 401/403）
#    无 token / 错 token / 错 Origin / 过期 timestamp / 重放 nonce
```
