# Phase 0 → 6 交付状态对账

> 本文件是早期 `development-plan.md` 各阶段交付单元在 **M1–M4 重构后**的状态对账，不再定义接口或数字。
> 当前架构与契约以 [README.md](../../README.md)、[M2-KERNEL-API.md](M2-KERNEL-API.md)、[INTERFACES.md](INTERFACES.md) 为准；
> 发布验证状态以 [RELEASE-0.2.0.md](RELEASE-0.2.0.md) 为准。
> 状态：✅ 已落地（有代码与测试）；⚠️ 部分（代码在，但验证/范围受限）；❌ 未实现或已在 M2 删除。
> 最后更新：2026-12-26

## 总览

| 阶段 | 状态 | 说明 |
|---|---|---|
| Phase 0 技术可行性验证 | ⚠️ | 诊断、能力矩阵、报告、COM 探针、部署路线就绪；真实 Word 诊断已跑并保存报告（2026-12-26）；benchmark 0/26 未验证 |
| Phase 1 基础产品 | ✅ | 聊天、设置、会话、Gateway（SSE / Provider / 密钥 / 快照路由） |
| Phase 2 Agent 与安全 | ✅（已重构） | 编排集中在 `packages/engine`；intel 保留快照/索引/注入检测；tools 保留 28 工具规范与校验；旧 Anchor Resolver / TransactionManager / Verification Engine 等已删除（见 M2） |
| Phase 3 高级文档编辑 | ✅ | 页面/样式/表格/OOXML 工具、文档地图、Agent 模式（用户显式授权） |
| Phase 4 原生能力扩展 | ⚠️ | Word Bridge 代码、C# 测试（截至 M3 为 84）与 `doc-fp-v1` 指纹；PowerShell 宿主实测 COM 可用；独立 .NET Bridge 的 ROT/端到端验证受环境限制 |
| Phase 5 视觉闭环与规则引擎 | ⚠️ | PDF Analyzer 页面/留白/视觉 diff 已实现（Python 截至 M3 为 57）；论文规则包已在 M2 删除 |
| Phase 6 产品化 | ⚠️ | Host、安装/卸载/打包脚本、安全自查；M4 修复安装布局的服务托管、健康检查与加载项反向代理；干净 VM 安装未执行 |

---

## Phase 0 技术可行性验证

| 交付单元 | 现状 |
|---|---|
| 诊断加载项、要求集矩阵、能力矩阵、报告导出 | ✅ 代码在 `apps/addin/src/diagnostics/`；2026-12-26 真实 Word 中已运行并保存报告（Word API 探针 available） |
| COM 探针 / 部署路线 | ✅ `tools/phase0/Probe-WordCom.ps1` 等在 PowerShell 宿主实测；结果见 `docs/phase-0-report.md`、`docs/phase0/com-probe.json` |
| 文档身份绑定、混合内容 | ⚠️ `doc-fp-v1`（M1）与开发代理/打包反向代理已实现；真实跨端指纹对拍因 Bridge ROT 看不到会话而不可用；3 文档 20 次绑定未验证 |
| Benchmark 基线 | ⚠️ 26 个用例与运行器在 `benchmarks/`；最新报告 0/26 已执行、26 跳过、结论 `unverified` |
| 快照隐私最小验证 | ✅ 加密快照存储（AES-256-GCM、默认 7 天、2GB 上限、清除）在 `packages/tools/src/snapshots/` 并由 Gateway `/v1/snapshots` 使用；密钥由 scrypt 派生而非 DPAPI/Credential Manager（已知偏差） |

## Phase 1 基础产品

| 交付单元 | 现状 |
|---|---|
| Manifest / Ribbon / 任务窗格 | ✅ `apps/addin/manifest.xml`、`apps/addin/src/commands.ts`、`apps/addin/src/main.tsx` |
| Chat UI / 设置 / 会话历史 | ✅ `apps/addin/src/ui/ChatPanel.tsx`、`SettingsPanel.tsx`、`ConversationList.tsx` + M3 controllers |
| LLM Gateway | ✅ `apps/gateway/src/`：`/health`、`/v1/providers`、`/v1/chat`（SSE）、`/v1/chat/cancel`、`/v1/sessions`、`/v1/snapshots` |
| Provider 配置与能力探测 | ✅ `apps/gateway/src/providers/`；任务窗格「模型」下拉；探测结果为真实上游返回 |
| 中英文 i18n | ✅ `apps/addin/src/i18n/zh-CN.ts`、`en-US.ts`（M3 已将计划影响/对照文案接到端口） |

## Phase 2 Agent 与安全机制（M2 重构后）

| 原交付单元 | 现状 |
|---|---|
| Document Intelligence / 增量索引 / 快照 | ✅ `packages/intel/src/snapshot/`、`index/documentIndex.ts` |
| Anchor Resolver（相似度评分） | ❌ M2 清理时删除；当前锚点为段落 `p_N`，靠计划哈希、策略引擎、版本/身份校验与结构冲突拦截保证不误写（见 M2-KERNEL-API） |
| 上下文预算 / 检索 / 提示注入检测 | ✅ `packages/engine/src/context/`（预算、检索、轮次聚合、留白覆盖）；注入检测在 `packages/intel/src/security/injection.ts` |
| EditPlan / 计划构建·授权·影响·对照 | ✅ `packages/engine/src/plan/` + `packages/protocol/src/editplan.ts` |
| Policy Engine（九步判定，失败关闭） | ✅ `packages/engine/src/policy/policyEngine.ts`、`policyGate.ts` |
| Agent 工具循环 / 文档对话 | ✅ `packages/engine/src/agent/toolLoop.ts`、`chat/documentChat.ts`（旧 `agentLoop` 已删除） |
| 执行编排 / 回滚 / 撤销步数 | ✅ `packages/engine/src/execution/planExecutor.ts`；旧 `TransactionManager` 状态机已删除，由执行器 + 计划授权 + 回滚记账承担 |
| Verification Engine（独立包） | ❌ 独立验证模块已删除；现为 addin 写工具逐条读回验证 + `apps/addin/src/office/ooxml.ts` 的 OOXML 片段校验 + 执行结果 warnings/verification 呈现 |
| 语义工具 | ✅ 28 个工具规范在 `packages/tools/src/specs/`，注册表/校验在 `registry.ts`、`validate.ts`；执行分支在 `apps/addin/src/agent/toolExecutor.ts` |
| Ask / Edit 模式 | ✅ 任务窗格运行模式；编辑模式逐份确认，Agent 模式需用户显式授权本任务 |
| Alpha / 正式安装包 | ⚠️ `installer/Build-Package.ps1` 可产出安装包；产品版本已 bump 至 0.2.0 并本地构建 `dist-package/` 与 `dist-package-0.2.0.zip`（2026-12-26，exit 0；未发布、未 tag；未在干净 VM 安装验证，详见 [RELEASE-0.2.0.md](RELEASE-0.2.0.md)） |

## Phase 3 高级文档编辑

| 交付单元 | 现状 |
|---|---|
| 页面 / 样式 / 表格 / OOXML 工具 | ✅ 规格在 `packages/tools/src/specs/pageTools.ts`、`layoutTools.ts`、`comTools.ts` 等；实现于 `apps/addin/src/office/` 与 `agent/toolExecutor.ts` |
| 文档地图 | ✅ `apps/addin/src/ui/` 文档地图与定位；M3 由 `appController`/`chatController` 提供数据 |
| Agent 模式 | ✅ 显式任务授权（ScopeAuthorization）；换文档/越界失效 |
| 布局验证 | ✅ 写后读回 + PDF 留白分析；真实 Word 内的完整视觉验收未自动化 |

## Phase 4 原生能力扩展

| 交付单元 | 现状 |
|---|---|
| Word Bridge / COM 命令 | ✅ `services/word-bridge/`：`Com/Commands/*`（measure、format、export-pdf、omath、save-copy、undo-record、fingerprint）；C# 测试 84（截至 M3） |
| ROT 多实例绑定、非侵入式绑定 | ⚠️ 实现于 `Com/DocumentResolver.cs`；受限会话中 ROT 枚举为空（`/sessions` 返回 `[]`），真实多文档绑定未验证 |
| 可选书签强绑定（4.3） | ❌ 未实现 |
| 精确测量 / 分页属性 / 导出 / 公式 / 分组撤销 | ⚠️ 代码与契约测试就绪，PowerShell 宿主实测可用；经独立 .NET Bridge 的端到端仍待普通桌面会话验证 |
| Router 接入 COM | ✅ `apps/addin/src/bridge/client.ts` + `agent/toolExecutor.ts` 按能力路由并处理部分写入/超时（M4 修复） |
| Bridge 安全 | ✅ token / Origin / 时间戳 / nonce / 幂等键 / 审计脱敏（`services/word-bridge/Security/`） |

## Phase 5 PDF 视觉闭环与规则引擎

| 交付单元 | 现状 |
|---|---|
| 导出优先级（Office.js → COM 兜底） | ✅ `export_pdf` 先 Office.js `getFileAsync`，失败走 COM 导出并如实提示文件位置 |
| 页面分析 / 异常留白 / 视觉 diff | ✅ `services/pdf-analyzer/pdf_analyzer/`；测试 57（截至 M3） |
| 页面 ↔ 段落映射（5.4） | ❌ 未实现（PDF 侧只观察结果；用 `get_page_of_node` 由 Word 侧回答） |
| 论文规则引擎 / 规则包（5.6–5.7） | ❌ 原 `rules/`、`intel/rules/` 已在 M2 删除；当前没有规则包或规则引擎 |
| 30/100 页端到端（5.8） | ❌ benchmark 未执行（0/26，unverified） |

## Phase 6 产品化

| 交付单元 | 现状 |
|---|---|
| WordAgentHost | ⚠️ `services/host/`：单实例、健康检查、自动重启、Job Object；M4 修复 `bridge.port` 健康探测、安装布局托管 gateway/加载项服务；自动重启故障注入与开机自启未实测 |
| 安装 / 卸载 / 打包 | ⚠️ `installer/` 脚本与 `installer/package/serve-addin.mjs`（静态 + `/__gw` `/__pdf` `/__bridge` 反向代理）；干净 VM 安装/卸载未执行 |
| 服务打包 | ✅ `Build-Package.ps1` 路线：Node SEA、.NET self-contained、PyInstaller onefile；实际产物与体积以构建输出为准 |
| 安全加固 | ⚠️ token/ACL/日志脱敏/路径守卫已完成；Credential Manager/DPAPI、请求签名、代码签名未做；快照密钥为 scrypt 派生 |
| Skills / 记忆 / MCP | ⚠️ 内置 Markdown Skills 迁入 `packages/engine/skills/`（随提示注入，无外部导入/签名/权限清单）；SQLite 记忆与 MCP 未实现 |
| Beta 发布与回滚 | ⚠️ 0.2.0 为本地发布候选（版本已 bump 至 0.2.0、本地构建候选包）；未 tag、未 push、未发布；回滚靠撤销/重做与安装 journal |

---

## 已删除、不要再引用的旧路径

以下路径在 M2 清理/重构后已不存在，历史文档或旧笔记若引用它们均属过期：

- `packages/extensions/`（Skills 解析/内置内容迁入 `packages/engine/skills/`；SQLite 记忆、MCP Client 从未落地）
- `rules/`、`packages/intel/src/rules/`、`packages/intel/src/anchor/`、`packages/intel/src/verification/`、`packages/intel/src/budget/`
- `packages/engine/src/transaction/`、`packages/engine/src/router/`、`packages/engine/src/capability/`、`packages/engine/src/agent/agentLoop.ts`、`packages/engine/src/settings/`
- `packages/tools/src/ports/`、`packages/tools/src/pipeline/`（执行管线与端口已由 `packages/engine` 吸收；tools 只保留规范/注册/校验/快照存储）

原始计划文本 `development-plan.md` 保留作历史基线，其中提到的上述模块属于“最初计划”，不代表当前存在。
