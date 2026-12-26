# 工程接口契约地图（INTERFACES）

> 版本：v2（2026-12-26，M4 文档对账）。v1 初稿写于并行开发阶段，其中 Anchor Resolver、验证引擎、事务状态机、
> 规则包、AgentLoop、MCP/记忆等模块已在 M2 清理或重构中删除；本文件不再复述它们的签名。
> 本文件只做**入口地图**：每个包的权威定义在源码与对应专项文档，签名以源码/编译产物为准。

## 0. 通用约定

- 全部 ESM；包内相对导入带 `.js` 后缀（gateway 用 `.ts`），只导出**具名**符号，不使用 default export。
- 纯逻辑包（protocol / intel / engine / tools 主入口）**禁止**引用 `office-js`、DOM、React、IndexedDB、`fetch` 与 Node 专有 API；
  `tools` 的 `@word-agent/tools/snapshots` 子路径是明确的 Node-only 例外（`node:fs` / `node:crypto`，仅 Gateway 使用）。
- Office.js / OOXML 适配器只在 `apps/addin/src/office/`；IO 编排只在 `apps/addin/src/controllers/`、`hooks/` 与既有服务模块（见 `apps/addin/src/architecture.test.ts`）。
- 错误用 `ToolResult.error` 或带 `code` 的类型化错误；业务语义不靠裸 `throw new Error("...")`。
- 测试数量、覆盖率与发布验证状态不写在本文件；见 [TESTING.md](TESTING.md) 与 [RELEASE-0.2.0.md](RELEASE-0.2.0.md)。

## 1. `@word-agent/protocol` — 契约与规范指纹

源码 `packages/protocol/src/`，入口 `index.ts` 重导出：

| 模块 | 内容 |
|---|---|
| `fingerprint.ts` | **`doc-fp-v1` 唯一实现**：`normalizeText`、`hashText`、`sha256Hex`、`documentFingerprint({ paragraphCount, firstText, lastText })`；契约见 [FINGERPRINT-CONTRACT.md](FINGERPRINT-CONTRACT.md)，共享向量 `packages/protocol/vectors/doc-fp-v1.json` |
| `capability.ts` | `CapabilityId` / `CapabilityMatrix` / 能力记录 |
| `document.ts` | `DocumentNode`、`DocumentSnapshot`、`AnchorQuery` 等文档类型 |
| `editplan.ts` | `EditPlan`、`Operation`、`PlanAuthorization`、`ScopeAuthorization` 等计划类型 |
| `transaction.ts` | 事务/快照/回滚相关类型（`SnapshotRef` 等；TransactionManager 类已删除） |
| `tool.ts` / `schemas.ts` | 工具结果与 JSON Schema 类型 |
| `verification.ts` / `policy.ts` / `events.ts` | 校验结论、策略判定、Gateway SSE 事件类型 |

依赖：无。下游不得私改既有字段；需要新字段时先改本包并跑 `packages/protocol` 测试。

## 2. `@word-agent/intel` — 文档理解

源码 `packages/intel/src/`；M2 清理后入口仅导出：

- 哈希重导出（规范实现在 protocol）：`normalizeText`、`hashText`、`sha256Hex`、`documentFingerprint`
- 快照：`createSnapshot`、`computeChapterPaths`（`snapshot/create.ts`、`snapshot/chapterPath.ts`）
- 增量索引：`DocumentIndex` 及其查询/更新/统计类型（`index/documentIndex.ts`）
- 提示注入检测：`scanForInjection`、`formatInjectionWarning`（`security/injection.ts`）

不再包含：Anchor Resolver 相似度解析、`verification/`、`budget/contextBudgeter`、`rules/`。
测试要求：vitest，V8 门槛 statements/functions/lines ≥85%、branches ≥75%（见 `packages/intel/vitest.config.ts`）。

## 3. `@word-agent/engine` — 共享编排内核（M2）

**完整导出清单与签名见 [M2-KERNEL-API.md](M2-KERNEL-API.md)**（该文件给出 66 个运行时导出与端口定义；若后续新增导出以 `packages/engine/src/index.ts` 为准）。

| 模块目录 | 职责 | 关键入口 |
|---|---|---|
| `policy/` | 九步策略引擎 + 策略闸门（失败关闭） | `policyEngine.ts`、`policyGate.ts` |
| `plan/` | 计划构建、授权、影响/结构冲突、修改对照 | `planBuilder.ts`、`authorization.ts`、`planImpact.ts`、`planDiff.ts` |
| `context/` | 工具结果裁剪（保留元信息与结论）、检索、轮次聚合、留白覆盖摘要 | `contextBudget.ts`、`search.ts`、`roundAggregator.ts`、`pageCoverage.ts` |
| `agent/` | 工具循环（泛型 Ctx + 注入执行端口） | `toolLoop.ts` |
| `chat/` | 文档对话计划（引用/润色/改写绑定校验，端口化） | `documentChat.ts` |
| `execution/` | 计划执行、回滚步数记账、部分写入/未知结果语义 | `planExecutor.ts` |
| `skills/` | 内置 Skill 解析/选择/注入（Markdown 原文在 `packages/engine/skills/*.md`） | `parse.ts`、`builtin.ts` |

依赖：`@word-agent/protocol`、`@word-agent/intel`（仅注入检测两个函数）。`tools` / `addin` 通过它编排，反向依赖不允许。
测试要求：vitest，V8 门槛 statements/functions/lines ≥85%、branches ≥75%。

## 4. `@word-agent/tools` — 语义工具规范与校验

源码 `packages/tools/src/`：

- 主入口（browser-safe）：`TOOL_SPECS`、`getToolSpec`、`listToolsFor`、`capabilitiesSatisfied`、`highRiskToolNames`（`registry.ts`）；`validateToolInput`、`checkSemantics`（`validate.ts`）；28 个工具定义在 `specs/readTools.ts`、`textTools.ts`、`layoutTools.ts`、`comTools.ts`、`pageTools.ts`。
- Node-only 子路径 `@word-agent/tools/snapshots`：`EncryptedSnapshotStore`、`DerivedKeyProvider`、`cleanupExpired` / `enforceDiskLimit` / `purgeAll` 等（`snapshots/encryptedSnapshotStore.ts`），仅 Gateway 的快照路由使用；**不得**进入主 barrel。
- 工具执行分支不在本包：见 `apps/addin/src/agent/toolExecutor.ts`、`packages/engine/src/execution/planExecutor.ts`。

新增/重命名工具时需同步：`specs/` 分组与契约顺序、`apps/addin/src/agent/toolCoverage.test.ts` 等覆盖测试、README/HOW-TO-USE 的「28 个工具」与 `apps/addin/src/devDocs.test.ts`。

## 5. `apps/addin` — 任务窗格（M3 结构）

```
apps/addin/src/
  main.tsx / App.tsx     启动与页面装配（App 通过 useAppBootstrap + appController 取数）
  commands.ts            Ribbon 命令
  controllers/           IO 编排：chat / plan / operationLog / settings / diagnostics / conversation / app
  hooks/                 启动等 React hooks
  ui/                    纯展示组件（ChatPanel、EditPlanCard、OperationLog、SettingsPanel、ConversationList…）
  diagnostics/           诊断探针、报告生成/投递、DiagnosticsPanel + controller
  office/                Office.js / OOXML 适配器：host、session、reader、writer、ooxml、pages、styles、tables、file、docxFile、capabilities、undo…
  bridge/                Word Bridge 客户端（健康、会话、format/measure/export、协议头、同源前缀重写）
  gateway/               LLM Gateway 客户端（SSE）
  pdf/                   PDF Analyzer 客户端
  agent/                 工具执行接线与薄包装：agentClient、toolExecutor、documentChat、skills、planExecutor
  state/                 store、slices、settings、IndexedDB 会话/操作记录
  i18n/                  zh-CN / en-US
```

**硬性要求**（由 `architecture.test.ts` 等守卫）：

- UI 组件不直接值导入 office/gateway/bridge/pdf/agent/sessionStore/settings/probes/report/collector，不直接调用 `Office.*` / `Word.*` / `fetch` / `indexedDB`；每个数据面板走自己的 controller。
- 所有写操作走 `dryRun → 策略 → EditPlan → 用户批准 → 执行 → 读回验证`；诊断页修改类测试只对独立测试文档生效。
- 报告结构见 [PHASE0-REPORT-SCHEMA.md](PHASE0-REPORT-SCHEMA.md)；`doc.fingerprintCrossCheck` 在 Bridge `/sessions` 不可见时如实为 unavailable。

## 6. `apps/gateway` — 本地 LLM Gateway（Fastify）

仅监听 `127.0.0.1`；除 `/health` 外需要 `X-WAI-Token` 与白名单 `Origin`；请求日志脱敏、限流、超时、上游错误归一化为 `StreamEvent.error`。

| 方法 | 路径 | 说明 |
|---|---|---|
| GET | `/health` | `{ ok, version, uptimeMs, providers, ... }`（含实际状态目录等运维字段） |
| GET / POST / DELETE | `/v1/providers`、`/v1/providers/:id` | Provider 列表/新增更新/删除（密钥独立写入 `secrets.json`，不随列表返回） |
| POST | `/v1/providers/:id/probe` | 真实探测上游流式/工具调用能力 |
| POST | `/v1/chat` | SSE 流式对话（事件与 protocol `StreamEvent` 一致） |
| POST | `/v1/chat/cancel` | 取消指定 `requestId` |
| GET / PUT / DELETE | `/v1/sessions`、`/v1/sessions/:id` | 会话持久化 |
| POST / GET / DELETE | `/v1/snapshots`、`/v1/snapshots/:id`、`/v1/snapshots/stats` | 加密快照存取、过期/配额清理、批量清除（仅接受 docx） |

路由实现：`apps/gateway/src/routes/`；配置/状态目录：`config.ts`；鉴权/ACL：`security.ts`。

## 7. 本地服务与 benchmarks

- `services/word-bridge`、`services/pdf-analyzer` 的 HTTP 字段、鉴权、错误语义见 [SERVICES-HTTP-CONTRACT.md](SERVICES-HTTP-CONTRACT.md)。
  **注意**：`/doc/measure` 与 `/doc/format` 的 `paragraphIndex` 是 **1-based**（Word `Paragraphs.Item` 语义），addin 锚点 `p_N` 是 **0-based**；addin 客户端在调用处 +1 / 读回 -1。
- `services/host` 见 `services/host/README.md`；安装布局与代理见 `installer/README.md`。
- `benchmarks` 独立子项目，只依赖 `@word-agent/protocol` 类型与 yaml；用例见 `benchmarks/cases/`；当前 0/26 执行、结论 `unverified`，见 `benchmarks/reports/latest.md`。

## 8. 文档与守卫的对应关系

| 守卫 | 保护什么 |
|---|---|
| `apps/addin/src/devDocs.test.ts` | README / HOW-TO-USE / MODEL-SETUP 中的工具数量、反引号工具/字段名、中文排版单位说明 |
| `apps/addin/src/architecture.test.ts` | UI 组件不直接碰 IO；编排在 controllers |
| `apps/addin/src/devScripts.test.ts` | `tools/dev/*.ps1` 必须 UTF-8 BOM 且可正确解码 |
| `pnpm guard:probe` | 上述静态守卫本身是否真能抓到坏例子 |
