# ADR-0008 包边界

- 状态：Accepted（经 2026-12-26 修订；见文末「修订记录」）
- 日期：2026-12-02

## 决策

| 包 | 职责 | 依赖 |
|---|---|---|
| `@word-agent/protocol` | 纯类型与纯函数协议、JSON Schema、规范文档指纹 `doc-fp-v1` | 无 |
| `@word-agent/intel` | 快照构建/章节路径、增量索引、提示注入检测 | protocol |
| `@word-agent/engine` | 共享编排内核：Policy Engine、计划构建/授权/影响/对照、上下文预算与检索、工具循环、文档对话、计划执行与回滚、Skills | protocol, intel |
| `@word-agent/tools` | 语义工具规范、注册表、Schema/语义校验；`@word-agent/tools/snapshots` 子路径提供加密快照存储（Node-only） | protocol, intel, zod |
| `@word-agent/addin` | 任务窗格 UI + controllers/hooks + Office.js/OOXML 适配器 + 工具执行接线 | engine, intel, protocol, tools 及 UI 依赖 |
| `@word-agent/gateway` | LLM 代理（Fastify）、会话与快照路由 | protocol, tools, zod / fastify |
| `benchmarks` | 独立测试子项目，**不依赖**产品运行时代码 | protocol（仅类型）、yaml |

## 理由

把“可测试的纯逻辑”与“只能在 Word 中运行的适配器”彻底分开：纯逻辑包全部可在 Node 下用
vitest 做单元测试，addin 只保留 UI、薄适配层与 IO 编排。benchmarks 独立可避免用产品代码证明产品正确。

## 后果

- protocol 零依赖；intel / engine / tools 只依赖下层纯逻辑包（及 zod），可在 Node 下测试，便于审计与复用。
- 任何需要 Office.js 的逻辑都不得下沉到纯逻辑包，只能通过端口/上下文注入。
- `apps/addin/src/office/` 是唯一允许 import Office.js 的地方；UI 组件只渲染并调用 controller。

## 修订记录

### 2026-12-26（M1–M4 重构后）

- **M2 清理**：原 `packages/extensions`（Skills 解析/内置内容、SQLite 记忆、MCP Client 计划）与 `rules/` 已删除；
  Skills 的解析/内置内容/选择迁入 `packages/engine/src/skills/` 与 `packages/engine/skills/*.md`，记忆与 MCP 从未落地。
- **编排上移**：原 addin 内的工具循环、计划构建/影响/对照、策略闸门、上下文预算、文档对话、执行/回滚迁入 `packages/engine`；
  intel 的 Anchor Resolver、独立 Verification Engine、上下文预算器、规则包删除；tools 的执行管线/端口删除，只保留规范、注册、校验与快照存储。
- **依赖更正**：原文“core 包零运行时依赖”只对 protocol 成立；intel 依赖 protocol，engine 依赖 protocol + intel，`tools` 依赖 protocol + intel + zod，
  gateway 依赖 protocol + tools。`@word-agent/tools/snapshots` 是 Node-only 子路径，不得进入 browser barrel。
- **M3**：`apps/addin` 新增 `controllers/`、`hooks/`、`state/slices/`；组件通过 controller 访问 IO，`architecture.test.ts` 守卫。
- **M1**：`doc-fp-v1` 规范指纹的唯一 TS 实现在 `packages/protocol/src/fingerprint.ts`（C# 对应实现见 `services/word-bridge/Com/DocumentResolver.cs`），intel 只重导出。

当前状态与更多细节见 `docs/engineering/M2-KERNEL-API.md`、`docs/engineering/PHASE-PLAN.md` 与 `README.md`。
