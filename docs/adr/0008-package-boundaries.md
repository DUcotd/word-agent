# ADR-0008 包边界

- 状态：Accepted
- 日期：2026-12-02

## 决策

| 包 | 职责 | 依赖 |
|---|---|---|
| `@word-agent/protocol` | 纯类型与纯函数协议、JSON Schema | 无 |
| `@word-agent/intel` | Document Intelligence、Anchor Resolver、Verification Engine | protocol |
| `@word-agent/engine` | Policy Engine、Transaction Manager、Tool Router、Agent Loop | protocol, intel |
| `@word-agent/tools` | 语义工具元数据、Schema 校验、dry-run 计划 | protocol, intel, engine |
| `@word-agent/addin` | 任务窗格 UI + Office.js/OOXML 适配器实现 | 全部 |
| `@word-agent/gateway` | LLM 代理（Fastify） | protocol |
| `benchmarks` | 独立测试子项目，**不依赖**产品运行时代码 | protocol（仅类型） |

## 理由

把“可测试的纯逻辑”与“只能在 Word 中运行的适配器”彻底分开：core 全部可在 Node 下用
vitest 做单元测试，addin 只保留薄适配层。benchmarks 独立可避免用产品代码证明产品正确。

## 后果

- core 包零运行时依赖，便于审计与复用。
- 任何需要 Office.js 的逻辑都不得下沉到 core，只能通过 ToolContext 注入。
