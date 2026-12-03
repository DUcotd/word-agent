# word-agent — Word 专业文档 AI Agent

面向 Windows Microsoft 365 Word 的本地 AI Agent 加载项：所有写操作都经过
**EditPlan → 预览 → 确认 → 事务执行 → 多层验证 → 可恢复** 的闭环。

| 文档 | 内容 |
|---|---|
| [development-plan.md](development-plan.md) | 总体开发计划与架构基线 |
| [docs/engineering/PHASE-PLAN.md](docs/engineering/PHASE-PLAN.md) | 逐阶段交付单元与实现状态 |
| [PROGRESS.md](PROGRESS.md) | 实际进度、已验证事实、待验证清单 |
| [CHANGELOG.md](CHANGELOG.md) | 变更记录 |
| [docs/phase-0-report.md](docs/phase-0-report.md) | Phase 0 真机验证报告（含实测数据） |
| [docs/adr/](docs/adr/) | 10 篇架构决策记录 |
| [docs/engineering/HOW-TO-USE.md](docs/engineering/HOW-TO-USE.md) | **操作手册**：从零启动到侧载、配置模型、诊断 |
| [docs/engineering/TESTING.md](docs/engineering/TESTING.md) | 测试与验证报告：真机验证了什么、什么还没验证 |
| [docs/engineering/MODEL-SETUP.md](docs/engineering/MODEL-SETUP.md) | 模型接入：已配置的服务、能力实测、换模型 |
| [docs/engineering/ENVIRONMENT.md](docs/engineering/ENVIRONMENT.md) | **必读**：本机环境约束 |

## 仓库结构

| 路径 | 说明 |
|---|---|
| `packages/protocol` | 跨进程协议：EditPlan、双授权、AnchorQuery、ToolResult、事务上下文 |
| `packages/intel` | Document Intelligence：Anchor Resolver、增量索引、OOXML 验证、上下文预算 |
| `packages/engine` | 能力注册表、Policy Engine、Transaction Manager、Tool Router、Agent Loop |
| `packages/tools` | 27 个语义工具、Schema 校验、**EditPipeline**、**AES-256-GCM 加密快照存储** |
| `packages/extensions` | Markdown Skills、SQLite 记忆、MCP Client（权限隔离） |
| `apps/addin` | Word 任务窗格：Office.js 适配层、UI、Phase 0 诊断页 |
| `apps/gateway` | 本地 LLM Gateway（Fastify：SSE、Provider 探测、密钥、会话） |
| `services/word-bridge` | .NET 10 COM 桥：STA 队列、ROT 多实例、精确测量、导出、OMaths |
| `services/pdf-analyzer` | Python + PyMuPDF：页面/留白分析、视觉 diff |
| `services/host` | .NET 10 托盘宿主：单实例、健康检查、Job Object 兜底清理 |
| `installer` | 安装/卸载/打包脚本 + 安全自查清单 |
| `benchmarks` | 独立 Benchmark：26 用例、11 fixture、运行器与报告 |
| `rules/` | 中文论文规则包 |
| `tools/` | 开发脚本、Phase 0 COM 探针与报告收集器 |

## 快速开始

```powershell
pnpm install
pnpm -r run test                                                     # 1020 TypeScript 测试
powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1 # 52 C# + 52 Python 测试

# 开发
powershell -ExecutionPolicy Bypass -File tools/dev/New-DevCert.ps1
pnpm dev:addin     # https://localhost:3000
pnpm dev:gateway   # http://127.0.0.1:5178

# 侧载 / 安装 / 打包
powershell -ExecutionPolicy Bypass -File tools/dev/Install-Addin.ps1
powershell -ExecutionPolicy Bypass -File installer/Install.ps1 -WhatIf
powershell -ExecutionPolicy Bypass -File installer/Build-Package.ps1
```

## 环境要求

见 [docs/engineering/ENVIRONMENT.md](docs/engineering/ENVIRONMENT.md)。三个非显而易见的点：

1. .NET SDK 在 `.tools/dotnet`（仓库内），需用 `tools/dev/Invoke-Dotnet.ps1` 调用；
2. 所有 `.ps1` 必须带 UTF-8 BOM（系统只有 PowerShell 5.1）；
3. 证书用 PFX 而非 PEM（PowerShell 5.1 无法导出 PEM 私钥）。

## 设计约束

1. **准确优先于功能数量**：目标不唯一时拒绝写入。
2. **默认非侵入**：打开插件、建立索引、读取页面信息都不修改文档。
3. **计划中心**：所有修改围绕同一份 EditPlan；计划变化 → 旧授权自动失效。
4. **适配器隐藏**：模型只面对语义工具，Office.js / OOXML / COM / PDF 由 Tool Router 决定。
5. **失败关闭**：锚点不唯一、版本不符、能力未探测、授权缺失，一律拒绝而非猜测。
6. **真实验收**：mock 只用于单元测试；未真机验证的能力标记"待验证"，绝不虚构结果。

## 当前状态

**这是一个可用的 ChatGPT for Word 式插件**：在 Word 右侧边栏对话，AI 能读文档、定位段落、
并真正修改文档（格式、上标、分页、样式、表格行、删除），改完逐条读回验证。

7 个阶段全部实现：约 30,000 行非测试代码，**1167 个测试全绿**
（TypeScript 1063 + C# 52 + Python 52）。

- 工具调用已完整接线：15 个语义工具接入任务窗格，Edit 模式经计划卡片确认后执行。
- 真机验证 12 项 COM 能力（Range.Information、PageBreakBefore、OMaths、PDF 导出等）。
- Office.js 侧与安装包需在普通桌面会话完成最后验证 —— 详见
  [PROGRESS.md](PROGRESS.md) 的"待真机验证清单"。

上手步骤见 [docs/engineering/HOW-TO-USE.md](docs/engineering/HOW-TO-USE.md)。