# word-agent — Word 专业文档 AI Agent

面向 Windows Microsoft 365 Word 的本地 AI 加载项。在 Word 右侧任务窗格里对话，
AI 能读文档、定位段落，并**真正修改文档**——但每一次写入都必须走完
**EditPlan → 预览 → 确认 → 事务执行 → 多层验证 → 可恢复** 的闭环，
而不是"让模型直接改文档"。

- **计划中心**：模型只产出 EditPlan，任务窗格展示「改什么、改几处、风险、影响范围」，批准后才执行。
- **失败关闭**：锚点不唯一、版本不符、能力未探测、授权缺失时一律拒绝写入，绝不猜测。
- **可验证可回滚**：改完逐条读回验证；整份计划可撤销/重做；快照 AES-256-GCM 加密存储。
- **本地优先**：LLM Gateway 跑在本机回环地址，密钥不出本机，文档内容只在本机进程间流转。

## 能力一览

| 能力 | 状态 | 说明 |
|---|---|---|
| 侧栏流式对话 | ✅ | 文档问答、选区润色、论文排版共用一条对话 |
| 读文档：正文/搜索/大纲/选区/页码/表格/版面 | ✅ | 28 个语义工具（`packages/tools/src/specs`） |
| 写文档：格式、引用上标、选区替换、分页、样式、表格行、删除 | ✅ | 经计划卡片批准后执行，改完读回验证 |
| 引用上标只改 `[1]` 本身，不动整段正文 | ✅ | 子范围定位（`Range.search`） |
| 样式名本地化（「Heading 1」⇄「标题 1」自动解析） | ✅ | 匹配不到会列出可用样式，绝不模糊匹配 |
| 中文排版单位（1.5 倍行距、首行缩进 2 字符、左右缩进 2 字符） | ✅ | `lineSpacingMultiple` / `firstLineIndentChars` / `leftIndentChars` |
| 计划卡片（改什么、几处、风险、批准/拒绝/执行结果） | ✅ | 计划一变，旧授权自动失效 |
| 撤销/重做整份计划 | ✅ | 依赖 WordApiDesktop 1.4，不可用时按钮禁用并说明原因 |
| 工具调用轨迹（每步耗时与结果）、文档地图 | ✅ | 每轮自动清空 |
| 诊断页（能力矩阵、性能基线、报告导出） | ✅ | 实测结论会写回能力矩阵 |
| 精确分页 / 公式 / 原生 PDF 导出（COM） | ⚠️ | 代码就绪，需普通桌面会话真机验证 |

## 工作原理

```
Word 任务窗格 (apps/addin)
   │  语义工具调用（读/写，不含任何 Office.js 细节）
   ▼
Agent Loop (packages/engine) ── Policy Engine ── Transaction Manager
   │                              │
   │  文档理解                    │  授权 / 失败关闭
   ▼                              ▼
Document Intelligence      EditPipeline (packages/tools)
(packages/intel)                  │
   │                              ├─ Office.js 适配器
   ▼                              ├─ .NET COM 桥 (services/word-bridge)
Anchor Resolver                   └─ Python/PyMuPDF 视觉闭环 (services/pdf-analyzer)
   │
   ▼
LLM Gateway (apps/gateway) → 模型服务（本机回环，SSE 流式）
```

一次修改的完整生命周期：

1. 模型提出 `EditPlan`（工具名 + 参数 + 锚点），不直接接触 Office.js / OOXML / COM。
2. 任务窗格渲染计划卡片：受影响位置、风险等级、保护区域（如参考文献区）。
3. 用户批准 → 双授权通过 → Transaction Manager 记录三版本模型（读/写/验证）。
4. Tool Router 按能力选择适配器执行；结构性问题（如删除段落导致下标漂移）在执行层被拦下并要求拆分。
5. 逐条读回验证；不一致即失败关闭，可整份撤销。

## 仓库结构

| 路径 | 说明 |
|---|---|
| `packages/protocol` | 跨进程协议：EditPlan、双授权、AnchorQuery、ToolResult、事务上下文 |
| `packages/intel` | 文档理解：Anchor Resolver、增量索引、OOXML 验证、上下文预算 |
| `packages/engine` | 能力注册表、Policy Engine、Transaction Manager、Tool Router、Agent Loop |
| `packages/tools` | 28 个语义工具、Schema 校验、EditPipeline、AES-256-GCM 加密快照存储 |
| `packages/extensions` | Markdown Skills、SQLite 记忆、MCP Client（权限隔离） |
| `apps/addin` | Word 任务窗格：Office.js 适配层、React UI、诊断页 |
| `apps/gateway` | 本地 LLM Gateway（Fastify：SSE、Provider 探测、密钥、会话） |
| `services/word-bridge` | .NET 10 COM 桥：STA 队列、ROT 多实例绑定、精确测量、导出、OMaths |
| `services/pdf-analyzer` | Python + PyMuPDF：页面/留白分析、视觉 diff |
| `services/host` | .NET 10 托盘宿主：单实例、健康检查、Job Object 兜底清理 |
| `installer` | 安装/卸载/打包脚本 + 安全自查清单 |
| `benchmarks` | 独立 Benchmark：用例、fixture、运行器与报告 |
| `rules` | 中文论文规则包 |
| `tools/dev` | 开发脚本、COM 探针、验证与计数脚本 |

## 快速开始

### 环境要求

Windows 10/11 + Microsoft 365 Word 桌面版、Node.js 24、pnpm（版本见 `package.json` 的 `packageManager`）、
.NET 10 SDK（在仓库内 `.tools/dotnet`，用 `tools/dev/Invoke-Dotnet.ps1` 调用）、Python 3.11+。

三个容易踩的坑，详见 [docs/engineering/ENVIRONMENT.md](docs/engineering/ENVIRONMENT.md)：

1. .NET SDK 在 `.tools/dotnet`（仓库内），必须用 `tools/dev/Invoke-Dotnet.ps1` 调用；
2. 所有 `.ps1` 必须存为 UTF-8 **带 BOM**（本机只有 PowerShell 5.1）；
3. 证书用 PFX 而非 PEM（PowerShell 5.1 无法导出 PEM 私钥）。

### 首次准备

```powershell
pnpm install
pnpm build:packages                 # 共享包先构建，addin 依赖它们

# 生成开发证书并让 Word 信任（会弹一次安全确认，选「是」）
powershell -ExecutionPolicy Bypass -File tools/dev/New-DevCert.ps1 -Trust
```

`-Trust` 不能省：任务窗格只加载 https 源，自签名证书未导入受信任根会显示空白页。

### 启动

```powershell
pnpm dev:gateway    # http://127.0.0.1:5178
pnpm dev:addin      # https://localhost:3000
```

侧载到 Word：

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/Install-Addin.ps1
```

完整的模型配置、侧载、诊断流程见 [docs/engineering/HOW-TO-USE.md](docs/engineering/HOW-TO-USE.md)。

## 常用命令

| 命令 | 作用 |
|---|---|
| `pnpm build` | 构建全部共享包与两个 app |
| `pnpm build:packages` | 只构建共享包 |
| `pnpm typecheck` | 严格 TypeScript 类型检查 |
| `pnpm test` | 全部工作区 Vitest 套件 |
| `pnpm verify` | 一键验证：TypeScript + Python + 汇总 |
| `pnpm smoke` | 端到端冒烟（需 Gateway 在运行） |
| `pnpm verify:word` | Word 内加载与运行证据（先关闭 Word） |
| `pnpm count` | 统计源码文件与非测试代码行 |
| `powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1` | 构建 .NET 服务并跑 C#/Python 测试 |

单文件测试：`pnpm --filter @word-agent/addin run test src/office/host.test.ts`。

## 打包与安装

```powershell
powershell -ExecutionPolicy Bypass -File installer/Install.ps1 -WhatIf   # 预演
powershell -ExecutionPolicy Bypass -File installer/Build-Package.ps1     # 生成安装包
```

安装包包含 add-in（vite-dist）、gateway（node-sea）、word-bridge 与 host（self-contained win-x64）、
pdf-analyzer（PyInstaller onefile）。实测体积与启动证据见 [PROGRESS.md](PROGRESS.md)。

## 设计约束

1. **准确优先于功能数量**：目标不唯一时拒绝写入。
2. **默认非侵入**：打开插件、建立索引、读取页面信息都不修改文档。
3. **计划中心**：所有修改围绕同一份 EditPlan；计划变化 → 旧授权自动失效。
4. **适配器隐藏**：模型只面对语义工具，Office.js / OOXML / COM / PDF 由 Tool Router 决定。
5. **失败关闭**：锚点不唯一、版本不符、能力未探测、授权缺失，一律拒绝而非猜测。
6. **真实验收**：mock 只用于单元测试；未真机验证的能力标记「待验证」，绝不虚构结果。

架构决策记录见 [docs/adr/](docs/adr/)（进程归属、两级文档身份、Anchor Resolver、
事务三版本模型、EditPlan 双授权、适配器路由、快照隐私生命周期、包边界、失败关闭默认值）。

## 当前状态

7 个阶段（Phase 0–6）代码全部落地：`pnpm count` 实测 **264 个源文件 / 52,042 行非测试代码**。
能力矩阵、测试数量与真机验证结论以 [PROGRESS.md](PROGRESS.md) 和
[docs/engineering/TESTING.md](docs/engineering/TESTING.md) 为准——那些数字由脚本生成，不手填。

**已验证**：12 项 COM 能力在真实 Word 中实测通过（Range.Information 页码/纵向、
ParagraphFormat.PageBreakBefore、TableRow.AllowBreakAcrossPages、Range.OMaths、
UndoRecord.StartCustomRecord、隐藏书签、PageSetup、ExportAsFixedFormat 等）。

**待真机验证**：Office.js 侧要求集矩阵（WordApi 1.1–1.9、WordApiDesktop 1.2/1.4、
WordApiHiddenDocument 1.3/1.5）、`getFileAsync` PDF/压缩快照、SaveCopyAs 无副作用备份、
多文档绑定正确率、混合内容连通性（https→http 回环）、干净 VM 上的真实安装。
清单与阻塞原因见 [PROGRESS.md](PROGRESS.md) 的「待真机验证清单」。

## 文档索引

| 文档 | 内容 |
|---|---|
| [docs/engineering/HOW-TO-USE.md](docs/engineering/HOW-TO-USE.md) | **操作手册**：从零启动到侧载、配置模型、诊断 |
| [docs/engineering/ENVIRONMENT.md](docs/engineering/ENVIRONMENT.md) | **必读**：本机环境约束 |
| [docs/engineering/MODEL-SETUP.md](docs/engineering/MODEL-SETUP.md) | 模型接入：已配置服务、能力实测、换模型 |
| [docs/engineering/TESTING.md](docs/engineering/TESTING.md) | 测试与验证报告：验证了什么、什么还没验证 |
| [docs/engineering/INTERFACES.md](docs/engineering/INTERFACES.md) | 模块间接口定义 |
| [docs/engineering/SERVICES-HTTP-CONTRACT.md](docs/engineering/SERVICES-HTTP-CONTRACT.md) | 本地服务 HTTP 契约 |
| [docs/engineering/PHASE-PLAN.md](docs/engineering/PHASE-PLAN.md) | 逐阶段交付单元与实现状态 |
| [development-plan.md](development-plan.md) | 总体开发计划与架构基线 |
| [PROGRESS.md](PROGRESS.md) | 实际进度、已验证事实、待验证清单 |
| [CHANGELOG.md](CHANGELOG.md) | 变更记录 |
| [docs/phase-0-report.md](docs/phase-0-report.md) | Phase 0 真机验证报告（含实测数据） |
| [AGENTS.md](AGENTS.md) | 贡献指南：结构、构建、风格、提交约定 |

## 贡献

提交前请阅读 [AGENTS.md](AGENTS.md)：两空格缩进（TypeScript/TSX）、四空格（C#/Python）、
提交信息用简短的祈使句（如 `Fix undo verification`）、改任务窗格文案时同步更新
`apps/addin/src/i18n/` 下的两种语言。

## 许可

[MIT](LICENSE) © 2026 DUcotd
