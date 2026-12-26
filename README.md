# word-agent — Word 专业文档 AI Agent

面向 Windows Microsoft 365 Word 的本地 AI 加载项。在 Word 右侧任务窗格里对话，
AI 能读文档、定位段落，并**真正修改文档**——但每一次写入都必须走完
**EditPlan → 预览 → 确认 → 执行 → 逐条读回验证 → 可撤销/回滚** 的闭环，
而不是“让模型直接改文档”。

- **计划中心**：模型只产出 EditPlan，任务窗格展示「改什么、改几处、风险、影响范围」，批准后才执行。
- **失败关闭**：锚点不唯一、版本不符、能力未探测、授权缺失时一律拒绝写入，绝不猜测。
- **可验证可回滚**：改完逐条读回验证；整份计划可撤销/重做；快照 AES-256-GCM 加密存储。
- **本地优先**：LLM Gateway 跑在本机回环地址，密钥不出本机，文档内容只在本机进程间流转。

## 能力一览

| 能力 | 状态 | 说明 |
|---|---|---|
| 侧栏流式对话 | ✅ | 文档问答、选区润色、论文排版共用一条对话 |
| 读文档：正文/搜索/大纲/选区/页码/表格/版面 | ✅ | 28 个语义工具（`packages/tools/src/specs`） |
| 写文档：格式、引用上标、选区替换、分页、样式、表格行、删除、备份 | ✅ | 经计划卡片批准后执行，改完读回验证 |
| 引用上标只改 `[1]` 本身，不动整段正文 | ✅ | 子范围定位（`Range.search`） |
| 样式名本地化（「Heading 1」⇄「标题 1」自动解析） | ✅ | 匹配不到会列出可用样式，绝不模糊匹配 |
| 中文排版单位（1.5 倍行距、首行缩进 2 字符、左右缩进 2 字符） | ✅ | `lineSpacingMultiple` / `firstLineIndentChars` / `leftIndentChars` |
| 计划卡片（改什么、几处、风险、批准/拒绝/执行结果） | ✅ | 计划一变，旧授权自动失效 |
| 撤销/重做整份计划 | ✅ | 依赖 WordApiDesktop 1.4，不可用时按钮禁用并说明原因 |
| 工具调用轨迹（每步耗时与结果）、文档地图 | ✅ | 每轮自动清空 |
| 诊断页（能力矩阵、性能基线、报告导出） | ✅ | 实测结论会写回能力矩阵 |
| 精确分页 / 公式 / 原生 PDF 导出（COM） | ⚠️ | 代码就绪；Phase 0 在 PowerShell COM 宿主中实测可用，经独立 .NET Bridge 的端到端真机验证受 ROT 枚举限制，见 [RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md) |

## 工作原理

```
Word 任务窗格 (apps/addin)
  UI 组件 (ui/ · diagnostics/) → controllers/ · hooks/ → 工具执行接线 (agent/toolExecutor.ts)
     │  语义工具调用（读/写，不含任何 Office.js 细节）
     ▼
共享内核 (packages/engine)
  策略引擎/闸门 · 计划构建/授权/影响/对照 · 上下文预算与检索 · 工具循环 · 文档对话 · 计划执行/回滚 · Skills
     │                                         │
     ▼                                         ▼
文档理解 (packages/intel)                  语义工具 (packages/tools)
  快照 · 章节路径 · 增量索引 · 提示注入检测    28 个工具规范 · 注册表 · 输入校验 · 加密快照存储
     │
     ├─ Office.js / OOXML 适配器 (apps/addin/src/office)
     ├─ .NET COM 桥 (services/word-bridge)
     └─ Python/PyMuPDF 视觉分析 (services/pdf-analyzer)

LLM Gateway (apps/gateway) → 模型服务（本机回环，SSE 流式）
```

一次修改的完整生命周期：

1. 模型提出 `EditPlan`（工具名 + 参数 + 锚点），不直接接触 Office.js / OOXML / COM。
2. 任务窗格渲染计划卡片：受影响位置、风险等级、保护区域（如参考文献区）。
3. 用户批准 → 计划哈希授权校验 → 执行器逐条执行，并记录撤销步数与快照。
4. 执行层提前拦下结构性冲突（如删除段落与其它写操作混排），要求拆成两步；再按能力选择适配器执行。
5. 逐条读回验证；失败或部分写入时按**已确认的写入**回滚，结果未知时不猜测撤销并提示核对；整份计划可撤销/重做。

## 仓库结构

| 路径 | 说明 |
|---|---|
| `packages/protocol` | 跨进程协议：EditPlan、授权、ToolResult、事务上下文、规范文档指纹 `doc-fp-v1`（`fingerprint.ts` + 共享测试向量） |
| `packages/intel` | 文档理解：快照构建与章节路径、增量索引、提示注入检测；重导出规范哈希 |
| `packages/engine` | 共享编排内核（M2 起）：策略、计划构建/授权/影响/对照、上下文预算与检索、工具循环、文档对话、计划执行与回滚、Skills。API 见 [M2-KERNEL-API.md](docs/engineering/M2-KERNEL-API.md) |
| `packages/tools` | 28 个语义工具规范、注册表、输入校验；AES-256-GCM 加密快照存储通过 `@word-agent/tools/snapshots` 子路径导出（仅 Node 使用） |
| `apps/addin` | Word 任务窗格：React UI、controllers/hooks（M3）、Office.js/OOXML 适配器、诊断页、工具执行接线 |
| `apps/gateway` | 本地 LLM Gateway（Fastify：SSE、Provider 探测、密钥、会话、加密快照路由） |
| `services/word-bridge` | .NET 10 COM 桥：STA 队列、ROT 多实例绑定、精确测量、导出、OMaths、`doc-fp-v1` 指纹 |
| `services/pdf-analyzer` | Python + PyMuPDF：页面/留白分析、视觉 diff |
| `services/host` | .NET 10 服务宿主：单实例、健康检查、自动重启、Job Object 兜底清理；安装布局下托管本地服务与加载项静态/代理服务 |
| `installer` | 安装/卸载/打包脚本、打包后的加载项 HTTPS 服务（`package/serve-addin.mjs`）、安全自查清单 |
| `benchmarks` | 独立 Benchmark：用例、fixture、运行器与报告（当前 0/26 已执行，结论 unverified） |
| `tools/dev` | 开发脚本、环境自检、验证与计数脚本；`tools/phase0` 为 Phase 0 真机探针；`tools/fixtures` 为 fixture 生成器 |
| `docs` | 工程文档、ADR、Phase 0 真机报告与发布说明 |

## 快速开始

### 环境要求

Windows 10/11 + Microsoft 365 Word 桌面版、Node.js 24（`package.json` 的 `engines` 下限为 ≥20.11）、
pnpm（版本见 `package.json` 的 `packageManager`）、.NET 10 SDK（仓库内 `.tools/dotnet` 由 `tools/dev/Invoke-Dotnet.ps1`、`Test-Services.ps1` 默认使用；
系统 `dotnet` 可被环境自检识别，详见 [ENVIRONMENT.md](docs/engineering/ENVIRONMENT.md)）、Python 3.11+ 与 PyMuPDF（仅 PDF Analyzer 需要）。

几个容易踩的坑，详见 [docs/engineering/ENVIRONMENT.md](docs/engineering/ENVIRONMENT.md)：

1. .NET SDK 可以在仓库内 `.tools/dotnet`（不在系统 PATH），用 `tools/dev/Invoke-Dotnet.ps1` 或 `tools/dev/Test-Services.ps1` 调用；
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
| `pnpm verify` | 一键验证：TS 单测 + 守卫体检 + 构建 + Python 服务测试 + 冒烟 + Word 内加载证据（冒烟需 Gateway 在运行） |
| `pnpm guard:probe` | 守卫体检：给每个静态守卫喂一个坏例子，确认它真能抓到 |
| `pnpm smoke` | 端到端冒烟（需 Gateway 在运行） |
| `pnpm verify:word` | Word 内加载与运行证据（先关闭 Word） |
| `pnpm count` | 统计源码文件与非测试代码行（模块明细以当前输出为准，不在文档里手填） |
| `powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1` | 构建 .NET 服务（word-bridge + host）并跑 C#（含 host 测试）/ Python / 加载项服务代理测试；运行中的 bridge 正在使用时不要整跑（会重建 exe） |
| `powershell -ExecutionPolicy Bypass -File tools/dev/Check-Environment.ps1` | 环境自检：Node / pnpm / .NET / Python / Word / 证书 / 端口 |

单文件测试：`pnpm --filter @word-agent/addin run test src/office/host.test.ts`。
测试与 C#/Python 数量以命令实际输出为准；当前发布验证状态见 [RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md) 与 [TESTING.md](docs/engineering/TESTING.md)。

## 打包与安装

```powershell
powershell -ExecutionPolicy Bypass -File installer/Install.ps1 -WhatIf   # 预演
powershell -ExecutionPolicy Bypass -File installer/Build-Package.ps1     # 生成安装包
```

安装包包含 add-in（vite-dist）、gateway（node-sea）、word-bridge 与 host（self-contained win-x64）、
pdf-analyzer（PyInstaller onefile）；打包后的本地服务与加载项 HTTPS 服务由 `WordAgentHost` 托管。
体积与构建记录以实际产物中的 `BUILD-INFO.json` 为准；验证范围与未执行项见
[docs/engineering/RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md)。

## 设计约束

1. **准确优先于功能数量**：目标不唯一时拒绝写入。
2. **默认非侵入**：打开插件、建立索引、读取页面信息都不修改文档。
3. **计划中心**：所有修改围绕同一份 EditPlan；计划变化 → 旧授权自动失效。
4. **适配器隐藏**：模型只面对语义工具，Office.js / OOXML / COM / PDF 由执行层按能力路由。
5. **失败关闭**：锚点不唯一、版本不符、能力未探测、授权缺失，一律拒绝而非猜测。
6. **真实验收**：mock 只用于单元测试；未真机验证的能力标记「待验证」，绝不虚构结果。

架构决策记录见 [docs/adr/](docs/adr/)（进程归属、两级文档身份、Anchor Resolver、
版本模型、EditPlan 双授权、适配器路由、快照隐私生命周期、包边界、失败关闭默认值；
其中部分早期决策已被后续重构修订，包边界见 ADR-0008 的修订记录）。

## 当前状态

- 产品版本为 **0.2.0**（本地发布候选，**未发布**）：根与 workspace 包清单、`apps/addin/manifest.xml`、.NET 项目、Word Bridge `/health`、Gateway 与 PDF Analyzer 的版本常量已统一；未打 tag、未 push、未发布。诊断/基准报告的 `schemaVersion`（1.0）与诊断探针 `probeVersion`（0.1.0）是结构/探针版本，不随产品版本递增；详见 [RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md)。
- M1 文档指纹 `doc-fp-v1`：TS 与 C# 共用测试向量；真实 Word 任务窗格与诊断报告已跑通，
  但跨端指纹对拍因 .NET Bridge 的 ROT 枚举在受限会话看不到 Word 会话而不可用（已知限制）。
- M2 共享内核 `@word-agent/engine`：吸收编排、计划、策略、对话、执行与 Skills；删除旧 `extensions`/`rules` 与死代码。
- M3：UI 编排迁入 `apps/addin/src/controllers/` 与 `hooks/`，组件只渲染并调用 controller；新增 DOM 行为测试。
- M4：Host 健康端口文件（`bridge.port`）、`Degraded` 语义、安装布局托管 gateway 与加载项静态/代理服务、自动重启日志句柄修复、COM 部分写入/超时回滚、1-based 段落索引、诊断健康门控与文档对账已落地，并通过完整工作区测试与 `Test-Services.ps1` 整跑（数量以命令输出为准，记录见 `RELEASE-0.2.0.md`）；真实安装脚本、干净 VM 与真实桌面 Word 验收仍未完成，以 `RELEASE-0.2.0.md` 为准。
- **未验证、不得视为通过**：benchmark 26 个用例全部跳过（0/26 已执行，结论 `unverified`）；
  干净 VM 上的真实安装/卸载未执行；M2 计划批准/执行/撤销未在真实 Word 会话中演练；M1 跨端指纹对拍因 Bridge ROT 枚举为空不可用；未打 tag、未 push、未发布。

代码规模用 `pnpm count` 现算；测试数量用 `pnpm verify` / `Test-Services.ps1` 的输出为准，本文不再手填会过期的合计。

## 文档索引

| 文档 | 内容 |
|---|---|
| [docs/engineering/HOW-TO-USE.md](docs/engineering/HOW-TO-USE.md) | **操作手册**：从零启动到侧载、配置模型、诊断 |
| [docs/engineering/ENVIRONMENT.md](docs/engineering/ENVIRONMENT.md) | **必读**：本机环境约束与路径/解释器覆盖方式 |
| [docs/engineering/MODEL-SETUP.md](docs/engineering/MODEL-SETUP.md) | 模型接入：已配置服务、能力实测、换模型 |
| [docs/engineering/TESTING.md](docs/engineering/TESTING.md) | 测试与验证：怎么跑、验证过什么、哪些还没验证 |
| [docs/engineering/RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md) | 0.2.0 发布说明（本地发布候选）与发布验证状态表 |
| [docs/engineering/FINGERPRINT-CONTRACT.md](docs/engineering/FINGERPRINT-CONTRACT.md) | `doc-fp-v1` 文档指纹契约（TS/C# 共用） |
| [docs/engineering/M2-KERNEL-API.md](docs/engineering/M2-KERNEL-API.md) | M2 共享内核 API 与 addin 接线说明 |
| [docs/engineering/INTERFACES.md](docs/engineering/INTERFACES.md) | 当前模块接口与契约地图（指向各权威文档与源码入口） |
| [docs/engineering/SERVICES-HTTP-CONTRACT.md](docs/engineering/SERVICES-HTTP-CONTRACT.md) | 本地服务 HTTP 契约（Word Bridge / PDF Analyzer / Gateway） |
| [docs/engineering/PHASE-PLAN.md](docs/engineering/PHASE-PLAN.md) | Phase 0–6 交付状态对账（已按 M1–M4 重构更新） |
| [development-plan.md](development-plan.md) | 早期总体开发计划（历史基线；当前架构以 README / M2-KERNEL-API 为准） |
| [PROGRESS.md](PROGRESS.md) | 当前进度摘要、真机已验证事实、待验证清单与历次修复记录 |
| [CHANGELOG.md](CHANGELOG.md) | 变更记录（0.2.0 本地发布候选见顶部） |
| [docs/phase-0-report.md](docs/phase-0-report.md) | Phase 0 真机验证报告（历史证据，含实测数据） |
| [installer/security/SECURITY-CHECKLIST.md](installer/security/SECURITY-CHECKLIST.md) | 安全自查清单（按当前代码位置更新） |
| [AGENTS.md](AGENTS.md) | 贡献指南：结构、构建、风格、提交约定 |

## 贡献

提交前请阅读 [AGENTS.md](AGENTS.md)：两空格缩进（TypeScript/TSX）、四空格（C#/Python）、
提交信息用简短的祈使句（如 `Fix undo verification`）、改任务窗格文案时同步更新
`apps/addin/src/i18n/` 下的两种语言。文档修改后请运行 `pnpm --filter @word-agent/addin run test src/devDocs.test.ts`。

## 许可

[MIT](LICENSE) © 2026 DUcotd
