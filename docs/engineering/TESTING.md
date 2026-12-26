# 测试与验证报告

> 本文件说明怎么跑测试、验证过什么、哪些**还没验证**。规则：未执行、不可用或环境受限的项一律如实标注，
> 不以推测或 mock 结果代替真机结论。测试数量会随重构变动，本文不手填合计；需要数字时以命令输出为准，
> 必要时标注「截至 M3（2026-12-26）」。
> 最后更新：2026-12-26（0.2.0 本地发布候选：完整测试、`Test-Services.ps1` 整跑与本地打包结果）

---

## 1. 怎么跑

| 命令 | 覆盖 | 说明 |
|---|---|---|
| `pnpm test` | 全部工作区 Vitest 套件 | protocol / intel / engine / tools / addin / gateway / benchmarks；数量见输出 |
| `pnpm verify` | TS 套件 + 守卫体检 + 构建 + Python 服务测试 + 冒烟 + Word 内加载证据 | 冒烟需 Gateway 在运行且已注册 Provider；Word 证据需先关闭 Word |
| `pnpm --filter @word-agent/addin run test src/devDocs.test.ts` | 文档与代码对账 | README / HOW-TO-USE / MODEL-SETUP 里的工具数量、字段名必须与实际一致 |
| `pnpm guard:probe` | 守卫体检 | 给静态守卫喂已知坏例子，确认它们真能抓到；会临时改源码再还原，勿与其它任务并行 |
| `powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1` | 构建 word-bridge + host，跑 C# 测试（word-bridge + `services/host/tests/WordAgentHost.Tests.csproj`）、`node --test installer/package/serve-addin.test.mjs`、Python PDF Analyzer 测试 | 解释器优先级：`WORDAGENT_PYTHON` → 仓库外常见路径（如 `D:\miniforge3\python.exe`）→ PATH 上的 `python`。**注意**：脚本会重建 `word-bridge` 可执行文件，服务正在运行时不要整跑 |
| `pnpm bench` | Benchmark 用例 | 需真实 Word 宿主（`WAI_BENCH_HOST_URL` / `WAI_BENCH_HOST_TOKEN`）；未配置时全部跳过并给出 `unverified` |
| `powershell -ExecutionPolicy Bypass -File tools/dev/Check-Environment.ps1` | 环境自检 | Node / pnpm / .NET / Python / PyMuPDF / Word / 证书 / 端口 |
| `pnpm count` | 代码规模 | 模块明细以当前输出为准 |

---

## 2. 当前结果（截至 2026-12-26：0.2.0 本地发布候选）

| 套件 | 最近一次结果（2026-12-26） | 刷新命令 |
|---|---|---|
| TypeScript 工作区 | ✅ `pnpm typecheck`（7 项目）、`pnpm build`、`pnpm test` 均 exit 0；**1832 passed / 4 skipped**（protocol 76、intel 83、engine 366、tools 135、addin 998 passed / 4 skipped、gateway 118、benchmarks 56；4 skipped 为 addin `collector.e2e.test.ts`） | `pnpm test` / `pnpm verify` |
| M1 指纹向量（TS + C#） | ✅ 通过：TS `packages/protocol/src/fingerprint.test.ts` 与 C# `DocumentFingerprintVectorTests` 共用 `packages/protocol/vectors/doc-fp-v1.json` | 见上两行 |
| C#（.NET 10） | ✅ `Test-Services.ps1` 整跑 exit 0：word-bridge **84 passed / 0 failed**；host **18 passed / 0 failed**（9 `ServiceCatalogTests` + 9 `ServiceSupervisorTests`） | `tools/dev/Test-Services.ps1` |
| 打包加载项服务 `serve-addin` | ✅ **10 passed / 0 failed**（同次 `Test-Services.ps1` 内的 `node --test`；覆盖静态路径/CSP/`/__gw` `/__pdf` `/__bridge` 代理与错误语义） | `tools/dev/Test-Services.ps1` |
| Python（PDF Analyzer） | ✅ **57 passed / OK**（同次 `Test-Services.ps1` 整跑） | `tools/dev/Test-Services.ps1` |
| 本地 0.2.0 打包 | ✅ `Build-Package.ps1` exit 0（234.8s）：`dist-package/` 398.1 MB / 705 文件，`dist-package-0.2.0.zip` 221,772,690 字节；`VERSION` 与清单为 0.2.0，组件模式与 SHA-256 见 [RELEASE-0.2.0.md](RELEASE-0.2.0.md)。**未安装验证** | `installer/Build-Package.ps1` |
| 守卫体检 | 以当前 `pnpm guard:probe` 输出为准（0.2.0 版本收口未复跑） | `pnpm guard:probe` |
| Benchmark | **未验证**：26 个用例全部跳过（`no-word-host`），实际执行 0，通过 0，结论 `unverified` | `pnpm bench`；报告见 `benchmarks/reports/latest.md` |
| 干净 VM 安装/卸载；真实 `Install.ps1`/`Uninstall.ps1` | **未执行** | 手工清单见 `installer/README.md` 第 6 节 |

> 历史记录：本文件曾写过「1197 个测试（TS 1093 / C# 52 / Python 52）」与「27 个工具」，那是 M1/M2 重构前的数字。
> 重构后旧测试被迁移或删除，现以命令输出为准；不再在文档里维护手算合计。

---

## 3. Release verification status（截至 2026-12-26，0.2.0 本地发布候选）

| 检查项 | 状态 | 证据 / 说明 |
|---|---|---|
| M1 指纹向量测试（TS + C#） | ✅ 通过 | 两端逐条断言共享向量 `doc-fp-v1.json`；`pnpm test` 与 `Test-Services.ps1` 均通过 |
| 类型检查 / 构建 / 工作区测试 | ✅ 通过 | `pnpm typecheck`（7 项目）、`pnpm build`（6 项目 + addin vite build）、`pnpm test` 均 exit 0；**1832 passed / 4 skipped**（2026-12-26，分项见第 2 节） |
| 真实 Word 任务窗格加载（Word 16.0.20326） | ✅ 已加载 | 真实 Word 会话中打开任务窗格 |
| 聊天经本地 Gateway 调模型 | ✅ 有响应 | 文档概览问答得到模型回答 |
| 诊断运行并保存报告 | ✅ 已保存 | 报告显示 Word API 探针 available；`doc.fingerprintCrossCheck` unavailable |
| M4 发布链路定向测试（Host / serve-addin） | ✅ 已整跑通过；真实安装/真机未验证 | `Test-Services.ps1` exit 0（2026-12-26）：word-bridge 84、host 18（9 ServiceCatalog + 9 ServiceSupervisor，含 `bridge.port` 健康、`Degraded`、自动重启日志句柄修复、安装布局清单）、serve-addin 10、pdf-analyzer 57。真实 `Install.ps1`/`Uninstall.ps1`、干净 VM、真实桌面 Word 未验证 |
| M1 真实跨端指纹对拍（经 .NET Bridge） | ⚠️ 不可用（已知限制） | .NET Bridge 的 ROT 枚举在受限会话看不到任何 Word 会话（`/sessions` 为空），无法与任务窗格对拍 |
| M2 计划批准/执行/撤销（真实 Word） | ⚠️ 本次会话未演练 | 只有单元/行为测试证据，不得表述为真机已验证 |
| Benchmark（26 用例） | ❌ 未验证（0/26） | 全部 `skipped: no-word-host`，结论 `unverified`，不代表通过 |
| 干净 VM 真实安装/卸载 | ❌ 未执行 | 需人工在无 Node/.NET SDK/Python 的干净 Windows VM 上按清单验证 |
| 本地 0.2.0 打包（`Build-Package.ps1`） | ✅ 本地构建成功；未安装验证 | exit 0（2026-12-26，234.8s）：`dist-package/` 398.1 MB / 705 文件；`dist-package-0.2.0.zip` 221,772,690 字节，SHA-256 `45C55CBBC27B690CB7C90DBB4D36C9D1EC14B9C2066A68C8EBFB6FDF594564A5`；`VERSION`/清单 0.2.0。仅本地产物（被 `.gitignore` 忽略），未安装/启动验证 |
| 发布动作（版本号/tag/push） | 产品版本已 bump ✅；tag/push/发布 ❌ 未执行 | 产品版本统一为 0.2.0（清单、运行时常量、安装包 `VERSION`）；报告 `schemaVersion` 1.0 与探针 `probeVersion` 0.1.0 保持不变；为本地发布候选，未 push、未打 tag、未发布 |

完整说明与已知限制见 [RELEASE-0.2.0.md](RELEASE-0.2.0.md)。

---

## 4. 历史真机证据（Phase 0，2026-12-02；早于 M1–M4 重构，重构后未复跑）

这些结果证明过 Word COM 后期绑定路线可行，但**不等于**当前重构后的每个写入路径都已复验：

- **COM 能力探测**：`tools/phase0/Probe-WordCom.ps1` 在 PowerShell 宿主中后期绑定真实 Word，
  10 项探针中 8 项可用、1 项跨 fixture 复测可用、1 项待验证；`Range.Information` 页码/纵向、
  `ParagraphFormat.PageBreakBefore`、`TableRow.AllowBreakAcrossPages`、`Range.OMaths`、
  `UndoRecord.StartCustomRecord`、隐藏书签、`PageSetup`、`ExportAsFixedFormat` 等均有实测值。
  原始数据：[docs/phase0/com-probe.json](../phase0/com-probe.json)；报告：[docs/phase-0-report.md](../phase-0-report.md)。
- **写操作读回验证**：`tools/phase0/Verify-WriterOps.ps1` 曾用 Word COM 独立读回验证 14 项写操作，
  记录在 [docs/phase0/writer-verification.json](../phase0/writer-verification.json)。
- **重要边界**：上述 COM 结论来自 **PowerShell 宿主**；独立 .NET 进程（`WordBridge.exe`）在受限会话里
  ROT 枚举为空、无法创建 Word 实例，因此经 Bridge 的 COM 端到端与跨端指纹对拍仍属未验证。

---

## 5. 单元测试能证明什么、不能证明什么

- **能证明**：策略判定、计划构建/授权/影响/结构冲突、回滚步数计算、部分写入/超时语义（mock BridgeClient）、
  指纹规范化（共享向量）、工具输入校验、OOXML 局部补丁、i18n 文案键、控制器 DOM 行为（点击 → 端口调用）、
  以及静态守卫（文档数字、工具覆盖、字段读写点、架构边界等）。
- **不能证明**：Office.js 在真实 Word 中的实际行为、经独立 .NET 进程的 COM 调用、安装后的服务编排、
  以及打包后在干净 VM 上的安装/卸载。这些必须按上方「真机验证」与 `installer/README.md` 清单人工验收。
- **注意**：`pnpm verify` 的「Word 内加载证据」只证明任务窗格加载并运行过，不证明每块 UI 显示正确。

---

## 6. 覆盖率门槛

| 包 | 语句 / 函数 / 行 | 分支 | 命令 |
|---|---|---|---|
| engine / intel / tools | 85% | 75% | `pnpm --filter @word-agent/engine exec vitest run --coverage`（其余同理） |
| gateway | 70% | 65% | `pnpm --filter @word-agent/gateway exec vitest run --coverage` |

addin 与 benchmarks 目前只跑测试，不设覆盖率阈值。
