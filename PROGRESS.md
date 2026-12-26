# 开发进度

> 本文件记录**当前实际**进度：已验证的事实、未验证的清单、已知偏差。
> 历史轮次的修复记录在 [CHANGELOG.md](CHANGELOG.md)；发布验证状态见 [docs/engineering/RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md)。
> 规则：任何未在真实 Word / 干净环境中验证的能力都保留「待验证」；测试数量与代码规模以命令输出为准，不在本文手填合计。
> 最后更新：2026-12-26（0.2.0 本地发布候选：版本号统一、完整测试与服务整跑、本地打包完成；未 tag/push/发布，真实安装与真机计划执行仍待验证）

## 当前里程碑

| 里程碑 | 状态 | 说明 |
|---|---|---|
| M1 规范文档指纹 `doc-fp-v1` | ✅ 代码与向量测试通过；⚠️ 真机对拍不可用 | TS（`packages/protocol/src/fingerprint.ts`）与 C#（`services/word-bridge/Com/DocumentResolver.cs`）逐条断言共享向量；真实 Word 中 `doc.fingerprintCrossCheck` 因 Bridge `/sessions` 为空而 unavailable |
| M2 共享内核 `@word-agent/engine` | ✅ 完成 | 编排/计划/策略/工具循环/文档对话/执行与回滚/Skills 迁入 engine；`extensions`、`rules`、intel 的 Anchor Resolver/Verification/budget/rules、engine 的 TransactionManager/Router/AgentLoop/settings 等旧实现与对应测试清理；见 [M2-KERNEL-API.md](docs/engineering/M2-KERNEL-API.md) |
| M3 UI controllers + DOM 行为测试 | ✅ 完成 | `apps/addin/src/controllers/`（chat/plan/operationLog/settings/diagnostics/conversation/app）+ `hooks/useAppBootstrap.ts` + `state/slices/`；组件只渲染并调用 controller；jsdom 行为测试 + `architecture.test.ts` 守卫 |
| M4 发布链路与文档对账 | ✅ 代码 + 文档对账 + 整跑验证完成；本地发布候选（未发布） | release-chain-m4：Host 健康端口文件名 `bridge.port`、端口文件缺失/过期为 `Degraded`、安装布局自动识别与托管 gateway/加载项服务（`serve-addin` 静态 + `/__gw` `/__pdf` `/__bridge` 反向代理）、自动重启日志 `StreamWriter` 句柄修复；com-fix-m4：COM 部分写入回滚 / 超时 reconcile、`paragraphIndex` 1-based 转换、诊断健康门控。2026-12-26 `Test-Services.ps1` 整跑通过（word-bridge 84、host 18、`serve-addin` 10、pdf-analyzer 57）。文档对账完成；产品版本统一为 0.2.0 并本地构建 0.2.0 发布候选安装包。**未实际运行 `Install.ps1`/`Uninstall.ps1`、真实桌面 Word 写入与干净 VM 未验证** |

**版本**：产品版本已统一为 **0.2.0**（根与 workspace `package.json`、`apps/addin/manifest.xml`、.NET `<Version>`、`GATEWAY_VERSION`/`SERVICE_VERSION`、Word Bridge `/health.version`、安装包 `VERSION`）；状态为**本地发布候选（未发布）**，未打 tag、未 push。诊断/基准报告 `schemaVersion: "1.0"` 与诊断探针 `probeVersion: "0.1.0"` 是独立的结构/探针版本，保持不变（见 [RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md)）。

## 验证状态摘要（截至 2026-12-26）

| 套件 / 检查 | 状态 | 刷新方式 |
|---|---|---|
| TypeScript 工作区 | ✅ 通过（2026-12-26）：`pnpm typecheck` / `pnpm build` / `pnpm test` 均 exit 0；**1832 passed / 4 skipped**（protocol 76、intel 83、engine 366、tools 135、addin 998 passed / 4 skipped、gateway 118、benchmarks 56） | `pnpm test` / `pnpm verify` |
| M1 指纹向量（TS + C#） | ✅ 通过 | 见 `pnpm test` 与 `Test-Services.ps1` |
| C#（word-bridge） | ✅ 84 passed / 0 failed（2026-12-26，`Test-Services.ps1` 整跑） | `tools/dev/Test-Services.ps1` |
| C#（host） | ✅ 18 passed / 0 failed = 9 `ServiceCatalogTests` + 9 `ServiceSupervisorTests`（2026-12-26，`Test-Services.ps1` 整跑） | `tools/dev/Test-Services.ps1` |
| `serve-addin` 代理/静态测试 | ✅ 10 passed / 0 failed（2026-12-26，`Test-Services.ps1` 整跑） | `tools/dev/Test-Services.ps1` |
| Python（PDF Analyzer） | ✅ 57 passed / OK（2026-12-26，`Test-Services.ps1` 整跑） | `tools/dev/Test-Services.ps1` |
| 真实 Word 任务窗格（Word 16.0.20326） | 已加载；聊天经本地 Gateway/模型得到回答；诊断已运行并保存报告（Word API 探针 available；2026-12-26 会话） | 见 [RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md) |
| M1 真实跨端指纹对拍 | ⚠️ 不可用（已知限制：.NET Bridge ROT 枚举看不到会话） | `doc.fingerprintCrossCheck` 探针 |
| M2 计划批准/执行/撤销（真实 Word） | ⚠️ 本次会话未演练（仅单元/行为测试） | 需真实 Word 手工验收 |
| Benchmark 26 用例 | ❌ 未验证：0/26 执行、26 跳过、结论 `unverified` | `pnpm bench`；`benchmarks/reports/latest.md` |
| 干净 VM 安装/卸载 | ❌ 未执行 | `installer/README.md` 第 6 节清单 |
| 本地 0.2.0 打包 | ✅ 构建成功（2026-12-26，exit 0）：`dist-package/` 398.1 MB / 705 文件，`dist-package-0.2.0.zip` 221,772,690 字节（SHA-256 与组件明细见 [RELEASE-0.2.0.md](docs/engineering/RELEASE-0.2.0.md)）；**未安装验证** | `installer/Build-Package.ps1` |

## 真机已验证（Phase 0，2026-12-02，PowerShell + Word COM 后期绑定）

> 以下由 PowerShell 宿主直接后期绑定真实 Word 测得，**早于 M1–M4 重构**，不能替代经 `WordBridge.exe` 的当前端到端验证。

| 能力 | 实测结果 |
|---|---|
| Word.Application 激活 | ✅ Version=16.0, Build=16.0.20326 |
| ROT.GetActiveObject（PowerShell 宿主） | ✅ 可取到运行实例 |
| Document.Paragraphs.Count | ✅ thesis-30p.docx = 497 段 |
| Document.ComputeStatistics(Pages) | ✅ 82 页 |
| Range.Information（页码/纵向） | ✅ 首段页码=1 纵向=72pt；末段页码=82 |
| ParagraphFormat.PageBreakBefore | ✅ True→-1 / False→0，已还原 |
| TableRow.AllowBreakAcrossPages | ✅ False→0 / True→-1，已还原 |
| Range.OMaths | ✅ equations-omml.docx = 4 个公式对象 |
| UndoRecord.StartCustomRecord | ✅ 分组修改生效且撤销后还原 |
| Bookmarks.Add（隐藏书签） | ✅ 17 字符名称创建成功并删除 |
| PageSetup | ✅ A4 595.3×841.9pt，上下 72pt，左右 89.85pt |
| ExportAsFixedFormat（PDF） | ✅ 197,462 字节，三个目标目录均成功 |

原始数据：[docs/phase0/com-probe.json](docs/phase0/com-probe.json)；写操作读回：[docs/phase0/writer-verification.json](docs/phase0/writer-verification.json)。

## 2026-12-26 真实 Word 会话（M1 交叉验证）

- 任务窗格在真实 Word 16.0.20326 中加载成功；文档概览问答经本地 Gateway 调模型得到回答；诊断页运行并保存报告，报告显示 Word API 探针 available。
- `doc.fingerprintCrossCheck` 报告 unavailable：.NET Bridge 的 ROT 枚举在受限会话中看不到 Word 会话（`/sessions` 返回空）。这是已知环境限制，不是通过。
- 本轮**没有**在真实 Word 中演练 M2 计划的批准/执行/撤销，也没有执行 benchmark 或干净 VM 安装。

## 打包与安装（状态）

- 打包脚本：`installer/Build-Package.ps1`（路线：vite-dist、Node SEA、.NET self-contained win-x64、PyInstaller onefile；必要时回退 bundle/源码）。
- **2026-12-26 本地打包 0.2.0 成功**（exit 0，默认参数，234.8s）：`dist-package/` 398.1 MB / 705 文件；组件为 addin `vite-dist`（21 文件 / 11.4 MB）、gateway `node-sea`（2 / 92.6 MB）、bridge `self-contained-win-x64`（337 / 105.8 MB）、host `self-contained-win-x64`（335 / 105.5 MB）、pdf-analyzer `pyinstaller-onefile`（1 / 82.7 MB）；`VERSION` 与 `dist-package/manifest.xml` 为 0.2.0，`BUILD-INFO.json` notes 为空。
- `dist-package-0.2.0.zip`：221,772,690 字节（约 211.5 MB），SHA-256 `45C55CBBC27B690CB7C90DBB4D36C9D1EC14B9C2066A68C8EBFB6FDF594564A5`；`SHA256SUMS.txt` 覆盖 706 个文件。该 zip 仅本地构建、被 `.gitignore` 忽略，不随仓库提交，**未安装验证**。
- 仓库根目录的 `dist-package-0.1.0.zip`（2026-12-02，213,615,577 字节）是 0.1.0 的旧产物，不代表 0.2.0；新产物以 `dist-package/BUILD-INFO.json` 与 `dist-package-0.2.0.zip` 为准。
- 安装/卸载脚本支持 `-WhatIf`、journal 回滚与无残留校验；M4 已修复安装布局下 Host 对 gateway、加载项静态/代理服务、PDF Analyzer 的托管与健康检查（安装布局 gateway 端口解析 `WAI_GATEWAY_PORT` → 5178、忽略 `PORT`，并同步传给 gateway.exe 与 `serve-addin --gateway-port`；卸载进程识别新增 InstallDir 下的 gateway.exe / pdf exe 与 `node serve-addin.mjs`，并断言 `/healthz` 不再响应）。
- **`Install.ps1` / `Uninstall.ps1` 未被实际运行**；**干净 VM 与真实桌面 Word 均未验证**；`installer/README.md` 第 6 节是待人工执行的清单。

## 待验证清单（不得视为已实现或已验证）

| 能力 / 项 | 状态 | 原因 / 下一步 |
|---|---|---|
| Benchmark 26 个用例 | ❌ 未验证（0/26） | 需真实 Word 宿主（`WAI_BENCH_HOST_URL`/`WAI_BENCH_HOST_TOKEN`）；当前全跳过，结论 `unverified` |
| 干净 Windows VM 安装/卸载/升级 | ❌ 未执行 | 受管环境不写用户注册表/受信任根；需人工按 `installer/README.md` 清单验证 |
| M1 跨端指纹对拍 | ⚠️ 不可用 | 独立 .NET Bridge ROT 枚举为空；需普通桌面会话真机复测 |
| 经 `WordBridge.exe` 的 COM 端到端（measure/format/export/omath/save-copy/undo-record） | ⚠️ 待验证 | 代码与契约测试在；PowerShell 宿主实测通过不等于 Bridge 进程实测 |
| M2 计划批准/执行/撤销（真实 Word） | ⚠️ 未演练 | 需真实 Word 手工走一遍写操作与撤销 |
| WordApi 1.1–1.9 / Desktop 1.2/1.4 / HiddenDocument 1.3/1.5 全矩阵结论 | ⚠️ 部分 | 诊断已运行并保存报告（Word API 探针 available）；未逐项人工复核所有要求集/写路径 |
| `getFileAsync(Pdf)` / `(Compressed)` 快照完整性 | ⚠️ 待验证 | 需真实 Word 诊断；COM 导出可作 PDF 降级 |
| SaveCopyAs 无副作用备份（经 Bridge） | ⚠️ 待验证 | 需真实 Word 文档验证 `documentPathUnchanged`/`documentNameUnchanged`；Phase 0 曾超时 |
| 3 文档 20 次绑定正确率 | ⚠️ 待验证 | 需真实 Word + 多文档；ROT 受限会话无法测 |
| Host 自动重启真实故障注入 / 开机自启 | ⚠️ 未实测 | 重启逻辑与日志 `StreamWriter` 句柄修复由 `ServiceSupervisorTests` 覆盖（此前每次重启因日志文件被占用失败）；本机未制造真实故障或写注册表 |
| 完整 `Test-Services.ps1` 整跑 | ✅ 已执行（2026-12-26） | exit 0：word-bridge 84、host 18、`serve-addin` 10、pdf-analyzer 57 全部通过；脚本会重建 `WordBridge.exe`，服务运行时勿跑 |
| `Install.ps1` / `Uninstall.ps1` 实际运行 | ⚠️ 未执行 | 安装布局由单元/目录测试覆盖；需在干净 VM 与真实桌面 Word 实际跑安装、启动、诊断、卸载 |
| 混合内容 / 打包后加载项代理链路 | ⚠️ 待真机 | `serve-addin.test.mjs` 10 项覆盖代理/静态/错误语义；仍需安装后在真实桌面 Word 验证 `/__gw` `/__pdf` `/__bridge` |
| 打包产物运行验收（M4 改动后） | ⚠️ 待验证 | 2026-12-26 已本地构建 `dist-package/` 与 `dist-package-0.2.0.zip`（构建 exit 0）；尚未安装、未启动打包后的 Host/代理/加载项链路，也未在干净 VM 验证 |

## 已知偏差（当前实现）

| 偏差 | 原因 | 影响 |
|---|---|---|
| 证书只导出 PFX | PowerShell 5.1 的 RSACng 无 `ExportPkcs8PrivateKey` | Vite 与打包服务用 `{pfx, passphrase}`，等价 |
| 受信任根默认不自动导入 | 导入 Root 会弹安全确认 | 提供 `-Trust` 与手动说明 |
| .NET SDK 在 `.tools/dotnet`（本机） | 系统未装 SDK | 通过 `tools/dev/Invoke-Dotnet.ps1` / `Test-Services.ps1` 封装；系统 `dotnet` 可被环境自检识别 |
| PDF Analyzer 用标准库 `http.server` | 目标环境无 FastAPI | 功能等价，零额外依赖 |
| Bridge `/health` 不需鉴权 | 探活必须先于鉴权可用 | 已固化在测试与文档；不返回文档内容或密钥 |
| 快照密钥用 scrypt 派生而非 DPAPI | 纯 TS 无法调用 DPAPI | 防"文件被拷走后直接读取"，不防同机同用户且能读到 Gateway token 的进程；已在 `encryptedSnapshotStore.ts` 头部声明 |
| Gateway/Bridge/Analyzer 状态目录回退 | `%LOCALAPPDATA%\WordAgent` 在受管环境可能不可写 | 按 `WORDAGENT_STATE_DIR` → `%LOCALAPPDATA%\WordAgent` → `%TEMP%\WordAgent` 探测回退，并在 `/health` 暴露实际目录 |
| 独立 .NET 进程 ROT 枚举为空 | 受限会话/沙箱隔离；Word 进程可能未在 ROT 注册 | `/sessions` 返回 `[]` + `degradedReason`，不伪造文档列表；跨端指纹对拍因此不可用 |
| Bridge 的 `paragraphIndex` 为 1-based | Word `Paragraphs.Item(index)` 从 1 开始；addin 锚点 `p_N` 为 0-based | addin 客户端在 `/doc/measure`、`/doc/format` 调用处 +1、读回 -1（M4 修复）；契约文档已注明 |
| `doc-fp-v1` 不含样式集合 | Office.js 与 COM 的样式名读取慢且本地化不一致 | 仅样式变化的改动是指纹盲区；指纹只是身份/粗粒度变更信号，不替代逐操作读回验证 |
| `doc.undo-record` 仅演示开启/关闭 | Bridge 未把整批写操作包进同一事务 | 加装有「有意不接线」注释；不宣称分组撤销已接入 |
| 快照保留/上限为存储默认值 | M2 移除了旧 Settings 中的 `snapshotRetentionDays`/`snapshotDiskLimitMb` 字段 | 当前默认 7 天 / 2GB 由 `EncryptedSnapshotStore` 控制；任务窗格无数据管理页 |

## 快速验证命令

```powershell
pnpm verify                                                          # TS 套件 + 守卫体检 + 构建 + Python + 冒烟 + Word 加载证据
pnpm test                                                            # 只跑工作区 Vitest 套件
pnpm guard:probe                                                     # 守卫体检（会临时改源码再还原，勿与其它任务并行）
pnpm smoke                                                           # 端到端冒烟（需 Gateway 在运行且已注册 Provider）
pnpm verify:word                                                     # Word 内加载 + 应用逻辑证据（先关掉 Word）
pnpm bench                                                           # Benchmark（无宿主环境时 0/26、结论 unverified）
pnpm count                                                           # 代码规模（写进报告时以当前输出为准）
powershell -ExecutionPolicy Bypass -File tools/dev/Check-Environment.ps1   # 环境自检（端口/证书/解释器）
powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1      # .NET 构建 + C# 测试 + Python 测试
powershell -ExecutionPolicy Bypass -File tools/phase0/Probe-WordCom.ps1    # COM 真机探测（PowerShell 宿主）
powershell -ExecutionPolicy Bypass -File installer/Install.ps1 -WhatIf     # 安装预演
powershell -ExecutionPolicy Bypass -File installer/Build-Package.ps1      # 打包（2026-12-26 已本地构建 0.2.0 候选；不会 push/tag）
```

## 历史记录

- 逐轮修复与设计取舍：[CHANGELOG.md](CHANGELOG.md)（包含 0.1.0 开发期记录；部分“27 个工具/旧测试数/旧路径”属于当时事实）。
- M2 内核 API 与迁移清单：[docs/engineering/M2-KERNEL-API.md](docs/engineering/M2-KERNEL-API.md)。
- Phase 0 真机证据：[docs/phase-0-report.md](docs/phase-0-report.md)、[docs/phase0/com-probe.json](docs/phase0/com-probe.json)。
- 旧版 PROGRESS 中的手填代码规模表、测试合计、旧 zip 体积、`extensions`/`rules` 相关描述与「无代码阻塞」结论**已过时**，已在 2026-12-26 M4 文档对账中移除。
