# Word Agent 0.2.0 发布说明（本地发布候选）

> **状态：本地发布候选（local release candidate）/ 未发布。** 日期：2026-12-26。
> 产品版本已统一为 **0.2.0**：根与 workspace `package.json`（`packages/*`、`apps/*`、`benchmarks`）、`apps/addin/manifest.xml`、`services/word-bridge/WordBridge.csproj`、`services/host/WordAgentHost.csproj`、`GATEWAY_VERSION`、`SERVICE_VERSION`、Word Bridge `/health.version`、安装包 `VERSION`/`BUILD-INFO.json`。**未打 tag、未 push、未发布到任何渠道。**
> 本文件记录**截至 2026-12-26 实际执行过的验证**与**未执行的项**；未执行的项不得在对外文案中写成通过。

## 0. 版本号约定（产品版本 ≠ 报告/探针版本）

| 标识 | 当前值 | 位置与含义 |
|---|---|---|
| 产品版本 | `0.2.0` | 包清单、加载项清单、.NET `<Version>`、Word Bridge / Gateway / PDF Analyzer 的 `/health.version`、安装包 `VERSION` 与 `BUILD-INFO.json` |
| 文档指纹版本 | `doc-fp-v1` | `packages/protocol/vectors/doc-fp-v1.json` 与 [FINGERPRINT-CONTRACT.md](FINGERPRINT-CONTRACT.md)；本次未变 |
| 诊断报告结构 | `schemaVersion: "1.0"`（`REPORT_SCHEMA_VERSION`） | `apps/addin/src/diagnostics/report.ts`；报告 JSON 结构版本，**未随产品版本递增** |
| 诊断探针脚本 | `probeVersion: "0.1.0"`（`PROBE_VERSION`） | `apps/addin/src/office/capabilities.ts`；探针逻辑版本，本次未改探测逻辑，**保持 0.1.0** |
| Benchmark 报告结构 | `schemaVersion: "1.0"` | `benchmarks/src/report.ts`；报告 JSON 结构版本，未变 |

## 1. 本次范围（M1–M4）

| 里程碑 | 内容 | 详见 |
|---|---|---|
| M1 | 规范文档指纹 `doc-fp-v1`：TS 与 C# 共用契约和测试向量；诊断页新增跨端对拍探针 | [FINGERPRINT-CONTRACT.md](FINGERPRINT-CONTRACT.md) |
| M2 | 共享编排内核 `@word-agent/engine`；清理 `packages/extensions`、`rules/` 及旧引擎/旧 intel/旧 tools 实现与测试 | [M2-KERNEL-API.md](M2-KERNEL-API.md)、[PHASE-PLAN.md](PHASE-PLAN.md) |
| M3 | UI 编排迁入 `apps/addin/src/controllers/` 与 `hooks/`；组件只渲染并调用 controller；新增 jsdom DOM/controller 行为测试与架构边界守卫 | [INTERFACES.md](INTERFACES.md) |
| M4 | 发布链路修复（Host 健康端口文件名 `bridge.port`、安装布局服务托管、加载项同源反向代理）、COM 部分写入/超时回滚与 reconcile、`paragraphIndex` 1-based 对齐、诊断健康门控、文档对账、产品版本统一为 0.2.0 | 本文件、[CHANGELOG.md](../../CHANGELOG.md) 0.2.0 本地发布候选 |

> M4 代码、文档对账、版本号统一、完整工作区测试、`Test-Services.ps1` 整跑与本地 0.2.0 打包均已完成（2026-12-26，见下）；真实 `Install.ps1`/`Uninstall.ps1`、干净 VM、真实桌面 Word 中的计划执行/撤销仍未验证。

## 2. Release verification status（截至 2026-12-26，0.2.0 本地发布候选）

| 检查项 | 状态 | 证据 / 说明 |
|---|---|---|
| M1 指纹向量测试（TS + C#） | ✅ 通过 | `packages/protocol/src/fingerprint.test.ts` 与 `services/word-bridge/tests/DocumentFingerprintVectorTests.cs` 对同一份 `packages/protocol/vectors/doc-fp-v1.json` 逐条断言；`pnpm test` 与 `Test-Services.ps1` 均通过 |
| TypeScript 类型检查与构建 | ✅ 通过 | `pnpm typecheck` exit 0（7 个 workspace 项目）；`pnpm build` exit 0（6 个包/应用构建 + addin `vite build`，2282 modules，built in 3.35s） |
| TypeScript 工作区测试 | ✅ 通过 | `pnpm test` exit 0（2026-12-26）：**1832 passed / 4 skipped**。分项：protocol 76、intel 83、engine 366、tools 135、addin 998 passed / 4 skipped（103 files passed + 1 skipped）、gateway 118、benchmarks 56；4 skipped 均为 addin `collector.e2e.test.ts` |
| `.NET` 构建与测试（word-bridge + host） | ✅ 通过（整跑） | `powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1` exit 0（2026-12-26）：word-bridge **84 passed / 0 failed**；host **18 passed / 0 failed**（9 `ServiceCatalogTests` + 9 `ServiceSupervisorTests`，含 `bridge.port` 健康、`Degraded`、安装布局清单、自动重启日志句柄修复） |
| 加载项服务 `serve-addin` 测试 | ✅ 通过（同次整跑） | `node --test installer/package/serve-addin.test.mjs`：**10 passed / 0 failed**（静态路径/CSP 与 `/__gw` `/__pdf` `/__bridge` 代理、SSE、Bridge 端口文件） |
| Python（PDF Analyzer）测试 | ✅ 通过（同次整跑） | `Test-Services.ps1` 内 `run_tests.py`：**57 passed / OK**（1.833s） |
| 真实 Word 任务窗格加载（Word 16.0.20326） | ✅ 已加载 | 真实 Word 会话中打开任务窗格成功（2026-12-26 会话记录） |
| 聊天经本地 Gateway 调模型 | ✅ 有响应 | 文档概览问答经本地 Gateway/模型返回回答 |
| 诊断运行并保存报告 | ✅ 已保存 | 报告显示 Word API 探针 available；`doc.fingerprintCrossCheck` unavailable |
| M1 真实跨端指纹对拍（经 .NET Bridge） | ⚠️ **不可用（已知限制）** | .NET Bridge 的 ROT 枚举在受限会话看不到任何 Word 会话（`/sessions` 为空），无法与任务窗格比对指纹；**不得**表述为已验证 |
| M2 计划批准 / 执行 / 撤销（真实 Word） | ⚠️ **本次会话未演练** | 目前只有单元/行为测试证据；未在真实 Word 中走计划批准、写入与撤销 |
| 本地 0.2.0 打包（`Build-Package.ps1` + zip） | ✅ **本地构建成功；未安装验证** | exit 0（2026-12-26，234.8s，默认参数）。`dist-package/`：398.1 MB / 705 文件，`VERSION` 与 `dist-package/manifest.xml` 均为 `0.2.0`，`BUILD-INFO.json` notes 为空；组件：addin `vite-dist` 21 文件/11.4 MB、gateway `node-sea` 2 文件/92.6 MB、bridge `self-contained-win-x64` 337 文件/105.8 MB、host `self-contained-win-x64` 335 文件/105.5 MB、pdf-analyzer `pyinstaller-onefile` 1 文件/82.7 MB；打包内 gateway 测试 118 passed。`dist-package-0.2.0.zip`：**221,772,690 字节（约 211.5 MB）**，SHA-256 `45C55CBBC27B690CB7C90DBB4D36C9D1EC14B9C2066A68C8EBFB6FDF594564A5`。`SHA256SUMS.txt` 覆盖 706 个文件。**未运行 `Install.ps1`/`Uninstall.ps1`，未在干净 VM 安装或启动该产物** |
| 干净 VM 的真实安装 / 卸载 | ❌ **未执行** | 本机为受管环境，未在干净 Windows VM 上按 `installer/README.md` 第 6 节清单验证 |
| 真实 `Install.ps1` / `Uninstall.ps1` | ❌ **未执行** | 仅有目录/单元测试覆盖安装布局；M4 修改后的 Host/代理/安装布局仍需在真实安装环境验证 |
| Benchmark（26 用例） | ❌ **未验证：0/26 已执行** | 26 个用例全部 `skipped: no-word-host`（未配置 `WAI_BENCH_HOST_URL`），通过 0、失败 0、结论 `unverified`；`pnpm bench` 已实跑并刷新 `benchmarks/reports/latest.md`；**unverified 不等于通过** |
| 产品版本号 / tag / push / 发布 | 版本号 ✅ `0.2.0`；tag/push/发布 ❌ 未执行 | 清单、运行时常量、安装包 `VERSION` 均为 0.2.0；**未打 tag、未 push、未发布**。仓库根 `dist-package-0.1.0.zip`（2026-12-02，213,615,577 字节）是历史产物；新 `dist-package-0.2.0.zip` 仅本地构建且被 `.gitignore` 忽略，不随仓库提交 |

## 3. 验证执行记录（2026-12-26）

- **TypeScript**：`pnpm --config.verify-deps-before-run=false typecheck` exit 0；`pnpm --config.verify-deps-before-run=false build` exit 0；`pnpm --config.verify-deps-before-run=false test` exit 0，各包计数见第 2 节。
- **服务套件**：`powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1`（服务已停止、端口空闲时整跑，脚本自行设置 `.tools/dotnet` 的 `DOTNET_ROOT`/`DOTNET_CLI_HOME`/`TEMP`）exit 0，末尾输出「全部通过。」；word-bridge 84、host 18、`serve-addin` 10、pdf-analyzer 57 全部通过。
- **本地打包**：在 `pnpm` 前加 `--config.verify-deps-before-run=false` 包装后运行 `powershell -ExecutionPolicy Bypass -File installer/Build-Package.ps1`（默认参数，含 gateway 测试；不 skip dotnet/python/zip）exit 0，`打包完成 0.2.0`。日志：`.tools/tmp/release-0.2.0-package.log`（本地、不入库）。打包过程中 PyInstaller 安装到 `.tools/tmp/pyinstaller-probe` 并成功产出 onefile；postject 注入完成（输出 code signing signature 警告，但注入成功且 gateway 模式为 `node-sea`）；dotnet publish 出现 NU1900（NuGet 漏洞数据缓存不可写）与既有 nullable 警告，均未阻断。
- **真实 Word 会话（2026-12-26）**：Word 16.0.20326 中任务窗格加载；文档概览问答经本机 Gateway 调模型得到回答；诊断运行并保存报告，报告显示 Word API 探针 available。
- **Benchmark（2026-12-26 复跑）**：`pnpm bench` 输出 `通过 0 / 失败 0 / 跳过 26 / 错误 0 / 超时 0`，结论 `unverified`，退出码 2（按约定表示未验证）。报告刷新在 `benchmarks/reports/latest.md` 与 `latest.json`（两者被 `.gitignore` 忽略，不入库）。
- **M4 发布链路修复**：Host 健康探测改读 `bridge.port`；端口文件缺失/过期/非法 → `Degraded`（不重启、不当作健康）；安装布局自动识别（`install.json` 或 `host\WordAgentHost.exe` 或 `addin` + `tools\serve-addin.mjs`）；安装布局由 Host 托管 bridge/pdf/gateway/addin；gateway 端口在安装布局解析 `WAI_GATEWAY_PORT` → 5178（忽略 `PORT`）并同步传给 gateway.exe 与 `serve-addin --gateway-port`；`serve-addin` 反向代理 `/__gw` `/__pdf` `/__bridge`；自动重启修复日志 `StreamWriter` 未释放导致的文件占用失败（由 `ServiceSupervisorTests` 覆盖）。
- **文档与脚本**：README、AGENTS、TESTING、HOW-TO-USE、ENVIRONMENT、PROGRESS、PHASE-PLAN、INTERFACES、ADR-0008、SECURITY-CHECKLIST、服务/安装/benchmark README 已在本次对账更新；`apps/addin/src/devDocs.test.ts` 守卫通过（5/5）。

## 4. 未执行 / 未验证（发布文案不得宣称）

- ❌ **没有干净 VM 安装/卸载证据**：一键安装、证书信任、Host 托管全部服务、卸载无残留均未在干净 Windows VM 上人工验证。
- ❌ **本地 0.2.0 安装包未安装验收**：`dist-package/` 与 `dist-package-0.2.0.zip` 是本地构建的候选产物；未运行 `Install.ps1`/`Uninstall.ps1`，未启动打包后的 Host/代理/加载项链路，也未验证卸载与升级。
- ❌ **benchmark 未验证**：26 个用例 0 个真正执行；不能写「benchmark 通过」或给出通过率。
- ❌ **真实 Word 中未演练 M2 计划批准/执行/撤销**；写入/撤销的 UI 与执行链路只有单元/行为测试证据。
- ⚠️ **M1 跨端对拍不可用**：独立 .NET Bridge 在受限会话 ROT 枚举为空；PowerShell 宿主的 Phase 0 COM 实测（2026-12-02）不等于 Bridge 进程端到端验证。
- ❌ **未 push、未打 tag、未发布**；本文件与 CHANGELOG 0.2.0 为本地发布候选条目，对外发布前仍需 Lead 明确授权。
- ❌ 未做渗透测试、代码签名、Windows Credential Manager/DPAPI 集成；安全自查清单中标注的未完成项仍然有效。

## 5. 已知限制与升级注意

- **指纹**：`doc-fp-v1` 仅含段落数 + 首段/末段文本哈希，不含样式集合；仅样式变化是已知盲区，不替代逐操作读回验证。
- **段落索引**：`/doc/format`、`/doc/measure` 与 `/doc/omath` 结果是 1-based（Word `Paragraphs.Item`），任务窗格锚点 `p_N` 是 0-based；直接调用 Bridge 的客户端需自行转换。
- **快照**：AES-256-GCM 加密落盘；密钥由 scrypt(机器名+用户名+盐+Gateway token) 派生，**不是** DPAPI/Credential Manager（已知偏差）。
- **移除的包/目录**：`packages/extensions`、`rules/` 及旧 intel/engine/tools 导出已删除；升级/二次开发请按 [INTERFACES.md](INTERFACES.md) 与 [M2-KERNEL-API.md](M2-KERNEL-API.md) 迁移。
- **Host 状态端口**：`/health` 的 `bridge.port` 是健康探测依据；受限会话中 ROT 为空导致的 `[]` 不是崩溃，也不能当作文档绑定成功。
- **版本号**：`/health.version` 是产品版本（0.2.0）；报告 `schemaVersion`（1.0）、探针 `probeVersion`（0.1.0）与指纹 `doc-fp-v1` 各自独立，不能拿它们判断安装包产品版本。

## 6. 后续发布步骤（需 Lead 明确授权）

1. Lead 复核并提交本次改动；只有明确授权后才 tag/push/发布。
2. 若继续发布：在干净 Windows VM 上按 `installer/README.md` 第 6 节验证 `dist-package-0.2.0.zip` 的安装、启动、诊断、卸载/升级；记录真实结果与体积/校验和。
3. 若条件允许，补做真实 Word 中 M2 计划执行/撤销与 M1 跨端对拍复测；否则保留第 2、4 节的「未执行/不可用」标注。
4. 在未完成上述验证前，对外只能称「0.2.0 本地发布候选」；不得声称 benchmark、干净 VM 安装或真实 Word 写操作已验证。
