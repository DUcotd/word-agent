# Word Agent 0.2.0 发布说明（草稿）

> **状态：草稿 / 未发布。** 日期：2026-12-26。
> 根 `package.json` 版本仍为 0.1.0；版本号、tag、zip 与最终发布条目由 Lead 收口。
> 本文件记录**截至 2026-12-26 实际执行过的验证**与**未执行的项**；未执行的项不得在对外文案中写成通过。

## 1. 本次范围（M1–M4）

| 里程碑 | 内容 | 详见 |
|---|---|---|
| M1 | 规范文档指纹 `doc-fp-v1`：TS 与 C# 共用契约和测试向量；诊断页新增跨端对拍探针 | [FINGERPRINT-CONTRACT.md](FINGERPRINT-CONTRACT.md) |
| M2 | 共享编排内核 `@word-agent/engine`；清理 `packages/extensions`、`rules/` 及旧引擎/旧 intel/旧 tools 实现与测试 | [M2-KERNEL-API.md](M2-KERNEL-API.md)、[PHASE-PLAN.md](PHASE-PLAN.md) |
| M3 | UI 编排迁入 `apps/addin/src/controllers/` 与 `hooks/`；组件只渲染并调用 controller；新增 jsdom DOM/controller 行为测试与架构边界守卫 | [INTERFACES.md](INTERFACES.md) |
| M4 | 发布链路修复（Host 健康端口文件名 `bridge.port`、安装布局服务托管、加载项同源反向代理）、COM 部分写入/超时回滚与 reconcile、`paragraphIndex` 1-based 对齐、诊断健康门控、文档对账与诚实验证表 | 本文件、[CHANGELOG.md](../../CHANGELOG.md) 0.2.0 草稿 |

> M4 的代码与定向测试已完成（release-chain-m4 报告：Host 18 通过、`serve-addin` 10 通过）；**完整 `Test-Services.ps1` 未整跑**（会重建运行中的 `WordBridge.exe`），真实 `Install.ps1`/`Uninstall.ps1`、干净 VM、真实桌面 Word 未验证；最终整链验收由 Lead 收口。

## 2. Release verification status（截至 2026-12-26）

| 检查项 | 状态 | 证据 / 说明 |
|---|---|---|
| M1 指纹向量测试（TS + C#） | ✅ 通过 | `packages/protocol/src/fingerprint.test.ts` 与 `services/word-bridge/tests/DocumentFingerprintVectorTests.cs` 对同一份 `packages/protocol/vectors/doc-fp-v1.json` 逐条断言 |
| TypeScript 工作区测试 | ✅ 通过（截至 M3） | 工作区合计以 `pnpm verify` / `pnpm test` 当前输出为准；addin 套件（含 M3 DOM/controller 测试）最近已知 **956 passed / 4 skipped**（2026-12-26，Lead 提供）。M3 迁移收尾中的波动不写死在本文 |
| C#（.NET 10）测试 | ✅ 通过（分套件运行） | word-bridge **84 passed**（截至 M3，2026-12-26）；host **18 passed** = 9 `ServiceCatalogTests` + 9 `ServiceSupervisorTests`（2026-12-26，release-chain-m4 单独构建运行 `services/host/tests/WordAgentHost.Tests.csproj`，控制台 runner、无 NuGet）。**未整跑 `Test-Services.ps1`**（会重建运行中的 `WordBridge.exe`），合并合计以整跑输出为准 |
| 加载项服务 `serve-addin` 测试 | ✅ 通过 | **10 passed**（`node --test installer/package/serve-addin.test.mjs`，2026-12-26；静态路径/CSP 与 `/__gw` `/__pdf` `/__bridge` 代理） |
| Python（PDF Analyzer）测试 | ✅ 通过（截至 M3） | **57 passed**（2026-12-26，`Test-Services.ps1` / `pnpm verify` 输出为准） |
| 真实 Word 任务窗格加载（Word 16.0.20326） | ✅ 已加载 | 真实 Word 会话中打开任务窗格成功 |
| 聊天经本地 Gateway 调模型 | ✅ 有响应 | 文档概览问答经本地 Gateway/模型返回回答 |
| 诊断运行并保存报告 | ✅ 已保存 | 报告显示 Word API 探针 available；`doc.fingerprintCrossCheck` unavailable |
| M1 真实跨端指纹对拍（经 .NET Bridge） | ⚠️ **不可用（已知限制）** | .NET Bridge 的 ROT 枚举在受限会话看不到任何 Word 会话（`/sessions` 为空），无法与任务窗格比对指纹；**不得**表述为已验证 |
| M2 计划批准 / 执行 / 撤销（真实 Word） | ⚠️ **本次会话未演练** | 目前只有单元/行为测试证据；未在真实 Word 中走计划批准、写入与撤销 |
| Benchmark（26 用例） | ❌ **未验证：0/26 已执行** | 26 个用例全部 `skipped: no-word-host`（未配置 `WAI_BENCH_HOST_URL`），通过 0、失败 0、结论 `unverified`；`pnpm bench` 已实跑并刷新 `benchmarks/reports/latest.md`；**unverified 不等于通过** |
| 干净 VM 的真实安装 / 卸载 | ❌ **未执行** | 本机为受管环境，未在干净 Windows VM 上按 `installer/README.md` 第 6 节清单验证 |
| 版本号 / tag / push / 发布产物 | ❌ **未执行** | 根 `package.json` 仍为 0.1.0；未 bump、未打 tag、未 push；0.2.0 安装包未构建发布；仓库内 `dist-package-0.1.0.zip` 是旧产物 |
| M4 修复项（发布链路 / COM 语义 / 诊断门控） | ✅ 定向测试通过；**整链未验收** | release-chain-m4 报告：Host 18 通过（9 ServiceCatalog + 9 ServiceSupervisor，覆盖 `bridge.port` 健康、`Degraded`、安装布局清单、自动重启日志句柄修复）+ `serve-addin` 10 通过；com-fix-m4 报告其 4 个新测试文件与 bridge/guard 测试通过。**未整跑 `Test-Services.ps1`**；真实 `Install.ps1`/`Uninstall.ps1`、干净 VM、真实桌面 Word 未验证；最终整体验证由 Lead 收口 |

## 3. 验证执行记录

- **M1 向量**：TS 与 C# 两端共享测试向量逐条通过（本地 `pnpm verify` / `Test-Services.ps1` 实跑记录）。
- **真实 Word 会话（2026-12-26）**：Word 16.0.20326 中任务窗格加载；文档概览问答经本机 Gateway 调模型得到回答；诊断运行并保存报告，报告显示 Word API 探针 available。
- **Benchmark（2026-12-26 复跑）**：`pnpm bench` 输出 `通过 0 / 失败 0 / 跳过 26 / 错误 0 / 超时 0`，结论 `unverified`，退出码 2（按约定表示未验证）。报告刷新在 `benchmarks/reports/latest.md` 与 `latest.json`（两者被 `.gitignore` 忽略，不入库）。
- **测试数量**：截至 M3：word-bridge C# 84、Python 57、addin 套件 956 passed / 4 skipped；M4 定向：host C# 18（9 ServiceCatalog + 9 ServiceSupervisor）、`serve-addin` 10（`node --test`）分别通过（2026-12-26，release-chain-m4 单独运行；**未整跑 `Test-Services.ps1`**，因为会重建运行中的 `WordBridge.exe`）。工作区总计与最新数量以 `pnpm verify` / `pnpm test` / 整跑 `Test-Services.ps1` 输出为准。
- **M4 发布链路修复**：Host 健康探测改读 `bridge.port`；端口文件缺失/过期/非法 → `Degraded`（不重启、不当作健康）；安装布局自动识别（`install.json` 或 `host\WordAgentHost.exe` 或 `addin` + `tools\serve-addin.mjs`）；安装布局由 Host 托管 bridge/pdf/gateway/addin；gateway 端口在安装布局解析 `WAI_GATEWAY_PORT` → 5178（忽略 `PORT`）并同步传给 gateway.exe 与 `serve-addin --gateway-port`；`serve-addin` 反向代理 `/__gw` `/__pdf` `/__bridge`；自动重启修复日志 `StreamWriter` 未释放导致的文件占用失败（由 `ServiceSupervisorTests` 覆盖）。
- **文档与脚本**：README、AGENTS、TESTING、HOW-TO-USE、ENVIRONMENT、PROGRESS、PHASE-PLAN、INTERFACES、ADR-0008、SECURITY-CHECKLIST、服务/安装/benchmark README 已在本次对账更新；`apps/addin/src/devDocs.test.ts` 守卫通过（5/5）。

## 4. 未执行 / 未验证（发布文案不得宣称）

- ❌ **没有干净 VM 安装/卸载证据**：一键安装、证书信任、Host 托管全部服务、卸载无残留均未在干净 Windows VM 上人工验证。
- ❌ **benchmark 未验证**：26 个用例 0 个真正执行；不能写「benchmark 通过」或给出通过率。
- ❌ **真实 Word 中未演练 M2 计划批准/执行/撤销**；写入/撤销的 UI 与执行链路只有单元/行为测试证据。
- ⚠️ **M1 跨端对拍不可用**：独立 .NET Bridge 在受限会话 ROT 枚举为空；PowerShell 宿主的 Phase 0 COM 实测（2026-12-02）不等于 Bridge 进程端到端验证。
- ❌ **未做 0.2.0 完整打包与安装验证**：`installer/Build-Package.ps1` 未在本次运行；`Install.ps1` / `Uninstall.ps1` 未被实际运行；M4 修改后的 Host/代理/安装布局仍需打包后在干净 VM 与真实桌面 Word 验证。
- ⚠️ **未整跑 `Test-Services.ps1`**：它会重建正在运行的 `word-bridge` 可执行文件；release-chain-m4 只分别运行了 host 构建/测试与 `serve-addin` 测试。完整套件由 Lead 在收口时运行确认。
- ❌ **未 push、未打 tag、未 bump 版本**；本文件与 CHANGELOG 0.2.0 均为草稿，待 Lead 填写最终发布条目后生效。
- ❌ 未做渗透测试、代码签名、Windows Credential Manager/DPAPI 集成；安全自查清单中标注的未完成项仍然有效。

## 5. 已知限制与升级注意

- **指纹**：`doc-fp-v1` 仅含段落数 + 首段/末段文本哈希，不含样式集合；仅样式变化是已知盲区，不替代逐操作读回验证。
- **段落索引**：`/doc/format`、`/doc/measure` 与 `/doc/omath` 结果是 1-based（Word `Paragraphs.Item`），任务窗格锚点 `p_N` 是 0-based；直接调用 Bridge 的客户端需自行转换。
- **快照**：AES-256-GCM 加密落盘；密钥由 scrypt(机器名+用户名+盐+Gateway token) 派生，**不是** DPAPI/Credential Manager（已知偏差）。
- **移除的包/目录**：`packages/extensions`、`rules/` 及旧 intel/engine/tools 导出已删除；升级/二次开发请按 [INTERFACES.md](INTERFACES.md) 与 [M2-KERNEL-API.md](M2-KERNEL-API.md) 迁移。
- **Host 状态端口**：`/health` 的 `bridge.port` 是健康探测依据；受限会话中 ROT 为空导致的 `[]` 不是崩溃，也不能当作文档绑定成功。

## 6. 发布前由 Lead 收口

1. 合入并复核 M4 各修复项的定向测试，更新第 2 节「M4 修复项」行；
2. 按需 bump 版本、生成 0.2.0 安装包并记录实际体积/校验和（随后同步 PROGRESS 与 CHANGELOG 草稿为正式条目）；
3. 若条件允许，补做真实 Word 中 M2 计划执行/撤销与干净 VM 安装验证；否则保留上表「未执行」标注；
4. 只有明确授权后才 tag/push；在此之前保持「草稿 / 未发布」。
