# WordAgentHost（.NET 10 服务宿主）

统一启动与监控本地后台服务：Word Bridge（.NET）、PDF Analyzer（Python 或打包 exe）、
Gateway（Node / SEA exe），以及在**安装布局**下托管加载项 HTTPS 静态 + 反向代理服务（`serve-addin.mjs`）。

**托盘 UI 未实现**：`--tray` 只是“不打印逐行状态”的控制台模式。单实例、健康检查、自动重启、日志收集、
开机自启开关均已实现；M4 修复了健康探测的端口文件名、端口文件缺失时的静默健康问题，以及安装布局的服务清单。

## 1. 运行（开发布局）

```powershell
# 在仓库根目录执行（使用仓库内置 .NET 10 SDK；系统已装 .NET 10 时可改用 dotnet）
powershell -ExecutionPolicy Bypass -File tools/dev/Invoke-Dotnet.ps1 build services/host/WordAgentHost.csproj

$env:DOTNET_ROOT = Join-Path (Get-Location) '.tools\dotnet'
.\services\host\bin\Debug\net10.0\WordAgentHost.exe --check          # 只打印将托管哪些服务后退出
.\services\host\bin\Debug\net10.0\WordAgentHost.exe                 # 控制台模式，托管默认服务
.\services\host\bin\Debug\net10.0\WordAgentHost.exe --only word-bridge,pdf-analyzer
.\services\host\bin\Debug\net10.0\WordAgentHost.exe --tray          # 仅抑制逐行状态输出（非托盘图标）
.\services\host\bin\Debug\net10.0\WordAgentHost.exe --autostart-on  # HKCU Run 写入（本机未实际开启）
.\services\host\bin\Debug\net10.0\WordAgentHost.exe --autostart-off
```

退出码：`0` 正常；`2` 已有实例在运行；`3` `--check` 未发现可托管服务。

**布局差异**：`ServiceCatalog` 自动判断安装布局——满足任一特征即视为安装布局：`<AppDir>\install.json` 存在、或 `<AppDir>\host\WordAgentHost.exe` 存在、或同时存在 `<AppDir>\addin` 与 `<AppDir>\tools\serve-addin.mjs`。
开发布局由 `services/*/bin/Debug/...` 发现服务：只托管 word-bridge 与 pdf-analyzer；gateway 保持默认关闭（由 `pnpm dev:gateway` 启动），
不启动加载项服务（由 Vite 提供 `https://localhost:3000`）。安装布局默认启用 word-bridge、pdf-analyzer、gateway 与 addin。

## 2. 已实现能力（M4 后）

| 能力 | 实现 | 验证 |
|---|---|---|
| 单实例互斥 | `Global\WordAgentHost-{GUID}` 命名 Mutex（`SingleInstance.cs`） | ✅ 第二个实例立即退出，退出码 2 |
| 子进程托管 | `ServiceSupervisor` + 声明式 `ServiceDefinition`（`ServiceCatalog.cs` 构建清单） | ✅ 开发布局 Bridge / Analyzer 托管实测；`services/host/tests/WordAgentHost.Tests.csproj`（控制台 runner，无 NuGet）**18 个测试通过** = 9 `ServiceCatalogTests` + 9 `ServiceSupervisorTests`（2026-12-26，release-chain-m4 单独运行；`tools/dev/Test-Services.ps1` 已接入构建/运行） |
| 健康检查（端口文件） | Bridge 的 `PortFileName = "bridge.port"`（不是 `word-bridge.port`）；Analyzer 为 `pdf-analyzer.port`；从状态目录读端口后 `GET /health`，解析出的 URL 以 Information 级别记录 | ⚠️ 单元测试覆盖；真实随机端口服务由 M4 修复后需真机复核 |
| 健康检查（固定 URL） | Gateway：`http://127.0.0.1:<WAI_GATEWAY_PORT>/health`（安装布局解析为 `WAI_GATEWAY_PORT` → 5178，**忽略环境里的 `PORT`**；开发布局为 `WAI_GATEWAY_PORT` → `PORT` → 5178）；Add-in：`https://127.0.0.1:<AddinPort>/healthz`（探活时仅对回环自签名证书放宽校验） | ✅ 由 18 个 host 测试 + 10 个 `serve-addin.test.mjs` 测试覆盖（单独运行通过） |
| 端口文件缺失 / 过期 / 非法 | 状态置为 `Degraded`（进程存活、告警日志、**不**触发重启、不当作健康；`LastError` 说明是哪个文件）；每 60s 重复告警 | ✅ 由 `ServiceSupervisor` 测试覆盖 |
| 显式仅存活检查（opt-out） | 只有 `ServiceDefinition.LivenessOnly = true` 才只按进程存活判定，启动时日志如实说明；当前**没有任何内置安装布局定义**使用它（安装布局 pdf-analyzer 源码回退同样用端口文件 `pdf-analyzer.port`） | ✅ 由 `ServiceSupervisor` 用一个合成的测试定义验证 |
| 自动重启 | 连续失败 3 次触发；指数退避（2s 起，封顶 60s）；10 次后标记 `Failed`。**M4 修复**：日志 `StreamWriter` 以前从不释放，Windows 下每次重启都因“文件正被另一进程使用”失败；现在重启前关闭、重启后重新打开，并由 `ServiceSupervisorTests` 覆盖 | ✅ 单元测试覆盖（含日志句柄重启修复）；⏳ 真实故障注入未实测 |
| 日志收集 | 子进程 stdout/stderr → `<state>/logs/<service>.log`（带时间戳前缀） | ✅ 已生成 word-bridge.log / pdf-analyzer.log |
| 优雅退出 | Ctrl+C / ProcessExit → `Kill(entireProcessTree: true)` | ✅ |
| 崩溃兜底 | Windows Job Object（`KILL_ON_JOB_CLOSE`） | ✅ 强杀 Host 后 bridge 与 analyzer 同时消失 |
| 开机自启 | HKCU `...\CurrentVersion\Run` 写入 `"<exe>" --tray` | ⚠️ 读写实现完成（本机未实际开启，避免污染用户环境） |

### 为什么需要 Job Object

`ProcessExit` 与 `Process.Kill` 在 Host 被任务管理器强杀、崩溃或断电时都不会执行，
node/python 子进程会变成孤儿并继续占用端口。Job Object 的 `JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`
由内核在句柄关闭时统一终止整棵进程树。**实测**：`Stop-Process -Force` 强杀 Host 后 4 秒内 bridge 与 analyzer 均已消失。

## 3. 服务清单

`ServiceCatalog.cs` 的解析顺序：显式环境变量覆盖 → 安装布局 `<AppDir>\{component}\...` → 开发布局 `<RepoRoot>\services\{component}\bin\Debug\net10.0\...` → PATH。

| 服务 | 开发布局 | 安装布局（默认启用） | 端口 / 健康检查 | 环境变量覆盖 |
|---|---|---|---|---|
| word-bridge | `services\word-bridge\bin\Debug\net10.0\WordBridge.exe` | `<AppDir>\bridge\WordBridge.exe` | 随机端口写入 `<state>\bridge.port`；`GET /health` | `WORDAGENT_BRIDGE_EXE` |
| pdf-analyzer | `WORDAGENT_PYTHON`（或 PATH python / 仓库外常见路径）`-m pdf_analyzer` | `<AppDir>\pdf-analyzer\wordagent-pdf-analyzer.exe`（无 exe 时按打包源码回退托管） | 写入 `<state>\pdf-analyzer.port`（默认 5180）；`GET /health` | `WORDAGENT_PYTHON`、`WORDAGENT_PDF_ANALYZER_EXE` |
| gateway | 默认关闭（`apps/gateway/dist/server.js`，由 `pnpm dev:gateway` 启动） | `<AppDir>\gateway\gateway.exe`（SEA；无 exe 时回退安装包 `gateway.cjs`/`server.js` bundle），默认启用 | 端口解析：**安装布局** `WAI_GATEWAY_PORT` → 5178（忽略环境 `PORT`），Host 把同一个 `WAI_GATEWAY_PORT` 传给 gateway.exe 并给 `serve-addin` 传 `--gateway-port`，三方一致；**开发布局** `WAI_GATEWAY_PORT` → `PORT` → 5178。健康：`http://127.0.0.1:<port>/health` | `WORDAGENT_GATEWAY_EXE`、`WAI_GATEWAY_PORT` |
| addin（仅安装布局） | 不启动（Vite 提供开发服务） | `node <AppDir>\tools\serve-addin.mjs --root <AppDir>\addin --port <AddinPort> --pfx <AppDir>\certs\localhost.pfx --state-dir <state> --gateway-port <port>`，passphrase 取 `WORDAGENT_PFX_PASSPHRASE`（默认 `word-agent-local`） | `https://127.0.0.1:<AddinPort>/healthz`；`<AddinPort>` = `WORDAGENT_ADDIN_PORT` → `<AppDir>\install.json` 的 `addinPort` → 3443 | `WORDAGENT_NODE`（node 可执行文件，默认 PATH 上 `node`） |

加载项服务 `serve-addin.mjs` 除静态文件外，还按同源前缀代理三个本地服务（不代理任意主机）：

- `/__gw` → `http://127.0.0.1:<gatewayPort>`（默认 5178；Host 把解析出的 Gateway 端口经 `--gateway-port` 传入，测试也可直接指定）
- `/__pdf` → `http://127.0.0.1:5180`（可用 `--pdf-port` 覆盖，主要给测试）
- `/__bridge` → `http://127.0.0.1:<port>`（**每次请求**从 `<state>\bridge.port` 读取；缺失/非法返回 503）

其他环境变量：

- `WORDAGENT_REPO_ROOT`：仓库根（默认从可执行文件位置向上查找含 `services/` 的目录）
- `WORDAGENT_STATE_DIR`：状态目录（默认 `%LOCALAPPDATA%\WordAgent`，按与其它服务一致的规则回退）
- `WORDAGENT_DOTNET_ROOT`：传给 .NET 子进程的 `DOTNET_ROOT`（默认 `<repo>\.tools\dotnet`）
- `WORDAGENT_APP_DIR`：显式指定安装布局的 `app` 目录
- `WORDAGENT_ADDIN_PORT` / `WORDAGENT_NODE` / `WORDAGENT_PFX_PASSPHRASE`：加载项服务端口、node 可执行文件、PFX 口令（见上表）

## 4. 已知限制

1. **没有托盘图标**。`--tray` 只是抑制逐行状态输出；系统托盘 UI 未实现。
2. **自动重启的真实故障注入未实测**：重启逻辑（阈值、退避、上限）与日志文件句柄重启修复由 `ServiceSupervisorTests` 覆盖，但本机没有故意杀死子进程来观察真实重启计数与退避间隔。
3. **开机自启未实际开启**：实现完成，但为避免污染当前用户环境，未在本机写入注册表。
4. **开发布局不托管 gateway / addin**：开发时由 `pnpm dev:gateway`、`pnpm dev:addin`（Vite 代理）提供；只有安装布局才由 Host 托管二者。
5. **单实例 Mutex 用 `Global\` 前缀**：多用户会话共享同一 Mutex；若需要“每个登录会话一个 Host”，应改为 `Local\`。
6. **安装布局 HTTPS 探活**：Host 只对 `127.0.0.1` 的自签名证书放宽校验用于 `/healthz` 探活；不会把该放宽传递给业务请求。
7. **未在干净 VM / 真实桌面 Word 验证**：`Install.ps1` / `Uninstall.ps1` 未实际运行；安装后的完整托管链路（Host + 四服务）仍待人工按 `installer/README.md` 清单验收。
