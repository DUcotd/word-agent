# WordAgentHost（.NET 10 守护进程）

统一启动与监控本地后台服务：Word Bridge（.NET）、PDF Analyzer（Python）、
Gateway（Node，Phase 1 起）。对应计划 4.12 与 Phase 6 任务 1。

**当前是 Phase 0 最小可运行版本**：单实例、健康检查、自动重启、日志收集、
开机自启开关均已实现；**托盘 UI 未实现**（Phase 6），--tray 目前只是
“不打印逐行状态”的控制台模式。

## 1. 运行

```powershell
$env:PATH = "D:\AI-Projects\office-js-api\.tools\dotnet;" + $env:PATH
$env:DOTNET_ROOT = "D:\AI-Projects\office-js-api\.tools\dotnet"
cd services\host
dotnet build

# 环境自检（不启动任何子进程，打印将托管哪些服务后退出）
.\bin\Debug\net10.0\WordAgentHost.exe --check

# 控制台模式，托管全部默认服务
.\bin\Debug\net10.0\WordAgentHost.exe

# 只托管指定服务
.\bin\Debug\net10.0\WordAgentHost.exe --only word-bridge,pdf-analyzer

# 托盘模式（Phase 6 完整实现）
.\bin\Debug\net10.0\WordAgentHost.exe --tray

# 开机自启开关
.\bin\Debug\net10.0\WordAgentHost.exe --autostart-on
.\bin\Debug\net10.0\WordAgentHost.exe --autostart-off
```

退出码：`0` 正常；`2` 已有实例在运行；`3` `--check` 未发现可托管服务。

## 2. 已实现能力

| 能力 | 实现 | 验证 |
|---|---|---|
| 单实例互斥 | `Global\WordAgentHost-{GUID}` 命名 Mutex（`SingleInstance.cs`） | ✅ 第二个实例立即退出，退出码 2 |
| 子进程托管 | `ServiceSupervisor` + 声明式 `ServiceDefinition` | ✅ Bridge 与 Analyzer 同时托管，均 Healthy |
| 健康检查 | 从 `<service>.port` 读端口 → `GET /health`；无端口文件时退化为存活检查 | ✅ 日志显示“健康检查地址解析为 http://127.0.0.1:56131/health” |
| 自动重启 | 连续失败 3 次触发；指数退避（2s 起，封顶 60s）；10 次后标记 `Failed` | ⏳ 逻辑已实现（本机未制造真实故障注入） |
| 日志收集 | 子进程 stdout/stderr → `<state>/logs/<service>.log`（带时间戳前缀） | ✅ 已生成 word-bridge.log / pdf-analyzer.log |
| 优雅退出 | Ctrl+C / ProcessExit → `Kill(entireProcessTree: true)` | ✅ |
| 崩溃兜底 | Windows Job Object（`KILL_ON_JOB_CLOSE`） | ✅ **实测**：强杀 Host 后 bridge 与 analyzer 同时消失 |
| 开机自启 | HKCU `...\CurrentVersion\Run` 写入 `"<exe>" --tray` | ✅ 读写实现完成（本机未实际开启，避免污染用户环境） |

### 为什么需要 Job Object

`ProcessExit` 与 `Process.Kill` 在 Host 被任务管理器强杀、崩溃或断电时都不会执行，
node/python 子进程会变成孤儿并继续占用端口。Job Object 的
`JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE` 由内核在句柄关闭时统一终止整棵进程树，
这是唯一可靠的兜底。**实测结果**：`Stop-Process -Force` 强杀 Host 后 4 秒内，
bridge 与 analyzer 均已消失。

## 3. 服务清单

`ServiceCatalog.cs` 按仓库布局推断路径，可用环境变量覆盖：

| 服务 | 默认路径 | 覆盖变量 |
|---|---|---|
| word-bridge | `services/word-bridge/bin/Debug/net10.0/WordBridge.exe` | `WORDAGENT_BRIDGE_EXE` |
| pdf-analyzer | `D:\miniforge3\python.exe -m pdf_analyzer` | `WORDAGENT_PYTHON` |
| gateway | `apps/gateway/dist/server.js`（`EnabledByDefault=false`） | — |

其他环境变量：

- `WORDAGENT_REPO_ROOT`：仓库根目录（默认从可执行文件位置向上查找含 `services/` 的目录）
- `WORDAGENT_STATE_DIR`：状态目录（默认 `%LOCALAPPDATA%\WordAgent`）
- `WORDAGENT_DOTNET_ROOT`：传给子进程的 `DOTNET_ROOT`（默认 `<repo>/.tools/dotnet`）

## 4. 已知限制

1. **没有托盘图标**。`--tray` 只是抑制逐行状态输出。真正的托盘需要 Windows Forms
   或 WinUI 依赖，Phase 6 随安装包一起做。
2. **健康检查不覆盖随机端口的时序问题**：子进程刚启动时端口文件可能尚未写出，
   此时退化为“进程存活即健康”；下一轮（10s 后）才解析到真实 URL。
3. **自动重启的故障注入未实测**：重启逻辑（阈值、退避、上限）已实现，
   但本机没有故意杀死子进程来验证重启计数与退避间隔。
4. **开机自启未实际开启**：实现完成，但为避免污染当前用户环境，未写入注册表。
5. **Gateway 未纳入默认托管**：Phase 1 才有实际实现，当前 `dist/server.js` 不存在，
   因此 `--check` 里可见但默认不启动。
6. **单实例 Mutex 用 `Global\` 前缀**：多用户会话共享同一 Mutex，
   若需要“每个登录会话一个 Host”，应改为 `Local\`。
