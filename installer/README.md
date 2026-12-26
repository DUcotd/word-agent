# Word Agent 安装器

> 本目录是 Phase 6 的安装/卸载/打包/安全加固实现（对应 `development-plan.md` 4.12 与第 7 章 Phase 6）。
> 所有脚本面向 **Windows PowerShell 5.1**（本机唯一可用的 PowerShell），全部带 UTF-8 BOM。

## 0. 先读这一段

| 事实 | 说明 |
|---|---|
| **不做 MSI** | WiX 需要额外工具链与代码签名证书，当前环境无法自动化验证。改用 PowerShell 脚本，但目录结构按 MSI 的组件划分组织（app / config / logs / certs），升级为 MSI 时只是把"复制文件 / 写注册表 / 建快捷方式"三张表映射过去。 |
| **不做真机安装验证** | 本机是受管环境，写入用户注册表、导入受信任根证书会污染环境且无法自动化回滚验证。因此交付的是 `-WhatIf` 预演 + 真实执行留给人工。**"已实现"≠"已在干净 VM 验证"**，见第 6 节。 |
| **默认用户级安装** | 不需要管理员权限：所有落点都在 `HKCU` 与 `%LOCALAPPDATA%`。 |
| **证书默认不导入受信任根** | 导入 `Cert:\CurrentUser\Root` 会弹 Windows 安全确认，无人值守会永久阻塞。需要时显式 `-Trust`。 |

## 1. 目录结构

```
installer/
  Install.ps1              一键安装（前置检查 → 证书 → 复制 → 注册 → 快捷方式 → 配置 → 自启）
  Uninstall.ps1            卸载 + 无残留验证
  Build-Package.ps1        产出 dist-package/ 与 dist-package-<版本>.zip
  README.md                本文件
  lib/Common.ps1           公共模块（日志 / journal 回滚 / 前置检查 / 证书 / JSON）
  package/
    serve-addin.mjs        打包后用的加载项 HTTPS 服务：静态文件 + /__gw、/__pdf、/__bridge 同源反向代理
                           （仅 127.0.0.1；含路径穿越防护、CSP、代理目标白名单；M4 起由 Host 托管）
    serve-addin.test.mjs   代理/路径/CSP 测试（node --test）
    test-fixtures/         上述测试用证书与静态文件
    gateway-sea-entry.mjs  Gateway 的 SEA/bundle 入口
  security/
    Set-Acl.ps1            把 %LOCALAPPDATA%\WordAgent 的 ACL 收紧到当前用户
    SECURITY-CHECKLIST.md  安全自查清单
```

## 2. 安装

### 2.1 预演（不做任何修改）

```powershell
powershell -ExecutionPolicy Bypass -File installer\Install.ps1 -WhatIf
```

输出会逐条列出将执行的 9 个阶段：前置检查 → 复制运行时 → 证书 → 清单与配置 → 注册加载项 →
开始菜单 → 开机自启 → ACL 收紧 → 安装记录与启动。**这是验收要求的"列出将执行的动作"**。

### 2.2 真实安装

```powershell
# 推荐：同时信任证书并注册开机自启
powershell -ExecutionPolicy Bypass -File installer\Install.ps1 -Trust -Autostart

# 最小安装（不信任证书、不自启、不启动服务）
powershell -ExecutionPolicy Bypass -File installer\Install.ps1 -NoStart
```

| 参数 | 默认 | 说明 |
|---|---|---|
| `-InstallDir` | `%LOCALAPPDATA%\WordAgent\app` | 程序目录 |
| `-SourceDir` | 优先 `dist-package/`，否则仓库布局 | 安装源 |
| `-AddinPort` | `3443` | 加载项静态服务端口，会写进清单的 `SourceLocation` |
| `-Trust` | 关 | 导入受信任根（**会弹安全确认**） |
| `-Autostart` | 关 | 写 `HKCU\...\CurrentVersion\Run` |
| `-NoStart` | 关 | 安装后不启动 WordAgentHost |
| `-NoAcl` | 关 | 跳过 ACL 收紧（调试用） |
| `-Force` | 关 | 覆盖已存在的非空安装目录 |
| `-Rollback` | 关 | 只回滚：读取 journal 倒序撤销 |

### 2.3 安装做了什么

| # | 动作 | 落点 | 可回滚 |
|---|---|---|---|
| 1 | 前置检查（Word 版本、Node ≥ 20、安装源完整性） | — | 不适用 |
| 2 | 复制运行时文件 | `<InstallDir>\{addin,gateway,bridge,host,pdf-analyzer,tools}` | ✅ 删除目录 |
| 3 | 生成本地 HTTPS 证书并导出 PFX | `Cert:\CurrentUser\My` + `<InstallDir>\certs\localhost.pfx` | ✅ 删除证书 |
| 4 | 写入清单（改版本号与 SourceLocation） | `<InstallDir>\manifest.xml` | ✅ 删除文件 |
| 5 | 写入用户配置 | `%LOCALAPPDATA%\WordAgent\config\user.json` | ✅ 删除文件 |
| 6 | 注册 Office 加载项 | `HKCU\SOFTWARE\Microsoft\Office\16.0\WEF\Developer` | ✅ 删除值 |
| 7 | 开始菜单快捷方式 | `%APPDATA%\...\Start Menu\Programs\Word Agent\Word Agent.lnk` | ✅ 删除 |
| 8 | 开机自启（可选） | `HKCU\...\CurrentVersion\Run\WordAgentHost` | ✅ 删除值 |
| 9 | 收紧 ACL | `%LOCALAPPDATA%\WordAgent` | ⚠️ 不还原（放宽 ACL 无意义） |

**M4 起安装后的服务托管**：安装最后一步启动（或以 `-NoStart` 安装后手动启动）`WordAgentHost --tray`。Host 在安装布局下默认托管：

- `word-bridge`、`pdf-analyzer`、`gateway`（打包的 `gateway.exe`；安装布局端口解析为 `WAI_GATEWAY_PORT` → 5178，**忽略环境 `PORT`**，Host 把同一端口传给 `gateway.exe` 并通过 `--gateway-port` 传给 `serve-addin`，三方一致）；
- 加载项服务：`node <AppDir>\tools\serve-addin.mjs --root <AppDir>\addin --port <AddinPort> --pfx <AppDir>\certs\localhost.pfx --state-dir <state> --gateway-port <port>`，
  默认监听 `https://127.0.0.1:3443`（`-AddinPort` 写入清单与 `install.json` 的 `addinPort`，Host 用 `WORDAGENT_ADDIN_PORT` 可覆盖），
  提供静态文件并把 `/__gw`、`/__pdf`、`/__bridge` 同源代理到 127.0.0.1 上的 Gateway / PDF Analyzer / Bridge（Bridge 端口每次从 `bridge.port` 读取）。

Host 的安装布局判定：存在 `<AppDir>\install.json`，或存在 `<AppDir>\host\WordAgentHost.exe`，或同时存在 `<AppDir>\addin` 与 `<AppDir>\tools\serve-addin.mjs`。
卸载时的进程识别覆盖 `WordAgentHost`、`WordBridge`、打包的 `gateway.exe` 与 `wordagent-pdf-analyzer.exe`（路径/命令行位于 InstallDir 下）以及 `node ... serve-addin.mjs`，验证时还会断言 `https://127.0.0.1:<addinPort>/healthz` 不再响应（`-KeepProcesses` 时跳过）。

> 该安装布局链路由定向测试覆盖（host 18 个测试 = 9 ServiceCatalog + 9 ServiceSupervisor；`serve-addin.test.mjs` 10 个测试）；
> **`Install.ps1` / `Uninstall.ps1` 未实际运行，干净 VM 与真实桌面 Word 均未验证**（见第 6、7 节）。

### 2.4 回滚机制

每个有副作用的步骤都会写入 `%LOCALAPPDATA%\WordAgent\install-journal.json`。

- **失败自动回滚**：`Install.ps1` 的 try/catch 会倒序撤销已完成的步骤，退出码 20。
- **手动回滚**：`Install.ps1 -Rollback`（配 `-WhatIf` 只列出将撤销的条目）。
- journal 记录的是**声明式条目**（`kind` + 路径/注册表项），不是闭包——安装进程被强杀后，
  下次运行仍能从磁盘重建现场。

## 3. 卸载

```powershell
# 预演
powershell -ExecutionPolicy Bypass -File installer\Uninstall.ps1 -WhatIf

# 标准卸载（保留用户数据与证书）
powershell -ExecutionPolicy Bypass -File installer\Uninstall.ps1

# 彻底卸载（连会话/设置/快照与证书一起删）
powershell -ExecutionPolicy Bypass -File installer\Uninstall.ps1 -PurgeData -RemoveCert
```

| 参数 | 默认 | 说明 |
|---|---|---|
| `-PurgeData` | 关 | 删除 `%LOCALAPPDATA%\WordAgent` 下全部用户数据 |
| `-RemoveCert` | 关 | 删除 localhost 自签名证书（`CurrentUser\My` 与 `Root`） |
| `-KeepProcesses` | 关 | 不停止运行中的服务 |
| `-SkipVerify` | 关 | 跳过最后的无残留验证（不建议） |

**为什么默认保留证书**：删掉 `CurrentUser\My` 里的 localhost 证书会影响同机其他开发项目，
而它对系统的实际影响只是"多一张自签名证书"。需要干净卸载时用 `-RemoveCert`。

**为什么默认保留用户数据**：会话历史、Provider 配置、快照都是用户资产；
卸载程序不等于销毁数据。需要时显式 `-PurgeData`。

### 无残留验证

卸载最后一步会逐项核对，任一失败退出码 30：

1. **注册表**：`WEF\Developer` 下是否还有值指向本安装目录；`Run` 键是否还有 `WordAgentHost`；
2. **目录**：程序目录、开始菜单快捷方式、`-PurgeData` 时的数据目录；
3. **进程**：`WordAgentHost` / `WordBridge` / 位于安装目录下的 `gateway.exe` 与 `wordagent-pdf-analyzer.exe` / `node ... serve-addin.mjs`（`Get-WordAgentProcesses` 按服务脚本名或 InstallDir 下的路径匹配，不泛匹配任意 node）；
4. **加载项服务**：断言 `https://127.0.0.1:<addinPort>/healthz` 不再响应（`-KeepProcesses` 时跳过）；
5. 清理 `install-journal.json`（卸载成功后不应再留下可回滚记录）。

## 4. 打包

```powershell
# 完整打包（跑测试 → 构建 → .NET 发布 → PyInstaller → 压缩）
powershell -ExecutionPolicy Bypass -File installer\Build-Package.ps1

# 快速打包（复用已有 .NET publish，跳过 PyInstaller）
powershell -ExecutionPolicy Bypass -File installer\Build-Package.ps1 -SkipDotnet -SkipPython -NoZip
```

产物：

```
dist-package/
  VERSION              产品版本（唯一来源：根 package.json）
  BUILD-INFO.json      构建时间、各组件模式与体积、注意事项
  SHA256SUMS.txt       逐文件 SHA-256
  manifest.xml         已改写版本号与 SourceLocation
  addin/               vite build 产物
  gateway/             gateway.exe（Node SEA）或 bundle + run.json
  bridge/              WordBridge（.NET self-contained win-x64）
  host/                WordAgentHost（.NET self-contained win-x64）
  pdf-analyzer/        wordagent-pdf-analyzer.exe（PyInstaller）或 src + requirements.txt
  tools/serve-addin.mjs
  security/            安装期安全脚本
  installer/           Install.ps1 / Uninstall.ps1 / lib / README / SECURITY-CHECKLIST
dist-package-<版本>.zip
```

### 打包方式的取舍（均为本机实测结论）

| 组件 | 采用方式 | 理由 | 回退 |
|---|---|---|---|
| addin | vite build 静态产物 | 任务窗格是纯静态资源 | — |
| gateway | **Node SEA**（node.exe + 注入 CJS bundle，约 90MB） | 产物不依赖目标机的 node；SEA 是 Node 20+ 官方能力 | esbuild 缺失 → tsc 产物 + 目标机 Node；postject 失败 → bundle + 目标机 Node |
| bridge / host | **.NET self-contained win-x64**（约 106MB/服务） | 干净 VM 上不一定有 .NET 10 运行时，framework-dependent 会直接启动失败 | `-FrameworkDependent`（体积小，需目标机装 .NET 10 运行时） |
| pdf-analyzer | **PyInstaller onefile**（约 76MB） | 目标机不一定有 Python 与 pymupdf | PyInstaller 不可用 → 源码 + `requirements.txt`，安装包要求目标机 Python 3.10+ |

**SEA 的两个坑（已踩过，写进脚本注释）**：

1. SEA 注入的入口按 **CommonJS** 执行，ESM bundle 会以
   `Cannot use import statement outside a module` 失败 → 必须 `--format=cjs`；
2. `apps/gateway/src/server.ts` 末尾有 `isEntryPoint()` 守卫（比较 `process.argv[1]` 与
   `import.meta.url`），在 SEA 里两者永不相等，进程会**静默退出、什么都不启动** →
   改用显式入口 `package/gateway-sea-entry.mjs`。

**PyInstaller 的坑**：直接以 `pdf_analyzer/__main__.py` 为入口会因
`from .server import main` 在冻结环境里没有父包而 `ImportError` →
脚本会生成绝对导入的启动脚本。

## 5. 升级

当前实现是**覆盖式升级**：

```powershell
powershell -ExecutionPolicy Bypass -File installer\Uninstall.ps1   # 保留用户数据
powershell -ExecutionPolicy Bypass -File installer\Install.ps1 -Force
```

设计上已为增量升级留好条件：

- 版本号唯一来源是根 `package.json`，`VERSION` 文件与 `manifest.xml` 由打包脚本统一写入；
- `install.json` 记录本次安装的文件清单与证书指纹，可用于差异比对；
- `BUILD-INFO.json` + `SHA256SUMS.txt` 让"这个包是不是我构建的那个"可核对。

**未做**（见第 7 节）：增量补丁、就地回滚到上一版本、更新签名校验。

## 6. 干净 VM 验证清单

> 这是**待人工执行**的清单。本机是受管环境，未做真机安装验证；
> 下列每一项都必须在干净的 Windows VM（无 Node、无 .NET SDK、无 Python）上手动跑一遍。

### 6.1 准备

- [ ] 全新 Windows 10/11 VM，快照留底
- [ ] 安装 Word 2016+（Microsoft 365 亦可）
- [ ] 确认**未**安装 Node、.NET SDK、Python
- [ ] 把 `dist-package-<版本>.zip` 与 `SHA256SUMS.txt` 拷进 VM
- [ ] 核对校验和：`Get-FileHash -Algorithm SHA256` 与清单一致

### 6.2 安装

- [ ] `Install.ps1 -WhatIf` 输出全部 9 个阶段，无红色失败项
- [ ] `Install.ps1 -Trust` 真实执行，退出码 0
- [ ] 证书出现在 `Cert:\CurrentUser\My` 与 `Cert:\CurrentUser\Root`
- [ ] `%LOCALAPPDATA%\WordAgent\app` 下六个子目录齐全
- [ ] `HKCU\SOFTWARE\Microsoft\Office\16.0\WEF\Developer` 有本产品 Id
- [ ] 开始菜单出现 "Word Agent"
- [ ] `install.json` 里 `certTrusted` 为 `true`

### 6.3 使用

- [ ] 启动 Word，功能区出现 "Word Agent" 组与两个按钮
- [ ] 点击"打开 Word Agent"，任务窗格加载（**无证书告警**；来源为 `https://localhost:3443` 或安装时指定的 `-AddinPort`）
- [ ] `https://127.0.0.1:3443/healthz` 返回 200；任务窗格聊天经同源代理 `/__gw` 到达 Gateway（不再因 https→http 混合内容被拦）
- [ ] 点击"诊断"，诊断页能跑出能力矩阵（注意：受限会话/无可见 Word 会话时 `doc.fingerprintCrossCheck` 可能 unavailable，见 `docs/engineering/TESTING.md`）
- [ ] 任务管理器里 `WordAgentHost.exe`、`WordBridge.exe`、`wordagent-pdf-analyzer.exe`、`gateway.exe` 与加载项 node 服务在运行
- [ ] `%LOCALAPPDATA%\WordAgent\logs` 有日志且**不含文档正文**
- [ ] 关闭 Word 后重新打开，任务窗格仍可用（服务由 Host 托管，不需要手动启动）

### 6.4 卸载

- [ ] `Uninstall.ps1 -WhatIf` 列出全部动作
- [ ] `Uninstall.ps1` 退出码 0，最后打印"卸载完成（已验证无残留）"
- [ ] 注册表 `WEF\Developer` 无本产品值；`Run` 无 `WordAgentHost`
- [ ] 程序目录已删除；用户数据（会话/设置）**仍在**
- [ ] 无残留进程（含 `gateway.exe`、`wordagent-pdf-analyzer.exe`、`node ... serve-addin.mjs`）
- [ ] `https://127.0.0.1:3443/healthz` 不再响应（无残留加载项服务）
- [ ] 再跑一次 `Uninstall.ps1`：幂等，不报错
- [ ] `Uninstall.ps1 -PurgeData -RemoveCert` 后数据目录与证书也消失

### 6.5 升级与回滚

- [ ] 装 0.1.0 → 覆盖装 0.2.0，用户数据保留
- [ ] 安装过程中强杀进程 → 再跑 `Install.ps1 -Rollback -WhatIf` 能看到待撤销条目
- [ ] 故意让某步失败（例如临时占用目标目录）→ 自动回滚，系统回到安装前状态

## 7. 已知未完成项

| 项 | 状态 | 原因 |
|---|---|---|
| 真机安装/卸载验证（含 M4 托管链路） | ❌ 未做 | 本机受管环境，写注册表与导入受信任根无法自动化验证；release-chain-m4 **未实际运行 `Install.ps1` / `Uninstall.ps1`**（只跑了定向构建/测试），M4 改动的 Host 健康探测、加载项服务/反向代理与卸载进程清理需在干净 VM 与真实桌面 Word 复验 |
| MSI 安装包 | ❌ 未做 | 需要 WiX 工具链与代码签名证书；当前用 PowerShell 脚本替代，结构可映射 |
| 代码签名（exe/ps1/zip） | ❌ 未做 | 无代码签名证书；`SHA256SUMS.txt` 只能防传输损坏，不能防篡改 |
| 增量升级与就地回滚 | ❌ 未做 | 当前是覆盖式升级 + 卸载后重装 |
| 托盘 UI | ❌ 未做 | `services/host --tray` 仍只是"抑制逐行状态输出"的控制台模式 |
| 自动更新 | ❌ 未做 | 需要更新通道与签名校验，依赖签名证书 |

## 8. 故障排查

| 现象 | 原因 | 处理 |
|---|---|---|
| `无法加载文件 ...pnpm.ps1，因为在此系统上禁止运行脚本` | PowerShell 执行策略禁止运行 `.ps1` | 脚本内部已改用 `cmd /c pnpm`；手工执行时用 `pnpm.cmd` |
| 安装报"前置检查未通过：Bridge 安装源缺失" | 未先构建 `.NET` 服务 | 先跑 `Build-Package.ps1`，或 `dotnet publish services/word-bridge` |
| 任务窗格空白 / 证书告警 | 证书未导入受信任根 | 重跑 `Install.ps1 -Trust`（会弹安全确认，点"是"） |
| `dotnet publish` 报 `UnauthorizedAccessException` | 未设置 `DOTNET_CLI_HOME`/`TEMP` | `Build-Package.ps1` 已内置；手工调用请用 `tools/dev/Invoke-Dotnet.ps1` |
| 中文乱码 / "字符串缺少终止符" | `.ps1` 缺 UTF-8 BOM | 用 `[System.IO.File]::WriteAllText(..., New-Object System.Text.UTF8Encoding($true))` 重写 |
| 卸载后仍有残留进程 | 进程被其他会话占用 | 关掉 Word 后重跑 `Uninstall.ps1` |
