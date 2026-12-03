# 构建与运行环境要求

> 本文记录**本机实测**发现的环境约束。这些不是代码问题，但不写下来会让下一个人浪费同样的时间。

## 1. .NET SDK 装在仓库内

系统未安装 .NET SDK，仓库自带一份：

```
D:\AI-Projects\office-js-api\.tools\dotnet\dotnet.exe   (SDK 10.0.404, runtime 10.0.15)
```

`.tools/` 已在 `.gitignore` 中排除。

## 2. 构建 .NET 项目必须设置三个环境变量

本机 `%USERPROFILE%\.dotnet` 与 `%TEMP%` 对构建进程不可写，会导致：

| 现象 | 原因 |
|---|---|
| `UnauthorizedAccessException: ...10.0.404.toolpath.sentinel is denied` | dotnet 首次运行哨兵文件写不进去 |
| `UnauthorizedAccessException: ...CreateTempSubdirectory` | MSBuild 需要可写的 TEMP |

**解决**（PowerShell）：

```powershell
$env:DOTNET_CLI_HOME = 'D:\AI-Projects\office-js-api\.tools\dotnet-home'
$env:TEMP  = 'D:\AI-Projects\office-js-api\.tools\tmp\msbuild-temp'
$env:TMP   = $env:TEMP
& 'D:\AI-Projects\office-js-api\.tools\dotnet\dotnet.exe' build
```

**运行**已编译的服务还需要 `DOTNET_ROOT`，否则会报 "You must install or update .NET"：

```powershell
$env:DOTNET_ROOT = 'D:\AI-Projects\office-js-api\.tools\dotnet'
$env:PATH = "$env:DOTNET_ROOT;$env:PATH"
```

`tools/dev/Invoke-Dotnet.ps1` 已封装上述变量。

## 3. 状态目录回退

`%LOCALAPPDATA%\WordAgent` 在本机受管环境下对 .NET 子进程**不可写**
（`Access to the path '.write-probe' is denied`），但同目录对 PowerShell 可写。

服务的行为是**探测后回退**，并如实暴露：

- Word Bridge → `%TEMP%\WordAgent`，通过 `/health` 的 `stateDirectory` 与 `stateDirectoryFallback` 字段说明；
- PDF Analyzer → 同上。

回退不是静默的：启动日志与 `/health` 都会写明"首选目录不可用 + 具体异常 + 实际目录"。
如需强制指定，设置 `WORDAGENT_STATE_DIR`。

## 4. PowerShell 脚本编码

系统只有 Windows PowerShell 5.1（无 pwsh）。5.1 会把**无 BOM 的 UTF-8** 按 ANSI 解码，
中文字符串会变成乱码并导致语法错误（"字符串缺少终止符"）。

**所有 `.ps1` 必须带 UTF-8 BOM。** `tools/dev/*.ps1` 均已遵守。

另外 5.1 不支持反引号续行符在部分上下文中的用法，脚本内统一用括号分组与参数换行。

## 5. 开发证书

`certs/localhost.pfx`（口令 `word-agent-dev`）。

**为什么不导出 PEM 私钥**：PowerShell 5.1 的 `RSACng` 既没有 `ExportPkcs8PrivateKey`
也没有 `ExportRSAPrivateKey`，无法从证书对象取出私钥。Node 的 `tls` 原生支持 PKCS#12，
因此 Vite 直接加载 `{ pfx, passphrase }`。

**受信任根默认不自动导入**：导入 `Cert:\CurrentUser\Root` 会触发 Windows 安全确认弹窗，
在无人值守环境下会永久阻塞。需要时显式运行：

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/New-DevCert.ps1 -Trust
```

## 6. Word COM 的实测结论

| 事实 | 说明 |
|---|---|
| .NET 10 MSBuild **不支持** `ResolveComReference`（MSB4803） | 不能用 `<COMReference>` 生成 interop，必须后期绑定 |
| 从独立 .NET 进程枚举 ROT 可能返回空 | Word 未运行、或未在该会话注册；此时 `/sessions` 返回 `[]` 是**正确行为** |
| COM 激活可能以 `CO_E_SERVER_EXEC_FAILURE (0x80080005)` 失败 | 服务如实返回 `WordBusy`/`Internal`，绝不伪造成功 |

因此 `/sessions`、`/doc/measure` 等 COM 端点的"待验证"状态来自**环境**而非代码缺陷。
真机验证方法：先手动打开 Word 并打开测试文档，再调用 `/sessions`。

## 7. Python

本机有两个解释器：

| 路径 | 版本 | 已装 |
|---|---|---|
| `D:\miniforge3\python.exe` | 3.14.10 | pymupdf 2.1、pillow（**无 python-docx**） |
| `C:\Users\<user>\AppData\Local\Programs\Python\Python313\python.exe` | 3.13 | python-docx 1.2.0、lxml 6.1.3、pymupdf 1.28.2 |

- **PDF Analyzer** 用 `D:\miniforge3\python.exe`（有 pymupdf）；
- **fixture 生成器** 用 Python313（有 python-docx）。
## 8. `tools/dev/Invoke-Dotnet.ps1` 的参数陷阱

包装脚本用 `[Parameter(ValueFromRemainingArguments = $true)]` 透传参数，因此**会**受到
PowerShell 公共参数（common parameters）的干扰：

| 你想传给 dotnet | 实际发生 |
|---|---|
| `-v q` | PowerShell 把 `-v` 当成 `-Verbose` 别名吃掉，`q` 作为裸参数漏给 MSBuild → `MSB1008 只能指定一个项目` |
| `-Verbose` | 同上 |
| `--verbosity quiet` | ✅ 正确透传（长选项不冲突） |

**结论**：调用包装脚本时用长选项，例如：

```powershell
# 正确
tools/dev/Invoke-Dotnet.ps1 build services/host/WordAgentHost.csproj --nologo --verbosity quiet

# 会失败（-v 被 PowerShell 拦截）
tools/dev/Invoke-Dotnet.ps1 build services/host/WordAgentHost.csproj --nologo -v q
```

这与 dotnet 无关，是 PowerShell 参数绑定的固有行为；同理 `-e`/`-o`/`-w` 等单字母选项也要写成长形式。

## 9. WordAgentHost 的布局解析

`ServiceCatalog` 同时支持两种布局，按以下顺序查找（每步都可用环境变量覆盖）：

| 顺序 | 布局 | 路径 |
|---|---|---|
| 1 | 显式覆盖 | `WORDAGENT_BRIDGE_EXE` / `WORDAGENT_GATEWAY_EXE` / `WORDAGENT_PDF_ANALYZER_EXE` / `WORDAGENT_APP_DIR` |
| 2 | 安装后 | `<AppDir>\bridge\WordBridge.exe`、`<AppDir>\gateway\gateway.exe`、`<AppDir>\pdf-analyzer\wordagent-pdf-analyzer.exe` |
| 3 | 开发 | `<RepoRoot>\services\*\bin\Debug\net10.0\*.exe` |
| 4 | PATH | 仅 gateway 这类可能全局安装的组件 |

`AppDir` 默认取 Host 可执行文件所在目录的父级（Host 装在 `app\host\`）。
找不到服务时 Host 会打印**每个组件的全部候选路径**，而不是静默跳过——
"Host 起来了但什么都不管"是最难排查的失败模式。
