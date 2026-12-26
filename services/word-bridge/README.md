# Word Bridge（.NET 10 LTS）

Word COM 专属能力的本地 Web 服务。只处理 COM 能做而 Office.js 做不到的事：
精确分页坐标、原生公式枚举、PDF 导出、SaveCopyAs 快照、分组撤销。

对应计划章节：`4.9`（Word Bridge 与文档身份绑定）、Phase 0 任务 4、Phase 4 任务 1。

## 1. 运行

```powershell
# 在仓库根目录执行：构建（使用仓库内置 .NET 10 SDK，自动设置 DOTNET_ROOT/TEMP 等）
powershell -ExecutionPolicy Bypass -File tools/dev/Invoke-Dotnet.ps1 build services/word-bridge/WordBridge.csproj

# 运行（默认端口 0 = 随机端口，实际端口写入 bridge.port；开发代理 /__bridge 惯例用 5181）
$env:DOTNET_ROOT = Join-Path (Get-Location) '.tools\dotnet'
.\services\word-bridge\bin\Debug\net10.0\WordBridge.exe --Bridge:Port 5181
```

> **必须设置 `DOTNET_ROOT`**：本机 .NET 10 装在仓库内 `.tools\dotnet`，
> 不在默认的 `C:\Program Files\dotnet`，否则 apphost 会报
> "You must install or update .NET to run this application"。
> 系统已安装 .NET 10 时可省略 `DOTNET_ROOT`；`tools/dev/Invoke-Dotnet.ps1` 与 `Test-Services.ps1` 会自动设置。

启动后写入：

| 文件 | 内容 |
|---|---|
| `%LOCALAPPDATA%\WordAgent\bridge.port` | 实际监听端口 |
| `%LOCALAPPDATA%\WordAgent\bridge.token` | 鉴权 token（ACL 收紧到当前用户） |
| `%LOCALAPPDATA%\WordAgent\tmp\` | PDF 导出与 docx 快照的**唯一**允许目录 |
| `%LOCALAPPDATA%\WordAgent\logs\word-bridge.jsonl` | 结构化审计日志 |

仅监听 `127.0.0.1`。

### 状态目录回退（重要）

若 `%LOCALAPPDATA%\WordAgent` 不可写（受限令牌、沙箱、企业策略），服务会依次回退：

1. `%WORDAGENT_STATE_DIR%`（若设置）
2. `%TEMP%\WordAgent\`

回退时 **不会假装成功**：`/health` 返回 `stateDirectory`（实际目录）、
`stateDirectoryFallback`（原因）、`stateFileError`（端口文件写入错误），启动日志同时输出 WARN。

## 2. 鉴权

除 `GET /health` 外所有请求必须带：

| 头 | 说明 |
|---|---|
| `X-WAI-Token` | 与 `bridge.token` 一致（`CryptographicOperations.FixedTimeEquals` 常量时间比较） |
| `X-WAI-Timestamp` | Unix 毫秒，偏差 > 60s 拒绝 |
| `X-WAI-Nonce` | 5 分钟内不得重复（按时间窗口淘汰，非按条目数） |
| `Origin` | `https://localhost:*` / `http://localhost:*` / `https://127.0.0.1:*` / `http://127.0.0.1:*` |

```powershell
$port  = Get-Content "$env:LOCALAPPDATA\WordAgent\bridge.port"
$token = Get-Content "$env:LOCALAPPDATA\WordAgent\bridge.token"
$h = @{
  'X-WAI-Token'     = $token
  'X-WAI-Timestamp' = "$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds())"
  'X-WAI-Nonce'     = [guid]::NewGuid().ToString('N')
  'Origin'          = 'https://localhost:3000'
}
Invoke-RestMethod -Uri "http://127.0.0.1:$port/health"
Invoke-RestMethod -Uri "http://127.0.0.1:$port/sessions" -Headers $h
```

## 3. 接口

| 方法 | 路径 | 说明 |
|---|---|---|
| GET | `/health` | 无需鉴权；返回 `BridgeHealth` + 诊断字段 |
| GET | `/sessions` | ROT 枚举所有 Word 实例与文档 → `BridgeSessionInfo[]` |
| POST | `/sessions/bind` | 按 path / fingerprint / user-confirmed 绑定；多候选 409 |
| POST | `/doc/measure` | Range.Information 页码与坐标；不可见 → `NotVisible` |
| POST | `/doc/format` | PageBreakBefore / AllowBreakAcrossPages，支持 `dryRun` |
| POST | `/doc/export-pdf` | ExportAsFixedFormat，路径强制在临时目录内 |
| POST | `/doc/omath` | 枚举 `Range.OMaths` |
| POST | `/doc/save-copy` | SaveCopyAs + 真实前后对比 |
| POST | `/doc/undo-record` | UndoRecord.StartCustomRecord / EndCustomRecord |

所有字段 camelCase，与 `packages/protocol/src/events.ts` 逐字一致（有 9 个契约测试守住）。

### 关键语义

**段落索引是 1-based**：`/doc/measure` 的 `paragraphIndexes`、`/doc/format` 的 `paragraphFormat[].paragraphIndex`、
以及 `/doc/omath` 返回的 `paragraphIndex` 均为 Word `Paragraphs.Item(index)` 的 **1-based** 索引（`1..Count`）。
任务窗格锚点 `p_N` 是 **0-based**；addin 客户端在调用 `/doc/format`、`/doc/measure` 时 `+1`，
读回 measure / omath 结果时 `-1`。外部调用方若把 0-based 索引直接传给 Bridge，会测量/改到错误的段落。

**COM 超时**（`504`）：

```json
{ "code": "ComTimeout",
  "message": "COM 调用在客户端等待上限内未返回。这不代表操作失败…",
  "requiresReconcile": true }
```

超时**只代表客户端放弃等待**，工作项仍在 STA 线程上继续执行（有测试
`StaQueueTests.TimeoutThrowsStaTimeoutButWorkContinues` 守住）。调用方必须进入 Unknown 协调，
**禁止自动重试**（计划 4.7.3）。

**不可见范围**（`/doc/measure`）：绝不返回 `pageNumber: -1`，而是：

```json
{ "paragraphIndex": 12, "visible": false,
  "error": { "code": "NotVisible", "message": "Range.Information 返回 -1（page=-1, …）" } }
```

**多候选绑定**（`/sessions/bind`）：匹配到 >1 个文档时返回 `409 AmbiguousDocument` +
`detail.candidates`，**绝不写入**（计划 4.9.4）。

**幂等**：写命令带 `operationKey`，服务端缓存成功结果并直接返回（`OperationStore`，TTL 30 分钟）。
失败结果不缓存——调用方需要能重试一次失败的操作。

## 4. 工程约束

### 4.1 所有 COM 调用在单一 STA 线程上串行

`Com/StaTaskQueue.cs`：专用 STA 线程 + 阻塞队列。HTTP 线程只排队与等待。
原因：Word COM 对象有线程亲和性，在线程池（MTA）线程直接调用会得到
`RPC_E_WRONG_THREAD` 或静默挂起。

有测试守住：`WorkRunsOnStaThread`、`AllWorkItemsShareOneThread`、`WorkIsSerializedNotParallel`。

### 4.2 后期绑定（IDispatch），不用 Interop 程序集

`Com/ComBridge.cs` 用 `Type.GetTypeFromProgID` + `InvokeMember` 访问 Word。
**白名单只允许 `Word.Application`**，杜绝"任意 ProgID"攻击面（计划 9.3）。

### 4.3 命令白名单

`Com/Commands/*.cs` 每个命令在编译期固定它访问的 Word 成员，
外部只能选择命令与参数，无法让 Bridge 调用任意 COM 方法。

## 5. COM 兼容性实测结论（2026-12-02，Windows 11 + Word 16.0.20326.20318）

这一节是**真实测试结果**，不是推测。先分清两条路线：

- **PowerShell 宿主内的后期绑定**（2026-12-02）：`docs/phase-0-report.md` 记录了 10 项探针中 8 项可用、1 项跨 fixture 复测可用、1 项待验证——
  `Range.Information`、`ParagraphFormat.PageBreakBefore`、`TableRow.AllowBreakAcrossPages`、`Range.OMaths`、
  `UndoRecord.StartCustomRecord`、隐藏书签、`PageSetup`、`ExportAsFixedFormat` 等均拿到过真实 Word 的实测值。
- **下表是经独立 .NET 进程 `WordBridge.exe` 的验证状态**：受限会话中 ROT 枚举为空、无法稳定创建 Word 实例，
  因此多数端点仍为 ⏳ 待验证；PowerShell 宿主的结论**不能**直接当作 Bridge 进程已验证。

2026-12-26 的真实 Word 任务窗格会话中，Bridge 的 `/sessions` 仍因 ROT 枚举为空而返回 `[]`，`doc.fingerprintCrossCheck` 为 unavailable。

| 项 | 结论 | 证据 / 原因 |
|---|---|---|
| .NET 10 `<COMReference>`（tlbimp） | ❌ **不可用** | `error MSB4803: .NET Core 版本的 MSBuild 不支持 ResolveComReference` |
| NuGet `Microsoft.Office.Interop.Word` 15.0.4797.1004 | ⚠️ 可编译，**运行时不可用** | 编译通过，运行抛 `FileNotFoundException: Could not load assembly 'office, Version=15.0.0.0'`；GAC 中存在该程序集但 .NET 10 不按 GAC 探测 |
| 后期绑定 `Type.GetTypeFromProgID("Word.Application")` | ✅ **可用** | 返回 `System.__ComObject`，`Version`/`Build`/`Documents.Count` 均可读取（PowerShell 宿主内验证） |
| 后期绑定**从独立 .NET 进程**创建 Word 实例 | ⚠️ **受限环境下失败** | 本仓库的 agent 沙箱中返回 `CO_E_SERVER_EXEC_FAILURE (0x80080005)`；Word 进程被拉起但弹模态框 "Word 无法创建工作文件，请检查临时环境变量"。**普通桌面会话下未复现**，属环境限制而非代码缺陷 |
| ROT 枚举（`GetRunningObjectTable` + `IEnumMoniker`） | ⚠️ **待验证** | 实现已完成（`DocumentResolver`），但在本机从独立 .NET 进程枚举返回 `TOTAL=0`，即使 Word 正在运行。同一台机器上 PowerShell 宿主内 `Marshal.GetActiveObject` 可以拿到实例 → 判断为沙箱/会话隔离所致 |
| `/sessions` 返回空数组 | ✅ **正确行为** | Word 未运行或 ROT 不可见时返回 `[]` + `degradedReason`，**不伪造**文档列表 |
| `Range.Information`（wdActiveEndPageNumber / wdVerticalPositionRelativeToPage） | ⏳ **待验证** | 代码已实现（`MeasureCommand`），需真实 Word 文档验证；不可见范围返回 -1 的处理已实现并有契约测试 |
| `ParagraphFormat.PageBreakBefore` | ⏳ **待验证** | 代码已实现（`FormatCommand`） |
| `Row.AllowBreakAcrossPages` | ⏳ **待验证** | 代码已实现，写入 `-1/0`（VARIANT_TRUE/FALSE） |
| `ExportAsFixedFormat` | ⏳ **待验证** | 代码已实现，15 个可选参数按 Word 类型库顺序传入 |
| `Range.OMaths` | ⏳ **待验证** | 代码已实现，按段落扫描（Document 级 OMaths 在大文档上会卡 UI） |
| `SaveCopyAs` 无副作用 | ⏳ **待验证** | 代码已实现，**真实读回** FullName/Name/Saved 前后对比并返回，未写死 true |
| `UndoRecord.StartCustomRecord` | ⏳ **待验证** | 代码已实现，Word 拒绝时返回 `started:false` 而非报错 |

### 降级方案

若上述 COM 能力在目标环境全部不可用（例如 Word 未安装、企业禁用 COM 加载项）：

1. **Office.js 基础编辑不受影响**——这正是计划 3.3 要求的两级身份解耦：
   COM 工具从工具列表移除，UI 显示"COM 增强未启用"。
2. `/health` 始终返回 `ok:true` + `degradedReason`，让加载项能区分
   "Bridge 挂了"与"Bridge 活着但 COM 不可用"。
3. 精确分页坐标可用 PDF 兜底（先 `/doc/export-pdf` 再交给 pdf-analyzer）。
4. 若 .NET 10 + COM 在目标机彻底不可行，计划第 12 章已给出备选：改用 .NET Framework 4.8 进程承载 COM。

## 6. 测试

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1
```

**截至 M3（2026-12-26）为 84 个用例通过**（C# word-bridge 套件；M4 为 host 新增测试后数量以脚本输出为准），覆盖：

- 鉴权：token / Origin 白名单 / 时间戳偏差（过去与未来）/ 非数字时间戳 / 缺 nonce / nonce 重放 / nonce 过期复用；
- JSON 契约：camelCase 字段名、`BindMethod` 序列化值、`requiresReconcile` 只在超时出现、
  `pageNumber` 在不可见时**不出现**、`documentPathUnchanged` 如实反映比较结果；
- 幂等：命中/未命中/空 key/过期淘汰；
- 文本规范化、规范文本哈希与 `doc-fp-v1` 文档指纹（含共享向量三组逐条对拍与已知 `sha256("abc")`）；
- 路径守卫：导出目录内/外、父目录穿越、扩展名、唯一性；
- STA 队列：线程亲和性、串行性、异常传播、**超时后工作项继续执行**。

不 mock COM：涉及 COM 的路径由"待验证"标注，单元测试只测纯逻辑（这是计划第 2 章第 7 条的要求）。

## 7. 已知限制

1. **ROT 枚举在受限会话中不可靠**（见第 5 节），此时 `/sessions` 返回空数组而非报错。
2. **不缓存 Document COM 对象**：每次请求重新从 ROT 解析，避免 Word 关闭文档后留下悬挂引用；
   代价是每次调用都要重新枚举，多文档场景下有额外开销。
3. **`/doc/undo-record` 目前只演示开启/关闭**，未把整批写操作包进同一个事务；
   真实事务接入在 Phase 4（`FormatCommand` 的调用方应使用 `UndoRecordScope`）。
4. **`/doc/omath` 限制**：最多扫描 5000 段 / 500 个公式，超出返回 `truncated:true`。
5. **指纹算法**采用跨端规范 `doc-fp-v1`（见 `docs/engineering/FINGERPRINT-CONTRACT.md`）：
   段落数 + 首段文本哈希 + 末段文本哈希，**不含样式集合**（仅样式变化是已知盲区）。
   C# 与 TS 共用固定向量 `packages/protocol/vectors/doc-fp-v1.json` 并逐条断言，
   但**尚未完成真机跨端对拍**：2026-12-26 真实 Word 会话中 Bridge ROT 枚举为空（`/sessions` 返回 `[]`），
   诊断页的 `doc.fingerprintCrossCheck` 如实为 unavailable。需在普通桌面会话中复测。
6. **审计日志不记录正文**，只记录 documentId / command / operationKey / 耗时 / 错误码 / STA 线程 ID。
7. 端口文件写失败不会让服务退出（加载项仍可用已知端口访问），但会在 `/health` 的
   `stateFileError` 与日志中暴露。
