# 如何使用

> 操作手册。设计说明见 [PHASE-PLAN.md](PHASE-PLAN.md)，环境约束见 [ENVIRONMENT.md](ENVIRONMENT.md)。
 > 所有命令在仓库根目录执行（下文路径均相对仓库根目录；仓库可克隆在任意位置）。

---

## 现在能做到什么

**它已经是一个 ChatGPT for Word 式的插件**：在 Word 右侧边栏里对话，AI 能读你的文档、
定位段落、并**真的改文档**（改格式、设上标、调分页、删段落），改完读回验证。

| 能力 | 状态 |
|---|---|
| 侧栏流式对话 | ✅ |
| 读文档 / 搜索 / 大纲 / 选区 / 页码 / 表格 / 版面 | ✅ 28 个工具 |
| 改文档（格式、引用上标、选区润色、分页、样式、表格行、删除） | 在对话中生成预览，批准后执行 |
| **引用上标只改 `[1]` 本身，不动整段正文** | ✅ 子范围定位（Range.search） |
| **样式名本地化**（「Heading 1」↔「标题 1」自动解析） | ✅ 匹配不到会列出可用样式，绝不模糊匹配 |
| **中文排版单位**（1.5 倍行距、首行缩进 2 字符、左/右缩进 2 字符） | ✅ 用 `lineSpacingMultiple` / `firstLineIndentChars` / `leftIndentChars` |
| 计划卡片（改什么、几处、风险、批准/拒绝/执行结果） | ✅ |
| **撤销/重做整份计划**（WordApiDesktop 1.4） | ✅ 不可用时按钮禁用并说明原因 |
| 工具调用轨迹（每步耗时与结果） | ✅ 每轮自动清空 |
| 文档地图（点击节点跳到该段落） | ✅ |
| 诊断页（能力矩阵、性能基线、报告导出） | ✅ 实测结论会写回能力矩阵 |
| 精确分页 / 公式 / 原生 PDF 导出（COM） | ⚠️ 代码就绪，需普通桌面会话 |

---

## 一、首次准备（只做一次）

 前置条件：Windows 10/11 + Microsoft 365 Word 桌面版、Node.js 24、pnpm（版本见 `package.json` 的 `packageManager`）。
 只有用到 PDF Analyzer 时才需要 Python 3.11+ 与 PyMuPDF；只有手动源码运行或测试 .NET 服务时才需要 .NET 10 SDK
（优先仓库内 `.tools/dotnet`，否则系统 `dotnet`；详见 [ENVIRONMENT.md](ENVIRONMENT.md)）。

```powershell
pnpm install                 # 装依赖
pnpm build:packages          # 构建共享包（addin 依赖它们）

# 生成开发证书，并让 Word 信任它（会弹一次安全确认，选"是"）
powershell -ExecutionPolicy Bypass -File tools/dev/New-DevCert.ps1 -Trust
```

> `-Trust` 这步不能省：Word 任务窗格只加载 https，自签名证书不导入受信任根会显示空白页。

---

## 二、启动（每次用）

开两个终端：

```powershell
# 终端 A
pnpm dev:gateway     # → http://127.0.0.1:5178

# 终端 B
pnpm dev:addin       # → https://localhost:3000
```

或一条命令：`powershell -ExecutionPolicy Bypass -File tools/dev/Start-Dev.ps1`

---

## 三、装进 Word

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/Install-Addin.ps1
```

然后：

1. **彻底退出 Word**（任务管理器确认 WINWORD 进程没了），重开
2. 打开任意文档
3. 功能区 **开始** → **Word Agent** → **打开 Word Agent**
4. 右侧出现边栏

> 找不到按钮：插入 → 我的加载项 → 开发者加载项 → 选 Word Agent。

---

## 四、配置模型

### 4.1 取 Gateway Token

最省事的方式（会打印令牌并**复制到剪贴板**）：

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/Start-Dev.ps1 -ShowToken
```

手工方式：

```powershell
Get-Content "$env:LOCALAPPDATA\WordAgent\gateway.token"
 # 状态目录回退时在 %TEMP%\WordAgent 或 WORDAGENT_STATE_DIR 下
```

> 不填这一步会怎样：任务窗格的检查清单会显示「访问令牌 ✕」，
> 聊天请求被 Gateway 拒绝（401）。见 4.3。

### 4.2 注册 Provider（必需，只需一次）

> **本机已经配好了**，直接跳到 4.3 用这些值即可：
>
> | 字段 | 值 |
> |---|---|
> | Provider ID | `sheapi` |
> | 模型 | `deepseek-v4-pro` |
>
> 详见 [MODEL-SETUP.md](MODEL-SETUP.md)。下面是"换一个服务商"时用的通用步骤。

```powershell
$token = (Get-Content "$env:LOCALAPPDATA\WordAgent\gateway.token" -Raw).Trim()

Invoke-RestMethod -Uri 'http://127.0.0.1:5178/v1/providers' -Method POST `
  -Headers @{ 'X-WAI-Token' = $token; 'Content-Type' = 'application/json' } `
  -Body (@{
    id      = 'openai'
    label   = 'OpenAI'
    baseUrl = 'https://api.openai.com/v1'
    model   = 'gpt-4o-mini'
    apiKey  = 'sk-...'
    isLocal = $false
    enabled = $true
    headers = @{}
  } | ConvertTo-Json)
```

本地模型（Ollama）：`baseUrl = 'http://127.0.0.1:11434/v1'`、`isLocal = $true`、不填 `apiKey`。

> ⚠️ **别用 PowerShell 拼含中文的 JSON 请求体**：PowerShell 5.1 会按 GBK 落盘，
> 导致上游返回 `invalid JSON request body`。用 `tools/dev/register-provider.mjs` 更稳。

**建议选支持 Function Calling 的模型**——否则 AI 只能聊天，不能调工具改文档。

### 4.3 在边栏填设置

边栏 → **设置**：

| 字段 | 值 |
|---|---|
| Gateway 地址 | `http://127.0.0.1:5178` |
| **Gateway Token** | 4.1 的值 |
| Provider ID | 4.2 的 `id` |
| 模型 | 4.2 的 `model` |

点保存 → 回**对话**页。

> **不想开命令行？** 设置页顶部就是「**模型**」下拉：
>
> - 已经注册过的模型 → **直接选一个，立刻生效**，不用再点保存；
> - 还没有 → 选「**＋ 添加新的模型…**」，填服务地址、API Key、模型名、服务标识，
>   点「**保存并测试**」。它会替你注册 Provider，并立刻真打一次上游，
>   把「流式 / 工具调用」两项能力显示出来。
>
> 密钥只经过这一次请求发给本机 Gateway，落盘在 `secrets.json`（仅当前用户可读）；
> 任务窗格不存储它，也不会写进对话记录。密钥输入框留空表示**不修改**已保存的密钥。
>
> 温度、maxTokens、Gateway token、快照、Bridge、PDF 全部收在
> 「**高级设置**」和「**本地增强服务**」两个折叠区里，默认收起——它们要么有合理默认值，
> 要么是可选服务，普通使用不需要打开。

---

## 五、实际使用

### 会话历史

对话**自动保存**。关掉任务窗格、关掉 Word，下次打开还在。

边栏 → **历史** 标签页：

| 操作 | 说明 |
|---|---|
| 打开 | 恢复那次对话的完整记录 |
| 重命名 | 默认标题取第一条消息前 30 字，可改成更好认的名字 |
| 删除 | 连同该会话的全部消息一起删 |
| 清除全部 | 一键擦除本机所有对话记录（二次确认，不影响 Word 文档） |

存储用 IndexedDB（不是 localStorage）：localStorage 只有 5MB 且是同步 API，
一段长对话会直接卡住界面。

隐私：历史里**只存对话文本**，不存 API Key、不存 Token、不存文档正文快照。

### 在同一个对话框里发起任务

直接输入要问的问题或要做的修改。问答给出当前文档的原文出处，点出处即可定位。修改先显示预览，点击「批准并执行」后才写入。预览后如果自己改了文档，重新发送指令即可生成新预览。

要润色，在 Word 里选中同一段内的连续正文，再发送「润色这段」。核对原文和改写后确认。改写等待期间保持原选区，换选区后重新发送。

文档结构、带引号的段落查找、正文数字引用上标、一级标题加粗可以直接使用。其他问答和改写需要在设置中选好模型。

### 典型对话

> 「总结这份文档的结构」

插件读取当前目录层级和正文标题。点击对话里列出的原文出处即可跳到对应标题。

> 「把第三章所有小标题改成加粗」

1. AI 先 `search_text` 定位，再调 `format_text`
2. 弹出**计划卡片**：改 5 处、风险低、列出每个操作
3. 你点**批准** → 真的改文档 → 每个操作读回验证 → 报告"已执行 5 个操作并读回验证"

> 「把正文的 [1] [2] 引用设成上标，参考文献区不要动」

插件先扫描正文，在预览中报告引用数量。确认后只设置引用标记的上标，并逐个读回字体属性。参考文献区保留原样。重复执行会报告已经符合的数量。

> 「正文改成 1.5 倍行距，首行缩进 2 字符」

说"1.5 倍""2 字符"时，AI 会分别用 `lineSpacingMultiple: 1.5` 和 `firstLineIndentChars: 2`。

**这两个字段不能混用**：`lineSpacing` 与 `firstLineIndent` 的单位都是**磅**。
说"1.5 倍"却写进 `lineSpacing: 1.5`，得到的是 1.5 磅行距——文字挤成一团；
说"2 字符"却写进 `firstLineIndent: 2`，得到 2 磅缩进——几乎看不出来。
两种情况下工具都会返回成功，只有打开文档用眼睛看才发现不对。工具会在写入前拦住这类误用并提示正确字段。

> 「把所有一级标题设为加粗」

中文版 Word 里没有「Heading 1」只有「标题 1」。工具会按本地化名称解析，
模型传英文名也能命中；真的没有这个样式时，会返回文档里可用的样式列表，
而**不会**猜一个最像的（把「标题 1」错配成「标题 2」是静默改错层级）。

### 出问题会怎样

- **改错了**：计划卡片上有「撤销本次执行」；操作记录里也有撤销/重做。
  两个都不可用时（旧版 Word 没有 `Document.undo`）按钮是灰的并说明原因，改用 Ctrl+Z。
- **AI 找不到目标**：会返回"锚点不存在"，不会瞎改。
- **执行到一半失败**：立即停止并告诉你停在哪一步、前面改了几处。
  失败的这次也会进操作记录——部分成功最需要撤销。
- **想反悔**：计划卡片上有**拒绝**按钮。

---

## 六、诊断页

边栏 → **诊断** → 运行。会探测：

 - 要求集矩阵（WordApi 1.1–1.9 / WordApiDesktop 1.1–1.5 / WordApiHiddenDocument）
 - 实测能力探针（Range.pages、Word.Page、Window、Document.undo…）
- 性能基线（首屏、读取 100 段、页面集合加载）
- `getFileAsync(Pdf)` 与 `getFileAsync(Compressed)`
 - 文档指纹跨端对拍（`doc.fingerprintCrossCheck`）：需要 Bridge `/sessions` 能看到当前 Word 会话；
   受限会话中 .NET Bridge 的 ROT 枚举为空时该探针会如实显示 unavailable（已知限制，不是通过）

想自动收集报告：

```powershell
node tools/phase0/collector.mjs    # 监听 127.0.0.1:5199
```

报告落到 `docs/phase0/`。

> 修改类测试需先勾选"我确认这是独立测试文档"，且只对 `benchmarks/fixtures/` 副本生效。

---

## 六点五、PDF Analyzer（可选，用于留白测量）

"这一页底部为什么空了一大截"——这个问题**只能靠渲染后的页面回答**。
Office.js 读得到段落属性，读不到"这一页实际排到哪"。

```powershell
# 终端 C
powershell -ExecutionPolicy Bypass -File tools/dev/Start-PdfAnalyzer.ps1
```

启动后把地址与 token 填进**设置 → PDF Analyzer**：

| 字段 | 值 |
|---|---|
| 地址 | `http://127.0.0.1:5180`（默认值，已预填） |
 | Token | `%LOCALAPPDATA%\WordAgent\pdf-analyzer.token` 的内容（状态目录回退时在 `%TEMP%\WordAgent` 或 `WORDAGENT_STATE_DIR` 下） |

填完点「重新检测」，状态变绿即可用。之后：

> 「看看第 5 到第 10 页有没有异常留白」

AI 会导出 PDF → 交给服务逐页量几何 → **只把有问题的页**告诉你
（正常页与合理留白会被剔除，否则 30 页的几何数据会直接把上下文烧光）。

分类结果对应不同的修法：

| 分类 | 通常的修法 |
|---|---|
| 段落分页 | `set_paragraph_layout` 调 `pageBreakBefore` / `keepNext` |
| 表格行跨页 | `set_table_row_cant_split` 禁止该行跨页 |
| 浮动对象 | 需要人工确认对象锚点 |
| 分节符 | 需要人工确认（可能是刻意的分节） |
| 样式继承 | 检查段落样式的段前/段后间距 |

---

## 七、COM 增强（可选）

精确页码、公式对象、原生 PDF 导出需要 Word Bridge：

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/Invoke-Dotnet.ps1 build services/word-bridge/WordBridge.csproj

 # 仅当使用仓库内置 SDK 时需要；系统已装 .NET 10 可省略
 $env:DOTNET_ROOT = (Join-Path (Get-Location) '.tools\dotnet')
 # 开发时 Vite 的 /__bridge 代理指向 5181；也可不带参数启动（随机端口写入 bridge.port）
 .\services\word-bridge\bin\Debug\net10.0\WordBridge.exe --Bridge:Port 5181
```

 把 `http://127.0.0.1:<端口>` 与 `bridge.token` 填进设置 → 本地增强服务 → Word Bridge。
 端口取自状态目录的 `bridge.port`（`%LOCALAPPDATA%\WordAgent`，回退时 `%TEMP%\WordAgent` 或 `WORDAGENT_STATE_DIR`）；
 按上面的开发命令启动时就是 5181。

> ⚠️ 本机是受管沙箱，独立 .NET 进程无法激活 Word，`/sessions` 会返回空数组。
> 在普通桌面会话下才能拿到真实数据。

---

## 八、常见问题

| 现象 | 处理 |
|---|---|
| 边栏空白 | 证书没信任 → 跑 `New-DevCert.ps1 -Trust`；或 dev server 没起 |
| 功能区没按钮 | 没彻底重启 Word；重跑 `Install-Addin.ps1` |
| 聊天报 401 | 设置里 Gateway Token 没填 |
| 聊天报 `ProviderNotFound` | 没做 4.2，或 Provider ID 拼错 |
| AI 只会聊天不会改 | 模型不支持 Function Calling；或当前是"问答"模式 |
| 计划卡片批准后没变化 | 看卡片下方的执行结果；失败会写明停在哪一步 |
| `ProviderNotFound` 但已注册 | Gateway 重启后 providers.json 位置变了，检查 `WORDAGENT_STATE_DIR` |
| Gateway 起不来 EPERM | 状态目录不可写 → 设 `WORDAGENT_STATE_DIR` |
 | Word Bridge 显示连不上 / `/sessions` 为空 | dev 时确认用了 `--Bridge:Port 5181` 或设置里填的是 `bridge.port` 的实际端口；受限会话中 ROT 枚举为空是已知限制 |
 | 诊断里 `doc.fingerprintCrossCheck` 显示 unavailable | 同受限会话限制：Bridge `/sessions` 看不到 Word 会话，无法跨端对拍 |

---

## 九、卸载

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/Uninstall-Addin.ps1   # 只移除侧载
powershell -ExecutionPolicy Bypass -File installer/Uninstall.ps1        # 完整卸载
```
