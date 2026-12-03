# 如何使用

> 操作手册。设计说明见 [PHASE-PLAN.md](PHASE-PLAN.md)，环境约束见 [ENVIRONMENT.md](ENVIRONMENT.md)。
> 所有命令在仓库根目录执行：`cd D:\AI-Projects\office-js-api`

---

## 现在能做到什么

**它已经是一个 ChatGPT for Word 式的插件**：在 Word 右侧边栏里对话，AI 能读你的文档、
定位段落、并**真的改文档**（改格式、设上标、调分页、删段落），改完读回验证。

| 能力 | 状态 |
|---|---|
| 侧栏流式对话 | ✅ |
| 读文档 / 搜索 / 大纲 / 选区 / 页码 / 表格 / 版面 | ✅ 28 个工具 |
| **改文档**（格式、引用上标、分页、样式、表格行、删除） | ✅ 经计划确认后执行 |
| **引用上标只改 `[1]` 本身，不动整段正文** | ✅ 子范围定位（Range.search） |
| **样式名本地化**（「Heading 1」↔「标题 1」自动解析） | ✅ 匹配不到会列出可用样式，绝不模糊匹配 |
| **中文排版单位**（1.5 倍行距、首行缩进 2 字符、左/右缩进 2 字符） | ✅ 用 `lineSpacingMultiple` / `firstLineIndentChars` / `leftIndentChars` |
| 计划卡片（改什么、几处、风险、批准/拒绝/执行结果） | ✅ |
| **撤销/重做整份计划**（WordApiDesktop 1.4） | ✅ 不可用时按钮禁用并说明原因 |
| **自主模式的任务授权**（30 分钟 / 工具白名单 / 风险上限 / 操作预算） | ✅ 换文档或切模式即失效 |
| 工具调用轨迹（每步耗时与结果） | ✅ 每轮自动清空 |
| 文档地图（点击节点跳到该段落） | ✅ |
| 诊断页（能力矩阵、性能基线、报告导出） | ✅ 实测结论会写回能力矩阵 |
| 精确分页 / 公式 / 原生 PDF 导出（COM） | ⚠️ 代码就绪，需普通桌面会话 |

---

## 一、首次准备（只做一次）

```powershell
cd D:\AI-Projects\office-js-api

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
> 温度、maxTokens、默认模式、Gateway token、快照、Bridge、PDF 全部收在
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

### 三种模式

| 模式 | 能做什么 |
|---|---|
| **问答** | 只读。总结、解释、查内容 |
| **编辑** | 可以提议修改，但会先给你一张计划卡片，**你批准后才执行** |
| **自主** | 授权范围内直接执行，高风险操作仍需确认 |

**自主模式怎么"授权"**：第一次拦下写操作时，计划卡片上会多一个
「授权本任务（后续不再逐条确认）」按钮。点它才生效，而且授权是有边界的：

- **30 分钟**后自动失效；
- 只对**中低风险**工具生效——删除（`delete_range`）永远单独确认；
- 最多 50 次写操作；
- **换文档**或**切回其它模式**立即失效。

所以「自主」不是"一路放行"，而是"这一段活我不再逐个点确认"。

### 典型对话

> 「总结这份文档的结构」

AI 会调用 `get_outline` / `read_paragraphs`，直接把结果答给你。

> 「把第三章所有小标题改成加粗」

1. AI 先 `search_text` 定位，再调 `format_text`
2. 弹出**计划卡片**：改 5 处、风险低、列出每个操作
3. 你点**批准** → 真的改文档 → 每个操作读回验证 → 报告"已执行 5 个操作并读回验证"

> 「把正文的 [1] [2] 引用设成上标，参考文献区不要动」

AI 先 `scan_citations` 确认范围，再调 `set_superscript`。
**只把 `[1]` 这个标记本身变上标，句子里其它字不动**——用 `Range.search`
定位到子范围，而不是把整段设成上标。参考文献区会被排除。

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

- 17 项要求集（WordApi 1.1–1.9 / Desktop 1.1–1.5 / HiddenDocument）
- 6 项实测能力（Range.pages、Word.Page、Window、Document.undo…）
- 性能基线（首屏、读取 100 段、页面集合加载）
- `getFileAsync(Pdf)` 与 `getFileAsync(Compressed)`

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
| Token | `%LOCALAPPDATA%\WordAgent\pdf-analyzer.token` 的内容 |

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

$env:WORDAGENT_STATE_DIR = "$env:LOCALAPPDATA\WordAgent"
$env:DOTNET_ROOT = "D:\AI-Projects\office-js-api\.tools\dotnet"
.\services\word-bridge\bin\Debug\net10.0\WordBridge.exe
```

把 `bridge.port` / `bridge.token` 填进设置的 Word Bridge 区域。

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

---

## 九、卸载

```powershell
powershell -ExecutionPolicy Bypass -File tools/dev/Uninstall-Addin.ps1   # 只移除侧载
powershell -ExecutionPolicy Bypass -File installer/Uninstall.ps1        # 完整卸载
```