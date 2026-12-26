# PDF / Layout Analyzer（Python + PyMuPDF）

Word 专业文档 AI Agent 的**版面视觉分析**本地服务。只处理磁盘上的 PDF 文件，不接触 Word 对象模型
（见 `development-plan.md` 3.1.1「进程归属」）。

## 1. 运行

```powershell
# 依赖：Python 3.11+ 与 PyMuPDF（本机实测 Python 3.14 + PyMuPDF 2.1；其他机器可用 WORDAGENT_PYTHON 指定解释器）
cd services\pdf-analyzer
& D:\miniforge3\python.exe -m pdf_analyzer --port 0
```

启动后会打印实际端口，并写入两个文件：

| 文件 | 内容 |
|---|---|
| `%LOCALAPPDATA%\WordAgent\pdf-analyzer.port` | 实际监听端口 |
| `%LOCALAPPDATA%\WordAgent\pdf-analyzer.token` | 鉴权 token（ACL 已用 `icacls /inheritance:r` 收紧到当前用户） |

仅监听 `127.0.0.1`，不会绑定外部网卡。

可选参数：

- `--host`（默认 127.0.0.1）
- `--port`（默认 0 = 随机端口）
- `--allow-root <dir>`（可重复，追加允许读取 PDF 的根目录）
- `--token`（覆盖 token，仅测试用）
- `--no-log-file`（日志打到 stderr）

## 2. 鉴权（与 Word Bridge 完全一致）

除 `GET /health` 外，所有请求必须带：

| 头 | 说明 |
|---|---|
| `X-WAI-Token` | 与 `pdf-analyzer.token` 文件内容一致（常量时间比较） |
| `X-WAI-Timestamp` | Unix 毫秒，与服务器时间偏差 > 60s 拒绝 |
| `X-WAI-Nonce` | 随机串，5 分钟内不得重复（进程内缓存，过期自动淘汰） |
| `Origin` | 必须在白名单：`https://localhost:*` / `http://localhost:*` / `https://127.0.0.1:*`（`http://127.0.0.1:*` 亦接受） |

> **契约偏差（已记录）**：契约文档的 Origin 白名单只列了 `https://127.0.0.1:*`，
> 本实现额外接受 `http://127.0.0.1:*`，理由是 Phase 0 需要验证
> "任务窗格 https://localhost → http://127.0.0.1 的混合内容"（计划 7 任务 4）。
> 如需严格收紧，改 `pdf_analyzer/security.py` 的 `ALLOWED_ORIGIN_PREFIXES` 即可。

调用示例：

```powershell
$port  = Get-Content "$env:LOCALAPPDATA\WordAgent\pdf-analyzer.port"
$token = Get-Content "$env:LOCALAPPDATA\WordAgent\pdf-analyzer.token"
$headers = @{
  'X-WAI-Token'     = $token
  'X-WAI-Timestamp' = "$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds())"
  'X-WAI-Nonce'     = [guid]::NewGuid().ToString('N')
  'Origin'          = 'https://localhost:3000'
  'Content-Type'    = 'application/json'
}
Invoke-RestMethod -Uri "http://127.0.0.1:$port/analyze" -Method POST -Headers $headers `
  -Body (@{ path = "$env:TEMP\demo.pdf" } | ConvertTo-Json)
```

## 3. 接口

### `GET /health`

无需鉴权（用于 Host 探活）。

```json
{ "ok": true, "version": "0.1.0", "pymupdfVersion": "2.1",
  "mupdfVersion": "2.1.1.28.6", "uptimeMs": 2680 }
```

### `POST /analyze`

请求：`{ "path": "C:\\Temp\\a.pdf" }` 或 `{ "base64": "<PDF bytes>" }`（二选一）。

可选 `options`：

| 字段 | 默认 | 说明 |
|---|---|---|
| `includeText` | `true` | 是否返回文本块内容（隐私考虑可关） |
| `blankThresholdRatio` | `0.15` | 判定异常留白的阈值（留白高度 / 正文区高度） |
| `fromPage` / `toPage` | 1 / 全部 | 1 基页范围 |
| `maxPages` | 无 | 从 `fromPage` 起最多分析多少页 |

响应字段与 `docs/engineering/SERVICES-HTTP-CONTRACT.md` 第 2 节一致，并**额外**提供：

- `documentContentArea` / `documentMargins`：整篇文档聚合推断的正文区与页边距（每页共用）。
- `marginConfidence`：`top`/`left` 为 `lower-bound`（可靠下界），`right`/`bottom` 为 `upper-bound`（可能高估）。
- `marginSource`：`inferred-from-pdf-geometry` 或 `default-no-content`。
- 每个 `blankSpace` 增加 `confidence`（0..1）与 `signals`（证据列表）。
- 每页 `tableBorders`（契约示例中未列，但计划 4.10.2 要求"表格边框"）。
- `textBlocks[].fontSize` / `lineCount`。

### `POST /diff`

请求：`{ "beforePath": "...", "afterPath": "..." }`，响应见契约第 2 节。

> `blankHeightBefore` / `blankHeightAfter` 使用**两份文档正文区底边的并集**作为共同基准
> （响应中 `blankReferenceBottom` 给出该值）。如果各自用自身的正文区底边，内容变少会
> 让两边同时"缩小正文区"，把真实的留白变化抹平。

## 4. 路径守卫

- 只接受**绝对路径**且后缀为 `.pdf`；
- 必须位于以下根目录之内（按路径分段比较，`C:\\temp2` 不会被误判为在 `C:\\temp` 内）：
  - `%TEMP%`
  - `%LOCALAPPDATA%\WordAgent\`
  - `--allow-root` 追加的目录
- 拒绝 UNC 路径（`\\\\server\\share`）；
- `base64` 输入落到 `%LOCALAPPDATA%\WordAgent\tmp\upload_<uuid>.pdf`。

## 5. 分析能力与判定依据

| 能力 | 实现方式 | 可信度 |
|---|---|---|
| 页尺寸 | `page.rect` | 精确 |
| 页边距 / 正文区域 | 全文档正文块外接矩形反推 | 左/上可靠下界；右/上界可能高估（见 `marginConfidence`） |
| 文本块 | `page.get_text("dict")` | 精确 |
| 图片块 | dict block `type==1` | 精确 |
| 矢量块 | `page.get_drawings()` | 精确 |
| 表格边框 | 横/竖细长线段按「延伸方向重叠 ≥ 50% + 垂直间距 ≤ 120pt」聚类 | 启发式；`lowConfidence` 标记仅有单方向线段的候选 |
| 页眉 / 页脚 | 位置带（上/下 12%）+ 跨页重复文本（≥ 50% 页面出现，纯页码归一为占位符） | 启发式，运行页眉最可靠 |
| 页面占用率 | 120×120 栅格覆盖法 | 近似值，非像素级 |
| 异常留白分类 | 见下表 | 见下表 |

### 异常留白分类（计划 4.10.2）

| `classification` | 判定证据 | 置信度 |
|---|---|---|
| `normal` | 底部留白 < 阈值 | 0.9 |
| `whitelisted` | 末页 / 首页低占用（封面） | 0.6–0.7 |
| `section-break` | 整页空白且相邻页纸张尺寸不同，或下一页尺寸变化 | 0.55–0.6 |
| `table-row-split` | 表格下边框紧贴留白顶部，且下一页顶部仍有表格边框 | 0.55 |
| `floating-object` | 留白区内存在图片或未填充矢量对象 | 0.5 |
| `paragraph-pagebreak` | 末行明显短于正文宽度 + 下一页从正文区顶部开始 | 0.45 |
| `style-inheritance` | 无强证据时的残差推断 | 0.3 |

> **诚实说明**：PDF 只能观察"结果"，观察不到"原因"。`paragraph-pagebreak` 与
> `style-inheritance` **仅凭 PDF 无法区分**，必须由 Word 侧（COM `ParagraphFormat.PageBreakBefore`
> 或 docx `w:pageBreakBefore`）确认。这里的 `confidence` 字段就是为了让上层知道"这是推断不是事实"。

## 6. 测试

推荐在仓库根运行 `powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1`（会同时构建/测试 .NET 服务）。单跑 Python 测试：

```powershell
cd services\pdf-analyzer
& D:\miniforge3\python.exe run_tests.py   # 本机示例；其他机器用装有 PyMuPDF 的解释器
```

- 使用标准库 `unittest`（目标环境**未安装 pytest**，故自带 `run_tests.py` 入口）。
- **截至 M3（2026-12-26）57 个用例全部通过**；数量会随测试补充变化，以 `Test-Services.ps1` 输出为准。覆盖：真实 PDF 几何分析、页眉页脚分离、表格边框聚类、图片块、
  留白分类、diff、路径守卫、Origin/token/时间戳/nonce 鉴权、CORS 预检、真实 HTTP 服务端到端。
- fixture 全部由 PyMuPDF **现场生成**（`tests/pdf_fixtures.py`），不提交二进制，也不用 mock bbox。

## 7. 已知限制

1. **未使用 FastAPI**：目标环境没有 fastapi/uvicorn/starlette，改用标准库
   `http.server.ThreadingHTTPServer`。功能等价（含 CORS 预检、HTTP/1.1 keep-alive），
   但没有自动 OpenAPI 文档。若后续安装 FastAPI，可保持 `PdfAnalyzerService` 不变只换传输层。
2. **未使用 pytest**：同上，用 `unittest` + 自带 runner。
3. **页边距是从 PDF 反推的**，不是从 `w:sectPr` / COM `PageSetup` 读取的。
   契约示例中的 `margins` 语义是"真实页面设置"，本服务只能给出边界估计。
   **待验证**：需要与 Word `PageSetup.TopMargin/LeftMargin` 交叉比对（Phase 5 任务 2）。
4. **表格识别是启发式的**：三线表、无边框表、合并单元格只能给出部分结果；
   `tableBorders` 表示"检测到边框线簇"，不等于"完整表格结构"。
5. **页眉页脚**依赖跨页重复；单页文档或每页都不同的页眉会被归入正文。
6. **占用率是栅格近似**（120×120），与像素级渲染统计有差异。
7. **nonce 缓存是进程内的**，服务重启后窗口清空（重放窗口最长为 5 分钟）。
8. PyMuPDF 是 **AGPL/商业双许可**，商业化前需替换或购买（计划第 12 章风险项）。
9. 页面 ↔ 段落映射（计划 4.10.2 "文档对象与 PDF 坐标映射"）**未实现**，
   需要 Word 侧提供段落页码与坐标，属于 Phase 5 范围。
