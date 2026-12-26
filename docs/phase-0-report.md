# Phase 0 真机验证报告

> **历史报告（2026-12-02）**：保留当时的真机证据与待验证项，未改写结论。之后的进展（2026-12-26 真实 Word 任务窗格加载、聊天与诊断已跑通；M1 跨端对拍因 Bridge ROT 为空不可用；benchmark 0/26 unverified；干净 VM 未执行）以 [TESTING.md](engineering/TESTING.md) 与 [RELEASE-0.2.0.md](engineering/RELEASE-0.2.0.md) 为准。

**状态（截至 2026-12-02）：** 🚧 部分完成 —— COM 能力已真机验证；Office.js 能力需在 Word 内运行诊断页
**日期：** 2026-12-02
**环境：** Word 16.0.20326.20318 / Windows 10.0.26300 / PowerShell 5.1

> 规则：本报告中的每一条结论都来自真实执行。未执行的项写"待验证"，
> 不以推测或 mock 结果代替。

---

## 1. 结论摘要

| 项 | 结论 |
|---|---|
| COM 能力（10 项） | **8 项可用，1 项跨 fixture 复测可用，1 项待验证** |
| Office.js 能力 | 待验证（需在 Word 内打开任务窗格运行诊断页） |
| PDF 导出 | ✅ 可用（197,462 字节，三个不同目录均成功） |
| Go / No-Go | **Conditional Go** —— COM 与 PDF 路线已验证，Office.js 侧待补测 |

---

## 2. 环境

| 项 | 值 |
|---|---|
| Word 版本 | 16.0 |
| Word Build | 16.0.20326 |
| Office 完整版本 | 16.0.20326.20318 |
| 操作系统 | Windows 10.0.26300 |
| Node.js | v24.20.0 |
| pnpm | 11.25.0 |
| .NET SDK | 10.0.404（仓库内 `.tools/dotnet`） |
| Python | 3.14.10（miniforge3） |
| PyMuPDF | 2.1 / MuPDF 1.28.6 |
| 测试文档 | benchmarks/fixtures 的**临时副本**（不修改仓库文件） |

---

## 3. COM 能力实测（真实执行，非推测）

探测方式：PowerShell 宿主后期绑定（`New-Object -ComObject Word.Application`），
每项独立进程 + 硬超时，测试文档为 fixture 的临时副本，结束时关闭且不保存。

| 能力 | 状态 | 实测数据 |
|---|---|---|
| Word.Application 激活 | ✅ 可用 | Version=16.0, Build=16.0.20326 |
| ROT.GetActiveObject | ✅ 可用 | PowerShell 宿主可取到运行中的 Word 实例 |
| Documents.Open | ✅ 可用 | 成功打开测试副本 |
| Document.Paragraphs.Count | ✅ 可用 | thesis-30p.docx = **497 段** |
| Document.ComputeStatistics(Pages) | ✅ 可用 | thesis-30p.docx = **82 页** |
| **Range.Information（页码/纵向坐标）** | ✅ 可用 | 首段 页码=1 纵向=72pt；末段 页码=82 |
| **ParagraphFormat.PageBreakBefore** | ✅ 可用 | True→-1，False→0；已还原 |
| **TableRow.AllowBreakAcrossPages** | ✅ 可用 | False→0，True→-1；已还原（table-dense.docx） |
| **Range.OMaths** | ✅ 可用 | equations-omml.docx = **4 个公式对象** |
| **UndoRecord.StartCustomRecord** | ✅ 可用 | 分组修改生效=True，撤销后还原=True |
| **Bookmarks.Add（隐藏书签）** | ✅ 可用 | 名称 17 字符（`_WAI_` + 12 位 hex），创建成功，已删除 |
| PageSetup（纸张/页边距） | ✅ 可用 | A4（PaperSize=7），595.3×841.9pt，上/下 72pt，左/右 89.85pt |
| **ExportAsFixedFormat（PDF）** | ✅ 可用 | report-quarterly.docx → 197,462 字节；仓库内/用户目录/%TEMP% 三处均成功 |
| SaveCopyAs | ⏳ 待验证 | 在两个 fixture 上均超时 90s；需进一步排查 |

### 3.1 关于两个"超时"的说明

首次探测时 `ExportPdf` 与 `SaveCopyAs` 都在 `thesis-30p.docx`（497 段/82 页）上超时 90 秒。
随后用 `report-quarterly.docx`（38 段）复测：

- **ExportAsFixedFormat：成功**，输出 197,462 字节 PDF，三个不同目标目录都成功 → 判定为 **fixture 规模相关**，API 本身可用；
- **SaveCopyAs：仍超时** → 保持"待验证"，可能是 SaveCopyAs 触发的自动恢复/元数据写入在受限环境下阻塞。

> 这条记录的意义：不能因为一次超时就断定 API 不可用，也不能因为一次成功就断定所有文档都行。
> 两种结果都如实保留。

---

## 4. Office.js 能力（待验证）

以下项**尚未在真实 Word 中执行**，需要在 Word 内打开任务窗格并运行诊断页：

| 能力 | 状态 | 验证方式 |
|---|---|---|
| WordApi 1.1–1.9 要求集 | 待验证 | `Office.context.requirements.isSetSupported` |
| WordApiDesktop 1.1–1.5 | 待验证 | 同上 |
| WordApiHiddenDocument 1.3/1.5 | 待验证 | 同上 |
| Range.pages | 待验证 | 实测调用 |
| Word.Page.index / width / height / getRange | 待验证 | 实测调用 |
| Document.windows / Window.view / pageScroll / smallScroll / toggleRibbon | 待验证 | 实测调用 |
| Document.undo | 待验证 | 存在性检测（不实际调用） |
| getFileAsync(Office.FileType.Pdf) | 待验证 | 实测导出 + PyMuPDF 核对页数 |
| getFileAsync(Office.FileType.Compressed) 快照完整性 | 待验证 | 导出后解压检查图片/域/公式/表格/批注/修订 |

**执行方法**（已封装）：

```powershell
powershell -ExecutionPolicy Bypass -File tools/phase0/Run-Phase0.ps1
```

脚本会：生成证书 → 构建核心包 → 启动报告收集器（127.0.0.1:5199）→ 启动任务窗格开发服务器
→ 侧载注册 → 打开 Word 测试文档 → 等待诊断页把真实报告 POST 回来。

诊断页导出的报告会落到 `docs/phase0/phase-0-report.json` 与 `.md`。

---

## 5. 本地服务实测

| 服务 | 构建 | 测试 | 运行时 |
|---|---|---|---|
| Word Bridge (.NET 10) | ✅ 0 错误 | ✅ 52/52 passed | ✅ `/health` 200；`/sessions` 带 token 返回 `[]`（Word 未运行，如实返回）；无 token/错 token/错 Origin/过期时间戳/nonce 重放 全部 401/403 |
| PDF Analyzer (Python) | — | ✅ 52/52 OK | ✅ `/health` 200；`/analyze` 无 token 401；非法路径 403 `PathNotAllowed` |
| WordAgentHost (.NET 10) | ✅ 0 警告 0 错误 | — | 单实例 + 健康检查 + Job Object 兜底清理 |

Bridge token 文件 ACL：仅 `MY-DESKTOP\<user> FullControl`。

---

## 6. 性能基线（待补充）

COM 侧实测（PowerShell 宿主，含进程启动开销）：

| 操作 | 观测值 |
|---|---|
| Word 启动到可调用 | 约 3–5 秒（冷启动） |
| Documents.Open（42KB docx） | < 1 秒 |
| Paragraphs.Count（497 段） | < 100ms |
| ComputeStatistics(Pages)（82 页） | < 500ms |
| ExportAsFixedFormat（38 段 → 197KB PDF） | 约 1–2 秒 |

Office.js 侧性能（首屏、读取 100 段、页面集合加载）待诊断页采集。

---

## 7. 待验证项汇总

1. **Office.js 全部能力**（要求集、Range.pages、Word.Page、Window、Document.undo、getFileAsync）—— 需 Word 内运行诊断页；
2. **SaveCopyAs 无副作用备份** —— 两个 fixture 均超时，需排查；
3. **3 文档 20 次绑定正确率** —— 需在 Word 中同时打开 3 个文档（含未保存/只读/另存副本）；
4. **getFileAsync(Compressed) 快照完整性** —— 需 Word 内执行；
5. **混合内容连通性**（https://localhost → http://127.0.0.1）—— 需 Word WebView2 环境。

---

## 8. 降级方案

| 若不可用 | 降级路径 |
|---|---|
| WordApiDesktop 1.2（Page API） | 用 COM `Range.Information` 或 PDF 分析取页码；已实测 COM 路线可用 |
| WordApiDesktop 1.4（Window/undo） | 滚动与撤销改走 COM `Window.ScrollIntoView` / `UndoRecord`；已实测 UndoRecord 可用 |
| getFileAsync(Pdf) | 改走 COM `ExportAsFixedFormat`；**已实测可用** |
| getFileAsync(Compressed) | 改走 COM `SaveCopyAs`（待验证）或提示用户手动另存 |
| SaveCopyAs | 局部 OOXML 片段快照 + Word 原生撤销栈 |
| COM Bridge 整体不可用 | Office.js 基础编辑照常运行，COM 工具从工具列表移除（ADR-0002） |

---

## 9. 证据文件

| 文件 | 内容 |
|---|---|
| `docs/phase0/com-probe.json` | COM 探测原始结果（10 项，含状态、实测值、跨 fixture 复测说明） |
| `tools/phase0/Probe-WordCom.ps1` | 探测运行器（逐项独立进程 + 硬超时） |
| `tools/phase0/Probe-WordComSingle.ps1` | 单项探测器 |
| `tools/phase0/collector.mjs` | 诊断报告收集器 |
| `tools/phase0/Run-Phase0.ps1` | 一键真机验证流程 |

---

## 10. 复现步骤

```powershell
# 在仓库根目录执行（仓库可位于任意目录）

# 1) COM 能力探测（已完成，可复现）
powershell -ExecutionPolicy Bypass -File tools/phase0/Probe-WordCom.ps1

# 2) Office.js 能力探测（需人工在 Word 中点击"运行诊断"）
powershell -ExecutionPolicy Bypass -File tools/phase0/Run-Phase0.ps1

# 3) 服务层验证
powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1
```
---

## 11. 任务窗格加载链路验证（2026-12-02 实测）

在无 Word 的环境下仍可验证的部分已全部跑通：

| 环节 | 结果 |
|---|---|
| Vite HTTPS 开发服务器 | ✅ `https://localhost:3000/index.html` 返回 200（PFX 证书加载成功） |
| index.html 内容 | ✅ 含 `office.js` script 标签与 `/src/main.tsx` 入口 |
| main.tsx 模块转换 | ✅ 200，6,011 字节，含 `bootstrapOffice` 调用 |
| App.tsx 模块转换 | ✅ 200，23,938 字节，含 `DiagnosticsPanel` 引用 |
| DiagnosticsPanel.tsx | ✅ 200，61,892 字节（含能力矩阵、性能基线、报告生成） |
| 生产构建 | ✅ `vite build` 3.41s，产出 dist/index.html + commands.html + assets |
| 报告收集器 | ✅ `/health` 200；`POST /report` 200，同时写出 `phase-0-report.json` 与 `.md` |
| 投递链路 | ✅ 诊断页 → POST 127.0.0.1:5199 → 落盘 `docs/phase0/`，全程无人工复制 |

**结论**：加载项**代码与打包链路**已验证可用。唯一未验证的是"Word 的 WebView2 是否加载它"——
这需要在装有 Word 的桌面会话中侧载，属于环境步骤而非代码问题。

---

## 12. 一键复现

```powershell
# 全部代码验证（无需 Word）
pnpm -r run test                                        # 810 TS 测试
powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1   # 52 C# + 52 Python
powershell -ExecutionPolicy Bypass -File tools/phase0/Probe-WordCom.ps1  # 10 项 COM 真机探测

# 需要人工在 Word 中操作的最后一步
powershell -ExecutionPolicy Bypass -File tools/phase0/Run-Phase0.ps1
```
