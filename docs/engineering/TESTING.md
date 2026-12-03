# 测试与验证报告

> 记录本项目**实际执行过**的验证，区分"本地可验证"与"必须真机验证"。
> 最后更新：2026-12-02

---

## 测试总览：1197 个测试

| 套件 | 数量 | 说明 |
|---|---|---|
| TypeScript | **1093** | 纯逻辑 + Office.js 调用形状 + 27 工具覆盖 |
| C# (.NET 10) | **52** | Word Bridge |
| Python | **52** | PDF Analyzer |
| **合计** | **1197** | 全部通过 |

---

## 一、Word 真机验证（14 项写操作）

用 Word COM 独立读回，验证 writer 每个写操作的**实际效果**。
脚本：`tools/phase0/Verify-WriterOps.ps1`，报告：`docs/phase0/writer-verification.json`

| 操作 | 实测 |
|---|---|
| format_text.bold | 0 → -1（-1=加粗） |
| format_text.size | 20 → 16 pt |
| set_superscript | 0 → -1（-1=上标） |
| format_paragraph.align | 1 → 0 → 1（真实往返） |
| format_paragraph.lineSpacing | 13.8 → 24 pt |
| apply_style | 正文 → 标题 1 |
| set_paragraph_layout.pageBreakBefore | 0 → -1 |
| set_paragraph_layout.keepWithNext | 0 → -1 |
| set_table_row_cant_split | -1 → 0（0=禁止跨页） |
| replace_text | 文本已替换 |
| get_page_of_node | 第 1 段在第 1 页 |
| get_page_count | 共 1 页 |
| get_omaths | 公式对象数 = 0 |
| scan_citations | 正文中检测到 0 处方括号引用 |

**结果：14 通过 / 0 失败。**

> 修正记录：`format_paragraph.align` 首轮是**假通过**——原值恰好等于目标值（都是 1），
> 改成"切到另一个值再切回来"才是真验证。这类假通过比失败更危险，因为它让人以为验证过了。

---

## 二、Office.js 调用形状验证（6 项）

用受控的 `globalThis.Word` 注入，验证 writer 发出的指令形状。

| 测试 | 验证什么 |
|---|---|
| formatText 真实执行 | font.bold 真的被设置，且 context.sync 被调用 |
| formatText dryRun | **绝不改文档**（bold 保持 false） |
| 只改传入字段 | 未传的 italic / name 保持原值 |
| 下标越界 | 返回 `TargetNotFound` 而不是静默成功 |
| 上下标互斥 | 给出警告并只保留一个 |
| Word.run 抛错 | 归一化为 `AdapterFailure`，不冒泡 |

> 为什么不用 `office-addin-mock`：实测它会把对象上的方法（如 `getRange`）
> 当作数据剥离，导致 `paragraph.getRange is not a function`。
> 它适合验证"读属性"，不适合验证"调用方法改文档"——而 writer 全是后者。

---

## 三、27 个工具覆盖验证（7 项）

| 测试 | 验证什么 |
|---|---|
| 每个工具都有执行分支 | 遍历契约里的 27 个工具，没有一个返回"未提供" |
| 每个工具可调用不抛异常 | 全量调用 |
| 写工具在 writeAllowed=false 时被拒 | 全部返回 `PolicyDenied` |
| 只读工具在 writeAllowed=false 时可用 | 不被误拦 |
| 缺必填参数 | 返回 `SchemaValidation` |
| 非法锚点格式 | 返回 `SchemaValidation` |
| 空 format | 返回 `SchemaValidation` |

---

## 四、本机无法验证的部分（必须人工在 Word 里做）

这些需要**用户手动打开任务窗格**，因为 Office 只在点击时创建 WebView2：

| 能力 | 为什么无法自动化 |
|---|---|
| 任务窗格 UI 实际渲染 | 需要用户点击"打开 Word Agent" |
| Office.js 要求集探测 | 需要 WebView2 环境里跑 |
| `getFileAsync(Pdf)` / `(Compressed)` | 同上 |
| Word.Page / Window 系列 API | 同上 |
| 端到端对话（模型 → 工具 → 文档） | 同上 |

**尝试过但失败的方法**：WebView2 远程调试端口（`--remote-debugging-port=9222`，
注册表键与 `WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS` 环境变量都试了）。
原因是任务窗格从未被创建，WebView2 实例不存在，自然没有调试端口。

**替代方案**：已用 COM 独立验证了 14 项写操作的真实效果（见第一节），
这覆盖了"Office.js 语义是否与 Word 实际状态一致"这个最关键的问题。

---

## 五、复现命令

```powershell
cd D:\AI-Projects\office-js-api

# 全量单元测试
pnpm -r run test

# 服务层（C# + Python）
powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1

# Word 写操作真机验证（需要 Word）
powershell -ExecutionPolicy Bypass -File tools/phase0/Verify-WriterOps.ps1

# COM 能力探测（需要 Word）
powershell -ExecutionPolicy Bypass -File tools/phase0/Probe-WordCom.ps1
```
