# ADR-0001 进程归属

- 状态：Accepted
- 日期：2026-12-02

## 背景

Word 加载项运行在 WebView2 中，只能通过 Office.js 访问当前文档；而精确分页、OMaths、
导出等能力只有 COM 提供，PDF 分析需要 Python 生态。

## 决策

| 模块 | 位置 |
|---|---|
| Agent Core / Tool Router / Policy / Transaction / Verification | 任务窗格（WebView2），直接持有 Office.js 对象 |
| Office.js Adapter / OOXML Adapter | 任务窗格 |
| Local Agent Gateway | 独立 Node.js 进程，只做 LLM 代理 / SSE / 密钥 / 会话 |
| Word Bridge | 独立 .NET 10 LTS 进程，只做 COM |
| PDF Analyzer | 独立 Python 进程，只处理 PDF 文件 |

## 后果

- 基础编辑不跨进程，延迟可控，且不依赖后台服务存活。
- Gateway 与 Bridge **禁止**持有 Word JavaScript 对象，只接收结构化命令。
- COM Bridge 未安装时，Office.js 基础编辑照常可用（见 ADR-0002）。
