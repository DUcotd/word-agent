# 全套实施计划（Phase 0 → Phase 6）

> 本文件把 `development-plan.md` 的每个阶段拆成**可验收的交付单元**，并标注当前实现状态。
> 状态只有三种：`已实现`（有代码且测试通过）、`待真机验证`（有代码，需 Word/COM 实测）、`未开始`。
> 任何"计划写得完整"都不等于"已实现"。

## 总览

| 阶段 | 交付物 | 代码状态 | 真机状态 |
|---|---|---|---|
| Phase 0 | 诊断加载项、能力矩阵、报告、COM 探针、部署路线、Benchmark 基线 | 进行中 | 待验证 |
| Phase 1 | 聊天、配置、会话、Gateway | 进行中 | 待验证 |
| Phase 2 | Document Intelligence、EditPlan、Policy、Transaction、Verification、10 工具、Alpha | 进行中 | 待验证 |
| Phase 3 | 页面/样式/表格/OOXML 工具、Agent 模式、文档地图 | 进行中 | 待验证 |
| Phase 4 | COM Bridge 完整版、多实例绑定、Tool Router COM 路由 | 进行中 | 待验证 |
| Phase 5 | PDF 视觉闭环、论文规则包 | 进行中 | 待验证 |
| Phase 6 | Host、安装包、Skills/MCP、Beta | 进行中 | 待验证 |

---

## Phase 0 技术可行性验证

| # | 任务 | 交付单元 | 状态 |
|---|---|---|---|
| 0.1 | 仓库与开发环境 | pnpm workspace、tsconfig 基线、Vite、Office.js、HTTPS 证书、PROGRESS/CHANGELOG/ADR | 已实现 |
| 0.2 | 能力探测页 | `apps/addin/src/diagnostics/` + `office/capabilities.ts` | 待真机验证 |
| 0.3 | 要求集矩阵 | WordApi 1.1–1.9、WordApiDesktop 1.1–1.5、HiddenDocument 1.3/1.5、Online 1.1 | 待真机验证 |
| 0.4 | 实测探测 | Range.pages、Page.index/width/height/getRange、Document.windows、Window.*、Document.undo、createDocument | 待真机验证 |
| 0.5 | 性能基线 | 首屏、读取 100 段、页面集合加载（P50/P95，样本数记录） | 待真机验证 |
| 0.6 | 报告导出 | phase-0-report.json + .md，结构见 `docs/engineering/PHASE0-REPORT-SCHEMA.md` | 待真机验证 |
| 0.7 | PDF 导出探测 | getFileAsync(Pdf)：切片数、大小、页数、与状态栏对比 | 待真机验证 |
| 0.8 | 快照完整性探测 | getFileAsync(Compressed)：未保存内容 + 图片/域/公式/表格/批注/修订 | 待真机验证 |
| 0.9 | COM Bridge 探针 | `services/word-bridge`：/health、/sessions、ROT 多实例、延迟 | 待真机验证 |
| 0.10 | 混合内容/CORS | https 任务窗格 → http/https 127.0.0.1 连通性 | 待真机验证 |
| 0.11 | 文档身份绑定试验 | 3 文档（未保存/只读/另存副本）20 次绑定，0 误写 | 待真机验证 |
| 0.12 | 部署与安装路线 | 开发者侧载注册表、证书信任、WebView2 回环、防火墙 | 已实现（脚本）／待真机验证 |
| 0.13 | Benchmark 基线 | 10 fixture + 20 用例 + 运行器 + 报告 | 进行中 |
| 0.14 | 测试隔离 | 修改类测试强制"独立测试文档"确认 | 已实现（约束）／待真机验证 |
| 0.15 | 快照隐私最小验证 | AES-256、保留期限、磁盘上限、一键清除 | 未开始 |

**Phase 0 验收门槛**：诊断页在真实 Word 中打开并生成完整报告；Range.pages / Page / Window / Document.undo / getFileAsync(Pdf) 各有一项明确结论；3 文档 20/20 绑定正确且 0 误写；快照完整保存未保存内容与复杂对象；所有修改测试只用独立测试文档。

---

## Phase 1 基础产品

| # | 任务 | 交付单元 | 状态 |
|---|---|---|---|
| 1.1 | Manifest + Ribbon + 任务窗格 | `apps/addin/manifest.xml`、`src/commands.ts` | 进行中 |
| 1.2 | Chat UI | 流式 Markdown、代码块、复制、重新生成、取消 | 进行中 |
| 1.3 | 设置 | Base URL / API Key / 模型 / 温度 / maxTokens / 代理 | 进行中 |
| 1.4 | 会话管理 | 新建/重命名/删除 + IndexedDB 历史 | 进行中 |
| 1.5 | LLM Gateway | SSE、错误处理、重试、超时、请求日志 | 进行中 |
| 1.6 | Provider Profile 基础版 | 流式、Function Calling、上下文窗口 | 进行中 |
| 1.7 | 基础 i18n | 中文优先 | 进行中 |

---

## Phase 2 Agent 与安全机制

| # | 任务 | 交付单元 | 状态 |
|---|---|---|---|
| 2.1 | Document Intelligence v1 | `packages/intel`：索引、章节路径、结构计数 | 进行中 |
| 2.2 | Anchor Resolver | `intel/anchor/resolver.ts`：五步算法 + 阈值 + margin | 进行中 |
| 2.3 | 上下文预算 | `intel/budget/contextBudgeter.ts` | 进行中 |
| 2.4 | 增量更新 | `intel/index/documentIndex.ts` | 进行中 |
| 2.5 | EditPlan | `protocol/editplan.ts` + `engine` 计划状态机 | 已实现（类型）／进行中 |
| 2.6 | Agent Core | `engine/agent/agentLoop.ts` | 进行中 |
| 2.7 | Policy Engine | `engine/policy/policyEngine.ts` 九条判定 | 进行中 |
| 2.8 | Transaction Manager v1 | `engine/transaction/transactionManager.ts` 状态机 + 三版本 | 进行中 |
| 2.9 | Verification Engine v1 | `intel/verification/` 多层校验 | 进行中 |
| 2.10 | 基础 10 工具 | `packages/tools` | 进行中 |
| 2.11 | Ask / Edit 模式 | `engine` RunMode + UI | 进行中 |
| 2.12 | 内部 Alpha 打包 | 侧载包 | 未开始 |

---

## Phase 3 高级文档编辑

| # | 任务 | 交付单元 | 状态 |
|---|---|---|---|
| 3.1 | 页面工具 | get_page_count / get_page_of_node / goto_page / scroll_window / toggle_ribbon | 进行中 |
| 3.2 | 样式工具 | apply_style、样式继承链 | 进行中 |
| 3.3 | 表格工具 | inspect_table、set_table_row_cant_split | 进行中 |
| 3.4 | OOXML 工具 | inspect_layout、set_paragraph_layout、局部补丁 | 进行中 |
| 3.5 | 页面缓存与文档地图 | `apps/addin/src/ui/DocumentMap.tsx` | 进行中 |
| 3.6 | Agent 模式 | ScopeAuthorization 执行 | 进行中 |
| 3.7 | 布局验证 | 读回属性 + PDF 页数/位置初步对比 | 进行中 |

---

## Phase 4 原生能力扩展

| # | 任务 | 交付单元 | 状态 |
|---|---|---|---|
| 4.1 | ROT 多实例枚举 | `services/word-bridge/Com/DocumentResolver.cs` | 进行中 |
| 4.2 | 非侵入式绑定 | path / fingerprint / user-confirmed | 进行中 |
| 4.3 | 可选书签强绑定 | 默认关闭，40 字符限制 | 未开始 |
| 4.4 | 精确测量 | Range.Information，不可见返回明确错误 | 进行中 |
| 4.5 | 分页属性 | PageBreakBefore、AllowBreakAcrossPages | 进行中 |
| 4.6 | 原生导出 | ExportAsFixedFormat | 进行中 |
| 4.7 | 公式对象 | Range.OMaths | 进行中 |
| 4.8 | 分组撤销 | UndoRecord.StartCustomRecord | 进行中 |
| 4.9 | Router 接入 COM | `engine/router/toolRouter.ts` | 进行中 |
| 4.10 | Bridge 安全 | token ACL、Origin、nonce、幂等键 | 进行中 |

---

## Phase 5 PDF 视觉闭环与规则引擎

| # | 任务 | 交付单元 | 状态 |
|---|---|---|---|
| 5.1 | 导出优先级 | Office.js → COM → LibreOffice | 进行中 |
| 5.2 | 页面分析 | `services/pdf-analyzer`：页尺寸/边距/正文区/块/页眉页脚 | 进行中 |
| 5.3 | 异常留白分类 | 6 类 + 合理留白白名单 | 进行中 |
| 5.4 | 页面 ↔ 段落映射 | PDF 坐标与文档节点对应 | 进行中 |
| 5.5 | 视觉 diff | `/diff` | 进行中 |
| 5.6 | 论文规则引擎 | `rules/thesis-zh.json` + `intel/rules/` | 已实现（规则数据）／进行中 |
| 5.7 | 规则包加载/启停 | `intel/rules/rulePack.ts` | 进行中 |
| 5.8 | 30/100 页端到端 | benchmark 用例 | 未开始 |

---

## Phase 6 产品化

| # | 任务 | 交付单元 | 状态 |
|---|---|---|---|
| 6.1 | WordAgentHost | `services/host` 托盘、单实例、健康检查、自动重启 | 进行中 |
| 6.2 | 安装包 | 证书、加载项注册、开始菜单、卸载 | 未开始 |
| 6.3 | 服务打包 | Node SEA / PyInstaller | 未开始 |
| 6.4 | 安全加固 | Credential Manager、token、日志脱敏、签名 | 未开始 |
| 6.5 | 性能优化 | 增量索引、批处理、COM 批量、缓存 | 未开始 |
| 6.6 | Skills / 记忆 / MCP | Markdown Skills、SQLite+向量、MCP 权限隔离 | 未开始 |
| 6.7 | Beta 发布与回滚 | 版本化、回滚机制 | 未开始 |

---

## 与原计划的偏差记录

| 偏差 | 原因 | 影响 |
|---|---|---|
| 证书只导出 PFX，不导出 PEM 私钥 | Windows PowerShell 5.1 的 RSACng 无 `ExportPkcs8PrivateKey`/`ExportRSAPrivateKey` | Vite 改用 `{ pfx, passphrase }`，行为等价 |
| 受信任根默认不自动导入 | 导入 Root 会弹 Windows 安全确认，无人值守时永久阻塞 | 提供 `-Trust` 开关与手动安装说明 |
| .NET SDK 装在仓库内 `.tools/dotnet` | 系统未安装 SDK | 通过 `.tools/dotnet/dotnet.exe` 调用；`.tools/` 已 gitignore |
| 纯逻辑包不 import office-js | 让核心逻辑可在 Node 下用 vitest 测试 | 适配器全部下沉到 `apps/addin/src/office/` |
