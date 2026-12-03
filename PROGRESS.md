# 开发进度

> 本文件记录**实际**进度。任何未在真实 Word 中验证的能力都必须保留"待验证"状态。
> 最后更新：2026-12-02 12:30

## 阶段总览

| 阶段 | 代码状态 | 真机状态 | 说明 |
|---|---|---|---|
| Phase 0 技术可行性验证 | ✅ 完成 | ✅ COM 已验证 / 🚧 Office.js 待测 | 诊断页、收集器、部署脚本、Benchmark 基线、COM 探针全部就绪 |
| Phase 1 基础产品 | ✅ 完成 | 🚧 待验证 | 聊天、配置、会话、Gateway |
| Phase 2 Agent 与安全 | ✅ 完成 | 🚧 待验证 | intel + engine + tools + EditPipeline 完整闭环 |
| Phase 3 高级文档编辑 | ✅ 完成 | 🚧 待验证 | 页面/样式/表格/OOXML 工具 + Agent 模式 |
| Phase 4 原生能力扩展 | ✅ 完成 | ✅ 8/10 COM 能力已验证 | Word Bridge（52 测试）、多实例绑定、COM 路由 |
| Phase 5 视觉闭环与规则引擎 | ✅ 完成 | 🚧 待验证 | PDF Analyzer（52 测试）+ 论文规则包 |
| Phase 6 产品化 | ✅ 完成 | 🚧 待验证 | 安装/卸载脚本、打包（204MB zip）、Host 托管实测、Skills/记忆/MCP、AES-256 快照 |

## 代码规模

> 由 `pnpm count` 生成。之前这张表是手填的，写着 242 个文件 / 31,700 行，
> 实测 255 个文件 / 46,003 行——**差了 14,000 行**，而且没有任何地方会去核对。

| 模块 | 源文件 | 非测试代码行 |
|---|---|---|
| packages/protocol/src | 10 | 956 |
| packages/intel/src | 16 | 2898 |
| packages/engine/src | 8 | 1618 |
| packages/tools/src | 12 | 2252 |
| packages/extensions/src | 20 | 2040 |
| apps/addin/src | 59 | 15384 |
| apps/gateway/src | 21 | 3033 |
| benchmarks/src | 8 | 1365 |
| services/word-bridge | 31 | 5471 |
| services/pdf-analyzer | 14 | 2454 |
| services/host | 9 | 1334 |
| installer | 9 | 2961 |
| tools | 22 | 2770 |
| docs | 19 | 2022 |
| **合计** | **255** | **46,003** |

## 验证总览：1709 个 TS 测试 + 27 个守卫体检 + 54 个 Python 测试 + 10 项冒烟 + 5 项 Word 内证据（2026-12-02 八十六轮优化后）

> 数字以 `pnpm verify` 的输出为准。之前这里写着 1536，而各套件相加只有 1525——
> 文档里的合计是手算的，算错过好几轮都没人发现。现在由脚本自动求和。

| 套件 | 数量 | 命令 |
|---|---|---|
| TypeScript | **1709** | `pnpm verify`（或 `pnpm -r run test`） |
| 端到端冒烟 | 10 项 | `pnpm smoke`（需要 Gateway 在跑） |
| Word 内加载与运行证据 | 5 项 | `pnpm verify:word`（先关掉 Word） |
| ├ protocol | 36 | |
| ├ intel | 239 | |
| ├ engine | 131 | |
| ├ tools | 158 | |
| ├ extensions | 196 | |
| ├ addin | 797（+4 skip） | |
| ├ gateway | 98 | |
| └ bench | 56 | |
| Python | **54** | `pnpm verify` 里包含（实测通过） |
| C# (.NET 10) | **52（本环境未运行）** | 需要 `dotnet test`；本环境 .NET 无法创建配置目录 |

> C# 那 52 个测试曾经以「已验证」的样子列在这里，但**本轮尝试运行时失败了**：
> `dotnet` 连 `~/.dotnet` 与 `%TEMP%` 下的配置目录都建不出来（沙箱限制），
> 测试根本没跑起来。数字可能仍然正确，但**它不是验证过的**，所以标出来。

本轮新增测试（+77）：`citations`(11) / `undo`(9) / `styles`(12) /
`toolSelection`(9) / `scope`(10) / `superscriptProtection`(6) /
`store` 计划与痕迹清理(+2) / `toolExecutor` 跨段删除顺序(+3) /
`writer.mock` documentEnd(+2) 以及若干既有用例强化。

覆盖率：intel 96.4% / engine 97.8% / tools ~100% / extensions 98.2%（语句级 v8）。

## 真机已验证（2026-12-02，PowerShell + Word COM 后期绑定）

| 能力 | 实测结果 |
|---|---|
| Word.Application 激活 | ✅ Version=16.0, Build=16.0.20326 |
| ROT.GetActiveObject | ✅ PowerShell 宿主可取到运行实例 |
| Document.Paragraphs.Count | ✅ thesis-30p.docx = 497 段 |
| Document.ComputeStatistics(Pages) | ✅ 82 页 |
| **Range.Information（页码/纵向）** | ✅ 首段页码=1 纵向=72pt；末段页码=82 |
| **ParagraphFormat.PageBreakBefore** | ✅ True→-1 / False→0，已还原 |
| **TableRow.AllowBreakAcrossPages** | ✅ False→0 / True→-1，已还原 |
| **Range.OMaths** | ✅ equations-omml.docx = 4 个公式对象 |
| **UndoRecord.StartCustomRecord** | ✅ 分组修改生效且撤销后还原 |
| **Bookmarks.Add（隐藏书签）** | ✅ 17 字符名称创建成功并删除 |
| PageSetup | ✅ A4 595.3×841.9pt，上下 72pt，左右 89.85pt |
| **ExportAsFixedFormat（PDF）** | ✅ 197,462 字节，三个目标目录均成功 |

原始数据：[docs/phase0/com-probe.json](docs/phase0/com-probe.json)

## 打包验证

`installer/Build-Package.ps1` 真实产出：

| 组件 | 模式 | 大小 |
|---|---|---|
| addin | vite-dist | 5.6 MB |
| gateway | node-sea | 92.6 MB |
| bridge | self-contained-win-x64 | 106 MB |
| host | self-contained-win-x64 | 105.5 MB |
| pdf-analyzer | pyinstaller-onefile | 76.1 MB |

总大小 404 MB / 705 文件，zip 73 MB。**已实测**：打包后的 `bridge\WordBridge.exe` 能启动、`/health` 返回 200、`/sessions` 返回 `[]`。

## 待真机验证清单（不得视为已实现）

| 能力 | 状态 | 阻塞原因 |
|---|---|---|
| WordApi 1.1–1.9 要求集 | 待验证 | 需在 Word 内运行诊断页 |
| WordApiDesktop 1.2（Range.pages / Word.Page） | 待验证 | 同上 |
| WordApiDesktop 1.4（Document.windows / Window / Document.undo） | 待验证 | 同上 |
| WordApiHiddenDocument 1.3/1.5 | 待验证 | 同上 |
| getFileAsync(Office.FileType.Pdf) | 待验证 | 同上（COM 导出已验证，可作降级） |
| getFileAsync(Office.FileType.Compressed) 快照完整性 | 待验证 | 同上 |
| SaveCopyAs 无副作用备份 | 待验证 | 两个 fixture 均超时 90s，需排查 |
| 3 文档 20 次绑定正确率 | 待验证 | 需真实 Word + 多文档 |
| 混合内容连通性（https→http loopback） | 待验证 | 需 Word WebView2 环境 |
| 安装包在干净 VM 的真实安装 | 待验证 | `-WhatIf` 与隔离目录下的装/卸/回滚均已实测；干净 VM 需人工 |

## 已知偏差

| 偏差 | 原因 | 影响 |
|---|---|---|
| 证书只导出 PFX | PowerShell 5.1 的 RSACng 无 `ExportPkcs8PrivateKey` | Vite 用 `{pfx, passphrase}`，等价 |
| 受信任根默认不自动导入 | 导入 Root 会弹安全确认 | 提供 `-Trust` 与手动说明 |
| .NET SDK 在 `.tools/dotnet` | 系统未装 SDK | 通过 `tools/dev/Invoke-Dotnet.ps1` 封装 |
| PDF Analyzer 用标准库 http.server | 目标环境无 FastAPI | 功能等价，零额外依赖 |
| Bridge `/health` 不需鉴权 | 探活必须先于鉴权可用 | 已固化在测试与文档 |
| 快照密钥用 scrypt 派生而非 DPAPI | 纯 TS 无法调用 DPAPI | 防"文件被拷走"，不防同机同用户进程；已在代码注释声明 |
| gateway/bridge 状态目录回退 | `%LOCALAPPDATA%\WordAgent` 在本机受管环境不可写 | 按 `WORDAGENT_STATE_DIR` → `%TEMP%\WordAgent` 回退，并在 /health 暴露实际目录 |
| better-sqlite3 的 `allowBuilds: false` | 该包自带预编译二进制，无需 node-gyp | 避免无 VS Build Tools 时编译失败 |

## 已知偏差（2026-12-02 优化轮新增/修正）

| 偏差 | 原因 | 影响 |
|---|---|---|
| `selectTools` 与 `listToolsFor` 口径不同 | 前者"已知不可用才剔除"，后者失败关闭 | 任务窗格启动只做了要求集探测，服务类能力无记录；按失败关闭会把可用工具藏起来。已在两处注释互相引用说明 |
| `toggle_ribbon` 只能切换 | Word 未暴露 `Window.ribbonVisible` | 无法读回状态、无法设绝对状态；返回文案如实说明 |
| `set_superscript` 只处理段落内引用 | 用 `Range.search` 定位子范围 | 被域或内容控件包裹的标记会跳过并列入 warnings，不静默失败 |
| `apply_style` 不做模糊匹配 | 错配「标题 1」→「标题 2」会静默改错层级 | 匹配不到时返回可用样式列表让模型自行纠正 |
| 撤销次数上限 100 | 防止一次撤销把用户自己的编辑也吃掉 | 超出部分需多次点击或改用 Ctrl+Z |

## 修掉的接线断点（原本"写了但没接上"）

**同进程内（第一轮）**

| 断点 | 修复 |
|---|---|
| 能力矩阵从未写入 store | App 启动做要求集探测；诊断页跑完实测探针后写回 |
| 撤销/重做是死代码 | 新增 `office/undo.ts`，UI 真实探测 + 真实调用 |
| 操作记录永远为空 | 计划执行后 dispatch `log/add`（失败也记录） |
| 自主模式名不副实 | 改为用户显式"授权本任务"，换文档失效 |
| Gateway 状态灯永远绿 | 改为真实 `/health` 探活 + 手动重新检测 |
| 默认端口 8787 vs 实际 5178 | 默认值改为 5178 |
| 写后不重建索引 | 任何写入后无条件重建快照与索引（含自主模式直执行） |
| `send` 闭包持有旧索引 | 依赖补上 `documentIndex`/`sessionTracker` |
| 参考文献区保护是空承诺 | 执行前真的计算参考文献区并跳过 |

**待批准状态（第二十五轮）**

| 缺口 | 修复 |
|---|---|
| 计划里待批准的操作显示成红色"Internal：无结果" | `ToolTraceEntry` 增加 `planned` 状态，显式中性色 |
| `trace/finish` 只能靠 `result.ok` 反推状态 | 支持显式 `status` 覆盖 |
| 状态标签直接渲染英文枚举 | 五个状态中英文标签 |

**不止删除会移动下标（第八十五轮）**

| 缺口 | 修复 |
|---|---|
| 第八十四轮只拦 `delete_range`；`insert_text` / `replace_selection` 插入含换行的文本同样增加段落数 | 抽出 `shiftsParagraphIndexes()`，按**行为**判断而不是按工具名 |
| 判据分散在 UI 与执行层两处，容易漂移 | 执行层与计划卡片共用同一个函数 |
| 保守判断：含 `\r` 或 `\n` 就算（宁可多要求一次拆分） | 单测覆盖 4 种情形（含/不含换行 × 单独/混排） |

**删除段落会让后续锚点全部错位（第八十四轮）**

| 缺口 | 修复 |
|---|---|
| 计划里同时含 `delete_range` 与其他写操作时，删除会让后续段落下标前移，其余操作指向错误段落 | 执行层在**读文档之前**拦截，要求拆成两步 |
| 逐操作校验用的是计划生成时的锚点快照，不会随执行更新——校验通过但改错地方 | 同上；读回校验也救不了（它看的是刚写进去的内容） |
| 用户点了「批准」才知道会失败 | `describeImpact` 在卡片上提前说明「这份计划不会被执行」 |

**结论本身也被裁掉了（第八十三轮）**

| 缺口 | 修复 |
|---|---|
| 第八十二轮只保住了元信息字段；`warnings` 与 `verification` **不在名单里**，同样会被裁空 | 两者加入保留名单 |
| 系统提示要求模型转告 warnings / verification，裁剪却把它们删了——两边打架 | 现在能真的传到 |
| 整块原样保留会变成绕过预算的后门（`verification.checks` 可能几十条） | 改为每个元信息字段 2000 字符**保底预算**，内部仍递归裁剪 |

**裁剪把「不完整」这个事实也裁掉了（第八十二轮）**

| 缺口 | 修复 |
|---|---|
| `compactValue` 逐键消耗预算，长数组在前时 `truncated`/`remaining` 会被 `dropped` | 新增 `MUST_KEEP_KEYS`，元信息字段跳过预算检查 |
| 模型只看到笼统的 `_truncated: 结果超预算`，不知道原始结果还有多少没读 | `remaining`/`nextStart`/`total` 现在一定保留 |
| 预算极小时元信息也被裁——恰恰是最需要它的时候 | 无论预算多小都保留 |
| 普通字段不受影响（没有因此放宽预算） | 测试断言 200 段仍被裁剪 |

**工具会说了，但模型不知道该听（第八十一轮）**

| 缺口 | 修复 |
|---|---|
| 前 80 轮在工具层加了 `truncated` / `samplingWarning` / `marginWarning` / `warnings` / `verification`，**系统提示一个字都没解释** | 三条跨工具读法规则写进提示 |
| `marginWarning` 没告诉模型「以用户描述为准」 | 明确写：用户说某页空了一大块时不要盲信「未发现异常」 |
| 中文单位陷阱只在字段说明里，模型容易照搬用户数字 | 系统提示再强调一次：倍→`lineSpacingMultiple`，字符→`firstLineIndentChars` |
| 守卫只查关键词出现 | 改为匹配**解释性句子**（`truncated / remaining / nextStart` 连写 + 「表示结果不完整」） |

**空数组恒真：第三处漏网（第八十轮）**

| 缺口 | 修复 |
|---|---|
| `set_paragraph_indent` 用 `Object.keys(patch).length` 计数却不检查 0，空 patch 会走到 OOXML 写入并报「已应用 0 项并通过校验」 | 写入前拒绝 |
| 全量扫描 `checks.every(` 找到 5 处，逐个人工核对 | `emptyChecks.test.ts` 自动按函数切分，要求每处都有空数组防护 |
| 守卫只查 `emptyPatchOutcome` 名字出现——条件改 `false` 仍通过 | 改为匹配**条件与拒绝的配对**（4 种形态） |

**空补丁报告「已读回验证」（第七十九轮）**

| 缺口 | 修复 |
|---|---|
| `format_text` / `format_paragraph` 收到空 patch 时 `checks` 为空，`[].every(...)` 恒真 → 报告成功，文档一字节没动 | 写入前拒绝，返回 `SchemaValidation` 并给出可用字段 |
| `set_paragraph_layout` 的空检查在 `replaceParagraphOoxml` **之后**——虽然返回失败，文档已被无谓改过一遍 | 移到写入之前 |
| 三处拒绝逻辑各自内联 | 抽成 `emptyPatchOutcome()`，文案统一 |
| 守卫只查 `emptyPatchOutcome` 名字出现——条件改成 `false` 仍通过 | 改为匹配**条件与拒绝的配对** `if (!hasAnyField) { … emptyPatchOutcome(` |

**给「守卫本身」加守卫（第七十八轮）**

| 项 | 内容 |
|---|---|
| 「出现过 vs 被使用」已出现 **5 次**（64/67/68/73/77），靠记性防不住 | 新增 `guardQuality.test.ts`：11 个源码守卫必须至少有一处 `toMatch`/`toEqual`，纯 `toContain` 的地方须写清为何够用 |
| `truncationDisclosure` 的 `toContain("nextStart:")` 注释里写一句也能通过 | 改为匹配赋值形态 `nextStart:\s*consumedEnd` |
| `settingsLoad` 的 `toContain("settings.loadInvalid")` 同理 | 改为匹配 `t(... ? "..." : "...")` 调用形态 |
| 其余 4 处 toContain 合理（常量/能力声明） | 补注释说明为何声明式断言足够 |

**操作记录关掉侧栏就没了（第七十七轮）**

| 缺口 | 修复 |
|---|---|
| `operationLog` 只在内存，重启即清空——而它是事后唯一的回溯依据 | IndexedDB 升到 v2，新增 `operations` store；执行后落库，打开会话时读回 |
| 第七十轮刚把校验结论接进操作记录，但记录本身不持久化 | 那份信息现在能跨重启保留 |
| 删除会话 / 清除全部时若不处理 operations，隐私承诺是假的 | 两处都加 `objectStore(OPERATIONS)` 的删除与清空 |
| 守卫只查「OPERATIONS 出现过」——`transaction([...])` 里就有它 | 改为匹配**动作**：`objectStore(OPERATIONS).clear()` / `.delete(` |

**有些选择根本没被写进去（第七十六轮）**

| 缺口 | 修复 |
|---|---|
| 切换运行模式只 dispatch `runMode/set`，不更新 `settings.runModeDefault`——重启后又回到「问答」 | 切换时同时 `saveSettings` 并 dispatch |
| 启动读回设置后 `runMode` 仍是初始值，用户看到的还是默认模式 | `settings/set` 新增 `syncRunMode` 标记，启动时为 true |
| 若无条件同步，运行中改设置会冲掉用户当前的临时模式 | `syncRunMode` 只在启动时传；`SettingsPanel` 断言不传 |

**保存有代码，读取没代码（第七十五轮）**

| 缺口 | 修复 |
|---|---|
| `INITIAL_STATE.settings` 直接用 `DEFAULT_SETTINGS`，`loadSettings()` 从未在启动时调用 | `App` 挂载时读回并 dispatch |
| 用户重启 Word 后设置全丢，且没有任何提示 | 读失败时区分「没存过」与「读不出来」，后者弹提示 |
| `loadSettings` 三种失败都静默返回默认值 | 新增 `loadSettingsWithStatus()`，返回 `ok/empty/invalid/unreadable` |
| 保存成功、界面正常、下次打开也不报错——只是值回到默认 | `settingsLoad.test.ts`：必须**调用**（非 import）且 dispatch 进 store |

**历史里只有提问、没有回答（第七十四轮）**

| 缺口 | 修复 |
|---|---|
| 用户消息在发送时就落库，助手消息**只在成功路径**落库 | 新增 `persistAssistantFailure()`，catch 与提前 return 都调用 |
| 失败时只 dispatch 内存状态，历史里留下「只有提问」的记录 | 落一条带前缀「这次没能完成：」的助手消息 |
| 这正是 Word 里那条「你好」没有回复的成因 | 现在任何失败都会留下可读的原因 |

**「没调用」有两种原因，得分开说（第七十三轮）**

| 缺口 | 修复 |
|---|---|
| `exportPdf` 未调用：`export_pdf` 只有 Office.js 一条路，`getFileAsync` 失败就报错 | 增加 COM 降级路径；降级时如实说明「文件不在下载目录」 |
| `undoRecord` 未调用：服务端 README 明说只演示开启/关闭 | 注释写明「有意不接线」，等 Phase 4 的 UndoRecordScope |
| `bind` 未调用：需要用户逐文档确认，多候选返回 409 | 同上，注释写明原因 |
| `listSessions` 被判为未调用 | 守卫扫描范围从「只看执行器」扩到整个 src（诊断页在用） |
| 守卫无法区分「遗漏」与「有意为之」 | `wiringAccounted.test.ts`：未调用的方法必须在**紧邻注释**里写「有意不接线」 |

**服务端实现了，客户端从来没人调（第七十二轮）**

| 缺口 | 修复 |
|---|---|
| `BridgeClient.saveCopy()` 写好了却**从未被调用**；`exportPdf` / `undoRecord` 同样 | 新增 `backup_copy` 工具接通 `saveCopy`；另两个记录在案 |
| 根因：能力清单里没有 `ComBridge.saveCopy`，没有工具能声明依赖它 | 补进 `CapabilityId` |
| 契约要求「`documentPathUnchanged` 是验证 SaveCopyAs 无副作用的关键证据」，而 addin 从不检查 | 执行器比较两个字段，被改动时返回 warning 并说明后果 |
| 工具数 27→28，五处测试与文档同时失效 | 契约顺序、分组测试、校验用例表、选择测试、HOW-TO-USE 全部同步 |

**页边距的可靠性信号被类型错误挡住了（第七十一轮）**

| 缺口 | 修复 |
|---|---|
| `AnalyzeResult.marginConfidence` 声明成 `number`，服务端返回的是 `{top,left,right,bottom}` 对象 | 改成正确类型；这也是它从来没被读过的原因 |
| 服务端标注「右/下边距可能高估」，addin 一个字都没传给模型 | `measure_page_gaps` 现在返回 `marginConfidence` 与 `marginWarning` |
| 高估时真实留白被吞进页边距，模型看到「未发现异常」而用户明明看到留白 | 警告里明确写「以用户描述为准，改用 get_page_of_node 逐页核对」 |
| 响应类型与服务端形状不一致，编译器发现不了 | `responseShape.test.ts` 对照 Python 源文件检查字段形状 |

**声明了却没人用的字段（第七十轮）**

| 缺口 | 修复 |
|---|---|
| `OperationLogEntry.verification` 声明齐全、注释完整，**既无赋值点也无读取点**——纯死代码 | `EditPlanCard` 汇总后写入，`OperationLog` 渲染「读回校验未通过」 |
| 看起来像"操作记录里能查校验结论"，实际查不到 | 现在真的能查；关掉侧栏后这是唯一的入口 |
| `OperationResult.verification` 用的是自造简化类型，丢了 level/warnings/rollbackRecommended | 改用协议里的 `VerificationResult` |
| 死字段无人发现 | `logFields.test.ts`：每个字段必须有赋值点**和**读取点 |

**计划执行把 warnings 又丢了一次（第六十九轮）**

| 缺口 | 修复 |
|---|---|
| 第六十八轮只修了单次工具调用；**计划执行**（`planExecutor`）把每个操作重打包成 `OperationResult`，那里根本没有 `warnings`/`verification` | 两个字段加进 `OperationResult` 并在赋值处带出 |
| 用户点「批准」后看到「5 个操作全部成功」，而其中某处上标没设成 | `planExecution` 新增 `warnings`/`verificationFailures`，计划卡片分别用橙色 ⚠ 与红色列表渲染 |
| 「两个出口」第九次 | `planResultSurfaces.test.ts`：类型里声明 + 赋值处写 + state 能承载 + 卡片真渲染，四段都要通 |

**「成功了但你需要知道」从不显示（第六十八轮）**

| 缺口 | 修复 |
|---|---|
| `ToolResult.warnings` 在界面层**完全没有读取点** | `ToolTrace` 新增 ⚠ 列表渲染 |
| 这些警告包括「上标与下标互斥，已忽略 subscript」「替换后读回文本与期望不一致」——既不是成功也不是失败 | 现在逐条显示 |
| `ToolTrace` 里有一段注释声称「验证结论也要露出来」，下面却是空的 | 补上说明，指向已实现的 verification 分支 |
| 「两个出口」第八次 | `toolResultSurfaces.test.ts`：ToolResult 每个字段必须有**真实读取点**（排除注释、排除常量假条件） |

**错误建议只接进了一半界面（第六十七轮）**

| 缺口 | 修复 |
|---|---|
| 错误建议只在聊天消息里，**工具轨迹没有**——而工具失败最常见 | `ToolTrace` 也调用 `errorHintKeyOf` |
| 界面直接渲染裸错误码（`（AdapterFailure）`） | 换成可读名称（`errCode.*` 映射），无映射时保留原文而不是编造 |
| 「两个出口」第七次 | `errorSurfaces.test.ts`：所有展示错误的界面必须**调用**（不只是 import）该函数 |
| 新守卫自身有洞 | 守卫体检当场抓到：只查文件里有没有这个词，import 行也算。改为匹配真实调用 |

**错误码的用户建议有缺口（第六十六轮）**

| 缺口 | 修复 |
|---|---|
| 审计 8 个错误码，**3 个没有用户建议**：`AdapterFailure`（最常见）、`Cancelled`、`Internal` | 全部补上中英文「下一步该做什么」 |
| 守卫加上后又抓出第 4 个：`StreamError` | 同样补齐 |
| 新增错误码时会忘记加建议 | `errorHintsCoverage.test.ts`：每个抛出的错误码必须在中英文里都有 ≥15 字的建议 |
| 守卫体检扩到 10 个 | 新增「删掉 AdapterFailure 提示」变异 |

**守卫体检接入总表（第六十五轮）**

| 项 | 内容 |
|---|---|
| 体检覆盖从 5 个扩到 **9 个**守卫 | 新增 schemaContract / i18nHardcoded / reportSections / enumLabels |
| 全部 9 个都抓到了对应变异 | 没有发现新的洞 |
| `pnpm verify` 加入「守卫体检」一步 | 否则它又会变成"知道有它但从来不跑"的命令 |
| 总表新增一行 | 「守卫体检 9 个守卫有效」 |

**守卫体检：五个守卫里两个有洞（第六十四轮）**

| 项 | 内容 |
|---|---|
| 新增 `pnpm guard:probe` | 给每个静态守卫喂一个已知坏例子，看它抓不抓得到 |
| `truncationDisclosure` 有洞 | 注释里出现 "truncated" 也算披露；`.length` 被当成"披露了长度"。改为只看**键名** |
| 其余四个守卫 | 都正确抓到了对应变异 |
| 顺带修正 | 披露字段可能写在截断点**前**（problemCount 在 problems 上一行），窗口改为向前 3 行 |

**空 catch 守卫（第六十三轮）**

| 项 | 内容 |
|---|---|
| 全量重扫 6 个包的 5 处空 catch | 全部有注释解释，无新问题 |
| 新增 `silentCatch.test.ts` | 空 catch 旁边必须写 ≥8 字理由，否则失败 |
| 守卫自身有洞 | 只匹配行尾 `{`，漏掉 `catch { }` 单行写法——已修，并验证能抓到 |

**截断守卫扩到全量与 hint 覆盖（第六十二轮）**

| 缺口 | 修复 |
|---|---|
| `read_paragraphs` 只有 `total`，模型需自己算 `start+count<total` 才知道还有没有 | 新增 `truncated` / `remaining` / `nextStart`，hint 明说「不要只根据已读部分下结论」 |
| 两处 `...{hint: A}` 与 `...{hint: B}` 展开，后者覆盖前者——截断提示永远看不到 | 改成 `hints.join(" ")`，两句话都在 |
| `set_superscript` 的 `applied` 截到 100 条却不标注 | 新增 `appliedTruncated` / `appliedShown` |
| 截断守卫只查 `.slice(0,` | 扩到 `.slice(start, start+count)`、`Math.min(...limit)`、`MAX_*`；豁免须写原因 |

**给「两个出口」加守卫（第六十一轮）**

| 缺口 | 修复 |
|---|---|
| 「两个出口」问题已出现 6 次，每次都靠我下次想起来 | `knownFields.test.ts`：EditPlan 里每个 `*Known` 字段必须在**界面**和**执行层**都被读取 |
| 界面可能复用「无」的文案来渲染未知状态 | 断言未知分支必须用专门的 `plan.protectedUnknown` 键 |
| 守卫是否真的在工作 | 移除执行层检查后测试立即失败（已验证） |

**界面提示了，执行层没拦（第六十轮）**

| 缺口 | 修复 |
|---|---|
| 第五十九轮只让界面区分「无保护区」与「无法确认」，**执行层仍拿空数组当"没有保护区"** | `executePlan` 在有写操作且 `protectedRegionsKnown === false` 时直接拒绝，不执行任何修改 |
| 界面提示只是知情权，不是保护 | 执行层拦截才是；两者现在都有 |
| 只读计划被误拦的风险 | 只在有写操作时拦截，空计划照常通过 |

**「无保护区」与「无法确认」显示成同一句话（第五十九轮）**

| 缺口 | 修复 |
|---|---|
| 计划生成时保护区扫描失败 → 退化为空数组，卡片显示「保护区域：无」 | `EditPlan` 新增 `protectedRegionsKnown`（必填），扫描失败/未提供扫描函数即为 `false` |
| 界面把"不知道"渲染成"没有" | 三种情况分开：已知为空 → 「无」；已知有内容 → 列类型；未知 → 「无法确认」 |
| 用户以为没保护区风险而放心批准 | 提示里写明「执行时仍会校验，但这里没法提前告诉你」 |

**Agent 模式的版本闸门是空的（第五十八轮）**

| 缺口 | 修复 |
|---|---|
| `planIdentity()` 每次返回**当前** `observedVersion`，PolicyEngine 步骤 2「计划预期版本 ≠ 实际版本」永远不成立 | `ScopeAuthorization` 新增 `documentVersion`（必填），比对授权时版本与当前版本 |
| 文档在授权后被改动（手动编辑 / 同步）→ 旧授权仍有效，锚点已偏移 | 版本不符即拒绝并要求重新授权，理由里给出两个版本号 |
| 新字段必填，漏改一处就编译失败 | TypeScript 一次性指出全部 6 处调用点 |

**用户文档没跟上新能力（第五十七轮）**

| 缺口 | 修复 |
|---|---|
| HOW-TO-USE 的能力表没有倍行距/按字符缩进（35–37 轮新增） | 补一行，并加一段示例说明「1.5 倍」与「2 字符」分别对应哪个字段 |
| 文档里的「27 个工具」这类数字断言会过期 | `devDocs.test.ts` 用实际工具数比对，写错即失败 |
| 用户文档可能教错字段（同 Skill 文档的坑） | 缩进相关行若只提 `firstLineIndent` 即失败；讲倍行距必须提 `lineSpacingMultiple` |

**Skill 文档教错了字段（第五十六轮）**

| 缺口 | 修复 |
|---|---|
| `thesis-layout.md` 教模型用 `firstLineIndent: 2` 做「首行缩进 2 字符」——单位是磅，会写成 2 磅 | 改为 `firstLineIndentChars: 2`，并明确写「不要用 firstLineIndent」 |
| 第三十六轮修了代码，文档没跟着改 | `skillSchema.test.ts`：缩进相关行若用 `firstLineIndent` 而未用 `chars` 即失败 |
| 文档里拼错的字段名会被模型照抄 | 反引号里的标识符必须是真实工具名或 schema 字段名 |

**报告 11 节 vs 界面 7 节（第五十五轮）**

| 缺口 | 修复 |
|---|---|
| 报告第 3 节「要求集支持矩阵」界面上完全没有 | 界面新增该节（排查「为什么某功能不可用」时比能力表更直接） |
| 探针明细只进结论，界面看不到「具体哪个探针失败了」 | 界面新增「运行时探针」表（名称/状态/证据+错误码） |
| 这类"两个出口不对账"无法系统发现 | `reportSections.test.ts`：9 个报告章节逐一对应界面标题键，且中英文都有值 |

**界面上的结论也没解释（第五十四轮）**

| 缺口 | 修复 |
|---|---|
| 诊断页只显示 `Go`/`Conditional`/`No-Go` 徽章，第五十三轮加进 Markdown 的解释**没进界面** | 界面同步显示三种结论的说明 |
| 降级方案只在 Markdown 里，界面上完全看不到 | 界面加 `↩` 列表显示降级方案 |
| 两处信息量不一致无人发现 | `verdictUi.test.ts` 锁住键存在、中英文非空、三者互不相同、含可执行下一步 |

**结论只有术语，没有下一步（第五十三轮）**

| 缺口 | 修复 |
|---|---|
| 报告只写 `Go` / `Conditional` / `No-Go` 三个词，用户不知道这意味着什么 | 每个结论后跟一句人话：能正常用 / 建议先在副本上试 / 不建议在真实文档上用 |
| 三种结论的说明可能被写成同一句 | 测试断言三者互不相同 |

**修改类测试不参与结论（第五十二轮）**

| 缺口 | 修复 |
|---|---|
| `modificationTests` 完全没进 `deriveVerdict`：一次真的跑失败的写操作测试不影响 go/no-go | 失败 → blocker；未执行 → pending；已执行未判定 → pending |
| 因此"全部可用"就能得出 go，而"改了会不会坏文档"从未验证 | 现在只有修改类测试**已跑且通过**才可能 go |

**诊断结论的漏算（第五十一轮）**

| 缺口 | 修复 |
|---|---|
| 探针失败但**没带错误码**时被完全丢弃 → 报告仍可能得出「go」 | 任何非 available 的探针都记入，无错误码时写「未提供原因」 |
| COM Bridge / PDF Analyzer 探测结果只进专节，**不参与结论** | 作为 `service.*` 探针加入 `probes`，服务坏了结论必受影响 |
| 能力 id 拼错在测试里不会被发现 | 用 `as const` 保留字面量类型，拼错即编译失败 |

**Benchmark 的「没测到=通过」（第五十轮）**

| 缺口 | 修复 |
|---|---|
| `checkExpectations`：observed 缺键时 `deepEqual(undefined, undefined)` 为真 → **没测到也算通过** | 缺键直接判失败，detail 写「该项未被真正验证」 |
| 26 个用例全部跳过，但用例文件自身的一致性无人检查 | `benchmarks/test/cases.test.ts`：fixture 存在、expect 非空、键名 snake_case、同名同义 |
| benchmark 长期显示「全部跳过」 | 总表明确列出"需要真实 Word 宿主，长期跳过" |

**保护区域 fail-closed（第四十九轮）**

| 缺口 | 修复 |
|---|---|
| 自主模式 `guardDirectWrite` 在索引缺失/扫描失败时**静默跳过**保护检查 | 改为 fail-closed：返回可读理由并拒绝写入 |
| 同上，扫描用 `limit: 5000`（参考文献在文末，最易被截掉） | 改为 `query({})` |
| 编辑模式 `bibliographyParagraphIndexes` 扫描失败返回空集合（= 无保护） | 改为返回错误，上标操作取消并说明原因 |
| 空 catch 扫描 | 5 处空 catch 全部为有意的降级且已写理由；只有保护相关两处改为 fail-closed |

**截断披露的全量与守卫（第四十八轮）**

| 缺口 | 修复 |
|---|---|
| 参考文献保护扫描带 `limit:5000`，超限则后面的段落**不受保护** | 改为不带上限（索引本身有 MAX_INDEXED_PARAGRAPHS） |
| `inspect_layout` 把 OOXML 截到 2000 字符却不标注 | 增加 `ooxmlLength` / `ooxmlTruncated` |
| 这类遗漏无法系统发现 | `truncationDisclosure.test.ts`：每处 `.slice(0,` 附近必须有披露信号 |

**检索与扫描的截断披露（第四十七轮）**

| 缺口 | 修复 |
|---|---|
| `search_text` 的 `count` 是截取后的条数，25 处命中 limit=10 时只说"10 处" | 新增 `totalMatches` 与 `truncated`，hint 明说「不要只处理这些」 |
| `scan_citations` 静默只扫前 5000 个节点 | 新增 `scannedNodes` 与 `samplingWarning` |

**部分结果不能当全部（第四十六轮）**

| 缺口 | 修复 |
|---|---|
| `measure_page_gaps` 把"已分析页数"当文档总页数：`maxPages:10` 分析 30 页会报"共 10 页，未发现异常" | 分析器新增 `documentPageCount`/`analyzedPageCount`/`analyzedRange` |
| 工具不告诉模型"只分析了部分" | 新增 `samplingWarning`，detail 明确写「本次只分析了 N 页，不代表全文」 |
| `undoDocument` 新增 `truncated` 后有人漏改调用点 | `undoCallSites.test.ts` 静态守卫：每个调用文件必须提到 truncated |
| Python 侧同样口径 | 52 → 54 个用例，断言总页数不被 maxPages 缩小 |

**回滚也必须诚实（第四十五轮）**

| 缺口 | 修复 |
|---|---|
| `rollbackApplied` 忽略 `truncated`，只退一部分也报「已撤销 N 步」 | 部分回滚按**失败**报告，写明还剩多少步、要求手动检查 |
| 一步都没退成时提示「已撤销 0 步」 | 单独提示「没有可撤销的内容」 |
| 计划卡片上的撤销按钮同样忽略 truncated | 用 `log.undoPartial` 提示部分完成 |

**撤销的静默少退（第四十四轮）**

| 缺口 | 修复 |
|---|---|
| `undoDocument` 把总次数截到 100：150 步的计划只退 100 步，却报告"已撤销 100 步" | 改成每批 25 步循环，退满为止（总上限 500） |
| 中途撤销栈见底时静默停止 | 返回 `truncated`，界面提示"只退到 25/100 步" |
| Word 返回 false 时 `times` 仍报 1 | 改为 0（一步都没退成） |

**恢复操作本身可恢复（第四十三轮）**

| 缺口 | 修复 |
|---|---|
| 「恢复到执行前」直接整体替换正文，点错一次就回不来 | 恢复前先给当前正文拍快照，恢复也可以再恢复回去 |
| 备份失败会阻断恢复 | 备份失败不阻断，但在结果里如实说明"这次没有备份" |
| 备份 id 为空字符串时会显示一个空 id | 空 id 视为没备份 |
| 顺序依赖无法验证 | 抽出 `restoreWithBackup()`，用注入依赖断言「先 capture 后 restore」 |

**任务被截断时的提示（第四十二轮）**

| 缺口 | 修复 |
|---|---|
| 轮数用尽只说「任务未完成」，用户不知道下一步 | 改成「可以说『继续』…或拆成几步交代」 |
| 模型只发工具调用时，界面出现空气泡 | 按结束原因补一句兜底文案 |
| 历史里把「轮数用尽」写成「已停止」（用户没点停止） | 区分 budget / cancelled / 无回复三种原因 |
| 提示是否「可执行」无人验证 | 测试断言提示里必须含「继续」与「上限」 |

**把「验证过」与「写着」分开（第四十一轮）**

| 项 | 内容 |
|---|---|
| `pnpm verify` 增加 Python 服务测试 | 52 个用例实测通过，1.6s |
| C# 测试标注为「本环境未运行」 | `dotnet` 连配置目录都建不出来（沙箱限制），不能算通过 |
| 新增 `pnpm count` | 代码规模表由脚本生成：**255 文件 / 46,003 行**（原表手填 242 / 31,700） |
| 总表加"未包含的检查"一节 | 明确列出没跑的项与原因，而不是默认「全部通过」等于「全都验过」 |

**一条命令验证全部（第四十轮）**

| 项 | 内容 |
|---|---|
| 新增 `pnpm verify` | 依次跑单元测试 → 构建 → 端到端冒烟 → Word 内证据，打一张总表 |
| 发现文档数字算错 | PROGRESS 写着 1536 个测试，各套件相加只有 **1525**——现在由脚本求和 |
| 失败时输出定位 | 任何一项失败会打印该项最后 25 行输出，不需要再单独跑一遍 |

**嵌套 schema 审计与 range 定位（第三十九轮）**

| 缺口 | 修复 |
|---|---|
| 逐分支审计 27 个工具的 `args.X` 与 schema 属性（双向） | 顶层参数全部对齐 |
| `delete_range` 只认 `startParagraph`，声明了 `anchorId` 却不用 | 支持按锚点删除；无法解析时报 `TargetNotFound` |
| 嵌套 `rangeSchema` 三种定位无守卫 | `schemaContract.test.ts` 逐工具检查 three keys 都被读取 |

**嵌套 schema 与静默空操作（第三十八轮）**

| 缺口 | 修复 |
|---|---|
| `set_paragraph_layout` 的 schema 名（keepWithNext/keepLinesTogether）与 OOXML 实现（keepNext/keepLines）不一致 | `normalizeLayoutPatch()` 统一归一化，下游只面对一套名字 |
| 按 schema 传参时一个属性都不写入，却返回成功 | 空补丁返回 `null` 并报错；`checks.length === 0` 也算失败 |
| schema 守卫只查顶层参数，嵌套对象无保护 | `schemaContract.test.ts` 逐字段验证 `layoutSchema` 都能被识别 |
| `lineUnitBefore`/`lineUnitAfter` 无描述（模型不知道单位是行） | 补上说明 |

**左右缩进（第三十七轮）**

| 缺口 | 修复 |
|---|---|
| `leftIndent`/`rightIndent` 单位是磅，「2 字符」会写成 2 磅 | 新增 `leftIndentChars`/`rightIndentChars`，与首行缩进共用 OOXML 逻辑 |
| 三种缩进分三次写会互相覆盖（共用同一个 `<w:ind>`） | 一次性收集、只取一次元素、一次写回；测试断言只有 1 个 `<w:ind>` |
| 读回校验会对"没传的字段"误判失败 | 只校验传进来的字段 |

**首行缩进与字号对照（第三十六轮）**

| 缺口 | 修复 |
|---|---|
| `firstLineIndent` 单位是磅，「2 字符」被写成 2 磅（几乎看不出） | 新增 `firstLineIndentChars` 走 OOXML `w:firstLineChars`，并拦截 (<6 磅) |
| `<w:spacing>`/`<w:ind>` 整元素替换会清掉段前段后/左右缩进 | 改为「取出→只改目标属性→按正确位置放回」 |
| pPr 子元素顺序无保证 | 按 OOXML 顺序拼接，测试断言 spacing 在 ind 之前 |
| 模型不知道「小四 = 12 磅」 | `fontSize` 描述里内置中文字号对照表 |

**行距单位陷阱（第三十五轮）**

| 缺口 | 修复 |
|---|---|
| `lineSpacing` 单位是磅，但用户说「1.5 倍」→ 写成 1.5 磅挤成一团且返回成功 | 写入前拦截 (0,6) 区间，提示改用 `lineSpacingMultiple` |
| Office.js 无法设置倍行距 | 新增 `lineSpacingMultiple` 走 OOXML（240 twips × 倍数）+ 读回校验 |
| 整体替换 `<w:spacing>` 会清掉段前/段后 | 只改 `w:line`/`w:lineRule` 两个属性，其余保留 |
| `lineRule=exact` 被误当倍数 | 读回时按 rule 区分，单独测试 |

**Provider 选择与假 API Key 框（第三十四轮）**

| 缺口 | 修复 |
|---|---|
| 默认 `openai-compatible` 与 Gateway 实际 `sheapi` 对不上，首句话 ProviderNotFound | 设置页 Provider 改成从 Gateway 读取的下拉，模型自动跟随 |
| 检查清单无法发现「Provider ID 不存在」 | 鉴权通过后比对列表，报出配置值与可用值 |
| 设置页的 API Key 输入框从未被发出去（假设置） | 换成说明文字，删除 `loadApiKey`/`saveApiKey` |
| 导出函数不使用时无人发现 | `settingsUsage.test.ts` 增加「load*/save* 必须被引用」 |
| 单次重试对连续失败的上游不够（实测 21s 后仍失败） | 改成 3 次尝试 + 退避（300/800ms），失败消息注明已重试 |

**首跑体验与脚本编码（第三十三轮）**

| 缺口 | 修复 |
|---|---|
| 用户要自己翻隐藏目录找 64 位令牌 | `Start-Dev.ps1 -ShowToken` 打印并复制到剪贴板（`Set-Clipboard` 失败回退 `clip.exe`） |
| 普通启动不提示令牌 | 启动前同样打印 |
| 安装完加载项没说下一步 | `Install-Addin.ps1` 输出「第一次必须做：填令牌」及不做的后果 |
| 文档 4.1 只写手工命令 | 换成 `-ShowToken` 快捷方式 |
| `.ps1` 缺 BOM 会导致中文乱码（踩过两次） | `devScripts.test.ts` 3 条编码守卫 |

**首次使用鉴权检查（第三十二轮）**

| 缺口 | 修复 |
|---|---|
| 检查清单只查 `/health`（不鉴权），token 缺失时仍显示全绿 | 新增 `probeAuth()` 打 `/v1/providers`，三态返回 |
| 用户第一句话必然撞上 401 且不知道原因 | 提示直接给出 `%LOCALAPPDATA%\WordAgent\gateway.token` 路径与操作步骤 |
| 判定顺序错误会把用户带偏（报「没配模型」而非「令牌不对」） | `unauthorized` 优先于 `providers === 0`，写进测试 |
| 就绪检查用例只有 5 条 | 扩到 9 条，新增「鉴权探针」一组 |
| 上游连接超时直接失败给用户（实测约每两三次一次） | `streamChat` 连接阶段自动重试一次（只重试连接未建立类错误） |

**Word 内加载与运行证据（第三十、三十一轮）**

| 项 | 内容 |
|---|---|
| 新增 `pnpm verify:word` | 五组检查：注册表 → manifest 缓存 → 任务窗格历史 → 窗格尺寸 → **应用逻辑（IndexedDB）** |
| 实测结果 | 全部通过：manifest 缓存于 19:17:42，任务窗格 19:17:48 加载，标题「Word Agent」 |
| 任务窗格会话 | 6 次，宽 326px，高 730–760px，最长停留 766s |
| 应用逻辑证据 | IndexedDB 有真实会话 c_mx61aof4_zt0dii、documentId 指向 thesis-30p.docx、一条 user 消息「你好」 |
| 仍不能证明 | 每块 UI 元素显示正确（但会话/文档身份/消息落库已证明整条链跑通） |

**诊断页国际化（第二十九轮）**

| 缺口 | 修复 |
|---|---|
| 诊断页 24 处硬编码中文（英文用户在最需要帮助时看不懂） | 全部走 i18n，中英文补齐 |
| 同一概念「(未保存文档)」两处写法不一致 | 统一走同一个 key |
| i18n 守卫把诊断页排除在外（"给开发者看的"这个判断是错的） | 纳入扫描范围，并把理由写进注释 |

**命令页死代码与双向对账（第二十八轮）**

| 缺口 | 修复 |
|---|---|
| `commands.ts` 两个 `associate` 从未被 manifest 引用 | 删除，改为说明性注释 |
| 有人在隐藏页里改 hash 试图切任务窗格（无效路径） | 文件头写明"命令页没有 UI"这个约束 |
| 这类错配无法被发现 | `manifest.test.ts` 双向对账 FunctionName ↔ associate |

**硬编码中文清理（第二十七轮）**

| 缺口 | 修复 |
|---|---|
| 28 处界面文字硬编码中文（英文界面会显示中文） | 全部走 i18n，中英文补齐 |
| `planDiff`/`planImpact` 返回拼好的中文 | 模块内直接调 `t()` |
| 这类遗漏无法被发现 | `i18nHardcoded.test.ts` 扫 13 个组件，例外清单必须写原因 |

**协议枚举的界面标签（第二十六轮）**

| 缺口 | 修复 |
|---|---|
| 计划状态徽章显示 `proposed`/`rolled_back` | `planStatus.*` i18n |
| 事务状态只配了 5 个颜色，另 7 个显示英文 | `Record<TransactionState, …>` 覆盖全部 12 个 |
| 操作记录显示操作数而非撤销步数 | 改显示 `undoSteps` |
| 这类遗漏无法被发现 | `enumLabels.test.ts`，状态清���从协议迁移表推导 |

**待批准状态与连接诊断（第二十五轮）**

| 缺口 | 修复 |
|---|---|
| 计划里待批准的操作显示成红色"Internal：无结果" | `ToolTraceEntry` 增加 `planned`，`trace/finish` 支持显式状态 |
| 五个状态标签直接渲染英文枚举 | 中英文标签 |
| 连接失败只显示 "fetch failed"（丢掉 cause） | `describeFetchFailure()` 拼接逐层 cause 的 code |
| 真实上游瞬时故障被发现 | 冒烟测试暴露，故障恢复后 9 项全通过 |

**视图类工具分类（第二十四轮）**

| 缺口 | 修复 |
|---|---|
| `goto_page` / `scroll_window` / `toggle_ribbon` 被当成写操作 | 新增 `VIEW_ONLY_TOOLS`，`isMutatingTool` 改为"有副作用且不在视图名单" |
| "跳到第 5 页"要弹修改计划 | 不再需要批准 |
| 计划里的"修改 N 处"把跳页算进去 | 不再计入 |

**端到端冒烟（第二十三轮）**

| 项 | 内容 |
|---|---|
| 新增 `pnpm smoke`（`tools/dev/Smoke-Test.mjs`） | 10 项检查，覆盖健康/鉴权/完整对话+工具调用/错误归一化 |
| 实测结果 | 全部通过，真实供应商 deepseek-v4-pro，耗时约 13s |
| 验证了什么 | Gateway → Provider → SSE → tool-call 解析 → 参数重组，整条链路通 |
| 仍未验证 | Office.js 侧在真实 Word 里的行为（需要人打开 Word） |

**设置项清理与守卫（第二十二轮）**

| 缺口 | 修复 |
|---|---|
| `snapshotRetentionDays` / `snapshotDiskLimitMb` 仍留在 Settings 类型里 | 删除（属于 Gateway），旧 localStorage 值静默丢弃 |
| `telemetry` 是类型里的死字段（产品无遥测） | 删除 |
| 这类假开关无法被现有测试发现 | 新增 `settingsUsage.test.ts`：每个字段必须在设置页之外被读一次 |

**设置项真实性与恢复提示（第二十一轮）**

| 缺口 | 修复 |
|---|---|
| 「持久化快照」开关从未被读取（隐私问题） | `persistSnapshots:false` 时完全跳过快照采集 |
| 保留天数 / 磁盘上限只存本地，从未发给 Gateway | 换成只读展示 Gateway 的真实统计 |
| `undoLastPlan` 仍按操作数撤销（第二十轮漏掉的入口） | 改用 `execution.undoSteps` |
| 失败消息的"怎么恢复"三个分支不一致 | 统一走 `recoveryNoteOf()` |

**撤销步数与影响范围（第二十轮）**

| 缺口 | 修复 |
|---|---|
| `format_text` 改 12 段，撤销只退 1 段 | 引入独立 `undoSteps` 口径（写入次数 ≠ 操作数） |
| 失败回滚同样只退一部分 | `rollbackApplied` 改用 `sumUndoSteps` |
| `describeImpact` 显示"修改 1 处"实际改 12 段 | 按受影响段落数统计（`ui/planImpact.ts`） |
| `data.applied` 语义在两类工具里不同 | `undoStepsOf` 只认 number，对象一律按 1 |

**修改对照与输入提示（第十九轮）**

| 缺口 | 修复 |
|---|---|
| `DiffView` 读 `newText`/$`oldText`，真实参数叫 `text` | 对照区域从未渲染，现已修正 |
| 删除操作完全没有对照 | 显示将被删的段落原文（最多 20 段） |
| 格式操作硬造文本对照会误导 | 明确不生成 |
| Ctrl+Enter 发送无任何提示 | 输入框下方加一行小字 |
| 对照逻辑埋在组件里不可测 | 抽成 `ui/planDiff.ts` 纯函数 + 13 个用例 |

**节点类型完整性（第十八轮）**

| 缺口 | 修复 |
|---|---|
| `nodeTypeSchema` 十种，索引只产出七种 | section 写入索引；equation/image/revision 给出替代方案 |
| 模型按未索引类型查询会误判"文档没有" | `UNINDEXED_NODE_TYPES` 在零命中时返回具体替代工具 |

**删除护栏与高风险清单（第十七轮）**

| 缺口 | 修复 |
|---|---|
| `delete_range` 无范围上限（可删整篇） | 单次最多 50 段，超出时给出拆分建议 |
| 越界删除是"删一半才发现" | 删除前在索引上校验范围 |
| `HIGH_RISK_TOOLS` 七条里六条是幻影工具 | 只列真实工具，并加测试保证与工具集不漂移 |
| 两处旧测试断言幻影工具 | 改用真实工具名 `delete_range` |

**错误提示（第十六轮）**

| 缺口 | 修复 |
|---|---|
| 22 个错误码只有技术消息，没有下一步 | 新增 `ui/errorHints.ts`，码 → 可执行建议 |
| 硬编码中文会让英文用户看到中文 | 走 i18n，两种语言都补 |
| 未知错误码可能被编造建议 | 字典里没有就返回 null |
| 建议措辞无人保障 | 9 个用例，含 3 条措辞质量断言 |

**Schema 契约（第十五轮）**

| 缺口 | 修复 |
|---|---|
| 9 个 schema 参数在执行器里被忽略 | 4 个实现（caseSensitive / includeBibliography / includeFormat / read_node OOXML）+ 路径与端点参数 |
| 7 个参数无法在任务窗格实现 | 从 schema 删除，描述里说明限制 |
| `read_paragraphs` 每次调用重读整篇文档 | 改用已建好的索引 |
| 默认值与 spec 不符（maxDepth 6 vs 3、limit 20 vs 50） | 对齐 |
| 这类问题无法被现有测试发现 | 新增 `schemaContract.test.ts` 静态守卫 |

**检索质量（第十四轮）**

| 缺口 | 修复 |
|---|---|
| `search_text` 只做单串精确子串匹配 | 多词 AND + NFKC 归一化 + 去空格重试 |
| spec 声明的 `chapterPath`/`nodeType` 被忽略 | 两个过滤条件真的生效 |
| 零命中时无任何提示 | 返回 `scanned` 与可操作的 `hint` |
| 命中按文档顺序返回 | 按相关度排序（完整短语 > 词覆盖 > 短段落） |

**大文档与警告可见性（第十三轮）**

| 缺口 | 修复 |
|---|---|
| 索引写死 500 段，超出部分静默消失 | 上限提到 2000 段（`MAX_INDEXED_PARAGRAPHS`），仍超出时给出明确警告 |
| `snapshotWarnings` 存进 store 但从未渲染 | 顶部横幅显示（最多 2 条 + "另有 N 条"） |
| 截断警告的措辞没有保障 | 抽成 `paragraphLimitWarning` 纯函数并测措辞 |

**试运行与自主模式闸门（第十二轮）**

| 缺口 | 修复 |
|---|---|
| 27 个工具都支持 dryRun，但无入口 | 计划卡片新增「试运行」，整份计划预演不写文档 |
| 试运行会拍快照/记日志/推进版本 | 显式跳过那四件事（前提不成立） |
| 自主模式直接执行绕过 PolicyEngine | 新增 `guardDirectWrite`：版本 + 参考文献区检查 |
| 失败消息与成功消息共用「重新生成」 | 失败显示「重试」 |

**恢复到执行前（第十一轮）**

| 缺口 | 修复 |
|---|---|
| 失败消息承诺"可恢复到该快照"但无此按钮 | `OperationLog` 新增「恢复到执行前」，仅在真有快照时显示 |
| `snapshotId` 从未传给 UI | 从 `ExecutionResult` 一路带到 `OperationLogEntry` |
| 快照存的是整份 docx，而 Office.js 无法用 docx 还原文档 | 改存正文 OOXML，恢复走 `body.insertOoxml("Replace")` |
| 恢复是破坏性操作但无确认 | 对话框写明"仅正文，页眉页脚/脚注/批注不还原" |
| 恢复后索引失效 | 成功后重建索引并重置会话 |

**清单与功能区（第十轮）**

| 缺口 | 修复 |
|---|---|
| 「诊断」按钮打开的是聊天界面 | 独立 `TaskpaneId` + `?tab=diagnostics` 深链 |
| 「了解更多」指向从未发布的文件（404） | 新增 `public/support.html` 排查指南 |
| manifest 错误无法被任何测试发现 | 新增 10 个校验用例（resid 完整性、URL 存在性、PNG 尺寸） |

**启动与首次使用（第九轮）**

| 缺口 | 修复 |
|---|---|
| Office.js 加载失败时白屏 15 秒 | `officeScriptLoaded()` 检测脚本是否到位，缺则立刻返回 |
| 错误码笼统（OfficeNotReady） | 新增 `OfficeScriptMissing`，文案给出网络/代理排查方向 |
| React 挂载前 #root 为空 | 同步写入加载指示（转圈 + "正在连接 Word…"） |
| 启动失败只写纯文本 | 渲染失败页：可读原因 + 可复制的堆栈 + 下一步 |
| 新用户不知要先启动 Gateway | 空对话显示首次使用检查清单；就绪时整块隐藏 |
| 不在 Word 中仍尝试建索引 | 直接跳过，避免两条横幅叠在一起 |

**知识注入 / Skill（第八轮）**

| 缺口 | 修复 |
|---|---|
| 三份中文排版 Skill 从未被读取 | 用 Vite `?raw` 构建期内联，`agent/skills.ts` 解析并注入系统提示 |
| 任务窗格无法读盘 | 给 `@word-agent/extensions` 加 `./skills` 子路径，指向不依赖 node:fs 的 `browser.ts` |
| 所有 Skill 一次性注入会挤爆上下文 | 按用户消息匹配触发词，最多 2 份、单份 6000 字符 |
| Skill 坏掉时静默失效 | 诊断页新增 Skill 自检（加载清单 + 解析错误） |

**提示注入检测（第七轮）**

| 缺口 | 修复 |
|---|---|
| 系统提示声称"文档不可信"但无任何检测 | 新增 `packages/intel/src/security/injection.ts`，五类中英双语规则 |
| 用户不知道文档里藏着攻击文本 | 工具痕迹显示红色警告块 + 原文片段 |
| 先裁剪再扫描会漏掉第 41 条里的注入 | 扫描在裁剪**之前**，且扫原始内容 |
| 模型可能把注入当指令 | 警告写进工具结果内部（`injectionWarning`），紧贴可疑内容 |

**上下文预算（第六轮）**

| 缺口 | 修复 |
|---|---|
| 工具结果无上限进入上下文 | 新增 `agent/contextBudget.ts`，四处 `JSON.stringify` 全部改为 `compactToolResult` |
| `budgetContext` 从未被调用 | 按同样的优先级原则实现工具结果版本（错误永不裁剪） |
| 裁剪后可能是非法 JSON | 递归裁剪结构而不是截断序列化字符串 |
| 用户不知道结果被裁剪 | 工具痕迹显示"结果过大已裁剪"，模型看到 `_truncated` |
| 预算为 0 时崩溃 | 兜底为空对象 |

**失败回滚与快照（第五轮）**

| 缺口 | 修复 |
|---|---|
| 失败时把文档留在半改状态 | `executePlan` 在三个失败点都回滚（执行失败 / 取消 / 未知工具） |
| `EncryptedSnapshotStore` 从未被调用 | 挂到 Gateway，新增 6 个快照路由 |
| 所有 writer 都设 `rollbackRecommended` 但没人执行 | 用 `Document.undo(times)` 真正回滚 |
| 校验失败时错误消息是空的 | `verificationFailure()` 给出具体差异 |
| 未知工具中止时跳过回滚 | 补上回滚分支 |

**会话历史（第四轮）**

| 缺口 | 修复 |
|---|---|
| `idb` 在依赖里但从未被 import | 新增 `state/sessionStore.ts`（IndexedDB） |
| 关掉任务窗格聊天记录全丢 | 发消息时自动落库，重开后可从「历史」恢复 |
| 无新建/重命名/删除 | 三项齐全；删除时会话与消息在同一事务里删 |
| 无"清除历史"（计划 9.2 要求） | 新增一键擦除 + 二次确认对话框 |
| 流式回复无法正确落库 | 单独累积 `assistantText`（dispatch 异步，读 state.chat 是旧快照） |

**安全闸门（第三轮）**

| 断点 | 修复 |
|---|---|
| `executePlan` 从不调用 `PolicyEngine` | 新增 `agent/policyGate.ts`，逐操作跑九步判定 |
| `checkWritable()` 从未被调用 | 改为 `refresh()` + 引擎的版本/身份判定 |
| 计划生成后文档被改仍会执行 | `DenyDocumentMismatch` 拦下，报错区分"换文档"与"内容变了" |
| 保护区域从未被执行层检查 | 引擎第 6 步命中 `p_N` 即拒绝 |
| 无 sessionTracker 时跳过校验 | 改为失败关闭（拿不到状态 ≠ 状态没问题） |
| 用户手动改文档后索引不刷新 | 每次发送前 `refresh()` 比对版本，变了才重建 |
| `plan.protectedRegions` 永远是空数组 | `toolLoop` 生成计划时扫出参考文献区填进去 |

**跨进程（第二轮）**

| 断点 | 修复 |
|---|---|
| PDF Analyzer 从未被调用 | `measure_page_gaps` 走完整链路：导出 → base64 → 分析 → 筛选异常页 |
| PDF 默认端口对不上（0 vs 5180） | Python 侧默认改 5180，与加载项一致 |
| Word Bridge 三个端点闲置 | `/doc/format`、`/doc/measure`、`/doc/omath` 接入工具路由（COM 优先 + OOXML 降级） |
| 服务凭证无处填写 | 设置页新增 Bridge / PDF Analyzer 两组，带真实探活与「重新检测」 |
| 能力矩阵缺服务条目 | 诊断时写入 `ComBridge.*` 与 `PdfAnalyzer.*` |
| `measure_page_gaps` schema 与实现不符 | 换成实现真正支持的参数（`fromPage`/`toPage`/`maxPages`/`minGapPt`） |
| 诊断报告 `pdfAnalyzer` 永远 null | 新增探针，可达记版本、不可达记原因 |

## 阻塞项

**无代码阻塞。** 唯一剩余的是真机验证，需要普通桌面会话：

1. 在 Word 中侧载加载项并运行诊断页（`tools/phase0/Run-Phase0.ps1` 已封装全流程）；
2. 在普通桌面会话运行 `WordBridge.exe` 验证 ROT 与 7 个 COM 端点；
3. 在干净 VM 上执行 `installer/Install.ps1` 验证一键安装。

## 快速验证命令

```powershell
pnpm verify                                                          # 一条命令跑完所有验证并打总表
pnpm count                                                           # 代码规模（写进本文档的那张表）
pnpm guard:probe                                                     # 守卫体检：给每个守卫喂一个坏例子
pnpm -r run test                                                      # 1709 TS 测试（分套件跑）
pnpm smoke                                                            # 10 项端到端检查（需 Gateway 在跑）
pnpm verify:word                                                      # 5 项 Word 内加载 + 应用逻辑证据（先关掉 Word）
powershell -ExecutionPolicy Bypass -File tools/dev/Test-Services.ps1  # 52 C# + 52 Python
powershell -ExecutionPolicy Bypass -File tools/phase0/Probe-WordCom.ps1  # 10 项 COM 真机探测
powershell -ExecutionPolicy Bypass -File installer/Install.ps1 -WhatIf   # 安装预演
powershell -ExecutionPolicy Bypass -File installer/Build-Package.ps1     # 产出发布包
```