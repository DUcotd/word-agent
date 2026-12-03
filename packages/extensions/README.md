# @word-agent/extensions

Phase 6 的可扩展能力层：Markdown Skills、记忆、MCP 客户端。

三块能力共享同一条原则：**默认拒绝**。

| 模块 | 默认行为 |
|---|---|
| Skill | `allowedTools` 为空 = 什么都不能调；`imported` 来源在进注册表前就被清空权限 |
| 记忆 | `document` 作用域必须带 `documentHash`，否则拒绝写入（否则换文档后会污染） |
| MCP | `allowedTools` 为空 = 一个工具都不暴露；`canAccessDocument` 缺省 false |

## 目录

```
src/
  shared/text.ts        分词 / 关键词得分 / 余弦相似度（Skills 与记忆共用）
  skills/
    types.ts            SkillManifest / 权限枚举
    parse.ts            YAML frontmatter 子集解析 + 校验 + imported 策略
    loader.ts           目录加载（只读一层，跳过或抛出非法文件）
    registry.ts         注册表、关键词匹配、authorize 白名单
    policy.ts           与 @word-agent/protocol 的 PolicyDecision 对接
  memory/
    database.ts         better-sqlite3 打开/建表/行映射
    store.ts            add / search / forget / purgeDocument / purgeAll / stats
  mcp/
    transport.ts        stdio NDJSON JSON-RPC 传输（自己实现，不依赖 MCP SDK）
    documentGuard.ts    文档内容泄漏检测（去空白比较 + 文档键名）
    client.ts           initialize / tools/list / tools/call
    registry.ts         多服务注册、白名单暴露、调用前二次把关
skills/                 三个示例 Skill（citation-formatting / thesis-layout / page-diagnosis）
```

## 依赖说明

- **better-sqlite3**：已安装（13.2.0），使用其自带的 `win32-x64.node` 预编译二进制，
  未运行 node-gyp。`pnpm-workspace.yaml` 里显式写了 `allowBuilds.better-sqlite3: false`
  以表达"不编译、用预编译包"这一决定。
- **MCP**：没有引入 `@modelcontextprotocol/sdk`，自己实现了 stdio JSON-RPC 的最小协议
  （initialize / notifications/initialized / tools/list / tools/call）。
- **YAML**：没有引入 `yaml` 包，只解析 Skill 需要的三种写法（标量、块列表、行内数组），
  其余写法明确报错而不是猜。

## 已知边界（未真机验证）

- MCP 只实现 stdio 传输，**未实现** HTTP/SSE 传输。
- MCP 协议版本写死为 `2024-11-05`，不做版本协商。
- 记忆的向量检索是**内存内全表扫描**；条目量级假设为"每人几百条"。
  超过 ~1 万条时应改用 sqlite-vec 或外部向量库（当前未做）。
- 与真实第三方 MCP 服务（文件系统、GitHub 等）的互通**未验证**，
  测试用的是本仓库的 fixture 服务端（`src/testing/fixtureServer.mjs`）。
