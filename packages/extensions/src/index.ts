/**
 * @word-agent/extensions —— Phase 6 的可扩展能力层。
 *
 * 三块能力共享同一条原则：**默认拒绝**。
 * - Skill：allowedTools 为空 = 什么都不能调；imported 默认清空权限。
 * - 记忆：document 作用域必须带 documentHash，否则换文档后会污染。
 * - MCP：allowedTools 为空 = 一个工具都不暴露；canAccessDocument 默认 false。
 *
 * 这个包是宿主侧（Node）包，允许使用 node:fs / node:child_process / better-sqlite3。
 * 纯逻辑部分（解析、校验、打分、内容扫描）与 IO 分离，可以独立测试。
 */
export * from "./skills/index.js";
export * from "./memory/index.js";
export * from "./mcp/index.js";
export * from "./shared/text.js";
