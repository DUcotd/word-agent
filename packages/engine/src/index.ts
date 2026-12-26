/**
 * 引擎层公共出口（M2 内核）：策略与策略闸门、计划构建/展示/授权、
 * 上下文预算与检索、文档对话、工具循环、计划执行与 Skill。
 *
 * 只导出具名符号；调用方不需要知道内部文件划分。
 * 本包 browser-safe：不依赖 node:*、React、Office.js、IndexedDB 或 fetch。
 */

export * from "./policy/policyEngine.js";
export * from "./policy/policyGate.js";
export * from "./plan/planBuilder.js";
export * from "./plan/authorization.js";
export * from "./plan/planImpact.js";
export * from "./plan/planDiff.js";
export * from "./context/contextBudget.js";
export * from "./context/roundAggregator.js";
export * from "./context/search.js";
export * from "./context/pageCoverage.js";
export * from "./agent/toolLoop.js";
export * from "./chat/documentChat.js";
export * from "./execution/planExecutor.js";
export * from "./skills/index.js";
