/**
 * 语义工具包出口：工具定义、注册表、校验与执行管线。
 *
 * 只导出具名符号（契约 0 节）。适配器实现由 addin 注入，本包不含任何 Office.js 依赖。
 *
 * **浏览器安全边界**：这里导出的所有模块都必须能在浏览器里运行。
 * 依赖 node:fs / node:os / node:crypto 的模块（例如加密快照存储）**不能**出现在这个 barrel 里——
 * 一旦出现，任何 import 本包的浏览器代码都会在打包时解析到 `__vite-browser-external` 而失败。
 * 那类模块通过子路径导出：`@word-agent/tools/snapshots`。
 */

export * from "./ports.js";
export * from "./specs/readTools.js";
export * from "./specs/textTools.js";
export * from "./specs/layoutTools.js";
export * from "./specs/comTools.js";
export * from "./specs/pageTools.js";
export * from "./registry.js";
export * from "./validate.js";
export * from "./pipeline/editPipeline.js";
