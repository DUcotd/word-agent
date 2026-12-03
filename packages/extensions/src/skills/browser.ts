/**
 * 浏览器可用的 Skill 模块。
 *
 * 为什么单独一个入口而不是复用 index.ts：index 里的 loader 依赖 node:fs，
 * 而任务窗格跑在 WebView2 里没有文件系统。整包导入会让 Vite 试图打包 node:fs
 * 并直接构建失败。
 *
 * 这里只导出**纯逻辑**：解析、校验、注册、权限匹配。
 * 读取文件那一步由宿主侧（Gateway / Host）负责，或者用打包进来的内置 Skill。
 */

export * from "./types.js";
export * from "./parse.js";
export * from "./registry.js";
export * from "./policy.js";
