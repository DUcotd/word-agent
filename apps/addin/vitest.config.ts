import { defineConfig } from "vitest/config";

/**
 * 单元测试配置。
 *
 * 默认 environment 用 node：纯逻辑单测（能力矩阵、报告生成、i18n、SSE 解析、OOXML 补丁、
 * Markdown 消毒）不需要 DOM。
 *
 * M3 起增加组件 DOM 行为测试（*.test.tsx）：需要 DOM 的文件在首行写
 * `// @vitest-environment jsdom`。jsdom 只验证"用户看到什么、点击后调用哪个端口"，
 * 不冒充 Office.js 真机——Word 宿主行为仍以桌面 Word 验收为准。
 */
export default defineConfig({
  test: {
    environment: "node",
    include: ["src/**/*.test.ts", "src/**/*.test.tsx"],
    reporters: ["default"],
  },
});
