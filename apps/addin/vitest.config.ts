import { defineConfig } from "vitest/config";

/**
 * 单元测试配置。
 *
 * environment 用 node：本包的单测只覆盖纯逻辑（能力矩阵、报告生成、i18n、SSE 解析、
 * OOXML 补丁、Markdown 消毒），不挂载 React 组件树——Office.js 的 DOM 依赖无法在
 * jsdom 里真实复现，用假 DOM 测出来的"通过"没有意义（见计划 8.6：mock 不能替代真机验收）。
 */
export default defineConfig({
  test: {
    environment: "node",
    include: ["src/**/*.test.ts"],
    reporters: ["default"],
  },
});
