import { defineConfig } from "vitest/config";

/**
 * 覆盖率门槛 85%：与 INTERFACES.md 的测试要求一致。
 * 排除纯类型文件与测试夹具，避免用"空文件"稀释分母。
 */
export default defineConfig({
  test: {
    include: ["src/**/*.test.ts"],
    // 真实 stdio 子进程测试需要更长的默认超时（Node 启动 + 握手）。
    testTimeout: 20000,
    hookTimeout: 20000,
    coverage: {
      provider: "v8",
      reporter: ["text", "json-summary"],
      include: ["src/**/*.ts"],
      exclude: ["src/**/*.test.ts", "src/testing/**", "src/**/index.ts", "src/**/*.d.ts"],
      thresholds: { statements: 85, branches: 75, functions: 85, lines: 85 },
    },
  },
});
