import { describe, expect, it, afterEach } from "vitest";
import { rollbackApplied } from "./planExecutor.js";

/**
 * 回滚是「失败时我们能撤回」这句承诺的兑现。
 *
 * 它最危险的失败方式不是抛异常，而是**只撤回一部分却报告成功**——
 * 用户看到"已回滚"就去检查别的地方了，剩下没退的改动留在文档里。
 *
 * 这里用假的 Word 全局对象控制"能退几步"，验证三种情况的口径。
 */

function installFakeWord(undoableSteps: number): { calls: number[] } {
  const calls: number[] = [];
  let remaining = undoableSteps;
  (globalThis as unknown as { Word: unknown }).Word = {
    run: async (batch: (context: unknown) => Promise<unknown>) =>
      batch({
        document: {
          undo: (times?: number) => {
            const n = times ?? 1;
            calls.push(n);
            if (remaining <= 0) return { value: false };
            remaining -= n;
            return { value: true };
          },
        },
        sync: async () => undefined,
      }),
  };
  return { calls };
}

afterEach(() => {
  delete (globalThis as unknown as { Word?: unknown }).Word;
});

describe("rollbackApplied", () => {
  it("能退满时报告成功与实际步数", async () => {
    installFakeWord(100);
    const result = await rollbackApplied({} as never, 30);
    expect(result.ok).toBe(true);
    expect(result.message).toContain("30");
  });

  it("只能退一部分时报告失败，并说明还剩多少（不能给让人安心的结论）", async () => {
    // 只够退 25 步，请求 100 步。
    installFakeWord(25);
    const result = await rollbackApplied({} as never, 100);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("25/100");
    expect(result.message).toContain("75");
    expect(result.message).toContain("手动检查");
  });

  it("一步都退不了时报失败（不是成功 0 步）", async () => {
    installFakeWord(0);
    const result = await rollbackApplied({} as never, 10);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("没有可撤销");
  });

  it("撤销 API 不存在时把原始提示透传（让用户改用 Ctrl+Z）", async () => {
    (globalThis as unknown as { Word: unknown }).Word = {
      run: async (batch: (context: unknown) => Promise<unknown>) => batch({ document: {}, sync: async () => undefined }),
    };
    const result = await rollbackApplied({} as never, 5);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("WordApiDesktop 1.4");
  });
});
