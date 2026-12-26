import { describe, expect, it } from "vitest";
import {
  rollbackApplied,
  type PlanExecutionContext,
  type PlanExecutionRuntime,
  type UndoOutcome,
} from "./planExecutor.js";

/**
 * 回滚是「失败时我们能撤回」这句承诺的兑现。
 *
 * 它最危险的失败方式不是抛异常，而是**只撤回一部分却报告成功**——
 * 用户看到"已回滚"就去检查别的地方了，剩下没退的改动留在文档里。
 *
 * M2 之后 Word 的撤销栈通过 runtime.undo 端口注入；这里用可控的假端口
 * 验证三种口径，真实的 undoDocument/Office.js 交互留给 addin 的 rollback.test.ts。
 */

const CTX: PlanExecutionContext = { host: { readOnly: false } };

function runtimeReturning(outcome: UndoOutcome | Error, calls: number[] = []): Pick<PlanExecutionRuntime, "undo"> {
  return {
    async undo(times) {
      calls.push(times);
      if (outcome instanceof Error) throw outcome;
      return outcome;
    },
  };
}

describe("rollbackApplied", () => {
  it("能退满时报告成功与实际步数", async () => {
    const calls: number[] = [];
    const result = await rollbackApplied(CTX, 30, runtimeReturning({ ok: true, times: 30, requested: 30, truncated: false }, calls));
    expect(result.ok).toBe(true);
    expect(result.message).toContain("30");
    expect(calls).toEqual([30]);
  });

  it("只能退一部分时报告失败，并说明还剩多少（不能给让人安心的结论）", async () => {
    // 只够退 25 步，请求 100 步。
    const result = await rollbackApplied(CTX, 100, runtimeReturning({ ok: true, times: 25, requested: 100, truncated: true }));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("25/100");
    expect(result.message).toContain("75");
    expect(result.message).toContain("手动检查");
  });

  it("一步都退不了时报失败（不是成功 0 步）", async () => {
    const result = await rollbackApplied(CTX, 10, runtimeReturning({ ok: false, times: 0, requested: 10, truncated: true }));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("没有可撤销");
  });

  it("Word 返回 ok=false 且未截断时同样报告没有可撤销内容", async () => {
    const result = await rollbackApplied(CTX, 5, runtimeReturning({ ok: false, times: 5, requested: 5, truncated: false }));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("没有可撤销");
  });

  it("撤销 API 不存在时把原始提示透传（让用户改用 Ctrl+Z）", async () => {
    const result = await rollbackApplied(CTX, 5, runtimeReturning(new Error("当前 Word 版本不支持 Document.undo，需要 WordApiDesktop 1.4")));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("WordApiDesktop 1.4");
  });
});
