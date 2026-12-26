import { describe, expect, it } from "vitest";
import { sumUndoSteps, undoStepsOf, type OperationResult } from "./planExecutor.js";

/**
 * 撤销步数的统计口径。
 *
 * 这里错了的后果非常具体：一个 `format_text` 带 12 个锚点会做 12 次
 * `Word.run` 写入——也就是 12 个撤销步。如果按"操作数"（1）去撤销，
 * 只会退掉最后一段，剩下 11 段留在文档里，而用户以为已经全部撤回。
 */

describe("undoStepsOf", () => {
  it("data.applied 是数字时按它算（合并多次写入的工具）", () => {
    expect(undoStepsOf({ data: { applied: 12 } })).toBe(12);
  });

  it("data.applied 是对象时按 1 算（format_text 的 applied 是格式对象，不是数量）", () => {
    // format_text 返回 { before, applied: { bold: true } } —— 这里 applied 是"应用了什么"。
    expect(undoStepsOf({ data: { before: {}, applied: { bold: true } } })).toBe(1);
  });

  it("没有 data 时按 1 算", () => {
    expect(undoStepsOf({})).toBe(1);
    expect(undoStepsOf({ data: null })).toBe(1);
    expect(undoStepsOf({ data: undefined })).toBe(1);
  });

  it("非法数字（NaN / Infinity / 负数）一律按 1 兜底", () => {
    expect(undoStepsOf({ data: { applied: Number.NaN } })).toBe(1);
    expect(undoStepsOf({ data: { applied: Number.POSITIVE_INFINITY } })).toBe(1);
    // 负数会被 Math.max(1, …) 拉到 1
    expect(undoStepsOf({ data: { applied: -5 } })).toBe(1);
  });

  it("零按 1 算（成功执行至少产生一步）", () => {
    expect(undoStepsOf({ data: { applied: 0 } })).toBe(1);
  });
});

describe("sumUndoSteps", () => {
  const ok = (undoSteps?: number): OperationResult => ({
    operationId: "o",
    tool: "t",
    ok: true,
    durationMs: 1,
    ...(undoSteps !== undefined ? { undoSteps } : {}),
  });
  const fail: OperationResult = { operationId: "f", tool: "t", ok: false, durationMs: 1 };

  it("成功操作的步数相加", () => {
    expect(sumUndoSteps([ok(3), ok(4)])).toBe(7);
  });

  it("失败的操作不计入（它没有产生写入）", () => {
    expect(sumUndoSteps([ok(2), fail, ok(1)])).toBe(3);
  });

  it("失败结果自带 undoSteps（部分写入）也不在 sumUndoSteps 里重复计", () => {
    const partialFail: OperationResult = { operationId: "f", tool: "t", ok: false, durationMs: 1, undoSteps: 3, partial: true };
    expect(sumUndoSteps([ok(2), partialFail])).toBe(2);
  });

  it("成功但没记 undoSteps 时按 1 算（保守）", () => {
    expect(sumUndoSteps([ok(), ok()])).toBe(2);
  });

  it("空数组为 0", () => {
    expect(sumUndoSteps([])).toBe(0);
  });
});
