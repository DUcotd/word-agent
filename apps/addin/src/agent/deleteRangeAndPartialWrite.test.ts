import { describe, expect, it } from "vitest";
import { mergeOutcomesForTest, resolveDeleteRange } from "./toolExecutor.js";

/**
 * 这一组测试刻意放在**不 import ChatPanel** 的文件里。
 *
 * toolExecutor.test.ts 引了 ChatPanel（TSX），在没有打包器的纯 Node 环境下加载不了；
 * 而下面这些是纯逻辑（范围解析、写入明细汇总），必须能独立跑起来。
 */

describe("resolveDeleteRange：策略层与执行层共用同一份范围解析", () => {
  /*
   * 之前两处各写一遍：保护检查看的是"顶层锚点"，删除执行的是 range 里的区间。
   * 两边解析不一致，就会出现"检查通过的 A 范围"与"实际删掉的 B 范围"。
   */
  it("startParagraph / endParagraph 是闭区间", () => {
    expect(resolveDeleteRange({ startParagraph: 5, endParagraph: 9 })).toEqual({
      ok: true,
      targets: { start: 5, end: 9 },
    });
  });

  it("只给 startParagraph 时按单段处理", () => {
    expect(resolveDeleteRange({ startParagraph: 3 })).toEqual({ ok: true, targets: { start: 3, end: 3 } });
  });

  it("anchorId 解析成段落下标", () => {
    expect(resolveDeleteRange({ anchorId: "p_7" })).toEqual({ ok: true, targets: { start: 7, end: 7 } });
  });

  it("锚点无法解析时报 TargetNotFound（不能静默当作第 0 段）", () => {
    const result = resolveDeleteRange({ anchorId: "t_1" });
    expect(result.ok).toBe(false);
    expect(result.ok ? null : result.code).toBe("TargetNotFound");
  });

  it("end 小于 start 时报 SchemaValidation", () => {
    const result = resolveDeleteRange({ startParagraph: 9, endParagraph: 3 });
    expect(result.ok).toBe(false);
    expect(result.ok ? null : result.code).toBe("SchemaValidation");
  });

  it("什么都没给时报 SchemaValidation", () => {
    const result = resolveDeleteRange({});
    expect(result.ok).toBe(false);
    expect(result.ok ? null : result.code).toBe("SchemaValidation");
  });
});

describe("mergeOutcomes：失败也要保留实际写入明细", () => {
  /*
   * 一个工具先改了几段、随后有一段校验失败时，前面那几段已经在文档里了。
   * 汇总层之前把这一批的写入明细整包丢掉，执行器据此漏回滚，
   * 或者按错误的步数退撤销栈。
   */
  it("全成功时按成功条数计步", () => {
    const result = mergeOutcomesForTest([
      { ok: true, dryRun: false },
      { ok: true, dryRun: false },
    ]);
    expect(result.ok).toBe(true);
    expect((result.data as { applied: number }).applied).toBe(2);
  });

  it("部分失败时保留已写入条数作为回滚步数", () => {
    const result = mergeOutcomesForTest([
      { ok: true, dryRun: false },
      { ok: true, dryRun: false },
      { ok: false, dryRun: false, error: { code: "AdapterFailure", message: "读回不一致" } },
    ]);
    expect(result.ok).toBe(false);
    const data = result.data as { undoSteps: number; partial: boolean; succeeded: number; failed: number };
    // 回滚只能退"确认写成功的两步"：多退一步会吃掉用户自己的编辑。
    expect(data.undoSteps).toBe(2);
    expect(data.partial).toBe(true);
    expect(data.succeeded).toBe(2);
    expect(data.failed).toBe(1);
    expect(result.error?.message).toContain("2 处已经写入");
  });

  it("失败的那一次状态未知时标记 writeUncertain（不能自动回滚）", () => {
    const result = mergeOutcomesForTest([
      { ok: false, dryRun: false, data: { writeUncertain: true }, error: { code: "AdapterFailure", message: "写入中断" } },
    ]);
    expect((result.data as { writeUncertain: boolean }).writeUncertain).toBe(true);
    expect((result.data as { undoSteps: number }).undoSteps).toBe(0);
  });
});
