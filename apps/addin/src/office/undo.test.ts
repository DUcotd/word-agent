import { describe, expect, it, vi, afterEach } from "vitest";
import { detectUndoSupport, redoDocument, undoDocument } from "./undo.js";

/**
 * 撤销/重做是最容易"假装成功"的地方：按钮点了没反应，用户会以为文档回去了。
 * 因此这里测的重点是——不可用时必须明确失败，可用时次数必须真的传给 Word。
 */

interface FakeDoc {
  undo?: (times?: number) => { value: boolean };
  redo?: (times?: number) => { value: boolean };
}

/** 注入一个假的 Word 全局对象，返回记录到的调用次数。 */
function installFakeWord(doc: FakeDoc): { undoCalls: number[]; redoCalls: number[] } {
  const undoCalls: number[] = [];
  const redoCalls: number[] = [];
  const fakeDoc: FakeDoc = {
    undo: doc.undo
      ? (times?: number) => {
          undoCalls.push(times ?? 1);
          return doc.undo!(times);
        }
      : undefined,
    redo: doc.redo
      ? (times?: number) => {
          redoCalls.push(times ?? 1);
          return doc.redo!(times);
        }
      : undefined,
  };

  (globalThis as unknown as { Word: unknown }).Word = {
    run: async (batch: (context: unknown) => Promise<unknown>) =>
      batch({
        document: fakeDoc,
        sync: async () => undefined,
      }),
  };
  return { undoCalls, redoCalls };
}

afterEach(() => {
  delete (globalThis as unknown as { Word?: unknown }).Word;
});

describe("detectUndoSupport", () => {
  it("两个方法都存在时报告可用", async () => {
    installFakeWord({ undo: () => ({ value: true }), redo: () => ({ value: true }) });
    const result = await detectUndoSupport();
    expect(result.undo).toBe(true);
    expect(result.redo).toBe(true);
    expect(result.detail).toContain("WordApiDesktop 1.4");
  });

  it("两个方法都不存在时报告不可用（失败关闭）", async () => {
    installFakeWord({});
    const result = await detectUndoSupport();
    expect(result.undo).toBe(false);
    expect(result.redo).toBe(false);
    expect(result.detail).toContain("未暴露");
  });

  it("探测本身不调用 undo（不得修改用户文档）", async () => {
    const { undoCalls } = installFakeWord({ undo: () => ({ value: true }), redo: () => ({ value: true }) });
    await detectUndoSupport();
    expect(undoCalls).toEqual([]);
  });
});

describe("undoDocument", () => {
  it("小次数一次调用就传过去", async () => {
    const { undoCalls } = installFakeWord({ undo: () => ({ value: true }) });
    const result = await undoDocument(3);
    expect(result).toEqual({ ok: true, times: 3, requested: 3, truncated: false });
    expect(undoCalls).toEqual([3]);
  });

  it("Word 返回 false 时如实报告 ok=false（不是异常）", async () => {
    installFakeWord({ undo: () => ({ value: false }) });
    const result = await undoDocument(1);
    expect(result.ok).toBe(false);
    // 一步都没退成，times 必须是 0 而不是 1——否则界面会显示"已撤销 1 步"。
    expect(result.times).toBe(0);
  });

  it("次数被收敛到 1..500", async () => {
    const { undoCalls } = installFakeWord({ undo: () => ({ value: true }) });
    await undoDocument(0);
    await undoDocument(Number.NaN);
    expect(undoCalls[0]).toBe(1);
    expect(undoCalls[1]).toBe(1);
    undoCalls.length = 0;
    const big = await undoDocument(9999);
    expect(big.requested).toBe(500);
    expect(big.times).toBe(500);
  });

  it("超过单批上限时分批调用，总数正确（不能静默少退）", async () => {
    /*
     * 之前把总次数直接截到 100：一份 150 步的计划只退 100 步，
     * 而返回 times=100，用户以为退完了。现在分 25 一批，退满 150。
     */
    const { undoCalls } = installFakeWord({ undo: () => ({ value: true }) });
    const result = await undoDocument(150);
    expect(undoCalls).toEqual([25, 25, 25, 25, 25, 25]);
    expect(result.times).toBe(150);
    expect(result.truncated).toBe(false);
  });

  it("中途没得退时停下，并报告只退了这么多", async () => {
    let remaining = 25; // 只够退一批
    const { undoCalls } = installFakeWord({
      undo: () => {
        if (remaining <= 0) return { value: false };
        remaining = 0;
        return { value: true };
      },
    });
    const result = await undoDocument(100);
    expect(result.times).toBe(25);
    expect(result.truncated).toBe(true);
    expect(undoCalls.length).toBe(2);
  });

  it("API 不存在时抛 CapabilityMissing 而不是静默成功", async () => {
    installFakeWord({});
    await expect(undoDocument(1)).rejects.toThrow(/WordApiDesktop 1\.4/);
  });
});

describe("redoDocument", () => {
  it("把次数原样传给 Word", async () => {
    const { redoCalls } = installFakeWord({ redo: () => ({ value: true }) });
    const result = await redoDocument(2);
    expect(result).toEqual({ ok: true, times: 2, requested: 2, truncated: false });
    expect(redoCalls).toEqual([2]);
  });

  it("API 不存在时抛错并提示改用 Ctrl+Z", async () => {
    installFakeWord({});
    await expect(redoDocument(1)).rejects.toThrow(/Ctrl\+Z/);
  });
});
