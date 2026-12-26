import { describe, expect, it } from "vitest";
import { compactToolResult } from "@word-agent/engine";

/**
 * 裁剪不能把「结果不完整」这个事实本身裁掉。
 *
 * 场景：read_paragraphs 返回 50 段正文 + `truncated: true` + `remaining: 70`。
 * 50 段正文轻松超过上下文预算，于是 compactValue 逐键消耗预算，
 * 轮到 `truncated` / `remaining` 时预算已耗尽 → 被 dropped 掉。
 *
 * 模型最终看到的是一份「看起来完整」的 50 段，
 * 外加一条笼统的 `_truncated: 结果超出预算已裁剪`——
 * 而它**不知道原始结果还有 70 段没读**。
 *
 * 这是第八十一轮「工具说了但模型不知道该听」的另一半：
 * 工具说了，裁剪把它删了。
 */

describe("裁剪必须保留元信息字段", () => {
  /** 构造一个必然超预算的结果：长数组 + 关键元信息。 */
  function oversized() {
    return {
      ok: true,
      data: {
        paragraphs: Array.from({ length: 200 }, (_, i) => ({
          anchorId: `p_${i}`,
          text: `第 ${i} 段正文，这里有相当多的文字用来撑大体积，确保一定超出预算。`.repeat(3),
        })),
        truncated: true,
        remaining: 70,
        nextStart: 50,
        total: 120,
      },
    };
  }

  it("超预算时确实发生了裁剪（前置条件）", () => {
    const result = compactToolResult(oversized(), 500);
    expect(result.truncation.truncated).toBe(true);
    expect(result.truncation.droppedFields.length).toBeGreaterThan(0);
  });

  it("truncated / remaining / nextStart / total 在裁剪后仍然存在", () => {
    const result = compactToolResult(oversized(), 500);
    const parsed = JSON.parse(result.content) as { data: Record<string, unknown> };
    expect(parsed.data.truncated).toBe(true);
    expect(parsed.data.remaining).toBe(70);
    expect(parsed.data.nextStart).toBe(50);
    expect(parsed.data.total).toBe(120);
  });

  it("预算极小时也保留元信息（最需要它的时候）", () => {
    /*
     * 预算越小，模型越需要知道"这只是冰山一角"。
     * 如果预算耗尽就什么都不留，恰恰在最危险的场景下失去了警告。
     */
    const result = compactToolResult(oversized(), 50);
    const parsed = JSON.parse(result.content) as { data?: Record<string, unknown> };
    expect(parsed.data?.truncated).toBe(true);
    expect(parsed.data?.remaining).toBe(70);
  });

  it("普通字段仍然会被裁掉（没有因此放宽预算）", () => {
    const result = compactToolResult(oversized(), 500);
    const parsed = JSON.parse(result.content) as { data: { paragraphs?: unknown[] } };
    // 200 段不可能全留下。
    expect((parsed.data.paragraphs ?? []).length).toBeLessThan(200);
  });
});
