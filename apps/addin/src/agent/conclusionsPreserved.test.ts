import { describe, expect, it } from "vitest";
import { compactToolResult } from "@word-agent/engine";

/**
 * warnings 与 verification 不能被裁剪掉。
 *
 * 它们不是「元信息」而是**结论本身**：
 * - warnings = 「成功了但你需要知道」
 * - verification.passed=false = 「改了但没改对」
 *
 * 被裁掉的话，模型只看到 ok:true，然后告诉用户「已完成」。
 * 而第八十一轮刚在系统提示里强调过：这两类必须转告用户。
 * 系统提示要求它转告，裁剪却把要转告的内容删了——两边打架。
 */

describe("结论字段不能被裁剪", () => {
  /** 一个体积很大、但带有重要 warnings 与 verification 的结果。 */
  function withConclusions() {
    return {
      ok: true,
      data: {
        applied: Array.from({ length: 300 }, (_, i) => ({
          anchorId: `p_${i}`,
          detail: `第 ${i} 处改动，附带一些说明文字把体积撑大，确保一定超出预算。`.repeat(3),
        })),
      },
      warnings: ["上标与下标互斥，已忽略 subscript", "替换后读回的文本与期望不一致，建议回滚"],
      verification: {
        passed: false,
        level: "format",
        checks: [{ name: "加粗", expected: true, actual: false, passed: false }],
        warnings: [],
        rollbackRecommended: true,
      },
    };
  }

  it("超预算时确实裁剪了（前置条件）", () => {
    const result = compactToolResult(withConclusions(), 400);
    expect(result.truncation.truncated).toBe(true);
  });

  it("warnings 裁剪后仍然存在且内容完整", () => {
    const result = compactToolResult(withConclusions(), 400);
    const parsed = JSON.parse(result.content) as { warnings?: string[] };
    expect(parsed.warnings).toHaveLength(2);
    expect(parsed.warnings?.[0]).toContain("上标与下标互斥");
  });

  it("verification.passed=false 裁剪后仍然可见", () => {
    const result = compactToolResult(withConclusions(), 400);
    const parsed = JSON.parse(result.content) as {
      verification?: { passed?: boolean; rollbackRecommended?: boolean; checks?: unknown[] };
    };
    expect(parsed.verification?.passed).toBe(false);
    expect(parsed.verification?.rollbackRecommended).toBe(true);
    expect(parsed.verification?.checks?.length).toBe(1);
  });

  it("预算极小时 warnings 仍保留（最需要它的时候）", () => {
    const result = compactToolResult(withConclusions(), 60);
    const parsed = JSON.parse(result.content) as { warnings?: string[] };
    expect(parsed.warnings?.length).toBeGreaterThan(0);
  });

  it("元信息字段有保底预算，不会变成绕过预算的后门", () => {
    /*
     * 给每个元信息字段 2000 字符的独立预算，
     * 但内部仍然递归裁剪——畸形大对象不能靠"名字起对了"逃过预算。
     */
    const huge = {
      ok: true,
      data: { truncated: true },
      warnings: Array.from({ length: 500 }, (_, i) => `警告 ${i}：${"很长的一句话".repeat(20)}`),
    };
    const result = compactToolResult(huge, 300);
    const parsed = JSON.parse(result.content) as { warnings?: string[] };
    // 500 条 × 每条上百字符远超 2000，必须被裁到更少。
    expect((parsed.warnings ?? []).length).toBeLessThan(500);
  });
});
