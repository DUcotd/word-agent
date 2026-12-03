import { describe, expect, it } from "vitest";
import { paragraphLimitWarning } from "./reader.js";

/**
 * 截断警告是"AI 为什么改不了第 30 章"的唯一解释来源。
 *
 * 措辞要满足三件事：
 * 1. 说清是**第几段之后**看不到（用户能对上文档）；
 * 2. 说清是"看不到"而不是"找不到"（否则用户会以为 AI 太笨）；
 * 3. 给出下一步（拆分文档）。
 */

describe("paragraphLimitWarning", () => {
  it("未截断时返回 null（不产生噪音）", () => {
    expect(paragraphLimitWarning(300, 300)).toBeNull();
    expect(paragraphLimitWarning(100, 300)).toBeNull();
  });

  it("截断时说明总数与已索引数", () => {
    const warning = paragraphLimitWarning(800, 500);
    expect(warning).toContain("800");
    expect(warning).toContain("500");
  });

  it("指明从第几段开始看不到", () => {
    expect(paragraphLimitWarning(800, 500)).toContain("第 501 段");
  });

  it("强调是「看不到」而不是「找不到」", () => {
    expect(paragraphLimitWarning(800, 500)).toContain("看不到");
  });

  it("给出下一步（拆分文档）", () => {
    expect(paragraphLimitWarning(800, 500)).toContain("拆分");
  });

  it("非法输入返回 null 而不是抛错", () => {
    expect(paragraphLimitWarning(Number.NaN, 500)).toBeNull();
    expect(paragraphLimitWarning(800, Number.NaN)).toBeNull();
  });

  it("indexed 为 0 时也给出合理文案", () => {
    const warning = paragraphLimitWarning(100, 0);
    expect(warning).toContain("第 1 段");
  });
});
