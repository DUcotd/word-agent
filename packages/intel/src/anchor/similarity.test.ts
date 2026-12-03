import { describe, expect, it } from "vitest";
import { similarity, SIMILARITY_MAX_CHARS } from "./similarity.js";

describe("similarity", () => {
  it("完全相同返回 1", () => {
    expect(similarity("研究方法", "研究方法")).toBe(1);
  });

  it("一方为空返回 0（双方都空返回 1）", () => {
    expect(similarity("", "abc")).toBe(0);
    expect(similarity("abc", "")).toBe(0);
    expect(similarity("", "")).toBe(1);
  });

  it("单字符差异按长度归一", () => {
    expect(similarity("abc", "abd")).toBeCloseTo(2 / 3, 5);
  });

  it("完全无关的等长文本为 0", () => {
    expect(similarity("abc", "xyz")).toBe(0);
  });

  it("相似度对称", () => {
    expect(similarity("研究方法论", "研究方法")).toBeCloseTo(similarity("研究方法", "研究方法论"), 10);
  });

  it("规范化后相同则返回 1（零宽字符与空白不拉低分数）", () => {
    expect(similarity("A  B", "A\u200b B")).toBe(1);
  });

  it("长文本截断到上限后仍能比较，且不抛错", () => {
    const long = "研".repeat(2000);
    const longer = long + "补充一句";
    const score = similarity(long, longer);
    expect(score).toBeGreaterThan(0.9);
    expect(score).toBeLessThanOrEqual(1);
  });

  it("截断保留尾部，段尾追加内容仍能识别为高度相似", () => {
    const body = "甲".repeat(SIMILARITY_MAX_CHARS * 2);
    const score = similarity(body, body + "追加的结尾");
    expect(score).toBeGreaterThan(0.95);
  });

  it("结果始终落在 0..1", () => {
    const pairs: Array<[string, string]> = [
      ["", "x"],
      ["abc", "ab"],
      ["很长的中文段落内容", "短"],
      ["a".repeat(600), "b".repeat(600)],
    ];
    for (const [a, b] of pairs) {
      const score = similarity(a, b);
      expect(score).toBeGreaterThanOrEqual(0);
      expect(score).toBeLessThanOrEqual(1);
    }
  });
});
