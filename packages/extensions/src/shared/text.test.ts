import { describe, expect, it } from "vitest";
import { cosineSimilarity, keywordScore, normalizeForMatch, tokenize } from "./text.js";

describe("normalizeForMatch", () => {
  it("全角转半角、转小写、折叠空白", () => {
    expect(normalizeForMatch("  ＡＢＣ　　Def  ")).toBe("abc def");
  });

  it("空字符串保持为空", () => {
    expect(normalizeForMatch("   ")).toBe("");
  });
});

describe("tokenize", () => {
  it("拉丁词按长度 >= 2 切分，单字符丢弃", () => {
    expect(tokenize("a bb ccc")).toEqual(["bb", "ccc"]);
  });

  it("中文切成二元组", () => {
    expect(tokenize("引用上标")).toEqual(["引用", "用上", "上标"]);
  });

  it("单字中文保留单字", () => {
    expect(tokenize("页")).toEqual(["页"]);
  });

  it("中英混排分别切分", () => {
    expect(tokenize("Word 排版")).toEqual(["word", "排版"]);
  });

  it("去重且保持首次出现顺序", () => {
    expect(tokenize("引用 引用")).toEqual(["引用"]);
  });

  it("标点与下划线边界", () => {
    expect(tokenize("get_page_count")).toEqual(["get_page_count"]);
    expect(tokenize("a,b;c")).toEqual([]);
  });

  it("空输入返回空数组", () => {
    expect(tokenize("")).toEqual([]);
    expect(tokenize("   ")).toEqual([]);
  });
});

describe("keywordScore", () => {
  it("全部命中返回 1", () => {
    expect(keywordScore(tokenize("引用"), "引用格式")).toBe(1);
  });

  it("无命中返回 0", () => {
    expect(keywordScore(tokenize("表格"), "引用格式")).toBe(0);
  });

  it("部分命中按字符权重计分", () => {
    const score = keywordScore(tokenize("引用 表格"), "引用格式");
    expect(score).toBeGreaterThan(0);
    expect(score).toBeLessThan(1);
  });

  it("空查询或空文本返回 0", () => {
    expect(keywordScore([], "任意文本")).toBe(0);
    expect(keywordScore(tokenize("引用"), "")).toBe(0);
  });
});

describe("cosineSimilarity", () => {
  it("同向量为 1", () => {
    expect(cosineSimilarity([1, 2, 3], [1, 2, 3])).toBeCloseTo(1, 10);
  });

  it("正交向量为 0", () => {
    expect(cosineSimilarity([1, 0], [0, 1])).toBe(0);
  });

  it("维度不一致返回 0（不抛错）", () => {
    expect(cosineSimilarity([1, 2], [1, 2, 3])).toBe(0);
  });

  it("零向量返回 0", () => {
    expect(cosineSimilarity([0, 0], [1, 1])).toBe(0);
    expect(cosineSimilarity([], [])).toBe(0);
  });
});
