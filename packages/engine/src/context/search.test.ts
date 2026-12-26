import { describe, expect, it } from "vitest";
import { normalizeForSearch, searchNodes, tokenizeQuery } from "./search.js";

/**
 * 检索的失败模式是"漏检"：模型搜一个词，返回 0 条，于是断定文档里没有，
 * 转头凭印象编造。这比"召回了不相关的内容"严重得多——
 * 后者只是浪费上下文，前者会让 AI 说出完全错误的事实。
 *
 * 所以这里的测试重点全是"该找到的必须找到"。
 */

const node = (anchorId: string, text: string) => ({ anchorId, text });

describe("normalizeForSearch", () => {
  it("全角括号与数字转半角（Word 文档里极常见）", () => {
    expect(normalizeForSearch("（１）")).toBe("(1)");
  });

  it("去掉零宽字符", () => {
    expect(normalizeForSearch("研\u200B究")).toBe("研究");
  });

  it("压缩连续空白", () => {
    expect(normalizeForSearch("a   b\n\tc")).toBe("a b c");
  });

  it("大小写不敏感", () => {
    expect(normalizeForSearch("ABC")).toBe("abc");
  });
});

describe("tokenizeQuery", () => {
  it("按空格切词", () => {
    expect(tokenizeQuery("研究方法 访谈")).toEqual(["研究方法", "访谈"]);
  });

  it("按中英文标点切词", () => {
    expect(tokenizeQuery("研究方法，访谈；样本")).toEqual(["研究方法", "访谈", "样本"]);
  });

  it("去重但保序", () => {
    expect(tokenizeQuery("引用 引用 上标")).toEqual(["引用", "上标"]);
  });

  it("空查询返回空数组", () => {
    expect(tokenizeQuery("   ")).toEqual([]);
  });
});

describe("searchNodes：多词 AND", () => {
  const nodes = [
    node("p_1", "本文采用访谈法收集资料，研究方法上参考了扎根理论。"),
    node("p_2", "研究方法包括问卷调查与实验设计。"),
    node("p_3", "访谈对象共计 30 人。"),
  ];

  it("两个词都在同一段时才命中（AND 语义）", () => {
    const hits = searchNodes(nodes, "研究方法 访谈");
    expect(hits.map((h) => h.node.anchorId)).toEqual(["p_1"]);
  });

  it("只出现一个词不命中", () => {
    const hits = searchNodes(nodes, "研究方法 实验");
    // p_2 有"研究方法"和"实验设计"，两个词都在 → 命中
    expect(hits.map((h) => h.node.anchorId)).toEqual(["p_2"]);
  });

  it("单词查询仍然工作（保持原有行为）", () => {
    expect(searchNodes(nodes, "访谈").length).toBe(2);
  });

  it("零命中时返回空数组（由调用方给出提示）", () => {
    expect(searchNodes(nodes, "量子计算")).toEqual([]);
  });
});

describe("searchNodes：中文排版容错", () => {
  it("字间插空格也能匹配（两端对齐复制出来的文本常有）", () => {
    const nodes = [node("p_1", "研 究 方 法 说 明")];
    expect(searchNodes(nodes, "研究方法")).toHaveLength(1);
  });

  it("全角括号查询能匹配半角原文", () => {
    const nodes = [node("p_1", "见文献 (1) 与 (2)")];
    expect(searchNodes(nodes, "（1）")).toHaveLength(1);
  });

  it("大小写混合查询能匹配", () => {
    const nodes = [node("p_1", "Word Agent 的任务窗格")];
    expect(searchNodes(nodes, "word agent")).toHaveLength(1);
  });
});

describe("searchNodes：排序", () => {
  it("完整短语命中的排在零散命中之前", () => {
    const nodes = [
      node("scattered", "研究方法有很多种，本文用访谈。"),
      node("exact", "研究方法 访谈是本文的核心。"),
    ];
    const hits = searchNodes(nodes, "研究方法 访谈");
    // exact 里两个词紧邻（原短语出现在归一化文本里）
    expect(hits[0]?.node.anchorId).toBe("exact");
  });

  it("短段落优先于长段落（更可能是精确目标）", () => {
    const nodes = [node("long", "研究方法 " + "很长的无关内容 ".repeat(80) + "访谈"), node("short", "研究方法 访谈")];
    const hits = searchNodes(nodes, "研究方法 访谈");
    expect(hits[0]?.node.anchorId).toBe("short");
  });

  it("limit 生效且返回高分的那几条", () => {
    const nodes = Array.from({ length: 10 }, (_, i) => node(`p_${i}`, "研究方法 访谈 " + "x".repeat(i * 10)));
    const hits = searchNodes(nodes, "研究方法 访谈", 3);
    expect(hits).toHaveLength(3);
    // 越短的越靠前（i 越小）
    expect(hits.map((h) => h.node.anchorId)).toEqual(["p_0", "p_1", "p_2"]);
  });

  it("返回 matchedTokens 便于解释为什么命中", () => {
    const hits = searchNodes([node("p_1", "研究方法 访谈")], "研究方法 访谈");
    expect(hits[0]?.matchedTokens).toEqual(["研究方法", "访谈"]);
  });
});

describe("边界情况", () => {
  it("空节点集合返回空", () => {
    expect(searchNodes([], "任何东西")).toEqual([]);
  });

  it("空文本节点被跳过", () => {
    expect(searchNodes([node("p_1", "")], "研究")).toEqual([]);
  });

  it("limit 为 0 返回空", () => {
    expect(searchNodes([node("p_1", "研究")], "研究", 0)).toEqual([]);
  });
});
