import { describe, expect, it } from "vitest";
import { anchorIdToParagraphIndex, anchorsToTargets, paragraphIndexesDescending } from "./toolExecutor.js";
import { scanCitations, DEFAULT_CITATION_PATTERN } from "../office/pages.js";
import { contextSummary } from "../ui/ChatPanel.js";

/**
 * 这些测试守的是"接线正确性"而不是 Office.js 行为：
 * 工具能否把 anchorId 正确翻译成段落索引、引用扫描会不会把参考文献区误判成正文引用。
 * Office.js 的真实行为必须在 Word 里验证，这里只保证纯逻辑部分不出错。
 */

describe("anchorIdToParagraphIndex", () => {
  it("解析标准锚点", () => {
    expect(anchorIdToParagraphIndex("p_0")).toBe(0);
    expect(anchorIdToParagraphIndex("p_123")).toBe(123);
  });

  it("拒绝非标准格式（宁可不解析，也不能指向错段落）", () => {
    expect(anchorIdToParagraphIndex("p_abc")).toBeNull();
    expect(anchorIdToParagraphIndex("p_1x")).toBeNull();
    expect(anchorIdToParagraphIndex("q_1")).toBeNull();
    expect(anchorIdToParagraphIndex("")).toBeNull();
  });
});

describe("anchorsToTargets", () => {
  it("批量转换", () => {
    expect(anchorsToTargets(["p_1", "p_2"])).toEqual([{ paragraphIndex: 1 }, { paragraphIndex: 2 }]);
  });

  it("任一非法则整体失败（失败关闭）", () => {
    expect(anchorsToTargets(["p_1", "bad"])).toBeNull();
  });

  it("空数组与非数组返回 null", () => {
    expect(anchorsToTargets([])).toBeNull();
    expect(anchorsToTargets("p_1")).toBeNull();
    expect(anchorsToTargets(undefined)).toBeNull();
  });
});

describe("paragraphIndexesDescending", () => {
  it("从大到小返回，保证跨段删除不会因为下标前移而跳段", () => {
    expect(paragraphIndexesDescending(3, 6)).toEqual([6, 5, 4, 3]);
  });

  it("单段区间只有一个下标", () => {
    expect(paragraphIndexesDescending(2, 2)).toEqual([2]);
  });

  it("区间长度与 end-start+1 一致", () => {
    expect(paragraphIndexesDescending(0, 9)).toHaveLength(10);
  });
});

describe("scanCitations", () => {
  const nodes = (texts: string[]) => texts.map((text, i) => ({ anchorId: `p_${i}`, text, type: "paragraph" }));

  it("识别半角方括号引用", async () => {
    const result = await scanCitations({ nodes: nodes(["这是引用[1]和[2,3]以及[4-6]的段落。"]) });
    expect(result.citations).toHaveLength(3);
    expect(result.citations.map((c) => c.marker)).toEqual(["[1]", "[2,3]", "[4-6]"]);
  });

  it("识别全角方括号引用", async () => {
    const result = await scanCitations({ nodes: nodes(["中文里常见［7］这种写法。"]) });
    expect(result.citations).toHaveLength(1);
    expect(result.citations[0]!.marker).toBe("［7］");
  });

  it("识别参考文献区并从正文引用中排除", async () => {
    const result = await scanCitations({
      nodes: nodes([
        "正文引用[1]和[2]。",
        "另一段也引用[3]。",
        "参考文献",
        "[1] 张三. 论文题目. 期刊, 2020.",
        "[2] 李四. 另一个题目. 期刊, 2021.",
      ]),
    });
    // 正文两段共 3 处引用；参考文献区的 [1] [2] 不算。
    expect(result.citations).toHaveLength(3);
    expect(result.bibliographyStart).toBe(2);
    expect(result.bibliographyIndexes).toEqual([2, 3, 4]);
  });

  it("英文参考文献标题也能识别", async () => {
    const result = await scanCitations({
      nodes: nodes(["Body cites [1].", "References", "[1] Smith, J. 2020."]),
    });
    expect(result.bibliographyStart).toBe(1);
    expect(result.citations).toHaveLength(1);
  });

  it("没有参考文献区时全部算正文引用", async () => {
    const result = await scanCitations({ nodes: nodes(["只有[1]一处引用。"]) });
    expect(result.bibliographyStart).toBeNull();
    expect(result.bibliographyIndexes).toEqual([]);
  });

  it("自定义模式生效", async () => {
    const result = await scanCitations({ pattern: "\\(\\d+\\)", nodes: nodes(["另一种引用(1)风格。"]) });
    expect(result.citations).toHaveLength(1);
    expect(result.citations[0]!.marker).toBe("(1)");
  });

  it("非法模式回退到默认模式而不是抛错", async () => {
    const result = await scanCitations({ pattern: "([unclosed", nodes: nodes(["引用[1]。"]) });
    expect(result.citations.length).toBeGreaterThan(0);
  });

  it("零匹配不死循环", async () => {
    const result = await scanCitations({ nodes: nodes(["没有任何引用的一段话。"]) });
    expect(result.citations).toEqual([]);
  });

  it("默认模式是合法正则", () => {
    expect(() => new RegExp(DEFAULT_CITATION_PATTERN, "g")).not.toThrow();
  });
});

describe("contextSummary", () => {
  it("没有快照时返回空串", () => {
    expect(contextSummary(null)).toBe("");
  });

  it("包含段落数与版本", () => {
    const summary = contextSummary({
      meta: { version: "v42" },
      nodes: [
        { type: "paragraph", text: "正文", outlineLevel: null },
        { type: "paragraph", text: "正文二", outlineLevel: null },
      ],
    });
    expect(summary).toContain("段落数：2");
    expect(summary).toContain("v42");
  });

  it("列出章节结构", () => {
    const summary = contextSummary({
      meta: { version: "v1" },
      nodes: [
        { type: "heading", text: "第一章 绪论", outlineLevel: 1 },
        { type: "heading", text: "1.1 背景", outlineLevel: 2 },
        { type: "paragraph", text: "正文", outlineLevel: null },
      ],
    });
    expect(summary).toContain("第一章 绪论");
    expect(summary).toContain("1.1 背景");
  });
});