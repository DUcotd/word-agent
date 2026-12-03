import { describe, expect, it } from "vitest";
import { budgetContext } from "./contextBudgeter.js";

const base = {
  selection: "选中的内容",
  currentChapter: "当前章节内容",
  searchHits: ["命中一", "命中二"],
  fullSummary: "全文摘要",
};

describe("budgetContext 基本行为", () => {
  it("预算充足时全部保留且不截断", () => {
    const result = budgetContext({ ...base, maxChars: 1000 });
    expect(result.truncated).toBe(false);
    expect(result.droppedSources).toEqual([]);
    expect(result.parts.map((p) => p.source)).toEqual(["selection", "chapter", "search", "summary"]);
    expect(result.parts[0]!.text).toBe("选中的内容");
    expect(result.parts[2]!.text).toBe("命中一\n---\n命中二");
  });

  it("parts 顺序固定为 选区 > 章节 > 搜索 > 摘要", () => {
    const result = budgetContext({ ...base, maxChars: 1000 });
    expect(result.parts.map((p) => p.source)).toEqual(["selection", "chapter", "search", "summary"]);
  });

  it("缺省来源不产生 parts 也不计入 droppedSources", () => {
    const result = budgetContext({ selection: "只有选区", maxChars: 100 });
    expect(result.parts.map((p) => p.source)).toEqual(["selection"]);
    expect(result.droppedSources).toEqual([]);
  });

  it("空字符串来源被忽略", () => {
    const result = budgetContext({ selection: "", currentChapter: "章节", searchHits: [], maxChars: 100 });
    expect(result.parts.map((p) => p.source)).toEqual(["chapter"]);
  });
});

describe("budgetContext 裁剪顺序", () => {
  it("预算只够选区时，其余来源整体丢弃", () => {
    const result = budgetContext({ ...base, maxChars: base.selection.length });
    expect(result.truncated).toBe(true);
    expect(result.parts).toEqual([{ source: "selection", text: "选中的内容" }]);
    expect(result.droppedSources).toEqual(["chapter", "search", "summary"]);
  });

  it("预算够选区+章节时，搜索与摘要被丢弃", () => {
    const maxChars = base.selection.length + base.currentChapter.length;
    const result = budgetContext({ ...base, maxChars });
    expect(result.parts.map((p) => p.source)).toEqual(["selection", "chapter"]);
    expect(result.droppedSources).toEqual(["search", "summary"]);
  });

  it("预算够到搜索时，只有摘要被丢弃", () => {
    const searchText = base.searchHits.join("\n---\n");
    const maxChars = base.selection.length + base.currentChapter.length + searchText.length;
    const result = budgetContext({ ...base, maxChars });
    expect(result.parts.map((p) => p.source)).toEqual(["selection", "chapter", "search"]);
    expect(result.droppedSources).toEqual(["summary"]);
  });

  it("预算不足时优先截断低优先级来源，选区保持完整", () => {
    const result = budgetContext({ ...base, maxChars: base.selection.length + 3 });
    const selection = result.parts.find((p) => p.source === "selection")!;
    expect(selection.text).toBe(base.selection);
    const chapter = result.parts.find((p) => p.source === "chapter")!;
    expect(chapter.text.length).toBe(3);
    expect(chapter.text.endsWith("…")).toBe(true);
  });

  it("maxChars 为 0 时全部丢弃", () => {
    const result = budgetContext({ ...base, maxChars: 0 });
    expect(result.parts).toEqual([]);
    expect(result.truncated).toBe(true);
    expect(result.droppedSources).toEqual(["selection", "chapter", "search", "summary"]);
  });

  it("maxChars 为负数或 NaN 时按 0 处理", () => {
    expect(budgetContext({ ...base, maxChars: -10 }).parts).toEqual([]);
    expect(budgetContext({ ...base, maxChars: Number.NaN }).parts).toEqual([]);
  });
});

describe("budgetContext 截断细节", () => {
  it("截断文本带省略号标记，避免模型把半句当完整内容", () => {
    const result = budgetContext({ selection: "一二三四五六七八九十", maxChars: 5 });
    expect(result.parts[0]!.text).toBe("一二三四…");
    expect(result.parts[0]!.text).toHaveLength(5);
    expect(result.truncated).toBe(true);
  });

  it("预算极小时只放省略号", () => {
    const result = budgetContext({ selection: "一二三四五", maxChars: 1 });
    expect(result.parts[0]!.text).toBe("…");
  });

  it("恰好等于预算时不截断", () => {
    const text = "恰好十个字符的内容啊";
    const result = budgetContext({ selection: text, maxChars: text.length });
    expect(result.parts[0]!.text).toBe(text);
    expect(result.truncated).toBe(false);
  });

  it("小数预算向下取整", () => {
    const result = budgetContext({ selection: "abcdef", maxChars: 3.9 });
    expect(result.parts[0]!.text).toHaveLength(3);
  });

  it("搜索命中拼接后再整体裁剪", () => {
    const result = budgetContext({ searchHits: ["甲".repeat(10), "乙".repeat(10)], maxChars: 5 });
    expect(result.parts[0]!.source).toBe("search");
    expect(result.parts[0]!.text).toHaveLength(5);
  });

  it("过滤空搜索命中", () => {
    const result = budgetContext({ searchHits: ["", "命中"], maxChars: 100 });
    expect(result.parts[0]!.text).toBe("命中");
  });
});
