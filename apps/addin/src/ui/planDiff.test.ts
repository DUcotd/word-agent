import { describe, expect, it } from "vitest";
import type { DocumentNode } from "@word-agent/protocol";
import { buildPlanDiff, type NodeSource } from "./planDiff.js";

/**
 * 修改对照是用户点"批准"之前唯一能看到**具体改什么**的地方。
 *
 * 它之前一直不显示：读的是 `arguments.newText`，而真实工具参数叫 `text`。
 * 这个 bug 不会报错，只是让整个 DiffView 从不渲染——
 * 用户看到的永远只有"改 3 个段落"这种摘要。
 */

function node(i: number, text: string): DocumentNode {
  return { anchorId: `p_${i}`, type: "paragraph", text } as DocumentNode;
}

function nodes(...items: DocumentNode[]): NodeSource {
  return { getNode: (id) => items.find((n) => n.anchorId === id) };
}

describe("buildPlanDiff：文本操作", () => {
  it("replace_selection 显示原文与新文本（真实参数名是 text）", () => {
    const diff = buildPlanDiff(
      [{ tool: "replace_selection", arguments: { text: "修订后的句子" } }],
      nodes(node(0, "原来的句子")),
    );
    expect(diff).not.toBeNull();
    expect(diff!.after).toBe("修订后的句子");
  });

  it("insert_text 把新文本与目标段落一起显示", () => {
    const diff = buildPlanDiff(
      [{ tool: "insert_text", arguments: { text: "新增一段", position: "after", anchorId: "p_2" } }],
      nodes(node(2, "第二段原文")),
    );
    expect(diff!.before).toBe("第二段原文");
    expect(diff!.after).toContain("第二段原文");
    expect(diff!.after).toContain("新增一段");
  });

  it("insert_text position=before 时新文本排在前面", () => {
    const diff = buildPlanDiff(
      [{ tool: "insert_text", arguments: { text: "前置", position: "before", anchorId: "p_1" } }],
      nodes(node(1, "原段落")),
    );
    expect(diff!.after.indexOf("前置")).toBeLessThan(diff!.after.indexOf("原段落"));
  });

  it("找不到目标锚点时仍给出对照（不能因为索引缺失就不显示）", () => {
    const diff = buildPlanDiff(
      [{ tool: "replace_selection", arguments: { text: "新文本" } }],
      null,
    );
    expect(diff).not.toBeNull();
    expect(diff!.after).toBe("新文本");
  });
});

describe("buildPlanDiff：删除", () => {
  it("显示将被删除的段落原文（用户唯一能核对「删对了没有」的机会）", () => {
    const diff = buildPlanDiff(
      [{ tool: "delete_range", arguments: { range: { startParagraph: 1, endParagraph: 3 } } }],
      nodes(node(1, "第一段要删的"), node(2, "第二段要删的"), node(3, "第三段要删的")),
    );
    expect(diff!.before).toContain("第一段要删的");
    expect(diff!.before).toContain("第三段要删的");
    expect(diff!.after).toContain("删除以上 3 段");
  });

  it("单段删除（只给 startParagraph）也能工作", () => {
    const diff = buildPlanDiff(
      [{ tool: "delete_range", arguments: { range: { startParagraph: 0 } } }],
      nodes(node(0, "唯一一段")),
    );
    expect(diff!.before).toBe("唯一一段");
  });

  it("最多预览 20 段（再多用户也看不过来）", () => {
    const all = Array.from({ length: 100 }, (_, i) => node(i, `段落${i}`));
    const diff = buildPlanDiff(
      [{ tool: "delete_range", arguments: { range: { startParagraph: 0, endParagraph: 99 } } }],
      nodes(...all),
    );
    expect(diff!.after).toContain("删除以上 20 段");
  });

  it("索引里没有对应段落时返回 null 而不是空白对照", () => {
    const diff = buildPlanDiff([{ tool: "delete_range", arguments: { range: { startParagraph: 5, endParagraph: 6 } } }], nodes());
    expect(diff).toBeNull();
  });
});

describe("buildPlanDiff：不该出现的对照", () => {
  it("纯格式操作不生成文本对照（硬造一个会误导）", () => {
    const diff = buildPlanDiff(
      [{ tool: "format_text", arguments: { anchorIds: ["p_1"], format: { bold: true } } }],
      nodes(node(1, "正文")),
    );
    expect(diff).toBeNull();
  });

  it("格式化段落同理", () => {
    expect(
      buildPlanDiff([{ tool: "format_paragraph", arguments: { anchorIds: ["p_1"], format: { lineSpacing: 18 } } }], nodes()),
    ).toBeNull();
  });

  it("空计划返回 null", () => {
    expect(buildPlanDiff([], nodes())).toBeNull();
  });
});

describe("buildPlanDiff：多操作", () => {
  it("多个文本操作用分隔线连接（用户能分清是两处改动）", () => {
    const diff = buildPlanDiff(
      [
        { tool: "replace_selection", arguments: { text: "改后 A" } },
        { tool: "insert_text", arguments: { text: "改后 B", position: "end" } },
      ],
      nodes(),
    );
    expect(diff!.after).toContain("---");
    expect(diff!.after).toContain("改后 A");
    expect(diff!.after).toContain("改后 B");
  });

  it("文本操作与格式操作混在一起时只显示文本那部分", () => {
    const diff = buildPlanDiff(
      [
        { tool: "format_text", arguments: { anchorIds: ["p_1"], format: { bold: true } } },
        { tool: "replace_selection", arguments: { text: "只显示这条" } },
      ],
      nodes(),
    );
    expect(diff!.after).toBe("只显示这条");
  });
});
