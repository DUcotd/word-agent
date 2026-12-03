import { describe, expect, it } from "vitest";
import type { StructureCounts } from "../snapshot/counts.js";
import { diffNodes, verifyFormat, verifyStructure, verifyTextUnchanged } from "./verify.js";
import { hashText } from "../hashing.js";
import { paragraph } from "../testing/fixtures.js";

const counts = (overrides: Partial<StructureCounts> = {}): StructureCounts => ({
  paragraphs: 10,
  tables: 1,
  rows: 3,
  cells: 6,
  headings: 2,
  images: 1,
  fields: 1,
  bookmarks: 0,
  equations: 0,
  sections: 1,
  ...overrides,
});

describe("verifyTextUnchanged", () => {
  it("全部未变 → 通过", () => {
    const before = { p1: "h1", p2: "h2" };
    const result = verifyTextUnchanged({ before, after: { ...before }, allowedChangedAnchorIds: [] });
    expect(result.passed).toBe(true);
    expect(result.level).toBe("content");
    expect(result.rollbackRecommended).toBe(false);
  });

  it("允许范围内的文本变化 → 通过", () => {
    const result = verifyTextUnchanged({
      before: { p1: "h1", p2: "h2" },
      after: { p1: "h1-changed", p2: "h2" },
      allowedChangedAnchorIds: ["p1"],
    });
    expect(result.passed).toBe(true);
  });

  it("范围外的文本变化 → 失败并给出 expected/actual", () => {
    const result = verifyTextUnchanged({
      before: { p1: "h1", p2: "h2" },
      after: { p1: "h1", p2: "h2-changed" },
      allowedChangedAnchorIds: ["p1"],
    });
    expect(result.passed).toBe(false);
    const check = result.checks.find((c) => c.name === "text-unchanged:p2")!;
    expect(check.expected).toBe("h2");
    expect(check.actual).toBe("h2-changed");
    expect(check.passed).toBe(false);
  });

  it("范围外的节点消失 → 失败", () => {
    const result = verifyTextUnchanged({
      before: { p1: "h1", p2: "h2" },
      after: { p1: "h1" },
      allowedChangedAnchorIds: [],
    });
    expect(result.passed).toBe(false);
    expect(result.checks.some((c) => c.name === "text-present:p2" && !c.passed)).toBe(true);
  });

  it("允许范围内节点被删除 → 通过（删除操作）", () => {
    const result = verifyTextUnchanged({
      before: { p1: "h1", p2: "h2" },
      after: { p1: "h1" },
      allowedChangedAnchorIds: ["p2"],
    });
    expect(result.passed).toBe(true);
  });

  it("新增节点产生警告但不失败", () => {
    const result = verifyTextUnchanged({
      before: { p1: "h1" },
      after: { p1: "h1", p9: "h9" },
      allowedChangedAnchorIds: [],
    });
    expect(result.passed).toBe(true);
    expect(result.warnings.some((w) => w.includes("p9"))).toBe(true);
  });

  it("空输入给出一条通过的占位 check", () => {
    const result = verifyTextUnchanged({ before: {}, after: {}, allowedChangedAnchorIds: [] });
    expect(result.passed).toBe(true);
    expect(result.checks).toHaveLength(1);
    expect(result.checks[0]!.name).toBe("text-unchanged");
  });
});

describe("verifyStructure", () => {
  it("完全一致 → 通过", () => {
    const result = verifyStructure(counts(), counts());
    expect(result.passed).toBe(true);
    expect(result.level).toBe("structure");
    expect(result.checks).toHaveLength(10);
  });

  it("数量不同且无预期变化 → 失败", () => {
    const result = verifyStructure(counts(), counts({ paragraphs: 11 }));
    expect(result.passed).toBe(false);
    const check = result.checks.find((c) => c.name === "structure:paragraphs")!;
    expect(check.expected).toBe(10);
    expect(check.actual).toBe(11);
  });

  it("符合预期变化量 → 通过", () => {
    const result = verifyStructure(counts(), counts({ paragraphs: 12 }), { paragraphs: 2 });
    expect(result.passed).toBe(true);
  });

  it("预期变化量与实际不符 → 失败", () => {
    const result = verifyStructure(counts(), counts({ paragraphs: 12 }), { paragraphs: 1 });
    expect(result.passed).toBe(false);
  });

  it("expectedDelta 含未知字段时给出警告", () => {
    const result = verifyStructure(counts(), counts(), { 未知字段: 1 } as never);
    expect(result.warnings.some((w) => w.includes("未知字段"))).toBe(true);
  });
});

describe("verifyFormat", () => {
  it("期望字段全部一致 → 通过", () => {
    const result = verifyFormat({ bold: true, size: 12 }, { bold: true, size: 12, color: "red" });
    expect(result.passed).toBe(true);
    expect(result.level).toBe("format");
    // 只比较期望里出现的字段
    expect(result.checks).toHaveLength(2);
  });

  it("字段不一致 → 失败", () => {
    const result = verifyFormat({ bold: true }, { bold: false });
    expect(result.passed).toBe(false);
    expect(result.checks[0]).toMatchObject({ name: "format:bold", expected: true, actual: false, passed: false });
  });

  it("对象字段按结构比较，键序不影响结果", () => {
    const result = verifyFormat(
      { indent: { left: 2, right: 1 } },
      { indent: { right: 1, left: 2 } },
    );
    expect(result.passed).toBe(true);
  });

  it("对象字段内容不同 → 失败", () => {
    const result = verifyFormat({ indent: { left: 2 } }, { indent: { left: 3 } });
    expect(result.passed).toBe(false);
  });

  it("数组字段按顺序比较", () => {
    expect(verifyFormat({ tabs: [1, 2] }, { tabs: [1, 2] }).passed).toBe(true);
    expect(verifyFormat({ tabs: [1, 2] }, { tabs: [2, 1] }).passed).toBe(false);
  });

  it("空期望 → 通过并给出占位 check", () => {
    const result = verifyFormat({}, { bold: true });
    expect(result.passed).toBe(true);
    expect(result.checks[0]!.name).toBe("format:none-requested");
  });
});

describe("diffNodes", () => {
  it("无变化 → 全空", () => {
    const nodes = [paragraph("p1", "甲"), paragraph("p2", "乙")];
    expect(diffNodes(nodes, nodes)).toEqual({ added: [], removed: [], changed: [] });
  });

  it("检测新增与删除", () => {
    const before = [paragraph("p1", "甲"), paragraph("p2", "乙")];
    const after = [paragraph("p1", "甲"), paragraph("p3", "丙")];
    const diff = diffNodes(before, after);
    expect(diff.added).toEqual(["p3"]);
    expect(diff.removed).toEqual(["p2"]);
    expect(diff.changed).toEqual([]);
  });

  it("检测字段变化并列出字段名", () => {
    const before = [paragraph("p1", "甲")];
    const after = [{ ...paragraph("p1", "甲"), text: "乙", textHash: hashText("乙") }];
    const diff = diffNodes(before, after);
    expect(diff.changed).toHaveLength(1);
    expect(diff.changed[0]!.anchorId).toBe("p1");
    expect(diff.changed[0]!.fields).toContain("text");
    expect(diff.changed[0]!.fields).toContain("textHash");
  });

  it("忽略 version 与邻居哈希（被动推导值不算改动）", () => {
    const before = [paragraph("p1", "甲")];
    const after = [{ ...paragraph("p1", "甲"), version: 9, neighborBeforeHash: "x", neighborAfterHash: "y" }];
    expect(diffNodes(before, after).changed).toEqual([]);
  });

  it("formatSnapshot 按键序无关方式比较", () => {
    const before = [{ ...paragraph("p1", "甲"), formatSnapshot: { bold: true, size: 12 } }];
    const after = [{ ...paragraph("p1", "甲"), formatSnapshot: { size: 12, bold: true } }];
    expect(diffNodes(before, after).changed).toEqual([]);

    const changed = [{ ...paragraph("p1", "甲"), formatSnapshot: { bold: false, size: 12 } }];
    const diff = diffNodes(before, changed);
    expect(diff.changed[0]!.fields).toEqual(["formatSnapshot"]);
  });

  it("chapterPath 变化会被检出", () => {
    const before = [paragraph("p1", "甲", { chapterPath: ["第一章"] })];
    const after = [paragraph("p1", "甲", { chapterPath: ["第二章"] })];
    expect(diffNodes(before, after).changed[0]!.fields).toEqual(["chapterPath"]);
  });

  it("chapterPath 相同（内容一致）不算变化", () => {
    const before = [paragraph("p1", "甲", { chapterPath: ["第一章"] })];
    const after = [paragraph("p1", "甲", { chapterPath: ["第一章"] })];
    expect(diffNodes(before, after).changed).toEqual([]);
  });

  it("空列表之间比较", () => {
    expect(diffNodes([], [])).toEqual({ added: [], removed: [], changed: [] });
    expect(diffNodes([], [paragraph("p1", "甲")]).added).toEqual(["p1"]);
    expect(diffNodes([paragraph("p1", "甲")], []).removed).toEqual(["p1"]);
  });
});
