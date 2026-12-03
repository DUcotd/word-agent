import { describe, expect, it } from "vitest";
import { affectedTargetsOf, describeImpact } from "./planImpact.js";

/**
 * "预计影响"是用户点批准前看到的**唯一数量**。
 *
 * 它之前数的是操作数：`format_text` 带 12 个锚点只算"修改 1 处"，
 * 而实际要改 12 个段落——数字比真实影响小一个数量级。
 * 在一个"确认后才执行"的流程里，这比不显示数字更糟：
 * 用户会以为自己已经看清了影响范围。
 */

const op = (args: Record<string, unknown>, mutating = true) => ({ mutating, arguments: args });

describe("affectedTargetsOf", () => {
  it("anchorIds 有几个算几个", () => {
    expect(affectedTargetsOf(op({ anchorIds: ["p_1", "p_2", "p_3"] }))).toBe(3);
  });

  it("单个 anchorId 算 1", () => {
    expect(affectedTargetsOf(op({ anchorId: "p_7" }))).toBe(1);
  });

  it("范围按跨度算（含端点）", () => {
    expect(affectedTargetsOf(op({ range: { startParagraph: 2, endParagraph: 5 } }))).toBe(4);
  });

  it("只给 startParagraph 时算 1 段", () => {
    expect(affectedTargetsOf(op({ range: { startParagraph: 9 } }))).toBe(1);
  });

  it("没有目标信息时算 1（选区/文档末尾）", () => {
    expect(affectedTargetsOf(op({ text: "新文本" }))).toBe(1);
  });

  it("空 anchorIds 退回 1 而不是 0", () => {
    expect(affectedTargetsOf(op({ anchorIds: [] }))).toBe(1);
  });
});

describe("describeImpact", () => {
  it("12 个锚点的格式操作显示「修改 12 处」而不是 1 处", () => {
    const text = describeImpact([op({ anchorIds: Array.from({ length: 12 }, (_, i) => `p_${i}`) })]);
    expect(text).toContain("12 处");
    expect(text).toContain("1 个写操作");
  });

  it("多个操作的目标数相加", () => {
    const text = describeImpact([
      op({ anchorIds: ["p_1", "p_2"] }),
      op({ range: { startParagraph: 5, endParagraph: 7 } }),
    ]);
    expect(text).toContain("5 处");
    expect(text).toContain("2 个写操作");
  });

  it("只有读操作时明确说「不改动文档」", () => {
    const text = describeImpact([op({}, false), op({}, false)]);
    expect(text).toContain("不改动文档");
    expect(text).not.toContain("修改");
  });

  it("读写混合时分别说明", () => {
    const text = describeImpact([op({ anchorIds: ["p_1"] }), op({}, false)]);
    expect(text).toContain("1 处");
    expect(text).toContain("1 个只读操作");
  });

  it("空计划不崩", () => {
    expect(describeImpact([])).toContain("不改动文档");
  });
});
