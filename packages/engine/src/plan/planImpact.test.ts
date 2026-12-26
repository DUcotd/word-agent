import { describe, expect, it } from "vitest";
import {
  DEFAULT_PLAN_IMPACT_MESSAGES,
  affectedTargetsOf,
  describeImpact,
  shiftsParagraphIndexes,
  structuralConflictOf,
  type PlanImpactMessages,
} from "./planImpact.js";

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

describe("shiftsParagraphIndexes：会移动后续段落下标的操作", () => {
  it("delete_range 总是移动下标", () => {
    expect(shiftsParagraphIndexes({ tool: "delete_range", arguments: { range: { startParagraph: 1, endParagraph: 2 } } })).toBe(true);
  });

  it("insert_text / replace_selection 含换行时移动下标（\\r、\\n、\\r\\n 都算）", () => {
    expect(shiftsParagraphIndexes({ tool: "insert_text", arguments: { text: "甲\n乙" } })).toBe(true);
    expect(shiftsParagraphIndexes({ tool: "replace_selection", arguments: { text: "甲\r\n乙" } })).toBe(true);
    expect(shiftsParagraphIndexes({ tool: "replace_selection", arguments: { text: "甲\r乙" } })).toBe(true);
  });

  it("单行文本与格式类工具不移动下标", () => {
    expect(shiftsParagraphIndexes({ tool: "insert_text", arguments: { text: "一句话" } })).toBe(false);
    expect(shiftsParagraphIndexes({ tool: "format_text", arguments: { text: "甲\n乙" } })).toBe(false);
    expect(shiftsParagraphIndexes({ tool: "insert_text", arguments: {} })).toBe(false);
  });
});

describe("structuralConflictOf：结构性冲突在执行前就被识别", () => {
  const op = (tool: string, args: Record<string, unknown> = {}, mutating = true) => ({ tool, arguments: args, mutating });

  it("删除 + 其他写操作 → 冲突", () => {
    expect(structuralConflictOf([op("delete_range"), op("format_text")])).toBe(true);
  });

  it("插入含换行 + 其他写操作 → 冲突", () => {
    expect(structuralConflictOf([op("insert_text", { text: "甲\n乙" }), op("format_text")])).toBe(true);
  });

  it("多个非结构写操作、或单独结构操作 → 不冲突", () => {
    expect(structuralConflictOf([op("format_text"), op("apply_style")])).toBe(false);
    expect(structuralConflictOf([op("delete_range")])).toBe(false);
    expect(structuralConflictOf([op("insert_text", { text: "甲\n乙" })])).toBe(false);
  });

  it("只读操作不参与（即使 tool 名像结构操作）", () => {
    expect(structuralConflictOf([op("delete_range", {}, false), op("format_text")])).toBe(false);
  });

  it("describeImpact 优先说明冲突而不是算影响数量", () => {
    const text = describeImpact([op("delete_range"), op("format_text")]);
    expect(text).toBe(DEFAULT_PLAN_IMPACT_MESSAGES.structuralConflict());
    expect(text).toContain("不会被执行");
  });
});

describe("PlanImpactMessages：i18n 文案端口", () => {
  it("默认实现与迁移前 zh-CN 文案一致", () => {
    expect(describeImpact([op({}, false), op({}, false)])).toBe("仅读取（2 个读取操作），不改动文档");
    expect(describeImpact([op({ anchorIds: ["p_1", "p_2"] })])).toBe("修改 2 处（1 个写操作）");
    expect(describeImpact([op({ anchorId: "p_1" }), op({}, false)])).toBe("修改 1 处（1 个写操作），另有 1 个只读操作");
  });

  it("addin 可注入基于 t() 的英文文案", () => {
    const en: PlanImpactMessages = {
      readOnly: (n) => "Read-only (" + n + " read operation(s)); the document will not change",
      structuralConflict: () => "Mixes paragraph deletion with other edits — this plan will not run.",
      mutate: (targets, ops) => "Change " + targets + " location(s) (" + ops + " write operation(s))",
      withReadOnly: (base, n) => base + ", plus " + n + " read operation(s)",
    };
    expect(describeImpact([op({ anchorIds: ["p_1", "p_2"] })], en)).toBe("Change 2 location(s) (1 write operation(s))");
    expect(describeImpact([op({}, false)], en)).toContain("Read-only");
    expect(describeImpact([op({ anchorId: "p_1" }), op({}, false)], en)).toContain("plus 1 read operation(s)");
    const structural = [
      { mutating: true, tool: "delete_range", arguments: {} },
      { mutating: true, tool: "format_text", arguments: {} },
    ];
    expect(describeImpact(structural, en)).toContain("will not run");
  });
});
