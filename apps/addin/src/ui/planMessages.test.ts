/**
 * planMessages 的 i18n 接线证据（M2）：
 * 纯逻辑来自 @word-agent/engine，但界面文案必须随 addin 的 t() 切换语言，
 * 而不是永远落到引擎内置的 zh-CN 默认文案。
 */
import { afterEach, describe, expect, it } from "vitest";
import { setLocale } from "../i18n/index.js";
import { buildLocalizedPlanDiff, describePlanImpact } from "./planMessages.js";

function op(tool: string, args: Record<string, unknown> = {}, mutating = true) {
  return { tool, arguments: args, mutating };
}

const nodes = { getNode: (anchorId: string) => anchorId === "p_0" ? { text: "原文第一段" } as never : undefined };

afterEach(() => setLocale("zh-CN"));

describe("计划卡片文案走 addin i18n 端口", () => {
  it("zh-CN：预计影响按受影响的段落数统计", () => {
    expect(describePlanImpact([])).toBe("仅读取（0 个读取操作），不改动文档");
    expect(describePlanImpact([op("format_text", { anchorIds: ["p_1", "p_2", "p_3"] }), op("search_text", {}, false)])).toBe(
      "修改 3 处（1 个写操作），另有 1 个只读操作",
    );
    expect(describePlanImpact([op("delete_range"), op("format_text")])).toContain("不会被执行");
  });

  it("en-US：同一份计划的影响描述切到英文（不是引擎默认中文）", () => {
    setLocale("en-US");
    expect(describePlanImpact([])).toBe("Read-only (0 read operation(s)); the document will not change");
    expect(describePlanImpact([op("format_text", { anchorIds: ["p_1", "p_2", "p_3"] }), op("search_text", {}, false)])).toBe(
      "Change 3 location(s) (1 write operation(s)), plus 1 read operation(s)",
    );
    expect(describePlanImpact([op("delete_range"), op("format_text")])).toContain("will not run");
  });

  it("修改对照的占位文案随 locale 切换（引擎 buildPlanDiff + addin 文案端口）", () => {
    const insert = op("insert_text", { text: "新增", position: "end" });
    expect(buildLocalizedPlanDiff([insert], null)).toEqual({ before: "（文档末尾）", after: "（文档末尾）\n新增" });
    expect(buildLocalizedPlanDiff([op("replace_selection", { text: "新" })], null)).toEqual({ before: "（当前选区）", after: "新" });
    expect(buildLocalizedPlanDiff([op("delete_range", { range: { startParagraph: 0, endParagraph: 0 } })], nodes)).toEqual({
      before: "原文第一段",
      after: "（删除以上 1 段）",
    });

    setLocale("en-US");
    expect(buildLocalizedPlanDiff([insert], null)).toEqual({ before: "(end of document)", after: "(end of document)\n新增" });
    expect(buildLocalizedPlanDiff([op("replace_selection", { text: "new" })], null)).toEqual({ before: "(current selection)", after: "new" });
    expect(buildLocalizedPlanDiff([op("delete_range", { range: { startParagraph: 0, endParagraph: 0 } })], nodes)).toEqual({
      before: "原文第一段",
      after: "(delete these 1 paragraph(s))",
    });
  });
});
