import { describe, expect, it } from "vitest";
import { appReducer, INITIAL_STATE } from "../state/store.js";
import { parseAnchorId } from "./toolExecutor.js";

/**
 * 锚点解析必须认得**所有**种类，而不是只有段落。
 *
 * 实测问题（用户截图）：模型调 inspect_table 传了 `table:0`，
 * 工具回一句"无法解析锚点 table:0"——因为解析器只写了 /^p_(\d+)$/。
 * 索引里明明有 t_0（表格），但工具不认；模型又不知道锚点长什么样，
 * 只能猜，猜错再猜，一轮对话就这么烧掉了。
 */

describe("parseAnchorId", () => {
  it("认得每一种索引里真实存在的锚点", () => {
    expect(parseAnchorId("p_12")).toEqual({ kind: "paragraph", index: 12 });
    expect(parseAnchorId("t_0")).toEqual({ kind: "table", index: 0 });
    expect(parseAnchorId("fld_1")).toEqual({ kind: "field", index: 1 });
    expect(parseAnchorId("bm_2")).toEqual({ kind: "bookmark", index: 2 });
    expect(parseAnchorId("sec_0")).toEqual({ kind: "section", index: 0 });
  });

  it("单元格锚点不会被误判成表格", () => {
    // t_0r1c2 如果先走表格规则会被截成 t_0，指向整张表而不是那一格。
    expect(parseAnchorId("t_0r1c2")).toEqual({ kind: "cell", index: 0 });
  });

  it("容忍模型常见的几种写法", () => {
    // 这些是同一个意思的不同写法，纠正它们不掩盖歧义；拒绝只会让模型反复重试。
    expect(parseAnchorId("table:0")).toEqual({ kind: "table", index: 0 });
    expect(parseAnchorId("table_3")).toEqual({ kind: "table", index: 3 });
    expect(parseAnchorId("tbl_2")).toEqual({ kind: "table", index: 2 });
    expect(parseAnchorId("paragraph:7")).toEqual({ kind: "paragraph", index: 7 });
    expect(parseAnchorId("P_4")).toEqual({ kind: "paragraph", index: 4 });
  });

  it("真正无效的输入仍然返回 null", () => {
    for (const bad of ["", "  ", "p_abc", "p_1x", "q_1", "table:", "t_"]) {
      expect(parseAnchorId(bad)).toBeNull();
    }
  });

  it("前后空格不影响解析", () => {
    expect(parseAnchorId("  t_2  ")).toEqual({ kind: "table", index: 2 });
  });
});

describe("Tool progress in a conversation turn", () => {
  it("keeps the tool event attached to the same reply when its final answer replaces progress text", () => {
    const draft = appReducer(INITIAL_STATE, {
      type: "chat/add",
      entry: { id: "a1", role: "assistant", content: "正在查找", streaming: true, createdAt: "2026-12-03T00:00:00Z" },
    });
    const reading = appReducer(draft, {
      type: "trace/start",
      entry: { id: "tool1", tool: "search_text", status: "running", argumentsSummary: "", startedAt: "", bubbleId: "a1" },
    });
    const finished = appReducer(reading, { type: "chat/finish", id: "a1", content: "回答和原文" });
    expect(finished.chat).toMatchObject([{ id: "a1", content: "回答和原文", streaming: false }]);
    expect(finished.toolTrace).toMatchObject([{ id: "tool1", bubbleId: "a1" }]);
  });
});
