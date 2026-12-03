import { describe, expect, it } from "vitest";
import type { ToolSpec } from "@word-agent/protocol";
import { TOOL_SPECS } from "@word-agent/tools";
import { VIEW_ONLY_TOOLS, isMutatingTool } from "./toolExecutor.js";

/**
 * "这个工具要不要用户批准"是产品语义里最容易被写错的一条。
 *
 * 之前的口径是 `sideEffect !== "read"`，于是视图类工具也被当成写操作：
 * 用户说"跳到第 5 页"，Edit 模式弹出一张**需要批准的修改计划**，
 * 自主模式下还要先做任务授权。为了让屏幕滚一下而征求许可。
 *
 * 正确的口径是"会不会改变**文档内容**"。
 */

function spec(name: string, sideEffect: ToolSpec["sideEffect"]): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object" },
    requires: [],
    sideEffect,
    supportsDryRun: false,
    riskLevel: "low",
  };
}

describe("视图类工具不需要批准", () => {
  it("goto_page / scroll_window / toggle_ribbon 不算写操作", () => {
    expect(isMutatingTool(spec("goto_page", "layout"))).toBe(false);
    expect(isMutatingTool(spec("scroll_window", "layout"))).toBe(false);
    expect(isMutatingTool(spec("toggle_ribbon", "layout"))).toBe(false);
  });

  it("名单里的名字确实都是真实工具（防止写成幻影名）", () => {
    const real = new Set(TOOL_SPECS.map((s) => s.name));
    for (const name of VIEW_ONLY_TOOLS) {
      expect(real.has(name), name).toBe(true);
    }
  });
});

describe("真正改文档的 layout 工具仍然需要批准", () => {
  it("set_paragraph_layout 改的是分页属性，属于文档内容", () => {
    const real = TOOL_SPECS.find((s) => s.name === "set_paragraph_layout")!;
    expect(isMutatingTool(real)).toBe(true);
  });

  it("set_table_row_cant_split 同理", () => {
    const real = TOOL_SPECS.find((s) => s.name === "set_table_row_cant_split")!;
    expect(isMutatingTool(real)).toBe(true);
  });
});

describe("基本口径", () => {
  it("只读工具不算写操作", () => {
    expect(isMutatingTool(spec("read_paragraphs", "read"))).toBe(false);
  });

  it("所有 write 类工具都算写操作", () => {
    for (const s of TOOL_SPECS.filter((x) => x.sideEffect === "write")) {
      expect(isMutatingTool(s), s.name).toBe(true);
    }
  });

  it("spec 为空时返回 false（不因缺信息而要求批准）", () => {
    expect(isMutatingTool(undefined)).toBe(false);
  });

  it("视图类工具在真实工具集里全部被正确归类", () => {
    const layoutTools = TOOL_SPECS.filter((s) => s.sideEffect === "layout");
    for (const s of layoutTools) {
      const expected = !VIEW_ONLY_TOOLS.has(s.name);
      expect(isMutatingTool(s), s.name).toBe(expected);
    }
  });
});
