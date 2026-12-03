import { describe, expect, it } from "vitest";
import type { CapabilityId, JsonSchema, ToolSpec } from "@word-agent/protocol";
import { TOOL_SPECS, getToolSpec } from "../registry.js";
import { COM_TOOLS } from "./comTools.js";
import { LAYOUT_TOOLS } from "./layoutTools.js";
import { PAGE_TOOLS } from "./pageTools.js";
import { READ_TOOLS } from "./readTools.js";
import { TEXT_TOOLS } from "./textTools.js";

/** 计划第 6 章列出的 27 个工具 + 第 71 轮补上的 backup_copy，顺序即契约顺序。 */
const EXPECTED_TOOL_NAMES = [
  "get_document_info",
  "get_outline",
  "read_paragraphs",
  "read_node",
  "search_text",
  "get_selection",
  "get_page_count",
  "get_page_of_node",
  "inspect_layout",
  "inspect_table",
  "measure_page_gaps",
  "replace_selection",
  "insert_text",
  "delete_range",
  "format_text",
  "format_paragraph",
  "apply_style",
  "set_superscript",
  "scan_citations",
  "set_paragraph_layout",
  "set_table_row_cant_split",
  "goto_page",
  "scroll_window",
  "toggle_ribbon",
  "get_range_information",
  "get_omaths",
  "export_pdf",
  "backup_copy",
];

const ALL_CAPABILITIES: CapabilityId[] = [
  "WordApi.1.1",
  "WordApiDesktop.1.2",
  "WordApiDesktop.1.4",
  "ComBridge.paragraphFormat",
  "ComBridge.tableRow",
  "ComBridge.measure",
  "ComBridge.omath",
  "Office.getFile.Pdf",
  "PdfAnalyzer.layout",
  "ComBridge.saveCopy",
];

describe("28 个工具定义", () => {
  it("工具名与顺序与计划第 6 章一致（含 backup_copy）", () => {
    expect(TOOL_SPECS.map((spec) => spec.name)).toEqual(EXPECTED_TOOL_NAMES);
    expect(TOOL_SPECS).toHaveLength(28);
  });

  it("分组文件覆盖全部工具且不重复", () => {
    const grouped = [...READ_TOOLS, ...PAGE_TOOLS, ...TEXT_TOOLS, ...LAYOUT_TOOLS, ...COM_TOOLS].map((spec) => spec.name);
    expect(new Set(grouped).size).toBe(grouped.length);
    expect(grouped.sort()).toEqual([...EXPECTED_TOOL_NAMES].sort());
  });

  it("页面工具与版面写工具分文件：可用性前提不同", () => {
    expect(PAGE_TOOLS.some((tool) => tool.requires.includes("WordApiDesktop.1.2"))).toBe(true);
    expect(LAYOUT_TOOLS.every((tool) => tool.requires.every((id) => id.startsWith("ComBridge.")))).toBe(true);
    // 版面写工具必须支持 dryRun；页面工具（含仅视图）一律不支持
    expect(LAYOUT_TOOLS.every((tool) => tool.supportsDryRun)).toBe(true);
    expect(PAGE_TOOLS.every((tool) => !tool.supportsDryRun)).toBe(true);
  });

  it("每个 spec 的必填字段完整且自洽", () => {
    for (const spec of TOOL_SPECS) {
      expect(spec.version, spec.name).toMatch(/^\d+\.\d+\.\d+$/);
      expect(spec.description.length, spec.name).toBeGreaterThan(10);
      expect(spec.inputSchema.type, spec.name).toBe("object");
      expect(spec.inputSchema.additionalProperties, spec.name).toBe(false);
      expect(spec.requires.length, spec.name).toBeGreaterThan(0);
      expect(["read", "write", "layout"], spec.name).toContain(spec.sideEffect);
      expect(["low", "medium", "high"], spec.name).toContain(spec.riskLevel);
      expect(spec.preferredAdapter, spec.name).toBeDefined();
    }
  });

  /** 只改变视图、不修改文档内容的工具：dryRun 对它们没有意义。 */
  const VIEW_ONLY_TOOLS = new Set(["goto_page", "scroll_window", "toggle_ribbon"]);

  /*
   * 第三种分类：写**文件**但不写**当前文档**。
   *
   * backup_copy 用 SaveCopyAs 在临时目录生成一份副本，当前文档一个字节都不动。
   * 它不该支持 dryRun——dryRun 的语义是"演练一次写操作但不落盘"，
   * 而备份的全部价值就是真的产出一份文件；演练版会让人以为"已经备份过了"。
   */
  const WRITES_FILE_NOT_DOCUMENT = new Set(["backup_copy"]);

  it("修改文档的工具都支持 dryRun，只读/仅视图/只写文件的工具不支持", () => {
    for (const spec of TOOL_SPECS) {
      if (WRITES_FILE_NOT_DOCUMENT.has(spec.name)) {
        expect(spec.supportsDryRun, spec.name).toBe(false);
        continue;
      }
      const mutatesDocument = spec.sideEffect !== "read" && !VIEW_ONLY_TOOLS.has(spec.name);
      if (mutatesDocument) {
        expect(spec.supportsDryRun, spec.name).toBe(true);
        expect(Object.keys(spec.inputSchema.properties ?? {}), spec.name).toContain("dryRun");
      } else {
        expect(spec.supportsDryRun, spec.name).toBe(false);
        expect(Object.keys(spec.inputSchema.properties ?? {}), spec.name).not.toContain("dryRun");
      }
    }
  });

  it("仅视图工具确实只改变视图，不被当作文档写操作", () => {
    for (const name of VIEW_ONLY_TOOLS) {
      const spec = getToolSpec(name) as ToolSpec;
      expect(spec.sideEffect, name).toBe("layout");
      expect(spec.riskLevel, name).toBe("low");
    }
  });

  it("写工具的 required 里不包含 dryRun（有默认值，不应强制模型传）", () => {
    for (const spec of TOOL_SPECS) {
      expect(spec.inputSchema.required ?? [], spec.name).not.toContain("dryRun");
    }
  });

  it("高风险工具与 protocol 的 HIGH_RISK_TOOLS 口径一致", () => {
    const high = TOOL_SPECS.filter((spec) => spec.riskLevel === "high").map((spec) => spec.name);
    expect(high).toEqual(["delete_range"]);
  });

  it("每个工具声明的能力都在这份测试的能力全集内（避免拼写错误悄悄禁用工具）", () => {
    for (const spec of TOOL_SPECS) {
      for (const capability of spec.requires) {
        expect(ALL_CAPABILITIES, `${spec.name} 声明了未知能力 ${capability}`).toContain(capability);
      }
    }
  });

  it("getToolSpec 命中已知工具，未知名返回 undefined", () => {
    expect(getToolSpec("format_text")?.name).toBe("format_text");
    expect(getToolSpec("nope")).toBeUndefined();
  });

  it("PAGE_TOOLS 覆盖页面查询与视图控制", () => {
    expect(PAGE_TOOLS.map((tool) => tool.name)).toEqual([
      "get_page_count",
      "get_page_of_node",
      "measure_page_gaps",
      "goto_page",
      "scroll_window",
      "toggle_ribbon",
      "get_range_information",
      "get_omaths",
      "export_pdf",
      "backup_copy",
    ]);
  });

  it("每个 schema 的 required 字段都在 properties 中声明", () => {
    for (const spec of TOOL_SPECS) {
      for (const key of spec.inputSchema.required ?? []) {
        expect(Object.keys(spec.inputSchema.properties ?? {}), `${spec.name}.${key}`).toContain(key);
      }
    }
  });

  it("所有 schema 可序列化为 JSON（模型看到的必须是纯数据）", () => {
    for (const spec of TOOL_SPECS) {
      expect(() => JSON.stringify(spec.inputSchema), spec.name).not.toThrow();
      expect(JSON.parse(JSON.stringify(spec.inputSchema))).toEqual(spec.inputSchema);
    }
  });

  it("复用了 protocol 的 schema 片段（anchorId 描述一致）", () => {
    const readNode = getToolSpec("read_node") as ToolSpec;
    const anchorSchema = (readNode.inputSchema.properties ?? {}).anchorId as JsonSchema;
    expect(anchorSchema.description).toContain("AnchorResolver");
  });
});
