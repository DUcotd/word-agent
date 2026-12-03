import { describe, expect, it } from "vitest";
import type { CapabilityId, CapabilityMatrix } from "@word-agent/protocol";
import { TOOL_SPECS, capabilitiesSatisfied, getToolSpec, highRiskToolNames, listToolsFor } from "./registry.js";

function makeMatrix(available: CapabilityId[]): CapabilityMatrix {
  const capabilities: CapabilityMatrix["capabilities"] = {};
  for (const id of available) {
    capabilities[id] = { id, status: "available", source: "runtime-probe", observedAt: new Date(0).toISOString() };
  }
  return {
    host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
    capabilities,
    probedAt: new Date(0).toISOString(),
    probeVersion: "test",
  };
}

const FULL = makeMatrix([
  "WordApi.1.1",
  "WordApiDesktop.1.2",
  "WordApiDesktop.1.4",
  "ComBridge.paragraphFormat",
  "ComBridge.tableRow",
  "ComBridge.measure",
  "ComBridge.omath",
  "Office.getFile.Pdf",
  "PdfAnalyzer.layout",
]);

describe("listToolsFor 能力过滤", () => {
  it("全部能力可用时，ask 模式只给只读工具", () => {
    const tools = listToolsFor({ matrix: FULL, mode: "ask" });
    expect(tools.every((tool) => tool.sideEffect === "read")).toBe(true);
    expect(tools.map((tool) => tool.name)).toEqual([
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
      "scan_citations",
      "get_range_information",
      "get_omaths",
      "export_pdf",
    ]);
  });

  it("edit 与 agent 模式返回全部 27 个工具", () => {
    expect(listToolsFor({ matrix: FULL, mode: "edit" })).toHaveLength(27);
    expect(listToolsFor({ matrix: FULL, mode: "agent" })).toHaveLength(27);
  });

  it("COM 不可用时，依赖 COM 的工具从列表消失", () => {
    const noCom = makeMatrix(["WordApi.1.1", "WordApiDesktop.1.2", "WordApiDesktop.1.4", "Office.getFile.Pdf"]);
    const names = listToolsFor({ matrix: noCom, mode: "edit" }).map((tool) => tool.name);
    expect(names).not.toContain("set_paragraph_layout");
    expect(names).not.toContain("set_table_row_cant_split");
    expect(names).not.toContain("get_range_information");
    expect(names).not.toContain("get_omaths");
    // Office.js 基础编辑照常可用（计划 4.9.1）
    expect(names).toContain("format_text");
    expect(names).toContain("get_document_info");
  });

  it("WordApi 1.1 缺失时所有工具都不可用（基础能力是全体的前提）", () => {
    expect(listToolsFor({ matrix: makeMatrix([]), mode: "agent" })).toEqual([]);
  });

  it("PDF 分析服务缺失时 measure_page_gaps 消失，但 export_pdf 仍在", () => {
    const noPdfAnalyzer = makeMatrix(["WordApi.1.1", "Office.getFile.Pdf"]);
    const names = listToolsFor({ matrix: noPdfAnalyzer, mode: "agent" }).map((tool) => tool.name);
    expect(names).not.toContain("measure_page_gaps");
    expect(names).toContain("export_pdf");
  });

  it("未探测的能力一律视为不可用（失败关闭）", () => {
    const partial: CapabilityMatrix = {
      ...FULL,
      capabilities: {
        ...FULL.capabilities,
        "WordApiDesktop.1.2": { ...FULL.capabilities["WordApiDesktop.1.2"]!, status: "unverified" },
      },
    };
    const names = listToolsFor({ matrix: partial, mode: "agent" }).map((tool) => tool.name);
    expect(names).not.toContain("get_page_count");
    expect(names).not.toContain("get_page_of_node");
  });
});

describe("listToolsFor 模式过滤", () => {
  it("ask 模式永远不含写工具", () => {
    const tools = listToolsFor({ matrix: FULL, mode: "ask" });
    expect(tools.some((tool) => tool.sideEffect !== "read")).toBe(false);
  });

  it("edit/agent 模式包含高风险写工具（由 Policy 决定是否确认）", () => {
    for (const mode of ["edit", "agent"] as const) {
      expect(listToolsFor({ matrix: FULL, mode }).map((tool) => tool.name)).toContain("delete_range");
    }
  });
});

describe("registry 辅助函数", () => {
  it("capabilitiesSatisfied 要求全部能力可用", () => {
    expect(capabilitiesSatisfied(FULL, ["WordApi.1.1"])).toBe(true);
    expect(capabilitiesSatisfied(FULL, ["WordApi.1.1", "ComBridge.omath"])).toBe(true);
    expect(capabilitiesSatisfied(FULL, ["ComBridge.undoRecord"])).toBe(false);
    expect(capabilitiesSatisfied(FULL, [])).toBe(true);
  });

  it("highRiskToolNames 返回高风险工具", () => {
    expect(highRiskToolNames()).toEqual(["delete_range"]);
  });

  it("TOOL_SPECS 与 getToolSpec 保持一致", () => {
    for (const spec of TOOL_SPECS) expect(getToolSpec(spec.name)).toBe(spec);
  });
});
