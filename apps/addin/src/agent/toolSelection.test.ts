import { describe, expect, it } from "vitest";
import type { CapabilityMatrix, CapabilityRecord } from "@word-agent/protocol";
import { selectTools, selectToolsForMode } from "./agentClient.js";

/**
 * 工具暴露口径错了，用户看到的要么是"助手什么都不会"，要么是"助手反复失败"。
 * 这两个方向都很糟，所以这里把口径钉死：**已知不可用才剔除，未知保留**。
 */

function matrix(records: Record<string, CapabilityRecord["status"]>): CapabilityMatrix {
  const capabilities: Record<string, CapabilityRecord> = {};
  for (const [id, status] of Object.entries(records)) {
    capabilities[id] = { id: id as CapabilityRecord["id"], status, source: "runtime-probe", observedAt: "2026-01-01T00:00:00.000Z" };
  }
  return {
    host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
    capabilities,
    probedAt: "2026-01-01T00:00:00.000Z",
    probeVersion: "test",
  };
}

const names = (tools: Array<{ name: string }>) => tools.map((tool) => tool.name);

describe("selectToolsForMode", () => {
  it("ask 模式只给只读工具", () => {
    expect(names(selectToolsForMode("ask")).every((n) => ["get_document_info", "get_outline", "read_paragraphs", "read_node", "search_text", "get_selection", "get_page_count", "get_page_of_node", "inspect_layout", "inspect_table", "measure_page_gaps", "scan_citations", "get_range_information", "get_omaths", "export_pdf"].includes(n))).toBe(true);
  });

  it("edit 与 agent 给出全部 28 个工具", () => {
    expect(selectToolsForMode("edit")).toHaveLength(28);
    expect(selectToolsForMode("agent")).toHaveLength(28);
  });
});

describe("selectTools", () => {
  it("能力矩阵为 null 时不过滤（首屏竞态不能把工具全藏起来）", () => {
    expect(selectTools({ mode: "edit", capabilities: null })).toHaveLength(28);
  });

  it("未记录的能力视为未知，保留工具", () => {
    // 只探测了要求集，ComBridge.* 完全没有记录——这是任务窗格启动后的真实状态。
    const tools = selectTools({ mode: "edit", capabilities: matrix({ "WordApi.1.1": "available" }) });
    expect(names(tools)).toContain("set_paragraph_layout");
    expect(names(tools)).toContain("get_range_information");
  });

  it("明确不可用的能力剔除对应工具", () => {
    const tools = selectTools({
      mode: "edit",
      capabilities: matrix({ "ComBridge.paragraphFormat": "unavailable" }),
    });
    expect(names(tools)).not.toContain("set_paragraph_layout");
    // 同文件里的另一个工具不受牵连：能力是逐工具声明的。
    expect(names(tools)).toContain("set_table_row_cant_split");
  });

  it("unverified 不等于 unavailable：仍然暴露", () => {
    const tools = selectTools({
      mode: "edit",
      capabilities: matrix({ "ComBridge.measure": "unverified" }),
    });
    expect(names(tools)).toContain("get_range_information");
  });

  it("ask 模式下的能力过滤仍然只作用于只读工具", () => {
    const tools = selectTools({
      mode: "ask",
      capabilities: matrix({ "ComBridge.paragraphFormat": "unavailable" }),
    });
    expect(names(tools).every((n) => !n.startsWith("set_"))).toBe(true);
  });

  it("导出 PDF 在缺少 Office.getFile.Pdf 时被剔除", () => {
    const tools = selectTools({ mode: "ask", capabilities: matrix({ "Office.getFile.Pdf": "unavailable" }) });
    expect(names(tools)).not.toContain("export_pdf");
  });

  it("过滤后仍保留顺序（工具列表顺序即契约顺序）", () => {
    const tools = selectTools({ mode: "edit", capabilities: matrix({ "ComBridge.omath": "unavailable" }) });
    const idx = names(tools);
    expect(idx.indexOf("get_range_information")).toBeLessThan(idx.indexOf("export_pdf"));
  });
});
