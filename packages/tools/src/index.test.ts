import { describe, expect, it } from "vitest";
import * as tools from "./index.js";

describe("tools 包出口", () => {
  it("导出契约要求的公共符号", () => {
    for (const name of ["TOOL_SPECS", "getToolSpec", "listToolsFor", "validateToolInput", "READ_TOOLS", "TEXT_TOOLS", "LAYOUT_TOOLS", "PAGE_TOOLS", "COM_TOOLS"]) {
      expect(tools, name).toHaveProperty(name);
    }
  });

  it("不再导出已迁往 engine 的端口与旧执行管线", () => {
    for (const name of ["hasCapability", "EditPipeline", "hashPlan"]) {
      expect(tools, name).not.toHaveProperty(name);
    }
  });

  it("只导出具名符号，没有 default export", () => {
    expect((tools as Record<string, unknown>).default).toBeUndefined();
  });

  it("导出的是 28 个工具，且 listToolsFor 与 TOOL_SPECS 同源", () => {
    expect(tools.TOOL_SPECS).toHaveLength(28);
    const matrix = {
      host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
      capabilities: Object.fromEntries(
        ["WordApi.1.1", "WordApiDesktop.1.2", "WordApiDesktop.1.4", "ComBridge.paragraphFormat", "ComBridge.tableRow", "ComBridge.measure", "ComBridge.omath", "Office.getFile.Pdf", "PdfAnalyzer.layout"].map((id) => [
          id,
          { id, status: "available", source: "runtime-probe", observedAt: new Date(0).toISOString() },
        ]),
      ),
      probedAt: new Date(0).toISOString(),
      probeVersion: "test",
    } as never;
    expect(tools.listToolsFor({ matrix, mode: "agent" })).toHaveLength(27);
  });
});
