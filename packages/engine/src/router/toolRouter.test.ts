import { describe, expect, it } from "vitest";
import type { CapabilityId, CapabilityMatrix, ToolResult, ToolSpec } from "@word-agent/protocol";
import { DEFAULT_ROUTES, ToolRouter, adapterUsable, routeCategoryFor } from "./toolRouter.js";

function makeMatrix(available: CapabilityId[]): CapabilityMatrix {
  const capabilities: CapabilityMatrix["capabilities"] = {};
  for (const id of available) {
    capabilities[id] = {
      id,
      status: "available",
      source: "runtime-probe",
      observedAt: new Date(0).toISOString(),
    };
  }
  return {
    host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
    capabilities,
    probedAt: new Date(0).toISOString(),
    probeVersion: "test",
  };
}

function makeTool(overrides: Partial<ToolSpec> = {}): ToolSpec {
  return {
    name: "set_paragraph_layout",
    version: "1.0.0",
    description: "设置分页属性",
    inputSchema: { type: "object" },
    requires: ["ComBridge.paragraphFormat"],
    sideEffect: "layout",
    supportsDryRun: true,
    riskLevel: "medium",
    ...overrides,
  };
}

const FULL_COM = makeMatrix(["WordApi.1.1", "ComBridge.health", "ComBridge.paragraphFormat", "PdfAnalyzer.layout"]);

describe("ToolRouter 路由表", () => {
  it("默认路由表与计划 4.5.2 一致", () => {
    expect(DEFAULT_ROUTES["text-read"]).toMatchObject({ preferred: "officejs", fallbacks: ["ooxml"] });
    expect(DEFAULT_ROUTES["font-format"]).toMatchObject({ preferred: "officejs", fallbacks: ["ooxml"] });
    expect(DEFAULT_ROUTES["paragraph-edit"]).toMatchObject({ preferred: "officejs", fallbacks: ["ooxml"] });
    expect(DEFAULT_ROUTES.pagination).toMatchObject({ preferred: "com", fallbacks: ["ooxml"] });
    expect(DEFAULT_ROUTES["page-position"]).toMatchObject({ preferred: "com", fallbacks: ["pdf"] });
    expect(DEFAULT_ROUTES.equation).toMatchObject({ preferred: "com", fallbacks: ["ooxml"] });
    expect(DEFAULT_ROUTES["xml-attribute"]).toMatchObject({ preferred: "ooxml", fallbacks: ["com"] });
    expect(DEFAULT_ROUTES["visual-analysis"]).toMatchObject({ preferred: "pdf", fallbacks: ["com"] });
  });

  it("工具名到操作类型的映射覆盖 27 个工具中的关键项", () => {
    expect(routeCategoryFor(makeTool({ name: "get_document_info", sideEffect: "read" }))).toBe("text-read");
    expect(routeCategoryFor(makeTool({ name: "format_text", sideEffect: "write" }))).toBe("font-format");
    expect(routeCategoryFor(makeTool({ name: "set_paragraph_layout" }))).toBe("pagination");
    expect(routeCategoryFor(makeTool({ name: "get_range_information" }))).toBe("page-position");
    expect(routeCategoryFor(makeTool({ name: "get_omaths" }))).toBe("equation");
    expect(routeCategoryFor(makeTool({ name: "inspect_layout" }))).toBe("xml-attribute");
    expect(routeCategoryFor(makeTool({ name: "measure_page_gaps" }))).toBe("visual-analysis");
  });

  it("未登记工具按副作用保守归类", () => {
    expect(routeCategoryFor(makeTool({ name: "unknown_read", sideEffect: "read" }))).toBe("text-read");
    expect(routeCategoryFor(makeTool({ name: "unknown_write", sideEffect: "write" }))).toBe("paragraph-edit");
  });
});

describe("ToolRouter.plan", () => {
  it("COM 可用时复杂分页属性首选 COM，OOXML 兜底", () => {
    const router = new ToolRouter();
    const plan = router.plan({ tool: makeTool(), matrix: FULL_COM, comBound: true, comHealthy: true });
    expect(plan.candidates).toEqual(["com", "ooxml"]);
    expect(plan.tool).toBe("set_paragraph_layout");
    expect(plan.reason).toContain("分页");
  });

  it("COM 不可用时降级到 OOXML，且不把 COM 留在候选里", () => {
    const router = new ToolRouter();
    const plan = router.plan({ tool: makeTool(), matrix: FULL_COM, comBound: false, comHealthy: true });
    expect(plan.candidates).toEqual(["ooxml"]);
    expect(plan.reason).toContain("com 当前不可用");
  });

  it("COM 不健康时同样降级", () => {
    const router = new ToolRouter();
    const plan = router.plan({ tool: makeTool(), matrix: FULL_COM, comBound: true, comHealthy: false });
    expect(plan.candidates).toEqual(["ooxml"]);
  });

  it("视觉分析首选 PDF，COM 作为兜底排在后面", () => {
    const router = new ToolRouter();
    const plan = router.plan({
      tool: makeTool({ name: "measure_page_gaps", requires: ["PdfAnalyzer.layout"], sideEffect: "read" }),
      matrix: FULL_COM,
      comBound: true,
      comHealthy: true,
    });
    expect(plan.candidates).toEqual(["pdf", "com"]);
  });

  it("PDF 不可用且 COM 未绑定时视觉分析无候选", () => {
    const router = new ToolRouter();
    const plan = router.plan({
      tool: makeTool({ name: "measure_page_gaps", requires: ["PdfAnalyzer.layout"], sideEffect: "read" }),
      matrix: makeMatrix(["WordApi.1.1"]),
      comBound: false,
      comHealthy: false,
    });
    expect(plan.candidates).toEqual([]);
  });

  it("全部适配器不可用时 candidates 为空并说明原因", () => {
    const router = new ToolRouter();
    const plan = router.plan({
      tool: makeTool(),
      matrix: makeMatrix([]),
      comBound: false,
      comHealthy: false,
    });
    expect(plan.candidates).toEqual([]);
    expect(plan.reason).toContain("无可用适配器");
  });

  it("未登记的工具按副作用归入路由类别", () => {
    const router = new ToolRouter();
    const custom = new ToolRouter({ ...DEFAULT_ROUTES });
    // sideEffect=layout 的未知工具落到 paragraph-edit（Office.js → OOXML）。
    const plan = custom.plan({
      tool: makeTool({ name: "custom_tool", requires: ["WordApi.1.1"], preferredAdapter: "officejs" }),
      matrix: FULL_COM,
      comBound: true,
      comHealthy: true,
    });
    expect(plan.candidates).toEqual(["officejs", "ooxml"]);
    // 已登记的工具仍按路由表走：文本读取是 Office.js → OOXML。
    expect(
      router.plan({
        tool: makeTool({ name: "read_paragraphs", sideEffect: "read", requires: ["WordApi.1.1"] }),
        matrix: FULL_COM,
        comBound: false,
        comHealthy: false,
      }).candidates,
    ).toEqual(["officejs", "ooxml"]);
  });

  it("空路由表时也给出可用候选", () => {
    const empty = new ToolRouter({} as never);
    const plan = empty.plan({
      tool: makeTool({ name: "get_document_info", sideEffect: "read", requires: ["WordApi.1.1"], preferredAdapter: "officejs" }),
      matrix: FULL_COM,
      comBound: false,
      comHealthy: false,
    });
    expect(plan.candidates).toEqual(["officejs"]);
  });
});

describe("ToolRouter.canSwitch", () => {
  const router = new ToolRouter();

  it("UnknownResult 时禁止切换（必须先协调状态）", () => {
    const result: ToolResult = { ok: false, error: { code: "UnknownResult", message: "COM 超时", retryable: false, requiresReconcile: true } };
    expect(router.canSwitch(result)).toBe(false);
  });

  it("requiresReconcile 时禁止切换", () => {
    const result: ToolResult = { ok: false, error: { code: "AdapterFailure", message: "未知", retryable: false, requiresReconcile: true } };
    expect(router.canSwitch(result)).toBe(false);
  });

  it("已成功或已产生改动节点时禁止切换", () => {
    expect(router.canSwitch({ ok: true, data: {} })).toBe(false);
    expect(
      router.canSwitch({ ok: false, changedNodes: ["a1"], error: { code: "AdapterFailure", message: "x", retryable: false } }),
    ).toBe(false);
  });

  it("确认未产生修改的失败允许切换", () => {
    for (const code of ["CapabilityMissing", "TargetNotFound", "AmbiguousAnchor", "DocumentChanged", "SchemaValidation"] as const) {
      expect(router.canSwitch({ ok: false, error: { code, message: "x", retryable: false } }), code).toBe(true);
    }
  });

  it("Timeout / AdapterFailure 等可能已写入的失败禁止切换", () => {
    for (const code of ["Timeout", "AdapterFailure", "Internal", "PolicyDenied"] as const) {
      expect(router.canSwitch({ ok: false, error: { code, message: "x", retryable: false } }), code).toBe(false);
    }
  });

  it("没有 error 的失败按不可切换处理", () => {
    expect(router.canSwitch({ ok: false })).toBe(false);
  });
});

describe("adapterUsable", () => {
  it("officejs/ooxml 依赖 WordApi.1.1", () => {
    expect(adapterUsable("officejs", FULL_COM, false, false)).toBe(true);
    expect(adapterUsable("ooxml", makeMatrix([]), false, false)).toBe(false);
  });

  it("com 需要已绑定且健康且健康检查可用", () => {
    expect(adapterUsable("com", FULL_COM, true, true)).toBe(true);
    expect(adapterUsable("com", FULL_COM, true, false)).toBe(false);
    expect(adapterUsable("com", makeMatrix(["WordApi.1.1"]), true, true)).toBe(false);
  });

  it("pdf 依赖 PDF 分析服务或原生导出能力", () => {
    expect(adapterUsable("pdf", FULL_COM, false, false)).toBe(true);
    expect(adapterUsable("pdf", makeMatrix(["Office.getFile.Pdf"]), false, false)).toBe(true);
    expect(adapterUsable("pdf", makeMatrix([]), false, false)).toBe(false);
  });
});
