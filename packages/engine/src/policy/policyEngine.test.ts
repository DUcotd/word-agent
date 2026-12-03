import { describe, expect, it } from "vitest";
import type {
  EditPlan,
  OfficeDocumentSession,
  ProtectedRegion,
  ScopeAuthorization,
  ToolSpec,
} from "@word-agent/protocol";
import { PolicyEngine, maxRiskLevel, type PolicyRequest } from "./policyEngine.js";

function makePlan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "plan-1",
    documentId: "doc-1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "调整标题格式",
    constraints: [],
    operations: [],
    protectedRegions: [],
    protectedRegionsKnown: true,
    preconditions: [],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: { maxToolCalls: 10, maxTokens: 1000, maxDurationMs: 1000, maxChangedNodes: 10 },
    status: "approved",
    planHash: "plan-hash-1",
    createdAt: new Date(0).toISOString(),
    ...overrides,
  };
}

function makeTool(overrides: Partial<ToolSpec> = {}): ToolSpec {
  return {
    name: "format_text",
    version: "1.0.0",
    description: "设置字符格式",
    inputSchema: { type: "object" },
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "low",
    ...overrides,
  };
}

function makeSession(overrides: Partial<OfficeDocumentSession> = {}): OfficeDocumentSession {
  return {
    sessionId: "s1",
    officeDocumentId: "doc-1",
    documentHash: "h1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    observedVersion: "v1",
    fullName: null,
    readOnly: false,
    lastValidatedAt: new Date(0).toISOString(),
    ...overrides,
  };
}

function makeScope(overrides: Partial<ScopeAuthorization> = {}): ScopeAuthorization {
  return {
    kind: "task-scope",
    scopeId: "scope-1",
    documentId: "doc-1",
    allowedTools: ["format_text"],
    riskCeiling: "medium",
    maxOperations: 5,
    maxChangedNodes: 20,
    expiresAt: new Date(9_000_000_000_000).toISOString(),
    ...overrides,
  };
}

function makeRequest(overrides: Partial<PolicyRequest> = {}): PolicyRequest {
  return {
    plan: makePlan(),
    tool: makeTool(),
    args: {},
    session: makeSession(),
    approvedPlanHash: "plan-hash-1",
    protectedRegions: [],
    protectedRegionsKnown: true,
    targetAnchorIds: ["a1"],
    operationCountSoFar: 0,
    ...overrides,
  };
}

const engine = new PolicyEngine();

describe("PolicyEngine 九条判定", () => {
  it("1. 只读文档 → DenyReadOnly", () => {
    const decision = engine.evaluate(makeRequest({ session: makeSession({ readOnly: true }) }));
    expect(decision.allow).toBe(false);
    expect(decision.code).toBe("DenyReadOnly");
    expect(decision.reason).toContain("只读");
  });

  it("2. 版本不一致 → DenyDocumentMismatch", () => {
    const decision = engine.evaluate(makeRequest({ session: makeSession({ observedVersion: "v2" }) }));
    expect(decision.code).toBe("DenyDocumentMismatch");
    expect(decision.reason).toContain("v2");
  });

  it("2b. 文档 ID 不一致 → DenyDocumentMismatch", () => {
    const decision = engine.evaluate(makeRequest({ plan: makePlan({ documentId: "doc-2" }) }));
    expect(decision.code).toBe("DenyDocumentMismatch");
    expect(decision.reason).toContain("doc-2");
  });

  it("3. Edit 模式 planHash 不一致 → DenyStalePlan", () => {
    const decision = engine.evaluate(makeRequest({ approvedPlanHash: "old-hash" }));
    expect(decision.code).toBe("DenyStalePlan");
  });

  it("4. Agent 模式缺范围授权 → DenyOutOfScope", () => {
    const decision = engine.evaluate(makeRequest({ approvedPlanHash: null }));
    expect(decision.code).toBe("DenyOutOfScope");
    expect(decision.reason).toContain("ScopeAuthorization");
  });

  it("4b. 工具不在授权列表 → DenyOutOfScope", () => {
    const decision = engine.evaluate(
      makeRequest({ approvedPlanHash: null, scope: makeScope({ allowedTools: ["read_paragraphs"] }) }),
    );
    expect(decision.code).toBe("DenyOutOfScope");
    expect(decision.reason).toContain("format_text");
  });

  it("4c. 目标节点越界 → DenyOutOfScope", () => {
    const decision = engine.evaluate(
      makeRequest({ approvedPlanHash: null, scope: makeScope({ allowedNodeIds: ["a2"] }), targetAnchorIds: ["a1"] }),
    );
    expect(decision.code).toBe("DenyOutOfScope");
    expect(decision.reason).toContain("节点");
  });

  it("4d. 操作数达授权上限 → DenyOutOfScope", () => {
    const decision = engine.evaluate(
      makeRequest({ approvedPlanHash: null, scope: makeScope({ maxOperations: 2 }), operationCountSoFar: 2 }),
    );
    expect(decision.code).toBe("DenyOutOfScope");
  });

  it("4e. 授权过期 → DenyOutOfScope（用注入时钟）", () => {
    const fixedEngine = new PolicyEngine({ now: () => new Date("2026-12-02T00:00:00Z") });
    const decision = fixedEngine.evaluate(
      makeRequest({
        approvedPlanHash: null,
        scope: makeScope({ expiresAt: "2026-12-01T00:00:00Z" }),
      }),
    );
    expect(decision.code).toBe("DenyOutOfScope");
    expect(decision.reason).toContain("过期");
  });

  it("4f. 授权文档与计划文档不一致 → DenyOutOfScope", () => {
    const decision = engine.evaluate(
      makeRequest({ approvedPlanHash: null, scope: makeScope({ documentId: "doc-9" }) }),
    );
    expect(decision.code).toBe("DenyOutOfScope");
  });

  it("5. 风险超过授权上限 → DenyRiskCeiling", () => {
    const decision = engine.evaluate(
      makeRequest({
        approvedPlanHash: null,
        scope: makeScope({ riskCeiling: "low" }),
        tool: makeTool({ name: "format_text", riskLevel: "medium" }),
      }),
    );
    expect(decision.code).toBe("DenyRiskCeiling");
    expect(decision.riskLevel).toBe("medium");
  });

  it("5b. 计划整体风险也会抬高判定等级", () => {
    const decision = engine.evaluate(
      makeRequest({
        approvedPlanHash: null,
        plan: makePlan({ riskLevel: "high" }),
        scope: makeScope({ riskCeiling: "medium" }),
      }),
    );
    expect(decision.code).toBe("DenyRiskCeiling");
  });

  it("6. 命中保护区域 → DenyProtectedRegion", () => {
    const protectedRegions: ProtectedRegion[] = [{ type: "references", anchorId: "a1", reason: "参考文献区不得修改" }];
    const decision = engine.evaluate(makeRequest({ protectedRegions }));
    expect(decision.code).toBe("DenyProtectedRegion");
    expect(decision.reason).toContain("references");
  });

  it("6b. 保护区域未命中目标时不拦截", () => {
    const protectedRegions: ProtectedRegion[] = [{ type: "toc", anchorId: "a9", reason: "目录" }];
    expect(engine.evaluate(makeRequest({ protectedRegions })).code).toBe("Allow");
  });

  it("7. 高风险工具 → AllowWithConfirmation", () => {
    const decision = engine.evaluate(makeRequest({ tool: makeTool({ name: "delete_range", riskLevel: "high" }) }));
    expect(decision.allow).toBe(true);
    expect(decision.requiresConfirmation).toBe(true);
    expect(decision.code).toBe("AllowWithConfirmation");
  });

  it("7b. 高风险清单里的工具即使 riskLevel 标 low 也要确认", () => {
    // 用真实工具名 delete_range：清单里已没有 replace_all 这种幻影名字，
    // 而"清单优先于 riskLevel"这条规则本身仍然要测到。
    const decision = engine.evaluate(makeRequest({ tool: makeTool({ name: "delete_range", riskLevel: "low" }) }));
    expect(decision.code).toBe("AllowWithConfirmation");
  });

  it("7c. 构造函数注入的高风险清单同样生效", () => {
    const custom = new PolicyEngine({ highRiskTools: ["format_text"] });
    const decision = custom.evaluate(makeRequest());
    expect(decision.code).toBe("AllowWithConfirmation");
  });

  it("8. 超出预算 → DenyBudgetExceeded", () => {
    const decision = engine.evaluate(makeRequest({ operationCountSoFar: 10 }));
    expect(decision.code).toBe("DenyBudgetExceeded");
    expect(decision.reason).toContain("10");
  });

  it("9. 全部通过 → Allow", () => {
    const decision = engine.evaluate(makeRequest());
    expect(decision.allow).toBe(true);
    expect(decision.requiresConfirmation).toBe(false);
    expect(decision.code).toBe("Allow");
    expect(decision.allowedScope.nodeIds).toEqual(["a1"]);
  });
});

describe("PolicyEngine 判定顺序（失败关闭）", () => {
  it("只读优先于版本不一致", () => {
    const decision = engine.evaluate(
      makeRequest({ session: makeSession({ readOnly: true, observedVersion: "v2" }) }),
    );
    expect(decision.code).toBe("DenyReadOnly");
  });

  it("版本不一致优先于计划过期", () => {
    const decision = engine.evaluate(
      makeRequest({ session: makeSession({ observedVersion: "v2" }), approvedPlanHash: "stale" }),
    );
    expect(decision.code).toBe("DenyDocumentMismatch");
  });

  it("越界优先于风险上限", () => {
    const decision = engine.evaluate(
      makeRequest({
        approvedPlanHash: null,
        scope: makeScope({ allowedTools: [], riskCeiling: "low" }),
        tool: makeTool({ riskLevel: "high" }),
      }),
    );
    expect(decision.code).toBe("DenyOutOfScope");
  });

  it("保护区域优先于高风险确认", () => {
    const decision = engine.evaluate(
      makeRequest({
        tool: makeTool({ name: "delete_range", riskLevel: "high" }),
        protectedRegions: [{ type: "field", anchorId: "a1", reason: "域代码" }],
        protectedRegionsKnown: true,
      }),
    );
    expect(decision.code).toBe("DenyProtectedRegion");
  });

  it("拒绝时仍返回 allowedScope，供 UI 展示可授权范围", () => {
    const decision = engine.evaluate(
      makeRequest({ approvedPlanHash: null, scope: makeScope({ maxOperations: 5 }), operationCountSoFar: 2 }),
    );
    expect(decision.allowedScope.maxOperations).toBe(3);
  });

  it("Agent 模式的 allowedScope 带上节点与页范围", () => {
    const decision = engine.evaluate(
      makeRequest({
        approvedPlanHash: null,
        scope: makeScope({ allowedNodeIds: ["a1", "a2"], allowedPageRange: [1, 3] }),
      }),
    );
    expect(decision.allowedScope.nodeIds).toEqual(["a1", "a2"]);
    expect(decision.allowedScope.pageRange).toEqual([1, 3]);
  });

  it("maxRiskLevel 取较高者", () => {
    expect(maxRiskLevel("low", "high")).toBe("high");
    expect(maxRiskLevel("medium", "low")).toBe("medium");
    expect(maxRiskLevel("high", "medium")).toBe("high");
  });
});
