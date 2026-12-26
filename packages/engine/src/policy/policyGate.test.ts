import { describe, expect, it } from "vitest";
import type { EditPlan, OfficeDocumentSession, ToolSpec } from "@word-agent/protocol";
import { DEFAULT_BUDGET } from "@word-agent/protocol";
import { PolicyEngine } from "./policyEngine.js";
import {
  MAX_RANGE_EXPANSION,
  buildPolicyRequest,
  checkPolicy,
  defaultPolicyEngine,
  policyContextOf,
  protectedRegionsFor,
  targetAnchorIdsOf,
} from "./policyGate.js";

/**
 * 策略闸门的适配层必须与引擎的九步判定**逐条对齐**。
 *
 * 这里不重复测引擎内部逻辑（那边有 26 个单测），而是测
 * "任务窗格的状态有没有被正确翻译成 PolicyRequest"——
 * 翻译错了，引擎再正确也会放行不该放行的操作。
 */

function spec(name: string, riskLevel: ToolSpec["riskLevel"] = "medium"): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object" },
    requires: [],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel,
  };
}

function plan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "p1",
    documentId: "C:/thesis.docx",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "测试",
    constraints: [],
    operations: [],
    protectedRegions: [],
    protectedRegionsKnown: true,
    preconditions: [],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: DEFAULT_BUDGET,
    status: "proposed",
    planHash: "hash-1",
    createdAt: "2026-12-02T00:00:00.000Z",
    ...overrides,
  };
}

function session(overrides: Partial<OfficeDocumentSession> = {}): OfficeDocumentSession {
  return {
    sessionId: "s1",
    officeDocumentId: "C:/thesis.docx",
    documentHash: "v1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    observedVersion: "v1",
    fullName: "C:/thesis.docx",
    readOnly: false,
    lastValidatedAt: "2026-12-02T00:00:00.000Z",
    ...overrides,
  };
}

describe("targetAnchorIdsOf", () => {
  it("取出单个与批量锚点", () => {
    expect(targetAnchorIdsOf({ anchorId: "p_1", anchorIds: ["p_2", "p_3"] })).toEqual(["p_1", "p_2", "p_3"]);
  });

  it("忽略非字符串值", () => {
    expect(targetAnchorIdsOf({ anchorIds: ["p_1", 42, null] })).toEqual(["p_1"]);
  });

  it("没有任何锚点时返回空数组", () => {
    expect(targetAnchorIdsOf({ text: "hi" })).toEqual([]);
  });
});

describe("targetAnchorIdsOf 必须看到 range 里的目标", () => {
  /*
   * 策略检查只认顶层 anchorId / anchorIds，而 delete_range 的目标在 range 里。
   * 于是"删除参考文献那一段"在保护检查里一个目标都没命中——
   * 计划一旦获批，删除范围就可以包含已标记为受保护的段落。
   */
  it("range.anchorId 被展开", () => {
    expect(targetAnchorIdsOf({ range: { anchorId: "p_7" } })).toEqual(["p_7"]);
  });

  it("range 的闭区间被完整展开（不能只看起点）", () => {
    expect(targetAnchorIdsOf({ range: { startParagraph: 5, endParagraph: 8 } })).toEqual([
      "p_5",
      "p_6",
      "p_7",
      "p_8",
    ]);
  });

  it("只有 startParagraph 时按单段处理", () => {
    expect(targetAnchorIdsOf({ range: { startParagraph: 3 } })).toEqual(["p_3"]);
  });

  it("顶层与 range 里的目标合并去重", () => {
    expect(targetAnchorIdsOf({ anchorIds: ["p_1"], range: { anchorId: "p_1" } })).toEqual(["p_1"]);
  });

  it("异常区间不会无限展开", () => {
    const ids = targetAnchorIdsOf({ range: { startParagraph: 0, endParagraph: 9999 } });
    expect(ids.length).toBeLessThanOrEqual(MAX_RANGE_EXPANSION);
    // 但必须覆盖真正的删除上限（50 段），否则保护检查会漏掉后半段。
    expect(ids.length).toBeGreaterThan(50);
  });

  it("endParagraph 小于 startParagraph 时不产出目标（交给执行层报错）", () => {
    expect(targetAnchorIdsOf({ range: { startParagraph: 5, endParagraph: 2 } })).toEqual([]);
  });

  it("删除参考文献段落在策略层就被拒绝", () => {
    const approved = plan({
      authorization: { kind: "exact-plan", planHash: "hash-1", approvedAt: "2026-12-02T00:00:00.000Z" },
      protectedRegions: protectedRegionsFor({ bibliographyIndexes: [9] }),
    });
    const result = checkPolicy(new PolicyEngine(), {
      plan: approved,
      tool: spec("delete_range", "high"),
      args: { range: { startParagraph: 8, endParagraph: 10 } },
      session: session(),
      protectedRegions: approved.protectedRegions,
      targetAnchorIds: targetAnchorIdsOf({ range: { startParagraph: 8, endParagraph: 10 } }),
    });
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyProtectedRegion");
  });
});

describe("buildPolicyRequest", () => {
  it("exact-plan 授权时把 planHash 交给引擎（Edit 模式）", () => {
    const request = buildPolicyRequest({
      plan: plan({ authorization: { kind: "exact-plan", planHash: "hash-1", approvedAt: "2026-12-02T00:00:00.000Z" } }),
      tool: spec("format_text"),
      args: {},
      session: session(),
    });
    expect(request.approvedPlanHash).toBe("hash-1");
  });

  it("没有授权时 approvedPlanHash 为 null（走范围授权路径）", () => {
    const request = buildPolicyRequest({ plan: plan(), tool: spec("format_text"), args: {}, session: session() });
    expect(request.approvedPlanHash).toBeNull();
  });

  it("task-scope 授权也算没有精确计划授权", () => {
    const request = buildPolicyRequest({
      plan: plan({
        authorization: {
          kind: "task-scope",
      documentVersion: "v1",
          scopeId: "sc1",
          documentId: "C:/thesis.docx",
          allowedTools: ["format_text"],
          riskCeiling: "medium",
          maxOperations: 10,
          maxChangedNodes: 100,
          expiresAt: "2099-01-01T00:00:00.000Z",
        },
      }),
      tool: spec("format_text"),
      args: {},
      session: session(),
    });
    expect(request.approvedPlanHash).toBeNull();
  });
});

describe("checkPolicy 走真实的九步判定", () => {
  const engine = new PolicyEngine();

  it("只读文档被拒绝", () => {
    const result = checkPolicy(engine, {
      plan: plan(),
      tool: spec("format_text"),
      args: {},
      session: session({ readOnly: true }),
    });
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyReadOnly");
  });

  it("换了文档被拒绝（计划属于另一份文档）", () => {
    const result = checkPolicy(engine, {
      plan: plan({ documentId: "C:/other.docx" }),
      tool: spec("format_text"),
      args: {},
      session: session(),
    });
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyDocumentMismatch");
  });

  it("文档版本变化被拒绝", () => {
    const result = checkPolicy(engine, {
      plan: plan({ expectedCurrentVersion: "v1" }),
      tool: spec("format_text"),
      args: {},
      session: session({ observedVersion: "v2" }),
    });
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyDocumentMismatch");
  });

  it("命中保护区域被拒绝", () => {
    // 用已批准的计划：Edit 模式的真实路径。未批准时引擎会先在"范围判定"就拒绝，
    // 那样测到的就不是保护区域这一条了。
    const approved = plan({
      authorization: { kind: "exact-plan", planHash: "hash-1", approvedAt: "2026-12-02T00:00:00.000Z" },
      protectedRegions: protectedRegionsFor({ bibliographyIndexes: [7] }),
    });
    const result = checkPolicy(engine, {
      plan: approved,
      tool: spec("set_superscript"),
      args: { anchorIds: ["p_7"] },
      session: session(),
      protectedRegions: approved.protectedRegions,
      targetAnchorIds: ["p_7"],
    });
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyProtectedRegion");
  });

  it("非保护区域正常放行", () => {
    const approved = plan({
      authorization: { kind: "exact-plan", planHash: "hash-1", approvedAt: "2026-12-02T00:00:00.000Z" },
      protectedRegions: protectedRegionsFor({ bibliographyIndexes: [7] }),
    });
    const result = checkPolicy(engine, {
      plan: approved,
      tool: spec("set_superscript"),
      args: { anchorIds: ["p_2"] },
      session: session(),
      protectedRegions: approved.protectedRegions,
      targetAnchorIds: ["p_2"],
    });
    expect(result.allow).toBe(true);
    expect(result.reason).toBeNull();
  });

  it("高风险工具放行但要求额外确认", () => {
    const result = checkPolicy(engine, {
      plan: plan({ authorization: { kind: "exact-plan", planHash: "hash-1", approvedAt: "2026-12-02T00:00:00.000Z" } }),
      tool: spec("delete_range", "high"),
      args: {},
      session: session(),
    });
    expect(result.allow).toBe(true);
    expect(result.requiresConfirmation).toBe(true);
  });

  it("Agent 模式缺少范围授权时被拒绝（失败关闭）", () => {
    const result = checkPolicy(engine, {
      plan: plan(),
      tool: spec("format_text"),
      args: {},
      session: session(),
      scope: null,
    });
    // approvedPlanHash 为 null → 引擎走范围判定 → 没有 scope 就拒绝。
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyOutOfScope");
  });

  it("Agent 模式下工具不在白名单时被拒绝", () => {
    const result = checkPolicy(engine, {
      plan: plan(),
      tool: spec("delete_range", "high"),
      args: {},
      session: session(),
      scope: {
        kind: "task-scope",
      documentVersion: "v1",
        scopeId: "sc1",
        documentId: "C:/thesis.docx",
        allowedTools: ["format_text"],
        riskCeiling: "medium",
        maxOperations: 10,
        maxChangedNodes: 100,
        expiresAt: "2099-01-01T00:00:00.000Z",
      },
    });
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyOutOfScope");
  });

  it("预算耗尽被拒绝", () => {
    const result = checkPolicy(engine, {
      plan: plan({ authorization: { kind: "exact-plan", planHash: "hash-1", approvedAt: "2026-12-02T00:00:00.000Z" } }),
      tool: spec("format_text"),
      args: {},
      session: session(),
      operationCountSoFar: DEFAULT_BUDGET.maxToolCalls,
    });
    expect(result.allow).toBe(false);
    expect(result.code).toBe("DenyBudgetExceeded");
  });

  it("默认引擎实例存在且可复用", () => {
    expect(defaultPolicyEngine).toBeInstanceOf(PolicyEngine);
  });
});

describe("protectedRegionsFor", () => {
  it("把参考文献段落下标转成保护区域", () => {
    const regions = protectedRegionsFor({ bibliographyIndexes: [7, 8, 9] });
    expect(regions.map((r) => r.anchorId)).toEqual(["p_7", "p_8", "p_9"]);
    expect(regions.every((r) => r.type === "references")).toBe(true);
  });

  it("没有参考文献区时返回空数组", () => {
    expect(protectedRegionsFor({ bibliographyIndexes: [] })).toEqual([]);
  });
});

describe("policyContextOf（结构化最小 ctx，不依赖 addin 类型）", () => {
  it("从 ctx 取出当前会话与 scope", () => {
    const current = session();
    const scope = {
      kind: "task-scope" as const,
      scopeId: "sc1",
      documentId: "C:/thesis.docx",
      documentVersion: "v1",
      allowedTools: ["format_text"],
      riskCeiling: "medium" as const,
      maxOperations: 10,
      maxChangedNodes: 100,
      expiresAt: "2099-01-01T00:00:00.000Z",
    };
    expect(policyContextOf({ sessionTracker: { current }, scope })).toEqual({ session: current, scope });
  });

  it("没有 scope 时归一化为 null（失败关闭由 PolicyEngine 负责）", () => {
    const current = session();
    expect(policyContextOf({ sessionTracker: { current } })).toEqual({ session: current, scope: null });
    expect(policyContextOf({ sessionTracker: { current }, scope: undefined })).toEqual({ session: current, scope: null });
  });
});
