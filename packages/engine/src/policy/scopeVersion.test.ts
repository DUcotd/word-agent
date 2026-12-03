import { describe, expect, it } from "vitest";
import { PolicyEngine } from "./policyEngine.js";
import type { EditPlan, ScopeAuthorization, ToolSpec } from "@word-agent/protocol";

/**
 * 任务授权必须绑定**签发时**的文档版本。
 *
 * 为什么这一条不能靠既有的版本闸门代替：
 * Agent 模式的每次写操作都会新建一个"当前计划"，而计划的
 * expectedCurrentVersion 取自**当前** observedVersion——
 * 于是"计划预期版本 === 实际版本"永远成立，那个闸门在这里形同虚设。
 *
 * 真实场景：用户授权"改第三章格式"（30 分钟有效），
 * 然后自己在 Word 里手动调整了前面的章节，锚点位置全部偏移。
 * 此时继续按旧授权自动执行，就会改到错误的段落上。
 */

const TOOL: ToolSpec = {
  name: "format_text",
  version: "1.0.0",
  description: "格式",
  inputSchema: { type: "object" },
  requires: [],
  sideEffect: "write",
  supportsDryRun: true,
  riskLevel: "low",
};

function plan(version: string): EditPlan {
  return {
    planId: "p1",
    documentId: "d1",
    baseVersion: "v1",
    expectedCurrentVersion: version,
    intent: "改格式",
    operations: [
      { operationId: "o1", tool: "format_text", arguments: {}, description: "改", expectedEffects: [], mutating: true },
    ],
    protectedRegions: [],
    protectedRegionsKnown: true,
    riskLevel: "low",
    status: "draft",
    budget: { maxToolCalls: 10, maxTokens: 1000, maxDurationMs: 1000, maxChangedNodes: 10 },
  } as EditPlan;
}

function scope(version: string): ScopeAuthorization {
  return {
    kind: "task-scope",
    scopeId: "s1",
    documentId: "d1",
    documentVersion: version,
    allowedTools: ["format_text"],
    riskCeiling: "medium",
    maxOperations: 50,
    maxChangedNodes: 500,
    expiresAt: new Date(Date.now() + 30 * 60_000).toISOString(),
  };
}

function evaluate(scopeVersion: string, planVersion: string) {
  const engine = new PolicyEngine();
  return engine.evaluate({
    plan: plan(planVersion),
    tool: TOOL,
    args: {},
    session: {
      officeDocumentId: "d1",
      observedVersion: planVersion,
      expectedCurrentVersion: planVersion,
      baseVersion: "v1",
      readOnly: false,
    } as never,
    approvedPlanHash: null,
    scope: scope(scopeVersion),
    protectedRegions: [],
    protectedRegionsKnown: true,
    targetAnchorIds: [],
    operationCountSoFar: 0,
  } as never);
}

describe("授权绑定文档版本", () => {
  it("版本一致时放行", () => {
    expect(evaluate("v1", "v1").allow).toBe(true);
  });

  it("文档在授权后变化 → 拒绝并要求重新授权", () => {
    const decision = evaluate("v1", "v2");
    expect(decision.allow).toBe(false);
    expect(decision.reason).toContain("重新授权");
  });

  it("拒绝理由里同时给出两个版本号（便于排查）", () => {
    const decision = evaluate("v1", "v2");
    expect(decision.reason).toContain("v1");
    expect(decision.reason).toContain("v2");
  });

  it("版本校验发生在风险上限之前（先报更根本的原因）", () => {
    // 版本不符 + 工具超风险，应该先报版本问题。
    const engine = new PolicyEngine();
    const decision = engine.evaluate({
      plan: plan("v2"),
      tool: { ...TOOL, riskLevel: "high" },
      args: {},
      session: {
        officeDocumentId: "d1",
        observedVersion: "v2",
        expectedCurrentVersion: "v2",
        baseVersion: "v1",
        readOnly: false,
      } as never,
      approvedPlanHash: null,
      scope: scope("v1"),
      protectedRegions: [],
      protectedRegionsKnown: true,
      targetAnchorIds: [],
      operationCountSoFar: 0,
    } as never);
    expect(decision.allow).toBe(false);
    expect(decision.reason).toContain("重新授权");
  });
});
