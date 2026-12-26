import { describe, expect, it } from "vitest";
import * as engine from "./index.js";

describe("engine 包出口（M2 内核）", () => {
  it("导出策略与策略闸门", () => {
    for (const name of [
      "PolicyEngine",
      "maxRiskLevel",
      "buildPolicyRequest",
      "checkPolicy",
      "defaultPolicyEngine",
      "protectedRegionsFor",
      "targetAnchorIdsOf",
      "rangeAnchorIdsOf",
      "MAX_RANGE_EXPANSION",
      "policyContextOf",
    ]) {
      expect(engine, name).toHaveProperty(name);
    }
  });

  it("导出计划构建/展示/授权", () => {
    for (const name of [
      "deriveRiskLevel",
      "parseToolArguments",
      "isExecutableCall",
      "toOperation",
      "buildEditPlan",
      "hashPlan",
      "approvePlan",
      "createScopeAuthorization",
      "createDefaultScope",
      "isCallWithinScope",
      "planHasHighRisk",
      "summarizePlan",
      "isPlanStillApproved",
      "affectedTargetsOf",
      "shiftsParagraphIndexes",
      "structuralConflictOf",
      "describeImpact",
      "DEFAULT_PLAN_IMPACT_MESSAGES",
      "buildPlanDiff",
      "DEFAULT_PLAN_DIFF_MESSAGES",
    ]) {
      expect(engine, name).toHaveProperty(name);
    }
  });

  it("导出上下文预算/检索/聚合/覆盖", () => {
    for (const name of [
      "TOOL_RESULT_BUDGET_CHARS",
      "compactToolResult",
      "RoundAggregator",
      "toGatewayTools",
      "normalizeForSearch",
      "tokenizeQuery",
      "searchNodes",
      "UNINDEXED_NODE_TYPES",
      "nodeTypeHintOf",
      "summarizeCoverage",
    ]) {
      expect(engine, name).toHaveProperty(name);
    }
  });

  it("导出工具循环、文档对话与计划执行内核", () => {
    for (const name of [
      "runToolLoop",
      "summarizeArguments",
      "DEFAULT_TOOL_LOOP_MESSAGES",
      "createDocumentChat",
      "identifyChatTask",
      "bodyNodes",
      "documentSources",
      "executePlan",
      "describeTargets",
      "checkDocumentIdentity",
      "rollbackApplied",
      "recoveryNoteOf",
      "rollbackStepsForFailure",
      "sumUndoSteps",
      "undoStepsOf",
    ]) {
      expect(engine, name).toHaveProperty(name);
    }
  });

  it("导出 skills 解析/校验/内置加载与选择", () => {
    for (const name of [
      "parseSkillMarkdown",
      "validateSkill",
      "applyImportPolicy",
      "withSource",
      "SKILL_PERMISSIONS",
      "buildBuiltinSkills",
      "loadBuiltinSkills",
      "selectSkills",
      "buildSkillContext",
      "MAX_SKILLS_PER_TURN",
      "MAX_SKILL_CHARS",
    ]) {
      expect(engine, name).toHaveProperty(name);
    }
  });

  it("只导出具名符号，没有 default export", () => {
    expect((engine as Record<string, unknown>).default).toBeUndefined();
  });

  it("不再导出已删除的旧内核死代码", () => {
    for (const name of [
      "AgentLoop",
      "TransactionManager",
      "ToolRouter",
      "DEFAULT_ROUTES",
      "CapabilityRegistry",
      "DEFAULT_SETTINGS",
      "validateSettings",
      "resolveProviderCapability",
      "TransactionStateError",
      "PolicyDeniedError",
      "BudgetExceededError",
      "DocumentChangedError",
      "DuplicateOperationError",
      "TransactionNotFoundError",
      "groupByParallelism",
      "routeCategoryFor",
    ]) {
      expect(engine, name).not.toHaveProperty(name);
    }
  });
});
