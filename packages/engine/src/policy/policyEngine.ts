/**
 * Policy Engine：写操作前的最后一道闸门。
 *
 * 判定顺序是**契约的一部分**，不能重排：例如只读检查必须先于版本检查，
 * 否则只读文档会被报成“文档已变化”，让用户误以为是并发编辑问题。
 * 每一步失败都立即返回（失败关闭），绝不“继续检查后面的条件”。
 */

import {
  isHighRiskTool,
  type EditPlan,
  type OfficeDocumentSession,
  type PolicyCode,
  type PolicyDecision,
  type ProtectedRegion,
  type RiskLevel,
  type ScopeAuthorization,
  type ToolSpec,
} from "@word-agent/protocol";

/** 契约 3.2 的输入结构。 */
export interface PolicyRequest {
  plan: EditPlan;
  tool: ToolSpec;
  args: Record<string, unknown>;
  session: OfficeDocumentSession;
  /** Edit 模式下用户已批准的 planHash；Agent 模式为 null。 */
  approvedPlanHash: string | null;
  scope?: ScopeAuthorization;
  protectedRegions: ProtectedRegion[];
  targetAnchorIds: string[];
  operationCountSoFar: number;
}

export interface PolicyEngineOptions {
  /** 覆盖默认高风险工具清单（默认取 protocol 的 HIGH_RISK_TOOLS）。 */
  highRiskTools?: readonly string[];
  /** 注入时钟，便于测试授权过期。 */
  now?: () => Date;
}

const RISK_ORDER: Record<RiskLevel, number> = { low: 0, medium: 1, high: 2 };

/** 取两个风险等级中更高的那个：计划整体风险与单工具风险都可能抬高本次调用的风险。 */
export function maxRiskLevel(a: RiskLevel, b: RiskLevel): RiskLevel {
  return RISK_ORDER[a] >= RISK_ORDER[b] ? a : b;
}

export class PolicyEngine {
  private readonly highRiskTools: readonly string[];
  private readonly now: () => Date;

  constructor(opts?: PolicyEngineOptions) {
    this.highRiskTools = opts?.highRiskTools ?? [];
    this.now = opts?.now ?? (() => new Date());
  }

  /**
   * 按契约的九步顺序判定。
   *
   * 返回结构始终包含 riskLevel 与 allowedScope：即使被拒绝，UI 也需要展示
   * “本来会被允许到什么范围”，否则用户无法判断是该重新授权还是该修计划。
   */
  evaluate(req: PolicyRequest): PolicyDecision {
    const { plan, tool, session, approvedPlanHash, scope, protectedRegions, targetAnchorIds, operationCountSoFar } = req;
    const riskLevel = maxRiskLevel(tool.riskLevel, plan.riskLevel);
    const allowedScope = this.buildAllowedScope(plan, scope, targetAnchorIds, operationCountSoFar);

    const deny = (code: PolicyCode, reason: string): PolicyDecision => ({
      allow: false,
      requiresConfirmation: false,
      riskLevel,
      reason,
      code,
      allowedScope,
    });

    // 1. 只读文档：任何写路径都必须停在这里。
    if (session.readOnly) {
      return deny("DenyReadOnly", "文档为只读，禁止任何修改");
    }

    // 2. 文档身份与版本：observed 与计划预期不一致说明计划已过期。
    if (plan.documentId && session.officeDocumentId && plan.documentId !== session.officeDocumentId) {
      return deny("DenyDocumentMismatch", `计划针对文档 ${plan.documentId}，当前会话是 ${session.officeDocumentId}`);
    }
    if (session.observedVersion !== plan.expectedCurrentVersion) {
      return deny(
        "DenyDocumentMismatch",
        `文档版本已变化：计划预期 ${plan.expectedCurrentVersion}，实际 ${session.observedVersion}`,
      );
    }

    // 3. Edit 模式：approve 过的 planHash 必须与当前计划一致。
    //    approvedPlanHash 为 null 表示 Agent 模式（见契约 3.2 注释），跳过本步。
    if (approvedPlanHash !== null && approvedPlanHash !== plan.planHash) {
      return deny("DenyStalePlan", "计划内容已变更，旧授权失效，需要重新确认");
    }

    // 4. Agent 模式：任何越界都视为未授权。
    if (approvedPlanHash === null) {
      const scopeViolation = this.checkScope(scope, plan, tool, targetAnchorIds, operationCountSoFar);
      if (scopeViolation) return deny("DenyOutOfScope", scopeViolation);
    }

    // 5. 风险上限：任务范围授权只到 medium 时不允许执行 high 风险工具。
    if (scope && RISK_ORDER[riskLevel] > RISK_ORDER[scope.riskCeiling]) {
      return deny("DenyRiskCeiling", `风险等级 ${riskLevel} 超过授权上限 ${scope.riskCeiling}`);
    }

    // 6. 保护区域：目录、参考文献、域代码、页眉页脚等不得被隐式修改。
    const hit = this.findProtectedHit(protectedRegions, targetAnchorIds);
    if (hit) {
      return deny("DenyProtectedRegion", `目标命中保护区域（${hit.type}）：${hit.reason}`);
    }

    // 7. 高风险工具：允许，但必须单独确认（计划 4.1.3）。
    if (tool.riskLevel === "high" || this.highRiskTools.includes(tool.name) || isHighRiskTool(tool.name)) {
      return {
        allow: true,
        requiresConfirmation: true,
        riskLevel,
        reason: `高风险工具 ${tool.name} 需要用户单独确认`,
        code: "AllowWithConfirmation",
        allowedScope,
      };
    }

    // 8. 预算：已执行的调用数达到上限即停止，避免模型无限试探。
    const maxToolCalls = plan.budget.maxToolCalls;
    if (operationCountSoFar >= maxToolCalls) {
      return deny("DenyBudgetExceeded", `工具调用数已达预算上限 ${maxToolCalls}`);
    }

    return {
      allow: true,
      requiresConfirmation: false,
      riskLevel,
      reason: "通过全部策略检查",
      code: "Allow",
      allowedScope,
    };
  }

  /** 返回越界原因；未越界返回 null。 */
  private checkScope(
    scope: ScopeAuthorization | undefined,
    plan: EditPlan,
    tool: ToolSpec,
    targetAnchorIds: string[],
    operationCountSoFar: number,
  ): string | null {
    if (!scope) return "Agent 模式缺少任务范围授权（ScopeAuthorization）";
    if (scope.documentId !== plan.documentId) {
      return `授权范围属于文档 ${scope.documentId}，当前计划是 ${plan.documentId}`;
    }
    /*
     * 授权签发后文档被改过，就必须重新授权。
     *
     * 这一条不能靠步骤 2 的版本闸门代替：Agent 模式每次写操作都会新建计划，
     * 而计划的 expectedCurrentVersion 取自**当前** observedVersion——
     * 那个闸门在这里永远通过。只有把版本记在授权对象里，比较才有意义。
     */
    if (scope.documentVersion && scope.documentVersion !== plan.expectedCurrentVersion) {
      return `文档在授权之后已变化（授权时 ${scope.documentVersion}，现在 ${plan.expectedCurrentVersion}），需要重新授权`;
    }
    if (!scope.allowedTools.includes(tool.name)) {
      return `工具 ${tool.name} 不在授权工具列表内`;
    }
    if (scope.allowedNodeIds && targetAnchorIds.some((id) => !scope.allowedNodeIds!.includes(id))) {
      return "目标节点超出授权节点范围";
    }
    if (operationCountSoFar >= scope.maxOperations) {
      return `操作数已达授权上限 ${scope.maxOperations}`;
    }
    // 过期授权等同于没有授权；用注入的时钟保证测试可复现。
    const expiresAt = Date.parse(scope.expiresAt);
    if (Number.isFinite(expiresAt) && expiresAt <= this.now().getTime()) {
      return `任务范围授权已于 ${scope.expiresAt} 过期`;
    }
    return null;
  }

  private findProtectedHit(regions: ProtectedRegion[], targetAnchorIds: string[]): ProtectedRegion | null {
    const targets = new Set(targetAnchorIds);
    for (const region of regions) {
      if (region.anchorId && targets.has(region.anchorId)) return region;
    }
    return null;
  }

  private buildAllowedScope(
    plan: EditPlan,
    scope: ScopeAuthorization | undefined,
    targetAnchorIds: string[],
    operationCountSoFar: number,
  ): PolicyDecision["allowedScope"] {
    if (scope) {
      const result: PolicyDecision["allowedScope"] = {
        maxOperations: Math.max(0, scope.maxOperations - operationCountSoFar),
      };
      if (scope.allowedNodeIds) result.nodeIds = [...scope.allowedNodeIds];
      if (scope.allowedPageRange) result.pageRange = [scope.allowedPageRange[0], scope.allowedPageRange[1]];
      return result;
    }
    return {
      nodeIds: [...targetAnchorIds],
      maxOperations: Math.max(0, plan.budget.maxToolCalls - operationCountSoFar),
    };
  }
}
