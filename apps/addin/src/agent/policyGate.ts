/**
 * 把 packages/engine 的 PolicyEngine 接进任务窗格的执行路径。
 *
 * 为什么必须用引擎而不是在 addin 里手写 if：PolicyEngine 是**九步判定**的契约实现
 * （只读 → 文档身份/版本 → 授权哈希 → 范围 → 风险上限 → 保护区域 → 高风险确认
 * → 预算），每一步的顺序都是契约的一部分，而且它有 26 个单测覆盖。
 *
 * 在 addin 里另写一份 if 链的结果是：两处判定迟早漂移，
 * 而漂移的表现是"某个该拦的情况没拦住"——这类 bug 不会报错，只会悄悄改错文档。
 *
 * 这一层的职责只有两件：
 * 1. 把任务窗格的状态（session / plan / scope）翻译成 PolicyRequest；
 * 2. 把 PolicyDecision 翻译成人能读懂的拒绝理由。
 */

import { PolicyEngine, type PolicyRequest } from "@word-agent/engine";
import type {
  EditPlan,
  OfficeDocumentSession,
  ProtectedRegion,
  ScopeAuthorization,
  ToolSpec,
} from "@word-agent/protocol";
import type { ToolExecutionContext } from "./toolExecutor.js";

/** 执行前的策略判定结果。 */
export interface PolicyGateResult {
  allow: boolean;
  /** 被拒绝时的可读理由；允许时为 null。 */
  reason: string | null;
  /** 策略码，便于测试与日志定位（不是给用户看的）。 */
  code: string | null;
  /** 是否需要用户额外确认（高风险工具）。 */
  requiresConfirmation: boolean;
}

/** 允许通过的单例结果，避免每次分配对象。 */
const ALLOW: PolicyGateResult = { allow: true, reason: null, code: null, requiresConfirmation: false };

/**
 * 为一次计划执行构造 PolicyRequest。
 *
 * approvedPlanHash 的语义（契约 3.2）：Edit 模式传批准时的哈希，Agent 模式传 null。
 * 这里从计划自身的 authorization 推导——exact-plan 授权意味着"这是被精确批准的计划"，
 * task-scope 或没有授权则说明走的是范围授权路径。
 */
export function buildPolicyRequest(input: {
  plan: EditPlan;
  tool: ToolSpec;
  args: Record<string, unknown>;
  session: OfficeDocumentSession;
  scope?: ScopeAuthorization | null;
  protectedRegions?: ProtectedRegion[];
  targetAnchorIds?: string[];
  operationCountSoFar?: number;
}): PolicyRequest {
  const approvedPlanHash = input.plan.authorization?.kind === "exact-plan" ? input.plan.authorization.planHash : null;
  return {
    plan: input.plan,
    tool: input.tool,
    args: input.args,
    session: input.session,
    approvedPlanHash,
    ...(input.scope ? { scope: input.scope } : {}),
    protectedRegions: input.protectedRegions ?? [],
    targetAnchorIds: input.targetAnchorIds ?? [],
    operationCountSoFar: input.operationCountSoFar ?? 0,
  };
}

/**
 * 判定一次操作是否允许执行。
 *
 * 用注入的 engine 实例而不是每次 new：PolicyEngine 持有高风险工具清单与时钟，
 * 每次 new 会让"时钟注入"这类测试手段失效，也会让日志里的判定来源不一致。
 */
export function checkPolicy(
  engine: PolicyEngine,
  input: {
    plan: EditPlan;
    tool: ToolSpec;
    args: Record<string, unknown>;
    session: OfficeDocumentSession;
    scope?: ScopeAuthorization | null;
    protectedRegions?: ProtectedRegion[];
    targetAnchorIds?: string[];
    operationCountSoFar?: number;
  },
): PolicyGateResult {
  const decision = engine.evaluate(buildPolicyRequest(input));
  if (decision.allow) {
    return { ...ALLOW, requiresConfirmation: decision.requiresConfirmation };
  }
  return {
    allow: false,
    reason: decision.reason,
    code: decision.code,
    requiresConfirmation: false,
  };
}

/** 从操作参数里取出目标锚点，供保护区域判定使用。 */
export function targetAnchorIdsOf(args: Record<string, unknown>): string[] {
  const out: string[] = [];
  const single = args.anchorId;
  if (typeof single === "string") out.push(single);
  const many = args.anchorIds;
  if (Array.isArray(many)) {
    for (const id of many) if (typeof id === "string") out.push(id);
  }
  return out;
}

/** 任务窗格里共用的 PolicyEngine 实例（高风险清单用 protocol 默认）。 */
export const defaultPolicyEngine = new PolicyEngine();

/**
 * 把计划里的保护区域整理成 protocol 的 ProtectedRegion。
 *
 * 参考文献区是从文档里**实际扫描**出来的，不是计划里写死的：
 * 计划生成后用户可能又加了参考文献条目，位置会变。
 */
export function protectedRegionsFor(input: {
  bibliographyIndexes: number[];
}): ProtectedRegion[] {
  return input.bibliographyIndexes.map((index) => ({
    type: "references" as const,
    anchorId: `p_${index}`,
    reason: "参考文献区：条目编号不是正文引用，任何上标/格式操作都必须绕开",
  }));
}

/**
 * 供 executePlan 使用：把 ctx 里的会话与 scope 一起交给策略引擎。
 *
 * scope 从 ctx 上取——Agent 模式下它由用户在计划卡片上显式授权，
 * 不存在时引擎会以 DenyOutOfScope 拒绝，这正是我们要的失败关闭。
 */
export function policyContextOf(ctx: ToolExecutionContext): {
  session: OfficeDocumentSession;
  scope: ScopeAuthorization | null;
} {
  return {
    session: ctx.sessionTracker.current,
    scope: ctx.scope ?? null,
  };
}
