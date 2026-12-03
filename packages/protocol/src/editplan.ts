/**
 * EditPlan 与两种授权对象。
 *
 * Edit 模式 → PlanAuthorization（精确计划，planHash 变化即失效）
 * Agent 模式 → ScopeAuthorization（任务范围，越界才重新授权）
 */

export type RiskLevel = "low" | "medium" | "high";

export type PlanStatus =
  | "draft"
  | "proposed"
  | "approved"
  | "executing"
  | "verified"
  | "committed"
  | "failed"
  | "rolled_back"
  | "unknown";

export interface Operation {
  operationId: string;
  tool: string;
  arguments: Record<string, unknown>;
  description: string;
  expectedEffects: string[];
  mutating: boolean;
}

export interface ProtectedRegion {
  type: "references" | "toc" | "header" | "footer" | "field" | "revision" | "custom";
  anchorId?: string;
  rangeHint?: string;
  reason: string;
}

export interface Condition {
  kind: "text-hash" | "node-exists" | "style" | "version" | "custom";
  target: string;
  expected: unknown;
  description: string;
}

export interface PlanAuthorization {
  kind: "exact-plan";
  planHash: string;
  approvedAt: string;
}

export interface ScopeAuthorization {
  kind: "task-scope";
  scopeId: string;
  documentId: string;
  /**
   * 签发授权时的文档版本。
   *
   * 为什么必须记下来：Agent 模式的每次写操作都会新建一个"当前计划"，
   * 而计划的 expectedCurrentVersion 取自**当前** observedVersion——
   * 于是版本闸门永远通过，等于没有。授权必须绑定它被给出的那个版本：
   * 文档在授权之后被改过（用户自己编辑、或另一台设备同步），
   * 锚点就可能错位，此时继续自动执行是危险的。
   */
  documentVersion: string;
  allowedTools: string[];
  allowedNodeIds?: string[];
  allowedPageRange?: [number, number];
  riskCeiling: "low" | "medium";
  maxOperations: number;
  maxChangedNodes: number;
  expiresAt: string;
}

export type Authorization = PlanAuthorization | ScopeAuthorization;

export interface TaskBudget {
  maxToolCalls: number;
  maxTokens: number;
  maxDurationMs: number;
  maxChangedNodes: number;
}

export interface EditPlan {
  planId: string;
  documentId: string;
  baseVersion: string;
  expectedCurrentVersion: string;
  intent: string;
  constraints: string[];
  operations: Operation[];
  protectedRegions: ProtectedRegion[];
  /**
   * 保护区域扫描是否成功。
   *
   * 为什么需要这个字段：扫描失败时 `protectedRegions` 是空数组，
   * 而空数组在界面上显示为「保护区域：无」——用户会以为这份文档没有需要保护的区域，
   * 于是放心批准。实际是"我们没能确认"。
   *
   * 计划卡片必须把这两种情况分开说：没有保护区 / 无法确认保护区。
   */
  protectedRegionsKnown: boolean;
  preconditions: Condition[];
  postconditions: Condition[];
  riskLevel: RiskLevel;
  authorization: Authorization | null;
  budget: TaskBudget;
  status: PlanStatus;
  planHash: string;
  approvedAt?: string;
  createdAt: string;
}

export const DEFAULT_BUDGET: TaskBudget = {
  maxToolCalls: 100,
  maxTokens: 200_000,
  maxDurationMs: 15 * 60_000,
  maxChangedNodes: 500,
};

/**
 * 计划哈希：对**影响语义**的字段做规范化哈希。
 * 刻意排除 status / authorization / approvedAt —— 状态流转不应使已批准计划失效。
 */
export function canonicalPlanPayload(plan: EditPlan): string {
  const norm = {
    documentId: plan.documentId,
    baseVersion: plan.baseVersion,
    intent: plan.intent,
    constraints: [...plan.constraints].sort(),
    operations: plan.operations.map((op) => ({
      tool: op.tool,
      mutating: op.mutating,
      arguments: canonicalize(op.arguments),
    })),
    protectedRegions: plan.protectedRegions
      .map((r) => ({ type: r.type, anchorId: r.anchorId ?? null, rangeHint: r.rangeHint ?? null }))
      .sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b))),
    preconditions: plan.preconditions.map((c) => ({ kind: c.kind, target: c.target, expected: canonicalize(c.expected) })),
    postconditions: plan.postconditions.map((c) => ({ kind: c.kind, target: c.target, expected: canonicalize(c.expected) })),
    riskLevel: plan.riskLevel,
    budget: plan.budget,
  };
  return stableStringify(norm);
}

/** 递归按键排序，保证同一语义对象得到同一字符串。 */
export function canonicalize(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonicalize);
  if (value && typeof value === "object") {
    const obj = value as Record<string, unknown>;
    const out: Record<string, unknown> = {};
    for (const key of Object.keys(obj).sort()) out[key] = canonicalize(obj[key]);
    return out;
  }
  return value;
}

export function stableStringify(value: unknown): string {
  return JSON.stringify(canonicalize(value));
}
