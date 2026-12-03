/**
 * 把模型提议的工具调用变成可批准的 EditPlan。
 *
 * 为什么要有这一层而不是"模型说改就改"：计划中心原则（ADR-0005）要求
 * 用户在看到"改什么、改几处、有什么风险"之后才授权。模型直接调用写工具，
 * 用户就失去了唯一的拦截点。
 *
 * 两种模式在这里分叉：
 * - Edit：生成精确计划，用户批准后按 planHash 执行；计划变了旧授权失效。
 * - Agent：用户已授权任务范围，写操作在范围内直接执行，但仍逐条记录成计划以便审计。
 */

import {
  canonicalPlanPayload,
  DEFAULT_BUDGET,
  isHighRiskTool,
  type EditPlan,
  type Operation,
  type PlanAuthorization,
  type ProtectedRegion,
  type RiskLevel,
  type ScopeAuthorization,
  type ToolCall,
  type ToolSpec,
} from "@word-agent/protocol";

/** 计划构建输入。 */
export interface BuildPlanInput {
  documentId: string;
  baseVersion: string;
  expectedCurrentVersion: string;
  intent: string;
  calls: ToolCall[];
  /** 工具名 → 定义，用于取风险等级与副作用。 */
  specs: Map<string, ToolSpec>;
  /** 由调用方提供的保护区域（参考文献区、目录等）。 */
  protectedRegions?: ProtectedRegion[];
  /** 保护区扫描是否成功；缺省按"已知"处理（调用方明确传了空数组即为已知无保护区）。 */
  protectedRegionsKnown?: boolean;
  budget?: EditPlan["budget"];
}

/** 从工具定义与参数推导计划整体风险等级。 */
export function deriveRiskLevel(calls: ToolCall[], specs: Map<string, ToolSpec>): RiskLevel {
  let level: RiskLevel = "low";
  const order: Record<RiskLevel, number> = { low: 0, medium: 1, high: 2 };
  for (const call of calls) {
    const spec = specs.get(call.name);
    if (!spec) continue;
    const candidate: RiskLevel = isHighRiskTool(call.name) ? "high" : spec.riskLevel;
    if (order[candidate] > order[level]) level = candidate;
  }
  return level;
}

/** 安全地解析工具调用参数：模型偶尔会返回非法 JSON，这里必须降级而不是抛错。 */
export function parseToolArguments(raw: string): Record<string, unknown> {
  if (!raw || raw.trim().length === 0) return {};
  try {
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? (parsed as Record<string, unknown>) : {};
  } catch {
    return {};
  }
}

/** 参数是否完整可执行；不可执行的调用不能进计划，否则用户批准的是一个注定失败的方案。 */
export function isExecutableCall(call: ToolCall, specs: Map<string, ToolSpec>): { ok: boolean; reason?: string } {
  const spec = specs.get(call.name);
  if (!spec) return { ok: false, reason: `未知工具 ${call.name}` };
  const args = parseToolArguments(call.arguments);
  if (Object.keys(args).length === 0 && rawHasContent(call.arguments)) {
    return { ok: false, reason: `参数不是合法 JSON：${call.arguments.slice(0, 80)}` };
  }
  const required = (spec.inputSchema.required ?? []) as string[];
  const missing = required.filter((key) => args[key] === undefined);
  if (missing.length > 0) {
    return { ok: false, reason: `缺少必填参数：${missing.join(", ")}` };
  }
  return { ok: true };
}

function rawHasContent(raw: string): boolean {
  return raw.trim().length > 0 && raw.trim() !== "{}";
}

/** 把 ToolCall 转成 Operation；只保留可序列化的字段。 */
export function toOperation(call: ToolCall, spec: ToolSpec | undefined, index: number): Operation {
  const args = parseToolArguments(call.arguments);
  /*
   * dryRun 是执行控制项，不是计划内容。
   *
   * 模型有时会在写工具参数里带 dryRun:true（以为自己在预览）；如果原样放进计划，
   * 用户点「批准并执行」时 executeOperation 会把它当成真实参数继续 dry-run，
   * 于是界面说"已执行 1 个操作"，文档却一个字都没变，操作记录还会留下无法撤销的假记录。
   * 计划里的 dryRun 一律剔除；真正的试运行由 EditPlanCard 的「试运行」按钮注入。
   */
  delete args.dryRun;
  return {
    operationId: `op_${index}_${call.name}`,
    tool: call.name,
    arguments: args,
    description: spec?.description ?? call.name,
    expectedEffects: [],
    mutating: spec ? spec.sideEffect !== "read" : true,
  };
}

/**
 * 构建 EditPlan。
 *
 * 注意：这里**不**生成授权（authorization 保持 null）。授权只能由用户在 UI 上
 * 点"批准"后写入，否则等于代码自己替用户同意，整个确认环节就失去意义。
 */
export function buildEditPlan(input: BuildPlanInput): EditPlan {
  const operations = input.calls.map((call, index) => toOperation(call, input.specs.get(call.name), index));
  const riskLevel = deriveRiskLevel(input.calls, input.specs);
  const mutating = operations.filter((op) => op.mutating);

  const plan: EditPlan = {
    planId: `plan_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
    documentId: input.documentId,
    baseVersion: input.baseVersion,
    expectedCurrentVersion: input.expectedCurrentVersion,
    intent: input.intent,
    constraints: [
      "只修改计划中列出的节点，不得波及其他内容",
      "参考文献区、目录、页眉页脚默认受保护",
    ],
    operations,
    protectedRegions: input.protectedRegions ?? [],
    protectedRegionsKnown: input.protectedRegionsKnown ?? true,
    preconditions: [
      {
        kind: "version",
        target: input.documentId,
        expected: input.expectedCurrentVersion,
        description: "执行前文档版本必须与计划一致",
      },
    ],
    postconditions: mutating.length > 0
      ? [
          {
            kind: "custom",
            target: input.documentId,
            expected: `${mutating.length} 处修改已读回验证`,
            description: "每个写操作执行后都要读回校验",
          },
        ]
      : [],
    riskLevel,
    authorization: null,
    budget: input.budget ?? DEFAULT_BUDGET,
    status: "proposed",
    planHash: "",
    createdAt: new Date().toISOString(),
  };

  // planHash 必须基于规范化内容，且排除 status/authorization（见 ADR-0005）。
  plan.planHash = hashPlan(plan);
  return plan;
}

/** 计划哈希。与 protocol 的 canonicalPlanPayload 保持一致，避免两处算法漂移。 */
export function hashPlan(plan: EditPlan): string {
  // 这里不引入 sha256：planHash 只需在会话内区分"计划是否变过"，
  // 规范化字符串本身就够；引入哈希反而会让测试难以定位差异。
  return canonicalPlanPayload(plan);
}

/** 用户批准计划：写入 exact-plan 授权。 */
export function approvePlan(plan: EditPlan, now: Date = new Date()): EditPlan {
  const authorization: PlanAuthorization = {
    kind: "exact-plan",
    planHash: hashPlan(plan),
    approvedAt: now.toISOString(),
  };
  return { ...plan, authorization, status: "approved", approvedAt: authorization.approvedAt };
}

/** Agent 模式的任务范围授权。 */
export function createScopeAuthorization(input: {
  documentId: string;
  /** 签发时的文档版本。之后文档一变，这份授权即失效。 */
  documentVersion: string;
  allowedTools: string[];
  maxOperations?: number;
  maxChangedNodes?: number;
  riskCeiling?: "low" | "medium";
  ttlMinutes?: number;
  now?: Date;
}): ScopeAuthorization {
  const now = input.now ?? new Date();
  const ttl = input.ttlMinutes ?? 30;
  return {
    kind: "task-scope",
    scopeId: `scope_${now.getTime().toString(36)}`,
    documentId: input.documentId,
    documentVersion: input.documentVersion,
    allowedTools: input.allowedTools,
    riskCeiling: input.riskCeiling ?? "medium",
    maxOperations: input.maxOperations ?? 50,
    maxChangedNodes: input.maxChangedNodes ?? 500,
    expiresAt: new Date(now.getTime() + ttl * 60_000).toISOString(),
  };
}

/**
 * 判断一次写调用是否落在任务授权范围内。
 *
 * 为什么不能只用布尔值：一个"已授权"的布尔量既不能表达授权到什么时候，
 * 也不能表达授权了哪些工具、允许多大风险。用户在 20 分钟前授权过一次，
 * 回来时那个布尔量仍然为 true——等于永久放行，这正是"授权"最危险的失效方式。
 *
 * 因此这里用协议里真实存在的 ScopeAuthorization 做判定，四条全部满足才放行：
 * 1. 未过期；2. 工具在白名单内；3. 风险不高于上限；4. 未超出操作数预算。
 *
 * 任何一条不满足都返回 false（失败关闭），由调用方转成待批准计划——
 * 宁可多问用户一次，也不能默默执行一个越界操作。
 */
export function isCallWithinScope(input: {
  scope: ScopeAuthorization | null;
  call: ToolCall;
  specs: Map<string, ToolSpec>;
  /** 本次任务已经执行的写操作数。 */
  executedOperations: number;
  now?: Date;
}): boolean {
  const { scope, call, specs } = input;
  if (!scope) return false;

  const now = input.now ?? new Date();
  if (new Date(scope.expiresAt).getTime() <= now.getTime()) return false;

  if (!scope.allowedTools.includes(call.name)) return false;

  const spec = specs.get(call.name);
  // 找不到 spec 说明这不是一个已知工具：不能因为"不认识"就放行。
  if (!spec) return false;

  const order: Record<RiskLevel, number> = { low: 0, medium: 1, high: 2 };
  const ceiling = order[scope.riskCeiling];
  if (order[spec.riskLevel] > ceiling) return false;

  if (input.executedOperations >= scope.maxOperations) return false;

  return true;
}

/**
 * 由一次显式授权动作生成任务范围。
 *
 * 默认只授权**中低风险**的文本/格式类工具，且 30 分钟过期：
 * 这些是最常见的"批量排版"需求，放行它们能真正省掉反复点批准；
 * 而 delete_range（高风险）永远不在默认白名单里——删除必须逐个确认。
 */
export function createDefaultScope(input: {
  documentId: string;
  documentVersion: string;
  allowedTools: string[];
  now?: Date;
}): ScopeAuthorization {
  return createScopeAuthorization({
    documentId: input.documentId,
    documentVersion: input.documentVersion,
    allowedTools: input.allowedTools,
    riskCeiling: "medium",
    ttlMinutes: 30,
    ...(input.now ? { now: input.now } : {}),
  });
}

/** 计划是否包含高风险操作——UI 要据此要求二次确认。 */
export function planHasHighRisk(plan: EditPlan): boolean {
  return plan.riskLevel === "high" || plan.operations.some((op) => isHighRiskTool(op.tool));
}

/** 人类可读的计划摘要，用于聊天流里的简短说明。 */
export function summarizePlan(plan: EditPlan): string {
  const mutating = plan.operations.filter((op) => op.mutating).length;
  const reading = plan.operations.length - mutating;
  const parts: string[] = [];
  if (mutating > 0) parts.push(`修改 ${mutating} 处`);
  if (reading > 0) parts.push(`读取 ${reading} 次`);
  return parts.length > 0 ? parts.join("，") : "无操作";
}
