/**
 * 计划卡片的 i18n 文案适配（M2 接线）。
 *
 * 「预计影响」与「修改对照」的纯逻辑已迁到 @word-agent/engine（planImpact / planDiff）。
 * 引擎不依赖 addin 的 i18n，默认文案是迁移前 zh-CN 的逐字副本；为了 en-US 仍然生效，
 * 由本文件把引擎的文案端口绑定到 t() 上，再把绑定后的函数交给 EditPlanCard。
 *
 * 每个函数都延迟调用 t()：语言切换后无需重新加载模块即可生效。
 */
import {
  buildPlanDiff,
  describeImpact,
  type NodeSource,
  type PlanDiff,
  type PlanDiffMessages,
  type PlanImpactMessages,
} from "@word-agent/engine";
import type { Operation } from "@word-agent/protocol";
import { t } from "../i18n/index.js";

/** 引擎 PlanImpactMessages 的 i18n 绑定（key 与迁移前的计划影响文案一致）。 */
export const PLAN_IMPACT_MESSAGES: PlanImpactMessages = {
  readOnly: (n) => t("planImpact.readOnly", { n }),
  structuralConflict: () => t("planImpact.structuralConflict"),
  mutate: (targets, ops) => t("planImpact.mutate", { targets, ops }),
  withReadOnly: (base, n) => t("planImpact.withReadOnly", { base, n }),
};

/** 引擎 PlanDiffMessages 的 i18n 绑定（key 与迁移前的修改对照文案一致）。 */
export const PLAN_DIFF_MESSAGES: PlanDiffMessages = {
  endOfDocument: () => t("planDiff.endOfDocument"),
  empty: () => t("planDiff.empty"),
  selection: () => t("planDiff.selection"),
  deleteSummary: (n) => t("planDiff.deleteSummary", { n }),
};

type ImpactOperation = Pick<Operation, "mutating" | "arguments"> & { tool?: string };

/** 预计影响：调用引擎 describeImpact，并注入当前语言的文案端口。 */
export function describePlanImpact(operations: readonly ImpactOperation[]): string {
  return describeImpact(operations, PLAN_IMPACT_MESSAGES);
}

/** 修改对照：调用引擎 buildPlanDiff，并注入当前语言的文案端口。 */
export function buildLocalizedPlanDiff(
  operations: readonly { tool: string; arguments: Record<string, unknown> }[],
  nodes: NodeSource | null,
  selectionText?: string,
): PlanDiff | null {
  return buildPlanDiff(operations, nodes, selectionText, PLAN_DIFF_MESSAGES);
}

/* 引擎纯函数/类型继续从 @word-agent/engine 直接导入使用；本文件仅承载 i18n 绑定。 */
export { affectedTargetsOf, structuralConflictOf, shiftsParagraphIndexes, buildPlanDiff, describeImpact } from "@word-agent/engine";
export type { NodeSource, PlanDiff, PlanDiffMessages, PlanImpactMessages } from "@word-agent/engine";
