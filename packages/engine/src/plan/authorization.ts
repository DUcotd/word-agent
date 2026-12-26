/**
 * 计划授权校验。
 *
 * isPlanStillApproved 原先住在 addin 的 toolLoop.ts；迁入内核后放在 plan/ 下，
 * 让 toolLoop 与 planExecutor 共用同一条判定，同时避免 execution → agent 的反向依赖。
 */

import type { EditPlan } from "@word-agent/protocol";
import { hashPlan } from "./planBuilder.js";

/** 校验计划哈希是否仍与批准时一致——执行前的最后一道闸门。 */
export function isPlanStillApproved(plan: EditPlan): boolean {
  if (!plan.authorization || plan.authorization.kind !== "exact-plan") return false;
  return plan.authorization.planHash === hashPlan(plan);
}
