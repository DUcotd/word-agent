/**
 * 计划执行的 addin 薄适配层（M2 接线）。
 *
 * 执行内核已经整体下沉到 @word-agent/engine：授权哈希校验、结构性冲突、版本/策略闸门、
 * 高风险单独确认、快照启用条件、逐条执行/读回/回滚记账都在引擎里。
 * 这里只做一件事：把 Office.js / 工具执行器 / 撤销栈 / 快照采集接到引擎的运行时端口上，
 * 并保留迁移前对外的函数签名与导出，供 EditPlanCard 与测试继续使用。
 *
 * 端口对应关系：
 * - getToolSpec      → @word-agent/tools 的 getToolSpec（回放旧计划时保留全集）；
 * - executeTool      → ./toolExecutor.js 的真实工具执行器（读回校验/writer）；
 * - undo             → ../office/undo.js 的 undoDocument（Word 撤销栈）；
 * - captureSnapshot  → ../office/snapshot.js 的 captureDocumentSnapshot
 *                      （(ctx, { txId, signal }) → { ref, error } 转换）。
 */

import type { EditPlan } from "@word-agent/protocol";
import { getToolSpec } from "@word-agent/tools";
import {
  executePlan as executeEnginePlan,
  rollbackApplied as rollbackEngineApplied,
  type ExecutionResult,
  type ExecutePlanOptions,
  type PlanExecutionRuntime,
} from "@word-agent/engine";
import { executeTool, type ToolExecutionContext } from "./toolExecutor.js";
import { undoDocument } from "../office/undo.js";
import { captureDocumentSnapshot } from "../office/snapshot.js";

/* 迁移前由本文件定义/转出的类型与纯函数，现在统一由引擎提供，这里原样再导出。 */
export {
  checkDocumentIdentity,
  describeTargets,
  recoveryNoteOf,
  rollbackStepsForFailure,
  sumUndoSteps,
  undoStepsOf,
} from "@word-agent/engine";
export type {
  ExecutionResult,
  ExecutePlanOptions,
  HighRiskConfirmation,
  OperationResult,
} from "@word-agent/engine";

/**
 * 注入给引擎执行内核的 addin 运行时。
 *
 * 只做转发与形状转换，不复制任何判定逻辑：是否采集快照、何时回滚、回滚多少步
 * 全部由引擎决定，这里不自行决定「要不要撤销」。
 */
const RUNTIME: PlanExecutionRuntime<ToolExecutionContext> = {
  getToolSpec: (name) => getToolSpec(name),
  executeTool: (tool, args, ctx, spec) => executeTool(tool, args, ctx, spec),
  async undo(times) {
    /*
     * 只回滚了一部分（truncated）时不能报告成功。
     * 这一判断在引擎的 rollbackApplied 里：这里把 undoDocument 的原始结果
     *（ok / times / requested / truncated）原样交回，由内核决定消息与成败。
     */
    const result = await undoDocument(times);
    return result;
  },
  async captureSnapshot(ctx, { txId, signal }) {
    /*
     * 引擎只在「非试运行、未关闭持久化、有写操作、ctx.snapshot 存在」时调用本端口；
     * 这里保持迁移前的采集入参与返回形状，把 {ref,error} 交给内核写进结果消息。
     */
    const captured = await captureDocumentSnapshot({
      txId,
      options: {
        gateway: ctx.snapshot!,
        ...(signal ? { signal } : {}),
      },
    });
    return { ref: captured.ref, error: captured.error };
  },
};

/**
 * 执行计划（保持迁移前签名：plan, ctx, options）。
 *
 * 第 3 个参数由本适配层固定注入，调用方（EditPlanCard / 测试）不需要知道运行时细节。
 */
export async function executePlan(
  plan: EditPlan,
  ctx: ToolExecutionContext,
  options: ExecutePlanOptions = {},
): Promise<ExecutionResult> {
  return executeEnginePlan(plan, ctx, RUNTIME, options);
}

/**
 * 回滚已应用的修改（保持迁移前两参签名，供测试与失败分支直接调用）。
 *
 * 内核的 rollbackApplied 需要显式撤销端口；这里注入真实 undoDocument，
 * 于是「能退几步、是否只退了一部分」仍由真实 Word 撤销栈返回、由引擎口径解释。
 */
export async function rollbackApplied(
  ctx: ToolExecutionContext,
  applied: number,
): Promise<{ ok: boolean; message: string }> {
  return rollbackEngineApplied(ctx, applied, RUNTIME);
}
