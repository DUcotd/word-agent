/**
 * 引擎层错误类型。
 *
 * 契约要求错误必须携带稳定的 `code`：UI、Operation Log 与 Benchmark 需要按错误码分支，
 * 而不是匹配人类可读的消息文本（消息会随文案调整而漂移）。
 * 因此这里统一继承 `EngineError`，让调用方可以只判断 `instanceof EngineError`。
 */

import type { PolicyDecision, TransactionState } from "@word-agent/protocol";

/** 所有引擎错误的基类，保证 `code` 一定存在。 */
export abstract class EngineError extends Error {
  abstract readonly code: string;

  protected constructor(message: string) {
    super(message);
    // 让 name 跟随具体子类，避免日志里全部显示成 "Error"。
    this.name = new.target.name;
  }
}

/**
 * 事务状态机拒绝了一次迁移。
 *
 * `from`/`to` 是契约要求的结构化字段：恢复向导需要知道“事务卡在哪个状态、
 * 试图去哪里”，仅凭消息文本无法可靠重建。
 */
export class TransactionStateError extends EngineError {
  readonly code = "TransactionStateError";
  readonly from: TransactionState;
  readonly to: TransactionState;

  constructor(from: TransactionState, to: TransactionState, detail?: string) {
    super(detail ?? `非法的状态迁移：${from} → ${to}`);
    this.from = from;
    this.to = to;
  }
}

/** Policy Engine 拒绝了一次工具调用。决策对象完整保留，便于 UI 展示拒绝原因。 */
export class PolicyDeniedError extends EngineError {
  readonly code = "PolicyDenied";
  readonly decision: PolicyDecision;

  constructor(decision: PolicyDecision) {
    super(`策略拒绝（${decision.code}）：${decision.reason}`);
    this.decision = decision;
  }
}

/** 预算的四个维度，与 TaskBudget 的字段一一对应。 */
export type BudgetDimension = "toolCalls" | "tokens" | "duration" | "changedNodes";

/** 任务预算超限。Agent Loop 在抛错前通常已经发出 budget-exceeded 事件。 */
export class BudgetExceededError extends EngineError {
  readonly code = "BudgetExceeded";
  readonly dimension: BudgetDimension;
  readonly limit: number;
  readonly actual: number;

  constructor(dimension: BudgetDimension, limit: number, actual: number) {
    super(`预算超限（${dimension}）：上限 ${limit}，实际 ${actual}`);
    this.dimension = dimension;
    this.limit = limit;
    this.actual = actual;
  }
}

/**
 * 写前读回的文档版本与事务预期不一致，说明发生了**非预期**的外部修改。
 *
 * 与 DenyDocumentMismatch 的区别：这是事务执行期的硬中断，必须暂停而不是拒绝单次调用。
 */
export class DocumentChangedError extends EngineError {
  readonly code = "DocumentChanged";
  readonly expectedVersion: string;
  readonly observedVersion: string;

  constructor(expectedVersion: string, observedVersion: string) {
    super(`文档版本已变化：预期 ${expectedVersion}，实际 ${observedVersion}`);
    this.expectedVersion = expectedVersion;
    this.observedVersion = observedVersion;
  }
}

/**
 * 同一 operationKey 被重复提交。
 *
 * 幂等键的作用是防止重试造成重复插入/删除（计划 4.7.3），
 * 因此重复提交必须显式失败，而不是静默忽略——静默忽略会掩盖调用方的逻辑错误。
 */
export class DuplicateOperationError extends EngineError {
  readonly code = "DuplicateOperation";
  readonly txId: string;
  readonly operationKey: string;

  constructor(txId: string, operationKey: string) {
    super(`事务 ${txId} 已执行过 operationKey=${operationKey}`);
    this.txId = txId;
    this.operationKey = operationKey;
  }
}

/** 查询了不存在的事务 ID。 */
export class TransactionNotFoundError extends EngineError {
  readonly code = "TransactionNotFound";
  readonly txId: string;

  constructor(txId: string) {
    super(`事务不存在：${txId}`);
    this.txId = txId;
  }
}
