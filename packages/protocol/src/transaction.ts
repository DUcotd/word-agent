/**
 * 事务状态机与版本上下文。
 *
 * 三版本模型（见 4.7.4 / 5.4）：
 *   baseVersion            事务开始前
 *   expectedCurrentVersion 当前步骤执行前预期
 *   observedVersion        实际读回
 * 只有**无法归因于当前事务**的版本变化才暂停任务。
 */

export type TransactionState =
  | "Created"
  | "Validated"
  | "Prepared"
  | "Executing"
  | "PartiallyApplied"
  | "Verified"
  | "Committed"
  | "Failed"
  | "RollbackPending"
  | "RolledBack"
  | "Unknown"
  | "Reconciling";

/** 合法状态迁移表。任何未列出的迁移都必须被拒绝。 */
export const TRANSACTION_TRANSITIONS: Record<TransactionState, TransactionState[]> = {
  Created: ["Validated", "Failed"],
  Validated: ["Prepared", "Failed"],
  Prepared: ["Executing", "Failed"],
  Executing: ["PartiallyApplied", "Verified", "Failed", "Unknown"],
  PartiallyApplied: ["Verified", "Failed", "Unknown"],
  Verified: ["Committed", "RollbackPending"],
  Committed: [],
  Failed: ["RollbackPending", "RolledBack"],
  RollbackPending: ["RolledBack", "Failed"],
  RolledBack: [],
  Unknown: ["Reconciling"],
  Reconciling: ["Committed", "RolledBack", "Failed", "RollbackPending"],
};

export function canTransition(from: TransactionState, to: TransactionState): boolean {
  return (TRANSACTION_TRANSITIONS[from] ?? []).includes(to);
}

export interface TransactionContext {
  txId: string;
  documentId: string;
  baseVersion: string;
  expectedCurrentVersion: string;
  observedVersion: string;
  operationKey: string;
  startedAt: string;
  lastVerifiedAt: string;
}

export interface SnapshotRef {
  snapshotId: string;
  txId: string;
  kind: "ooxml-fragment" | "full-docx" | "node-format";
  /** 磁盘上的加密文件路径（不落库明文内容）。 */
  storagePath: string;
  byteSize: number;
  sha256: string;
  encrypted: boolean;
  createdAt: string;
  /** 过期时间，用于清理器。 */
  expiresAt: string;
  /** 涉及的节点锚点（局部快照）。 */
  anchorIds?: string[];
}

export interface TransactionRecord {
  txId: string;
  planId: string;
  documentId: string;
  state: TransactionState;
  context: TransactionContext;
  /** 已完成步骤的 operationId 列表，用于幂等与恢复。 */
  completedOperations: string[];
  /** 每步执行后记录，用于回滚。 */
  appliedEffects: AppliedEffect[];
  snapshots: SnapshotRef[];
  failureReason?: string;
  createdAt: string;
  updatedAt: string;
}

export interface AppliedEffect {
  operationId: string;
  tool: string;
  anchorIds: string[];
  beforeHashes: Record<string, string>;
  afterHashes: Record<string, string>;
  appliedAt: string;
  verified: boolean;
  /**
   * 该步执行后**读回**的文档版本。
   *
   * 事务提交这一步后要把 expectedCurrentVersion 推进到 observedVersion，
   * 否则 AI 自己的合法修改会让下一步误判为"文档被外部改动"（见 ADR-0004）。
   * 适配器能读回版本时必须填写；无法读回时由事务层派生稳定伪版本。
   */
  observedVersion?: string;
}

/** 崩溃恢复扫描结果。 */
export interface RecoveryFinding {
  tx: TransactionRecord;
  severity: "info" | "warning" | "critical";
  recommendation: "resume" | "rollback" | "manual-review";
  message: string;
}
