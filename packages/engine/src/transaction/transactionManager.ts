/**
 * 事务管理器：把“修改文档”这件事变成可审计、可回滚、可恢复的状态机。
 *
 * 三个必须守住的约束（计划 4.7 / 5.4）：
 * 1. 状态迁移只能走 TRANSACTION_TRANSITIONS，任何越级迁移都是 bug，必须抛错而不是纠正；
 * 2. 三版本模型——事务自身成功修改后推进 expectedCurrentVersion，只有**非预期**变化才暂停；
 * 3. operationKey 幂等——重试不得造成重复写入，重复提交必须显式失败。
 */

import {
  canTransition,
  stableStringify,
  type AppliedEffect,
  type EditPlan,
  type OfficeDocumentSession,
  type RecoveryFinding,
  type SnapshotRef,
  type TransactionRecord,
  type TransactionState,
} from "@word-agent/protocol";
import {
  DocumentChangedError,
  DuplicateOperationError,
  TransactionNotFoundError,
  TransactionStateError,
} from "../errors.js";

/** 快照存储：加密、磁盘上限、保留期限由实现方负责，事务层只关心“存/取/删/列”。 */
export interface SnapshotStore {
  put(input: { txId: string; kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }): Promise<SnapshotRef>;
  get(snapshotId: string): Promise<Uint8Array>;
  delete(snapshotId: string): Promise<void>;
  list(txId: string): Promise<SnapshotRef[]>;
}

export interface TransactionManagerDeps {
  snapshots: SnapshotStore;
  now?: () => Date;
  idFactory?: () => string;
}

/** completeStep 的可选补充信息。 */
export interface CompleteStepOptions {
  /**
   * 写操作完成后从文档读回的真实版本。
   *
   * 契约签名没有这个字段（AppliedEffect 里也没有版本），但“自身修改要推进
   * expectedCurrentVersion”必须有版本来源。缺省时退化为按 afterHashes 派生的内容指纹，
   * 适配器有能力读回版本时应始终显式传入。
   */
  observedVersion?: string;
}

const TERMINAL_STATES: readonly TransactionState[] = ["Committed", "RolledBack"];

export class TransactionManager {
  private readonly snapshots: SnapshotStore;
  private readonly now: () => Date;
  private readonly idFactory: () => string;
  private readonly records = new Map<string, TransactionRecord>();
  private readonly plans = new Map<string, EditPlan>();
  /** txId → 已应用的 operationKey 集合（幂等记录）。 */
  private readonly appliedKeys = new Map<string, Set<string>>();

  constructor(deps: TransactionManagerDeps) {
    this.snapshots = deps.snapshots;
    this.now = deps.now ?? (() => new Date());
    this.idFactory = deps.idFactory ?? (() => `tx_${Math.random().toString(36).slice(2, 10)}`);
  }

  /**
   * Created → Validated：校验计划与文档版本。
   *
   * 校验失败不抛异常，而是把记录推进到 Failed 并写入 failureReason：
   * 事务对象本身也是审计日志的一部分，失败的事务必须留下痕迹，
   * 否则崩溃恢复时无法区分“从未开始”和“校验后被丢弃”。
   */
  begin(input: { plan: EditPlan; session: OfficeDocumentSession }): TransactionRecord {
    const { plan, session } = input;
    const at = this.iso();
    const record: TransactionRecord = {
      txId: this.idFactory(),
      planId: plan.planId,
      documentId: plan.documentId,
      state: "Created",
      context: {
        txId: "",
        documentId: plan.documentId,
        baseVersion: session.baseVersion,
        expectedCurrentVersion: plan.expectedCurrentVersion,
        observedVersion: session.observedVersion,
        operationKey: "",
        startedAt: at,
        lastVerifiedAt: at,
      },
      completedOperations: [],
      appliedEffects: [],
      snapshots: [],
      createdAt: at,
      updatedAt: at,
    };
    record.context.txId = record.txId;
    this.records.set(record.txId, record);
    this.plans.set(record.txId, plan);
    this.appliedKeys.set(record.txId, new Set());

    const failure = this.validatePlan(plan, session);
    if (failure) {
      this.fail(record, failure);
      return this.clone(record);
    }
    this.transition(record, "Validated");
    return this.clone(record);
  }

  /** Validated → Prepared：先把回滚所需快照落盘，再允许执行。 */
  async prepare(
    txId: string,
    snapshots: Array<{ kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }>,
  ): Promise<TransactionRecord> {
    const record = this.require(txId);
    this.transition(record, "Prepared");

    const refs: SnapshotRef[] = [];
    for (const snapshot of snapshots) {
      const input: { txId: string; kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] } = {
        txId,
        kind: snapshot.kind,
        data: snapshot.data,
      };
      if (snapshot.anchorIds !== undefined) input.anchorIds = snapshot.anchorIds;
      refs.push(await this.snapshots.put(input));
    }
    record.snapshots.push(...refs);
    this.touch(record);
    return this.clone(record);
  }

  /**
   * Prepared → Executing（首步）/ Executing → PartiallyApplied（后续步骤）。
   *
   * 每次写前都必须传入读回的 observedVersion：这是“外部修改检测”的唯一可靠来源，
   * Word 的编辑事件只能作为提示（计划 4.7.4）。
   */
  beginStep(txId: string, step: { operationId: string; observedVersion: string }): void {
    const record = this.require(txId);
    if (record.state !== "Prepared" && record.state !== "Executing" && record.state !== "PartiallyApplied") {
      throw new TransactionStateError(record.state, "Executing", `事务 ${txId} 当前不可执行步骤`);
    }

    // 版本校验先于状态迁移：写前读回不一致说明这一步根本没开始，
    // 事务应停在原状态等待用户确认，而不是假装“已经在执行”。
    const expected = record.context.expectedCurrentVersion;
    if (step.observedVersion !== expected) {
      record.context.observedVersion = step.observedVersion;
      this.touch(record);
      throw new DocumentChangedError(expected, step.observedVersion);
    }

    if (record.state === "Prepared") {
      this.transition(record, "Executing");
    } else if (record.state === "Executing" && record.completedOperations.length > 0) {
      this.transition(record, "PartiallyApplied");
    }
    record.context.observedVersion = step.observedVersion;
    record.context.operationKey = step.operationId;
    this.touch(record);
  }

  /**
   * 记录一步成功。
   *
   * 成功后立即把 expectedCurrentVersion 推进到新版本——这是三版本模型的核心：
   * 让 AI 自己的合法修改不触发“文档已变化”的误判（计划 4.7.4）。
   */
  completeStep(txId: string, effect: AppliedEffect, options?: CompleteStepOptions): void {
    const record = this.require(txId);
    if (record.state !== "Executing" && record.state !== "PartiallyApplied") {
      throw new TransactionStateError(record.state, record.state, `事务 ${txId} 不在可记录步骤的状态`);
    }
    const key = this.operationKeyOf(effect);
    const applied = this.appliedKeys.get(txId) ?? new Set<string>();
    if (applied.has(key)) {
      throw new DuplicateOperationError(txId, key);
    }
    applied.add(key);
    this.appliedKeys.set(txId, applied);

    record.completedOperations.push(effect.operationId);
    record.appliedEffects.push(effect);
    const nextVersion = options?.observedVersion ?? this.deriveVersion(record, effect);
    record.context.expectedCurrentVersion = nextVersion;
    record.context.observedVersion = nextVersion;
    record.context.operationKey = key;
    record.context.lastVerifiedAt = this.iso();
    this.touch(record);
  }

  /** Executing/PartiallyApplied → Verified；验证不通过则直接进入 Failed。 */
  verify(txId: string, passed: boolean): void {
    const record = this.require(txId);
    if (passed) {
      this.transition(record, "Verified");
      record.context.lastVerifiedAt = this.iso();
      this.touch(record);
      return;
    }
    this.fail(record, "验证未通过");
  }

  /** Verified → Committed。提交后事务终结，快照由清理器按保留策略回收。 */
  commit(txId: string): TransactionRecord {
    const record = this.require(txId);
    this.transition(record, "Committed");
    return this.clone(record);
  }

  /**
   * 请求回滚：进入 RollbackPending，返回记录中的快照列表供调用方执行恢复。
   *
   * 执行中的事务没有直达 RollbackPending 的迁移，必须先经过 Failed——
   * 这是状态机的意图：只有“已确认失败”的事务才允许回滚。
   */
  requestRollback(txId: string, reason: string): TransactionRecord {
    const record = this.require(txId);
    if (!canTransition(record.state, "RollbackPending")) {
      if (canTransition(record.state, "Failed")) {
        this.fail(record, reason);
      } else {
        throw new TransactionStateError(record.state, "RollbackPending");
      }
    }
    this.transition(record, "RollbackPending");
    record.failureReason = reason;
    return this.clone(record);
  }

  /** RollbackPending → RolledBack。 */
  markRolledBack(txId: string): TransactionRecord {
    const record = this.require(txId);
    this.transition(record, "RolledBack");
    return this.clone(record);
  }

  /**
   * 超时/结果未知 → Unknown。
   *
   * COM 超时只代表客户端等待超时，不代表 Word 没执行（计划 4.7.3），
   * 因此这里只记录状态，绝不做任何重试或切换适配器的暗示。
   */
  markUnknown(txId: string, reason: string): TransactionRecord {
    const record = this.require(txId);
    this.transition(record, "Unknown");
    record.failureReason = reason;
    return this.clone(record);
  }

  /** Unknown → Reconciling：进入人工/自动核对。 */
  startReconcile(txId: string): TransactionRecord {
    const record = this.require(txId);
    this.transition(record, "Reconciling");
    return this.clone(record);
  }

  /** Reconciling → Committed / RolledBack / Failed。 */
  resolveReconcile(txId: string, outcome: "Committed" | "RolledBack" | "Failed"): TransactionRecord {
    const record = this.require(txId);
    this.transition(record, outcome);
    return this.clone(record);
  }

  get(txId: string): TransactionRecord {
    return this.clone(this.require(txId));
  }

  list(filter?: { state?: TransactionState; documentId?: string }): TransactionRecord[] {
    const all = [...this.records.values()];
    const filtered = all.filter((record) => {
      if (filter?.state && record.state !== filter.state) return false;
      if (filter?.documentId && record.documentId !== filter.documentId) return false;
      return true;
    });
    return filtered.map((record) => this.clone(record));
  }

  /**
   * 崩溃恢复：扫描所有未终结事务。
   *
   * 只给建议、不自动执行——Unknown 状态下自动回滚可能把已成功的修改再撤一次。
   */
  scanForRecovery(): RecoveryFinding[] {
    const findings: RecoveryFinding[] = [];
    for (const record of this.records.values()) {
      if (TERMINAL_STATES.includes(record.state)) continue;
      findings.push(this.recoveryFinding(record));
    }
    return findings.sort((a, b) => a.tx.createdAt.localeCompare(b.tx.createdAt));
  }

  /** 幂等查询：同一 operationKey 是否已在本次事务中执行过。 */
  isOperationApplied(txId: string, operationKey: string): boolean {
    return this.appliedKeys.get(txId)?.has(operationKey) ?? false;
  }

  private recoveryFinding(record: TransactionRecord): RecoveryFinding {
    const tx = this.clone(record);
    switch (record.state) {
      case "Unknown":
        return {
          tx,
          severity: "critical",
          recommendation: "manual-review",
          message: "事务处于 Unknown：需先读回文档状态确认是否已生效，禁止重试或切换适配器",
        };
      case "Reconciling":
        return {
          tx,
          severity: "critical",
          recommendation: "manual-review",
          message: "事务正在协调中：核对文档哈希与目标节点后决定提交或回滚",
        };
      case "RollbackPending":
        return {
          tx,
          severity: "warning",
          recommendation: "rollback",
          message: `事务待回滚（${record.failureReason ?? "未记录原因"}）：使用快照恢复`,
        };
      case "Failed":
        return {
          tx,
          severity: "warning",
          recommendation: "rollback",
          message: `事务失败（${record.failureReason ?? "未记录原因"}）：确认是否需要回滚已应用的步骤`,
        };
      case "Executing":
      case "PartiallyApplied":
        return {
          tx,
          severity: "critical",
          recommendation: "manual-review",
          message: "事务在进程退出时仍处于执行中：先核对已应用步骤，再决定继续或回滚",
        };
      default:
        return {
          tx,
          severity: "info",
          recommendation: "rollback",
          message: `事务未开始执行（${record.state}）：可直接丢弃`,
        };
    }
  }

  private validatePlan(plan: EditPlan, session: OfficeDocumentSession): string | null {
    if (plan.documentId !== session.officeDocumentId) {
      return `计划针对文档 ${plan.documentId}，当前会话是 ${session.officeDocumentId}`;
    }
    if (session.readOnly) return "文档为只读，无法创建事务";
    if (plan.expectedCurrentVersion !== session.observedVersion) {
      return `计划基于版本 ${plan.expectedCurrentVersion}，文档实际为 ${session.observedVersion}`;
    }
    if (plan.status !== "approved") return `计划状态为 ${plan.status}，只有 approved 的计划可以执行`;
    return null;
  }

  private operationKeyOf(effect: AppliedEffect): string {
    // 契约的 AppliedEffect 没有独立的 operationKey 字段，operationId 就是幂等键：
    // EditPlan 中每个操作有唯一 operationId，重试必须沿用同一个（计划 4.7.3）。
    return effect.operationId;
  }

  private deriveVersion(record: TransactionRecord, effect: AppliedEffect): string {
    const fingerprint = stableStringify({
      txId: record.txId,
      operationId: effect.operationId,
      after: effect.afterHashes,
    });
    return `txv_${fnv1aHex(fingerprint)}`;
  }

  private fail(record: TransactionRecord, reason: string): void {
    this.transition(record, "Failed");
    record.failureReason = reason;
  }

  private transition(record: TransactionRecord, to: TransactionState): void {
    const from = record.state;
    if (!canTransition(from, to)) throw new TransactionStateError(from, to);
    record.state = to;
    this.touch(record);
  }

  private touch(record: TransactionRecord): void {
    record.updatedAt = this.iso();
  }

  private iso(): string {
    return this.now().toISOString();
  }

  private require(txId: string): TransactionRecord {
    const record = this.records.get(txId);
    if (!record) throw new TransactionNotFoundError(txId);
    return record;
  }

  private clone(record: TransactionRecord): TransactionRecord {
    return structuredClone(record);
  }
}

/** FNV-1a 32 位：纯逻辑包不允许依赖 node:crypto，派生版本号只需要稳定即可。 */
function fnv1aHex(text: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) {
    hash ^= text.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return hash.toString(16).padStart(8, "0");
}
