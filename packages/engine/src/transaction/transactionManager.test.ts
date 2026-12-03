import { describe, expect, it } from "vitest";
import {
  TRANSACTION_TRANSITIONS,
  type AppliedEffect,
  type EditPlan,
  type OfficeDocumentSession,
  type SnapshotRef,
  type TransactionState,
} from "@word-agent/protocol";
import { TransactionManager, type SnapshotStore } from "./transactionManager.js";
import {
  DocumentChangedError,
  DuplicateOperationError,
  TransactionNotFoundError,
  TransactionStateError,
} from "../errors.js";

/** 内存快照仓库：事务层只关心存/取/删/列，加密与保留策略不在本包范围。 */
class MemorySnapshotStore implements SnapshotStore {
  private readonly blobs = new Map<string, Uint8Array>();
  private readonly refs = new Map<string, SnapshotRef>();
  private seq = 0;

  async put(input: { txId: string; kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }): Promise<SnapshotRef> {
    this.seq += 1;
    const snapshotId = `snap_${this.seq}`;
    const ref: SnapshotRef = {
      snapshotId,
      txId: input.txId,
      kind: input.kind,
      storagePath: `memory://${snapshotId}`,
      byteSize: input.data.byteLength,
      sha256: "0".repeat(64),
      encrypted: true,
      createdAt: new Date(0).toISOString(),
      expiresAt: new Date(7 * 86_400_000).toISOString(),
      ...(input.anchorIds ? { anchorIds: input.anchorIds } : {}),
    };
    this.blobs.set(snapshotId, input.data);
    this.refs.set(snapshotId, ref);
    return ref;
  }

  async get(snapshotId: string): Promise<Uint8Array> {
    const blob = this.blobs.get(snapshotId);
    if (!blob) throw new Error("snapshot not found");
    return blob;
  }

  async delete(snapshotId: string): Promise<void> {
    this.blobs.delete(snapshotId);
    this.refs.delete(snapshotId);
  }

  async list(txId: string): Promise<SnapshotRef[]> {
    return [...this.refs.values()].filter((ref) => ref.txId === txId);
  }
}

function makeSession(overrides: Partial<OfficeDocumentSession> = {}): OfficeDocumentSession {
  return {
    sessionId: "s1",
    officeDocumentId: "doc-1",
    documentHash: "hash-1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    observedVersion: "v1",
    fullName: "C:\\docs\\a.docx",
    readOnly: false,
    lastValidatedAt: new Date(0).toISOString(),
    ...overrides,
  };
}

function makePlan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "plan-1",
    documentId: "doc-1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "修改标题",
    constraints: [],
    operations: [],
    protectedRegions: [],
    preconditions: [],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: { maxToolCalls: 10, maxTokens: 1000, maxDurationMs: 1000, maxChangedNodes: 10 },
    status: "approved",
    planHash: "hash-plan-1",
    createdAt: new Date(0).toISOString(),
    ...overrides,
  };
}

function makeEffect(operationId: string, afterHashes: Record<string, string> = { a1: "h1" }): AppliedEffect {
  return {
    operationId,
    tool: "format_text",
    anchorIds: Object.keys(afterHashes),
    beforeHashes: {},
    afterHashes,
    appliedAt: new Date(0).toISOString(),
    verified: true,
  };
}

/** 全局自增，保证不同 manager 的 txId 不会碰撞（否则按 ID 断言会串台）。 */
let globalCounter = 0;

function newManager(): TransactionManager {
  return new TransactionManager({
    snapshots: new MemorySnapshotStore(),
    now: () => new Date(1_700_000_000_000),
    idFactory: () => `tx_${++globalCounter}`,
  });
}

async function startedTx(): Promise<{ tm: TransactionManager; txId: string }> {
  const tm = newManager();
  const record = tm.begin({ plan: makePlan(), session: makeSession() });
  return { tm, txId: record.txId };
}

async function preparedTx(): Promise<{ tm: TransactionManager; txId: string }> {
  const { tm, txId } = await startedTx();
  await tm.prepare(txId, [{ kind: "ooxml-fragment", data: new Uint8Array([1, 2, 3]) }]);
  return { tm, txId };
}

async function executingTx(): Promise<{ tm: TransactionManager; txId: string }> {
  const { tm, txId } = await preparedTx();
  tm.beginStep(txId, { operationId: "op-1", observedVersion: "v1" });
  return { tm, txId };
}

async function partiallyAppliedTx(): Promise<{ tm: TransactionManager; txId: string }> {
  const { tm, txId } = await executingTx();
  tm.completeStep(txId, makeEffect("op-1"));
  tm.beginStep(txId, { operationId: "op-2", observedVersion: tm.get(txId).context.expectedCurrentVersion });
  return { tm, txId };
}

type Fixture = { tm: TransactionManager; txId: string };

/** 每种状态的可达构造器；Created 是 begin 内部的瞬态，无法从外部停留。 */
const FIXTURES: Record<Exclude<TransactionState, "Created">, () => Promise<Fixture>> = {
  Validated: startedTx,
  Prepared: preparedTx,
  Executing: executingTx,
  PartiallyApplied: partiallyAppliedTx,
  Verified: async () => {
    const fixture = await executingTx();
    fixture.tm.completeStep(fixture.txId, makeEffect("op-1"));
    fixture.tm.verify(fixture.txId, true);
    return fixture;
  },
  Committed: async () => {
    const fixture = await executingTx();
    fixture.tm.completeStep(fixture.txId, makeEffect("op-1"));
    fixture.tm.verify(fixture.txId, true);
    fixture.tm.commit(fixture.txId);
    return fixture;
  },
  Failed: async () => {
    const fixture = await executingTx();
    fixture.tm.verify(fixture.txId, false);
    return fixture;
  },
  RollbackPending: async () => {
    const fixture = await executingTx();
    fixture.tm.requestRollback(fixture.txId, "测试回滚");
    return fixture;
  },
  RolledBack: async () => {
    const fixture = await executingTx();
    fixture.tm.requestRollback(fixture.txId, "测试回滚");
    fixture.tm.markRolledBack(fixture.txId);
    return fixture;
  },
  Unknown: async () => {
    const fixture = await executingTx();
    fixture.tm.markUnknown(fixture.txId, "COM 超时");
    return fixture;
  },
  Reconciling: async () => {
    const fixture = await executingTx();
    fixture.tm.markUnknown(fixture.txId, "COM 超时");
    fixture.tm.startReconcile(fixture.txId);
    return fixture;
  },
};

/** 每个动作只做**一次直接迁移**，不做回退链，便于与迁移表逐项比对。 */
type DirectAction =
  | "prepare"
  | "verifyPass"
  | "verifyFail"
  | "commit"
  | "markRolledBack"
  | "markUnknown"
  | "startReconcile"
  | "resolveCommitted"
  | "resolveRolledBack"
  | "resolveFailed";

const DIRECT_TARGET: Record<DirectAction, TransactionState> = {
  prepare: "Prepared",
  verifyPass: "Verified",
  verifyFail: "Failed",
  commit: "Committed",
  markRolledBack: "RolledBack",
  markUnknown: "Unknown",
  startReconcile: "Reconciling",
  resolveCommitted: "Committed",
  resolveRolledBack: "RolledBack",
  resolveFailed: "Failed",
};

const DIRECT_ACTIONS = Object.keys(DIRECT_TARGET) as DirectAction[];

async function performDirect(tm: TransactionManager, txId: string, action: DirectAction): Promise<"ok" | TransactionStateError> {
  try {
    switch (action) {
      case "prepare":
        await tm.prepare(txId, []);
        break;
      case "verifyPass":
        tm.verify(txId, true);
        break;
      case "verifyFail":
        tm.verify(txId, false);
        break;
      case "commit":
        tm.commit(txId);
        break;
      case "markRolledBack":
        tm.markRolledBack(txId);
        break;
      case "markUnknown":
        tm.markUnknown(txId, "超时");
        break;
      case "startReconcile":
        tm.startReconcile(txId);
        break;
      case "resolveCommitted":
        tm.resolveReconcile(txId, "Committed");
        break;
      case "resolveRolledBack":
        tm.resolveReconcile(txId, "RolledBack");
        break;
      case "resolveFailed":
        tm.resolveReconcile(txId, "Failed");
        break;
    }
    return "ok";
  } catch (error) {
    if (error instanceof TransactionStateError) return error;
    throw error;
  }
}

describe("TransactionManager 状态机（表驱动）", () => {
  const states = Object.keys(FIXTURES) as Array<Exclude<TransactionState, "Created">>;

  for (const from of states) {
    it(`${from}：合法迁移通过、非法迁移抛 TransactionStateError`, async () => {
      for (const action of DIRECT_ACTIONS) {
        const target = DIRECT_TARGET[action];
        const legal = TRANSACTION_TRANSITIONS[from].includes(target);
        const { tm, txId } = await FIXTURES[from]();
        const result = await performDirect(tm, txId, action);

        if (legal) {
          expect(result, `${from} → ${target}（${action}）应被允许`).toBe("ok");
          expect(tm.get(txId).state).toBe(target);
        } else {
          expect(result, `${from} → ${target}（${action}）应被拒绝`).toBeInstanceOf(TransactionStateError);
          const error = result as TransactionStateError;
          expect(error.from).toBe(from);
          expect(error.to).toBe(target);
          expect(error.code).toBe("TransactionStateError");
          expect(tm.get(txId).state).toBe(from);
        }
      }
    });
  }

  it("Created 是 begin 内部的瞬态，不会停留在 Created", async () => {
    const tm = newManager();
    const ok = tm.begin({ plan: makePlan(), session: makeSession() });
    expect(ok.state).toBe("Validated");
    const failed = tm.begin({ plan: makePlan(), session: makeSession({ readOnly: true }) });
    expect(failed.state).toBe("Failed");
    expect(TRANSACTION_TRANSITIONS.Created).toEqual(["Validated", "Failed"]);
  });

  it("commit 后事务终结，任何迁移都被拒绝", async () => {
    const { tm, txId } = await FIXTURES.Committed();
    expect(TRANSACTION_TRANSITIONS.Committed).toEqual([]);
    for (const action of DIRECT_ACTIONS) {
      await expect(performDirect(tm, txId, action)).resolves.toBeInstanceOf(TransactionStateError);
    }
  });

  it("requestRollback：执行中先落 Failed 再进 RollbackPending", async () => {
    const { tm, txId } = await executingTx();
    const record = tm.requestRollback(txId, "用户取消");
    expect(record.state).toBe("RollbackPending");
    expect(record.failureReason).toBe("用户取消");
    expect(tm.markRolledBack(txId).state).toBe("RolledBack");
  });

  it("requestRollback：已终结事务被拒绝", async () => {
    const { tm, txId } = await FIXTURES.RolledBack();
    expect(() => tm.requestRollback(txId, "重复回滚")).toThrow(TransactionStateError);
  });
});

describe("TransactionManager beginStep 与步骤状态", () => {
  it("首步 Prepared → Executing，第二步 Executing → PartiallyApplied", async () => {
    const { tm, txId } = await preparedTx();
    tm.beginStep(txId, { operationId: "op-1", observedVersion: "v1" });
    expect(tm.get(txId).state).toBe("Executing");

    tm.completeStep(txId, makeEffect("op-1"), { observedVersion: "v2" });
    tm.beginStep(txId, { operationId: "op-2", observedVersion: "v2" });
    expect(tm.get(txId).state).toBe("PartiallyApplied");
  });

  it("非执行状态调用 beginStep 抛 TransactionStateError", async () => {
    const { tm, txId } = await startedTx();
    expect(() => tm.beginStep(txId, { operationId: "op-1", observedVersion: "v1" })).toThrow(TransactionStateError);
  });

  it("completeStep 只在执行态可用", async () => {
    const { tm, txId } = await preparedTx();
    expect(() => tm.completeStep(txId, makeEffect("op-1"))).toThrow(TransactionStateError);
  });
});

describe("TransactionManager 三版本模型", () => {
  it("事务自身的修改推进 expectedCurrentVersion，不触发暂停", async () => {
    const { tm, txId } = await executingTx();
    tm.completeStep(txId, makeEffect("op-1"), { observedVersion: "v2" });
    const record = tm.get(txId);
    expect(record.context.baseVersion).toBe("v1");
    expect(record.context.expectedCurrentVersion).toBe("v2");

    // 下一步读回的版本是 v2，与新的 expected 一致，不应抛错。
    expect(() => tm.beginStep(txId, { operationId: "op-2", observedVersion: "v2" })).not.toThrow();
  });

  it("外部修改（observed ≠ expected）抛出 DocumentChangedError 且不推进状态", async () => {
    const { tm, txId } = await executingTx();
    expect(() => tm.beginStep(txId, { operationId: "op-2", observedVersion: "v-external" })).toThrow(DocumentChangedError);
    const record = tm.get(txId);
    expect(record.state).toBe("Executing");
    expect(record.context.expectedCurrentVersion).toBe("v1");
    expect(record.context.observedVersion).toBe("v-external");
  });

  it("未显式传入 observedVersion 时按事务+效果派生伪版本", async () => {
    const { tm, txId } = await executingTx();
    tm.completeStep(txId, makeEffect("op-1", { a1: "h1" }));
    const derived = tm.get(txId).context.expectedCurrentVersion;
    expect(derived).toMatch(/^txv_[0-9a-f]{8}$/);
    expect(derived).not.toBe("v1");

    // 不同事务即使应用相同效果也不应得到同一版本号：否则并发事务的版本变化会互相掩盖。
    const second = await executingTx();
    second.tm.completeStep(second.txId, makeEffect("op-1", { a1: "h1" }));
    expect(second.tm.get(second.txId).context.expectedCurrentVersion).not.toBe(derived);

    // 显式传入 observedVersion 时以读回值为准。
    const third = await executingTx();
    third.tm.completeStep(third.txId, makeEffect("op-1"), { observedVersion: "v9" });
    expect(third.tm.get(third.txId).context.expectedCurrentVersion).toBe("v9");
  });
});

describe("TransactionManager 幂等", () => {
  it("同一 operationKey 重复 completeStep 被拒绝", async () => {
    const { tm, txId } = await executingTx();
    tm.completeStep(txId, makeEffect("op-1"));
    expect(() => tm.completeStep(txId, makeEffect("op-1"))).toThrow(DuplicateOperationError);
    expect(tm.isOperationApplied(txId, "op-1")).toBe(true);
    expect(tm.isOperationApplied(txId, "op-2")).toBe(false);
  });

  it("未执行过的 operationKey 不会误判为已应用", async () => {
    const { tm, txId } = await startedTx();
    expect(tm.isOperationApplied(txId, "op-1")).toBe(false);
  });
});

describe("TransactionManager begin 校验", () => {
  it("只读文档直接失败并记录原因", async () => {
    const tm = newManager();
    const record = tm.begin({ plan: makePlan(), session: makeSession({ readOnly: true }) });
    expect(record.state).toBe("Failed");
    expect(record.failureReason).toContain("只读");
  });

  it("版本不一致直接失败", async () => {
    const tm = newManager();
    const record = tm.begin({ plan: makePlan({ expectedCurrentVersion: "v0" }), session: makeSession() });
    expect(record.state).toBe("Failed");
    expect(record.failureReason).toContain("v0");
  });

  it("文档不匹配直接失败", async () => {
    const tm = newManager();
    const record = tm.begin({ plan: makePlan({ documentId: "doc-2" }), session: makeSession() });
    expect(record.state).toBe("Failed");
    expect(record.failureReason).toContain("doc-2");
  });

  it("未批准的计划不能执行", async () => {
    const tm = newManager();
    const record = tm.begin({ plan: makePlan({ status: "proposed" }), session: makeSession() });
    expect(record.state).toBe("Failed");
    expect(record.failureReason).toContain("proposed");
  });
});

describe("TransactionManager 快照与恢复", () => {
  it("prepare 保存快照并挂到事务上", async () => {
    const { tm, txId } = await startedTx();
    const record = await tm.prepare(txId, [
      { kind: "ooxml-fragment", data: new Uint8Array([1]), anchorIds: ["a1"] },
      { kind: "full-docx", data: new Uint8Array([2, 3]) },
    ]);
    expect(record.state).toBe("Prepared");
    expect(record.snapshots).toHaveLength(2);
    expect(record.snapshots[0]?.anchorIds).toEqual(["a1"]);
  });

  it("scanForRecovery 跳过已终结事务并给出建议", async () => {
    const { tm, txId } = await executingTx();
    const committed = await executingTx();
    committed.tm.completeStep(committed.txId, makeEffect("op-1"));
    committed.tm.verify(committed.txId, true);
    committed.tm.commit(committed.txId);

    const unknown = await executingTx();
    unknown.tm.markUnknown(unknown.txId, "COM 超时");

    const findings = tm.scanForRecovery();
    expect(findings.map((f) => f.tx.txId)).toContain(txId);
    expect(findings.some((f) => f.tx.txId === committed.txId)).toBe(false);

    const unknownFindings = unknown.tm.scanForRecovery();
    expect(unknownFindings[0]?.recommendation).toBe("manual-review");
    expect(unknownFindings[0]?.severity).toBe("critical");
  });

  it("覆盖各类未终结状态的恢复建议", async () => {
    const cases: Array<{ state: TransactionState; recommendation: string; severity: string }> = [
      { state: "Validated", recommendation: "rollback", severity: "info" },
      { state: "Prepared", recommendation: "rollback", severity: "info" },
      { state: "Executing", recommendation: "manual-review", severity: "critical" },
      { state: "PartiallyApplied", recommendation: "manual-review", severity: "critical" },
      { state: "Verified", recommendation: "rollback", severity: "info" },
      { state: "Failed", recommendation: "rollback", severity: "warning" },
      { state: "RollbackPending", recommendation: "rollback", severity: "warning" },
      { state: "Reconciling", recommendation: "manual-review", severity: "critical" },
    ];
    for (const testCase of cases) {
      const fixtureState = testCase.state as Exclude<TransactionState, "Created">;
      const { tm } = await FIXTURES[fixtureState]();
      const findings = tm.scanForRecovery();
      expect(findings[0]?.recommendation, testCase.state).toBe(testCase.recommendation);
      expect(findings[0]?.severity, testCase.state).toBe(testCase.severity);
    }
  });

  it("list 支持按状态与文档过滤", async () => {
    const tm = newManager();
    const first = tm.begin({ plan: makePlan(), session: makeSession() });
    tm.begin({ plan: makePlan({ documentId: "doc-2" }), session: makeSession({ officeDocumentId: "doc-2" }) });
    expect(tm.list()).toHaveLength(2);
    expect(tm.list({ state: "Validated" })).toHaveLength(2);
    expect(tm.list({ documentId: "doc-2" })).toHaveLength(1);
    expect(tm.list({ state: "Committed" })).toHaveLength(0);
    expect(tm.get(first.txId).txId).toBe(first.txId);
  });

  it("查询不存在的事务抛 TransactionNotFoundError", async () => {
    const tm = newManager();
    expect(() => tm.get("missing")).toThrow(TransactionNotFoundError);
    expect(() => tm.beginStep("missing", { operationId: "op", observedVersion: "v" })).toThrow(TransactionNotFoundError);
  });
});