import { describe, expect, it, vi } from "vitest";
import {
  DEFAULT_BUDGET,
  type CapabilityMatrix,
  type DocumentNode,
  type DocumentSnapshot,
  type EditPlan,
  type OfficeDocumentSession,
  type Operation,
  type ToolSpec,
} from "@word-agent/protocol";
import { PolicyEngine, TransactionManager, type SnapshotStore } from "@word-agent/engine";
import type { AdapterRegistry, AnchorPort, NodeLookup, OfficeJsPort, WriteOutcome } from "../ports.js";
import { EditPipeline, extractTargetAnchorIds, hashPlan, setSpecLookup } from "./editPipeline.js";

/**
 * 这些测试验证的是"闭环是否真的闭合"，而不是各个组件各自正确：
 * 组件级测试已经覆盖了状态机与策略本身，这里要证明的是——
 * 当任何一环拒绝时，管线**真的停下来并回滚**，不会继续写后面的操作。
 */

const NOW = "2026-12-02T00:00:00.000Z";

function makeSession(overrides: Partial<OfficeDocumentSession> = {}): OfficeDocumentSession {
  return {
    sessionId: "s1",
    officeDocumentId: "d1",
    documentHash: "h1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    observedVersion: "v1",
    fullName: "C:/fixtures/test.docx",
    readOnly: false,
    lastValidatedAt: NOW,
    ...overrides,
  };
}

function makeNode(anchorId: string, text: string): DocumentNode {
  return {
    anchorId,
    type: "paragraph",
    parentId: null,
    text,
    // 哈希必须由文本推导：否则"外部改写了文本"在测试里根本不会改变哈希，
    // 测出来的"锚点漂移被拦下"就是假的。
    textHash: `hash:${anchorId}:${text}`,
    styleId: "Normal",
    outlineLevel: null,
    pageIndex: null,
    neighborBeforeHash: null,
    neighborAfterHash: null,
    formatSnapshot: {},
    version: 1,
    chapterPath: [],
  };
}

/** Edit 模式：授权绑定具体计划哈希。测试里默认用这个，因为它是更严格的路径。 */
function editAuth(plan: EditPlan): EditPlan["authorization"] {
  return { kind: "exact-plan", planHash: hashPlan(plan), approvedAt: NOW };
}

function makePlan(operations: Operation[], overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "plan-1",
    documentId: "d1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "test",
    constraints: [],
    operations,
    protectedRegions: [],
    preconditions: [],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: DEFAULT_BUDGET,
    status: "approved",
    planHash: "",
    createdAt: NOW,
    ...overrides,
  };
}

/** 生成一份已按 Edit 模式授权的计划（planHash 与授权哈希一致）。 */
function makeAuthorizedPlan(operations: Operation[], overrides: Partial<EditPlan> = {}): EditPlan {
  const base = makePlan(operations, overrides);
  return { ...base, authorization: editAuth(base) };
}

function op(id: string, tool: string, args: Record<string, unknown>): Operation {
  return {
    operationId: id,
    tool,
    arguments: args,
    description: tool,
    expectedEffects: [],
    mutating: true,
  };
}

function makeMatrix(): CapabilityMatrix {
  return {
    host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
    capabilities: {},
    probedAt: NOW,
    probeVersion: "test",
  };
}

function makeSpec(name: string, riskLevel: ToolSpec["riskLevel"] = "low"): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object" },
    requires: [],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel,
  };
}

function makeSnapshotStore(): SnapshotStore {
  return {
    put: vi.fn(async (input) => ({
      snapshotId: "snap-1",
      txId: input.txId,
      kind: input.kind,
      storagePath: "/tmp/snap",
      byteSize: input.data.byteLength,
      sha256: "0".repeat(64),
      encrypted: true,
      createdAt: NOW,
      expiresAt: NOW,
    })),
    get: vi.fn(async () => new Uint8Array()),
    delete: vi.fn(async () => undefined),
    list: vi.fn(async () => []),
  };
}

interface Harness {
  pipeline: EditPipeline;
  sessionRef: { current: OfficeDocumentSession };
  officejs: OfficeJsPort;
  transactions: TransactionManager;
  /** 用 getter 而不是快照值：测试要在执行后读取真实调用次数。 */
  resolverCalls: () => number;
}

function makeHarness(options: {
  nodes?: DocumentNode[];
  session?: OfficeDocumentSession;
  formatText?: OfficeJsPort["formatText"];
  resolveThrows?: Error;
} = {}): Harness {
  const nodes = options.nodes ?? [makeNode("p1", "第一段"), makeNode("p2", "第二段")];
  const sessionRef = { current: options.session ?? makeSession() };

  const index: NodeLookup = {
    getNode: (id) => nodes.find((n) => n.anchorId === id),
    query: () => nodes,
  };

  let resolverCalls = 0;
  const resolver: AnchorPort = {
    resolveOrThrow: (query, _snapshot: DocumentSnapshot) => {
      resolverCalls += 1;
      if (options.resolveThrows) throw options.resolveThrows;
      const node = nodes.find((n) => n.anchorId === query.anchorIdHint);
      if (!node) throw new Error("not found");
      // 真实的 AnchorResolver 会比对文本哈希：目标段落被改写过就解析不到。
      // fake 必须复现这一条，否则测出来的"外部修改被拦下"是假的。
      if (node.textHash !== query.targetTextHash) {
        throw new Error(`anchor drifted: 文本哈希已变化（${query.anchorIdHint}）`);
      }
      return node;
    },
  };

  const officejs = {
    formatText: options.formatText ?? vi.fn(async () => ({
      ok: true,
      data: { changedAnchorIds: ["p1"] },
      verification: { passed: true, level: "format" as const, checks: [], warnings: [], rollbackRecommended: false },
    })),
    formatParagraph: vi.fn(async () => ({ ok: true, data: { changedAnchorIds: [] } })),
    applyStyle: vi.fn(async () => ({ ok: true, data: { changedAnchorIds: [] } })),
    setSuperscript: vi.fn(async () => ({ ok: true, data: { changedAnchorIds: [] } })),
    replaceSelection: vi.fn(async () => ({ ok: true, data: { changedAnchorIds: [] } })),
    insertText: vi.fn(async () => ({ ok: true, data: { changedAnchorIds: [] } })),
    deleteRange: vi.fn(async () => ({ ok: true, data: { changedAnchorIds: [] } })),
  } as unknown as OfficeJsPort;

  const adapters: AdapterRegistry = { officejs };
  const transactions = new TransactionManager({ snapshots: makeSnapshotStore(), now: () => new Date(NOW) });

  const pipeline = new EditPipeline({
    policy: new PolicyEngine(),
    transactions,
    adapters,
    index,
    resolver,
    readSession: async () => sessionRef.current,
    now: () => new Date(NOW),
  });

  return { pipeline, sessionRef, officejs, transactions, resolverCalls: () => resolverCalls };
}

// 管线通过注入的查找函数拿到 ToolSpec（避免 tools ↔ engine 的循环依赖）。
setSpecLookup((name) => makeSpec(name));

describe("EditPipeline 正常路径", () => {
  it("单操作执行成功后提交事务", async () => {
    const h = makeHarness();
    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } })]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(true);
    expect(result.state).toBe("Committed");
    expect(result.traces[0]?.status).toBe("verified");
    expect(h.officejs.formatText).toHaveBeenCalledTimes(1);
  });

  it("多操作按顺序执行，且每次都重新解析锚点", async () => {
    const h = makeHarness();
    const plan = makeAuthorizedPlan([
      op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } }),
      op("o2", "format_text", { anchorIds: ["p2"], format: { italic: true } }),
    ]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(true);
    expect(h.officejs.formatText).toHaveBeenCalledTimes(2);
    // 每个操作都要重新解析，绝不复用旧索引。
    expect(h.resolverCalls()).toBe(2);
  });

  it("自身修改推进 expectedCurrentVersion，不触发文档已变化", async () => {
    const h = makeHarness();
    // 每次执行后版本前进一步，模拟真实 Word 修改。
    let version = 1;
    (h.officejs.formatText as unknown as ReturnType<typeof vi.fn>).mockImplementation(async () => {
      version += 1;
      h.sessionRef.current = { ...h.sessionRef.current, observedVersion: `v${version}` };
      return { ok: true, data: { changedAnchorIds: ["p1"] } };
    });

    const plan = makeAuthorizedPlan([
      op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } }),
      op("o2", "format_text", { anchorIds: ["p2"], format: { bold: true } }),
    ]);

    const result = await h.pipeline.execute(plan);
    expect(result.ok).toBe(true);
  });

  it("步骤之间目标段落被外部改写时，下一步锚点解析失败并回滚", async () => {
    // 版本号在操作成功后会被事务吸收（无法区分"我改的"与"用户改的"），
    // 真正的防线是锚点重解析：目标文本变了就解析不到，必须停止。
    const nodes = [makeNode("p1", "第一段"), makeNode("p2", "第二段")];
    const h = makeHarness({ nodes });

    (h.officejs.formatText as unknown as ReturnType<typeof vi.fn>).mockImplementation(async () => {
      // 用户在两段之间手动改写了第二段。
      nodes[1] = makeNode("p2", "用户改写后的第二段");
      return { ok: true, data: { changedAnchorIds: ["p1"] } };
    });

    const plan = makeAuthorizedPlan([
      op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } }),
      op("o2", "format_text", { anchorIds: ["p2"], format: { bold: true } }),
    ]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(result.state).toBe("rolled_back");
    // 第二个操作没有被执行。
    expect(h.officejs.formatText).toHaveBeenCalledTimes(1);
  });

  it("事务尚未写入前的版本变化被 beginStep 拦下", async () => {
    const h = makeHarness();
    // 计划批准后、执行前，用户改了文档。
    h.sessionRef.current = { ...h.sessionRef.current, observedVersion: "user-edited" };

    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } })]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(h.officejs.formatText).not.toHaveBeenCalled();
  });
});

describe("EditPipeline 失败关闭", () => {
  it("计划哈希不一致时直接拒绝，不打开事务", async () => {
    const h = makeHarness();
    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } })]);
    const result = await h.pipeline.execute({
      ...plan,
      authorization: { kind: "exact-plan", planHash: "stale-hash", approvedAt: NOW },
    });

    expect(result.ok).toBe(false);
    expect(result.planHashChanged).toBe(true);
    expect(h.officejs.formatText).not.toHaveBeenCalled();
  });

  it("只读文档被拒绝", async () => {
    const h = makeHarness({ session: makeSession({ readOnly: true }) });
    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } })]);
    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(h.officejs.formatText).not.toHaveBeenCalled();
  });

  it("锚点不唯一时停止写入并回滚", async () => {
    const { AmbiguousAnchorError } = await import("@word-agent/protocol");
    const ambiguous = new AmbiguousAnchorError("目标不唯一", {
      status: "ambiguous",
      candidates: [],
      reason: "三个候选分数接近",
    });
    const h = makeHarness({ resolveThrows: ambiguous });
    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } })]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("AmbiguousAnchor");
    expect(h.officejs.formatText).not.toHaveBeenCalled();
    expect(result.state).toBe("rolled_back");
  });

  it("锚点不存在时拒绝", async () => {
    const h = makeHarness();
    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["missing"], format: { bold: true } })]);
    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("AmbiguousAnchor");
  });

  it("适配器返回 UnknownResult 时进入 Unknown 且不回滚（需人工协调）", async () => {
    const h = makeHarness({
      formatText: vi.fn(async () => ({
        ok: false,
        error: { code: "UnknownResult" as const, message: "COM 超时", retryable: false, requiresReconcile: true },
      })),
    });
    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } })]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(result.state).toBe("Unknown");
    expect(result.error?.requiresReconcile).toBe(true);
  });

  it("验证失败时回滚，不提交", async () => {
    const h = makeHarness({
      formatText: vi.fn(async () => ({
        ok: true,
        data: { changedAnchorIds: ["p1"] },
        verification: {
          passed: false,
          level: "format" as const,
          checks: [{ name: "bold", expected: true, actual: false, passed: false }],
          warnings: [],
          rollbackRecommended: true,
        },
      })),
    });
    const plan = makeAuthorizedPlan([op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } })]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("VerificationFailed");
    expect(result.state).toBe("rolled_back");
  });

  it("未知工具不会静默跳过，而是明确失败", async () => {
    const h = makeHarness();
    const plan = makeAuthorizedPlan([op("o1", "not_a_real_tool", { anchorIds: ["p1"] })]);
    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("CapabilityMissing");
  });

  it("第二步失败时第一步的修改也进入回滚", async () => {
    let call = 0;
    const h = makeHarness({
      formatText: vi.fn(async () => {
        call += 1;
        if (call === 2) return { ok: false, error: { code: "AdapterFailure" as const, message: "boom", retryable: false } };
        return { ok: true, data: { changedAnchorIds: ["p1"] } };
      }),
    });
    const plan = makeAuthorizedPlan([
      op("o1", "format_text", { anchorIds: ["p1"], format: { bold: true } }),
      op("o2", "format_text", { anchorIds: ["p2"], format: { bold: true } }),
    ]);

    const result = await h.pipeline.execute(plan);

    expect(result.ok).toBe(false);
    expect(result.state).toBe("rolled_back");
    expect(h.transactions.list({ state: "RolledBack" }).length).toBe(1);
  });
});

describe("extractTargetAnchorIds", () => {
  it("收集 anchorIds 数组、单个 anchorId 与 range.anchorId", () => {
    expect(extractTargetAnchorIds(op("o", "t", { anchorIds: ["a", "b"] }))).toEqual(["a", "b"]);
    expect(extractTargetAnchorIds(op("o", "t", { anchorId: "c" }))).toEqual(["c"]);
    expect(extractTargetAnchorIds(op("o", "t", { range: { anchorId: "d" } }))).toEqual(["d"]);
  });

  it("去重", () => {
    expect(extractTargetAnchorIds(op("o", "t", { anchorIds: ["a", "a"], anchorId: "a" }))).toEqual(["a"]);
  });

  it("没有锚点时返回空数组（选区类操作）", () => {
    expect(extractTargetAnchorIds(op("o", "replace_selection", { text: "x" }))).toEqual([]);
  });
});