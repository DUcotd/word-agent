import { describe, expect, it, vi } from "vitest";
import {
  DEFAULT_BUDGET,
  toolErr,
  type EditPlan,
  type OfficeDocumentSession,
  type ScopeAuthorization,
  type SnapshotRef,
  type ToolResult,
  type ToolSpec,
} from "@word-agent/protocol";
import {
  checkDocumentIdentity,
  describeTargets,
  executePlan,
  recoveryNoteOf,
  rollbackStepsForFailure,
  type PlanExecutionRuntime,
  type SnapshotCaptureResult,
  type UndoOutcome,
} from "./planExecutor.js";
import { approvePlan, buildEditPlan, hashPlan } from "../plan/planBuilder.js";

/**
 * 执行内核的四道闸门与失败恢复。
 *
 * 这里的测试重点不是"能不能执行"，而是"**该不该**执行"以及"失败后文档处于什么状态"：
 * 每一道闸门失效的后果都是"改错地方"，而且读回校验还会通过。
 *
 * M2 之后 Office.js 动作通过 runtime 端口注入：本文件用可控的假 runtime
 * 验证策略、确认、快照、撤销、试运行等全部行为；真实 toolExecutor/Word 的
 * 集成行为由 addin 的薄包装测试覆盖（见 M2-KERNEL-API.md）。
 */

function plan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "plan_1",
    documentId: "d1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "测试",
    constraints: [],
    operations: [],
    protectedRegions: [],
    protectedRegionsKnown: true,
    preconditions: [],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: DEFAULT_BUDGET,
    status: "proposed",
    planHash: "",
    createdAt: "2026-12-02T00:00:00.000Z",
    ...overrides,
  };
}

function tool(name: string, riskLevel: ToolSpec["riskLevel"] = "medium", sideEffect: ToolSpec["sideEffect"] = "write"): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object" },
    requires: [],
    sideEffect,
    supportsDryRun: true,
    riskLevel,
  };
}

const FORMAT = tool("format_text", "medium");
const STYLE = tool("apply_style", "medium");
const INSERT = tool("insert_text", "low");
const DELETE = tool("delete_range", "high");
const READ = tool("read_doc", "low", "read");
const ALL_SPECS = new Map<string, ToolSpec>([
  [FORMAT.name, FORMAT],
  [STYLE.name, STYLE],
  [INSERT.name, INSERT],
  [DELETE.name, DELETE],
  [READ.name, READ],
]);

interface TrackerStub {
  refresh: ReturnType<typeof vi.fn>;
  current: OfficeDocumentSession;
}

function tracker(observedVersion: string, readOnly = false): TrackerStub {
  return {
    refresh: vi.fn(async () => ({ session: {}, changed: false, previousVersion: observedVersion })),
    current: {
      sessionId: "s1",
      officeDocumentId: "d1",
      documentHash: observedVersion,
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      observedVersion,
      readOnly,
      fullName: "C:/t.docx",
      lastValidatedAt: "2026-12-02T00:00:00.000Z",
    },
  };
}

interface TestCtx {
  sessionTracker: TrackerStub | null;
  host: { readOnly: boolean; fullName?: string | null };
  scope?: ScopeAuthorization | null;
  signal?: AbortSignal;
  persistSnapshots?: boolean;
  snapshot?: { baseUrl: string; token: string } | null;
}

function ctx(stub: TrackerStub | null, overrides: Partial<TestCtx> = {}): TestCtx {
  return {
    sessionTracker: stub,
    host: { readOnly: false, fullName: "C:/t.docx" },
    ...overrides,
  };
}

interface RuntimeOptions {
  specs?: Map<string, ToolSpec>;
  execute?: (toolName: string, args: Record<string, unknown>, context: TestCtx, spec: ToolSpec | undefined) => Promise<ToolResult>;
  undo?: (times: number) => Promise<UndoOutcome>;
  captureSnapshot?: (context: TestCtx, input: { txId: string; signal?: AbortSignal }) => Promise<SnapshotCaptureResult>;
}

function makeRuntime(options: RuntimeOptions = {}) {
  const executeCalls: Array<{ tool: string; args: Record<string, unknown>; ctx: TestCtx; spec: ToolSpec | undefined }> = [];
  const undoCalls: number[] = [];
  const snapshotCalls: Array<{ ctx: TestCtx; input: { txId: string; signal?: AbortSignal } }> = [];
  const specs = options.specs ?? ALL_SPECS;
  const runtime: PlanExecutionRuntime<TestCtx> = {
    getToolSpec: (name) => specs.get(name),
    async executeTool(toolName, args, context, spec) {
      executeCalls.push({ tool: toolName, args, ctx: context, spec });
      if (options.execute) return options.execute(toolName, args, context, spec);
      return { ok: true, data: { applied: 1 } };
    },
    async undo(times) {
      undoCalls.push(times);
      if (options.undo) return options.undo(times);
      return { ok: true, times, requested: times, truncated: false };
    },
  };
  if (options.captureSnapshot) runtime.captureSnapshot = options.captureSnapshot;
  return { runtime, executeCalls, undoCalls, snapshotCalls };
}

const SNAPSHOT_REF: SnapshotRef = {
  snapshotId: "snap_12345678",
  txId: "plan_1",
  kind: "ooxml-fragment",
  storagePath: "/tmp/snap.enc",
  byteSize: 10,
  sha256: "abc",
  createdAt: "2026-12-02T00:00:00.000Z",
  expiresAt: "2026-12-03T00:00:00.000Z",
};

describe("失败回滚必须算上「这一步已经写入的部分」", () => {
  /*
   * 一个批量工具先改了几段、随后有一段校验失败时，前面那几段已经在文档里了。
   * 汇总层之前把这一批的写入明细整包丢掉，执行器据此一步都不回滚——
   * 文档停在半改状态，而失败消息说的是"已回到执行前状态"。
   */
  it("回滚步数 = 已成功操作的步数 + 失败这一步确认写入的步数", () => {
    const results = [
      { operationId: "o1", tool: "format_text", ok: true, durationMs: 1, undoSteps: 12 },
      { operationId: "o2", tool: "apply_style", ok: true, durationMs: 1, undoSteps: 3 },
    ];
    // 失败的那一步写了 6 处才校验失败：这 6 步也在文档里，必须一起退。
    expect(rollbackStepsForFailure(results, 6)).toBe(21);
  });

  it("失败这一步一步都没写成时不额外退（不能多退用户自己的编辑）", () => {
    const results = [{ operationId: "o1", tool: "format_text", ok: true, durationMs: 1, undoSteps: 2 }];
    expect(rollbackStepsForFailure(results, 0)).toBe(2);
    expect(rollbackStepsForFailure(results, Number.NaN)).toBe(2);
    expect(rollbackStepsForFailure(results, -5)).toBe(2);
  });
});

describe("高风险操作必须单独确认", () => {
  /*
   * PolicyEngine 把 delete_range 判成"允许但需要单独确认"，
   * 而执行器之前**完全忽略**了这个标记：用户批准整份计划 = 删除直接执行。
   * "高风险需单独确认"于是只是策略层的一句注释。
   */
  function deletePlan(): EditPlan {
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "删一段",
      calls: [{ id: "c1", name: "delete_range", arguments: '{"range":{"startParagraph":2}}' }],
      specs: new Map([["delete_range", DELETE]]),
    });
    return approvePlan({ ...built, protectedRegionsKnown: true });
  }

  it("未确认时一个字节都不写，并列出待确认的操作与目标", async () => {
    const { runtime, executeCalls, undoCalls } = makeRuntime();
    const built = deletePlan();
    const result = await executePlan(built, ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(0);
    expect(result.requiresConfirmation).toHaveLength(1);
    expect(result.requiresConfirmation?.[0]?.tool).toBe("delete_range");
    // 目标必须是**展开后的完整范围**，用户才能核对到底删哪儿。
    expect(result.requiresConfirmation?.[0]?.targets).toEqual(["p_2"]);
    expect(result.message).toContain("单独确认");
    expect(executeCalls).toHaveLength(0);
    expect(undoCalls).toHaveLength(0);
  });

  it("确认后继续执行（不是永久拒绝）", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const built = deletePlan();
    const result = await executePlan(built, ctx(tracker("v1")), runtime, {
      confirmedOperationIds: [built.operations[0]!.operationId],
    });
    expect(result.requiresConfirmation).toBeUndefined();
    expect(result.message).not.toContain("单独确认");
    expect(result.ok).toBe(true);
    expect(executeCalls.map((call) => call.tool)).toEqual(["delete_range"]);
  });

  it("确认的 ID 与待确认操作不匹配时仍然拒绝（只认精确 operationId）", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const built = deletePlan();
    const result = await executePlan(built, ctx(tracker("v1")), runtime, { confirmedOperationIds: ["other-op"] });
    expect(result.ok).toBe(false);
    expect(result.requiresConfirmation).toHaveLength(1);
    expect(executeCalls).toHaveLength(0);
  });

  it("describeTargets 把连续下标压成区间（否则一屏锚点无法核对）", () => {
    expect(describeTargets([])).toBe("未指定目标");
    expect(describeTargets(["p_1"])).toBe("p_1");
    expect(describeTargets(["p_5", "p_6", "p_7"])).toBe("p_5–p_7");
    expect(describeTargets(["p_1", "p_2", "p_9"])).toBe("p_1–p_2、p_9");
  });

  it("describeTargets 遇到非段落锚点时退化为前 5 个并用省略号", () => {
    expect(describeTargets(["t_1", "p_1"])).toBe("t_1、p_1");
    expect(describeTargets(["t_1", "t_2", "t_3", "t_4", "t_5", "t_6"])).toBe("t_1、t_2、t_3、t_4、t_5…");
  });
});

describe("executePlan 的前置闸门", () => {
  it("未获批准的计划被拒绝", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const result = await executePlan(plan(), ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("未获批准");
    expect(executeCalls).toHaveLength(0);
  });

  it("批准后计划被改动，授权失效", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const approved = approvePlan(plan());
    const tampered = { ...approved, intent: "偷偷改过" };
    const result = await executePlan(tampered, ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("未获批准");
    expect(executeCalls).toHaveLength(0);
  });

  it("文档在计划生成后变化 → 拒绝执行（这是最关键的一道）", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const stub = tracker("v2");
    const result = await executePlan(approved, ctx(stub), runtime);

    expect(result.ok).toBe(false);
    expect(result.message).toContain("发生了变化");
    // 必须真的去读了当前状态，而不是拿旧值比旧值。
    expect(stub.refresh).toHaveBeenCalled();
    expect(executeCalls).toHaveLength(0);
  });

  it("文档版本一致时通过版本闸门", async () => {
    const { runtime } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(tracker("v1")), runtime);
    // 空计划没有操作，但闸门全部通过。
    expect(result.ok).toBe(true);
    expect(result.total).toBe(0);
  });

  it("保护区未知且有写操作 → 拒绝执行（不能拿空数组当「没有保护区」）", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const approved = approvePlan(
      plan({
        protectedRegionsKnown: false,
        operations: [
          {
            operationId: "o1",
            tool: "format_text",
            arguments: { anchorIds: ["p_1"], format: { bold: true } },
            description: "加粗",
            expectedEffects: [],
            mutating: true,
          },
        ],
      }),
    );
    const result = await executePlan(approved, ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(0);
    expect(result.message).toContain("无法确认受保护区域");
    expect(executeCalls).toHaveLength(0);
  });

  it("保护区未知但计划没有写操作 → 照常通过（只读计划没有风险）", async () => {
    const { runtime } = makeRuntime();
    const approved = approvePlan(plan({ protectedRegionsKnown: false }));
    const result = await executePlan(approved, ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(true);
    expect(result.total).toBe(0);
  });

  it("读回时发现文档变成只读 → 拒绝（host.readOnly 是打开时的快照，会过期）", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(tracker("v1", true)), runtime);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("只读");
    expect(executeCalls).toHaveLength(0);
  });

  it("refresh 抛错时中止，不在未知状态上写入", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const stub = tracker("v1");
    stub.refresh.mockRejectedValueOnce(new Error("Word 无响应"));
    const result = await executePlan(approved, ctx(stub), runtime);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("无法读取文档当前状态");
    expect(result.message).toContain("Word 无响应");
    expect(executeCalls).toHaveLength(0);
  });

  it("宿主只读时直接拒绝（不进入版本校验）", async () => {
    const { runtime } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const stub = tracker("v1");
    const context = { ...ctx(stub), host: { readOnly: true } };
    const result = await executePlan(approved, context, runtime);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("只读");
    expect(stub.refresh).not.toHaveBeenCalled();
  });

  it("没有 sessionTracker 时拒绝执行（拿不到状态 ≠ 状态没问题）", async () => {
    const { runtime } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(null), runtime);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("会话尚未就绪");
  });

  it("计划针对另一份文档时拒绝，且报错点明是「换了文档」而不是「版本变了」", async () => {
    const { runtime } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1", documentId: "C:/另一份.docx" }));
    const result = await executePlan(approved, ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(false);
    // 区分这两种情况很重要：用户可能只是切换了文档，而不是并发编辑。
    expect(result.message).toContain("另一份文档");
    expect(result.message).not.toContain("发生了变化");
  });

  it("checkDocumentIdentity 单独使用时区分换文档 / 只读 / 版本变化", () => {
    const approved = plan({ documentId: "C:/a.docx", expectedCurrentVersion: "v1" });
    const base: OfficeDocumentSession = { ...tracker("v1").current, officeDocumentId: "C:/a.docx" };
    expect(checkDocumentIdentity(approved, base)).toBeNull();
    expect(checkDocumentIdentity(approved, { ...base, officeDocumentId: "C:/b.docx" })).toContain("另一份文档");
    expect(checkDocumentIdentity(approved, { ...base, readOnly: true })).toContain("只读");
    expect(checkDocumentIdentity(approved, { ...base, observedVersion: "v2" })).toContain("发生了变化");
  });
});

describe("逐条执行、失败回滚与取消", () => {
  it("中途失败时回滚已应用的修改（不能把文档留在半改状态）", async () => {
    const { runtime, executeCalls, undoCalls } = makeRuntime();
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "两个操作，第二个失败",
      calls: [
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
        { id: "c2", name: "no_such_tool", arguments: "{}" },
      ],
      specs: new Map([["format_text", FORMAT]]),
    });
    const approved = approvePlan(built);
    const result = await executePlan(approved, ctx(tracker("v1")), runtime);

    expect(result.ok).toBe(false);
    // 第一个操作真的成功了（否则测的就不是"中途失败"这条路径）。
    expect(result.applied).toBe(1);
    expect(executeCalls.map((call) => call.tool)).toEqual(["format_text"]);
    // 未知工具在逐条执行时给出 CapabilityMissing，并回滚已成功的第一步。
    expect(result.results[1]?.error?.code).toBe("CapabilityMissing");
    expect(undoCalls).toEqual([1]);
    expect(result.message).toContain("已回滚 1 处修改");
    expect(result.snapshotId ?? null).toBeNull();
  });

  it("失败的操作已经写入一部分时，把它确认写入的步数计入回滚", async () => {
    const { runtime, undoCalls } = makeRuntime({
      execute: async (name) => {
        if (name === "format_text") return { ok: true, data: { applied: 2 } };
        return {
          ...toolErr("AdapterFailure", "3/3 处操作失败：第 3 段校验不通过"),
          data: { undoSteps: 3, partial: true, writeUncertain: false },
        };
      },
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "部分写入失败",
      calls: [
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0","p_1"],"format":{"bold":true}}' },
        { id: "c2", name: "apply_style", arguments: '{"anchorIds":["p_2","p_3","p_4"],"styleId":"Heading1"}' },
      ],
      specs: new Map<string, ToolSpec>([["format_text", FORMAT], ["apply_style", STYLE]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(false);
    // 已成功 1 个操作 + 失败这一步确认写入 1 处 → applied 计入 2。
    expect(result.applied).toBe(2);
    expect(result.results[1]).toMatchObject({ ok: false, undoSteps: 3, partial: true });
    expect(result.results[1]?.changedTargets).toEqual(["p_2", "p_3", "p_4"]);
    expect(result.message).toContain("这一步已经写入了 3 处，已计入回滚");
    expect(result.message).toContain("文档已回到执行前状态");
    /*
     * 迁移前既有的记账口径：失败结果自身带 undoSteps=3 会被 sumUndoSteps 计入，
     * 再叠加 partialSteps=3 → 共 8 步（成功 2 + 失败确认 3 + 失败结果已计入 3）。
     * 见 M2-KERNEL-API.md「遗留」；本次保持行为等价，未改口径。
     */
    expect(undoCalls).toEqual([8]);
  });

  it("写入结果未知（writeUncertain）时不猜撤销步数，只提示核对文档", async () => {
    const { runtime, executeCalls, undoCalls } = makeRuntime({
      execute: async () => ({
        ...toolErr("UnknownResult", "写入后读回不一致"),
        data: { undoSteps: 0, writeUncertain: true },
      }),
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "追加测试文字",
      calls: [{ id: "append", name: "insert_text", arguments: JSON.stringify({ text: "结论", position: "end" }) }],
      specs: new Map([["insert_text", INSERT]]),
      protectedRegionsKnown: true,
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime);
    expect(result).toMatchObject({ ok: false, applied: 1, undoSteps: 0 });
    expect(result.results[0]?.error?.code).toBe("UnknownResult");
    expect(result.results[0]?.writeUncertain).toBe(true);
    expect(result.message).toContain("核对");
    expect(executeCalls).toHaveLength(1);
    // 不确定是否写入时绝不能按估算步数去退（可能退掉用户自己的编辑）。
    expect(undoCalls).toEqual([]);
  });

  it("取消也要回滚：第一步成功后中止，退回已应用的修改，不再执行后续操作", async () => {
    const controller = new AbortController();
    const { runtime, executeCalls, undoCalls } = makeRuntime({
      execute: async (name) => {
        if (name === "format_text") controller.abort();
        return { ok: true, data: { applied: 1 } };
      },
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "取消回滚",
      calls: [
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
        { id: "c2", name: "apply_style", arguments: '{"anchorIds":["p_1"],"styleId":"Heading1"}' },
      ],
      specs: new Map<string, ToolSpec>([["format_text", FORMAT], ["apply_style", STYLE]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1"), { signal: controller.signal }), runtime);
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(1);
    expect(result.message).toContain("执行被取消");
    expect(result.message).toContain("已回滚 1 处修改");
    expect(executeCalls.map((call) => call.tool)).toEqual(["format_text"]);
    expect(undoCalls).toEqual([1]);
  });

  it("读取类操作在计划里被跳过：不调用执行端口、不占撤销步数", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "读加写",
      calls: [
        { id: "c1", name: "read_doc", arguments: "{}" },
        { id: "c2", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
      ],
      specs: new Map<string, ToolSpec>([["read_doc", READ], ["format_text", FORMAT]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(true);
    expect(result.total).toBe(2);
    expect(result.applied).toBe(1);
    expect(executeCalls.map((call) => call.tool)).toEqual(["format_text"]);
    expect(result.results[0]).toMatchObject({ tool: "read_doc", ok: true, undoSteps: 0 });
    expect(result.undoSteps).toBe(1);
  });

  it("warnings / verification / changeCounts 原样带出并计入撤销步数", async () => {
    const verification = {
      passed: false,
      level: "content" as const,
      checks: [{ name: "readback", expected: "x", actual: "y", passed: false }],
      warnings: ["上标未生效"],
      rollbackRecommended: true,
    };
    const { runtime } = makeRuntime({
      execute: async (): Promise<ToolResult> => ({
        ok: true,
        data: { applied: 2, changedCount: 2, alreadyCount: 1 },
        warnings: ["上标未设置"],
        verification,
      }),
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "带出元信息",
      calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_1","p_2"],"format":{"superscript":true}}' }],
      specs: new Map([["format_text", FORMAT]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(true);
    expect(result.results[0]).toMatchObject({
      warnings: ["上标未设置"],
      verification,
      changeCounts: { changed: 2, already: 1 },
      undoSteps: 2,
      changedTargets: ["p_1", "p_2"],
    });
    expect(result.undoSteps).toBe(2);
    expect(result.message).toBe("已执行 1 个操作（共 2 次写入）并读回验证。");
  });

  it("未知工具在策略阶段跳过、在逐条执行阶段报 CapabilityMissing 并回滚", async () => {
    const { runtime, executeCalls, undoCalls } = makeRuntime();
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "先成功后未知",
      calls: [
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
        { id: "c2", name: "no_such_tool", arguments: "{}" },
      ],
      specs: new Map([["format_text", FORMAT]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(false);
    expect(result.stoppedAt).toBe("op_1_no_such_tool");
    expect(result.stoppedAt).toBe(built.operations[1]!.operationId);
    expect(result.results[1]?.error).toEqual({ code: "CapabilityMissing", message: "未知工具 no_such_tool" });
    expect(executeCalls.map((call) => call.tool)).toEqual(["format_text"]);
    expect(undoCalls).toEqual([1]);
  });
});

describe("试运行与参数注入", () => {
  it("试运行不写文档、不拍快照、不产生撤销步数，并强制注入 dryRun:true", async () => {
    const { runtime, executeCalls, undoCalls, snapshotCalls } = makeRuntime();
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "试运行一个格式操作",
      calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' }],
      specs: new Map([["format_text", FORMAT]]),
    });
    const context = ctx(tracker("v1"), { snapshot: { baseUrl: "http://127.0.0.1:5178", token: "t" } });
    const result = await executePlan(approvePlan(built), context, runtime, { dryRun: true });

    expect(result.ok).toBe(true);
    expect(result.message).toContain("试运行");
    expect(executeCalls).toHaveLength(1);
    expect(executeCalls[0]?.args).toEqual({ anchorIds: ["p_0"], format: { bold: true }, dryRun: true });
    // 没写入就不该有撤销步，也不该拍快照或回滚。
    expect(result.undoSteps).toBe(0);
    expect(result.results[0]?.undoSteps).toBe(0);
    expect(undoCalls).toEqual([]);
    expect(snapshotCalls).toHaveLength(0);
  });

  it("计划参数里混入的 dryRun 一律剔除，只有显式 options.dryRun 才注入", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "带 dryRun 的旧计划",
      calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true},"dryRun":true}' }],
      specs: new Map([["format_text", FORMAT]]),
    });
    const approved = approvePlan(built);
    // toOperation 已剔除；再手工塞回模拟旧计划/手写计划。
    const manual: EditPlan = {
      ...approved,
      operations: approved.operations.map((op) => ({ ...op, arguments: { ...op.arguments, dryRun: true } })),
    };
    // 手工改动计划内容后必须同步 planHash，否则策略层会先按「旧授权失效」拒绝。
    manual.planHash = hashPlan(manual);
    const result = await executePlan(approvePlan(manual), ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(true);
    expect(executeCalls).toHaveLength(1);
    expect(executeCalls[0]?.args).toEqual({ anchorIds: ["p_0"], format: { bold: true } });
    expect(executeCalls[0]?.args).not.toHaveProperty("dryRun");
    expect(result.message).toContain("已执行");
  });

  it("试运行时文档版本变了仍然拒绝（预览也必须在一致的文档上做）", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(tracker("v2")), runtime, { dryRun: true });
    expect(result.ok).toBe(false);
    expect(result.message).toContain("发生了变化");
    expect(executeCalls).toHaveLength(0);
  });
});

describe("执行前快照：启用条件与失败原因保持现状", () => {
  it("有写操作、未关闭持久化且 ctx.snapshot 存在时采集一次快照，并把 signal/txId 交给端口", async () => {
    const controller = new AbortController();
    const { runtime, executeCalls, undoCalls, snapshotCalls } = makeRuntime({
      execute: async (name) => {
        if (name === "format_text") return { ok: true, data: { applied: 1 } };
        return { ...toolErr("UnknownResult", "读回不一致"), data: { undoSteps: 0, writeUncertain: true } };
      },
      captureSnapshot: async (context, input) => {
        snapshotCalls.push({ ctx: context, input });
        return { ref: SNAPSHOT_REF, error: null };
      },
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "快照成功",
      calls: [
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
        { id: "c2", name: "apply_style", arguments: '{"anchorIds":["p_1"],"styleId":"Heading1"}' },
      ],
      specs: new Map<string, ToolSpec>([["format_text", FORMAT], ["apply_style", STYLE]]),
    });
    const context = ctx(tracker("v1"), {
      snapshot: { baseUrl: "http://127.0.0.1:5178", token: "t" },
      signal: controller.signal,
    });
    const result = await executePlan(approvePlan(built), context, runtime);
    expect(snapshotCalls).toHaveLength(1);
    expect(snapshotCalls[0]?.input).toEqual({ txId: built.planId, signal: controller.signal });
    expect(snapshotCalls[0]?.ctx.snapshot).toEqual({ baseUrl: "http://127.0.0.1:5178", token: "t" });
    expect(result.ok).toBe(false);
    // 快照引用写入结果，失败消息里给出恢复向导提示。
    expect(result.snapshotId).toBe(SNAPSHOT_REF.snapshotId);
    expect(result.message).toContain("已保存执行前快照 snap_123…");
    expect(executeCalls).toHaveLength(2);
    expect(undoCalls).toEqual([]);
  });

  it("快照采集失败不阻断执行，但失败原因进入恢复提示", async () => {
    const { runtime, undoCalls } = makeRuntime({
      captureSnapshot: async () => ({ ref: null, error: "写入快照失败：HTTP 500" }),
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "快照失败",
      calls: [
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
        { id: "c2", name: "no_such_tool", arguments: "{}" },
      ],
      specs: new Map([["format_text", FORMAT]]),
    });
    const context = ctx(tracker("v1"), { snapshot: { baseUrl: "http://127.0.0.1:5178", token: "t" } });
    const result = await executePlan(approvePlan(built), context, runtime);
    expect(result.ok).toBe(false);
    expect(result.snapshotId).toBeNull();
    expect(undoCalls).toEqual([1]);
    expect(result.message).toContain("本次没有可用快照（写入快照失败：HTTP 500）");
    expect(result.message).toContain("Word 撤销栈");
  });

  it("关闭「持久化快照」时真的不采集（隐私开关必须生效），并说明原因", async () => {
    const { runtime, executeCalls, snapshotCalls } = makeRuntime({
      specs: new Map(),
      captureSnapshot: async (context, input) => {
        snapshotCalls.push({ ctx: context, input });
        return { ref: SNAPSHOT_REF };
      },
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "一个会失败的操作",
      calls: [{ id: "c1", name: "no_such_tool", arguments: "{}" }],
      specs: new Map(),
    });
    const approved = approvePlan(built);
    const context = ctx(tracker("v1"), {
      snapshot: { baseUrl: "http://127.0.0.1:5178", token: "t" },
      persistSnapshots: false,
    });
    const result = await executePlan(approved, context, runtime);
    expect(result.ok).toBe(false);
    expect(snapshotCalls).toHaveLength(0);
    expect(result.message).toContain("持久化快照");
    expect(result.message).toContain("本次没有可用快照（你在设置里关闭了「持久化快照」）");
    expect(result.snapshotId ?? null).toBeNull();
    expect(executeCalls).toHaveLength(0);
  });

  it("没有 ctx.snapshot 时不调用 captureSnapshot", async () => {
    const { runtime, snapshotCalls } = makeRuntime({
      captureSnapshot: async (context, input) => {
        snapshotCalls.push({ ctx: context, input });
        return { ref: SNAPSHOT_REF };
      },
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "无快照配置",
      calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' }],
      specs: new Map([["format_text", FORMAT]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime);
    expect(result.ok).toBe(true);
    expect(snapshotCalls).toHaveLength(0);
  });

  it("给了 ctx.snapshot 但 runtime 未接 captureSnapshot 时按采集失败处理（不静默当作有快照）", async () => {
    const { runtime } = makeRuntime();
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "缺端口",
      calls: [
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
        { id: "c2", name: "no_such_tool", arguments: "{}" },
      ],
      specs: new Map([["format_text", FORMAT]]),
    });
    const context = ctx(tracker("v1"), { snapshot: { baseUrl: "http://127.0.0.1:5178", token: "t" } });
    const result = await executePlan(approvePlan(built), context, runtime);
    expect(result.ok).toBe(false);
    expect(result.snapshotId).toBeNull();
    expect(result.message).toContain("快照采集未接入执行运行时");
  });

  it("recoveryNoteOf 的三种恢复说明保持原文", () => {
    expect(recoveryNoteOf(SNAPSHOT_REF, null)).toContain("已保存执行前快照 snap_123…");
    expect(recoveryNoteOf(null, "HTTP 500")).toBe(
      "本次没有可用快照（HTTP 500），只能用 Word 撤销栈回退；关掉 Word 后撤销栈会清空。",
    );
    expect(recoveryNoteOf(null, null)).toBe("只能用 Word 撤销栈回退。");
  });
});

describe("beforeWrite 钩子", () => {
  it("有写操作时在首次执行前调用 beforeWrite（顺序正确）", async () => {
    const order: string[] = [];
    const { runtime } = makeRuntime({
      execute: async () => {
        order.push("execute");
        return { ok: true, data: { applied: 1 } };
      },
    });
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "beforeWrite 顺序",
      calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' }],
      specs: new Map([["format_text", FORMAT]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime, {
      beforeWrite: async () => {
        order.push("before");
      },
    });
    expect(result.ok).toBe(true);
    expect(order).toEqual(["before", "execute"]);
  });

  it("beforeWrite 抛错时整体拒绝、不执行任何操作", async () => {
    const { runtime, executeCalls } = makeRuntime();
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "beforeWrite 失败",
      calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' }],
      specs: new Map([["format_text", FORMAT]]),
    });
    const result = await executePlan(approvePlan(built), ctx(tracker("v1")), runtime, {
      beforeWrite: async () => {
        throw new Error("预览已过期，请重新生成");
      },
    });
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(0);
    expect(result.message).toBe("预览已过期，请重新生成");
    expect(executeCalls).toHaveLength(0);
  });
});
