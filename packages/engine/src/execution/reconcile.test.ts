import { describe, expect, it } from "vitest";
import {
  toolErr,
  type EditPlan,
  type OfficeDocumentSession,
  type ScopeAuthorization,
  type ToolResult,
  type ToolSpec,
} from "@word-agent/protocol";
import {
  executePlan,
  type PlanExecutionRuntime,
  type UndoOutcome,
} from "./planExecutor.js";
import { approvePlan, buildEditPlan } from "../plan/planBuilder.js";

/**
 * COM 结果未知 / 部分生效的引擎口径（M4 P0-4）。
 *
 * 工具层（Bridge）可能给出三种失败：
 * 1. 确认写了一部分（partial + undoSteps: applied + writeUncertain:false）
 *    → 与之前成功的步骤一起按确认数回滚一次；
 * 2. 结果未知（requiresReconcile，但没有确认写入的明细）
 *    → 不能猜撤销步数、不能自动回滚（撤销栈无法跳过未知的一步），只提示用户核对；
 * 3. 确定的失败（无 requiresReconcile，或明确 writeUncertain:false）
 *    → 不存在未知写入，照常回滚之前成功的步骤。
 *
 * 这里用假 runtime 直接验证引擎；addin 侧「真实 BridgeClient + executeTool +
 * executePlan」的接线证据见 apps/addin/src/agent/comBridgeRollback.test.ts。
 */

function tool(name: string, sideEffect: ToolSpec["sideEffect"] = "write"): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: name,
    inputSchema: { type: "object" },
    requires: [],
    sideEffect,
    supportsDryRun: true,
    riskLevel: "low",
  };
}

const FORMAT = tool("format_text");
const ALL_SPECS = new Map<string, ToolSpec>([[FORMAT.name, FORMAT]]);

function ctx(observedVersion = "v1"): {
  sessionTracker: { refresh: () => Promise<unknown>; current: OfficeDocumentSession };
  host: { readOnly: boolean };
  scope?: ScopeAuthorization | null;
} {
  return {
    sessionTracker: {
      refresh: async () => ({ changed: false }),
      current: {
        sessionId: "s1",
        officeDocumentId: "d1",
        documentHash: observedVersion,
        baseVersion: "v1",
        expectedCurrentVersion: "v1",
        observedVersion,
        readOnly: false,
        fullName: "C:/t.docx",
        lastValidatedAt: "2026-12-02T00:00:00.000Z",
      },
    },
    host: { readOnly: false },
  };
}

function twoFormatPlan(overrides: Partial<EditPlan> = {}): EditPlan {
  const built = buildEditPlan({
    documentId: "d1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "两步格式操作",
    calls: [
      { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
      { id: "c2", name: "format_text", arguments: '{"anchorIds":["p_1","p_2"],"format":{"bold":true}}' },
    ],
    specs: ALL_SPECS,
    protectedRegionsKnown: true,
  });
  return approvePlan({ ...built, ...overrides });
}

function makeRuntime(second: ToolResult) {
  let call = 0;
  const executeCalls: string[] = [];
  const undoCalls: number[] = [];
  const runtime: PlanExecutionRuntime<ReturnType<typeof ctx>> = {
    getToolSpec: (name) => ALL_SPECS.get(name),
    async executeTool(toolName, _args) {
      executeCalls.push(toolName);
      call += 1;
      if (call === 1) return { ok: true, data: { applied: 1 } };
      return second;
    },
    async undo(times): Promise<UndoOutcome> {
      undoCalls.push(times);
      return { ok: true, times, requested: times, truncated: false };
    },
  };
  return { runtime, executeCalls, undoCalls };
}

describe("requiresReconcile：结果未知时不猜撤销、不自动回滚", () => {
  it("requiresReconcile 且缺少 data → writeUncertain、undoSteps:0、错误保留 requiresReconcile/detail", async () => {
    const unknown: ToolResult = {
      ok: false,
      error: {
        code: "UnknownResult",
        message: "COM 排版结果未知（服务端 COM 调用超时）",
        retryable: false,
        requiresReconcile: true,
        detail: { code: "ComTimeout", bridgeDetail: { timeoutMs: 20000, pendingCount: 1 } },
      },
    };
    const { runtime, executeCalls, undoCalls } = makeRuntime(unknown);
    const result = await executePlan(twoFormatPlan(), ctx(), runtime);

    expect(result.ok).toBe(false);
    expect(executeCalls).toEqual(["format_text", "format_text"]);
    // 已成功 1 个操作 + 结果未知的这一步也算「可能改了」。
    expect(result.applied).toBe(2);
    // 计划级不给撤销步数：结果未知时 undoDocument 不能用估算值。
    expect(result.undoSteps).toBe(0);
    // 未知的一步在撤销栈顶端：跳过它去退第一步是不安全的，所以一次都不退。
    expect(undoCalls).toEqual([]);
    expect(result.results[1]).toMatchObject({
      ok: false,
      writeUncertain: true,
      partial: false,
      requiresReconcile: true,
      undoSteps: 0,
    });
    // error 原样带出：requiresReconcile 被提升到 OperationResult，detail 不丢。
    expect(result.results[1]?.error).toEqual(unknown.error);
    expect(result.results[1]?.error?.requiresReconcile).toBe(true);
    expect(result.results[1]?.error?.detail).toEqual({ code: "ComTimeout", bridgeDetail: { timeoutMs: 20000, pendingCount: 1 } });
    // 失败但可能写过：目标仍要列出来给用户核对。
    expect(result.results[1]?.changedTargets).toEqual(["p_1", "p_2"]);
    expect(result.message).toContain("核对");
    expect(result.message).toContain("未自动撤销");
    expect(result.message).toContain("此前已成功的 1 处");
    expect(result.message).not.toContain("文档已回到执行前状态");
  });

  it("requiresReconcile 但 data 没有任何「确认写入」证据时同样按未知处理（保守）", async () => {
    const second: ToolResult = {
      ...toolErr("Timeout", "本地服务没有在预期时间内返回", { requiresReconcile: true }),
      // 只有空对象：既没写 writeUncertain:false，也没有 partial/undoSteps 确认。
      data: {},
    };
    const { runtime, undoCalls } = makeRuntime(second);
    const result = await executePlan(twoFormatPlan(), ctx(), runtime);

    expect(result.ok).toBe(false);
    expect(undoCalls).toEqual([]);
    expect(result.undoSteps).toBe(0);
    expect(result.results[1]).toMatchObject({
      ok: false,
      writeUncertain: true,
      requiresReconcile: true,
      undoSteps: 0,
    });
    expect(result.message).toContain("核对");
  });
});

describe("已确认的部分写入：与成功步骤一起按确认数回滚一次", () => {
  it("partial + undoSteps:2 + writeUncertain:false → 回滚 1（前一步）+ 2（确认写入）= 3 步，且不重复计", async () => {
    const partial: ToolResult = {
      ...toolErr("AdapterFailure", "COM 排版未全部生效（已生效 2 处，被拒绝 1 处）", {
        requiresReconcile: true,
        detail: { code: "PartialFormat", applied: 2, rejected: [{ target: "p_3", reason: "越界" }] },
      }),
      data: { partial: true, undoSteps: 2, writeUncertain: false },
    };
    const { runtime, undoCalls } = makeRuntime(partial);
    const result = await executePlan(twoFormatPlan(), ctx(), runtime);

    expect(result.ok).toBe(false);
    // 1 个成功操作 + 1 个部分写入的失败操作。
    expect(result.applied).toBe(2);
    expect(result.results[1]).toMatchObject({
      ok: false,
      partial: true,
      writeUncertain: false,
      requiresReconcile: true,
      undoSteps: 2,
    });
    expect(result.results[1]?.error?.requiresReconcile).toBe(true);
    expect(result.results[1]?.error?.detail).toEqual({
      code: "PartialFormat",
      applied: 2,
      rejected: [{ target: "p_3", reason: "越界" }],
    });
    expect(result.results[1]?.changedTargets).toEqual(["p_1", "p_2"]);
    // 之前的双计 bug：失败结果自带的 undoSteps 既进 sumUndoSteps 又进 partialSteps。
    // 现在必须是 1 + 2 = 3，而不是 1 + 2 + 2 = 5。
    expect(undoCalls).toEqual([3]);
    expect(result.message).toContain("这一步已经写入了 2 处，已计入回滚");
    expect(result.message).toContain("文档已回到执行前状态");
  });

  it("requiresReconcile + 明确 writeUncertain:false / undoSteps:0（确认没写成）→ 不是未知，照常回滚已成功步骤", async () => {
    const second: ToolResult = {
      ...toolErr("AdapterFailure", "COM 排版未生效（已生效 0 处，被拒绝 1 处）", {
        detail: { code: "FormatRejected", applied: 0, rejected: [{ target: "document", reason: "文档为只读" }] },
      }),
      data: { partial: false, undoSteps: 0, writeUncertain: false },
    };
    const { runtime, undoCalls } = makeRuntime(second);
    const result = await executePlan(twoFormatPlan(), ctx(), runtime);

    expect(result.ok).toBe(false);
    expect(result.applied).toBe(1);
    expect(undoCalls).toEqual([1]);
    expect(result.results[1]).toMatchObject({
      ok: false,
      partial: false,
      writeUncertain: false,
      undoSteps: 0,
    });
    expect(result.results[1]?.requiresReconcile).toBeUndefined();
    expect(result.message).toContain("文档已回到执行前状态");
    expect(result.message).not.toContain("未自动撤销");
  });

  it("普通失败且没有 data（无 requiresReconcile）不当作结果未知：仍回滚已成功步骤", async () => {
    const { runtime, undoCalls } = makeRuntime(toolErr("AdapterFailure", "服务端拒绝：参数不合法"));
    const result = await executePlan(twoFormatPlan(), ctx(), runtime);

    expect(result.ok).toBe(false);
    expect(result.applied).toBe(1);
    expect(undoCalls).toEqual([1]);
    expect(result.results[1]?.writeUncertain).toBe(false);
    expect(result.results[1]?.requiresReconcile).toBeUndefined();
    expect(result.message).toContain("文档已回到执行前状态");
  });
});
