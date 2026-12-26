import { describe, expect, it, vi } from "vitest";
import { DEFAULT_BUDGET } from "@word-agent/protocol";
import type { EditPlan, OfficeDocumentSession, ToolResult, ToolSpec } from "@word-agent/protocol";
import { executePlan, type PlanExecutionRuntime } from "./planExecutor.js";
import { approvePlan, hashPlan } from "../plan/planBuilder.js";
import { describeImpact, structuralConflictOf } from "../plan/planImpact.js";

/**
 * 删除段落会移动后面所有段落的下标。
 *
 * 计划里的 anchorId 是 p_<paragraphIndex> —— 段落**下标**。
 * 执行 delete_range 之后，它后面所有段落的下标都前移了，
 * 而计划里剩下的操作仍然指向**计划生成时**的锚点快照。
 *
 * 后果：用户批准的计划写着「删第 5 段、加粗第 20 段」，
 * 执行后第 5 段确实删了，而「第 20 段」已经是原来的第 21 段。
 *
 * 读回校验也救不了：它看的是自己刚写进去的内容，所以还会"通过"。
 */

function plan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "p1",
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

function op(tool: string, mutating = true) {
  return {
    operationId: "op_" + tool + "_" + Math.random().toString(36).slice(2, 6),
    tool,
    arguments: {} as Record<string, unknown>,
    description: tool,
    expectedEffects: [],
    mutating,
  };
}

/** 手搓的计划也必须让 planHash 与规范化内容一致，否则策略层会按旧授权拒绝。 */
function approvedPlan(overrides: Partial<EditPlan> = {}): EditPlan {
  const base = plan(overrides);
  return approvePlan({ ...base, planHash: hashPlan(base) });
}

const SESSION: OfficeDocumentSession = {
  sessionId: "s1",
  officeDocumentId: "d1",
  documentHash: "h1",
  baseVersion: "v1",
  expectedCurrentVersion: "v1",
  observedVersion: "v1",
  fullName: null,
  readOnly: false,
  lastValidatedAt: "2026-12-02T00:00:00.000Z",
};

const TRACKER = {
  refresh: vi.fn(async () => ({ session: {}, changed: false, previousVersion: "v1" })),
  current: SESSION,
};

const CTX = { sessionTracker: TRACKER, host: { readOnly: false, fullName: null } };

function toolSpec(name: string, riskLevel: ToolSpec["riskLevel"] = "medium"): ToolSpec {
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

const SPECS = new Map<string, ToolSpec>([
  ["delete_range", toolSpec("delete_range", "high")],
  ["insert_text", toolSpec("insert_text")],
  ["format_text", toolSpec("format_text")],
  ["apply_style", toolSpec("apply_style")],
]);

function makeRuntime(executed: string[] = []) {
  const runtime: PlanExecutionRuntime<typeof CTX> = {
    getToolSpec: (name) => SPECS.get(name),
    async executeTool(name): Promise<ToolResult> {
      executed.push(name);
      return { ok: true, data: { applied: 1 } };
    },
    async undo(times) {
      return { ok: true, times, requested: times, truncated: false };
    },
  };
  return { runtime, executed };
}

describe("删除与其他修改不能混在同一份计划", () => {
  it("删除 + 其他写操作 → 执行层拒绝（在读取文档状态之前就拦下）", async () => {
    TRACKER.refresh.mockClear();
    const { runtime, executed } = makeRuntime();
    const approved = approvedPlan({ operations: [op("delete_range"), op("format_text")] });
    const result = await executePlan(approved, CTX, runtime);
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(0);
    expect(result.message).toContain("下标前移");
    expect(executed).toEqual([]);
    // 纯计划属性的冲突不需要碰文档。
    expect(TRACKER.refresh).not.toHaveBeenCalled();
  });

  it("只有删除 → 不因结构性冲突拦截（高风险单独确认闸门照常生效）", async () => {
    const { runtime } = makeRuntime();
    const approved = approvedPlan({ operations: [op("delete_range")] });
    const result = await executePlan(approved, CTX, runtime);
    expect(result.message).not.toContain("下标前移");
    expect(result.requiresConfirmation).toHaveLength(1);
    expect(result.requiresConfirmation?.[0]?.tool).toBe("delete_range");
  });

  it("多个非删除写操作 → 不受此限制，正常执行", async () => {
    const { runtime, executed } = makeRuntime();
    const approved = approvedPlan({ operations: [op("format_text"), op("apply_style")] });
    const result = await executePlan(approved, CTX, runtime);
    expect(result.ok).toBe(true);
    expect(executed).toEqual(["format_text", "apply_style"]);
    expect(result.message).not.toContain("下标前移");
  });

  it("计划卡片在执行前就说明这个冲突（而不是等用户点批准才失败）", () => {
    const operations = [op("delete_range"), op("format_text")];
    expect(structuralConflictOf(operations)).toBe(true);
    expect(describeImpact(operations)).toContain("不会被执行");
  });

  it("没有冲突时不制造噪音", () => {
    expect(structuralConflictOf([op("format_text")])).toBe(false);
    expect(describeImpact([op("format_text")])).not.toContain("不会被执行");
  });

  it("插入含换行的文本也会移动下标 → 同样拦截", async () => {
    /*
     * 只拦 delete_range 是不够的：insert_text 插入「第一段\n第二段」
     * 会让文档多出一段，后面所有段落的下标都后移。
     */
    const { runtime, executed } = makeRuntime();
    const insert = op("insert_text");
    insert.arguments = { text: "第一段\n第二段", position: "after", anchorId: "p_3" };
    const approved = approvedPlan({ operations: [insert, op("format_text")] });
    const result = await executePlan(approved, CTX, runtime);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("下标前移");
    expect(executed).toEqual([]);
  });

  it("插入不含换行的文本 → 不拦截（不改变段落数），正常执行", async () => {
    const { runtime, executed } = makeRuntime();
    const insert = op("insert_text");
    insert.arguments = { text: "一句话", position: "after", anchorId: "p_3" };
    const approved = approvedPlan({ operations: [insert, op("format_text")] });
    const result = await executePlan(approved, CTX, runtime);
    expect(result.message).not.toContain("下标前移");
    expect(result.ok).toBe(true);
    expect(executed).toEqual(["insert_text", "format_text"]);
  });

  it("replace_selection 含换行同样拦截", () => {
    const replace = op("replace_selection");
    replace.arguments = { text: "甲\r\n乙" };
    expect(structuralConflictOf([replace, op("format_text")])).toBe(true);
  });

  it("单独插入含换行的文本 → 不拦截（没有其他操作依赖下标）", () => {
    const insert = op("insert_text");
    insert.arguments = { text: "甲\n乙", position: "end" };
    expect(structuralConflictOf([insert])).toBe(false);
  });
});
