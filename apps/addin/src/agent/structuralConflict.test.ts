import { describe, expect, it } from "vitest";
import { DEFAULT_BUDGET } from "@word-agent/protocol";
import type { EditPlan } from "@word-agent/protocol";
import { executePlan } from "./planExecutor.js";
import { approvePlan } from "./planBuilder.js";
import { describeImpact, structuralConflictOf } from "../ui/planImpact.js";

/**
 * 删除段落会移动后面所有段落的下标。
 *
 * 计划里的 anchorId 是 `p_<paragraphIndex>` —— 段落**下标**。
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
    operationId: `op_${tool}`,
    tool,
    arguments: {},
    description: tool,
    expectedEffects: [],
    mutating,
  };
}

const TRACKER = {
  refresh: async () => ({ session: {}, changed: false, previousVersion: "v1" }),
  current: {
    sessionId: "s1",
    officeDocumentId: "d1",
    documentHash: "h1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    observedVersion: "v1",
    fullName: null,
    readOnly: false,
    lastValidatedAt: "2026-12-02T00:00:00.000Z",
  },
} as never;

/*
 * host 必须给：结构性检查已经提到读文档之前，但「只有删除」那条会继续往下走，
 * 走到 2) 只读文档检查时就要读 host.readOnly。
 */
const CTX = { sessionTracker: TRACKER, host: { readOnly: false, fullName: null } } as never;

describe("删除与其他修改不能混在同一份计划", () => {
  it("删除 + 其他写操作 → 执行层拒绝", async () => {
    const approved = approvePlan(plan({ operations: [op("delete_range"), op("format_text")] }));
    const result = await executePlan(approved, CTX);
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(0);
    expect(result.message).toContain("下标前移");
  });

  it("只有删除 → 允许（单独执行是安全的）", async () => {
    const approved = approvePlan(plan({ operations: [op("delete_range")] }));
    const result = await executePlan(approved, CTX);
    // 会因为缺 index 之类的原因失败，但**不是**被结构性冲突拦住。
    expect(result.message).not.toContain("下标前移");
  });

  it("多个非删除写操作 → 不受此限制", async () => {
    const approved = approvePlan(plan({ operations: [op("format_text"), op("apply_style")] }));
    const result = await executePlan(approved, CTX);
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
    const insert = op("insert_text");
    insert.arguments = { text: "第一段\n第二段", position: "after", anchorId: "p_3" };
    const approved = approvePlan(plan({ operations: [insert, op("format_text")] }));
    const result = await executePlan(approved, CTX);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("下标前移");
  });

  it("插入不含换行的文本 → 不拦截（不改变段落数）", async () => {
    const insert = op("insert_text");
    insert.arguments = { text: "一句话", position: "after", anchorId: "p_3" };
    const approved = approvePlan(plan({ operations: [insert, op("format_text")] }));
    const result = await executePlan(approved, CTX);
    expect(result.message).not.toContain("下标前移");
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