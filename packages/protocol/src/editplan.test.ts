import { describe, expect, it } from "vitest";
import {
  canonicalPlanPayload,
  canonicalize,
  stableStringify,
  DEFAULT_BUDGET,
  type EditPlan,
} from "../src/editplan.js";

/**
 * planHash 的语义边界是这个模块最容易被改坏的地方：
 * 它既要让"任何影响执行结果的改动"使旧授权失效，
 * 又不能因为状态流转或授权时间戳变化而让已批准的计划突然失效。
 */

function makePlan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "plan-1",
    documentId: "doc-1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "把正文引用设为上标",
    constraints: ["参考文献区不变"],
    operations: [
      {
        operationId: "op-1",
        tool: "set_superscript",
        arguments: { anchorId: "p1", superscript: true },
        description: "上标",
        expectedEffects: ["p1 变为上标"],
        mutating: true,
      },
    ],
    protectedRegions: [{ type: "references", reason: "参考文献不得修改" }],
    protectedRegionsKnown: true,
    preconditions: [{ kind: "text-hash", target: "p1", expected: "abc", description: "p1 未变" }],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: DEFAULT_BUDGET,
    status: "draft",
    planHash: "",
    createdAt: "2026-12-02T00:00:00.000Z",
    ...overrides,
  };
}

describe("canonicalize / stableStringify", () => {
  it("键顺序不影响结果", () => {
    expect(stableStringify({ b: 1, a: 2 })).toBe(stableStringify({ a: 2, b: 1 }));
  });

  it("递归处理嵌套对象与数组", () => {
    const a = { x: [{ b: 1, a: 2 }] };
    const b = { x: [{ a: 2, b: 1 }] };
    expect(stableStringify(a)).toBe(stableStringify(b));
  });

  it("数组顺序有意义，不做排序", () => {
    expect(stableStringify([1, 2])).not.toBe(stableStringify([2, 1]));
  });

  it("保留 null 与原始类型", () => {
    expect(canonicalize(null)).toBeNull();
    expect(canonicalize("s")).toBe("s");
    expect(canonicalize(3)).toBe(3);
  });
});

describe("canonicalPlanPayload", () => {
  it("相同语义的计划得到相同哈希载荷", () => {
    expect(canonicalPlanPayload(makePlan())).toBe(canonicalPlanPayload(makePlan()));
  });

  it("状态流转不影响哈希（否则批准后执行会失效）", () => {
    const draft = makePlan({ status: "draft" });
    const approved = makePlan({ status: "approved", approvedAt: "2026-12-02T01:00:00.000Z" });
    expect(canonicalPlanPayload(draft)).toBe(canonicalPlanPayload(approved));
  });

  it("授权对象本身不影响哈希", () => {
    const withAuth = makePlan({
      authorization: { kind: "exact-plan", planHash: "x", approvedAt: "2026-12-02T01:00:00.000Z" },
    });
    expect(canonicalPlanPayload(makePlan())).toBe(canonicalPlanPayload(withAuth));
  });

  it("操作参数变化会改变哈希（必须重新授权）", () => {
    const changed = makePlan();
    changed.operations[0]!.arguments = { anchorId: "p2", superscript: true };
    expect(canonicalPlanPayload(changed)).not.toBe(canonicalPlanPayload(makePlan()));
  });

  it("新增操作会改变哈希", () => {
    const changed = makePlan();
    changed.operations = [
      ...changed.operations,
      { operationId: "op-2", tool: "format_text", arguments: {}, description: "", expectedEffects: [], mutating: true },
    ];
    expect(canonicalPlanPayload(changed)).not.toBe(canonicalPlanPayload(makePlan()));
  });

  it("保护区域变化会改变哈希", () => {
    const changed = makePlan({ protectedRegions: [{ type: "toc", reason: "目录" }] });
    expect(canonicalPlanPayload(changed)).not.toBe(canonicalPlanPayload(makePlan()));
  });

  it("前置条件变化会改变哈希", () => {
    const changed = makePlan({
      preconditions: [{ kind: "text-hash", target: "p1", expected: "different", description: "" }],
    });
    expect(canonicalPlanPayload(changed)).not.toBe(canonicalPlanPayload(makePlan()));
  });

  it("约束顺序无关，但内容有关", () => {
    const a = makePlan({ constraints: ["x", "y"] });
    const b = makePlan({ constraints: ["y", "x"] });
    const c = makePlan({ constraints: ["x", "z"] });
    expect(canonicalPlanPayload(a)).toBe(canonicalPlanPayload(b));
    expect(canonicalPlanPayload(a)).not.toBe(canonicalPlanPayload(c));
  });

  it("预算变化会改变哈希（预算决定能做什么）", () => {
    const changed = makePlan({ budget: { ...DEFAULT_BUDGET, maxOperations: 1 } as never });
    expect(canonicalPlanPayload(changed)).not.toBe(canonicalPlanPayload(makePlan()));
  });

  it("风险等级变化会改变哈希", () => {
    expect(canonicalPlanPayload(makePlan({ riskLevel: "high" }))).not.toBe(canonicalPlanPayload(makePlan()));
  });
});
