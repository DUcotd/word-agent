import { describe, expect, it } from "vitest";
import { DEFAULT_BUDGET, type ToolSpec } from "@word-agent/protocol";
import {
  approvePlan,
  buildEditPlan,
  createScopeAuthorization,
  deriveRiskLevel,
  hashPlan,
  isExecutableCall,
  parseToolArguments,
  planHasHighRisk,
  summarizePlan,
  toOperation,
} from "./planBuilder.js";

/**
 * 计划构建器的关键不变量：
 * 1. 授权绝不由代码自动生成——只有 approvePlan 才写 authorization；
 * 2. planHash 覆盖所有影响执行结果的字段，但不含 status/authorization；
 * 3. 参数不合法或工具未知的调用不会进计划（否则用户批准的是注定失败的方案）。
 */

function spec(
  name: string,
  risk: "low" | "medium" | "high" = "low",
  required: string[] = [],
  sideEffect: ToolSpec["sideEffect"] = "write",
): ToolSpec {
  return {
    name,
    version: "1.0.0",
    description: `${name} 描述`,
    inputSchema: { type: "object", required },
    requires: [],
    sideEffect,
    supportsDryRun: true,
    riskLevel: risk,
  };
}

const SPECS = new Map<string, ToolSpec>([
  ["format_text", spec("format_text", "medium", ["anchorIds", "format"])],
  ["delete_range", spec("delete_range", "high", ["range"])],
  // 只读工具必须是 sideEffect=read，否则 mutating 判定会把它当成写操作——
  // 这正是这条测试存在的意义。
  ["get_document_info", spec("get_document_info", "low", [], "read")],
]);

const IDENTITY = { documentId: "d1", baseVersion: "v1", expectedCurrentVersion: "v1" };

describe("parseToolArguments", () => {
  it("解析合法 JSON", () => {
    expect(parseToolArguments('{"a":1}')).toEqual({ a: 1 });
  });

  it("空串返回空对象", () => {
    expect(parseToolArguments("")).toEqual({});
    expect(parseToolArguments("   ")).toEqual({});
  });

  it("非法 JSON 返回空对象而不是抛错（模型偶尔会输出坏 JSON）", () => {
    expect(parseToolArguments("{not json")).toEqual({});
  });

  it("数组不是合法参数对象", () => {
    expect(parseToolArguments("[1,2]")).toEqual({});
  });
});

describe("isExecutableCall", () => {
  it("必填参数齐全时通过", () => {
    const result = isExecutableCall(
      { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_1"],"format":{"bold":true}}' },
      SPECS,
    );
    expect(result.ok).toBe(true);
  });

  it("缺必填参数时拒绝并说明缺什么", () => {
    const result = isExecutableCall({ id: "c1", name: "format_text", arguments: '{"format":{"bold":true}}' }, SPECS);
    expect(result.ok).toBe(false);
    expect(result.reason).toContain("anchorIds");
  });

  it("未知工具时拒绝", () => {
    const result = isExecutableCall({ id: "c1", name: "not_a_tool", arguments: "{}" }, SPECS);
    expect(result.ok).toBe(false);
    expect(result.reason).toContain("未知工具");
  });

  it("参数是坏 JSON 时拒绝", () => {
    const result = isExecutableCall({ id: "c1", name: "format_text", arguments: "{broken" }, SPECS);
    expect(result.ok).toBe(false);
  });
});

describe("deriveRiskLevel", () => {
  it("取所有调用中最高的风险", () => {
    const calls = [
      { id: "1", name: "get_document_info", arguments: "{}" },
      { id: "2", name: "format_text", arguments: "{}" },
    ];
    expect(deriveRiskLevel(calls, SPECS)).toBe("medium");
  });

  it("高风险工具名直接抬到 high", () => {
    const calls = [{ id: "1", name: "delete_range", arguments: "{}" }];
    expect(deriveRiskLevel(calls, SPECS)).toBe("high");
  });

  it("没有调用时是 low", () => {
    expect(deriveRiskLevel([], SPECS)).toBe("low");
  });
});

describe("toOperation", () => {
  it("写工具标记 mutating=true", () => {
    const op = toOperation({ id: "c1", name: "format_text", arguments: '{"a":1}' }, SPECS.get("format_text"), 0);
    expect(op.mutating).toBe(true);
    expect(op.arguments).toEqual({ a: 1 });
    expect(op.operationId).toContain("format_text");
  });

  it("剔除模型误带的 dryRun，避免批准执行变成静默试运行", () => {
    const op = toOperation(
      { id: "c1", name: "format_text", arguments: '{"a":1,"dryRun":true}' },
      SPECS.get("format_text"),
      0,
    );
    expect(op.arguments).toEqual({ a: 1 });
  });
});

describe("buildEditPlan", () => {
  const calls = [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_1"],"format":{"bold":true}}' }];

  it("生成的计划没有授权（授权只能来自用户）", () => {
    const plan = buildEditPlan({ ...IDENTITY, intent: "加粗", calls, specs: SPECS });
    expect(plan.authorization).toBeNull();
    expect(plan.status).toBe("proposed");
  });

  it("planHash 非空且稳定", () => {
    const a = buildEditPlan({ ...IDENTITY, intent: "加粗", calls, specs: SPECS });
    const b = buildEditPlan({ ...IDENTITY, intent: "加粗", calls, specs: SPECS });
    expect(a.planHash.length).toBeGreaterThan(0);
    expect(a.planHash).toBe(b.planHash);
  });

  it("意图变化会改变 planHash", () => {
    const a = buildEditPlan({ ...IDENTITY, intent: "加粗", calls, specs: SPECS });
    const b = buildEditPlan({ ...IDENTITY, intent: "斜体", calls, specs: SPECS });
    expect(a.planHash).not.toBe(b.planHash);
  });

  it("默认预算来自 DEFAULT_BUDGET", () => {
    const plan = buildEditPlan({ ...IDENTITY, intent: "x", calls, specs: SPECS });
    expect(plan.budget).toEqual(DEFAULT_BUDGET);
  });

  it("包含版本前置条件", () => {
    const plan = buildEditPlan({ ...IDENTITY, intent: "x", calls, specs: SPECS });
    expect(plan.preconditions.some((c) => c.kind === "version")).toBe(true);
  });
});

describe("approvePlan", () => {
  it("写入 exact-plan 授权并记录哈希", () => {
    const plan = buildEditPlan({ ...IDENTITY, intent: "加粗", calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_1"],"format":{"bold":true}}' }], specs: SPECS });
    const approved = approvePlan(plan, new Date("2026-12-02T00:00:00Z"));

    expect(approved.status).toBe("approved");
    expect(approved.authorization?.kind).toBe("exact-plan");
    expect(approved.authorization?.kind === "exact-plan" && approved.authorization.planHash).toBe(hashPlan(plan));
    expect(approved.approvedAt).toBe("2026-12-02T00:00:00.000Z");
  });

  it("批准不改变 planHash（否则批准即失效）", () => {
    const plan = buildEditPlan({ ...IDENTITY, intent: "加粗", calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_1"],"format":{"bold":true}}' }], specs: SPECS });
    expect(hashPlan(approvePlan(plan))).toBe(hashPlan(plan));
  });
});

describe("createScopeAuthorization", () => {
  it("生成带过期时间的任务范围授权", () => {
    const scope = createScopeAuthorization({
      documentId: "d1",
      documentVersion: "v1",
      allowedTools: ["format_text"],
      now: new Date("2026-12-02T00:00:00Z"),
      ttlMinutes: 30,
    });
    expect(scope.kind).toBe("task-scope");
    expect(scope.expiresAt).toBe("2026-12-02T00:30:00.000Z");
    expect(scope.riskCeiling).toBe("medium");
  });

  it("风险上限默认不允许 high", () => {
    const scope = createScopeAuthorization({ documentId: "d1",
      documentVersion: "v1", allowedTools: [] });
    expect(scope.riskCeiling).toBe("medium");
  });
});

describe("planHasHighRisk / summarizePlan", () => {
  it("含删除操作时判定为高风险", () => {
    const plan = buildEditPlan({ ...IDENTITY, intent: "删", calls: [{ id: "c1", name: "delete_range", arguments: '{"range":{"startParagraph":0}}' }], specs: SPECS });
    expect(planHasHighRisk(plan)).toBe(true);
  });

  it("摘要区分读写", () => {
    const plan = buildEditPlan({
      ...IDENTITY,
      intent: "x",
      calls: [
        { id: "c1", name: "get_document_info", arguments: "{}" },
        { id: "c2", name: "format_text", arguments: '{"anchorIds":["p_1"],"format":{}}' },
      ],
      specs: SPECS,
    });
    const summary = summarizePlan(plan);
    expect(summary).toContain("修改");
    expect(summary).toContain("读取");
  });
});
