import { describe, expect, it } from "vitest";
import {
  canTransition,
  TRANSACTION_TRANSITIONS,
  type TransactionState,
} from "../src/transaction.js";
import { isHighRiskTool, HIGH_RISK_TOOLS } from "../src/policy.js";
import { mergeVerifications, verificationPassed } from "../src/verification.js";
import { toolOk, toolErr } from "../src/tool.js";
import { resolveDegradedMode, type ProviderCapability } from "../src/capability.js";

describe("事务状态机（protocol 侧）", () => {
  const allStates = Object.keys(TRANSACTION_TRANSITIONS) as TransactionState[];

  it("每个状态都有迁移表项", () => {
    expect(allStates.length).toBeGreaterThanOrEqual(12);
  });

  it("终结状态没有出边", () => {
    for (const terminal of ["Committed", "RolledBack"] as TransactionState[]) {
      expect(TRANSACTION_TRANSITIONS[terminal]).toEqual([]);
    }
  });

  it("Executing 可以进入 Unknown 与 PartiallyApplied", () => {
    expect(canTransition("Executing", "Unknown")).toBe(true);
    expect(canTransition("Executing", "PartiallyApplied")).toBe(true);
  });

  it("Unknown 只能进入 Reconciling，不能直接重试", () => {
    expect(canTransition("Unknown", "Reconciling")).toBe(true);
    expect(canTransition("Unknown", "Executing")).toBe(false);
    expect(canTransition("Unknown", "Committed")).toBe(false);
  });

  it("不能从 Created 直接跳到 Executing", () => {
    expect(canTransition("Created", "Executing")).toBe(false);
  });

  it("不能从 Committed 回退", () => {
    for (const target of allStates) {
      expect(canTransition("Committed", target)).toBe(false);
    }
  });

  it("迁移表里的目标状态都是已知状态", () => {
    for (const from of allStates) {
      for (const to of TRANSACTION_TRANSITIONS[from]) {
        expect(allStates).toContain(to);
      }
    }
  });
});

describe("高风险工具", () => {
  it("删除被标记为高风险", () => {
    // 只断言真实存在的工具。之前这里还断言 replace_all / modify_references，
    // 而这两个工具**从未被实现**——清单里挂着六个幻影名字，
    // 让"有七条保护"看起来成立，实际只有一条生效。
    expect(isHighRiskTool("delete_range")).toBe(true);
  });

  it("不在清单里的工具名一律不是高风险（不能靠名字猜）", () => {
    expect(isHighRiskTool("replace_all")).toBe(false);
    expect(isHighRiskTool("modify_references")).toBe(false);
  });

  it("只读与普通格式工具不是高风险", () => {
    expect(isHighRiskTool("read_paragraphs")).toBe(false);
    expect(isHighRiskTool("format_text")).toBe(false);
  });

  it("高风险清单不重复", () => {
    expect(new Set(HIGH_RISK_TOOLS).size).toBe(HIGH_RISK_TOOLS.length);
  });
});

describe("验证结果合并", () => {
  it("全部通过时合并结果通过", () => {
    const a = verificationPassed("content", [{ name: "hash", expected: 1, actual: 1, passed: true }]);
    const b = verificationPassed("structure", [{ name: "count", expected: 2, actual: 2, passed: true }]);
    const merged = mergeVerifications([a, b]);
    expect(merged.passed).toBe(true);
    expect(merged.checks).toHaveLength(2);
  });

  it("任一层失败则整体失败", () => {
    const ok = verificationPassed("content", [{ name: "hash", expected: 1, actual: 1, passed: true }]);
    const bad = verificationPassed("ooxml", [{ name: "ns", expected: true, actual: false, passed: false }]);
    expect(mergeVerifications([ok, bad]).passed).toBe(false);
  });

  it("任一结果建议回滚则整体建议回滚", () => {
    const ok = verificationPassed("content", []);
    const bad = { ...verificationPassed("layout", []), rollbackRecommended: true };
    expect(mergeVerifications([ok, bad]).rollbackRecommended).toBe(true);
  });

  it("空列表视为通过（没有检查可失败）", () => {
    expect(mergeVerifications([]).passed).toBe(true);
  });

  it("警告被聚合", () => {
    const a = verificationPassed("content", [], ["w1"]);
    const b = verificationPassed("format", [], ["w2"]);
    expect(mergeVerifications([a, b]).warnings).toEqual(["w1", "w2"]);
  });
});

describe("ToolResult 构造", () => {
  it("toolOk 默认可序列化", () => {
    const r = toolOk({ value: 1 });
    expect(r.ok).toBe(true);
    expect(JSON.parse(JSON.stringify(r))).toEqual({ ok: true, data: { value: 1 } });
  });

  it("toolErr 默认不可重试（失败关闭）", () => {
    const r = toolErr("CapabilityMissing", "没有 COM");
    expect(r.ok).toBe(false);
    expect(r.error?.retryable).toBe(false);
    expect(r.error?.code).toBe("CapabilityMissing");
  });

  it("toolErr 可以显式标记需要协调", () => {
    const r = toolErr("UnknownResult", "超时", { requiresReconcile: true });
    expect(r.error?.requiresReconcile).toBe(true);
  });
});

describe("Provider 降级判定", () => {
  const base: ProviderCapability = {
    providerId: "p",
    model: "m",
    streaming: true,
    functionCalling: true,
    parallelToolCalls: false,
    structuredOutput: true,
    visionInput: false,
    contextWindow: 128000,
    maxOutputTokens: 4096,
    reasoningParams: {},
    strictToolSchema: true,
    verifiedAt: "2026-12-02T00:00:00.000Z",
    source: "declared",
  };

  it("没有 Function Calling 只能问答", () => {
    expect(resolveDegradedMode({ ...base, functionCalling: false })).toBe("ask-only");
  });

  it("没有严格工具 schema 降级为建议模式", () => {
    expect(resolveDegradedMode({ ...base, strictToolSchema: false })).toBe("suggest-and-apply");
  });

  it("能力齐全时是完整 Agent", () => {
    expect(resolveDegradedMode(base)).toBe("full-agent");
  });
});
