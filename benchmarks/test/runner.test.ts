import { describe, expect, it } from "vitest";
import {
  UNCHANGED,
  checkExpectations,
  classifyFailure,
  deepEqual,
  runCases,
} from "../src/runner.ts";
import type { CaseDefinition, CaseOutcome, RunContext, TargetAdapter, TargetAvailability } from "../src/types.ts";

function makeCase(overrides: Partial<CaseDefinition> = {}): CaseDefinition {
  return {
    id: "t-001",
    document: "fixtures/a.docx",
    mode: "Edit",
    task: "任务",
    preconditions: [],
    expect: {},
    postconditions: [],
    metrics: { maxLatencyMs: null, maxToolCalls: null, maxHumanInterventions: null },
    suite: "tool",
    requires: [],
    tags: [],
    ...overrides,
  };
}

/** 测试用假适配器；只在单元测试里使用，绝不用于生成 benchmark 报告。 */
function stubAdapter(
  availability: TargetAvailability,
  outcome: CaseOutcome | (() => Promise<CaseOutcome>),
): TargetAdapter & { calls: number } {
  const adapter = {
    name: "stub",
    calls: 0,
    async availability(): Promise<TargetAvailability> {
      return availability;
    },
    async run(_definition: CaseDefinition, _context: RunContext): Promise<CaseOutcome> {
      adapter.calls += 1;
      return typeof outcome === "function" ? outcome() : outcome;
    },
  };
  return adapter;
}

const passOutcome: CaseOutcome = { passed: true, observed: { a: 1 }, baseline: { a: 1 } };

describe("checkExpectations：没测到不能算通过", () => {
  /*
   * benchmark 最危险的失败形态是「没测到 = 通过」。
   *
   * 如果 observed 里根本没有某个键，actual 是 undefined；
   * 而 deepEqual(undefined, undefined) 为 true——用例就这样静默通过了，
   * 实际宿主根本没测这一项。
   */

  it("observed 缺少键时判失败，而不是当作 undefined 相等", () => {
    const checks = checkExpectations({ citation_count: 45 }, {}, {});
    expect(checks).toHaveLength(1);
    expect(checks[0].passed).toBe(false);
    expect(checks[0].detail).toContain("未被真正验证");
  });

  it("期望值本身是 undefined 也一样判失败（这是最容易漏的一种）", () => {
    const checks = checkExpectations({ some_field: undefined }, {}, {});
    expect(checks[0].passed).toBe(false);
  });

  it("observed 有值但不同 → 正常判失败", () => {
    const checks = checkExpectations({ citation_count: 45 }, { citation_count: 40 }, {});
    expect(checks[0].passed).toBe(false);
    expect(checks[0].detail).toBeUndefined();
  });

  it("observed 有值且相同 → 通过", () => {
    const checks = checkExpectations({ citation_count: 45 }, { citation_count: 45 }, {});
    expect(checks[0].passed).toBe(true);
  });

  it("unchanged / changed 仍走基线规则，不被缺键检查短路", () => {
    const unchanged = checkExpectations({ body_text_hash: "unchanged" }, { body_text_hash: "h" }, { body_text_hash: "h" });
    expect(unchanged[0].passed).toBe(true);
    const changed = checkExpectations({ page_count: "changed" }, { page_count: 31 }, { page_count: 30 });
    expect(changed[0].passed).toBe(true);
  });
});

describe("checkExpectations", () => {
  it("严格比较普通值", () => {
    const checks = checkExpectations({ a: 1, b: "x" }, { a: 1, b: "x" }, {});
    expect(checks.every((check) => check.passed)).toBe(true);
  });

  it("类型不同视为不通过（避免 \"42\" == 42 假通过）", () => {
    const checks = checkExpectations({ a: 42 }, { a: "42" }, {});
    expect(checks[0]?.passed).toBe(false);
  });

  it("unchanged 必须等于基线；基线缺失即不通过", () => {
    expect(checkExpectations({ h: UNCHANGED }, { h: "abc" }, { h: "abc" })[0]?.passed).toBe(true);
    expect(checkExpectations({ h: UNCHANGED }, { h: "abc" }, { h: "def" })[0]?.passed).toBe(false);
    const missing = checkExpectations({ h: UNCHANGED }, { h: "abc" }, {});
    expect(missing[0]?.passed).toBe(false);
    expect(missing[0]?.detail).toContain("缺少基线值");
  });

  it("支持 {min,max} 区间断言（页数这类无法写死的期望）", () => {
    const expectRange = { page_count: { min: 25, max: 45 } };
    expect(checkExpectations(expectRange, { page_count: 30 }, {})[0]?.passed).toBe(true);
    expect(checkExpectations(expectRange, { page_count: 25 }, {})[0]?.passed).toBe(true);
    expect(checkExpectations(expectRange, { page_count: 45 }, {})[0]?.passed).toBe(true);
    expect(checkExpectations(expectRange, { page_count: 24 }, {})[0]?.passed).toBe(false);
    expect(checkExpectations(expectRange, { page_count: 46 }, {})[0]?.passed).toBe(false);
    // 非数值实际值不能通过区间断言
    expect(checkExpectations(expectRange, { page_count: "30" }, {})[0]?.passed).toBe(false);
  });

  it("普通对象期望不会被误判成区间", () => {
    const checks = checkExpectations({ sizes: { min: 1, width: 2 } }, { sizes: { min: 1, width: 2 } }, {});
    expect(checks[0]?.passed).toBe(true);
  });

  it("changed 要求与基线不同", () => {
    expect(checkExpectations({ h: "changed" }, { h: "new" }, { h: "old" })[0]?.passed).toBe(true);
    expect(checkExpectations({ h: "changed" }, { h: "old" }, { h: "old" })[0]?.passed).toBe(false);
    expect(checkExpectations({ h: "changed" }, { h: "new" }, {})[0]?.passed).toBe(false);
  });
});

describe("deepEqual", () => {
  it("支持嵌套对象与数组", () => {
    expect(deepEqual({ a: [1, { b: 2 }] }, { a: [1, { b: 2 }] })).toBe(true);
    expect(deepEqual({ a: [1, { b: 2 }] }, { a: [1, { b: 3 }] })).toBe(false);
    expect(deepEqual([1, 2], [2, 1])).toBe(false);
    expect(deepEqual(null, undefined)).toBe(false);
  });
});

describe("runCases：目标不可用", () => {
  it("no-word-host 必须 skipped，而不是 passed", async () => {
    const adapter = stubAdapter({ available: false, code: "no-word-host", reason: "未配置 Word 宿主" }, passOutcome);
    const summary = await runCases(adapter, [makeCase()]);
    expect(summary.targetAvailable).toBe(false);
    expect(summary.results).toHaveLength(1);
    expect(summary.results[0]?.status).toBe("skipped");
    expect(summary.results[0]?.skipCode).toBe("no-word-host");
    expect(summary.results[0]?.failureCategory).toBe("no-word-host");
    // 关键断言：适配器根本没被调用，更没有"通过"
    expect(adapter.calls).toBe(0);
    expect(summary.results.some((result) => result.status === "passed")).toBe(false);
  });

  it("能力缺失时同样不伪造通过", async () => {
    const adapter = stubAdapter({ available: false, code: "capability-missing", reason: "缺少 COM" }, passOutcome);
    const summary = await runCases(adapter, [makeCase(), makeCase({ id: "t-002" })]);
    expect(summary.results.map((result) => result.status)).toEqual(["skipped", "skipped"]);
    expect(summary.results.every((result) => result.skipCode === "capability-missing")).toBe(true);
  });
});

describe("runCases：目标可用", () => {
  it("全部期望满足时标记 passed", async () => {
    const adapter = stubAdapter({ available: true }, { passed: true, observed: { n: 45 }, baseline: { n: 45 } });
    const summary = await runCases(adapter, [makeCase({ expect: { n: 45 } })]);
    expect(summary.results[0]?.status).toBe("passed");
    expect(summary.results[0]?.failureCategory).toBe("none");
  });

  it("期望不符时标记 failed 并归类为 expectation-mismatch", async () => {
    const adapter = stubAdapter({ available: true }, { passed: true, observed: { n: 44 }, baseline: {} });
    const summary = await runCases(adapter, [makeCase({ expect: { n: 45 } })]);
    expect(summary.results[0]?.status).toBe("failed");
    expect(summary.results[0]?.failureCategory).toBe("expectation-mismatch");
  });

  it("适配器声明失败时即便期望满足也算 failed", async () => {
    const adapter = stubAdapter({ available: true }, {
      passed: false,
      observed: { n: 45 },
      baseline: {},
      errorCode: "AdapterFailure",
      errorMessage: "写入被拒绝",
    });
    const summary = await runCases(adapter, [makeCase({ expect: { n: 45 } })]);
    expect(summary.results[0]?.status).toBe("failed");
    expect(summary.results[0]?.failureCategory).toBe("adapter-error");
  });

  it("适配器抛异常归类为 error", async () => {
    const adapter = stubAdapter({ available: true }, async () => {
      throw Object.assign(new Error("boom"), { code: "AdapterError" });
    });
    const summary = await runCases(adapter, [makeCase()]);
    expect(summary.results[0]?.status).toBe("error");
    expect(summary.results[0]?.errorMessage).toBe("boom");
  });

  it("超过 max_latency_ms 时标记 latency-budget", async () => {
    const adapter = stubAdapter({ available: true }, async () => {
      await new Promise((resolve) => setTimeout(resolve, 30));
      return { passed: true, observed: {}, baseline: {} };
    });
    const summary = await runCases(adapter, [makeCase({ metrics: { maxLatencyMs: 5, maxToolCalls: null, maxHumanInterventions: null } })]);
    expect(summary.results[0]?.status).toBe("failed");
    expect(summary.results[0]?.failureCategory).toBe("latency-budget");
  });

  it("超过 max_tool_calls 时标记 tool-budget", async () => {
    const adapter = stubAdapter({ available: true }, { passed: true, observed: {}, baseline: {}, toolCalls: 30 });
    const summary = await runCases(adapter, [
      makeCase({ metrics: { maxLatencyMs: null, maxToolCalls: 10, maxHumanInterventions: null } }),
    ]);
    expect(summary.results[0]?.failureCategory).toBe("tool-budget");
  });

  it("用例超时被标记为 timeout，不会挂死", async () => {
    const adapter = stubAdapter({ available: true }, async () => {
      await new Promise((resolve) => setTimeout(resolve, 5_000));
      return { passed: true, observed: {}, baseline: {} };
    });
    const summary = await runCases(adapter, [makeCase()], { timeoutMs: 50 });
    expect(summary.results[0]?.status).toBe("timeout");
    expect(summary.results[0]?.failureCategory).toBe("timeout");
  }, 10_000);
});

describe("classifyFailure", () => {
  it("CapabilityMissing 优先归类为能力缺失", () => {
    expect(
      classifyFailure(makeCase(), { passed: false, observed: {}, baseline: {}, errorCode: "CapabilityMissing" }, []),
    ).toBe("capability-missing");
  });
});
