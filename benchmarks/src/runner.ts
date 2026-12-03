/**
 * 用例执行器。
 *
 * 核心原则（计划 8.6）：真实 Word 目标不可用时返回 skipped: "no-word-host"，
 * **绝不**把跳过算成通过——否则报告会给出"全部通过"的假象。
 */

import type {
  CaseDefinition,
  CaseOutcome,
  CaseResult,
  ExpectationCheck,
  FailureCategory,
  SkipCode,
  TargetAdapter,
} from "./types.ts";

/** "unchanged" 的判定哨兵：期望值写这个字符串时，必须与基线严格相等。 */
export const UNCHANGED = "unchanged";

export interface RunnerOptions {
  /** 单用例超时；超时归类为 timeout 而不是 error。 */
  timeoutMs?: number;
  /** fixture 根目录，用于解析 document 相对路径。 */
  baseDir?: string;
  /** 逐用例回调，CLI 用它输出进度。 */
  onCase?: (result: CaseResult) => void;
}

export interface RunSummary {
  results: CaseResult[];
  targetAvailable: boolean;
  targetSkipCode?: SkipCode;
  targetReason?: string;
}

/**
 * 逐条比对 expect 与实际观测。
 * 特殊规则：
 * - "unchanged" → 必须等于 baseline 中的同名字段，基线缺失视为不通过（无法证明未变）；
 * - "changed"   → 必须与 baseline 不同；
 * - { min, max } → 对数值做区间断言，用于"页数在 25~45 之间"这类无法写死的期望；
 * - 其余值按严格深比较，避免 "42" == 42 这种假通过。
 */
export function checkExpectations(
  expect: Record<string, unknown>,
  observed: Record<string, unknown>,
  baseline: Record<string, unknown>,
): ExpectationCheck[] {
  const checks: ExpectationCheck[] = [];
  for (const [key, expected] of Object.entries(expect)) {
    const actual = observed[key];
    /*
     * observed 里**没有这个键**，必须判失败。
     *
     * 为什么不能只靠 deepEqual：如果期望值恰好是 undefined 或空字符串，
     * 深比较会认为"两个 undefined 相等"——用例就这样静默通过了，
     * 而实际上宿主根本没测这一项。
     *
     * 这正是 benchmark 最危险的失败形态：**没测到 = 通过**。
     * "unchanged"/"changed" 两种规则本来就要读 baseline，不在此列。
     */
    if (actual === undefined && expected !== UNCHANGED && expected !== "changed") {
      checks.push({
        key,
        expected,
        actual,
        passed: false,
        detail: "宿主没有返回这个字段——该项未被真正验证",
      });
      continue;
    }
    if (expected === UNCHANGED) {
      const baselineValue = baseline[key];
      if (baselineValue === undefined) {
        checks.push({
          key,
          expected,
          actual,
          passed: false,
          detail: "缺少基线值，无法证明未变化",
        });
        continue;
      }
      checks.push({
        key,
        expected: baselineValue,
        actual,
        passed: deepEqual(baselineValue, actual),
        detail: "unchanged",
      });
      continue;
    }
    if (expected === "changed") {
      const baselineValue = baseline[key];
      checks.push({
        key,
        expected: "changed",
        actual,
        passed: baselineValue !== undefined && !deepEqual(baselineValue, actual),
        detail: "changed",
      });
      continue;
    }
    const range = asRange(expected);
    if (range) {
      const passed =
        typeof actual === "number" &&
        (range.min === null || actual >= range.min) &&
        (range.max === null || actual <= range.max);
      checks.push({
        key,
        expected,
        actual,
        passed,
        detail: passed ? "in-range" : `数值不在 [${range.min ?? "-∞"}, ${range.max ?? "+∞"}] 内`,
      });
      continue;
    }
    checks.push({
      key,
      expected,
      actual,
      passed: deepEqual(expected, actual),
    });
  }
  return checks;
}

/**
 * 识别区间断言。
 * 只接受 {min,max} 这种"仅含这两个键"的对象，避免把普通的对象期望误判成区间。
 */
function asRange(expected: unknown): { min: number | null; max: number | null } | null {
  if (!expected || typeof expected !== "object" || Array.isArray(expected)) return null;
  const record = expected as Record<string, unknown>;
  const keys = Object.keys(record);
  if (keys.length === 0 || keys.some((key) => key !== "min" && key !== "max")) return null;
  const min = typeof record.min === "number" ? record.min : null;
  const max = typeof record.max === "number" ? record.max : null;
  if (min === null && max === null) return null;
  return { min, max };
}

/** 结构化深比较；数组按顺序比较，对象按键集合比较。 */
export function deepEqual(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a !== typeof b) return false;
  if (a === null || b === null) return false;
  if (Array.isArray(a) || Array.isArray(b)) {
    if (!Array.isArray(a) || !Array.isArray(b)) return false;
    if (a.length !== b.length) return false;
    return a.every((item, index) => deepEqual(item, b[index]));
  }
  if (typeof a === "object") {
    const objA = a as Record<string, unknown>;
    const objB = b as Record<string, unknown>;
    const keysA = Object.keys(objA);
    const keysB = Object.keys(objB);
    if (keysA.length !== keysB.length) return false;
    return keysA.every((key) => key in objB && deepEqual(objA[key], objB[key]));
  }
  return false;
}

/** 把失败归类，供报告统计。优先级：适配器错误 > 预算超限 > 期望不符。 */
export function classifyFailure(
  definition: CaseDefinition,
  outcome: CaseOutcome,
  checks: ExpectationCheck[],
): FailureCategory {
  if (outcome.passed && checks.every((check) => check.passed)) return "none";
  if (outcome.errorCode === "CapabilityMissing") return "capability-missing";
  if (outcome.errorCode === "Timeout") return "timeout";
  if (outcome.errorCode) return "adapter-error";
  const latency = definition.metrics.maxLatencyMs;
  if (
    latency !== null &&
    typeof outcome.observed.__durationMs === "number" &&
    outcome.observed.__durationMs > latency
  ) {
    return "latency-budget";
  }
  const maxToolCalls = definition.metrics.maxToolCalls;
  if (maxToolCalls !== null && typeof outcome.toolCalls === "number" && outcome.toolCalls > maxToolCalls) {
    return "tool-budget";
  }
  const maxHuman = definition.metrics.maxHumanInterventions;
  if (maxHuman !== null && typeof outcome.humanInterventions === "number" && outcome.humanInterventions > maxHuman) {
    return "ux-budget";
  }
  return "expectation-mismatch";
}

/** 构造跳过结果。跳过必须带机器可读的 skipCode，报告才能区分"没跑"和"跑挂了"。 */
function skippedResult(
  definition: CaseDefinition,
  code: SkipCode,
  reason: string,
  durationMs: number,
): CaseResult {
  return {
    caseId: definition.id,
    suite: definition.suite,
    mode: definition.mode,
    document: definition.document,
    status: "skipped",
    durationMs,
    skipCode: code,
    skipReason: reason,
    failureCategory: code,
    checks: [],
  };
}

/** 给用例套上超时；目标不响应时不能把整个 runner 拖死。 */
async function runWithTimeout(
  adapter: TargetAdapter,
  definition: CaseDefinition,
  documentPath: string,
  timeoutMs: number,
): Promise<{ outcome: CaseOutcome | null; timedOut: boolean; durationMs: number; error?: unknown }> {
  const controller = new AbortController();
  const started = Date.now();
  let timer: NodeJS.Timeout | null = null;
  const timeoutPromise = new Promise<"timeout">((resolve) => {
    timer = setTimeout(() => {
      controller.abort(new Error("benchmark-timeout"));
      resolve("timeout");
    }, timeoutMs);
    timer.unref?.();
  });
  try {
    const runPromise = adapter.run(definition, {
      signal: controller.signal,
      timeoutMs,
      documentPath,
    });
    const raced = await Promise.race([runPromise.then((outcome) => ({ outcome })), timeoutPromise]);
    const durationMs = Date.now() - started;
    if (raced === "timeout") return { outcome: null, timedOut: true, durationMs };
    return { outcome: raced.outcome, timedOut: false, durationMs };
  } catch (error) {
    return { outcome: null, timedOut: false, durationMs: Date.now() - started, error };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

/**
 * 执行一批用例。
 * 目标不可用时整体短路：每个用例都产出 skipped 结果，
 * 而不是让 20 个用例各失败一次，制造"全部失败"的噪声。
 */
export async function runCases(
  adapter: TargetAdapter,
  cases: CaseDefinition[],
  options: RunnerOptions = {},
): Promise<RunSummary> {
  const timeoutMs = options.timeoutMs ?? 120_000;

  const availability = await adapter.availability();
  if (!availability.available) {
    const code = availability.code ?? "no-word-host";
    const reason = availability.reason ?? "被测目标不可用";
    // 目标不可用时逐个产出 skipped，而不是"降级执行"去凑通过率。
    const results = cases.map((definition) => {
      const result = skippedResult(definition, code, reason, 0);
      options.onCase?.(result);
      return result;
    });
    return { results, targetAvailable: false, targetSkipCode: code, targetReason: reason };
  }

  const results: CaseResult[] = [];
  for (const definition of cases) {
    const executed = await runWithTimeout(adapter, definition, definition.document, timeoutMs);
    let result: CaseResult;
    if (executed.timedOut) {
      result = {
        caseId: definition.id,
        suite: definition.suite,
        mode: definition.mode,
        document: definition.document,
        status: "timeout",
        durationMs: executed.durationMs,
        errorCode: "Timeout",
        errorMessage: `用例超过 ${timeoutMs}ms 未返回`,
        failureCategory: "timeout",
        checks: [],
      };
    } else if (executed.error || !executed.outcome) {
      result = {
        caseId: definition.id,
        suite: definition.suite,
        mode: definition.mode,
        document: definition.document,
        status: "error",
        durationMs: executed.durationMs,
        errorCode: (executed.error as { code?: string })?.code ?? "AdapterError",
        errorMessage: (executed.error as Error)?.message ?? "适配器未返回结果",
        failureCategory: "adapter-error",
        checks: [],
      };
    } else {
      const outcome = executed.outcome;
      const checks = checkExpectations(definition.expect, outcome.observed, outcome.baseline);
      const metricsFailure = checkMetrics(definition, outcome, executed.durationMs);
      const passed = outcome.passed && checks.every((check) => check.passed) && metricsFailure === null;
      result = {
        caseId: definition.id,
        suite: definition.suite,
        mode: definition.mode,
        document: definition.document,
        status: passed ? "passed" : "failed",
        durationMs: executed.durationMs,
        failureCategory: passed ? "none" : (metricsFailure ?? classifyFailure(definition, outcome, checks)),
        checks,
        ...(outcome.errorCode ? { errorCode: outcome.errorCode } : {}),
        ...(outcome.errorMessage ? { errorMessage: outcome.errorMessage } : {}),
        ...(outcome.toolCalls !== undefined ? { toolCalls: outcome.toolCalls } : {}),
        ...(outcome.humanInterventions !== undefined ? { humanInterventions: outcome.humanInterventions } : {}),
        ...(outcome.notes ? { notes: outcome.notes } : {}),
        ...(outcome.verification ? { verification: outcome.verification } : {}),
      };
    }
    results.push(result);
    options.onCase?.(result);
  }
  return { results, targetAvailable: true };
}

/** 预算类门槛单独检查：它们不影响 expect 比对，但会让用例不达标。 */
function checkMetrics(
  definition: CaseDefinition,
  outcome: CaseOutcome,
  durationMs: number,
): FailureCategory | null {
  const { maxLatencyMs, maxToolCalls, maxHumanInterventions } = definition.metrics;
  if (maxLatencyMs !== null && durationMs > maxLatencyMs) return "latency-budget";
  if (maxToolCalls !== null && (outcome.toolCalls ?? 0) > maxToolCalls) return "tool-budget";
  if (maxHumanInterventions !== null && (outcome.humanInterventions ?? 0) > maxHumanInterventions) return "ux-budget";
  return null;
}
