/**
 * Benchmark 用例与结果的类型定义（计划第 8 章）。
 *
 * 为什么单独定义而不复用产品代码：benchmarks 必须独立于产品运行时，
 * 否则"用产品自己的实现证明产品正确"。这里只借用 protocol 的纯类型。
 */

import type { VerificationResult } from "@word-agent/protocol";

/** 运行模式，与产品一致：Ask 只读、Edit 精确计划、Agent 任务范围授权。 */
export type CaseMode = "Ask" | "Edit" | "Agent";

/** Benchmark 类型（计划 8.2），用于报告分组与门槛判断。 */
export type SuiteKind = "tool" | "agent" | "safety" | "recovery" | "layout" | "performance" | "ux";

/** 用例定义，字段严格对应计划 8.5 的 YAML 结构。 */
export interface CaseDefinition {
  id: string;
  /** 相对 benchmarks/ 的 fixture 路径，例如 fixtures/thesis-30p.docx。 */
  document: string;
  mode: CaseMode;
  task: string;
  /** 前置条件，例如 document_version: "sha256:..."。 */
  preconditions: Array<Record<string, unknown>>;
  /** 期望结果。值为 "unchanged" 表示必须与执行前基线一致。 */
  expect: Record<string, unknown>;
  postconditions: string[];
  metrics: CaseMetrics;
  /** 用例所属 Benchmark 类型；缺省按 mode 推断。 */
  suite: SuiteKind;
  /** 依赖的能力标识；目标不具备时应 skipped 而不是 failed。 */
  requires: string[];
  tags: string[];
}

export interface CaseMetrics {
  maxLatencyMs: number | null;
  maxToolCalls: number | null;
  /** UX 门槛：单任务允许的人工介入次数。 */
  maxHumanInterventions: number | null;
}

/** 跳过原因码。no-word-host 表示本机没有可驱动的 Word 宿主，不是通过。 */
export type SkipCode =
  | "no-word-host"
  | "capability-missing"
  | "document-missing"
  | "target-disabled"
  | "precondition-failed";

/** 失败原因分类，报告用它统计"错在哪一层"。 */
export type FailureCategory =
  | "none"
  | "no-word-host"
  | "document-missing"
  | "capability-missing"
  | "expectation-mismatch"
  | "adapter-error"
  | "timeout"
  | "latency-budget"
  | "tool-budget"
  | "ux-budget"
  | "precondition-failed"
  | "target-disabled";

export type CaseStatus = "passed" | "failed" | "skipped" | "error" | "timeout";

/** 单项期望的比对结果，便于定位"哪一条没通过"。 */
export interface ExpectationCheck {
  key: string;
  expected: unknown;
  actual: unknown;
  passed: boolean;
  /** 人类可读说明，例如 "unchanged: 基线缺失"。 */
  detail?: string;
}

/** 被测目标（真实 Word 加载项、COM harness 或未来的自动化宿主）返回的原始结果。 */
export interface CaseOutcome {
  passed: boolean;
  /** 实际观测值，键与用例 expect 对应。 */
  observed: Record<string, unknown>;
  /** 执行前基线，用于判定 expect 中的 "unchanged"。 */
  baseline: Record<string, unknown>;
  errorCode?: string;
  errorMessage?: string;
  toolCalls?: number;
  humanInterventions?: number;
  /** 目标自身产出的验证结果，作为附加证据写进报告。 */
  verification?: VerificationResult;
  notes?: string;
}

/** 目标可用性。不可用时必须给出机器可读的原因码，禁止伪造通过。 */
export interface TargetAvailability {
  available: boolean;
  code?: SkipCode;
  reason?: string;
}

/** 被测适配器接口：benchmarks 只认这个契约，不依赖任何产品运行时代码。 */
export interface TargetAdapter {
  readonly name: string;
  /** 探测宿主是否真的可用（例如 Word 进程 + 加载项是否就绪）。 */
  availability(): Promise<TargetAvailability>;
  /** 执行单个用例；抛异常视为 adapter-error，由 runner 归类。 */
  run(testCase: CaseDefinition, context: RunContext): Promise<CaseOutcome>;
}

export interface RunContext {
  signal: AbortSignal;
  timeoutMs: number;
  /** fixture 的绝对路径，适配器直接打开它。 */
  documentPath: string;
}

/** 单用例执行结果。 */
export interface CaseResult {
  caseId: string;
  suite: SuiteKind;
  mode: CaseMode;
  document: string;
  status: CaseStatus;
  durationMs: number;
  /** 仅 status=skipped 时有值，例如 "no-word-host"。 */
  skipCode?: SkipCode;
  skipReason?: string;
  errorCode?: string;
  errorMessage?: string;
  failureCategory: FailureCategory;
  checks: ExpectationCheck[];
  toolCalls?: number;
  humanInterventions?: number;
  notes?: string;
  verification?: VerificationResult;
}

/** 汇总统计。passRate 只在"真正执行过"的用例上计算。 */
export interface SuiteSummary {
  total: number;
  passed: number;
  failed: number;
  skipped: number;
  errored: number;
  timedOut: number;
  executed: number;
  /** 已执行用例的通过率（0..1）；executed=0 时为 null，表示无法计算而不是 0。 */
  passRate: number | null;
  /** 把跳过算作不通过的保守通过率，用于对外汇报。 */
  passRateIncludingSkipped: number;
}

export interface LatencyStats {
  count: number;
  p50: number | null;
  p95: number | null;
  p99: number | null;
  max: number | null;
  mean: number | null;
}

export interface FailureBucket {
  category: FailureCategory;
  count: number;
  caseIds: string[];
}

export interface TargetReport {
  name: string;
  available: boolean;
  skipCode?: SkipCode;
  reason?: string;
}

export interface SuiteVerdict {
  /** passed：全部执行且达标；failed：有失败；unverified：没有任何用例真正执行过。 */
  status: "passed" | "failed" | "unverified";
  blockers: string[];
}

export interface SuiteReport {
  schemaVersion: "1.0";
  generatedAt: string;
  target: TargetReport;
  environment: {
    node: string;
    platform: string;
    caseDir: string;
    caseCount: number;
  };
  summary: SuiteSummary;
  latency: LatencyStats;
  failureCategories: FailureBucket[];
  cases: CaseResult[];
  verdict: SuiteVerdict;
}
