/**
 * benchmarks 的公共出口。
 *
 * 刻意只导出类型与运行器：benchmark 不是产品依赖，任何产品代码 import 这里都说明边界被破坏。
 */

export type {
  CaseDefinition,
  CaseMetrics,
  CaseMode,
  CaseOutcome,
  CaseResult,
  CaseStatus,
  ExpectationCheck,
  FailureCategory,
  LatencyStats,
  RunContext,
  SkipCode,
  SuiteKind,
  SuiteReport,
  SuiteSummary,
  SuiteVerdict,
  TargetAdapter,
  TargetAvailability,
  TargetReport,
} from "./types.ts";
export { loadCases, parseCase, resolveDocumentPath, documentExists, CaseValidationError } from "./loader.ts";
export type { LoadedCase } from "./loader.ts";
export { runCases, checkExpectations, classifyFailure, deepEqual, UNCHANGED } from "./runner.ts";
export type { RunnerOptions, RunSummary } from "./runner.ts";
export {
  buildReport,
  bucketFailures,
  computeLatency,
  decideVerdict,
  percentile,
  renderMarkdown,
  summarize,
  writeReport,
} from "./report.ts";
export type { BuildReportInput, WriteReportOptions } from "./report.ts";
export { createAdapter, WordHostAdapter } from "./adapters/index.ts";
export type { CreateAdapterOptions, TargetName } from "./adapters/index.ts";
