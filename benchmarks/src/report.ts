/**
 * 报告生成：reports/latest.json 与 reports/latest.md。
 *
 * 为什么把"通过率"和"含跳过的通过率"分开：如果 20 个用例全部因为没装 Word 而跳过，
 * 单看"已执行通过率"是 null，会误导决策；含跳过版本强制把跳过计入分母。
 */

import { mkdir, writeFile } from "node:fs/promises";
import { join } from "node:path";
import type {
  CaseResult,
  FailureBucket,
  FailureCategory,
  LatencyStats,
  SuiteReport,
  SuiteSummary,
  SuiteVerdict,
  TargetReport,
} from "./types.ts";

/** 最近邻分位数（nearest-rank），小样本下比插值更保守。 */
export function percentile(sortedValues: number[], p: number): number | null {
  if (sortedValues.length === 0) return null;
  const index = Math.min(
    sortedValues.length - 1,
    Math.max(0, Math.ceil((p / 100) * sortedValues.length) - 1),
  );
  return sortedValues[index] ?? null;
}

/** 只统计真正执行过的用例耗时；跳过与超时不参与 P50/P95，否则会把延迟曲线拉平。 */
export function computeLatency(results: CaseResult[]): LatencyStats {
  const durations = results
    .filter((result) => result.status === "passed" || result.status === "failed")
    .map((result) => result.durationMs)
    .sort((a, b) => a - b);
  if (durations.length === 0) {
    return { count: 0, p50: null, p95: null, p99: null, max: null, mean: null };
  }
  const sum = durations.reduce((acc, value) => acc + value, 0);
  return {
    count: durations.length,
    p50: percentile(durations, 50),
    p95: percentile(durations, 95),
    p99: percentile(durations, 99),
    max: durations[durations.length - 1] ?? null,
    mean: Math.round(sum / durations.length),
  };
}

/** 汇总计数与通过率。executed=0 时 passRate 为 null（无法计算，不是 0，也不是 100%）。 */
export function summarize(results: CaseResult[]): SuiteSummary {
  const passed = results.filter((result) => result.status === "passed").length;
  const failed = results.filter((result) => result.status === "failed").length;
  const skipped = results.filter((result) => result.status === "skipped").length;
  const errored = results.filter((result) => result.status === "error").length;
  const timedOut = results.filter((result) => result.status === "timeout").length;
  const executed = passed + failed + errored + timedOut;
  return {
    total: results.length,
    passed,
    failed,
    skipped,
    errored,
    timedOut,
    executed,
    passRate: executed === 0 ? null : passed / executed,
    passRateIncludingSkipped: results.length === 0 ? 0 : passed / results.length,
  };
}

/** 按失败原因聚合，便于一眼看出"是环境问题还是能力问题"。 */
export function bucketFailures(results: CaseResult[]): FailureBucket[] {
  const buckets = new Map<FailureCategory, string[]>();
  for (const result of results) {
    if (result.failureCategory === "none") continue;
    const list = buckets.get(result.failureCategory) ?? [];
    list.push(result.caseId);
    buckets.set(result.failureCategory, list);
  }
  return [...buckets.entries()]
    .map(([category, caseIds]) => ({ category, count: caseIds.length, caseIds: caseIds.sort() }))
    .sort((a, b) => b.count - a.count || a.category.localeCompare(b.category));
}

/**
 * 结论判定。
 * 关键点：没有任何用例真正执行时，结论是 unverified 而不是 passed——
 * 对应计划 8.6"mock 不能替代真机验收"。
 */
export function decideVerdict(report: {
  summary: SuiteSummary;
  failureCategories: FailureBucket[];
  target: TargetReport;
}): SuiteVerdict {
  const blockers: string[] = [];
  if (!report.target.available) {
    blockers.push(
      `被测目标不可用（${report.target.skipCode ?? "unknown"}）：${report.target.reason ?? "未提供原因"}`,
    );
  }
  if (report.summary.executed === 0) {
    blockers.push("没有任何用例真正执行，结论为未验证（unverified），不代表通过");
    return { status: "unverified", blockers };
  }
  for (const bucket of report.failureCategories) {
    if (bucket.category === "no-word-host") continue;
    blockers.push(`${bucket.category}: ${bucket.count} 个用例（${bucket.caseIds.join(", ")}）`);
  }
  const failed = report.summary.failed + report.summary.errored + report.summary.timedOut;
  if (failed > 0) return { status: "failed", blockers };
  return { status: "passed", blockers };
}

export interface BuildReportInput {
  results: CaseResult[];
  target: TargetReport;
  caseDir: string;
  caseCount: number;
  generatedAt?: string;
  node?: string;
  platform?: string;
}

/** 组装完整报告对象（纯函数，便于单测）。 */
export function buildReport(input: BuildReportInput): SuiteReport {
  const summary = summarize(input.results);
  const failureCategories = bucketFailures(input.results);
  return {
    schemaVersion: "1.0",
    generatedAt: input.generatedAt ?? new Date().toISOString(),
    target: input.target,
    environment: {
      node: input.node ?? process.version,
      platform: input.platform ?? process.platform,
      caseDir: input.caseDir,
      caseCount: input.caseCount,
    },
    summary,
    latency: computeLatency(input.results),
    failureCategories,
    cases: input.results,
    verdict: decideVerdict({ summary, failureCategories, target: input.target }),
  };
}

function formatPercent(value: number | null): string {
  return value === null ? "n/a" : `${(value * 100).toFixed(1)}%`;
}

function formatMs(value: number | null): string {
  return value === null ? "n/a" : `${value} ms`;
}

/** 渲染 Markdown 报告。章节顺序与 Phase 0 报告保持一致，便于合并。 */
export function renderMarkdown(report: SuiteReport): string {
  const lines: string[] = [];
  lines.push("# Benchmark 报告", "");
  lines.push(`生成时间：${report.generatedAt}`);
  lines.push(
    `被测目标：${report.target.name}（${report.target.available ? "可用" : `不可用：${report.target.skipCode ?? "unknown"}`}）`,
  );
  if (!report.target.available && report.target.reason) lines.push(`不可用原因：${report.target.reason}`);
  lines.push("");
  lines.push("## 结论", "");
  lines.push(`- 状态：**${report.verdict.status}**`);
  if (report.verdict.blockers.length > 0) {
    lines.push("- 阻塞项：");
    for (const blocker of report.verdict.blockers) lines.push(`  - ${blocker}`);
  } else {
    lines.push("- 阻塞项：无");
  }
  lines.push("");
  lines.push("## 汇总", "");
  lines.push("| 指标 | 值 |");
  lines.push("|---|---|");
  lines.push(`| 用例总数 | ${report.summary.total} |`);
  lines.push(`| 通过 | ${report.summary.passed} |`);
  lines.push(`| 失败 | ${report.summary.failed} |`);
  lines.push(`| 跳过 | ${report.summary.skipped} |`);
  lines.push(`| 错误 | ${report.summary.errored} |`);
  lines.push(`| 超时 | ${report.summary.timedOut} |`);
  lines.push(`| 实际执行 | ${report.summary.executed} |`);
  lines.push(`| 通过率（已执行） | ${formatPercent(report.summary.passRate)} |`);
  lines.push(`| 通过率（含跳过） | ${formatPercent(report.summary.passRateIncludingSkipped)} |`);
  lines.push("");
  lines.push("## 延迟", "");
  lines.push("| 指标 | 值 |");
  lines.push("|---|---|");
  lines.push(`| 样本数 | ${report.latency.count} |`);
  lines.push(`| P50 | ${formatMs(report.latency.p50)} |`);
  lines.push(`| P95 | ${formatMs(report.latency.p95)} |`);
  lines.push(`| P99 | ${formatMs(report.latency.p99)} |`);
  lines.push(`| 平均 | ${formatMs(report.latency.mean)} |`);
  lines.push(`| 最大 | ${formatMs(report.latency.max)} |`);
  lines.push("");
  lines.push("## 失败原因分类", "");
  if (report.failureCategories.length === 0) {
    lines.push("无失败或跳过。");
  } else {
    lines.push("| 分类 | 数量 | 用例 |");
    lines.push("|---|---|---|");
    for (const bucket of report.failureCategories) {
      lines.push(`| ${bucket.category} | ${bucket.count} | ${bucket.caseIds.join(", ")} |`);
    }
  }
  lines.push("");
  lines.push("## 用例明细", "");
  lines.push("| 用例 | 类型 | 模式 | 文档 | 状态 | 耗时 | 失败分类 | 备注 |");
  lines.push("|---|---|---|---|---|---|---|---|");
  for (const item of report.cases) {
    const note = item.skipCode
      ? `skipped: ${item.skipCode}`
      : item.errorMessage
        ? item.errorMessage.replace(/\|/g, "\\|")
        : item.checks
            .filter((check) => !check.passed)
            .map((check) => `${check.key}≠${JSON.stringify(check.expected)}`)
            .join("; ");
    lines.push(
      `| ${item.caseId} | ${item.suite} | ${item.mode} | ${item.document} | ${item.status} | ${item.durationMs} ms | ${item.failureCategory} | ${note || "-"} |`,
    );
  }
  lines.push("");
  lines.push("## 环境", "");
  lines.push(`- Node：${report.environment.node}`);
  lines.push(`- 平台：${report.environment.platform}`);
  lines.push(`- 用例目录：${report.environment.caseDir}`);
  lines.push(`- 用例数量：${report.environment.caseCount}`);
  lines.push("");
  return lines.join("\n");
}

export interface WriteReportOptions {
  reportDir: string;
  report: SuiteReport;
}

/** 同时写出 latest.json 与 latest.md，返回两个文件的绝对路径。 */
export async function writeReport(options: WriteReportOptions): Promise<{ jsonPath: string; markdownPath: string }> {
  await mkdir(options.reportDir, { recursive: true });
  const jsonPath = join(options.reportDir, "latest.json");
  const markdownPath = join(options.reportDir, "latest.md");
  await writeFile(jsonPath, `${JSON.stringify(options.report, null, 2)}\n`, "utf8");
  await writeFile(markdownPath, renderMarkdown(options.report), "utf8");
  return { jsonPath, markdownPath };
}
