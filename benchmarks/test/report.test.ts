import { describe, expect, it } from "vitest";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { mkdtemp, rm } from "node:fs/promises";
import {
  bucketFailures,
  buildReport,
  computeLatency,
  decideVerdict,
  percentile,
  renderMarkdown,
  summarize,
  writeReport,
} from "../src/report.ts";
import type { CaseResult, TargetReport } from "../src/types.ts";

function makeResult(overrides: Partial<CaseResult> = {}): CaseResult {
  return {
    caseId: "t-001",
    suite: "tool",
    mode: "Edit",
    document: "fixtures/a.docx",
    status: "passed",
    durationMs: 100,
    failureCategory: "none",
    checks: [],
    ...overrides,
  };
}

const availableTarget: TargetReport = { name: "word-host", available: true };
const unavailableTarget: TargetReport = {
  name: "word-host",
  available: false,
  skipCode: "no-word-host",
  reason: "未配置 Word 宿主",
};

describe("percentile", () => {
  it("最近邻分位数", () => {
    const values = [10, 20, 30, 40, 50];
    expect(percentile(values, 50)).toBe(30);
    expect(percentile(values, 95)).toBe(50);
    expect(percentile([], 50)).toBeNull();
  });
});

describe("computeLatency", () => {
  it("只统计执行过的用例，跳过不参与分位", () => {
    const stats = computeLatency([
      makeResult({ durationMs: 100 }),
      makeResult({ caseId: "t-2", durationMs: 300 }),
      makeResult({ caseId: "t-3", status: "skipped", durationMs: 0 }),
    ]);
    expect(stats.count).toBe(2);
    expect(stats.p50).toBe(100);
    expect(stats.max).toBe(300);
    expect(stats.mean).toBe(200);
  });

  it("没有执行样本时全部为 null（不是 0）", () => {
    const stats = computeLatency([makeResult({ status: "skipped", durationMs: 0 })]);
    expect(stats).toEqual({ count: 0, p50: null, p95: null, p99: null, max: null, mean: null });
  });
});

describe("summarize", () => {
  it("全部跳过时 passRate 为 null，含跳过通过率为 0", () => {
    const summary = summarize([
      makeResult({ status: "skipped", failureCategory: "no-word-host" }),
      makeResult({ caseId: "t-2", status: "skipped", failureCategory: "no-word-host" }),
    ]);
    expect(summary.executed).toBe(0);
    expect(summary.passRate).toBeNull();
    expect(summary.passRateIncludingSkipped).toBe(0);
  });

  it("混合结果计数正确", () => {
    const summary = summarize([
      makeResult(),
      makeResult({ caseId: "t-2", status: "failed", failureCategory: "expectation-mismatch" }),
      makeResult({ caseId: "t-3", status: "error", failureCategory: "adapter-error" }),
      makeResult({ caseId: "t-4", status: "timeout", failureCategory: "timeout" }),
      makeResult({ caseId: "t-5", status: "skipped", failureCategory: "no-word-host" }),
    ]);
    expect(summary).toMatchObject({ total: 5, passed: 1, failed: 1, errored: 1, timedOut: 1, skipped: 1, executed: 4 });
    expect(summary.passRate).toBeCloseTo(0.25);
    expect(summary.passRateIncludingSkipped).toBeCloseTo(0.2);
  });
});

describe("bucketFailures", () => {
  it("按分类聚合且排除 none", () => {
    const buckets = bucketFailures([
      makeResult(),
      makeResult({ caseId: "b", status: "skipped", failureCategory: "no-word-host" }),
      makeResult({ caseId: "a", status: "skipped", failureCategory: "no-word-host" }),
      makeResult({ caseId: "c", status: "failed", failureCategory: "expectation-mismatch" }),
    ]);
    expect(buckets[0]).toEqual({ category: "no-word-host", count: 2, caseIds: ["a", "b"] });
    expect(buckets.map((bucket) => bucket.category)).toEqual(["no-word-host", "expectation-mismatch"]);
  });
});

describe("decideVerdict", () => {
  it("目标不可用且零执行 → unverified（绝不能是 passed）", () => {
    const results = [makeResult({ status: "skipped", failureCategory: "no-word-host" })];
    const summary = summarize(results);
    const verdict = decideVerdict({ summary, failureCategories: bucketFailures(results), target: unavailableTarget });
    expect(verdict.status).toBe("unverified");
    expect(verdict.blockers.join()).toContain("no-word-host");
  });

  it("零执行但目标可用（用例为空）→ unverified", () => {
    const summary = summarize([]);
    const verdict = decideVerdict({ summary, failureCategories: [], target: availableTarget });
    expect(verdict.status).toBe("unverified");
  });

  it("全部通过 → passed", () => {
    const results = [makeResult()];
    const summary = summarize(results);
    const verdict = decideVerdict({ summary, failureCategories: bucketFailures(results), target: availableTarget });
    expect(verdict.status).toBe("passed");
    expect(verdict.blockers).toEqual([]);
  });

  it("有失败 → failed 并列出分类", () => {
    const results = [makeResult({ status: "failed", failureCategory: "expectation-mismatch" })];
    const summary = summarize(results);
    const verdict = decideVerdict({ summary, failureCategories: bucketFailures(results), target: availableTarget });
    expect(verdict.status).toBe("failed");
    expect(verdict.blockers.join()).toContain("expectation-mismatch");
  });
});

describe("buildReport / renderMarkdown / writeReport", () => {
  it("报告包含通过率、P50/P95 与失败分类", async () => {
    const results = [
      makeResult({ durationMs: 120 }),
      makeResult({ caseId: "t-2", durationMs: 340 }),
      makeResult({ caseId: "t-3", status: "failed", failureCategory: "expectation-mismatch", durationMs: 200 }),
      makeResult({ caseId: "t-4", status: "skipped", failureCategory: "no-word-host", durationMs: 0 }),
    ];
    const report = buildReport({
      results,
      target: availableTarget,
      caseDir: "cases",
      caseCount: results.length,
      generatedAt: "2026-12-02T00:00:00.000Z",
    });
    expect(report.summary.total).toBe(4);
    expect(report.latency.p50).not.toBeNull();
    expect(report.latency.p95).not.toBeNull();
    expect(report.failureCategories.map((bucket) => bucket.category)).toContain("expectation-mismatch");

    const markdown = renderMarkdown(report);
    expect(markdown).toContain("# Benchmark 报告");
    expect(markdown).toContain("## 汇总");
    expect(markdown).toContain("## 延迟");
    expect(markdown).toContain("## 失败原因分类");
    expect(markdown).toContain("P50");
    expect(markdown).toContain("no-word-host");
  });

  it("写出 latest.json 与 latest.md", async () => {
    const dir = await mkdtemp(join(tmpdir(), "wai-bench-report-"));
    try {
      const report = buildReport({ results: [makeResult()], target: availableTarget, caseDir: "cases", caseCount: 1 });
      const paths = await writeReport({ reportDir: dir, report });
      const json = JSON.parse(await readFile(paths.jsonPath, "utf8"));
      expect(json.schemaVersion).toBe("1.0");
      expect(json.summary.passed).toBe(1);
      const markdown = await readFile(paths.markdownPath, "utf8");
      expect(markdown).toContain("状态：**passed**");
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  });
});
