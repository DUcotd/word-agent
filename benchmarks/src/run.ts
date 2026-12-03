#!/usr/bin/env node
/**
 * Benchmark CLI 入口。
 *
 * 用法：
 *   node --experimental-strip-types src/run.ts [选项]
 *   --cases <dir>     用例目录，默认 <benchmarks>/cases
 *   --reports <dir>   报告目录，默认 <benchmarks>/reports
 *   --fixtures <dir>  fixture 目录，默认 <benchmarks>/fixtures
 *   --target <name>   被测目标，默认 word-host
 *   --timeout <ms>    单用例超时，默认 120000
 *   --json            仅把报告 JSON 打到 stdout（供 CI 解析）
 *
 * 退出码：0 = 全部执行且通过；1 = 有失败/错误/超时；2 = 未验证（没有任何用例真正执行）。
 */

import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { loadCases, resolveDocumentPath, documentExists } from "./loader.ts";
import { runCases } from "./runner.ts";
import { buildReport, renderMarkdown, writeReport } from "./report.ts";
import { createAdapter, type TargetName } from "./adapters/index.ts";
import type { CaseResult, TargetReport } from "./types.ts";

interface CliOptions {
  casesDir: string;
  reportsDir: string;
  fixturesDir: string;
  target: TargetName;
  timeoutMs: number;
  jsonOnly: boolean;
}

/** benchmarks/ 根目录：src/ 的上一级。 */
function packageRoot(): string {
  return resolve(dirname(fileURLToPath(import.meta.url)), "..");
}

function parseArgs(argv: string[], root: string): CliOptions {
  const options: CliOptions = {
    casesDir: join(root, "cases"),
    reportsDir: join(root, "reports"),
    fixturesDir: join(root, "fixtures"),
    target: "word-host",
    timeoutMs: 120_000,
    jsonOnly: false,
  };
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    const next = (): string => {
      const value = argv[index + 1];
      if (!value) throw new Error(`参数 ${arg} 缺少取值`);
      index += 1;
      return value;
    };
    switch (arg) {
      case "--cases":
        options.casesDir = resolve(next());
        break;
      case "--reports":
        options.reportsDir = resolve(next());
        break;
      case "--fixtures":
        options.fixturesDir = resolve(next());
        break;
      case "--target":
        options.target = next() as TargetName;
        break;
      case "--timeout":
        options.timeoutMs = Number.parseInt(next(), 10);
        break;
      case "--json":
        options.jsonOnly = true;
        break;
      case "--help":
      case "-h":
        process.stdout.write(usage());
        process.exit(0);
        break;
      default:
        throw new Error(`未知参数：${arg}`);
    }
  }
  return options;
}

function usage(): string {
  return [
    "Benchmark CLI",
    "  node --experimental-strip-types src/run.ts [选项]",
    "  --cases <dir>     用例目录（默认 cases）",
    "  --reports <dir>   报告目录（默认 reports）",
    "  --fixtures <dir>  fixture 目录（默认 fixtures）",
    "  --target <name>   被测目标（默认 word-host）",
    "  --timeout <ms>    单用例超时（默认 120000）",
    "  --json            仅输出 JSON 报告",
    "",
  ].join("\n");
}

/**
 * 主流程：加载用例 → 执行 → 生成报告 → 输出。
 * 目标不可用时依然生成报告（全部 skipped），这是"如实记录失败"的一部分（计划 14.9）。
 */
export async function main(argv: string[] = process.argv.slice(2)): Promise<number> {
  const root = packageRoot();
  const options = parseArgs(argv, root);
  const loaded = await loadCases(options.casesDir);
  const adapter = createAdapter(options.target);

  const availability = await adapter.availability();
  const target: TargetReport = {
    name: adapter.name,
    available: availability.available,
    ...(availability.code ? { skipCode: availability.code } : {}),
    ...(availability.reason ? { reason: availability.reason } : {}),
  };

  const cases = loaded.map((item) => ({
    ...item.definition,
    // 用例里的相对路径以 fixtures 目录为基准解析，宿主拿到的一定是绝对路径。
    document: item.definition.document.startsWith("fixtures/")
      ? item.definition.document
      : item.definition.document,
  }));

  // fixture 缺失属于环境问题：标注出来，避免被误判成能力失败。
  const missingDocuments = new Set<string>();
  for (const definition of cases) {
    const path = resolveDocumentPath(definition.document, root);
    if (!(await documentExists(path))) missingDocuments.add(definition.id);
  }

  const progress = (result: CaseResult): void => {
    if (options.jsonOnly) return;
    const suffix = result.skipCode ? ` (${result.skipCode})` : result.status === "failed" ? ` (${result.failureCategory})` : "";
    process.stdout.write(`  ${result.status.padEnd(7)} ${result.caseId}${suffix}\n`);
  };

  if (!options.jsonOnly) {
    process.stdout.write(`Benchmark：${cases.length} 个用例，目标 ${adapter.name}\n`);
    if (missingDocuments.size > 0) {
      process.stdout.write(`  警告：${missingDocuments.size} 个用例的 fixture 不存在（${[...missingDocuments].join(", ")}）\n`);
    }
  }

  const summary = await runCases(adapter, cases, {
    timeoutMs: options.timeoutMs,
    baseDir: root,
    onCase: progress,
  });

  const report = buildReport({
    results: summary.results,
    target,
    caseDir: options.casesDir,
    caseCount: cases.length,
  });

  const paths = await writeReport({ reportDir: options.reportsDir, report });

  if (options.jsonOnly) {
    process.stdout.write(`${JSON.stringify(report, null, 2)}\n`);
  } else {
    process.stdout.write(`\n结论：${report.verdict.status}\n`);
    for (const blocker of report.verdict.blockers) process.stdout.write(`  - ${blocker}\n`);
    process.stdout.write(
      `通过 ${report.summary.passed} / 失败 ${report.summary.failed} / 跳过 ${report.summary.skipped} / 错误 ${report.summary.errored} / 超时 ${report.summary.timedOut}\n`,
    );
    process.stdout.write(`报告：${paths.markdownPath}\n`);
  }

  if (report.verdict.status === "passed") return 0;
  if (report.verdict.status === "unverified") return 2;
  return 1;
}

const invokedDirectly = (() => {
  const entry = process.argv[1];
  if (!entry) return false;
  try {
    return resolve(fileURLToPath(import.meta.url)) === resolve(entry);
  } catch {
    return false;
  }
})();

if (invokedDirectly) {
  main()
    .then((code) => {
      process.exitCode = code;
    })
    .catch((error: unknown) => {
      process.stderr.write(`Benchmark 运行失败：${(error as Error).message}\n`);
      process.exitCode = 1;
    });
}

export { renderMarkdown };
