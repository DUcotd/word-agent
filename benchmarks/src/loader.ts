/**
 * 用例加载与校验（格式见计划 8.5）。
 *
 * 为什么手写校验而不引 zod：benchmarks 只允许依赖 protocol 类型与 yaml，
 * 多一个依赖就多一条"用产品依赖证明产品"的嫌疑；这里的校验规则本身也很短。
 */

import { readdir, readFile, stat } from "node:fs/promises";
import { isAbsolute, join, resolve } from "node:path";
import { parse as parseYaml } from "yaml";
import type { CaseDefinition, CaseMetrics, CaseMode, SuiteKind } from "./types.ts";

export class CaseValidationError extends Error {
  readonly code = "CaseValidationError";
  readonly sourcePath: string;
  readonly issues: string[];

  // 不用构造函数参数属性（TS parameter property）：Node 的 --experimental-strip-types
  // 只支持可擦除语法，参数属性会在运行时直接报错，CLI 就跑不起来了。
  constructor(message: string, sourcePath: string, issues: string[] = []) {
    super(message);
    this.name = "CaseValidationError";
    this.sourcePath = sourcePath;
    this.issues = issues;
  }
}

export interface LoadedCase {
  definition: CaseDefinition;
  sourcePath: string;
}

const MODES: readonly CaseMode[] = ["Ask", "Edit", "Agent"];
const SUITES: readonly SuiteKind[] = ["tool", "agent", "safety", "recovery", "layout", "performance", "ux"];

function asString(value: unknown): string | null {
  return typeof value === "string" && value.trim().length > 0 ? value.trim() : null;
}

function asNumberOrNull(value: unknown): number | null {
  return typeof value === "number" && Number.isFinite(value) ? value : null;
}

/** 大小写不敏感的枚举归一：YAML 里写 edit/Edit/EDIT 都应被接受。 */
function normalizeMode(value: unknown): CaseMode | null {
  const raw = asString(value);
  if (!raw) return null;
  const found = MODES.find((mode) => mode.toLowerCase() === raw.toLowerCase());
  return found ?? null;
}

function normalizeSuite(value: unknown): SuiteKind | null {
  const raw = asString(value);
  if (!raw) return null;
  const found = SUITES.find((suite) => suite === raw.toLowerCase());
  return found ?? null;
}

/** 按 mode 推断 Benchmark 类型：Ask 默认 agent（端到端问答），Edit/Agent 默认 tool。 */
function defaultSuite(mode: CaseMode): SuiteKind {
  return mode === "Ask" ? "agent" : "tool";
}

function normalizeMetrics(value: unknown): CaseMetrics {
  const source = (value ?? {}) as Record<string, unknown>;
  return {
    maxLatencyMs: asNumberOrNull(source.max_latency_ms),
    maxToolCalls: asNumberOrNull(source.max_tool_calls),
    maxHumanInterventions: asNumberOrNull(source.max_human_interventions),
  };
}

/**
 * 解析单个用例文件。
 * 未知顶层字段直接报错而不是忽略：拼错的字段（例如 preconditons）会让用例"看起来通过"。
 */
export function parseCase(raw: string, sourcePath: string): CaseDefinition {
  let document: unknown;
  try {
    document = parseYaml(raw);
  } catch (error) {
    throw new CaseValidationError(`YAML 解析失败：${(error as Error).message}`, sourcePath);
  }
  if (!document || typeof document !== "object" || Array.isArray(document)) {
    throw new CaseValidationError("用例根节点必须是对象", sourcePath);
  }
  const record = document as Record<string, unknown>;
  const issues: string[] = [];

  const allowedKeys = new Set([
    "id",
    "document",
    "mode",
    "task",
    "preconditions",
    "expect",
    "postconditions",
    "metrics",
    "suite",
    "requires",
    "tags",
  ]);
  for (const key of Object.keys(record)) {
    if (!allowedKeys.has(key)) issues.push(`未知字段：${key}`);
  }

  const id = asString(record.id);
  if (!id) issues.push("缺少 id");
  const documentPath = asString(record.document);
  if (!documentPath) issues.push("缺少 document");
  const task = asString(record.task);
  if (!task) issues.push("缺少 task");
  const mode = normalizeMode(record.mode);
  if (!mode) issues.push(`mode 必须是 ${MODES.join("/")} 之一`);

  const expectRaw = record.expect;
  if (expectRaw !== undefined && (typeof expectRaw !== "object" || expectRaw === null || Array.isArray(expectRaw))) {
    issues.push("expect 必须是对象");
  }
  const preconditionsRaw = record.preconditions;
  if (
    preconditionsRaw !== undefined &&
    (!Array.isArray(preconditionsRaw) || preconditionsRaw.some((item) => typeof item !== "object" || item === null))
  ) {
    issues.push("preconditions 必须是对象数组");
  }
  const postconditionsRaw = record.postconditions;
  if (postconditionsRaw !== undefined && !Array.isArray(postconditionsRaw)) {
    issues.push("postconditions 必须是字符串数组");
  }
  const requiresRaw = record.requires;
  if (requiresRaw !== undefined && !Array.isArray(requiresRaw)) issues.push("requires 必须是字符串数组");

  if (issues.length > 0) {
    throw new CaseValidationError(`用例不合法：${sourcePath}`, sourcePath, issues);
  }

  return {
    id: id as string,
    document: documentPath as string,
    mode: mode as CaseMode,
    task: task as string,
    preconditions: (preconditionsRaw as Array<Record<string, unknown>>) ?? [],
    expect: (expectRaw as Record<string, unknown>) ?? {},
    postconditions: ((postconditionsRaw as unknown[]) ?? []).filter((item): item is string => typeof item === "string"),
    metrics: normalizeMetrics(record.metrics),
    suite: normalizeSuite(record.suite) ?? defaultSuite(mode as CaseMode),
    requires: ((requiresRaw as unknown[]) ?? []).filter((item): item is string => typeof item === "string"),
    tags: Array.isArray(record.tags) ? record.tags.filter((item): item is string => typeof item === "string") : [],
  };
}

/**
 * 加载目录下全部 *.yaml / *.yml 用例。
 * 按 id 排序保证报告稳定；重复 id 直接报错，否则汇总会把两个用例混成一个。
 */
export async function loadCases(caseDir: string): Promise<LoadedCase[]> {
  const entries = await readdir(caseDir, { withFileTypes: true });
  const files = entries
    .filter((entry) => entry.isFile() && /\.(ya?ml)$/i.test(entry.name))
    .map((entry) => join(caseDir, entry.name))
    .sort();

  const loaded: LoadedCase[] = [];
  const seen = new Map<string, string>();
  for (const file of files) {
    const raw = await readFile(file, "utf8");
    const definition = parseCase(raw, file);
    const previous = seen.get(definition.id);
    if (previous) {
      throw new CaseValidationError(`用例 id 重复：${definition.id}`, file, [`与 ${previous} 冲突`]);
    }
    seen.set(definition.id, file);
    loaded.push({ definition, sourcePath: file });
  }
  loaded.sort((a, b) => a.definition.id.localeCompare(b.definition.id));
  return loaded;
}

/** 把用例里的相对路径解析成绝对路径；绝对路径原样返回。 */
export function resolveDocumentPath(documentPath: string, baseDir: string): string {
  return isAbsolute(documentPath) ? documentPath : resolve(baseDir, documentPath);
}

/** fixture 是否存在；不存在时 runner 会标记 document-missing 而不是 failed。 */
export async function documentExists(path: string): Promise<boolean> {
  try {
    const info = await stat(path);
    return info.isFile();
  } catch {
    return false;
  }
}
