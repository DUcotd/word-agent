/**
 * 多层验证：内容、结构、格式、节点差异。
 *
 * 验证层的价值在于"能证明没写坏"。因此每条 check 都带 expected/actual，
 * 而不是只返回一个布尔值——回滚决策与用户说明都依赖这两个值（计划 4.8.3）。
 */
import {
  verificationPassed,
  type DocumentNode,
  type VerificationCheck,
  type VerificationResult,
} from "@word-agent/protocol";
import type { StructureCounts } from "../snapshot/counts.js";

/**
 * 内容验证：除允许修改的锚点外，其余节点文本哈希必须不变。
 *
 * 这是"零误写"门槛的技术落点（计划 8.4）：格式类任务必须证明正文完全没动。
 * 新增节点不算违规（插入操作本来就会增加节点），但**消失**的节点算失败——
 * 那通常意味着删除越界。
 */
export function verifyTextUnchanged(input: {
  before: Record<string, string>;
  after: Record<string, string>;
  allowedChangedAnchorIds: string[];
}): VerificationResult {
  const allowed = new Set(input.allowedChangedAnchorIds);
  const checks: VerificationCheck[] = [];
  const warnings: string[] = [];

  for (const anchorId of Object.keys(input.before)) {
    const expected = input.before[anchorId]!;
    const actual = input.after[anchorId];

    if (actual === undefined) {
      if (allowed.has(anchorId)) {
        // 允许修改的节点被删除是合法的（删除操作）
        continue;
      }
      checks.push({
        name: `text-present:${anchorId}`,
        expected: "present",
        actual: "missing",
        passed: false,
        detail: "节点在修改后消失，且不在允许修改的范围内",
      });
      continue;
    }

    if (expected === actual) {
      continue;
    }

    const passed = allowed.has(anchorId);
    checks.push({
      name: `text-unchanged:${anchorId}`,
      expected,
      actual,
      passed,
      detail: passed ? "允许修改" : "文本哈希变化但不在允许修改的范围内",
    });
  }

  for (const anchorId of Object.keys(input.after)) {
    if (input.before[anchorId] === undefined) {
      // 新增节点不是误写，但值得记录：插入越界应由 Policy Engine 拦，而不是这里
      warnings.push(`新增节点: ${anchorId}`);
    }
  }

  if (checks.length === 0) {
    checks.push({ name: "text-unchanged", expected: "all-unchanged", actual: "all-unchanged", passed: true });
  }

  return verificationPassed("content", checks, warnings);
}

/**
 * 结构验证：比较段落/表格/行列/标题/图片/域/书签/公式/节的数量。
 *
 * expectedDelta 是"预期变化量"，用于格式类任务（delta 全 0）与已知增删。
 * 不给 delta 时要求前后完全一致——这是最严格的默认，宁可误报也不放过误写。
 */
export function verifyStructure(
  before: StructureCounts,
  after: StructureCounts,
  expectedDelta?: Partial<StructureCounts>,
): VerificationResult {
  const checks: VerificationCheck[] = [];
  const warnings: string[] = [];
  const keys = Object.keys(before) as Array<keyof StructureCounts>;

  for (const key of keys) {
    const expectedDeltaValue = expectedDelta?.[key] ?? 0;
    const expected = before[key] + expectedDeltaValue;
    const actual = after[key];
    checks.push({
      name: `structure:${key}`,
      expected,
      actual,
      passed: expected === actual,
      detail: expectedDeltaValue === 0 ? "结构数量应保持不变" : `预期变化 ${expectedDeltaValue}`,
    });
  }

  if (expectedDelta) {
    for (const key of Object.keys(expectedDelta) as Array<keyof StructureCounts>) {
      if (!(key in before)) {
        warnings.push(`expectedDelta 含未知字段: ${String(key)}`);
      }
    }
  }

  return verificationPassed("structure", checks, warnings);
}

/**
 * 格式验证：逐字段比较期望格式与实际格式。
 *
 * 只比较 expected 里出现的字段：格式对象通常远大于我们真正设置的那几项，
 * 把未设置的字段也拿来比会把"无关属性"判成失败。
 * 对象/数组用 JSON 结构比较，原始值用严格相等。
 */
export function verifyFormat(
  expected: Record<string, unknown>,
  actual: Record<string, unknown>,
): VerificationResult {
  const checks: VerificationCheck[] = [];

  for (const key of Object.keys(expected)) {
    const expectedValue = expected[key];
    const actualValue = actual[key];
    const passed =
      expectedValue !== null && typeof expectedValue === "object"
        ? stableStringify(expectedValue) === stableStringify(actualValue)
        : expectedValue === actualValue;
    checks.push({ name: `format:${key}`, expected: expectedValue, actual: actualValue, passed });
  }

  if (checks.length === 0) {
    checks.push({ name: "format:none-requested", expected: "none", actual: "none", passed: true });
  }

  return verificationPassed("format", checks);
}

/**
 * 键序稳定的 JSON 序列化，用于格式对象比较。
 * 直接 JSON.stringify 会因键序不同把等价对象判成不等。
 */
function stableStringify(value: unknown): string {
  if (value === null || typeof value !== "object") {
    return JSON.stringify(value) ?? "undefined";
  }
  if (Array.isArray(value)) {
    return `[${value.map((item) => stableStringify(item)).join(",")}]`;
  }
  const entries = Object.keys(value as Record<string, unknown>).sort();
  return `{${entries
    .map((key) => `${JSON.stringify(key)}:${stableStringify((value as Record<string, unknown>)[key])}`)
    .join(",")}}`;
}

/** 节点差异。 */
export interface NodeDiff {
  added: string[];
  removed: string[];
  changed: Array<{ anchorId: string; fields: string[] }>;
}

/**
 * 节点级差异。
 *
 * 用于事务提交后判断"到底哪些节点变了"，以及验证阶段确认变化范围没有越界。
 * 比较字段排除 version 与邻居哈希：前者是内部计数，后者是被动推导值，
 * 把它们算进 changed 会让每个相邻节点都"变了"，淹没真正的改动。
 */
const IGNORED_DIFF_FIELDS = new Set(["version", "neighborBeforeHash", "neighborAfterHash"]);

/** 比较两个节点，返回发生变化的字段名（已排序，保证输出稳定）。 */
function changedFields(before: DocumentNode, after: DocumentNode): string[] {
  const fields: string[] = [];
  const keys = new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof DocumentNode>;

  for (const key of keys) {
    if (IGNORED_DIFF_FIELDS.has(key as string)) {
      continue;
    }
    const beforeValue = before[key];
    const afterValue = after[key];
    if (key === "formatSnapshot") {
      if (stableStringify(beforeValue) !== stableStringify(afterValue)) {
        fields.push(key as string);
      }
      continue;
    }
    if (key === "chapterPath") {
      if ((beforeValue as string[] | undefined)?.join("\u0000") !== (afterValue as string[] | undefined)?.join("\u0000")) {
        fields.push(key as string);
      }
      continue;
    }
    if (beforeValue !== afterValue) {
      fields.push(key as string);
    }
  }

  return fields.sort();
}

/**
 * 比较修改前后的节点列表。
 *
 * 按 anchorId 对齐：anchorId 不稳定，但**同一次事务内**的 before/after 用的是
 * 同一套采集结果，此时它足够作为对齐键；跨事务的重新定位是 resolver 的职责。
 */
export function diffNodes(before: DocumentNode[], after: DocumentNode[]): NodeDiff {
  const beforeMap = new Map(before.map((node) => [node.anchorId, node]));
  const afterMap = new Map(after.map((node) => [node.anchorId, node]));

  const added: string[] = [];
  const removed: string[] = [];
  const changed: Array<{ anchorId: string; fields: string[] }> = [];

  for (const anchorId of afterMap.keys()) {
    if (!beforeMap.has(anchorId)) {
      added.push(anchorId);
    }
  }

  for (const [anchorId, beforeNode] of beforeMap.entries()) {
    const afterNode = afterMap.get(anchorId);
    if (!afterNode) {
      removed.push(anchorId);
      continue;
    }
    const fields = changedFields(beforeNode, afterNode);
    if (fields.length > 0) {
      changed.push({ anchorId, fields });
    }
  }

  return { added: added.sort(), removed: removed.sort(), changed };
}
