/**
 * 计划卡片的"预计影响"文案。
 *
 * 之前它数的是**操作数**：`format_text` 带 12 个锚点只算"修改 1 处"，
 * 而实际上要改 12 个段落。用户点批准时看到的数字比真实影响小一个数量级——
 * 在一个"确认后才执行"的流程里，这是最不该出错的地方。
 *
 * 现在的口径是**受影响的段落数**：
 * - `anchorIds` 有几个就数几个；
 * - `anchorId` 单个算 1；
 * - `range` 按 start..end 的跨度算；
 * - 都没有的（例如 replace_selection 作用于选区）算 1。
 */

import type { Operation } from "@word-agent/protocol";

/**
 * 「预计影响」的展示文案端口。
 *
 * 引擎不依赖 addin 的 i18n；默认实现复刻原 zh-CN 文案（行为等价）。
 * addin 的薄包装应传入基于 t() 的消息函数，以保证 en-US 等语言仍然生效。
 */
export interface PlanImpactMessages {
  /** 原 key: planImpact.readOnly */
  readOnly(n: number): string;
  /** 原 key: planImpact.structuralConflict */
  structuralConflict(): string;
  /** 原 key: planImpact.mutate */
  mutate(targets: number, ops: number): string;
  /** 原 key: planImpact.withReadOnly */
  withReadOnly(base: string, n: number): string;
}

/** 默认文案：与迁移前 zh-CN 的 t() 输出逐字一致。 */
export const DEFAULT_PLAN_IMPACT_MESSAGES: PlanImpactMessages = {
  readOnly: (n) => `仅读取（${n} 个读取操作），不改动文档`,
  structuralConflict: () =>
    "包含删除段落与其他修改——删除会移动后续段落的位置，这份计划不会被执行。请先单独删除，再重新描述剩下的修改。",
  mutate: (targets, ops) => `修改 ${targets} 处（${ops} 个写操作）`,
  withReadOnly: (base, n) => `${base}，另有 ${n} 个只读操作`,
};

/** 单个操作影响多少个段落。 */
export function affectedTargetsOf(operation: Pick<Operation, "arguments">): number {
  const args = (operation.arguments ?? {}) as Record<string, unknown>;

  const many = args.anchorIds;
  if (Array.isArray(many) && many.length > 0) return many.length;

  if (typeof args.anchorId === "string") return 1;

  const range = args.range as { startParagraph?: number; endParagraph?: number } | undefined;
  if (range && typeof range.startParagraph === "number") {
    const end = typeof range.endParagraph === "number" ? range.endParagraph : range.startParagraph;
    return Math.max(1, end - range.startParagraph + 1);
  }

  // replace_selection 作用于当前选区、insert_text(position=end) 追加到末尾：都算 1 处。
  return 1;
}

/**
 * 会改变段落数的工具。
 *
 * 为什么单独列出来：计划里的 anchorId 是 `p_<paragraphIndex>` —— 段落**下标**。
 * 任何让段落数变化的操作，都会让它后面所有段落的下标前移或后移，
 * 而计划里其余操作的锚点仍是生成时的快照。
 *
 * | 工具 | 什么时候改变段落数 |
 * |---|---|
 * | `delete_range` | 总是（删掉整段） |
 * | `insert_text` | 插入的文本含换行时（一段变多段） |
 * | `replace_selection` | 替换文本含换行时 |
 *
 * 前两个是确定的，第三个取决于文本内容——所以 `insert_text` / `replace_selection`
 * 需要看参数才能判断，由调用方传入 `text` 决定。
 */
const ALWAYS_STRUCTURAL = new Set(["delete_range"]);
/** 文本里出现换行就改变段落数。 */
const TEXT_STRUCTURAL = new Set(["insert_text", "replace_selection"]);

/**
 * 这个操作会不会移动后续段落的下标。
 *
 * 保守判断：`insert_text` / `replace_selection` 只要文本里可能有换行就算，
 * 宁可多要求一次拆分，也不要静默改错地方。
 */
export function shiftsParagraphIndexes(op: { tool: string; arguments?: Record<string, unknown> }): boolean {
  if (ALWAYS_STRUCTURAL.has(op.tool)) return true;
  if (!TEXT_STRUCTURAL.has(op.tool)) return false;
  const text = op.arguments?.text;
  if (typeof text !== "string") return false;
  // \r\n 与 \n 都算；单独的 \r 也算（Word 会把它当段落分隔）。
  return /\r|\n/.test(text);
}

/**
 * 这份计划是否会被执行层拒绝（结构性改动混在一起）。
 *
 * 为什么要在卡片上提前说：执行层的拒绝发生在用户点了「批准」之后——
 * 用户看到的是"我批准了，然后失败了"。而这个问题在计划生成时就能看出来，
 * 应该在他批准**之前**告诉他"请拆成两步"。
 *
 * 与 planExecutor 里的检查保持同一判据：delete_range 会移动后续段落的下标。
 */
export function structuralConflictOf(
  operations: readonly (Pick<Operation, "mutating"> & { tool?: string; arguments?: Record<string, unknown> })[],
): boolean {
  const mutating = operations.filter((op) => op.mutating);
  const hasShift = mutating.some((op) =>
    shiftsParagraphIndexes({ tool: op.tool ?? "", ...(op.arguments ? { arguments: op.arguments } : {}) }),
  );
  return hasShift && mutating.length > 1;
}

/** 预计影响：人类可读的一句话。 */
export function describeImpact(
  operations: readonly (Pick<Operation, "mutating" | "arguments"> & { tool?: string })[],
  messages: PlanImpactMessages = DEFAULT_PLAN_IMPACT_MESSAGES,
): string {
  const mutating = operations.filter((op) => op.mutating);
  const readOnly = operations.length - mutating.length;

  if (mutating.length === 0) {
    return messages.readOnly(readOnly);
  }

  /*
   * 结构性冲突优先说明：它决定了这份计划根本不会执行。
   * 这时候还去算"影响 3 处"是误导——用户会以为点了批准就会改。
   */
  if (structuralConflictOf(operations)) {
    return messages.structuralConflict();
  }

  const targets = mutating.reduce((sum, op) => sum + affectedTargetsOf(op), 0);
  const base = messages.mutate(targets, mutating.length);
  return readOnly > 0 ? messages.withReadOnly(base, readOnly) : base;
}
