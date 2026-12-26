/**
 * 计划卡片的"修改对照"。
 *
 * 之前这段逻辑写在组件里，读的是 `op.arguments.newText` / `oldText`——
 * 而真实工具参数叫 `text`，也从来没有 `oldText`。
 * 于是对照区域**一次都没渲染过**，用户点批准前看不到任何具体改动。
 *
 * 抽成纯函数有两个理由：
 * 1. 字段名对不对可以直接在 Node 里断言，不用起 React；
 * 2. "改前"要查文档索引，而索引本身是纯数据。
 */

import type { DocumentNode } from "@word-agent/protocol";

/**
 * 「修改对照」的展示文案端口。
 *
 * 引擎不依赖 addin 的 i18n；默认实现复刻原 zh-CN 文案（行为等价）。
 * addin 的薄包装应传入基于 t() 的消息函数，以保证 en-US 等语言仍然生效。
 */
export interface PlanDiffMessages {
  /** 原 key: planDiff.endOfDocument */
  endOfDocument(): string;
  /** 原 key: planDiff.empty */
  empty(): string;
  /** 原 key: planDiff.selection */
  selection(): string;
  /** 原 key: planDiff.deleteSummary */
  deleteSummary(n: number): string;
}

/** 默认文案：与迁移前 zh-CN 的 t() 输出逐字一致。 */
export const DEFAULT_PLAN_DIFF_MESSAGES: PlanDiffMessages = {
  endOfDocument: () => "（文档末尾）",
  empty: () => "（空）",
  selection: () => "（当前选区）",
  deleteSummary: (n) => `（删除以上 ${n} 段）`,
};

/** 只依赖 getNode：避免把整个 NodeLookup 拖进来。 */
export interface NodeSource {
  getNode(anchorId: string): DocumentNode | undefined;
}

export interface PlanDiff {
  before: string;
  after: string;
}

/** 一次操作在卡片上的展示形态。 */
interface OperationLike {
  tool: string;
  arguments: Record<string, unknown>;
}

/** 删除操作最多展示多少段的原文（再多用户也看不过来）。 */
const MAX_DELETE_PREVIEW = 20;

const SEPARATOR = "\n---\n";

/**
 * 为一份计划生成前后对照。
 *
 * 只对**文本会变**的操作生成对照：
 * - insert_text / replace_selection：有 `text` 参数；
 * - delete_range：没有 text，但被删的原文是用户唯一能核对的东西。
 *
 * 格式类操作（format_text / apply_style / set_paragraph_layout …）没有可读的
 * "前后文本"，硬造一个对照反而误导——那类操作本来就在卡片上列了参数摘要。
 */
export function buildPlanDiff(
  operations: readonly OperationLike[],
  nodes: NodeSource | null,
  selectionText?: string,
  messages: PlanDiffMessages = DEFAULT_PLAN_DIFF_MESSAGES,
): PlanDiff | null {
  const rows: Array<{ before: string; after: string }> = [];

  for (const op of operations) {
    const args = op.arguments ?? {};
    const newText = typeof args.text === "string" ? args.text : null;

    if (newText !== null) {
      const anchorId = typeof args.anchorId === "string" ? args.anchorId : null;
      const target = anchorId ? nodes?.getNode(anchorId) : undefined;

      if (op.tool === "insert_text") {
        /*
         * 插入不删除任何东西：把原文与新文本一起显示，
         * 让用户看出"加在哪一段的什么位置"。
         */
        const before = target?.text ?? (String(args.position) === "end" ? messages.endOfDocument() : "");
        const position = String(args.position ?? "after");
        const after =
          position === "before" ? `${newText}\n${before}` : `${before}\n${newText}`;
        rows.push({ before: before.length > 0 ? before : messages.empty(), after });
        continue;
      }

      // replace_selection 等：原文 → 新文本。
      rows.push({
        before: (op.tool === "replace_selection" ? selectionText : undefined) ?? target?.text ?? messages.selection(),
        after: newText,
      });
      continue;
    }

    if (op.tool === "delete_range") {
      const range = args.range as { startParagraph?: number; endParagraph?: number } | undefined;
      const start = typeof range?.startParagraph === "number" ? range.startParagraph : 0;
      const end = typeof range?.endParagraph === "number" ? range.endParagraph : start;
      const texts: string[] = [];
      for (let i = start; i <= end && texts.length < MAX_DELETE_PREVIEW; i += 1) {
        const node = nodes?.getNode(`p_${i}`);
        if (node) texts.push(node.text);
      }
      if (texts.length > 0) {
        rows.push({ before: texts.join("\n"), after: messages.deleteSummary(texts.length) });
      }
    }
  }

  if (rows.length === 0) return null;
  return {
    before: rows.map((r) => r.before).join(SEPARATOR),
    after: rows.map((r) => r.after).join(SEPARATOR),
  };
}
