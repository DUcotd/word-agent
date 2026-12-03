/**
 * 上下文预算裁剪（计划 4.2.3）。
 *
 * 裁剪顺序是**产品语义**，不是实现细节：选区是用户当下关注的内容，当前章节次之，
 * 搜索结果再次之，全文摘要最后。反过来的话，模型会先看到摘要再看到选区，
 * 容易忽略用户真正选中的那一段。
 */

/** 预算输入。各字段可为空，表示该来源没有内容。 */
export interface BudgetInput {
  selection?: string;
  currentChapter?: string;
  searchHits?: string[];
  fullSummary?: string;
  maxChars: number;
}

/** 预算输出。parts 按优先级顺序排列，droppedSources 记录被完全丢弃的来源。 */
export interface BudgetOutput {
  parts: Array<{ source: "selection" | "chapter" | "search" | "summary"; text: string }>;
  truncated: boolean;
  droppedSources: string[];
}

/** 搜索结果之间的分隔符：用可读分隔而不是空串，模型才能分辨是几条命中。 */
const SEARCH_HIT_SEPARATOR = "\n---\n";

/**
 * 截断标记。
 * 显式告诉模型"这里被截断了"，比静默截断更安全：模型不会把半句话当成完整内容去改写。
 */
const ELLIPSIS = "…";

/** 按字符预算裁剪单段文本；不足预算时原样返回。 */
function clip(text: string, budget: number): { text: string; truncated: boolean } {
  if (budget <= 0) {
    return { text: "", truncated: text.length > 0 };
  }
  if (text.length <= budget) {
    return { text, truncated: false };
  }
  if (budget <= ELLIPSIS.length) {
    return { text: ELLIPSIS.slice(0, budget), truncated: true };
  }
  return { text: text.slice(0, budget - ELLIPSIS.length) + ELLIPSIS, truncated: true };
}

/**
 * 按优先级分配预算并裁剪。
 *
 * 分配策略：高优先级来源先拿满，剩余预算再给下一个来源；
 * 一旦预算耗尽，后续来源整体丢弃并记入 droppedSources。
 * 不做"每源均分"——均分会把选区截断成半句，反而破坏最关键的信息。
 */
export function budgetContext(input: BudgetInput): BudgetOutput {
  const parts: BudgetOutput["parts"] = [];
  const droppedSources: string[] = [];
  let truncated = false;

  // 预算非正数或非有限值时，一切都要被裁掉；用 0 兜底而不是 NaN，避免后续比较失效
  let remaining = Number.isFinite(input.maxChars) && input.maxChars > 0 ? Math.floor(input.maxChars) : 0;

  const consume = (source: BudgetOutput["parts"][number]["source"], text: string | undefined): void => {
    if (text === undefined || text.length === 0) {
      return;
    }
    if (remaining <= 0) {
      droppedSources.push(source);
      truncated = true;
      return;
    }
    const clipped = clip(text, remaining);
    if (clipped.text.length > 0) {
      parts.push({ source, text: clipped.text });
      remaining -= clipped.text.length;
    } else {
      droppedSources.push(source);
    }
    if (clipped.truncated) {
      truncated = true;
    }
  };

  consume("selection", input.selection);
  consume("chapter", input.currentChapter);

  // 搜索结果作为整体占用一个来源槽位：先拼接再裁剪，避免"只保留半条命中"这种无意义状态
  const hits = (input.searchHits ?? []).filter((hit) => hit.length > 0);
  if (hits.length > 0) {
    consume("search", hits.join(SEARCH_HIT_SEPARATOR));
  }

  consume("summary", input.fullSummary);

  return { parts, truncated, droppedSources };
}
