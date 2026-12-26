/**
 * 全文检索的匹配与排序。
 *
 * 为什么不能只用 `text.includes(query)`：
 * 模型很自然地会写"研究方法 访谈"这种多词查询，而原文里是
 * "本文采用访谈法收集资料，研究方法上参考了…"——两个词都在，却不相邻。
 * 精确子串匹配返回 0 条，模型据此得出"文档里没有这部分内容"的结论，
 * 然后开始凭印象编造。这是"AI 看起来找不到东西"最常见的原因。
 *
 * 同时还处理两件中文排版里高频出现的事：
 * - 全角/半角混用（`（` vs `(`、`１` vs `1`）——Word 文档里非常常见；
 * - 字间插入空格（两端对齐后复制出来的文本常带），"研 究 方 法"要能匹配"研究方法"。
 *
 * 不做的事：不做同义词扩展、不做拼音匹配。那两类都需要词表或模型，
 * 而这里的失败模式是"漏检"，用更宽的规则补比用更复杂的规则猜更可靠。
 */

/**
 * 归一化：NFKC（全角转半角）+ 小写 + 去零宽 + 压缩空白。
 *
 * NFKC 会把 `（` → `(`、`１` → `1`、`ｱ` → `ア`，
 * 这些在从 PDF 复制或中文输入法下产生的文本里非常常见。
 */
export function normalizeForSearch(text: string, caseSensitive = false): string {
  const normalized = text
    .normalize("NFKC")
    .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u2064\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
  // 中文没有大小写，但英文查询（工具名、缩写）需要区分时不能强行小写。
  return caseSensitive ? normalized : normalized.toLowerCase();
}

/**
 * 把查询切成词。
 *
 * 中文没有空格分词，所以除了空白，还要按标点切。
 * 单字词保留（"税"这种查询有实际意义），但会被排序规则压低——
 * 单字命中几乎必然很多，不该排在长词命中前面。
 */
export function tokenizeQuery(query: string, caseSensitive = false): string[] {
  const normalized = normalizeForSearch(query, caseSensitive);
  if (normalized.length === 0) return [];
  const tokens = normalized
    .split(/[\s,，。;；:：!！?？、|/\\()（）\[\]【】"'“”‘’]+/)
    .map((t) => t.trim())
    .filter((t) => t.length > 0);
  // 去重但保序：重复词只会抬高同一个节点的分数，没有意义。
  return [...new Set(tokens)];
}

/** 把归一化后的文本再压一遍空白，用于"字间插空格"的宽松匹配。 */
function squeeze(text: string): string {
  return text.replace(/\s+/g, "");
}

export interface SearchableNode {
  anchorId: string;
  text: string;
  type?: string;
  chapterPath?: string[];
  styleId?: string;
}

/**
 * `nodeTypeSchema` 枚举里存在、但**索引从不产出**的节点类型。
 *
 * 枚举是协议层的完整定义；索引只产出现阶段能读到的类型
 * （paragraph / heading / table / cell / field / bookmark / section）。
 *
 * 模型按 nodeType=equation 查会得到 0 条，然后断定"文档没有公式"——
 * 而真相是这个类型根本不在索引里。所以零命中时必须给出替代方案，
 * 而不是让模型把"没索引"当成"不存在"。
 */
export const UNINDEXED_NODE_TYPES: ReadonlyMap<string, string> = new Map([
  ["equation", "索引不含公式节点。查公式请用 get_omaths 工具。"],
  ["image", "索引不含图片节点。图片信息目前只能通过导出的 PDF 页面分析获得。"],
  ["revision", "索引不含修订节点。修订相关操作请用 Word 的「审阅」面板。"],
]);

/** 某个 nodeType 的替代查询建议；不是未索引类型时返回 null。 */
export function nodeTypeHintOf(nodeType: string | null | undefined): string | null {
  if (!nodeType) return null;
  return UNINDEXED_NODE_TYPES.get(nodeType) ?? null;
}

export interface SearchHit<T extends SearchableNode = SearchableNode> {
  node: T;
  /** 排序分：越高越相关。不对外承诺具体量纲，只保证单调性。 */
  score: number;
  /** 命中的词，便于 UI 与模型判断"为什么这条被选中"。 */
  matchedTokens: string[];
}

/**
 * 在节点集合里检索。
 *
 * 匹配规则：**所有词都出现**（AND），而不是任一词出现（OR）。
 * OR 会让"研究方法 访谈"把全篇提到"研究"的段落都召回，噪声太大；
 * 而 AND 的漏检风险由"逐词归一化 + 去空格匹配"来补偿。
 */
export function searchNodes<T extends SearchableNode>(
  nodes: readonly T[],
  query: string,
  limit = 20,
  options: { caseSensitive?: boolean } = {},
): SearchHit<T>[] {
  const caseSensitive = options.caseSensitive === true;
  const tokens = tokenizeQuery(query, caseSensitive);
  if (tokens.length === 0) return [];

  const hits: SearchHit<T>[] = [];
  for (const node of nodes) {
    const haystack = normalizeForSearch(node.text, caseSensitive);
    if (haystack.length === 0) continue;
    const squeezed = squeeze(haystack);

    let matched = 0;
    for (const token of tokens) {
      // 两种形态都要试：原文直接包含，或去掉空格后包含（应对字间插空格）。
      if (haystack.includes(token) || squeezed.includes(squeeze(token))) matched += 1;
    }
    // AND 语义：少一个词就不算命中。
    if (matched < tokens.length) continue;

    /*
     * 打分：
     * - 完整查询原样出现的最高（说明是原话，不是零散命中）；
     * - 其次看覆盖的词数与词的"信息量"（长词比单字更有区分度）；
     * - 再按文本长度归一，短段落更可能是精确目标。
     */
    const phrase = normalizeForSearch(query, caseSensitive);
    const exactBonus = haystack.includes(phrase) ? 100 : 0;
    const tokenWeight = tokens.reduce((sum, t) => sum + t.length, 0);
    const density = tokenWeight / Math.max(1, haystack.length);
    hits.push({ node, score: exactBonus + tokenWeight * 10 + density, matchedTokens: tokens });
  }

  hits.sort((a, b) => b.score - a.score);
  return hits.slice(0, Math.max(0, limit));
}
