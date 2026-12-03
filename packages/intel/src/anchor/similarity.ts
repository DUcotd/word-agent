/**
 * 文本相似度：归一化 Levenshtein 编辑距离。
 *
 * 为什么不用现成的字符串相似度库：intel 必须零依赖、跨运行时，且锚点解析需要
 * 可解释的 0..1 分值（写进 breakdown 供 UI 与日志审计）。
 */
import { normalizeText } from "../hashing.js";

/**
 * 参与比较的最大字符数。
 * 512 个码点的 DP 表是 512×512 ≈ 26 万次内层循环，单次比较在毫秒级；
 * 再长的话大文档全量评分会让解析退化成秒级，而锚点判定并不需要长尾差异。
 */
export const SIMILARITY_MAX_CHARS = 512;

/** 截断时保留尾部的比例：Word 段落的分歧常常出现在末尾（编号、标点、补充说明）。 */
const TAIL_RATIO = 0.25;

/**
 * 长文本截断：保留头部 75% 与尾部 25%。
 * 只截头部会丢掉"段尾被追加一句"这类最常见的修改，导致相似度虚高。
 */
function truncateForComparison(text: string): string {
  if (text.length <= SIMILARITY_MAX_CHARS) {
    return text;
  }
  const tailLength = Math.floor(SIMILARITY_MAX_CHARS * TAIL_RATIO);
  const headLength = SIMILARITY_MAX_CHARS - tailLength;
  return text.slice(0, headLength) + text.slice(text.length - tailLength);
}

/**
 * 两行滚动数组的 Levenshtein 距离。
 * 不做完整 DP 矩阵：相似度只需要距离值，不需要回溯路径。
 */
function levenshtein(a: string, b: string): number {
  if (a === b) {
    return 0;
  }
  if (a.length === 0) {
    return b.length;
  }
  if (b.length === 0) {
    return a.length;
  }
  // 让 b 是较短的一行，滚动数组只分配一次
  if (a.length < b.length) {
    const swap = a;
    a = b;
    b = swap;
  }
  const bLength = b.length;
  let previous = new Array<number>(bLength + 1);
  let current = new Array<number>(bLength + 1);
  for (let j = 0; j <= bLength; j += 1) {
    previous[j] = j;
  }
  for (let i = 1; i <= a.length; i += 1) {
    current[0] = i;
    const aCode = a.charCodeAt(i - 1);
    for (let j = 1; j <= bLength; j += 1) {
      const cost = aCode === b.charCodeAt(j - 1) ? 0 : 1;
      const deletion = previous[j]! + 1;
      const insertion = current[j - 1]! + 1;
      const substitution = previous[j - 1]! + cost;
      current[j] = deletion < insertion ? (deletion < substitution ? deletion : substitution) : insertion < substitution ? insertion : substitution;
    }
    const swap = previous;
    previous = current;
    current = swap;
  }
  return previous[bLength]!;
}

/**
 * 归一化编辑距离相似度，0..1。用于文本/邻居比较。
 *
 * 1 表示完全相同（规范化后），0 表示毫无公共前缀可言（如一方为空）。
 * 内部先做 normalizeText：Word 的零宽字符与空白差异不应拉低"同一段文字"的相似度。
 */
export function similarity(a: string, b: string): number {
  const left = truncateForComparison(normalizeText(a));
  const right = truncateForComparison(normalizeText(b));
  if (left.length === 0 && right.length === 0) {
    return 1;
  }
  if (left.length === 0 || right.length === 0) {
    return 0;
  }
  if (left === right) {
    return 1;
  }
  const distance = levenshtein(left, right);
  const longest = Math.max(left.length, right.length);
  const score = 1 - distance / longest;
  return score < 0 ? 0 : score > 1 ? 1 : score;
}
