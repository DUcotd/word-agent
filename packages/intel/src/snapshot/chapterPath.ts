/**
 * 章节路径计算。
 *
 * 章节路径是 Anchor Resolver 的第一级筛选条件（计划 4.4.2 步骤 1）。
 * 它必须是**文档结构推导出来的**，而不是调用方给的提示，否则放宽逻辑无从谈起。
 */
import type { DocumentNode } from "@word-agent/protocol";

/** heading 类型节点的默认大纲级别：标题就是大纲级别本身。 */
function headingLevel(node: DocumentNode): number {
  if (node.outlineLevel !== null && node.outlineLevel > 0) {
    return node.outlineLevel;
  }
  return 1;
}

/**
 * 判断节点是否构成新的章节起点。
 *
 * 只看 heading 类型与 outlineLevel：正文段落即使样式名带"标题"也不应改变章节路径，
 * 因为那是格式错误而不是结构事实，拿它做导航会把锚点引到错误的位置。
 */
function isHeading(node: DocumentNode): boolean {
  return node.type === "heading";
}

/**
 * 依据 heading 层级计算每个节点的章节路径。
 *
 * 返回新数组，不修改入参：快照是不可变数据，就地改会让上一次解析的结果跟着变。
 * 标题之前的节点（如封面、目录）chapterPath 为空数组，表示"不在任何章节内"。
 */
export function computeChapterPaths(nodes: DocumentNode[]): DocumentNode[] {
  /** 栈内元素的下标就是层级 - 1，标题文字即路径分段。 */
  const stack: Array<{ level: number; title: string }> = [];
  const result: DocumentNode[] = [];

  for (const node of nodes) {
    if (isHeading(node)) {
      const level = headingLevel(node);
      // 同级或更高级标题出现时，先弹出所有 >= 该层级的旧标题
      while (stack.length > 0 && stack[stack.length - 1]!.level >= level) {
        stack.pop();
      }
      stack.push({ level, title: node.text.trim() });
      result.push({ ...node, chapterPath: stack.map((entry) => entry.title) });
      continue;
    }
    result.push({ ...node, chapterPath: stack.map((entry) => entry.title) });
  }

  return result;
}
