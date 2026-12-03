/**
 * 快照构建与邻居链接。
 *
 * 快照是锚点解析与验证的共同事实来源，因此这里承担三件"补全"职责：
 * 计算章节路径、补全邻居哈希、在调用方未提供文档指纹时算一个。
 * 这些字段若留给调用方各自填，跨模块就会不一致，锚点解析与验证结论会互相矛盾。
 */
import type {
  DocumentNode,
  DocumentSnapshot,
  PageInfo,
  ReferenceEntry,
  SectionInfo,
  StyleInfo,
} from "@word-agent/protocol";
import { documentFingerprint, hashText } from "../hashing.js";
import { computeChapterPaths } from "./chapterPath.js";

/** createSnapshot 的入参：邻居哈希与章节路径可省略，其余字段必须由采集层给出。 */
export interface CreateSnapshotInput {
  meta: DocumentSnapshot["meta"];
  nodes: Array<
    Omit<DocumentNode, "neighborBeforeHash" | "neighborAfterHash" | "chapterPath"> &
      Partial<Pick<DocumentNode, "neighborBeforeHash" | "neighborAfterHash" | "chapterPath">>
  >;
  sections?: SectionInfo[];
  styles?: StyleInfo[];
  pages?: PageInfo[];
  references?: ReferenceEntry[];
}

/**
 * 按**同类型相邻**规则补全邻居哈希。
 *
 * 为什么不是扁平相邻：每个小节的第一段前面都是标题，扁平规则会让这一段的
 * "前邻居"永远是标题文字，用户说"上一段"时匹配不上，锚点解析出现系统性误判。
 * 用户口中的邻居是"上一个同类内容块"，因此这里按类型各自成链。
 *
 * 就地返回新数组：快照不可变，调用方可能持有旧引用做前后对比。
 */
export function linkNeighborHashes(nodes: DocumentNode[]): DocumentNode[] {
  const lastIndexByType = new Map<string, number>();
  const beforeIndex = new Array<number | null>(nodes.length).fill(null);

  for (let i = 0; i < nodes.length; i += 1) {
    const type = nodes[i]!.type;
    const previous = lastIndexByType.get(type);
    beforeIndex[i] = previous === undefined ? null : previous;
    lastIndexByType.set(type, i);
  }

  const afterIndex = new Array<number | null>(nodes.length).fill(null);
  lastIndexByType.clear();
  for (let i = nodes.length - 1; i >= 0; i -= 1) {
    const type = nodes[i]!.type;
    const next = lastIndexByType.get(type);
    afterIndex[i] = next === undefined ? null : next;
    lastIndexByType.set(type, i);
  }

  return nodes.map((node, i) => {
    const before = beforeIndex[i];
    const after = afterIndex[i];
    return {
      ...node,
      neighborBeforeHash: before === null || before === undefined ? null : nodes[before]!.textHash,
      neighborAfterHash: after === null || after === undefined ? null : nodes[after]!.textHash,
    };
  });
}

/**
 * 计算同类型邻居在节点数组中的下标。
 * 解析器打分时要用邻居原文与查询文本比较，因此需要下标而不是哈希。
 */
export function neighborIndexMap(nodes: DocumentNode[]): Array<{ before: number | null; after: number | null }> {
  const lastIndexByType = new Map<string, number>();
  const before = new Array<number | null>(nodes.length).fill(null);
  for (let i = 0; i < nodes.length; i += 1) {
    const type = nodes[i]!.type;
    const previous = lastIndexByType.get(type);
    before[i] = previous === undefined ? null : previous;
    lastIndexByType.set(type, i);
  }

  const after = new Array<number | null>(nodes.length).fill(null);
  lastIndexByType.clear();
  for (let i = nodes.length - 1; i >= 0; i -= 1) {
    const type = nodes[i]!.type;
    const next = lastIndexByType.get(type);
    after[i] = next === undefined ? null : next;
    lastIndexByType.set(type, i);
  }

  return nodes.map((_, i) => ({ before: before[i]!, after: after[i]! }));
}

/**
 * 从扁平节点列表构建快照：计算 chapterPath、补全 neighborBeforeHash/neighborAfterHash。
 *
 * 纯函数：返回新对象，不修改入参节点。
 */
export function createSnapshot(input: CreateSnapshotInput): DocumentSnapshot {
  const styles = input.styles ?? [];

  // 先补齐 textHash，再算邻居哈希，避免邻居引用到"未经规范化"的旧哈希
  const withHashes: DocumentNode[] = input.nodes.map((node) => ({
    ...node,
    textHash: node.textHash && node.textHash.length > 0 ? node.textHash : hashText(node.text),
    neighborBeforeHash: node.neighborBeforeHash ?? null,
    neighborAfterHash: node.neighborAfterHash ?? null,
    chapterPath: node.chapterPath,
  }));

  const withPaths = computeChapterPaths(withHashes);

  // 调用方显式给出的邻居哈希优先保留（跨片段构建时它可能指向片段外的节点）
  const linked = linkNeighborHashes(withPaths);
  const nodes: DocumentNode[] = linked.map((node, index) => ({
    ...node,
    neighborBeforeHash: withPaths[index]!.neighborBeforeHash ?? node.neighborBeforeHash,
    neighborAfterHash: withPaths[index]!.neighborAfterHash ?? node.neighborAfterHash,
  }));

  const meta = { ...input.meta };
  if (!meta.hash || meta.hash.length === 0) {
    meta.hash = documentFingerprint({
      nodeCount: nodes.length,
      firstTextHash: nodes.length > 0 ? nodes[0]!.textHash : hashText(""),
      lastTextHash: nodes.length > 0 ? nodes[nodes.length - 1]!.textHash : hashText(""),
      styleIds: styles.map((style) => style.styleId),
    });
  }

  return {
    meta,
    sections: input.sections ?? [],
    nodes,
    styles,
    pages: input.pages ?? [],
    references: input.references ?? [],
    builtAt: new Date().toISOString(),
  };
}
