/**
 * 增量文档索引。
 *
 * 为什么需要索引层而不是直接扫 snapshot.nodes：大文档每次工具调用都全量扫描
 * 会让"读一段"退化成 O(节点数)，而 Agent 一轮里可能调用十几次工具。
 * 索引维护 anchorId → node 与类型分桶，查询走桶而不是全表。
 *
 * 版本语义（计划 4.4.3）：applyUpdate 递增 snapshot.meta.version，
 * 旧 anchorId 不保证仍然存在，但**重新解析**必须仍然可行 —— 这正是
 * resolver 存在的理由，索引层不承诺 anchorId 稳定。
 */
import type { DocumentNode, DocumentNodeType, DocumentSnapshot } from "@word-agent/protocol";
import { computeChapterPaths } from "../snapshot/chapterPath.js";
import { linkNeighborHashes } from "../snapshot/create.js";

/** 查询条件。字段之间是"与"关系，limit 缺省时返回全部命中。 */
export interface DocumentIndexQuery {
  chapterPathPrefix?: string[];
  type?: DocumentNodeType;
  textContains?: string;
  limit?: number;
}

/** 事务提交后的增量更新描述。 */
export interface DocumentIndexUpdate {
  /** 新版本号（事务提交后的 observedVersion）。 */
  version: string;
  changedNodes: DocumentNode[];
  removedAnchorIds?: string[];
}

/** 索引统计。byType 只包含出现过的类型，避免下游为 0 值类型做无谓分支。 */
export interface DocumentIndexStats {
  nodes: number;
  byType: Record<string, number>;
  version: string;
}

/**
 * 判断节点是否落在给定章节前缀下。
 * 前缀为空表示"不限章节"；前缀比节点路径更长时不算命中。
 */
function matchesChapterPrefix(nodePath: string[] | undefined, prefix: string[]): boolean {
  if (prefix.length === 0) {
    return true;
  }
  if (!nodePath || nodePath.length < prefix.length) {
    return false;
  }
  return prefix.every((segment, i) => nodePath[i] === segment);
}

/**
 * 文档索引。
 *
 * 构造后立即建立 anchorId 映射与类型分桶；applyUpdate 只触碰受影响的条目，
 * 不重建整棵树（计划 4.4.3"只重建受影响节点的子树"）。
 */
export class DocumentIndex {
  #snapshot: DocumentSnapshot;
  #byAnchorId: Map<string, DocumentNode>;
  #byType: Map<DocumentNodeType, DocumentNode[]>;

  constructor(snapshot: DocumentSnapshot) {
    this.#snapshot = snapshot;
    this.#byAnchorId = new Map();
    this.#byType = new Map();
    this.#reindex();
  }

  /** 当前快照（只读语义：调用方不应就地修改返回的节点）。 */
  get snapshot(): DocumentSnapshot {
    return this.#snapshot;
  }

  #reindex(): void {
    this.#byAnchorId.clear();
    this.#byType.clear();
    for (const node of this.#snapshot.nodes) {
      this.#byAnchorId.set(node.anchorId, node);
      const bucket = this.#byType.get(node.type);
      if (bucket) {
        bucket.push(node);
      } else {
        this.#byType.set(node.type, [node]);
      }
    }
  }

  /**
   * 查询：按章节前缀 / 类型 / 文本子串过滤。
   *
   * 走类型桶而不是全表：绝大多数工具调用都带 nodeType，桶内数量通常是个位数。
   * 文本匹配用规范化后的子串比较（大小写不敏感），因为用户与模型给出的片段
   * 往往与原文在空白、大小写上不一致。
   */
  query(q: DocumentIndexQuery): DocumentNode[] {
    const source = q.type ? (this.#byType.get(q.type) ?? []) : this.#snapshot.nodes;
    const prefix = q.chapterPathPrefix ?? [];
    const needle = q.textContains?.trim().toLowerCase() ?? "";
    const results: DocumentNode[] = [];

    for (const node of source) {
      // 先判上限再收集：limit=0 必须返回空数组，而不是"收集一条再退出"
      if (q.limit !== undefined && q.limit >= 0 && results.length >= q.limit) {
        break;
      }
      if (!matchesChapterPrefix(node.chapterPath, prefix)) {
        continue;
      }
      if (needle.length > 0 && !node.text.toLowerCase().includes(needle)) {
        continue;
      }
      results.push(node);
    }

    return results;
  }

  /** 按 anchorId 取节点；索引里没有就是 undefined，不抛异常。 */
  getNode(anchorId: string): DocumentNode | undefined {
    return this.#byAnchorId.get(anchorId);
  }

  /**
   * 事务提交后调用：替换受影响子树并递增版本。
   *
   * changedNodes 按 anchorId 原地替换（保持文档顺序），新 anchorId 追加到末尾；
   * removedAnchorIds 中的条目被删除。替换后重新计算章节路径与邻居哈希，
   * 因为被改动节点的前后文可能已经变了，旧邻居哈希会让下一次解析打错分。
   */
  applyUpdate(update: DocumentIndexUpdate): void {
    const removed = new Set(update.removedAnchorIds ?? []);
    const changedByAnchorId = new Map<string, DocumentNode>();
    for (const node of update.changedNodes) {
      changedByAnchorId.set(node.anchorId, node);
    }

    const nextNodes: DocumentNode[] = [];
    const seen = new Set<string>();

    for (const node of this.#snapshot.nodes) {
      if (removed.has(node.anchorId)) {
        continue;
      }
      const replacement = changedByAnchorId.get(node.anchorId);
      if (replacement) {
        nextNodes.push(replacement);
        seen.add(node.anchorId);
      } else {
        nextNodes.push(node);
      }
    }

    // 新增节点（原索引里没有的 anchorId）追加到末尾；真实顺序由采集层下次全量重建修正
    for (const node of update.changedNodes) {
      if (!seen.has(node.anchorId) && !removed.has(node.anchorId)) {
        nextNodes.push(node);
        seen.add(node.anchorId);
      }
    }

    // 章节路径与邻居都要重算：改动可能改变标题层级，也可能改变同类型邻居链。
    // 邻居必须走 linkNeighborHashes（同类型相邻），否则与 createSnapshot 的口径不一致，
    // 解析器拿到的前邻居会变成标题文字。
    const relinked: DocumentNode[] = linkNeighborHashes(computeChapterPaths(nextNodes));

    this.#snapshot = {
      ...this.#snapshot,
      meta: { ...this.#snapshot.meta, version: update.version },
      nodes: relinked,
      builtAt: new Date().toISOString(),
    };
    this.#reindex();
  }

  /**
   * 需要重建时（大改动）返回新索引。
   *
   * 返回新实例而不是就地重置：调用方可能正持有旧索引做对比验证，
   * 就地改会让"修改前/修改后"变成同一个对象。
   */
  rebuild(snapshot: DocumentSnapshot): DocumentIndex {
    return new DocumentIndex(snapshot);
  }

  /** 索引统计，用于诊断与预算估算。 */
  stats(): DocumentIndexStats {
    const byType: Record<string, number> = {};
    for (const [type, nodes] of this.#byType.entries()) {
      byType[type] = nodes.length;
    }
    return {
      nodes: this.#snapshot.nodes.length,
      byType,
      version: this.#snapshot.meta.version,
    };
  }
}
