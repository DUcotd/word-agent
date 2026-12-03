/**
 * Anchor Resolver：把"上一次看到的节点"重新定位到"当前文档"。
 *
 * 设计前提（计划 4.4.2）：anchorId 与段落索引都只是线索，不是稳定 ID。
 * 因此解析永远基于**内容特征**重新打分，绝不复用旧索引直接写入。
 */
import {
  AmbiguousAnchorError,
  type AnchorCandidate,
  type AnchorQuery,
  type AnchorResolution,
  type DocumentNode,
  type DocumentSnapshot,
} from "@word-agent/protocol";
import { hashText } from "../hashing.js";
import { neighborIndexMap } from "../snapshot/create.js";
import { similarity } from "./similarity.js";

/** 各维度权重。默认值即计划 4.4.2 的评分维度顺序与相对重要性。 */
export interface AnchorWeights {
  /** 目标文本相似度（精确哈希优先）。 */
  text: number;
  neighborBefore: number;
  neighborAfter: number;
  chapterPath: number;
  style: number;
  page: number;
  /** 原索引接近程度，仅作为弱提示。 */
  index: number;
}

/** 解析器配置。 */
export interface AnchorResolverOptions {
  weights: AnchorWeights;
  /** 最高分必须 ≥ threshold 才允许写入。 */
  threshold: number;
  /** 最高分与次高分差必须 ≥ margin 才认为唯一。 */
  margin: number;
  /** 候选数量上限，避免大文档全量评分。 */
  maxCandidates: number;
}

/** 默认权重：文本占主导，邻居次之，索引只做微弱提示。 */
export const DEFAULT_ANCHOR_WEIGHTS: AnchorWeights = {
  text: 0.45,
  neighborBefore: 0.15,
  neighborAfter: 0.15,
  chapterPath: 0.1,
  style: 0.07,
  page: 0.05,
  index: 0.03,
};

/** 默认阈值：0.72 大致对应"文本高度相似 + 至少一个邻居吻合"。 */
export const DEFAULT_ANCHOR_THRESHOLD = 0.72;

/** 默认分差：低于 0.12 说明两个候选难分伯仲，必须让用户选。 */
export const DEFAULT_ANCHOR_MARGIN = 0.12;

/** 默认候选上限：超过 50 个候选时分数分布已足够区分，再算只是浪费。 */
export const DEFAULT_ANCHOR_MAX_CANDIDATES = 50;

/** 页码维度里"每差一页扣多少"；相差 10 页及以上视为无关。 */
const PAGE_DISTANCE_SCALE = 10;

/**
 * 索引维度里"每差一个位置扣多少"。
 * 50 个位置的差距足以把该维度压到 0：段落索引在有增删时会整体漂移，不能当强信号。
 */
const INDEX_DISTANCE_SCALE = 50;

function clamp01(value: number): number {
  if (!Number.isFinite(value)) {
    return 0;
  }
  return value < 0 ? 0 : value > 1 ? 1 : value;
}

/**
 * 章节路径匹配度：从根开始逐段比较，全等得 1，前缀命中按比例给分（上限 0.9）。
 *
 * 用前缀比例而不是"全等/不等"：章节被重命名或插入新小节时上层章节仍然有效，
 * 这部分信息不应被丢弃；但前缀匹配必须低于全等，否则"放宽"就失去了区分力。
 */
function chapterPathScore(queryPath: string[], nodePath: string[] | undefined): number {
  if (!nodePath || nodePath.length === 0) {
    return queryPath.length === 0 ? 1 : 0;
  }
  if (queryPath.length === 0) {
    return 1;
  }
  const length = Math.min(queryPath.length, nodePath.length);
  let matched = 0;
  for (let i = 0; i < length; i += 1) {
    if (queryPath[i] !== nodePath[i]) {
      break;
    }
    matched += 1;
  }
  if (matched === 0) {
    return 0;
  }
  const fullyEqual =
    matched === queryPath.length && matched === nodePath.length;
  return fullyEqual ? 1 : (matched / Math.max(queryPath.length, nodePath.length)) * 0.9;
}

/**
 * 页码接近度：同页得 1，差 10 页及以上得 0。
 * 页码在文档改动后会整体平移，所以只作加分项，不给高权重。
 */
function pageScore(queryPage: number | undefined, nodePage: number | null): number {
  if (queryPage === undefined || queryPage === null) {
    return 0.5;
  }
  if (nodePage === null) {
    return 0.5;
  }
  return clamp01(1 - Math.abs(queryPage - nodePage) / PAGE_DISTANCE_SCALE);
}

/**
 * 索引接近度：同上，位置漂移是常态。
 * 索引未知时给 0.5 中性分，避免"缺信息"被当成"不匹配"。
 */
function indexScore(queryIndex: number | undefined, nodeIndex: number): number {
  if (queryIndex === undefined) {
    return 0.5;
  }
  return clamp01(1 - Math.abs(queryIndex - nodeIndex) / INDEX_DISTANCE_SCALE);
}

/**
 * 邻居维度打分。
 *
 * 快照里保存了邻居哈希，因此"哈希相等"是精确命中；否则退回到与邻居**原文**的相似度。
 * 邻居原文取同类型相邻节点（与 createSnapshot 的链接口径一致），否则"小节第一段"
 * 的前邻居会永远是标题文字。邻居不存在时记 0：查询方明确说了有邻居，而文档里没有。
 */
function neighborScore(queryText: string | undefined, neighborHash: string | null, neighborText: string): number {
  if (queryText === undefined || queryText === null || queryText.length === 0) {
    // 查询未提供邻居线索时给中性分：缺信息不应被当成不匹配
    return 0.5;
  }
  if (neighborHash !== null && neighborHash === hashText(queryText)) {
    return 1;
  }
  if (neighborText.length === 0) {
    return 0;
  }
  return similarity(queryText, neighborText);
}

/** 单节点打分结果；权重为 0 的维度跳过，便于调用方逐维调参与测试。 */
function scoreNode(
  query: AnchorQuery,
  node: DocumentNode,
  nodeIndex: number,
  nodes: DocumentNode[],
  neighbors: Array<{ before: number | null; after: number | null }>,
  weights: AnchorWeights,
): { score: number; breakdown: Record<string, number> } {
  const breakdown: Record<string, number> = {};

  // 文本维度：精确哈希命中直接给满分，这是最强先验（计划 4.4.2 步骤 2）
  const exactHashMatch = query.targetTextHash.length > 0 && node.textHash === query.targetTextHash;
  breakdown["text"] = exactHashMatch ? 1 : clamp01(similarity(query.targetText, node.text));

  // 邻居取同类型相邻节点（与 createSnapshot 的链接口径一致），
  // 否则"小节第一段"的前邻居会永远是标题文字
  const neighbor = neighbors[nodeIndex] ?? { before: null, after: null };
  const beforeNode = neighbor.before === null ? undefined : nodes[neighbor.before];
  const afterNode = neighbor.after === null ? undefined : nodes[neighbor.after];
  breakdown["neighborBefore"] = neighborScore(
    query.neighborBeforeText,
    node.neighborBeforeHash,
    beforeNode?.text ?? "",
  );
  breakdown["neighborAfter"] = neighborScore(
    query.neighborAfterText,
    node.neighborAfterHash,
    afterNode?.text ?? "",
  );

  breakdown["chapterPath"] = clamp01(chapterPathScore(query.chapterPath ?? [], node.chapterPath));
  breakdown["style"] =
    query.styleId === undefined || query.styleId === null ? 0.5 : node.styleId === query.styleId ? 1 : 0;
  breakdown["page"] = pageScore(query.originalPageIndex, node.pageIndex);
  breakdown["index"] = indexScore(query.originalIndex, nodeIndex);

  // 查询没提供线索的维度不参与归一。
  // 为什么：中性分 0.5 的维度如果也计入权重，即使文本精确命中，
  // 总分也只能到 0.775 左右，永远够不上 0.72 以上的阈值组合，等于把
  // "只给了目标文本"这种最常见的调用判成 not-found。
  // 权重表仍决定"提供了线索时"的相对重要性，语义不变。
  let total = 0;
  let weightSum = 0;
  for (const key of Object.keys(weights) as Array<keyof AnchorWeights>) {
    const weight = weights[key];
    if (!Number.isFinite(weight) || weight <= 0) {
      continue;
    }
    if (!hasEvidence(query, key)) {
      continue;
    }
    total += clamp01(breakdown[key] ?? 0) * weight;
    weightSum += weight;
  }

  // 没有任何维度参与时（极端情况）退回按全权重计分，避免除以 0
  if (weightSum === 0) {
    for (const key of Object.keys(weights) as Array<keyof AnchorWeights>) {
      const weight = weights[key];
      if (!Number.isFinite(weight) || weight <= 0) {
        continue;
      }
      total += clamp01(breakdown[key] ?? 0) * weight;
      weightSum += weight;
    }
  }

  const score = weightSum > 0 ? clamp01(total / weightSum) : 0;
  return { score, breakdown };
}

/**
 * 查询是否对该维度提供了实际证据。
 * 章节路径与文本总是有值（哪怕为空串/空数组），其余维度需要显式提供才算。
 */
function hasEvidence(query: AnchorQuery, key: keyof AnchorWeights): boolean {
  switch (key) {
    case "text":
      return query.targetText.length > 0 || query.targetTextHash.length > 0;
    case "chapterPath":
      return true;
    case "neighborBefore":
      return (query.neighborBeforeText ?? "").length > 0;
    case "neighborAfter":
      return (query.neighborAfterText ?? "").length > 0;
    case "style":
      return query.styleId !== undefined && query.styleId !== null;
    case "page":
      return query.originalPageIndex !== undefined;
    case "index":
      return query.originalIndex !== undefined;
    default:
      return false;
  }
}

/** 候选池筛选结果；relaxations 记录发生了哪些放宽。 */
interface CandidatePool {
  candidates: Array<{ node: DocumentNode; index: number }>;
  relaxations: string[];
}

/**
 * 五步算法第 1 步 + 逐级放宽（INTERFACES 2.2 算法要求 1）。
 *
 * 顺序：章节路径全等 + 类型 → 节点路径以查询为前缀 → 查询路径以节点为前缀 → 仅类型。
 * 每一步都写进 relaxations："放宽后才匹配上"与"直接匹配上"在审计与 UI 提示里含义不同，
 * 不能悄悄降级。
 */
function buildCandidatePool(query: AnchorQuery, snapshot: DocumentSnapshot): CandidatePool {
  const relaxations: string[] = [];
  const typed = snapshot.nodes
    .map((node, index) => ({ node, index }))
    .filter((entry) => entry.node.type === query.nodeType);

  if (typed.length === 0) {
    return { candidates: [], relaxations: ["no-node-of-type"] };
  }

  const queryPath = query.chapterPath ?? [];

  const exact = typed.filter((entry) => {
    const nodePath = entry.node.chapterPath ?? [];
    return (
      nodePath.length === queryPath.length && nodePath.every((segment, i) => segment === queryPath[i])
    );
  });
  if (exact.length > 0) {
    return { candidates: exact, relaxations };
  }

  if (queryPath.length > 0) {
    relaxations.push("chapter-path-exact-miss");

    // 放宽一级：节点路径比查询路径更深（章节内部插入了子小节）
    const prefix = typed.filter((entry) => {
      const nodePath = entry.node.chapterPath ?? [];
      if (nodePath.length <= queryPath.length) {
        return false;
      }
      return queryPath.every((segment, i) => nodePath[i] === segment);
    });
    if (prefix.length > 0) {
      relaxations.push("chapter-path-prefix-match");
      return { candidates: prefix, relaxations };
    }

    // 放宽二级：节点路径比查询路径更浅（章节被下移或合并）
    const ancestor = typed.filter((entry) => {
      const nodePath = entry.node.chapterPath ?? [];
      if (nodePath.length === 0 || nodePath.length >= queryPath.length) {
        return false;
      }
      return nodePath.every((segment, i) => queryPath[i] === segment);
    });
    if (ancestor.length > 0) {
      relaxations.push("chapter-path-ancestor-match");
      return { candidates: ancestor, relaxations };
    }

    relaxations.push("chapter-path-dropped");
  }

  return { candidates: typed, relaxations };
}

/**
 * 判断"版本不一致"能否被内容哈希解释。
 *
 * 计划 5.4 的规则：只有 observedVersion 与 expectedCurrentVersion 不一致
 * **且无法归因于当前事务**时才让旧计划失效。落到解析层就是：目标文本哈希仍能在
 * 快照中找到，说明内容没被外部改动、只是版本号推进了（例如上一事务自己造成的递增），
 * 此时不应判 stale。
 */
function versionMismatchExplainedByHash(query: AnchorQuery, snapshot: DocumentSnapshot): boolean {
  if (query.targetTextHash.length === 0) {
    return false;
  }
  return snapshot.nodes.some((node) => node.textHash === query.targetTextHash);
}

/**
 * Anchor Resolver。
 *
 * 写操作前调用 resolveOrThrow 取当前节点；只读展示用 resolve 看状态。
 * 不要缓存返回的 node —— 下一次写之前必须重新解析（计划 4.4.2 末段）。
 */
export class AnchorResolver {
  readonly options: AnchorResolverOptions;

  constructor(options?: Partial<AnchorResolverOptions>) {
    this.options = {
      weights: { ...DEFAULT_ANCHOR_WEIGHTS, ...(options?.weights ?? {}) },
      threshold: options?.threshold ?? DEFAULT_ANCHOR_THRESHOLD,
      margin: options?.margin ?? DEFAULT_ANCHOR_MARGIN,
      maxCandidates: options?.maxCandidates ?? DEFAULT_ANCHOR_MAX_CANDIDATES,
    };
  }

  /**
   * 只返回解析结果，不抛异常。
   *
   * 判定顺序：stale（版本不一致且哈希解释不了）→ not-found（无候选/低分）
   * → ambiguous（分差不足）→ resolved。stale 优先于其他状态：版本不对时即便分数很高
   * 也不该采信，否则会写进错误的文档状态。
   */
  resolve(query: AnchorQuery, snapshot: DocumentSnapshot): AnchorResolution {
    const pool: CandidatePool = buildCandidatePool(query, snapshot);
    const reasonParts: string[] = [];
    if (pool.relaxations.length > 0) {
      reasonParts.push(`relaxed: ${pool.relaxations.join(", ")}`);
    }

    if (pool.candidates.length === 0) {
      return {
        status: "not-found",
        candidates: [],
        reason: reasonParts.concat("no candidate of requested nodeType").join("; "),
      };
    }

    // 步骤 2：精确哈希命中作为强先验先于加权评分。
    // 为什么必须前置：正文改过标点但结构没动时，加权分可能被邻居/章节维度拉低到阈值下，
    // 明明"逐字一致"却判 not-found；反之若哈希命中多处，仍交给后面的分差逻辑判 ambiguous。
    const exactHashCandidates =
      query.targetTextHash.length > 0
        ? pool.candidates.filter((entry) => entry.node.textHash === query.targetTextHash)
        : [];
    if (exactHashCandidates.length > 0) {
      pool.candidates = exactHashCandidates;
      reasonParts.push("exact-hash-prefilter");
    }

    const nodes = snapshot.nodes;
    const neighbors = neighborIndexMap(nodes);
    const scored: AnchorCandidate[] = pool.candidates.map((entry) => {
      const { score, breakdown } = scoreNode(
        query,
        entry.node,
        entry.index,
        nodes,
        neighbors,
        this.options.weights,
      );
      return { anchorId: entry.node.anchorId, node: entry.node, score, breakdown };
    });

    // 高分优先；同分按 anchorId 稳定排序，保证同一输入永远得到同一结果
    scored.sort((a, b) => {
      if (b.score !== a.score) {
        return b.score - a.score;
      }
      return a.anchorId < b.anchorId ? -1 : a.anchorId > b.anchorId ? 1 : 0;
    });

    const limited = scored.slice(0, Math.max(1, this.options.maxCandidates));
    const best = limited[0]!;
    const second = limited[1];
    const margin = second ? best.score - second.score : best.score;

    const versionMismatch = query.documentVersion !== snapshot.meta.version;
    if (versionMismatch && !versionMismatchExplainedByHash(query, snapshot)) {
      // 版本不一致且快照里根本找不到目标文本 → 文档已被外部改动，旧计划必须失效
      return {
        status: "stale",
        score: best.score,
        margin,
        candidates: limited,
        reason: reasonParts
          .concat(
            `documentVersion mismatch: query=${query.documentVersion} snapshot=${snapshot.meta.version}, target text not found by hash`,
          )
          .join("; "),
      };
    }

    if (best.score < this.options.threshold) {
      return {
        status: "not-found",
        score: best.score,
        margin,
        candidates: limited,
        reason: reasonParts
          .concat(`best score ${best.score.toFixed(3)} below threshold ${this.options.threshold}`)
          .join("; "),
      };
    }

    if (second && margin < this.options.margin) {
      return {
        status: "ambiguous",
        score: best.score,
        margin,
        candidates: limited,
        reason: reasonParts
          .concat(
            `ambiguous: top two candidates differ by ${margin.toFixed(3)} < margin ${this.options.margin} (${best.anchorId} vs ${second.anchorId})`,
          )
          .join("; "),
      };
    }

    const exactHash = query.targetTextHash.length > 0 && best.node.textHash === query.targetTextHash;
    return {
      status: "resolved",
      anchorId: best.anchorId,
      node: best.node,
      score: best.score,
      margin,
      candidates: limited,
      reason: reasonParts
        .concat(
          exactHash
            ? `resolved by exact textHash (score ${best.score.toFixed(3)})`
            : `resolved by weighted similarity (score ${best.score.toFixed(3)})`,
        )
        .join("; "),
    };
  }

  /**
   * 需要写入时必须用这个：未解析成功则抛 AmbiguousAnchorError。
   *
   * 失败关闭（设计原则 3）：只有 status === "resolved" 才返回节点，其余状态一律抛错，
   * 并携带完整 resolution 供 UI 展示候选让用户选择。
   */
  resolveOrThrow(query: AnchorQuery, snapshot: DocumentSnapshot): DocumentNode {
    const resolution = this.resolve(query, snapshot);
    if (resolution.status === "resolved" && resolution.node) {
      return resolution.node;
    }
    throw new AmbiguousAnchorError(
      `Anchor not resolved (${resolution.status}): ${resolution.reason}`,
      resolution,
    );
  }
}
