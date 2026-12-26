/**
 * 文档会话、身份绑定与 Document Intelligence 数据结构。
 *
 * 关键约束（见 development-plan.md 3.3 / 4.4 / 4.9）：
 * - OfficeDocumentSession 始终存在，是基础编辑的前提；
 * - ComDocumentBinding 是**可选**的，只影响 COM 专属工具；
 * - anchorId 只是线索，不是稳定 ID，写入前必须重新解析。
 */

export interface OfficeDocumentSession {
  sessionId: string;
  officeDocumentId: string;
  /** 内容指纹，随修改更新。 */
  documentHash: string;
  /** 当前任务开始时的版本。 */
  baseVersion: string;
  /** 当前事务预期的版本。 */
  expectedCurrentVersion: string;
  /** 每次读回的实际版本。 */
  observedVersion: string;
  fullName: string | null;
  readOnly: boolean;
  lastValidatedAt: string;
}

export type ComBindingStatus = "unbound" | "bound" | "ambiguous" | "unavailable";

export interface ComDocumentBinding {
  status: ComBindingStatus;
  documentId?: string;
  windowHwnd?: string;
  fullName?: string | null;
  bindingMethod?: "path" | "fingerprint" | "user-confirmed" | "bookmark-opt-in";
  lastValidatedAt?: string;
  error?: string;
  /** 多候选时返回，供 UI 让用户选择。 */
  candidates?: ComDocumentCandidate[];
}

export interface ComDocumentCandidate {
  documentId: string;
  fullName: string | null;
  windowHwnd?: string;
  wordInstanceId: string;
  paragraphCount?: number;
  /** 内容指纹，用于与 Office.js 侧比对。 */
  fingerprint?: string;
  saved: boolean;
  readOnly: boolean;
}

export type DocumentNodeType =
  | "heading"
  | "paragraph"
  | "table"
  | "cell"
  | "equation"
  | "image"
  | "field"
  | "bookmark"
  | "revision"
  | "section";

export interface DocumentNode {
  /** 内部锚点提示，不是永久稳定 ID。 */
  anchorId: string;
  type: DocumentNodeType;
  parentId: string | null;
  text: string;
  textHash: string;
  styleId: string | null;
  outlineLevel: number | null;
  pageIndex: number | null;
  neighborBeforeHash: string | null;
  neighborAfterHash: string | null;
  formatSnapshot: Record<string, unknown>;
  version: number;
  /** 章节路径，例如 ["第二章", "2.3 研究方法"]。 */
  chapterPath?: string[];
}

export interface DocumentSnapshot {
  meta: {
    documentId: string;
    sessionId: string;
    hash: string;
    version: string;
    fullName: string | null;
  };
  sections: SectionInfo[];
  nodes: DocumentNode[];
  styles: StyleInfo[];
  pages: PageInfo[];
  references: ReferenceEntry[];
  builtAt: string;
}

export interface SectionInfo {
  sectionId: string;
  index: number;
  pageWidth: number | null;
  pageHeight: number | null;
  margins: { top: number; right: number; bottom: number; left: number } | null;
  orientation: "portrait" | "landscape" | "unknown";
  startType?: string;
}

export interface StyleInfo {
  styleId: string;
  name: string;
  type: "paragraph" | "character" | "table" | "list";
  baseStyleId: string | null;
  /** 继承链，从根到自身。 */
  baseStyleChain: string[];
  builtIn: boolean;
  fontSnapshot?: Record<string, unknown>;
  paragraphSnapshot?: Record<string, unknown>;
}

export interface PageInfo {
  index: number;
  width: number | null;
  height: number | null;
  /** 页面 API 不可用时为 null。 */
  source: "word-api" | "pdf" | "com" | "unavailable";
}

export interface ReferenceEntry {
  kind: "citation" | "crossref" | "toc" | "footnote" | "endnote" | "bibliography";
  anchorId: string;
  text: string;
}

/**
 * 只读节点查询能力：内核与工具读文档时只依赖这两个方法。
 * 放在 protocol 是因为它描述的是文档索引契约，而不是某个包（如已删除的 EditPipeline）的内部端口。
 */
export interface NodeQuery {
  chapterPathPrefix?: string[];
  type?: DocumentNodeType;
  textContains?: string;
  limit?: number;
}

export interface NodeLookup {
  getNode(anchorId: string): DocumentNode | undefined;
  query(q: NodeQuery): DocumentNode[];
}

/** Anchor 解析输入。所有字段都是**线索**，不是主键。 */
export interface AnchorQuery {
  anchorIdHint?: string;
  chapterPath: string[];
  nodeType: DocumentNodeType;
  targetText: string;
  targetTextHash: string;
  neighborBeforeText?: string;
  neighborAfterText?: string;
  styleId?: string;
  originalPageIndex?: number;
  originalIndex?: number;
  documentVersion: string;
}

export interface AnchorCandidate {
  anchorId: string;
  node: DocumentNode;
  score: number;
  breakdown: Record<string, number>;
}

export interface AnchorResolution {
  status: "resolved" | "ambiguous" | "not-found" | "stale";
  anchorId?: string;
  node?: DocumentNode;
  score?: number;
  /** 最高分与次高分的差值，用于唯一性判定。 */
  margin?: number;
  candidates: AnchorCandidate[];
  reason: string;
}

export class AmbiguousAnchorError extends Error {
  readonly code = "AmbiguousAnchor";
  constructor(
    message: string,
    readonly resolution: AnchorResolution,
  ) {
    super(message);
    this.name = "AmbiguousAnchorError";
  }
}
