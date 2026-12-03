/**
 * 工具层需要的所有外部能力端口。
 *
 * 为什么用结构化接口而不是 import 具体实现：
 * 1. engine/tools 是纯逻辑包，不能依赖 @word-agent/intel 的具体类，否则并行开发会互相阻塞；
 * 2. 只要真实实现满足这里的形状就能直接注入（TypeScript 结构化类型），不需要适配层；
 * 3. 测试可以用最小 fake 覆盖，而不必构造整个文档索引。
 *
 * 所有端口方法都返回 ToolResult 而不是抛异常：错误码（CapabilityMissing / UnknownResult 等）
 * 是上层路由与事务协调的判断依据，必须出现在返回值里而不是异常栈里。
 */

import type {
  AnchorQuery,
  CapabilityId,
  CapabilityMatrix,
  DocumentNode,
  DocumentNodeType,
  DocumentSnapshot,
  JsonSchema,
  OfficeDocumentSession,
  ToolResult,
} from "@word-agent/protocol";

// ---------------------------------------------------------------------------
// 文档索引与锚点解析（对应 INTERFACES.md 2.4 / 2.2 的最小可用子集）
// ---------------------------------------------------------------------------

/** 节点查询条件，与 DocumentIndex.query 的参数形状一致。 */
export interface NodeQuery {
  chapterPathPrefix?: string[];
  type?: DocumentNodeType;
  textContains?: string;
  limit?: number;
}

/** 只读节点查询能力：工具读文档时只依赖这两个方法。 */
export interface NodeLookup {
  getNode(anchorId: string): DocumentNode | undefined;
  query(q: NodeQuery): DocumentNode[];
}

/**
 * 锚点解析能力。
 *
 * 只声明 resolveOrThrow：写工具必须“解析不出来就拒绝写入”，
 * 让调用方拿到 not-found/ambiguous 结果再自己决定是否继续，正是锚点漂移的根源。
 */
export interface AnchorPort {
  resolveOrThrow(query: AnchorQuery, snapshot: DocumentSnapshot): DocumentNode;
}

// ---------------------------------------------------------------------------
// 适配器端口
// ---------------------------------------------------------------------------

/** 所有端口共享的调用选项。 */
export interface PortCallOptions {
  /** true 时只计算将要发生的修改，不写入文档。 */
  dryRun?: boolean;
  /** 取消信号：Word 无响应时必须能中断，而不是等到超时。 */
  signal?: AbortSignal;
}

/** 写操作统一的结果载荷：让事务层知道改了什么、怎么撤销。 */
export interface WriteOutcome {
  changedAnchorIds: string[];
  undoToken?: string;
  /** dryRun 时返回的预览描述（人类可读），不写入文档。 */
  preview?: string;
  warnings?: string[];
}

export interface DocumentInfo {
  title: string;
  paragraphCount: number;
  wordCount: number;
  fullName: string | null;
  readOnly: boolean;
  sectionCount: number;
  version: string;
}

export interface OutlineEntry {
  anchorId: string;
  text: string;
  outlineLevel: number;
  pageIndex: number | null;
  chapterPath: string[];
}

export interface ParagraphRecord {
  anchorId: string;
  index: number;
  text: string;
  textHash: string;
  styleId: string | null;
  outlineLevel: number | null;
  pageIndex: number | null;
  format?: Record<string, unknown>;
}

export interface NodeDetail extends ParagraphRecord {
  type: DocumentNodeType;
  parentId: string | null;
  neighborBeforeHash: string | null;
  neighborAfterHash: string | null;
  ooxml?: string;
}

export interface SearchHit {
  anchorId: string;
  text: string;
  chapterPath: string[];
  /** 命中位置前后的上下文，供模型判断是否为目标。 */
  contextBefore: string;
  contextAfter: string;
}

export interface SelectionInfo {
  text: string;
  isEmpty: boolean;
  /** 选区所在段落；多段选区时为起始段落。 */
  startAnchorId: string | null;
  paragraphAnchorIds: string[];
  pageIndex: number | null;
}

export interface CitationScanResult {
  citations: Array<{ anchorId: string; text: string; pattern: string }>;
  bibliographyAnchorIds: string[];
  /** 保护区域提示：参考文献区默认不得被上标等操作修改。 */
  protectedAnchorIds: string[];
}

export interface TableInspection {
  anchorId: string;
  rows: Array<{
    rowIndex: number;
    cellCount: number;
    allowBreakAcrossPages: boolean | null;
    heightPt: number | null;
  }>;
  columnCount: number;
  styleId: string | null;
}

export interface LayoutInspection {
  anchorId: string;
  pageBreakBefore: boolean | null;
  keepWithNext: boolean | null;
  keepLinesTogether: boolean | null;
  widowControl: boolean | null;
  /** 原始 OOXML 片段，用于解释“为什么这一页断了”。 */
  ooxml?: string;
}

export interface PageCountInfo {
  pageCount: number;
  source: "word-api" | "pdf" | "com" | "unavailable";
}

export interface PageOfNodeInfo {
  anchorId: string;
  pageIndex: number | null;
  source: "word-api" | "pdf" | "com" | "unavailable";
}

export interface RangeInformation {
  anchorId: string;
  pageNumber: number | null;
  verticalPosition: number | null;
  horizontalPosition: number | null;
  /** COM 对不可见范围可能返回 -1，这里显式标注而不是伪装成有效值。 */
  visible: boolean;
}

export interface OMathInfo {
  anchorId: string;
  /** 规范化后的 OMML / OMath 文本。 */
  xml: string;
  linearText: string | null;
}

export interface PdfExportResult {
  filePath: string;
  byteSize: number;
  pageCount: number | null;
  /** 导出方式：Word 原生 > COM > LibreOffice（仅降级，需在报告里标注）。 */
  renderer: "officejs" | "com" | "libreoffice";
}

export interface PageGap {
  pageIndex: number;
  pageHeight: number;
  contentBottom: number;
  gapPt: number;
  /** 留白分类；"reasonable" 表示合理留白（封面、章节末页），不应被“修复”。 */
  category: "paragraph-pagination" | "table-row-split" | "floating-object" | "section-break" | "style-inheritance" | "reasonable" | "unknown";
}

export interface PageGapReport {
  pages: PageGap[];
  pageCount: number;
  renderer: "officejs" | "com" | "libreoffice";
}

/** Office.js 适配器：基础编辑、选区、样式、引用上标的唯一通道。 */
export interface OfficeJsPort {
  getDocumentInfo(options?: PortCallOptions): Promise<ToolResult<DocumentInfo>>;
  getOutline(input: { maxDepth?: number }, options?: PortCallOptions): Promise<ToolResult<OutlineEntry[]>>;
  readParagraphs(
    input: { range?: { startParagraph?: number; endParagraph?: number; anchorId?: string }; includeFormat?: boolean; limit?: number },
    options?: PortCallOptions,
  ): Promise<ToolResult<ParagraphRecord[]>>;
  readNode(input: { anchorId: string; includeOoxml?: boolean }, options?: PortCallOptions): Promise<ToolResult<NodeDetail>>;
  searchText(
    input: { query: string; chapterPath?: string[]; nodeType?: DocumentNodeType; caseSensitive?: boolean; limit?: number },
    options?: PortCallOptions,
  ): Promise<ToolResult<SearchHit[]>>;
  getSelection(options?: PortCallOptions): Promise<ToolResult<SelectionInfo>>;
  getPageCount(options?: PortCallOptions): Promise<ToolResult<PageCountInfo>>;
  getPageOfNode(input: { anchorId: string }, options?: PortCallOptions): Promise<ToolResult<PageOfNodeInfo>>;
  inspectTable(input: { anchorId: string }, options?: PortCallOptions): Promise<ToolResult<TableInspection>>;
  scanCitations(
    input: { includeBibliography?: boolean; pattern?: string },
    options?: PortCallOptions,
  ): Promise<ToolResult<CitationScanResult>>;
  replaceSelection(input: { text: string; preserveFormatting?: boolean }, options?: PortCallOptions): Promise<ToolResult<WriteOutcome>>;
  insertText(
    input: { text: string; position: "before" | "after" | "end"; anchorId?: string },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  deleteRange(
    input: { range: { startParagraph?: number; endParagraph?: number; anchorId?: string } },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  formatText(
    input: { anchorIds: string[]; format: Record<string, unknown> },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  formatParagraph(
    input: { anchorIds: string[]; format: Record<string, unknown> },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  applyStyle(input: { anchorIds: string[]; styleId: string }, options?: PortCallOptions): Promise<ToolResult<WriteOutcome>>;
  setSuperscript(
    input: { anchorIds: string[]; citationPattern?: string },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  gotoPage(input: { pageIndex: number; select?: boolean }, options?: PortCallOptions): Promise<ToolResult<WriteOutcome>>;
  scrollWindow(
    input: { direction: "up" | "down"; unit: "page" | "line"; count: number },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  toggleRibbon(input: { visible: boolean }, options?: PortCallOptions): Promise<ToolResult<WriteOutcome>>;
  exportPdf(input: { outputPath?: string; pageRange?: { startPage: number; endPage: number } }, options?: PortCallOptions): Promise<ToolResult<PdfExportResult>>;
}

/** OOXML 适配器：只做局部补丁，不做整篇重写（整篇重写会破坏未建模的内容）。 */
export interface OoxmlPort {
  inspectLayout(input: { anchorIds: string[] }, options?: PortCallOptions): Promise<ToolResult<LayoutInspection[]>>;
  patchParagraphLayout(
    input: { anchorIds: string[]; layout: Record<string, unknown> },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  patchTableRow(
    input: { anchorId: string; rowIndexes?: number[]; cantSplit: boolean },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  /** 读取节点 OOXML 片段，供验证层比对关系与语义完整性。 */
  readFragment(input: { anchorId: string }, options?: PortCallOptions): Promise<ToolResult<{ anchorId: string; xml: string }>>;
}

/** COM（Word Bridge）适配器：只暴露 Office.js 覆盖不全的能力。 */
export interface ComPort {
  health(options?: PortCallOptions): Promise<ToolResult<{ ok: boolean; wordVersion: string | null; staThread: boolean }>>;
  measureRange(input: { anchorId: string }, options?: PortCallOptions): Promise<ToolResult<RangeInformation>>;
  getOMaths(input: { anchorIds?: string[] }, options?: PortCallOptions): Promise<ToolResult<OMathInfo[]>>;
  setParagraphFormat(
    input: { anchorIds: string[]; layout: Record<string, unknown> },
    options?: PortCallOptions,
  ): Promise<ToolResult<WriteOutcome>>;
  setTableRowBreak(input: { anchorId: string; rowIndexes?: number[]; cantSplit: boolean }, options?: PortCallOptions): Promise<ToolResult<WriteOutcome>>;
  exportPdf(input: { outputPath?: string }, options?: PortCallOptions): Promise<ToolResult<PdfExportResult>>;
}

/** PDF / Layout Analyzer 适配器：只处理导出的 PDF，不碰当前文档。 */
export interface PdfPort {
  measurePageGaps(
    input: {
      pageRange?: { startPage: number; endPage: number };
      fromPage?: number;
      toPage?: number;
      maxPages?: number;
      /** 判定为异常的最小留白（pt）。 */
      minGapPt?: number;
    },
    options?: PortCallOptions,
  ): Promise<ToolResult<PageGapReport>>;
  pageCount(input: { pdfPath?: string }, options?: PortCallOptions): Promise<ToolResult<PageCountInfo>>;
}

/** 由 addin 注入的真实适配器集合；纯逻辑测试用 fake。 */
export interface AdapterRegistry {
  officejs: OfficeJsPort;
  ooxml?: OoxmlPort;
  com?: ComPort;
  pdf?: PdfPort;
}

/** 工具执行上下文。写工具必须走 session 版本校验与 resolver 重新解析。 */
export interface ToolContext {
  session: OfficeDocumentSession;
  index: NodeLookup;
  resolver: AnchorPort;
  capabilities: CapabilityMatrix;
  adapters: AdapterRegistry;
}

/** 能力的运行时判断：未探测一律 false（失败关闭）。 */
export function hasCapability(matrix: CapabilityMatrix, id: CapabilityId): boolean {
  return matrix.capabilities[id]?.status === "available";
}

/** JSON Schema 的便捷类型别名，供 specs 使用。 */
export type { JsonSchema };
