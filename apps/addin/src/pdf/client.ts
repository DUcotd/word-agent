/**
 * PDF Analyzer 客户端（Python 服务，PyMuPDF）。
 *
 * 为什么任务窗格需要它：分页/留白问题的**真相在渲染后的页面上**。
 * Office.js 只能读到段落属性（pageBreakBefore 等），读不到"这一页底部为什么空了 12 厘米"。
 * 只有把文档导成 PDF、逐页量几何，才能回答"这是表格被切开"还是"段落分了页"。
 *
 * 分工（有意为之）：
 * - 任务窗格负责**导出** PDF（Office.js 的 getFileAsync）；
 * - PDF Analyzer 负责**分析**（PyMuPDF 渲染几何）。
 * 这样任务窗格不必携带任何 PDF 解析库，服务也不碰 Word。
 *
 * 契约见 docs/engineering/SERVICES-HTTP-CONTRACT.md 第 2 节。
 * 鉴权与 Bridge 相同：token + 时间戳 + nonce + Origin 白名单。
 */

import { LocalServiceError, requestJson, type LocalServiceAuth } from "../bridge/http.js";

/** 单页的留白分类。与 Python 侧 _classify_blank 的取值一一对应。 */
export type BlankClassification =
  | "normal"
  | "paragraph-pagebreak"
  | "table-row-split"
  | "floating-object"
  | "section-break"
  | "style-inheritance"
  | "whitelisted";

export interface BBox {
  bbox: [number, number, number, number];
}

export interface BlankSpace {
  bottomGapPt: number;
  topGapPt: number;
  classification: BlankClassification;
  reason: string;
}

export interface PdfPage {
  index: number;
  width: number;
  height: number;
  margins: { top: number; right: number; bottom: number; left: number };
  contentArea: { x0: number; y0: number; x1: number; y1: number };
  textBlocks: Array<{ bbox: [number, number, number, number]; fontSize?: number; lineCount?: number; text?: string }>;
  imageBlocks: BBox[];
  drawingBlocks: BBox[];
  header: { bbox: [number, number, number, number]; text?: string } | null;
  footer: { bbox: [number, number, number, number]; text?: string } | null;
  coverage: number;
  blankSpace: BlankSpace;
}

export interface AnalyzeResult {
  ok: boolean;
  /** 本次分析的页数（历史字段，保持原义）。 */
  pageCount: number;
  /**
   * 文档**总**页数。
   *
   * 必须与 pageCount 分开：只给 pageCount 会让模型把"分析了 10 页"
   * 当成"文档只有 10 页"，从而得出"全文没有异常留白"的错误结论。
   */
  documentPageCount?: number;
  /** 本次分析的页数（新字段，语义明确）。 */
  analyzedPageCount?: number;
  /** 本次分析的页码范围（1 基，含端点）。 */
  analyzedRange?: { from: number; to: number };
  pages: PdfPage[];
  documentContentArea: { x0: number; y0: number; x1: number; y1: number };
  documentMargins: { top: number; right: number; bottom: number; left: number };
  /**
   * 每个方向的页边距可靠程度。
   *
   * 服务端用「全文档正文块外接矩形」反推页边距：
   * - `top` / `left` 是 `lower-bound`（可靠下界）；
   * - `right` / `bottom` 是 `upper-bound`（**可能高估**）。
   *
   * 之前这里被声明成 `number`，而服务端返回的是对象——
   * 类型对不上，所以从来没有代码读过它，也就没人发现。
   */
  marginConfidence?: { top?: string; left?: string; right?: string; bottom?: string };
  marginSource?: string;
  textIncluded?: boolean;
}

export interface PdfAnalyzerHealth {
  ok: boolean;
  version: string;
  pymupdfVersion?: string;
  mupdfVersion?: string;
  uptimeMs?: number;
}

export interface PdfAnalyzerClientOptions {
  baseUrl: string;
  token: string;
  nonceFactory?: () => string;
  now?: () => number;
  healthTimeoutMs?: number;
}

/**
 * 本服务的默认端口。
 *
 * 与 Bridge 不同，PDF Analyzer 的端口是**固定**的（不像 Bridge 那样随机写 bridge.port）：
 * 它不依赖 Word 实例，不存在"多实例抢端口"的问题。
 *
 * 这个值必须与 services/pdf-analyzer 的 `--port` 默认值一致，
 * 否则用户按默认配置装好也永远连不上。
 */
export const DEFAULT_PDF_ANALYZER_URL = "http://127.0.0.1:5180";

/**
 * PDF Analyzer 客户端。
 *
 * health() 永不抛错（连不上是预期状态：用户可能没装这个服务）；
 * 其余方法失败时抛 LocalServiceError，由工具层翻译成 ToolResult。
 */
export class PdfAnalyzerClient {
  private readonly auth: LocalServiceAuth;
  private lastHealth: PdfAnalyzerHealth | null = null;
  private lastError: string | null = null;

  constructor(private readonly options: PdfAnalyzerClientOptions) {
    this.auth = {
      baseUrl: options.baseUrl,
      token: options.token,
      nonceFactory: options.nonceFactory,
      now: options.now,
    };
  }

  reconfigure(input: { baseUrl?: string; token?: string }): void {
    if (input.baseUrl !== undefined) this.auth.baseUrl = input.baseUrl;
    if (input.token !== undefined) this.auth.token = input.token;
    this.lastHealth = null;
    this.lastError = null;
  }

  get status(): { reachable: boolean; health: PdfAnalyzerHealth | null; error: string | null } {
    return { reachable: this.lastHealth?.ok === true, health: this.lastHealth, error: this.lastError };
  }

  /** 探活。失败返回 null 而不是抛错。 */
  async health(timeoutMs = this.options.healthTimeoutMs ?? 3000): Promise<PdfAnalyzerHealth | null> {
    try {
      const health = await requestJson<PdfAnalyzerHealth>(this.auth, "/health", { timeoutMs });
      this.lastHealth = health;
      this.lastError = health.ok ? null : "服务返回 ok=false";
      return health;
    } catch (error) {
      this.lastHealth = null;
      this.lastError = error instanceof LocalServiceError ? error.message : String(error);
      return null;
    }
  }

  /**
   * 分析一份 PDF。
   *
   * 用 base64 而不是路径：任务窗格里的 PDF 是 getFileAsync 拿到的字节，
   * 根本没有落盘路径；而服务侧只允许读临时目录内的文件，
   * 传路径反而要求两边约定同一个目录，耦合更重。
   */
  async analyze(input: {
    base64?: string;
    path?: string;
    options?: { includeText?: boolean; maxPages?: number; fromPage?: number; toPage?: number; blankThresholdRatio?: number };
  }): Promise<AnalyzeResult> {
    if (!input.base64 && !input.path) {
      throw new LocalServiceError({ code: "InvalidRequest", message: "analyze 需要 base64 或 path", status: 400 });
    }
    return requestJson<AnalyzeResult>(this.auth, "/analyze", {
      method: "POST",
      body: { ...(input.base64 ? { base64: input.base64 } : {}), ...(input.path ? { path: input.path } : {}), ...(input.options ? { options: input.options } : {}) },
      // 大文档分析可能要十几秒，给足超时。
      timeoutMs: 60_000,
    });
  }

  /** 对比两份 PDF（修复前后），返回变化页。 */
  async diff(input: { beforePath: string; afterPath: string }): Promise<unknown> {
    return requestJson(this.auth, "/diff", { method: "POST", body: input, timeoutMs: 60_000 });
  }
}

/**
 * 从分析结果里挑出"值得修"的页面。
 *
 * 为什么不让模型自己看 30 页的原始 JSON：一页就有几百行几何数据，
 * 30 页会直接把上下文预算烧光。这里先做一次机械筛选，
 * 只把真正异常的页面交给模型判断"该怎么修"。
 *
 * whitelisted 与 normal 一律剔除——它们不是问题。
 */
export function selectProblemPages(result: AnalyzeResult, options: { minGapPt?: number } = {}): PdfPage[] {
  const minGap = options.minGapPt ?? 40;
  return result.pages.filter((page) => {
    const cls = page.blankSpace.classification;
    if (cls === "normal" || cls === "whitelisted") return false;
    // 留白太小的不算问题：几 pt 的差异是排版正常抖动。
    return page.blankSpace.bottomGapPt >= minGap;
  });
}

/** 人类可读的分类说明。UI 与模型都用它，避免两处各写一套措辞。 */
export const CLASSIFICATION_LABEL: Record<BlankClassification, string> = {
  normal: "正常",
  "paragraph-pagebreak": "段落分页",
  "table-row-split": "表格行跨页",
  "floating-object": "浮动对象",
  "section-break": "分节符",
  "style-inheritance": "样式继承",
  whitelisted: "合理留白",
};
