/**
 * Word Bridge HTTP 客户端（.NET 10 LTS 侧，COM 能力）。
 *
 * 契约见 docs/engineering/SERVICES-HTTP-CONTRACT.md 第 1 节。
 * 关键约束：
 * - Bridge 不可用**不能**影响 Office.js 基础编辑，因此健康检查失败一律降级为 unavailable，
 *   而不是抛错给 UI；
 * - ComTimeout 只代表客户端等待超时，必须带 requiresReconcile，禁止自动重试。
 */

import type { BridgeError, BridgeHealth, BridgeSessionInfo, ComDocumentBinding, ComDocumentCandidate } from "@word-agent/protocol";
import { LocalServiceError, requestJson, type LocalServiceAuth } from "./http.js";

export type BridgeAvailability = "unknown" | "available" | "unavailable";

/**
 * GET /health 的响应形状。
 *
 * 在 protocol 的 BridgeHealth 之外，Bridge 还会返回 `degradedReason`：
 * HTTP 活着、STA 线程可能也在，但 COM 探测失败（Word 未安装/未响应/STA 初始化失败）。
 * 契约里的 ok 始终是 true，所以**不能只看 ok**——降级说明非空同样是不可用。
 */
export interface BridgeHealthResponse extends BridgeHealth {
  /** COM 能力降级说明；null/缺省表示未检测到降级。 */
  degradedReason?: string | null;
  staThreadId?: number;
  listenPort?: number;
}

export interface BridgeClientOptions {
  baseUrl: string;
  token: string;
  nonceFactory?: () => string;
  now?: () => number;
  /** 健康检查超时，默认 3s——UI 首屏不能等太久。 */
  healthTimeoutMs?: number;
}

/** 绑定请求，字段与契约逐字一致。 */
export interface BindRequest {
  method: "path" | "fingerprint" | "user-confirmed";
  fullName?: string | null;
  fingerprint?: string;
  documentId?: string;
  officeSessionId: string;
}

export interface BindResult {
  documentId: string;
  fullName: string | null;
  windowHwnd?: string;
  paragraphCount: number;
  fingerprint: string;
}

export interface MeasureRequest {
  documentId: string;
  operationKey: string;
  /**
   * 1 基段落下标（Word `Paragraphs.Item(index)` 的 numbering）。
   *
   * addin 的锚点 p_N 是 0 基（p_0 是第一段）；调用方必须在发请求前 +1，
   * 响应里的 paragraphIndex 同样是 1 基，需要 -1 换回 p_N。
   */
  paragraphIndexes: number[];
}

/** /doc/measure 的单条结果；paragraphIndex 为 1 基（与请求同一口径）。 */
export interface MeasureResultEntry {
  paragraphIndex: number;
  pageNumber?: number;
  verticalPosition?: number;
  horizontalPosition?: number;
  visible: boolean;
  error?: { code: string; message: string };
}

export interface MeasureResult {
  results: MeasureResultEntry[];
}

export interface ExportPdfResult {
  ok: boolean;
  path: string;
  byteSize: number;
  pageCount: number;
}

/** POST /doc/format 的单段格式项（契约字段名）。 */
export interface ParagraphFormatChange {
  /** 1 基段落下标（Word `Paragraphs.Item(index)`）；不是 addin 的 0 基 p_N。 */
  paragraphIndex: number;
  pageBreakBefore?: boolean;
  keepWithNext?: boolean;
  keepTogether?: boolean;
}

/** POST /doc/format 的表格行格式项。 */
export interface TableRowFormatChange {
  tableIndex: number;
  rowIndex: number;
  allowBreakAcrossPages?: boolean;
}

export interface FormatRequestInput {
  documentId: string;
  operationKey: string;
  /** 只计算不写入（预览）。 */
  dryRun?: boolean;
  /** 1 基段落下标，见 ParagraphFormatChange.paragraphIndex。 */
  paragraphFormat?: ParagraphFormatChange[];
  tableRowFormat?: TableRowFormatChange[];
  /**
   * 预览时看到的文档指纹。
   *
   * 带上它，服务端会在写入**之前**核对文档是否已变化：
   * 预览与写入之间用户改过文档时，段落下标已经偏移，按旧下标写就是改错地方。
   */
  expectedFingerprint?: string;
}

/** POST /doc/format 的响应。 */
export interface FormatResult {
  /**
   * 是否**全部**修改项都生效。
   *
   * false 有两种：只读（applied=0）与部分生效（applied>0 且 rejected 非空）。
   * 后者最危险——它"看起来成功了一半"，不检查就会以为全改好了。
   */
  ok: boolean;
  applied: number;
  changedNodes?: string[];
  dryRun?: boolean;
  /** 被拒绝的条目及原因。失败关闭：调用方必须把它当成"没改成"。 */
  rejected?: Array<{ target: string; reason: string }>;
  /** 执行后读回的文档指纹；调用方用它推进自己的版本号。 */
  observedFingerprint?: string;
}

export interface SaveCopyResult {
  ok: boolean;
  path: string;
  byteSize: number;
  documentPathUnchanged: boolean;
  documentNameUnchanged: boolean;
}

/**
 * Bridge 客户端。
 *
 * 所有方法在失败时抛 LocalServiceError；唯一例外是 health()——它返回状态对象，
 * 因为"连不上"是预期状态（用户没装 Bridge 也能用 Office.js 基础编辑）。
 */
export class BridgeClient {
  private readonly auth: LocalServiceAuth;
  private availability: BridgeAvailability = "unknown";
  private lastError: string | null = null;
  private lastHealth: BridgeHealthResponse | null = null;

  constructor(private readonly options: BridgeClientOptions) {
    this.auth = {
      baseUrl: options.baseUrl,
      token: options.token,
      nonceFactory: options.nonceFactory,
      now: options.now,
    };
  }

  get status(): { availability: BridgeAvailability; error: string | null; health: BridgeHealthResponse | null } {
    return { availability: this.availability, error: this.lastError, health: this.lastHealth };
  }

  /** 更新地址/token（设置面板修改后调用）。 */
  reconfigure(input: { baseUrl?: string; token?: string }): void {
    if (input.baseUrl !== undefined) this.auth.baseUrl = input.baseUrl;
    if (input.token !== undefined) this.auth.token = input.token;
    this.availability = "unknown";
    this.lastError = null;
    this.lastHealth = null;
  }

  /**
   * 健康检查。永不抛错：失败即降级为 unavailable，并保留错误文案供 UI 显示。
   *
   * 可用必须是 `ok === true && staThread === true && 无 degradedReason`：
   * Bridge 的 /health 在 Word 未安装、Word 未响应或 STA 线程初始化失败时
   * **仍返回 ok:true**，只把原因写进 degradedReason 或置 staThread=false。
   * 之前只看 ok，会把这种降级状态报告成「可用」，随后每次 COM 调用都失败/超时。
   */
  async health(): Promise<{ availability: BridgeAvailability; health: BridgeHealthResponse | null; error: string | null }> {
    try {
      const health = await requestJson<BridgeHealthResponse>(this.auth, "/health", {
        timeoutMs: this.options.healthTimeoutMs ?? 3000,
      });
      if (!health || typeof health !== "object") {
        this.availability = "unavailable";
        this.lastHealth = null;
        this.lastError = "Bridge 返回了无法解析的健康检查响应";
        return { availability: this.availability, health: null, error: this.lastError };
      }
      this.lastHealth = health;
      const degradedReason = typeof health.degradedReason === "string" ? health.degradedReason.trim() : "";
      const usable = health.ok === true && health.staThread === true && degradedReason.length === 0;
      this.availability = usable ? "available" : "unavailable";
      this.lastError = usable
        ? null
        : health.ok !== true
          ? "Bridge 返回 ok=false"
          : degradedReason.length > 0
            ? `Bridge 已降级：${degradedReason}`
            : "Bridge 的 STA 线程未运行，COM 调用不可用";
      return { availability: this.availability, health: this.lastHealth, error: this.lastError };
    } catch (error) {
      const message = error instanceof LocalServiceError ? error.message : String(error);
      this.availability = "unavailable";
      this.lastHealth = null;
      this.lastError = message;
      return { availability: "unavailable", health: null, error: message };
    }
  }

  /** 枚举 Bridge 侧打开的文档。 */
  /**
   * 枚举所有 Word 实例与文档。
   *
   * 只在诊断页使用（`probes.ts` 的 COM 探针用它验证 Bridge 可达性并统计文档数），
   * 不在工具执行路径上——普通对话不需要知道机器上还开着哪些文档。
   */
  async listSessions(): Promise<BridgeSessionInfo[]> {
    return requestJson<BridgeSessionInfo[]>(this.auth, "/sessions");
  }

  /**
   * 绑定文档。
   *
   * 409 AmbiguousDocument 不当作异常吞掉：必须把候选列表交给 UI 让用户选择，
   * 因为"无法唯一确定时拒绝写入"是产品红线（计划 4.9.4）。
   */
  /**
   * 按 path / fingerprint / user-confirmed 绑定文档。
   *
   * **有意不接线**：绑定需要用户逐文档确认（多候选时服务端返回 409）。
   * Phase 0 的诊断页明确不在自动流程里跑它（`probes.ts` 的 `bindingTrials` 留空并注明原因）；
   * 交互式绑定属于 Phase 3 的"多文档场景"，届时需要在界面上让用户选。
   *
   * 现在硬接一个自动绑定，在多候选时只会得到一个 409，或者绑错文档。
   */
  async bind(request: BindRequest): Promise<{ ok: true; binding: ComDocumentBinding } | { ok: false; binding: ComDocumentBinding }> {
    try {
      const result = await requestJson<BindResult>(this.auth, "/sessions/bind", { method: "POST", body: request });
      return {
        ok: true,
        binding: {
          status: "bound",
          documentId: result.documentId,
          fullName: result.fullName,
          windowHwnd: result.windowHwnd,
          bindingMethod: request.method === "path" ? "path" : request.method === "fingerprint" ? "fingerprint" : "user-confirmed",
          lastValidatedAt: new Date().toISOString(),
        },
      };
    } catch (error) {
      if (error instanceof LocalServiceError && error.code === "AmbiguousDocument") {
        const detail = error.detail as { candidates?: ComDocumentCandidate[] } | undefined;
        return {
          ok: false,
          binding: {
            status: "ambiguous",
            error: error.message,
            candidates: detail?.candidates ?? [],
            lastValidatedAt: new Date().toISOString(),
          },
        };
      }
      if (error instanceof LocalServiceError) {
        return {
          ok: false,
          binding: { status: "unavailable", error: `${error.code}: ${error.message}`, lastValidatedAt: new Date().toISOString() },
        };
      }
      throw error;
    }
  }

  /** 精确页码/坐标测量。不可见范围由服务端返回 visible:false，不返回 -1。 */
  async measure(request: MeasureRequest): Promise<MeasureResult> {
    return requestJson<MeasureResult>(this.auth, "/doc/measure", { method: "POST", body: request });
  }

  /** 导出 PDF（路径由 Bridge 限定在临时目录）。 */
  async exportPdf(input: { documentId: string; operationKey: string }): Promise<ExportPdfResult> {
    return requestJson<ExportPdfResult>(this.auth, "/doc/export-pdf", { method: "POST", body: input });
  }

  /** SaveCopyAs 备份，返回"文档路径/名称是否未变"的关键证据。 */
  async saveCopy(input: { documentId: string; operationKey: string }): Promise<SaveCopyResult> {
    return requestJson<SaveCopyResult>(this.auth, "/doc/save-copy", { method: "POST", body: input });
  }

  /** 公式对象枚举。 */
  async omath(input: { documentId: string; operationKey: string }): Promise<{ equations: Array<{ index: number; paragraphIndex: number; linearText: string; type: string }> }> {
    return requestJson(this.auth, "/doc/omath", { method: "POST", body: input });
  }

  /**
   * 段落格式（分页属性）的 COM 路径。
   *
   * 为什么需要它：Office.js 完全没有暴露 pageBreakBefore / keepWithNext，
   * OOXML 补丁虽然能写，但**读回验证**只能靠解析 XML——
   * 而 COM 的 ParagraphFormat 是 Word 自己的对象模型，写进去就是真的生效。
   * 两条路径并存：优先 COM（可用时），OOXML 作为降级。
   */
  async format(input: FormatRequestInput): Promise<FormatResult> {
    /*
     * 字段名必须与服务端契约一致。
     *
     * 之前这里发的是 `paragraphs`，而服务端（以及 SERVICES-HTTP-CONTRACT.md）
     * 读的是 `paragraphFormat`：请求被 400「没有要修改的格式项」拒掉，
     * 而界面上看起来只是"排版功能坏了"。
     *
     * 服务端现在两种写法都收（兼容已发布的侧栏），但客户端必须发**契约名**。
     */
    const body = {
      documentId: input.documentId,
      operationKey: input.operationKey,
      dryRun: input.dryRun === true,
      ...(input.paragraphFormat ? { paragraphFormat: input.paragraphFormat } : {}),
      ...(input.tableRowFormat ? { tableRowFormat: input.tableRowFormat } : {}),
      ...(input.expectedFingerprint ? { expectedFingerprint: input.expectedFingerprint } : {}),
    };
    return requestJson<FormatResult>(this.auth, "/doc/format", { method: "POST", body, timeoutMs: 30_000 });
  }

  /**
   * 自定义撤销记录（UndoRecord）。
   *
   * 为什么比 Document.undo(times) 更好：undo(times) 是"回退 N 步"，
   * 而一份计划可能包含十几个 Office.js 批次，用户无法预知一次撤销退到哪。
   * UndoRecord 把整份计划包成**一个**撤销单元，Ctrl+Z 一次就整体回退。
   *
   * 注意：这是"开始记录"，不是"执行撤销"。真正的回退由用户在 Word 里 Ctrl+Z 完成，
   * 或由 undoDocument 触发。
   */
  /**
   * UndoRecord 分组撤销。
   *
   * **有意不接线**：服务端 README 第 191 行说明
   * 「`/doc/undo-record` 目前只演示开启/关闭，未把整批写操作包进同一个事务；
   * 真实事务接入在 Phase 4」。
   *
   * 现在把它接进计划执行，只会得到一个"看起来分了组、实际没分组"的撤销记录——
   * 比不做更糟，因为用户会以为 Ctrl+Z 能整批回退。
   * 等 Phase 4 的 UndoRecordScope 落地后再接。
   */
  async undoRecord(input: { documentId: string; operationKey: string; recordName?: string }): Promise<{ ok: boolean; recordName: string }> {
    return requestJson(this.auth, "/doc/undo-record", { method: "POST", body: input, timeoutMs: 15_000 });
  }

  /** 把 Bridge 错误码翻译成 UI 文案。保持与 BridgeError 类型一致。 */
  static describeError(error: BridgeError): string {
    switch (error.code) {
      case "Unauthorized":
        return "Bridge 鉴权失败：token 不匹配或已过期";
      case "AmbiguousDocument":
        return "无法唯一确定目标文档，已拒绝写入，请手动选择";
      case "DocumentNotFound":
        return "Bridge 找不到目标文档，可能已被关闭";
      case "ComTimeout":
        return "COM 调用超时：Word 可能已执行，需先核对状态，禁止直接重试";
      case "WordBusy":
        return "Word 正忙，请稍后重试";
      case "InvalidRequest":
        return "请求参数不合法";
      case "DocumentChanged":
        return "文档在预览之后发生了变化，段落下标可能已偏移。请重新预览再写入";
      default:
        return `Bridge 内部错误：${error.message}`;
    }
  }
}
