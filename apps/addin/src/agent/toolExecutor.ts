/**
 * 语义工具 → Office.js 真实操作 的执行器。
 *
 * 这是"引擎说要做 X"与"Word 里真的做了 X"之间唯一的桥。
 * 设计上刻意保持薄：每个工具只做三件事——把参数翻译成 writer 的入参、
 * 调用 writer、把结果翻译回 ToolResult。真正的读写语义都在 writer/reader 里，
 * 因为那里才有 dryRun 与读回校验的成对实现。
 *
 * 关键约束：
 * 1. 写工具一律经 writer（它保证 dryRun 与真实执行走同一条代码路径）；
 * 2. 只读工具直接调 reader，不产生任何副作用；
 * 3. 任何拿不到的能力返回 CapabilityMissing，绝不静默降级到"看起来成功"——
 *    后者会让模型以为已完成并继续往下做，用户看到的是"AI 说改了但没改"。
 */

import {
  toolErr,
  toolOk,
  type CapabilityMatrix,
  type DocumentNode,
  type NodeLookup,
  type ToolResult,
  type ToolSpec,
  type VerificationCheck,
  type VerificationResult,
} from "@word-agent/protocol";
import { nodeTypeHintOf, searchNodes, summarizeCoverage } from "@word-agent/engine";
import {
  applyStyle,
  deleteRange,
  formatParagraph,
  setLineSpacingMultiple,
  setParagraphIndentChars,
  formatText,
  setParagraphsBold,
  insertText,
  replaceText,
  setParagraphLayout,
  setTableRowCantSplit,
  type FontFormatInput,
  type ParagraphFormatInput,
  type TargetRef,
} from "../office/writer.js";
import { readDocumentSnapshot, readSelectionText } from "../office/reader.js";
import { readPageCount, readNodePage, scanCitations } from "../office/pages.js";
import { getParagraphOoxml, readParagraphPropertiesFromXml, getBodyOoxml } from "../office/ooxml.js";
import { readTableInfo } from "../office/tables.js";
import { resolveStyleName } from "../office/styles.js";
import { gotoPage, scrollWindow, toggleRibbon } from "../office/navigation.js";
import { superscriptCitations } from "../office/citations.js";
import { replaceBoundSelection, type SelectionTarget } from "../office/selectionTarget.js";
import { collectDocumentFile, countPdfPages } from "../office/file.js";
import { bytesToBase64, downloadBytes } from "../office/download.js";
import { CLASSIFICATION_LABEL, PdfAnalyzerClient, selectProblemPages } from "../pdf/client.js";
import { BridgeClient } from "../bridge/client.js";
import { LocalServiceError } from "../bridge/http.js";
import type { DocumentSessionTracker } from "../office/session.js";
import type { OfficeHostInfo } from "../office/host.js";

/** 执行一次工具调用所需的上下文。由 ChatPanel 在每次请求时构造。 */
export interface ToolExecutionContext {
  sessionTracker: DocumentSessionTracker;
  host: OfficeHostInfo;
  capabilities: CapabilityMatrix | null;
  /** 当前文档索引；未建立时为 null（此时锚点类工具会拒绝执行）。 */
  index: NodeLookup | null;
  /** 用户是否已授权本次任务范围内的写入。 */
  writeAllowed: boolean;
  /**
   * 本地服务地址与凭证。
   *
   * 为什么放进 ctx 而不是让每个工具自己读 localStorage：
   * 工具层是纯函数式的执行器，读全局存储会让它无法在 Node 下测试；
   * 由调用方（ChatPanel / 计划执行器）一次性注入，依赖方向才是干净的。
   */
  bridge?: { baseUrl: string; token: string } | null;
  pdfAnalyzer?: { baseUrl: string; token: string } | null;
  /**
   * Agent 模式下的任务范围授权。
   *
   * 放在 ctx 上而不是只放在 toolLoop 的闭包里：策略引擎需要它来判定
   * "这次调用是否越界"，而引擎是在执行层被调用的。
   * 布尔量不够——引擎要检查过期时间、工具白名单、风险上限与操作预算。
   */
  scope?: import("@word-agent/protocol").ScopeAuthorization | null;
  /**
   * 快照服务的地址与凭证（Gateway）。
   *
   * 为什么放在 Gateway 而不是任务窗格：AES 加密落盘需要文件系统，
   * 而 WebView2 里没有。任务窗格只负责导出字节并 POST 过去。
   */
  snapshot?: { baseUrl: string; token: string } | null;
  /**
   * 用户是否允许把执行前快照写到 Gateway 磁盘。
   *
   * 这是**隐私开关**，必须真的生效：关掉它意味着"不要在我的机器上留下
   * 任何文档副本"。之前它只存在于设置页，没有任何代码读它——
   * 用户以为关掉了，实际每次执行仍在写。
   *
   * 关掉后失去的是"跨会话恢复"能力（Word 撤销栈仍可用），
   * 这个取舍必须在失败消息里说清楚。
   */
  persistSnapshots?: boolean;
  /** A null selection means the conversation did not capture a writable selection. */
  selection?: SelectionTarget | null;
  /**
   * 预览（或计划生成）时看到的文档指纹。
   *
   * 本地服务会在写入**之前**核对它：预览与写入之间用户改过文档时，
   * 段落下标已经偏移，按旧下标写下去就是改错地方——而读回校验看的是
   * 刚写进去的内容，所以还会"通过"。
   */
  expectedFingerprint?: string;
  signal?: AbortSignal;
}

/**
 * 尝试用 COM 写段落分页属性。
 *
 * 返回 null 表示"COM 路径不可用，请调用方降级到 OOXML"。
 * 返回 ToolResult 表示 COM 路径已经处理完毕（成功或明确失败）。
 *
 * 为什么失败时不直接降级：如果 COM 明确返回了"文档找不到"这类错误，
 * 再走 OOXML 只会用一个更难诊断的方式失败。只有"服务不可达/能力缺失"
 * 才降级——那是环境问题，不是操作问题。
 */
/**
 * 把 schema 里的分页属性名归一化成内部补丁名。
 *
 * 三处命名本来就不一致：
 * | schema（给模型看） | OOXML 元素 | COM 属性 |
 * |---|---|---|
 * | keepWithNext | keepNext | KeepWithNext |
 * | keepLinesTogether | keepLines | KeepTogether |
 *
 * 之前直接把这个对象当补丁往下传：`keepWithNext` 在 COM 路径能用，
 * 在 OOXML 路径**被静默忽略**——没有 COM 的用户点了"与下段同页"，
 * 文档毫无变化，而工具返回成功。`keepLinesTogether` 则两条路径都不认。
 *
 * 归一化只做一次，之后所有下游都只面对一套名字。
 */
export function normalizeLayoutPatch(input: Record<string, unknown>): Record<string, unknown> | null {
  const out: Record<string, unknown> = {};
  if (typeof input.pageBreakBefore === "boolean") out.pageBreakBefore = input.pageBreakBefore;
  if (typeof input.keepWithNext === "boolean") out.keepNext = input.keepWithNext;
  if (typeof input.keepLinesTogether === "boolean") out.keepLines = input.keepLinesTogether;
  if (typeof input.widowControl === "boolean") out.widowControl = input.widowControl;
  // 兼容已经写成内部名的旧调用（内部补丁直接透传的场景）。
  if (typeof input.keepNext === "boolean" && out.keepNext === undefined) out.keepNext = input.keepNext;
  if (typeof input.keepLines === "boolean" && out.keepLines === undefined) out.keepLines = input.keepLines;
  return Object.keys(out).length > 0 ? out : null;
}

/**
 * addin 段落索引（0 基）→ Word Bridge 线协议索引（1 基）。
 *
 * 契约核对（services/word-bridge）：
 * - FormatCommand：`change.ParagraphIndex < 1 || > total` 判越界，并用 `Paragraphs.Item(index)` 取值；
 * - MeasureCommand：同样以 1..Count 校验并读取 `Paragraphs.Item(index)`。
 * Word 的 Paragraphs 集合是 1 基的；而 addin 的锚点 p_N 是 0 基（p_0 是第一段）。
 * 直接把 0 基下标发给 Bridge：p_0 会被判越界，p_1 实际改到第二段——所以必须在
 * 两个 COM 调用点（format 与 measure）都 +1。
 */
export function toBridgeParagraphIndex(paragraphIndex: number): number {
  return paragraphIndex + 1;
}

/**
 * Word Bridge 线协议索引（1 基）→ addin 段落索引（0 基）。
 *
 * 非法值（非整数、< 1）返回 null：调用方据此认定「无法对应」并降级，
 * 绝不把越界值或 -1 当成一段合法下标继续用。
 */
export function fromBridgeParagraphIndex(bridgeIndex: number): number | null {
  if (typeof bridgeIndex !== "number" || !Number.isInteger(bridgeIndex) || bridgeIndex < 1) return null;
  return bridgeIndex - 1;
}

async function tryComParagraphLayout(
  ctx: ToolExecutionContext,
  targets: TargetRef[],
  layout: Record<string, unknown>,
): Promise<ToolResult | null> {
  const config = ctx.bridge;
  if (!config || !config.baseUrl || !config.token) return null;

  /*
   * p_N 是 0 基，Bridge（Word Paragraphs.Item）要 1 基：在这里 +1。
   * 幂等键也使用转换后的线协议下标——服务端看到的请求内容与 key 一一对应。
   */
  const paragraphFormat = targets
    .map((target) => target.paragraphIndex)
    .filter((index): index is number => typeof index === "number")
    .map((paragraphIndex) => ({
      paragraphIndex: toBridgeParagraphIndex(paragraphIndex),
      /* 入参已由 normalizeLayoutPatch 归一化成内部名（keepNext / keepLines）。 */
      ...(typeof layout.pageBreakBefore === "boolean" ? { pageBreakBefore: layout.pageBreakBefore } : {}),
      ...(typeof layout.keepNext === "boolean" ? { keepWithNext: layout.keepNext } : {}),
      // OOXML 侧的 keepLines 在 COM 里叫 KeepTogether：同一个语义，不同名字。
      ...(typeof layout.keepLines === "boolean" ? { keepTogether: layout.keepLines } : {}),
    }));

  if (paragraphFormat.length === 0) return null;

  const documentId = ctx.sessionTracker.current.officeDocumentId;
  const client = new BridgeClient({ baseUrl: config.baseUrl, token: config.token });
  /*
   * operationKey 必须**在重试时保持不变**才能起到幂等作用。
   *
   * 之前拼了 Date.now()：每次重试都是一个新 key，服务端每次都当新请求执行——
   * 幂等形同虚设，而 COM 超时后的重试恰恰是"可能已经写过一次"的最危险场景。
   * 现在用（文档 + 目标段落 + 归一化后的补丁内容）作为稳定键。
   */
  const operationKey = `layout_${documentId}_${paragraphFormat.map((p) => p.paragraphIndex).join("_")}_${stableHash(JSON.stringify(layout))}`;
  try {
    const result = await client.format({
      documentId,
      operationKey,
      paragraphFormat,
      // 预览时的指纹：服务端会在写入前核对，避免按已偏移的下标改错地方。
      ...(ctx.expectedFingerprint ? { expectedFingerprint: ctx.expectedFingerprint } : {}),
    });

    /*
     * 必须检查 ok 与 rejected。
     *
     * 服务端在"部分生效"时返回 ok=false + applied>0 + rejected[...]：
     * 之前客户端只看 applied，于是"改了一半"被当成成功，
     * 而用户以为整段排版都调好了。
     */
    const rejected = result.rejected ?? [];
    if (result.ok !== true || rejected.length > 0) {
      const rawApplied = result.applied;
      const applied =
        typeof rawApplied === "number" && Number.isFinite(rawApplied) ? Math.max(0, Math.floor(rawApplied)) : 0;
      const reason = rejected.length > 0
        ? rejected.slice(0, 3).map((item) => `${item.target}：${item.reason}`).join("；")
        : "服务端返回 ok=false";

      if (applied > 0) {
        /*
         * 部分生效：服务端已确认写入了 applied 处（每处对应一个撤销步）。
         * 把「确认写入的步数」以引擎看得懂的 data 形状交出去：
         * - partial: true → 失败但确实写过东西；
         * - undoSteps: applied → 回滚要把这 applied 步算进去（且只算一次）；
         * - writeUncertain: false → 写入范围是确定的，按确认数精确回滚，而不是当成未知。
         * requiresReconcile 保留：仍要提醒用户核对哪些段落没改成。
         */
        return {
          ...toolErr(
            "AdapterFailure",
            `COM 排版未全部生效（已生效 ${applied} 处，被拒绝 ${rejected.length} 处）：${reason}`,
            {
              detail: { code: "PartialFormat", applied, rejected },
              requiresReconcile: true,
            },
          ),
          data: { partial: true, undoSteps: applied, writeUncertain: false, applied, rejected },
        };
      }

      /*
       * applied=0：Bridge 明确报告一处都没写成（例如只读文档、全部越界）。
       * 这不是「部分生效」，也不是「结果未知」——不设 requiresReconcile，
       * 否则引擎会把一个确定的失败误判成 writeUncertain，连此前成功的步骤都不敢回滚。
       */
      return {
        ...toolErr(
          "AdapterFailure",
          `COM 排版未生效（已生效 0 处，被拒绝 ${rejected.length} 处）：${reason}`,
          {
            detail: { code: rejected.length > 0 ? "FormatRejected" : "FormatFailed", applied: 0, rejected },
            requiresReconcile: false,
          },
        ),
        data: { partial: false, undoSteps: 0, writeUncertain: false },
      };
    }

    return toolOk(
      { applied: result.applied ?? paragraphFormat.length, adapter: "com", dryRun: false },
      { adapter: "com" },
    );
  } catch (error) {
    if (error instanceof LocalServiceError) {
      /*
       * 只有"环境类"失败才降级到 OOXML。
       *
       * DocumentChanged 不能降级：它说明文档已经变了，再走 OOXML 同样会写错地方，
       * 只是把错误藏得更深。Timeout 也不能降级——COM 可能已经写了，
       * 再用 OOXML 写一遍就是重复写入。
       */
      if (error.code === "DocumentChanged") {
        return {
          ...toolErr(
            "DocumentChanged",
            `文档在预览之后发生了变化（${error.message}）。为避免按已偏移的段落下标改错位置，本次排版未执行。请重新读取文档后再试。`,
            { detail: { code: error.code }, requiresReconcile: false },
          ),
          // 服务端在写入前核对失败并释放了幂等占位：这一步确定什么都没写。
          data: { partial: false, undoSteps: 0, writeUncertain: false },
        };
      }
      /*
       * 结果未知类：客户端等待超时（requestJson 的 Timeout）、服务端 ComTimeout、
       * 带 requiresReconcile 的响应、WordBusy（同一 operationKey 可能仍在执行）、
       * 以及 5xx/Internal（写入后读回指纹等步骤仍可能抛错）。
       *
       * 之前这里只返回 requiresReconcile 而没有 data：引擎既看不到 writeUncertain，
       * 又会把此前成功的步骤当作可安全回滚，然后告诉用户「文档已回到执行前状态」——
       * 而那次 COM 写入可能已经/仍在落进文档，撤销栈里也无法跳过这未知的一步。
       *
       * 现在明确交出 writeUncertain:true + undoSteps:0：引擎不猜撤销步数、不自动撤销，
       * 只提示用户先核对文档。错误码保留可核对语义（Timeout / UnknownResult），
       * requiresReconcile 让引擎把它提升到 OperationResult 上。
       */
      const serverUncertain =
        error.code === "Internal" || (typeof error.status === "number" && error.status >= 500);
      const reconcilable =
        error.code === "Timeout" ||
        error.code === "ComTimeout" ||
        error.code === "WordBusy" ||
        error.requiresReconcile === true ||
        serverUncertain;
      if (reconcilable) {
        const isClientTimeout = error.code === "Timeout";
        const message = isClientTimeout
          ? `COM 排版调用超时（${error.message}）。Word 可能已经写入，请先核对文档再决定是否重试——不要直接重发。`
          : error.code === "ComTimeout"
            ? `COM 排版结果未知（服务端 COM 调用超时：${error.message}）。Word 可能已经写入，请先核对文档再决定是否重试——不要直接重发。`
            : error.code === "WordBusy"
              ? `COM 排版结果未知（${error.message}）。上一次调用可能仍在 Word 中执行，请先核对文档状态，不要重试。`
              : `COM 排版结果未知（${error.code}：${error.message}）。Word 可能已经写入，请先核对文档再决定是否重试。`;
        return {
          ...toolErr(isClientTimeout ? "Timeout" : "UnknownResult", message, {
            requiresReconcile: true,
            detail: {
              code: error.code,
              ...(error.detail !== undefined ? { bridgeDetail: error.detail } : {}),
            },
          }),
          data: { partial: false, undoSteps: 0, writeUncertain: true },
        };
      }
      // 服务层面的失败（不可达/鉴权）→ 降级到 OOXML，并让调用方知道原因。
      if (["NetworkError", "Cancelled", "Unauthorized"].includes(error.code)) return null;
      // 其余 4xx（InvalidRequest / DocumentNotFound 等）：服务端明确拒绝、未写入。
      return {
        ...toolErr("AdapterFailure", `COM 写入失败：${error.message}`, {
          detail: { code: error.code },
          requiresReconcile: false,
        }),
        data: { partial: false, undoSteps: 0, writeUncertain: false },
      };
    }
    return null;
  }
}

/** 稳定的短哈希：仅用于构造幂等键，不参与任何安全判断。 */
function stableHash(input: string): string {
  let hash = 0;
  for (let index = 0; index < input.length; index += 1) {
    hash = (hash * 31 + input.charCodeAt(index)) | 0;
  }
  return (hash >>> 0).toString(36);
}

/** COM 测量的单条结果。paragraphIndex 已换算回 addin 的 0 基下标。 */
interface ComMeasureEntry {
  paragraphIndex: number;
  pageNumber?: number;
  verticalPosition?: number;
  horizontalPosition?: number;
  visible: boolean;
  error?: { code: string; message: string };
}

/**
 * 把 Bridge /doc/measure 的 1 基条目映射回 addin 的 0 基结果。
 *
 * 失败关闭：出现以下任一情况就返回 null，调用方整体降级到 Office.js：
 * - 条目的 paragraphIndex 不是合法的 1 基下标，或不在请求集合里（越界/错位）；
 * - 条目带 error（包括 NotVisible 与 InvalidRequest 越界）；
 * - 请求的某个下标在响应里缺失或重复。
 *
 * 为什么整体降级而不是逐条凑：Office.js 的 readNodePage 还能给出页码；
 * 而把「第 0 段」的错位页码、越界条目或 -1 当成 COM 结果交出去，
 * 用户看到的会是完全错误的版面结论。
 */
export function mapBridgeMeasureEntries(
  entries: readonly ComMeasureEntry[] | undefined,
  requestedIndexes: readonly number[],
): ComMeasureEntry[] | null {
  if (!Array.isArray(entries)) return null;
  const requested = new Set(requestedIndexes);
  const byIndex = new Map<number, ComMeasureEntry>();
  for (const entry of entries) {
    if (!entry || typeof entry !== "object") return null;
    const index = fromBridgeParagraphIndex(entry.paragraphIndex);
    if (index === null || !requested.has(index) || byIndex.has(index)) return null;
    if (entry.error) return null;
    byIndex.set(index, { ...entry, paragraphIndex: index });
  }
  const mapped: ComMeasureEntry[] = [];
  for (const index of requestedIndexes) {
    const entry = byIndex.get(index);
    if (!entry) return null;
    mapped.push(entry);
  }
  return mapped;
}

/**
 * 尝试用 COM 测量段落位置。
 *
 * 返回 null 表示"COM 不可用/结果不可用"，调用方应降级到 Office.js 的页码查询。
 * 读操作不做写入，任何响应异常（entry.error / 越界 / 错位 / 传输失败）都退回
 * Office.js 兜底，而不是把一个可疑页码交给模型。
 */
async function tryComMeasure(ctx: ToolExecutionContext, paragraphIndexes: number[]): Promise<ComMeasureEntry[] | null> {
  const config = ctx.bridge;
  if (!config || !config.baseUrl || !config.token) return null;
  if (paragraphIndexes.length === 0) return null;

  const documentId = ctx.sessionTracker.current.officeDocumentId;
  const client = new BridgeClient({ baseUrl: config.baseUrl, token: config.token });
  // p_N 是 0 基，Bridge MeasureCommand 的 Paragraphs.Item 是 1 基：请求时 +1。
  const bridgeIndexes = paragraphIndexes.map((index) => toBridgeParagraphIndex(index));
  try {
    const result = await client.measure({
      documentId,
      operationKey: `measure_${documentId}_${bridgeIndexes.join("_")}_${Date.now().toString(36)}`,
      paragraphIndexes: bridgeIndexes,
    });
    // 响应里的 paragraphIndex 是 1 基：映射回 0 基；带 error/越界/错位时返回 null 交给 Office.js。
    return mapBridgeMeasureEntries(result.results, paragraphIndexes);
  } catch (error) {
    if (error instanceof LocalServiceError && ["NetworkError", "Timeout", "ComTimeout", "WordBusy", "Cancelled", "Unauthorized"].includes(error.code)) {
      return null;
    }
    return null;
  }
}

/** COM 公式枚举结果。字段与 Bridge 的 OMathResponse 一致（paragraphIndex 已换算回 0 基）。 */
interface ComOMathResult {
  equations: Array<{ index: number; paragraphIndex: number; linearText: string; type: string }>;
  scannedParagraphs: number;
  truncated: boolean;
}

/** 尝试用 COM 枚举公式对象；不可用时返回 null（调用方降级到 OOXML 计数）。 */
async function tryComOMaths(ctx: ToolExecutionContext): Promise<ComOMathResult | null> {
  const config = ctx.bridge;
  if (!config || !config.baseUrl || !config.token) return null;

  const documentId = ctx.sessionTracker.current.officeDocumentId;
  const client = new BridgeClient({ baseUrl: config.baseUrl, token: config.token });
  try {
    const result = await client.omath({
      documentId,
      operationKey: `omath_${documentId}_${Date.now().toString(36)}`,
    });
    // Bridge 的响应里有 equations 与扫描统计；这里只取工具需要的部分。
    const raw = result as unknown as { equations?: ComOMathResult["equations"]; scannedParagraphs?: number; truncated?: boolean };
    /*
     * OMathCommand 用 1..total 遍历 Paragraphs.Item 并回填 ParagraphIndex（1 基）。
     * addin 的锚点/段落下标是 0 基：不换算的话模型拿到的公式所在段会整体偏一段。
     * 无法解析的条目保留原值，不在读路径上猜。
     */
    const equations = (raw.equations ?? []).map((equation) => ({
      ...equation,
      paragraphIndex: fromBridgeParagraphIndex(equation.paragraphIndex) ?? equation.paragraphIndex,
    }));
    return {
      equations,
      scannedParagraphs: raw.scannedParagraphs ?? 0,
      truncated: raw.truncated === true,
    };
  } catch {
    return null;
  }
}

/** 按 ctx 里的配置构造 PDF Analyzer 客户端；未配置时返回 null。 */
function pdfClient(ctx: ToolExecutionContext): PdfAnalyzerClient | null {
  const config = ctx.pdfAnalyzer;
  if (!config || !config.baseUrl) return null;
  return new PdfAnalyzerClient({ baseUrl: config.baseUrl, token: config.token });
}

/**
 * 把 anchorId 解析成段落索引。
 *
 * anchorId 形如 `p_123`，数字部分就是段落索引。这个映射**有意**做成显式解析：
 * 一旦哪天 anchorId 的格式变了，这里会立刻测试失败，而不是悄悄指向错误的段落。
 */
export function anchorIdToParagraphIndex(anchorId: string): number | null {
  const match = /^p_(\d+)$/.exec(anchorId.trim());
  if (!match) return null;
  const index = Number.parseInt(match[1]!, 10);
  return Number.isFinite(index) ? index : null;
}

/** 索引里的锚点种类。 */
export type AnchorKind = "paragraph" | "table" | "field" | "bookmark" | "section" | "cell";

const ANCHOR_PREFIX: Record<string, AnchorKind> = {
  p: "paragraph",
  t: "table",
  fld: "field",
  bm: "bookmark",
  sec: "section",
};

/**
 * 解析任意种类的锚点，返回种类与下标。
 *
 * 为什么不再只认 `p_N`：索引里本来就有 `t_0`（表格）、`fld_1`（域）、
 * `bm_2`（书签）、`sec_0`（分节）。只认段落前缀会让"检查第 1 个表格"
 * 直接失败，而模型无从知道错在哪。
 *
 * 同时容忍几种常见误写：`table:0`、`table_0`、`tbl_0`、`P_3`。
 * 这些不是"猜"——它们都是同一个意思的不同写法，纠正它们不会掩盖任何歧义；
 * 而拒绝它们只会让模型反复重试同一个工具。
 */
export function parseAnchorId(anchorId: string): { kind: AnchorKind; index: number } | null {
  const raw = anchorId.trim();
  if (raw.length === 0) return null;

  // 单元格锚点 t_0r1c2：单独识别，否则会被表格规则截断成 t_0。
  const cell = /^t_(\d+)r(\d+)c(\d+)$/i.exec(raw);
  if (cell) {
    return { kind: "cell", index: Number.parseInt(cell[1]!, 10) };
  }

  const normalised = raw
    .replace(/^table[:\-_]?/i, "t_")
    .replace(/^tbl[:\-_]?/i, "t_")
    .replace(/^paragraph[:\-_]?/i, "p_")
    .replace(/^para[:\-_]?/i, "p_");

  const match = /^(p|t|fld|bm|sec)_(\d+)$/i.exec(normalised);
  if (!match) return null;
  const kind = ANCHOR_PREFIX[match[1]!.toLowerCase()];
  if (!kind) return null;
  const index = Number.parseInt(match[2]!, 10);
  return Number.isFinite(index) ? { kind, index } : null;
}

/**
 * 把锚点解析失败翻译成"你该传什么"。
 *
 * 只回一句"无法解析锚点 table:0"，模型没有任何线索，只能重复同一个错误。
 * 这里直接把它传的东西和正确格式摆在一起。
 */
export function describeAnchorExpectation(anchorId: string): string {
  return (
    `无法解析锚点「${anchorId}」。锚点形如 p_12（第 12 段）、t_0（第 1 个表格）、` +
    `fld_1（第 2 个域）、bm_2（第 3 个书签）、sec_0（第 1 节）。` +
    `请先用 read_paragraphs 或 get_outline 拿到真实锚点，不要自己编号。`
  );
}

/**
 * 跨段删除的下标序列：从大到小。
 *
 * 抽成纯函数是因为这个顺序正确性完全可以在 Node 里断言，
 * 而它一旦写错，用户看到的是"删了 3 段但只少了 1 段"这种极难复现的问题。
 */
export function paragraphIndexesDescending(start: number, end: number): number[] {
  const out: number[] = [];
  for (let index = end; index >= start; index -= 1) out.push(index);
  return out;
}

/**
 * delete_range 的**完整**目标段落区间。
 *
 * 抽成纯函数是因为它现在有两处调用方：
 * 1. 执行器（真正逐段删除）；
 * 2. 策略层（把 range 展开成锚点做保护检查）。
 *
 * 两边各写一遍的结果是"保护检查看的是 A 范围，删除执行的是 B 范围"——
 * 那正是「删除操作能漏过参考文献保护」这个问题的成因。
 */
export interface DeleteRangeTargets {
  start: number;
  end: number;
}

export function resolveDeleteRange(range: Record<string, unknown>):
  | { ok: true; targets: DeleteRangeTargets }
  | { ok: false; code: "TargetNotFound" | "SchemaValidation"; message: string } {
  const anchorId = asString(range.anchorId);
  const anchorIndex = anchorId ? anchorIdToParagraphIndex(anchorId) : null;
  if (anchorId && anchorIndex === null) {
    return { ok: false, code: "TargetNotFound", message: `无法解析锚点 ${anchorId}` };
  }
  const start = typeof range.startParagraph === "number" ? Math.max(0, Math.floor(range.startParagraph)) : anchorIndex;
  const end =
    typeof range.endParagraph === "number"
      ? Math.max(0, Math.floor(range.endParagraph))
      : start;
  if (start === null || end === null) {
    return { ok: false, code: "SchemaValidation", message: "缺少 range.startParagraph 或 range.anchorId" };
  }
  if (end < start) {
    return { ok: false, code: "SchemaValidation", message: "endParagraph 不能小于 startParagraph" };
  }
  return { ok: true, targets: { start, end } };
}

/**
 * 单次 delete_range 允许删除的最大段落数。
 *
 * 这个数字不是性能上限，是**可核对性上限**：一次删 50 段已经很难逐条确认，
 * 再多就只能盲删。超过时应拆成多次，让用户有机会在中间叫停。
 */
export const MAX_DELETE_PARAGRAPHS = 50;

/**
 * 页边距推断是否可能高估（右/下边）。
 *
 * 服务端用「全文档正文块外接矩形」反推页边距：
 * - top/left 是可靠**下界**（正文块不会越过真实边距）；
 * - right/bottom 是**上界**，可能高估——高估时正文区变小，
 *   真实留白被算进页边距，模型看到的是「没有问题」。
 *
 * 所以只要有一边是 upper-bound，就该提醒模型不要盲信「未发现异常」。
 */
export function hasUnreliableMargin(
  confidence: { top?: string; left?: string; right?: string; bottom?: string } | undefined,
): boolean {
  if (!confidence) return false;
  return confidence.right === "upper-bound" || confidence.bottom === "upper-bound";
}

/** 批量锚点 → TargetRef；任一无法解析就整体失败（失败关闭）。 */
export function anchorsToTargets(anchorIds: unknown): TargetRef[] | null {
  if (!Array.isArray(anchorIds) || anchorIds.length === 0) return null;
  const targets: TargetRef[] = [];
  for (const id of anchorIds) {
    if (typeof id !== "string") return null;
    const index = anchorIdToParagraphIndex(id);
    if (index === null) return null;
    targets.push({ paragraphIndex: index });
  }
  return targets;
}

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as Record<string, unknown>) : {};
}

function asString(value: unknown): string | null {
  return typeof value === "string" ? value : null;
}

/** writer 的 WriteOutcome 形状（不 import 以免把 writer 的类型耦合进来）。 */
interface WriteOutcomeLike {
  ok: boolean;
  dryRun: boolean;
  data?: unknown;
  verification?: VerificationResult;
  error?: { code: string; message: string };
}

/** 把 writer 的结果翻译成 ToolResult，保留验证结果与错误码。 */
function fromWriteOutcome(outcome: WriteOutcomeLike): ToolResult {
  if (!outcome.ok) {
    const code = outcome.error?.code ?? "AdapterFailure";
    return { ...toolErr(code as never, outcome.error?.message ?? "写操作失败"), data: outcome.data, verification: outcome.verification };
  }
  return toolOk(outcome.data ?? null, {
    verification: outcome.verification,
    ...(outcome.dryRun ? { warnings: ["dryRun：未写入文档"] } : {}),
  });
}

/** 从文档索引取节点；取不到说明锚点已失效。 */
function requireNode(ctx: ToolExecutionContext, anchorId: string): DocumentNode | ToolResult {
  if (!ctx.index) {
    return toolErr("CapabilityMissing", "文档索引尚未建立，无法解析锚点。请先打开文档并等待索引完成。");
  }
  const node = ctx.index.getNode(anchorId);
  if (!node) {
    return toolErr("TargetNotFound", `锚点 ${anchorId} 不存在，文档可能已被修改。请重新读取文档。`);
  }
  return node;
}

/**
 * 参考文献区覆盖的段落下标集合。
 *
 * 抽成独立函数而不是内联：三处地方都需要这个判断（set_superscript / 未来的批量操作 /
 * 诊断），而且它依赖 index 与 scanCitations 两件事，内联会让每个调用点都重复一遍。
 *
 * 索引不可用时返回空集合：宁可让保护失效也不阻断写入——
 * 但这是有意的取舍，因此调用方必须已经通过 requireNode 之类的检查保证索引存在。
 */
async function bibliographyParagraphIndexes(
  ctx: ToolExecutionContext,
): Promise<{ ok: true; indexes: Set<number> } | { ok: false; message: string }> {
  /*
   * 保护未知就不写（fail-closed）。
   *
   * 之前扫描失败会返回空集合——那等于"没有受保护区域"，
   * 于是参考文献区的 [1] 会被当作正文引用改成上标，而用户最担心的正是这件事。
   * 注释里写着"由 warnings 如实告知"，但那条 warning 从来没有被发出过。
   */
  if (!ctx.index) {
    return { ok: false, message: "文档索引尚未建立，无法确认参考文献区。为避免误改，本次上标操作已取消。" };
  }
  try {
    /*
     * 不要带 limit：这是**保护参考文献区**的判断依据，
     * 截断意味着"后面的段落不受保护"——用户最怕的
     * 「参考文献的 [1] 全变成上标」就会发生。
     * 索引本身有上限（MAX_INDEXED_PARAGRAPHS），这里不需要再截。
     */
    const nodes = ctx.index.query({}).filter((n) => /^p_\d+$/.test(n.anchorId)).map((n) => ({
      anchorId: n.anchorId,
      text: n.text,
      type: n.type,
    }));
    const result = await scanCitations({ nodes });
    return { ok: true, indexes: new Set(result.bibliographyIndexes) };
  } catch (error) {
    return {
      ok: false,
      message: `无法扫描参考文献区（${(error as Error).message}），为避免误改，本次上标操作已取消。`,
    };
  }
}

function isToolResult(value: unknown): value is ToolResult {
  return typeof value === "object" && value !== null && "ok" in value && typeof (value as ToolResult).ok === "boolean";
}

/**
 * 合并多次写操作的结果。
 *
 * 语义：全部成功才算成功；任何一次失败都整体失败。
 * 不做"部分成功"——那会让模型以为可以继续，而文档已经处于中间状态。
 *
 * **但"整体失败"不等于"什么都没写"。** 一个工具先改了几段、随后有一段校验失败时，
 * 前面那几段已经在文档里了。之前这里把这一批的写入明细整包丢掉，
 * 于是汇总层拿不到 undoSteps，执行器据此漏回滚——或退到撤销栈的错误位置。
 *
 * 现在失败分支也带上 data：
 * - `undoSteps` = **确认写入成功的次数**（回滚要按它退，多退一步会吃掉用户自己的编辑）；
 * - `partial` 明确表示"改了一部分"；
 * - `writeUncertain` 表示失败的那一次**可能也写进去了**（读回校验失败、写入中途抛错）。
 */
function mergeOutcomes(outcomes: WriteOutcomeLike[], expected: number): ToolResult {
  const failed = outcomes.filter((o) => !o.ok);
  if (failed.length > 0) {
    const first = failed[0]!;
    const succeeded = outcomes.filter((o) => o.ok);
    const uncertain = failed.some((o) => (o.data as { writeUncertain?: boolean } | undefined)?.writeUncertain === true);
    /*
     * 失败消息绝不能留空。
     *
     * 之前是 `${failed.length}/${expected} 处操作失败：${first.error?.message ?? ""}`，
     * 当 writer 返回 ok:false 但没有 error 时，用户看到的是
     * "1/1 处操作失败：" ——冒号后面什么都没有，完全无法判断发生了什么。
     *
     * 现在 writer 的校验失败一定带 error（见 verificationFailure），
     * 但这里仍然保留兜底文案：任何未来的失败路径都不该产出半句话。
     */
    const detail = first.error?.message?.trim();
    return {
      ...toolErr(
        (first.error?.code ?? "AdapterFailure") as never,
        `${failed.length}/${expected} 处操作失败：${detail && detail.length > 0 ? detail : "写操作未通过读回校验，文档可能已被改动，建议先撤销再重试"}` +
          (succeeded.length > 0
            ? `（其中 ${succeeded.length} 处已经写入并留在文档里，需要回滚）`
            : ""),
      ),
      data: {
        attempted: outcomes.length,
        expected,
        succeeded: succeeded.length,
        failed: failed.length,
        // 回滚只能退"确认写成功的那些步"，不能把失败的那一次也算进去。
        undoSteps: succeeded.length,
        changedCount: succeeded.length,
        alreadyCount: 0,
        partial: succeeded.length > 0,
        writeUncertain: uncertain,
        firstFailure: {
          code: first.error?.code ?? "AdapterFailure",
          message: detail && detail.length > 0 ? detail : "写操作未通过读回校验",
        },
      },
      ...(first.verification ? { verification: first.verification } : {}),
    };
  }

  const verifications = outcomes
    .map((o) => o.verification)
    .filter((v): v is VerificationResult => Boolean(v));
  const checks: VerificationCheck[] = verifications.flatMap((v) => v.checks);
  const passed = verifications.every((v) => v.passed);
  const merged: VerificationResult | undefined =
    verifications.length > 0
      ? {
          passed,
          level: verifications[0]!.level,
          checks,
          warnings: verifications.flatMap((v) => v.warnings),
          rollbackRecommended: verifications.some((v) => v.rollbackRecommended),
        }
      : undefined;

  return toolOk(
    { applied: outcomes.length, dryRun: outcomes[0]?.dryRun ?? false },
    {
      verification: merged,
      ...(outcomes[0]?.dryRun ? { warnings: ["dryRun：未写入文档"] } : {}),
    },
  );
}

/**
 * 测试用出口：把 mergeOutcomes 暴露出来。
 *
 * 它是"批量写入失败后还留下了什么"的唯一汇总点，而这条逻辑完全可以在 Node 里断言。
 * 不导出会让它只能靠"读代码"确认——而这正是之前漏掉写入明细的地方。
 */
export function mergeOutcomesForTest(outcomes: WriteOutcomeLike[]): ToolResult {
  return mergeOutcomes(outcomes, outcomes.length);
}

/**
 * 执行一个语义工具。
 *
 * 未实现的工具返回 CapabilityMissing，并列出已接入的能力，
 * 让模型能自己换一种做法，而不是反复重试同一个不可用的工具。
 */
export async function executeTool(
  name: string,
  args: Record<string, unknown>,
  ctx: ToolExecutionContext,
  spec?: ToolSpec,
): Promise<ToolResult> {
  const dryRun = args.dryRun === true;

  if (spec && spec.sideEffect !== "read" && !ctx.writeAllowed) {
    return toolErr(
      "PolicyDenied",
      "当前模式不允许修改文档。请切换到「编辑」或「自主」模式，并在计划卡片上确认后再执行。",
    );
  }

  if (ctx.signal?.aborted) {
    return toolErr("Cancelled", "用户已取消");
  }

  try {
    switch (name) {
      // ---------------- 只读 ----------------
      case "get_document_info": {
        /*
         * 优先从**已建好的索引**里数，而不是再读一遍 Word。
         *
         * 实测问题：索引已经用正文 XML 兜底建成了（横幅上写着"已改用正文 XML"），
         * 但 get_document_info 又去 load 一次 paragraphs + tables + fields +
         * bookmarks + sections 五个集合——那正是刚刚失败过的那套调用，
         * 于是它稳定地再失败一次，用户看到"Word 调用失败：GeneralException"。
         *
         * 索引里本来就有这些数字。再读一遍 Word 既慢又会重蹈覆辙。
         */
        const fromIndex = ctx.index;
        if (fromIndex) {
          const count = (type: "paragraph" | "heading" | "table" | "field" | "bookmark" | "section") =>
            fromIndex.query({ type }).length;
          const info = {
            fullName: ctx.host.fullName,
            readOnly: ctx.host.readOnly,
            paragraphCount: count("paragraph") + count("heading"),
            sectionCount: count("section"),
            tableCount: count("table"),
            fieldCount: count("field"),
            bookmarkCount: count("bookmark"),
            officeVersion: ctx.host.officeVersion,
            /*
             * 来源必须说明。
             *
             * 降级索引（正文 XML）里表格/域/书签一律是 0——那不是"文档里没有"，
             * 而是"这次没读"。不说清楚，模型会据此断言"这篇文档没有表格"。
             */
            source: "index",
            ...(count("table") === 0 && count("field") === 0 && count("bookmark") === 0 && count("section") === 0
              ? {
                  warnings: [
                    "当前索引只包含段落：表格/域/书签/分节数量显示为 0 表示**未统计**，不代表文档里没有。需要这些数据请用 inspect_table 等工具逐个查。",
                  ],
                }
              : {}),
          };
          return toolOk(info);
        }

        // 没有索引时退回读 Word。只读必要的集合，减少一次 sync 的负载。
        const result = await readDocumentSnapshot({
          session: ctx.sessionTracker.current,
          includeStyles: false,
          includeTables: true,
          includeFields: true,
          includeBookmarks: true,
          includeSections: true,
          includePages: false,
          maxParagraphs: 1,
        });
        return toolOk({
          fullName: ctx.host.fullName,
          readOnly: ctx.host.readOnly,
          paragraphCount: result.stats.paragraphCount,
          sectionCount: result.stats.sectionCount,
          tableCount: result.stats.tableCount,
          fieldCount: result.stats.fieldCount,
          bookmarkCount: result.stats.bookmarkCount,
          officeVersion: ctx.host.officeVersion,
          source: "word",
        });
      }

      case "get_selection": {
        const text = ctx.selection === undefined ? await readSelectionText() : ctx.selection?.text ?? "";
        return toolOk({ text, isEmpty: text.trim().length === 0 });
      }

      case "read_paragraphs": {
        /*
         * 这个工具之前有三个"schema 说了但没做"的问题：
         * 1. `includeFormat` 完全被忽略——模型要格式，拿不到，只能猜；
         * 2. `range.endParagraph` 与 `range.anchorId` 被忽略，只认 startParagraph；
         * 3. 每次调用都**重新读一遍整篇文档**，而索引里早就有这些数据。
         *
         * 第 3 条在 2000 段的论文上尤其伤：一次 read_paragraphs 要几秒，
         * 而模型常常连着调好几次。
         */
        const range = asRecord(args.range);
        const anchorId = asString(range.anchorId);
        const requested = typeof args.limit === "number" ? args.limit : 50;
        // spec 声明的上限是 500；之前的 200 与文档不符。
        const limit = Math.max(1, Math.min(requested, 500));

        let start = typeof range.startParagraph === "number" ? Math.max(0, range.startParagraph) : 0;
        let end: number | null = typeof range.endParagraph === "number" ? Math.max(0, range.endParagraph) : null;

        // 锚点形式的范围：从该锚点开始读。
        if (anchorId) {
          const parsed = anchorIdToParagraphIndex(anchorId);
          if (parsed === null) return toolErr("TargetNotFound", `无法解析锚点 ${anchorId}`);
          start = parsed;
          end = null;
        }

        // 优先用已建好的索引：它是最新的（写入后会重建），且不用再碰 Word。
        const fromIndex = ctx.index ? ctx.index.query({}) : null;
        if (!fromIndex) {
          return toolErr("CapabilityMissing", "文档索引尚未建立，无法读取段落。请等待索引完成。");
        }

        const paragraphsAll = fromIndex.filter((n) => n.type === "paragraph" || n.type === "heading");
        const count = end !== null ? Math.max(0, Math.min(limit, end - start)) : limit;
        const slice = paragraphsAll.slice(start, start + count);

        const includeFormat = args.includeFormat === true;
        const rows = slice.map((n) => ({
          anchorId: n.anchorId,
          text: n.text,
          styleId: n.styleId,
          outlineLevel: n.outlineLevel,
          chapterPath: n.chapterPath ?? [],
          /*
           * includeFormat 为 true 时才带格式。格式快照包含字体名/字号/粗斜体/
           * 上标下标/对齐/缩进/行距——这是"检查格式是否符合规范"这类任务的必需数据。
           */
          ...(includeFormat ? { format: n.formatSnapshot ?? null } : {}),
        }));

        /*
         * 截断必须显式标注。
         *
         * `total` 一直在，但模型需要自己做 `start + count < total` 的算术才能知道还有没有。
         * 实测中模型很少做这个比较——它看到 50 段就当作"读完了"，
         * 而一篇 2000 段的论文还有 1950 段没读。
         */
        const consumedEnd = start + rows.length;
        const truncated = consumedEnd < paragraphsAll.length;
        /*
         * 两句话都要说，所以必须**拼成一个 hint**。
         *
         * 之前写成两个展开属性 `...{hint: A}` 和 `...{hint: B}`：
         * 后一个覆盖前一个，截断提示在默认参数下永远看不到——
         * 而那正是最需要看到的一句。
         */
        const hints: string[] = [];
        if (truncated) {
          hints.push(
            `本次返回第 ${start}–${consumedEnd - 1} 段（共 ${paragraphsAll.length} 段），` +
              `还有 ${paragraphsAll.length - consumedEnd} 段没读。` +
              `要继续读请传 range.startParagraph: ${consumedEnd}。不要只根据已读部分下结论。`,
          );
        }
        if (!includeFormat) hints.push("如需字体/段落格式，请传 includeFormat: true。");

        return toolOk({
          paragraphs: rows,
          start,
          count: rows.length,
          total: paragraphsAll.length,
          ...(truncated
            ? { truncated: true, remaining: paragraphsAll.length - consumedEnd, nextStart: consumedEnd }
            : {}),
          ...(hints.length > 0 ? { hint: hints.join(" ") } : {}),
        });
      }

      case "search_text": {
        const query = asString(args.query);
        if (!query) return toolErr("SchemaValidation", "缺少 query");
        if (!ctx.index) return toolErr("CapabilityMissing", "文档索引尚未建立");
        const limit = typeof args.limit === "number" ? args.limit : 20;

        /*
         * 多词 AND 检索 + 归一化匹配，而不是单串 includes。
         *
         * 模型很自然地会写"研究方法 访谈"这种多词查询，而原文里两个词
         * 往往不相邻。精确子串匹配返回 0 条，模型据此得出"文档里没有"
         * 的结论，然后开始凭印象编造。
         *
         * 这里先取全集再在本地排序：索引的 query 带 limit 会在**排序前**截断，
         * 那样高分结果可能根本进不来。
         */
        /*
         * chapterPath 与 nodeType 是 spec 里声明的过滤条件，
         * 必须真的生效——否则模型按"缩小到第 3 章"来搜，
         * 结果拿到全篇命中，它会以为第 3 章里真的有那么多。
         */
        const chapterPath = Array.isArray(args.chapterPath)
          ? args.chapterPath.filter((p): p is string => typeof p === "string")
          : [];
        const nodeType = asString(args.nodeType);

        const all = ctx.index.query({
          ...(chapterPath.length > 0 ? { chapterPathPrefix: chapterPath } : {}),
          ...(nodeType ? { type: nodeType as never } : {}),
        });
        /*
         * 先算**全部**命中，再截取前 limit 条。
         *
         * 之前直接把 limit 传给检索函数，于是返回的 count 是"截取后的条数"。
         * 文档里 87 处命中、limit=20 时，模型看到 count=20——
         * 它会说"找到 20 处引用"，然后只处理这 20 处。
         * 这是"部分结果被当成全部"在检索上的形态。
         */
        const candidates = all.map((n) => ({
          anchorId: n.anchorId,
          text: n.text,
          ...(n.type ? { type: n.type } : {}),
          ...(n.styleId ? { styleId: n.styleId } : {}),
          chapterPath: n.chapterPath ?? [],
        }));
        const allHits = searchNodes(candidates, query, Number.MAX_SAFE_INTEGER, {
          caseSensitive: args.caseSensitive === true,
        });
        const ranked = allHits.slice(0, Math.max(0, limit));
        const truncatedHits = allHits.length > ranked.length;

        return toolOk({
          hits: ranked.map((hit) => ({
            anchorId: hit.node.anchorId,
            text: hit.node.text,
            styleId: hit.node.styleId,
            chapterPath: hit.node.chapterPath ?? [],
          })),
          count: ranked.length,
          /** 命中总数（不受 limit 影响）。模型必须据此知道"还有更多"。 */
          totalMatches: allHits.length,
          ...(truncatedHits ? { truncated: true } : {}),
          matchedTokens: ranked[0]?.matchedTokens ?? [],
          /*
           * 显式告诉模型"扫了多少段、命中多少条"。
           * 没有这个数字时，模型容易把"只返回 20 条"理解成"文档里只有 20 处"。
           */
          scanned: all.length,
          ...(ranked.length === 0
            ? {
                hint:
                  /*
                   * 区分两种"零命中"：
                   * - 这个类型索引里根本没有 → 告诉模型换工具（否则它会说"文档里没有公式"）；
                   * - 类型有但查询没中 → 告诉模型改查询。
                   */
                  nodeTypeHintOf(nodeType) ??
                  "没有命中。检索按「所有词都出现」匹配，可尝试：减少关键词、改用更短的词、或先用 get_outline 看章节标题。",
              }
            : truncatedHits
              ? {
                  hint:
                    `共 ${allHits.length} 处命中，这里只显示前 ${ranked.length} 条（按相关度排序）。` +
                    `要全部处理请提高 limit，或按章节分批（传 chapterPath）。不要只处理这 ${ranked.length} 条就当作完成了全部。`,
                }
              : {}),
        });
      }

      case "get_outline": {
        if (!ctx.index) return toolErr("CapabilityMissing", "文档索引尚未建立");
        // 默认 3 与 spec 一致；之前的 6 会让一部三级标题的论文返回上百条，
        // 而模型多数时候只需要到二级。
        const depth = typeof args.maxDepth === "number" ? args.maxDepth : 3;
        const headings = ctx.index
          .query({ type: "heading" })
          .filter((n) => (n.outlineLevel ?? 99) <= depth)
          .map((n) => ({
            anchorId: n.anchorId,
            text: n.text,
            level: n.outlineLevel,
            chapterPath: n.chapterPath ?? [],
          }));
        return toolOk({
          headings,
          count: headings.length,
          ...(headings.length === 0
            ? {
                hint:
                  "没有找到标题节点。可能是文档没有使用标题样式（而是手动加粗放大），" +
                  "这种情况下先用 read_paragraphs 看前几段确认结构。",
              }
            : {}),
        });
      }

      case "read_node": {
        const anchorId = asString(args.anchorId);
        if (!anchorId) return toolErr("SchemaValidation", "缺少 anchorId");
        const node = requireNode(ctx, anchorId);
        if (isToolResult(node)) return node;

        /*
         * includeOoxml 是 spec 声明的参数，之前被完全忽略。
         * 它在"确认这个段落的分页属性到底是什么"时是必需的——
         * Office.js 的 Paragraph 不暴露 keepWithNext / pageBreakBefore，
         * 只有 OOXML 里才看得到。
         */
        if (args.includeOoxml === true) {
          const index = anchorIdToParagraphIndex(anchorId);
          if (index === null) return toolOk({ node });
          try {
            const ooxml = await getParagraphOoxml(index);
            return toolOk({ node, ooxml });
          } catch (error) {
            // OOXML 读取失败不阻断：节点信息本身仍然有用。
            return toolOk({ node, ooxml: null, ooxmlError: (error as Error).message });
          }
        }
        return toolOk({ node });
      }

      // ---------------- 写：文本 ----------------
      case "replace_selection": {
        const text = asString(args.text);
        if (text === null) return toolErr("SchemaValidation", "缺少 text");
        if (ctx.selection === null) return toolErr("TargetNotFound", "请先在 Word 中选中一段正文，并重新发送修改指令。");
        if (ctx.selection) {
          const result = await replaceBoundSelection(ctx.selection, text, dryRun);
          const data = { ...result, undoSteps: result.applied, changedCount: result.applied, alreadyCount: Number(!dryRun && result.applied === 0) };
          if (result.verification?.passed === false) {
            return { ...toolErr("AdapterFailure", "替换后的选区文本与预览不一致。"), data, verification: result.verification };
          }
          return toolOk(data, { verification: result.verification });
        }
        return fromWriteOutcome(await replaceText({ useSelection: true }, text, { dryRun }));
      }

      case "insert_text": {
        const text = asString(args.text);
        const position = asString(args.position);
        if (text === null) return toolErr("SchemaValidation", "缺少 text");
        if (position !== "before" && position !== "after" && position !== "end") {
          return toolErr("SchemaValidation", "position 必须是 before / after / end");
        }
        // position=end 是"追加到文档末尾"，不是"插入到光标处"。
        // 之前这里用 useSelection，于是"在文末加一段结论"会插到光标所在处。
        let target: TargetRef = { documentEnd: true };
        if (position !== "end") {
          const anchorId = asString(args.anchorId);
          if (!anchorId) return toolErr("SchemaValidation", "position 为 before/after 时必须提供 anchorId");
          const index = anchorIdToParagraphIndex(anchorId);
          if (index === null) return toolErr("TargetNotFound", `无法解析锚点 ${anchorId}`);
          target = { paragraphIndex: index };
        }
        return fromWriteOutcome(await insertText(target, text, position, { dryRun }));
      }

      case "delete_range": {
        const range = asRecord(args.range);
        /*
         * rangeSchema 声明了三种定位方式：startParagraph/endParagraph、anchorId。
         * 之前只认 startParagraph——模型给 anchorId 会得到「缺少 range.startParagraph」，
         * 而 schema 明明告诉它可以这么传。用户说「删掉参考文献那一段」时，
         * 模型最自然的做法就是按锚点删。
         */
        const resolved = resolveDeleteRange(range);
        if (!resolved.ok) return toolErr(resolved.code, resolved.message);
        const { start, end } = resolved.targets;

        /*
         * 护栏一：单次删除的段落数上限。
         *
         * 这是 27 个工具里唯一能不可逆地毁掉文档的操作，而它之前**没有任何上限**。
         * 模型只要给出 {startParagraph: 0, endParagraph: 9999}，
         * 就会逐段删掉整篇文档——每一次都是一趟 Word.run，既慢又只能靠撤销栈回退。
         *
         * 50 段已经远超任何合理的单次编辑；再多就该拆成多次并逐次确认。
         */
        const span = end - start + 1;
        if (span > MAX_DELETE_PARAGRAPHS) {
          return toolErr(
            "SchemaValidation",
            `一次最多删除 ${MAX_DELETE_PARAGRAPHS} 段，本次请求 ${span} 段（第 ${start}–${end} 段）。` +
              `请先确认目标范围，再分成多次执行——一次删太多既无法逐条核对，出问题也难以回退。`,
          );
        }

        /*
         * 护栏二：范围必须落在文档内。
         *
         * 越界的下标在 writer 里会报"段落下标越界"，但那是逐段发现、逐段失败的，
         * 前面的段落已经被删掉了。先在索引上校验一次，避免"删了一半才发现越界"。
         */
        if (ctx.index) {
          // 一次取全集再过滤，而不是两次带类型查询：NodeLookup 的实现未必保证
          // 类型过滤一定生效（测试桩就常常忽略它），一次取全集最不容易出错。
          const all = ctx.index.query({});
          const paragraphs = all.filter((n) => n.type === "paragraph" || n.type === "heading").length;
          if (end >= paragraphs) {
            return toolErr(
              "TargetNotFound",
              `第 ${end} 段不存在（文档共 ${paragraphs} 段）。请先重新读取文档确认范围。`,
            );
          }
        }

        /*
         * 护栏三：删除范围里不能包含受保护的段落（参考文献区）。
         *
         * 之前这里没有任何保护检查——策略层的保护判定只认顶层的 anchorId / anchorIds，
         * 而 delete_range 的目标在 range 里，于是"删掉参考文献那一段"在保护检查里
         * 一个目标都没命中，计划获批后照删不误。
         *
         * 现在策略层会把 range 展开成锚点（policyGate.rangeAnchorIdsOf），
         * 这里再对**同一批目标**独立核一遍：保护判定不能只依赖上游一处。
         */
        const protectedScan = await bibliographyParagraphIndexes(ctx);
        if (!protectedScan.ok) {
          return toolErr(
            "CapabilityMissing",
            `${protectedScan.message.replace("本次上标操作已取消", "本次删除已取消")}`,
          );
        }
        const blocked = paragraphIndexesDescending(start, end).filter((index) =>
          protectedScan.indexes.has(index),
        );
        if (blocked.length > 0) {
          const shown = blocked
            .slice(0, 5)
            .map((index) => `p_${index}`)
            .join("、");
          return toolErr(
            "PolicyDenied",
            `删除范围包含参考文献区的段落（${shown}${blocked.length > 5 ? ` 等 ${blocked.length} 段` : ""}）。` +
              `参考文献条目不是正文，删除它会让引用编号全部错位。如果确实要删，请先单独确认目标范围。`,
          );
        }

        // 当前 writer 的 deleteRange 只接受单一段落目标；跨段删除要逐段执行并整体校验。
        // 必须**倒序**删除：删掉第 5 段后，原来的第 6 段会顶到下标 5，
        // 正序删会跳过一半段落、并且越删越偏。
        const indexes = paragraphIndexesDescending(start, end);
        const outcomes: WriteOutcomeLike[] = [];
        for (const index of indexes) {
          outcomes.push(await deleteRange({ paragraphIndex: index }, { dryRun }));
        }
        return mergeOutcomes(outcomes, indexes.length);
      }

      // ---------------- 写：格式 ----------------
      case "format_text": {
        const targets = anchorsToTargets(args.anchorIds);
        if (!targets) return toolErr("SchemaValidation", "anchorIds 必须是非空的 p_N 形式锚点数组");
        const format = asRecord(args.format) as FontFormatInput;
        if (Object.keys(format).length === 0) return toolErr("SchemaValidation", "format 不能为空");
        if (typeof format.bold === "boolean" && Object.keys(format).length === 1) {
          const indexes = [...new Set(targets.map((target) => target.paragraphIndex!))];
          return fromWriteOutcome(await setParagraphsBold(indexes.map((index) => ({
            index,
            text: ctx.index?.getNode(`p_${index}`)?.text,
          })), format.bold, dryRun));
        }
        const outcomes: WriteOutcomeLike[] = [];
        for (const target of targets) outcomes.push(await formatText(target, format, { dryRun }));
        return mergeOutcomes(outcomes, targets.length);
      }

      case "format_paragraph": {
        const targets = anchorsToTargets(args.anchorIds);
        if (!targets) return toolErr("SchemaValidation", "anchorIds 必须是非空的 p_N 形式锚点数组");
        const format = asRecord(args.format) as ParagraphFormatInput;
        if (Object.keys(format).length === 0) return toolErr("SchemaValidation", "format 不能为空");

        /*
         * 单位陷阱：lineSpacing 是**磅**。
         * 中文用户说"1.5 倍行距"，模型很可能直接传 lineSpacing: 1.5，
         * 那会得到 1.5 磅——文字挤成一团，而且"写成功了"。
         * 这里在写入前拦住，并指出正确字段。
         */
        if (typeof format.lineSpacing === "number" && format.lineSpacing > 0 && format.lineSpacing < 6) {
          return toolErr(
            "SchemaValidation",
            `lineSpacing 的单位是磅，${format.lineSpacing} 磅会把文字挤成一团。` +
              `如果你要的是「${format.lineSpacing} 倍行距」，请改用 lineSpacingMultiple: ${format.lineSpacing}。`,
          );
        }

        /*
         * 首行缩进的单位陷阱：`firstLineIndent` 是**磅**。
         * 用户说"首行缩进 2 字符"、模型传 2，会得到 2 磅——几乎看不出来的缩进。
         * 同样在写入前拦住。
         */
        if (
          typeof format.firstLineIndent === "number" &&
          format.firstLineIndent > 0 &&
          format.firstLineIndent < 6 &&
          format.firstLineIndentChars === undefined
        ) {
          return toolErr(
            "SchemaValidation",
            `firstLineIndent 的单位是磅，${format.firstLineIndent} 磅几乎看不出缩进。` +
              `如果你要的是「首行缩进 ${format.firstLineIndent} 字符」，请改用 firstLineIndentChars: ${format.firstLineIndent}。`,
          );
        }

        for (const [field, charsField] of [
          ["leftIndent", "leftIndentChars"],
          ["rightIndent", "rightIndentChars"],
        ] as const) {
          const value = format[field];
          if (typeof value === "number" && value > 0 && value < 6 && format[charsField] === undefined) {
            return toolErr(
              "SchemaValidation",
              `${field} 的单位是磅，${value} 磅几乎看不出缩进。` +
                `如果你要的是「缩进 ${value} 字符」，请改用 ${charsField}: ${value}。`,
            );
          }
        }

        const outcomes: WriteOutcomeLike[] = [];
        for (const target of targets) {
          /*
           * 这两个属性 Office.js 没有对应能力，只能走 OOXML；
           * 同一段的其他格式属性仍走 Office.js，所以拆成两步。
           */
          if (typeof format.lineSpacingMultiple === "number") {
            outcomes.push(await setLineSpacingMultiple(target, format.lineSpacingMultiple, { dryRun }));
          }
          const indentChars: { firstLineIndentChars?: number; leftIndentChars?: number; rightIndentChars?: number } = {};
          if (typeof format.firstLineIndentChars === "number") indentChars.firstLineIndentChars = format.firstLineIndentChars;
          if (typeof format.leftIndentChars === "number") indentChars.leftIndentChars = format.leftIndentChars;
          if (typeof format.rightIndentChars === "number") indentChars.rightIndentChars = format.rightIndentChars;
          if (Object.keys(indentChars).length > 0) {
            outcomes.push(await setParagraphIndentChars(target, indentChars, { dryRun }));
          }
          // 其余属性走 Office.js（OOXML 路径处理不了的那部分）。
          const {
            lineSpacingMultiple: _lsm,
            firstLineIndentChars: _fli,
            leftIndentChars: _lic,
            rightIndentChars: _ric,
            ...plain
          } = format;
          void _lsm;
          void _fli;
          void _lic;
          void _ric;
          if (Object.keys(plain).length > 0) {
            outcomes.push(await formatParagraph(target, plain, { dryRun }));
          }
        }
        return mergeOutcomes(outcomes, outcomes.length);
      }

      case "apply_style": {
        const targets = anchorsToTargets(args.anchorIds);
        const styleId = asString(args.styleId);
        if (!targets) return toolErr("SchemaValidation", "anchorIds 必须是非空的 p_N 形式锚点数组");
        if (!styleId) return toolErr("SchemaValidation", "缺少 styleId");
        // 中文版 Word 的样式名是「标题 1」，英文版是「Heading 1」；
        // 模型往往按英文名传参，直接写 range.style 会失败。先解析成文档里真实存在的名称。
        const resolution = await resolveStyleName(styleId);
        if (!resolution.ok) {
          return toolErr("TargetNotFound", resolution.message, { detail: resolution.available });
        }
        const outcomes: WriteOutcomeLike[] = [];
        for (const target of targets) outcomes.push(await applyStyle(target, resolution.name, { dryRun }));
        return mergeOutcomes(outcomes, targets.length);
      }

      case "set_superscript": {
        const targets = anchorsToTargets(args.anchorIds);
        if (!targets) return toolErr("SchemaValidation", "anchorIds 必须是非空的 p_N 形式锚点数组");
        const protectedScan = await bibliographyParagraphIndexes(ctx);
        if (!protectedScan.ok) return toolErr("CapabilityMissing", protectedScan.message);

        const indexes = [...new Set(targets.map((target) => target.paragraphIndex!))];
        const editable = indexes.filter((index) => !protectedScan.indexes.has(index));
        const outcome = await superscriptCitations(editable.map((index) => ({
          index,
          text: ctx.index?.getNode(`p_${index}`)?.text,
        })), { dryRun, pattern: asString(args.citationPattern) ?? undefined });

        const warnings = editable.length < indexes.length ? ["参考文献区已跳过"] : [];
        const passed = outcome.checks.every((check) => check.passed);
        const verification: VerificationResult | undefined = dryRun ? undefined : {
          passed, level: "format", checks: outcome.checks, warnings, rollbackRecommended: !passed,
        };
        const applied = outcome.changed;
        const data = {
          applied: applied.slice(0, 100),
          undoSteps: outcome.undoSteps,
          changedCount: applied.length,
          alreadyCount: outcome.already.length,
          appliedCount: applied.length,
          appliedTruncated: applied.length > 100,
          appliedShown: Math.min(applied.length, 100),
          skipped: indexes.filter((index) => protectedScan.indexes.has(index)).map((index) => ({ text: `p_${index}`, reason: "位于参考文献区" })),
          dryRun,
          detail: applied.length === 0 && outcome.already.length === 0
            ? "未在目标段落中找到引用标记。"
            : `待处理或已处理 ${applied.length} 处，已符合 ${outcome.already.length} 处。`,
          writeUncertain: outcome.writeUncertain,
        };
        if (!passed) return { ...toolErr("AdapterFailure", "引用上标写入后读回不一致。"), data, verification, warnings };
        return toolOk(data, { verification, warnings });
      }

      // ---------------- 写：版面 ----------------
      case "set_paragraph_layout": {
        const targets = anchorsToTargets(args.anchorIds);
        if (!targets) return toolErr("SchemaValidation", "anchorIds 必须是非空的 p_N 形式锚点数组");
        const rawLayout = asRecord(args.layout);
        if (Object.keys(rawLayout).length === 0) return toolErr("SchemaValidation", "layout 不能为空");
        const layout = normalizeLayoutPatch(rawLayout);
        if (!layout) {
          return toolErr(
            "SchemaValidation",
            `layout 里没有可识别的属性。可用：pageBreakBefore、keepWithNext、keepLinesTogether、widowControl。` +
              `收到的是：${Object.keys(rawLayout).join("、")}`,
          );
        }

        /*
         * 路由（计划 4.5.2）：优先 COM，失败或不可用时降级到 OOXML。
         *
         * 为什么 COM 优先：ParagraphFormat 是 Word 自己的对象模型，
         * 写进去就是"真的生效"，且 COM 侧能直接读回属性做验证；
         * OOXML 补丁要自己拼 XML、自己解析回来验证，链条更长也更脆。
         * 但 COM 需要 Bridge 服务，用户可能没装——所以必须保留 OOXML 路径。
         */
        if (!dryRun) {
          const com = await tryComParagraphLayout(ctx, targets, layout);
          if (com !== null) return com;
        }

        const outcomes: WriteOutcomeLike[] = [];
        for (const target of targets) {
          const index = target.paragraphIndex;
          if (typeof index !== "number") return toolErr("SchemaValidation", "内部错误：目标缺少段落索引");
          outcomes.push(await setParagraphLayout(index, layout, { dryRun }));
        }
        return mergeOutcomes(outcomes, targets.length);
      }

      case "set_table_row_cant_split": {
        const anchorId = asString(args.anchorId);
        if (!anchorId) return toolErr("SchemaValidation", "缺少 anchorId");
        const parsed = parseAnchorId(anchorId);
        if (!parsed) return toolErr("TargetNotFound", describeAnchorExpectation(anchorId));
        if (parsed.kind !== "table" && parsed.kind !== "cell") {
          return toolErr("TargetNotFound", `${anchorId} 不是表格锚点，set_table_row_cant_split 需要 t_0 这样的表格锚点。`);
        }
        const tableIndex = parsed.index;
        const rowIndexes = Array.isArray(args.rowIndexes)
          ? (args.rowIndexes as number[])
          : [typeof args.rowIndex === "number" ? args.rowIndex : 0];
        const cantSplit = args.cantSplit !== false;
        const outcomes: WriteOutcomeLike[] = [];
        for (const rowIndex of rowIndexes) {
          outcomes.push(await setTableRowCantSplit(tableIndex, rowIndex, cantSplit, { dryRun }));
        }
        return mergeOutcomes(outcomes, rowIndexes.length);
      }

      // ---------------- 只读：页面 ----------------
      case "get_page_count": {
        const result = await readPageCount();
        if (result.source === "unavailable") {
          return toolErr("CapabilityMissing", result.detail);
        }
        return toolOk({ pageCount: result.pageCount, source: result.source, detail: result.detail });
      }

      case "get_page_of_node": {
        const anchorId = asString(args.anchorId);
        if (!anchorId) return toolErr("SchemaValidation", "缺少 anchorId");
        const index = anchorIdToParagraphIndex(anchorId);
        if (index === null) return toolErr("TargetNotFound", `无法解析锚点 ${anchorId}`);
        const result = await readNodePage(index);
        if (result.source === "unavailable" || result.pageIndex === null) {
          return toolErr("CapabilityMissing", result.detail);
        }
        return toolOk({ anchorId, pageIndex: result.pageIndex, source: result.source });
      }

      // ---------------- 只读：版面与表格 ----------------
      case "inspect_layout": {
        const anchorIds = Array.isArray(args.anchorIds) ? (args.anchorIds as string[]) : [];
        if (anchorIds.length === 0) return toolErr("SchemaValidation", "anchorIds 不能为空");
        const layouts = [];
        for (const anchorId of anchorIds) {
          const index = anchorIdToParagraphIndex(anchorId);
          if (index === null) return toolErr("TargetNotFound", `无法解析锚点 ${anchorId}`);
          // 分页属性的真相在 w:pPr 里：Office.js 的 paragraph 对象不暴露
          // pageBreakBefore / keepNext，只能从 OOXML 片段读。
          const xml = await getParagraphOoxml(index);
          const props = readParagraphPropertiesFromXml(xml);
          /*
           * OOXML 截到 2000 字符是为了别把上下文烧光，但**必须标注**：
           * 模型看到半截 XML 却以为完整时，会据此判断"没有这个属性"。
           */
          const OOXML_PREVIEW_CHARS = 2000;
          layouts.push({
            anchorId,
            ...props,
            ooxml: xml.slice(0, OOXML_PREVIEW_CHARS),
            ooxmlLength: xml.length,
            ...(xml.length > OOXML_PREVIEW_CHARS ? { ooxmlTruncated: true } : {}),
          });
        }
        return toolOk({ layouts, count: layouts.length });
      }

      case "inspect_table": {
        const anchorId = asString(args.anchorId);
        if (!anchorId) return toolErr("SchemaValidation", "缺少 anchorId");
        /*
         * 表格锚点是 t_0，不是 p_0。
         *
         * 之前这里用的是段落解析器，于是 t_0 一定解析失败——
         * 而模型完全不知道表格锚点长什么样，只能凭猜写 table:0，
         * 然后拿到一句"无法解析锚点"，再猜一次。
         * 现在认所有种类的前缀，并容忍 table:0 / table_0 / tbl_0 这几种写法。
         */
        const parsed = parseAnchorId(anchorId);
        if (!parsed) return toolErr("TargetNotFound", describeAnchorExpectation(anchorId));
        if (parsed.kind !== "table" && parsed.kind !== "cell") {
          return toolErr("TargetNotFound", `${anchorId} 不是表格锚点，inspect_table 需要 t_0、t_1 这样的表格锚点。`);
        }
        const info = await readTableInfo(parsed.index);
        return toolOk(info);
      }

      case "measure_page_gaps": {
        /*
         * 留白测量的完整链路：
         *   1. 任务窗格用 Office.js 导出 PDF（不落盘，直接拿到字节）；
         *   2. 把字节 base64 后交给 PDF Analyzer；
         *   3. 服务用 PyMuPDF 逐页量几何，返回每页留白与分类。
         *
         * 为什么不在任务窗格内做 PDF 解析：那要引入几十 MB 的解析库，
         * 而 WebView2 的内存预算是这个产品最紧的资源之一。
         */
        const client = pdfClient(ctx);
        if (!client) {
          return toolErr(
            "CapabilityMissing",
            "未配置 PDF Analyzer 服务地址或 token。请在设置里填写 PDF Analyzer 区域（默认 http://127.0.0.1:5180，token 位于 pdf-analyzer.token）。",
          );
        }

        const health = await client.health();
        if (!health?.ok) {
          return toolErr(
            "CapabilityMissing",
            `PDF Analyzer 不可达（${client.status.error ?? "未启动"}）。请先启动 services/pdf-analyzer。`,
          );
        }

        const collected = await collectDocumentFile("pdf", { signal: ctx.signal, timeoutMs: 90_000 });
        const analyzed = await client.analyze({
          base64: bytesToBase64(collected.data),
          options: {
            includeText: false,
            ...(typeof args.fromPage === "number" ? { fromPage: args.fromPage } : {}),
            ...(typeof args.toPage === "number" ? { toPage: args.toPage } : {}),
            ...(typeof args.maxPages === "number" ? { maxPages: args.maxPages } : {}),
          },
        });

        /*
         * 只把"有问题的页"交给模型。
         * 30 页的完整几何数据会直接烧光上下文预算，而其中绝大多数是 normal。
         */
        const problems = selectProblemPages(analyzed, {
          minGapPt: typeof args.minGapPt === "number" ? args.minGapPt : 40,
        });

        /*
         * 区分"文档总页数"与"本次分析的页数"。
         *
         * 分析器返回的 `pageCount` 是**本次分析的页数**。之前直接把它当总页数用，
         * 于是 `maxPages: 10` 分析 30 页文档时会告诉模型"共 10 页，未发现异常留白"——
         * 模型据此断定全文没问题，而剩下 20 页根本没看。
         */
        const coverage = summarizeCoverage(analyzed);
        const { totalPages, analyzedPages, partial, rangeText } = coverage;

        return toolOk({
          pageCount: totalPages,
          analyzedPageCount: analyzedPages,
          ...(analyzed.analyzedRange ? { analyzedRange: analyzed.analyzedRange } : {}),
          ...(coverage.samplingWarning ? { samplingWarning: coverage.samplingWarning } : {}),
          documentMargins: analyzed.documentMargins,
          documentContentArea: analyzed.documentContentArea,
          marginSource: analyzed.marginSource,
          /*
           * 页边距的可靠程度必须交给模型。
           *
           * 服务端用"全文档正文块外接矩形"反推页边距：左边和上边是可靠下界，
           * 右边和下边**可能高估**——一旦高估，正文区就比实际小，
           * 于是真实存在的留白会被算进"页边距"里，模型看到的就是"没有问题"。
           *
           * 这个信号服务端一直在发（README 第 90 行专门解释），addin 却从来没读。
           */
          ...(analyzed.marginConfidence ? { marginConfidence: analyzed.marginConfidence } : {}),
          problemCount: problems.length,
          problems: problems.slice(0, 40).map((page) => ({
            pageIndex: page.index,
            classification: page.blankSpace.classification,
            classificationLabel: CLASSIFICATION_LABEL[page.blankSpace.classification],
            bottomGapPt: Math.round(page.blankSpace.bottomGapPt * 10) / 10,
            topGapPt: Math.round(page.blankSpace.topGapPt * 10) / 10,
            coverage: Math.round(page.coverage * 100) / 100,
            reason: page.blankSpace.reason,
          })),
          /*
           * 「未发现异常」这句话的可信度取决于页边距算得准不准。
           * 右/下边距是高估方向时，真实留白会被吞进页边距里，
           * 于是"没问题"这个结论本身就不牢靠——必须说出来。
           */
          ...(hasUnreliableMargin(analyzed.marginConfidence)
            ? {
                marginWarning:
                  "页边距是从 PDF 正文块反推的：右/下边距可能被高估。" +
                  "高估时真实留白会被算进页边距，表现为「未发现异常」——" +
                  "如果用户明确说某页底部空了一大块，请以用户描述为准，改用 get_page_of_node 逐页核对。",
              }
            : {}),
          detail:
            problems.length === 0
              ? partial
                ? `文档共 ${totalPages} 页，本次只分析了 ${analyzedPages} 页${rangeText}，这些页面未发现异常留白——不代表全文。`
                : `共 ${totalPages} 页，未发现异常留白。`
              : `共 ${totalPages} 页${partial ? `（本次分析 ${analyzedPages} 页）` : ""}，` +
                `${problems.length} 页存在异常留白（已按留白大小排序，最多显示 40 页）。`,
        });
      }

      // ---------------- 只读：引用 ----------------
      case "scan_citations": {
        if (!ctx.index) return toolErr("CapabilityMissing", "文档索引尚未建立");
        /*
         * 上限 5000 是防止超大文档把内存打爆。但**截断必须说出来**：
         * 静默只扫前 5000 个节点，用户会以为"全文只有这么多引用"。
         */
        const SCAN_LIMIT = 5000;
        const scannedNodes = ctx.index.query({ limit: SCAN_LIMIT });
        const nodes = scannedNodes.map((n) => ({
          anchorId: n.anchorId,
          text: n.text,
          type: n.type,
        }));
        const result = await scanCitations({
          pattern: asString(args.pattern) ?? undefined,
          nodes,
        });
        /*
         * includeBibliography 默认 true（与 spec 一致）。
         * 设为 false 时不返回参考文献区信息——有些调用方只关心正文引用位置，
         * 多返回的 bibliographyIndexes 会让模型误以为那也是要上标的目标。
         */
        const includeBibliography = args.includeBibliography !== false;
        const nodeCount = ctx.index.query({}).length;
        return toolOk({
          citations: result.citations,
          count: result.citations.length,
          scannedNodes: nodes.length,
          ...(nodeCount > SCAN_LIMIT
            ? {
                truncated: true,
                samplingWarning: `只扫描了前 ${nodes.length}/${nodeCount} 个节点，后面的内容未参与识别。`,
              }
            : {}),
          ...(includeBibliography
            ? { bibliographyStart: result.bibliographyStart, bibliographyIndexes: result.bibliographyIndexes }
            : {}),
          detail: result.detail,
        });
      }

      // ---------------- 导航与视图（不改内容） ----------------
      case "goto_page": {
        const pageIndex = typeof args.pageIndex === "number" ? args.pageIndex : null;
        if (pageIndex === null || pageIndex < 1) return toolErr("SchemaValidation", "pageIndex 必须是 ≥1 的整数");
        if (dryRun) return toolOk({ pageIndex, dryRun: true });
        await gotoPage(pageIndex, args.select === true);
        return toolOk({ pageIndex, navigated: true });
      }

      case "scroll_window": {
        const direction = asString(args.direction);
        const unit = asString(args.unit);
        const count = typeof args.count === "number" ? args.count : 1;
        if (direction !== "up" && direction !== "down") return toolErr("SchemaValidation", "direction 必须是 up / down");
        if (unit !== "page" && unit !== "line") return toolErr("SchemaValidation", "unit 必须是 page / line");
        if (dryRun) return toolOk({ direction, unit, count, dryRun: true });
        await scrollWindow(direction, unit, count);
        return toolOk({ direction, unit, count, scrolled: true });
      }

      case "toggle_ribbon": {
        if (dryRun) return toolOk({ dryRun: true, detail: "将切换功能区显示状态（Word 不支持设置绝对状态）" });
        const result = await toggleRibbon();
        return toolOk({ toggled: result.toggled, detail: result.note });
      }

      // ---------------- 导出 ----------------
      case "export_pdf": {
        const baseName = (ctx.host.fullName ?? "document").replace(/^.*[\\/]/, "").replace(/\.docx?$/i, "");
        const fileName = `${baseName}.pdf`;

        /*
         * 先走 Office.js。它把 PDF 直接交给任务窗格，用户能立刻下载。
         *
         * 失败时再试 COM —— Word 的 ExportAsFixedFormat 不依赖 getFileAsync，
         * 在某些版本/受管环境里 getFileAsync 会失败而导出仍然可用。
         * 这条路导出的是磁盘文件（Bridge 限定在临时目录内），用户拿不到浏览器下载，
         * 但至少能继续做页面级验证（例如交给 pdf-analyzer 量留白）。
         */
        let officeJsError: string | null = null;
        try {
          const collected = await collectDocumentFile("pdf", { signal: ctx.signal, timeoutMs: 60_000 });
          const pageCount = countPdfPages(collected.data);
          const downloaded = downloadBytes(collected.data, fileName, "application/pdf");
          return toolOk({
            fileName,
            byteSize: collected.byteSize,
            pageCount,
            sliceCount: collected.sliceCount,
            durationMs: collected.durationMs,
            downloaded,
            source: "officejs",
            detail: downloaded
              ? `已导出并触发下载：${fileName}（${Math.round(collected.byteSize / 1024)} KB，${pageCount ?? "?"} 页）`
              : `已导出 ${Math.round(collected.byteSize / 1024)} KB，但浏览器未接受下载请求。`,
          });
        } catch (error) {
          officeJsError = (error as Error).message;
        }

        const bridgeConfig = ctx.bridge;
        if (!bridgeConfig || !bridgeConfig.baseUrl || !bridgeConfig.token) {
          return toolErr(
            "AdapterFailure",
            `Office.js 导出 PDF 失败（${officeJsError}），且未配置 Word Bridge，无法改用 COM 导出。` +
              `到「设置 → Word Bridge」填写端口与 token 后可自动降级。`,
          );
        }

        const documentId = ctx.sessionTracker.current.officeDocumentId;
        const client = new BridgeClient({ baseUrl: bridgeConfig.baseUrl, token: bridgeConfig.token });
        try {
          const exported = await client.exportPdf({
            documentId,
            operationKey: `exportpdf_${documentId}_${Date.now().toString(36)}`,
          });
          return toolOk(
            {
              fileName: exported.path.replace(/^.*[\\/]/, ""),
              byteSize: exported.byteSize,
              pageCount: exported.pageCount,
              downloaded: false,
              source: "com",
              path: exported.path,
              detail:
                `Office.js 导出失败（${officeJsError}），已改用 COM 导出到 ${exported.path}` +
                `（${Math.round(exported.byteSize / 1024)} KB，${exported.pageCount} 页）。` +
                `文件在 Word Agent 的临时目录里，可直接交给 PDF 分析；浏览器下载不可用。`,
            },
            { warnings: [`Office.js 导出失败：${officeJsError}。本次改用 COM 导出，文件不在下载目录。`] },
          );
        } catch (error) {
          return toolErr(
            "AdapterFailure",
            `两条导出路径都失败了。Office.js：${officeJsError}；COM：${(error as Error).message}`,
          );
        }
      }

      case "backup_copy": {
        /*
         * SaveCopyAs 备份。
         *
         * 这条路径的价值不只是"多一份文件"，而是返回的
         * documentPathUnchanged / documentNameUnchanged ——
         * 契约第 95 行明确要求它们"必须真实读回 Document.FullName 前后对比，不能写死 true"。
         *
         * 如果 SaveCopyAs 把原文档的路径改掉了，用户会以为原文件还在原处，
         * 而实际它已经被"另存为"到临时目录。这两个字段就是那件事的证据。
         */
        const bridgeConfig = ctx.bridge;
        if (!bridgeConfig || !bridgeConfig.baseUrl || !bridgeConfig.token) {
          return toolErr(
            "CapabilityMissing",
            "未配置 Word Bridge（COM），无法执行 SaveCopyAs 备份。到「设置 → Word Bridge」填写端口与 token。",
          );
        }
        if (args.dryRun === true) {
          return toolOk({ dryRun: true, detail: "dryRun：未调用 Bridge，也没有生成任何文件。" });
        }
        const documentId = ctx.sessionTracker.current.officeDocumentId;
        const client = new BridgeClient({ baseUrl: bridgeConfig.baseUrl, token: bridgeConfig.token });
        try {
          const saved = await client.saveCopy({
            documentId,
            operationKey: `savecopy_${documentId}_${Date.now().toString(36)}`,
          });
          /*
           * 路径或文件名被改了 = 这次"备份"动了原文档。
           * 这不是可以忽略的细节，必须作为警告显式返回。
           */
          const pathChanged = saved.documentPathUnchanged === false;
          const nameChanged = saved.documentNameUnchanged === false;
          return toolOk(
            {
              path: saved.path,
              byteSize: saved.byteSize,
              pathUnchanged: saved.documentPathUnchanged,
              nameUnchanged: saved.documentNameUnchanged,
              detail: pathChanged || nameChanged
                ? `已另存副本到 ${saved.path}，但原文档的${pathChanged ? "路径" : ""}${pathChanged && nameChanged ? "与" : ""}${nameChanged ? "文件名" : ""}被改变了——请确认原文件是否还在你期望的位置。`
                : `已另存副本到 ${saved.path}（${Math.round(saved.byteSize / 1024)} KB），原文档路径与文件名均未改变。`,
            },
            {
              ...(pathChanged || nameChanged
                ? {
                    warnings: [
                      `SaveCopyAs 改变了原文档的${pathChanged ? "路径" : ""}${pathChanged && nameChanged ? "与" : ""}${nameChanged ? "文件名" : ""}。` +
                        "这通常意味着副本覆盖了原文件，或 Word 把当前文档指向了新文件——请用「操作记录」核对。",
                    ],
                  }
                : {}),
            },
          );
        } catch (error) {
          return toolErr("AdapterFailure", `SaveCopyAs 失败：${(error as Error).message}`);
        }
      }

      case "get_omaths": {
        /*
         * 优先 COM：Range.OMaths 是 Word 真正的公式对象，能给出线性文本与段落位置；
         * OOXML 只能数 <m:oMath> 标签的个数，无法回答"第几段有几个公式"。
         * 用户问"公式有没有被改坏"时，前者才是有用的答案。
         */
        const comOm = await tryComOMaths(ctx);
        if (comOm) {
          return toolOk({
            equationCount: comOm.equations.length,
            displayEquationCount: comOm.equations.filter((e) => e.type !== "inline").length,
            equations: comOm.equations.slice(0, 100),
            scannedParagraphs: comOm.scannedParagraphs,
            truncated: comOm.truncated,
            source: "com",
            detail:
              comOm.equations.length === 0
                ? "文档中没有原生公式对象（图片公式不计入）"
                : `COM 检出 ${comOm.equations.length} 个公式对象，扫描了 ${comOm.scannedParagraphs} 段。`,
          });
        }

        // 降级：从 OOXML 里数标签。只能给出总数，给不出段落分布。
        const bodyXml = await getBodyOoxml();
        const count = (bodyXml.match(/<m:oMath[\s>]/g) ?? []).length;
        const displayCount = (bodyXml.match(/<m:oMathPara[\s>]/g) ?? []).length;
        return toolOk({
          equationCount: count,
          displayEquationCount: displayCount,
          source: "ooxml",
          detail:
            count === 0
              ? "文档中没有 OMML 公式（图片公式不计入）"
              : `检测到 ${count} 个 OMML 公式，其中 ${displayCount} 个是独立公式行。精确对象访问需要 COM Bridge 的 Range.OMaths。`,
        });
      }

      case "get_range_information": {
        const anchorId = asString(args.anchorId);
        if (!anchorId) return toolErr("SchemaValidation", "缺少 anchorId");
        const index = anchorIdToParagraphIndex(anchorId);
        if (index === null) return toolErr("TargetNotFound", `无法解析锚点 ${anchorId}`);

        /*
         * 优先 COM：Range.Information 能同时给出页码与纵向坐标，
         * 而 Office.js 只有页码（且要 WordApiDesktop 1.2）。
         * 纵向坐标是判断"这一段是不是被挤到页面最底部"的关键数据。
         */
        const com = await tryComMeasure(ctx, [index]);
        if (com && com.length > 0) {
          const entry = com[0]!;
          return toolOk({
            anchorId,
            pageNumber: entry.pageNumber ?? null,
            verticalPosition: entry.verticalPosition ?? null,
            horizontalPosition: entry.horizontalPosition ?? null,
            visible: entry.visible,
            source: "com",
            detail: entry.visible
              ? "来自 COM Range.Information（页码 + 纵向坐标）"
              : `范围不可见：${entry.error?.message ?? "可能位于折叠区域或分页边界"}`,
          });
        }

        // 降级：只有页码，纵向坐标如实标注为 null。
        const result = await readNodePage(index);
        if (result.source === "unavailable" || result.pageIndex === null) {
          return toolErr(
            "CapabilityMissing",
            `${result.detail}。精确页码与纵向坐标需要 COM Bridge 的 Range.Information。`,
          );
        }
        return toolOk({
          anchorId,
          pageNumber: result.pageIndex,
          verticalPosition: null,
          horizontalPosition: null,
          visible: true,
          source: "word-api",
          detail: "纵向坐标需要 COM Bridge；当前仅返回页码。",
        });
      }

      default:
        return toolErr(
          "CapabilityMissing",
          `工具 ${name} 未在本版本中提供。可用工具见工具列表。`,
        );
    }
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    return toolErr("AdapterFailure", message);
  }
}

/**
 * 只改变视图、不改变文档内容的工具。
 *
 * 为什么必须单独列出来：`sideEffect === "layout"` 里混了两类东西——
 * `set_paragraph_layout` 真的改文档（分页属性），
 * 而 `goto_page` / `scroll_window` / `toggle_ribbon` 只移动视口与功能区。
 *
 * 之前 `isMutatingTool` 用 `sideEffect !== "read"` 一刀切，结果是：
 * 用户说"跳到第 5 页"，Edit 模式会弹出一张**需要批准的修改计划**；
 * 自主模式下还要先做任务授权。为了让屏幕滚一下而征求许可，显然荒唐。
 */
export const VIEW_ONLY_TOOLS: ReadonlySet<string> = new Set(["goto_page", "scroll_window", "toggle_ribbon"]);

/**
 * 这个工具是否会改变**文档内容**（因此需要计划与批准）。
 *
 * 注意不是"有没有副作用"：滚动视图有副作用（视图变了），但不需要批准。
 */
export function isMutatingTool(spec: ToolSpec | undefined): boolean {
  if (!spec) return false;
  if (spec.sideEffect === "read") return false;
  return !VIEW_ONLY_TOOLS.has(spec.name);
}
