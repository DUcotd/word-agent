/**
 * 能力标识与能力矩阵。
 *
 * 原则：能力是**运行时探测**出来的，不是假设的。任何未探测的能力一律视为不可用，
 * 依赖该能力的工具不会出现在模型可见的工具列表中（失败关闭）。
 */

/** 语义能力标识。新增能力必须同时在 CapabilityRegistry 中给出探测方式。 */
export type CapabilityId =
  // ---- WordApi 基础（1.1 - 1.9） ----
  | "WordApi.1.1"
  | "WordApi.1.2"
  | "WordApi.1.3"
  | "WordApi.1.4"
  | "WordApi.1.5"
  | "WordApi.1.6"
  | "WordApi.1.7"
  | "WordApi.1.8"
  | "WordApi.1.9"
  // ---- 桌面版扩展 ----
  | "WordApiDesktop.1.1"
  | "WordApiDesktop.1.2"
  | "WordApiDesktop.1.3"
  | "WordApiDesktop.1.4"
  | "WordApiDesktop.1.5"
  // ---- 隐藏文档 ----
  | "WordApiHiddenDocument.1.3"
  | "WordApiHiddenDocument.1.5"
  // ---- 实测调用探测 ----
  | "Word.Page"
  | "Word.Range.pages"
  | "Word.Document.windows"
  | "Word.Window.view"
  | "Word.Document.undo"
  | "Word.Application.createDocument"
  // ---- 文件级能力 ----
  | "Office.getFile.Pdf"
  | "Office.getFile.Compressed"
  // ---- 本地后台服务 ----
  | "ComBridge.health"
  | "ComBridge.sessions"
  | "ComBridge.measure"
  | "ComBridge.paragraphFormat"
  | "ComBridge.tableRow"
  | "ComBridge.omath"
  | "ComBridge.undoRecord"
  | "ComBridge.exportPdf"
  /**
   * SaveCopyAs 备份。
   *
   * 服务端与 HTTP 契约都实现了它（README 第 81 行、契约第 87 行），
   * 但能力清单里一直没有这一项——于是没有工具能声明依赖它，
   * 客户端那个 `saveCopy()` 方法就成了永远没人调用的死代码。
   */
  | "ComBridge.saveCopy"
  | "PdfAnalyzer.health"
  | "PdfAnalyzer.layout";

/** 单个能力的探测结论。 */
export interface CapabilityRecord {
  id: CapabilityId;
  status: "available" | "unavailable" | "unverified" | "version-dependent";
  /** 探测方式：要求集声明 / 实际调用 / 服务健康检查。 */
  source: "requirement-set" | "runtime-probe" | "service-health" | "manual";
  /** 人类可读说明，用于诊断页与 phase-0 报告。 */
  detail?: string;
  /** 探测耗时（毫秒），用于性能基线。 */
  probeMs?: number;
  /** 错误码或异常摘要（status !== available 时）。 */
  error?: string;
  observedAt: string;
}

/** 一次探测的完整结果。 */
export interface CapabilityMatrix {
  host: HostDiagnostics;
  capabilities: Record<string, CapabilityRecord>;
  probedAt: string;
  /** 探测脚本版本，便于跨版本比较报告。 */
  probeVersion: string;
}

export interface HostDiagnostics {
  host: string;
  platform: string;
  /** Office 版本，例如 "16.0.20326.20318"。 */
  officeVersion: string;
  /** Word 内部版本号，用于判断 WordApiDesktop 可用性。 */
  wordBuild?: string;
  requirementSets: Record<string, string[]>;
  locale?: string;
  isReadOnly?: boolean;
  fullName?: string | null;
}

/** Provider 能力档案：不同 OpenAI 兼容模型差异极大，不能假设。 */
export interface ProviderCapability {
  providerId: string;
  model: string;
  streaming: boolean;
  functionCalling: boolean;
  parallelToolCalls: boolean;
  structuredOutput: boolean;
  visionInput: boolean;
  contextWindow: number;
  maxOutputTokens: number;
  reasoningParams: Record<string, unknown>;
  strictToolSchema: boolean;
  verifiedAt: string;
  source: "declared" | "probed" | "user-override";
}

/** 无 Function Calling 时的降级模式。 */
export type DegradedMode = "ask-only" | "suggest-and-apply" | "full-agent";

export function resolveDegradedMode(cap: ProviderCapability): DegradedMode {
  if (!cap.functionCalling) return "ask-only";
  if (!cap.strictToolSchema) return "suggest-and-apply";
  return "full-agent";
}
