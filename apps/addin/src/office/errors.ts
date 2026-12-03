/**
 * Office.js 调用的统一错误归一化。
 *
 * 为什么需要：Office.js 抛出的错误有三种形态——OfficeExtension.Error（带 code/debugInfo）、
 * 普通 Error、以及同步/异步混杂的字符串拒绝。上层（UI、诊断报告、Tool Trace）必须看到
 * 同一套结构，否则错误码会散落在各处，报告里也无法归档。
 */

/** Office.js 的常见错误码，未知码一律归入 Unknown。 */
export type OfficeErrorCode =
  | "ItemNotFound"
  | "InvalidArgument"
  | "GeneralException"
  | "AccessDenied"
  | "ActivityNotAllowed"
  | "InvalidObjectPath"
  | "RequestAborted"
  | "Timeout"
  | "NotSupported"
  | "CapabilityMissing"
  | "Unknown";

/** 归一化后的错误。code 用于日志/报告归档，message 用于 UI 展示。 */
export interface NormalizedOfficeError {
  code: OfficeErrorCode;
  message: string;
  /** 原始错误里可用的补充信息（traceMessages、debugInfo 等），不写入用户可见正文。 */
  detail?: string;
}

/** 带错误码的异常，避免用裸 Error 表达业务语义（见 INTERFACES 0 节约定）。 */
export class OfficeCallError extends Error {
  readonly code: OfficeErrorCode;
  readonly detail?: string;

  constructor(code: OfficeErrorCode, message: string, detail?: string) {
    super(message);
    this.name = "OfficeCallError";
    this.code = code;
    this.detail = detail;
  }
}

function pickString(value: unknown): string | undefined {
  return typeof value === "string" && value.length > 0 ? value : undefined;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

/**
 * 把任意抛出物归一化为 { code, message }。
 *
 * 不吞掉原始信息：OfficeExtension.Error 的 traceMessages 会拼进 detail，
 * 因为真机排查时只有 traceMessages 能说明是哪一步失败了。
 */
export function normalizeOfficeError(error: unknown): NormalizedOfficeError {
  if (error instanceof OfficeCallError) {
    return { code: error.code, message: error.message, detail: error.detail };
  }

  if (isRecord(error)) {
    const rawCode = pickString(error.code);
    const message = pickString(error.message) ?? "Office.js 调用失败";
    const trace = Array.isArray(error.traceMessages)
      ? error.traceMessages.filter((m): m is string => typeof m === "string").join(" | ")
      : undefined;
    const debug = isRecord(error.debugInfo) ? JSON.stringify(error.debugInfo) : undefined;
    const detail = [trace, debug].filter(Boolean).join(" | ") || undefined;
    if (rawCode) {
      return { code: toKnownCode(rawCode), message, detail };
    }
    return { code: "Unknown", message, detail };
  }

  if (typeof error === "string") {
    return { code: "Unknown", message: error };
  }

  return { code: "Unknown", message: String(error) };
}

/** 未知码保留可读性：不认识的码直接归入 Unknown，但把原文写进 message 前缀。 */
function toKnownCode(raw: string): OfficeErrorCode {
  switch (raw) {
    case "ItemNotFound":
    case "InvalidArgument":
    case "GeneralException":
    case "AccessDenied":
    case "ActivityNotAllowed":
    case "InvalidObjectPath":
    case "RequestAborted":
    case "Timeout":
    case "NotSupported":
    case "CapabilityMissing":
      return raw;
    default:
      return "Unknown";
  }
}

/** 断言能力可用，否则抛 CapabilityMissing——失败关闭，绝不静默降级到不安全的替代路径。 */
export function requireCapability(available: boolean, capabilityId: string): void {
  if (!available) {
    throw new OfficeCallError("CapabilityMissing", `当前 Word 版本不支持所需能力：${capabilityId}`);
  }
}
