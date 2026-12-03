/**
 * Gateway 统一错误模型与上游错误归一化。
 *
 * 为什么需要归一化：不同 OpenAI 兼容供应商用 400/401/403/404/429/5xx 表达的含义并不一致，
 * 加载项只应处理有限的错误码集合（见下方 GatewayErrorCode），否则 UI 会被供应商差异污染。
 */

/** Gateway 对外暴露的错误码集合。新增错误码必须先改本文件，避免加载项出现未处理分支。 */
export type GatewayErrorCode =
  | "Unauthorized"
  | "OriginNotAllowed"
  | "RateLimited"
  | "InvalidRequest"
  | "ProviderNotFound"
  | "SecretMissing"
  | "VendorConsentRequired"
  | "UpstreamUnauthorized"
  | "UpstreamRateLimited"
  | "UpstreamTimeout"
  | "UpstreamUnavailable"
  | "UpstreamInvalidResponse"
  | "Cancelled"
  | "RequestTimeout"
  /** 快照不存在或无法解密（两种情况有意合并：不泄露"文件存在但密钥不对"）。 */
  | "SnapshotNotFound"
  | "Internal";

export class GatewayError extends Error {
  readonly code: GatewayErrorCode;
  readonly statusCode: number;
  readonly retryable: boolean;
  readonly detail?: unknown;

  constructor(
    code: GatewayErrorCode,
    message: string,
    options: { statusCode?: number; retryable?: boolean; detail?: unknown } = {},
  ) {
    super(message);
    this.name = "GatewayError";
    this.code = code;
    this.statusCode = options.statusCode ?? defaultStatusFor(code);
    this.retryable = options.retryable ?? defaultRetryable(code);
    this.detail = options.detail;
  }

  /** 序列化为 HTTP 响应体；不含任何密钥或 messages 内容。 */
  toBody(): { error: { code: GatewayErrorCode; message: string; retryable: boolean } } {
    return { error: { code: this.code, message: this.message, retryable: this.retryable } };
  }
}

function defaultStatusFor(code: GatewayErrorCode): number {
  switch (code) {
    case "Unauthorized":
      return 401;
    case "OriginNotAllowed":
      return 403;
    case "RateLimited":
      return 429;
    case "InvalidRequest":
      return 400;
    case "ProviderNotFound":
    case "SecretMissing":
      return 404;
    case "VendorConsentRequired":
      return 403;
    case "Cancelled":
      return 409;
    default:
      return 500;
  }
}

function defaultRetryable(code: GatewayErrorCode): boolean {
  switch (code) {
    case "RateLimited":
    case "UpstreamRateLimited":
    case "UpstreamTimeout":
    case "UpstreamUnavailable":
    case "RequestTimeout":
      return true;
    default:
      return false;
  }
}

/** 把任意抛出物转成 GatewayError，避免裸 Error 泄漏到 HTTP 层。 */
export function toGatewayError(error: unknown): GatewayError {
  if (error instanceof GatewayError) return error;
  if (error instanceof Error) {
    return new GatewayError("Internal", error.message);
  }
  return new GatewayError("Internal", String(error));
}

export interface UpstreamErrorContext {
  providerId: string;
  /** 上游返回的原始状态码；网络错误时为 null。 */
  status?: number | null;
  /** 上游返回体的前若干字符（调用方必须已截断，禁止整段 message）。 */
  bodySnippet?: string;
  /** 上游错误体中的 error.type / error.code。 */
  upstreamCode?: string | null;
  /** 是否是超时导致的失败。 */
  timeout?: boolean;
  /** 是否是用户取消（AbortSignal）导致的失败。 */
  aborted?: boolean;
}

/**
 * 上游失败 → Gateway 错误码。
 * 原则：上游的鉴权失败不等于本地 token 失败，因此单独用 UpstreamUnauthorized，
 * 让 UI 能区分"Gateway 拒绝你"和"供应商拒绝这个 Key"。
 */
export function normalizeUpstreamError(ctx: UpstreamErrorContext): GatewayError {
  const snippet = ctx.bodySnippet ? `：${ctx.bodySnippet}` : "";
  if (ctx.aborted) {
    return new GatewayError("Cancelled", "请求已被取消", { detail: { providerId: ctx.providerId } });
  }
  if (ctx.timeout) {
    return new GatewayError("UpstreamTimeout", `上游响应超时（provider=${ctx.providerId}）`, {
      retryable: true,
      detail: { providerId: ctx.providerId },
    });
  }
  const status = ctx.status ?? 0;
  if (status === 0) {
    return new GatewayError("UpstreamUnavailable", `无法连接上游（provider=${ctx.providerId}）${snippet}`, {
      retryable: true,
      detail: { providerId: ctx.providerId },
    });
  }
  if (status === 401 || status === 403) {
    return new GatewayError("UpstreamUnauthorized", `上游拒绝鉴权（HTTP ${status}）${snippet}`, {
      detail: { providerId: ctx.providerId, upstreamCode: ctx.upstreamCode ?? null },
    });
  }
  if (status === 429) {
    return new GatewayError("UpstreamRateLimited", `上游限流（HTTP 429）${snippet}`, {
      retryable: true,
      detail: { providerId: ctx.providerId },
    });
  }
  if (status === 404) {
    return new GatewayError("UpstreamInvalidResponse", `上游路径或模型不存在（HTTP 404）${snippet}`, {
      detail: { providerId: ctx.providerId },
    });
  }
  if (status >= 500) {
    return new GatewayError("UpstreamUnavailable", `上游服务异常（HTTP ${status}）${snippet}`, {
      retryable: true,
      detail: { providerId: ctx.providerId },
    });
  }
  return new GatewayError("UpstreamInvalidResponse", `上游请求失败（HTTP ${status}）${snippet}`, {
    detail: { providerId: ctx.providerId, upstreamCode: ctx.upstreamCode ?? null },
  });
}

/** 只截取上游响应体前 N 个字符用于日志/错误说明，防止把整段文档回显出去。 */
export function snippet(text: string, max = 200): string {
  const collapsed = text.replace(/\s+/g, " ").trim();
  return collapsed.length <= max ? collapsed : `${collapsed.slice(0, max)}…`;
}
