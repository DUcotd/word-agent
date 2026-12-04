/**
 * 本地服务的公共 HTTP 工具。
 *
 * 为什么集中在这里：Bridge 与 PDF Analyzer 共用同一套鉴权头与错误语义
 * （见 docs/engineering/SERVICES-HTTP-CONTRACT.md），
 * 分散实现必然出现"某个调用漏了 nonce"这类安全缺口。
 */

/** 每次请求都必须携带的三个鉴权头 + Origin。 */
export interface LocalServiceAuth {
  token: string;
  /** 服务基址，例如 http://127.0.0.1:5181。 */
  baseUrl: string;
  /** 可注入以便单测；默认用 crypto.randomUUID。 */
  nonceFactory?: () => string;
  /** 可注入以便单测；默认 Date.now。 */
  now?: () => number;
}

export interface RequestOptions {
  method?: "GET" | "POST";
  body?: unknown;
  timeoutMs?: number;
  signal?: AbortSignal;
}

/** 服务错误：code 来自契约文档的错误枚举，requiresReconcile 表示必须进入 Unknown 协调。 */
export class LocalServiceError extends Error {
  readonly code: string;
  readonly requiresReconcile: boolean;
  readonly detail?: unknown;
  readonly status?: number;

  constructor(input: { code: string; message: string; requiresReconcile?: boolean; detail?: unknown; status?: number }) {
    super(input.message);
    this.name = "LocalServiceError";
    this.code = input.code;
    this.requiresReconcile = input.requiresReconcile === true;
    this.detail = input.detail;
    this.status = input.status;
  }
}

/** 生成 16 字节随机 nonce（hex）。crypto.randomUUID 在 WebView2 与 Node 18+ 都可用。 */
export function createNonce(): string {
  const globalCrypto = (globalThis as { crypto?: Crypto }).crypto;
  if (globalCrypto?.randomUUID) return globalCrypto.randomUUID().replace(/-/g, "");
  return Math.random().toString(36).slice(2) + Date.now().toString(36);
}

/** 构造契约要求的请求头。Origin 用当前页面源，服务端按白名单校验。 */
export function buildAuthHeaders(auth: LocalServiceAuth): Record<string, string> {
  const nonce = (auth.nonceFactory ?? createNonce)();
  const timestamp = String((auth.now ?? Date.now)());
  const headers: Record<string, string> = {
    "X-WAI-Token": auth.token,
    "X-WAI-Timestamp": timestamp,
    "X-WAI-Nonce": nonce,
    "Content-Type": "application/json",
  };
  const origin = typeof window !== "undefined" ? window.location?.origin : undefined;
  if (origin && origin !== "null") headers.Origin = origin;
  return headers;
}

/** 去掉 URL 末尾斜杠，避免拼出 //health。 */
export function joinUrl(baseUrl: string, path: string): string {
  const base = resolveBaseUrl(baseUrl);
  const suffix = path.startsWith("/") ? path : `/${path}`;
  return `${base}${suffix}`;
}

/**
 * 本地服务端口 → 同源代理前缀。
 *
 * 与 vite.config.ts 的 server.proxy 一一对应。改这里要同步改那里。
 */
const PROXY_BY_PORT: Record<string, string> = {
  "5178": "/__gw",
  "5180": "/__pdf",
  "5181": "/__bridge",
};

/**
 * 把 http 本地地址改写成同源代理路径。
 *
 * 为什么必须改写：任务窗格跑在 https 源，而本地服务是 http。
 * 浏览器把"https 页面请求 http 地址"判为混合内容并**直接拦截**——
 * 请求根本没发出去，而界面只能报"连不上"。
 *
 * 实测表现：Gateway 明明在 5178 监听、/health 返回 ok:true，
 * 侧栏却显示「连不上本地 Gateway」，用户会以为服务没启动。
 *
 * 改写后：https://localhost:3000/__gw/health —— 同源、无混合内容、无跨域预检。
 * 端口不在表里的地址原样返回：那是用户自己配的远程服务，不该被改写。
 */
export function resolveBaseUrl(baseUrl: string): string {
  const base = baseUrl.replace(/\/+$/, "");
  /*
   * 只在 https 页面里改写。浏览器内用 http 调试时保持原样，
   * 否则会把一个能用的直连地址换成不存在的代理路径。
   */
  if (typeof window === "undefined" || window.location.protocol !== "https:") return base;
  const match = /^http:\/\/(?:127\.0\.0\.1|localhost):(\d+)$/i.exec(base);
  if (!match) return base;
  // Earlier versions saved 5179 as the local development default.
  const legacyDevPort = match[1] === "5179" && window.location.host === "localhost:3000" && import.meta.env.DEV;
  const port = legacyDevPort ? "5181" : match[1];
  const prefix = PROXY_BY_PORT[port ?? ""];
  return prefix ?? base;
}

/** 统一请求：超时、取消、错误归一化。所有失败都抛 LocalServiceError。 */
export async function requestJson<T>(auth: LocalServiceAuth, path: string, options: RequestOptions = {}): Promise<T> {
  const url = joinUrl(auth.baseUrl, path);
  const controller = new AbortController();
  const timeoutMs = options.timeoutMs ?? 15_000;
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  const onAbort = () => controller.abort();
  options.signal?.addEventListener("abort", onAbort, { once: true });

  try {
    const response = await fetch(url, {
      method: options.method ?? "GET",
      headers: buildAuthHeaders(auth),
      body: options.body === undefined ? undefined : JSON.stringify(options.body),
      signal: controller.signal,
    });

    const text = await response.text();
    let parsed: unknown = undefined;
    if (text.length > 0) {
      try {
        parsed = JSON.parse(text);
      } catch {
        parsed = undefined;
      }
    }

    if (!response.ok) {
      const payload = (parsed ?? {}) as { code?: string; message?: string; detail?: unknown; requiresReconcile?: boolean };
      throw new LocalServiceError({
        code: payload.code ?? `Http${response.status}`,
        message: payload.message ?? `${path} 返回 HTTP ${response.status}`,
        requiresReconcile: payload.requiresReconcile === true,
        detail: payload.detail,
        status: response.status,
      });
    }

    return parsed as T;
  } catch (error) {
    if (error instanceof LocalServiceError) throw error;
    const aborted = controller.signal.aborted;
    const isTimeout = aborted && !options.signal?.aborted;
    throw new LocalServiceError({
      code: isTimeout ? "Timeout" : aborted ? "Cancelled" : "NetworkError",
      message: isTimeout
        ? `${path} 请求超时（${timeoutMs}ms）`
        : aborted
          ? `${path} 请求已取消`
          : `${path} 无法连接本地服务：${(error as Error).message}`,
    });
  } finally {
    clearTimeout(timer);
    options.signal?.removeEventListener("abort", onAbort);
  }
}
