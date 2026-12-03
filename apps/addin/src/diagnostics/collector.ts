/**
 * Phase 0 报告收集器客户端。
 *
 * 为什么需要它：诊断页跑在 Word 的 WebView2 里，浏览器下载只能落到 Downloads 目录，
 * 既不便于自动化，也容易和用户自己的下载混在一起。把同一份报告 POST 到本机收集器
 * （tools/phase0/collector.mjs，默认 127.0.0.1:5199），才能无人值守地拿到真实探测结果。
 *
 * 关键约束：收集器只是**便利通道**，不是必需品。它没启动时必须降级为本地下载，
 * 并且要把失败原因写回 /log——否则"报告为什么没送到"会变成一个无法排查的黑洞。
 */

/** 默认收集器地址。端口与 tools/phase0/collector.mjs 的默认值保持一致。 */
export const DEFAULT_COLLECTOR_URL = "http://127.0.0.1:5199";

export interface CollectorHealth {
  ok: boolean;
  outDir: string;
}

export interface CollectorStatus {
  received: boolean;
  path: string | null;
}

export interface CollectorDeliveryResult {
  delivered: boolean;
  /** 收集器返回的落盘路径（成功时）。 */
  jsonPath?: string;
  markdownPath?: string;
  /** 失败原因，会同时写进 /log。 */
  error?: string;
  durationMs: number;
}

function joinUrl(baseUrl: string, path: string): string {
  return `${baseUrl.replace(/\/+$/, "")}${path}`;
}

/** 收集器健康检查。失败返回 null 而不是抛错——"没启动"是预期状态。 */
export async function getCollectorHealth(baseUrl: string, timeoutMs = 1500): Promise<CollectorHealth | null> {
  try {
    const response = await fetch(joinUrl(baseUrl, "/health"), {
      method: "GET",
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!response.ok) return null;
    return (await response.json()) as CollectorHealth;
  } catch {
    return null;
  }
}

/** 查询收集器是否已经收到过报告。 */
export async function getCollectorStatus(baseUrl: string, timeoutMs = 1500): Promise<CollectorStatus | null> {
  try {
    const response = await fetch(joinUrl(baseUrl, "/status"), {
      method: "GET",
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!response.ok) return null;
    return (await response.json()) as CollectorStatus;
  } catch {
    return null;
  }
}

/** 把任意文本追加到收集器的日志文件。失败静默——日志通道不能反过来阻断主流程。 */
export async function postCollectorLog(baseUrl: string, message: string, timeoutMs = 1500): Promise<boolean> {
  try {
    const response = await fetch(joinUrl(baseUrl, "/log"), {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=UTF-8" },
      body: `[${new Date().toISOString()}] ${message}\n`,
      signal: AbortSignal.timeout(timeoutMs),
    });
    return response.ok || response.status === 204;
  } catch {
    return false;
  }
}

/**
 * POST 报告到收集器。
 *
 * payload 里除了 schema 字段外还带 markdown 全文（收集器据此一次写出 .json 与 .md），
 * 因此这里接受的是"信封"对象而不是裸的 Phase0Report。
 */
export async function postCollectorReport(
  baseUrl: string,
  payload: Record<string, unknown>,
  timeoutMs = 5000,
): Promise<CollectorDeliveryResult> {
  const started = Date.now();
  try {
    const response = await fetch(joinUrl(baseUrl, "/report"), {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!response.ok) {
      return {
        delivered: false,
        error: `收集器返回 HTTP ${response.status}`,
        durationMs: Date.now() - started,
      };
    }
    const body = (await response.json()) as { ok?: boolean; jsonPath?: string; mdPath?: string };
    return {
      delivered: body.ok !== false,
      jsonPath: body.jsonPath,
      markdownPath: body.mdPath,
      durationMs: Date.now() - started,
    };
  } catch (error) {
    const message = (error as Error).name === "TimeoutError"
      ? `连接收集器超时（${timeoutMs}ms）`
      : `无法连接收集器：${(error as Error).message}`;
    return { delivered: false, error: message, durationMs: Date.now() - started };
  }
}
