/**
 * LLM Gateway SSE 客户端。
 *
 * 契约见 INTERFACES 第 6 节：POST /v1/chat 返回 SSE，事件体与 protocol 的 StreamEvent 一致。
 * 设计要点：
 * - 用 fetch + ReadableStream 而不是 EventSource：需要 POST 请求体与自定义鉴权头；
 * - 取消必须真的中止上游：AbortController 一路透传到 fetch，并额外调用 /v1/chat/cancel，
 *   否则服务端会继续计费；
 * - 错误一律归一化成 StreamEvent.error，让上层只有一种错误形态。
 */

import type { ChatRequest, StreamEvent } from "@word-agent/protocol";
import { SseParser, parseStreamEvent } from "./sse.js";
import { buildAuthHeaders, createNonce, joinUrl, LocalServiceError } from "../bridge/http.js";

export interface GatewayClientOptions {
  baseUrl: string;
  token: string;
  nonceFactory?: () => string;
  now?: () => number;
}

export interface GatewayHealth {
  ok: boolean;
  version: string;
  uptimeMs: number;
  providers: number;
}

export interface GatewayProvider {
  id: string;
  label: string;
  model: string;
  baseUrl: string;
  enabled: boolean;
  isLocal: boolean;
  hasSecret?: boolean;
}

type ProviderList =
  | { status: "ok"; providers: GatewayProvider[] }
  | { status: "unauthorized" | "unreachable" };

/** 侧栏里"填写模型服务"表单提交的内容。 */
export interface ProviderSetupInput {
  id: string;
  label: string;
  baseUrl: string;
  model: string;
  /** 留空表示不改动已保存的密钥。 */
  apiKey?: string;
  isLocal?: boolean;
}

/** 上游能力的可读摘要（只取 UI 要展示的四项）。 */
export interface ProviderCapabilitySummary {
  streaming: boolean;
  functionCalling: boolean;
  parallelToolCalls: boolean;
  source: string;
}

export interface ProviderSetupResult {
  ok: boolean;
  /** 失败原因。**绝不包含密钥**：这里只回显 Gateway 的错误体或网络错误。 */
  message: string;
  /** 探测结果；探测失败为 null（注册仍然成功）。 */
  capability: ProviderCapabilitySummary | null;
  provider: { id: string; model: string; hasSecret: boolean } | null;
}

/**
 * 把 Gateway 的错误体翻成一句能照做的话。
 *
 * 为什么不用裸状态码：注册失败最常见的原因是 baseUrl 写错或 key 无效，
 * 而 Gateway 已经把具体原因放在 error.message / error.detail 里了——
 * 只显示 "HTTP 400" 等于让用户自己去猜。
 */
async function describeFailure(response: Response): Promise<string> {
  const status = response.status;
  try {
    const text = await response.text();
    const parsed = JSON.parse(text) as { error?: { message?: unknown; detail?: unknown } };
    const message = typeof parsed.error?.message === "string" ? parsed.error.message : "";
    const detail = Array.isArray(parsed.error?.detail)
      ? (parsed.error.detail as unknown[]).filter((item): item is string => typeof item === "string")
      : [];
    if (message) return detail.length > 0 ? `${message}（${detail.join("；")}）` : message;
    if (text.length > 0) return `HTTP ${status}：${text.slice(0, 200)}`;
  } catch {
    // 不是 JSON 就只报状态码。
  }
  return `HTTP ${status}`;
}

/** 流式对话的可观察结果，UI 用它渲染状态条。 */
export interface ChatStreamResult {
  requestId: string;
  finishReason: string;
  receivedEvents: number;
}

/**
 * Gateway 客户端。
 * 注意：API Key 不在这里出现——密钥只存在 Gateway 侧，任务窗格只发 providerId。
 */
export class GatewayClient {
  constructor(private readonly options: GatewayClientOptions) {}

  private get auth() {
    return {
      baseUrl: this.options.baseUrl,
      token: this.options.token,
      nonceFactory: this.options.nonceFactory,
      now: this.options.now,
    };
  }

  reconfigure(input: { baseUrl?: string; token?: string }): void {
    if (input.baseUrl !== undefined) this.options.baseUrl = input.baseUrl;
    if (input.token !== undefined) this.options.token = input.token;
  }

  /**
   * 列出 Gateway 已注册的模型。
   *
   * 为什么需要：任务窗格里的 Provider ID 与模型名是**手工填**的字符串，
   * 而它们必须与 Gateway 侧注册的一致。填错不会在保存时报错，
   * 只会在第一次对话时得到一个 ProviderNotFound——那时用户已经在等回答了。
   *
   * 有了这个接口，设置页可以直接把可选项列出来，从源头消灭拼写错误。
   */
  async listProviders(
    timeoutMs = 5000,
  ): Promise<GatewayProvider[] | null> {
    const result = await this.checkProviders(timeoutMs);
    return result.status === "ok" ? result.providers : null;
  }

  async checkProviders(timeoutMs = 5000, signal?: AbortSignal): Promise<ProviderList> {
    try {
      const timeout = AbortSignal.timeout(timeoutMs);
      const response = await fetch(joinUrl(this.options.baseUrl, "/v1/providers"), {
        method: "GET",
        headers: buildAuthHeaders(this.auth),
        signal: signal ? AbortSignal.any([signal, timeout]) : timeout,
      });
      if (response.status === 401) return { status: "unauthorized" };
      if (!response.ok) return { status: "unreachable" };
      const body = (await response.json()) as {
        providers?: Array<Partial<GatewayProvider>>;
      };
      if (!Array.isArray(body.providers)) return { status: "unreachable" };
      const providers = body.providers
        .map((item) => ({
          id: typeof item.id === "string" ? item.id : "",
          label: typeof item.label === "string" ? item.label : "",
          model: typeof item.model === "string" ? item.model : "",
          baseUrl: typeof item.baseUrl === "string" ? item.baseUrl : "",
          enabled: item.enabled !== false,
          isLocal: item.isLocal === true,
          ...(typeof item.hasSecret === "boolean" ? { hasSecret: item.hasSecret } : {}),
        }))
        .filter((item) => item.id.length > 0);
      return { status: "ok", providers };
    } catch {
      return { status: "unreachable" };
    }
  }

  /**
   * 注册（或更新）一个模型服务，并立刻探测上游能力。
   *
   * 为什么把这个能力放进任务窗格：之前 API Key 只能靠命令行注册，
   * 用户看到「API Key 不在任务窗格里填」就卡住了——他既不知道命令行在哪，
   * 也不知道 key 该往哪儿放。而侧栏本来就持有 gateway token，
   * 完全可以替他把这件事做完。
   *
   * 安全边界（不变）：密钥**只在这一次请求里**经过内存，
   * 落盘由 Gateway 的 SecretStore 负责（secrets.json，ACL 收紧）。
   * 任务窗格不存储它，也不把它写进任何错误文案。
   *
   * 返回 ok=false 只代表**注册**失败；探测失败仍然算注册成功（ok=true，capability=null），
   * 因为"上游暂时不通"和"没配好"是两件事，处置方式不同。
   */
  async saveProvider(input: ProviderSetupInput, timeoutMs = 180_000): Promise<ProviderSetupResult> {
    /*
     * isLocal 不再由侧栏声明。
     *
     * 它决定"要不要外发确认"：侧栏无条件发 isLocal:false，网关旧逻辑
     * （input.isLocal ?? existing?.isLocal ?? isLocalUrl(...)）就因 ?? 短路
     * 再也不会去看地址——127.0.0.1 的本地模型被当成远程，每次对话都要求
     * 确认一个根本没离开本机的地址。
     *
     * 现在只由网关按 baseUrl 判定（store.ts 的 isLocalUrl / isPrivateHost）。
     * 侧栏仅保留一个逃生口：用户明确声明"这是局域网自建服务"时才传 true。
     */
    const body: Record<string, unknown> = {
      id: input.id,
      label: input.label,
      baseUrl: input.baseUrl,
      model: input.model,
      enabled: true,
      headers: {},
    };
    if (input.isLocal === true) body.isLocal = true;
    // 留空 = 不改动已保存的密钥。schema 里 apiKey 是可选的，正好对应这个语义。
    if (input.apiKey && input.apiKey.trim().length > 0) body.apiKey = input.apiKey.trim();

    let response: Response;
    try {
      response = await fetch(joinUrl(this.options.baseUrl, "/v1/providers"), {
        method: "POST",
        headers: buildAuthHeaders(this.auth),
        body: JSON.stringify(body),
        signal: AbortSignal.timeout(timeoutMs),
      });
    } catch (error) {
      return { ok: false, message: (error as Error).message, capability: null, provider: null };
    }

    if (!response.ok) {
      return { ok: false, message: await describeFailure(response), capability: null, provider: null };
    }

    let saved: { id: string; model: string; hasSecret: boolean } | null = null;
    try {
      const parsed = (await response.json()) as {
        provider?: { id?: string; model?: string; hasSecret?: boolean };
      };
      if (parsed.provider && typeof parsed.provider.id === "string") {
        saved = {
          id: parsed.provider.id,
          model: typeof parsed.provider.model === "string" ? parsed.provider.model : input.model,
          hasSecret: parsed.provider.hasSecret === true,
        };
      }
    } catch {
      // 响应体不是 JSON 不影响"注册已成功"这个事实，只是拿不到回显。
    }

    const capability = await this.probeProvider(input.id, timeoutMs);
    return { ok: true, message: "", capability, provider: saved };
  }

  /**
   * 探测上游能力（流式 / 工具调用）。
   *
   * 失败返回 null 而不是抛错：探测只是"能不能调工具"的参考，
   * 不该把已经成功的注册说成失败。
   */
  async probeProvider(id: string, timeoutMs = 180_000): Promise<ProviderCapabilitySummary | null> {
    try {
      const response = await fetch(joinUrl(this.options.baseUrl, `/v1/providers/${encodeURIComponent(id)}/probe`), {
        method: "POST",
        headers: buildAuthHeaders(this.auth),
        body: "{}",
        signal: AbortSignal.timeout(timeoutMs),
      });
      if (!response.ok) return null;
      const body = (await response.json()) as {
        capability?: { streaming?: unknown; functionCalling?: unknown; parallelToolCalls?: unknown; source?: unknown };
      };
      const capability = body.capability ?? {};
      return {
        streaming: capability.streaming === true,
        functionCalling: capability.functionCalling === true,
        parallelToolCalls: capability.parallelToolCalls === true,
        source: typeof capability.source === "string" ? capability.source : "",
      };
    } catch {
      return null;
    }
  }

  /** 健康检查；失败返回 null 而不是抛错，UI 用它显示"Gateway 未启动"。 */
  async health(timeoutMs = 3000, signal?: AbortSignal): Promise<GatewayHealth | null> {
    try {
      const timeout = AbortSignal.timeout(timeoutMs);
      const response = await fetch(joinUrl(this.options.baseUrl, "/health"), {
        signal: signal ? AbortSignal.any([signal, timeout]) : timeout,
      });
      if (!response.ok) return null;
      return (await response.json()) as GatewayHealth;
    } catch {
      return null;
    }
  }

  /**
   * 发起流式对话。逐个 yield StreamEvent，调用方用 for await 消费。
   *
   * 取消语义：signal.abort() 后循环以 done 事件收尾（finishReason="cancelled"），
   * 并尽力通知 Gateway 停止上游推理。
   */
  async *stream(request: ChatRequest, signal: AbortSignal): AsyncGenerator<StreamEvent, ChatStreamResult, void> {
    const url = joinUrl(this.options.baseUrl, "/v1/chat");
    const headers = { ...buildAuthHeaders(this.auth), Accept: "text/event-stream" };

    let response: Response;
    try {
      response = await fetch(url, {
        method: "POST",
        headers,
        body: JSON.stringify({ ...request, stream: true }),
        signal,
      });
    } catch (error) {
      const aborted = signal.aborted;
      yield {
        type: "error",
        requestId: request.requestId,
        code: aborted ? "Cancelled" : "NetworkError",
        message: aborted ? "请求已取消" : `无法连接 Gateway：${(error as Error).message}`,
        retryable: !aborted,
      };
      return { requestId: request.requestId, finishReason: aborted ? "cancelled" : "error", receivedEvents: 1 };
    }

    if (!response.ok || !response.body) {
      let failure = { code: `Http${response.status}`, message: `Gateway 返回 HTTP ${response.status}`, retryable: response.status >= 500 };
      try {
        const body = (await response.json()) as { error?: Partial<typeof failure> } & Partial<typeof failure>;
        const error = body.error ?? body;
        failure = {
          code: typeof error.code === "string" ? error.code : failure.code,
          message: typeof error.message === "string" ? error.message : failure.message,
          retryable: typeof error.retryable === "boolean" ? error.retryable : failure.retryable,
        };
      } catch {
        // 响应体不是 JSON 时保留状态码文案。
      }
      yield { type: "error", requestId: request.requestId, ...failure };
      return { requestId: request.requestId, finishReason: "error", receivedEvents: 1 };
    }

    const reader = response.body.getReader();
    const decoder = new TextDecoder();
    const parser = new SseParser();
    let receivedEvents = 0;
    let finishReason: string | null = null;

    try {
      for (;;) {
        if (signal.aborted) {
          finishReason = "cancelled";
          break;
        }
        const { done, value } = await reader.read();
        if (done) break;
        const chunk = decoder.decode(value, { stream: true });
        for (const raw of parser.push(chunk)) {
          const event = parseStreamEvent(raw);
          if (!event) continue;
          receivedEvents += 1;
          if (event.type === "done") finishReason = event.finishReason;
          yield event;
          if (event.type === "done" || event.type === "error") {
            if (event.type === "error") finishReason = "error";
            return { requestId: request.requestId, finishReason: event.type === "done" ? event.finishReason : "error", receivedEvents };
          }
        }
      }
      for (const raw of parser.flush()) {
        const event = parseStreamEvent(raw);
        if (!event) continue;
        receivedEvents += 1;
        if (event.type === "done") finishReason = event.finishReason;
        if (event.type === "error") finishReason = "error";
        yield event;
        if (event.type === "done" || event.type === "error") break;
      }
    } catch (error) {
      if (signal.aborted) {
        finishReason = "cancelled";
      } else {
        finishReason = "error";
        yield {
          type: "error",
          requestId: request.requestId,
          code: "StreamError",
          message: `读取流失败：${(error as Error).message}`,
          retryable: true,
        };
      }
    } finally {
      try {
        await reader.cancel();
      } catch {
        // 已经结束的流 cancel 会抛错，忽略。
      }
      if (signal.aborted) {
        void this.cancel(request.requestId).catch(() => undefined);
      }
    }

    if (signal.aborted && finishReason === null) finishReason = "cancelled";
    if (finishReason === "cancelled") {
      yield { type: "done", requestId: request.requestId, finishReason: "cancelled" };
    } else if (finishReason === null) {
      finishReason = "error";
      yield { type: "error", requestId: request.requestId, code: "IncompleteStream", message: "模型回复中途断开，请重试。", retryable: true };
    }
    return { requestId: request.requestId, finishReason, receivedEvents };
  }

  /** 通知 Gateway 取消上游请求。失败不抛错——取消是尽力而为。 */
  async cancel(requestId: string): Promise<void> {
    try {
      await fetch(joinUrl(this.options.baseUrl, "/v1/chat/cancel"), {
        method: "POST",
        headers: buildAuthHeaders(this.auth),
        body: JSON.stringify({ requestId }),
        signal: AbortSignal.timeout(3000),
      });
    } catch (error) {
      if (!(error instanceof LocalServiceError)) {
        // 取消失败只影响计费，不影响用户体验，因此不向上传播。
      }
    }
  }
}

/** 生成请求 ID，与 Gateway 的 requestId 对齐。 */
export function createRequestId(): string {
  return `req_${createNonce().slice(0, 16)}`;
}
