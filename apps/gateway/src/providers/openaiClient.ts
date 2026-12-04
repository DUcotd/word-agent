/**
 * OpenAI 兼容客户端：/v1/models、/v1/chat/completions（含 SSE 解析）。
 *
 * 为什么手写而不引 SDK：供应商兼容度参差不齐，SDK 的抽象会把"上游到底返回了什么"
 * 藏起来，而 Gateway 的职责恰恰是把上游错误与流式事件如实归一化给加载项。
 */

import { Readable } from "node:stream";
import type { ChatMessage, ToolCall } from "@word-agent/protocol";
import { GatewayError, normalizeUpstreamError, snippet } from "../errors.ts";
import { parseSseData } from "./sse.ts";
import type { ProviderRecord } from "./types.ts";

/** 上游产出的增量事件；由 route 层翻译成 protocol 的 StreamEvent。 */
export type UpstreamChunk =
  | { kind: "text"; text: string }
  | { kind: "tool-call"; call: ToolCall }
  | { kind: "usage"; promptTokens: number; completionTokens: number }
  | { kind: "finish"; reason: string };

export interface UpstreamChatRequest {
  provider: ProviderRecord;
  apiKey: string | null;
  model: string;
  messages: ChatMessage[];
  tools?: { name: string; description: string; parameters: unknown }[];
  temperature?: number;
  maxTokens?: number;
}

export interface OpenAiClientOptions {
  fetchImpl?: typeof fetch;
  /** 上游空闲超时：这么久没有任何字节就判定超时。 */
  idleTimeoutMs?: number;
}

/** 把 protocol 的 ChatMessage 转成 OpenAI 线格式；tool 角色需要 tool_call_id。 */
export function toOpenAiMessages(messages: ChatMessage[]): Array<Record<string, unknown>> {
  return messages.map((message) => {
    const base: Record<string, unknown> = { role: message.role };
    if (Array.isArray(message.content)) {
      base.content = message.content.map((part) =>
        part.type === "image"
          ? { type: "image_url", image_url: { url: part.imageUrl ?? "" } }
          : { type: "text", text: part.text ?? "" },
      );
    } else {
      base.content = message.content;
    }
    if (message.name) base.name = message.name;
    if (message.toolCallId) base.tool_call_id = message.toolCallId;
    if (message.toolCalls && message.toolCalls.length > 0) {
      base.tool_calls = message.toolCalls.map((call) => ({
        id: call.id,
        type: "function",
        function: { name: call.name, arguments: call.arguments },
      }));
    }
    return base;
  });
}

/** protocol 工具描述 → OpenAI tools 数组。 */
export function toOpenAiTools(
  tools: { name: string; description: string; parameters: unknown }[] | undefined,
): Array<Record<string, unknown>> | undefined {
  if (!tools || tools.length === 0) return undefined;
  return tools.map((tool) => ({
    type: "function",
    function: { name: tool.name, description: tool.description, parameters: tool.parameters },
  }));
}

export class OpenAiCompatibleClient {
  private readonly fetchImpl: typeof fetch;
  private readonly idleTimeoutMs: number;

  constructor(options: OpenAiClientOptions = {}) {
    this.fetchImpl = options.fetchImpl ?? fetch;
    this.idleTimeoutMs = options.idleTimeoutMs ?? 60_000;
  }

  /** 拼接 baseUrl 与 path；baseUrl 已去掉尾部斜杠。 */
  private endpoint(provider: ProviderRecord, path: string): string {
    const base = provider.baseUrl.replace(/\/+$/, "");
    return `${base}${path}`;
  }

  private headers(provider: ProviderRecord, apiKey: string | null): Record<string, string> {
    const headers: Record<string, string> = {
      "content-type": "application/json",
      accept: "application/json",
    };
    if (apiKey) headers.authorization = `Bearer ${apiKey}`;
    for (const [name, value] of Object.entries(provider.headers ?? {})) {
      if (name.toLowerCase() === "authorization") continue;
      headers[name] = value;
    }
    return headers;
  }

  /**
   * 读取错误响应体前 2KB 用于归一化。
   * 只取片段是刻意的：上游 400 有时会把整段 prompt 回显在 message 里，不能进日志。
   */
  private async readErrorBody(response: Response): Promise<string> {
    try {
      const text = await response.text();
      return snippet(text, 200);
    } catch {
      return "";
    }
  }

  private async failFrom(response: Response, providerId: string, aborted: boolean): Promise<never> {
    const body = await this.readErrorBody(response);
    throw normalizeUpstreamError({ providerId, status: response.status, bodySnippet: body, aborted });
  }

  /** GET /models；返回模型 id 列表。上游不支持时抛错，由 probe 决定是否降级。 */
  async listModels(provider: ProviderRecord, apiKey: string | null, signal?: AbortSignal): Promise<string[]> {
    const response = await this.fetchImpl(this.endpoint(provider, "/models"), {
      method: "GET",
      headers: this.headers(provider, apiKey),
      signal,
    });
    if (!response.ok) await this.failFrom(response, provider.id, signal?.aborted ?? false);
    const body = (await response.json()) as { data?: Array<{ id?: unknown }> };
    return (body.data ?? []).map((item) => (typeof item.id === "string" ? item.id : "")).filter((id) => id.length > 0);
  }

  /**
   * 流式对话。逐 chunk 产出 UpstreamChunk。
   * 空闲超时用独立 AbortController 实现：上游挂起时 fetch 本身不会超时，
   * 而外层 signal 只反映用户取消。
   */
  async *streamChat(request: UpstreamChatRequest, signal: AbortSignal): AsyncGenerator<UpstreamChunk, void, undefined> {
    const { provider } = request;
    const controller = new AbortController();
    const onAbort = (): void => controller.abort(signal.reason);
    if (signal.aborted) throw normalizeUpstreamError({ providerId: provider.id, aborted: true });
    signal.addEventListener("abort", onAbort, { once: true });
    let timedOut = false;
    let idleTimer: NodeJS.Timeout | null = null;
    const armIdle = (): void => {
      if (idleTimer) clearTimeout(idleTimer);
      idleTimer = setTimeout(() => {
        timedOut = true;
        controller.abort(new Error("idle-timeout"));
      }, this.idleTimeoutMs);
      idleTimer.unref?.();
    };

    try {
      armIdle();
      const payload = JSON.stringify({
        model: request.model,
        messages: toOpenAiMessages(request.messages),
        stream: true,
        stream_options: { include_usage: true },
        ...(request.tools && request.tools.length > 0 ? { tools: toOpenAiTools(request.tools) } : {}),
        ...(request.temperature !== undefined ? { temperature: request.temperature } : {}),
        ...(request.maxTokens !== undefined ? { max_tokens: request.maxTokens } : {}),
      });

      /*
       * 连接阶段失败重试一次。
       *
       * 为什么这是安全的：CONNECT_TIMEOUT / ECONNRESET 发生在**连接建立阶段**，
       * 请求体一个字节都没发出去，因此重试一个非幂等的 POST 也不会造成重复副作用。
       * 而一旦已经收到响应（进入下面的流式循环），就绝不能重试——那会重复计费、重复产出。
       *
       * 为什么值得做：实测这把上游大约每两三次就有一次连接超时（10 秒左右失败），
       * 而同一时刻同样的请求重发往往就成功了。不重试的话用户看到的是
       * "无法连接上游：fetch failed"，一个纯粹由网络抖动造成的失败。
       */
      const post = (): Promise<Response> =>
        this.fetchImpl(this.endpoint(provider, "/chat/completions"), {
          method: "POST",
          headers: { ...this.headers(provider, request.apiKey), accept: "text/event-stream" },
          body: payload,
          signal: controller.signal,
        });

      /*
       * 最多 3 次尝试（首次 + 2 次重试），间隔 300ms / 800ms。
       *
       * 为什么不是"重试一次就够"：实测这个上游会连续失败——一次重试的
       * 成功率提升有限。三次之后还失败，就该如实告诉用户"重试过了也不行"，
       * 而不是让他以为是偶发问题反复手动点。
       */
      const RETRY_DELAYS_MS = [300, 800];
      let response: Response | null = null;
      let lastError: unknown = null;
      let attempts = 0;
      for (let attempt = 0; attempt <= RETRY_DELAYS_MS.length; attempt += 1) {
        attempts = attempt + 1;
        try {
          response = await post();
          break;
        } catch (error) {
          lastError = error;
          const canRetry =
            isRetryableConnectFailure(error) && !signal.aborted && !timedOut && attempt < RETRY_DELAYS_MS.length;
          if (!canRetry) break;
          await new Promise((resolve) => setTimeout(resolve, RETRY_DELAYS_MS[attempt]));
          armIdle();
        }
      }
      if (!response) {
        const error = this.translateFetchError(lastError, provider.id, timedOut, signal.aborted);
        if (attempts > 1 && !signal.aborted) {
          // 明确告诉用户"试过了"，避免他以为再点一次就会好。
          error.message = `${error.message}（已重试 ${attempts - 1} 次仍失败）`;
        }
        throw error;
      }
      if (!response.ok) await this.failFrom(response, provider.id, signal.aborted);
      if (!response.body) {
        throw new GatewayError("UpstreamInvalidResponse", "上游返回空响应体", {
          detail: { providerId: provider.id },
        });
      }

      const pendingCalls = new Map<number, { id: string; name: string; arguments: string }>();
      let finishReason: string | undefined;
      let sawDone = false;

      const source = Readable.fromWeb(response.body as unknown as Parameters<typeof Readable.fromWeb>[0]);
      try {
        for await (const payload of parseSseData(source as AsyncIterable<Uint8Array>)) {
          armIdle();
          if (payload === "[DONE]") {
            sawDone = true;
            break;
          }
          let parsed: OpenAiStreamChunk;
          try {
            parsed = JSON.parse(payload) as OpenAiStreamChunk;
          } catch {
            // 上游偶发心跳/非 JSON 行：忽略，不中断整个流。
            continue;
          }
          if (parsed.error) {
            throw normalizeUpstreamError({
              providerId: provider.id,
              status: 400,
              bodySnippet: snippet(JSON.stringify(parsed.error), 160),
              upstreamCode: parsed.error.code ?? null,
            });
          }
          const choice = parsed.choices?.[0];
          if (choice) {
            if (typeof choice.delta?.content === "string" && choice.delta.content.length > 0) {
              yield { kind: "text", text: choice.delta.content };
            }
            for (const call of choice.delta?.tool_calls ?? []) {
              const index = call.index ?? 0;
              const existing = pendingCalls.get(index) ?? { id: "", name: "", arguments: "" };
              pendingCalls.set(index, {
                id: call.id ?? existing.id,
                name: call.function?.name ?? existing.name,
                arguments: existing.arguments + (call.function?.arguments ?? ""),
              });
            }
            if (typeof choice.finish_reason === "string" && choice.finish_reason.length > 0) {
              finishReason = choice.finish_reason;
            }
          }
          if (parsed.usage) {
            yield {
              kind: "usage",
              promptTokens: parsed.usage.prompt_tokens ?? 0,
              completionTokens: parsed.usage.completion_tokens ?? 0,
            };
          }
        }
      } catch (error) {
        if (error instanceof GatewayError) throw error;
        throw this.translateFetchError(error, provider.id, timedOut, signal.aborted);
      } finally {
        if (idleTimer) clearTimeout(idleTimer);
      }

      if (!sawDone && !finishReason) {
        throw new GatewayError("UpstreamInvalidResponse", "模型在发出完整回复前断开。", {
          retryable: true,
          detail: { providerId: provider.id },
        });
      }
      for (const [index, call] of [...pendingCalls.entries()].sort((a, b) => a[0] - b[0])) {
        yield {
          kind: "tool-call",
          call: {
            id: call.id || `call_${index}`,
            name: call.name,
            arguments: call.arguments,
          },
        };
      }
      const reason = finishReason ?? "stop";
      yield { kind: "finish", reason: pendingCalls.size > 0 && reason === "stop" ? "tool_calls" : reason };
    } finally {
      if (idleTimer) clearTimeout(idleTimer);
      signal.removeEventListener("abort", onAbort);
    }
  }

  /** 非流式对话，供 probe 与一次性补全使用。extraBody 用于探测专有参数（如 response_format）。 */
  async complete(
    request: UpstreamChatRequest & { signal?: AbortSignal; extraBody?: Record<string, unknown> },
  ): Promise<OpenAiCompletionResponse> {
    const { provider } = request;
    let response: Response;
    try {
      response = await this.fetchImpl(this.endpoint(provider, "/chat/completions"), {
        method: "POST",
        headers: this.headers(provider, request.apiKey),
        body: JSON.stringify({
          model: request.model,
          messages: toOpenAiMessages(request.messages),
          stream: false,
          ...(request.tools && request.tools.length > 0 ? { tools: toOpenAiTools(request.tools) } : {}),
          ...(request.temperature !== undefined ? { temperature: request.temperature } : {}),
          ...(request.maxTokens !== undefined ? { max_tokens: request.maxTokens } : {}),
          ...(request.extraBody ?? {}),
        }),
        signal: request.signal,
      });
    } catch (error) {
      throw this.translateFetchError(error, provider.id, false, request.signal?.aborted ?? false);
    }
    if (!response.ok) await this.failFrom(response, provider.id, request.signal?.aborted ?? false);
    return (await response.json()) as OpenAiCompletionResponse;
  }

  /** fetch 抛出的异常 → Gateway 错误；区分超时、取消、连接失败。 */
  private translateFetchError(error: unknown, providerId: string, timedOut: boolean, aborted: boolean): GatewayError {
    if (error instanceof GatewayError) return error;
    const name = (error as Error)?.name;
    if (timedOut) return normalizeUpstreamError({ providerId, timeout: true });
    if (aborted || name === "AbortError") return normalizeUpstreamError({ providerId, aborted: true });
    return normalizeUpstreamError({ providerId, status: 0, bodySnippet: describeFetchFailure(error) });
  }
}

/**
 * 把 fetch 的异常压成一句能诊断的话。
 *
 * 为什么需要：undici 的连接失败，`error.message` 永远只是 "fetch failed"——
 * 真正的原因在 `error.cause` 里（ECONNRESET / ENOTFOUND / CERT_HAS_EXPIRED /
 * UND_ERR_SOCKET…）。丢掉 cause 的结果是用户看到"无法连接上游：fetch failed"，
 * 这句话对"是 DNS 错了、证书过期了、还是公司代理拦了"一个字都回答不了。
 */
export function describeFetchFailure(error: unknown): string {
  const parts: string[] = [];
  const message = (error as Error)?.message;
  if (typeof message === "string" && message.length > 0) parts.push(message);

  let cause: unknown = (error as { cause?: unknown })?.cause;
  // undici 有时把真正的错误再嵌一层 cause。
  for (let depth = 0; depth < 3 && cause; depth += 1) {
    const code = (cause as { code?: unknown })?.code;
    const causeMessage = (cause as { message?: unknown })?.message;
    if (typeof code === "string" && code.length > 0) parts.push(code);
    else if (typeof causeMessage === "string" && causeMessage.length > 0) parts.push(causeMessage);
    cause = (cause as { cause?: unknown })?.cause;
  }

  return snippet([...new Set(parts)].join(" / ") || "未知连接错误", 160);
}

/**
 * 这个连接错误值不值得重试一次。
 *
 * 只认「连接根本没建立」这一类：请求体没发出去，重试不会造成重复副作用。
 * ENOTFOUND（域名解析不了）不在此列——重试也只是再失败一次，白等 10 秒。
 */
export function isRetryableConnectFailure(error: unknown): boolean {
  const describe = describeFetchFailure(error);
  return /UND_ERR_CONNECT_TIMEOUT|ECONNRESET|ETIMEDOUT|ECONNREFUSED/.test(describe);
}

export interface OpenAiStreamChunk {
  error?: { message?: string; type?: string; code?: string | null };
  choices?: Array<{
    delta?: {
      content?: string | null;
      tool_calls?: Array<{
        index?: number;
        id?: string;
        function?: { name?: string; arguments?: string };
      }>;
    };
    finish_reason?: string | null;
  }>;
  usage?: { prompt_tokens?: number; completion_tokens?: number };
}

export interface OpenAiCompletionResponse {
  id?: string;
  model?: string;
  choices?: Array<{
    message?: {
      content?: string | null;
      tool_calls?: Array<{ id?: string; function?: { name?: string; arguments?: string } }>;
    };
    finish_reason?: string | null;
  }>;
  usage?: { prompt_tokens?: number; completion_tokens?: number };
}
