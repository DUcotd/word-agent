/**
 * ProviderCapability 探测（计划 4.3.2）。
 *
 * 为什么必须实测：不同"OpenAI 兼容"实现的差异极大，声明支持 tools 但实际忽略、
 * 支持 streaming 但不发 usage 都很常见。探测结论一律 source="probed"，
 * 任何一项失败只把该项置 false，不推翻其他结论——失败关闭，但不夸大。
 */

import type { ProviderCapability } from "@word-agent/protocol";
import { GatewayError, snippet } from "../errors.ts";
import { OpenAiCompatibleClient } from "./openaiClient.ts";
import type { ProviderRecord } from "./types.ts";

export interface ProbeCheck {
  id: "models" | "streaming" | "function-calling" | "parallel-tool-calls" | "structured-output";
  ok: boolean;
  detail: string;
  durationMs: number;
}

export interface ProbeResult {
  capability: ProviderCapability;
  checks: ProbeCheck[];
}

export interface ProbeOptions {
  apiKey: string | null;
  client?: OpenAiCompatibleClient;
  now?: () => Date;
  /** 单项探测超时；模型冷启动时首 token 可能较慢，默认 20s。 */
  timeoutMs?: number;
  /** 允许调用方跳过某些高成本探测（例如不想消耗 token）。 */
  skip?: ProbeCheck["id"][];
}

const PROBE_TOOL = {
  name: "gateway_probe",
  description: "Gateway capability probe. Call this function with ok=true.",
  parameters: {
    type: "object",
    properties: { ok: { type: "boolean", description: "Always true." } },
    required: ["ok"],
    additionalProperties: false,
  },
};

const PROBE_TOOL_B = {
  name: "gateway_probe_second",
  description: "Second probe function used to test parallel tool calls.",
  parameters: {
    type: "object",
    properties: { value: { type: "string", description: "Any short string." } },
    required: ["value"],
    additionalProperties: false,
  },
};

/** 带超时地执行一次探测；超时抛 UpstreamTimeout，由上层转成该项失败。 */
async function withTimeout<T>(fn: (signal: AbortSignal) => Promise<T>, timeoutMs: number): Promise<T> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(new Error("probe-timeout")), timeoutMs);
  timer.unref?.();
  try {
    return await fn(controller.signal);
  } finally {
    clearTimeout(timer);
  }
}

/**
 * 探测一个 Provider 的能力。
 * 顺序刻意固定：先 models（最便宜），再 streaming，最后 tools——
 * 前面的失败不会阻断后面的探测，因为有些自建网关根本不实现 /models。
 */
export async function probeProvider(provider: ProviderRecord, options: ProbeOptions): Promise<ProbeResult> {
  const client = options.client ?? new OpenAiCompatibleClient();
  const now = options.now ?? (() => new Date());
  const timeoutMs = options.timeoutMs ?? 20_000;
  const skip = new Set(options.skip ?? []);
  const checks: ProbeCheck[] = [];

  const capability: ProviderCapability = {
    providerId: provider.id,
    model: provider.model,
    streaming: false,
    functionCalling: false,
    parallelToolCalls: false,
    structuredOutput: false,
    visionInput: provider.capability.visionInput,
    contextWindow: 0,
    maxOutputTokens: 0,
    reasoningParams: {},
    strictToolSchema: false,
    verifiedAt: now().toISOString(),
    source: "probed",
  };

  if (!skip.has("models")) {
    const started = Date.now();
    try {
      const models = await withTimeout(
        (signal) => client.listModels(provider, options.apiKey, signal),
        timeoutMs,
      );
      const present = models.length === 0 || models.includes(provider.model);
      checks.push({
        id: "models",
        ok: present,
        detail: present
          ? `/models 可用，共 ${models.length} 个模型`
          : `/models 可用但未包含 ${provider.model}`,
        durationMs: Date.now() - started,
      });
    } catch (error) {
      checks.push({
        id: "models",
        ok: false,
        detail: describeError(error),
        durationMs: Date.now() - started,
      });
    }
  }

  if (!skip.has("streaming")) {
    const started = Date.now();
    try {
      let received = false;
      await withTimeout(async (signal) => {
        const stream = client.streamChat(
          {
            provider,
            apiKey: options.apiKey,
            model: provider.model,
            messages: [{ role: "user", content: "ping" }],
            maxTokens: 16,
          },
          signal,
        );
        for await (const chunk of stream) {
          if (chunk.kind === "text" || chunk.kind === "finish") {
            received = true;
            break;
          }
        }
        return received;
      }, timeoutMs);
      capability.streaming = received;
      checks.push({
        id: "streaming",
        ok: received,
        detail: received ? "收到 SSE 增量" : "SSE 无任何增量",
        durationMs: Date.now() - started,
      });
    } catch (error) {
      checks.push({
        id: "streaming",
        ok: false,
        detail: describeError(error),
        durationMs: Date.now() - started,
      });
    }
  }

  if (!skip.has("function-calling")) {
    const started = Date.now();
    try {
      const response = await withTimeout(
        (signal) =>
          client.complete({
            provider,
            apiKey: options.apiKey,
            model: provider.model,
            messages: [{ role: "user", content: "Call gateway_probe with ok=true. Do not answer in text." }],
            tools: [PROBE_TOOL],
            temperature: 0,
            maxTokens: 64,
            signal,
          }),
        timeoutMs,
      );
      const calls = response.choices?.[0]?.message?.tool_calls ?? [];
      const ok = calls.some((call) => call.function?.name === PROBE_TOOL.name);
      capability.functionCalling = ok;
      checks.push({
        id: "function-calling",
        ok,
        detail: ok ? "模型返回 tool_calls" : "模型未返回 tool_calls（可能不支持或未按提示调用）",
        durationMs: Date.now() - started,
      });
    } catch (error) {
      checks.push({
        id: "function-calling",
        ok: false,
        detail: describeError(error),
        durationMs: Date.now() - started,
      });
    }
  }

  if (!skip.has("parallel-tool-calls") && capability.functionCalling) {
    const started = Date.now();
    try {
      const response = await withTimeout(
        (signal) =>
          client.complete({
            provider,
            apiKey: options.apiKey,
            model: provider.model,
            messages: [
              {
                role: "user",
                content:
                  "Call both gateway_probe (ok=true) and gateway_probe_second (value=\"a\") in the same turn.",
              },
            ],
            tools: [PROBE_TOOL, PROBE_TOOL_B],
            temperature: 0,
            maxTokens: 128,
            signal,
          }),
        timeoutMs,
      );
      const count = response.choices?.[0]?.message?.tool_calls?.length ?? 0;
      capability.parallelToolCalls = count >= 2;
      checks.push({
        id: "parallel-tool-calls",
        ok: count >= 2,
        detail: `单轮返回 ${count} 个 tool_calls`,
        durationMs: Date.now() - started,
      });
    } catch (error) {
      checks.push({
        id: "parallel-tool-calls",
        ok: false,
        detail: describeError(error),
        durationMs: Date.now() - started,
      });
    }
  }

  if (!skip.has("structured-output") && capability.functionCalling) {
    const started = Date.now();
    try {
      const response = await withTimeout(
        (signal) =>
          client.complete({
            provider,
            apiKey: options.apiKey,
            model: provider.model,
            messages: [{ role: "user", content: "Return JSON with field ok=true." }],
            temperature: 0,
            maxTokens: 64,
            signal,
            extraBody: {
              response_format: {
                type: "json_schema",
                json_schema: {
                  name: "probe",
                  strict: true,
                  schema: {
                    type: "object",
                    properties: { ok: { type: "boolean" } },
                    required: ["ok"],
                    additionalProperties: false,
                  },
                },
              },
            },
          }),
        timeoutMs,
      );
      const content = response.choices?.[0]?.message?.content ?? "";
      let parsed: unknown = null;
      try {
        parsed = JSON.parse(content);
      } catch {
        parsed = null;
      }
      const ok = typeof parsed === "object" && parsed !== null && "ok" in (parsed as Record<string, unknown>);
      capability.structuredOutput = ok;
      capability.strictToolSchema = ok;
      checks.push({
        id: "structured-output",
        ok,
        detail: ok ? "json_schema 严格模式可用" : `未返回合法 JSON：${snippet(content, 80)}`,
        durationMs: Date.now() - started,
      });
    } catch (error) {
      checks.push({
        id: "structured-output",
        ok: false,
        detail: describeError(error),
        durationMs: Date.now() - started,
      });
    }
  }

  // 已知常见模型的上下文窗口：探测拿不到时用保守值，避免把 0 传给加载项做预算计算。
  const known = KNOWN_CONTEXT_WINDOWS.find((entry) => provider.model.toLowerCase().includes(entry.match));
  capability.contextWindow = known?.contextWindow ?? 0;
  capability.maxOutputTokens = known?.maxOutputTokens ?? 0;

  return { capability, checks };
}

/** 常见模型的最小上下文/输出预算；仅作兜底，probe 成功时以实测为准（当前上游很少回传）。 */
const KNOWN_CONTEXT_WINDOWS: Array<{ match: string; contextWindow: number; maxOutputTokens: number }> = [
  { match: "gpt-4o", contextWindow: 128_000, maxOutputTokens: 16_384 },
  { match: "gpt-4.1", contextWindow: 128_000, maxOutputTokens: 32_768 },
  { match: "deepseek", contextWindow: 64_000, maxOutputTokens: 8_192 },
  { match: "qwen", contextWindow: 32_768, maxOutputTokens: 8_192 },
  { match: "llama", contextWindow: 32_768, maxOutputTokens: 4_096 },
];

function describeError(error: unknown): string {
  if (error instanceof GatewayError) return `${error.code}: ${error.message}`;
  if (error instanceof Error) return error.message;
  return String(error);
}
