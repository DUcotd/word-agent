import { describe, expect, it } from "vitest";
import { OpenAiCompatibleClient } from "../src/providers/openaiClient.ts";
import { fakeUpstream, sseResponse } from "./helpers.ts";
import type { ProviderRecord } from "../src/providers/types.ts";

/**
 * 连接阶段重试。
 *
 * 为什么值得专门测：这个上游实测"每两三次就有一次连接超时"。
 * 不重试的话，用户看到的是「无法连接上游：fetch failed」——
 * 一个纯粹由网络抖动造成的失败，重发一次往往就好了。
 *
 * 但重试必须**严格限定在连接阶段**：一旦收到响应就绝不能重试，
 * 否则会重复计费、重复产出。
 */

const PROVIDER: ProviderRecord = {
  id: "fake",
  label: "Fake",
  baseUrl: "https://fake.local/v1",
  model: "fake-model",
  capability: {
    providerId: "fake",
    model: "fake-model",
    streaming: true,
    functionCalling: true,
    parallelToolCalls: false,
    structuredOutput: false,
    visionInput: false,
    contextWindow: 0,
    maxOutputTokens: 0,
    reasoningParams: {},
    strictToolSchema: false,
    verifiedAt: "2026-12-02T00:00:00.000Z",
    source: "declared",
  },
  isLocal: false,
  enabled: true,
  headers: {},
  createdAt: "2026-12-02T00:00:00.000Z",
  updatedAt: "2026-12-02T00:00:00.000Z",
};

const REQUEST = {
  provider: PROVIDER,
  model: "fake-model",
  messages: [{ role: "user" as const, content: "hi" }],
  apiKey: "sk",
};

const connectTimeout = () =>
  Object.assign(new Error("fetch failed"), {
    cause: Object.assign(new Error("connect timeout"), { code: "UND_ERR_CONNECT_TIMEOUT" }),
  });

const okStream = () =>
  sseResponse([
    'data: {"choices":[{"delta":{"content":"你好"}}]}\n\n',
    "data: [DONE]\n\n",
  ]);

async function collect(client: OpenAiCompatibleClient): Promise<string[]> {
  const controller = new AbortController();
  const out: string[] = [];
  for await (const chunk of client.streamChat(REQUEST as never, controller.signal)) {
    if (chunk.kind === "text") out.push(chunk.text);
  }
  return out;
}

describe("streamChat 连接阶段重试", () => {
  it("前两次连接超时，第三次成功 → 正常产出内容", async () => {
    let attempt = 0;
    const upstream = fakeUpstream(() => {
      attempt += 1;
      if (attempt < 3) throw connectTimeout();
      return okStream();
    });
    const client = new OpenAiCompatibleClient({ fetchImpl: upstream.fetchImpl });
    expect(await collect(client)).toEqual(["你好"]);
    expect(upstream.calls.length).toBe(3);
  });

  it("连续三次都失败 → 抛错并说明已重试", async () => {
    const upstream = fakeUpstream(() => {
      throw connectTimeout();
    });
    const client = new OpenAiCompatibleClient({ fetchImpl: upstream.fetchImpl });
    await expect(collect(client)).rejects.toThrow(/已重试 2 次仍失败/);
    expect(upstream.calls.length).toBe(3);
  });

  it("不可重试的错误（如证书过期）只尝试一次", async () => {
    const upstream = fakeUpstream(() => {
      throw Object.assign(new Error("fetch failed"), {
        cause: Object.assign(new Error("cert"), { code: "CERT_HAS_EXPIRED" }),
      });
    });
    const client = new OpenAiCompatibleClient({ fetchImpl: upstream.fetchImpl });
    await expect(collect(client)).rejects.toThrow();
    expect(upstream.calls.length).toBe(1);
  });

  it("已经拿到响应后不再重试（避免重复计费）", async () => {
    const upstream = fakeUpstream(() => okStream());
    const client = new OpenAiCompatibleClient({ fetchImpl: upstream.fetchImpl });
    await collect(client);
    // 只有一次请求：成功之后不会因为别的原因再发一次。
    expect(upstream.calls.length).toBe(1);
  });

  it("a stream closed without a finish reason or DONE fails without resending", async () => {
    const partial = 'data: {"choices":[{"delta":{"content":"partial"}}]}\n\n';
    const upstream = fakeUpstream(() => sseResponse([partial]));
    const client = new OpenAiCompatibleClient({ fetchImpl: upstream.fetchImpl });
    await expect(collect(client)).rejects.toMatchObject({ code: "UpstreamInvalidResponse", retryable: true });
    expect(upstream.calls).toHaveLength(1);
  });
});
