import { describe, expect, it } from "vitest";
import type { StreamEvent } from "@word-agent/protocol";
import { authed, fakeUpstream, makeGateway, sseResponse } from "./helpers.ts";

/** 把 SSE 原始文本解析成 StreamEvent 数组，顺便校验帧格式。 */
function parseSse(raw: string): StreamEvent[] {
  const events: StreamEvent[] = [];
  for (const block of raw.split("\n\n")) {
    const trimmed = block.trim();
    if (trimmed.length === 0) continue;
    const lines = trimmed.split("\n");
    const dataLine = lines.find((line) => line.startsWith("data: "));
    expect(dataLine, `缺少 data 行：${trimmed}`).toBeDefined();
    events.push(JSON.parse((dataLine as string).slice(6)) as StreamEvent);
  }
  return events;
}

async function setupProvider(gw: Awaited<ReturnType<typeof makeGateway>>): Promise<void> {
  const response = await gw.app.inject({
    method: "POST",
    url: "/v1/providers",
    headers: authed(gw.token),
    payload: {
      id: "fake",
      label: "Fake",
      baseUrl: "https://fake.local/v1",
      model: "fake-model",
      apiKey: "sk-fake",
    },
  });
  expect(response.statusCode).toBe(200);
}

const chatBody = {
  requestId: "req-1",
  providerId: "fake",
  model: "fake-model",
  messages: [{ role: "user", content: "你好" }],
  vendorConsent: true,
};

describe("POST /v1/chat SSE", () => {
  it("事件序列与 protocol StreamEvent 完全一致", async () => {
    const upstream = fakeUpstream(() =>
      sseResponse([
        'data: {"choices":[{"delta":{"content":"你"}}]}\n\n',
        'data: {"choices":[{"delta":{"content":"好"}}]}\n\n',
        'data: {"choices":[{"delta":{},"finish_reason":"stop"}]}\n\n',
        "data: [DONE]\n\n",
      ]),
    );
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: chatBody,
      });
      expect(response.statusCode).toBe(200);
      expect(response.headers["content-type"]).toContain("text/event-stream");

      const events = parseSse(response.payload);
      expect(events[0]).toEqual({ type: "start", requestId: "req-1", model: "fake-model" });
      expect(events[1]).toEqual({ type: "delta", requestId: "req-1", text: "你" });
      expect(events[2]).toEqual({ type: "delta", requestId: "req-1", text: "好" });
      expect(events.at(-1)).toEqual({ type: "done", requestId: "req-1", finishReason: "stop" });

      // 每个事件的 type 必须落在 StreamEvent 联合类型的取值集合内。
      const allowed = new Set(["start", "delta", "tool-call", "usage", "error", "done"]);
      for (const event of events) expect(allowed.has(event.type)).toBe(true);
    } finally {
      await gw.close();
    }
  });

  it("工具调用增量被聚合成单个 tool-call 事件", async () => {
    const upstream = fakeUpstream(() =>
      sseResponse([
        'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"call_1","function":{"name":"read_paragraphs","arguments":"{\\"sta"}}]}}]}\n\n',
        'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"arguments":"rt\\":0}"}}]},"finish_reason":"tool_calls"}]}\n\n',
        "data: [DONE]\n\n",
      ]),
    );
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: chatBody,
      });
      const events = parseSse(response.payload);
      const toolCall = events.find((event) => event.type === "tool-call");
      expect(toolCall).toBeDefined();
      expect(toolCall && "call" in toolCall ? toolCall.call : null).toEqual({
        id: "call_1",
        name: "read_paragraphs",
        arguments: '{"start":0}',
      });
      expect(events.at(-1)).toEqual({ type: "done", requestId: "req-1", finishReason: "tool_calls" });
    } finally {
      await gw.close();
    }
  });

  it("usage 事件透传 token 计数", async () => {
    const upstream = fakeUpstream(() =>
      sseResponse([
        'data: {"choices":[{"delta":{"content":"ok"}}]}\n\n',
        'data: {"choices":[],"usage":{"prompt_tokens":12,"completion_tokens":3}}\n\n',
        "data: [DONE]\n\n",
      ]),
    );
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: chatBody,
      });
      const events = parseSse(response.payload);
      expect(events.find((event) => event.type === "usage")).toEqual({
        type: "usage",
        requestId: "req-1",
        promptTokens: 12,
        completionTokens: 3,
      });
    } finally {
      await gw.close();
    }
  });

  it("上游 401 归一化为 StreamEvent.error（UpstreamUnauthorized, retryable=false）", async () => {
    const upstream = fakeUpstream(
      () => new Response(JSON.stringify({ error: { message: "invalid key" } }), { status: 401 }),
    );
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: chatBody,
      });
      // 流已开始（headers 已发出），错误通过 SSE 下发。
      expect(response.statusCode).toBe(200);
      const events = parseSse(response.payload);
      expect(events[0]?.type).toBe("start");
      const error = events.find((event) => event.type === "error");
      expect(error).toMatchObject({
        type: "error",
        requestId: "req-1",
        code: "UpstreamUnauthorized",
        retryable: false,
      });
      expect(events.at(-1)).toEqual({ type: "done", requestId: "req-1", finishReason: "error" });
    } finally {
      await gw.close();
    }
  });

  it("上游 429 归一化为可重试错误", async () => {
    const upstream = fakeUpstream(() => new Response("rate limited", { status: 429 }));
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: chatBody,
      });
      const events = parseSse(response.payload);
      expect(events.find((event) => event.type === "error")).toMatchObject({
        code: "UpstreamRateLimited",
        retryable: true,
      });
    } finally {
      await gw.close();
    }
  });

  it("未授权数据外发时在建立流之前返回 403", async () => {
    const upstream = fakeUpstream(() => sseResponse(["data: [DONE]\n\n"]));
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: { ...chatBody, vendorConsent: false },
      });
      expect(response.statusCode).toBe(403);
      expect(response.json().error.code).toBe("VendorConsentRequired");
    } finally {
      await gw.close();
    }
  });

  it("外发授权必须与目的地绑定（地址不一致即拒绝）", async () => {
    /*
     * 只检查一个布尔值时，用户为服务商 A 勾的「同意外发」会一直有效：
     * 之后把地址改成 B，那份同意仍然被当作覆盖了 B——
     * 而用户从未确认过要把文档发给 B。
     */
    const upstream = fakeUpstream(() => sseResponse(['data: {"choices":[{"delta":{"content":"x"}}]}\n\n', "data: [DONE]\n\n"]));
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: { ...chatBody, vendorConsent: true, vendorConsentTarget: "https://somewhere-else.example/v1" },
      });
      expect(response.statusCode).toBe(403);
      expect((response.json() as { error: { code: string } }).error.code).toBe("VendorConsentRequired");
      // 拒绝理由必须说清「授权的是哪个地址、当前是哪个」，否则用户无从判断。
      const message = (response.json() as { error: { message: string } }).error.message;
      expect(message).toContain("somewhere-else.example");
      expect(message).toContain("fake.local");
    } finally {
      await gw.close();
    }
  });

  it("授权目标与 Provider 地址一致时放行（大小写与末尾斜杠不影响判定）", async () => {
    const upstream = fakeUpstream(() => sseResponse(['data: {"choices":[{"delta":{"content":"ok"}}]}\n\n', "data: [DONE]\n\n"]));
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: { ...chatBody, vendorConsent: true, vendorConsentTarget: "https://FAKE.local/v1/" },
      });
      expect(response.statusCode).toBe(200);
    } finally {
      await gw.close();
    }
  });

  it("本地 Provider 无需 vendorConsent", async () => {
    const upstream = fakeUpstream(() => sseResponse(["data: [DONE]\n\n"]));
    const gw = await makeGateway({ upstream });
    try {
      await gw.app.inject({
        method: "POST",
        url: "/v1/providers",
        headers: authed(gw.token),
        payload: { id: "local", label: "Ollama", baseUrl: "http://127.0.0.1:11434/v1", model: "llama3" },
      });
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: { ...chatBody, providerId: "local", vendorConsent: undefined },
      });
      expect(response.statusCode).toBe(200);
      expect(parseSse(response.payload).at(-1)).toMatchObject({ type: "done" });
    } finally {
      await gw.close();
    }
  });

  it("Provider 不存在返回 404，缺密钥返回 404 SecretMissing", async () => {
    const gw = await makeGateway();
    try {
      const missing = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: chatBody,
      });
      expect(missing.statusCode).toBe(404);
      expect(missing.json().error.code).toBe("ProviderNotFound");

      await gw.app.inject({
        method: "POST",
        url: "/v1/providers",
        headers: authed(gw.token),
        payload: { id: "nokey", label: "NoKey", baseUrl: "https://api.example.com/v1", model: "m" },
      });
      const noSecret = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: { ...chatBody, providerId: "nokey" },
      });
      expect(noSecret.statusCode).toBe(404);
      expect(noSecret.json().error.code).toBe("SecretMissing");
    } finally {
      await gw.close();
    }
  });

  it("请求体不合法返回 400", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: { requestId: "r", providerId: "fake" },
      });
      expect(response.statusCode).toBe(400);
      expect(response.json().error.code).toBe("InvalidRequest");
    } finally {
      await gw.close();
    }
  });
});

describe("POST /v1/chat/cancel", () => {
  it("取消未在途的请求返回 cancelled=false（不假装成功）", async () => {
    const gw = await makeGateway();
    try {
      const response = await gw.app.inject({
        method: "POST",
        url: "/v1/chat/cancel",
        headers: authed(gw.token),
        payload: { requestId: "nope" },
      });
      expect(response.statusCode).toBe(200);
      expect(response.json()).toEqual({ cancelled: false, requestId: "nope" });
    } finally {
      await gw.close();
    }
  });

  it("取消在途请求会中止上游连接", async () => {
    let upstreamAborted = false;
    const upstream = fakeUpstream((_url, init) => {
      const stream = new ReadableStream<Uint8Array>({
        start(controller) {
          const encoder = new TextEncoder();
          controller.enqueue(encoder.encode('data: {"choices":[{"delta":{"content":"a"}}]}\n\n'));
          // 保持连接打开，直到取消把 signal 打断。
          init?.signal?.addEventListener("abort", () => {
            upstreamAborted = true;
            controller.error(new Error("aborted"));
          });
        },
      });
      return new Response(stream, { status: 200, headers: { "content-type": "text/event-stream" } });
    });
    const gw = await makeGateway({ upstream });
    try {
      await setupProvider(gw);
      const chatPromise = gw.app.inject({
        method: "POST",
        url: "/v1/chat",
        headers: authed(gw.token),
        payload: { ...chatBody, requestId: "req-cancel" },
      });
      // 等待上游开始流式输出，再发起取消。
      await new Promise((resolve) => setTimeout(resolve, 50));
      const cancel = await gw.app.inject({
        method: "POST",
        url: "/v1/chat/cancel",
        headers: authed(gw.token),
        payload: { requestId: "req-cancel" },
      });
      expect(cancel.json().cancelled).toBe(true);
      const response = await chatPromise;
      expect(upstreamAborted).toBe(true);
      const events = parseSse(response.payload);
      expect(events.some((event) => event.type === "error" && event.code === "Cancelled")).toBe(true);
    } finally {
      await gw.close();
    }
  });
});
