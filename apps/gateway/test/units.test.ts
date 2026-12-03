import { describe, expect, it } from "vitest";
import { parseSseData } from "../src/providers/sse.ts";
import { TokenBucket } from "../src/limits/rateLimiter.ts";
import { RequestRegistry } from "../src/limits/timeout.ts";
import { normalizeUpstreamError, snippet } from "../src/errors.ts";
import { encodeSseEvent, mapUpstreamChunk } from "../src/routes/chatService.ts";

describe("parseSseData", () => {
  it("跨 chunk 边界的事件不会丢失", async () => {
    const chunks = ['data: {"a"', ':1}\n\n', 'data: {"b":2}\n\n'];
    const events: string[] = [];
    for await (const payload of parseSseData(chunks)) events.push(payload);
    expect(events).toEqual(['{"a":1}', '{"b":2}']);
  });

  it("支持 CRLF、多行 data 与注释行", async () => {
    const chunks = [": keep-alive\r\ndata: line1\r\ndata: line2\r\n\r\ndata: tail\n\n"];
    const events: string[] = [];
    for await (const payload of parseSseData(chunks)) events.push(payload);
    expect(events).toEqual(["line1\nline2", "tail"]);
  });

  it("最后一段没有空行收尾时仍然产出", async () => {
    const events: string[] = [];
    for await (const payload of parseSseData(["data: [DONE]"])) events.push(payload);
    expect(events).toEqual(["[DONE]"]);
  });
});

describe("TokenBucket", () => {
  it("按容量放行，超出后给出重试等待", () => {
    let now = 0;
    const bucket = new TokenBucket({ capacity: 2, refillPerSec: 1, now: () => now });
    expect(bucket.tryConsume().allowed).toBe(true);
    expect(bucket.tryConsume().allowed).toBe(true);
    const denied = bucket.tryConsume();
    expect(denied.allowed).toBe(false);
    expect(denied.retryAfterMs).toBe(1000);
    now = 1000;
    expect(bucket.tryConsume().allowed).toBe(true);
  });

  it("容量不会因为长时间空闲而溢出", () => {
    let now = 0;
    const bucket = new TokenBucket({ capacity: 2, refillPerSec: 1, now: () => now });
    now = 100_000;
    expect(bucket.tryConsume().remaining).toBe(1);
  });
});

describe("RequestRegistry", () => {
  it("注册、取消、释放", () => {
    const registry = new RequestRegistry();
    const entry = registry.register("r1");
    expect(registry.size).toBe(1);
    expect(registry.has("r1")).toBe(true);
    const outcome = registry.cancel("r1");
    expect(outcome.found).toBe(true);
    expect(entry.controller.signal.aborted).toBe(true);
    registry.release("r1");
    expect(registry.size).toBe(0);
    expect(registry.cancel("r1").found).toBe(false);
  });

  it("重复 requestId 会取消旧请求，避免双份上游计费", () => {
    const registry = new RequestRegistry();
    const first = registry.register("r1");
    const second = registry.register("r1");
    expect(first.controller.signal.aborted).toBe(true);
    expect(second.controller.signal.aborted).toBe(false);
  });
});

describe("normalizeUpstreamError", () => {
  it("按状态码映射到稳定错误码", () => {
    expect(normalizeUpstreamError({ providerId: "p", status: 401 }).code).toBe("UpstreamUnauthorized");
    expect(normalizeUpstreamError({ providerId: "p", status: 429 }).code).toBe("UpstreamRateLimited");
    expect(normalizeUpstreamError({ providerId: "p", status: 500 }).code).toBe("UpstreamUnavailable");
    expect(normalizeUpstreamError({ providerId: "p", status: 404 }).code).toBe("UpstreamInvalidResponse");
    expect(normalizeUpstreamError({ providerId: "p", status: 0 }).code).toBe("UpstreamUnavailable");
    expect(normalizeUpstreamError({ providerId: "p", status: null, timeout: true }).code).toBe("UpstreamTimeout");
    expect(normalizeUpstreamError({ providerId: "p", aborted: true }).code).toBe("Cancelled");
  });

  it("只有限流/超时/服务端错误标记为可重试", () => {
    expect(normalizeUpstreamError({ providerId: "p", status: 429 }).retryable).toBe(true);
    expect(normalizeUpstreamError({ providerId: "p", status: 503 }).retryable).toBe(true);
    expect(normalizeUpstreamError({ providerId: "p", status: 401 }).retryable).toBe(false);
    expect(normalizeUpstreamError({ providerId: "p", status: 400 }).retryable).toBe(false);
  });
});

describe("snippet", () => {
  it("折叠空白并截断", () => {
    expect(snippet("a\n\nb   c")).toBe("a b c");
    expect(snippet("x".repeat(500), 10)).toBe("xxxxxxxxxx…");
  });
});

describe("chatService", () => {
  it("上游增量映射成 StreamEvent", () => {
    expect(mapUpstreamChunk({ kind: "text", text: "hi" }, "r1")).toEqual({ type: "delta", requestId: "r1", text: "hi" });
    expect(mapUpstreamChunk({ kind: "text", text: "" }, "r1")).toBeNull();
    expect(mapUpstreamChunk({ kind: "finish", reason: "stop" }, "r1")).toEqual({
      type: "done",
      requestId: "r1",
      finishReason: "stop",
    });
  });

  it("SSE 编码同时带 event 名与 data 行", () => {
    const frame = encodeSseEvent({ type: "delta", requestId: "r1", text: "x" });
    expect(frame).toBe('event: delta\ndata: {"type":"delta","requestId":"r1","text":"x"}\n\n');
  });
});
