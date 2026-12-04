import "fake-indexeddb/auto";
import { afterEach, describe, expect, it, vi } from "vitest";
import type { ChatRequest, StreamEvent } from "@word-agent/protocol";
import { GatewayClient } from "../gateway/client.js";
import { appendMessage, createSession, loadMessages, purgeAllSessions } from "../state/sessionStore.js";
import { appReducer, INITIAL_STATE, type ChatEntry } from "../state/store.js";

const request: ChatRequest = {
  requestId: "test", providerId: "test", model: "mock", messages: [{ role: "user", content: "帮我总结文档" }],
};

async function readStream(body: string) {
  vi.stubGlobal("fetch", vi.fn(async () => new Response(body, { headers: { "Content-Type": "text/event-stream" } })));
  const client = new GatewayClient({ baseUrl: "http://127.0.0.1:5178", token: "test" });
  const events: StreamEvent[] = [];
  for await (const event of client.stream(request, new AbortController().signal)) events.push(event);
  return events;
}

afterEach(() => vi.unstubAllGlobals());

describe("Interrupted conversation", () => {
  it("reports a partial stream without a terminal event as failed", async () => {
    const events = await readStream('data: {"type":"delta","text":"还在处理","requestId":"test"}\n\n');
    expect(events).toMatchObject([{ type: "delta" }, { type: "error", code: "IncompleteStream" }]);
  });

  it("accepts a terminal event even when it is the last unflushed frame", async () => {
    const events = await readStream('data: {"type":"done","finishReason":"stop","requestId":"test"}');
    expect(events).toMatchObject([{ type: "done", finishReason: "stop" }]);
  });

  it("displays and stores the failure on the reply alongside any partial text", async () => {
    await purgeAllSessions();
    await createSession({ id: "failed" });
    const assistant: ChatEntry = { id: "a", role: "assistant", content: "还在处理", streaming: true, createdAt: new Date().toISOString() };
    const error = { code: "IncompleteStream", message: "模型在发出完整回复前停止" };
    const active = appReducer(INITIAL_STATE, { type: "chat/add", entry: assistant });
    const settled = appReducer(active, { type: "chat/finish", id: "a", error });
    expect(settled.chat[0]).toMatchObject({ content: assistant.content, streaming: false, error });
    await appendMessage({ sessionId: "failed", seq: 1, entry: settled.chat[0]! });
    expect((await loadMessages("failed"))[0]).toMatchObject({ content: assistant.content, errorMessage: error.message });
  });
});
