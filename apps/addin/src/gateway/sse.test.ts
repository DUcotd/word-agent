import { describe, expect, it } from "vitest";
import { SseParser, parseEventBlock, parseStreamEvent } from "../gateway/sse.js";

describe("parseEventBlock", () => {
  it("解析 data 与 event 字段", () => {
    expect(parseEventBlock('event: delta\ndata: {"type":"delta"}')).toEqual({
      event: "delta",
      data: '{"type":"delta"}',
    });
  });

  it("多行 data 用换行拼接", () => {
    expect(parseEventBlock("data: line1\ndata: line2")?.data).toBe("line1\nline2");
  });

  it("忽略注释行（心跳）", () => {
    expect(parseEventBlock(": ping\ndata: x")?.data).toBe("x");
  });

  it("纯注释块返回 null", () => {
    expect(parseEventBlock(": ping")).toBeNull();
  });

  it("没有 data 字段返回 null", () => {
    expect(parseEventBlock("event: done")).toBeNull();
  });

  it("字段值只去掉一个前导空格", () => {
    expect(parseEventBlock("data:  two spaces")?.data).toBe(" two spaces");
  });
});

describe("SseParser", () => {
  it("处理单个完整事件", () => {
    const parser = new SseParser();
    expect(parser.push("data: hello\n\n")).toEqual([{ event: "message", data: "hello" }]);
  });

  it("跨 chunk 断行时能正确拼接（一个事件被拆成两个 TCP 包）", () => {
    const parser = new SseParser();
    expect(parser.push('data: {"type":"del')).toEqual([]);
    expect(parser.push('ta"}\n\n')).toEqual([{ event: "message", data: '{"type":"delta"}' }]);
  });

  it("一次 push 返回多个事件", () => {
    const parser = new SseParser();
    const events = parser.push("data: a\n\ndata: b\n\n");
    expect(events.map((e) => e.data)).toEqual(["a", "b"]);
  });

  it("CRLF 换行同样能解析", () => {
    const parser = new SseParser();
    expect(parser.push("data: a\r\n\r\n")).toEqual([{ event: "message", data: "a" }]);
  });

  it("flush 处理没有结尾空行的残留事件", () => {
    const parser = new SseParser();
    expect(parser.push("data: tail")).toEqual([]);
    expect(parser.flush()).toEqual([{ event: "message", data: "tail" }]);
  });

  it("超过缓冲上限时截断而不无限增长", () => {
    const parser = new SseParser(64);
    parser.push("x".repeat(500));
    expect(parser.flush().length).toBeLessThanOrEqual(1);
  });
});

describe("parseStreamEvent", () => {
  it("识别所有已知事件类型", () => {
    const types = ["start", "delta", "tool-call", "usage", "error", "done"];
    for (const type of types) {
      const event = parseStreamEvent({ event: "message", data: JSON.stringify({ type }) });
      expect(event?.type).toBe(type);
    }
  });

  it("[DONE] 返回 null", () => {
    expect(parseStreamEvent({ event: "message", data: "[DONE]" })).toBeNull();
  });

  it("非法 JSON 返回 null 而不是抛错", () => {
    expect(parseStreamEvent({ event: "message", data: "{not json" })).toBeNull();
  });

  it("未知事件类型返回 null（向前兼容）", () => {
    expect(parseStreamEvent({ event: "message", data: '{"type":"future-event"}' })).toBeNull();
  });

  it("缺少 type 字段返回 null", () => {
    expect(parseStreamEvent({ event: "message", data: '{"text":"hi"}' })).toBeNull();
  });

  it("解析 delta 事件的完整负载", () => {
    const event = parseStreamEvent({
      event: "message",
      data: '{"type":"delta","requestId":"req_1","text":"你好"}',
    });
    expect(event).toEqual({ type: "delta", requestId: "req_1", text: "你好" });
  });
});
