/**
 * SSE 解析（纯逻辑）。
 *
 * 为什么手写而不用 EventSource：Gateway 的 /v1/chat 是 POST + 请求体，
 * 而 EventSource 只支持 GET；且我们需要 AbortController 精确取消并复用 fetch 的鉴权头。
 *
 * 解析必须能处理：
 * - 跨 chunk 断行（一个事件被拆到两个 TCP 包）；
 * - CRLF 与 LF 混用；
 * - 注释行（以 ":" 开头）与心跳；
 * - 事件结束的空行。
 */

import type { StreamEvent } from "@word-agent/protocol";

/** 一个原始 SSE 事件：event 名 + 拼接后的 data。 */
export interface RawSseEvent {
  event: string;
  data: string;
  id?: string;
}

/**
 * 增量 SSE 解析器。
 * push() 返回本次新解析出的事件；调用方负责把 data 反序列化成 StreamEvent。
 */
export class SseParser {
  private buffer = "";

  constructor(private readonly maxBuffer = 1_000_000) {}

  push(chunk: string): RawSseEvent[] {
    this.buffer += chunk;
    // 防止上游不发空行时无限增长（例如错误地返回了一大段 HTML）。
    if (this.buffer.length > this.maxBuffer) {
      this.buffer = this.buffer.slice(-Math.floor(this.maxBuffer / 2));
    }
    return this.drain(false);
  }

  /** 流结束时调用，把残留内容按最后一个事件处理。 */
  flush(): RawSseEvent[] {
    return this.drain(true);
  }

  private drain(final: boolean): RawSseEvent[] {
    const events: RawSseEvent[] = [];
    // 统一换行符，便于用 \n\n 切分事件。
    this.buffer = this.buffer.replace(/\r\n/g, "\n");
    let boundary = this.buffer.indexOf("\n\n");
    while (boundary !== -1) {
      const raw = this.buffer.slice(0, boundary);
      this.buffer = this.buffer.slice(boundary + 2);
      const parsed = parseEventBlock(raw);
      if (parsed) events.push(parsed);
      boundary = this.buffer.indexOf("\n\n");
    }
    if (final && this.buffer.trim().length > 0) {
      const parsed = parseEventBlock(this.buffer);
      this.buffer = "";
      if (parsed) events.push(parsed);
    }
    return events;
  }
}

/** 解析单个事件块（不含结尾空行）。全是注释/空行时返回 null。 */
export function parseEventBlock(block: string): RawSseEvent | null {
  const dataLines: string[] = [];
  let event = "message";
  let id: string | undefined;
  let sawField = false;

  for (const line of block.split("\n")) {
    if (line.length === 0) continue;
    if (line.startsWith(":")) continue; // 注释/心跳
    const colon = line.indexOf(":");
    const field = colon === -1 ? line : line.slice(0, colon);
    let value = colon === -1 ? "" : line.slice(colon + 1);
    if (value.startsWith(" ")) value = value.slice(1);
    sawField = true;
    if (field === "data") dataLines.push(value);
    else if (field === "event") event = value || "message";
    else if (field === "id") id = value;
  }

  if (!sawField || dataLines.length === 0) return null;
  return { event, data: dataLines.join("\n"), id };
}

/**
 * 把原始事件解析为 protocol 的 StreamEvent。
 *
 * 无法识别的事件返回 null 而不是抛错：Gateway 未来可能新增事件类型，
 * 旧版任务窗格应该忽略而不是整条流崩掉。
 */
export function parseStreamEvent(raw: RawSseEvent): StreamEvent | null {
  if (raw.data === "[DONE]") return null;
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw.data);
  } catch {
    return null;
  }
  if (typeof parsed !== "object" || parsed === null) return null;
  const type = (parsed as { type?: unknown }).type;
  if (typeof type !== "string") return null;
  switch (type) {
    case "start":
    case "delta":
    case "tool-call":
    case "usage":
    case "error":
    case "done":
      return parsed as StreamEvent;
    default:
      return null;
  }
}
