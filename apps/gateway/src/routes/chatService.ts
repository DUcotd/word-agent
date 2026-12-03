/**
 * 上游增量 → protocol StreamEvent 的映射。
 *
 * 为什么单独抽出来：SSE 路由本身很难单测，而"上游返回什么 → 客户端看到什么"
 * 才是最容易出错的契约部分，抽成纯函数后可以逐分支断言。
 */

import type { StreamEvent } from "@word-agent/protocol";
import type { UpstreamChunk } from "../providers/openaiClient.ts";

/** 把单个上游增量映射成 0..1 个 StreamEvent；usage 需要累加，由调用方决定何时下发。 */
export function mapUpstreamChunk(chunk: UpstreamChunk, requestId: string): StreamEvent | null {
  switch (chunk.kind) {
    case "text":
      return chunk.text.length > 0 ? { type: "delta", requestId, text: chunk.text } : null;
    case "tool-call":
      return { type: "tool-call", requestId, call: chunk.call };
    case "usage":
      return {
        type: "usage",
        requestId,
        promptTokens: chunk.promptTokens,
        completionTokens: chunk.completionTokens,
      };
    case "finish":
      return { type: "done", requestId, finishReason: chunk.reason };
    default:
      return null;
  }
}

/** 把 StreamEvent 编码成 SSE 帧：同时给出 event 名与 data 行，便于 EventSource 与 fetch 两种消费方式。 */
export function encodeSseEvent(event: StreamEvent): string {
  return `event: ${event.type}\ndata: ${JSON.stringify(event)}\n\n`;
}

/** 错误事件的统一构造，保证 code/retryable 字段不会缺失。 */
export function errorEvent(requestId: string, code: string, message: string, retryable: boolean): StreamEvent {
  return { type: "error", requestId, code, message, retryable };
}
