/**
 * 测试用假传输层。
 *
 * 为什么不用 mock 掉 McpClient 的内部方法：那样测的是"mock 的调用次数"，
 * 而不是协议行为。这里实现同一套 McpTransport 接口，让 McpClient 走完整的
 * 请求构造 → 响应解析路径，只是把"子进程"换成了内存里的处理器。
 */
import type { JsonRpcNotification, JsonRpcRequest, JsonRpcResponse, McpTransport } from "../mcp/transport.js";

export type RequestHandler = (message: JsonRpcRequest) => Promise<JsonRpcResponse> | JsonRpcResponse;

export class FakeTransport implements McpTransport {
  readonly requests: JsonRpcRequest[] = [];
  readonly notifications: JsonRpcNotification[] = [];
  closed = false;
  private handler: RequestHandler;
  private messageHandler: ((message: unknown) => void) | undefined;

  constructor(handler: RequestHandler) {
    this.handler = handler;
  }

  setHandler(handler: RequestHandler): void {
    this.handler = handler;
  }

  async request(message: JsonRpcRequest, timeoutMs: number): Promise<JsonRpcResponse> {
    this.requests.push(message);
    if (this.closed) throw new Error("传输已关闭");
    const pending = Promise.resolve(this.handler(message));
    // 超时用竞速实现，和真实传输的语义一致（超时后 reject，不等待 handler）。
    let timer: NodeJS.Timeout | undefined;
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => {
        reject(Object.assign(new Error("MCP 请求超时: " + message.method + " (" + timeoutMs + "ms)"), { code: "McpTimeout" }));
      }, timeoutMs);
      if (typeof timer.unref === "function") timer.unref();
    });
    try {
      return await Promise.race([pending, timeout]);
    } finally {
      if (timer !== undefined) clearTimeout(timer);
    }
  }

  notify(message: JsonRpcNotification): void {
    this.notifications.push(message);
  }

  onMessage(handler: (message: unknown) => void): void {
    this.messageHandler = handler;
  }

  /** 测试里模拟服务端主动推送。 */
  emit(message: unknown): void {
    this.messageHandler?.(message);
  }

  async close(): Promise<void> {
    this.closed = true;
  }
}

/** 构造标准 initialize 响应。 */
export function initResponse(id: number | string, protocolVersion = "2024-11-05"): JsonRpcResponse {
  return {
    jsonrpc: "2.0",
    id,
    result: { protocolVersion, capabilities: { tools: {} }, serverInfo: { name: "fake", version: "1.0.0" } },
  };
}
