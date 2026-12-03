/**
 * MCP stdio 传输。
 *
 * 为什么自己实现而不是用 @modelcontextprotocol/sdk：
 * 1) 该 SDK 的传输层与协议版本耦合，本项目只需要 JSON-RPC 2.0 的三条方法
 *    （initialize / tools/list / tools/call），引入整包会带来大量用不到的依赖；
 * 2) 权限隔离要求在传输层就能拦截参数（见 registry.ts），自己实现才能
 *    在序列化之前做检查，而不是等到 SDK 内部已经拼好报文再想办法。
 *
 * 报文格式：每行一条 JSON（NDJSON）。这是 MCP stdio 传输的官方分帧方式，
 * 不能用 Content-Length 头（那是 LSP 的做法）。
 */
import { spawn, type ChildProcessWithoutNullStreams } from "node:child_process";
import { createInterface, type Interface } from "node:readline";

/** 传输层接口。测试用 fake 实现同一接口即可替换真实子进程。 */
export interface McpTransport {
  /** 发送一条请求并等待同 id 的响应。超时或进程退出时 reject。 */
  request(message: JsonRpcRequest, timeoutMs: number): Promise<JsonRpcResponse>;
  /** 发送一条通知（无 id，不等待响应）。 */
  notify(message: JsonRpcNotification): void;
  /** 注册"服务端主动发来的消息"处理器（例如日志、进度通知）。 */
  onMessage(handler: (message: unknown) => void): void;
  close(): Promise<void>;
}

export interface JsonRpcRequest {
  jsonrpc: "2.0";
  id: number | string;
  method: string;
  params?: unknown;
}

export interface JsonRpcNotification {
  jsonrpc: "2.0";
  method: string;
  params?: unknown;
}

export interface JsonRpcError {
  code: number;
  message: string;
  data?: unknown;
}

export interface JsonRpcResponse {
  jsonrpc: "2.0";
  id: number | string | null;
  result?: unknown;
  error?: JsonRpcError;
}

/** 传输错误码。MCP 规范用 -32000 段表示传输/协议层错误。 */
export const MCP_ERROR = {
  parseError: -32700,
  invalidRequest: -32600,
  methodNotFound: -32601,
  invalidParams: -32602,
  internalError: -32603,
  timeout: -32001,
  transportClosed: -32002,
} as const;

/** 判断任意值是否是一条 JSON-RPC 响应（有 id 且有 result 或 error）。 */
export function isJsonRpcResponse(value: unknown): value is JsonRpcResponse {
  if (typeof value !== "object" || value === null) return false;
  const obj = value as Record<string, unknown>;
  if (obj.jsonrpc !== "2.0") return false;
  if (!("id" in obj)) return false;
  return "result" in obj || "error" in obj;
}

interface PendingCall {
  resolve: (response: JsonRpcResponse) => void;
  reject: (error: Error) => void;
  timer: NodeJS.Timeout;
}

/**
 * 基于子进程 stdio 的传输实现。
 *
 * stderr 一律收集而不丢弃：MCP 服务崩溃时，错误几乎总是先出现在 stderr 上，
 * 丢掉它就等于把"为什么连不上"变成不可诊断的谜。
 */
export interface StdioTransportOptions {
  cwd?: string;
  env?: NodeJS.ProcessEnv;
  /** 优雅关闭的等待上限。默认 2000ms；测试里调小以免每个用例都等满。 */
  closeTimeoutMs?: number;
}

export class StdioTransport implements McpTransport {
  private readonly child: ChildProcessWithoutNullStreams;
  private readonly reader: Interface;
  private readonly pending = new Map<string, PendingCall>();
  private messageHandler: ((message: unknown) => void) | undefined;
  private nextId = 1;
  private closed = false;
  private exitInfo: string | undefined;
  private readonly stderrChunks: string[] = [];

  private readonly closeTimeoutMs: number;

  constructor(command: string, args: readonly string[], opts: StdioTransportOptions = {}) {
    this.closeTimeoutMs = opts.closeTimeoutMs ?? 2000;
    this.child = spawn(command, [...args], {
      stdio: ["pipe", "pipe", "pipe"],
      windowsHide: true,
      ...(opts.cwd !== undefined ? { cwd: opts.cwd } : {}),
      ...(opts.env !== undefined ? { env: opts.env } : {}),
    });

    // 子进程崩溃后 stdin 管道会 EPIPE。没有 'error' 监听器时 Node 会把它当成
    // 未捕获异常直接终止宿主进程——一个第三方 MCP 服务挂掉不该让插件整个崩掉。
    this.child.stdin.on("error", () => {
      // 具体失败会通过 'exit' / request 的 reject 路径暴露，这里只负责吞掉。
    });

    this.reader = createInterface({ input: this.child.stdout, crlfDelay: Infinity });
    this.reader.on("line", (line) => this.handleLine(line));
    this.child.stderr.on("data", (chunk: Buffer) => {
      // 只保留最近 8KB，避免一个话痨服务把内存吃光。
      this.stderrChunks.push(chunk.toString("utf8"));
      const total = this.stderrChunks.join("");
      if (total.length > 8192) this.stderrChunks.splice(0, this.stderrChunks.length, total.slice(-8192));
    });
    this.child.on("exit", (code, signal) => {
      this.exitInfo = "进程退出 code=" + String(code) + " signal=" + String(signal);
      this.failAllPending(new Error(this.exitInfo));
    });
    this.child.on("error", (error) => {
      this.exitInfo = "进程启动失败: " + error.message;
      this.failAllPending(error);
    });
  }

  /** 收集到的 stderr（用于诊断）。 */
  get stderr(): string {
    return this.stderrChunks.join("");
  }

  private handleLine(line: string): void {
    const trimmed = line.trim();
    if (trimmed.length === 0) return;
    let parsed: unknown;
    try {
      parsed = JSON.parse(trimmed);
    } catch {
      // 非 JSON 输出（例如服务端误把日志打到 stdout）不应让整个会话崩掉。
      return;
    }
    if (isJsonRpcResponse(parsed)) {
      const key = String(parsed.id);
      const call = this.pending.get(key);
      if (call !== undefined) {
        this.pending.delete(key);
        clearTimeout(call.timer);
        call.resolve(parsed);
        return;
      }
    }
    this.messageHandler?.(parsed);
  }

  private failAllPending(error: Error): void {
    for (const [key, call] of this.pending) {
      this.pending.delete(key);
      clearTimeout(call.timer);
      call.reject(error);
    }
  }

  request(message: JsonRpcRequest, timeoutMs: number): Promise<JsonRpcResponse> {
    if (this.closed) {
      return Promise.reject(new Error(this.exitInfo ?? "传输已关闭"));
    }
    const key = String(message.id);
    return new Promise<JsonRpcResponse>((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(key);
        reject(Object.assign(new Error("MCP 请求超时: " + message.method + " (" + timeoutMs + "ms)"), { code: "McpTimeout" }));
      }, timeoutMs);
      // 允许 unref：宿主退出时不该被一个悬挂的 MCP 调用拖住。
      if (typeof timer.unref === "function") timer.unref();
      this.pending.set(key, { resolve, reject, timer });
      try {
        this.child.stdin.write(JSON.stringify(message) + "\n");
      } catch (error) {
        this.pending.delete(key);
        clearTimeout(timer);
        reject(error as Error);
      }
    });
  }

  notify(message: JsonRpcNotification): void {
    if (this.closed) return;
    try {
      this.child.stdin.write(JSON.stringify(message) + "\n");
    } catch {
      // 通知失败不抛错：通知本身没有返回值，抛错只会打断调用方的主流程。
    }
  }

  onMessage(handler: (message: unknown) => void): void {
    this.messageHandler = handler;
  }

  /** 分配请求 id。由传输层统一分配，避免客户端多处自增产生重复 id。 */
  allocateId(): number {
    const id = this.nextId;
    this.nextId += 1;
    return id;
  }

  async close(): Promise<void> {
    if (this.closed) return;
    this.closed = true;
    this.reader.close();
    this.failAllPending(new Error(this.exitInfo ?? "传输已关闭"));
    try {
      this.child.stdin.end();
    } catch {
      // 已关闭的 stdin 会抛，忽略即可。
    }
    await new Promise<void>((resolve) => {
      if (this.child.exitCode !== null || this.child.signalCode !== null) {
        resolve();
        return;
      }
      const timer = setTimeout(() => {
        // 优雅退出失败则强杀：残留子进程会占住端口/文件句柄。
        try {
          this.child.kill("SIGKILL");
        } catch {
          // 忽略
        }
        resolve();
      }, this.closeTimeoutMs);
      if (typeof timer.unref === "function") timer.unref();
      this.child.once("exit", () => {
        clearTimeout(timer);
        resolve();
      });
    });
  }
}
