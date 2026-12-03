/**
 * MCP 客户端。
 *
 * 一个客户端对应一个 MCP 服务进程。权限（allowedTools / canAccessDocument）
 * 属于**服务**而不是属于客户端实例——所以配置在构造时固定下来，运行期不可改：
 * 允许运行期改权限的 API 迟早会被某段"临时放开一下"的代码调用。
 */
import { DocumentContentGuard } from "./documentGuard.js";
import { MCP_ERROR, StdioTransport, type McpTransport, type JsonRpcRequest } from "./transport.js";

export interface McpServerConfig {
  id: string;
  command: string;
  args: string[];
  /** 该服务允许的工具名白名单；空数组 = 全部拒绝。 */
  allowedTools: string[];
  /** 该服务是否允许接触文档内容。默认 false。 */
  canAccessDocument: boolean;
  timeoutMs: number;
}

export interface McpToolDefinition {
  name: string;
  description: string;
  inputSchema: unknown;
}

export interface McpToolResult {
  ok: boolean;
  data?: unknown;
  error?: string;
}

/** MCP 协议版本。写死而不协商：服务端不支持这个版本时应当明确报错。 */
export const MCP_PROTOCOL_VERSION = "2024-11-05";

export const CLIENT_INFO = { name: "word-agent", version: "0.1.0" } as const;

export interface McpClientOptions {
  /** 注入传输层。测试用 fake；生产用 StdioTransport。 */
  transport?: McpTransport;
  /** 注入文档内容守卫。canAccessDocument=false 时用于拦截参数。 */
  guard?: DocumentContentGuard;
  /** 子进程工作目录。 */
  cwd?: string;
}

/** 传输层需要能分配 id；fake 传输不实现时退化为客户端自增。 */
interface IdAllocator {
  allocateId?: () => number;
}

export class McpClient {
  readonly config: McpServerConfig;
  private readonly transport: McpTransport;
  private readonly guard: DocumentContentGuard | undefined;
  private nextId = 1;
  private connected = false;
  private cachedTools: McpToolDefinition[] | undefined;

  constructor(config: McpServerConfig, opts: McpClientOptions = {}) {
    // 缺省值必须落在"拒绝"一侧：配置对象来自 JSON 文件，字段写漏是常态，
    // 而漏写 canAccessDocument 绝不能等价于"允许读文档"。
    this.config = {
      ...config,
      args: [...(config.args ?? [])],
      allowedTools: [...(config.allowedTools ?? [])],
      canAccessDocument: config.canAccessDocument === true,
      timeoutMs: config.timeoutMs ?? 30_000,
    };
    this.guard = opts.guard;
    this.transport =
      opts.transport ??
      new StdioTransport(config.command, config.args, opts.cwd !== undefined ? { cwd: opts.cwd } : {});
  }

  private allocateId(): number {
    const allocator = this.transport as McpTransport & IdAllocator;
    if (typeof allocator.allocateId === "function") return allocator.allocateId();
    const id = this.nextId;
    this.nextId += 1;
    return id;
  }

  /** 发送请求并把 JSON-RPC error 归一化成 Error（带 code，便于上层区分超时/方法不存在）。 */
  private async rpc(method: string, params: unknown, timeoutMs: number): Promise<unknown> {
    const request: JsonRpcRequest = { jsonrpc: "2.0", id: this.allocateId(), method, ...(params !== undefined ? { params } : {}) };
    const response = await this.transport.request(request, timeoutMs);
    if (response.error !== undefined) {
      const error = new Error("MCP " + method + " 失败: " + response.error.message);
      error.name = "McpRpcError";
      (error as Error & { code?: string; rpcCode?: number }).code = "McpRpcError";
      (error as Error & { rpcCode?: number }).rpcCode = response.error.code;
      throw error;
    }
    return response.result;
  }

  /**
   * 建立连接：initialize → notifications/initialized。
   *
   * 校验返回的 protocolVersion：版本不匹配时后续 tools/list 的报文形状可能不同，
   * 静默接受会让错误在更深的地方以难以理解的形式爆出来。
   */
  async connect(): Promise<void> {
    if (this.connected) return;
    const result = (await this.rpc(
      "initialize",
      {
        protocolVersion: MCP_PROTOCOL_VERSION,
        capabilities: {},
        clientInfo: CLIENT_INFO,
      },
      this.config.timeoutMs,
    )) as { protocolVersion?: unknown } | undefined;

    const version = result?.protocolVersion;
    if (typeof version !== "string" || version.length === 0) {
      throw Object.assign(new Error("MCP initialize 响应缺少 protocolVersion"), { code: "McpProtocolError" });
    }
    this.transport.notify({ jsonrpc: "2.0", method: "notifications/initialized" });
    this.connected = true;
  }

  /** 列出服务端声明的全部工具（未按白名单过滤，过滤在 McpRegistry 做）。 */
  async listTools(): Promise<McpToolDefinition[]> {
    if (this.cachedTools !== undefined) return this.cachedTools;
    const result = (await this.rpc("tools/list", {}, this.config.timeoutMs)) as { tools?: unknown } | undefined;
    const raw = Array.isArray(result?.tools) ? (result?.tools as unknown[]) : [];
    const tools: McpToolDefinition[] = [];
    for (const item of raw) {
      if (typeof item !== "object" || item === null) continue;
      const obj = item as Record<string, unknown>;
      if (typeof obj.name !== "string" || obj.name.length === 0) continue;
      tools.push({
        name: obj.name,
        description: typeof obj.description === "string" ? obj.description : "",
        inputSchema: obj.inputSchema ?? {},
      });
    }
    this.cachedTools = tools;
    return tools;
  }

  /**
   * 调用工具。
   *
   * 三道闸门，全部失败关闭：
   * 1) 白名单：name 不在 allowedTools 里 → 直接拒绝，连子进程都不惊动；
   * 2) 文档内容：canAccessDocument=false 时，参数命中文档文本/文档键 → 拒绝；
   * 3) 协议层：isError=true 视为失败，但不抛异常（工具级失败是正常返回）。
   */
  async callTool(name: string, args: unknown): Promise<McpToolResult> {
    if (!this.config.allowedTools.includes(name)) {
      return { ok: false, error: "工具 \"" + name + "\" 不在服务 " + this.config.id + " 的 allowedTools 白名单中" };
    }

    if (!this.config.canAccessDocument && this.guard !== undefined) {
      const inspection = this.guard.inspect(args);
      if (inspection.leaked) {
        const paths = inspection.findings.map((f) => f.path + "(" + f.reason + ")").join(", ");
        return { ok: false, error: "服务 " + this.config.id + " 无文档访问权限，参数包含文档内容: " + paths };
      }
    }

    let result: unknown;
    try {
      result = await this.rpc("tools/call", { name, arguments: args ?? {} }, this.config.timeoutMs);
    } catch (error) {
      return { ok: false, error: (error as Error).message };
    }

    const payload = result as { content?: unknown; isError?: unknown } | undefined;
    if (payload?.isError === true) {
      return { ok: false, error: extractText(payload.content) ?? "MCP 工具返回 isError" };
    }
    return { ok: true, data: result };
  }

  async close(): Promise<void> {
    this.connected = false;
    this.cachedTools = undefined;
    await this.transport.close();
  }

  /** 连接状态（诊断用）。 */
  get isConnected(): boolean {
    return this.connected;
  }
}

/** 从 MCP content 数组里抽出纯文本。协议允许 content 是任意块，取文本块拼接。 */
export function extractText(content: unknown): string | undefined {
  if (!Array.isArray(content)) return undefined;
  const parts: string[] = [];
  for (const block of content) {
    if (typeof block === "object" && block !== null) {
      const obj = block as Record<string, unknown>;
      if (obj.type === "text" && typeof obj.text === "string") parts.push(obj.text);
    }
  }
  return parts.length === 0 ? undefined : parts.join("\n");
}

/** 供测试与诊断使用：把 JSON-RPC 错误码翻译成人类可读的说明。 */
export function describeRpcErrorCode(code: number): string {
  switch (code) {
    case MCP_ERROR.parseError:
      return "报文解析失败";
    case MCP_ERROR.invalidRequest:
      return "非法请求";
    case MCP_ERROR.methodNotFound:
      return "方法不存在";
    case MCP_ERROR.invalidParams:
      return "参数非法";
    case MCP_ERROR.internalError:
      return "服务内部错误";
    case MCP_ERROR.timeout:
      return "超时";
    case MCP_ERROR.transportClosed:
      return "传输已关闭";
    default:
      return "未知错误码 " + code;
  }
}
