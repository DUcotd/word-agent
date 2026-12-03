/**
 * MCP 服务注册表。
 *
 * 核心职责只有一个：**把模型能看到的世界裁剪到权限允许的范围**。
 * 模型不会主动遵守"这个工具你不该用"，所以未授权的工具必须根本不出现在
 * listExposedTools 里——暴露了再拒绝，等于给了模型一次试探越权的机会。
 */
import { McpClient, type McpServerConfig, type McpToolDefinition, type McpToolResult } from "./client.js";
import { DocumentContentGuard } from "./documentGuard.js";

export interface McpExposedTool {
  serverId: string;
  name: string;
  description: string;
}

export interface McpRegistryOptions {
  /** 文档内容守卫。所有服务共用一份登记文本，但按各自 canAccessDocument 判定。 */
  guard?: DocumentContentGuard;
  /** 自定义客户端工厂（测试注入 fake 传输）。 */
  clientFactory?: (config: McpServerConfig, guard: DocumentContentGuard) => McpClient;
  /** 单个服务的连接失败是否中止整表注册。默认 false：一个服务挂掉不该拖垮其余服务。 */
  failFast?: boolean;
}

interface Registration {
  config: McpServerConfig;
  client: McpClient;
}

export class McpRegistry {
  private readonly guard: DocumentContentGuard;
  private readonly clientFactory: (config: McpServerConfig, guard: DocumentContentGuard) => McpClient;
  private readonly failFast: boolean;
  private readonly servers = new Map<string, Registration>();
  private readonly connectErrors = new Map<string, string>();

  constructor(opts: McpRegistryOptions = {}) {
    this.guard = opts.guard ?? new DocumentContentGuard();
    this.failFast = opts.failFast ?? false;
    this.clientFactory =
      opts.clientFactory ??
      ((config, guard) => new McpClient(config, { guard }));
  }

  /** 文档文本登记入口。addin 在打开/切换文档时调用。 */
  registerDocumentText(text: string): void {
    this.guard.registerDocumentText(text);
  }

  /**
   * 注册并连接一个 MCP 服务。
   *
   * 连接失败不抛（除非 failFast）：服务不可用是运行期常态（用户没装、
   * 端口占用、被杀软拦），把它变成启动异常会让整个插件打不开。
   * 失败原因记录在 connectErrors 里，供 UI 展示。
   */
  async addServer(config: McpServerConfig): Promise<{ ok: boolean; error?: string }> {
    if (this.servers.has(config.id)) {
      return { ok: false, error: "服务 id 重复: " + config.id };
    }
    const client = this.clientFactory(config, this.guard);
    try {
      await client.connect();
    } catch (error) {
      const message = (error as Error).message;
      this.connectErrors.set(config.id, message);
      // 握手失败也要关掉客户端：真实 stdio 传输下它是一个已经起来的子进程，
      // 不关就会在后台一直挂着（用户重试几次就会攒下一堆孤儿进程）。
      try {
        await client.close();
      } catch {
        // 关闭失败不影响错误返回。
      }
      if (this.failFast) throw error;
      return { ok: false, error: message };
    }
    this.servers.set(config.id, { config, client });
    this.connectErrors.delete(config.id);
    return { ok: true };
  }

  /** 已注册服务 id 列表（含连接失败的）。 */
  listServers(): string[] {
    return [...this.servers.keys()];
  }

  /** 连接失败原因（诊断用）。 */
  getConnectError(serverId: string): string | undefined {
    return this.connectErrors.get(serverId);
  }

  /**
   * 暴露给模型的工具列表。
   *
   * 过滤规则：服务已连接 + 工具在 allowedTools 白名单内。
   * allowedTools 为空数组时该服务一个工具都不暴露（默认拒绝）。
   * 单个服务 tools/list 失败不影响其他服务。
   */
  async listExposedTools(): Promise<McpExposedTool[]> {
    const out: McpExposedTool[] = [];
    for (const [serverId, registration] of this.servers) {
      if (registration.config.allowedTools.length === 0) continue;
      let tools: McpToolDefinition[];
      try {
        tools = await registration.client.listTools();
      } catch (error) {
        this.connectErrors.set(serverId, (error as Error).message);
        continue;
      }
      for (const tool of tools) {
        if (!registration.config.allowedTools.includes(tool.name)) continue;
        out.push({ serverId, name: tool.name, description: tool.description });
      }
    }
    return out;
  }

  /**
   * 调用工具。
   *
   * 与 listExposedTools 双重把关：即使调用方拿到了未暴露的工具名
   * （例如从旧缓存里读到的），这里仍然会拒绝。
   */
  async callTool(serverId: string, name: string, args: unknown): Promise<McpToolResult> {
    const registration = this.servers.get(serverId);
    if (registration === undefined) {
      return { ok: false, error: "未注册的 MCP 服务: " + serverId };
    }
    if (!registration.config.allowedTools.includes(name)) {
      return { ok: false, error: "工具 \"" + name + "\" 未授权给服务 " + serverId };
    }
    return registration.client.callTool(name, args);
  }

  /** 关闭全部服务。逆序关闭，便于日志按相反顺序对应启动顺序。 */
  async closeAll(): Promise<void> {
    const entries = [...this.servers.values()].reverse();
    this.servers.clear();
    for (const registration of entries) {
      try {
        await registration.client.close();
      } catch {
        // 关闭失败不应阻断其余服务关闭。
      }
    }
  }
}
