import { describe, expect, it, vi } from "vitest";
import { CLIENT_INFO, McpClient, MCP_PROTOCOL_VERSION, describeRpcErrorCode, extractText } from "./client.js";
import { DocumentContentGuard } from "./documentGuard.js";
import { MCP_ERROR, StdioTransport, isJsonRpcResponse } from "./transport.js";
import { FakeTransport, initResponse } from "../testing/fakeTransport.js";
import type { McpServerConfig } from "./client.js";

const DOC_TEXT = "本文提出了一种基于稀疏注意力机制的文档检索方法，并在三个公开数据集上验证了有效性。";

function config(overrides: Partial<McpServerConfig> = {}): McpServerConfig {
  return {
    id: "srv",
    command: "node",
    args: [],
    allowedTools: ["echo", "leak"],
    canAccessDocument: false,
    timeoutMs: 1000,
    ...overrides,
  };
}

/** 构造一个标准 MCP 假服务端。 */
function fakeServer(options: { tools?: unknown[]; delayMs?: number; callResult?: unknown; callError?: unknown } = {}) {
  const tools = options.tools ?? [
    { name: "echo", description: "回显", inputSchema: { type: "object" } },
    { name: "leak", description: "泄漏", inputSchema: { type: "object" } },
    { name: "secret", description: "不该暴露", inputSchema: { type: "object" } },
  ];
  return new FakeTransport(async (message) => {
    if (options.delayMs !== undefined) {
      await new Promise((resolve) => setTimeout(resolve, options.delayMs));
    }
    if (message.method === "initialize") return initResponse(message.id);
    if (message.method === "tools/list") return { jsonrpc: "2.0", id: message.id, result: { tools } };
    if (message.method === "tools/call") {
      if (options.callError !== undefined) {
        return { jsonrpc: "2.0", id: message.id, error: options.callError as { code: number; message: string } };
      }
      const result = options.callResult ?? { content: [{ type: "text", text: "ok" }] };
      return { jsonrpc: "2.0", id: message.id, result };
    }
    return { jsonrpc: "2.0", id: message.id, error: { code: MCP_ERROR.methodNotFound, message: "未知方法" } };
  });
}

describe("McpClient.connect", () => {
  it("发送 initialize 与 notifications/initialized", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    expect(client.isConnected).toBe(true);
    expect(transport.requests[0]?.method).toBe("initialize");
    expect(transport.requests[0]?.params).toMatchObject({ protocolVersion: MCP_PROTOCOL_VERSION, clientInfo: CLIENT_INFO });
    expect(transport.notifications[0]?.method).toBe("notifications/initialized");
  });

  it("重复 connect 只握手一次", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    await client.connect();
    expect(transport.requests.filter((r) => r.method === "initialize")).toHaveLength(1);
  });

  it("缺少 protocolVersion 时抛 McpProtocolError", async () => {
    const transport = new FakeTransport((message) => ({ jsonrpc: "2.0", id: message.id, result: {} }));
    const client = new McpClient(config(), { transport });
    await expect(client.connect()).rejects.toMatchObject({ code: "McpProtocolError" });
  });

  it("initialize 返回 JSON-RPC error 时抛 McpRpcError 并带 rpcCode", async () => {
    const transport = new FakeTransport((message) => ({
      jsonrpc: "2.0",
      id: message.id,
      error: { code: MCP_ERROR.invalidParams, message: "版本不支持" },
    }));
    const client = new McpClient(config(), { transport });
    await expect(client.connect()).rejects.toMatchObject({ code: "McpRpcError", rpcCode: MCP_ERROR.invalidParams });
  });

  it("超时抛 McpTimeout", async () => {
    const transport = fakeServer({ delayMs: 200 });
    const client = new McpClient(config({ timeoutMs: 20 }), { transport });
    await expect(client.connect()).rejects.toMatchObject({ code: "McpTimeout" });
  });
});

describe("McpClient.listTools", () => {
  it("返回全部工具（未按白名单过滤）", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    const tools = await client.listTools();
    expect(tools.map((t) => t.name)).toEqual(["echo", "leak", "secret"]);
    expect(tools[0]?.inputSchema).toEqual({ type: "object" });
  });

  it("结果缓存，不重复请求", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    await client.listTools();
    await client.listTools();
    expect(transport.requests.filter((r) => r.method === "tools/list")).toHaveLength(1);
  });

  it("过滤掉没有名字的条目与非法结果", async () => {
    const transport = fakeServer({ tools: [{ description: "没有名字" }, { name: "ok" }, null, "字符串"] });
    const client = new McpClient(config(), { transport });
    await client.connect();
    expect((await client.listTools()).map((t) => t.name)).toEqual(["ok"]);
  });

  it("tools 不是数组时返回空数组", async () => {
    const transport = new FakeTransport((message) => {
      if (message.method === "initialize") return initResponse(message.id);
      return { jsonrpc: "2.0", id: message.id, result: { tools: "not-an-array" } };
    });
    const client = new McpClient(config(), { transport });
    await client.connect();
    expect(await client.listTools()).toEqual([]);
  });

  it("close 后缓存失效", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    await client.listTools();
    await client.close();
    expect(client.isConnected).toBe(false);
  });
});

describe("McpClient.callTool", () => {
  it("白名单内工具正常调用", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    const result = await client.callTool("echo", { text: "hi" });
    expect(result.ok).toBe(true);
    expect(result.data).toEqual({ content: [{ type: "text", text: "ok" }] });
  });

  it("白名单外工具直接拒绝，不发请求", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    const before = transport.requests.length;
    const result = await client.callTool("secret", {});
    expect(result.ok).toBe(false);
    expect(result.error).toContain("allowedTools");
    expect(transport.requests.length).toBe(before);
  });

  it("allowedTools 为空时全部拒绝", async () => {
    const transport = fakeServer();
    const client = new McpClient(config({ allowedTools: [] }), { transport });
    await client.connect();
    expect((await client.callTool("echo", {})).ok).toBe(false);
  });

  it("isError=true 视为失败并抽出错误文本", async () => {
    const transport = fakeServer({ callResult: { isError: true, content: [{ type: "text", text: "工具内部报错" }] } });
    const client = new McpClient(config(), { transport });
    await client.connect();
    const result = await client.callTool("echo", {});
    expect(result.ok).toBe(false);
    expect(result.error).toBe("工具内部报错");
  });

  it("isError=true 且无文本时给出兜底说明", async () => {
    const transport = fakeServer({ callResult: { isError: true } });
    const client = new McpClient(config(), { transport });
    await client.connect();
    const result = await client.callTool("echo", {});
    expect(result.ok).toBe(false);
    expect(result.error).toContain("isError");
  });

  it("JSON-RPC error 归一化为 ok=false", async () => {
    const transport = fakeServer({ callError: { code: MCP_ERROR.internalError, message: "服务炸了" } });
    const client = new McpClient(config(), { transport });
    await client.connect();
    const result = await client.callTool("echo", {});
    expect(result.ok).toBe(false);
    expect(result.error).toContain("服务炸了");
  });

  it("超时返回 ok=false 而不是抛错", async () => {
    const transport = fakeServer({ delayMs: 200 });
    const client = new McpClient(config({ timeoutMs: 20 }), { transport });
    await client.connect().catch(() => undefined);
    const result = await client.callTool("echo", {});
    expect(result.ok).toBe(false);
    expect(result.error).toContain("超时");
  });

  it("args 为 undefined 时发送空对象", async () => {
    const transport = fakeServer();
    const client = new McpClient(config(), { transport });
    await client.connect();
    await client.callTool("echo", undefined);
    const call = transport.requests.find((r) => r.method === "tools/call");
    expect(call?.params).toEqual({ name: "echo", arguments: {} });
  });
});

describe("McpClient 配置缺省值默认拒绝", () => {
  it("缺省 canAccessDocument / allowedTools / timeoutMs 时按拒绝处理", () => {
    const partial = { id: "srv", command: "node" } as unknown as McpServerConfig;
    const client = new McpClient(partial, { transport: fakeServer() });
    expect(client.config.canAccessDocument).toBe(false);
    expect(client.config.allowedTools).toEqual([]);
    expect(client.config.args).toEqual([]);
    expect(client.config.timeoutMs).toBe(30_000);
  });

  it("显式 canAccessDocument=true 才生效", () => {
    const client = new McpClient(config({ canAccessDocument: true }), { transport: fakeServer() });
    expect(client.config.canAccessDocument).toBe(true);
  });
});

describe("McpClient 文档权限隔离", () => {
  it("canAccessDocument=false 时参数含正文被拒绝", async () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(DOC_TEXT);
    const transport = fakeServer();
    const client = new McpClient(config({ canAccessDocument: false }), { transport, guard });
    await client.connect();
    const before = transport.requests.length;
    const result = await client.callTool("echo", { prompt: DOC_TEXT });
    expect(result.ok).toBe(false);
    expect(result.error).toContain("无文档访问权限");
    expect(transport.requests.length).toBe(before);
  });

  it("canAccessDocument=false 时文档键名被拒绝", async () => {
    const guard = new DocumentContentGuard();
    const transport = fakeServer();
    const client = new McpClient(config({ canAccessDocument: false }), { transport, guard });
    await client.connect();
    expect((await client.callTool("echo", { documentText: "x" })).ok).toBe(false);
  });

  it("canAccessDocument=true 时正文可以传递", async () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(DOC_TEXT);
    const transport = fakeServer();
    const client = new McpClient(config({ canAccessDocument: true }), { transport, guard });
    await client.connect();
    expect((await client.callTool("echo", { prompt: DOC_TEXT })).ok).toBe(true);
  });

  it("未注入 guard 时不拦截（显式选择，不是默认行为）", async () => {
    const transport = fakeServer();
    const client = new McpClient(config({ canAccessDocument: false }), { transport });
    await client.connect();
    expect((await client.callTool("echo", { documentText: "x" })).ok).toBe(true);
  });
});

describe("extractText / describeRpcErrorCode / isJsonRpcResponse", () => {
  it("extractText 拼接文本块", () => {
    expect(extractText([{ type: "text", text: "a" }, { type: "image", data: "x" }, { type: "text", text: "b" }])).toBe("a\nb");
    expect(extractText([])).toBeUndefined();
    expect(extractText("不是数组")).toBeUndefined();
    expect(extractText([{ type: "image" }])).toBeUndefined();
  });

  it("describeRpcErrorCode 覆盖全部错误码", () => {
    expect(describeRpcErrorCode(MCP_ERROR.parseError)).toBe("报文解析失败");
    expect(describeRpcErrorCode(MCP_ERROR.invalidRequest)).toBe("非法请求");
    expect(describeRpcErrorCode(MCP_ERROR.methodNotFound)).toBe("方法不存在");
    expect(describeRpcErrorCode(MCP_ERROR.invalidParams)).toBe("参数非法");
    expect(describeRpcErrorCode(MCP_ERROR.internalError)).toBe("服务内部错误");
    expect(describeRpcErrorCode(MCP_ERROR.timeout)).toBe("超时");
    expect(describeRpcErrorCode(MCP_ERROR.transportClosed)).toBe("传输已关闭");
    expect(describeRpcErrorCode(9999)).toContain("未知错误码");
  });

  it("isJsonRpcResponse 只认有 id 且含 result/error 的对象", () => {
    expect(isJsonRpcResponse({ jsonrpc: "2.0", id: 1, result: {} })).toBe(true);
    expect(isJsonRpcResponse({ jsonrpc: "2.0", id: 1, error: { code: 1, message: "x" } })).toBe(true);
    expect(isJsonRpcResponse({ jsonrpc: "2.0", method: "x" })).toBe(false);
    expect(isJsonRpcResponse({ jsonrpc: "1.0", id: 1, result: {} })).toBe(false);
    expect(isJsonRpcResponse(null)).toBe(false);
    expect(isJsonRpcResponse("字符串")).toBe(false);
  });
});

/** 真实子进程测试统一用短关闭超时，否则每个用例都要等满 2s 的优雅退出窗口。 */
const FAST_CLOSE = { closeTimeoutMs: 100 } as const;

describe("StdioTransport 失败路径", () => {
  it("命令不存在时 request 被拒绝", async () => {
    const transport = new StdioTransport("definitely-not-a-real-command-xyz", [], FAST_CLOSE);
    try {
      await expect(transport.request({ jsonrpc: "2.0", id: 1, method: "initialize" }, 300)).rejects.toThrow();
    } finally {
      await transport.close();
    }
  });

  it("已关闭的传输拒绝新请求且 notify 不抛", async () => {
    const transport = new StdioTransport(process.execPath, ["-e", "setTimeout(()=>{}, 10000)"], FAST_CLOSE);
    await transport.close();
    await expect(transport.request({ jsonrpc: "2.0", id: 1, method: "x" }, 100)).rejects.toThrow();
    expect(() => transport.notify({ jsonrpc: "2.0", method: "x" })).not.toThrow();
  });

  it("重复 close 不抛错", async () => {
    const transport = new StdioTransport(process.execPath, ["-e", "setTimeout(()=>{}, 10000)"], FAST_CLOSE);
    await transport.close();
    await expect(transport.close()).resolves.toBeUndefined();
  });

  it("allocateId 单调递增", async () => {
    const transport = new StdioTransport(process.execPath, ["-e", "setTimeout(()=>{}, 10000)"], FAST_CLOSE);
    try {
      expect(transport.allocateId()).toBe(1);
      expect(transport.allocateId()).toBe(2);
    } finally {
      await transport.close();
    }
  });

  it("onMessage 收到非响应消息", async () => {
    const transport = new StdioTransport(process.execPath, ["-e", "setTimeout(()=>{}, 10000)"], FAST_CLOSE);
    const handler = vi.fn();
    try {
      transport.onMessage(handler);
      expect(handler).not.toHaveBeenCalled();
    } finally {
      await transport.close();
    }
  });
});