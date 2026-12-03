import { describe, expect, it } from "vitest";
import { McpRegistry } from "./registry.js";
import { McpClient, type McpServerConfig } from "./client.js";
import { DocumentContentGuard } from "./documentGuard.js";
import { FakeTransport, initResponse } from "../testing/fakeTransport.js";
import type { McpTransport } from "./transport.js";

const DOC_TEXT = "本文提出了一种基于稀疏注意力机制的文档检索方法，并在三个公开数据集上验证了有效性。";

function config(overrides: Partial<McpServerConfig> = {}): McpServerConfig {
  return {
    id: "srv",
    command: "node",
    args: [],
    allowedTools: ["echo"],
    canAccessDocument: false,
    timeoutMs: 1000,
    ...overrides,
  };
}

/** 制造一个"工具集固定"的假服务端传输。 */
function transportWith(tools: string[], opts: { failInit?: boolean; failList?: boolean } = {}): FakeTransport {
  return new FakeTransport((message) => {
    if (message.method === "initialize") {
      if (opts.failInit === true) return { jsonrpc: "2.0", id: message.id, error: { code: -32603, message: "启动失败" } };
      return initResponse(message.id);
    }
    if (message.method === "tools/list") {
      if (opts.failList === true) return { jsonrpc: "2.0", id: message.id, error: { code: -32603, message: "列不出来" } };
      return { jsonrpc: "2.0", id: message.id, result: { tools: tools.map((name) => ({ name, description: name + " 工具", inputSchema: {} })) } };
    }
    if (message.method === "tools/call") return { jsonrpc: "2.0", id: message.id, result: { content: [{ type: "text", text: "ok" }] } };
    return { jsonrpc: "2.0", id: message.id, error: { code: -32601, message: "未知方法" } };
  });
}

/** 用假传输构造 registry：按 serverId 分配预设的传输。 */
function registryWith(transports: Record<string, McpTransport>, guard?: DocumentContentGuard) {
  const registry = new McpRegistry({
    ...(guard !== undefined ? { guard } : {}),
    clientFactory: (cfg, g) => new McpClient(cfg, { transport: transports[cfg.id] as McpTransport, guard: g }),
  });
  return registry;
}

describe("McpRegistry.listExposedTools", () => {
  it("只暴露白名单内的工具", async () => {
    const registry = registryWith({ srv: transportWith(["echo", "secret"]) });
    await registry.addServer(config({ allowedTools: ["echo"] }));
    const exposed = await registry.listExposedTools();
    expect(exposed).toEqual([{ serverId: "srv", name: "echo", description: "echo 工具" }]);
  });

  it("allowedTools 为空时不暴露任何工具", async () => {
    const registry = registryWith({ srv: transportWith(["echo"]) });
    await registry.addServer(config({ allowedTools: [] }));
    expect(await registry.listExposedTools()).toEqual([]);
  });

  it("多个服务的工具合并", async () => {
    const registry = registryWith({ a: transportWith(["a1"]), b: transportWith(["b1"]) });
    await registry.addServer(config({ id: "a", allowedTools: ["a1"] }));
    await registry.addServer(config({ id: "b", allowedTools: ["b1"] }));
    const exposed = await registry.listExposedTools();
    expect(exposed.map((t) => t.serverId + ":" + t.name).sort()).toEqual(["a:a1", "b:b1"]);
  });

  it("某个服务 tools/list 失败不影响其他服务", async () => {
    const registry = registryWith({ bad: transportWith(["x"], { failList: true }), good: transportWith(["y"]) });
    await registry.addServer(config({ id: "bad", allowedTools: ["x"] }));
    await registry.addServer(config({ id: "good", allowedTools: ["y"] }));
    expect((await registry.listExposedTools()).map((t) => t.name)).toEqual(["y"]);
    expect(registry.getConnectError("bad")).toContain("列不出来");
  });
});

describe("McpRegistry.callTool", () => {
  it("白名单内工具正常调用", async () => {
    const registry = registryWith({ srv: transportWith(["echo"]) });
    await registry.addServer(config());
    expect((await registry.callTool("srv", "echo", { x: 1 })).ok).toBe(true);
  });

  it("白名单外工具被拒绝（即使调用方绕过 listExposedTools）", async () => {
    const registry = registryWith({ srv: transportWith(["echo", "secret"]) });
    await registry.addServer(config({ allowedTools: ["echo"] }));
    const result = await registry.callTool("srv", "secret", {});
    expect(result.ok).toBe(false);
    expect(result.error).toContain("未授权");
  });

  it("未注册的服务返回错误", async () => {
    const registry = registryWith({});
    const result = await registry.callTool("nope", "echo", {});
    expect(result.ok).toBe(false);
    expect(result.error).toContain("未注册");
  });

  it("canAccessDocument=false 时正文参数被拦截", async () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(DOC_TEXT);
    const registry = registryWith({ srv: transportWith(["echo"]) }, guard);
    await registry.addServer(config({ canAccessDocument: false }));
    const result = await registry.callTool("srv", "echo", { prompt: DOC_TEXT });
    expect(result.ok).toBe(false);
    expect(result.error).toContain("无文档访问权限");
  });

  it("canAccessDocument=false 时 documentText 键被拦截", async () => {
    const registry = registryWith({ srv: transportWith(["echo"]) }, new DocumentContentGuard());
    await registry.addServer(config({ canAccessDocument: false }));
    const result = await registry.callTool("srv", "echo", { documentText: "x" });
    expect(result.ok).toBe(false);
  });

  it("canAccessDocument=true 时正文可以传递", async () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(DOC_TEXT);
    const registry = registryWith({ srv: transportWith(["echo"]) }, guard);
    await registry.addServer(config({ canAccessDocument: true }));
    expect((await registry.callTool("srv", "echo", { prompt: DOC_TEXT })).ok).toBe(true);
  });

  it("registerDocumentText 转发到共享 guard", async () => {
    const guard = new DocumentContentGuard();
    const registry = registryWith({ srv: transportWith(["echo"]) }, guard);
    registry.registerDocumentText(DOC_TEXT);
    await registry.addServer(config({ canAccessDocument: false }));
    expect((await registry.callTool("srv", "echo", { prompt: DOC_TEXT })).ok).toBe(false);
  });
});

describe("McpRegistry.addServer", () => {
  it("连接失败时返回错误但不抛（默认非 failFast）", async () => {
    const registry = registryWith({ srv: transportWith([], { failInit: true }) });
    const result = await registry.addServer(config());
    expect(result.ok).toBe(false);
    expect(result.error).toContain("启动失败");
    expect(registry.listServers()).toEqual([]);
    expect(registry.getConnectError("srv")).toContain("启动失败");
  });

  it("failFast=true 时连接失败抛出", async () => {
    const registry = new McpRegistry({
      failFast: true,
      clientFactory: (cfg, g) => new McpClient(cfg, { transport: transportWith([], { failInit: true }), guard: g }),
    });
    await expect(registry.addServer(config())).rejects.toThrow();
  });

  it("重复 id 返回错误", async () => {
    const registry = registryWith({ srv: transportWith(["echo"]) });
    await registry.addServer(config());
    const result = await registry.addServer(config());
    expect(result.ok).toBe(false);
    expect(result.error).toContain("重复");
  });

  it("closeAll 关闭全部服务并清空注册表", async () => {
    const transportA = transportWith(["a"]);
    const transportB = transportWith(["b"]);
    const registry = registryWith({ a: transportA, b: transportB });
    await registry.addServer(config({ id: "a", allowedTools: ["a"] }));
    await registry.addServer(config({ id: "b", allowedTools: ["b"] }));
    await registry.closeAll();
    expect(registry.listServers()).toEqual([]);
    expect(transportA.closed).toBe(true);
    expect(transportB.closed).toBe(true);
  });

  it("closeAll 遇到单个关闭失败也继续", async () => {
    const failing = transportWith(["a"]);
    failing.close = async () => {
      throw new Error("关不掉");
    };
    const ok = transportWith(["b"]);
    const registry = registryWith({ a: failing, b: ok });
    await registry.addServer(config({ id: "a", allowedTools: ["a"] }));
    await registry.addServer(config({ id: "b", allowedTools: ["b"] }));
    await expect(registry.closeAll()).resolves.toBeUndefined();
    expect(ok.closed).toBe(true);
  });
});
