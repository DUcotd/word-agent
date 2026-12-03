import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { McpClient } from "../mcp/client.js";
import { McpRegistry } from "../mcp/registry.js";
import { DocumentContentGuard } from "../mcp/documentGuard.js";
import { StdioTransport } from "../mcp/transport.js";

/** 真实子进程 MCP 服务端（见 testing/fixtureServer.mjs）。 */
const SERVER = fileURLToPath(new URL("./fixtureServer.mjs", import.meta.url));

const DOC_TEXT = "本文提出了一种基于稀疏注意力机制的文档检索方法，并在三个公开数据集上验证了有效性。";

function client(extraArgs: string[] = [], opts: { canAccessDocument?: boolean; allowedTools?: string[]; timeoutMs?: number; guard?: DocumentContentGuard } = {}) {
  const config = {
    id: "fixture",
    command: process.execPath,
    args: [SERVER, ...extraArgs],
    allowedTools: opts.allowedTools ?? ["echo", "add"],
    canAccessDocument: opts.canAccessDocument ?? false,
    timeoutMs: opts.timeoutMs ?? 5000,
  };
  const transport = new StdioTransport(config.command, config.args, { closeTimeoutMs: 300 });
  return new McpClient(config, { transport, ...(opts.guard !== undefined ? { guard: opts.guard } : {}) });
}

describe("McpClient 真实 stdio 子进程", () => {
  it("initialize + tools/list + tools/call 全链路", async () => {
    const c = client();
    try {
      await c.connect();
      expect(c.isConnected).toBe(true);
      const tools = await c.listTools();
      expect(tools.map((t) => t.name)).toEqual(["echo", "add", "secret"]);
      const result = await c.callTool("add", { a: 2, b: 3 });
      expect(result.ok).toBe(true);
      expect(JSON.stringify(result.data)).toContain("5");
    } finally {
      await c.close();
    }
  });

  it("工具返回 isError 时 ok=false 并带服务端文本", async () => {
    const c = client(["--fail-call"]);
    try {
      await c.connect();
      const result = await c.callTool("echo", { x: 1 });
      expect(result.ok).toBe(false);
      expect(result.error).toContain("fixture: call failed");
    } finally {
      await c.close();
    }
  });

  it("服务端 stdout 混入非 JSON 日志时仍能正常工作", async () => {
    const c = client(["--noisy"]);
    try {
      await c.connect();
      expect((await c.listTools()).length).toBe(3);
    } finally {
      await c.close();
    }
  });

  it("服务端拒绝 initialize 时 connect 抛错", async () => {
    const c = client(["--fail-init"]);
    try {
      await expect(c.connect()).rejects.toThrow("init refused");
    } finally {
      await c.close();
    }
  });

  it("超时被正确识别", async () => {
    const c = client([], { timeoutMs: 1 });
    try {
      await expect(c.connect()).rejects.toMatchObject({ code: "McpTimeout" });
    } finally {
      await c.close();
    }
  });

  it("close 后子进程退出，再调用被拒绝", async () => {
    const c = client();
    await c.connect();
    await c.close();
    expect(c.isConnected).toBe(false);
    const result = await c.callTool("echo", { x: 1 });
    expect(result.ok).toBe(false);
  });

  it("真实进程下 canAccessDocument=false 仍然拦截正文", async () => {
    const guard = new DocumentContentGuard();
    guard.registerDocumentText(DOC_TEXT);
    const c = client([], { canAccessDocument: false, guard });
    try {
      await c.connect();
      const blocked = await c.callTool("echo", { text: DOC_TEXT });
      expect(blocked.ok).toBe(false);
      const allowed = await c.callTool("echo", { text: "hello" });
      expect(allowed.ok).toBe(true);
    } finally {
      await c.close();
    }
  });
});

describe("McpRegistry 真实 stdio 子进程", () => {
  it("端到端：注册 → 暴露白名单工具 → 调用", async () => {
    const registry = new McpRegistry();
    try {
      const added = await registry.addServer({
        id: "fixture",
        command: process.execPath,
        args: [SERVER],
        allowedTools: ["add"],
        canAccessDocument: false,
        timeoutMs: 5000,
      });
      expect(added.ok).toBe(true);
      expect(await registry.listExposedTools()).toEqual([
        { serverId: "fixture", name: "add", description: "两数相加" },
      ]);
      expect((await registry.callTool("fixture", "add", { a: 1, b: 2 })).ok).toBe(true);
      const denied = await registry.callTool("fixture", "secret", {});
      expect(denied.ok).toBe(false);
    } finally {
      await registry.closeAll();
    }
  });

  it("真实进程下 allowedTools 为空则不暴露任何工具", async () => {
    const registry = new McpRegistry();
    try {
      await registry.addServer({
        id: "fixture",
        command: process.execPath,
        args: [SERVER],
        allowedTools: [],
        canAccessDocument: false,
        timeoutMs: 5000,
      });
      expect(await registry.listExposedTools()).toEqual([]);
    } finally {
      await registry.closeAll();
    }
  });
});
