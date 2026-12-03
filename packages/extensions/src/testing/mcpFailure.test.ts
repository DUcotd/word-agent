import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { McpRegistry } from "../mcp/registry.js";
import { StdioTransport } from "../mcp/transport.js";
import { McpClient } from "../mcp/client.js";

const SERVER = fileURLToPath(new URL("./fixtureServer.mjs", import.meta.url));

describe("真实子进程的失败路径", () => {
  it("connect 失败后 registry 不残留已启动的子进程", async () => {
    const registry = new McpRegistry();
    try {
      const result = await registry.addServer({
        id: "bad",
        command: process.execPath,
        args: [SERVER, "--fail-init"],
        allowedTools: ["echo"],
        canAccessDocument: false,
        timeoutMs: 5000,
      });
      expect(result.ok).toBe(false);
      expect(registry.listServers()).toEqual([]);
      expect(registry.getConnectError("bad")).toContain("init refused");
    } finally {
      await registry.closeAll();
    }
  });

  it("子进程被杀死后 request 被拒绝而不是挂起", async () => {
    const transport = new StdioTransport(process.execPath, ["-e", "process.exit(0)"], { closeTimeoutMs: 200 });
    try {
      // 进程立刻退出，请求应尽快 reject（而不是等到 5s 超时）。
      await expect(transport.request({ jsonrpc: "2.0", id: 1, method: "initialize" }, 5000)).rejects.toThrow();
    } finally {
      await transport.close();
    }
  });

  it("子进程提前退出时 callTool 返回 ok=false 而不是抛错", async () => {
    const transport = new StdioTransport(process.execPath, ["-e", "process.exit(0)"], { closeTimeoutMs: 200 });
    const client = new McpClient(
      { id: "dying", command: process.execPath, args: [], allowedTools: ["echo"], canAccessDocument: false, timeoutMs: 5000 },
      { transport },
    );
    try {
      const result = await client.callTool("echo", { x: 1 });
      expect(result.ok).toBe(false);
      expect(result.error).toBeTruthy();
    } finally {
      await client.close();
    }
  });
});
