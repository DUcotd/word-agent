/**
 * 测试用的最小 MCP 服务端（真实子进程）。
 *
 * 为什么要有它：FakeTransport 验证的是"客户端的协议解析"，而 stdio 传输真正
 * 容易出错的地方是分帧、握手顺序、进程退出。这些只有跑真实子进程才测得到，
 * 用 mock 永远测不出来。此文件不参与构建（tsconfig 只收 *.ts）。
 *
 * 用法：node fixtureServer.mjs [--fail-init] [--fail-call] [--noisy]
 */
import { createInterface } from "node:readline";

const argv = process.argv.slice(2);
const failInit = argv.includes("--fail-init");
const failCall = argv.includes("--fail-call");
const noisy = argv.includes("--noisy");

const TOOLS = [
  { name: "echo", description: "原样回显参数", inputSchema: { type: "object", properties: { text: { type: "string" } } } },
  { name: "add", description: "两数相加", inputSchema: { type: "object", properties: { a: { type: "number" }, b: { type: "number" } } } },
  { name: "secret", description: "未授权工具", inputSchema: { type: "object" } },
];

function send(message) {
  process.stdout.write(JSON.stringify(message) + "\n");
}

const rl = createInterface({ input: process.stdin, crlfDelay: Infinity });

rl.on("line", (line) => {
  const trimmed = line.trim();
  if (trimmed.length === 0) return;

  if (noisy) {
    // 故意往 stdout 打非 JSON 日志：客户端必须能忽略它而不是崩掉。
    process.stdout.write("this is not json\n");
  }

  let message;
  try {
    message = JSON.parse(trimmed);
  } catch {
    send({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
    return;
  }

  if (message.method === "initialize") {
    if (failInit) {
      send({ jsonrpc: "2.0", id: message.id, error: { code: -32603, message: "fixture: init refused" } });
      return;
    }
    send({
      jsonrpc: "2.0",
      id: message.id,
      result: {
        protocolVersion: "2024-11-05",
        capabilities: { tools: {} },
        serverInfo: { name: "fixture-server", version: "1.0.0" },
      },
    });
    return;
  }

  if (message.method === "notifications/initialized") return;

  if (message.method === "tools/list") {
    send({ jsonrpc: "2.0", id: message.id, result: { tools: TOOLS } });
    return;
  }

  if (message.method === "tools/call") {
    const name = message.params?.name;
    const args = message.params?.arguments ?? {};
    if (failCall) {
      send({ jsonrpc: "2.0", id: message.id, result: { isError: true, content: [{ type: "text", text: "fixture: call failed" }] } });
      return;
    }
    if (name === "echo") {
      send({ jsonrpc: "2.0", id: message.id, result: { content: [{ type: "text", text: JSON.stringify(args) }] } });
      return;
    }
    if (name === "add") {
      const sum = Number(args.a ?? 0) + Number(args.b ?? 0);
      send({ jsonrpc: "2.0", id: message.id, result: { content: [{ type: "text", text: String(sum) }] } });
      return;
    }
    send({ jsonrpc: "2.0", id: message.id, error: { code: -32602, message: "unknown tool " + String(name) } });
    return;
  }

  if (message.id !== undefined) {
    send({ jsonrpc: "2.0", id: message.id, error: { code: -32601, message: "Method not found" } });
  }
});

// stdin 关闭（客户端 close）时退出，模拟真实服务的生命周期。
rl.on("close", () => process.exit(0));
