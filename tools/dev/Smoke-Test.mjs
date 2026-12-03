#!/usr/bin/env node
/**
 * 端到端冒烟测试。
 *
 * 为什么需要它：单元测试证明"每个零件对"，但证明不了"整条线通"。
 * 这条线依次经过：加���项请求 → Gateway 鉴权 → Provider 配置 → 上游 SSE →
 * 工具调用解析 → 重新组装工具调用。任何一环断裂，单元测试都不会红。
 *
 * 用法：
 *   node tools/dev/Smoke-Test.mjs [--gateway http://127.0.0.1:5178] [--token-file <path>]
 *
 * 退出码：0 = 全部通过；1 = 有失败。
 */

import { readFileSync, existsSync } from "node:fs";
import { join } from "node:path";

const args = process.argv.slice(2);
const readArg = (name, fallback) => {
  const i = args.indexOf(name);
  return i >= 0 && args[i + 1] ? args[i + 1] : fallback;
};

const gateway = readArg("--gateway", "http://127.0.0.1:5178").replace(/\/+$/, "");
const tokenFile = readArg("--token-file", join(process.env.LOCALAPPDATA ?? "", "WordAgent", "gateway.token"));

if (!existsSync(tokenFile)) {
  console.error(`找不到 token 文件：${tokenFile}`);
  console.error("先启动 Gateway（tools/dev/Start-Dev.ps1），它会生成 gateway.token。");
  process.exit(1);
}
const token = readFileSync(tokenFile, "utf8").trim();
const auth = { "x-wai-token": token, origin: "https://localhost:3000" };

let failures = 0;
const check = (name, ok, detail = "") => {
  console.log(`${ok ? "  ✓" : "  ✗"} ${name}${detail ? `  ${detail}` : ""}`);
  if (!ok) failures += 1;
};

// ---------------------------------------------------------------- 1. 健康检查
console.log("[1] Gateway 健康检查");
const healthRes = await fetch(`${gateway}/health`);
const health = await healthRes.json();
check("HTTP 200", healthRes.status === 200);
check("ok=true", health.ok === true, `version=${health.version}`);
check("至少注册了一个模型", health.providers > 0, `providers=${health.providers}`);
if (health.providers === 0) {
  console.log("\n没有可用模型，后续检查跳过。到设置里配置 Base URL 与 API Key。");
  process.exit(failures === 0 ? 0 : 1);
}

// ---------------------------------------------------------------- 2. 鉴权
console.log("\n[2] 鉴权");
const noAuth = await fetch(`${gateway}/v1/providers`, { headers: { origin: "https://localhost:3000" } });
check("缺少 token 时返回 401", noAuth.status === 401, `实际 ${noAuth.status}`);
const badOrigin = await fetch(`${gateway}/v1/providers`, { headers: { ...auth, origin: "https://evil.example" } });
check("非白名单 Origin 被拒绝", badOrigin.status === 403, `实际 ${badOrigin.status}`);

// ---------------------------------------------------------------- 3. 工具调用
const providersRes = await fetch(`${gateway}/v1/providers`, { headers: auth });
const { providers } = await providersRes.json();
const provider = providers[0];
console.log(`\n[3] 完整对话 + 工具调用（provider=${provider.id} model=${provider.model}）`);

const started = Date.now();
const chatRes = await fetch(`${gateway}/v1/chat`, {
  method: "POST",
  headers: { ...auth, "content-type": "application/json" },
  body: JSON.stringify({
    requestId: `smoke-${Date.now()}`,
    providerId: provider.id,
    model: provider.model,
    messages: [
      { role: "user", content: "用 search_text 工具在文档里找「研究方法」。只调用工具，不要解释。" },
    ],
    tools: [
      {
        name: "search_text",
        description: "全文检索",
        parameters: {
          type: "object",
          properties: { query: { type: "string" } },
          required: ["query"],
        },
      },
    ],
    temperature: 0,
    maxTokens: 200,
    stream: true,
    vendorConsent: true,
  }),
});
check("HTTP 200", chatRes.status === 200, `实际 ${chatRes.status}`);

const raw = await chatRes.text();
const events = raw
  .split("\n\n")
  .map((block) => block.split("\n").find((line) => line.startsWith("data:")))
  .filter(Boolean)
  .map((line) => {
    try {
      return JSON.parse(line.slice(5).trim());
    } catch {
      return null;
    }
  })
  .filter(Boolean);

const toolCall = events.find((event) => event.type === "tool-call");
const done = events.find((event) => event.type === "done");

check("收到 tool-call 事件", Boolean(toolCall));
check("工具名是 search_text", toolCall?.call?.name === "search_text", toolCall?.call?.name ?? "");
check(
  "参数是可解析的 JSON",
  (() => {
    try {
      JSON.parse(toolCall?.call?.arguments ?? "");
      return true;
    } catch {
      return false;
    }
  })(),
  toolCall?.call?.arguments ?? "",
);
check("finishReason=tool_calls", done?.finishReason === "tool_calls", done?.finishReason ?? "");
console.log(`  耗时 ${Date.now() - started}ms`);

// ---------------------------------------------------------------- 4. 错误归一化
console.log("\n[4] 错误归一化");
const badProvider = await fetch(`${gateway}/v1/chat`, {
  method: "POST",
  headers: { ...auth, "content-type": "application/json" },
  body: JSON.stringify({
    requestId: `smoke-bad-${Date.now()}`,
    providerId: "does-not-exist",
    model: "x",
    messages: [{ role: "user", content: "hi" }],
    stream: true,
  }),
});
const badBody = await badProvider.json().catch(() => ({}));
check("不存在的 provider 返回明确错误码", badBody?.error?.code === "ProviderNotFound", JSON.stringify(badBody).slice(0, 120));

console.log(failures === 0 ? "\n全部通过。" : `\n${failures} 项失败。`);
process.exit(failures === 0 ? 0 : 1);
