#!/usr/bin/env node
/**
 * 探测上游是否支持 Function Calling。
 *
 * 为什么用 Node 而不是 PowerShell：PowerShell 5.1 的 ConvertTo-Json + 文件写入
 * 会把中文字符串按 GBK 落盘，生成非法 JSON（引号被吞），导致上游返回
 * "invalid JSON request body"。Node 的 UTF-8 是确定的。
 */
const BASE = process.env.WAI_BASE_URL ?? "https://cf.sheapi.cc/v1";
const KEY = process.env.WAI_API_KEY ?? "";
const MODEL = process.argv[2] ?? "deepseek-v4-pro";

const body = {
  model: MODEL,
  messages: [{ role: "user", content: "北京今天天气怎么样？请调用工具查询。" }],
  tools: [
    {
      type: "function",
      function: {
        name: "get_weather",
        description: "查询指定城市的当前天气",
        parameters: {
          type: "object",
          properties: { city: { type: "string", description: "城市名" } },
          required: ["city"],
        },
      },
    },
  ],
  tool_choice: "auto",
  stream: false,
};

const res = await fetch(BASE + "/chat/completions", {
  method: "POST",
  headers: { Authorization: "Bearer " + KEY, "Content-Type": "application/json" },
  body: JSON.stringify(body),
  signal: AbortSignal.timeout(120000),
});

const text = await res.text();
console.log("model=" + MODEL + " http=" + res.status);
let json;
try {
  json = JSON.parse(text);
} catch {
  console.log("非 JSON 响应：" + text.slice(0, 400));
  process.exit(1);
}
if (json.error) {
  console.log("ERROR: " + json.error.message);
  process.exit(1);
}
const choice = json.choices?.[0];
const msg = choice?.message ?? {};
console.log("finish_reason=" + choice?.finish_reason);
console.log("content=" + (msg.content ?? "").slice(0, 200));
if (msg.tool_calls?.length) {
  console.log("TOOL_CALLS=" + msg.tool_calls.length);
  for (const call of msg.tool_calls) console.log("  name=" + call.function?.name + " args=" + call.function?.arguments);
} else {
  console.log("TOOL_CALLS=none");
}
