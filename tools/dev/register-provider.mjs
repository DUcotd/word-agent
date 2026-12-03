#!/usr/bin/env node
/**
 * 注册 Provider 到本地 Gateway。
 *
 * 为什么用脚本而不是 curl：需要同时提交 baseUrl / model / apiKey，
 * 且要读 token 文件、处理错误——一次性的 PowerShell 命令容易在引号与编码上出错。
 */
import { readFileSync, existsSync } from "node:fs";
import { join } from "node:path";
import { homedir } from "node:os";

function readToken() {
  const candidates = [
    process.env.LOCALAPPDATA && join(process.env.LOCALAPPDATA, "WordAgent", "gateway.token"),
    process.env.TEMP && join(process.env.TEMP, "WordAgent", "gateway.token"),
    join(homedir(), ".word-agent", "gateway.token"),
  ].filter(Boolean);
  for (const path of candidates) {
    if (existsSync(path)) return readFileSync(path, "utf8").trim();
  }
  throw new Error("找不到 gateway.token，请先启动 Gateway 一次");
}

const token = readToken();
const baseUrl = process.env.WAI_BASE_URL ?? "https://cf.sheapi.cc/v1";
const apiKey = process.env.WAI_API_KEY ?? "";
const model = process.env.WAI_MODEL ?? "deepseek-v4-pro";
const id = process.env.WAI_PROVIDER_ID ?? "sheapi";

const body = {
  id,
  label: "SheAPI " + model,
  baseUrl,
  model,
  apiKey,
  isLocal: false,
  enabled: true,
  headers: {},
};

const res = await fetch("http://127.0.0.1:5178/v1/providers", {
  method: "POST",
  headers: { "X-WAI-Token": token, "Content-Type": "application/json", Origin: "https://localhost:3000" },
  body: JSON.stringify(body),
  signal: AbortSignal.timeout(30000),
});

const text = await res.text();
console.log("register http=" + res.status);
if (!res.ok) {
  console.log(text.slice(0, 600));
  process.exit(1);
}
const json = JSON.parse(text);
console.log("id=" + json.provider.id + " model=" + json.provider.model + " hasSecret=" + json.provider.hasSecret);

// 立即探测能力：这一步会真的打一次上游，把"声明"变成"实测"。
const probe = await fetch("http://127.0.0.1:5178/v1/providers/" + id + "/probe", {
  method: "POST",
  headers: { "X-WAI-Token": token, "Content-Type": "application/json", Origin: "https://localhost:3000" },
  body: "{}",
  signal: AbortSignal.timeout(180000),
});
const probeText = await probe.text();
console.log("probe http=" + probe.status);
try {
  const pj = JSON.parse(probeText);
  const cap = pj.capability ?? {};
  console.log("capability: streaming=" + cap.streaming + " functionCalling=" + cap.functionCalling +
    " parallelToolCalls=" + cap.parallelToolCalls + " source=" + cap.source);
  if (Array.isArray(pj.probes)) {
    for (const p of pj.probes) console.log("  [" + p.status + "] " + p.id + " — " + (p.detail ?? ""));
  }
} catch {
  console.log(probeText.slice(0, 600));
}
