#!/usr/bin/env node
/**
 * Phase 0 报告收集器。
 *
 * 为什么需要它：诊断页跑在 Word 的 WebView2 里，导出的 JSON 只能通过浏览器下载落到
 * Downloads 目录，既不可靠也不便于自动化。让诊断页把同一份报告 POST 到本机收集器，
 * 就能在无人值守的情况下拿到**真实**的 Word 探测结果，而不是靠人工复制粘贴。
 *
 * 只监听 127.0.0.1，只接受 JSON，只写文件，不做任何转发。
 *
 * 用法：node tools/phase0/collector.mjs [--port 5199] [--out docs/phase0]
 */
import { createServer } from "node:http";
import { mkdirSync, writeFileSync, existsSync } from "node:fs";
import { resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, "../..");

function arg(name, fallback) {
  const i = process.argv.indexOf("--" + name);
  return i >= 0 && process.argv[i + 1] ? process.argv[i + 1] : fallback;
}

const port = Number(arg("port", "5199"));
const outDir = resolve(repoRoot, arg("out", "docs/phase0"));
mkdirSync(outDir, { recursive: true });

const MAX_BODY = 32 * 1024 * 1024;

function cors(res) {
  // 任务窗格源是 https://localhost:3000，必须显式允许。
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "POST, GET, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");
}

const server = createServer((req, res) => {
  cors(res);

  if (req.method === "OPTIONS") {
    res.writeHead(204).end();
    return;
  }

  if (req.method === "GET" && req.url === "/health") {
    res.writeHead(200, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ ok: true, outDir }));
    return;
  }

  if (req.method === "GET" && req.url === "/status") {
    const jsonPath = resolve(outDir, "phase-0-report.json");
    const received = existsSync(jsonPath);
    res.writeHead(200, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ received, path: received ? jsonPath : null }));
    return;
  }

  if (req.method !== "POST") {
    res.writeHead(405).end();
    return;
  }

  const chunks = [];
  let size = 0;
  req.on("data", (c) => {
    size += c.length;
    if (size > MAX_BODY) {
      res.writeHead(413).end();
      req.destroy();
      return;
    }
    chunks.push(c);
  });

  req.on("end", () => {
    try {
      const body = Buffer.concat(chunks).toString("utf8");

      if (req.url === "/report") {
        const report = JSON.parse(body);
        const jsonPath = resolve(outDir, "phase-0-report.json");
        writeFileSync(jsonPath, JSON.stringify(report, null, 2), "utf8");

        const mdPath = resolve(outDir, "phase-0-report.md");
        if (typeof report.markdown === "string") {
          writeFileSync(mdPath, report.markdown, "utf8");
        }
        console.log("[collector] 收到报告，版本=" + (report?.environment?.officeVersion ?? "?") + " -> " + jsonPath);
        res.writeHead(200, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ ok: true, jsonPath, mdPath }));
        return;
      }

      if (req.url === "/log") {
        // 诊断页的运行日志，用于排查“报告为什么没发出来”。
        const line = typeof body === "string" ? body : JSON.stringify(body);
        writeFileSync(resolve(outDir, "addin-log.txt"), line, { encoding: "utf8", flag: "a" });
        res.writeHead(204).end();
        return;
      }

      res.writeHead(404).end();
    } catch (error) {
      console.error("[collector] 处理失败", error);
      res.writeHead(400, { "Content-Type": "application/json" });
      res.end(JSON.stringify({ ok: false, error: String(error) }));
    }
  });
});

server.listen(port, "127.0.0.1", () => {
  console.log("[collector] 监听 http://127.0.0.1:" + port);
  console.log("[collector] 报告输出目录：" + outDir);
  console.log("[collector] 等待诊断页 POST /report ...");
});
