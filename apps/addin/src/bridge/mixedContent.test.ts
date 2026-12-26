import { describe, expect, it, vi } from "vitest";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { createServer as createHttpServer, type Server as HttpServer } from "node:http";
import { request as httpsRequest, type Server as HttpsServer } from "node:https";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { resolveBaseUrl } from "./http.js";
import { DEFAULT_BRIDGE_URL } from "../state/settings.js";

/**
 * https 页面不能直连 http 本地服务。
 *
 * 实测症状：Gateway 明明在 5178 监听、/health 返回 ok:true，
 * 侧栏却显示「连不上本地 Gateway」。
 *
 * 原因：任务窗格跑在 https://localhost:3000，而默认地址是 http://127.0.0.1:5178。
 * 浏览器把这种请求判为混合内容并**直接拦截**——请求根本没发出去。
 *
 * 用户看到的错误完全指向错误的方向：他会去检查服务有没有启动，
 * 而服务一直好好的。
 *
 * 开发期由 Vite 代理这三个前缀；打包后（https://localhost:<AddinPort>）由
 * installer/package/serve-addin.mjs 提供同名前缀的反向代理。两处映射与
 * bridge/http.ts 必须一致，且打包后的服务必须真的能转发这三个前缀——
 * 只做静态文件时页面能打开，但所有本地服务都是 404/混合内容拦截。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");
const repoRoot = resolve(srcRoot, "../../..");
const packagedServerPath = resolve(repoRoot, "installer/package/serve-addin.mjs");
const packagedFixtureDir = resolve(repoRoot, "installer/package/test-fixtures");

describe("本地服务地址改写", () => {
  it("端口映射表与 vite 代理、打包后的 serve-addin.mjs 一一对应", () => {
    /*
     * 改了一处忘了另一处，就会出现「改写到 /__gw 但代理没配」——
     * 请求 404，症状和原来的混合内容一样难查。
     */
    const http = readFileSync(resolve(srcRoot, "bridge/http.ts"), "utf8");
    const vite = readFileSync(resolve(srcRoot, "../vite.config.ts"), "utf8");
    const packaged = readFileSync(packagedServerPath, "utf8");
    const ports = [...http.matchAll(/"([0-9]+)":\s*"\/(__\w+)"/g)].map((m) => ({ port: m[1]!, prefix: m[2]! }));
    expect(ports.length).toBeGreaterThan(0);
    for (const entry of ports) {
      // vite 里写成 "/__gw"（带前导斜杠），映射表里是不带斜杠的前缀。
      expect(vite, `vite 缺少 ${entry.prefix} 的代理配置`).toContain(`"/${entry.prefix}"`);
      // 打包后的服务必须声明同名代理前缀，而不是只做静态文件。
      expect(packaged, `serve-addin.mjs 缺少 ${entry.prefix} 的代理路由`).toContain(`prefix: "/${entry.prefix}"`);
    }
    expect(packaged, "serve-addin.mjs 必须使用 node:http 向上游发起代理请求").toContain('from "node:http"');
    expect(packaged, "serve-addin.mjs 的 /__bridge 必须从状态目录的 bridge.port 解析端口").toContain("bridge.port");
  });

  it("http 页面（浏览器内调试）不改写", () => {
    // 没有 window 时按原样返回，避免把能用的直连地址换成不存在的代理路径。
    expect(resolveBaseUrl("http://127.0.0.1:5178")).toBe("http://127.0.0.1:5178");
  });

  it("末尾斜杠会被去掉", () => {
    expect(resolveBaseUrl("http://127.0.0.1:5178///")).toBe("http://127.0.0.1:5178");
  });

  it("routes both the current and saved development bridge defaults to Vite", () => {
    vi.stubGlobal("window", { location: new URL("https://localhost:3000/index.html") });
    try {
      expect(resolveBaseUrl(DEFAULT_BRIDGE_URL)).toBe("/__bridge");
      expect(resolveBaseUrl("http://127.0.0.1:5179")).toBe("/__bridge");
      expect(resolveBaseUrl("http://127.0.0.1:54321")).toBe("http://127.0.0.1:54321");
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it("打包环境（https://localhost:<AddinPort>）：固定端口按服务映射，Bridge 随机端口也走 /__bridge", () => {
    vi.stubGlobal("window", { location: new URL("https://localhost:3443/index.html") });
    try {
      expect(resolveBaseUrl("http://127.0.0.1:5178")).toBe("/__gw");
      expect(resolveBaseUrl("http://127.0.0.1:5178/")).toBe("/__gw");
      expect(resolveBaseUrl("http://localhost:5180")).toBe("/__pdf");
      expect(resolveBaseUrl("http://127.0.0.1:5181")).toBe("/__bridge");
      // Bridge 打包后监听随机端口并写入 bridge.port；用户按提示填的就是这个随机端口。
      expect(resolveBaseUrl("http://127.0.0.1:54321")).toBe("/__bridge");
      expect(resolveBaseUrl("http://localhost:54321")).toBe("/__bridge");
      expect(resolveBaseUrl("http://127.0.0.1:5179")).toBe("/__bridge");
      // 非回环地址仍是用户自配的远程服务，不改写。
      expect(resolveBaseUrl("http://192.168.1.20:5181")).toBe("http://192.168.1.20:5181");
      expect(resolveBaseUrl("https://remote.example.com:8443")).toBe("https://remote.example.com:8443");
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it("打包环境运行在 127.0.0.1 或自定义 AddinPort 时同样改写", () => {
    for (const origin of ["https://127.0.0.1:3443/index.html", "https://localhost:8080/index.html"]) {
      vi.stubGlobal("window", { location: new URL(origin) });
      try {
        expect(resolveBaseUrl("http://127.0.0.1:5178")).toBe("/__gw");
        expect(resolveBaseUrl("http://127.0.0.1:5180")).toBe("/__pdf");
        expect(resolveBaseUrl("http://127.0.0.1:61234")).toBe("/__bridge");
      } finally {
        vi.unstubAllGlobals();
      }
    }
  });
});

interface AddinServerModule {
  createAddinServer: (options: Record<string, unknown>, tls: { key: Buffer; cert: Buffer }) => HttpsServer;
}

function listen(server: HttpServer | HttpsServer): Promise<number> {
  return new Promise((resolvePort, rejectPort) => {
    server.once("error", rejectPort);
    server.listen(0, "127.0.0.1", () => {
      const address = server.address();
      resolvePort(typeof address === "object" && address !== null ? address.port : 0);
    });
  });
}

function close(server: HttpServer | HttpsServer | undefined): Promise<void> {
  if (!server || !server.listening) return Promise.resolve();
  server.closeAllConnections?.();
  return new Promise((resolveClose) => server.close(() => resolveClose()));
}

function requestHttps(
  port: number,
  path: string,
  headers: Record<string, string> = {},
): Promise<{ status: number; body: string; headers: Record<string, string | string[] | undefined> }> {
  return new Promise((resolveReq, rejectReq) => {
    const req = httpsRequest(
      { host: "127.0.0.1", port, path, method: "GET", headers, rejectUnauthorized: false },
      (res) => {
        const chunks: Buffer[] = [];
        res.on("data", (chunk: Buffer) => chunks.push(chunk));
        res.on("end", () => {
          resolveReq({ status: res.statusCode ?? 0, body: Buffer.concat(chunks).toString("utf8"), headers: res.headers });
        });
      },
    );
    req.on("error", rejectReq);
    req.end();
  });
}

describe("打包后的加载项服务（installer/package/serve-addin.mjs）", () => {
  it("实际启动后，/__gw、/__pdf、/__bridge 经 HTTPS 同源入口转发到各自本地上游", async () => {
    expect(existsSync(packagedServerPath), "缺少 installer/package/serve-addin.mjs").toBe(true);
    const workDir = mkdtempSync(join(tmpdir(), "wa-addin-proxy-"));
    const root = join(workDir, "addin");
    const stateDir = join(workDir, "state");
    const upstreams: HttpServer[] = [];
    let addinServer: HttpsServer | undefined;
    try {
      // 最小的静态根目录：只有这个文件存在，__gw/__pdf/__bridge 不可能由静态文件满足。
      const { mkdirSync } = await import("node:fs");
      mkdirSync(root, { recursive: true });
      mkdirSync(stateDir, { recursive: true });
      writeFileSync(join(root, "index.html"), "<!doctype html><title>Word Agent</title>", "utf8");

      const startUpstream = async (name: string): Promise<number> => {
        const server = createHttpServer((req, res) => {
          res.writeHead(200, { "content-type": "application/json" });
          res.end(JSON.stringify({ upstream: name, url: req.url, origin: req.headers.origin ?? null, host: req.headers.host ?? null }));
        });
        upstreams.push(server);
        return listen(server);
      };
      const gatewayPort = await startUpstream("gateway");
      const pdfPort = await startUpstream("pdf");
      const bridgePort = await startUpstream("bridge");
      writeFileSync(join(stateDir, "bridge.port"), String(bridgePort), "utf8");

      const mod = (await import(/* @vite-ignore */ pathToFileURL(packagedServerPath).href)) as AddinServerModule;
      const tls = {
        key: readFileSync(join(packagedFixtureDir, "test-key.pem")),
        cert: readFileSync(join(packagedFixtureDir, "test-cert.pem")),
      };
      addinServer = mod.createAddinServer({ root, stateDir, gatewayPort, pdfPort }, tls);
      const addinPort = await listen(addinServer);

      const health = await requestHttps(addinPort, "/healthz");
      expect(health.status).toBe(200);
      expect(JSON.parse(health.body)).toEqual({ ok: true, service: "word-agent-addin-server" });

      // 浏览器从 https://localhost:<AddinPort> 发出的同源请求：Origin 原样保留给上游做白名单校验。
      const origin = "https://localhost:3443";
      const cases: Array<[string, string, string]> = [
        ["/__gw/health?probe=1", "gateway", "/health?probe=1"],
        ["/__pdf/analyze", "pdf", "/analyze"],
        ["/__bridge/health", "bridge", "/health"],
      ];
      for (const [path, expectedUpstream, expectedPath] of cases) {
        const res = await requestHttps(addinPort, path, { origin, "x-wai-token": "test-token" });
        expect(res.status, `${path} 应被代理到 ${expectedUpstream}`).toBe(200);
        const payload = JSON.parse(res.body) as { upstream: string; url: string; origin: string | null; host: string };
        expect(payload.upstream).toBe(expectedUpstream);
        expect(payload.url).toBe(expectedPath);
        expect(payload.origin).toBe(origin);
        // 上游主机由代理固定为 127.0.0.1:<目标端口>，不能被请求里的 Host 改写。
        expect(payload.host).toBe(`127.0.0.1:${expectedUpstream === "gateway" ? gatewayPort : expectedUpstream === "pdf" ? pdfPort : bridgePort}`);
      }

      // 静态文件仍由同一个服务提供。
      const index = await requestHttps(addinPort, "/index.html");
      expect(index.status).toBe(200);
      expect(index.body).toContain("Word Agent");

      // bridge.port 缺失时返回可读的 503，而不是崩溃或静默 404。
      rmSync(join(stateDir, "bridge.port"), { force: true });
      const missing = await requestHttps(addinPort, "/__bridge/health");
      expect(missing.status).toBe(503);
      expect(JSON.parse(missing.body).code).toBe("BridgePortUnavailable");
    } finally {
      await close(addinServer);
      for (const upstream of upstreams) await close(upstream);
      rmSync(workDir, { recursive: true, force: true });
    }
  });
});
