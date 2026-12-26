/**
 * serve-addin.mjs 行为测试（node:test，无第三方依赖）。
 *
 * 运行：node --test installer/package/serve-addin.test.mjs
 *
 * 覆盖：静态文件与路径穿越防护、/__gw 与 /__pdf 前缀代理（方法/查询串/请求体/Origin/状态码）、
 * SSE 流式透传与客户端断开时释放上游、/__bridge 从 state\bridge.port 动态解析、缺失/无效端口文件 503、
 * 上游不可达 502、不能被当作任意主机代理，以及 CLI 入口冒烟。
 */
import test from "node:test";
import assert from "node:assert/strict";
import { createServer as createHttpServer, request as httpRequest } from "node:http";
import { request as httpsRequest } from "node:https";
import { existsSync, readFileSync } from "node:fs";
import { mkdtemp, mkdir, rm, writeFile } from "node:fs/promises";
import { spawn } from "node:child_process";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import {
  DEFAULT_PORTS,
  PROXY_ROUTES,
  createAddinServer,
  createProxyTargetResolver,
  matchProxyRoute,
  parseArgs,
} from "./serve-addin.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const fixtureDir = join(here, "test-fixtures");
// 仅用于测试的自签证书（test-fixtures/README.md 说明来源），不用于任何真实部署。
const tls = {
  cert: readFileSync(join(fixtureDir, "test-cert.pem")),
  key: readFileSync(join(fixtureDir, "test-key.pem")),
};

function listen(server, host = "127.0.0.1") {
  return new Promise((resolveListen, rejectListen) => {
    server.once("error", rejectListen);
    server.listen(0, host, () => {
      server.off("error", rejectListen);
      resolveListen(server.address().port);
    });
  });
}

async function closeServer(server) {
  if (!server || !server.listening) return;
  server.closeAllConnections?.();
  await new Promise((r) => server.close(() => r()));
}

async function makeRoot() {
  const dir = await mkdtemp(join(tmpdir(), "wa-addin-root-"));
  await mkdir(join(dir, "assets"), { recursive: true });
  await writeFile(join(dir, "index.html"), "<!doctype html><title>Word Agent</title><div id=root></div>", "utf8");
  await writeFile(join(dir, "assets", "app.js"), "console.log('addin');", "utf8");
  return dir;
}

/** 启动一个回显请求信息的 mock 上游；handler 可自定义。 */
async function startMock(handler) {
  const requests = [];
  const server = createHttpServer((req, res) => {
    requests.push({ method: req.method, url: req.url, headers: req.headers });
    handler(req, res);
  });
  const port = await listen(server);
  return { server, port, requests };
}

function echoHandler(req, res) {
  const chunks = [];
  req.on("data", (chunk) => chunks.push(chunk));
  req.on("end", () => {
    const payload = JSON.stringify({
      method: req.method,
      url: req.url,
      headers: req.headers,
      body: Buffer.concat(chunks).toString("utf8"),
    });
    res.writeHead(200, { "content-type": "application/json; charset=utf-8", "x-mock": "echo" });
    res.end(payload);
  });
}

function requestAddin(port, { method = "GET", path = "/", headers = {}, body = undefined } = {}) {
  return new Promise((resolveReq, rejectReq) => {
    const req = httpsRequest(
      { host: "127.0.0.1", port, method, path, headers, rejectUnauthorized: false, agent: false },
      (res) => {
        const chunks = [];
        res.on("data", (chunk) => chunks.push(chunk));
        res.on("end", () => {
          resolveReq({ status: res.statusCode, headers: res.headers, body: Buffer.concat(chunks).toString("utf8") });
        });
      },
    );
    req.on("error", rejectReq);
    if (body !== undefined) req.write(body);
    req.end();
  });
}

async function startAddin(options) {
  const server = createAddinServer(options, tls);
  const port = await listen(server);
  return { server, port };
}

async function freePort() {
  const probe = createHttpServer();
  const port = await listen(probe);
  await closeServer(probe);
  return port;
}

test("parseArgs：默认端口/状态目录与覆盖、非法取值拒绝", () => {
  const stateDir = join(tmpdir(), "wa-state-parse");
  const defaults = parseArgs([], { LOCALAPPDATA: join(tmpdir(), "wa-local"), WORDAGENT_STATE_DIR: stateDir });
  assert.equal(defaults.port, 3443);
  assert.equal(defaults.gatewayPort, 5178);
  assert.equal(defaults.pdfPort, 5180);
  assert.equal(defaults.stateDir, resolve(stateDir));
  assert.equal(defaults.passphrase, "word-agent-local");
  assert.equal(defaults.root, resolve(here, "..", "addin"));

  const custom = parseArgs([
    "--root", stateDir,
    "--port", "0",
    "--state-dir", stateDir,
    "--gateway-port", "15178",
    "--pdf-port", "15180",
    "--passphrase", "secret",
  ], {});
  assert.equal(custom.port, 0);
  assert.equal(custom.gatewayPort, 15178);
  assert.equal(custom.pdfPort, 15180);
  assert.equal(custom.passphrase, "secret");
  assert.equal(custom.root, resolve(stateDir));

  assert.throws(() => parseArgs(["--port", "abc"], {}), /端口号/);
  assert.throws(() => parseArgs(["--gateway-port", "0"], {}), /端口号/);
  assert.throws(() => parseArgs(["--gateway-port", "70000"], {}), /端口号/);
  assert.throws(() => parseArgs(["--evil-flag"], {}), /未知参数/);
});

test("matchProxyRoute：前缀映射与查询串保留，相似路径不误匹配", () => {
  assert.deepEqual(matchProxyRoute("/__gw/health"), { route: PROXY_ROUTES[0], upstreamPath: "/health" });
  assert.deepEqual(matchProxyRoute("/__gw"), { route: PROXY_ROUTES[0], upstreamPath: "/" });
  assert.deepEqual(matchProxyRoute("/__gw?x=1"), { route: PROXY_ROUTES[0], upstreamPath: "/?x=1" });
  assert.deepEqual(matchProxyRoute("/__pdf/analyze?x=1"), { route: PROXY_ROUTES[1], upstreamPath: "/analyze?x=1" });
  assert.deepEqual(matchProxyRoute("/__bridge/sessions"), { route: PROXY_ROUTES[2], upstreamPath: "/sessions" });
  assert.equal(matchProxyRoute("/__gwfoo/health"), null);
  assert.equal(matchProxyRoute("/__bridgeX"), null);
  assert.equal(matchProxyRoute("/healthz"), null);
  assert.equal(matchProxyRoute("/index.html"), null);
  assert.deepEqual(PROXY_ROUTES.map((r) => r.prefix), ["/__gw", "/__pdf", "/__bridge"].map((p) => p));
  assert.equal(DEFAULT_PORTS.gateway, 5178);
  assert.equal(DEFAULT_PORTS.pdf, 5180);
});

test("静态文件：CSP/缓存头、路径穿越被拒、静态非 GET/HEAD 返回 405、/healthz 可用", async () => {
  const root = await makeRoot();
  const stateDir = await mkdtemp(join(tmpdir(), "wa-state-static-"));
  const { server, port } = await startAddin(parseArgs(["--root", root, "--state-dir", stateDir], {}));
  try {
    const index = await requestAddin(port, { path: "/" });
    assert.equal(index.status, 200);
    assert.match(index.body, /Word Agent/);
    assert.match(index.headers["content-type"], /text\/html/);
    assert.match(index.headers["content-security-policy"], /default-src 'self'/);
    assert.equal(index.headers["x-content-type-options"], "nosniff");
    assert.equal(index.headers["cache-control"], "no-cache");

    const js = await requestAddin(port, { path: "/assets/app.js" });
    assert.equal(js.status, 200);
    assert.match(js.headers["content-type"], /text\/javascript/);
    assert.match(js.body, /addin/);

    assert.equal((await requestAddin(port, { path: "/missing.html" })).status, 404);
    const traversal = await requestAddin(port, { path: "/%2e%2e/%2e%2e/Windows/win.ini" });
    assert.ok([403, 404].includes(traversal.status), `路径穿越应被拒，实际 ${traversal.status}`);
    assert.doesNotMatch(traversal.body, /\[fonts\]/);
    const mixed = await requestAddin(port, { path: "/assets/..%2f..%2fsecret.txt" });
    assert.ok([403, 404].includes(mixed.status));

    const post = await requestAddin(port, { method: "POST", path: "/index.html", body: "{}" });
    assert.equal(post.status, 405);
    assert.equal(post.headers.allow, "GET, HEAD");

    const health = await requestAddin(port, { path: "/healthz" });
    assert.equal(health.status, 200);
    assert.match(health.headers["content-type"], /application\/json/);
    assert.equal(health.headers["cache-control"], "no-store");
    assert.deepEqual(JSON.parse(health.body), { ok: true, service: "word-agent-addin-server" });
    const head = await requestAddin(port, { method: "HEAD", path: "/healthz" });
    assert.equal(head.status, 200);
    assert.equal(head.body, "");
    assert.equal((await requestAddin(port, { method: "POST", path: "/healthz" })).status, 405);
  } finally {
    await closeServer(server);
    await rm(root, { recursive: true, force: true });
    await rm(stateDir, { recursive: true, force: true });
  }
});

test("反向代理：/__gw 与 /__pdf 各自路由到本地上游，保留方法/查询串/请求体/Origin/状态码", async () => {
  const root = await makeRoot();
  const stateDir = await mkdtemp(join(tmpdir(), "wa-state-proxy-"));
  const gateway = await startMock(echoHandler);
  const pdf = await startMock((req, res) => {
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({ service: "pdf", url: req.url }));
  });
  const { server, port } = await startAddin(
    parseArgs(
      ["--root", root, "--state-dir", stateDir, "--gateway-port", String(gateway.port), "--pdf-port", String(pdf.port)],
      {},
    ),
  );
  try {
    const authHeaders = {
      origin: "https://localhost:3443",
      "x-wai-token": "gw-token",
      "x-wai-timestamp": "1700000000000",
      "x-wai-nonce": "abc123",
    };
    const get = await requestAddin(port, { path: "/__gw/health?probe=1", headers: authHeaders });
    assert.equal(get.status, 200);
    assert.equal(get.headers["x-mock"], "echo");
    const echoed = JSON.parse(get.body);
    assert.equal(echoed.method, "GET");
    assert.equal(echoed.url, "/health?probe=1");
    assert.equal(echoed.headers.origin, "https://localhost:3443");
    assert.equal(echoed.headers["x-wai-token"], "gw-token");
    assert.equal(echoed.headers["x-wai-timestamp"], "1700000000000");
    assert.equal(echoed.headers["x-wai-nonce"], "abc123");
    assert.equal(echoed.headers.host, `127.0.0.1:${gateway.port}`);

    const chatBody = JSON.stringify({ message: "你好", stream: true });
    const post = await requestAddin(port, {
      method: "POST",
      path: "/__gw/v1/chat",
      headers: { ...authHeaders, "content-type": "application/json", "content-length": String(Buffer.byteLength(chatBody)) },
      body: chatBody,
    });
    assert.equal(post.status, 200);
    const postEcho = JSON.parse(post.body);
    assert.equal(postEcho.method, "POST");
    assert.equal(postEcho.url, "/v1/chat");
    assert.equal(postEcho.body, chatBody);
    assert.equal(postEcho.headers["content-type"], "application/json");

    for (const method of ["PUT", "PATCH", "DELETE", "OPTIONS"]) {
      const res = await requestAddin(port, { method, path: "/__gw/v1/providers/p1?force=1" });
      assert.equal(res.status, 200, `${method} 应被透传`);
      assert.equal(JSON.parse(res.body).method, method);
      assert.equal(JSON.parse(res.body).url, "/v1/providers/p1?force=1");
    }

    const pdfRes = await requestAddin(port, { path: "/__pdf/analyze?page=1" });
    assert.equal(pdfRes.status, 200);
    assert.deepEqual(JSON.parse(pdfRes.body), { service: "pdf", url: "/analyze?page=1" });
    assert.equal(gateway.requests.length, 6);
    assert.equal(pdf.requests.length, 1);
  } finally {
    await closeServer(server);
    await closeServer(gateway.server);
    await closeServer(pdf.server);
    await rm(root, { recursive: true, force: true });
    await rm(stateDir, { recursive: true, force: true });
  }
});

test("反向代理：上游错误状态码与 JSON 错误体原样透传", async () => {
  const root = await makeRoot();
  const stateDir = await mkdtemp(join(tmpdir(), "wa-state-status-"));
  const gateway = await startMock((req, res) => {
    if (req.url === "/v1/secure") {
      const body = JSON.stringify({ code: "Unauthorized", message: "令牌无效" });
      res.writeHead(401, { "content-type": "application/json; charset=utf-8", "www-authenticate": "Bearer" });
      res.end(body);
      return;
    }
    res.writeHead(500, { "content-type": "text/plain" });
    res.end("boom");
  });
  const { server, port } = await startAddin(
    parseArgs(["--root", root, "--state-dir", stateDir, "--gateway-port", String(gateway.port)], {}),
  );
  try {
    const unauthorized = await requestAddin(port, { path: "/__gw/v1/secure" });
    assert.equal(unauthorized.status, 401);
    assert.deepEqual(JSON.parse(unauthorized.body), { code: "Unauthorized", message: "令牌无效" });
    assert.equal(unauthorized.headers["www-authenticate"], "Bearer");
    const failed = await requestAddin(port, { path: "/__gw/other" });
    assert.equal(failed.status, 500);
    assert.equal(failed.body, "boom");
  } finally {
    await closeServer(server);
    await closeServer(gateway.server);
    await rm(root, { recursive: true, force: true });
    await rm(stateDir, { recursive: true, force: true });
  }
});

test("SSE/流式：首个事件在流结束前到达客户端，不缓冲；客户端断开时销毁上游连接", async () => {
  const root = await makeRoot();
  const stateDir = await mkdtemp(join(tmpdir(), "wa-state-sse-"));
  let releaseSecond;
  const gate = new Promise((r) => { releaseSecond = r; });
  let upstreamEventClosed;
  const eventClosed = new Promise((r) => { upstreamEventClosed = r; });
  let cancelClosedResolve;
  const cancelClosed = new Promise((r) => { cancelClosedResolve = r; });
  const gateway = await startMock((req, res) => {
    if (req.url === "/v1/chat") {
      res.writeHead(200, { "content-type": "text/event-stream; charset=utf-8", "cache-control": "no-cache", "x-custom": "sse" });
      res.flushHeaders();
      res.write("data: first\n\n");
      void gate.then(() => {
        res.write("data: second\n\n");
        res.end();
      });
      res.on("close", () => upstreamEventClosed());
      return;
    }
    if (req.url === "/v1/chat/cancel") {
      res.writeHead(200, { "content-type": "text/event-stream" });
      res.flushHeaders();
      res.write("data: tick\n\n");
      res.on("close", () => cancelClosedResolve());
      return;
    }
    res.writeHead(404).end();
  });
  const { server, port } = await startAddin(
    parseArgs(["--root", root, "--state-dir", stateDir, "--gateway-port", String(gateway.port)], {}),
  );
  try {
    // 1) SSE 增量透传：不释放 gate 时客户端必须已经收到第一个事件。
    const first = await new Promise((resolveFirst, rejectFirst) => {
      const timer = setTimeout(() => rejectFirst(new Error("首个 SSE 事件 3s 内未到达（疑似被代理缓冲）")), 3000);
      const req = httpsRequest(
        { host: "127.0.0.1", port, method: "GET", path: "/__gw/v1/chat", headers: { origin: "https://localhost:3443" }, rejectUnauthorized: false, agent: false },
        (res) => {
          let text = "";
          res.setEncoding("utf8");
          res.on("data", (chunk) => {
            text += chunk;
            if (text.includes("data: first") && !text.includes("data: second")) {
              clearTimeout(timer);
              resolveFirst({ res, req, text, readMore: () => new Promise((done) => res.on("end", () => done(text))) });
            }
          });
          res.on("error", rejectFirst);
        },
      );
      req.on("error", rejectFirst);
      req.end();
    });
    assert.equal(first.res.statusCode, 200);
    assert.match(first.res.headers["content-type"], /text\/event-stream/);
    assert.equal(first.res.headers["cache-control"], "no-cache");
    assert.equal(first.res.headers["x-accel-buffering"], "no");
    assert.equal(first.res.headers["x-custom"], "sse");
    assert.doesNotMatch(first.text, /data: second/);

    releaseSecond();
    const finalText = await first.readMore();
    assert.match(finalText, /data: first/);
    assert.match(finalText, /data: second/);

    // 2) 客户端中途断开：代理必须销毁上游请求，让上游感知 close，而不是等上游自然结束。
    await new Promise((resolveCancel, rejectCancel) => {
      const timer = setTimeout(() => rejectCancel(new Error("客户端断开后上游连接未在 3s 内关闭")), 3000);
      const req = httpsRequest(
        { host: "127.0.0.1", port, method: "GET", path: "/__gw/v1/chat/cancel", rejectUnauthorized: false, agent: false },
        (res) => {
          res.setEncoding("utf8");
          res.once("data", () => {
            req.destroy();
            void cancelClosed.then(() => {
              clearTimeout(timer);
              resolveCancel();
            });
          });
        },
      );
      req.on("error", () => { /* 主动 destroy 会触发 ECONNRESET，忽略 */ });
      req.end();
    });
  } finally {
    releaseSecond?.();
    await closeServer(server);
    await closeServer(gateway.server);
    await rm(root, { recursive: true, force: true });
    await rm(stateDir, { recursive: true, force: true });
  }
});

test("Bridge 代理：端口来自 state\\bridge.port（不是 word-bridge.port），文件更新即时生效，缺失/无效返回 503", async () => {
  const root = await makeRoot();
  const stateDir = await mkdtemp(join(tmpdir(), "wa-state-bridge-"));
  const bridgeA = await startMock((req, res) => {
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({ bridge: "A", url: req.url, origin: req.headers.origin }));
  });
  const bridgeB = await startMock((req, res) => {
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({ bridge: "B", url: req.url }));
  });
  const { server, port } = await startAddin(parseArgs(["--root", root, "--state-dir", stateDir], {}));
  try {
    // 只有错误命名的旧端口文件（word-bridge.port）时，不能把它当成 bridge：必须 503。
    await writeFile(join(stateDir, "word-bridge.port"), String(bridgeA.port), "utf8");
    const missing = await requestAddin(port, { path: "/__bridge/health" });
    assert.equal(missing.status, 503);
    assert.match(missing.headers["content-type"], /application\/json/);
    const missingBody = JSON.parse(missing.body);
    assert.equal(missingBody.code, "BridgePortUnavailable");
    assert.match(missingBody.message, /bridge\.port/);
    assert.equal(bridgeA.requests.length, 0);

    // 写入正确端口文件后（无需重启加载项服务）立刻可用，并保留 Origin。
    await writeFile(join(stateDir, "bridge.port"), `${bridgeA.port}\n`, "utf8");
    const first = await requestAddin(port, { path: "/__bridge/health", headers: { origin: "https://localhost:3443" } });
    assert.equal(first.status, 200);
    assert.deepEqual(JSON.parse(first.body), { bridge: "A", url: "/health", origin: "https://localhost:3443" });

    // Bridge 重启换了随机端口：代理每次请求重新读取 bridge.port。
    await writeFile(join(stateDir, "bridge.port"), String(bridgeB.port), "utf8");
    const second = await requestAddin(port, { path: "/__bridge/sessions?limit=5" });
    assert.equal(second.status, 200);
    assert.deepEqual(JSON.parse(second.body), { bridge: "B", url: "/sessions?limit=5" });

    for (const invalid of ["not-a-port", "70000", "0", "", "12 34"]) {
      await writeFile(join(stateDir, "bridge.port"), invalid, "utf8");
      const res = await requestAddin(port, { path: "/__bridge/health" });
      assert.equal(res.status, 503, `bridge.port=${JSON.stringify(invalid)} 应返回 503`);
      const body = JSON.parse(res.body);
      assert.equal(body.code, "BridgePortUnavailable");
      assert.match(body.message, /bridge\.port/);
    }
  } finally {
    await closeServer(server);
    await closeServer(bridgeA.server);
    await closeServer(bridgeB.server);
    await rm(root, { recursive: true, force: true });
    await rm(stateDir, { recursive: true, force: true });
  }
});

test("上游不可达返回 502；目标主机固定回环，请求无法改写上游主机/端口", async () => {
  const root = await makeRoot();
  const stateDir = await mkdtemp(join(tmpdir(), "wa-state-down-"));
  const deadPort = await freePort();
  const gateway = await startMock(echoHandler);
  const { server, port } = await startAddin(
    parseArgs(["--root", root, "--state-dir", stateDir, "--gateway-port", String(deadPort)], {}),
  );
  const resolver = createProxyTargetResolver(
    parseArgs(["--root", root, "--state-dir", stateDir, "--gateway-port", "15178", "--pdf-port", "15180"], {}),
  );
  try {
    const down = await requestAddin(port, { path: "/__gw/health" });
    assert.equal(down.status, 502);
    const body = JSON.parse(down.body);
    assert.equal(body.code, "BadGateway");
    assert.match(body.message, new RegExp(`127\\.0\\.0\\.1:${deadPort}`));
    assert.match(body.message, /Gateway/);

    // 解析器只会给出 127.0.0.1 + 配置/端口文件里的端口；未知服务被拒。
    assert.deepEqual(resolver("gateway"), { ok: true, label: "Gateway", host: "127.0.0.1", port: 15178 });
    assert.deepEqual(resolver("pdf"), { ok: true, label: "PDF Analyzer", host: "127.0.0.1", port: 15180 });
    assert.equal(resolver("evil.example").ok, false);
    assert.equal(resolver("http://evil.example").ok, false);

    // 第二个实例指向真实 mock：URL 里塞绝对地址/伪造 Host 头都不能改变上游。
    const { server: server2, port: port2 } = await startAddin(
      parseArgs(["--root", root, "--state-dir", stateDir, "--gateway-port", String(gateway.port)], {}),
    );
    try {
      const probe = await requestAddin(port2, {
        path: "/__gw//evil.example/steal",
        headers: { host: "evil.example", "x-forwarded-host": "evil.example" },
      });
      assert.equal(probe.status, 200);
      const echoed = JSON.parse(probe.body);
      assert.equal(echoed.url, "//evil.example/steal");
      assert.equal(echoed.headers.host, `127.0.0.1:${gateway.port}`);
      assert.equal(echoed.headers["x-forwarded-host"], "evil.example");
      assert.equal(gateway.requests.length, 1);
      assert.equal(gateway.requests[0].url, "//evil.example/steal");
    } finally {
      await closeServer(server2);
    }
  } finally {
    await closeServer(server);
    await closeServer(gateway.server);
    await rm(root, { recursive: true, force: true });
    await rm(stateDir, { recursive: true, force: true });
  }
});

test("CLI：缺少证书时退出码 1 并给出提示", async () => {
  const root = await makeRoot();
  try {
    const result = await new Promise((resolveRun) => {
      const child = spawn(process.execPath, [join(here, "serve-addin.mjs"), "--root", root, "--pfx", join(root, "missing.pfx")], { stdio: ["ignore", "pipe", "pipe"] });
      let stderr = "";
      child.stderr.setEncoding("utf8");
      child.stderr.on("data", (chunk) => { stderr += chunk; });
      child.on("exit", (code) => resolveRun({ code, stderr }));
    });
    assert.equal(result.code, 1);
    assert.match(result.stderr, /缺少证书/);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

const devPfx = resolve(here, "..", "..", "certs", "localhost.pfx");
test(
  "CLI 冒烟：用开发 PFX 启动后 /healthz、静态页与 /__bridge 代理均可用",
  { skip: !existsSync(devPfx) ? "certs/localhost.pfx 不存在（先运行 tools/dev/New-DevCert.ps1）" : false },
  async () => {
    const root = await makeRoot();
    const stateDir = await mkdtemp(join(tmpdir(), "wa-state-cli-"));
    const bridge = await startMock((req, res) => {
      res.writeHead(200, { "content-type": "application/json" });
      res.end(JSON.stringify({ ok: true, url: req.url }));
    });
    await writeFile(join(stateDir, "bridge.port"), String(bridge.port), "utf8");
    const child = spawn(
      process.execPath,
      [
        join(here, "serve-addin.mjs"),
        "--root", root,
        "--port", "0",
        "--pfx", devPfx,
        "--passphrase", "word-agent-dev",
        "--state-dir", stateDir,
        "--gateway-port", String(await freePort()),
        "--pdf-port", String(await freePort()),
      ],
      { stdio: ["ignore", "pipe", "pipe"] },
    );
    try {
      let stdout = "";
      let stderr = "";
      child.stdout.setEncoding("utf8");
      child.stderr.setEncoding("utf8");
      child.stderr.on("data", (chunk) => { stderr += chunk; });
      const port = await new Promise((resolvePort, rejectPort) => {
        const timer = setTimeout(() => rejectPort(new Error(`CLI 5s 内未就绪：stdout=${stdout} stderr=${stderr}`)), 5000);
        child.stdout.on("data", (chunk) => {
          stdout += chunk;
          const match = /https:\/\/127\.0\.0\.1:(\d+)\//.exec(stdout);
          // 两行启动日志可能分两次到达：等端口行与代理说明行都到齐再继续。
          if (match && stdout.includes("/__bridge ->")) {
            clearTimeout(timer);
            resolvePort(Number.parseInt(match[1], 10));
          }
        });
        child.on("exit", (code) => {
          clearTimeout(timer);
          rejectPort(new Error(`CLI 提前退出（code=${code}）：${stderr}`));
        });
      });
      assert.match(stdout, /\/__gw -> http:\/\/127\.0\.0\.1:/);
      assert.match(stdout, /\/__bridge -> .*bridge\.port/);
      const health = await requestAddin(port, { path: "/healthz" });
      assert.equal(health.status, 200);
      const index = await requestAddin(port, { path: "/index.html" });
      assert.equal(index.status, 200);
      assert.match(index.body, /Word Agent/);
      const bridgeRes = await requestAddin(port, { path: "/__bridge/health" });
      assert.equal(bridgeRes.status, 200);
      assert.deepEqual(JSON.parse(bridgeRes.body), { ok: true, url: "/health" });
      const gw = await requestAddin(port, { path: "/__gw/health" });
      assert.equal(gw.status, 502);
      assert.equal(JSON.parse(gw.body).code, "BadGateway");
    } finally {
      child.kill("SIGTERM");
      await new Promise((resolveExit) => {
        if (child.exitCode !== null) { resolveExit(); return; }
        child.once("exit", () => resolveExit());
        setTimeout(() => { try { child.kill("SIGKILL"); } catch { /* ignore */ } resolveExit(); }, 3000).unref();
      });
      await closeServer(bridge.server);
      await rm(root, { recursive: true, force: true });
      await rm(stateDir, { recursive: true, force: true });
    }
  },
);
