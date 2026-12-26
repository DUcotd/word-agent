/**
 * 加载项静态服务 + 本地服务反向代理（打包后使用）。
 *
 * 为什么需要它：Word 任务窗格只接受 https 源，而打包后的加载项是磁盘上的静态文件。
 * 开发期由 Vite 提供 https 与 /__gw、/__pdf、/__bridge 代理；安装后必须有一个常驻的
 * 本地 https 服务，否则清单里的 SourceLocation 无处可指。
 *
 * 为什么还要反向代理：任务窗格跑在 https 源，本地 Gateway / Bridge / PDF Analyzer 都是
 * http://127.0.0.1:<port>，浏览器会把它们判为混合内容并直接拦截。加载项在 https 页面里
 * 会把这三个本地服务改写成同源的 /__gw、/__pdf、/__bridge（见 apps/addin/src/bridge/http.ts）。
 * 开发期由 vite.config.ts 代理；打包后如果没有同样的前缀代理，页面能打开但所有本地服务
 * 都会 404——症状和"服务没启动"一样。这里实现与开发期一致的前缀代理：
 *   /__gw     -> http://127.0.0.1:5178  （Gateway，可用 --gateway-port 覆盖，主要给测试用）
 *   /__pdf    -> http://127.0.0.1:5180  （PDF Analyzer，可用 --pdf-port 覆盖，主要给测试用）
 *   /__bridge -> http://127.0.0.1:<port>（端口每次请求时从 <state>\bridge.port 读取）
 *
 * 安全约束（对应 development-plan.md 9.3 / installer/security/SECURITY-CHECKLIST.md）：
 *   - 只绑定 127.0.0.1，不监听 0.0.0.0（也不提供修改监听地址的参数）；
 *   - 静态文件只允许 GET/HEAD；路径解析后必须仍在根目录内（防 ../ 穿越）；不列目录；带基础 CSP；
 *   - 代理目标写死为回环地址上的三个本地服务，不接受请求参数/请求头指定上游主机或端口
 *     （不能被当成任意 SSRF 跳板）；
 *   - 代理按字节流转发请求/响应（含 SSE），不缓冲、不重写响应体；保留 Origin 供上游做白名单校验；
 *   - bridge.port 缺失/无效时返回 503 + 可读的错误信息，不猜测端口、不回退到任意主机。
 */
import { createServer } from "node:https";
import { Agent as HttpAgent, request as httpRequest } from "node:http";
import { readFile, stat } from "node:fs/promises";
import { existsSync, readFileSync } from "node:fs";
import { homedir } from "node:os";
import { extname, join, normalize, resolve, sep } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const here = fileURLToPath(new URL(".", import.meta.url));
const LOOPBACK = "127.0.0.1";

export const DEFAULT_PORTS = Object.freeze({ addin: 3443, gateway: 5178, pdf: 5180 });

/**
 * 同源代理前缀 → 本地服务。与 apps/addin/src/bridge/http.ts 的 PROXY_BY_PORT 一一对应，
 * apps/addin/src/bridge/mixedContent.test.ts 会校验两处一致。
 */
export const PROXY_ROUTES = Object.freeze([
  Object.freeze({ prefix: "/__gw", service: "gateway" }),
  Object.freeze({ prefix: "/__pdf", service: "pdf" }),
  Object.freeze({ prefix: "/__bridge", service: "bridge" }),
]);

const MIME = new Map([
  [".html", "text/html; charset=utf-8"],
  [".js", "text/javascript; charset=utf-8"],
  [".mjs", "text/javascript; charset=utf-8"],
  [".css", "text/css; charset=utf-8"],
  [".json", "application/json; charset=utf-8"],
  [".png", "image/png"],
  [".jpg", "image/jpeg"],
  [".svg", "image/svg+xml"],
  [".woff2", "font/woff2"],
  [".map", "application/json; charset=utf-8"],
  [".xml", "application/xml; charset=utf-8"],
]);

const CSP = [
  "default-src 'self'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data:",
  "font-src 'self' data:",
  "connect-src 'self' http://127.0.0.1:* http://localhost:*",
].join("; ");

/** 逐跳（hop-by-hop）头不能跨代理转发；transfer-encoding / content-length 由 Node 按实际字节流重新生成。 */
const HOP_BY_HOP = new Set([
  "connection",
  "keep-alive",
  "proxy-authenticate",
  "proxy-authorization",
  "proxy-connection",
  "te",
  "trailer",
  "transfer-encoding",
  "upgrade",
]);

const USAGE = [
  "用法: node serve-addin.mjs [选项]",
  "  --root <dir>          加载项静态文件目录（默认 ../addin）",
  "  --port <n>            HTTPS 监听端口（默认 3443；0 表示随机端口）",
  "  --pfx <file>          证书 PFX（默认 ../certs/localhost.pfx）",
  "  --passphrase <text>   PFX 口令（默认 WORDAGENT_PFX_PASSPHRASE 或 word-agent-local）",
  "  --state-dir <dir>     状态目录，读取 bridge.port（默认 WORDAGENT_STATE_DIR 或 %LOCALAPPDATA%\\WordAgent）",
  "  --gateway-port <n>    /__gw 上游端口（默认 5178，仅回环地址）",
  "  --pdf-port <n>        /__pdf 上游端口（默认 5180，仅回环地址）",
  "  --help                显示本帮助",
  "",
].join("\n");

function resolveStateDir(env = process.env) {
  const override = env.WORDAGENT_STATE_DIR?.trim();
  if (override) return resolve(override);
  const local = env.LOCALAPPDATA?.trim() || join(homedir(), "AppData", "Local");
  return resolve(local, "WordAgent");
}

function parsePort(value, name, { allowZero = false } = {}) {
  const text = String(value ?? "").trim();
  if (!/^\d{1,5}$/.test(text)) {
    throw new Error(`--${name} 需要 ${allowZero ? "0-65535" : "1-65535"} 的端口号，实际：${JSON.stringify(value)}`);
  }
  const port = Number.parseInt(text, 10);
  if (port > 65535 || (!allowZero && port < 1)) {
    throw new Error(`--${name} 需要 ${allowZero ? "0-65535" : "1-65535"} 的端口号，实际：${JSON.stringify(value)}`);
  }
  return port;
}

/** 解析命令行参数（导出以便测试；不在导入时产生副作用）。 */
export function parseArgs(argv, env = process.env) {
  const options = {
    root: join(here, "..", "addin"),
    port: DEFAULT_PORTS.addin,
    pfx: join(here, "..", "certs", "localhost.pfx"),
    passphrase: env.WORDAGENT_PFX_PASSPHRASE || "word-agent-local",
    stateDir: resolveStateDir(env),
    gatewayPort: DEFAULT_PORTS.gateway,
    pdfPort: DEFAULT_PORTS.pdf,
    help: false,
  };
  for (let i = 0; i < argv.length; i += 1) {
    const key = argv[i];
    const value = argv[i + 1];
    if (key === "--help" || key === "-h") { options.help = true; }
    else if (key === "--root" && value !== undefined) { options.root = value; i += 1; }
    else if (key === "--port" && value !== undefined) { options.port = parsePort(value, "port", { allowZero: true }); i += 1; }
    else if (key === "--pfx" && value !== undefined) { options.pfx = value; i += 1; }
    else if (key === "--passphrase" && value !== undefined) { options.passphrase = value; i += 1; }
    else if (key === "--state-dir" && value !== undefined) { options.stateDir = value; i += 1; }
    else if (key === "--gateway-port" && value !== undefined) { options.gatewayPort = parsePort(value, "gateway-port"); i += 1; }
    else if (key === "--pdf-port" && value !== undefined) { options.pdfPort = parsePort(value, "pdf-port"); i += 1; }
    else { throw new Error(`未知参数或缺少取值：${key}`); }
  }
  options.root = resolve(options.root);
  options.pfx = resolve(options.pfx);
  options.stateDir = resolve(options.stateDir);
  return options;
}

function resolveWithin(root, requestPath) {
  let decoded;
  try {
    decoded = decodeURIComponent(requestPath.split("?")[0] ?? "/");
  } catch {
    return null;
  }
  if (decoded.includes("\0")) return null;
  const relative = normalize(decoded).replace(/^([/\\])+/, "");
  const candidate = resolve(root, relative);
  // 用分隔符比较而不是 startsWith：避免 C:\app2 被当成 C:\app 的子路径。
  if (candidate !== root && !candidate.startsWith(root + sep)) return null;
  return candidate;
}

/** 把请求 URL 匹配到同源代理前缀，并给出转发给上游的路径（含查询串，去掉前缀）。 */
export function matchProxyRoute(url) {
  for (const route of PROXY_ROUTES) {
    if (url === route.prefix || url.startsWith(`${route.prefix}/`) || url.startsWith(`${route.prefix}?`)) {
      const rest = url.slice(route.prefix.length);
      const upstreamPath = rest === "" ? "/" : rest.startsWith("?") ? `/${rest}` : rest;
      return { route, upstreamPath };
    }
  }
  return null;
}

function copyHeaders(headers, skip = []) {
  const skipSet = new Set([...HOP_BY_HOP, ...skip]);
  const result = {};
  for (const [key, value] of Object.entries(headers)) {
    if (value === undefined || skipSet.has(key.toLowerCase())) continue;
    result[key] = value;
  }
  return result;
}

function sendJson(response, status, payload, extraHeaders = {}) {
  if (response.headersSent || response.writableEnded || response.destroyed) return;
  const body = JSON.stringify(payload);
  response.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    "content-length": String(Buffer.byteLength(body)),
    "cache-control": "no-store",
    "x-content-type-options": "nosniff",
    ...extraHeaders,
  });
  response.end(body);
}

/**
 * 解析一次代理请求的目标。上游主机永远是 127.0.0.1；只有端口来自配置或 bridge.port。
 * 导出以便单测直接验证"不会代理任意主机"。
 */
export function createProxyTargetResolver(options) {
  return function resolveProxyTarget(service) {
    if (service === "gateway") {
      return { ok: true, label: "Gateway", host: LOOPBACK, port: options.gatewayPort };
    }
    if (service === "pdf") {
      return { ok: true, label: "PDF Analyzer", host: LOOPBACK, port: options.pdfPort };
    }
    if (service === "bridge") {
      const portFile = join(options.stateDir, "bridge.port");
      let text;
      try {
        text = readFileSync(portFile, "utf8").trim();
      } catch (error) {
        const code = error && error.code ? error.code : "读取失败";
        return {
          ok: false,
          status: 503,
          code: "BridgePortUnavailable",
          message: `无法读取 Word Bridge 端口文件 ${portFile}（${code}）；请确认 WordAgentHost 已启动 Word Bridge，或检查状态目录是否一致。`,
        };
      }
      if (!/^\d{1,5}$/.test(text)) {
        return {
          ok: false,
          status: 503,
          code: "BridgePortUnavailable",
          message: `Word Bridge 端口文件内容无效：${portFile}`,
        };
      }
      const port = Number.parseInt(text, 10);
      if (port < 1 || port > 65535) {
        return {
          ok: false,
          status: 503,
          code: "BridgePortUnavailable",
          message: `Word Bridge 端口文件内容无效：${portFile}`,
        };
      }
      return { ok: true, label: "Word Bridge", host: LOOPBACK, port };
    }
    return { ok: false, status: 502, code: "BadGateway", message: "未知的代理目标" };
  };
}

/**
 * 创建 HTTPS 服务（不直接 listen，便于测试注入 TLS 证书与临时端口）。
 * tlsOptions 为空时使用 options.pfx + options.passphrase；测试传入自签 PEM 的 { cert, key }。
 */
export function createAddinServer(options, tlsOptions = null) {
  const root = resolve(options.root);
  const resolveTarget = createProxyTargetResolver(options);
  // 不复用上游 keep-alive 连接：本地服务重启后池里的旧 socket 会让首个请求莫名 502。
  const upstreamAgent = new HttpAgent({ keepAlive: false });
  const tls = tlsOptions ?? { pfx: readFileSync(options.pfx), passphrase: options.passphrase };

  function proxyRequest(request, response, service, upstreamPath) {
    const target = resolveTarget(service);
    if (!target.ok) {
      sendJson(response, target.status, { ok: false, code: target.code, message: target.message });
      return;
    }

    const method = (request.method ?? "GET").toUpperCase();
    const headers = copyHeaders(request.headers, ["host", "expect"]);
    // 上游按回环地址寻址；Origin 原样保留（三个本地服务都按 Origin 白名单校验，改写会让鉴权失败）。
    headers.host = `${target.host}:${target.port}`;

    let upstream;
    try {
      upstream = httpRequest(
        { host: target.host, port: target.port, method, path: upstreamPath, headers, agent: upstreamAgent },
        (upstreamResponse) => {
          if (response.destroyed || response.writableEnded) {
            upstreamResponse.resume();
            return;
          }
          const responseHeaders = copyHeaders(upstreamResponse.headers);
          const contentType = String(upstreamResponse.headers["content-type"] ?? "").toLowerCase();
          if (contentType.includes("text/event-stream")) {
            // SSE：禁止中间层缓存/缓冲；响应体仍按原始字节流透传。
            if (!responseHeaders["cache-control"]) responseHeaders["cache-control"] = "no-cache";
            if (!responseHeaders["x-accel-buffering"]) responseHeaders["x-accel-buffering"] = "no";
          }
          try {
            response.writeHead(upstreamResponse.statusCode ?? 502, upstreamResponse.statusMessage, responseHeaders);
            // 立即把状态行/响应头推给客户端；SSE 的首个事件随后按到达顺序 flush。
            response.flushHeaders();
            response.socket?.setNoDelay(true);
          } catch (error) {
            upstreamResponse.destroy();
            if (!response.destroyed) response.destroy(error);
            return;
          }
          if (method === "HEAD") {
            upstreamResponse.resume();
            response.end();
            return;
          }
          upstreamResponse.on("error", () => {
            if (!response.destroyed) response.destroy();
          });
          upstreamResponse.on("aborted", () => {
            if (!response.destroyed) response.destroy();
          });
          upstreamResponse.pipe(response);
        },
      );
    } catch (error) {
      sendJson(response, 502, {
        ok: false,
        code: "BadGateway",
        message: `${target.label} 不可达（${target.host}:${target.port}）：${error.code ?? error.message}`,
      });
      return;
    }

    upstream.on("error", (error) => {
      if (response.headersSent) {
        // 响应头已经发出（例如 SSE 已开始），无法再改状态码：直接断开，让客户端看到流中断而不是假装成功。
        if (!response.destroyed) response.destroy(error);
        return;
      }
      sendJson(response, 502, {
        ok: false,
        code: "BadGateway",
        message: `${target.label} 不可达（${target.host}:${target.port}）：${error.code ?? error.message}`,
      });
    });
    // 浏览器取消请求/关闭页面：立刻断开上游，避免 SSE 连接与后端任务泄漏。
    response.on("close", () => {
      if (!response.writableFinished) upstream.destroy();
    });
    request.on("aborted", () => upstream.destroy());
    request.on("error", () => upstream.destroy());
    // 请求体（POST JSON 等）按流透传，不整体读入内存。
    request.pipe(upstream);
  }

  async function serveStatic(request, response, url, method) {
    if (method !== "GET" && method !== "HEAD") {
      response.writeHead(405, { allow: "GET, HEAD" }).end();
      return;
    }
    const target = resolveWithin(root, url);
    if (!target) {
      response.writeHead(403).end("forbidden");
      return;
    }
    let filePath = target;
    try {
      const info = await stat(filePath);
      if (info.isDirectory()) filePath = join(filePath, "index.html");
    } catch {
      response.writeHead(404).end("not found");
      return;
    }
    try {
      const body = await readFile(filePath);
      response.writeHead(200, {
        "content-type": MIME.get(extname(filePath).toLowerCase()) ?? "application/octet-stream",
        "content-length": String(body.length),
        "cache-control": "no-cache",
        "content-security-policy": CSP,
        "x-content-type-options": "nosniff",
      });
      response.end(method === "HEAD" ? undefined : body);
    } catch {
      response.writeHead(404).end("not found");
    }
  }

  const server = createServer(tls, (request, response) => {
    const url = request.url ?? "/";
    const method = (request.method ?? "GET").toUpperCase();
    try {
      if (url === "/healthz" || url.startsWith("/healthz?")) {
        if (method !== "GET" && method !== "HEAD") {
          sendJson(response, 405, { ok: false, code: "MethodNotAllowed", message: "仅支持 GET/HEAD" }, { allow: "GET, HEAD" });
          return;
        }
        sendJson(response, 200, { ok: true, service: "word-agent-addin-server" });
        return;
      }
      const matched = matchProxyRoute(url);
      if (matched) {
        proxyRequest(request, response, matched.route.service, matched.upstreamPath);
        return;
      }
      void serveStatic(request, response, url, method).catch(() => {
        if (!response.headersSent) response.writeHead(500).end("internal error");
        else if (!response.destroyed) response.destroy();
      });
    } catch {
      if (!response.headersSent) response.writeHead(500).end("internal error");
      else if (!response.destroyed) response.destroy();
    }
  });
  server.on("close", () => upstreamAgent.destroy());
  return server;
}

async function main(argv) {
  const options = parseArgs(argv);
  if (options.help) {
    process.stdout.write(USAGE);
    return 0;
  }
  if (!existsSync(options.pfx)) {
    process.stderr.write(`缺少证书：${options.pfx}\n请先运行 installer\\Install.ps1 或 tools\\dev\\New-DevCert.ps1\n`);
    return 1;
  }
  const server = createAddinServer(options);
  await new Promise((resolveListen, rejectListen) => {
    server.once("error", rejectListen);
    server.listen(options.port, options.host ?? LOOPBACK, () => {
      server.off("error", rejectListen);
      resolveListen();
    });
  });
  const address = server.address();
  const actualPort = typeof address === "object" && address !== null ? address.port : options.port;
  process.stdout.write(`Word Agent add-in server: https://${LOOPBACK}:${actualPort}/ (root=${options.root})\n`);
  process.stdout.write(
    `  代理 /__gw -> http://${LOOPBACK}:${options.gatewayPort}；/__pdf -> http://${LOOPBACK}:${options.pdfPort}；/__bridge -> ${join(options.stateDir, "bridge.port")}\n`,
  );
  return new Promise((resolveExit) => {
    let closing = false;
    const finish = (code) => resolveExit(code);
    const shutdown = () => {
      if (closing) return;
      closing = true;
      server.close(() => finish(0));
      // 长连接（SSE）不应阻塞退出：收到信号后主动断开全部连接。
      server.closeAllConnections?.();
      setTimeout(() => finish(0), 2000).unref();
    };
    process.once("SIGINT", shutdown);
    process.once("SIGTERM", shutdown);
    server.once("close", () => finish(0));
  });
}

const isMain = Boolean(process.argv[1]) && pathToFileURL(resolve(process.argv[1])).href === import.meta.url;
if (isMain) {
  main(process.argv.slice(2))
    .then((code) => {
      process.exitCode = code ?? 0;
    })
    .catch((error) => {
      process.stderr.write(`Word Agent add-in server 启动失败：${error instanceof Error ? error.message : String(error)}\n`);
      process.exitCode = 1;
    });
}
