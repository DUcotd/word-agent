/**
 * 加载项静态服务（打包后使用）。
 *
 * 为什么需要它：Word 任务窗格只接受 https 源，而打包后的加载项是磁盘上的静态文件。
 * 开发期由 Vite 提供 https；安装后必须有一个常驻的本地 https 服务，
 * 否则清单里的 SourceLocation 无处可指。
 *
 * 安全约束（对应 development-plan.md 9.3）：
 *   - 只绑定 127.0.0.1，不监听 0.0.0.0；
 *   - 只允许 GET/HEAD；
 *   - 路径解析后必须仍在根目录内（防 ../ 穿越）；
 *   - 不列目录；
 *   - 带基础 CSP，防止加载项页面被注入外部脚本。
 */
import { createServer } from "node:https";
import { readFile, stat } from "node:fs/promises";
import { existsSync } from "node:fs";
import { extname, join, normalize, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";

const here = fileURLToPath(new URL(".", import.meta.url));

/** 从环境变量或默认布局解析参数。 */
function parseArgs(argv) {
  const options = {
    root: join(here, "..", "addin"),
    port: 3443,
    host: "127.0.0.1",
    pfx: join(here, "..", "certs", "localhost.pfx"),
    passphrase: process.env.WORDAGENT_PFX_PASSPHRASE || "word-agent-local",
  };
  for (let i = 0; i < argv.length; i += 1) {
    const key = argv[i];
    const value = argv[i + 1];
    if (key === "--root" && value) { options.root = value; i += 1; }
    else if (key === "--port" && value) { options.port = Number.parseInt(value, 10); i += 1; }
    else if (key === "--pfx" && value) { options.pfx = value; i += 1; }
    else if (key === "--passphrase" && value) { options.passphrase = value; i += 1; }
  }
  options.root = resolve(options.root);
  return options;
}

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

function resolveWithin(root, requestPath) {
  const decoded = decodeURIComponent(requestPath.split("?")[0] ?? "/");
  const relative = normalize(decoded).replace(/^([/\\])+/, "");
  const candidate = resolve(root, relative);
  // 用分隔符比较而不是 startsWith：避免 C:\app2 被当成 C:\app 的子路径。
  if (candidate !== root && !candidate.startsWith(root + sep)) return null;
  return candidate;
}

const options = parseArgs(process.argv.slice(2));

if (!existsSync(options.pfx)) {
  process.stderr.write(`缺少证书：${options.pfx}\n请先运行 installer\\Install.ps1 或 tools\\dev\\New-DevCert.ps1\n`);
  process.exit(1);
}

const server = createServer(
  { pfx: await readFile(options.pfx), passphrase: options.passphrase },
  async (request, response) => {
    if (request.method !== "GET" && request.method !== "HEAD") {
      response.writeHead(405, { allow: "GET, HEAD" }).end();
      return;
    }
    const url = request.url ?? "/";
    const target = resolveWithin(options.root, url);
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
      response.end(request.method === "HEAD" ? undefined : body);
    } catch {
      response.writeHead(404).end("not found");
    }
  },
);

server.listen(options.port, options.host, () => {
  process.stdout.write(`Word Agent add-in server: https://${options.host}:${options.port}/ (root=${options.root})\n`);
});
