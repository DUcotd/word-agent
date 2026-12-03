/**
 * Local Agent Gateway 入口（计划 3.1 / 4.9.5，契约见 INTERFACES.md 第 6 节）。
 *
 * 设计要点：
 * - 只监听 127.0.0.1：Gateway 持有 API Key，绝不能暴露到局域网；
 * - Origin 白名单 + X-WAI-Token 双重校验：浏览器跨站请求会被 Origin 挡住，
 *   本机其他进程即使伪造 Origin 也要有 token 文件内容；
 * - /health 免鉴权：supervisor 与诊断页需要在拿到 token 之前判断进程是否活着。
 */

import { join } from "node:path";
import { fileURLToPath } from "node:url";
import Fastify, { type FastifyInstance, type FastifyRequest } from "fastify";
import cors from "@fastify/cors";
import { resolveConfig, LOOPBACK_HOST, type GatewayConfig } from "./config.ts";
import type { GatewayContext } from "./context.ts";
import { GatewayError, toGatewayError } from "./errors.ts";
import { Logger } from "./logging/logger.ts";
import { OpenAiCompatibleClient } from "./providers/openaiClient.ts";
import { SecretStore } from "./providers/secrets.ts";
import { ProviderStore } from "./providers/store.ts";
import { SessionStore } from "./sessions/store.ts";
import { TokenBucket } from "./limits/rateLimiter.ts";
import { RequestRegistry } from "./limits/timeout.ts";
import { ensureToken, isOriginAllowed, readTokenHeader, safeEqual } from "./security.ts";
import { registerHealthRoutes } from "./routes/health.ts";
import { registerProviderRoutes } from "./routes/providers.ts";
import { registerSessionRoutes } from "./routes/sessions.ts";
import { registerChatRoutes } from "./routes/chat.ts";
import { registerSnapshotRoutes } from "./routes/snapshots.ts";

export type { GatewayContext } from "./context.ts";

export interface BuildServerOptions {
  config?: GatewayConfig;
  logger?: Logger;
  /** 测试注入 fake 上游；生产不传，由 OpenAiCompatibleClient 使用全局 fetch。 */
  fetchImpl?: typeof fetch;
  client?: OpenAiCompatibleClient;
  /** 直接指定 token（测试用），跳过 token 文件读写。 */
  token?: string;
  now?: () => Date;
  secrets?: SecretStore;
  providers?: ProviderStore;
  sessions?: SessionStore;
}

export interface BuiltServer {
  app: FastifyInstance;
  ctx: GatewayContext;
}

/** 免鉴权路径：健康检查与 CORS 预检。 */
const PUBLIC_PATHS = new Set(["/health"]);

/**
 * 构造（但不监听）Gateway 实例。
 * 拆成 build + listen 两步，是为了让 fastify.inject 能在不占端口的前提下测全部路由。
 */
export async function buildServer(options: BuildServerOptions = {}): Promise<BuiltServer> {
  const config = options.config ?? resolveConfig();
  const now = options.now ?? (() => new Date());
  const logger = options.logger ?? new Logger({ dir: config.logDir, toConsole: config.logToConsole });

  const secrets =
    options.secrets ??
    new SecretStore(join(config.dataDir, "secrets.json"), { restrictAcl: config.restrictAcl });
  const providers =
    options.providers ?? new ProviderStore(join(config.dataDir, "providers.json"), { secrets, now });
  const sessions = options.sessions ?? new SessionStore(join(config.dataDir, "sessions.jsonl"), { now });

  let token = options.token ?? null;
  if (token === null) {
    const ensured = await ensureToken(config.tokenFile, { restrictAcl: config.restrictAcl });
    token = ensured.token;
    if (ensured.created) logger.info("token.created", { module: "security", tokenFile: config.tokenFile });
    if (ensured.aclWarning) logger.warn("token.acl", { module: "security", detail: ensured.aclWarning });
  }

  const ctx: GatewayContext = {
    config,
    logger,
    providers,
    secrets,
    sessions,
    registry: new RequestRegistry(),
    client:
      options.client ??
      new OpenAiCompatibleClient({ fetchImpl: options.fetchImpl, idleTimeoutMs: config.idleTimeoutMs }),
    limiter: config.rateLimit ? new TokenBucket(config.rateLimit) : null,
    token,
    now,
    startedAt: Date.now(),
  };

  const app = Fastify({
    // 关掉内置日志：日志格式必须是脱敏后的 JSONL，交给 Logger 统一处理。
    logger: false,
    bodyLimit: 8 * 1024 * 1024,
    trustProxy: false,
  });

  await app.register(cors, {
    origin: (origin, callback) => {
      callback(null, isOriginAllowed(origin));
    },
    methods: ["GET", "POST", "PUT", "DELETE", "OPTIONS"],
    allowedHeaders: ["content-type", "x-wai-token"],
    credentials: false,
    maxAge: 600,
  });

  // 鉴权 + 限流放在 preHandler：这样即使某个路由忘记校验也不会漏。
  app.addHook("preHandler", async (request: FastifyRequest, reply) => {
    const path = request.url.split("?")[0] ?? request.url;
    if (PUBLIC_PATHS.has(path)) return;
    if (request.method === "OPTIONS") return;

    const origin = typeof request.headers.origin === "string" ? request.headers.origin : undefined;
    if (!isOriginAllowed(origin)) {
      throw new GatewayError("OriginNotAllowed", `来源不在白名单：${origin ?? "unknown"}`);
    }
    const presented = readTokenHeader(request.headers as Record<string, unknown>);
    if (!presented || !safeEqual(presented, ctx.token)) {
      throw new GatewayError("Unauthorized", "缺少或错误的 X-WAI-Token");
    }
    if (ctx.limiter) {
      const decision = ctx.limiter.tryConsume();
      if (!decision.allowed) {
        reply.header("retry-after", Math.ceil(decision.retryAfterMs / 1000));
        throw new GatewayError("RateLimited", "请求过于频繁，请稍后重试", { retryable: true });
      }
    }
  });

  app.setErrorHandler((error, request, reply) => {
    const gatewayError = toGatewayError(error);
    // 4xx 是调用方问题，5xx 才是 Gateway 自身问题；两者都只记录元数据，不记录正文。
    const level = gatewayError.statusCode >= 500 ? "error" : "warn";
    ctx.logger.log(level, "request.failed", {
      module: "http",
      method: request.method,
      route: request.url.split("?")[0],
      statusCode: gatewayError.statusCode,
      errorCode: gatewayError.code,
      retryable: gatewayError.retryable,
    });
    reply.code(gatewayError.statusCode).send(gatewayError.toBody());
  });

  registerHealthRoutes(app, ctx);
  registerProviderRoutes(app, ctx);
  registerSessionRoutes(app, ctx);
  registerChatRoutes(app, ctx);
  /*
   * 快照路由放在 Gateway 而不是任务窗格：任务窗格跑在 WebView2 里没有文件系统，
   * AES-256-GCM 加密落盘那一步在那里根本做不到。
   */
  registerSnapshotRoutes(app, ctx);

  app.addHook("onClose", async () => {
    ctx.registry.cancelAll();
    await ctx.logger.flush();
  });

  return { app, ctx };
}

/**
 * 启动 Gateway 并返回实际监听地址。
 * 端口被占用时抛出可读错误，而不是让进程静默退出——Host 需要据此提示用户。
 */
export async function startServer(options: BuildServerOptions = {}): Promise<BuiltServer & { url: string }> {
  const built = await buildServer(options);
  try {
    await built.app.listen({ host: LOOPBACK_HOST, port: built.ctx.config.port });
  } catch (error) {
    built.ctx.logger.error("server.listen.failed", {
      module: "server",
      port: built.ctx.config.port,
      errorCode: (error as NodeJS.ErrnoException).code,
    });
    throw error;
  }
  const address = built.app.server.address();
  const port = typeof address === "object" && address !== null ? address.port : built.ctx.config.port;
  const url = `http://${LOOPBACK_HOST}:${port}`;
  built.ctx.logger.info("server.listening", { module: "server", route: url, port });
  return { ...built, url };
}

/** 直接执行本文件时启动服务；被 import 时只导出工厂函数。 */
const isEntryPoint = (): boolean => {
  const entry = process.argv[1];
  if (!entry) return false;
  try {
    return fileURLToPath(import.meta.url) === entry;
  } catch {
    return false;
  }
};

if (isEntryPoint()) {
  startServer()
    .then(({ url }) => {
      process.stdout.write(`Word Agent Gateway listening on ${url}\n`);
    })
    .catch((error: unknown) => {
      process.stderr.write(`Gateway 启动失败：${(error as Error).message}\n`);
      process.exitCode = 1;
    });
}
