/** 测试公用工具：临时目录、假上游、构造隔离的 Gateway 实例。 */

import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Logger } from "../src/logging/logger.ts";
import type { SecretStore } from "../src/providers/secrets.ts";
import type { ProviderStore } from "../src/providers/store.ts";
import type { SessionStore } from "../src/sessions/store.ts";
import { buildServer, type BuildServerOptions, type BuiltServer } from "../src/server.ts";
import { resolveConfig, type GatewayConfig } from "../src/config.ts";

export interface TempDir {
  path: string;
  cleanup: () => Promise<void>;
}

/** 创建独立临时目录；测试之间不能共享 dataDir，否则 provider/token 会互相污染。 */
export async function makeTempDir(prefix = "wai-gateway-test-"): Promise<TempDir> {
  const path = await mkdtemp(join(tmpdir(), prefix));
  return {
    path,
    cleanup: async () => {
      await rm(path, { recursive: true, force: true });
    },
  };
}

/** 测试配置：关闭限流与 ACL，避免依赖外部命令。 */
export function testConfig(dataDir: string, overrides: Partial<GatewayConfig> = {}): GatewayConfig {
  const base = resolveConfig({ WAI_GATEWAY_DATA_DIR: dataDir, WAI_RESTRICT_ACL: "0" });
  return {
    ...base,
    dataDir,
    tokenFile: join(dataDir, "gateway.token"),
    logDir: join(dataDir, "logs"),
    rateLimit: null,
    restrictAcl: false,
    logToConsole: false,
    ...overrides,
  };
}

/** 构造测试用 SSE 上游响应体。 */
export function sseResponse(chunks: string[]): Response {
  const encoder = new TextEncoder();
  const stream = new ReadableStream<Uint8Array>({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(encoder.encode(chunk));
      controller.close();
    },
  });
  return new Response(stream, {
    status: 200,
    headers: { "content-type": "text/event-stream" },
  });
}

export interface FakeUpstreamCall {
  url: string;
  init: RequestInit | undefined;
}

export interface FakeUpstream {
  fetchImpl: typeof fetch;
  calls: FakeUpstreamCall[];
}

/** 可编程的假上游：按 URL 匹配返回预设响应，并记录调用参数供断言。 */
export function fakeUpstream(
  handler: (url: string, init: RequestInit | undefined, callIndex: number) => Response | Promise<Response>,
): FakeUpstream {
  const calls: FakeUpstreamCall[] = [];
  const fetchImpl = (async (input: string | URL, init?: RequestInit) => {
    const url = typeof input === "string" ? input : input.toString();
    calls.push({ url, init });
    return handler(url, init, calls.length - 1);
  }) as typeof fetch;
  return { fetchImpl, calls };
}

export interface TestGateway extends BuiltServer {
  secrets: SecretStore;
  providers: ProviderStore;
  sessions: SessionStore;
  token: string;
  dataDir: TempDir;
  close: () => Promise<void>;
}

/** 构建一个使用临时目录与假上游的 Gateway，测试结束时调用 close。 */
export async function makeGateway(
  options: { config?: Partial<GatewayConfig>; upstream?: FakeUpstream; extra?: BuildServerOptions } = {},
): Promise<TestGateway> {
  const dataDir = await makeTempDir();
  const config = testConfig(dataDir.path, options.config ?? {});
  const logger = new Logger({ dir: null });
  const built = await buildServer({
    config,
    logger,
    token: "test-token-0123456789",
    fetchImpl: options.upstream?.fetchImpl,
    ...options.extra,
  });
  return {
    ...built,
    // 常用依赖直接挂到返回值上，测试里不必每次写 gw.ctx.secrets。
    secrets: built.ctx.secrets,
    providers: built.ctx.providers,
    sessions: built.ctx.sessions,
    token: "test-token-0123456789",
    dataDir,
    close: async () => {
      await built.app.close();
      await dataDir.cleanup();
    },
  };
}

/** 带鉴权头的注入请求。 */
export function authed(token: string, extra: Record<string, string> = {}): Record<string, string> {
  return { "x-wai-token": token, ...extra };
}
