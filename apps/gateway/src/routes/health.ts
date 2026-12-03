/**
 * GET /health：加载项与 supervisor 用来判断 Gateway 是否就绪。
 *
 * 刻意不返回任何 Provider 细节与密钥状态，只给计数：健康检查可能被日志采集。
 */

import type { FastifyInstance } from "fastify";
import { GATEWAY_VERSION } from "../config.ts";
import type { GatewayContext } from "../context.ts";

export interface HealthResponse {
  ok: boolean;
  version: string;
  uptimeMs: number;
  providers: number;
}

/** 注册健康检查路由。 */
export function registerHealthRoutes(app: FastifyInstance, ctx: GatewayContext): void {
  app.get("/health", async (): Promise<HealthResponse> => {
    const providers = await ctx.providers.list();
    return {
      ok: true,
      version: GATEWAY_VERSION,
      uptimeMs: Date.now() - ctx.startedAt,
      providers: providers.length,
    };
  });
}
