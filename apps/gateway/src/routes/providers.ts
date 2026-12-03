/**
 * /v1/providers 路由：列表、新增/更新、删除、能力探测。
 *
 * 返回体一律经 toView 处理：即使 ProviderRecord 将来新增敏感字段，
 * 也不会因为忘记过滤而泄漏到 HTTP 响应里。
 */

import type { FastifyInstance } from "fastify";
import { GatewayError } from "../errors.ts";
import { probeProvider } from "../providers/probe.ts";
import { providerInputSchema, type ProviderView } from "../providers/types.ts";
import type { GatewayContext } from "../context.ts";

/** 对外视图：去掉内部字段，只保留 hasSecret。 */
function toView(provider: ProviderView): Record<string, unknown> {
  const { hasSecret, ...rest } = provider;
  return { ...rest, hasSecret };
}

/** 注册 Provider 管理路由。 */
export function registerProviderRoutes(app: FastifyInstance, ctx: GatewayContext): void {
  app.get("/v1/providers", async () => {
    const providers = await ctx.providers.list();
    return { providers: providers.map(toView) };
  });

  app.post("/v1/providers", async (request, reply) => {
    const parsed = providerInputSchema.safeParse(request.body);
    if (!parsed.success) {
      throw new GatewayError("InvalidRequest", "Provider 参数不合法", {
        detail: parsed.error.issues.map((issue) => `${issue.path.join(".")}: ${issue.message}`),
      });
    }
    const provider = await ctx.providers.upsert(parsed.data);
    ctx.logger.info("provider.upserted", {
      module: "providers",
      providerId: provider.id,
      model: provider.model,
      hasSecret: provider.hasSecret,
    });
    reply.code(200);
    return { provider: toView(provider) };
  });

  app.delete("/v1/providers/:id", async (request) => {
    const { id } = request.params as { id: string };
    const removed = await ctx.providers.remove(id);
    if (!removed) throw new GatewayError("ProviderNotFound", `Provider 不存在：${id}`);
    ctx.logger.info("provider.removed", { module: "providers", providerId: id });
    return { removed: true };
  });

  app.post("/v1/providers/:id/probe", async (request) => {
    const { id } = request.params as { id: string };
    const provider = await ctx.providers.get(id);
    if (!provider) throw new GatewayError("ProviderNotFound", `Provider 不存在：${id}`);
    const apiKey = await ctx.secrets.get(id);
    const result = await probeProvider(provider, { apiKey, client: ctx.client, now: ctx.now });
    const updated = await ctx.providers.updateCapability(id, result.capability);
    ctx.logger.info("provider.probed", {
      module: "providers",
      providerId: id,
      streaming: result.capability.streaming,
      functionCalling: result.capability.functionCalling,
      parallelToolCalls: result.capability.parallelToolCalls,
      checks: result.checks.map((check) => ({ id: check.id, ok: check.ok, durationMs: check.durationMs })),
    });
    return {
      capability: result.capability,
      checks: result.checks,
      provider: updated ? toView(updated) : null,
    };
  });
}
