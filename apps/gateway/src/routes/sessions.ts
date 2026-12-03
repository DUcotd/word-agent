/**
 * /v1/sessions：会话持久化（GET 列表 / GET 单条 / PUT 覆盖写 / DELETE）。
 *
 * 加载项自己也会存 IndexedDB，这里存在的意义是"换机器/换窗格仍能恢复上下文"，
 * 因此不做增量补丁，只接受整条覆盖，避免两侧合并逻辑产生分歧。
 */

import type { FastifyInstance } from "fastify";
import { z } from "zod";
import type { ChatMessage } from "@word-agent/protocol";
import { GatewayError } from "../errors.ts";
import type { GatewayContext } from "../context.ts";

const messageSchema = z.object({
  role: z.enum(["system", "user", "assistant", "tool"]),
  content: z.union([
    z.string(),
    z.array(
      z.object({
        type: z.enum(["text", "image"]),
        text: z.string().optional(),
        imageUrl: z.string().optional(),
      }),
    ),
  ]),
  name: z.string().optional(),
  toolCallId: z.string().optional(),
  toolCalls: z
    .array(z.object({ id: z.string(), name: z.string(), arguments: z.string() }))
    .optional(),
});

const putSessionSchema = z
  .object({
    sessionId: z.string().min(1).max(128),
    title: z.string().max(200).optional(),
    providerId: z.string().max(64).nullable().optional(),
    model: z.string().max(200).nullable().optional(),
    messages: z.array(messageSchema).max(2000),
  })
  .strict();

/** 注册会话路由。 */
export function registerSessionRoutes(app: FastifyInstance, ctx: GatewayContext): void {
  app.get("/v1/sessions", async (request) => {
    const query = request.query as { limit?: string };
    const limit = query.limit ? Number.parseInt(query.limit, 10) : 50;
    const sessions = await ctx.sessions.list(Number.isFinite(limit) ? limit : 50);
    return { sessions };
  });

  app.get("/v1/sessions/:id", async (request) => {
    const { id } = request.params as { id: string };
    const session = await ctx.sessions.get(id);
    if (!session) throw new GatewayError("InvalidRequest", `会话不存在：${id}`, { statusCode: 404 });
    return { session };
  });

  app.put("/v1/sessions", async (request) => {
    const parsed = putSessionSchema.safeParse(request.body);
    if (!parsed.success) {
      throw new GatewayError("InvalidRequest", "会话参数不合法", {
        detail: parsed.error.issues.map((issue) => `${issue.path.join(".")}: ${issue.message}`),
      });
    }
    const session = await ctx.sessions.put({
      sessionId: parsed.data.sessionId,
      title: parsed.data.title,
      providerId: parsed.data.providerId,
      model: parsed.data.model,
      messages: parsed.data.messages as ChatMessage[],
    });
    ctx.logger.info("session.saved", {
      module: "sessions",
      sessionId: session.sessionId,
      messageCount: session.messages.length,
    });
    return { session };
  });

  app.delete("/v1/sessions/:id", async (request) => {
    const { id } = request.params as { id: string };
    const removed = await ctx.sessions.remove(id);
    if (!removed) throw new GatewayError("InvalidRequest", `会话不存在：${id}`, { statusCode: 404 });
    return { removed: true };
  });
}
