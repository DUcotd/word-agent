/**
 * POST /v1/chat（SSE）与 POST /v1/chat/cancel。
 *
 * 关键约束（INTERFACES.md 第 6 节）：
 * - 事件与 protocol 的 StreamEvent **完全一致**，不额外包装；
 * - 逐事件 flush，客户端能立刻看到首 token；
 * - 客户端断开必须中止上游请求，避免继续计费；
 * - 上游非 200 / 超时 / 取消统一转成 StreamEvent.error（headers 已发出后）。
 *
 * 错误分两段处理：
 *   1) 建立流之前的校验失败（鉴权、限流、Provider 不存在、无密钥、未授权外发）→ HTTP 状态码 + JSON；
 *   2) 流已开始后的失败 → SSE 的 error 事件 + done(finishReason="error")。
 * 这样客户端既能用状态码做前置判断，也能在长连接中拿到结构化错误。
 */

import type { FastifyInstance, FastifyReply } from "fastify";
import { z } from "zod";
import type { ChatMessage, StreamEvent } from "@word-agent/protocol";
import { GatewayError, toGatewayError } from "../errors.ts";
import { encodeSseEvent, errorEvent, mapUpstreamChunk } from "./chatService.ts";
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
  toolCalls: z.array(z.object({ id: z.string(), name: z.string(), arguments: z.string() })).optional(),
});

const chatRequestSchema = z
  .object({
    requestId: z.string().min(1).max(128),
    providerId: z.string().min(1).max(64),
    model: z.string().min(1).max(200),
    messages: z.array(messageSchema).min(1).max(500),
    tools: z
      .array(z.object({ name: z.string(), description: z.string(), parameters: z.unknown() }))
      .max(128)
      .optional(),
    temperature: z.number().min(0).max(2).optional(),
    maxTokens: z.number().int().positive().max(1_000_000).optional(),
    stream: z.boolean().optional(),
    vendorConsent: z.boolean().optional(),
  })
  .strict();

export type ChatRequestBody = z.infer<typeof chatRequestSchema>;

const cancelSchema = z.object({ requestId: z.string().min(1).max(128) }).strict();

/**
 * 写入一段 SSE 文本；返回 false 表示内核缓冲区已满。
 * 这里不做复杂的背压队列：加载项的消费速度远高于 token 生成速度，
 * 只需要在极端情况下让出事件循环，避免内存无上限增长。
 */
function writeChunk(reply: FastifyReply, text: string): boolean {
  return reply.raw.write(text);
}

async function writeEvent(reply: FastifyReply, event: StreamEvent): Promise<void> {
  const ok = writeChunk(reply, encodeSseEvent(event));
  if (!ok) {
    await new Promise<void>((resolve) => reply.raw.once("drain", () => resolve()));
  }
}

/** 注册对话路由。 */
export function registerChatRoutes(app: FastifyInstance, ctx: GatewayContext): void {
  app.post("/v1/chat", async (request, reply) => {
    const parsed = chatRequestSchema.safeParse(request.body);
    if (!parsed.success) {
      throw new GatewayError("InvalidRequest", "对话请求参数不合法", {
        detail: parsed.error.issues.map((issue) => `${issue.path.join(".")}: ${issue.message}`),
      });
    }
    const body = parsed.data;

    const provider = await ctx.providers.get(body.providerId);
    if (!provider) throw new GatewayError("ProviderNotFound", `Provider 不存在：${body.providerId}`);
    if (!provider.enabled) {
      throw new GatewayError("ProviderNotFound", `Provider 已停用：${body.providerId}`);
    }
    const apiKey = await ctx.secrets.get(provider.id);
    if (!apiKey && !provider.isLocal) {
      throw new GatewayError("SecretMissing", `Provider 未配置 API Key：${provider.id}`);
    }
    // 数据外发授权：本地模型不涉及外发，远程 Provider 必须由调用方显式声明。
    if (ctx.config.requireVendorConsent && !provider.isLocal && body.vendorConsent !== true) {
      throw new GatewayError("VendorConsentRequired", "未获得供应商数据外发授权（vendorConsent）");
    }

    const active = ctx.registry.register(body.requestId);
    const { controller } = active;
    const startedAt = Date.now();
    let timedOut = false;
    let streamedEvents = 0;

    // 总超时：到点直接中止上游，客户端会收到 UpstreamTimeout。
    const timeoutTimer = setTimeout(() => {
      timedOut = true;
      controller.abort(new Error("request-timeout"));
    }, ctx.config.requestTimeoutMs);
    timeoutTimer.unref?.();

    // 客户端断开：立刻中止上游，避免"用户已经关窗格但仍在计费"。
    let clientGone = false;
    const onClose = (): void => {
      clientGone = true;
      if (!controller.signal.aborted) controller.abort(new Error("client-disconnected"));
    };
    reply.raw.on("close", onClose);

    reply.hijack();
    reply.raw.writeHead(200, {
      "content-type": "text/event-stream; charset=utf-8",
      "cache-control": "no-cache, no-transform",
      connection: "keep-alive",
      "x-accel-buffering": "no",
    });

    const emit = async (event: StreamEvent): Promise<void> => {
      streamedEvents += 1;
      await writeEvent(reply, event);
    };

    try {
      await emit({ type: "start", requestId: body.requestId, model: body.model });
      for await (const chunk of ctx.client.streamChat(
        {
          provider,
          apiKey,
          model: body.model,
          messages: body.messages as ChatMessage[],
          // zod 的 z.unknown() 会把 parameters 推断成可选；OpenAI 线格式要求必填，缺省补空对象。
          tools: body.tools?.map((tool) => ({
            name: tool.name,
            description: tool.description,
            parameters: tool.parameters ?? {},
          })),
          temperature: body.temperature,
          maxTokens: body.maxTokens,
        },
        controller.signal,
      )) {
        if (clientGone) break;
        const event = mapUpstreamChunk(chunk, body.requestId);
        if (event) await emit(event);
      }
    } catch (error) {
      const gatewayError = normalizeChatError(error, {
        providerId: provider.id,
        timedOut,
        aborted: controller.signal.aborted && !timedOut,
        clientGone,
      });
      ctx.logger.warn("chat.failed", {
        module: "chat",
        requestId: body.requestId,
        providerId: provider.id,
        model: body.model,
        errorCode: gatewayError.code,
        retryable: gatewayError.retryable,
        durationMs: Date.now() - startedAt,
      });
      if (!clientGone) {
        await emit(errorEvent(body.requestId, gatewayError.code, gatewayError.message, gatewayError.retryable));
        await emit({ type: "done", requestId: body.requestId, finishReason: "error" });
      }
    } finally {
      clearTimeout(timeoutTimer);
      reply.raw.off("close", onClose);
      ctx.registry.release(body.requestId);
      if (!clientGone && !reply.raw.writableEnded) reply.raw.end();
      ctx.logger.info("chat.finished", {
        module: "chat",
        requestId: body.requestId,
        providerId: provider.id,
        model: body.model,
        messageCount: body.messages.length,
        messageChars: body.messages.reduce(
          (sum, message) => sum + (typeof message.content === "string" ? message.content.length : 0),
          0,
        ),
        toolCount: body.tools?.length ?? 0,
        streamEvents: streamedEvents,
        durationMs: Date.now() - startedAt,
        cancelled: controller.signal.aborted,
      });
    }
  });

  app.post("/v1/chat/cancel", async (request) => {
    const parsed = cancelSchema.safeParse(request.body);
    if (!parsed.success) {
      throw new GatewayError("InvalidRequest", "取消请求需要 requestId");
    }
    const outcome = ctx.registry.cancel(parsed.data.requestId);
    ctx.logger.info("chat.cancel", {
      module: "chat",
      requestId: parsed.data.requestId,
      found: outcome.found,
    });
    // 找不到不代表失败：请求可能已经正常结束，客户端不需要为此报错。
    return { cancelled: outcome.found, requestId: parsed.data.requestId };
  });
}

/**
 * 把任意异常收敛成 GatewayError。
 * 特别处理两种"看起来像失败其实不是"的情况：
 * - 客户端断开导致的 abort 不是上游错误，用 Cancelled 表示；
 * - 总超时触发的 abort 要报 UpstreamTimeout，才能让 UI 提示"可重试"。
 */
function normalizeChatError(
  error: unknown,
  context: { providerId: string; timedOut: boolean; aborted: boolean; clientGone: boolean },
): GatewayError {
  if (context.timedOut) {
    return new GatewayError("UpstreamTimeout", "上游响应超时", { retryable: true });
  }
  if (context.clientGone) {
    return new GatewayError("Cancelled", "客户端已断开", { retryable: false });
  }
  const gatewayError = toGatewayError(error);
  if (gatewayError.code === "Internal" && context.aborted) {
    return new GatewayError("Cancelled", "请求已取消", { retryable: false });
  }
  return gatewayError;
}
