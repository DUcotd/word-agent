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
    /**
     * 数据外发授权。
     *
     * 保留布尔形式（向后兼容），但**推荐**用 vendorConsentTarget 绑定目的地：
     * 布尔值只说明"用户同意外发"，说不清"发给谁"。用户换了一家服务商之后，
     * 旧的同意仍然会被当作有效——而它其实从未覆盖过这个新地址。
     */
    vendorConsent: z.boolean().optional(),
    /**
     * 用户确认外发时**看到的目的地**（Provider 的 baseUrl）。
     *
     * 网关会把它与当前 Provider 的实际地址比对：不一致即视为未授权。
     * 这是"授权与目的地绑定"的落地形式。
     */
    vendorConsentTarget: z.string().min(1).max(2048).optional(),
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

/**
 * 等待内核缓冲区排空。
 *
 * 只等 `drain` 是不够的：连接在等待期间断开时，`drain` **永远不会触发**
 * （可写流被销毁后不会再排空），于是这条 await 一直挂着——
 * 上游已经中止了，但请求永远走不到 finally，取消表里那条记录也就永远不释放。
 *
 * 因此同时监听 close / error，并在 signal 中止时立刻退出等待。
 * 返回 false 表示"连接已经没了，别再写了"。
 */
function waitForDrain(reply: FastifyReply, signal: AbortSignal): Promise<boolean> {
  const raw = reply.raw;
  if (raw.destroyed || raw.writableEnded) return Promise.resolve(false);

  return new Promise<boolean>((resolve) => {
    let settled = false;
    const finish = (writable: boolean): void => {
      if (settled) return;
      settled = true;
      raw.off("drain", onDrain);
      raw.off("close", onClose);
      raw.off("error", onClose);
      signal.removeEventListener("abort", onAbort);
      resolve(writable);
    };
    const onDrain = (): void => finish(true);
    const onClose = (): void => finish(false);
    const onAbort = (): void => finish(false);

    raw.once("drain", onDrain);
    raw.once("close", onClose);
    raw.once("error", onClose);
    if (signal.aborted) {
      finish(false);
      return;
    }
    signal.addEventListener("abort", onAbort, { once: true });
  });
}

/** 写入一个事件；连接已断开时返回 false，调用方据此停止整条流。 */
async function writeEvent(reply: FastifyReply, event: StreamEvent, signal: AbortSignal): Promise<boolean> {
  if (reply.raw.destroyed || reply.raw.writableEnded) return false;
  const ok = writeChunk(reply, encodeSseEvent(event));
  if (ok) return true;
  return waitForDrain(reply, signal);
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
    /*
     * 数据外发授权：本地模型不涉及外发，远程 Provider 必须由调用方显式声明。
     *
     * 关键改动：授权必须**绑定目的地**。
     *
     * 之前只检查一个布尔值：用户为服务商 A 勾了"同意外发"，之后把地址改成 B，
     * 那个 true 依然有效——于是文档内容被发往一个用户从未确认过的地址。
     * 现在要求 vendorConsentTarget 与 Provider 的实际 baseUrl 一致；
     * 只有布尔值而没有目标时，仍然接受（向后兼容），但会记一条审计日志，
     * 让"谁在什么授权下发了什么"可查。
     */
    if (ctx.config.requireVendorConsent && !provider.isLocal) {
      if (body.vendorConsent !== true) {
        throw new GatewayError("VendorConsentRequired", "未获得供应商数据外发授权（vendorConsent）");
      }
      const target = normalizeConsentTarget(body.vendorConsentTarget);
      const actual = normalizeConsentTarget(provider.baseUrl);
      if (target !== null && target !== actual) {
        ctx.logger.warn("chat.consent_target_mismatch", {
          module: "chat",
          providerId: provider.id,
          // 只记地址，不记任何消息内容。
          consentTarget: target,
          actualTarget: actual,
        });
        throw new GatewayError(
          "VendorConsentRequired",
          `外发授权与实际服务地址不一致（授权的是 ${target}，当前是 ${actual}）。请重新确认要发送到哪个地址。`,
        );
      }
      if (target === null) {
        ctx.logger.info("chat.consent_unbound", {
          module: "chat",
          providerId: provider.id,
          actualTarget: actual,
          note: "调用方只给了布尔授权，未绑定目的地",
        });
      }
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

    /*
     * emit 返回 false 表示连接已经没了：此时继续写只会抛 ERR_STREAM_WRITE_AFTER_END，
     * 而那个异常会盖掉真正的原因（客户端断开）。
     */
    const emit = async (event: StreamEvent): Promise<boolean> => {
      streamedEvents += 1;
      return writeEvent(reply, event, controller.signal);
    };

    try {
      if (!(await emit({ type: "start", requestId: body.requestId, model: body.model }))) return;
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
        if (event && !(await emit(event))) break;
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
        const wrote = await emit(errorEvent(body.requestId, gatewayError.code, gatewayError.message, gatewayError.retryable));
        if (wrote) await emit({ type: "done", requestId: body.requestId, finishReason: "error" });
      }
    } finally {
      clearTimeout(timeoutTimer);
      reply.raw.off("close", onClose);
      // 带上 entry：同 id 的新请求可能已经顶替了这条，不能把它的注册删掉。
      ctx.registry.release(body.requestId, active);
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
 * 归一化"外发目的地"。
 *
 * 只比较 scheme + host + port + path：大小写、末尾斜杠、默认端口的写法差异
 * 不应该让一次合法授权被判成不匹配（那会逼着用户反复确认同一个地址）。
 */
export function normalizeConsentTarget(value: string | null | undefined): string | null {
  const trimmed = value?.trim();
  if (!trimmed) return null;
  try {
    const url = new URL(trimmed);
    const path = url.pathname.replace(/\/+$/, "");
    const port = url.port === "" ? "" : `:${url.port}`;
    return `${url.protocol}//${url.hostname.toLowerCase()}${port}${path}`;
  } catch {
    return trimmed.replace(/\/+$/, "").toLowerCase();
  }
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
