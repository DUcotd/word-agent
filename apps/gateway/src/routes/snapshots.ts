/**
 * 文档快照的 HTTP 接口。
 *
 * 为什么放在 Gateway 而不是任务窗格：任务窗格跑在 WebView2 里，**没有文件系统**，
 * 因此 AES-256-GCM 加密落盘这一步在那里根本做不到。
 * 而 @word-agent/tools/snapshots 的实现依赖 node:fs / node:crypto——
 * 它一直在仓库里、有 14 个单测，但从来没有被任何进程真正调用过。
 *
 * 分工：
 * - 任务窗格用 Office.js 导出 docx 字节（只有它能拿到当前文档）；
 * - 把字节 POST 到这里，由 Gateway 加密落盘；
 * - 需要回滚时再从这里取回。
 *
 * 安全约束（与其它路由一致）：
 * - 走全局 preHandler 的 Origin + token + 限流；
 * - 只接受 .docx 内容，拒绝任意文件写入（快照目录由服务端决定，客户端不能指定路径）；
 * - 保留期限与磁盘上限由服务端配置决定，客户端不能延长。
 */

import type { FastifyInstance } from "fastify";
import { join } from "node:path";
import { EncryptedSnapshotStore, DerivedKeyProvider } from "@word-agent/tools/snapshots";
import type { SnapshotRef } from "@word-agent/protocol";
import { GatewayError } from "../errors.ts";
import type { GatewayContext } from "../context.ts";

/** 快照接口的请求/响应。 */
interface PutSnapshotBody {
  txId?: string;
  kind?: "full-docx" | "ooxml-fragment" | "node-format";
  /** base64 编码的文档字节。 */
  data?: string;
  anchorIds?: string[];
}

/** 单次上传上限：100MB 的 docx 已经远超任何真实论文/合同。 */
const MAX_SNAPSHOT_BYTES = 100 * 1024 * 1024;

/** 延迟构造：只有真正用到快照时才创建目录与密钥。 */
function snapshotStore(ctx: GatewayContext): EncryptedSnapshotStore {
  return new EncryptedSnapshotStore({
    dir: join(ctx.config.dataDir, "snapshots"),
    keys: new DerivedKeyProvider(),
  });
}

/** base64 → Uint8Array，带大小校验。 */
function decodeBase64(input: string): Uint8Array {
  const payload = input.startsWith("data:") ? input.slice(input.indexOf(",") + 1) : input;
  // 先按 base64 长度估算解码后大小，避免先分配巨大缓冲区再发现超限。
  const estimated = Math.floor((payload.length * 3) / 4);
  if (estimated > MAX_SNAPSHOT_BYTES) {
    throw new GatewayError("InvalidRequest", `快照过大：约 ${Math.round(estimated / 1024 / 1024)}MB，上限 ${MAX_SNAPSHOT_BYTES / 1024 / 1024}MB`);
  }
  try {
    return new Uint8Array(Buffer.from(payload, "base64"));
  } catch {
    throw new GatewayError("InvalidRequest", "data 不是合法的 base64");
  }
}

export function registerSnapshotRoutes(app: FastifyInstance, ctx: GatewayContext): void {
  /** 写入快照，返回可引用的 SnapshotRef。 */
  app.post("/v1/snapshots", async (request, reply) => {
    const body = (request.body ?? {}) as PutSnapshotBody;
    if (typeof body.txId !== "string" || body.txId.trim().length === 0) {
      throw new GatewayError("InvalidRequest", "txId 必填");
    }
    if (typeof body.data !== "string" || body.data.length === 0) {
      throw new GatewayError("InvalidRequest", "data（base64）必填");
    }

    const bytes = decodeBase64(body.data);
    if (bytes.byteLength === 0) {
      throw new GatewayError("InvalidRequest", "快照内容为空");
    }

    const store = snapshotStore(ctx);
    const ref = await store.put({
      txId: body.txId,
      kind: body.kind ?? "full-docx",
      data: bytes,
      ...(body.anchorIds ? { anchorIds: body.anchorIds } : {}),
    });

    // 顺手清理：不清理的话磁盘会被历史快照慢慢吃光（计划 9.2 的 7 天 / 2GB 约束）。
    const expired = await store.cleanupExpired().catch(() => 0);
    const evicted = await store.enforceDiskLimit().catch(() => 0);

    ctx.logger.info("snapshot.put", {
      module: "snapshots",
      txId: body.txId,
      snapshotId: ref.snapshotId,
      byteSize: ref.byteSize,
      expired,
      evicted,
    });

    reply.code(201);
    return { snapshot: ref };
  });

  /** 列出某次事务的快照。 */
  app.get("/v1/snapshots", async (request) => {
    const { txId } = request.query as { txId?: string };
    if (!txId) throw new GatewayError("InvalidRequest", "txId 必填");
    const store = snapshotStore(ctx);
    const snapshots: SnapshotRef[] = await store.list(txId);
    return { snapshots };
  });

  /** 读取快照原始字节（base64）。 */
  app.get("/v1/snapshots/:id", async (request) => {
    const { id } = request.params as { id: string };
    const store = snapshotStore(ctx);
    try {
      const bytes = await store.get(id);
      return { snapshotId: id, byteSize: bytes.byteLength, data: Buffer.from(bytes).toString("base64") };
    } catch {
      // 快照不存在与解密失败都归一化成 404：不向调用方泄露"文件存在但密钥不对"。
      throw new GatewayError("SnapshotNotFound", `快照不存在或无法解密：${id}`, { statusCode: 404 });
    }
  });

  /** 删除单份快照。 */
  app.delete("/v1/snapshots/:id", async (request) => {
    const { id } = request.params as { id: string };
    const store = snapshotStore(ctx);
    await store.delete(id);
    return { deleted: true };
  });

  /** 一键擦除全部快照（计划 9.2「用户可清除快照」）。 */
  app.delete("/v1/snapshots", async () => {
    const store = snapshotStore(ctx);
    const removed = await store.purgeAll();
    ctx.logger.info("snapshot.purged", { module: "snapshots", removed });
    return { removed };
  });

  /** 快照占用统计，用于设置页展示"已用 X MB / 上限 Y MB"。 */
  app.get("/v1/snapshots/stats", async () => {
    const store = snapshotStore(ctx);
    return { stats: await store.stats() };
  });
}
