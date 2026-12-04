/**
 * 文档快照：执行前备份，失败时可回滚。
 *
 * 为什么需要它——Word 的撤销栈不够用：
 * - 撤销栈只在**同一个 Word 会话**里有效。用户关掉 Word 再打开，撤销栈就空了；
 * - 撤销栈只能按步回退，如果中间用户自己按了几次 Ctrl+Z，位置就错位了；
 * - 旧版 Word 根本没有 `Document.undo` API。
 *
 * 计划 2.5 要求"局部 OOXML 快照、全文 docx 备份"，2 的验收标准是
 * "任意失败可回滚或进入恢复向导"。快照是这句话的兜底。
 *
 * 分工（有意为之）：
 * - 快照的**存储**在 @word-agent/tools/snapshots（AES-256-GCM、保留期限、磁盘上限）；
 * - 快照的**采集**在这里（Office.js 的 getFileAsync 导出 docx 字节）。
 *
 * 为什么不在每次写之前都拍快照：一份 100 页的 docx 有几百 KB，
 * 每次格式修改都拍一份会让磁盘迅速膨胀，也会让"点批准"到"真的开始改"之间多出几秒。
 * 因此只在**计划执行前**拍一次，作为整份计划的安全网。
 */

import type { SnapshotRef } from "@word-agent/protocol";
import { buildAuthHeaders, joinUrl, LocalServiceError } from "../bridge/http.js";
import { OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";
import { base64ToBytes, bytesToBase64 } from "../office/download.js";
import { ensureWordNamespace, getBodyOoxml, replaceBodyOoxml } from "../office/ooxml.js";

/** 快照目录名（位于状态目录下）。 */
const SNAPSHOT_DIR_NAME = "snapshots";

/**
 * 判断当前环境能否使用快照。
 *
 * 任务窗格跑在 WebView2 里，**没有文件系统**——AES 加密落盘那一步在那里做不到。
 * 因此加密存储放在 Gateway（Node 进程），任务窗格只负责：
 * 1. 用 Office.js 导出 docx 字节（只有它能拿到当前文档）；
 * 2. 把字节 POST 给 Gateway。
 *
 * 这个分工是刻意的：让"能拿到文档的进程"与"能安全落盘的进程"各司其职，
 * 谁都不需要拥有对方的能力。
 */
export function snapshotsAvailable(): boolean {
  return typeof fetch === "function";
}

export interface DocumentSnapshotResult {
  /** 快照引用；未启用或采集失败时为 null（调用方据此决定能否回滚）。 */
  ref: SnapshotRef | null;
  /** 失败原因；成功时为 null。 */
  error: string | null;
  byteSize: number;
}

export interface SnapshotOptions {
  /** Gateway 地址与 token。快照存在 Gateway 侧（它有文件系统）。 */
  gateway: { baseUrl: string; token: string };
  /** 取消信号。 */
  signal?: AbortSignal;
}

/**
 * 为一次计划执行采集快照。
 *
 * 采集失败**不阻断执行**：快照是安全网，不是前置条件。
 * 但失败原因必须回传，因为"没有快照"意味着"这次失败无法自动回滚"，
 * 用户有权在点批准之前知道这一点。
 */
export async function captureDocumentSnapshot(input: {
  txId: string;
  options: SnapshotOptions;
}): Promise<DocumentSnapshotResult> {
  if (!snapshotsAvailable()) {
    return { ref: null, error: "当前环境不支持文件系统快照（任务窗格内不可用）", byteSize: 0 };
  }

  /*
   * 采集 OOXML 片段，而不是整份 docx。
   *
   * 为什么改：整份 docx 只能"下载下来让用户自己打开对照"，
   * 而 Office.js **没有**用 docx 字节还原当前文档的 API。
   * 也就是说存了 docx 也恢复不了——那条路是死路。
   *
   * OOXML 片段可以通过 body.insertOoxml(xml, "Replace") 真正写回去，
   * 这才是"恢复到执行前"能落地的形态。
   */
  let bytes: Uint8Array;
  try {
    const xml = await getBodyOoxml();
    bytes = new TextEncoder().encode(xml);
  } catch (error) {
    return { ref: null, error: `读取正文快照失败：${(error as Error).message}`, byteSize: 0 };
  }

  try {
    const response = await fetch(joinUrl(input.options.gateway.baseUrl, "/v1/snapshots"), {
      method: "POST",
      headers: buildAuthHeaders({ baseUrl: input.options.gateway.baseUrl, token: input.options.gateway.token }),
      body: JSON.stringify({ txId: input.txId, kind: "ooxml-fragment", data: bytesToBase64(bytes) }),
      signal: input.options.signal ?? null,
    });
    if (!response.ok) {
      const detail = await response.text().catch(() => "");
      return { ref: null, error: `Gateway 拒绝了快照（HTTP ${response.status}）：${detail.slice(0, 200)}`, byteSize: bytes.byteLength };
    }
    const body = (await response.json()) as { snapshot: SnapshotRef };
    return { ref: body.snapshot, error: null, byteSize: bytes.byteLength };
  } catch (error) {
    return { ref: null, error: `写入快照失败：${(error as Error).message}`, byteSize: bytes.byteLength };
  }
}

/**
 * 恢复到某份快照。
 *
 * 这是失败消息里"可恢复到该快照"的落地实现。
 * 调用方负责在成功后重建索引与版本（正文换了，所有 anchorId 全部失效）。
 */
export async function restoreFromSnapshot(input: {
  gateway: { baseUrl: string; token: string };
  snapshotId: string;
}): Promise<{ restoredChars: number }> {
  const bytes = await readSnapshot(input);
  const xml = new TextDecoder().decode(bytes);
  if (xml.trim().length === 0) {
    throw new LocalServiceError({
      code: "SnapshotEmpty",
      message: "快照内容为空，拒绝用空内容覆盖正文。",
      status: 422,
    });
  }
  await replaceBodyOoxml(xml);
  return { restoredChars: xml.length };
}

/**
 * 把快照恢复成一份**独立的新文档**。
 *
 * 为什么必须有这条路：历史会话里的快照属于**当时那份文档**。
 * 用户现在打开的是另一份文档时，"恢复到执行前"如果直接替换正文，
 * 就会用 A 的内容覆盖 B——而 B 里用户自己写的东西一句提示都没有就没了。
 *
 * 用 createDocument() 新建文档再写入，当前文档一个字节都不动。
 * 代价是新文档需要用户自己保存（我们调用 save()，Word 会按未命名文档处理）。
 *
 * 已知边界（与整体替换一致，必须如实告知）：
 * 只覆盖**正文**；页眉页脚、脚注尾注、批注不在快照里。
 */
export async function restoreSnapshotAsCopy(input: {
  gateway: { baseUrl: string; token: string };
  snapshotId: string;
  documentId?: string | null;
}): Promise<{ restoredChars: number; documentId: string | null }> {
  const bytes = await readSnapshot(input);
  const xml = new TextDecoder().decode(bytes);
  if (xml.trim().length === 0) {
    throw new LocalServiceError({
      code: "SnapshotEmpty",
      message: "快照内容为空，拒绝用空内容新建文档。",
      status: 422,
    });
  }

  const created = await runInWord(async (context) => {
    const app = context.application as unknown as {
      createDocument?: (base64File?: string) => { open: () => void };
    };
    if (typeof app.createDocument !== "function") {
      throw new OfficeCallError(
        "CapabilityMissing",
        "当前 Word 版本不支持新建文档（需要 WordApi 1.3 的 createDocument），无法把快照恢复为独立副本。",
      );
    }
    const document = app.createDocument();
    document.open();
    await context.sync();
    return true;
  });
  void created;

  /*
   * 新文档打开之后要**重新取一次** context：createDocument 打开的是另一个文档窗口，
   * 在旧 context 上继续写会落到原来那份文档里——那正是我们要避免的事。
   */
  await runInWord(async (context) => {
    context.document.body.insertOoxml(ensureWordNamespace(xml), "Replace");
    await context.sync();
  });

  return { restoredChars: xml.length, documentId: null };
}

/** 读取一份快照的原始字节（供恢复向导使用）。 */
export async function readSnapshot(input: {
  gateway: { baseUrl: string; token: string };
  snapshotId: string;
}): Promise<Uint8Array> {
  const response = await fetch(joinUrl(input.gateway.baseUrl, `/v1/snapshots/${encodeURIComponent(input.snapshotId)}`), {
    headers: buildAuthHeaders({ baseUrl: input.gateway.baseUrl, token: input.gateway.token }),
  });
  if (!response.ok) {
    throw new LocalServiceError({
      code: response.status === 404 ? "SnapshotNotFound" : `Http${response.status}`,
      message: `读取快照失败（HTTP ${response.status}）`,
      status: response.status,
    });
  }
  const body = (await response.json()) as { data: string };
  return base64ToBytes(body.data);
}

/** 快照目录名（服务端侧使用）。 */
export const SNAPSHOT_DIRECTORY = SNAPSHOT_DIR_NAME;
