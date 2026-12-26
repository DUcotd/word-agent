/**
 * 「恢复到执行前」的安全封装。
 *
 * 恢复本身是**破坏性**的：整体替换正文。如果用户点错了一次，
 * 没有备份就再也回不来——"最后一道兜底"反而成了最危险的操作。
 *
 * 所以恢复前先给当前正文拍一份快照。拍失败不阻断恢复
 * （恢复是用户明确要求的动作），但必须如实回报"这次没有备份"。
 *
 * 抽成独立函数而不是写在组件里，是因为"先备份再恢复"这个顺序
 * 是这一整块唯一的正确性要求，必须能在 Node 里断言。
 *
 * 跨文档约束（这是本模块最重要的一条）：
 * 历史会话里的快照属于**当时那份文档**。用户现在打开的是另一份文档时，
 * 直接按 snapshotId 恢复就会用 A 的正文覆盖 B——而 B 里用户自己的内容
 * 一句提示都没有就没了。因此恢复前必须核对文档身份，见 restoreDocumentIdentity。
 */

import type { SnapshotRef } from "@word-agent/protocol";
import { captureDocumentSnapshot, restoreFromSnapshot } from "./snapshot.js";
import { sha256Hex } from "@word-agent/protocol";

export interface RestoreWithBackupResult {
  restoredChars: number;
  /** 恢复前那份正文的备份 id；没拍到就是 null。 */
  backupId: string | null;
  /** 没拍成的原因；拍成了就是 null。 */
  backupError: string | null;
}

export interface RestoreWithBackupDeps {
  capture?: (input: { txId: string; options: { gateway: { baseUrl: string; token: string } } }) => Promise<{
    ref: SnapshotRef | null;
    error: string | null;
  }>;
  restore?: (input: { gateway: { baseUrl: string; token: string }; snapshotId: string }) => Promise<{ restoredChars: number }>;
  /**
   * 把快照恢复成一份**独立的新文档**（跨文档恢复的唯一安全形态）。
   *
   * 缺省时跨文档恢复会失败关闭，而不是退回"直接替换当前正文"——
   * 那条退路会静默覆盖用户当前文档。
   */
  restoreAsCopy?: (input: { gateway: { baseUrl: string; token: string }; snapshotId: string; documentId?: string | null }) => Promise<{
    restoredChars: number;
    /** 新文档的标识；拿不到时为 null。 */
    documentId?: string | null;
  }>;
  now?: () => number;
}

/**
 * 快照与当前文档是否是同一份。
 *
 * 为什么要比"文档身份"而不是只比 snapshotId：
 * 历史会话里存的是**当时**那份文档的快照。用户在同一台机器上打开了另一份文档
 * （很常见：论文正文 + 附录、合同模板 + 已填好的版本），
 * 再从历史里点"恢复到执行前"，就会把 A 的正文写进 B。
 *
 * 判定规则（失败关闭）：
 * - 两边都有 fullName 且不同 → 不是同一份；
 * - 一边有一边没有 → 无法确认，按"不是同一份"处理，要求用户显式选择"恢复为副本"；
 * - 两边都没有 fullName → 只能靠调用方给的其他证据（这里返回 unknown）。
 */
export type DocumentIdentityVerdict = "same" | "different" | "unknown";

/** 归一化文档标识：Windows 路径大小写不敏感，斜杠方向也不固定。 */
export function normalizeDocumentId(value: string | null | undefined): string | null {
  const trimmed = value?.trim();
  if (!trimmed || trimmed.length === 0) return null;
  return trimmed.replace(/\\/g, "/").replace(/\/{2,}/g, "/").toLowerCase();
}

export function compareDocumentIdentity(
  snapshotDocumentId: string | null | undefined,
  currentDocumentId: string | null | undefined,
): DocumentIdentityVerdict {
  const a = normalizeDocumentId(snapshotDocumentId);
  const b = normalizeDocumentId(currentDocumentId);
  if (!a || !b) return "unknown";
  return a === b ? "same" : "different";
}

/**
 * 恢复的目标形态。
 *
 * - `replace`：把当前文档正文整体换成快照内容（只在**同一份文档**下允许）；
 * - `copy`：把快照内容恢复成一份**独立的新文档**，当前文档一个字节都不动。
 *   跨文档恢复时必须走这条路——用户想要的通常是"找回 A 里的那段内容"，
 *   而不是"把 B 变成 A"。
 */
export type RestoreMode = "replace" | "copy";

export interface RestorePlan {
  mode: RestoreMode;
  /** 需要用户确认的理由；null 表示可以直接执行。 */
  warning: string | null;
}

/**
 * 决定该怎么恢复。
 *
 * 同一份文档 → 允许整体替换（仍会先备份）；
 * 不同文档 / 无法确认 → 只允许恢复为独立副本。
 *
 * 这条判定必须发生在**写任何字节之前**：一旦开始替换，
 * 用户原来那份文档就已经被覆盖了，再提示也没有意义。
 */
export function planRestore(input: {
  snapshotDocumentId?: string | null;
  currentDocumentId?: string | null;
  /** 用户是否已明确要求"就替换当前文档"。 */
  forceReplace?: boolean;
}): RestorePlan {
  const verdict = compareDocumentIdentity(input.snapshotDocumentId, input.currentDocumentId);
  if (verdict === "same") return { mode: "replace", warning: null };
  if (input.forceReplace === true) {
    return {
      mode: "replace",
      warning:
        "这份快照来自另一份文档（或无法确认来源）。继续会用它整体覆盖当前正文，" +
        "当前文档里用户自己写的内容会丢失。",
    };
  }
  return {
    mode: "copy",
    warning:
      verdict === "different"
        ? "这份快照属于另一份文档。为避免覆盖当前文档，将恢复为一份独立副本。"
        : "无法确认这份快照属于哪份文档。为避免覆盖当前文档，将恢复为一份独立副本。",
  };
}

export interface RestoreWithBackupInput {
  gateway: { baseUrl: string; token: string };
  snapshotId: string;
  /** 快照记录里保存的文档标识（用于身份核对）。 */
  snapshotDocumentId?: string | null;
  /** 当前文档标识。 */
  currentDocumentId?: string | null;
  /** 用户已明确要求覆盖当前文档。 */
  forceReplace?: boolean;
}

export async function restoreWithBackup(
  input: RestoreWithBackupInput,
  deps: RestoreWithBackupDeps = {},
): Promise<RestoreWithBackupResult & { mode: RestoreMode; warning: string | null; copiedDocumentId?: string | null }> {
  const capture = deps.capture ?? captureDocumentSnapshot;
  const restore = deps.restore ?? restoreFromSnapshot;
  const restoreAsCopy = deps.restoreAsCopy;
  const now = deps.now ?? Date.now;

  const plan = planRestore({
    snapshotDocumentId: input.snapshotDocumentId,
    currentDocumentId: input.currentDocumentId,
    forceReplace: input.forceReplace,
  });

  /*
   * 恢复为副本时**不备份当前正文**：
   * 那条路径根本不碰当前文档，备份纯属浪费，还会在磁盘上多留一份正文副本。
   */
  if (plan.mode === "copy") {
    if (!restoreAsCopy) {
      throw new Error(
        "这份快照不属于当前文档，需要恢复为独立副本，但当前环境不支持新建文档。" +
          "请先在同一份文档里打开对应的历史会话，或手动把快照内容另存。",
      );
    }
    const copied = await restoreAsCopy({
      gateway: input.gateway,
      snapshotId: input.snapshotId,
      documentId: input.snapshotDocumentId ?? null,
    });
    return {
      restoredChars: copied.restoredChars,
      backupId: null,
      backupError: null,
      mode: "copy",
      warning: plan.warning,
      copiedDocumentId: copied.documentId ?? null,
    };
  }

  let backupId: string | null = null;
  let backupError: string | null = null;
  try {
    const backup = await capture({
      txId: `restore_${now().toString(36)}`,
      options: { gateway: input.gateway },
    });
    // 空字符串也算没备份：界面上显示一个空 id 比不显示更糟。
    const id = backup.ref?.snapshotId?.trim();
    backupId = id && id.length > 0 ? id : null;
    backupError = backupId ? null : (backup.error ?? "快照服务没有返回 id");
  } catch (error) {
    // 备份失败不能阻断恢复本身。
    backupError = (error as Error).message || "拍快照异常";
  }

  const result = await restore({ gateway: input.gateway, snapshotId: input.snapshotId });
  return {
    restoredChars: result.restoredChars,
    backupId,
    backupError,
    mode: "replace",
    warning: plan.warning,
  };
}

/**
 * 快照内容指纹，用于"恢复的是不是同一份正文"的二次核对。
 *
 * 为什么需要：文档标识是路径，而路径可以不变、内容却已经被换成别的东西
 * （另存为、被别的程序改写）。恢复前把快照内容哈希一遍并与记录比对，
 * 能在真正写入之前发现"这份快照已经对不上了"。
 *
 * 注意：这是对 .docx 二进制内容做摘要，不是 doc-fp-v1 文档指纹，因此保留 `sha256:`
 * 前缀以区分用途；sha256Hex 来自 @word-agent/protocol 的唯一规范实现。
 */
export function snapshotContentFingerprint(bytes: Uint8Array): string {
  return `sha256:${sha256Hex(bytes)}`;
}
