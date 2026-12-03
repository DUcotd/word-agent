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
 */

import type { SnapshotRef } from "@word-agent/protocol";
import { captureDocumentSnapshot, restoreFromSnapshot } from "./snapshot.js";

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
  now?: () => number;
}

export async function restoreWithBackup(
  input: { gateway: { baseUrl: string; token: string }; snapshotId: string },
  deps: RestoreWithBackupDeps = {},
): Promise<RestoreWithBackupResult> {
  const capture = deps.capture ?? captureDocumentSnapshot;
  const restore = deps.restore ?? restoreFromSnapshot;
  const now = deps.now ?? Date.now;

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
  return { restoredChars: result.restoredChars, backupId, backupError };
}
