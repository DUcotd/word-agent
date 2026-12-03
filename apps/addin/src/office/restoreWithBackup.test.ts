import { describe, expect, it } from "vitest";
import { restoreWithBackup } from "./restoreWithBackup.js";

/**
 * "恢复到执行前"是最后一道兜底。如果它自己不可逆，
 * 用户点错一次就再也回不来——兜底反而成了最危险的操作。
 *
 * 这一整块唯一的正确性要求就是**顺序**：先备份当前正文，再恢复。
 * 所以用可注入的依赖把顺序测出来，而不是靠读代码确认。
 */

const GATEWAY = { baseUrl: "http://127.0.0.1:5178", token: "t" };

describe("restoreWithBackup", () => {
  it("先备份再恢复（顺序是这块唯一的关键约束）", async () => {
    const calls: string[] = [];
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old" },
      {
        capture: async () => {
          calls.push("capture");
          return { ref: { snapshotId: "backup-1" } as never, error: null };
        },
        restore: async () => {
          calls.push("restore");
          return { restoredChars: 42 };
        },
      },
    );

    expect(calls).toEqual(["capture", "restore"]);
    expect(result).toEqual({ restoredChars: 42, backupId: "backup-1", backupError: null });
  });

  it("备份失败不阻断恢复，但要如实回报原因", async () => {
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old" },
      {
        capture: async () => ({ ref: null, error: "Gateway 未启动" }),
        restore: async () => ({ restoredChars: 7 }),
      },
    );

    expect(result.restoredChars).toBe(7);
    expect(result.backupId).toBeNull();
    expect(result.backupError).toBe("Gateway 未启动");
  });

  it("备份抛异常也不阻断恢复", async () => {
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old" },
      {
        capture: async () => {
          throw new Error("网络断了");
        },
        restore: async () => ({ restoredChars: 3 }),
      },
    );
    expect(result.restoredChars).toBe(3);
    expect(result.backupError).toContain("网络断了");
  });

  it("恢复本身失败时向上抛（用户必须知道没恢复成）", async () => {
    await expect(
      restoreWithBackup(
        { gateway: GATEWAY, snapshotId: "old" },
        {
          capture: async () => ({ ref: { snapshotId: "b" } as never, error: null }),
          restore: async () => {
            throw new Error("Word 忙");
          },
        },
      ),
    ).rejects.toThrow("Word 忙");
  });

  it("备份 id 为空字符串时也算没备份（不能显示一个空 id）", async () => {
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old" },
      {
        capture: async () => ({ ref: { snapshotId: "" } as never, error: null }),
        restore: async () => ({ restoredChars: 1 }),
      },
    );
    expect(result.backupId).toBeNull();
  });
});
