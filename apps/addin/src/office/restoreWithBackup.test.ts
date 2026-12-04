import { describe, expect, it } from "vitest";
import { compareDocumentIdentity, planRestore, restoreWithBackup } from "./restoreWithBackup.js";

/**
 * "恢复到执行前"是最后一道兜底。如果它自己不可逆，
 * 用户点错一次就再也回不来——兜底反而成了最危险的操作。
 *
 * 这一整块唯一的正确性要求就是**顺序**：先备份当前正文，再恢复。
 * 所以用可注入的依赖把顺序测出来，而不是靠读代码确认。
 */

const GATEWAY = { baseUrl: "http://127.0.0.1:5178", token: "t" };
/** 旧用例都在"同一份文档"的语境下：显式给出相同的文档标识。 */
const SAME_DOC = { snapshotDocumentId: "C:/thesis.docx", currentDocumentId: "C:/thesis.docx" };

describe("restoreWithBackup", () => {
  it("先备份再恢复（顺序是这块唯一的关键约束）", async () => {
    const calls: string[] = [];
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old", ...SAME_DOC },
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
    expect(result.restoredChars).toBe(42);
    expect(result.backupId).toBe("backup-1");
    expect(result.backupError).toBeNull();
    expect(result.mode).toBe("replace");
  });

  it("备份失败不阻断恢复，但要如实回报原因", async () => {
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old", ...SAME_DOC },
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
      { gateway: GATEWAY, snapshotId: "old", ...SAME_DOC },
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
      { gateway: GATEWAY, snapshotId: "old", ...SAME_DOC },
        {
          capture: async () => ({ ref: { snapshotId: "b" } as never, error: null }),
          restore: async () => {
            throw new Error("Word 忙");
          },
        },
      ),
    ).rejects.toThrow("Word 忙");
  });

  it("跨文档恢复走「恢复为副本」，绝不碰当前文档", async () => {
    /*
     * 这是这一块最危险的一条：历史会话里存的是**当时**那份文档的快照。
     * 用户在同一台机器上打开了另一份文档（论文正文 + 附录、模板 + 已填好的版本），
     * 再从历史里点「恢复到执行前」，就会把 A 的正文写进 B——
     * 而 B 里用户自己的内容一句提示都没有就没了。
     */
    const calls: string[] = [];
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old", snapshotDocumentId: "C:/a.docx", currentDocumentId: "C:/b.docx" },
      {
        capture: async () => {
          calls.push("capture");
          return { ref: { snapshotId: "backup-1" } as never, error: null };
        },
        restore: async () => {
          calls.push("replace");
          return { restoredChars: 1 };
        },
      },
    ).catch((error: Error) => error);

    // 没有 restoreAsCopy 时必须失败关闭，而不是退回"直接替换"。
    expect(result instanceof Error).toBe(true);
    expect((result as Error).message).toContain("独立副本");
    expect(calls).toEqual([]);
  });

  it("提供 restoreAsCopy 时恢复成新文档，当前正文不备份也不替换", async () => {
    const calls: string[] = [];
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old", snapshotDocumentId: "C:/a.docx", currentDocumentId: "C:/b.docx" },
      {
        capture: async () => {
          calls.push("capture");
          return { ref: null, error: "不该被调用" };
        },
        restore: async () => {
          calls.push("replace");
          return { restoredChars: 1 };
        },
        restoreAsCopy: async () => {
          calls.push("copy");
          return { restoredChars: 99, documentId: "C:/restored.docx" };
        },
      },
    );

    // 关键：当前文档一个字节都没动，也没有为它拍备份。
    expect(calls).toEqual(["copy"]);
    expect(result.mode).toBe("copy");
    expect(result.restoredChars).toBe(99);
    expect(result.backupId).toBeNull();
    expect(result.copiedDocumentId).toBe("C:/restored.docx");
    expect(result.warning).toContain("独立副本");
  });

  it("文档标识无法确认时同样只允许恢复为副本（失败关闭）", async () => {
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old", snapshotDocumentId: "C:/a.docx", currentDocumentId: null },
      {
        restoreAsCopy: async () => ({ restoredChars: 5, documentId: null }),
      },
    );
    expect(result.mode).toBe("copy");
    expect(result.warning).toContain("独立副本");
  });

  it("用户明确要求覆盖时允许 replace，但必须给出警告", async () => {
    const result = await restoreWithBackup(
      {
        gateway: GATEWAY,
        snapshotId: "old",
        snapshotDocumentId: "C:/a.docx",
        currentDocumentId: "C:/b.docx",
        forceReplace: true,
      },
      {
        capture: async () => ({ ref: { snapshotId: "b" } as never, error: null }),
        restore: async () => ({ restoredChars: 5 }),
      },
    );
    expect(result.mode).toBe("replace");
    expect(result.warning).toContain("覆盖");
  });

  it("compareDocumentIdentity 归一化路径（大小写与斜杠方向）", () => {
    expect(compareDocumentIdentity("C:\\Docs\\Thesis.docx", "c:/docs/thesis.docx")).toBe("same");
    expect(compareDocumentIdentity("C:/a.docx", "C:/b.docx")).toBe("different");
    expect(compareDocumentIdentity(null, "C:/b.docx")).toBe("unknown");
  });

  it("备份 id 为空字符串时也算没备份（不能显示一个空 id）", async () => {
    const result = await restoreWithBackup(
      { gateway: GATEWAY, snapshotId: "old", ...SAME_DOC },
      {
        capture: async () => ({ ref: { snapshotId: "" } as never, error: null }),
        restore: async () => ({ restoredChars: 1 }),
      },
    );
    expect(result.backupId).toBeNull();
  });
});
