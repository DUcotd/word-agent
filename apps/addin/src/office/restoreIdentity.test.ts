import { describe, expect, it } from "vitest";
import {
  compareDocumentIdentity,
  normalizeDocumentId,
  planRestore,
} from "./restoreWithBackup.js";

/**
 * 跨文档恢复的判定必须发生在**写任何字节之前**。
 *
 * 这一组测试守的是"什么时候**不能**整体替换"：
 * 历史会话里的快照属于当时那份文档，而用户现在很可能打开了另一份
 * （论文正文 + 附录、模板 + 已填好的版本）。按 snapshotId 直接替换，
 * 就是用 A 的正文覆盖 B——而 B 里用户自己写的内容一句提示都没有就没了。
 */

describe("normalizeDocumentId", () => {
  it("Windows 路径大小写与斜杠方向归一化", () => {
    expect(normalizeDocumentId("C:\\Docs\\Thesis.docx")).toBe("c:/docs/thesis.docx");
    expect(normalizeDocumentId("c:/docs/thesis.docx")).toBe("c:/docs/thesis.docx");
  });

  it("空值归一化成 null（而不是空串）", () => {
    expect(normalizeDocumentId(null)).toBeNull();
    expect(normalizeDocumentId(undefined)).toBeNull();
    expect(normalizeDocumentId("   ")).toBeNull();
  });
});

describe("compareDocumentIdentity", () => {
  it("同一份文档（大小写/斜杠不同也算同一份）", () => {
    expect(compareDocumentIdentity("C:\\Docs\\Thesis.docx", "c:/docs/thesis.docx")).toBe("same");
  });

  it("不同文档", () => {
    expect(compareDocumentIdentity("C:/a.docx", "C:/b.docx")).toBe("different");
  });

  it("一边缺失时是 unknown（不是 same，也不是 different）", () => {
    expect(compareDocumentIdentity(null, "C:/b.docx")).toBe("unknown");
    expect(compareDocumentIdentity("C:/a.docx", null)).toBe("unknown");
    expect(compareDocumentIdentity(null, null)).toBe("unknown");
  });
});

describe("planRestore", () => {
  it("同一份文档 → 允许整体替换", () => {
    const plan = planRestore({ snapshotDocumentId: "C:/a.docx", currentDocumentId: "C:/a.docx" });
    expect(plan.mode).toBe("replace");
    expect(plan.warning).toBeNull();
  });

  it("另一份文档 → 只允许恢复为独立副本", () => {
    const plan = planRestore({ snapshotDocumentId: "C:/a.docx", currentDocumentId: "C:/b.docx" });
    expect(plan.mode).toBe("copy");
    expect(plan.warning).toContain("另一份文档");
  });

  it("无法确认 → 同样只允许副本（失败关闭）", () => {
    const plan = planRestore({ snapshotDocumentId: null, currentDocumentId: "C:/b.docx" });
    expect(plan.mode).toBe("copy");
    expect(plan.warning).toContain("无法确认");
  });

  it("用户明确要求覆盖时允许 replace，但必须给出警告", () => {
    const plan = planRestore({
      snapshotDocumentId: "C:/a.docx",
      currentDocumentId: "C:/b.docx",
      forceReplace: true,
    });
    expect(plan.mode).toBe("replace");
    expect(plan.warning).toContain("覆盖");
  });
});
