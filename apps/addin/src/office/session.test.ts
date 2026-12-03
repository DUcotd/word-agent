import { describe, expect, it } from "vitest";
import { DocumentSessionTracker, createPlaceholderSession, documentFingerprint, type DocumentState } from "../office/session.js";
import type { OfficeDocumentSession } from "@word-agent/protocol";

function session(overrides: Partial<OfficeDocumentSession> = {}): OfficeDocumentSession {
  return {
    sessionId: "s_1",
    officeDocumentId: "d_1",
    documentHash: "sha256:aaa",
    baseVersion: "sha256:aaa",
    expectedCurrentVersion: "sha256:aaa",
    observedVersion: "sha256:aaa",
    fullName: "C:\\docs\\a.docx",
    readOnly: false,
    lastValidatedAt: "2026-12-02T00:00:00.000Z",
    ...overrides,
  };
}

describe("documentFingerprint", () => {
  const base: DocumentState = {
    paragraphCount: 10,
    firstText: "第一章",
    lastText: "参考文献",
    styleIds: ["Normal", "Heading1"],
    fullName: null,
    readOnly: false,
  };

  it("输出带 sha256: 前缀的指纹", () => {
    const fp = documentFingerprint({
      paragraphCount: base.paragraphCount,
      firstTextHash: "sha256:f",
      lastTextHash: "sha256:l",
      styleIds: base.styleIds,
    });
    expect(fp).toMatch(/^sha256:[0-9a-f]{64}$/);
  });

  it("段落数变化 → 指纹变化", () => {
    const a = documentFingerprint({ paragraphCount: 10, firstTextHash: "f", lastTextHash: "l", styleIds: [] });
    const b = documentFingerprint({ paragraphCount: 11, firstTextHash: "f", lastTextHash: "l", styleIds: [] });
    expect(a).not.toBe(b);
  });

  it("首段/末段文本变化 → 指纹变化", () => {
    const a = documentFingerprint({ paragraphCount: 10, firstTextHash: "f1", lastTextHash: "l", styleIds: [] });
    const b = documentFingerprint({ paragraphCount: 10, firstTextHash: "f2", lastTextHash: "l", styleIds: [] });
    const c = documentFingerprint({ paragraphCount: 10, firstTextHash: "f1", lastTextHash: "l2", styleIds: [] });
    expect(a).not.toBe(b);
    expect(a).not.toBe(c);
  });

  it("样式集合顺序不影响指纹（排序后再哈希）", () => {
    const a = documentFingerprint({ paragraphCount: 1, firstTextHash: "f", lastTextHash: "l", styleIds: ["B", "A"] });
    const b = documentFingerprint({ paragraphCount: 1, firstTextHash: "f", lastTextHash: "l", styleIds: ["A", "B"] });
    expect(a).toBe(b);
  });

  it("样式集合内容变化 → 指纹变化", () => {
    const a = documentFingerprint({ paragraphCount: 1, firstTextHash: "f", lastTextHash: "l", styleIds: ["A"] });
    const b = documentFingerprint({ paragraphCount: 1, firstTextHash: "f", lastTextHash: "l", styleIds: ["A", "B"] });
    expect(a).not.toBe(b);
  });
});

describe("DocumentSessionTracker", () => {
  it("commitOwnChange 把 expectedCurrentVersion 推进到 observedVersion", () => {
    const tracker = new DocumentSessionTracker(session({ observedVersion: "sha256:bbb" }));
    expect(tracker.current.expectedCurrentVersion).toBe("sha256:aaa");
    const updated = tracker.commitOwnChange();
    expect(updated.expectedCurrentVersion).toBe("sha256:bbb");
    expect(updated.baseVersion).toBe("sha256:aaa");
  });

  it("自身修改后 checkWritable 通过（不因自己的写入而暂停）", () => {
    const tracker = new DocumentSessionTracker(session());
    // 模拟一次自身修改：observedVersion 变了，随后 commitOwnChange。
    const changed = new DocumentSessionTracker({ ...tracker.current, observedVersion: "sha256:ccc" });
    expect(changed.checkWritable().ok).toBe(false);
    changed.commitOwnChange();
    expect(changed.checkWritable().ok).toBe(true);
  });

  it("外部修改（未 commit）时 checkWritable 返回 DocumentChanged", () => {
    const tracker = new DocumentSessionTracker(session({ observedVersion: "sha256:external" }));
    const result = tracker.checkWritable();
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.code).toBe("DocumentChanged");
  });

  it("只读文档返回 DocumentReadOnly", () => {
    const tracker = new DocumentSessionTracker(session({ readOnly: true }));
    const result = tracker.checkWritable();
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.code).toBe("DocumentReadOnly");
  });

  it("只读优先于版本不一致", () => {
    const tracker = new DocumentSessionTracker(session({ readOnly: true, observedVersion: "sha256:x" }));
    const result = tracker.checkWritable();
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.code).toBe("DocumentReadOnly");
  });

  it("beginTask 把 baseVersion 对齐到 observedVersion", () => {
    const tracker = new DocumentSessionTracker(session({ observedVersion: "sha256:new" }));
    const after = tracker.beginTask();
    expect(after.baseVersion).toBe("sha256:new");
    expect(after.expectedCurrentVersion).toBe("sha256:new");
  });

  it("current 返回副本，外部修改不影响内部状态", () => {
    const tracker = new DocumentSessionTracker(session());
    const snapshot = tracker.current;
    snapshot.observedVersion = "tampered";
    expect(tracker.current.observedVersion).toBe("sha256:aaa");
  });
});

describe("createPlaceholderSession", () => {
  it("构造未验证会话，版本为 pending", () => {
    const created = createPlaceholderSession({ fullName: "C:\\a.docx", readOnly: true });
    expect(created.documentHash).toBe("sha256:pending");
    expect(created.readOnly).toBe(true);
    expect(created.sessionId).toMatch(/^s_/);
  });

  it("可传入已有哈希", () => {
    const created = createPlaceholderSession({ fullName: null, readOnly: false, documentHash: "sha256:zzz" });
    expect(created.expectedCurrentVersion).toBe("sha256:zzz");
  });
});
