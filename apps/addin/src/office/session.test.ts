import { afterEach, describe, expect, it, vi } from "vitest";
import { documentFingerprint, type OfficeDocumentSession } from "@word-agent/protocol";
import { DocumentSessionTracker, createPlaceholderSession, readDocumentState } from "../office/session.js";

const EMPTY_DOC_FINGERPRINT = "doc-fp-v1:035a1d6550f7017ff7d05c9f2b96fd894a286d518406813de07cde465908606b";

function session(overrides: Partial<OfficeDocumentSession> = {}): OfficeDocumentSession {
  return {
    sessionId: "s_1",
    officeDocumentId: "d_1",
    documentHash: "doc-fp-v1:aaa",
    baseVersion: "doc-fp-v1:aaa",
    expectedCurrentVersion: "doc-fp-v1:aaa",
    observedVersion: "doc-fp-v1:aaa",
    fullName: "C:\\docs\\a.docx",
    readOnly: false,
    lastValidatedAt: "2026-12-02T00:00:00.000Z",
    ...overrides,
  };
}

/**
 * 用可变段落数组冒充 Word.run：readDocumentState 只依赖 body.paragraphs.items 的
 * load("items") / 首末项 load("text") / sync，以及 Office.context.document 的 url 与 mode。
 */
function stubWord(paragraphs: string[], options: { url?: string; readOnly?: boolean } = {}) {
  const items = paragraphs.map((text) => ({ text, load: vi.fn() }));
  const context = {
    document: { body: { paragraphs: { items, load: vi.fn() } } },
    sync: async () => undefined,
  };
  vi.stubGlobal("Word", { run: (batch: (context: unknown) => unknown) => batch(context) });
  vi.stubGlobal("Office", {
    context: {
      document: {
        url: options.url ?? "C:\\docs\\a.docx",
        mode: options.readOnly ? "ReadOnly" : "ReadWrite",
      },
    },
    DocumentMode: { ReadWrite: "ReadWrite", ReadOnly: "ReadOnly" },
  });
  return { items, context };
}

afterEach(() => vi.unstubAllGlobals());

describe("documentFingerprint（规范函数来自 @word-agent/protocol）", () => {
  it("输出 doc-fp-v1:<64 位小写 hex>，不再带 sha256: 前缀", () => {
    const fp = documentFingerprint({ paragraphCount: 2, firstText: "第一章", lastText: "参考文献" });
    expect(fp).toMatch(/^doc-fp-v1:[0-9a-f]{64}$/);
    expect(fp.startsWith("sha256:")).toBe(false);
  });

  it("段落数变化 → 指纹变化", () => {
    const a = documentFingerprint({ paragraphCount: 10, firstText: "第一章", lastText: "参考文献" });
    const b = documentFingerprint({ paragraphCount: 11, firstText: "第一章", lastText: "参考文献" });
    expect(a).not.toBe(b);
  });

  it("首段/末段原文变化 → 指纹变化", () => {
    const a = documentFingerprint({ paragraphCount: 10, firstText: "第一章", lastText: "参考文献" });
    const b = documentFingerprint({ paragraphCount: 10, firstText: "第一章（改）", lastText: "参考文献" });
    const c = documentFingerprint({ paragraphCount: 10, firstText: "第一章", lastText: "致谢" });
    expect(a).not.toBe(b);
    expect(a).not.toBe(c);
  });

  it("空白变体与 NFC 变体不改变指纹（v1 先规范化首末段，样式不参与）", () => {
    const canonical = documentFingerprint({ paragraphCount: 2, firstText: "第一章 绪论", lastText: "本章 小结。" });
    const whitespaceVariant = documentFingerprint({
      paragraphCount: 2,
      firstText: "  第一章\u200b\t绪论  ",
      lastText: "本章\u3000小结。\r\n",
    });
    expect(whitespaceVariant).toBe(canonical);
    expect(whitespaceVariant).toBe("doc-fp-v1:d79d3c2b78ed976c77fd012ecd5ce256b96f94d07ef5a43b025cc7c1d08cd9c6");
    expect(documentFingerprint({ paragraphCount: 1, firstText: "e\u0301", lastText: "e\u0301" })).toBe(
      documentFingerprint({ paragraphCount: 1, firstText: "\u00e9", lastText: "\u00e9" }),
    );
  });

  it("空文档命中共享固定向量；非法段落数抛 RangeError", () => {
    expect(documentFingerprint({ paragraphCount: 0, firstText: "", lastText: "" })).toBe(EMPTY_DOC_FINGERPRINT);
    expect(() => documentFingerprint({ paragraphCount: -1, firstText: "", lastText: "" })).toThrow(RangeError);
    expect(() => documentFingerprint({ paragraphCount: 1.5, firstText: "", lastText: "" })).toThrow(RangeError);
  });
});

describe("DocumentSessionTracker 状态机", () => {
  it("commitOwnChange 把 expectedCurrentVersion 推进到 observedVersion", () => {
    const tracker = new DocumentSessionTracker(session({ observedVersion: "doc-fp-v1:bbb" }));
    expect(tracker.current.expectedCurrentVersion).toBe("doc-fp-v1:aaa");
    const updated = tracker.commitOwnChange();
    expect(updated.expectedCurrentVersion).toBe("doc-fp-v1:bbb");
    expect(updated.baseVersion).toBe("doc-fp-v1:aaa");
  });

  it("自身修改后 checkWritable 通过（不因自己的写入而暂停）", () => {
    const tracker = new DocumentSessionTracker(session());
    // 模拟一次自身修改：observedVersion 变了，随后 commitOwnChange。
    const changed = new DocumentSessionTracker({ ...tracker.current, observedVersion: "doc-fp-v1:ccc" });
    expect(changed.checkWritable().ok).toBe(false);
    changed.commitOwnChange();
    expect(changed.checkWritable().ok).toBe(true);
  });

  it("外部修改（未 commit）时 checkWritable 返回 DocumentChanged", () => {
    const tracker = new DocumentSessionTracker(session({ observedVersion: "doc-fp-v1:external" }));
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
    const tracker = new DocumentSessionTracker(session({ readOnly: true, observedVersion: "doc-fp-v1:x" }));
    const result = tracker.checkWritable();
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.code).toBe("DocumentReadOnly");
  });

  it("beginTask 把 baseVersion 对齐到 observedVersion", () => {
    const tracker = new DocumentSessionTracker(session({ observedVersion: "doc-fp-v1:new" }));
    const after = tracker.beginTask();
    expect(after.baseVersion).toBe("doc-fp-v1:new");
    expect(after.expectedCurrentVersion).toBe("doc-fp-v1:new");
  });

  it("current 返回副本，外部修改不影响内部状态", () => {
    const tracker = new DocumentSessionTracker(session());
    const snapshot = tracker.current;
    snapshot.observedVersion = "tampered";
    expect(tracker.current.observedVersion).toBe("doc-fp-v1:aaa");
  });
});

describe("DocumentSessionTracker.create / refresh（Word 宿主用桩替代）", () => {
  it("create 用规范指纹初始化四个版本字段与文档事实", async () => {
    stubWord(["第一章 绪论", "本章 小结。"]);
    const tracker = await DocumentSessionTracker.create({ fullName: "C:\\docs\\a.docx", readOnly: false });
    const expected = documentFingerprint({ paragraphCount: 2, firstText: "第一章 绪论", lastText: "本章 小结。" });
    expect(expected).toMatch(/^doc-fp-v1:[0-9a-f]{64}$/);
    expect(tracker.current).toMatchObject({
      documentHash: expected,
      baseVersion: expected,
      expectedCurrentVersion: expected,
      observedVersion: expected,
      fullName: "C:\\docs\\a.docx",
      readOnly: false,
    });
    expect(tracker.checkWritable()).toEqual({ ok: true });
  });

  it("create 未显式传 facts 时从 Office.context 读取路径与只读状态", async () => {
    stubWord(["正文"], { url: "C:\\docs\\from-context.docx", readOnly: true });
    const tracker = await DocumentSessionTracker.create();
    expect(tracker.current.fullName).toBe("C:\\docs\\from-context.docx");
    expect(tracker.current.readOnly).toBe(true);
    expect(tracker.current.observedVersion).toBe(documentFingerprint({ paragraphCount: 1, firstText: "正文", lastText: "正文" }));
    expect(tracker.checkWritable()).toMatchObject({ ok: false, code: "DocumentReadOnly" });
  });

  it("空文档：paragraphCount=0 不加载任何段落文本，指纹命中空文档向量", async () => {
    const { items } = stubWord([]);
    const tracker = await DocumentSessionTracker.create();
    expect(items).toHaveLength(0);
    expect(tracker.current.documentHash).toBe(EMPTY_DOC_FINGERPRINT);
    expect(tracker.current.observedVersion).toBe(EMPTY_DOC_FINGERPRINT);
  });

  it("readDocumentState 保留 styleIds 字段但恒为空数组，v1 指纹不使用它", async () => {
    stubWord(["甲", "乙"]);
    const state = await readDocumentState({ fullName: "C:\\docs\\a.docx", readOnly: false });
    expect(state).toEqual({
      paragraphCount: 2,
      firstText: "甲",
      lastText: "乙",
      styleIds: [],
      fullName: "C:\\docs\\a.docx",
      readOnly: false,
    });
  });

  it("refresh 在文档未变时 changed=false 且版本保持规范指纹", async () => {
    stubWord(["第一章 绪论", "本章 小结。"]);
    const tracker = await DocumentSessionTracker.create();
    const before = tracker.current;
    expect(before.fullName).toBe("C:\\docs\\a.docx");
    const result = await tracker.refresh();
    expect(result.changed).toBe(false);
    expect(result.previousVersion).toBe(before.observedVersion);
    expect(result.session.observedVersion).toBe(before.observedVersion);
    expect(result.session.documentHash).toBe(before.documentHash);
    expect(result.session.expectedCurrentVersion).toBe(before.expectedCurrentVersion);
    expect(result.session.observedVersion).toBe(
      documentFingerprint({ paragraphCount: 2, firstText: "第一章 绪论", lastText: "本章 小结。" }),
    );
  });

  it("refresh 识别外部修改：observedVersion 变化 → DocumentChanged；commitOwnChange 后恢复", async () => {
    const { items } = stubWord(["第一章 绪论", "本章 小结。"]);
    const tracker = await DocumentSessionTracker.create();
    const original = tracker.current.observedVersion;
    // 外部修改：改首段并追加末段。
    items[0]!.text = "第一章 绪论（已被别人改过）";
    items.push({ text: "新增的末段。", load: vi.fn() });
    const result = await tracker.refresh();
    const expectedNew = documentFingerprint({
      paragraphCount: 3,
      firstText: "第一章 绪论（已被别人改过）",
      lastText: "新增的末段。",
    });
    expect(result.changed).toBe(true);
    expect(result.previousVersion).toBe(original);
    expect(result.session.observedVersion).toBe(expectedNew);
    expect(result.session.documentHash).toBe(expectedNew);
    // baseVersion 与 expectedCurrentVersion 不由 refresh 推进。
    expect(result.session.baseVersion).toBe(original);
    expect(result.session.expectedCurrentVersion).toBe(original);
    const blocked = tracker.checkWritable();
    expect(blocked.ok).toBe(false);
    if (!blocked.ok) expect(blocked.code).toBe("DocumentChanged");
    // 自身修改确认后允许继续；baseVersion 仍指向任务开始时的版本，直到 beginTask。
    tracker.commitOwnChange();
    expect(tracker.checkWritable()).toEqual({ ok: true });
    expect(tracker.current.baseVersion).toBe(original);
    const nextTask = tracker.beginTask();
    expect(nextTask.baseVersion).toBe(expectedNew);
    expect(nextTask.expectedCurrentVersion).toBe(expectedNew);
  });

  it("refresh 识别仅段落数变化（首末段同文的单段 → 两段）", async () => {
    const { items } = stubWord(["同一段文字"]);
    const tracker = await DocumentSessionTracker.create();
    const original = tracker.current.observedVersion;
    items.push({ text: "同一段文字", load: vi.fn() });
    const result = await tracker.refresh();
    expect(result.changed).toBe(true);
    const expectedNew = documentFingerprint({ paragraphCount: 2, firstText: "同一段文字", lastText: "同一段文字" });
    expect(result.session.observedVersion).toBe(expectedNew);
    expect(result.session.observedVersion).not.toBe(original);
    expect(tracker.checkWritable()).toMatchObject({ ok: false, code: "DocumentChanged" });
  });

  it("refresh 把首末段的空白/零宽变体视为未变化（规范规范化）", async () => {
    const { items } = stubWord(["第一章 绪论", "本章 小结。"]);
    const tracker = await DocumentSessionTracker.create();
    items[0]!.text = "  第一章\u200b\t绪论  ";
    items[1]!.text = "本章\u3000小结。\r\n";
    const result = await tracker.refresh();
    expect(result.changed).toBe(false);
    expect(tracker.checkWritable()).toEqual({ ok: true });
  });

  it("refresh 读回只读变化并在写前校验中优先返回 DocumentReadOnly", async () => {
    stubWord(["甲"]);
    const tracker = await DocumentSessionTracker.create();
    expect(tracker.checkWritable()).toEqual({ ok: true });
    vi.stubGlobal("Office", {
      context: { document: { url: "C:\\docs\\a.docx", mode: "ReadOnly" } },
      DocumentMode: { ReadWrite: "ReadWrite", ReadOnly: "ReadOnly" },
    });
    const result = await tracker.refresh();
    expect(result.changed).toBe(false);
    expect(result.session.readOnly).toBe(true);
    expect(tracker.checkWritable()).toMatchObject({ ok: false, code: "DocumentReadOnly" });
  });
});

describe("createPlaceholderSession", () => {
  it("构造未验证会话，版本为 doc-fp-v1:pending 占位标记（不是合法指纹）", () => {
    const created = createPlaceholderSession({ fullName: "C:\\a.docx", readOnly: true });
    expect(created.documentHash).toBe("doc-fp-v1:pending");
    expect(created.baseVersion).toBe("doc-fp-v1:pending");
    expect(created.expectedCurrentVersion).toBe("doc-fp-v1:pending");
    expect(created.observedVersion).toBe("doc-fp-v1:pending");
    expect(created.documentHash).not.toMatch(/^sha256:/);
    expect(created.readOnly).toBe(true);
    expect(created.sessionId).toMatch(/^s_/);
  });

  it("可传入已有指纹", () => {
    const existing = documentFingerprint({ paragraphCount: 2, firstText: "第一章 绪论", lastText: "本章 小结。" });
    const created = createPlaceholderSession({ fullName: null, readOnly: false, documentHash: existing });
    expect(created.documentHash).toBe(existing);
    expect(created.expectedCurrentVersion).toBe(existing);
  });
});
