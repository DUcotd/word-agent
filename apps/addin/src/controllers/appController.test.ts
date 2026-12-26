import { beforeEach, describe, expect, it, vi } from "vitest";
import type { CapabilityMatrix, DocumentSnapshot, NodeLookup, OfficeDocumentSession } from "@word-agent/protocol";
import { hashText } from "@word-agent/protocol";
import type { DocumentXmlAnalysis } from "../office/docxFile.js";
import {
  describeOfficeConnectionIssue,
  toHostDiagnostics,
  type OfficeHostInfo,
} from "../office/host.js";
import { normalizeOfficeError } from "../office/errors.js";
import type { ReadSnapshotOptions, ReadSnapshotResult } from "../office/reader.js";
import { DocumentSessionTracker, createPlaceholderSession } from "../office/session.js";
import { DEFAULT_SETTINGS } from "../state/settings.js";
import type { AppAction } from "../state/store.js";
import { setLocale, t } from "../i18n/index.js";
import {
  MAX_INDEXED_PARAGRAPHS,
  createAppController,
  createSessionResilient,
  indexFromParagraphs,
  readSnapshotWithFallback,
  withStage,
  type AppControllerDeps,
  type SnapshotReadDeps,
} from "./appController.js";

const WORD_HOST: OfficeHostInfo = {
  host: "Word",
  platform: "PC",
  officeVersion: "16.0.0.0",
  wordBuild: "16.0",
  fullName: "C:\\docs\\a.docx",
  readOnly: false,
  diagnosticsAvailable: true,
  locale: "zh-CN",
  userAgent: "vitest",
  isWord: true,
};

const OTHER_HOST: OfficeHostInfo = {
  ...WORD_HOST,
  host: "Excel",
  isWord: false,
  readyError: { code: "NotWordHost", message: "not word" },
};

function makeSession(fullName: string | null = WORD_HOST.fullName, readOnly = false): OfficeDocumentSession {
  return createPlaceholderSession({ fullName, readOnly });
}

function makeRealTracker(session: OfficeDocumentSession = makeSession()): DocumentSessionTracker {
  return new DocumentSessionTracker(session);
}

function makeReadResult(warnings: string[] = [], tag = "v1"): ReadSnapshotResult {
  return {
    snapshot: {
      meta: {
        documentId: "doc-1",
        sessionId: "sess-1",
        hash: tag,
        version: tag,
        fullName: WORD_HOST.fullName,
      },
      sections: [],
      nodes: [],
      styles: [],
      pages: [],
      references: [],
      builtAt: "2026-01-01T00:00:00.000Z",
    },
    paragraphCoverage: { total: 3, live: true },
    stats: { paragraphCount: 3, batches: 1, durationMs: 0, tableCount: 0, fieldCount: 0, bookmarkCount: 0, sectionCount: 0 },
    warnings,
  };
}

function makeXmlAnalysis(overrides: Partial<DocumentXmlAnalysis> = {}): DocumentXmlAnalysis {
  return {
    paragraphs: [
      { styleId: null, text: "第一段" },
      { styleId: "Heading1", text: "标题" },
    ],
    tables: [],
    fields: [],
    bookmarks: [],
    sectionCount: 1,
    ...overrides,
  };
}

function makeFakeTracker(options: { initial?: OfficeDocumentSession; afterRefresh?: OfficeDocumentSession; refreshError?: unknown } = {}) {
  let current = options.initial ?? makeSession();
  const refresh = vi.fn(async () => {
    if (options.refreshError) throw options.refreshError;
    if (options.afterRefresh) current = options.afterRefresh;
    return { session: current, changed: false, previousVersion: "" };
  });
  const tracker = {
    get current() {
      return current;
    },
    refresh,
  } as unknown as DocumentSessionTracker;
  return { tracker, refresh };
}

function makeDeps(overrides: Partial<AppControllerDeps> = {}): AppControllerDeps {
  return {
    loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status: "ok" as const })),
    setLocale: vi.fn(),
    createSessionTracker: vi.fn(async () => makeRealTracker()),
    createPlaceholderSession,
    describeOfficeConnectionIssue,
    probeOfficeRequirementSets: vi.fn(() => ({})),
    buildCapabilityMatrix: vi.fn(() => ({ probeVersion: "0.1.0", capabilities: [] }) as unknown as CapabilityMatrix),
    toHostDiagnostics,
    probeWordChannel: vi.fn(async () => ({ ok: true, code: "" })),
    describeIndexFailure: vi.fn((_error: Error, _channel: { ok: boolean; code: string }) => "可操作的建议"),
    readDocumentFacts: vi.fn(() => ({ fullName: WORD_HOST.fullName, readOnly: false })),
    createIndex: vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup),
    detectUndoSupport: vi.fn(async () => ({ undo: true, redo: true, detail: "ok" })),
    revealParagraph: vi.fn(async () => undefined),
    normalizeOfficeError,
    t,
    readDocumentSnapshot: vi.fn(async (_options: ReadSnapshotOptions) => makeReadResult()),
    getBodyOoxml: vi.fn(async () => "<w:document/>"),
    readMainDocumentXml: vi.fn(async () => "<w:document/>"),
    analyzeDocumentXml: vi.fn(() => makeXmlAnalysis()),
    sleep: vi.fn(async () => undefined),
    ...overrides,
  };
}

function createDispatch() {
  const dispatch = vi.fn((_action: AppAction) => {});
  return { dispatch, actions: () => dispatch.mock.calls.map(([action]) => action) };
}

function ofType<T extends AppAction["type"]>(actions: AppAction[], type: T): Array<Extract<AppAction, { type: T }>> {
  return actions.filter((action): action is Extract<AppAction, { type: T }> => action.type === type);
}

function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

beforeEach(() => {
  setLocale("zh-CN");
});

describe("启动控制器：设置读取与宿主初始化", () => {
  it("读取设置后切换语言、写入 store，且不显示横幅", () => {
    const settings = { ...DEFAULT_SETTINGS, locale: "en-US" as const, gatewayUrl: "http://gateway.local:9999" };
    const deps = makeDeps({ loadSettingsWithStatus: vi.fn(() => ({ settings, status: "ok" as const })) });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    controller.loadSettings(dispatch);

    expect(deps.setLocale).toHaveBeenCalledWith("en-US");
    expect(actions()).toEqual([{ type: "settings/set", settings }]);
  });

  it("设置损坏时写回默认值并提示 settings.loadInvalid", () => {
    const deps = makeDeps({
      loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status: "invalid" as const })),
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    controller.loadSettings(dispatch);

    expect(actions()).toEqual([
      { type: "settings/set", settings: { ...DEFAULT_SETTINGS } },
      { type: "banner/set", banner: { kind: "warning", message: t("settings.loadInvalid") } },
    ]);
  });

  it("存储读不到时提示 settings.loadUnreadable（与“没存过”区分开）", () => {
    const deps = makeDeps({
      loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status: "unreadable" as const })),
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    controller.loadSettings(dispatch);

    expect(actions()).toEqual([
      { type: "settings/set", settings: { ...DEFAULT_SETTINGS } },
      { type: "banner/set", banner: { kind: "warning", message: t("settings.loadUnreadable") } },
    ]);
  });

  it("首次使用（empty）不报警", () => {
    const deps = makeDeps({
      loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status: "empty" as const })),
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    controller.loadSettings(dispatch);

    expect(actions()).toEqual([{ type: "settings/set", settings: { ...DEFAULT_SETTINGS } }]);
  });

  it("写入宿主信息与占位会话；Word 宿主不产生连接问题横幅", () => {
    const controller = createAppController(makeDeps());
    const { dispatch, actions } = createDispatch();

    controller.initHost(dispatch, WORD_HOST);

    expect(actions()).toHaveLength(2);
    expect(actions()[0]).toEqual({ type: "host/set", host: WORD_HOST });
    const session = actions()[1]!;
    expect(session.type).toBe("session/set");
    if (session.type === "session/set") {
      expect(session.session.fullName).toBe(WORD_HOST.fullName);
      expect(session.session.readOnly).toBe(false);
    }
  });

  it("非 Word 宿主给出错误横幅", () => {
    const controller = createAppController(makeDeps());
    const { dispatch, actions } = createDispatch();

    controller.initHost(dispatch, OTHER_HOST);

    expect(actions()[0]).toEqual({ type: "host/set", host: OTHER_HOST });
    expect(actions()[2]).toEqual({
      type: "banner/set",
      banner: { kind: "error", message: describeOfficeConnectionIssue(OTHER_HOST)!.message },
    });
  });

  it("能力矩阵：Word 宿主探测要求集并写入；非 Word 宿主跳过", async () => {
    const requirementSets = { WordApi: { supported: true, version: "1.1" } };
    const matrix = { probeVersion: "0.1.0", capabilities: [] } as unknown as CapabilityMatrix;
    const deps = makeDeps({
      probeOfficeRequirementSets: vi.fn(() => requirementSets),
      buildCapabilityMatrix: vi.fn(() => matrix),
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.probeCapabilities(dispatch, OTHER_HOST);
    expect(deps.probeOfficeRequirementSets).not.toHaveBeenCalled();
    expect(actions()).toEqual([]);

    await controller.probeCapabilities(dispatch, WORD_HOST);
    expect(deps.buildCapabilityMatrix).toHaveBeenCalledWith({
      host: toHostDiagnostics(WORD_HOST),
      requirementSets,
      runtimeProbes: [],
    });
    expect(actions()).toEqual([{ type: "capabilities/set", matrix }]);
  });

  it("能力矩阵：探测抛错时静默降级，不阻断聊天", async () => {
    const deps = makeDeps({
      probeOfficeRequirementSets: vi.fn(() => {
        throw new Error("requirements unavailable");
      }),
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await expect(controller.probeCapabilities(dispatch, WORD_HOST)).resolves.toBeUndefined();
    expect(actions()).toEqual([]);
  });

  it("撤销探测：undo 与 redo 同时可用才返回 true；异常失败关闭", async () => {
    const controller = createAppController(makeDeps());
    expect(await controller.detectUndoSupport(WORD_HOST)).toBe(true);

    const noRedo = makeDeps({ detectUndoSupport: vi.fn(async () => ({ undo: true, redo: false, detail: "x" })) });
    expect(await createAppController(noRedo).detectUndoSupport(WORD_HOST)).toBe(false);

    const broken = makeDeps({ detectUndoSupport: vi.fn(async () => { throw new Error("Word 不可用"); }) });
    expect(await createAppController(broken).detectUndoSupport(WORD_HOST)).toBe(false);

    const nonWord = makeDeps();
    expect(await createAppController(nonWord).detectUndoSupport(OTHER_HOST)).toBe(false);
    expect(nonWord.detectUndoSupport).not.toHaveBeenCalled();
  });
});

describe("启动控制器：后台建立会话、快照与索引", () => {
  it("成功路径：探测通道 → 建立会话 → 读快照 → 建索引并写入 store", async () => {
    const tracker = makeRealTracker();
    const read = makeReadResult(["warn-a"], "success");
    const createSessionTracker = vi.fn(async () => tracker);
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const deps = makeDeps({
      createSessionTracker,
      createIndex,
      readDocumentSnapshot: vi.fn(async () => read),
      probeWordChannel: vi.fn(async () => ({ ok: true, code: "" })),
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.loadDocumentView(dispatch, WORD_HOST);

    expect(deps.probeWordChannel).toHaveBeenCalledTimes(1);
    expect(createSessionTracker).toHaveBeenCalledWith({ fullName: WORD_HOST.fullName, readOnly: false });
    expect(createIndex).toHaveBeenCalledWith(read.snapshot);
    expect(actions().map((action) => action.type)).toEqual(["session/set", "runtime/set", "snapshot/set", "runtime/set"]);

    const snapshotAction = ofType(actions(), "snapshot/set")[0]!;
    expect(snapshotAction.snapshot).toBe(read.snapshot);
    expect(snapshotAction.warnings).toEqual(["warn-a"]);
    const runtime = ofType(actions(), "runtime/set");
    expect(runtime[0]!.sessionTracker).toBe(tracker);
    expect(runtime[1]!.documentIndex).toEqual({ snapshot: read.snapshot } as unknown as NodeLookup);
    expect(ofType(actions(), "banner/set")).toEqual([]);
  });

  it("会话降级：指纹读取失败时用占位会话继续，降级说明与读取警告合并展示", async () => {
    const createSessionTracker = vi.fn(async () => {
      throw Object.assign(new Error("指纹读不到"), { code: "GeneralException" });
    });
    const read = makeReadResult(["warn-read"], "degraded");
    const deps = makeDeps({ createSessionTracker, readDocumentSnapshot: vi.fn(async () => read) });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.loadDocumentView(dispatch, WORD_HOST);

    const runtime = ofType(actions(), "runtime/set");
    expect(runtime[0]!.sessionTracker).toBeInstanceOf(DocumentSessionTracker);
    expect(runtime[0]!.sessionTracker!.current.fullName).toBe(WORD_HOST.fullName);
    const snapshotAction = ofType(actions(), "snapshot/set")[0]!;
    expect(snapshotAction.warnings[0]).toContain("GeneralException");
    expect(snapshotAction.warnings[1]).toBe("warn-read");
    expect(ofType(actions(), "banner/set")).toEqual([]);
  });

  it("全部读取方式失败：给出可操作警告横幅，不建索引、不写快照", async () => {
    const error = Object.assign(new Error("[读取文档内容] GeneralException"), { code: "GeneralException" });
    const readDocumentSnapshot = vi.fn(async () => {
      throw error;
    });
    const getBodyOoxml = vi.fn(async () => {
      throw new Error("ooxml 失败");
    });
    // 五级降级全部失败时抛出的是最后一级（docx）的错误——上层据此给出建议。
    const lastError = new Error("docx 失败");
    const readMainDocumentXml = vi.fn(async () => {
      throw lastError;
    });
    const describeIndexFailure = vi.fn(() => "可操作的建议");
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const deps = makeDeps({
      readDocumentSnapshot,
      getBodyOoxml,
      readMainDocumentXml,
      describeIndexFailure,
      createIndex,
      probeWordChannel: vi.fn(async () => ({ ok: true, code: "" })),
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.loadDocumentView(dispatch, WORD_HOST);

    expect(readDocumentSnapshot).toHaveBeenCalledTimes(3);
    expect(deps.sleep).toHaveBeenCalledWith(1500);
    expect(getBodyOoxml).toHaveBeenCalledTimes(1);
    expect(readMainDocumentXml).toHaveBeenCalledTimes(1);
    expect(describeIndexFailure).toHaveBeenCalledWith(lastError, { ok: true, code: "" });
    expect(createIndex).not.toHaveBeenCalled();
    expect(ofType(actions(), "snapshot/set")).toEqual([]);
    expect(ofType(actions(), "banner/set")).toEqual([
      { type: "banner/set", banner: { kind: "warning", message: t("banner.indexFailed", { message: "可操作的建议" }) } },
    ]);
  });

  it("非 Word 宿主不探测通道、不读文档", async () => {
    const deps = makeDeps();
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.loadDocumentView(dispatch, OTHER_HOST);

    expect(deps.probeWordChannel).not.toHaveBeenCalled();
    expect(deps.createSessionTracker).not.toHaveBeenCalled();
    expect(actions()).toEqual([]);
  });

  it("取消标志在通道探测后生效：不再建立会话或派发结果", async () => {
    let cancelled = false;
    const probeWordChannel = vi.fn(async () => {
      cancelled = true;
      return { ok: true, code: "" };
    });
    const deps = makeDeps({ probeWordChannel });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.loadDocumentView(dispatch, WORD_HOST, () => cancelled);

    expect(deps.createSessionTracker).not.toHaveBeenCalled();
    expect(deps.readDocumentSnapshot).not.toHaveBeenCalled();
    expect(actions()).toEqual([]);
  });

  it("较晚完成的启动读取不会覆盖之后开始的视图重建（修订号生效）", async () => {
    const staleRead = deferred<ReadSnapshotResult>();
    const fresh = makeReadResult([], "fresh");
    let call = 0;
    const readDocumentSnapshot = vi.fn(async (_options: ReadSnapshotOptions) => {
      call += 1;
      if (call === 1) return staleRead.promise;
      return fresh;
    });
    const { tracker, refresh } = makeFakeTracker();
    const controller = createAppController(
      makeDeps({ readDocumentSnapshot, createSessionTracker: vi.fn(async () => tracker) }),
    );
    const { dispatch, actions } = createDispatch();

    const bootstrap = controller.loadDocumentView(dispatch, WORD_HOST);
    await vi.waitFor(() => expect(readDocumentSnapshot).toHaveBeenCalledTimes(1));

    await controller.afterUndoRedo(dispatch, tracker);
    expect(refresh).toHaveBeenCalledTimes(1);

    staleRead.resolve(makeReadResult(["stale"], "stale"));
    await bootstrap;

    const snapshots = ofType(actions(), "snapshot/set");
    expect(snapshots).toHaveLength(1);
    expect(snapshots[0]!.snapshot.meta.hash).toBe("fresh");
    expect(snapshots[0]!.warnings).toEqual([]);
  });
});

describe("启动控制器：视图重建、撤销与快照恢复", () => {
  it("rebuildDocumentView：没有 tracker 时什么都不做", async () => {
    const deps = makeDeps();
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.rebuildDocumentView(dispatch, null);

    expect(deps.readDocumentSnapshot).not.toHaveBeenCalled();
    expect(actions()).toEqual([]);
  });

  it("rebuildDocumentView：刷新 tracker、读取完整快照、重建索引", async () => {
    const read = makeReadResult(["read-warn"], "rebuilt");
    const { tracker, refresh } = makeFakeTracker();
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const deps = makeDeps({ readDocumentSnapshot: vi.fn(async () => read), createIndex });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.rebuildDocumentView(dispatch, tracker);

    expect(refresh).toHaveBeenCalledTimes(1);
    expect(deps.readDocumentSnapshot).toHaveBeenCalledWith({
      session: tracker.current,
      maxParagraphs: MAX_INDEXED_PARAGRAPHS,
    });
    expect(createIndex).toHaveBeenCalledWith(read.snapshot);
    expect(actions().map((action) => action.type)).toEqual(["session/set", "snapshot/set", "runtime/set"]);
    expect(ofType(actions(), "snapshot/set")[0]!.warnings).toEqual(["read-warn"]);
    expect(ofType(actions(), "runtime/set")[0]!.documentIndex).toEqual({ snapshot: read.snapshot });
  });

  it("rebuildDocumentView：刷新失败时给出 refreshFailed 横幅且不写快照", async () => {
    const { tracker } = makeFakeTracker({ refreshError: new Error("网络断了") });
    const deps = makeDeps();
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.rebuildDocumentView(dispatch, tracker);

    expect(deps.readDocumentSnapshot).not.toHaveBeenCalled();
    expect(actions()).toEqual([
      { type: "banner/set", banner: { kind: "warning", message: t("banner.refreshFailed", { message: "网络断了" }) } },
    ]);
  });

  it("afterUndoRedo：先清计划，再刷新版本与快照", async () => {
    const read = makeReadResult([], "undo");
    const { tracker, refresh } = makeFakeTracker();
    const controller = createAppController(makeDeps({ readDocumentSnapshot: vi.fn(async () => read) }));
    const { dispatch, actions } = createDispatch();

    await controller.afterUndoRedo(dispatch, tracker);

    expect(refresh).toHaveBeenCalledTimes(1);
    expect(actions()[0]).toEqual({ type: "plan/clear" });
    expect(actions().map((action) => action.type)).toEqual(["plan/clear", "session/set", "snapshot/set", "runtime/set"]);
  });

  it("afterRestore：清计划、重置会话、重建视图并给出 info 横幅", async () => {
    const read = makeReadResult([], "restore");
    const { tracker, refresh } = makeFakeTracker();
    const controller = createAppController(makeDeps({ readDocumentSnapshot: vi.fn(async () => read) }));
    const { dispatch, actions } = createDispatch();

    await controller.afterRestore(dispatch, tracker);

    expect(refresh).toHaveBeenCalledTimes(1);
    expect(actions().map((action) => action.type)).toEqual([
      "plan/clear",
      "chat/reset",
      "session/set",
      "snapshot/set",
      "runtime/set",
      "banner/set",
    ]);
    expect(actions()[5]).toEqual({
      type: "banner/set",
      banner: { kind: "info", message: t("banner.restored") },
    });
  });

  it("afterRestore：没有 tracker 时仍重置并提示，只是不刷新快照", async () => {
    const deps = makeDeps();
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    await controller.afterRestore(dispatch, null);

    expect(deps.readDocumentSnapshot).not.toHaveBeenCalled();
    expect(actions().map((action) => action.type)).toEqual(["plan/clear", "chat/reset", "banner/set"]);
  });
});

describe("启动控制器：对话读取与地图定位", () => {
  it("非 Word 宿主读取对话直接抛出未就绪错误", async () => {
    const controller = createAppController(makeDeps());
    const { dispatch, actions } = createDispatch();

    await expect(controller.readChatDocument(dispatch, OTHER_HOST, null)).rejects.toThrow(t("chat.notReady"));
    expect(actions()).toEqual([]);
  });

  it("同一文档复用现有 tracker：刷新后读快照、建索引并返回完整上下文", async () => {
    const session = makeSession();
    const { tracker, refresh } = makeFakeTracker({ initial: session });
    const read = makeReadResult(["read-warn"], "chat");
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const createSessionTracker = vi.fn(async () => makeRealTracker());
    const deps = makeDeps({
      createSessionTracker,
      readDocumentSnapshot: vi.fn(async () => read),
      createIndex,
    });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    const turn = await controller.readChatDocument(dispatch, WORD_HOST, tracker);

    expect(deps.readDocumentFacts).toHaveBeenCalledTimes(1);
    expect(refresh).toHaveBeenCalledTimes(1);
    expect(createSessionTracker).not.toHaveBeenCalled();
    expect(turn.session).toEqual(session);
    expect(turn.tracker).toBe(tracker);
    expect(turn.snapshot).toBe(read.snapshot);
    expect(turn.index).toEqual({ snapshot: read.snapshot });
    expect(turn.coverage).toEqual({ total: 3, live: true });
    expect(actions().map((action) => action.type)).toEqual(["session/set", "snapshot/set", "runtime/set"]);
    expect(ofType(actions(), "snapshot/set")[0]!.warnings).toEqual(["read-warn"]);
    expect(ofType(actions(), "runtime/set")[0]!.sessionTracker).toBe(tracker);
    expect(ofType(actions(), "runtime/set")[0]!.documentIndex).toEqual(turn.index);
  });

  it("现有 tracker 刷新失败时重建会话，不把旧会话交给对话", async () => {
    const oldTracker = makeFakeTracker({ refreshError: new Error("stale") }).tracker;
    const newSession = makeSession("C:\\docs\\b.docx");
    const newTracker = makeRealTracker(newSession);
    const createSessionTracker = vi.fn(async () => newTracker);
    const read = makeReadResult([], "recreated");
    const deps = makeDeps({
      createSessionTracker,
      readDocumentFacts: vi.fn(() => ({ fullName: newSession.fullName, readOnly: false })),
      readDocumentSnapshot: vi.fn(async () => read),
    });
    const controller = createAppController(deps);
    const { dispatch } = createDispatch();

    const turn = await controller.readChatDocument(dispatch, WORD_HOST, oldTracker);

    expect(createSessionTracker).toHaveBeenCalledWith({ fullName: newSession.fullName, readOnly: false });
    expect(turn.tracker).toBe(newTracker);
    expect(turn.session).toEqual(newSession);
    expect(turn.coverage).toEqual({ total: 3, live: true });
  });

  it("当前文档换了文件时直接重建 tracker，不刷新旧文档", async () => {
    const oldTracker = makeFakeTracker({ initial: makeSession("C:\\docs\\old.docx") });
    const newSession = makeSession("C:\\docs\\new.docx");
    const newTracker = makeRealTracker(newSession);
    const createSessionTracker = vi.fn(async () => newTracker);
    const deps = makeDeps({
      createSessionTracker,
      readDocumentFacts: vi.fn(() => ({ fullName: newSession.fullName, readOnly: false })),
    });
    const controller = createAppController(deps);
    const { dispatch } = createDispatch();

    const turn = await controller.readChatDocument(dispatch, WORD_HOST, oldTracker.tracker);

    expect(oldTracker.refresh).not.toHaveBeenCalled();
    expect(createSessionTracker).toHaveBeenCalledTimes(1);
    expect(turn.tracker).toBe(newTracker);
  });

  it("刷新后 tracker 指向别的文档时也重建会话", async () => {
    const oldTracker = makeFakeTracker({ afterRefresh: makeSession("C:\\docs\\moved.docx") });
    const newTracker = makeRealTracker(makeSession(WORD_HOST.fullName));
    const createSessionTracker = vi.fn(async () => newTracker);
    const deps = makeDeps({ createSessionTracker });
    const controller = createAppController(deps);
    const { dispatch } = createDispatch();

    const turn = await controller.readChatDocument(dispatch, WORD_HOST, oldTracker.tracker);

    expect(oldTracker.refresh).toHaveBeenCalledTimes(1);
    expect(createSessionTracker).toHaveBeenCalledTimes(1);
    expect(turn.tracker).toBe(newTracker);
    expect(turn.session.fullName).toBe(WORD_HOST.fullName);
  });

  it("会话降级时把降级说明并入快照警告，并如实标记 coverage.live=false", async () => {
    const createSessionTracker = vi.fn(async () => {
      throw Object.assign(new Error("指纹读不到"), { code: "GeneralException" });
    });
    const read = makeReadResult(["read-warn"], "degraded-chat");
    const deps = makeDeps({ createSessionTracker, readDocumentSnapshot: vi.fn(async () => read) });
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();

    const turn = await controller.readChatDocument(dispatch, WORD_HOST, null);

    expect(turn.coverage).toEqual({ total: 3, live: false });
    expect(turn.tracker).toBeInstanceOf(DocumentSessionTracker);
    const snapshotAction = ofType(actions(), "snapshot/set")[0]!;
    expect(snapshotAction.warnings[0]).toContain("GeneralException");
    expect(snapshotAction.warnings[1]).toBe("read-warn");
  });

  it("已中止的信号在读取快照前生效：不派发任何状态", async () => {
    const { tracker } = makeFakeTracker();
    const deps = makeDeps();
    const controller = createAppController(deps);
    const { dispatch, actions } = createDispatch();
    const abort = new AbortController();
    abort.abort();

    await expect(controller.readChatDocument(dispatch, WORD_HOST, tracker, abort.signal)).rejects.toMatchObject({ name: "AbortError" });
    expect(deps.readDocumentSnapshot).not.toHaveBeenCalled();
    expect(actions()).toEqual([]);
  });

  it("读取快照期间被中止：即使已读到内容也不写回 store", async () => {
    const { tracker } = makeFakeTracker();
    const abort = new AbortController();
    const readDocumentSnapshot = vi.fn(async () => {
      abort.abort();
      return makeReadResult([], "aborted");
    });
    const controller = createAppController(makeDeps({ readDocumentSnapshot }));
    const { dispatch, actions } = createDispatch();

    await expect(controller.readChatDocument(dispatch, WORD_HOST, tracker, abort.signal)).rejects.toMatchObject({ name: "AbortError" });
    expect(readDocumentSnapshot).toHaveBeenCalledTimes(1);
    expect(actions()).toEqual([]);
  });

  it("地图定位：p_N 解析为段落下标并调用 revealParagraph", async () => {
    const revealParagraph = vi.fn(async () => undefined);
    const controller = createAppController(makeDeps({ revealParagraph }));
    const { dispatch, actions } = createDispatch();

    await controller.revealDocumentNode(dispatch, "p_7");
    expect(revealParagraph).toHaveBeenCalledWith(7);
    expect(actions()).toEqual([]);

    await controller.revealDocumentNode(dispatch, "not-an-anchor");
    expect(revealParagraph).toHaveBeenCalledTimes(1);
    expect(actions()).toEqual([]);
  });

  it("地图定位失败时给出 locateFailed 横幅", async () => {
    const revealParagraph = vi.fn(async () => {
      throw new Error("找不到段落");
    });
    const controller = createAppController(makeDeps({ revealParagraph }));
    const { dispatch, actions } = createDispatch();

    await controller.revealDocumentNode(dispatch, "p_2");

    expect(actions()).toEqual([
      { type: "banner/set", banner: { kind: "warning", message: t("banner.locateFailed", { message: "找不到段落" }) } },
    ]);
  });
});

describe("快照降级链与索引组装", () => {
  function snapshotDeps(overrides: Partial<SnapshotReadDeps> = {}): SnapshotReadDeps {
    return {
      readDocumentSnapshot: vi.fn(async () => makeReadResult([], "full")),
      getBodyOoxml: vi.fn(async () => "<w:document/>"),
      readMainDocumentXml: vi.fn(async () => "<w:document/>"),
      analyzeDocumentXml: vi.fn(() => makeXmlAnalysis()),
      sleep: vi.fn(async () => undefined),
      ...overrides,
    };
  }

  it("第一次就成功：只读一次完整快照，不追加降级说明", async () => {
    const deps = snapshotDeps();
    const session = makeSession();
    const result = await readSnapshotWithFallback(session, deps);

    expect(result.snapshot.meta.hash).toBe("full");
    expect(result.warnings).toEqual([]);
    expect(deps.readDocumentSnapshot).toHaveBeenCalledTimes(1);
    expect(deps.readDocumentSnapshot).toHaveBeenCalledWith({ session, maxParagraphs: MAX_INDEXED_PARAGRAPHS });
    expect(deps.sleep).not.toHaveBeenCalled();
  });

  it("第二次（等待 1.5 秒后重试）成功：追加 retry 降级说明", async () => {
    const readDocumentSnapshot = vi
      .fn()
      .mockRejectedValueOnce(new Error("Word 还在排版"))
      .mockResolvedValueOnce(makeReadResult(["base"], "retry"));
    const deps = snapshotDeps({ readDocumentSnapshot });
    const result = await readSnapshotWithFallback(makeSession(), deps);

    expect(deps.sleep).toHaveBeenCalledWith(1500);
    expect(readDocumentSnapshot).toHaveBeenCalledTimes(2);
    expect(readDocumentSnapshot.mock.calls[1]![0]).toMatchObject({ maxParagraphs: MAX_INDEXED_PARAGRAPHS });
    expect(result.warnings).toEqual(["base", t("banner.indexDegradedRetry")]);
  });

  it("第三次（最小快照）成功：关闭表格/域/书签/分节/样式并追加 minimal 说明", async () => {
    const readDocumentSnapshot = vi
      .fn()
      .mockRejectedValueOnce(new Error("busy"))
      .mockRejectedValueOnce(new Error("still busy"))
      .mockResolvedValueOnce(makeReadResult([], "minimal"));
    const deps = snapshotDeps({ readDocumentSnapshot });
    const session = makeSession();
    const result = await readSnapshotWithFallback(session, deps);

    expect(deps.sleep).toHaveBeenCalledWith(1500);
    expect(readDocumentSnapshot).toHaveBeenCalledTimes(3);
    expect(readDocumentSnapshot.mock.calls[2]![0]).toEqual({
      session,
      maxParagraphs: MAX_INDEXED_PARAGRAPHS,
      includeTables: false,
      includeFields: false,
      includeBookmarks: false,
      includeSections: false,
      includeStyles: false,
    });
    expect(result.warnings).toEqual([t("banner.indexDegradedMinimal")]);
  });

  it("第四次（正文 OOXML）成功：绕开段落集合组装索引并追加 ooxml 说明", async () => {
    const readDocumentSnapshot = vi.fn(async () => {
      throw new Error("paragraphs 集合不可用");
    });
    const analyzeDocumentXml = vi.fn(() =>
      makeXmlAnalysis({
        tables: [{ text: "表格内容", rowCount: 2 }],
        fields: ["TOC \\o \"1-3\"", "AUTHOR"],
        bookmarks: ["bm1"],
        sectionCount: 2,
      }),
    );
    const getBodyOoxml = vi.fn(async () => "<w:document/>");
    const readMainDocumentXml = vi.fn(async () => "<w:document/>");
    const deps = snapshotDeps({ readDocumentSnapshot, analyzeDocumentXml, getBodyOoxml, readMainDocumentXml });
    const result = await readSnapshotWithFallback(makeSession(), deps);

    expect(readDocumentSnapshot).toHaveBeenCalledTimes(3);
    expect(getBodyOoxml).toHaveBeenCalledTimes(1);
    expect(readMainDocumentXml).not.toHaveBeenCalled();
    expect(result.warnings).toEqual([t("banner.indexDegradedOoxml")]);
    const anchors = result.snapshot.nodes.map((node) => node.anchorId);
    expect(anchors).toEqual(["p_0", "p_1", "t_0", "fld_0", "fld_1", "bm_0", "sec_0", "sec_1"]);
    expect(result.snapshot.references.map((ref) => ref.kind)).toEqual(["crossref", "citation"]);
    expect(result.stats.tableCount).toBe(1);
    expect(result.stats.fieldCount).toBe(2);
    expect(result.stats.bookmarkCount).toBe(1);
    expect(result.stats.sectionCount).toBe(2);
    expect(result.paragraphCoverage).toEqual({ total: 2, live: false });
  });

  it("第五次（.docx 字节）成功：追加 docx 说明", async () => {
    const readDocumentSnapshot = vi.fn(async () => {
      throw new Error("对象模型不可用");
    });
    const getBodyOoxml = vi.fn(async () => {
      throw new Error("getOoxml 也不可用");
    });
    const readMainDocumentXml = vi.fn(async () => "<w:document/>");
    const deps = snapshotDeps({ readDocumentSnapshot, getBodyOoxml, readMainDocumentXml });
    const result = await readSnapshotWithFallback(makeSession(), deps);

    expect(readDocumentSnapshot).toHaveBeenCalledTimes(3);
    expect(getBodyOoxml).toHaveBeenCalledTimes(1);
    expect(readMainDocumentXml).toHaveBeenCalledTimes(1);
    expect(result.warnings).toEqual([t("banner.indexDegradedDocx")]);
    expect(result.snapshot.nodes[0]!.anchorId).toBe("p_0");
  });

  it("五级全部失败时抛出最后一次错误（docx 路径）", async () => {
    const readDocumentSnapshot = vi.fn(async () => {
      throw new Error("前三级失败");
    });
    const getBodyOoxml = vi.fn(async () => {
      throw new Error("ooxml 失败");
    });
    const readMainDocumentXml = vi.fn(async () => {
      throw new Error("docx 最后失败");
    });
    const deps = snapshotDeps({ readDocumentSnapshot, getBodyOoxml, readMainDocumentXml });

    await expect(readSnapshotWithFallback(makeSession(), deps)).rejects.toThrow("docx 最后失败");
    expect(readDocumentSnapshot).toHaveBeenCalledTimes(3);
    expect(deps.sleep).toHaveBeenCalledTimes(1);
    expect(getBodyOoxml).toHaveBeenCalledTimes(1);
    expect(readMainDocumentXml).toHaveBeenCalledTimes(1);
  });

  it("indexFromParagraphs：补全邻居哈希、表格/域/书签/分节与统计，分节文案走 i18n", () => {
    const analysis = makeXmlAnalysis({
      tables: [{ text: "表格文字", rowCount: 3 }],
      fields: ["REF _Ref1", "DATE"],
      bookmarks: ["_Ref1"],
      sectionCount: 2,
    });
    const session = { ...makeSession(), lastValidatedAt: "2026-05-01T00:00:00.000Z" };
    const result = indexFromParagraphs(analysis, session);

    const byId = new Map(result.snapshot.nodes.map((node) => [node.anchorId, node]));
    expect(byId.get("p_0")!.neighborBeforeHash).toBeNull();
    expect(byId.get("p_0")!.neighborAfterHash).toBe(hashText("标题"));
    expect(byId.get("p_1")!.neighborBeforeHash).toBe(hashText("第一段"));
    expect(byId.get("p_1")!.neighborAfterHash).toBeNull();
    expect(byId.get("p_1")!.styleId).toBe("Heading1");
    expect(byId.get("t_0")!.formatSnapshot).toEqual({ rowCount: 3, cellsIndexed: false });
    expect(byId.get("fld_0")!.formatSnapshot).toEqual({ code: "REF _Ref1", resultKnown: false });
    expect(byId.get("bm_0")!.text).toBe("_Ref1");
    expect(byId.get("sec_0")!.text).toBe(t("banner.sectionLabel", { n: 1 }));
    expect(byId.get("sec_1")!.text).toBe(t("banner.sectionLabel", { n: 2 }));
    expect(result.snapshot.references).toEqual([
      { kind: "crossref", anchorId: "fld_0", text: "REF _Ref1" },
      { kind: "citation", anchorId: "fld_1", text: "DATE" },
    ]);
    expect(result.snapshot.meta).toEqual({
      documentId: session.officeDocumentId,
      sessionId: session.sessionId,
      hash: session.documentHash,
      version: session.observedVersion,
      fullName: session.fullName,
    });
    expect(result.snapshot.nodes.find((node) => node.anchorId === "p_0")!.version).toBe(Date.parse(session.lastValidatedAt));
    expect(result.stats).toEqual({
      paragraphCount: 2,
      batches: 1,
      durationMs: 0,
      tableCount: 1,
      fieldCount: 2,
      bookmarkCount: 1,
      sectionCount: 2,
    });
    expect(result.warnings).toEqual([]);
  });

  it("indexFromParagraphs：超过 2000 段时截断并给出警告", () => {
    const paragraphs = Array.from({ length: MAX_INDEXED_PARAGRAPHS + 1 }, (_, index) => ({ styleId: null, text: `第 ${index} 段` }));
    const result = indexFromParagraphs(makeXmlAnalysis({ paragraphs, sectionCount: 0 }), makeSession());

    expect(result.snapshot.nodes).toHaveLength(MAX_INDEXED_PARAGRAPHS);
    expect(result.stats.paragraphCount).toBe(MAX_INDEXED_PARAGRAPHS + 1);
    expect(result.warnings).toHaveLength(1);
    expect(result.warnings[0]).toContain(String(MAX_INDEXED_PARAGRAPHS + 1));
  });
});

describe("withStage 与降级会话工厂", () => {
  it("withStage 保留阶段前缀与错误码；成功时原样返回", async () => {
    await expect(
      withStage("读取文档", async () => {
        throw Object.assign(new Error("坏了"), { code: "GeneralException" });
      }),
    ).rejects.toMatchObject({ message: "[读取文档] 坏了", code: "GeneralException" });
    expect(await withStage("读取文档", async () => 42)).toBe(42);
  });

  it("createSessionResilient：主路径成功时返回真实 tracker 且无降级说明", async () => {
    const tracker = makeRealTracker();
    const result = await createSessionResilient(WORD_HOST, {
      createSessionTracker: vi.fn(async () => tracker),
      createPlaceholderSession,
      normalizeOfficeError,
      t,
    });

    expect(result).toEqual({ tracker, degraded: null });
  });

  it("createSessionResilient：指纹读取失败时降级为占位会话并带错误码提示", async () => {
    const result = await createSessionResilient(WORD_HOST, {
      createSessionTracker: vi.fn(async () => {
        throw Object.assign(new Error("指纹读不到"), { code: "GeneralException" });
      }),
      createPlaceholderSession,
      normalizeOfficeError,
      t,
    });

    expect(result.degraded).toBe(t("banner.sessionDegraded", { code: "GeneralException" }));
    expect(result.tracker.current.fullName).toBe(WORD_HOST.fullName);
    expect(result.tracker.current.readOnly).toBe(false);
  });
});
