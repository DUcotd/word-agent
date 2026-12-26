// @vitest-environment jsdom
import React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { CapabilityMatrix, DocumentSnapshot, NodeLookup } from "@word-agent/protocol";
import { App } from "./App.js";
import { createAppController, type AppController, type AppControllerDeps } from "./controllers/appController.js";
import { setLocale, t } from "./i18n/index.js";
import type { OfficeHostInfo } from "./office/host.js";
import type { ReadSnapshotResult } from "./office/reader.js";
import { DocumentSessionTracker, createPlaceholderSession } from "./office/session.js";
import { DEFAULT_SETTINGS, type Settings } from "./state/settings.js";

/**
 * App 外壳的 DOM 行为测试。
 *
 * 为什么把子面板替换成桩：App 的职责是“组合 + 渲染 + 把子面板事件接到启动控制器”。
 * ChatPanel / SettingsPanel / OperationLog / DiagnosticsPanel 的编排各自由自己的
 * 控制器测试覆盖；这里用桩组件捕获 props，既能断言接线，又不会被其它面板的
 * IndexedDB / Gateway / Office IO 干扰。
 *
 * 启动链路本身不 mock：用真实的 createAppController + 真实 store，只替换 I/O 适配器，
 * 因此“设置读回 → 宿主状态 → 会话/快照/索引 → 失败横幅”是端到端走通的。
 */

/**
 * jsdom 没有 ResizeObserver，而 Fluent UI 的 MessageBar 在挂载时用它做换行重排。
 * 这是测试环境补齐浏览器 API，不改变生产代码路径。
 */
class ResizeObserverStub {
  observe(): void {}
  unobserve(): void {}
  disconnect(): void {}
}
if (typeof globalThis.ResizeObserver === "undefined") {
  (globalThis as unknown as { ResizeObserver: typeof ResizeObserverStub }).ResizeObserver = ResizeObserverStub;
}

const captured = vi.hoisted(() => ({
  chat: null as Record<string, unknown> | null,
  settings: null as Record<string, unknown> | null,
  documentMap: null as Record<string, unknown> | null,
  operationLog: null as Record<string, unknown> | null,
}));

vi.mock("./ui/ChatPanel.js", async () => {
  const ReactMod = await import("react");
  return {
    ChatPanel: (props: Record<string, unknown>) => {
      captured.chat = props;
      return ReactMod.createElement(
        "div",
        { "data-testid": "chat-panel" },
        ReactMod.createElement(
          "button",
          {
            type: "button",
            "data-testid": "mock-open-settings",
            onClick: props.onOpenSettings as (() => void) | undefined,
          },
          "mock-open-settings",
        ),
      );
    },
  };
});

vi.mock("./ui/SettingsPanel.js", async () => {
  const ReactMod = await import("react");
  return {
    SettingsPanel: (props: Record<string, unknown>) => {
      captured.settings = props;
      return ReactMod.createElement("div", {
        "data-testid": "settings-panel",
        "data-open-gateway": String(props.openGateway),
      });
    },
  };
});

vi.mock("./ui/DocumentMap.js", async () => {
  const ReactMod = await import("react");
  return {
    DocumentMap: (props: Record<string, unknown>) => {
      captured.documentMap = props;
      return ReactMod.createElement("div", { "data-testid": "document-map" });
    },
  };
});

vi.mock("./ui/OperationLog.js", async () => {
  const ReactMod = await import("react");
  return {
    OperationLog: (props: Record<string, unknown>) => {
      captured.operationLog = props;
      return ReactMod.createElement("div", { "data-testid": "operation-log" });
    },
  };
});

vi.mock("./ui/ConversationList.js", async () => {
  const ReactMod = await import("react");
  return { ConversationList: () => ReactMod.createElement("div", { "data-testid": "conversation-list" }) };
});

vi.mock("./diagnostics/DiagnosticsPanel.js", async () => {
  const ReactMod = await import("react");
  return { DiagnosticsPanel: () => ReactMod.createElement("div", { "data-testid": "diagnostics-panel" }) };
});

const BASE_HOST: OfficeHostInfo = {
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
  ...BASE_HOST,
  host: "Excel",
  isWord: false,
  readyError: { code: "NotWordHost", message: "not word" },
};

function makeReadResult(warnings: string[] = [], tag = "v1"): ReadSnapshotResult {
  return {
    snapshot: {
      meta: {
        documentId: "doc-1",
        sessionId: "sess-1",
        hash: tag,
        version: tag,
        fullName: BASE_HOST.fullName,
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

function makeTracker(host: OfficeHostInfo = BASE_HOST) {
  const tracker = new DocumentSessionTracker(
    createPlaceholderSession({ fullName: host.fullName, readOnly: host.readOnly }),
  );
  const refresh = vi.fn(async () => ({
    session: tracker.current,
    changed: false,
    previousVersion: tracker.current.observedVersion,
  }));
  tracker.refresh = refresh;
  return { tracker, refresh };
}

function makeAppDeps(overrides: Partial<AppControllerDeps> = {}): Partial<AppControllerDeps> {
  return {
    loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status: "ok" as const })),
    setLocale: vi.fn(),
    createSessionTracker: vi.fn(async () =>
      new DocumentSessionTracker(createPlaceholderSession({ fullName: BASE_HOST.fullName, readOnly: BASE_HOST.readOnly })),
    ),
    probeOfficeRequirementSets: vi.fn(() => ({})),
    buildCapabilityMatrix: vi.fn(() => ({ probeVersion: "0.1.0", capabilities: [] }) as unknown as CapabilityMatrix),
    probeWordChannel: vi.fn(async () => ({ ok: true, code: "" })),
    describeIndexFailure: vi.fn((error: Error, _channel: { ok: boolean; code: string }) => `失败原因：${error.message}`),
    readDocumentFacts: vi.fn(() => ({ fullName: BASE_HOST.fullName, readOnly: false })),
    createIndex: vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup),
    detectUndoSupport: vi.fn(async () => ({ undo: true, redo: true, detail: "ok" })),
    revealParagraph: vi.fn(async () => undefined),
    readDocumentSnapshot: vi.fn(async () => makeReadResult()),
    getBodyOoxml: vi.fn(async () => {
      throw new Error("ooxml 失败");
    }),
    readMainDocumentXml: vi.fn(async () => {
      throw new Error("docx 失败");
    }),
    sleep: vi.fn(async () => undefined),
    ...overrides,
  };
}

beforeEach(() => {
  cleanup();
  setLocale("zh-CN");
  window.history.replaceState({}, "", "/");
  captured.chat = null;
  captured.settings = null;
  captured.documentMap = null;
  captured.operationLog = null;
});

afterEach(() => {
  cleanup();
});

describe("App 启动：设置、宿主与文档视图", () => {
  it("读取设置与宿主，后台建立会话/快照/索引，并展示连接状态与快照警告", async () => {
    const settings: Settings = { ...DEFAULT_SETTINGS, locale: "en-US", gatewayUrl: "http://127.0.0.1:4321" };
    const { tracker } = makeTracker();
    const read = makeReadResult(["只索引了前 2000 段", "表格读取失败", "第三条警告"], "initial");
    const createSessionTracker = vi.fn(async () => tracker);
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const readDocumentSnapshot = vi.fn(async () => read);
    const deps = makeAppDeps({
      loadSettingsWithStatus: vi.fn(() => ({ settings, status: "ok" as const })),
      createSessionTracker,
      createIndex,
      readDocumentSnapshot,
    });

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);

    await waitFor(() => expect(createIndex).toHaveBeenCalled());
    // 设置：切语言、写回 store（根节点 lang 反映设置分片）。
    expect(deps.setLocale).toHaveBeenCalledWith("en-US");
    expect(deps.loadSettingsWithStatus).toHaveBeenCalledTimes(1);
    expect(document.querySelector(".wa-shell")?.getAttribute("lang")).toBe("en-US");
    // 宿主：已连接 Word、无只读标记、标题里带宿主三元组。
    expect(screen.getByText("已连接 Word")).toBeTruthy();
    expect(screen.getByTitle("Word · PC · 16.0.0.0")).toBeTruthy();
    expect(screen.queryByText(t("app.readonly"))).toBeNull();
    // 文档：真实会话 + 完整快照 + 索引，三者都进了 store。
    expect(createSessionTracker).toHaveBeenCalledWith({ fullName: BASE_HOST.fullName, readOnly: false });
    expect(readDocumentSnapshot).toHaveBeenCalledWith({ session: tracker.current, maxParagraphs: 2000 });
    expect(createIndex).toHaveBeenCalledWith(read.snapshot);
    // 警告横幅：只展示前两条，并说明还有几条。
    const expectedWarnings = "只索引了前 2000 段；表格读取失败" + t("banner.moreWarnings", { n: 1 });
    expect(await screen.findByText(expectedWarnings)).toBeTruthy();
    // ChatPanel 拿到撤销探测结果与读取端口。
    await waitFor(() => expect(captured.chat!.undoAvailable).toBe(true));
    expect(captured.chat!.active).toBe(true);
    expect(typeof captured.chat!.readDocument).toBe("function");
    expect(typeof captured.chat!.onDocumentChanged).toBe("function");
    expect(typeof captured.chat!.onAfterUndo).toBe("function");
    // 能力矩阵探测在 Word 宿主上执行一次。
    expect(deps.probeOfficeRequirementSets).toHaveBeenCalledTimes(1);
  });

  it("只读文档：头部显示只读标记", async () => {
    const readOnlyHost: OfficeHostInfo = { ...BASE_HOST, readOnly: true };
    const { tracker } = makeTracker(readOnlyHost);
    const deps = makeAppDeps({
      createSessionTracker: vi.fn(async () => tracker),
      readDocumentSnapshot: vi.fn(async () => makeReadResult()),
    });

    render(<App host={readOnlyHost} controller={createAppController(deps)} />);

    expect(await screen.findByText(t("app.readonly"))).toBeTruthy();
    await waitFor(() => expect(deps.readDocumentSnapshot).toHaveBeenCalled());
  });

  it.each(["invalid", "unreadable"] as const)(
    "设置读取状态为 %s 时显示对应警告横幅，但不阻断文档启动",
    async (status) => {
      const readDocumentSnapshot = vi.fn(async () => makeReadResult());
      const deps = makeAppDeps({
        loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status })),
        readDocumentSnapshot,
      });

      render(<App host={BASE_HOST} controller={createAppController(deps)} />);

      const expected = t(status === "invalid" ? "settings.loadInvalid" : "settings.loadUnreadable");
      expect(await screen.findByText(expected)).toBeTruthy();
      expect(deps.setLocale).toHaveBeenCalledWith("zh-CN");
      await waitFor(() => expect(readDocumentSnapshot).toHaveBeenCalled());
    },
  );

  it("设置首次为空（empty）时不显示警告横幅", async () => {
    const deps = makeAppDeps({
      loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status: "empty" as const })),
    });

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);

    await waitFor(() => expect(captured.chat).not.toBeNull());
    expect(screen.queryByText(t("settings.loadInvalid"))).toBeNull();
    expect(screen.queryByText(t("settings.loadUnreadable"))).toBeNull();
  });

  it("非 Word 宿主：显示连接错误横幅，跳过会话/索引/能力/撤销探测", async () => {
    const deps = makeAppDeps();

    render(<App host={OTHER_HOST} controller={createAppController(deps)} />);

    expect(await screen.findByText(t("app.notInWord"))).toBeTruthy();
    expect(screen.queryByText("已连接 Word")).toBeNull();
    expect(screen.queryByText(t("app.readonly"))).toBeNull();
    expect(deps.createSessionTracker).not.toHaveBeenCalled();
    expect(deps.readDocumentSnapshot).not.toHaveBeenCalled();
    expect(deps.probeOfficeRequirementSets).not.toHaveBeenCalled();
    expect(deps.detectUndoSupport).not.toHaveBeenCalled();
    expect(captured.chat!.undoAvailable).toBe(false);
  });

  it("文档建立全部失败：展示可操作原因，不建索引，连接状态仍在", async () => {
    const lastError = Object.assign(new Error("docx 最后失败"), { code: "GeneralException" });
    const readDocumentSnapshot = vi.fn(async () => {
      throw new Error("前三级失败");
    });
    const getBodyOoxml = vi.fn(async () => {
      throw new Error("ooxml 失败");
    });
    const readMainDocumentXml = vi.fn(async () => {
      throw lastError;
    });
    const describeIndexFailure = vi.fn((error: Error, _channel: { ok: boolean; code: string }) => `可操作建议(${error.message})`);
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const deps = makeAppDeps({
      readDocumentSnapshot,
      getBodyOoxml,
      readMainDocumentXml,
      describeIndexFailure,
      createIndex,
    });

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);

    const expected = t("banner.indexFailed", { message: "可操作建议(docx 最后失败)" });
    expect(await screen.findByText(expected)).toBeTruthy();
    expect(describeIndexFailure).toHaveBeenCalledWith(lastError, { ok: true, code: "" });
    expect(readDocumentSnapshot).toHaveBeenCalledTimes(3);
    expect(deps.sleep).toHaveBeenCalledWith(1500);
    expect(createIndex).not.toHaveBeenCalled();
    expect(screen.getByText("已连接 Word")).toBeTruthy();
  });

  it("会话指纹降级：继续读快照并建索引，降级说明与读取警告合并展示", async () => {
    const createSessionTracker = vi.fn(async () => {
      throw Object.assign(new Error("指纹读不到"), { code: "GeneralException" });
    });
    const read = makeReadResult(["读取警告"], "degraded");
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const deps = makeAppDeps({
      createSessionTracker,
      readDocumentSnapshot: vi.fn(async () => read),
      createIndex,
    });

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);

    const expected = `${t("banner.sessionDegraded", { code: "GeneralException" })}；读取警告`;
    expect(await screen.findByText(expected)).toBeTruthy();
    await waitFor(() => expect(createIndex).toHaveBeenCalledWith(read.snapshot));
  });
});

describe("App 事件接线", () => {
  it("ChatPanel：onDocumentChanged / onAfterUndo 触发重建视图并更新警告", async () => {
    const { tracker, refresh } = makeTracker();
    const initial = makeReadResult(["初始警告"], "initial");
    const changed = makeReadResult(["改动后警告"], "changed");
    const undone = makeReadResult(["撤销后警告"], "undone");
    let readCount = 0;
    const readDocumentSnapshot = vi.fn(async () => {
      readCount += 1;
      return [initial, changed, undone][readCount - 1] ?? undone;
    });
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const deps = makeAppDeps({
      createSessionTracker: vi.fn(async () => tracker),
      readDocumentSnapshot,
      createIndex,
    });

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);
    expect(await screen.findByText("初始警告")).toBeTruthy();
    await waitFor(() => expect(captured.chat).not.toBeNull());

    // 文档改动 → 刷新 tracker + 完整快照 + 索引，警告横幅更新。
    await act(async () => {
      (captured.chat!.onDocumentChanged as () => void)();
    });
    await waitFor(() => expect(refresh).toHaveBeenCalledTimes(1));
    expect(await screen.findByText("改动后警告")).toBeTruthy();
    expect(createIndex).toHaveBeenLastCalledWith(changed.snapshot);

    // 撤销/重做后 → 同样重建视图（计划清理由控制器单测覆盖）。
    await act(async () => {
      (captured.chat!.onAfterUndo as () => void)();
    });
    await waitFor(() => expect(refresh).toHaveBeenCalledTimes(2));
    expect(await screen.findByText("撤销后警告")).toBeTruthy();
    expect(createIndex).toHaveBeenLastCalledWith(undone.snapshot);
  });

  it("ChatPanel：readDocument 走控制器读取当前文档并返回上下文", async () => {
    const { tracker, refresh } = makeTracker();
    const chatRead = makeReadResult(["对话读取的警告"], "chat");
    const createIndex = vi.fn((snapshot: DocumentSnapshot) => ({ snapshot }) as unknown as NodeLookup);
    const deps = makeAppDeps({
      createSessionTracker: vi.fn(async () => tracker),
      readDocumentSnapshot: vi.fn(async () => chatRead),
      createIndex,
    });

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);
    await waitFor(() => expect(captured.chat).not.toBeNull());
    await waitFor(() => expect(deps.readDocumentSnapshot).toHaveBeenCalledTimes(1));

    let turn: unknown;
    await act(async () => {
      turn = await (captured.chat!.readDocument as (signal?: AbortSignal) => Promise<unknown>)(undefined);
    });

    // 启动时已建立同文档 tracker：对话读取复用并刷新它，不再新建会话。
    expect(refresh).toHaveBeenCalledTimes(1);
    expect(deps.createSessionTracker).toHaveBeenCalledTimes(1);
    expect(turn).toMatchObject({ snapshot: chatRead.snapshot, session: tracker.current });
    expect((turn as { coverage: unknown }).coverage).toEqual({ total: 3, live: true });
    await waitFor(() => expect(screen.getByText("对话读取的警告")).toBeTruthy());
  });

  it("DocumentMap：onSelect 定位段落（失败出横幅），onRefresh 重建视图", async () => {
    const { tracker, refresh } = makeTracker();
    const read = makeReadResult(["初始"], "initial");
    const revealParagraph = vi
      .fn()
      .mockResolvedValueOnce(undefined)
      .mockRejectedValueOnce(new Error("定位异常"));
    const readDocumentSnapshot = vi.fn(async () => read);
    const deps = makeAppDeps({
      createSessionTracker: vi.fn(async () => tracker),
      readDocumentSnapshot,
      revealParagraph,
    });
    const user = userEvent.setup();

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);
    await waitFor(() => expect(deps.readDocumentSnapshot).toHaveBeenCalledTimes(1));

    await user.click(screen.getByRole("tab", { name: "文档" }));
    expect(await screen.findByTestId("document-map")).toBeTruthy();
    expect(captured.documentMap!.snapshot).toBe(read.snapshot);

    await act(async () => {
      (captured.documentMap!.onSelect as (node: { anchorId: string }) => void)({ anchorId: "p_4" });
    });
    await waitFor(() => expect(revealParagraph).toHaveBeenCalledWith(4));

    await act(async () => {
      (captured.documentMap!.onSelect as (node: { anchorId: string }) => void)({ anchorId: "p_5" });
    });
    await waitFor(() => expect(revealParagraph).toHaveBeenCalledWith(5));
    expect(await screen.findByText(t("banner.locateFailed", { message: "定位异常" }))).toBeTruthy();

    await act(async () => {
      (captured.documentMap!.onRefresh as () => void)();
    });
    await waitFor(() => expect(refresh).toHaveBeenCalledTimes(1));
    await waitFor(() => expect(readDocumentSnapshot).toHaveBeenCalledTimes(2));
  });

  it("OperationLog：展示日志条目，currentDocumentId 取当前会话，恢复后回调会重建并提示", async () => {
    const { tracker, refresh } = makeTracker();
    const read = makeReadResult([], "initial");
    const base = createAppController(
      makeAppDeps({
        createSessionTracker: vi.fn(async () => tracker),
        readDocumentSnapshot: vi.fn(async () => read),
      }),
    );
    const entry = {
      txId: "tx-1",
      planId: "plan-1",
      status: "Committed" as const,
      startedAt: "2026-01-01T00:00:00.000Z",
      operationCount: 1,
      undoAvailable: true,
    };
    const controller: AppController = {
      ...base,
      loadSettings(dispatch) {
        base.loadSettings(dispatch);
        dispatch({ type: "log/add", entry });
      },
    };

    render(<App host={BASE_HOST} controller={controller} />);

    await waitFor(() => expect(captured.operationLog).not.toBeNull());
    expect(captured.operationLog!.entries).toEqual([entry]);
    expect(captured.operationLog!.currentDocumentId).toBe(tracker.current.officeDocumentId);
    expect(captured.operationLog!.showTitle).toBe(false);
    await waitFor(() => expect(captured.operationLog!.undoAvailable).toBe(true));

    await act(async () => {
      (captured.operationLog!.onAfterRestore as () => void)();
    });
    await waitFor(() => expect(refresh).toHaveBeenCalledTimes(1));
    expect(await screen.findByText(t("banner.restored"))).toBeTruthy();
  });
});

describe("App 标签页与设置联动", () => {
  it("?tab=settings 初始落到设置页；ChatPanel 打开设置时带 openGateway，切换标签后复位", async () => {
    window.history.replaceState({}, "", "/?tab=settings");
    const deps = makeAppDeps();
    const user = userEvent.setup();

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);

    expect(await screen.findByTestId("settings-panel")).toBeTruthy();
    expect(captured.settings!.openGateway).toBe(false);

    await user.click(screen.getByRole("tab", { name: "对话" }));
    expect(await screen.findByTestId("chat-panel")).toBeTruthy();
    expect(screen.queryByTestId("settings-panel")).toBeNull();

    await user.click(screen.getByTestId("mock-open-settings"));
    expect(await screen.findByTestId("settings-panel")).toBeTruthy();
    expect(captured.settings!.openGateway).toBe(true);

    await user.click(screen.getByRole("tab", { name: "对话" }));
    await screen.findByTestId("chat-panel");
    await user.click(screen.getByRole("tab", { name: "设置" }));
    await screen.findByTestId("settings-panel");
    expect(captured.settings!.openGateway).toBe(false);
  });

  it("诊断标签按需加载；历史标签在空闲时可打开、忙碌时禁用", async () => {
    const user = userEvent.setup();
    const base = createAppController(makeAppDeps());
    const controller: AppController = {
      ...base,
      initHost(dispatch, host) {
        base.initHost(dispatch, host);
        dispatch({ type: "busy/set", busy: true });
      },
    };

    const { unmount } = render(<App host={BASE_HOST} controller={controller} />);
    const busyHistory = screen.getByRole("tab", { name: "历史" });
    expect((busyHistory as HTMLButtonElement).disabled || busyHistory.getAttribute("aria-disabled") === "true").toBe(true);
    await user.click(screen.getByRole("tab", { name: "诊断" }));
    expect(await screen.findByTestId("diagnostics-panel")).toBeTruthy();
    unmount();

    render(<App host={BASE_HOST} controller={createAppController(makeAppDeps())} />);
    const history = screen.getByRole("tab", { name: "历史" });
    expect((history as HTMLButtonElement).disabled).toBe(false);
    await user.click(history);
    expect(await screen.findByTestId("conversation-list")).toBeTruthy();
  });

  it("关闭横幅：只关闭提示横幅，快照警告仍然保留", async () => {
    const deps = makeAppDeps({
      loadSettingsWithStatus: vi.fn(() => ({ settings: { ...DEFAULT_SETTINGS }, status: "invalid" as const })),
      readDocumentSnapshot: vi.fn(async () => makeReadResult(["一条警告"], "warn")),
    });
    const user = userEvent.setup();

    render(<App host={BASE_HOST} controller={createAppController(deps)} />);
    expect(await screen.findByText(t("settings.loadInvalid"))).toBeTruthy();
    expect(await screen.findByText("一条警告")).toBeTruthy();

    // 关闭的是提示横幅（带 × 按钮），不是快照警告条。
    await user.click(screen.getByRole("button", { name: t("common.close") }));
    await waitFor(() => expect(screen.queryByText(t("settings.loadInvalid"))).toBeNull());
    expect(screen.getByText("一条警告")).toBeTruthy();
  });
});
