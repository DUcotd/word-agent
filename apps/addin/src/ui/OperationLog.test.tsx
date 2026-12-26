// @vitest-environment jsdom
import React from "react";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { TransactionState } from "@word-agent/protocol";
import { DEFAULT_SETTINGS } from "../state/settings.js";
import type { OperationLogEntry } from "../state/store.js";
import { setLocale, t } from "../i18n/index.js";
import type { RestoreOutcome } from "../controllers/operationLogController.js";
import { OperationLog, type OperationLogProps } from "./OperationLog.js";

/*
 * DOM/行为测试：OperationLog + 真实 operationLogController。
 * 只替换外部适配器（Word 撤销栈 undoDocument/redoDocument、Gateway 恢复 restoreWithBackup、
 * 快照副本 restoreSnapshotAsCopy、settings 读取）；文档身份判定与 planRestore 用真实纯函数。
 */
const mocks = vi.hoisted(() => ({
  undoDocument: vi.fn(),
  redoDocument: vi.fn(),
  restoreWithBackup: vi.fn(),
  restoreSnapshotAsCopy: vi.fn(),
  loadSettings: vi.fn(),
  loadGatewayToken: vi.fn(),
}));

vi.mock("../office/undo.js", () => ({ undoDocument: mocks.undoDocument, redoDocument: mocks.redoDocument }));

vi.mock("../office/restoreWithBackup.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../office/restoreWithBackup.js")>();
  return { ...actual, restoreWithBackup: mocks.restoreWithBackup };
});

vi.mock("../office/snapshot.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../office/snapshot.js")>();
  return { ...actual, restoreSnapshotAsCopy: mocks.restoreSnapshotAsCopy };
});

vi.mock("../state/settings.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../state/settings.js")>();
  return { ...actual, loadSettings: mocks.loadSettings, loadGatewayToken: mocks.loadGatewayToken };
});

beforeAll(() => {
  // Fluent UI MessageBar 的 reflow 逻辑需要 ResizeObserver；jsdom 没有实现。
  if (typeof globalThis.ResizeObserver === "undefined") {
    class ResizeObserverStub {
      observe(): void {}
      unobserve(): void {}
      disconnect(): void {}
    }
    (globalThis as unknown as { ResizeObserver: typeof ResizeObserverStub }).ResizeObserver = ResizeObserverStub;
    (window as unknown as { ResizeObserver: typeof ResizeObserverStub }).ResizeObserver = ResizeObserverStub;
  }
});

const DOC_ID = "C:/thesis.docx";

function makeEntry(overrides: Partial<OperationLogEntry> = {}): OperationLogEntry {
  return {
    txId: "tx_abc123456789",
    planId: "plan-1",
    status: "Committed",
    startedAt: "2026-01-01T08:00:00.000Z",
    finishedAt: "2026-01-01T08:00:05.000Z",
    operationCount: 2,
    undoSteps: 3,
    undoAvailable: true,
    documentId: DOC_ID,
    documentVersion: "doc-fp-v1:v2",
    ...overrides,
  };
}

function renderLog(options: { entries?: OperationLogEntry[]; props?: Partial<OperationLogProps> } = {}) {
  const entries = options.entries ?? [makeEntry()];
  const view = render(
    <OperationLog entries={entries} undoAvailable={true} currentDocumentId={DOC_ID} {...options.props} />,
  );
  return { ...view, entries };
}

function button(name: string): HTMLButtonElement {
  return screen.getByRole("button", { name }) as HTMLButtonElement;
}

function buttons(name: string): HTMLButtonElement[] {
  return screen.queryAllByRole("button", { name }) as HTMLButtonElement[];
}

interface Deferred<T> {
  promise: Promise<T>;
  resolve: (value: T) => void;
  reject: (error: unknown) => void;
}

function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

const REPLACE_WITH_BACKUP: RestoreOutcome = {
  mode: "replace",
  warning: null,
  restoredChars: 99,
  backupId: "abcdef1234567890",
  backupError: null,
};

const COPY_RESTORE: RestoreOutcome = {
  mode: "copy",
  warning: "这份快照属于另一份文档。",
  restoredChars: 77,
  backupId: null,
  backupError: null,
  copiedDocumentId: "C:/restored.docx",
};

let confirmMock: ReturnType<typeof vi.fn>;

beforeEach(() => {
  setLocale("zh-CN");
  for (const mock of Object.values(mocks)) mock.mockReset();
  mocks.loadSettings.mockReturnValue({ ...DEFAULT_SETTINGS, gatewayUrl: "http://gateway.log.test" });
  mocks.loadGatewayToken.mockReturnValue("gw-token");
  mocks.undoDocument.mockResolvedValue({ ok: true, times: 3, requested: 3, truncated: false });
  mocks.redoDocument.mockResolvedValue({ ok: true, times: 3, requested: 3, truncated: false });
  confirmMock = vi.fn(() => true);
  vi.stubGlobal("confirm", confirmMock);
});

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  setLocale("zh-CN");
});

describe("OperationLog 渲染", () => {
  it("无记录时显示空态", () => {
    const { container } = renderLog({ entries: [] });
    expect(screen.getByText(t("log.empty"))).toBeTruthy();
    expect(buttons(t("log.undo"))).toHaveLength(0);
    // 标题文案「操作记录」恰好是空态「还没有操作记录」的子串，所以按整元素精确查询。
    expect(screen.queryByText(t("log.title"))).toBeNull();
    expect(container.textContent).toBe(t("log.empty"));
  });

  it("渲染事务号前缀、中文状态、步数、校验失败、部分写入/未知、改动位置与 warnings；有快照才显示恢复按钮", () => {
    const entry = makeEntry({
      status: "Reconciling" as TransactionState,
      undoSteps: 4,
      verification: { passed: false, level: "content", checks: [], warnings: [], rollbackRecommended: false },
      partialWrite: true,
      writeUncertain: true,
      changedTargets: ["p_1", "p_2", "p_3", "p_4", "p_5", "p_6", "p_7"],
      warnings: ["format_text: 字体缺失", "replace_text: 读回不一致"],
      snapshotId: "snap-1",
    });
    const { container } = renderLog({ entries: [entry] });
    expect(screen.getByText(t("log.title"))).toBeTruthy();
    expect(container.textContent).toContain("tx_abc1234");
    expect(screen.getByText(t("state.Reconciling"))).toBeTruthy();
    expect(container.textContent).toContain(t("log.steps", { n: 4 }));
    expect(container.textContent).toContain(t("log.verifyFailed"));
    expect(container.textContent).toContain(t("log.partialWrite"));
    expect(container.textContent).toContain(t("log.writeUncertain"));
    // 改动位置最多展示前 6 个锚点。
    expect(container.textContent).toContain(t("log.changedTargets", { ids: "p_1、p_2、p_3、p_4、p_5、p_6" }));
    expect(container.textContent).not.toContain("p_7");
    expect(container.textContent).toContain("⚠ format_text: 字体缺失");
    expect(container.textContent).toContain("⚠ replace_text: 读回不一致");
    expect(button(t("log.restore"))).toBeTruthy();

    cleanup();
    renderLog({ entries: [makeEntry({ snapshotId: undefined, undoSteps: undefined, operationCount: 2 })], props: { showTitle: false } });
    expect(screen.queryByText(t("log.title"))).toBeNull();
    expect(buttons(t("log.restore"))).toHaveLength(0);
    expect(screen.getByText(t("log.steps", { n: 2 }))).toBeTruthy();
  });

  it("undoAvailable=false：撤销/重做禁用并显示不支持提示；仍可恢复到执行前", () => {
    const { container } = renderLog({
      entries: [makeEntry({ snapshotId: "snap-1" })],
      props: { undoAvailable: false },
    });
    expect(button(t("log.undo")).disabled).toBe(true);
    expect(button(t("log.redo")).disabled).toBe(true);
    expect(container.textContent).toContain(t("log.undoUnavailable"));
    expect(button(t("log.restore")).disabled).toBe(false);
  });
});

describe("OperationLog 撤销/重做", () => {
  it("撤销成功：按 undoSteps 调用 undoDocument，显示已撤销并回调 onUndo/onAfterUndoRedo", async () => {
    const onUndo = vi.fn();
    const onRedo = vi.fn();
    const onAfterUndoRedo = vi.fn();
    const { container } = renderLog({ props: { onUndo, onRedo, onAfterUndoRedo } });
    const user = userEvent.setup();

    await user.click(button(t("log.undo")));
    await waitFor(() => expect(container.textContent).toContain(t("log.undoDone", { n: 3 })));
    expect(mocks.undoDocument).toHaveBeenCalledWith(3);
    expect(mocks.redoDocument).not.toHaveBeenCalled();
    expect(onUndo).toHaveBeenCalledWith("tx_abc123456789");
    expect(onRedo).not.toHaveBeenCalled();
    expect(onAfterUndoRedo).toHaveBeenCalledWith("undo");
  });

  it("旧记录没有 undoSteps 时按 operationCount 回退", async () => {
    const { container } = renderLog({ entries: [makeEntry({ undoSteps: undefined, operationCount: 2 })] });
    await userEvent.setup().click(button(t("log.undo")));
    await waitFor(() => expect(container.textContent).toContain(t("log.undoDone", { n: 3 })));
    expect(mocks.undoDocument).toHaveBeenCalledWith(2);
  });

  it("重做成功：调用 redoDocument，显示已重做并回调 onRedo/onAfterUndoRedo('redo')；文档身份按归一化路径比较", async () => {
    const onUndo = vi.fn();
    const onRedo = vi.fn();
    const onAfterUndoRedo = vi.fn();
    const { container } = renderLog({
      props: { currentDocumentId: "c:\\THESIS.docx", onUndo, onRedo, onAfterUndoRedo },
    });
    expect(button(t("log.undo")).disabled).toBe(false);
    expect(button(t("log.redo")).disabled).toBe(false);
    await userEvent.setup().click(button(t("log.redo")));
    await waitFor(() => expect(container.textContent).toContain(t("log.redoDone", { n: 3 })));
    expect(mocks.redoDocument).toHaveBeenCalledWith(3);
    expect(mocks.undoDocument).not.toHaveBeenCalled();
    expect(onRedo).toHaveBeenCalledWith("tx_abc123456789");
    expect(onUndo).not.toHaveBeenCalled();
    expect(onAfterUndoRedo).toHaveBeenCalledWith("redo");
  });

  it("truncated：只退了一部分时显示警告而不是完整撤销，仍触发回调", async () => {
    const onUndo = vi.fn();
    const onAfterUndoRedo = vi.fn();
    mocks.undoDocument.mockResolvedValue({ ok: true, times: 2, requested: 5, truncated: true });
    const { container } = renderLog({ entries: [makeEntry({ undoSteps: 5 })], props: { onUndo, onAfterUndoRedo } });
    await userEvent.setup().click(button(t("log.undo")));
    const expected = t("log.undoPartial", { done: 2, requested: 5 });
    await waitFor(() => expect(container.textContent).toContain(expected));
    // 部分完成的提示以「已撤销 2 步」开头，不能按子串判断；确认没有渲染成完整的成功文案。
    expect(screen.queryByText(t("log.undoDone", { n: 2 }))).toBeNull();
    expect(mocks.undoDocument).toHaveBeenCalledWith(5);
    expect(onUndo).toHaveBeenCalledWith("tx_abc123456789");
    expect(onAfterUndoRedo).toHaveBeenCalledWith("undo");
  });

  it("Word 返回 false：显示没有可撤销/可重做的内容，不触发回调", async () => {
    const onUndo = vi.fn();
    const onRedo = vi.fn();
    const onAfterUndoRedo = vi.fn();
    mocks.undoDocument.mockResolvedValue({ ok: false, times: 0, requested: 3, truncated: true });
    mocks.redoDocument.mockResolvedValue({ ok: false, times: 0, requested: 3, truncated: true });
    const first = renderLog({ props: { onUndo, onRedo, onAfterUndoRedo } });
    const user = userEvent.setup();
    await user.click(button(t("log.undo")));
    await waitFor(() => expect(first.container.textContent).toContain(t("log.undoNothing")));
    expect(onUndo).not.toHaveBeenCalled();
    first.unmount();

    const second = renderLog({ props: { onUndo, onRedo, onAfterUndoRedo } });
    await user.click(button(t("log.redo")));
    await waitFor(() => expect(second.container.textContent).toContain(t("log.redoNothing")));
    expect(onRedo).not.toHaveBeenCalled();
    expect(onAfterUndoRedo).not.toHaveBeenCalled();
  });

  it("撤销/重做抛错：显示失败原因，不触发回调，结束后恢复按钮", async () => {
    const onUndo = vi.fn();
    const onAfterUndoRedo = vi.fn();
    mocks.undoDocument.mockRejectedValue(new Error("Word 忙"));
    const { container } = renderLog({ props: { onUndo, onAfterUndoRedo } });
    await userEvent.setup().click(button(t("log.undo")));
    await waitFor(() => expect(container.textContent).toContain(t("log.undoFailed", { message: "Word 忙" })));
    expect(onUndo).not.toHaveBeenCalled();
    expect(onAfterUndoRedo).not.toHaveBeenCalled();
    expect(button(t("log.undo")).disabled).toBe(false);
    expect(button(t("log.redo")).disabled).toBe(false);

    cleanup();
    mocks.redoDocument.mockRejectedValue(new Error("栈损坏"));
    const second = renderLog({ props: { onAfterUndoRedo } });
    await userEvent.setup().click(button(t("log.redo")));
    await waitFor(() => expect(second.container.textContent).toContain(t("log.redoFailed", { message: "栈损坏" })));
    expect(onAfterUndoRedo).not.toHaveBeenCalled();
  });

  it("busy 期间所有条目的撤销/重做/恢复按钮禁用，完成后恢复", async () => {
    const pending = deferred<{ ok: boolean; times: number; requested: number; truncated: boolean }>();
    mocks.undoDocument.mockReturnValue(pending.promise);
    const entries = [
      makeEntry({ txId: "tx_first000001", snapshotId: "snap-1" }),
      makeEntry({ txId: "tx_second00002", snapshotId: "snap-2" }),
    ];
    const { container } = renderLog({ entries });
    const user = userEvent.setup();

    await user.click(buttons(t("log.undo"))[0]!);
    await waitFor(() => expect(mocks.undoDocument).toHaveBeenCalledTimes(1));
    expect(buttons(t("log.undo")).every((item) => item.disabled)).toBe(true);
    expect(buttons(t("log.redo")).every((item) => item.disabled)).toBe(true);
    expect(buttons(t("log.restore")).every((item) => item.disabled)).toBe(true);

    await act(async () => {
      pending.resolve({ ok: true, times: 3, requested: 3, truncated: false });
    });
    await waitFor(() => expect(container.textContent).toContain(t("log.undoDone", { n: 3 })));
    expect(buttons(t("log.undo")).every((item) => !item.disabled)).toBe(true);
    expect(buttons(t("log.redo")).every((item) => !item.disabled)).toBe(true);
    expect(buttons(t("log.restore")).every((item) => !item.disabled)).toBe(true);
  });
});

describe("OperationLog 文档身份与可撤销条件守卫", () => {
  function undoRedoDisabled(entry: OperationLogEntry, currentDocumentId: string | null, undoAvailable = true): boolean {
    const view = renderLog({ entries: [entry], props: { currentDocumentId, undoAvailable } });
    const disabled = button(t("log.undo")).disabled && button(t("log.redo")).disabled;
    view.unmount();
    return disabled;
  }

  it("文档不同或身份不明（任一侧缺失）时禁用撤销/重做（fail-closed）", () => {
    // 属于另一份文档：在 B 里撤 A 的步数会退掉用户自己的编辑。
    expect(undoRedoDisabled(makeEntry({ documentId: "C:/other.docx" }), DOC_ID)).toBe(true);
    // 记录没有文档标识 / 当前没有文档标识 / 两边都没有：都无法确认。
    expect(undoRedoDisabled(makeEntry({ documentId: null }), DOC_ID)).toBe(true);
    expect(undoRedoDisabled(makeEntry({ documentId: DOC_ID }), null)).toBe(true);
    expect(undoRedoDisabled(makeEntry({ documentId: null }), null)).toBe(true);
    // 同一份文档（仅大小写与斜杠方向不同）允许撤销/重做。
    expect(undoRedoDisabled(makeEntry({ documentId: DOC_ID }), "c:\\THESIS.docx")).toBe(false);
    expect(undoRedoDisabled(makeEntry({ documentId: "c:/Thesis.DOCX" }), DOC_ID)).toBe(false);
  });

  it("文档不匹配时恢复按钮仍可用（恢复会走副本路径，不碰当前文档）", () => {
    renderLog({ entries: [makeEntry({ documentId: "C:/other.docx", snapshotId: "snap-1" })], props: { currentDocumentId: DOC_ID } });
    expect(button(t("log.undo")).disabled).toBe(true);
    expect(button(t("log.redo")).disabled).toBe(true);
    expect(button(t("log.restore")).disabled).toBe(false);
  });

  it("记录自身不可撤销（undoAvailable=false 或 undoSteps=0）或能力不可用时禁用", () => {
    expect(undoRedoDisabled(makeEntry({ undoAvailable: false }), DOC_ID)).toBe(true);
    expect(undoRedoDisabled(makeEntry({ undoSteps: 0 }), DOC_ID)).toBe(true);
    expect(undoRedoDisabled(makeEntry(), DOC_ID, false)).toBe(true);
    expect(undoRedoDisabled(makeEntry(), DOC_ID, true)).toBe(false);
  });
});

describe("OperationLog 从快照恢复", () => {
  it("同一文档：确认整体替换后按 gateway 设置调用 restoreWithBackup，带备份成功提示并触发 onAfterRestore", async () => {
    const onAfterRestore = vi.fn();
    mocks.restoreWithBackup.mockResolvedValue(REPLACE_WITH_BACKUP);
    const { container } = renderLog({
      entries: [makeEntry({ snapshotId: "snap-1", snapshotDocumentId: DOC_ID })],
      props: { onAfterRestore },
    });

    await userEvent.setup().click(button(t("log.restore")));
    const expected = t("log.restoreDoneWithBackup", { chars: 99, backupId: "abcdef12" });
    await waitFor(() => expect(container.textContent).toContain(expected));
    expect(confirmMock).toHaveBeenCalledTimes(1);
    expect(confirmMock).toHaveBeenCalledWith(t("log.restoreConfirm"));
    expect(mocks.loadSettings).toHaveBeenCalled();
    expect(mocks.loadGatewayToken).toHaveBeenCalled();
    expect(mocks.restoreWithBackup).toHaveBeenCalledWith(
      {
        gateway: { baseUrl: "http://gateway.log.test", token: "gw-token" },
        snapshotId: "snap-1",
        snapshotDocumentId: DOC_ID,
        currentDocumentId: DOC_ID,
      },
      { restoreAsCopy: mocks.restoreSnapshotAsCopy },
    );
    expect(onAfterRestore).toHaveBeenCalledTimes(1);
  });

  it("同一文档但无法备份：如实提示本次恢复无法撤销，仍按 replace 回调重建索引", async () => {
    const onAfterRestore = vi.fn();
    mocks.restoreWithBackup
      .mockResolvedValueOnce({ ...REPLACE_WITH_BACKUP, backupId: null, backupError: "Gateway 未启动" })
      .mockResolvedValueOnce({ ...REPLACE_WITH_BACKUP, backupId: null, backupError: null });
    const first = renderLog({
      entries: [makeEntry({ snapshotId: "snap-1", snapshotDocumentId: DOC_ID })],
      props: { onAfterRestore },
    });
    const user = userEvent.setup();
    await user.click(button(t("log.restore")));
    await waitFor(() => expect(first.container.textContent).toContain(t("log.restoreDoneNoBackup", { chars: 99, reason: "Gateway 未启动" })));
    expect(onAfterRestore).toHaveBeenCalledTimes(1);
    first.unmount();

    mocks.restoreWithBackup.mockResolvedValueOnce({ ...REPLACE_WITH_BACKUP, backupId: null, backupError: null });
    const second = renderLog({
      entries: [makeEntry({ snapshotId: "snap-1", snapshotDocumentId: DOC_ID })],
      props: { onAfterRestore },
    });
    await user.click(button(t("log.restore")));
    await waitFor(() => expect(second.container.textContent).toContain(t("log.restoreDoneNoBackup", { chars: 99, reason: "未启用" })));
    expect(onAfterRestore).toHaveBeenCalledTimes(2);
  });

  it("跨文档快照：确认文案说明恢复为独立副本；调用 restoreWithBackup(copy) 且不触发 onAfterRestore", async () => {
    const onAfterRestore = vi.fn();
    mocks.restoreWithBackup.mockResolvedValue(COPY_RESTORE);
    const entry = makeEntry({ documentId: "C:/b.docx", snapshotId: "snap-1", snapshotDocumentId: "C:/a.docx" });
    const { container } = renderLog({ entries: [entry], props: { currentDocumentId: "C:/b.docx", onAfterRestore } });
    const planWarning = "这份快照属于另一份文档。为避免覆盖当前文档，将恢复为一份独立副本。";

    await userEvent.setup().click(button(t("log.restore")));
    await waitFor(() => expect(container.textContent).toContain(t("log.restoreCopied", { chars: 77 })));
    expect(confirmMock).toHaveBeenCalledWith(t("log.restoreCopyConfirm", { reason: planWarning }));
    expect(mocks.restoreWithBackup).toHaveBeenCalledWith(
      {
        gateway: { baseUrl: "http://gateway.log.test", token: "gw-token" },
        snapshotId: "snap-1",
        snapshotDocumentId: "C:/a.docx",
        currentDocumentId: "C:/b.docx",
      },
      { restoreAsCopy: mocks.restoreSnapshotAsCopy },
    );
    // 副本恢复没有改动当前正文：不重建索引。
    expect(onAfterRestore).not.toHaveBeenCalled();
  });

  it("用户取消恢复确认：不调用 restoreWithBackup、不显示提示、不回调", async () => {
    const onAfterRestore = vi.fn();
    confirmMock.mockReturnValue(false);
    const { container } = renderLog({
      entries: [makeEntry({ snapshotId: "snap-1", snapshotDocumentId: DOC_ID })],
      props: { onAfterRestore },
    });
    await userEvent.setup().click(button(t("log.restore")));
    await waitFor(() => expect(confirmMock).toHaveBeenCalledTimes(1));
    expect(mocks.restoreWithBackup).not.toHaveBeenCalled();
    expect(onAfterRestore).not.toHaveBeenCalled();
    expect(container.textContent).not.toContain(t("log.restoreDoneWithBackup", { chars: 99, backupId: "abcdef12" }));
    expect(button(t("log.restore")).disabled).toBe(false);
  });

  it("恢复失败：显示失败原因、不回调重建索引并释放 busy", async () => {
    const onAfterRestore = vi.fn();
    mocks.restoreWithBackup.mockRejectedValue(new Error("Word 无响应"));
    const { container } = renderLog({
      entries: [makeEntry({ snapshotId: "snap-1", snapshotDocumentId: DOC_ID })],
      props: { onAfterRestore },
    });
    await userEvent.setup().click(button(t("log.restore")));
    await waitFor(() => expect(container.textContent).toContain(t("log.restoreFailed", { message: "Word 无响应" })));
    expect(onAfterRestore).not.toHaveBeenCalled();
    expect(button(t("log.restore")).disabled).toBe(false);
  });

  it("恢复进行中 busy：恢复按钮与撤销/重做按钮禁用", async () => {
    const pending = deferred<RestoreOutcome>();
    mocks.restoreWithBackup.mockReturnValue(pending.promise);
    renderLog({ entries: [makeEntry({ snapshotId: "snap-1", snapshotDocumentId: DOC_ID })] });
    const user = userEvent.setup();
    await user.click(button(t("log.restore")));
    await waitFor(() => expect(mocks.restoreWithBackup).toHaveBeenCalledTimes(1));
    expect(button(t("log.restore")).disabled).toBe(true);
    expect(button(t("log.undo")).disabled).toBe(true);
    expect(button(t("log.redo")).disabled).toBe(true);
    await act(async () => {
      pending.resolve(REPLACE_WITH_BACKUP);
    });
    await waitFor(() => expect(button(t("log.restore")).disabled).toBe(false));
  });
});
