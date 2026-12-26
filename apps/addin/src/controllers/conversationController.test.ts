import { describe, expect, it, vi } from "vitest";
import { setLocale, t } from "../i18n/index.js";
import type { StoredMessage, StoredOperation, StoredSession } from "../state/sessionStore.js";
import type { AppAction } from "../state/store.js";
import {
  createConversationController,
  toChatEntries,
  toConversationListItems,
  toOperationLogEntries,
  type ConversationControllerDeps,
} from "./conversationController.js";

setLocale("zh-CN");

const SESSION: StoredSession = {
  id: "s-1",
  title: "改写摘要",
  createdAt: "2026-01-01T00:00:00.000Z",
  updatedAt: "2026-01-02T00:00:00.000Z",
  documentId: "should-not-leak-into-store",
  messageCount: 4,
};

function createDispatch() {
  const dispatch = vi.fn((_action: AppAction) => {});
  return { dispatch, actions: () => dispatch.mock.calls.map(([action]) => action) };
}

function makeDeps(overrides: Partial<ConversationControllerDeps> = {}): ConversationControllerDeps {
  return {
    listSessions: vi.fn(async () => []),
    loadMessages: vi.fn(async () => []),
    loadOperations: vi.fn(async () => []),
    renameSession: vi.fn(async () => undefined),
    deleteSession: vi.fn(async () => undefined),
    purgeAllSessions: vi.fn(async () => undefined),
    ...overrides,
  };
}

describe("历史会话控制器：存储结构 → store 动作映射", () => {
  it("列表只保留展示字段，不把 documentId 带进 store", () => {
    expect(toConversationListItems([SESSION])).toEqual([
      { id: "s-1", title: "改写摘要", updatedAt: "2026-01-02T00:00:00.000Z", messageCount: 4 },
    ]);
    expect(toConversationListItems([SESSION])[0]).not.toHaveProperty("documentId");
  });

  it("消息映射保留顺序、稳定 id 与错误信息", () => {
    const messages: StoredMessage[] = [
      { sessionId: "s-1", seq: 1, role: "user", content: "你好", createdAt: "2026-01-01T00:00:01.000Z" },
      {
        sessionId: "s-1",
        seq: 2,
        role: "assistant",
        content: "失败了",
        createdAt: "2026-01-01T00:00:02.000Z",
        errorCode: "Unauthorized",
        errorMessage: "令牌无效",
      },
      {
        sessionId: "s-1",
        seq: 3,
        role: "assistant",
        content: "只有错误码",
        createdAt: "2026-01-01T00:00:03.000Z",
        errorCode: "Timeout",
      },
    ];

    expect(toChatEntries("s-1", messages)).toEqual([
      { id: "s-1_1_0", role: "user", content: "你好", createdAt: "2026-01-01T00:00:01.000Z" },
      {
        id: "s-1_2_1",
        role: "assistant",
        content: "失败了",
        createdAt: "2026-01-01T00:00:02.000Z",
        error: { code: "Unauthorized", message: "令牌无效" },
      },
      {
        id: "s-1_3_2",
        role: "assistant",
        content: "只有错误码",
        createdAt: "2026-01-01T00:00:03.000Z",
        error: { code: "Timeout", message: "" },
      },
    ]);
  });

  it("操作记录映射逐字段还原可选信息与校验失败", () => {
    const operations: StoredOperation[] = [
      {
        sessionId: "s-1",
        txId: "tx-1",
        planId: "plan-1",
        status: "committed",
        startedAt: "2026-01-01T10:00:00.000Z",
        finishedAt: "2026-01-01T10:00:05.000Z",
        operationCount: 3,
        undoSteps: 7,
        snapshotId: "snap-1",
        snapshotDocumentId: "doc-1",
        documentId: "doc-1",
        documentVersion: "v9",
        warnings: ["注意 A"],
        partialWrite: true,
        writeUncertain: true,
        changedTargets: ["p_1", "p_2"],
        verificationPassed: false,
      },
    ];

    expect(toOperationLogEntries(operations)).toEqual([
      {
        txId: "tx-1",
        planId: "plan-1",
        status: "committed",
        startedAt: "2026-01-01T10:00:00.000Z",
        finishedAt: "2026-01-01T10:00:05.000Z",
        operationCount: 3,
        undoSteps: 7,
        undoAvailable: true,
        snapshotId: "snap-1",
        snapshotDocumentId: "doc-1",
        documentId: "doc-1",
        documentVersion: "v9",
        warnings: ["注意 A"],
        partialWrite: true,
        writeUncertain: true,
        changedTargets: ["p_1", "p_2"],
        verification: { passed: false, level: "content", checks: [], warnings: [], rollbackRecommended: false },
      },
    ]);
  });

  it("操作记录缺省字段不写入，operationCount=0 时 undoAvailable=false", () => {
    const operations: StoredOperation[] = [
      {
        sessionId: "s-1",
        txId: "tx-2",
        planId: "plan-2",
        status: "failed",
        startedAt: "2026-01-01T10:00:00.000Z",
        operationCount: 0,
        snapshotId: null,
        verificationPassed: true,
        changedTargets: [],
      },
    ];

    expect(toOperationLogEntries(operations)).toEqual([
      {
        txId: "tx-2",
        planId: "plan-2",
        status: "failed",
        startedAt: "2026-01-01T10:00:00.000Z",
        operationCount: 0,
        undoAvailable: false,
      },
    ]);
  });
});

describe("历史会话控制器：IndexedDB 编排与提示语义", () => {
  it("loadInitial 成功写入列表；失败静默保持空列表", async () => {
    const ok = createConversationController(makeDeps({ listSessions: vi.fn(async () => [SESSION]) }));
    const { dispatch, actions } = createDispatch();
    await ok.loadInitial(dispatch);
    expect(actions()).toEqual([
      { type: "conversation/list", list: [{ id: "s-1", title: "改写摘要", updatedAt: "2026-01-02T00:00:00.000Z", messageCount: 4 }] },
    ]);

    const failing = createConversationController(
      makeDeps({ listSessions: vi.fn(async () => { throw new Error("IndexedDB 不可用"); }) }),
    );
    const { dispatch: d2, actions: a2 } = createDispatch();
    await expect(failing.loadInitial(d2)).resolves.toBeUndefined();
    expect(a2()).toEqual([]);
  });

  it("refreshList 失败返回 loadFailed 提示，成功不返回提示（保持原提示）", async () => {
    const ok = createConversationController(makeDeps({ listSessions: vi.fn(async () => [SESSION]) }));
    const { dispatch } = createDispatch();
    await expect(ok.refreshList(dispatch)).resolves.toEqual({ ok: true });

    const failing = createConversationController(
      makeDeps({ listSessions: vi.fn(async () => { throw new Error("磁盘错误"); }) }),
    );
    const { dispatch: d2 } = createDispatch();
    await expect(failing.refreshList(d2)).resolves.toEqual({
      ok: false,
      notice: { kind: "error", text: t("history.loadFailed", { message: "磁盘错误" }) },
    });
  });

  it("open 成功：载入消息与操作记录、切换会话并清除提示", async () => {
    const loadMessages = vi.fn(async (_id: string): Promise<StoredMessage[]> => [
      { sessionId: "s-1", seq: 1, role: "user", content: "你好", createdAt: "2026-01-01T00:00:01.000Z" },
    ]);
    const loadOperations = vi.fn(async (_id: string): Promise<StoredOperation[]> => [
      { sessionId: "s-1", txId: "tx-1", planId: "p-1", status: "committed", startedAt: "2026-01-01T00:00:00.000Z", operationCount: 1 },
    ]);
    const controller = createConversationController(makeDeps({ loadMessages, loadOperations }));
    const { dispatch, actions } = createDispatch();

    await expect(controller.open(dispatch, "s-1")).resolves.toEqual({ ok: true, notice: null });

    expect(loadMessages).toHaveBeenCalledWith("s-1");
    expect(loadOperations).toHaveBeenCalledWith("s-1");
    expect(actions().map((action) => action.type)).toEqual(["chat/load", "log/load", "conversation/set"]);
    expect(actions()[0]).toMatchObject({
      type: "chat/load",
      entries: [{ id: "s-1_1_0", role: "user", content: "你好", createdAt: "2026-01-01T00:00:01.000Z" }],
    });
    expect(actions()[1]).toMatchObject({
      type: "log/load",
      entries: [{ txId: "tx-1", planId: "p-1", status: "committed", operationCount: 1, undoAvailable: true }],
    });
    expect(actions()[2]).toEqual({ type: "conversation/set", conversationId: "s-1" });
  });

  it("open：操作记录读取失败不阻断会话打开；消息读取失败返回 openFailed 且不派发", async () => {
    const partial = createConversationController(
      makeDeps({
        loadMessages: vi.fn(async () => [
          { sessionId: "s-1", seq: 1, role: "user" as const, content: "你好", createdAt: "2026-01-01T00:00:01.000Z" },
        ]),
        loadOperations: vi.fn(async () => {
          throw new Error("operations 表坏了");
        }),
      }),
    );
    const { dispatch, actions } = createDispatch();
    await expect(partial.open(dispatch, "s-1")).resolves.toEqual({ ok: true, notice: null });
    expect(actions().map((action) => action.type)).toEqual(["chat/load", "conversation/set"]);

    const failing = createConversationController(
      makeDeps({
        loadMessages: vi.fn(async () => {
          throw new Error("读取失败");
        }),
      }),
    );
    const { dispatch: d2, actions: a2 } = createDispatch();
    await expect(failing.open(d2, "s-1")).resolves.toEqual({
      ok: false,
      notice: { kind: "error", text: t("history.openFailed", { message: "读取失败" }) },
    });
    expect(a2()).toEqual([]);
  });

  it("rename 成功：调用存储并刷新列表；刷新失败时仍视为重命名成功，只是提示 loadFailed", async () => {
    const deps = makeDeps({ listSessions: vi.fn(async () => [{ ...SESSION, title: "新标题" }]) });
    const controller = createConversationController(deps);
    const { dispatch, actions } = createDispatch();

    await expect(controller.rename(dispatch, "s-1", "新标题")).resolves.toEqual({ ok: true });
    expect(deps.renameSession).toHaveBeenCalledWith("s-1", "新标题");
    expect(actions()).toHaveLength(1);
    expect(actions()[0]).toMatchObject({ type: "conversation/list" });

    const refreshFails = createConversationController(
      makeDeps({
        renameSession: vi.fn(async () => undefined),
        listSessions: vi.fn(async () => {
          throw new Error("刷新失败");
        }),
      }),
    );
    const { dispatch: d2 } = createDispatch();
    await expect(refreshFails.rename(d2, "s-1", "新标题")).resolves.toEqual({
      ok: true,
      notice: { kind: "error", text: t("history.loadFailed", { message: "刷新失败" }) },
    });
  });

  it("rename 失败：返回 ok=false 与 renameFailed 提示，不刷新列表", async () => {
    const listSessions = vi.fn(async () => [SESSION]);
    const controller = createConversationController(
      makeDeps({
        listSessions,
        renameSession: vi.fn(async () => {
          throw new Error("写入被拒绝");
        }),
      }),
    );
    const { dispatch, actions } = createDispatch();

    await expect(controller.rename(dispatch, "s-1", "新标题")).resolves.toEqual({
      ok: false,
      notice: { kind: "error", text: t("history.renameFailed", { message: "写入被拒绝" }) },
    });
    expect(listSessions).not.toHaveBeenCalled();
    expect(actions()).toEqual([]);
  });

  it("remove 当前会话：删除后清空聊天区并解除绑定，再刷新列表", async () => {
    const deps = makeDeps({ listSessions: vi.fn(async () => []) });
    const controller = createConversationController(deps);
    const { dispatch, actions } = createDispatch();

    await expect(controller.remove(dispatch, "s-1", "s-1")).resolves.toEqual({ ok: true });

    expect(deps.deleteSession).toHaveBeenCalledWith("s-1");
    expect(actions().map((action) => action.type)).toEqual(["chat/reset", "conversation/set", "conversation/list"]);
    expect(actions()[1]).toEqual({ type: "conversation/set", conversationId: null });
    expect(actions()[2]).toEqual({ type: "conversation/list", list: [] });
  });

  it("remove 非当前会话：不动聊天区，只刷新列表", async () => {
    const deps = makeDeps({ listSessions: vi.fn(async () => [SESSION]) });
    const controller = createConversationController(deps);
    const { dispatch, actions } = createDispatch();

    await expect(controller.remove(dispatch, "s-1", "s-2")).resolves.toEqual({ ok: true });

    expect(actions().map((action) => action.type)).toEqual(["conversation/list"]);
  });

  it("remove 失败：返回 deleteFailed 提示，不派发任何状态", async () => {
    const controller = createConversationController(
      makeDeps({
        deleteSession: vi.fn(async () => {
          throw new Error("删除被拒绝");
        }),
      }),
    );
    const { dispatch, actions } = createDispatch();

    await expect(controller.remove(dispatch, "s-1", "s-1")).resolves.toEqual({
      ok: false,
      notice: { kind: "error", text: t("history.deleteFailed", { message: "删除被拒绝" }) },
    });
    expect(actions()).toEqual([]);
  });

  it("purge 成功：清空聊天区、解除绑定、清空列表并返回 success 提示", async () => {
    const deps = makeDeps();
    const controller = createConversationController(deps);
    const { dispatch, actions } = createDispatch();

    await expect(controller.purge(dispatch)).resolves.toEqual({
      ok: true,
      notice: { kind: "success", text: t("history.purged") },
    });
    expect(deps.purgeAllSessions).toHaveBeenCalledTimes(1);
    expect(actions()).toEqual([
      { type: "chat/reset" },
      { type: "conversation/set", conversationId: null },
      { type: "conversation/list", list: [] },
    ]);
  });

  it("purge 失败：返回 purgeFailed 提示，不派发任何状态", async () => {
    const controller = createConversationController(
      makeDeps({
        purgeAllSessions: vi.fn(async () => {
          throw new Error("擦除被拒绝");
        }),
      }),
    );
    const { dispatch, actions } = createDispatch();

    await expect(controller.purge(dispatch)).resolves.toEqual({
      ok: false,
      notice: { kind: "error", text: t("history.purgeFailed", { message: "擦除被拒绝" }) },
    });
    expect(actions()).toEqual([]);
  });

  it("startNew：只清空聊天区并解除当前会话，不删历史、不刷新列表", () => {
    const controller = createConversationController(makeDeps());
    const { dispatch, actions } = createDispatch();

    controller.startNew(dispatch);

    expect(actions()).toEqual([{ type: "chat/reset" }, { type: "conversation/set", conversationId: null }]);
  });
});
