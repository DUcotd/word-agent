// @vitest-environment jsdom
import React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { t, setLocale } from "../i18n/index.js";
import type { StoredMessage, StoredOperation, StoredSession } from "../state/sessionStore.js";
import { AppStoreProvider, INITIAL_STATE, useAppStore, type AppState } from "../state/store.js";
import {
  createConversationController,
  type ConversationControllerDeps,
} from "../controllers/conversationController.js";
import { ConversationList } from "./ConversationList.js";

/**
 * 历史会话面板的 DOM 行为测试。
 *
 * 使用真实 ConversationList + 真实 conversationController + 真实 store，
 * 只替换 IndexedDB 端口（listSessions/loadMessages/loadOperations/renameSession/
 * deleteSession/purgeAllSessions）。因此“点击 → 控制器 → store → 界面”整条链路
 * 都被覆盖，同时不需要 fake-indexeddb。
 */

/** jsdom 没有 ResizeObserver，Fluent MessageBar 挂载时需要它。 */
class ResizeObserverStub {
  observe(): void {}
  unobserve(): void {}
  disconnect(): void {}
}
if (typeof globalThis.ResizeObserver === "undefined") {
  (globalThis as unknown as { ResizeObserver: typeof ResizeObserverStub }).ResizeObserver = ResizeObserverStub;
}

const SESSIONS: StoredSession[] = [
  {
    id: "s-1",
    title: "第一份会话",
    createdAt: "2026-01-01T00:00:00.000Z",
    updatedAt: "2026-01-02T00:00:00.000Z",
    documentId: "doc-a",
    messageCount: 3,
  },
  {
    id: "s-2",
    title: "第二份会话",
    createdAt: "2026-01-01T00:00:00.000Z",
    updatedAt: "2026-01-01T00:00:00.000Z",
    documentId: null,
    messageCount: 1,
  },
];

const OLD_CHAT = {
  id: "old-1",
  role: "assistant" as const,
  content: "旧内容",
  createdAt: "2026-01-01T00:00:00.000Z",
};

function makeDeps(overrides: Partial<ConversationControllerDeps> = {}): ConversationControllerDeps {
  return {
    listSessions: vi.fn(async () => SESSIONS.map((session) => ({ ...session }))),
    loadMessages: vi.fn(async () => [] as StoredMessage[]),
    loadOperations: vi.fn(async () => [] as StoredOperation[]),
    renameSession: vi.fn(async () => undefined),
    deleteSession: vi.fn(async () => undefined),
    purgeAllSessions: vi.fn(async () => undefined),
    ...overrides,
  };
}

function stateWith(overrides: Partial<AppState>): AppState {
  return { ...INITIAL_STATE, ...overrides };
}

/** 探针：把 store 里的聊天区、当前会话、操作记录渲染成可断言的文本。 */
function StateProbe(): React.ReactElement {
  const { state } = useAppStore();
  return (
    <div>
      <div data-testid="probe-chat">{JSON.stringify(state.chat.map((entry) => ({ id: entry.id, role: entry.role, content: entry.content })))}</div>
      <div data-testid="probe-conversation-id">{state.conversationId ?? "null"}</div>
      <div data-testid="probe-log">{JSON.stringify(state.operationLog.map((entry) => ({ txId: entry.txId, status: entry.status, undoAvailable: entry.undoAvailable })))}</div>
    </div>
  );
}

function renderList(deps: ConversationControllerDeps, initialState?: AppState) {
  const controller = createConversationController(deps);
  return render(
    <AppStoreProvider initialState={initialState}>
      <ConversationList controller={controller} />
      <StateProbe />
    </AppStoreProvider>,
  );
}

function probe() {
  return {
    chat: JSON.parse(screen.getByTestId("probe-chat").textContent ?? "[]") as Array<{ id: string; role: string; content: string }>,
    conversationId: screen.getByTestId("probe-conversation-id").textContent,
    log: JSON.parse(screen.getByTestId("probe-log").textContent ?? "[]") as Array<{ txId: string; status: string; undoAvailable: boolean }>,
  };
}

beforeEach(() => {
  cleanup();
  setLocale("zh-CN");
});

afterEach(() => {
  cleanup();
});

describe("ConversationList 加载与空状态", () => {
  it("进入面板自动加载历史列表，展示标题、条数与更新时间", async () => {
    const deps = makeDeps();
    renderList(deps);

    expect(await screen.findByText("第一份会话")).toBeTruthy();
    expect(screen.getByText("第二份会话")).toBeTruthy();
    expect(deps.listSessions).toHaveBeenCalledTimes(1);
    const meta = `${t("history.meta", { n: 3 })} · ${new Date("2026-01-02T00:00:00.000Z").toLocaleString()}`;
    expect(screen.getByText(meta)).toBeTruthy();
    expect(screen.queryByText(t("history.empty"))).toBeNull();
  });

  it("没有历史会话时显示空状态，清除按钮禁用", async () => {
    const deps = makeDeps({ listSessions: vi.fn(async () => []) });
    renderList(deps);

    expect(await screen.findByText(t("history.empty"))).toBeTruthy();
    const purge = screen.getByRole("button", { name: t("history.purge") }) as HTMLButtonElement;
    expect(purge.disabled).toBe(true);
  });

  it("自动加载失败时保持空列表且不显示错误提示", async () => {
    const deps = makeDeps({
      listSessions: vi.fn(async () => {
        throw new Error("IndexedDB 不可用");
      }),
    });
    renderList(deps);

    expect(await screen.findByText(t("history.empty"))).toBeTruthy();
    expect(screen.queryByText(t("history.loadFailed", { message: "IndexedDB 不可用" }))).toBeNull();
  });

  it("手动刷新失败显示 loadFailed 并保留原列表；成功后更新列表", async () => {
    let fail = false;
    let rows = SESSIONS.map((session) => ({ ...session }));
    const listSessions = vi.fn(async () => {
      if (fail) throw new Error("读取被拒绝");
      return rows.map((session) => ({ ...session }));
    });
    const deps = makeDeps({ listSessions });
    const user = userEvent.setup();
    renderList(deps);
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    fail = true;
    await user.click(screen.getByRole("button", { name: t("history.refresh") }));
    expect(await screen.findByText(t("history.loadFailed", { message: "读取被拒绝" }))).toBeTruthy();
    expect(screen.getByText("第一份会话")).toBeTruthy();

    fail = false;
    rows = [{ ...SESSIONS[0]!, title: "刷新后的标题" }];
    await user.click(screen.getByRole("button", { name: t("history.refresh") }));
    expect(await screen.findByText("刷新后的标题")).toBeTruthy();
    expect(screen.queryByText("第一份会话")).toBeNull();
  });
});

describe("ConversationList 打开与新会话", () => {
  it("打开历史会话：载入消息与操作记录并切换当前会话；新会话清空聊天区", async () => {
    const loadMessages = vi.fn(async (id: string): Promise<StoredMessage[]> =>
      id === "s-1"
        ? [
            { sessionId: "s-1", seq: 1, role: "user", content: "你好", createdAt: "2026-01-01T00:00:01.000Z" },
            { sessionId: "s-1", seq: 2, role: "assistant", content: "回答", createdAt: "2026-01-01T00:00:02.000Z" },
          ]
        : [],
    );
    const loadOperations = vi.fn(async (): Promise<StoredOperation[]> => [
      {
        sessionId: "s-1",
        txId: "tx-1",
        planId: "plan-1",
        status: "committed",
        startedAt: "2026-01-01T00:00:00.000Z",
        operationCount: 2,
      },
    ]);
    const deps = makeDeps({ loadMessages, loadOperations });
    const user = userEvent.setup();
    renderList(deps, stateWith({ conversationId: "old", chat: [OLD_CHAT] }));
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    await user.click(screen.getAllByRole("button", { name: t("history.open") })[0]!);

    await waitFor(() => expect(probe().conversationId).toBe("s-1"));
    expect(loadMessages).toHaveBeenCalledWith("s-1");
    expect(loadOperations).toHaveBeenCalledWith("s-1");
    expect(probe().chat).toEqual([
      { id: "s-1_1_0", role: "user", content: "你好" },
      { id: "s-1_2_1", role: "assistant", content: "回答" },
    ]);
    expect(probe().log).toEqual([{ txId: "tx-1", status: "committed", undoAvailable: true }]);

    // 新会话：清空聊天区并解除当前会话，不删除历史、不刷新列表。
    await user.click(screen.getByRole("button", { name: t("history.new") }));
    await waitFor(() => expect(probe().conversationId).toBe("null"));
    expect(probe().chat).toEqual([]);
    expect(screen.getByText("第一份会话")).toBeTruthy();
    expect(deps.loadMessages).toHaveBeenCalledTimes(1);
  });

  it("操作记录读取失败不阻断会话打开", async () => {
    const deps = makeDeps({
      loadMessages: vi.fn(async (): Promise<StoredMessage[]> => [
        { sessionId: "s-1", seq: 1, role: "user", content: "只有聊天", createdAt: "2026-01-01T00:00:01.000Z" },
      ]),
      loadOperations: vi.fn(async () => {
        throw new Error("operations 表损坏");
      }),
    });
    const user = userEvent.setup();
    renderList(deps);
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    await user.click(screen.getAllByRole("button", { name: t("history.open") })[0]!);

    await waitFor(() => expect(probe().conversationId).toBe("s-1"));
    expect(probe().chat.map((entry) => entry.content)).toEqual(["只有聊天"]);
    expect(screen.queryByText(t("history.openFailed", { message: "operations 表损坏" }))).toBeNull();
  });

  it("打开失败：显示 openFailed 提示，保留当前会话与聊天内容", async () => {
    const deps = makeDeps({
      loadMessages: vi.fn(async () => {
        throw new Error("记录损坏");
      }),
    });
    const user = userEvent.setup();
    renderList(deps, stateWith({ conversationId: "keep", chat: [{ ...OLD_CHAT, content: "保留内容" }] }));
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    await user.click(screen.getAllByRole("button", { name: t("history.open") })[0]!);

    expect(await screen.findByText(t("history.openFailed", { message: "记录损坏" }))).toBeTruthy();
    expect(probe().conversationId).toBe("keep");
    expect(probe().chat.map((entry) => entry.content)).toEqual(["保留内容"]);
  });
});

describe("ConversationList 删除、重命名与清除全部", () => {
  it("删除会话：删非当前会话只刷新列表；删当前会话清空聊天区并解除绑定", async () => {
    let rows = SESSIONS.map((session) => ({ ...session }));
    const listSessions = vi.fn(async () => rows.map((session) => ({ ...session })));
    const deleteSession = vi.fn(async (id: string) => {
      rows = rows.filter((session) => session.id !== id);
    });
    const deps = makeDeps({ listSessions, deleteSession });
    const user = userEvent.setup();
    renderList(deps, stateWith({ conversationId: "s-2", chat: [{ ...OLD_CHAT, content: "当前内容" }] }));
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    // 删除非当前会话 s-1（列表第一项）：聊天区与当前会话保持不变。
    await user.click(screen.getAllByRole("button", { name: t("history.delete") })[0]!);
    await waitFor(() => expect(deleteSession).toHaveBeenCalledWith("s-1"));
    await waitFor(() => expect(screen.queryByText("第一份会话")).toBeNull());
    expect(probe().conversationId).toBe("s-2");
    expect(probe().chat.map((entry) => entry.content)).toEqual(["当前内容"]);

    // 删除当前会话 s-2：清空聊天区、解除绑定、列表变空。
    await user.click(screen.getByRole("button", { name: t("history.delete") }));
    await waitFor(() => expect(probe().conversationId).toBe("null"));
    expect(probe().chat).toEqual([]);
    expect(await screen.findByText(t("history.empty"))).toBeTruthy();
    expect(deleteSession).toHaveBeenLastCalledWith("s-2");
    expect(listSessions).toHaveBeenCalledTimes(3);
  });

  it("删除失败：显示 deleteFailed 提示，列表与聊天区保持原样", async () => {
    const deleteSession = vi.fn(async () => {
      throw new Error("删除被拒绝");
    });
    const deps = makeDeps({ deleteSession });
    const user = userEvent.setup();
    renderList(deps, stateWith({ conversationId: "s-2", chat: [OLD_CHAT] }));
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    await user.click(screen.getAllByRole("button", { name: t("history.delete") })[0]!);

    expect(await screen.findByText(t("history.deleteFailed", { message: "删除被拒绝" }))).toBeTruthy();
    expect(screen.getByText("第一份会话")).toBeTruthy();
    expect(probe().conversationId).toBe("s-2");
    expect(probe().chat).toHaveLength(1);
  });

  it("重命名：回车提交并刷新列表；失败时提示并保留输入内容；Escape 取消", async () => {
    let rows = SESSIONS.map((session) => ({ ...session }));
    const renameSession = vi.fn(async (id: string, title: string) => {
      if (title === "坏标题") throw new Error("写入被拒绝");
      rows = rows.map((session) => (session.id === id ? { ...session, title } : session));
    });
    const deps = makeDeps({
      listSessions: vi.fn(async () => rows.map((session) => ({ ...session }))),
      renameSession,
    });
    const user = userEvent.setup();
    renderList(deps);
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    await user.click(screen.getAllByRole("button", { name: t("history.rename") })[0]!);
    const input = await screen.findByRole("textbox");
    expect((input as HTMLInputElement).value).toBe("第一份会话");

    // 失败：提示 renameFailed，输入框仍在且保留草稿，列表标题不变。
    await user.clear(input);
    await user.type(input, "坏标题");
    await user.keyboard("{Enter}");
    expect(await screen.findByText(t("history.renameFailed", { message: "写入被拒绝" }))).toBeTruthy();
    // 改名中标题位置就是输入框本身（草稿保留，不会被刷新覆盖）。
    expect((screen.getByRole("textbox") as HTMLInputElement).value).toBe("坏标题");
    expect(renameSession).toHaveBeenLastCalledWith("s-1", "坏标题");

    // 成功：关闭输入框、更新列表。
    await user.clear(screen.getByRole("textbox"));
    await user.type(screen.getByRole("textbox"), "新标题");
    await user.keyboard("{Enter}");
    await waitFor(() => expect(screen.queryByRole("textbox")).toBeNull());
    expect(renameSession).toHaveBeenLastCalledWith("s-1", "新标题");
    expect(await screen.findByText("新标题")).toBeTruthy();
    expect(screen.queryByText("第一份会话")).toBeNull();

    // Escape 取消：不改标题、不调用存储。
    await user.click(screen.getAllByRole("button", { name: t("history.rename") })[0]!);
    const again = await screen.findByRole("textbox");
    await user.clear(again);
    await user.type(again, "不会保存");
    await user.keyboard("{Escape}");
    await waitFor(() => expect(screen.queryByRole("textbox")).toBeNull());
    expect(renameSession).toHaveBeenCalledTimes(2);
    expect(screen.getByText("新标题")).toBeTruthy();
  });

  it("清除全部：取消不删除；确认后清空列表与聊天区并提示成功", async () => {
    const purgeAllSessions = vi.fn(async () => undefined);
    const deps = makeDeps({ purgeAllSessions });
    const user = userEvent.setup();
    renderList(deps, stateWith({ conversationId: "s-1", chat: [OLD_CHAT] }));
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    await user.click(screen.getByRole("button", { name: t("history.purge") }));
    expect(await screen.findByText(t("history.purgeTitle"))).toBeTruthy();
    await user.click(screen.getByRole("button", { name: t("common.cancel") }));
    await waitFor(() => expect(screen.queryByText(t("history.purgeTitle"))).toBeNull());
    expect(purgeAllSessions).not.toHaveBeenCalled();
    expect(probe().chat).toHaveLength(1);
    expect(screen.getByText("第一份会话")).toBeTruthy();

    await user.click(screen.getByRole("button", { name: t("history.purge") }));
    expect(await screen.findByText(t("history.purgeTitle"))).toBeTruthy();
    // 对话框里写明"不可撤销"与"不含文档内容"。
    expect(screen.getByText(t("history.purgeWarning"))).toBeTruthy();
    await user.click(screen.getByRole("button", { name: t("history.purgeConfirm") }));

    await waitFor(() => expect(purgeAllSessions).toHaveBeenCalledTimes(1));
    expect(await screen.findByText(t("history.purged"))).toBeTruthy();
    expect(await screen.findByText(t("history.empty"))).toBeTruthy();
    expect(probe().conversationId).toBe("null");
    expect(probe().chat).toEqual([]);
    await waitFor(() => expect(screen.queryByText(t("history.purgeTitle"))).toBeNull());
  });

  it("清除全部失败：显示 purgeFailed 提示，列表与聊天区保持原样", async () => {
    const purgeAllSessions = vi.fn(async () => {
      throw new Error("擦除被拒绝");
    });
    const deps = makeDeps({ purgeAllSessions });
    const user = userEvent.setup();
    renderList(deps, stateWith({ conversationId: "s-1", chat: [OLD_CHAT] }));
    expect(await screen.findByText("第一份会话")).toBeTruthy();

    await user.click(screen.getByRole("button", { name: t("history.purge") }));
    expect(await screen.findByText(t("history.purgeTitle"))).toBeTruthy();
    await user.click(screen.getByRole("button", { name: t("history.purgeConfirm") }));

    expect(await screen.findByText(t("history.purgeFailed", { message: "擦除被拒绝" }))).toBeTruthy();
    expect(probe().conversationId).toBe("s-1");
    expect(probe().chat).toHaveLength(1);
    expect(screen.getByText("第一份会话")).toBeTruthy();
    // 失败时确认框保持打开，让用户知道没有清掉并可以重试/取消。
    expect(screen.getByText(t("history.purgeTitle"))).toBeTruthy();
  });
});
