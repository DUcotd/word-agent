// @vitest-environment jsdom
import React from "react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { cleanup, render, screen, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { DocumentNode, DocumentSnapshot, EditPlan, NodeLookup, OfficeDocumentSession } from "@word-agent/protocol";
import { DEFAULT_SETTINGS, type Settings } from "../state/settings.js";
import { AppStoreProvider, INITIAL_STATE, useAppStore, type AppState } from "../state/store.js";
import type { DocumentTurn } from "../agent/documentChat.js";
import type { OfficeHostInfo } from "../office/host.js";
import { setLocale, t } from "../i18n/index.js";
import { markdownText, paragraphAnchors } from "../controllers/chatController.js";
import { ChatPanel, contextSummary, createIndexFromSnapshot, type ChatPanelProps } from "./ChatPanel.js";

/*
 * 这些 mock 只替换真正的外部适配器（网关、Agent、Office、IndexedDB、导航）；
 * ChatPanel 与 chatController 都是真代码，store 也是真 reducer。
 * 这样测到的是“用户做了什么 → 调用了哪个端口 → 界面显示了什么”。
 */
const mocks = vi.hoisted(() => {
  const localProvider = {
    id: "openai-compatible", label: "Local", model: "gpt-4o-mini",
    baseUrl: "http://127.0.0.1:11434/v1", enabled: true, isLocal: true, hasSecret: true,
  };
  const remoteProvider = {
    id: "openai-compatible", label: "Remote", model: "gpt-4o-mini",
    baseUrl: "https://api.example.com/v1", enabled: true, isLocal: false, hasSecret: true,
  };
  return {
    localProvider, remoteProvider,
    checkGatewayConnection: vi.fn(),
    createAgentDeps: vi.fn(),
    buildInitialMessages: vi.fn(),
    runToolLoop: vi.fn(),
    bindChatPlan: vi.fn(),
    prepareChatPlan: vi.fn(),
    validateChatPlan: vi.fn(),
    captureSelection: vi.fn(),
    identifySelection: vi.fn(),
    releaseSelection: vi.fn(),
    readDocumentFacts: vi.fn(),
    revealParagraph: vi.fn(),
    createSession: vi.fn(),
    appendMessage: vi.fn(),
    loadGatewayToken: vi.fn(),
    loadBridgeUrl: vi.fn(),
    loadBridgeToken: vi.fn(),
    loadPdfUrl: vi.fn(),
    loadPdfToken: vi.fn(),
  };
});

vi.mock("../gateway/connection.js", () => ({ checkGatewayConnection: mocks.checkGatewayConnection }));

vi.mock("../agent/agentClient.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../agent/agentClient.js")>();
  return { ...actual, createAgentDeps: mocks.createAgentDeps, buildInitialMessages: mocks.buildInitialMessages };
});

vi.mock("../agent/documentChat.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../agent/documentChat.js")>();
  return {
    ...actual,
    bindChatPlan: mocks.bindChatPlan,
    prepareChatPlan: mocks.prepareChatPlan,
    validateChatPlan: mocks.validateChatPlan,
  };
});

vi.mock("@word-agent/engine", async (importOriginal) => {
  const actual = await importOriginal<typeof import("@word-agent/engine")>();
  return { ...actual, runToolLoop: mocks.runToolLoop };
});

vi.mock("../office/selectionTarget.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../office/selectionTarget.js")>();
  return {
    ...actual,
    captureSelection: mocks.captureSelection,
    identifySelection: mocks.identifySelection,
    releaseSelection: mocks.releaseSelection,
  };
});

vi.mock("../office/host.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../office/host.js")>();
  return { ...actual, readDocumentFacts: mocks.readDocumentFacts };
});

vi.mock("../office/navigation.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../office/navigation.js")>();
  return { ...actual, revealParagraph: mocks.revealParagraph };
});

vi.mock("../state/sessionStore.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../state/sessionStore.js")>();
  return { ...actual, createSession: mocks.createSession, appendMessage: mocks.appendMessage };
});

vi.mock("../state/settings.js", async (importOriginal) => {
  const actual = await importOriginal<typeof import("../state/settings.js")>();
  return {
    ...actual,
    loadGatewayToken: mocks.loadGatewayToken,
    loadBridgeUrl: mocks.loadBridgeUrl,
    loadBridgeToken: mocks.loadBridgeToken,
    loadPdfUrl: mocks.loadPdfUrl,
    loadPdfToken: mocks.loadPdfToken,
  };
});

/* 计划卡是另一个展示组件；这里只验证 ChatPanel 把正确的计划/文档/选区交给它。 */
vi.mock("./EditPlanCard.js", async () => {
  const ReactModule = await import("react");
  return {
    EditPlanCard: (props: { plan: { planId: string }; previewDocument?: { session?: { officeDocumentId?: string } }; selection?: { anchorId?: string } | null }) =>
      ReactModule.createElement("div", {
        "data-testid": "edit-plan-card",
        "data-plan-id": props.plan.planId,
        "data-document-id": props.previewDocument?.session?.officeDocumentId ?? "",
        "data-selection": props.selection?.anchorId ?? "",
      }),
  };
});

const WORD_HOST: OfficeHostInfo = {
  host: "Word", platform: "PC", officeVersion: "16.0.19000.20000", wordBuild: "19000.20000",
  fullName: "C:/docs/thesis.docx", readOnly: false, diagnosticsAvailable: true,
  locale: "zh-CN", userAgent: "test", isWord: true,
};

function makeNode(anchorId: string, text: string, overrides: Partial<DocumentNode> = {}): DocumentNode {
  return {
    anchorId, type: "paragraph", parentId: null, text, textHash: "hash-" + anchorId,
    styleId: null, outlineLevel: null, pageIndex: 0, neighborBeforeHash: null, neighborAfterHash: null,
    formatSnapshot: {}, version: 1, ...overrides,
  };
}

function makeDocument(options: {
  nodes?: DocumentNode[]; readOnly?: boolean; live?: boolean; total?: number;
  fullName?: string | null; officeDocumentId?: string;
} = {}): DocumentTurn {
  const nodes = options.nodes ?? [
    makeNode("p_0", "第一段正文。"),
    makeNode("p_1", "第二章 研究方法", { type: "heading", outlineLevel: 1 }),
    makeNode("p_2", "第二段正文。"),
  ];
  const fullName = options.fullName === undefined ? "C:/docs/thesis.docx" : options.fullName;
  const documentId = options.officeDocumentId ?? "doc-thesis";
  const session: OfficeDocumentSession = {
    sessionId: "session-1", officeDocumentId: documentId, documentHash: "doc-hash",
    baseVersion: "v1", expectedCurrentVersion: "v1", observedVersion: "v1",
    fullName, readOnly: options.readOnly ?? false, lastValidatedAt: "2026-01-01T00:00:00.000Z",
  };
  const snapshot: DocumentSnapshot = {
    meta: { documentId, sessionId: session.sessionId, hash: "doc-hash", version: "v1", fullName },
    sections: [], nodes, styles: [], pages: [], references: [], builtAt: "2026-01-01T00:00:00.000Z",
  };
  const byId = new Map(nodes.map((node) => [node.anchorId, node]));
  const index = { getNode: (id: string) => byId.get(id), query: () => [...byId.values()] } as unknown as NodeLookup;
  return {
    session,
    tracker: { current: session } as unknown as DocumentTurn["tracker"],
    snapshot, index,
    coverage: {
      total: options.total ?? nodes.filter((node) => /^p_\d+$/.test(node.anchorId)).length,
      live: options.live ?? true,
    },
  };
}

function makePlan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "plan-1", documentId: "doc-thesis", baseVersion: "v1", expectedCurrentVersion: "v1",
    intent: "润色选区", constraints: [],
    operations: [{
      operationId: "op-1", tool: "replace_selection", arguments: { text: "润色后的文字" },
      description: "替换选区", expectedEffects: ["选区文本更新"], mutating: true,
    }],
    protectedRegions: [], protectedRegionsKnown: true, preconditions: [], postconditions: [],
    riskLevel: "low", authorization: null,
    budget: { maxToolCalls: 10, maxTokens: 1000, maxDurationMs: 1000, maxChangedNodes: 10 },
    status: "proposed", planHash: "plan-hash-1", createdAt: "2026-01-01T00:00:00.000Z",
    ...overrides,
  };
}

interface Deferred<T> {
  promise: Promise<T>;
  resolve: (value: T) => void;
  reject: (error: unknown) => void;
}

function deferred<T>(): Deferred<T> {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((res, rej) => { resolve = res; reject = rej; });
  return { promise, resolve, reject };
}

/** 可手动推进的异步事件流：用来验证“流式输出中”“工具调用中”“等待模型时 busy”等中间态。 */
function createEventStream<T>() {
  const queue: Array<{ value?: T; done?: boolean; error?: unknown }> = [];
  let wake: (() => void) | null = null;
  function enqueue(item: { value?: T; done?: boolean; error?: unknown }) {
    queue.push(item);
    wake?.();
    wake = null;
  }
  const iterator = {
    async next(): Promise<IteratorResult<T>> {
      for (;;) {
        const item = queue.shift();
        if (item) {
          if (item.error !== undefined) throw item.error;
          if (item.done) return { done: true, value: undefined as never };
          return { done: false, value: item.value as T };
        }
        await new Promise<void>((resolve) => { wake = resolve; });
      }
    },
    async return(): Promise<IteratorResult<T>> {
      return { done: true, value: undefined as never };
    },
    [Symbol.asyncIterator]() { return iterator; },
  };
  return {
    iterator,
    push: (value: T) => enqueue({ value }),
    end: () => enqueue({ done: true }),
    fail: (error: unknown) => enqueue({ error }),
  };
}

/** 一次性把若干事件作为工具循环/模型流的输出。 */
function scriptedEvents<T>(events: T[]) {
  return (async function* () {
    for (const event of events) yield event;
  })();
}

function makeSettings(overrides: Partial<Settings> = {}): Settings {
  return { ...DEFAULT_SETTINGS, gatewayUrl: "http://gateway.test", vendorConsentTarget: "", ...overrides };
}

function renderPanel(options: {
  props?: Partial<Omit<ChatPanelProps, "readDocument">> & { readDocument?: ChatPanelProps["readDocument"] };
  state?: Partial<AppState>;
} = {}) {
  const readDocument = options.props?.readDocument ?? vi.fn(async () => makeDocument());
  const store: { current: AppState | null } = { current: null };
  function StoreProbe(): null {
    store.current = useAppStore().state;
    return null;
  }
  const view = render(
    <AppStoreProvider initialState={{ ...INITIAL_STATE, ...options.state }}>
      <StoreProbe />
      <ChatPanel {...options.props} readDocument={readDocument} />
    </AppStoreProvider>,
  );
  return { ...view, readDocument: readDocument as unknown as ReturnType<typeof vi.fn>, getState: () => store.current as AppState };
}

beforeEach(() => {
  setLocale("zh-CN");
  vi.clearAllMocks();
  mocks.checkGatewayConnection.mockResolvedValue({ status: "ready", provider: mocks.localProvider });
  mocks.createAgentDeps.mockReturnValue({});
  mocks.buildInitialMessages.mockImplementation((input: { userText: string }) => [
    { role: "system", content: "system" },
    { role: "user", content: input.userText },
  ]);
  mocks.runToolLoop.mockImplementation(() => scriptedEvents([]));
  mocks.bindChatPlan.mockImplementation((plan: EditPlan) => plan);
  mocks.prepareChatPlan.mockResolvedValue({ plan: null, count: 0 });
  mocks.validateChatPlan.mockImplementation(() => undefined);
  mocks.captureSelection.mockResolvedValue(null);
  mocks.identifySelection.mockResolvedValue(null);
  mocks.releaseSelection.mockResolvedValue(undefined);
  mocks.readDocumentFacts.mockReturnValue({ fullName: "C:/docs/thesis.docx", readOnly: false });
  mocks.revealParagraph.mockResolvedValue(undefined);
  mocks.createSession.mockResolvedValue({});
  mocks.appendMessage.mockResolvedValue(undefined);
  mocks.loadGatewayToken.mockReturnValue("gw-token");
  mocks.loadBridgeUrl.mockReturnValue("http://bridge.test");
  mocks.loadBridgeToken.mockReturnValue("bridge-token");
  mocks.loadPdfUrl.mockReturnValue("http://pdf.test");
  mocks.loadPdfToken.mockReturnValue("pdf-token");
});

afterEach(() => {
  cleanup();
  setLocale("zh-CN");
});

function input(): HTMLTextAreaElement {
  return screen.getByRole("textbox", { name: t("chat.inputLabel") }) as HTMLTextAreaElement;
}

async function sendText(user: ReturnType<typeof userEvent.setup>, text: string) {
  await user.click(input());
  await user.type(input(), text + "{Enter}");
}

describe("ChatPanel 空会话与发送（DOM 行为）", () => {
  it("空会话渲染欢迎区、示例与输入框；选择示例后填入草稿并启用发送", async () => {
    const user = userEvent.setup();
    const { container, getState } = renderPanel();
    expect(screen.getByRole("heading", { name: t("chat.empty") })).toBeTruthy();
    expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.guidance"));
    expect(input().placeholder).toBe(t("chat.placeholder"));
    expect(input().value).toBe("");
    expect(input().getAttribute("aria-describedby")).toBe("wa-chat-shortcuts");
    expect(screen.getByText(t("chat.sendHint"))).toBeTruthy();
    const send = screen.getByRole("button", { name: t("chat.send") }) as HTMLButtonElement;
    expect(send.disabled).toBe(true);
    expect(screen.queryByRole("alert")).toBeNull();
    expect(getState().chat).toEqual([]);
    // 示例按钮展示任务标题与说明，点击只填草稿，不自动发送。
    const example = screen.getByRole("button", { name: new RegExp(t("chat.task.summary")) });
    expect(example.textContent).toContain(t("chat.task.summaryDetail"));
    await user.click(example);
    expect(input().value).toBe(t("chat.suggest.summary"));
    expect(document.activeElement).toBe(input());
    expect((screen.getByRole("button", { name: t("chat.send") }) as HTMLButtonElement).disabled).toBe(false);
    expect(getState().chat).toEqual([]);
    // 纯空白仍不可发送。
    await user.clear(input());
    await user.type(input(), "   ");
    expect((screen.getByRole("button", { name: t("chat.send") }) as HTMLButtonElement).disabled).toBe(true);
  });

  it("发送本地提纲请求：不调模型，渲染章节/来源/覆盖提示，并写入会话历史与 revealParagraph", async () => {
    const user = userEvent.setup();
    const doc = makeDocument({ total: 4 });
    const readDocument = vi.fn(async (_signal?: AbortSignal) => doc);
    let gatewayCalls = 0;
    mocks.checkGatewayConnection.mockImplementation(async () => { gatewayCalls += 1; return { status: "ready", provider: mocks.localProvider }; });
    const { container, getState } = renderPanel({
      props: { readDocument },
      state: { session: doc.session, host: WORD_HOST, settings: makeSettings() },
    });
    await sendText(user, "总结这份文档的结构");
    await waitFor(() => expect(getState().chat).toHaveLength(2));
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    const state = getState();
    expect(state.chat[0]).toMatchObject({ role: "user", content: "总结这份文档的结构" });
    const assistant = state.chat[1]!;
    expect(assistant.role).toBe("assistant");
    expect(assistant.error).toBeUndefined();
    expect(assistant.content).toContain(t("chat.outline"));
    expect(assistant.content).toContain("- 第二章 研究方法 [[p_1]]");
    expect(assistant.content).toContain(t("chat.coverage", { read: 3, total: 4 }));
    // 本地任务：读文档但不调用网关/Agent。
    expect(readDocument).toHaveBeenCalledTimes(1);
    expect(readDocument.mock.calls[0]![0]).toBeInstanceOf(AbortSignal);
    expect(mocks.createAgentDeps).not.toHaveBeenCalled();
    expect(mocks.runToolLoop).not.toHaveBeenCalled();
    expect(gatewayCalls).toBe(1); // 仅首屏健康检查
    await waitFor(() => {
      const feed = container.querySelector(".wa-chat-feed")!;
      expect(feed.textContent).toContain(t("chat.outline"));
      expect(feed.textContent).toContain("第二章 研究方法 〔1〕");
      expect(feed.textContent).toContain(t("chat.coverage", { read: 3, total: 4 }));
    });
    expect(screen.getByText("总结这份文档的结构")).toBeTruthy();
    // 来源按钮展示原文；点击前核对文档身份，再跳到对应段落（锚点 p_1 → 下标 1）。
    expect(screen.getByText(t("chat.sources"))).toBeTruthy();
    const sourceButton = screen.getByRole("button", { name: "第二章 研究方法" });
    await user.click(sourceButton);
    await waitFor(() => expect(mocks.revealParagraph).toHaveBeenCalledWith(1, "hash-p_1"));
    // 文档身份对不上时拒绝跳转并给出过期提示。
    mocks.readDocumentFacts.mockReturnValue({ fullName: "C:/docs/other.docx", readOnly: false });
    await user.click(sourceButton);
    await waitFor(() => expect(screen.getByRole("alert").textContent).toContain(t("chat.sourceStale")));
    expect(mocks.revealParagraph).toHaveBeenCalledTimes(1);
    // IndexedDB 持久化：新建会话、先写用户消息，完成后写助手消息（去掉内部锚点标记）。
    expect(mocks.createSession).toHaveBeenCalledTimes(1);
    const created = mocks.createSession.mock.calls[0]![0] as { id: string; documentId: string };
    expect(created.id).toMatch(/^c_/);
    expect(created.documentId).toBe("doc-thesis");
    expect(state.conversationId).toBe(created.id);
    await waitFor(() => expect(mocks.appendMessage).toHaveBeenCalledTimes(2));
    const first = mocks.appendMessage.mock.calls[0]![0] as { sessionId: string; entry: { role: string; content: string }; seq: number };
    const second = mocks.appendMessage.mock.calls[1]![0] as { sessionId: string; entry: { role: string; content: string }; seq: number };
    expect(first.sessionId).toBe(created.id);
    expect(first.entry).toMatchObject({ role: "user", content: "总结这份文档的结构" });
    expect(second.sessionId).toBe(created.id);
    expect(second.entry.role).toBe("assistant");
    expect(second.entry.content).toContain("第二章 研究方法");
    expect(second.entry.content).not.toContain("[[p_1]]");
    expect(second.seq).toBeGreaterThan(first.seq);
    // 回合结束后：busy 解除、草稿清空、停止按钮消失、回到可发送状态。
    expect(state.busy).toBe(false);
    expect(input().value).toBe("");
    expect(screen.queryByRole("button", { name: t("chat.stop") })).toBeNull();
    expect((screen.getByRole("button", { name: t("chat.send") }) as HTMLButtonElement).disabled).toBe(true);
  });
});
describe("ChatPanel 提问流式回合（DOM 行为）", () => {
  it("流式文本、工具痕迹与证据来源：中间态 busy/stop/trace，完成后只展示本轮证据引用", async () => {
    const user = userEvent.setup();
    const doc = makeDocument({
      nodes: [
        makeNode("p_0", "研究方法采用问卷法。"),
        makeNode("p_1", "样本为 300 名学生。"),
        makeNode("p_2", "结论如下。"),
      ],
    });
    const events = createEventStream<Record<string, unknown>>();
    mocks.runToolLoop.mockImplementation(() => events.iterator as never);
    const readDocument = vi.fn(async () => doc);
    const { container, getState } = renderPanel({
      props: { readDocument },
      state: { host: WORD_HOST, session: doc.session, settings: makeSettings() },
    });
    await sendText(user, "这一章主要讲了什么");
    await waitFor(() => expect(getState().chat).toHaveLength(2));
    await waitFor(() => expect(mocks.runToolLoop).toHaveBeenCalledTimes(1));
    // 等待模型：忙碌态、流式占位气泡、停止按钮取代发送按钮。
    await waitFor(() => expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.model")));
    expect(getState().busy).toBe(true);
    expect(getState().chat[1]).toMatchObject({ role: "assistant", streaming: true, content: "" });
    expect(screen.getByRole("button", { name: t("chat.stop") })).toBeTruthy();
    expect(screen.queryByRole("button", { name: t("chat.send") })).toBeNull();
    expect(container.querySelector(`[aria-label="${t("common.loading")}"]`)).toBeTruthy();
    await waitFor(() => expect(input().value).toBe(""));

    // 第一段流式文本：立即上屏并保持 streaming。
    events.push({ type: "text", text: "我先核对" });
    await waitFor(() => expect(getState().chat[1]?.content).toBe("我先核对"));
    expect(container.querySelector(".wa-chat-feed")?.textContent).toContain("我先核对");
    expect(getState().chat[1]?.streaming).toBe(true);
    expect(getState().busy).toBe(true);

    // 工具开始：阶段回到“读取文档”，工具痕迹先显示 running。
    const runningRecord = {
      callId: "call-1", name: "read_paragraphs", argumentsSummary: "{\"anchorIds\":[\"p_0\"]}",
      mutating: false, status: "running",
    };
    events.push({ type: "tool-start", record: runningRecord });
    await waitFor(() => expect(getState().toolTrace).toHaveLength(1));
    expect(getState().toolTrace[0]).toMatchObject({
      id: "call-1", tool: "read_paragraphs", status: "running", bubbleId: getState().chat[1]!.id,
    });
    await waitFor(() => expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.reading")));
    await waitFor(() => expect(container.textContent).toContain("read_paragraphs"));
    expect(container.textContent).toContain(t("trace.title"));
    expect(container.querySelector(".wa-chat-feed")?.textContent).toContain(t("trace.running"));

    // 工具结束：证据收集 p_0；阶段回到“等待模型”。
    events.push({ type: "tool-end", record: {
      ...runningRecord, status: "ok", durationMs: 25,
      result: { ok: true, data: { paragraphs: [{ anchorId: "p_0" }] } },
    } });
    await waitFor(() => expect(getState().toolTrace[0]?.status).toBe("ok"));
    expect(getState().toolTrace[0]?.durationMs).toBe(25);
    await waitFor(() => expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.model")));

    // 工具后的文字覆盖工具前的过渡文字；引用 p_2 不在本轮证据里，应被过滤。
    events.push({ type: "text", text: "根据[[p_0]]，研究采用问卷法；另见[[p_2]]。" });
    await waitFor(() => expect(getState().chat[1]?.content).toBe("根据[[p_0]]，研究采用问卷法；另见[[p_2]]。"));
    expect(container.querySelector(".wa-chat-feed")?.textContent).not.toContain("我先核对");
    events.push({ type: "done", finishReason: "complete" });
    events.end();
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));

    const state = getState();
    const assistant = state.chat[1]!;
    expect(assistant.error).toBeUndefined();
    expect(assistant.content).toBe("根据[[p_0]]，研究采用问卷法；另见[[p_2]]。");
    expect(assistant.sources).toEqual([{
      anchorId: "p_0", text: "研究方法采用问卷法。", textHash: "hash-p_0",
      documentId: "doc-thesis", fullName: "C:/docs/thesis.docx",
    }]);
    expect(state.busy).toBe(false);
    expect(state.conversationId).toMatch(/^c_/);
    // 完成后：只显示被证据支持且出现在正文里的〔1〕；p_2 的标记被去掉；不显示未闭合的原始标记。
    await waitFor(() => {
      const feed = container.querySelector(".wa-chat-feed")!;
      expect(feed.textContent).toContain("根据〔1〕，研究采用问卷法；另见。");
      expect(feed.textContent).not.toContain("[[p_0]]");
      expect(feed.textContent).not.toContain("[[p_2]]");
    });
    const sources = container.querySelector(".wa-chat-sources")!;
    expect(sources.textContent).toContain(t("chat.sources"));
    expect(within(sources as HTMLElement).getAllByRole("button").map((b) => b.textContent)).toEqual(["研究方法采用问卷法。"]);
    expect(container.querySelector(".wa-chat-feed")?.textContent).toContain(t("chat.regenerate"));
    expect(screen.queryByRole("button", { name: t("chat.stop") })).toBeNull();
    expect((screen.getByRole("button", { name: t("chat.send") }) as HTMLButtonElement).disabled).toBe(true);
    expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.guidance"));

    // 调用参数：真实网关配置、本地 Provider 不需要外发授权、工具返回证据后生成回答。
    expect(mocks.captureSelection).toHaveBeenCalledTimes(1);
    expect(mocks.identifySelection).not.toHaveBeenCalled();
    const messageInput = mocks.buildInitialMessages.mock.calls[0]![0] as {
      mode: string; history: unknown[]; userText: string; documentContext: string; skillContext: string;
    };
    expect(messageInput.mode).toBe("ask");
    expect(messageInput.history).toEqual([]);
    expect(messageInput.userText).toBe("这一章主要讲了什么");
    expect(messageInput.documentContext).toContain("段落数：3");
    expect(messageInput.documentContext).toContain(t("chat.coverage", { read: 3, total: 3 }));
    expect(typeof messageInput.skillContext).toBe("string");
    const [loopInput, deps] = mocks.runToolLoop.mock.calls[0]! as [
      { messages: unknown[]; mode: string }, { streamRound: unknown },
    ];
    expect(loopInput.mode).toBe("ask");
    expect(loopInput.messages).toEqual([
      { role: "system", content: "system" },
      { role: "user", content: "这一章主要讲了什么" },
    ]);
    expect(deps).toBe(mocks.createAgentDeps.mock.results[0]!.value);
    expect(mocks.createAgentDeps).toHaveBeenCalledTimes(1);
    const depsInput = mocks.createAgentDeps.mock.calls[0]![0] as Record<string, unknown>;
    expect(depsInput).toMatchObject({
      gatewayUrl: "http://gateway.test", gatewayToken: "gw-token", providerId: "openai-compatible", model: "gpt-4o-mini",
      temperature: 0.2, maxTokens: 8192, isLocalProvider: true, mode: "ask", maxRounds: 8,
      sessionTracker: doc.tracker, host: WORD_HOST, capabilities: null, index: doc.index, selection: null,
      bridge: { baseUrl: "http://bridge.test", token: "bridge-token" },
      pdfAnalyzer: { baseUrl: "http://pdf.test", token: "pdf-token" },
    });
    expect(depsInput.signal).toBeInstanceOf(AbortSignal);
    expect(depsInput).not.toHaveProperty("vendorConsentTarget");
    // 持久化：助手消息去掉内部锚点标记，引用来源不写入历史正文。
    await waitFor(() => expect(mocks.appendMessage).toHaveBeenCalledTimes(2));
    const storedAssistant = mocks.appendMessage.mock.calls[1]![0] as { sessionId: string; entry: { content: string; error?: unknown } };
    expect(storedAssistant.sessionId).toBe(state.conversationId);
    expect(storedAssistant.entry.content).toBe("根据，研究采用问卷法；另见。");
    expect(storedAssistant.entry.error).toBeUndefined();
  });

  it("停止按钮中止本轮：展示取消错误与处置建议、恢复草稿并解除 busy", async () => {
    const user = userEvent.setup();
    const doc = makeDocument({ nodes: [makeNode("p_0", "正文。")] });
    const events = createEventStream<Record<string, unknown>>();
    mocks.runToolLoop.mockImplementation(() => events.iterator as never);
    const { container, getState } = renderPanel({
      props: { readDocument: vi.fn(async () => doc) },
      state: { host: WORD_HOST, session: doc.session, settings: makeSettings() },
    });
    await sendText(user, "这一章主要讲了什么");
    await waitFor(() => expect(mocks.runToolLoop).toHaveBeenCalledTimes(1));
    await waitFor(() => expect(screen.getByRole("button", { name: t("chat.stop") })).toBeTruthy());
    // 进行中再按回车不应重复发起请求（controllerRef 守卫）。
    await user.click(input());
    await user.keyboard("{Enter}");
    expect(mocks.runToolLoop).toHaveBeenCalledTimes(1);
    expect(getState().chat).toHaveLength(2);
    await user.click(screen.getByRole("button", { name: t("chat.stop") }));
    events.end();
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    const state = getState();
    expect(state.chat[1]?.error).toEqual({ code: "Cancelled", message: t("chat.stopped") });
    expect(state.busy).toBe(false);
    expect(container.querySelector(".wa-chat-feed [role=alert]")?.textContent).toContain(t("chat.stopped"));
    expect(container.querySelector(".wa-chat-feed [role=alert]")?.textContent).toContain(t("err.Cancelled"));
    expect(input().value).toBe("这一章主要讲了什么");
    expect((screen.getByRole("button", { name: t("chat.send") }) as HTMLButtonElement).disabled).toBe(false);
    expect(screen.getByRole("button", { name: t("chat.retry") })).toBeTruthy();
    expect(screen.queryByRole("button", { name: t("chat.stop") })).toBeNull();
    expect(mocks.createAgentDeps).toHaveBeenCalledTimes(1);
  });

  it("读取文档失败：控制区显示错误、恢复草稿并解除 busy，不创建助手气泡", async () => {
    const user = userEvent.setup();
    const readDocument = vi.fn(async () => { throw new Error("读取失败"); });
    const { container, getState } = renderPanel({
      props: { readDocument },
      state: { settings: makeSettings() },
    });
    await sendText(user, "这一章主要讲了什么");
    await waitFor(() => expect(container.querySelector(".wa-chat-connection")?.textContent).toContain("读取失败"));
    const state = getState();
    expect(state.chat).toEqual([]);
    expect(state.busy).toBe(false);
    expect(container.querySelector(".wa-chat-welcome")).toBeTruthy();
    expect(screen.getByRole("heading", { name: t("chat.empty") })).toBeTruthy();
    expect(input().value).toBe("这一章主要讲了什么");
    expect((screen.getByRole("button", { name: t("chat.send") }) as HTMLButtonElement).disabled).toBe(false);
    expect(screen.queryByRole("button", { name: t("chat.stop") })).toBeNull();
    expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.guidance"));
    expect(mocks.createAgentDeps).not.toHaveBeenCalled();
    expect(mocks.appendMessage).not.toHaveBeenCalled();
  });

  it("模型报错在助手气泡显示错误与建议；重试替换失败气泡且不重复写入用户消息", async () => {
    const user = userEvent.setup();
    mocks.runToolLoop
      .mockImplementationOnce(() => scriptedEvents([
        { type: "done", finishReason: "error", error: { code: "UpstreamTimeout", message: "模型响应超时" } },
      ]))
      .mockImplementationOnce(() => scriptedEvents([
        { type: "text", text: "重试成功" },
        { type: "done", finishReason: "complete" },
      ]));
    const doc = makeDocument({ nodes: [makeNode("p_0", "正文。")] });
    const { container, getState } = renderPanel({
      props: { readDocument: vi.fn(async () => doc) },
      state: { settings: makeSettings() },
    });
    await sendText(user, "你好呀");
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    let state = getState();
    expect(state.chat).toHaveLength(2);
    expect(state.chat[1]?.error).toEqual({ code: "UpstreamTimeout", message: "模型响应超时" });
    expect(state.busy).toBe(false);
    expect(input().value).toBe("你好呀");
    const alert = container.querySelector(".wa-chat-feed [role=alert]")!;
    expect(alert.textContent).toContain("模型响应超时");
    expect(alert.textContent).toContain(t("err.UpstreamTimeout"));
    await waitFor(() => expect(mocks.appendMessage).toHaveBeenCalledTimes(2));
    const failedId = state.chat[1]!.id;
    // 重试：沿用原问题，不再新增用户消息；历史里不带失败的那轮。
    await user.click(screen.getByRole("button", { name: t("chat.retry") }));
    await waitFor(() => expect(mocks.runToolLoop).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    state = getState();
    expect(state.chat).toHaveLength(2);
    expect(state.chat[0]).toMatchObject({ role: "user", content: "你好呀" });
    expect(state.chat[1]!.id).not.toBe(failedId);
    expect(state.chat[1]!.content).toBe("重试成功");
    expect(state.chat[1]!.error).toBeUndefined();
    expect(state.busy).toBe(false);
    await waitFor(() => expect(container.querySelector(".wa-chat-feed")?.textContent).toContain("重试成功"));
    expect(container.querySelector(".wa-chat-feed [role=alert]")).toBeNull();
    expect(screen.getByRole("button", { name: t("chat.regenerate") })).toBeTruthy();
    const retryInput = mocks.buildInitialMessages.mock.calls[1]![0] as { history: unknown[]; userText: string };
    expect(retryInput.history).toEqual([]);
    expect(retryInput.userText).toBe("你好呀");
    await waitFor(() => expect(mocks.appendMessage).toHaveBeenCalledTimes(3));
    const roles = mocks.appendMessage.mock.calls.map((call: unknown[]) => (call[0] as { entry: { role: string } }).entry.role);
    expect(roles).toEqual(["user", "assistant", "assistant"]);
  });

  it("提问没有任何工具证据时显示无依据提示，而不是把模型原文当答案", async () => {
    const user = userEvent.setup();
    mocks.runToolLoop.mockImplementation(() => scriptedEvents([
      { type: "text", text: "我猜大概是这样的" },
      { type: "done", finishReason: "complete" },
    ]));
    const doc = makeDocument({ nodes: [makeNode("p_0", "正文。")] });
    const { container, getState } = renderPanel({
      props: { readDocument: vi.fn(async () => doc) },
      state: { settings: makeSettings() },
    });
    await sendText(user, "这一章主要讲了什么");
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    const assistant = getState().chat[1]!;
    expect(assistant.content).toBe(t("chat.noEvidence"));
    expect(assistant.sources).toEqual([]);
    await waitFor(() => expect(container.querySelector(".wa-chat-feed")?.textContent).toContain(t("chat.noEvidence")));
    expect(container.querySelector(".wa-chat-feed")?.textContent).not.toContain("我猜大概是这样的");
    expect(container.querySelector(".wa-chat-sources")).toBeNull();
  });

  it("追问复用同一会话：历史只带成功问答，并追加到同一会话", async () => {
    const user = userEvent.setup();
    mocks.runToolLoop
      .mockImplementationOnce(() => scriptedEvents([
        { type: "text", text: "第一轮回答" },
        { type: "done", finishReason: "complete" },
      ]))
      .mockImplementationOnce(() => scriptedEvents([
        { type: "text", text: "第二轮回答" },
        { type: "done", finishReason: "complete" },
      ]));
    const doc = makeDocument({ nodes: [makeNode("p_0", "正文。")] });
    const { getState } = renderPanel({
      props: { readDocument: vi.fn(async () => doc) },
      state: { settings: makeSettings() },
    });
    await sendText(user, "你好呀");
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    await waitFor(() => expect(mocks.appendMessage).toHaveBeenCalledTimes(2));
    await sendText(user, "继续聊聊");
    await waitFor(() => expect(getState().chat).toHaveLength(4));
    await waitFor(() => expect(getState().chat[3]?.streaming).toBe(false));
    const state = getState();
    expect(state.chat.map((entry) => entry.content)).toEqual(["你好呀", "第一轮回答", "继续聊聊", "第二轮回答"]);
    expect(mocks.createSession).toHaveBeenCalledTimes(1);
    const secondInput = mocks.buildInitialMessages.mock.calls[1]![0] as {
      history: Array<{ role: string; content: string }>; userText: string; mode: string;
    };
    expect(secondInput.history).toEqual([
      { role: "user", content: "你好呀" },
      { role: "assistant", content: "第一轮回答" },
    ]);
    expect(secondInput.userText).toBe("继续聊聊");
    await waitFor(() => expect(mocks.appendMessage).toHaveBeenCalledTimes(4));
    const sessionIds = mocks.appendMessage.mock.calls.map((call: unknown[]) => (call[0] as { sessionId: string }).sessionId);
    expect(new Set(sessionIds).size).toBe(1);
    expect(sessionIds[0]).toBe(state.conversationId);
    expect(mocks.createSession.mock.calls[0]![0]).toMatchObject({ id: state.conversationId, documentId: "doc-thesis" });
  });
});

describe("chatController 纯辅助函数", () => {
  it("paragraphAnchors 从不同工具结果提取合法锚点，忽略失败与非段落值", () => {
    const base = { callId: "c", name: "read_paragraphs", argumentsSummary: "", mutating: false, status: "ok" as const };
    expect(paragraphAnchors({ ...base, result: { ok: true, data: { paragraphs: [{ anchorId: "p_0" }, { anchorId: "bad" }, {}] } } })).toEqual(["p_0"]);
    expect(paragraphAnchors({ ...base, name: "get_outline", result: { ok: true, data: { headings: [{ anchorId: "p_3" }] } } })).toEqual(["p_3"]);
    expect(paragraphAnchors({ ...base, name: "search_text", result: { ok: true, data: { hits: [{ anchorId: "p_4" }] } } })).toEqual(["p_4"]);
    expect(paragraphAnchors({ ...base, name: "read_node", result: { ok: true, data: { node: { anchorId: "p_5" } } } })).toEqual(["p_5"]);
    expect(paragraphAnchors({ ...base, result: { ok: false, data: { paragraphs: [{ anchorId: "p_0" }] } } })).toEqual([]);
    expect(paragraphAnchors({ ...base, result: { ok: true, data: { paragraphs: "not-array" } } })).toEqual([]);
    expect(paragraphAnchors({ ...base, result: undefined })).toEqual([]);
  });

  it("markdownText 裁剪空白并转义 Markdown 元字符", () => {
    expect(markdownText("  第二章 [1] *研究*  ")).toBe("第二章 \\[1\\] \\*研究\\*");
  });

  it("createIndexFromSnapshot 与 contextSummary 仍可从 ui/ChatPanel 旧路径导入且行为不变", () => {
    const doc = makeDocument();
    const index = createIndexFromSnapshot(doc.snapshot);
    expect(index.getNode("p_0")?.text).toBe("第一段正文。");
    expect(contextSummary(doc.snapshot)).toContain("段落数：3");
    expect(contextSummary(null)).toBe("");
    expect(contextSummary({ meta: { version: "v9" }, nodes: [{ anchorId: "p_1", type: "heading", text: "绪论", outlineLevel: 1 }] })).toContain("p_1 绪论");
  });
});
describe("ChatPanel 外发确认（DOM 行为）", () => {
  it("远程 Provider 未确认目的地时拦截：显示确认文案与建议，不装配 Agent 依赖，草稿恢复", async () => {
    const user = userEvent.setup();
    mocks.checkGatewayConnection.mockResolvedValue({ status: "ready", provider: mocks.remoteProvider });
    const doc = makeDocument({ nodes: [makeNode("p_0", "正文。")] });
    const onOpenSettings = vi.fn();
    const { container, getState } = renderPanel({
      props: { readDocument: vi.fn(async () => doc), onOpenSettings },
      state: { settings: makeSettings() },
    });
    await sendText(user, "你好呀");
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    const state = getState();
    const assistant = state.chat[1]!;
    expect(assistant.error).toEqual({
      code: "VendorConsentRequired",
      message: t("chat.consentNeeded", { target: mocks.remoteProvider.baseUrl }),
    });
    expect(state.busy).toBe(false);
    expect(input().value).toBe("你好呀");
    expect(mocks.createAgentDeps).not.toHaveBeenCalled();
    expect(mocks.runToolLoop).not.toHaveBeenCalled();
    expect(mocks.buildInitialMessages).not.toHaveBeenCalled();
    const alert = container.querySelector(".wa-chat-feed [role=alert]")!;
    expect(alert.textContent).toContain(t("chat.consentNeeded", { target: mocks.remoteProvider.baseUrl }));
    expect(alert.textContent).toContain(t("err.VendorConsentRequired"));
    // 确认外发是模型配置的一环：错误气泡必须给出「打开设置」入口，不能只让用户猜。
    const settingsButton = Array.from(container.querySelectorAll("button")).find((button) => button.textContent === t("ready.openSettings"));
    expect(settingsButton).toBeTruthy();
    await user.click(settingsButton!);
    expect(onOpenSettings).toHaveBeenCalledTimes(1);
    // 失败回合也要落库（带错误码），重开任务窗格时用户能知道这轮没有发出去。
    await waitFor(() => expect(mocks.appendMessage).toHaveBeenCalledTimes(2));
    const stored = mocks.appendMessage.mock.calls[1]![0] as { entry: { error?: { code: string } } };
    expect(stored.entry.error?.code).toBe("VendorConsentRequired");
  });

  it("确认当前目的地后远程 Provider 才放行：vendorConsentTarget 传入 Agent 依赖并正常回复", async () => {
    const user = userEvent.setup();
    mocks.checkGatewayConnection.mockResolvedValue({ status: "ready", provider: mocks.remoteProvider });
    mocks.createAgentDeps.mockReturnValue({ marker: "deps" });
    mocks.runToolLoop.mockImplementation(() => scriptedEvents([
      { type: "text", text: "已确认，可以发送。" },
      { type: "done", finishReason: "complete" },
    ]));
    const doc = makeDocument({ nodes: [makeNode("p_0", "正文。")] });
    const { container, getState } = renderPanel({
      props: { readDocument: vi.fn(async () => doc) },
      // 末尾斜杠归一化后视为同一目的地。
      state: { settings: makeSettings({ vendorConsentTarget: mocks.remoteProvider.baseUrl + "/" }) },
    });
    await sendText(user, "你好呀");
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    const state = getState();
    expect(state.chat[1]!.error).toBeUndefined();
    expect(state.chat[1]!.content).toBe("已确认，可以发送。");
    expect(mocks.createAgentDeps).toHaveBeenCalledTimes(1);
    expect(mocks.createAgentDeps.mock.calls[0]![0]).toMatchObject({
      isLocalProvider: false, vendorConsentTarget: mocks.remoteProvider.baseUrl, mode: "edit",
    });
    expect(mocks.runToolLoop).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(container.querySelector(".wa-chat-feed")?.textContent).toContain("已确认，可以发送。"));
    expect(container.querySelector(".wa-chat-feed [role=alert]")).toBeNull();
    expect(getState().busy).toBe(false);
  });
});

describe("ChatPanel 选区润色（DOM 行为）", () => {
  const captured = { id: "sel-1", text: "原始文字", paragraphText: "原始文字", range: {} as Word.Range };
  const target = { ...captured, anchorId: "p_0" };
  const rewriteDoc = () => makeDocument({ nodes: [makeNode("p_0", "原始文字"), makeNode("p_1", "其他段落。")] });

  it("润色选区：捕获/识别选区、单轮流式改写、生成绑定选区的预览计划，卸载时释放选区", async () => {
    const user = userEvent.setup();
    mocks.captureSelection.mockResolvedValue(captured);
    mocks.identifySelection.mockResolvedValue(target);
    const plan = makePlan();
    mocks.prepareChatPlan.mockResolvedValue({ plan, count: 1 });
    const stream = createEventStream<Record<string, unknown>>();
    const streamRound = vi.fn(() => ({ [Symbol.asyncIterator]: () => stream.iterator }));
    mocks.createAgentDeps.mockReturnValue({ streamRound });
    const doc = rewriteDoc();
    const readDocument = vi.fn(async () => doc);
    const { container, getState, unmount } = renderPanel({
      props: { readDocument },
      state: { host: WORD_HOST, session: doc.session, settings: makeSettings() },
    });
    await sendText(user, "润色这段");
    await waitFor(() => expect(getState().chat).toHaveLength(2));
    await waitFor(() => expect(mocks.createAgentDeps).toHaveBeenCalledTimes(1));
    // 润色走单轮纯文本流：等待模型时显示停止按钮，不进入工具循环。
    await waitFor(() => expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.model")));
    expect(screen.getByRole("button", { name: t("chat.stop") })).toBeTruthy();
    expect(mocks.runToolLoop).not.toHaveBeenCalled();
    expect(mocks.buildInitialMessages).not.toHaveBeenCalled();
    expect(mocks.captureSelection).toHaveBeenCalledTimes(1);
    expect(mocks.identifySelection).toHaveBeenCalledWith(captured, doc.snapshot);
    expect(readDocument).toHaveBeenCalledTimes(1);
    expect(mocks.createAgentDeps.mock.calls[0]![0]).toMatchObject({ mode: "edit", selection: target, isLocalProvider: true });
    expect(streamRound).toHaveBeenCalledWith({
      messages: [
        { role: "system", content: t("chat.rewrite.system") },
        { role: "user", content: JSON.stringify({ request: "润色这段", selection: "原始文字" }) },
      ],
      tools: [],
    });
    stream.push({ type: "round", result: { text: "  润色后的文字  ", toolCalls: [], finishReason: "stop" } });
    stream.end();
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    const state = getState();
    expect(state.planExecution).toBeNull();
    expect(state.pendingPlan).toEqual(plan);
    expect(state.chat[1]!.error).toBeUndefined();
    expect(state.chat[1]!.content).toBe(t("chat.planWaiting"));
    expect(mocks.prepareChatPlan).toHaveBeenCalledWith(doc, "润色这段", "rewrite", target, "润色后的文字");
    expect(mocks.bindChatPlan).not.toHaveBeenCalled();
    const card = await screen.findByTestId("edit-plan-card");
    expect(card.getAttribute("data-plan-id")).toBe("plan-1");
    expect(card.getAttribute("data-document-id")).toBe("doc-thesis");
    expect(card.getAttribute("data-selection")).toBe("p_0");
    expect(container.querySelector(".wa-chat-stage")?.textContent).toContain(t("chat.phase.preview"));
    expect(container.querySelector(".wa-chat-feed")?.textContent).toContain(t("chat.planWaiting"));
    // 计划仍在等批准：选区保持跟踪（替换时还要校验它）；卸载时释放。
    expect(mocks.releaseSelection).not.toHaveBeenCalled();
    unmount();
    await waitFor(() => expect(mocks.releaseSelection).toHaveBeenCalledWith(target));
  });

  it("润色时没有选区：提示先选中一段正文，不读文档也不调用模型", async () => {
    const user = userEvent.setup();
    mocks.captureSelection.mockResolvedValue(null);
    const readDocument = vi.fn(async () => rewriteDoc());
    const { container, getState } = renderPanel({
      props: { readDocument },
      state: { host: WORD_HOST, settings: makeSettings() },
    });
    await sendText(user, "润色这段");
    await waitFor(() => expect(container.querySelector(".wa-chat-connection")?.textContent).toContain(t("chat.rewrite.selectText")));
    expect(getState().chat).toEqual([]);
    expect(getState().busy).toBe(false);
    expect(input().value).toBe("润色这段");
    expect(mocks.captureSelection).toHaveBeenCalledTimes(1);
    expect(readDocument).not.toHaveBeenCalled();
    expect(mocks.identifySelection).not.toHaveBeenCalled();
    expect(mocks.createAgentDeps).not.toHaveBeenCalled();
  });

  it("选区在读取文档期间失效：提示重新选择并释放捕获的选区，不调用模型", async () => {
    const user = userEvent.setup();
    mocks.captureSelection.mockResolvedValue(captured);
    mocks.identifySelection.mockResolvedValue(null);
    const doc = rewriteDoc();
    const readDocument = vi.fn(async () => doc);
    const { container, getState } = renderPanel({
      props: { readDocument },
      state: { host: WORD_HOST, settings: makeSettings() },
    });
    await sendText(user, "润色这段");
    await waitFor(() => expect(container.querySelector(".wa-chat-connection")?.textContent).toContain(t("chat.rewrite.selectionChanged")));
    expect(getState().chat).toEqual([]);
    expect(getState().busy).toBe(false);
    expect(input().value).toBe("润色这段");
    expect(readDocument).toHaveBeenCalledTimes(1);
    expect(mocks.identifySelection).toHaveBeenCalledWith(captured, doc.snapshot);
    expect(mocks.releaseSelection).toHaveBeenCalledWith(captured);
    expect(mocks.createAgentDeps).not.toHaveBeenCalled();
  });

  it("润色结果包含换行时判定无效：助手气泡报错、释放选区且不生成计划", async () => {
    const user = userEvent.setup();
    mocks.captureSelection.mockResolvedValue(captured);
    mocks.identifySelection.mockResolvedValue(target);
    const stream = createEventStream<Record<string, unknown>>();
    mocks.createAgentDeps.mockReturnValue({ streamRound: vi.fn(() => ({ [Symbol.asyncIterator]: () => stream.iterator })) });
    const doc = rewriteDoc();
    const { container, getState } = renderPanel({
      props: { readDocument: vi.fn(async () => doc) },
      state: { host: WORD_HOST, session: doc.session, settings: makeSettings() },
    });
    await sendText(user, "润色这段");
    await waitFor(() => expect(mocks.createAgentDeps).toHaveBeenCalledTimes(1));
    stream.push({ type: "round", result: { text: "第一行\n第二行", toolCalls: [], finishReason: "stop" } });
    stream.end();
    await waitFor(() => expect(getState().chat[1]?.streaming).toBe(false));
    const state = getState();
    expect(state.chat[1]!.error).toEqual({ code: "InvalidResponse", message: t("chat.rewrite.invalid") });
    expect(state.pendingPlan).toBeNull();
    expect(state.busy).toBe(false);
    expect(input().value).toBe("润色这段");
    expect(mocks.prepareChatPlan).not.toHaveBeenCalled();
    expect(mocks.releaseSelection).toHaveBeenCalledWith(captured);
    await waitFor(() => expect(container.querySelector(".wa-chat-feed [role=alert]")?.textContent).toContain(t("chat.rewrite.invalid")));
    expect(screen.queryByTestId("edit-plan-card")).toBeNull();
  });
});

describe("ChatPanel 网关就绪检查（DOM 行为）", () => {
  it("连接失败展示 ReadinessCheck；可打开设置或重新检查，恢复后提示消失", async () => {
    const user = userEvent.setup();
    mocks.checkGatewayConnection
      .mockResolvedValueOnce({ status: "offline" })
      .mockResolvedValueOnce({ status: "ready", provider: mocks.localProvider });
    const onOpenSettings = vi.fn();
    renderPanel({ props: { onOpenSettings }, state: { settings: makeSettings() } });
    await waitFor(() => expect(screen.getByText(t("ready.gatewayDownHint"))).toBeTruthy());
    expect(screen.getByText(t("ready.gatewayHowTo"))).toBeTruthy();
    expect(mocks.checkGatewayConnection).toHaveBeenCalledTimes(1);
    expect(mocks.checkGatewayConnection.mock.calls[0]![0]).toEqual({
      gatewayUrl: "http://gateway.test", providerId: "openai-compatible", model: "gpt-4o-mini", token: "gw-token",
    });
    expect(mocks.checkGatewayConnection.mock.calls[0]![1]).toBeInstanceOf(AbortSignal);
    await user.click(screen.getByRole("button", { name: t("ready.openSettings") }));
    expect(onOpenSettings).toHaveBeenCalledTimes(1);
    await user.click(screen.getByRole("button", { name: t("settings.recheck") }));
    await waitFor(() => expect(mocks.checkGatewayConnection).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(screen.queryByText(t("ready.gatewayDownHint"))).toBeNull());
    expect(screen.queryByText(t("ready.gatewayHowTo"))).toBeNull();
    expect(screen.queryByRole("button", { name: t("settings.recheck") })).toBeNull();
  });

  it("面板未激活时不检查网关", () => {
    renderPanel({ props: { active: false }, state: { settings: makeSettings() } });
    expect(mocks.checkGatewayConnection).not.toHaveBeenCalled();
  });
});
