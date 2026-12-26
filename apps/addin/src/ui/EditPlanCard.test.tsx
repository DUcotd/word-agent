// @vitest-environment jsdom
import React from "react";
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from "vitest";
import { act, cleanup, render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { DEFAULT_BUDGET, type CapabilityMatrix, type DocumentSnapshot, type EditPlan, type NodeLookup, type OfficeDocumentSession, type ScopeAuthorization, type VerificationResult } from "@word-agent/protocol";
import { hashPlan } from "@word-agent/engine";
import type { ExecutePlanOptions, ExecutionResult } from "../agent/planExecutor.js";
import type { DocumentTurn } from "../agent/documentChat.js";
import type { ToolExecutionContext } from "../agent/toolExecutor.js";
import type { OfficeHostInfo } from "../office/host.js";
import type { SelectionTarget } from "../office/selectionTarget.js";
import type { DocumentSessionTracker } from "../office/session.js";
import { DEFAULT_SETTINGS } from "../state/settings.js";
import { INITIAL_STATE, AppStoreProvider, useAppStore, type AppState } from "../state/store.js";
import { setLocale, t } from "../i18n/index.js";
import { EditPlanCard, type EditPlanCardProps } from "./EditPlanCard.js";

/*
 * DOM/行为测试：EditPlanCard + 真实 planController + 真实 reducer。
 * 只替换真正的外部适配器（executePlan / undoDocument / IndexedDB appendOperation / settings token 读取），
 * 这样断言的是“用户点击 → 控制器编排 → 端口收到什么 → store 与界面如何变化”。
 */
const mocks = vi.hoisted(() => ({
  executePlan: vi.fn(),
  undoDocument: vi.fn(),
  appendOperation: vi.fn(),
  validateChatPlan: vi.fn(),
  loadGatewayToken: vi.fn(),
  loadBridgeUrl: vi.fn(),
  loadBridgeToken: vi.fn(),
  loadPdfUrl: vi.fn(),
  loadPdfToken: vi.fn(),
}));

vi.mock("../agent/planExecutor.js", () => ({ executePlan: mocks.executePlan }));
vi.mock("../office/undo.js", () => ({ undoDocument: mocks.undoDocument }));
vi.mock("../state/sessionStore.js", () => ({ appendOperation: mocks.appendOperation }));
vi.mock("../agent/documentChat.js", () => ({ validateChatPlan: mocks.validateChatPlan }));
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

const WORD_HOST: OfficeHostInfo = {
  host: "Word",
  platform: "PC",
  officeVersion: "16.0.19000.20000",
  wordBuild: "19000.20000",
  fullName: "C:/thesis.docx",
  readOnly: false,
  diagnosticsAvailable: true,
  locale: "zh-CN",
  userAgent: "test",
  isWord: true,
};

const SESSION: OfficeDocumentSession = {
  sessionId: "session-1",
  officeDocumentId: "C:/thesis.docx",
  documentHash: "doc-fp-v1:hash",
  baseVersion: "doc-fp-v1:v1",
  expectedCurrentVersion: "doc-fp-v1:v1",
  observedVersion: "doc-fp-v1:v2",
  fullName: "C:/thesis.docx",
  readOnly: false,
  lastValidatedAt: "2026-01-01T00:00:00.000Z",
};

function makeTracker(overrides: Partial<OfficeDocumentSession> = {}) {
  const session = { ...SESSION, ...overrides };
  const commitOwnChange = vi.fn();
  const tracker = {
    get current() {
      return { ...session };
    },
    commitOwnChange,
  } as unknown as DocumentSessionTracker;
  return { tracker, commitOwnChange, session };
}

function makeIndex(nodes: Record<string, string> = { p_1: "原摘要" }): NodeLookup {
  const list = Object.entries(nodes).map(([anchorId, text]) => ({ anchorId, text, type: "paragraph" as const }));
  return {
    getNode: (id: string) => list.find((node) => node.anchorId === id),
    query: () => list,
  } as unknown as NodeLookup;
}

function makeTurn(): DocumentTurn {
  const { tracker, session } = makeTracker();
  const index = makeIndex();
  const snapshot: DocumentSnapshot = {
    meta: { documentId: session.officeDocumentId, sessionId: session.sessionId, hash: session.documentHash, version: session.observedVersion, fullName: session.fullName },
    sections: [],
    nodes: [],
    styles: [],
    pages: [],
    references: [],
    builtAt: "2026-01-01T00:00:00.000Z",
  };
  return { session, tracker, snapshot, index, coverage: { total: 1, live: true } };
}

function makePlan(overrides: Partial<EditPlan> = {}): EditPlan {
  const base: EditPlan = {
    planId: "plan-1",
    documentId: "C:/thesis.docx",
    baseVersion: "doc-fp-v1:v1",
    expectedCurrentVersion: "doc-fp-v1:v2",
    intent: "把摘要改成更正式的表述",
    constraints: [],
    operations: [
      {
        operationId: "op-1",
        tool: "format_text",
        arguments: { anchorIds: ["p_1"], format: { bold: true } },
        description: "加粗摘要段",
        expectedEffects: ["摘要加粗"],
        mutating: true,
      },
    ],
    protectedRegions: [],
    protectedRegionsKnown: true,
    preconditions: [],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: DEFAULT_BUDGET,
    status: "proposed",
    planHash: "",
    createdAt: "2026-01-01T00:00:00.000Z",
    ...overrides,
  };
  // planHash 必须与 approvePlan / plan/approve 用同一算法，否则批准后的哈希对不上。
  return { ...base, planHash: overrides.planHash ?? hashPlan(base) };
}

const CLEAN_VERIFICATION: VerificationResult = {
  passed: true,
  level: "content",
  checks: [{ name: "text", expected: "新摘要", actual: "新摘要", passed: true }],
  warnings: [],
  rollbackRecommended: false,
};

function makeResult(overrides: Partial<ExecutionResult> = {}): ExecutionResult {
  return {
    ok: true,
    applied: 1,
    total: 1,
    results: [
      {
        operationId: "op-1",
        tool: "format_text",
        ok: true,
        durationMs: 5,
        warnings: ["上标与下标互斥，已忽略 subscript"],
        verification: CLEAN_VERIFICATION,
        undoSteps: 3,
        changeCounts: { changed: 1, already: 0 },
        changedTargets: ["p_1"],
      },
    ],
    stoppedAt: null,
    message: "1 个操作全部成功",
    undoSteps: 3,
    snapshotId: "snapshot-abcdef123456",
    ...overrides,
  };
}

function makeState(overrides: Partial<AppState> = {}): AppState {
  return {
    ...INITIAL_STATE,
    host: WORD_HOST,
    sessionTracker: makeTracker().tracker,
    settings: { ...DEFAULT_SETTINGS, gatewayUrl: "http://gateway.settings.test", persistSnapshots: false },
    conversationId: "conv-1",
    ...overrides,
  };
}

function renderCard(options: { props?: Partial<EditPlanCardProps>; state?: Partial<AppState> } = {}) {
  const store: { current: AppState | null } = { current: null };
  function StoreProbe(): null {
    store.current = useAppStore().state;
    return null;
  }
  const plan = options.props?.plan ?? makePlan();
  const view = render(
    <AppStoreProvider initialState={makeState(options.state)}>
      <StoreProbe />
      <EditPlanCard plan={plan} {...options.props} />
    </AppStoreProvider>,
  );
  return { ...view, plan, getState: () => store.current as AppState };
}

function executeCalls(): Array<[EditPlan, ToolExecutionContext, ExecutePlanOptions]> {
  return mocks.executePlan.mock.calls as Array<[EditPlan, ToolExecutionContext, ExecutePlanOptions]>;
}

function appendCalls(): Array<[{ sessionId: string; operation: Record<string, unknown> }]> {
  return mocks.appendOperation.mock.calls as Array<[{ sessionId: string; operation: Record<string, unknown> }]>;
}

function button(name: string): HTMLButtonElement {
  return screen.getByRole("button", { name }) as HTMLButtonElement;
}

function queryButton(name: string): HTMLButtonElement | null {
  return screen.queryByRole("button", { name }) as HTMLButtonElement | null;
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

function makeSelection(): SelectionTarget {
  return { id: "sel-1", range: {} as Word.Range, text: "原摘要", paragraphText: "原摘要", anchorId: "p_1" };
}

let confirmMock: ReturnType<typeof vi.fn>;

beforeEach(() => {
  setLocale("zh-CN");
  for (const mock of Object.values(mocks)) mock.mockReset();
  mocks.loadGatewayToken.mockReturnValue("  gw-token  ");
  mocks.loadBridgeUrl.mockReturnValue("http://bridge.test");
  mocks.loadBridgeToken.mockReturnValue("bridge-token");
  mocks.loadPdfUrl.mockReturnValue("http://pdf.test");
  mocks.loadPdfToken.mockReturnValue("pdf-token");
  mocks.appendOperation.mockResolvedValue(undefined);
  mocks.validateChatPlan.mockReturnValue(undefined);
  confirmMock = vi.fn(() => true);
  vi.stubGlobal("confirm", confirmMock);
});

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  setLocale("zh-CN");
});

describe("EditPlanCard 批准门控与计划哈希", () => {
  it("proposed 计划：展示计划详情，批准/试运行/拒绝可用，状态为待批准", () => {
    const { container } = renderCard();
    expect(screen.getByText(t("plan.title"))).toBeTruthy();
    expect(screen.getByText(`${t("plan.risk")}: ${t("plan.risk.low")}`)).toBeTruthy();
    expect(screen.getByText(t("planStatus.proposed"))).toBeTruthy();
    expect(screen.getByText("把摘要改成更正式的表述")).toBeTruthy();
    expect(container.textContent).toContain("加粗摘要段");
    expect(container.textContent).toContain(`anchorIds=${JSON.stringify(["p_1"])}, format=${JSON.stringify({ bold: true })}`);
    expect(container.textContent).toContain(t("plan.protected"));
    expect(button(t("plan.approve")).disabled).toBe(false);
    expect(button(t("plan.dryRun")).disabled).toBe(false);
    expect(button(t("plan.reject")).disabled).toBe(false);
    expect(button(t("common.close")).disabled).toBe(false);
  });

  it("draft 状态可批准；非 proposed/draft 且未批准时不可批准", () => {
    const draft = makePlan({ status: "draft" });
    const first = renderCard({ props: { plan: draft } });
    expect(screen.getByText(t("planStatus.draft"))).toBeTruthy();
    expect(button(t("plan.approve")).disabled).toBe(false);
    first.unmount();

    renderCard({ props: { plan: makePlan({ status: "verified" }) } });
    expect(screen.getByText(t("planStatus.verified"))).toBeTruthy();
    expect(button(t("plan.approve")).disabled).toBe(true);
    expect(button(t("plan.dryRun")).disabled).toBe(true);
  });

  it("已批准（approvedPlanHash 等于当前 planHash）：禁用批准/试运行并显示批准哈希", () => {
    const plan = makePlan();
    const { container } = renderCard({ props: { plan }, state: { approvedPlanHash: plan.planHash } });
    expect(screen.getByText(t("planStatus.approved"))).toBeTruthy();
    expect(button(t("plan.approve")).disabled).toBe(true);
    expect(button(t("plan.dryRun")).disabled).toBe(true);
    expect(container.textContent).toContain(t("plan.approved", { hash: plan.planHash.slice(0, 12) }));
  });

  it("旧授权哈希对不上当前计划：不视为已批准，点击后按当前 planHash 重新批准并执行", async () => {
    const plan = makePlan();
    mocks.executePlan.mockResolvedValue(makeResult());
    const { getState } = renderCard({ props: { plan }, state: { approvedPlanHash: "stale-hash-from-old-plan" } });
    expect(screen.getByText(t("planStatus.proposed"))).toBeTruthy();
    expect(button(t("plan.approve")).disabled).toBe(false);

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(mocks.executePlan).toHaveBeenCalledTimes(1));
    const [authorized] = executeCalls()[0]!;
    expect(authorized.status).toBe("approved");
    expect(authorized.authorization).toMatchObject({ kind: "exact-plan", planHash: plan.planHash });
    expect(authorized.authorization).toEqual(expect.objectContaining({ planHash: hashPlan(plan) }));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));
    expect(getState().approvedPlanHash).toBe(plan.planHash);
  });

  it("全局 busy 时批准/试运行/拒绝均禁用", () => {
    renderCard({ state: { busy: true } });
    expect(button(t("plan.approve")).disabled).toBe(true);
    expect(button(t("plan.dryRun")).disabled).toBe(true);
    expect(button(t("plan.reject")).disabled).toBe(true);
    expect(button(t("common.close")).disabled).toBe(false);
  });

  it("执行中：按钮变为执行中并禁用，重复点击不会二次调用 executePlan", async () => {
    const plan = makePlan();
    const pending = deferred<ExecutionResult>();
    mocks.executePlan.mockReturnValue(pending.promise);
    const { getState } = renderCard({ props: { plan } });
    const user = userEvent.setup();

    await user.click(button(t("plan.approve")));
    await waitFor(() => expect(mocks.executePlan).toHaveBeenCalledTimes(1));
    expect(button(t("plan.executing")).disabled).toBe(true);
    expect(button(t("plan.dryRun")).disabled).toBe(true);
    expect(button(t("plan.reject")).disabled).toBe(true);
    expect(button(t("common.close")).disabled).toBe(true);
    expect(getState().planExecution?.status).toBe("running");
    await user.click(button(t("plan.executing")));
    expect(mocks.executePlan).toHaveBeenCalledTimes(1);

    await act(async () => {
      pending.resolve(makeResult());
    });
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));
    expect(button(t("plan.approve")).disabled).toBe(true);
    expect(button(t("common.close")).disabled).toBe(false);
  });
});

describe("EditPlanCard 执行上下文与结果展示", () => {
  it("批准执行：组装上下文（settings token、本地服务、快照、隐私开关、指纹、scope、选区、beforeWrite）", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const index = makeIndex();
    const capabilities = { probe: true } as unknown as CapabilityMatrix;
    const scope: ScopeAuthorization = {
      kind: "task-scope",
      scopeId: "scope-1",
      documentId: plan.documentId,
      documentVersion: "doc-fp-v1:v1",
      allowedTools: ["format_text"],
      riskCeiling: "low",
      maxOperations: 3,
      maxChangedNodes: 3,
      expiresAt: "2099-01-01T00:00:00.000Z",
    };
    const selection = makeSelection();
    const turn = makeTurn();
    const readDocument = vi.fn(async () => turn);
    mocks.executePlan.mockResolvedValue(makeResult());
    const { getState } = renderCard({
      props: { plan, scope, selection, readDocument },
      state: {
        sessionTracker: tracker.tracker,
        documentIndex: index,
        capabilityMatrix: capabilities,
        conversationId: null,
        banner: { kind: "error", message: "旧提示" },
      },
    });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));

    const [authorized, ctx, options] = executeCalls()[0]!;
    expect(authorized.status).toBe("approved");
    expect(authorized.authorization).toMatchObject({ kind: "exact-plan", planHash: plan.planHash });
    expect(ctx.sessionTracker).toBe(tracker.tracker);
    expect(ctx.host).toBe(WORD_HOST);
    expect(ctx.capabilities).toBe(capabilities);
    expect(ctx.index).toBe(index);
    expect(ctx.selection).toBe(selection);
    expect(ctx.writeAllowed).toBe(true);
    expect(ctx.bridge).toEqual({ baseUrl: "http://bridge.test", token: "bridge-token" });
    expect(ctx.pdfAnalyzer).toEqual({ baseUrl: "http://pdf.test", token: "pdf-token" });
    expect(ctx.scope).toBe(scope);
    // gateway token 前后空白被 trim；快照地址取 store 里的 settings.gatewayUrl。
    expect(ctx.snapshot).toEqual({ baseUrl: "http://gateway.settings.test", token: "gw-token" });
    expect(ctx.expectedFingerprint).toBe(plan.expectedCurrentVersion);
    expect(ctx.persistSnapshots).toBe(false);
    expect(options.dryRun).toBe(false);
    expect(options.confirmedOperationIds).toBeUndefined();
    expect(typeof options.beforeWrite).toBe("function");

    await options.beforeWrite!();
    expect(readDocument).toHaveBeenCalledTimes(1);
    expect(mocks.validateChatPlan).toHaveBeenCalledWith(
      expect.objectContaining({ planId: plan.planId, status: "approved", authorization: expect.objectContaining({ planHash: plan.planHash }) }),
      turn,
      selection,
    );
    expect(getState().banner).toBeNull();
    // conversationId 为空：不写 IndexedDB。
    expect(mocks.appendOperation).not.toHaveBeenCalled();
  });

  it("传入 previewDocument 时优先用预览的 tracker/index；无 gateway token 时 snapshot 为 null，无 readDocument 时无 beforeWrite", async () => {
    const plan = makePlan();
    const preview = makeTurn();
    mocks.loadGatewayToken.mockReturnValue("   ");
    mocks.executePlan.mockResolvedValue(makeResult());
    const { getState } = renderCard({ props: { plan, previewDocument: preview }, state: { conversationId: null } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));

    const [, ctx, options] = executeCalls()[0]!;
    expect(ctx.sessionTracker).toBe(preview.tracker);
    expect(ctx.index).toBe(preview.index);
    expect(ctx.snapshot).toBeNull();
    expect(ctx.scope).toBeNull();
    expect(ctx.selection).toBeUndefined();
    expect(options.beforeWrite).toBeUndefined();
  });

  it("执行成功：展示结果/warnings/计数，写内存与 IndexedDB 操作记录，推进会话版本并通知重建索引", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    mocks.executePlan.mockResolvedValue(makeResult());
    const { container, getState } = renderCard({
      props: { plan, onDocumentChanged },
      state: { sessionTracker: tracker.tracker },
    });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));
    await waitFor(() => expect(mocks.appendOperation).toHaveBeenCalledTimes(1));
    await waitFor(() => expect(tracker.commitOwnChange).toHaveBeenCalledTimes(1));

    expect(getState().approvedPlanHash).toBe(plan.planHash);
    expect(getState().banner).toBeNull();
    expect(getState().planExecution).toMatchObject({
      status: "done",
      message: "1 个操作全部成功",
      appliedCount: 1,
      undoSteps: 3,
      warnings: ["format_text：上标与下标互斥，已忽略 subscript", t("plan.changeCounts", { changed: 1, already: 0 })],
      verificationFailures: [],
    });
    expect(getState().session?.officeDocumentId).toBe("C:/thesis.docx");
    expect(getState().session?.observedVersion).toBe("doc-fp-v1:v2");
    expect(onDocumentChanged).toHaveBeenCalledTimes(1);

    expect(getState().operationLog).toHaveLength(1);
    const entry = getState().operationLog[0]!;
    expect(entry.txId).toMatch(/^tx_/);
    expect(entry.startedAt).toMatch(/^\d{4}-\d{2}-\d{2}T/);
    expect(entry.finishedAt).toMatch(/^\d{4}-\d{2}-\d{2}T/);
    expect(entry).toMatchObject({
      planId: "plan-1",
      status: "Committed",
      operationCount: 1,
      undoSteps: 3,
      undoAvailable: true,
      snapshotId: "snapshot-abcdef123456",
      documentId: "C:/thesis.docx",
      documentVersion: "doc-fp-v1:v2",
      snapshotDocumentId: "C:/thesis.docx",
      verification: CLEAN_VERIFICATION,
      warnings: ["format_text: 上标与下标互斥，已忽略 subscript"],
      changedTargets: ["p_1"],
    });
    expect(entry.partialWrite).toBeUndefined();
    expect(entry.writeUncertain).toBeUndefined();

    const persisted = appendCalls()[0]![0];
    expect(persisted.sessionId).toBe("conv-1");
    expect(persisted.operation.txId).toMatch(/^tx_/);
    expect(persisted.operation).toMatchObject({
      planId: "plan-1",
      status: "Committed",
      operationCount: 1,
      undoSteps: 3,
      snapshotId: "snapshot-abcdef123456",
      snapshotDocumentId: "C:/thesis.docx",
      documentId: "C:/thesis.docx",
      documentVersion: "doc-fp-v1:v2",
      warnings: ["format_text: 上标与下标互斥，已忽略 subscript"],
      verificationPassed: true,
      changedTargets: ["p_1"],
    });
    expect(persisted.operation).not.toHaveProperty("partialWrite");
    expect(persisted.operation).not.toHaveProperty("writeUncertain");
    expect(persisted.operation).not.toHaveProperty("verification");

    expect(screen.getByText(t("planStatus.verified"))).toBeTruthy();
    expect(screen.getByText(t("plan.approved", { hash: plan.planHash.slice(0, 12) }))).toBeTruthy();
    expect(container.textContent).toContain("1 个操作全部成功");
    expect(container.textContent).toContain(t("plan.appliedCount", { n: 1 }));
    expect(container.textContent).toContain(t("plan.warnTitle"));
    expect(container.textContent).toContain("format_text：上标与下标互斥，已忽略 subscript");
    expect(container.textContent).toContain(t("plan.changeCounts", { changed: 1, already: 0 }));
  });

  it("操作记录落库失败不阻断执行结果、会话推进与索引重建", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    mocks.executePlan.mockResolvedValue(makeResult());
    mocks.appendOperation.mockRejectedValue(new Error("IndexedDB 配额耗尽"));
    const { getState } = renderCard({ props: { plan, onDocumentChanged }, state: { sessionTracker: tracker.tracker } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));
    await waitFor(() => expect(mocks.appendOperation).toHaveBeenCalledTimes(1));
    await waitFor(() => expect(tracker.commitOwnChange).toHaveBeenCalledTimes(1));
    expect(onDocumentChanged).toHaveBeenCalledTimes(1);
    expect(getState().operationLog).toHaveLength(1);
    expect(screen.getByText(t("planStatus.verified"))).toBeTruthy();
  });
});

describe("EditPlanCard 失败、部分写入与试运行", () => {
  it("部分失败 + 状态未知 + 校验失败：结果横幅、操作记录与落库都如实反映", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    const failedVerification: VerificationResult = {
      passed: false,
      level: "content",
      checks: [
        { name: "text", expected: "新", actual: "旧", passed: false },
        { name: "length", expected: 1, actual: 1, passed: true },
      ],
      warnings: ["校验警告"],
      rollbackRecommended: true,
    };
    const result: ExecutionResult = {
      ok: false,
      applied: 1,
      total: 2,
      message: "1 个成功，1 个失败",
      stoppedAt: "op-2",
      undoSteps: 2,
      snapshotId: "snap-partial",
      results: [
        {
          operationId: "op-1",
          tool: "format_text",
          ok: true,
          durationMs: 5,
          warnings: ["字体缺失，已回退"],
          changeCounts: { changed: 1, already: 0 },
          changedTargets: ["p_1"],
        },
        {
          operationId: "op-2",
          tool: "replace_text",
          ok: false,
          error: { code: "ReadbackMismatch", message: "读回不一致" },
          durationMs: 7,
          warnings: ["读回不一致"],
          partial: true,
          writeUncertain: true,
          changedTargets: ["p_2", "p_1"],
          verification: failedVerification,
        },
      ],
    };
    mocks.executePlan.mockResolvedValue(result);
    const { container, getState } = renderCard({ props: { plan, onDocumentChanged }, state: { sessionTracker: tracker.tracker } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("failed"));
    await waitFor(() => expect(mocks.appendOperation).toHaveBeenCalledTimes(1));

    expect(getState().planExecution).toMatchObject({
      status: "failed",
      message: "1 个成功，1 个失败",
      appliedCount: 1,
      undoSteps: 2,
      warnings: [
        "format_text：字体缺失，已回退",
        "replace_text：读回不一致",
        t("log.partialWrite"),
        t("log.writeUncertain"),
      ],
      verificationFailures: ["replace_text: text expected=\"新\" actual=\"旧\""],
    });
    // 失败时不能推进“自身修改”版本，但 session/set 仍要刷新；有实际写入所以要重建索引。
    expect(tracker.commitOwnChange).not.toHaveBeenCalled();
    expect(onDocumentChanged).toHaveBeenCalledTimes(1);
    expect(getState().session?.officeDocumentId).toBe("C:/thesis.docx");

    const entry = getState().operationLog[0]!;
    expect(entry).toMatchObject({
      planId: "plan-1",
      status: "Reconciling",
      operationCount: 1,
      undoSteps: 2,
      undoAvailable: true,
      snapshotId: "snap-partial",
      snapshotDocumentId: "C:/thesis.docx",
      documentId: "C:/thesis.docx",
      documentVersion: "doc-fp-v1:v2",
      warnings: ["format_text: 字体缺失，已回退", "replace_text: 读回不一致"],
      partialWrite: true,
      writeUncertain: true,
      changedTargets: ["p_1", "p_2"],
    });
    expect(entry.verification).toMatchObject({ passed: false, level: "content", warnings: ["校验警告"], rollbackRecommended: true });
    expect(entry.verification?.checks).toHaveLength(2);

    const persisted = appendCalls()[0]![0];
    expect(persisted.operation).toMatchObject({
      status: "Reconciling",
      operationCount: 1,
      undoSteps: 2,
      partialWrite: true,
      writeUncertain: true,
      verificationPassed: false,
      changedTargets: ["p_1", "p_2"],
      snapshotDocumentId: "C:/thesis.docx",
    });

    expect(screen.getByText(t("planStatus.failed"))).toBeTruthy();
    expect(container.textContent).toContain("1 个成功，1 个失败");
    expect(container.textContent).toContain(t("plan.appliedCount", { n: 1 }));
    expect(container.textContent).toContain(t("plan.verifyFailedTitle"));
    expect(container.textContent).toContain("replace_text: text expected=\"新\" actual=\"旧\"");
    expect(container.textContent).toContain(t("plan.warnTitle"));
    expect(container.textContent).toContain(t("log.partialWrite"));
    expect(container.textContent).toContain(t("log.writeUncertain"));
  });

  it("失败且 undoSteps=0：状态显示“状态未知”、不显示已应用数，记录为 Failed 且不可撤销", async () => {
    const plan = makePlan({ status: "proposed" });
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    mocks.executePlan.mockResolvedValue({
      ok: false,
      applied: 0,
      total: 2,
      results: [],
      stoppedAt: null,
      message: "写入前被拒绝",
      undoSteps: 0,
      snapshotId: null,
    } as ExecutionResult);
    const { container, getState } = renderCard({ props: { plan, onDocumentChanged }, state: { sessionTracker: tracker.tracker } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.message).toBe("写入前被拒绝"));
    await waitFor(() => expect(mocks.appendOperation).toHaveBeenCalledTimes(1));

    expect(getState().planExecution).toMatchObject({ status: "failed", message: "写入前被拒绝", undoSteps: 0, warnings: [], verificationFailures: [] });
    expect(getState().planExecution?.appliedCount).toBeUndefined();
    expect(container.textContent).not.toContain(t("plan.appliedCount", { n: 0 }));
    expect(screen.getByText(t("planStatus.unknown"))).toBeTruthy();
    expect(tracker.commitOwnChange).not.toHaveBeenCalled();
    expect(onDocumentChanged).not.toHaveBeenCalled();

    const entry = getState().operationLog[0]!;
    expect(entry).toMatchObject({ status: "Failed", operationCount: 1, undoSteps: 0, undoAvailable: false });
    expect(entry.snapshotId).toBeUndefined();
    expect(entry.snapshotDocumentId).toBeUndefined();
    expect(entry.verification).toBeUndefined();
    expect(entry.warnings).toBeUndefined();
    expect(entry.changedTargets).toBeUndefined();
    const persisted = appendCalls()[0]![0];
    expect(persisted.operation).toMatchObject({ status: "Failed", operationCount: 1, undoSteps: 0 });
    expect(persisted.operation).not.toHaveProperty("snapshotId");
    expect(persisted.operation).not.toHaveProperty("verificationPassed");
    expect(persisted.operation).not.toHaveProperty("warnings");
  });

  it("executePlan 抛错：不写操作记录，结果失败并展示错误信息", async () => {
    const plan = makePlan();
    mocks.executePlan.mockRejectedValue(new Error("网关连接中断"));
    const { container, getState } = renderCard({ props: { plan } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("failed"));
    expect(getState().planExecution?.message).toBe("网关连接中断");
    expect(getState().operationLog).toEqual([]);
    expect(mocks.appendOperation).not.toHaveBeenCalled();
    expect(container.textContent).toContain("网关连接中断");
    expect(button(t("plan.approve")).disabled).toBe(true);
  });

  it("试运行：不批准、不落记录、不推进会话、不重建索引，并展示预览计数", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    const dryResult: ExecutionResult = {
      ok: true,
      applied: 2,
      total: 2,
      message: "试运行完成",
      stoppedAt: null,
      undoSteps: 0,
      snapshotId: null,
      results: [
        {
          operationId: "op-1",
          tool: "format_text",
          ok: true,
          durationMs: 0,
          undoSteps: 0,
          warnings: ["上标与下标互斥，已忽略 subscript"],
          changeCounts: { changed: 2, already: 1 },
        },
      ],
    };
    mocks.executePlan.mockResolvedValue(dryResult);
    const { container, getState } = renderCard({
      props: { plan, undoAvailable: true, onDocumentChanged },
      state: { sessionTracker: tracker.tracker, banner: { kind: "error", message: "旧提示" } },
    });

    await userEvent.setup().click(button(t("plan.dryRun")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));

    const [, , options] = executeCalls()[0]!;
    expect(options.dryRun).toBe(true);
    expect(getState().approvedPlanHash).toBeNull();
    expect(getState().banner).toBeNull();
    expect(getState().operationLog).toEqual([]);
    expect(mocks.appendOperation).not.toHaveBeenCalled();
    expect(tracker.commitOwnChange).not.toHaveBeenCalled();
    expect(onDocumentChanged).not.toHaveBeenCalled();
    expect(getState().session).toBeNull();
    expect(getState().planExecution).toMatchObject({
      status: "done",
      message: "试运行完成",
      appliedCount: 2,
      undoSteps: 0,
      warnings: [
        "format_text：上标与下标互斥，已忽略 subscript",
        t("plan.previewCounts", { changed: 2, already: 1 }),
      ],
      verificationFailures: [],
    });
    expect(container.textContent).toContain("试运行完成");
    expect(container.textContent).toContain(t("plan.previewCounts", { changed: 2, already: 1 }));
    // 试运行没有批准，状态徽章仍是待批准；也不显示“撤销本次执行”。
    expect(screen.getByText(t("planStatus.proposed"))).toBeTruthy();
    expect(queryButton(t("plan.undoRun"))).toBeNull();
  });

  it("ok 但 applied=0：用 alreadyVerified 文案提示，不落记录、不推进会话、不重建索引", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    mocks.executePlan.mockResolvedValue({
      ok: true,
      applied: 0,
      total: 1,
      message: "没有需要修改的内容",
      stoppedAt: null,
      undoSteps: 0,
      results: [
        {
          operationId: "op-1",
          tool: "format_text",
          ok: true,
          durationMs: 0,
          undoSteps: 0,
          changeCounts: { changed: 0, already: 1 },
        },
      ],
    } as ExecutionResult);
    const { container, getState } = renderCard({ props: { plan, onDocumentChanged }, state: { sessionTracker: tracker.tracker } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));

    expect(getState().planExecution).toMatchObject({
      status: "done",
      message: t("plan.alreadyVerified"),
      appliedCount: 0,
      undoSteps: 0,
      warnings: [t("plan.changeCounts", { changed: 0, already: 1 })],
    });
    expect(container.textContent).toContain(t("plan.alreadyVerified"));
    expect(getState().operationLog).toEqual([]);
    expect(mocks.appendOperation).not.toHaveBeenCalled();
    expect(tracker.commitOwnChange).not.toHaveBeenCalled();
    expect(onDocumentChanged).not.toHaveBeenCalled();
    expect(getState().session).toBeNull();
    expect(screen.getByText(t("planStatus.verified"))).toBeTruthy();
  });
});

describe("EditPlanCard 高风险二次确认", () => {
  const HIGH_RISK: ExecutionResult = {
    ok: false,
    applied: 0,
    total: 1,
    results: [],
    stoppedAt: "op-del",
    message: "有 1 个高风险操作需要你单独确认后才能执行，本次未做任何修改：delete_range（p_3、p_4）",
    requiresConfirmation: [
      { operationId: "op-del", tool: "delete_range", reason: "删除不可逆", targets: ["p_3", "p_4"] },
    ],
  };

  it("确认前不写任何记录；确认后带 confirmedOperationIds 重跑同一条执行路径并只落一条记录", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    const second = deferred<ExecutionResult>();
    mocks.executePlan.mockResolvedValueOnce(HIGH_RISK).mockReturnValueOnce(second.promise);
    const { container, getState } = renderCard({ props: { plan, onDocumentChanged }, state: { sessionTracker: tracker.tracker } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(mocks.executePlan).toHaveBeenCalledTimes(2));

    // 确认框必须列出解析后的工具与目标，供用户核对删的是哪儿。
    expect(confirmMock).toHaveBeenCalledTimes(1);
    expect(confirmMock).toHaveBeenCalledWith(
      t("plan.highRiskConfirm", {
        count: 1,
        items: t("plan.highRiskItem", { tool: "delete_range", targets: "p_3、p_4" }),
      }),
    );
    const calls = executeCalls();
    expect(calls[0]![2].confirmedOperationIds).toBeUndefined();
    expect(calls[1]![2]).toMatchObject({ dryRun: false, confirmedOperationIds: ["op-del"] });
    expect(calls[1]![0].planHash).toBe(calls[0]![0].planHash);
    expect(calls[1]![0].authorization).toMatchObject({ kind: "exact-plan", planHash: plan.planHash });
    // 第二次调用尚未返回：此时一个字节都还没写，绝不能出现操作记录或持久化。
    expect(getState().planExecution?.status).toBe("running");
    expect(getState().operationLog).toEqual([]);
    expect(mocks.appendOperation).not.toHaveBeenCalled();
    expect(tracker.commitOwnChange).not.toHaveBeenCalled();
    expect(onDocumentChanged).not.toHaveBeenCalled();

    await act(async () => {
      second.resolve(makeResult());
    });
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));
    await waitFor(() => expect(mocks.appendOperation).toHaveBeenCalledTimes(1));
    expect(getState().operationLog).toHaveLength(1);
    expect(getState().operationLog[0]?.status).toBe("Committed");
    expect(tracker.commitOwnChange).toHaveBeenCalledTimes(1);
    expect(onDocumentChanged).toHaveBeenCalledTimes(1);
    expect(container.textContent).toContain("1 个操作全部成功");
    expect(confirmMock).toHaveBeenCalledTimes(1);
  });

  it("用户拒绝高风险确认：不执行、不写记录，并如实说明文档未被修改", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onDocumentChanged = vi.fn();
    confirmMock.mockReturnValue(false);
    mocks.executePlan.mockResolvedValueOnce(HIGH_RISK);
    const { container, getState } = renderCard({ props: { plan, onDocumentChanged }, state: { sessionTracker: tracker.tracker } });

    await userEvent.setup().click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.message).toBe(t("plan.highRiskCancelled")));

    expect(confirmMock).toHaveBeenCalledTimes(1);
    expect(mocks.executePlan).toHaveBeenCalledTimes(1);
    expect(getState().operationLog).toEqual([]);
    expect(mocks.appendOperation).not.toHaveBeenCalled();
    expect(tracker.commitOwnChange).not.toHaveBeenCalled();
    expect(onDocumentChanged).not.toHaveBeenCalled();
    expect(getState().planExecution).toEqual({ status: "failed", message: t("plan.highRiskCancelled") });
    // 批准动作发生在执行之前，所以 approvedPlanHash 仍记录了本次批准。
    expect(getState().approvedPlanHash).toBe(plan.planHash);
    expect(container.textContent).toContain(t("plan.highRiskCancelled"));
    expect(screen.getByText(t("planStatus.failed"))).toBeTruthy();
  });
});

describe("EditPlanCard 撤销本次执行", () => {
  it("执行成功后显示撤销入口：按实际 undoSteps 调用 undoDocument 并展示已撤销、刷新会话版本", async () => {
    const plan = makePlan();
    const tracker = makeTracker();
    const onAfterUndo = vi.fn();
    mocks.executePlan.mockResolvedValue(makeResult({ applied: 2, undoSteps: 5 }));
    mocks.undoDocument.mockResolvedValue({ ok: true, times: 5, requested: 5, truncated: false });
    const { container, getState } = renderCard({
      props: { plan, undoAvailable: true, onAfterUndo },
      state: { sessionTracker: tracker.tracker },
    });
    const user = userEvent.setup();

    await user.click(button(t("plan.approve")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("done"));
    const undoButton = button(t("plan.undoRun"));
    expect(undoButton.disabled).toBe(false);

    await user.click(undoButton);
    await waitFor(() => expect(getState().planExecution?.status).toBe("idle"));
    expect(mocks.undoDocument).toHaveBeenCalledWith(5);
    expect(getState().planExecution).toEqual({ status: "idle", message: t("log.undoDone", { n: 5 }) });
    expect(onAfterUndo).toHaveBeenCalledTimes(1);
    expect(container.textContent).toContain(t("log.undoDone", { n: 5 }));
    expect(screen.getByText(t("planStatus.rolled_back"))).toBeTruthy();
    expect(queryButton(t("plan.undoRun"))).toBeNull();
  });

  it("只撤销了一部分（truncated）：显示部分撤销提示且状态保持已验证", async () => {
    const plan = makePlan();
    const onAfterUndo = vi.fn();
    mocks.undoDocument.mockResolvedValue({ ok: true, times: 2, requested: 4, truncated: true });
    const { container, getState } = renderCard({
      props: { plan, undoAvailable: true, onAfterUndo },
      state: {
        approvedPlanHash: plan.planHash,
        planExecution: { status: "done", message: "执行成功", appliedCount: 2, undoSteps: 4 },
      },
    });

    await userEvent.setup().click(button(t("plan.undoRun")));
    await waitFor(() => expect(getState().planExecution?.message).toBe(t("log.undoPartial", { done: 2, requested: 4 })));
    expect(mocks.undoDocument).toHaveBeenCalledWith(4);
    expect(getState().planExecution).toEqual({ status: "done", message: t("log.undoPartial", { done: 2, requested: 4 }) });
    expect(onAfterUndo).toHaveBeenCalledTimes(1);
    expect(container.textContent).toContain(t("log.undoPartial", { done: 2, requested: 4 }));
    expect(screen.getByText(t("planStatus.verified"))).toBeTruthy();
  });

  it("undoDocument 返回 ok=false：如实显示无可撤销内容并回调刷新", async () => {
    const plan = makePlan();
    const onAfterUndo = vi.fn();
    mocks.undoDocument.mockResolvedValue({ ok: false, times: 0, requested: 3, truncated: true });
    const { container, getState } = renderCard({
      props: { plan, undoAvailable: true, onAfterUndo },
      state: {
        approvedPlanHash: plan.planHash,
        planExecution: { status: "done", message: "执行成功", appliedCount: 1, undoSteps: 3 },
      },
    });

    await userEvent.setup().click(button(t("plan.undoRun")));
    await waitFor(() => expect(getState().planExecution?.message).toBe(t("log.undoNothing")));
    expect(mocks.undoDocument).toHaveBeenCalledWith(3);
    expect(getState().planExecution).toEqual({ status: "done", message: t("log.undoNothing") });
    expect(onAfterUndo).toHaveBeenCalledTimes(1);
    expect(container.textContent).toContain(t("log.undoNothing"));
  });

  it("undoDocument 抛错：显示撤销失败，不回调刷新", async () => {
    const plan = makePlan();
    const onAfterUndo = vi.fn();
    mocks.undoDocument.mockRejectedValue(new Error("Word 忙"));
    const { container, getState } = renderCard({
      props: { plan, undoAvailable: true, onAfterUndo },
      state: {
        approvedPlanHash: plan.planHash,
        planExecution: { status: "done", message: "执行成功", appliedCount: 1, undoSteps: 3 },
      },
    });

    await userEvent.setup().click(button(t("plan.undoRun")));
    await waitFor(() => expect(getState().planExecution?.status).toBe("failed"));
    expect(getState().planExecution?.message).toBe(t("log.undoFailed", { message: "Word 忙" }));
    expect(onAfterUndo).not.toHaveBeenCalled();
    expect(container.textContent).toContain(t("log.undoFailed", { message: "Word 忙" }));
    expect(screen.getByText(t("planStatus.failed"))).toBeTruthy();
  });

  it("未探测到撤销能力或没有可回退步数时不显示撤销入口", () => {
    const plan = makePlan();
    const execution = { status: "done" as const, message: "执行成功", undoSteps: 3 };
    const view = renderCard({ props: { plan, undoAvailable: false }, state: { approvedPlanHash: plan.planHash, planExecution: execution } });
    expect(queryButton(t("plan.undoRun"))).toBeNull();
    view.unmount();
    renderCard({ props: { plan, undoAvailable: true }, state: { approvedPlanHash: plan.planHash, planExecution: { ...execution, undoSteps: 0 } } });
    expect(queryButton(t("plan.undoRun"))).toBeNull();
  });
});

describe("EditPlanCard 展示细节与本地交互", () => {
  it("有预览文档时展示目标段落摘要与修改对照", () => {
    const turn = makeTurn();
    const plan = makePlan({
      operations: [
        {
          operationId: "op-1",
          tool: "replace_text",
          arguments: { anchorId: "p_1", text: "新摘要" },
          description: "替换摘要",
          expectedEffects: ["摘要更新"],
          mutating: true,
        },
      ],
    });
    renderCard({ props: { plan, previewDocument: turn } });
    expect(screen.getByText(t("plan.targetParagraphs", { n: 1 }))).toBeTruthy();
    expect(screen.getAllByText("原摘要").length).toBeGreaterThan(0);
    expect(screen.getAllByText("新摘要").length).toBeGreaterThan(0);
  });

  it("保护区域未知与已知为空分开显示", () => {
    const knownEmpty = renderCard({ props: { plan: makePlan({ protectedRegions: [], protectedRegionsKnown: true }) } });
    expect(knownEmpty.container.textContent).toContain(t("common.none"));
    expect(knownEmpty.container.textContent).not.toContain(t("plan.protectedUnknown"));
    knownEmpty.unmount();
    const unknown = renderCard({ props: { plan: makePlan({ protectedRegions: [], protectedRegionsKnown: false }) } });
    expect(unknown.container.textContent).toContain(t("plan.protectedUnknown"));
  });

  it("拒绝或关闭会清空待批准计划与执行现场", async () => {
    const user = userEvent.setup();
    const state: Partial<AppState> = { pendingPlan: makePlan(), approvedPlanHash: "old-hash", planExecution: { status: "done", message: "旧结果" } };
    const first = renderCard({ state });
    await user.click(button(t("plan.reject")));
    expect(first.getState().pendingPlan).toBeNull();
    expect(first.getState().approvedPlanHash).toBeNull();
    expect(first.getState().planExecution).toBeNull();
    first.unmount();

    const second = renderCard({ state });
    await user.click(button(t("common.close")));
    expect(second.getState().pendingPlan).toBeNull();
    expect(second.getState().approvedPlanHash).toBeNull();
    expect(second.getState().planExecution).toBeNull();
  });

  it("任务授权按钮按 scopeActive 显隐并回调", async () => {
    const onAuthorizeTask = vi.fn();
    const onRevokeTask = vi.fn();
    const user = userEvent.setup();
    const first = renderCard({ props: { onAuthorizeTask, onRevokeTask } });
    expect(queryButton(t("plan.revokeTask"))).toBeNull();
    await user.click(button(t("plan.authorizeTask")));
    expect(onAuthorizeTask).toHaveBeenCalledTimes(1);
    first.unmount();

    renderCard({ props: { onAuthorizeTask, onRevokeTask, scopeActive: true } });
    expect(queryButton(t("plan.authorizeTask"))).toBeNull();
    await user.click(button(t("plan.revokeTask")));
    expect(onRevokeTask).toHaveBeenCalledTimes(1);
  });
});
