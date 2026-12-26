import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { approvePlan, buildEditPlan } from "@word-agent/engine";
import type { ToolSpec } from "@word-agent/protocol";
import { getToolSpec } from "@word-agent/tools";
import { executePlan } from "./planExecutor.js";
import type { ToolExecutionContext } from "./toolExecutor.js";

/**
 * P0-4 的端到端证据：真实 addin executePlan → 真实 toolExecutor → 真实 BridgeClient
 * （只把网络换成受控 fetch）+ 假 Office.js。
 *
 * 覆盖三条必须分清的失败路径：
 * 1. Bridge 返回部分生效（ok=false, applied=2, rejected 非空）
 *    → 已确认写入的 2 步与之前成功的步骤一起回滚，且只计一次；
 * 2. 服务端 ComTimeout（504 + requiresReconcile）/ 客户端等待超时（requestJson Timeout）
 *    → 没有已确认写入：writeUncertain=true、undoSteps=0，不猜撤销、不自动回滚，提示核对；
 * 3. 服务端明确 applied=0（文档只读/全部越界）
 *    → 确定没写：不是未知，照常回滚之前成功的步骤。
 *
 * 这些断言故意走完整链路而不是只测 tryComParagraphLayout：否则「工具层带了 data、
 * 引擎却没读」或「引擎读了、addin 没写」这类断线仍然会被漏掉。
 */

const SESSION = {
  sessionId: "s1",
  officeDocumentId: "d1",
  documentHash: "v1",
  baseVersion: "v1",
  expectedCurrentVersion: "v1",
  observedVersion: "v1",
  readOnly: false,
  fullName: "t.docx",
  lastValidatedAt: "2026-12-03T00:00:00Z",
};

/** 假 Word 的 document.undo 调用记录（记录 times）。 */
const undoCalls: number[] = [];
const sharedFontState = { bold: false, italic: false, superscript: false, subscript: false };

function makeOfficeContext(insertedText = "") {
  const fontState = sharedFontState;
  const font = {
    get bold() { return fontState.bold; },
    set bold(v: boolean) { fontState.bold = v; },
    get italic() { return fontState.italic; },
    set italic(v: boolean) { fontState.italic = v; },
    get superscript() { return fontState.superscript; },
    set superscript(v: boolean) { fontState.superscript = v; },
    get subscript() { return fontState.subscript; },
    set subscript(v: boolean) { fontState.subscript = v; },
    name: "Calibri",
    size: 11,
    color: "#000000",
    underline: "None",
    highlightColor: "NoColor",
    load: () => undefined,
  };
  const range = {
    text: "正文",
    font,
    insertText: () => ({ text: insertedText, load: () => undefined }),
    select: () => undefined,
    load: () => undefined,
  };
  const paragraph = { text: "正文", style: "Normal", font, getRange: () => range, load: () => undefined };
  return {
    document: {
      body: { paragraphs: { items: [paragraph], load: () => undefined }, getRange: () => range },
      getSelection: () => range,
      undo: (times?: number) => {
        undoCalls.push(times ?? 1);
        return { value: true };
      },
      redo: () => ({ value: true }),
    },
    sync: async () => undefined,
  };
}

function ctx(overrides: Partial<ToolExecutionContext> = {}): ToolExecutionContext {
  return {
    sessionTracker: { refresh: async () => ({}), current: SESSION } as never,
    host: { host: "Word", platform: "PC", officeVersion: "16.0", fullName: "t.docx", readOnly: false } as never,
    capabilities: null,
    index: null,
    writeAllowed: true,
    bridge: { baseUrl: "http://127.0.0.1:5181", token: "bridge-token" },
    ...overrides,
  };
}

/** 先成功执行一个 format_text（1 个撤销步），再执行一次 COM 排版。 */
function rollbackPlan() {
  const specs = new Map<string, ToolSpec>();
  for (const name of ["format_text", "set_paragraph_layout"]) specs.set(name, getToolSpec(name)!);
  const built = buildEditPlan({
    documentId: "d1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "COM 排版回滚与结果未知",
    calls: [
      { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
      {
        id: "c2",
        name: "set_paragraph_layout",
        arguments: '{"anchorIds":["p_0","p_1","p_2"],"layout":{"keepWithNext":true}}',
      },
    ],
    specs,
    protectedRegionsKnown: true,
  });
  return { plan: approvePlan(built), specs };
}

interface FormatCall {
  url: string;
  body: {
    paragraphFormat?: Array<{ paragraphIndex: number; keepWithNext?: boolean }>;
    operationKey?: string;
  };
}

function stubFetch(handler: (call: FormatCall) => Promise<Response> | Response) {
  const calls: FormatCall[] = [];
  const fetchMock = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const body = init?.body ? JSON.parse(String(init.body)) : undefined;
    const call = { url: String(input), body };
    calls.push(call);
    return handler(call);
  });
  vi.stubGlobal("fetch", fetchMock);
  return { calls, fetchMock };
}

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });
}

beforeEach(() => {
  undoCalls.length = 0;
  sharedFontState.bold = false;
  sharedFontState.italic = false;
  sharedFontState.superscript = false;
  sharedFontState.subscript = false;
  vi.stubGlobal("Word", {
    run: async (batch: (context: unknown) => Promise<unknown>) => batch(makeOfficeContext()),
  });
});

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe("COM 排版部分生效（PartialFormat）", () => {
  it("请求使用 1 基段落下标；已确认写入的 applied 步与前一步一起只回滚一次", async () => {
    const { calls } = stubFetch(() =>
      jsonResponse({
        ok: false,
        applied: 2,
        changedNodes: ["p_1", "p_2"],
        rejected: [{ target: "p_3", reason: "段落索引越界（文档共 2 段）" }],
      }),
    );
    const { plan } = rollbackPlan();
    const result = await executePlan(plan, ctx());

    expect(calls).toHaveLength(1);
    expect(calls[0]?.url).toContain("/doc/format");
    // p_0/p_1/p_2 是 0 基锚点；Bridge FormatCommand 用 Paragraphs.Item（1 基）→ 必须发 1/2/3。
    expect(calls[0]?.body.paragraphFormat).toEqual([
      { paragraphIndex: 1, keepWithNext: true },
      { paragraphIndex: 2, keepWithNext: true },
      { paragraphIndex: 3, keepWithNext: true },
    ]);

    expect(result.ok).toBe(false);
    expect(result.results[0]).toMatchObject({ ok: true, undoSteps: 1 });
    expect(result.results[1]).toMatchObject({
      ok: false,
      partial: true,
      writeUncertain: false,
      requiresReconcile: true,
      undoSteps: 2,
    });
    expect(result.results[1]?.error?.code).toBe("AdapterFailure");
    expect(result.results[1]?.error?.requiresReconcile).toBe(true);
    expect(result.results[1]?.error?.detail).toMatchObject({
      code: "PartialFormat",
      applied: 2,
      rejected: [{ target: "p_3", reason: "段落索引越界（文档共 2 段）" }],
    });
    expect(result.results[1]?.changedTargets).toEqual(["p_0", "p_1", "p_2"]);

    // 前一步成功 1 步 + 这一次已确认写入 2 步 = 3 步；只调用一次撤销。
    // 之前：失败结果里的 undoSteps 不进回滚（只退 1 步）或被重复计（退 5 步）。
    expect(undoCalls).toEqual([3]);
    expect(result.applied).toBe(2);
    expect(result.message).toContain("这一步已经写入了 2 处，已计入回滚");
    expect(result.message).toContain("文档已回到执行前状态");
  });

  it("只有当前操作（无前序步骤）部分生效时，按 applied 回滚且不当作未知", async () => {
    const specs = new Map<string, ToolSpec>([["set_paragraph_layout", getToolSpec("set_paragraph_layout")!]]);
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "单步 COM 排版部分生效",
      calls: [
        {
          id: "c1",
          name: "set_paragraph_layout",
          arguments: '{"anchorIds":["p_0","p_1"],"layout":{"pageBreakBefore":true}}',
        },
      ],
      specs,
      protectedRegionsKnown: true,
    });
    stubFetch(() =>
      jsonResponse({ ok: false, applied: 1, rejected: [{ target: "p_2", reason: "越界" }] }),
    );
    const result = await executePlan(approvePlan(built), ctx());

    expect(result.ok).toBe(false);
    expect(result.results[0]).toMatchObject({ ok: false, partial: true, writeUncertain: false, undoSteps: 1 });
    expect(undoCalls).toEqual([1]);
    expect(result.applied).toBe(1);
    expect(result.message).toContain("这一步已经写入了 1 处，已计入回滚");
    expect(result.message).toContain("文档已回到执行前状态");
  });
});

describe("COM 超时 / 结果未知：不猜撤销步数，只提示核对", () => {
  it("服务端 ComTimeout（504 + requiresReconcile）：writeUncertain、undoSteps:0，一次撤销都不发", async () => {
    const { calls } = stubFetch(() =>
      jsonResponse(
        {
          code: "ComTimeout",
          message: "COM 调用在客户端等待上限内未返回。这不代表操作失败：Word 可能仍在执行。",
          requiresReconcile: true,
          detail: { timeoutMs: 20000, pendingCount: 1 },
        },
        504,
      ),
    );
    const { plan } = rollbackPlan();
    const result = await executePlan(plan, ctx());

    // 即便服务端超时，也先确认请求确实按 1 基下标发出。
    expect(calls[0]?.body.paragraphFormat?.map((item) => item.paragraphIndex)).toEqual([1, 2, 3]);

    expect(result.ok).toBe(false);
    expect(result.undoSteps).toBe(0);
    // 前一步成功 1 次 + 结果未知的这一步按「可能已写」计入 applied。
    expect(result.applied).toBe(2);
    // 未知的一步可能已/仍在写入：撤销栈无法跳过它，不能自动退（会误伤前一步或用户编辑）。
    expect(undoCalls).toEqual([]);

    expect(result.results[1]).toMatchObject({
      ok: false,
      writeUncertain: true,
      partial: false,
      requiresReconcile: true,
      undoSteps: 0,
    });
    expect(result.results[1]?.error?.code).toBe("UnknownResult");
    expect(result.results[1]?.error?.requiresReconcile).toBe(true);
    expect(result.results[1]?.error?.detail).toEqual({
      code: "ComTimeout",
      bridgeDetail: { timeoutMs: 20000, pendingCount: 1 },
    });
    expect(result.results[1]?.changedTargets).toEqual(["p_0", "p_1", "p_2"]);
    expect(result.message).toContain("核对");
    expect(result.message).toContain("未自动撤销");
    expect(result.message).not.toContain("文档已回到执行前状态");
  });

  it("客户端等待超时（requestJson Timeout）：同样 writeUncertain、不猜撤销", async () => {
    vi.useFakeTimers();
    let markFetchCalled!: () => void;
    const fetchCalled = new Promise<void>((resolve) => {
      markFetchCalled = resolve;
    });
    vi.stubGlobal(
      "fetch",
      vi.fn((_input: RequestInfo | URL, init?: RequestInit) => {
        markFetchCalled();
        return new Promise<Response>((_resolve, reject) => {
          init?.signal?.addEventListener("abort", () =>
            reject(new DOMException("The operation was aborted.", "AbortError")),
          );
        });
      }),
    );
    const { plan } = rollbackPlan();
    const pending = executePlan(plan, ctx());
    await fetchCalled;
    // BridgeClient.format 的请求超时是 30s；到点后 requestJson 中止 fetch 并抛 Timeout。
    await vi.advanceTimersByTimeAsync(30_000);
    const result = await pending;

    expect(result.ok).toBe(false);
    expect(result.undoSteps).toBe(0);
    expect(undoCalls).toEqual([]);
    expect(result.results[1]).toMatchObject({
      ok: false,
      writeUncertain: true,
      partial: false,
      requiresReconcile: true,
      undoSteps: 0,
    });
    expect(result.results[1]?.error?.code).toBe("Timeout");
    expect(result.results[1]?.error?.requiresReconcile).toBe(true);
    expect(result.results[1]?.error?.detail).toMatchObject({ code: "Timeout" });
    expect(result.message).toContain("核对");
    expect(result.message).not.toContain("文档已回到执行前状态");
  });

  it("服务端 500（写入后读回指纹等步骤仍可能抛错）：按结果未知处理，不猜撤销", async () => {
    stubFetch(() => jsonResponse({ code: "Internal", message: "读回文档指纹失败" }, 500));
    const { plan } = rollbackPlan();
    const result = await executePlan(plan, ctx());

    expect(result.ok).toBe(false);
    expect(result.undoSteps).toBe(0);
    expect(undoCalls).toEqual([]);
    expect(result.results[1]).toMatchObject({
      ok: false,
      writeUncertain: true,
      requiresReconcile: true,
      undoSteps: 0,
    });
    expect(result.results[1]?.error?.code).toBe("UnknownResult");
    expect(result.results[1]?.error?.detail).toMatchObject({ code: "Internal" });
    expect(result.message).toContain("核对");
  });
});

describe("服务端明确拒绝且 applied=0：确定没写，不算结果未知", () => {
  it("只读文档被拒绝（ok=false, applied=0, rejected 非空）：照常回滚前一步，不误报 writeUncertain", async () => {
    stubFetch(() =>
      jsonResponse({
        ok: false,
        applied: 0,
        rejected: [{ target: "document", reason: "文档为只读，拒绝写入" }],
      }),
    );
    const { plan } = rollbackPlan();
    const result = await executePlan(plan, ctx());

    expect(result.ok).toBe(false);
    expect(result.applied).toBe(1);
    expect(result.results[1]).toMatchObject({
      ok: false,
      partial: false,
      writeUncertain: false,
      undoSteps: 0,
    });
    expect(result.results[1]?.requiresReconcile).toBeUndefined();
    expect(result.results[1]?.error?.code).toBe("AdapterFailure");
    expect(result.results[1]?.error?.requiresReconcile).toBe(false);
    expect(result.results[1]?.error?.detail).toMatchObject({ code: "FormatRejected", applied: 0 });
    // 确定没写成 → 之前成功的那一步应当被撤销（1 步），且提示回到执行前状态。
    expect(undoCalls).toEqual([1]);
    expect(result.message).toContain("文档已回到执行前状态");
    expect(result.message).not.toContain("未自动撤销");
  });
});
