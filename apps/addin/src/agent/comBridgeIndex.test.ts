import { afterEach, describe, expect, it, vi } from "vitest";
import {
  executeTool,
  fromBridgeParagraphIndex,
  mapBridgeMeasureEntries,
  toBridgeParagraphIndex,
  type ToolExecutionContext,
} from "./toolExecutor.js";

/**
 * P1-6：Bridge 的 FormatCommand / MeasureCommand 用 1 基段落下标（Word Paragraphs.Item），
 * addin 锚点 p_N 是 0 基。这里锁住三件事：
 * 1. 两个 COM 调用点发出去的 paragraphIndex 都 +1；
 * 2. /doc/measure 返回的 1 基条目映射回 0 基；
 * 3. 条目带 error / 越界 / 错位时整体降级到 Office.js，绝不把可疑页码交出去。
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

interface CapturedCall {
  url: string;
  body: Record<string, unknown>;
}

function stubFetch(responder: (call: CapturedCall) => unknown) {
  const calls: CapturedCall[] = [];
  const fetchMock = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const body = init?.body ? (JSON.parse(String(init.body)) as Record<string, unknown>) : {};
    const call = { url: String(input), body };
    calls.push(call);
    return new Response(JSON.stringify(responder(call)), {
      status: 200,
      headers: { "Content-Type": "application/json" },
    });
  });
  vi.stubGlobal("fetch", fetchMock);
  return { calls, fetchMock };
}

/** 只够 readNodePage 走完的 Office.js 桩：返回固定页码。 */
function installOfficePage(pageIndex: number) {
  const first = { index: pageIndex, load: () => undefined };
  const range = { pages: { items: [first], load: () => undefined } };
  const paragraph = { getRange: () => range };
  const context = {
    document: {
      body: { paragraphs: { items: [paragraph, paragraph, paragraph, paragraph, paragraph], load: () => undefined } },
    },
    sync: async () => undefined,
  };
  vi.stubGlobal("Word", { run: async (batch: (context: unknown) => Promise<unknown>) => batch(context) });
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe("1 基 ↔ 0 基换算的纯函数", () => {
  it("toBridgeParagraphIndex 把 p_0 映射为第 1 段", () => {
    expect(toBridgeParagraphIndex(0)).toBe(1);
    expect(toBridgeParagraphIndex(1)).toBe(2);
    expect(toBridgeParagraphIndex(41)).toBe(42);
  });

  it("fromBridgeParagraphIndex 只接受合法的 1 基下标，越界/非法返回 null", () => {
    expect(fromBridgeParagraphIndex(1)).toBe(0);
    expect(fromBridgeParagraphIndex(42)).toBe(41);
    for (const bad of [0, -1, 1.5, Number.NaN, Number.POSITIVE_INFINITY]) {
      expect(fromBridgeParagraphIndex(bad), String(bad)).toBeNull();
    }
    expect(fromBridgeParagraphIndex("1" as unknown as number)).toBeNull();
  });
});

describe("mapBridgeMeasureEntries：映射回 0 基，异常整体降级", () => {
  const okEntry = {
    paragraphIndex: 5,
    pageNumber: 3,
    verticalPosition: 142.5,
    horizontalPosition: 72,
    visible: true,
  };

  it("把请求 p_4（线协议 5）的条目映射回 paragraphIndex=4", () => {
    expect(mapBridgeMeasureEntries([okEntry], [4])).toEqual([
      { ...okEntry, paragraphIndex: 4 },
    ]);
  });

  it("请求与响应顺序不同也能按 0 基下标对齐", () => {
    const mapped = mapBridgeMeasureEntries(
      [
        { paragraphIndex: 4, pageNumber: 2, visible: true },
        { paragraphIndex: 2, pageNumber: 1, visible: true },
      ],
      [1, 3],
    );
    expect(mapped?.map((entry) => entry.paragraphIndex)).toEqual([1, 3]);
    expect(mapped?.map((entry) => entry.pageNumber)).toEqual([1, 2]);
  });

  it("条目带 error（NotVisible / 越界）→ null（交给 Office.js）", () => {
    expect(
      mapBridgeMeasureEntries(
        [{ paragraphIndex: 1, visible: false, error: { code: "NotVisible", message: "Range.Information 返回 -1" } }],
        [0],
      ),
    ).toBeNull();
    expect(
      mapBridgeMeasureEntries(
        [{ paragraphIndex: 1, visible: false, error: { code: "InvalidRequest", message: "段落索引越界" } }],
        [0],
      ),
    ).toBeNull();
  });

  it("越界/错位（0 基、非请求下标、奇数下标）→ null", () => {
    expect(mapBridgeMeasureEntries([{ ...okEntry, paragraphIndex: 0 }], [0])).toBeNull();
    expect(mapBridgeMeasureEntries([{ ...okEntry, paragraphIndex: 5 }], [0])).toBeNull();
    expect(mapBridgeMeasureEntries([{ ...okEntry, paragraphIndex: 2 }], [0])).toBeNull();
    expect(mapBridgeMeasureEntries([{ ...okEntry, paragraphIndex: 5.5 }], [4])).toBeNull();
  });

  it("响应缺条目、重复条目或数组本身缺失 → null", () => {
    expect(mapBridgeMeasureEntries([], [0])).toBeNull();
    expect(mapBridgeMeasureEntries(undefined, [0])).toBeNull();
    expect(mapBridgeMeasureEntries([okEntry, okEntry], [4])).toBeNull();
    expect(mapBridgeMeasureEntries([okEntry], [4, 5])).toBeNull();
  });
});

describe("get_range_information：COM 测量请求 +1，响应 -1", () => {
  it("p_0 发出 paragraphIndexes:[1]，返回的 1 基页码结果对应回 p_0", async () => {
    const { calls } = stubFetch(() => ({
      results: [
        { paragraphIndex: 1, pageNumber: 3, verticalPosition: 142.5, horizontalPosition: 72, visible: true },
      ],
    }));
    const result = await executeTool("get_range_information", { anchorId: "p_0" }, ctx());

    expect(calls).toHaveLength(1);
    expect(calls[0]?.url).toContain("/doc/measure");
    // p_0 是 0 基第一段；Bridge MeasureCommand 用 Paragraphs.Item(1) 读第一段。
    expect(calls[0]?.body.paragraphIndexes).toEqual([1]);
    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({
      anchorId: "p_0",
      pageNumber: 3,
      verticalPosition: 142.5,
      horizontalPosition: 72,
      visible: true,
      source: "com",
    });
  });

  it("p_3 发出 paragraphIndexes:[4]（不是 3）", async () => {
    const { calls } = stubFetch(() => ({
      results: [{ paragraphIndex: 4, pageNumber: 2, verticalPosition: 10, horizontalPosition: 20, visible: true }],
    }));
    const result = await executeTool("get_range_information", { anchorId: "p_3" }, ctx());

    expect(calls[0]?.body.paragraphIndexes).toEqual([4]);
    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({ anchorId: "p_3", pageNumber: 2, source: "com" });
  });

  it("条目带 error（不可见/越界）时降级到 Office.js 的页码，不返回可疑 COM 结果", async () => {
    installOfficePage(6);
    const { calls } = stubFetch(() => ({
      results: [
        { paragraphIndex: 1, visible: false, error: { code: "NotVisible", message: "Range.Information 返回 -1" } },
      ],
    }));
    const result = await executeTool("get_range_information", { anchorId: "p_0" }, ctx());

    expect(calls[0]?.body.paragraphIndexes).toEqual([1]);
    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({
      anchorId: "p_0",
      pageNumber: 6,
      verticalPosition: null,
      horizontalPosition: null,
      visible: true,
      source: "word-api",
    });
  });

  it("响应给的是别的段落下标（错位/越界）时同样降级到 Office.js", async () => {
    installOfficePage(2);
    const { calls } = stubFetch(() => ({
      // 请求 p_0（线协议 1），却返回第 2 段（线协议 2）的页码：不能当 p_0 的结果。
      results: [{ paragraphIndex: 2, pageNumber: 9, verticalPosition: 1, horizontalPosition: 1, visible: true }],
    }));
    const result = await executeTool("get_range_information", { anchorId: "p_0" }, ctx());

    expect(calls[0]?.body.paragraphIndexes).toEqual([1]);
    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({ anchorId: "p_0", pageNumber: 2, source: "word-api" });
  });

  it("响应给出 0 基下标（0）时视为非法并降级", async () => {
    installOfficePage(4);
    stubFetch(() => ({ results: [{ paragraphIndex: 0, pageNumber: 1, visible: true }] }));
    const result = await executeTool("get_range_information", { anchorId: "p_0" }, ctx());

    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({ pageNumber: 4, source: "word-api" });
  });
});

describe("set_paragraph_layout 成功路径：1 基下标", () => {
  it("p_2 发出 paragraphIndex:3 且成功结果按 applied 计撤销步", async () => {
    const { calls } = stubFetch(() => ({ ok: true, applied: 1, changedNodes: ["p_3"] }));
    const result = await executeTool(
      "set_paragraph_layout",
      { anchorIds: ["p_2"], layout: { keepWithNext: true } },
      ctx(),
    );

    expect(calls[0]?.url).toContain("/doc/format");
    // 之前直接发 paragraphIndex:2：服务端会按 Word 的第 2 段去写，实际改到 p_1。
    expect(calls[0]?.body.paragraphFormat).toEqual([{ paragraphIndex: 3, keepWithNext: true }]);
    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({ applied: 1, adapter: "com" });
  });
});

describe("get_omaths：Bridge 返回的 1 基 paragraphIndex 同样映射回 0 基", () => {
  it("COM 返回第 5 段（1 基）→ 工具结果 paragraphIndex:4（0 基）", async () => {
    const { calls } = stubFetch(() => ({
      equations: [{ index: 0, paragraphIndex: 5, linearText: "E=mc^2", type: "OMML" }],
      scannedParagraphs: 10,
      truncated: false,
    }));
    const result = await executeTool("get_omaths", {}, ctx());

    expect(calls[0]?.url).toContain("/doc/omath");
    expect(result.ok).toBe(true);
    expect(result.data).toMatchObject({ source: "com", equationCount: 1, scannedParagraphs: 10 });
    const data = result.data as { equations: Array<{ paragraphIndex: number; linearText: string }> };
    expect(data.equations[0]?.paragraphIndex).toBe(4);
    expect(data.equations[0]?.linearText).toBe("E=mc^2");
  });
});
