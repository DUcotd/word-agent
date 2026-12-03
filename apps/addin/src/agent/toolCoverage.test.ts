import { describe, expect, it, beforeEach, afterEach, vi } from "vitest";
import type { CapabilityMatrix, ToolSpec } from "@word-agent/protocol";
import { getToolSpec } from "@word-agent/tools";

/**
 * 27 个语义工具的端到端接线验证。
 *
 * 目的不是测"Office.js 行为对不对"（那要真机），而是回答三个可以在本地确定的问题：
 * 1. 每个工具名都能被 executeTool 分发到（没有"工具存在但执行器不认识"的漏网之鱼）；
 * 2. 参数校验在调用 Office.js 之前就拦住非法输入（不能把坏参数送进文档）；
 * 3. 只读工具在 writeAllowed=false 时仍然可用，写工具则被拒绝。
 *
 * 这三条是最容易在重构中悄悄坏掉的，且坏了以后表现为"AI 说做了但没做"。
 */

const MATRIX: CapabilityMatrix = {
  host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
  capabilities: {},
  probedAt: new Date().toISOString(),
  probeVersion: "test",
};

/** 最小 Office.js mock：让所有工具都能跑到"调用 Office"这一步而不因缺少 API 崩溃。 */
function installWordMock() {
  const makeRange = () => ({
    text: "示例正文",
    font: { bold: false, italic: false, superscript: false, load: () => undefined },
    insertText: () => undefined,
    select: () => undefined,
    load: () => undefined,
    paragraphs: { items: [{ alignment: "left", load: () => undefined }], load: () => undefined },
    pages: { items: [{ index: 1, load: () => undefined }], load: () => undefined },
  });

  const paragraphs = {
    items: Array.from({ length: 5 }, (_, i) => ({
      text: `第 ${i + 1} 段`,
      style: "Normal",
      outlineLevel: null,
      font: { bold: false, load: () => undefined },
      getRange: () => makeRange(),
      load: () => undefined,
    })),
    load: () => undefined,
  };

  const context = {
    document: {
      body: {
        paragraphs,
        getRange: () => makeRange(),
        getOoxml: () => "<w:body><w:p><w:pPr/></w:p></w:body>",
        insertOoxml: () => undefined,
      },
      getSelection: () => makeRange(),
      windows: { items: [{ activePane: { smallScroll: () => undefined }, pageScroll: () => undefined, toggleRibbon: () => undefined, load: () => undefined }], load: () => undefined },
      tables: { items: [{ rowCount: 1, values: [["a"]], style: "TableGrid", rows: { items: [{ cells: { items: [{}], load: () => undefined } }], load: () => undefined } }], load: () => undefined },
    },
    sync: async () => undefined,
  };

  (globalThis as unknown as { Word: unknown }).Word = {
    run: async (cb: (ctx: typeof context) => Promise<unknown>) => cb(context),
  };
}

function makeContext(writeAllowed: boolean) {
  return {
    sessionTracker: { current: { officeDocumentId: "d1", baseVersion: "v1", observedVersion: "v1" } } as never,
    host: { host: "Word", platform: "PC", officeVersion: "16.0", fullName: "C:/t.docx", readOnly: false } as never,
    capabilities: MATRIX,
    index: {
      getNode: (id: string) => ({ anchorId: id, text: "第 1 段", textHash: "h", type: "paragraph", styleId: "Normal", outlineLevel: null, pageIndex: null, neighborBeforeHash: null, neighborAfterHash: null, formatSnapshot: {}, version: 1, parentId: null, chapterPath: [] }),
      query: () => [
        { anchorId: "p_0", text: "正文引用[1]", type: "paragraph", textHash: "h0", styleId: "Normal", outlineLevel: null, pageIndex: null, neighborBeforeHash: null, neighborAfterHash: null, formatSnapshot: {}, version: 1, parentId: null, chapterPath: [] },
        { anchorId: "p_1", text: "参考文献", type: "heading", textHash: "h1", styleId: "Heading1", outlineLevel: 1, pageIndex: null, neighborBeforeHash: null, neighborAfterHash: null, formatSnapshot: {}, version: 1, parentId: null, chapterPath: [] },
      ],
    } as never,
    writeAllowed,
  };
}

/** 每个工具的一组最小合法参数，用于验证"能被分发到"。 */
const VALID_ARGS: Record<string, Record<string, unknown>> = {
  get_document_info: {},
  get_outline: {},
  read_paragraphs: { limit: 2 },
  read_node: { anchorId: "p_0" },
  search_text: { query: "正文" },
  get_selection: {},
  get_page_count: {},
  get_page_of_node: { anchorId: "p_0" },
  inspect_layout: { anchorIds: ["p_0"] },
  inspect_table: { anchorId: "p_0" },
  measure_page_gaps: {},
  replace_selection: { text: "新内容" },
  insert_text: { text: "插入", position: "end" },
  delete_range: { range: { startParagraph: 0, endParagraph: 0 } },
  format_text: { anchorIds: ["p_0"], format: { bold: true } },
  format_paragraph: { anchorIds: ["p_0"], format: { alignment: "left" } },
  apply_style: { anchorIds: ["p_0"], styleId: "Normal" },
  set_superscript: { anchorIds: ["p_0"] },
  scan_citations: {},
  set_paragraph_layout: { anchorIds: ["p_0"], layout: { keepNext: true } },
  set_table_row_cant_split: { anchorId: "p_0", rowIndexes: [0] },
  goto_page: { pageIndex: 1 },
  scroll_window: { direction: "down", unit: "page", count: 1 },
  toggle_ribbon: {},
  get_range_information: { anchorId: "p_0" },
  get_omaths: {},
  export_pdf: {},
};

describe("27 个工具的执行器分发", () => {
  beforeEach(() => {
    vi.resetModules();
    installWordMock();
  });

  afterEach(() => {
    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("契约里的每个工具都有对应的执行分支", async () => {
    const { executeTool } = await import("../agent/toolExecutor.js");
    const { TOOL_SPECS } = await import("@word-agent/tools");

    const unrecognized: string[] = [];
    for (const spec of TOOL_SPECS) {
      const args = VALID_ARGS[spec.name] ?? {};
      const result = await executeTool(spec.name, args, makeContext(true) as never, spec);
      // 唯一能接受的失败原因是"这个能力本机没有"（CapabilityMissing），
      // 那说明分支存在、只是环境不支持。若返回"工具未提供"则说明漏了分支。
      if (result.error?.message?.includes("未在本版本中提供")) {
        unrecognized.push(spec.name);
      }
    }
    expect(unrecognized).toEqual([]);
  });

  it("每个工具都能被调用而不抛异常", async () => {
    const { executeTool } = await import("../agent/toolExecutor.js");
    const { TOOL_SPECS } = await import("@word-agent/tools");

    for (const spec of TOOL_SPECS) {
      const args = VALID_ARGS[spec.name] ?? {};
      await expect(
        executeTool(spec.name, args, makeContext(true) as never, spec),
      ).resolves.toBeDefined();
    }
  });
});

describe("写权限闸门", () => {
  beforeEach(() => {
    vi.resetModules();
    installWordMock();
  });

  afterEach(() => {
    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("writeAllowed=false 时所有写工具被拒绝", async () => {
    const { executeTool } = await import("../agent/toolExecutor.js");
    const { TOOL_SPECS } = await import("@word-agent/tools");

    const writeTools = TOOL_SPECS.filter((s: ToolSpec) => s.sideEffect !== "read");
    expect(writeTools.length).toBeGreaterThan(0);

    for (const spec of writeTools) {
      const args = VALID_ARGS[spec.name] ?? {};
      const result = await executeTool(spec.name, args, makeContext(false) as never, spec);
      expect(result.ok).toBe(false);
      expect(result.error?.code).toBe("PolicyDenied");
    }
  });

  it("writeAllowed=false 时只读工具仍可用", async () => {
    const { executeTool } = await import("../agent/toolExecutor.js");
    const { getToolSpec } = await import("@word-agent/tools");

    const spec = getToolSpec("get_selection");
    const result = await executeTool("get_selection", {}, makeContext(false) as never, spec);
    expect(result.error?.code).not.toBe("PolicyDenied");
  });
});

describe("参数校验在调用 Office 之前生效", () => {
  beforeEach(() => {
    vi.resetModules();
    installWordMock();
  });

  afterEach(() => {
    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("缺少必填参数时返回 SchemaValidation", async () => {
    const { executeTool } = await import("../agent/toolExecutor.js");
    const { getToolSpec } = await import("@word-agent/tools");

    const result = await executeTool("format_text", { anchorIds: ["p_0"] }, makeContext(true) as never, getToolSpec("format_text"));
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("SchemaValidation");
  });

  it("非法锚点格式被拒绝", async () => {
    const { executeTool } = await import("../agent/toolExecutor.js");
    const { getToolSpec } = await import("@word-agent/tools");

    const result = await executeTool(
      "format_text",
      { anchorIds: ["not_an_anchor"], format: { bold: true } },
      makeContext(true) as never,
      getToolSpec("format_text"),
    );
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("SchemaValidation");
  });

  it("空 format 被拒绝", async () => {
    const { executeTool } = await import("../agent/toolExecutor.js");
    const { getToolSpec } = await import("@word-agent/tools");

    const result = await executeTool(
      "format_text",
      { anchorIds: ["p_0"], format: {} },
      makeContext(true) as never,
      getToolSpec("format_text"),
    );
    expect(result.error?.code).toBe("SchemaValidation");
  });
});
