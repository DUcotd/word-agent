import { describe, expect, it, beforeEach, afterEach, vi } from "vitest";
import type { CapabilityMatrix } from "@word-agent/protocol";

/**
 * set_superscript 的两条硬约束：
 * 1. **只改标记本身**，不把整段变上标；
 * 2. **参考文献区不动**——那里的 [1] 是条目编号，不是引用。
 *
 * 这两条一旦失效，用户看到的是"整篇论文变成上标"或"参考文献全变上标"，
 * 而工具仍然返回 ok=true。所以必须在执行器层验证，而不是只验证 writer。
 */

const MATRIX: CapabilityMatrix = {
  host: { host: "Word", platform: "PC", officeVersion: "16.0", requirementSets: {} },
  capabilities: {},
  probedAt: new Date().toISOString(),
  probeVersion: "test",
};

interface Recorded {
  superscriptTargets: string[];
}

/** 记录哪些文本片段被设成了上标，并让 search 能命中它们。 */
function installWordMock(paragraphTexts: string[], ignoreWrites = false): Recorded {
  const recorded: Recorded = { superscriptTargets: [] };
  const runs = new Map<string, ReturnType<typeof makeSearchRange>>();

  const makeSearchRange = (text: string) => {
    // 用 getter/setter 而不是普通字段：writer 会先读 superscript 判断"是否已上标"，
    // 再赋值写入。普通字段无法同时观察到这两步。
    let superscript = false;
    return {
      text,
      font: {
        get superscript() {
          return superscript;
        },
        set superscript(value: boolean) {
          if (!ignoreWrites) superscript = value;
          if (value) recorded.superscriptTargets.push(text);
        },
        load: () => undefined,
      },
      load: () => undefined,
    };
  };

  const makeRange = (text: string, paragraphIndex: number) => {
    const font = {
      superscript: false,
      load: () => undefined,
    };
    return {
      text,
      font,
      search: (needle: string) => {
        const items = text.split(needle).slice(1).map((_, occurrence) => {
          const key = `${paragraphIndex}:${needle}:${occurrence}`;
          if (!runs.has(key)) runs.set(key, makeSearchRange(needle));
          return runs.get(key)!;
        });
        return { items, load: () => undefined };
      },
      insertText: () => undefined,
      select: () => undefined,
      load: () => undefined,
    };
  };

  const paragraphs = {
    items: paragraphTexts.map((text, index) => ({
      text,
      style: "Normal",
      font: { superscript: false, load: () => undefined },
      getRange: () => makeRange(text, index),
      load: () => undefined,
    })),
    load: () => undefined,
  };

  const context = {
    document: {
      body: { paragraphs, getRange: () => makeRange("", -1) },
      getSelection: () => makeRange("", -1),
      styles: { items: [], load: () => undefined },
    },
    sync: async () => undefined,
  };

  (globalThis as unknown as { Word: unknown }).Word = {
    run: async (cb: (ctx: typeof context) => Promise<unknown>) => cb(context),
  };
  return recorded;
}

function makeContext(nodes: Array<{ anchorId: string; text: string; type?: string }>) {
  return {
    sessionTracker: { current: { officeDocumentId: "d1", baseVersion: "v1", observedVersion: "v1" } } as never,
    host: { host: "Word", platform: "PC", officeVersion: "16.0", fullName: "C:/t.docx", readOnly: false } as never,
    capabilities: MATRIX,
    index: {
      getNode: (id: string) => nodes.find((n) => n.anchorId === id),
      query: () => nodes.map((n) => ({ ...n, type: n.type ?? "paragraph" })),
    } as never,
    writeAllowed: true,
  };
}

const NODES = [
  { anchorId: "p_0", text: "这是正文，有引用[1]和[2]。" },
  { anchorId: "p_1", text: "参考文献" },
  { anchorId: "p_2", text: "[1] 张三. 论文题目. 2020." },
  { anchorId: "p_3", text: "[2] 李四. 另一篇. 2021." },
];

describe("set_superscript 的引用保护", () => {
  beforeEach(() => {
    vi.resetModules();
  });

  afterEach(() => {
    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("正文段落被处理，参考文献区被跳过", async () => {
    const recorded = installWordMock(NODES.map((n) => n.text));
    const { executeTool } = await import("./toolExecutor.js");

    const result = await executeTool("set_superscript", { anchorIds: ["p_0"] }, makeContext(NODES) as never);

    expect(result.ok).toBe(true);
    expect(recorded.superscriptTargets).toEqual(["[1]", "[2]"]);
  });

  it("只对标记本身设上标，不碰整段", async () => {
    const recorded = installWordMock(NODES.map((n) => n.text));
    const { executeTool } = await import("./toolExecutor.js");

    await executeTool("set_superscript", { anchorIds: ["p_0"] }, makeContext(NODES) as never);

    // 整段文本绝不能出现在上标目标里——那正是"整句变上标"的 bug 形态。
    expect(recorded.superscriptTargets).not.toContain(NODES[0]!.text);
    expect(recorded.superscriptTargets.every((t) => /^\[\d/.test(t))).toBe(true);
  });

  it("显式指定参考文献区段落时跳过并说明原因", async () => {
    installWordMock(NODES.map((n) => n.text));
    const { executeTool } = await import("./toolExecutor.js");

    const result = await executeTool("set_superscript", { anchorIds: ["p_2"] }, makeContext(NODES) as never);

    expect(result.ok).toBe(true);
    const warnings = (result.warnings ?? []).join(" ");
    expect(warnings).toContain("参考文献区");
  });

  it("没有参考文献区时正文照常处理", async () => {
    const nodes = [{ anchorId: "p_0", text: "只有正文[3]。" }];
    const recorded = installWordMock(["只有正文[3]。"]);
    const { executeTool } = await import("./toolExecutor.js");

    const result = await executeTool("set_superscript", { anchorIds: ["p_0"] }, makeContext(nodes) as never);

    expect(result.ok).toBe(true);
    expect(recorded.superscriptTargets).toEqual(["[3]"]);
  });

  it("段落里没有引用标记时如实说明，不谎称成功", async () => {
    installWordMock(["这段没有任何引用。"]);
    const { executeTool } = await import("./toolExecutor.js");

    const result = await executeTool(
      "set_superscript",
      { anchorIds: ["p_0"] },
      makeContext([{ anchorId: "p_0", text: "这段没有任何引用。" }]) as never,
    );

    expect(result.ok).toBe(true);
    const detail = (result.data as { detail: string }).detail;
    expect(detail).toContain("未在目标段落中找到引用标记");
  });

  it("dryRun 不写入任何上标", async () => {
    const recorded = installWordMock(NODES.map((n) => n.text));
    const { executeTool } = await import("./toolExecutor.js");

    const result = await executeTool("set_superscript", { anchorIds: ["p_0"], dryRun: true }, makeContext(NODES) as never);

    expect(result.ok).toBe(true);
    expect(recorded.superscriptTargets).toEqual([]);
  });

  it("重复标记分别读回，第二次执行报告原本已符合", async () => {
    const nodes = [{ anchorId: "p_0", text: "正文[1]，重复[1]。" }];
    const recorded = installWordMock(nodes.map((node) => node.text));
    const { executeTool } = await import("./toolExecutor.js");
    const execute = () => executeTool("set_superscript", { anchorIds: ["p_0"] }, makeContext(nodes) as never);
    expect(await execute()).toMatchObject({ ok: true, data: { changedCount: 2, alreadyCount: 0 }, verification: { passed: true } });
    expect(await execute()).toMatchObject({ ok: true, data: { changedCount: 0, alreadyCount: 2, undoSteps: 0 }, verification: { passed: true } });
    expect(recorded.superscriptTargets).toEqual(["[1]", "[1]"]);
  });

  it("写入次数吻合但字体属性未变化时报告失败", async () => {
    installWordMock(NODES.map((node) => node.text), true);
    const { executeTool } = await import("./toolExecutor.js");
    const result = await executeTool("set_superscript", { anchorIds: ["p_0"] }, makeContext(NODES) as never);
    expect(result).toMatchObject({ ok: false, verification: { passed: false, checks: [{ passed: false }, { passed: false }] } });
  });
});
