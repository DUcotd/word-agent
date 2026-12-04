import { describe, expect, it } from "vitest";
import type { DocumentNode } from "@word-agent/protocol";
import { executeTool } from "./toolExecutor.js";
import type { ToolExecutionContext } from "./toolExecutor.js";

/**
 * read_paragraphs 曾有三个"schema 说了但没做"的问题：
 * 1. `includeFormat` 被忽略——模型要格式却拿不到，只能猜；
 * 2. `range.endParagraph` 与 `range.anchorId` 被忽略，只认 startParagraph；
 * 3. 每次调用都重新读整篇文档（索引里明明已经有了）。
 *
 * 这些都不会报错：模型收到一份"看起来正常但没有格式信息"的结果，
 * 然后基于缺失的信息做判断。
 */

function node(i: number, overrides: Partial<DocumentNode> = {}): DocumentNode {
  return {
    anchorId: `p_${i}`,
    type: "paragraph",
    parentId: null,
    text: `第 ${i} 段`,
    textHash: `h${i}`,
    styleId: "Normal",
    outlineLevel: null,
    pageIndex: null,
    neighborBeforeHash: null,
    neighborAfterHash: null,
    formatSnapshot: { fontName: "宋体", fontSize: 12, bold: false, alignment: "justified" },
    version: 1,
    chapterPath: ["第一章"],
    ...overrides,
  } as DocumentNode;
}

function ctxWith(nodes: DocumentNode[]): ToolExecutionContext {
  return {
    sessionTracker: { current: { officeDocumentId: "d1", baseVersion: "v1", observedVersion: "v1", readOnly: false } } as never,
    host: { host: "Word", platform: "PC", officeVersion: "16.0", fullName: "C:/t.docx", readOnly: false } as never,
    capabilities: null,
    index: {
      query: () => nodes,
      getNode: (id: string) => nodes.find((n) => n.anchorId === id),
    } as never,
    writeAllowed: true,
  };
}

const NODES = Array.from({ length: 10 }, (_, i) => node(i));

describe("read_paragraphs：范围", () => {
  it("默认从 0 开始，默认 50 条（与 spec 一致）", async () => {
    const result = await executeTool("read_paragraphs", {}, ctxWith(NODES));
    expect(result.ok).toBe(true);
    const data = result.data as { paragraphs: unknown[]; start: number; count: number };
    expect(data.start).toBe(0);
    expect(data.count).toBe(10);
  });

  it("startParagraph 生效", async () => {
    const result = await executeTool("read_paragraphs", { range: { startParagraph: 3 } }, ctxWith(NODES));
    const data = result.data as { paragraphs: Array<{ anchorId: string }>; start: number };
    expect(data.start).toBe(3);
    expect(data.paragraphs[0]?.anchorId).toBe("p_3");
  });

  it("endParagraph 生效（之前被完全忽略）", async () => {
    const result = await executeTool("read_paragraphs", { range: { startParagraph: 2, endParagraph: 5 } }, ctxWith(NODES));
    const data = result.data as { paragraphs: Array<{ anchorId: string }> };
    expect(data.paragraphs.map((p) => p.anchorId)).toEqual(["p_2", "p_3", "p_4"]);
  });

  it("anchorId 形式的范围生效（之前被忽略）", async () => {
    const result = await executeTool("read_paragraphs", { range: { anchorId: "p_7" } }, ctxWith(NODES));
    const data = result.data as { paragraphs: Array<{ anchorId: string }> };
    expect(data.paragraphs[0]?.anchorId).toBe("p_7");
  });

  it("limit 生效且上限 500", async () => {
    const result = await executeTool("read_paragraphs", { limit: 3 }, ctxWith(NODES));
    expect((result.data as { count: number }).count).toBe(3);
  });

  it("超出文档末尾时返回空而不是报错", async () => {
    const result = await executeTool("read_paragraphs", { range: { startParagraph: 99 } }, ctxWith(NODES));
    expect(result.ok).toBe(true);
    expect((result.data as { count: number }).count).toBe(0);
  });
});

describe("read_paragraphs：格式", () => {
  it("默认不返回格式，并提示怎么拿到", async () => {
    const result = await executeTool("read_paragraphs", {}, ctxWith(NODES));
    const data = result.data as { paragraphs: Array<Record<string, unknown>>; hint?: string };
    expect(data.paragraphs[0]?.format).toBeUndefined();
    expect(data.hint).toContain("includeFormat");
  });

  it("includeFormat=true 时返回字体与段落格式（之前被完全忽略）", async () => {
    const result = await executeTool("read_paragraphs", { includeFormat: true }, ctxWith(NODES));
    const data = result.data as { paragraphs: Array<{ format: Record<string, unknown> | null }>; hint?: string };
    expect(data.paragraphs[0]?.format).toBeTruthy();
    expect(data.paragraphs[0]?.format?.fontName).toBe("宋体");
    expect(data.hint).toBeUndefined();
  });
});

describe("delete_range：护栏", () => {
  function ctxForDelete(nodes: DocumentNode[]): ToolExecutionContext {
    return {
      ...ctxWith(nodes),
      writeAllowed: true,
    };
  }

  it("一次删除超过 50 段被拒绝（这是唯一不可逆毁掉文档的操作）", async () => {
    const nodes = Array.from({ length: 500 }, (_, i) => node(i));
    const result = await executeTool("delete_range", { range: { startParagraph: 0, endParagraph: 199 } }, ctxForDelete(nodes));
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("SchemaValidation");
    expect(result.error?.message).toContain("最多删除 50 段");
    // 必须告诉模型怎么办，而不是只说不许。
    expect(result.error?.message).toContain("分");
  });

  it("恰好 50 段是允许的（边界不误伤）", async () => {
    const nodes = Array.from({ length: 100 }, (_, i) => node(i));
    const result = await executeTool("delete_range", { range: { startParagraph: 0, endParagraph: 49 } }, ctxForDelete(nodes));
    // 会走到真实 writer（缺 Office 环境），所以断言"不是被护栏拦下的"
    expect(result.error?.message ?? "").not.toContain("最多删除");
  });

  it("范围超出文档末尾时在删除前就被拒绝", async () => {
    const nodes = Array.from({ length: 10 }, (_, i) => node(i));
    const result = await executeTool("delete_range", { range: { startParagraph: 5, endParagraph: 20 } }, ctxForDelete(nodes));
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("TargetNotFound");
    expect(result.error?.message).toContain("文档共 10 段");
  });

  it("支持 range.anchorId（schema 声明了但之前只认 startParagraph）", async () => {
    /*
     * schema 告诉模型可以按锚点定位，但实现只认 startParagraph——
     * 用户说"删掉参考文献那一段"时，模型按锚点传参会收到
     * 「缺少 range.startParagraph」，一条与 schema 自相矛盾的错误。
     */
    const result = await executeTool("delete_range", { range: { anchorId: "p_3" } }, ctxForDelete(NODES));
    // 不该再报"缺少 startParagraph"；会走到真实 writer（缺 Office 环境）
    expect(result.error?.message ?? "").not.toContain("缺少 range.startParagraph");
  });

  it("anchorId 无法解析时报 TargetNotFound 而不是静默当作第 0 段", async () => {
    const result = await executeTool("delete_range", { range: { anchorId: "table_1" } }, ctxForDelete(NODES));
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("TargetNotFound");
  });

  it("endParagraph 小于 startParagraph 被拒绝", async () => {
    const result = await executeTool("delete_range", { range: { startParagraph: 5, endParagraph: 2 } }, ctxForDelete(NODES));
    expect(result.error?.code).toBe("SchemaValidation");
  });
});

describe("delete_range：参考文献保护", () => {
  /*
   * 策略检查只认顶层的 anchorId / anchorIds，而 delete_range 的目标在 range 里。
   * 结果是：计划一旦获批，删除范围就可以包含已标记为受保护的段落——
   * 用户最担心的「参考文献被删掉」正是这样发生的，而且不报任何错。
   */
  function bibliographyNodes(): DocumentNode[] {
    const body = Array.from({ length: 8 }, (_, i) => node(i, { text: `正文第 ${i} 段` }));
    const refs = [
      node(8, { text: "参考文献" }),
      node(9, { text: "[1] 张三. 论文题名. 期刊, 2020." }),
      node(10, { text: "[2] 李四. 另一篇. 学报, 2021." }),
    ];
    return [...body, ...refs];
  }

  it("删除范围包含参考文献段落时整批拒绝（不允许「删一半再说」）", async () => {
    const ctx = { ...ctxWith(bibliographyNodes()), writeAllowed: true };
    const result = await executeTool("delete_range", { range: { startParagraph: 7, endParagraph: 9 } }, ctx as never);
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("PolicyDenied");
    expect(result.error?.message).toContain("参考文献");
    // 必须指出具体是哪几段，否则用户无从判断。
    expect(result.error?.message).toContain("p_8");
  });

  it("按锚点删除参考文献条目同样被拒绝", async () => {
    const ctx = { ...ctxWith(bibliographyNodes()), writeAllowed: true };
    const result = await executeTool("delete_range", { range: { anchorId: "p_9" } }, ctx as never);
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("PolicyDenied");
  });

  it("纯正文范围不被误伤（保护不能变成「哪儿都不能删」）", async () => {
    const ctx = { ...ctxWith(bibliographyNodes()), writeAllowed: true };
    const result = await executeTool("delete_range", { range: { startParagraph: 1, endParagraph: 2 } }, ctx as never);
    // 会走到真实 writer（缺 Office 环境），所以断言"不是被保护检查拦下的"
    expect(result.error?.code).not.toBe("PolicyDenied");
  });

  it("索引缺失时不删除（保护未知就不写，fail-closed）", async () => {
    const ctx = { ...ctxWith(bibliographyNodes()), index: null, writeAllowed: true };
    const result = await executeTool("delete_range", { range: { startParagraph: 0 } }, ctx as never);
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("CapabilityMissing");
  });
});

describe("set_superscript：保护区域未知时不写入", () => {
  /*
   * 上标工具承诺"默认不修改参考文献区"，靠的是扫描全篇找参考文献段落。
   * 扫描失败时之前会返回空集合——等于"没有受保护区域"，
   * 于是参考文献的 [1] 会被当成正文引用改成上标。
   * 用户最担心的正是这件事，而它只在"扫描恰好失败"时发生，极难复现。
   */
  it("索引缺失时明确拒绝，而不是当作没有保护区", async () => {
    const ctx = { ...ctxWith(NODES), index: null };
    const result = await executeTool("set_superscript", { anchorIds: ["p_1"] }, ctx as never);
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("CapabilityMissing");
    expect(result.error?.message).toContain("参考文献区");
  });
});

describe("read_paragraphs：截断必须显式标注", () => {
  /*
   * `total` 一直在，但模型需要自己做 `start + count < total` 的算术才知道还有没有。
   * 实测中模型很少做这个比较——它看到 50 段就当作"读完了"，
   * 而一篇 2000 段的论文还有 1950 段没读。
   */
  const many = Array.from({ length: 120 }, (_, i) => node(i, { text: `第 ${i} 段` }));

  it("没读完时给出 truncated / remaining / nextStart", async () => {
    const result = await executeTool("read_paragraphs", { limit: 50 }, ctxWith(many));
    const data = result.data as { count: number; total: number; truncated?: boolean; remaining?: number; nextStart?: number };
    expect(data.count).toBe(50);
    expect(data.total).toBe(120);
    expect(data.truncated).toBe(true);
    expect(data.remaining).toBe(70);
    expect(data.nextStart).toBe(50);
  });

  it("读完时不带 truncated（不制造噪音）", async () => {
    const result = await executeTool("read_paragraphs", { limit: 500 }, ctxWith(many));
    const data = result.data as { truncated?: boolean };
    expect(data.truncated).toBeUndefined();
  });

  it("截断时的 hint 明确说「不要只根据已读部分下结论」", async () => {
    const result = await executeTool("read_paragraphs", { limit: 10 }, ctxWith(many));
    const data = result.data as { hint?: string };
    expect(data.hint).toContain("不要只根据已读部分下结论");
  });
});

describe("search_text：命中总数不能被 limit 掩盖", () => {
  /*
   * 之前把 limit 直接传给检索函数，返回的 count 是"截取后的条数"。
   * 文档里 25 处命中、limit=10 时，模型看到 count=10，
   * 会说"找到 10 处引用"，然后只处理这 10 处。
   * 这是"部分结果被当成全部"在检索上的形态。
   */
  const many = Array.from({ length: 25 }, (_, i) => node(i, { text: `第 ${i} 段 研究方法 访谈` }));

  it("返回 count=limit 的同时给出 totalMatches", async () => {
    const result = await executeTool("search_text", { query: "研究方法", limit: 10 }, ctxWith(many));
    const data = result.data as { count: number; totalMatches: number; truncated?: boolean };
    expect(data.count).toBe(10);
    expect(data.totalMatches).toBe(25);
    expect(data.truncated).toBe(true);
  });

  it("截断时 hint 明确说「不要只处理这些」", async () => {
    const result = await executeTool("search_text", { query: "研究方法", limit: 10 }, ctxWith(many));
    const data = result.data as { hint?: string };
    expect(data.hint).toContain("25");
    expect(data.hint).toContain("不要只处理");
  });

  it("未截断时没有 truncated 标记也没有 hint", async () => {
    const result = await executeTool("search_text", { query: "研究方法", limit: 100 }, ctxWith(many));
    const data = result.data as { totalMatches: number; truncated?: boolean; hint?: string };
    expect(data.totalMatches).toBe(25);
    expect(data.truncated).toBeUndefined();
    expect(data.hint).toBeUndefined();
  });
});

describe("format_paragraph：行距单位陷阱", () => {
  it("lineSpacing=1.5 被拒绝，并提示改用 lineSpacingMultiple", async () => {
    /*
     * 中文用户说"1.5 倍行距"，模型很可能直接传 lineSpacing: 1.5。
     * 而它的单位是磅——1.5 磅会把文字挤成一团，且工具会返回"成功"。
     * 必须在写入前拦住。
     */
    const result = await executeTool(
      "format_paragraph",
      { anchorIds: ["p_1"], format: { lineSpacing: 1.5 } },
      ctxWith(NODES),
    );
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("SchemaValidation");
    expect(result.error?.message).toContain("lineSpacingMultiple");
  });

  it("lineSpacing=20（磅）是合法的，不被拦", async () => {
    const result = await executeTool(
      "format_paragraph",
      { anchorIds: ["p_1"], format: { lineSpacing: 20 } },
      ctxWith(NODES),
    );
    expect(result.error?.message ?? "").not.toContain("lineSpacingMultiple");
  });

  it("firstLineIndent=2 被拒绝，提示改用 firstLineIndentChars（2 磅几乎看不出缩进）", async () => {
    const result = await executeTool(
      "format_paragraph",
      { anchorIds: ["p_1"], format: { firstLineIndent: 2 } },
      ctxWith(NODES),
    );
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("SchemaValidation");
    expect(result.error?.message).toContain("firstLineIndentChars");
  });

  it("firstLineIndent=24（磅）合法，不被拦", async () => {
    const result = await executeTool(
      "format_paragraph",
      { anchorIds: ["p_1"], format: { firstLineIndent: 24 } },
      ctxWith(NODES),
    );
    expect(result.error?.message ?? "").not.toContain("firstLineIndentChars");
  });

  it("leftIndent=2 被拒绝，提示改用 leftIndentChars", async () => {
    const result = await executeTool(
      "format_paragraph",
      { anchorIds: ["p_1"], format: { leftIndent: 2 } },
      ctxWith(NODES),
    );
    expect(result.ok).toBe(false);
    expect(result.error?.message).toContain("leftIndentChars");
  });

  it("rightIndent=1 被拒绝，提示改用 rightIndentChars", async () => {
    const result = await executeTool(
      "format_paragraph",
      { anchorIds: ["p_1"], format: { rightIndent: 1 } },
      ctxWith(NODES),
    );
    expect(result.ok).toBe(false);
    expect(result.error?.message).toContain("rightIndentChars");
  });

  it("lineSpacing=0 不被误拦（0 表示单倍，走正常路径）", async () => {
    const result = await executeTool(
      "format_paragraph",
      { anchorIds: ["p_1"], format: { lineSpacing: 0 } },
      ctxWith(NODES),
    );
    expect(result.error?.message ?? "").not.toContain("lineSpacingMultiple");
  });
});

describe("read_paragraphs：元信息", () => {
  it("返回 total，模型才知道文档有多少段", async () => {
    const result = await executeTool("read_paragraphs", { limit: 2 }, ctxWith(NODES));
    expect((result.data as { total: number }).total).toBe(10);
  });

  it("索引不存在时返回 CapabilityMissing 而不是空结果", async () => {
    const ctx = { ...ctxWith(NODES), index: null };
    const result = await executeTool("read_paragraphs", {}, ctx as never);
    expect(result.ok).toBe(false);
    expect(result.error?.code).toBe("CapabilityMissing");
  });
});
