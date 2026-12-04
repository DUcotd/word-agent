import { describe, expect, it, beforeEach, afterEach, vi } from "vitest";

/**
 * writer 的 Office.js 调用形状验证。
 *
 * 为什么不用 office-addin-mock：实测它会把对象上的方法（如 getRange）当作数据剥离，
 * 导致"paragraph.getRange is not a function"。它适合验证"读属性"的场景，
 * 不适合验证"调用方法改文档"的场景——而 writer 恰恰全是后者。
 *
 * 因此这里直接注入 globalThis.Word，精确控制对象模型形状。
 * 这样能发现的问题与真机一致：API 名写错、参数形状不对、load 语义用错。
 * 仍然不能替代真机验收——它不模拟 Word 的实际排版行为。
 */

interface FakeFont {
  bold?: boolean;
  italic?: boolean;
  superscript?: boolean;
  subscript?: boolean;
  name?: string;
  size?: number;
  color?: string;
  underline?: string;
  highlightColor?: string;
  load: () => void;
}

function makeFont(initial: Partial<FakeFont> = {}): FakeFont {
  return {
    bold: false,
    italic: false,
    superscript: false,
    subscript: false,
    name: "Calibri",
    size: 11,
    color: "#000000",
    underline: "None",
    highlightColor: "NoColor",
    ...initial,
    load: () => undefined,
  };
}

interface Harness {
  font: FakeFont;
  syncCalls: number;
  runCalls: number;
}

function installWordMock(options: { paragraphCount?: number; readInserted?: () => string } = {}): Harness {
  const count = options.paragraphCount ?? 1;
  const font = makeFont();
  const harness: Harness = { font, syncCalls: 0, runCalls: 0 };

  /**
   * 段落的"真实"文本。
   *
   * 必须是可变状态，否则插入类操作无法被读回校验观察到——
   * 那样测出来的就是"校验逻辑永远失败"或"永远成功"，两种都是假通过。
   */
  const texts: string[] = Array.from({ length: count }, () => "第一段正文");

  const makeRange = (index = 0) => ({
    get text() {
      return texts[index] ?? "";
    },
    font,
    insertText: (value: string) => {
      const [first = "", ...rest] = value.replace(/\r\n?/g, "\n").split("\n");
      texts.splice(index, 1, `${texts[index] ?? ""}${first}`, ...rest);
      return {
        get text() { return options.readInserted?.() ?? [first, ...rest].join("\r"); },
        load: () => undefined,
      };
    },
    select: () => undefined,
    load: () => undefined,
  });

  const paragraphs = {
    get items() {
      return texts.map((_, index) => ({
        get text() { return texts[index] ?? ""; },
        style: "Normal",
        font,
        getRange: () => makeRange(index),
        load: () => undefined,
      }));
    },
    load: () => undefined,
  };

  const context = {
    document: {
      body: { paragraphs, getRange: () => makeRange(Math.max(0, texts.length - 1)) },
      getSelection: () => makeRange(),
    },
    sync: async () => {
      harness.syncCalls += 1;
    },
  };

  (globalThis as unknown as { Word: unknown }).Word = {
    run: async (callback: (ctx: typeof context) => Promise<unknown>) => {
      harness.runCalls += 1;
      return callback(context);
    },
  };

  return harness;
}

describe("writer 的 Office.js 调用形状", () => {
  beforeEach(() => {
    vi.resetModules();
  });

  afterEach(() => {
    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("formatText 真实执行时写入 font.bold", async () => {
    const harness = installWordMock();
    const { formatText } = await import("./writer.js");

    const outcome = await formatText({ paragraphIndex: 0 }, { bold: true }, {});

    expect(outcome.dryRun).toBe(false);
    // 关键：调用穿透到对象模型，bold 真的被设置了
    expect(harness.font.bold).toBe(true);
    // 且确实同步过（Office.js 要求改完必须 sync）
    expect(harness.syncCalls).toBeGreaterThan(0);
  });

  it("formatText dryRun 只读不写", async () => {
    const harness = installWordMock();
    const { formatText } = await import("./writer.js");

    const outcome = await formatText({ paragraphIndex: 0 }, { bold: true }, { dryRun: true });

    expect(outcome.ok).toBe(true);
    expect(outcome.dryRun).toBe(true);
    // dryRun 绝不能改文档——这是"预览与实际一致"的底线
    expect(harness.font.bold).toBe(false);
  });

  it("formatText 只改传入的字段，不动其他属性", async () => {
    const harness = installWordMock();
    const { formatText } = await import("./writer.js");

    await formatText({ paragraphIndex: 0 }, { bold: true }, {});

    expect(harness.font.bold).toBe(true);
    // 未传入的字段必须保持原值
    expect(harness.font.italic).toBe(false);
    expect(harness.font.name).toBe("Calibri");
  });

  it("目标段落下标越界时返回 TargetNotFound", async () => {
    installWordMock({ paragraphCount: 1 });
    const { formatText } = await import("./writer.js");

    const outcome = await formatText({ paragraphIndex: 99 }, { bold: true }, {});

    expect(outcome.ok).toBe(false);
    expect(outcome.error?.code).toBe("TargetNotFound");
  });

  it("上标与下标互斥时给出警告并只保留一个", async () => {
    const harness = installWordMock();
    const { formatText } = await import("./writer.js");

    const outcome = await formatText({ paragraphIndex: 0 }, { superscript: true, subscript: true }, {});

    expect(outcome.verification?.warnings.some((w) => w.includes("互斥"))).toBe(true);
    expect(harness.font.superscript).toBe(true);
  });

  it("insertText 的 documentEnd 走文末范围，不走选区", async () => {
    installWordMock();
    const { insertText } = await import("./writer.js");

    // 关键差异：如果误用选区，"追加到文末"会变成"插入到光标处"。
    const outcome = await insertText({ documentEnd: true }, "结论", "end", {});

    expect(outcome.ok).toBe(true);
    expect(outcome.data?.location).toBe("end");
  });

  it("insertText verifies an entire multiline append, including blank lines and mixed line endings", async () => {
    const harness = installWordMock({ paragraphCount: 3 });
    const { insertText } = await import("./writer.js");
    const outcome = await insertText({ documentEnd: true }, "\n结论\r\n\r\n下一段\n", "end");
    expect(outcome.ok).toBe(true);
    expect(outcome.verification?.passed).toBe(true);
    expect(harness.runCalls).toBe(1);
  });

  it("does not accept an insertion with extra text even if it contains the requested words", async () => {
    installWordMock({ readInserted: () => "标题\r正文\r额外内容" });
    const { insertText } = await import("./writer.js");
    const outcome = await insertText({ paragraphIndex: 0 }, "标题\n正文", "after");
    expect(outcome.ok).toBe(false);
    expect(outcome.error?.code).toBe("UnknownResult");
    expect(outcome.data?.writeUncertain).toBe(true);
  });

  it("reports an uncertain write when reading the inserted range throws", async () => {
    installWordMock({ readInserted: () => { throw new Error("Range invalidated"); } });
    const { insertText } = await import("./writer.js");
    const outcome = await insertText({ documentEnd: true }, "结论", "end");
    expect(outcome.ok).toBe(false);
    expect(outcome.error?.code).toBe("UnknownResult");
    expect(outcome.data?.writeUncertain).toBe(true);
  });

  it("Word.run 抛错时归一化为 AdapterFailure 而不是冒泡", async () => {
    (globalThis as unknown as { Word: unknown }).Word = {
      run: async () => {
        throw new Error("模拟 Word 内部错误");
      },
    };
    const { formatText } = await import("./writer.js");

    const outcome = await formatText({ paragraphIndex: 0 }, { bold: true }, {});

    expect(outcome.ok).toBe(false);
    expect(outcome.error?.code).toBe("AdapterFailure");
  });
});
