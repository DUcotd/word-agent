import { describe, expect, it, vi } from "vitest";
import type { EditPlan } from "@word-agent/protocol";
import { DEFAULT_BUDGET } from "@word-agent/protocol";
import { getToolSpec } from "@word-agent/tools";
import { approvePlan, buildEditPlan } from "@word-agent/engine";
import { describeTargets, executePlan, rollbackStepsForFailure } from "./planExecutor.js";
import type { ToolExecutionContext } from "./toolExecutor.js";

/**
 * 执行前的四道闸门。
 *
 * 这里的测试重点不是"能不能执行"，而是"**该不该**执行"：
 * 每一道闸门失效的后果都是"改错地方"，而且读回校验还会通过。
 */

function plan(overrides: Partial<EditPlan> = {}): EditPlan {
  return {
    planId: "plan_1",
    documentId: "d1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "测试",
    constraints: [],
    operations: [],
    protectedRegions: [],
    protectedRegionsKnown: true,
    preconditions: [],
    postconditions: [],
    riskLevel: "low",
    authorization: null,
    budget: DEFAULT_BUDGET,
    status: "proposed",
    planHash: "",
    createdAt: "2026-12-02T00:00:00.000Z",
    ...overrides,
  };
}

interface TrackerStub {
  refresh: ReturnType<typeof vi.fn>;
  current: { officeDocumentId: string; baseVersion: string; expectedCurrentVersion: string; observedVersion: string; readOnly: boolean; documentHash: string; sessionId: string; fullName: string | null; lastValidatedAt: string };
}

function tracker(observedVersion: string, readOnly = false): TrackerStub {
  return {
    refresh: vi.fn(async () => ({ session: {}, changed: false, previousVersion: observedVersion })),
    current: {
      sessionId: "s1",
      officeDocumentId: "d1",
      documentHash: observedVersion,
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      observedVersion,
      readOnly,
      fullName: "C:/t.docx",
      lastValidatedAt: "2026-12-02T00:00:00.000Z",
    },
  };
}

/**
 * 让 format_text 能走完"读 → 写 → 读回"的最小 Office mock。
 *
 * 每次 Word.run 都要返回**新的** context 对象（真实的 Office.js 就是这样），
 * 但 undo 的调用必须记到外部数组里——否则回滚那次 run 的记录会随对象一起丢掉。
 */
/**
 * 字体状态**跨 Word.run 共享**。
 *
 * 真实的 Word 里，写入 bold 之后下一次 run 读回就是 true。
 * 如果每次 run 都新建状态，writer 的"写→读回"校验必然失败，
 * 那样测到的是 mock 不真实，而不是被测逻辑有问题。
 */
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

function ctx(stub: TrackerStub | null): ToolExecutionContext {
  return {
    sessionTracker: stub as never,
    host: { host: "Word", platform: "PC", officeVersion: "16.0", fullName: "C:/t.docx", readOnly: false } as never,
    capabilities: null,
    index: null,
    writeAllowed: true,
  };
}

/** 记录 Document.undo 的调用次数，用于断言回滚真的发生了。 */
const undoCalls: number[] = [];

describe("失败回滚必须算上「这一步已经写入的部分」", () => {
  /*
   * 一个批量工具先改了几段、随后有一段校验失败时，前面那几段已经在文档里了。
   * 汇总层之前把这一批的写入明细整包丢掉，执行器据此一步都不回滚——
   * 文档停在半改状态，而失败消息说的是"已回到执行前状态"。
   */
  it("回滚步数 = 已成功操作的步数 + 失败这一步确认写入的步数", () => {
    const results = [
      { operationId: "o1", tool: "format_text", ok: true, durationMs: 1, undoSteps: 12 },
      { operationId: "o2", tool: "apply_style", ok: true, durationMs: 1, undoSteps: 3 },
    ];
    // 失败的那一步写了 6 处才校验失败：这 6 步也在文档里，必须一起退。
    expect(rollbackStepsForFailure(results, 6)).toBe(21);
  });

  it("失败这一步一步都没写成时不额外退（不能多退用户自己的编辑）", () => {
    const results = [{ operationId: "o1", tool: "format_text", ok: true, durationMs: 1, undoSteps: 2 }];
    expect(rollbackStepsForFailure(results, 0)).toBe(2);
    expect(rollbackStepsForFailure(results, Number.NaN)).toBe(2);
    expect(rollbackStepsForFailure(results, -5)).toBe(2);
  });
});

describe("高风险操作必须单独确认", () => {
  /*
   * PolicyEngine 把 delete_range 判成"允许但需要单独确认"，
   * 而执行器之前**完全忽略**了这个标记：用户批准整份计划 = 删除直接执行。
   * "高风险需单独确认"于是只是策略层的一句注释。
   */
  function deletePlan(): EditPlan {
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "删一段",
      calls: [{ id: "c1", name: "delete_range", arguments: '{"range":{"startParagraph":2}}' }],
      specs: new Map([["delete_range", getToolSpec("delete_range")!]]),
    } as never);
    return approvePlan({ ...built, protectedRegionsKnown: true });
  }

  it("未确认时一个字节都不写，并列出待确认的操作与目标", async () => {
    const built = deletePlan();
    const result = await executePlan(built, ctx(tracker("v1")));
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(0);
    expect(result.requiresConfirmation).toHaveLength(1);
    expect(result.requiresConfirmation?.[0]?.tool).toBe("delete_range");
    // 目标必须是**展开后的完整范围**，用户才能核对到底删哪儿。
    expect(result.requiresConfirmation?.[0]?.targets).toEqual(["p_2"]);
    expect(result.message).toContain("单独确认");
  });

  it("确认后继续执行（不是永久拒绝）", async () => {
    const built = deletePlan();
    const result = await executePlan(built, ctx(tracker("v1")), {
      confirmedOperationIds: [built.operations[0]!.operationId],
    });
    // 会走到真实 writer（缺 Office 环境），所以断言"不是被确认闸门拦下的"
    expect(result.requiresConfirmation).toBeUndefined();
    expect(result.message).not.toContain("单独确认");
  });

  it("describeTargets 把连续下标压成区间（否则一屏锚点无法核对）", () => {
    expect(describeTargets([])).toBe("未指定目标");
    expect(describeTargets(["p_1"])).toBe("p_1");
    expect(describeTargets(["p_5", "p_6", "p_7"])).toBe("p_5–p_7");
    expect(describeTargets(["p_1", "p_2", "p_9"])).toBe("p_1–p_2、p_9");
  });
});

describe("executePlan 的前置闸门", () => {
  it("未获批准的计划被拒绝", async () => {
    const result = await executePlan(plan(), ctx(tracker("v1")));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("未获批准");
  });

  it("批准后计划被改动，授权失效", async () => {
    const approved = approvePlan(plan());
    const tampered = { ...approved, intent: "偷偷改过" };
    const result = await executePlan(tampered, ctx(tracker("v1")));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("未获批准");
  });

  it("文档在计划生成后变化 → 拒绝执行（这是最关键的一道）", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const stub = tracker("v2");
    const result = await executePlan(approved, ctx(stub));

    expect(result.ok).toBe(false);
    expect(result.message).toContain("发生了变化");
    // 必须真的去读了当前状态，而不是拿旧值比旧值。
    expect(stub.refresh).toHaveBeenCalled();
  });

  it("文档版本一致时通过版本闸门", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(tracker("v1")));
    // 空计划没有操作，但闸门全部通过。
    expect(result.ok).toBe(true);
    expect(result.total).toBe(0);
  });

  it("保护区未知且有写操作 → 拒绝执行（不能拿空数组当「没有保护区」）", async () => {
    /*
     * 第五十九轮把「扫描失败」和「确认没有保护区」在界面上分开了，
     * 但执行层仍然直接拿 plan.protectedRegions 做判定——
     * 扫描失败时它是空数组，PolicyEngine 的保护区域那一步因此永远不命中，
     * 参考文献区会被当作普通正文改写。
     *
     * 界面提示只是知情权，执行层拦截才是保护。
     */
    const approved = approvePlan(
      plan({
        protectedRegionsKnown: false,
        operations: [
          {
            operationId: "o1",
            tool: "format_text",
            arguments: { anchorIds: ["p_1"], format: { bold: true } },
            description: "加粗",
            expectedEffects: [],
            mutating: true,
          },
        ],
      }),
    );
    const result = await executePlan(approved, ctx(tracker("v1")));
    expect(result.ok).toBe(false);
    expect(result.applied).toBe(0);
    expect(result.message).toContain("无法确认受保护区域");
  });

  it("保护区未知但计划没有写操作 → 照常通过（只读计划没有风险）", async () => {
    const approved = approvePlan(plan({ protectedRegionsKnown: false }));
    const result = await executePlan(approved, ctx(tracker("v1")));
    expect(result.ok).toBe(true);
    expect(result.total).toBe(0);
  });

  it("读回时发现文档变成只读 → 拒绝（host.readOnly 是打开时的快照，会过期）", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(tracker("v1", true)));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("只读");
  });

  it("refresh 抛错时中止，不在未知状态上写入", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const stub = tracker("v1");
    stub.refresh.mockRejectedValueOnce(new Error("Word 无响应"));
    const result = await executePlan(approved, ctx(stub));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("无法读取文档当前状态");
    expect(result.message).toContain("Word 无响应");
  });

  it("宿主只读时直接拒绝（不进入版本校验）", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const context = { ...ctx(tracker("v1")), host: { readOnly: true } as never };
    const result = await executePlan(approved, context);
    expect(result.ok).toBe(false);
    expect(result.message).toContain("只读");
  });

  it("中途失败时回滚已应用的修改（不能把文档留在半改状态）", async () => {
    // 两个写操作：第一个成功、第二个失败。必须在失败时撤销掉第一个。
    undoCalls.length = 0;
    sharedFontState.bold = false;

    /*
     * 用 buildEditPlan 而不是手搓计划对象：approvePlan 只写授权、不改 planHash，
     * 手搓时 planHash 是空串，isPlanStillApproved 会先判 DenyStalePlan，
     * 根本走不到执行失败的回滚分支——那样测的就不是回滚了。
     */
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "两个操作，第二个失败",
      calls: [
        // p_0：mock 里只有一段。用 p_1 会越界，那样第一个操作也会失败，
        // 测到的就不是"中途失败"这条路径了。
        { id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' },
        { id: "c2", name: "no_such_tool", arguments: "{}" },
      ],
      specs: new Map([
        ["format_text", { name: "format_text", version: "1.0.0", description: "格式", inputSchema: { type: "object" }, requires: [], sideEffect: "write", supportsDryRun: true, riskLevel: "medium" }],
      ]) as never,
    });
    const approved = approvePlan(built);

    /*
     * 关键：必须让**第一个**操作真的成功，否则 applied=0、根本不会触发回滚，
     * 测到的就是"首个操作就失败"的普通路径。这里给一个足够完整的 Office mock，
     * 让 format_text 能走完读-写-读回校验。
     */
    (globalThis as unknown as { Word: unknown }).Word = {
      // 每次 run 给一份**新的** context（真实 Office.js 就是这样），
      // 但 undo 的调用记到外层数组，回滚那次 run 的记录才不会丢。
      run: async (batch: (ctx: unknown) => Promise<unknown>) => batch(makeOfficeContext()),
    };

    const result = await executePlan(approved, ctx(tracker("v1")));
    expect(result.ok).toBe(false);
    // 第一个操作真的成功了（否则 applied=0，测的就不是"中途失败"这条路径）。
    expect(result.applied).toBe(1);
    // 成功了才需要回滚，所以必须尝试过撤销，并在消息里说清楚文档处于什么状态。
    expect(result.message).toMatch(/回滚|恢复|半改/);
    expect(undoCalls.length).toBeGreaterThan(0);

    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("关闭「持久化快照」时真的不采集（隐私开关必须生效）", async () => {
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "一个会失败的操作",
      calls: [{ id: "c1", name: "no_such_tool", arguments: "{}" }],
      specs: new Map() as never,
    });
    const approved = approvePlan(built);

    const context = {
      ...ctx(tracker("v1")),
      // 配了地址，但用户关掉了持久化——必须一个字节都不写。
      snapshot: { baseUrl: "http://127.0.0.1:5178", token: "t" },
      persistSnapshots: false,
    };
    const result = await executePlan(approved, context);

    expect(result.ok).toBe(false);
    // 失败消息必须说明"没有快照可用"，并指出原因是用户自己的设置。
    expect(result.message).toContain("持久化快照");
    expect(result.snapshotId ?? null).toBeNull();
  });

  it("keeps an unverified insertion eligible for document refresh without guessing an undo step", async () => {
    undoCalls.length = 0;
    const spec = getToolSpec("insert_text")!;
    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "追加测试文字",
      calls: [{ id: "append", name: "insert_text", arguments: JSON.stringify({ text: "结论", position: "end" }) }],
      specs: new Map([[spec.name, spec]]),
      protectedRegionsKnown: true,
    });
    const run = vi.fn(async (batch: (context: unknown) => Promise<unknown>) => batch(makeOfficeContext("未通过校验")));
    vi.stubGlobal("Word", { run });
    try {
      const result = await executePlan(approvePlan(built), ctx(tracker("v1")));
      expect(result).toMatchObject({ ok: false, applied: 1, undoSteps: 0 });
      expect(result.results[0]?.error?.code).toBe("UnknownResult");
      expect(result.message).toContain("核对");
      expect(run).toHaveBeenCalledOnce();
      expect(undoCalls).toEqual([]);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it("试运行不写文档、不拍快照、不产生撤销步数", async () => {
    undoCalls.length = 0;
    sharedFontState.bold = false;

    const built = buildEditPlan({
      documentId: "d1",
      baseVersion: "v1",
      expectedCurrentVersion: "v1",
      intent: "试运行一个格式操作",
      calls: [{ id: "c1", name: "format_text", arguments: '{"anchorIds":["p_0"],"format":{"bold":true}}' }],
      specs: new Map([
        ["format_text", { name: "format_text", version: "1.0.0", description: "格式", inputSchema: { type: "object" }, requires: [], sideEffect: "write", supportsDryRun: true, riskLevel: "medium" }],
      ]) as never,
    });
    const approved = approvePlan(built);

    (globalThis as unknown as { Word: unknown }).Word = {
      run: async (batch: (ctx: unknown) => Promise<unknown>) => batch(makeOfficeContext()),
    };

    const result = await executePlan(approved, ctx(tracker("v1")), { dryRun: true });

    expect(result.ok).toBe(true);
    // 关键：字体没有被真的改掉。
    expect(sharedFontState.bold).toBe(false);
    // 没写入就不该有撤销步，也不该有回滚。
    expect(undoCalls.length).toBe(0);
    expect(result.message).toContain("试运行");

    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("试运行时文档版本变了仍然拒绝（预览也必须在一致的文档上做）", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(tracker("v2")), { dryRun: true });
    expect(result.ok).toBe(false);
    expect(result.message).toContain("发生了变化");
  });

  it("没有 sessionTracker 时拒绝执行（拿不到状态 ≠ 状态没问题）", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1" }));
    const result = await executePlan(approved, ctx(null));
    expect(result.ok).toBe(false);
    expect(result.message).toContain("会话尚未就绪");
  });

  it("计划针对另一份文档时拒绝，且报错点明是「换了文档」而不是「版本变了」", async () => {
    const approved = approvePlan(plan({ expectedCurrentVersion: "v1", documentId: "C:/另一份.docx" }));
    const result = await executePlan(approved, ctx(tracker("v1")));
    expect(result.ok).toBe(false);
    // 区分这两种情况很重要：用户可能只是切换了文档，而不是并发编辑。
    expect(result.message).toContain("另一份文档");
    expect(result.message).not.toContain("发生了变化");
  });
});
