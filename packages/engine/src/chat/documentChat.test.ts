import { describe, expect, it } from "vitest";
import { DocumentIndex } from "@word-agent/intel";
import {
  hashText,
  type DocumentNode,
  type DocumentSnapshot,
  type OfficeDocumentSession,
  type ToolCall,
  type ToolSpec,
} from "@word-agent/protocol";
import {
  bodyNodes,
  createDocumentChat,
  documentSources,
  identifyChatTask,
  type DocumentChatMessages,
  type DocumentChatPorts,
  type DocumentTurn,
  type ScanCitationsPort,
  type SelectionTarget,
} from "./documentChat.js";
import { buildEditPlan } from "../plan/planBuilder.js";

function makeDocument(options: { body?: string; bold?: boolean; readOnly?: boolean; live?: boolean; total?: number; outline?: boolean } = {}): DocumentTurn {
  const session: OfficeDocumentSession = {
    officeDocumentId: "paper", sessionId: "session", fullName: "paper.docx",
    baseVersion: "v1", observedVersion: "v1", expectedCurrentVersion: "v1", documentHash: "v1",
    readOnly: options.readOnly ?? false, lastValidatedAt: "2026-12-03T00:00:00Z",
  };
  const texts = ["研究方法", options.body ?? "正文[1]和[1]。", "参考文献", "[1] 研究材料"];
  const nodes: DocumentNode[] = texts.map((text, i) => {
    const heading = (i === 0 || i === 2) && options.outline !== false;
    return {
      anchorId: "p_" + i, text, textHash: hashText(text), parentId: null, type: heading ? "heading" : "paragraph",
      styleId: heading ? "Heading 1" : "Normal", outlineLevel: heading ? 1 : null,
      formatSnapshot: { bold: heading ? options.bold ?? false : false }, pageIndex: null, version: 1,
      neighborBeforeHash: null, neighborAfterHash: null,
    };
  });
  const snapshot: DocumentSnapshot = {
    meta: { documentId: "paper", sessionId: "session", hash: "v1", version: "v1", fullName: "paper.docx" },
    nodes, sections: [], styles: [], pages: [], references: [], builtAt: session.lastValidatedAt,
  };
  return {
    session, tracker: { current: session }, snapshot,
    index: new DocumentIndex(snapshot), coverage: { total: options.total ?? texts.length, live: options.live ?? true },
  };
}

/**
 * 假引用扫描端口：复刻迁移前 addin scanCitations 的核心口径——
 * 识别「参考文献」标题后的所有段落为保护区，并只统计正文里的方括号引用。
 * 真实的 scanCitations 仍留在 addin/office/pages.ts，由 addin 集成测试覆盖。
 */
const scanCitations: ScanCitationsPort = async ({ nodes }) => {
  const bibStart = nodes.findIndex((node) => node.text.trim() === "参考文献");
  const bibliographyIndexes = bibStart === -1 ? [] : nodes.map((_, index) => index).slice(bibStart);
  const citations: Array<{ anchorId: string }> = [];
  const pattern = /[\[［]\s*\d+(?:\s*[-–—~,，]\s*\d+)*\s*[\]］]/g;
  for (let index = 0; index < nodes.length; index += 1) {
    if (bibliographyIndexes.includes(index)) continue;
    const node = nodes[index]!;
    pattern.lastIndex = 0;
    while (pattern.exec(node.text) !== null) citations.push({ anchorId: node.anchorId });
  }
  return { citations, bibliographyIndexes };
};

function spec(name: string, sideEffect: ToolSpec["sideEffect"] = "write", riskLevel: ToolSpec["riskLevel"] = "medium"): ToolSpec {
  return {
    name, version: "1.0.0", description: name, inputSchema: { type: "object" },
    requires: [], sideEffect, supportsDryRun: true, riskLevel,
  };
}

const SPECS = new Map<string, ToolSpec>([
  ["set_superscript", spec("set_superscript")],
  ["format_text", spec("format_text")],
  ["replace_selection", spec("replace_selection")],
]);

/** 用可识别的占位文案验证「所有用户文案都来自端口」，内核不内置聊天文案。 */
const MESSAGES: DocumentChatMessages = {
  docReadOnly: () => "READ_ONLY",
  writeCoverage: () => "COVERAGE",
  rewriteSelectText: () => "SELECT_TEXT",
  rewriteProtected: () => "PROTECTED",
  planCheck: () => "PLAN_CHECK",
  planStale: () => "STALE",
  rewriteReadback: () => "READBACK",
  rewriteSelectionChanged: () => "SELECTION_CHANGED",
};

function makeChat(overrides: Partial<DocumentChatPorts> = {}) {
  const calls: Array<Parameters<ScanCitationsPort>[0]> = [];
  const ports: DocumentChatPorts = {
    messages: MESSAGES,
    scanCitations: async (input) => {
      calls.push(input);
      return scanCitations(input);
    },
    specs: SPECS,
    ...overrides,
  };
  return { chat: createDocumentChat(ports), calls };
}

const SELECTION: SelectionTarget = { id: "sel-1", anchorId: "p_1", text: "正文[1]和[1]。" };

describe("identifyChatTask：同一输入框路由任务", () => {
  it.each([
    ["总结这份文档的结构", "outline"],
    ["找出所有提到“研究方法”的段落", "lookup"],
    ["润色这段", "rewrite"],
    ["Polish the selected text", "rewrite"],
    ["把正文里的 [1] 这类引用设成上标，参考文献区不要动", "citations"],
    ["把正文数字引用设为上标，保留参考文献", "citations"],
    ["把所有一级标题设为加粗", "headings"],
    ["Bold all level-1 headings", "headings"],
    ["解释一下这一章", "question"],
  ])("routes %s → %s", (prompt, task) => {
    expect(identifyChatTask(prompt).kind).toBe(task);
  });

  it.each(["不要把一级标题设为加粗", "把所有一级标题设为加粗，然后删掉第三章", "今天天气怎么样"])(
    "does not treat %s as a single standard task",
    (prompt) => expect(identifyChatTask(prompt).kind).toBe("conversation"),
  );

  it("lookup 保留引号里的查询词", () => {
    expect(identifyChatTask("找出所有提到“研究方法”的段落")).toEqual({ kind: "lookup", query: "研究方法" });
  });
});

describe("纯函数：bodyNodes / documentSources", () => {
  it("bodyNodes 只保留 p_<数字> 锚点", () => {
    const document = makeDocument();
    document.snapshot.nodes.push({ ...document.snapshot.nodes[0]!, anchorId: "t_1", text: "表格" });
    expect(bodyNodes(document).map((node) => node.anchorId)).toEqual(["p_0", "p_1", "p_2", "p_3"]);
  });

  it("creates source links only for real body anchors from the current host", () => {
    expect(documentSources(makeDocument(), ["fake", "p_0", "p_0", "p_100"])).toMatchObject([
      { anchorId: "p_0", documentId: "paper", text: "研究方法" },
    ]);
    expect(documentSources(makeDocument({ live: false }), ["p_0"])).toEqual([]);
  });

  it("长段落截断到 94 字符并带省略号，同时保留 textHash", () => {
    const document = makeDocument({ body: "长".repeat(200) });
    const [source] = documentSources(document, ["p_1"]);
    expect(source!.text).toBe("长".repeat(94) + "…");
    expect(source!.textHash).toBe(hashText("长".repeat(200)));
    expect(source!.fullName).toBe("paper.docx");
  });
});

describe("Word conversation plans（citations / headings）", () => {
  it("previews both repeated citation marks and protects the reference heading and entry", async () => {
    const { chat, calls } = makeChat();
    const document = makeDocument();
    const result = await chat.prepareChatPlan(document, "正文引用上标", "citations", null);
    expect(result.count).toBe(2);
    expect(result.plan?.operations[0]?.arguments).toEqual({ anchorIds: ["p_1"] });
    expect(result.plan?.protectedRegions.map((region) => region.anchorId)).toEqual(["p_2", "p_3"]);
    expect(result.plan?.authorization).toBeNull();
    // 端口只收到正文节点（bodyNodes），不会把非 p_ 节点传给扫描器。
    expect(calls).toHaveLength(1);
    expect(calls[0]?.nodes.map((node) => node.anchorId)).toEqual(["p_0", "p_1", "p_2", "p_3"]);
    expect(calls[0]?.nodes.every((node) => typeof node.type === "string")).toBe(true);
  });

  it("rechecks a changed middle paragraph even when the lightweight session version is unchanged", async () => {
    const { chat } = makeChat();
    const document = makeDocument();
    const { plan } = await chat.prepareChatPlan(document, "正文引用上标", "citations", null);
    expect(() => chat.validateChatPlan(plan!, document, null)).not.toThrow();
    expect(() => chat.validateChatPlan(plan!, makeDocument({ body: "手动修改了正文[3]。" }), null)).toThrow("STALE");
  });

  it("excludes protected headings and detects a changed format before approval", async () => {
    const { chat } = makeChat();
    const { plan, count } = await chat.prepareChatPlan(makeDocument(), "把一级标题加粗", "headings", null);
    expect(count).toBe(1);
    expect(plan?.operations[0]?.arguments).toEqual({ anchorIds: ["p_0"], format: { bold: true } });
    expect(() => chat.validateChatPlan(plan!, makeDocument({ bold: true }), null)).toThrow("STALE");
  });

  it("returns a null plan when there is nothing to change (no citations / no headings)", async () => {
    const { chat } = makeChat();
    const noCitations = await chat.prepareChatPlan(makeDocument({ body: "没有方括号引用的正文。" }), "引用上标", "citations", null);
    expect(noCitations).toEqual({ plan: null, count: 0 });
    const noHeadings = await chat.prepareChatPlan(makeDocument({ outline: false }), "加粗标题", "headings", null);
    expect(noHeadings).toEqual({ plan: null, count: 0 });
  });

  it("blocks authorization on a read-only document or an incomplete body", async () => {
    const { chat, calls } = makeChat();
    await expect(chat.prepareChatPlan(makeDocument({ readOnly: true }), "加粗", "headings", null)).rejects.toThrow("READ_ONLY");
    await expect(chat.prepareChatPlan(makeDocument({ total: 5 }), "加粗", "headings", null)).rejects.toThrow("COVERAGE");
    await expect(chat.prepareChatPlan(makeDocument({ live: false }), "加粗", "headings", null)).rejects.toThrow("COVERAGE");
    // 前置校验失败时连引用扫描都不该发起。
    expect(calls).toHaveLength(0);
  });
});

describe("rewrite 计划绑定与校验（选区最小结构）", () => {
  it("prepareChatPlan(rewrite) 绑定正文与选区前置条件，文案由端口提供", async () => {
    const { chat } = makeChat();
    const document = makeDocument();
    const { plan, count } = await chat.prepareChatPlan(document, "润色", "rewrite", SELECTION, "润色后的正文。");
    expect(count).toBe(1);
    expect(plan?.operations[0]).toMatchObject({ tool: "replace_selection", arguments: { text: "润色后的正文。" } });
    const documentCondition = plan!.preconditions.find((item) => item.target === "word-body-at-preview");
    const selectionCondition = plan!.preconditions.find((item) => item.target === "word-selection-at-preview");
    expect(documentCondition?.description).toBe("PLAN_CHECK");
    expect(selectionCondition?.description).toBe("READBACK");
    expect(typeof documentCondition?.expected).toBe("string");
    expect(typeof selectionCondition?.expected).toBe("string");
    // 绑定后重新计算的 planHash 必须覆盖新增前置条件。
    expect(plan!.planHash).not.toBe("");

    expect(() => chat.validateChatPlan(plan!, document, { ...SELECTION })).not.toThrow();
    expect(() => chat.validateChatPlan(plan!, document, { ...SELECTION, id: "sel-2" })).toThrow("SELECTION_CHANGED");
    expect(() => chat.validateChatPlan(plan!, document, { ...SELECTION, text: "换了文本" })).toThrow("SELECTION_CHANGED");
    expect(() => chat.validateChatPlan(plan!, document, null)).toThrow("SELECTION_CHANGED");
    expect(() => chat.validateChatPlan(plan!, makeDocument({ readOnly: true }), SELECTION)).toThrow("READ_ONLY");
  });

  it("validateChatPlan 在正文不完整或文档身份不符时报告 STALE", async () => {
    const { chat } = makeChat();
    const document = makeDocument();
    const { plan } = await chat.prepareChatPlan(document, "正文引用上标", "citations", null);
    expect(() => chat.validateChatPlan(plan!, makeDocument({ live: false }), null)).toThrow("STALE");
    expect(() => chat.validateChatPlan(plan!, makeDocument({ total: 5 }), null)).toThrow("STALE");
    const other = makeDocument();
    other.session = { ...other.session, officeDocumentId: "other-paper" };
    expect(() => chat.validateChatPlan(plan!, other, null)).toThrow("STALE");
  });

  function rawPlan(document: DocumentTurn, calls: ToolCall[], extra: Partial<Parameters<typeof buildEditPlan>[0]> = {}) {
    return buildEditPlan({
      documentId: document.session.officeDocumentId,
      baseVersion: document.session.observedVersion,
      expectedCurrentVersion: document.session.observedVersion,
      intent: "测试",
      calls,
      specs: SPECS,
      ...extra,
    });
  }

  it("bindChatPlan 拒绝只读、正文不完整或保护区未知", () => {
    const { chat } = makeChat();
    const document = makeDocument();
    const calls: ToolCall[] = [{ id: "c1", name: "format_text", arguments: JSON.stringify({ anchorIds: ["p_0"], format: { bold: true } }) }];
    expect(() => chat.bindChatPlan(rawPlan(document, calls), makeDocument({ readOnly: true }), null)).toThrow("READ_ONLY");
    expect(() => chat.bindChatPlan(rawPlan(document, calls), makeDocument({ total: 5 }), null)).toThrow("COVERAGE");
    expect(() => chat.bindChatPlan({ ...rawPlan(document, calls), protectedRegionsKnown: false }, document, null)).toThrow("COVERAGE");
  });

  it("bindChatPlan 拒绝缺少选区、多写操作混用 replace_selection、或选区落在保护区", () => {
    const { chat } = makeChat();
    const document = makeDocument();
    const replaceCall: ToolCall = { id: "c1", name: "replace_selection", arguments: JSON.stringify({ text: "新的正文" }) };
    expect(() => chat.bindChatPlan(rawPlan(document, [replaceCall]), document, null)).toThrow("SELECT_TEXT");

    const formatCall: ToolCall = { id: "c2", name: "format_text", arguments: JSON.stringify({ anchorIds: ["p_0"], format: { bold: true } }) };
    expect(() => chat.bindChatPlan(rawPlan(document, [replaceCall, formatCall]), document, SELECTION)).toThrow("SELECT_TEXT");

    const protectedPlan = rawPlan(document, [replaceCall], {
      protectedRegions: [{ type: "references", anchorId: "p_1", reason: "参考文献区" }],
    });
    expect(() => chat.bindChatPlan(protectedPlan, document, SELECTION)).toThrow("PROTECTED");
  });

  it("bindChatPlan 对纯格式计划只追加文档条件，并更新 planHash 而不改授权", () => {
    const { chat } = makeChat();
    const document = makeDocument();
    const calls: ToolCall[] = [{ id: "c1", name: "format_text", arguments: JSON.stringify({ anchorIds: ["p_0"], format: { bold: true } }) }];
    const raw = rawPlan(document, calls);
    const bound = chat.bindChatPlan(raw, document, SELECTION);
    expect(bound.preconditions).toHaveLength(raw.preconditions.length + 1);
    expect(bound.preconditions.some((item) => item.target === "word-selection-at-preview")).toBe(false);
    expect(bound.planHash).not.toBe(raw.planHash);
    expect(bound.authorization).toBeNull();
    expect(bound.operations).toEqual(raw.operations);
  });
});
