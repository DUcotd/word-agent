import { describe, expect, it } from "vitest";
import { DocumentIndex } from "@word-agent/intel";
import type { DocumentNode, DocumentSnapshot, OfficeDocumentSession } from "@word-agent/protocol";
import { documentSources, prepareChatPlan, validateChatPlan, type DocumentTurn } from "./documentChat.js";
import { hashText } from "../office/hash.js";

function makeDocument(options: { body?: string; bold?: boolean; readOnly?: boolean; live?: boolean; total?: number } = {}): DocumentTurn {
  const session: OfficeDocumentSession = {
    officeDocumentId: "paper", sessionId: "session", fullName: "paper.docx",
    baseVersion: "v1", observedVersion: "v1", expectedCurrentVersion: "v1", documentHash: "v1",
    readOnly: options.readOnly ?? false, lastValidatedAt: "2026-12-03T00:00:00Z",
  };
  const texts = ["研究方法", options.body ?? "正文[1]和[1]。", "参考文献", "[1] 研究材料"];
  const nodes: DocumentNode[] = texts.map((text, i) => {
    const heading = i === 0 || i === 2;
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
    session, tracker: { current: session } as DocumentTurn["tracker"], snapshot,
    index: new DocumentIndex(snapshot), coverage: { total: options.total ?? texts.length, live: options.live ?? true },
  };
}

describe("Word conversation plans", () => {
  it("previews both repeated citation marks and protects the reference heading and entry", async () => {
    const document = makeDocument();
    const result = await prepareChatPlan(document, "正文引用上标", "citations", null);
    expect(result.count).toBe(2);
    expect(result.plan?.operations[0]?.arguments).toEqual({ anchorIds: ["p_1"] });
    expect(result.plan?.protectedRegions.map((region) => region.anchorId)).toEqual(["p_2", "p_3"]);
    expect(result.plan?.authorization).toBeNull();
  });

  it("rechecks a changed middle paragraph even when the lightweight session version is unchanged", async () => {
    const document = makeDocument();
    const { plan } = await prepareChatPlan(document, "正文引用上标", "citations", null);
    expect(() => validateChatPlan(plan!, document, null)).not.toThrow();
    expect(() => validateChatPlan(plan!, makeDocument({ body: "手动修改了正文[3]。" }), null)).toThrow();
  });

  it("excludes protected headings and detects a changed format before approval", async () => {
    const { plan, count } = await prepareChatPlan(makeDocument(), "把一级标题加粗", "headings", null);
    expect(count).toBe(1);
    expect(plan?.operations[0]?.arguments).toEqual({ anchorIds: ["p_0"], format: { bold: true } });
    expect(() => validateChatPlan(plan!, makeDocument({ bold: true }), null)).toThrow();
  });

  it("blocks authorization on a read-only document or an incomplete body", async () => {
    await expect(prepareChatPlan(makeDocument({ readOnly: true }), "加粗", "headings", null)).rejects.toThrow();
    await expect(prepareChatPlan(makeDocument({ total: 5 }), "加粗", "headings", null)).rejects.toThrow();
    await expect(prepareChatPlan(makeDocument({ live: false }), "加粗", "headings", null)).rejects.toThrow();
  });

  it("creates source links only for real body anchors from the current host", () => {
    expect(documentSources(makeDocument(), ["fake", "p_0", "p_0", "p_100"])).toMatchObject([
      { anchorId: "p_0", documentId: "paper", text: "研究方法" },
    ]);
    expect(documentSources(makeDocument({ live: false }), ["p_0"])).toEqual([]);
  });
});
