import { stableStringify, type DocumentNode, type DocumentSnapshot, type EditPlan, type OfficeDocumentSession, type ToolCall } from "@word-agent/protocol";
import type { NodeLookup } from "@word-agent/tools";
import { t } from "../i18n/index.js";
import { hashText } from "../office/hash.js";
import { scanCitations } from "../office/pages.js";
import type { SelectionTarget } from "../office/selectionTarget.js";
import type { DocumentSessionTracker } from "../office/session.js";
import { TOOL_SPEC_MAP } from "./agentClient.js";
import { buildEditPlan, hashPlan } from "./planBuilder.js";
import { protectedRegionsFor } from "./policyGate.js";

export interface DocumentTurn {
  session: OfficeDocumentSession;
  tracker: DocumentSessionTracker;
  snapshot: DocumentSnapshot;
  index: NodeLookup;
  coverage: { total: number; live: boolean };
}

export interface DocumentSource {
  anchorId: string;
  text: string;
  textHash: string;
  documentId: string;
  fullName: string | null;
}

export type ChatTask = { kind: "lookup"; query: string } | { kind: "outline" | "question" | "rewrite" | "citations" | "headings" | "conversation" };

export function identifyChatTask(text: string): ChatTask {
  const trimmed = text.trim().replace(/[。.!！?？]+$/u, "").trim();
  const command = trimmed.replace(/^(?:请帮我|帮我|请)\s*/u, "");
  if (/^(?:把|将)?(?:正文(?:里|中|的|里的|中的)?\s*)?(?:\[(?:\d+|n)\](?:\s+\[\d+\])*\s*(?:这类|类|形式的)?|数字)?引用(?:标记)?(?:设(?:置)?(?:为|成)|改成|改为|转为|批量设为)上标(?:\s*[,，]\s*(?:保留参考文献(?:区)?|参考文献(?:区)?(?:不要动|保持不变)|不改参考文献(?:区)?))?$/iu.test(command) ||
      /^(?:set|format) (?:all )?(?:body|in-text) (?:numeric )?citations (?:as|to) superscript(?:[, ]+(?:leaving|leave|preserve) (?:the )?(?:bibliography|references)(?: unchanged)?)?$/iu.test(command)) {
    return { kind: "citations" };
  }
  if (/^(?:(?:把|将)?(?:所有|全部)?一级标题(?:设(?:置)?(?:为|成)|改成|改为)?加粗|加粗(?:所有|全部)?一级标题)$/u.test(command) ||
      /^bold (?:all )?(?:level[- ]?1|first[- ]level) headings$/iu.test(command)) {
    return { kind: "headings" };
  }
  if (/^(?:润色|改写|优化措辞)(?:一下)?$/u.test(command) ||
      /^(?:润色|改写|优化措辞)(?:一下)?\s*(?:这段(?:话|文字|正文)?|这句(?:话)?|选中(?:的)?(?:文字|文本|内容)|选区)(?=$|[\s，,：:。])/u.test(command) ||
      /^(?:把|将)(?:这段|选中的(?:文字|文本)|选区)(?:改写|润色|改得)/u.test(command) ||
      /^(?:polish|rewrite|improve) (?:this paragraph|(?:the )?selected (?:text|paragraph)|my selection)\b/iu.test(command)) {
    return { kind: "rewrite" };
  }
  if (/^(?:总结|列出|梳理|概括)(?:一下)?(?:这份|这篇|当前)?文档(?:的)?(?:结构|大纲)$/u.test(command) ||
      /^(?:summari[sz]e|show|list) (?:the )?(?:document (?:outline|structure)|(?:outline|structure) of (?:this|the) document)$/iu.test(command)) {
    return { kind: "outline" };
  }
  const search = /^(?:找出|查找|列出)(?:所有)?(?:提到|包含|含有)[“"「]([^”"」]+)[”"」]的段落$/u.exec(command);
  if (search?.[1]?.trim()) return { kind: "lookup", query: search[1].trim() };
  if (/^(?:总结|概括|梳理|归纳|解释|查找|找出|检索|告诉我).*(?:文档|这一章|这份|这篇|段落|正文|全文|文章)|^(?:这一章|这[份篇]文档|本文|当前文档|文中|全文|这(?:一)?段)/u.test(command) ||
      /\b(?:summari[sz]e|explain|find|outline|what|where|which)\b.*\b(?:this|the|current) (?:document|paper|chapter|paragraph|selection)\b/iu.test(command)) {
    return { kind: "question" };
  }
  return { kind: "conversation" };
}

export function bodyNodes(document: DocumentTurn): DocumentNode[] {
  return document.snapshot.nodes.filter((node) => /^p_\d+$/.test(node.anchorId));
}

export function documentSources(document: DocumentTurn, anchorIds: Iterable<string>): DocumentSource[] {
  const sources: DocumentSource[] = [];
  if (!document.coverage.live) return sources;
  for (const anchorId of new Set(anchorIds)) {
    const node = document.index.getNode(anchorId);
    if (!node?.text.trim() || !/^p_\d+$/.test(anchorId)) continue;
    const text = node.text.trim();
    sources.push({
      anchorId, text: text.length > 94 ? `${text.slice(0, 94)}…` : text, textHash: node.textHash,
      documentId: document.session.officeDocumentId, fullName: document.session.fullName,
    });
  }
  return sources;
}

const DOCUMENT_CONDITION = "word-body-at-preview";
const SELECTION_CONDITION = "word-selection-at-preview";

function documentSignature(document: DocumentTurn): string {
  return hashText(stableStringify({
    fullName: document.session.fullName,
    sessionId: document.session.sessionId,
    total: document.coverage.total,
    paragraphs: bodyNodes(document).map((node) => [node.anchorId, node.textHash, node.styleId, node.outlineLevel, node.formatSnapshot]),
  }));
}

function completeBody(document: DocumentTurn): boolean {
  return document.coverage.live && bodyNodes(document).length === document.coverage.total;
}

export function bindChatPlan(plan: EditPlan, document: DocumentTurn, selection: SelectionTarget | null): EditPlan {
  if (document.session.readOnly) throw new Error(t("chat.documentReadOnly"));
  if (!completeBody(document)) throw new Error(t("chat.writeCoverage"));
  if (!plan.protectedRegionsKnown) throw new Error(t("chat.writeCoverage"));

  const selectionOps = plan.operations.filter((operation) => operation.tool === "replace_selection");
  if (selectionOps.length > 0 && (!selection || plan.operations.filter((operation) => operation.mutating).length !== 1)) {
    throw new Error(t("chat.rewrite.selectText"));
  }
  if (selectionOps.length > 0 && plan.protectedRegions.some((region) => region.anchorId === selection?.anchorId)) {
    throw new Error(t("chat.rewrite.protected"));
  }
  const preconditions: EditPlan["preconditions"] = [
    ...plan.preconditions,
    { kind: "custom", target: DOCUMENT_CONDITION, expected: documentSignature(document), description: t("chat.planCheck") },
  ];
  if (selectionOps.length > 0 && selection) {
    preconditions.push({
      kind: "custom", target: SELECTION_CONDITION,
      expected: selectionSignature(selection), description: t("chat.rewrite.readback"),
    });
  }
  const bound = { ...plan, preconditions };
  return { ...bound, planHash: hashPlan(bound) };
}

function selectionSignature(selection: SelectionTarget): string {
  return hashText(stableStringify([selection.id, selection.anchorId, selection.text]));
}

export function validateChatPlan(plan: EditPlan, document: DocumentTurn, selection: SelectionTarget | null): void {
  if (document.session.readOnly) throw new Error(t("chat.documentReadOnly"));
  const condition = plan.preconditions.find((item) => item.target === DOCUMENT_CONDITION);
  if (!completeBody(document) || condition?.expected !== documentSignature(document) || plan.documentId !== document.session.officeDocumentId) {
    throw new Error(t("chat.planStale"));
  }
  const selectionCondition = plan.preconditions.find((item) => item.target === SELECTION_CONDITION);
  if (selectionCondition && (!selection || selectionCondition.expected !== selectionSignature(selection))) {
    throw new Error(t("chat.rewrite.selectionChanged"));
  }
}

export async function prepareChatPlan(
  document: DocumentTurn,
  intent: string,
  kind: "citations" | "headings" | "rewrite",
  selection: SelectionTarget | null,
  rewrittenText?: string,
): Promise<{ plan: EditPlan | null; count: number }> {
  if (document.session.readOnly) throw new Error(t("chat.documentReadOnly"));
  if (!completeBody(document)) throw new Error(t("chat.writeCoverage"));
  const nodes = bodyNodes(document);
  const scan = await scanCitations({ nodes });
  const protectedRegions = protectedRegionsFor(scan);
  const call: ToolCall = { id: "chat-edit", name: "replace_selection", arguments: JSON.stringify({ text: rewrittenText }) };
  let count = 1;
  if (kind === "citations") {
    const anchorIds = [...new Set(scan.citations.map((citation) => citation.anchorId))];
    count = scan.citations.length;
    call.name = "set_superscript";
    call.arguments = JSON.stringify({ anchorIds });
  } else if (kind === "headings") {
    const excluded = new Set(protectedRegions.map((region) => region.anchorId));
    const anchorIds = nodes.filter((node) => node.outlineLevel === 1 && !excluded.has(node.anchorId)).map((node) => node.anchorId);
    count = anchorIds.length;
    call.name = "format_text";
    call.arguments = JSON.stringify({ anchorIds, format: { bold: true } });
  }
  if (count === 0) return { plan: null, count };

  const plan = buildEditPlan({
    documentId: document.session.officeDocumentId, baseVersion: document.session.observedVersion,
    expectedCurrentVersion: document.session.observedVersion, intent, calls: [call], specs: TOOL_SPEC_MAP, protectedRegions,
  });
  return { plan: bindChatPlan(plan, document, selection), count };
}
