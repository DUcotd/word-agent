/**
 * 测试夹具：构造快照与节点。
 *
 * 放在 src/testing 而不是 *.test.ts：engine/tools 侧写纯逻辑测试时也需要假快照，
 * 与其各自手搓，不如共享同一套构造器，保证"节点长什么样"在各包里一致。
 * 本模块**不在** 包入口导出，不属于对外契约。
 */
import type { DocumentNode, DocumentNodeType, DocumentSnapshot } from "@word-agent/protocol";
import { hashText } from "../hashing.js";

/** 构造节点的可选覆盖项。 */
export interface NodeSpec {
  anchorId: string;
  type?: DocumentNodeType;
  text?: string;
  parentId?: string | null;
  styleId?: string | null;
  outlineLevel?: number | null;
  pageIndex?: number | null;
  chapterPath?: string[];
  formatSnapshot?: Record<string, unknown>;
  version?: number;
}

/** 造一个字段齐全的节点，未指定的字段取中性默认值。 */
export function node(spec: NodeSpec): DocumentNode {
  const text = spec.text ?? "";
  return {
    anchorId: spec.anchorId,
    type: spec.type ?? "paragraph",
    parentId: spec.parentId ?? null,
    text,
    textHash: hashText(text),
    styleId: spec.styleId ?? null,
    outlineLevel: spec.outlineLevel ?? null,
    pageIndex: spec.pageIndex ?? null,
    neighborBeforeHash: null,
    neighborAfterHash: null,
    formatSnapshot: spec.formatSnapshot ?? {},
    version: spec.version ?? 1,
    ...(spec.chapterPath ? { chapterPath: spec.chapterPath } : {}),
  };
}

/** 造标题节点。 */
export function heading(anchorId: string, text: string, level = 1): DocumentNode {
  return node({ anchorId, type: "heading", text, outlineLevel: level, styleId: `Heading${level}` });
}

/** 造段落节点。 */
export function paragraph(anchorId: string, text: string, extra: Partial<NodeSpec> = {}): DocumentNode {
  return node({ anchorId, type: "paragraph", text, ...extra });
}

/** 造一个最小可用快照（不做章节路径推导，调用方按需用 createSnapshot）。 */
export function snapshotOf(nodes: DocumentNode[], version = "v1"): DocumentSnapshot {
  return {
    meta: {
      documentId: "doc-1",
      sessionId: "sess-1",
      hash: "hash-1",
      version,
      fullName: "C:\\docs\\test.docx",
    },
    sections: [],
    nodes,
    styles: [],
    pages: [],
    references: [],
    builtAt: "2026-12-02T00:00:00.000Z",
  };
}
