/**
 * 跨包契约的类型级断言。
 *
 * 为什么需要它：intel 与 tools 是并行开发的，tools 用结构化接口（NodeLookup / AnchorPort）
 * 而不是 import 具体类来解耦。结构化类型很宽松，一旦 intel 改了方法签名，tools 侧的测试
 * 仍然全绿（因为它测的是 fake），只有真正接线时才会炸。这个文件把"接线可用"变成编译期事实。
 *
 * 纯类型断言，没有运行时逻辑；如果这里编译失败，说明 intel 与 tools 的契约已经漂移。
 */

import { describe, expect, it } from "vitest";
import { AnchorResolver } from "@word-agent/intel";
import { DocumentIndex } from "@word-agent/intel";
import { createSnapshot } from "@word-agent/intel";
import type { DocumentNode, DocumentSnapshot } from "@word-agent/protocol";
import type { AnchorPort, NodeLookup } from "../ports.js";

/** 编译期断言：T 是否满足 U。不满足时这一行会报错。 */
type AssertAssignable<T extends U, U> = T;

// ---------------------------------------------------------------------------
// 1. 类型级：intel 的实现必须能直接当作 tools 的端口使用
// ---------------------------------------------------------------------------

type _DocumentIndexIsNodeLookup = AssertAssignable<DocumentIndex, NodeLookup>;
type _AnchorResolverIsAnchorPort = AssertAssignable<AnchorResolver, AnchorPort>;

// ---------------------------------------------------------------------------
// 2. 运行时：真实实现走一遍 tools 的调用形状
// ---------------------------------------------------------------------------

function makeNode(overrides: Partial<DocumentNode> & Pick<DocumentNode, "anchorId" | "text">): DocumentNode {
  return {
    type: "paragraph",
    parentId: null,
    textHash: "",
    styleId: "Normal",
    outlineLevel: null,
    pageIndex: null,
    neighborBeforeHash: null,
    neighborAfterHash: null,
    formatSnapshot: {},
    version: 1,
    ...overrides,
  };
}

function buildSnapshot(nodes: DocumentNode[]): DocumentSnapshot {
  return createSnapshot({
    meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
    nodes,
  });
}

describe("intel ⇄ tools 契约", () => {
  it("DocumentIndex 可直接作为 NodeLookup 注入", () => {
    const snapshot = buildSnapshot([
      makeNode({ anchorId: "p1", text: "第一章 绪论" }),
      makeNode({ anchorId: "p2", text: "研究背景" }),
      makeNode({ anchorId: "p3", text: "研究方法" }),
    ]);

    const lookup: NodeLookup = new DocumentIndex(snapshot);

    expect(lookup.getNode("p2")?.text).toBe("研究背景");
    expect(lookup.getNode("missing")).toBeUndefined();
    expect(lookup.query({ limit: 10 }).length).toBe(3);
  });

  it("AnchorResolver 可直接作为 AnchorPort 注入并解析唯一目标", () => {
    const nodes = [
      makeNode({ anchorId: "p1", text: "第一章 绪论" }),
      makeNode({ anchorId: "p2", text: "本文研究的问题是排版准确性。" }),
      makeNode({ anchorId: "p3", text: "第二章 方法" }),
    ];
    const snapshot = buildSnapshot(nodes);
    const target = snapshot.nodes.find((n) => n.anchorId === "p2")!;

    const port: AnchorPort = new AnchorResolver();

    const resolved = port.resolveOrThrow(
      {
        chapterPath: [],
        nodeType: "paragraph",
        targetText: target.text,
        targetTextHash: target.textHash,
        documentVersion: snapshot.meta.version,
      },
      snapshot,
    );

    expect(resolved.anchorId).toBe("p2");
  });

  it("AnchorPort 在目标不唯一时抛出而不是返回错误的节点", () => {
    // 同一句话出现三次：这是计划 4.4.2 明确要求"停止写入"的场景。
    const repeated = "如图 3-1 所示，该方法有效。";
    const snapshot = buildSnapshot([
      makeNode({ anchorId: "p1", text: "第一章" }),
      makeNode({ anchorId: "p2", text: repeated }),
      makeNode({ anchorId: "p3", text: "中间段落" }),
      makeNode({ anchorId: "p4", text: repeated }),
      makeNode({ anchorId: "p5", text: "另一个段落" }),
      makeNode({ anchorId: "p6", text: repeated }),
    ]);
    const target = snapshot.nodes.find((n) => n.anchorId === "p4")!;

    const port: AnchorPort = new AnchorResolver();

    expect(() =>
      port.resolveOrThrow(
        {
          chapterPath: [],
          nodeType: "paragraph",
          targetText: target.text,
          targetTextHash: target.textHash,
          documentVersion: snapshot.meta.version,
        },
        snapshot,
      ),
    ).toThrow(/AmbiguousAnchor|不唯一|ambiguous/i);
  });
});
