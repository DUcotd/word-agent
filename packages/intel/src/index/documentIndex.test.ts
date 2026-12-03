import { describe, expect, it } from "vitest";
import type { DocumentNode } from "@word-agent/protocol";
import { DocumentIndex } from "./documentIndex.js";
import { createSnapshot } from "../snapshot/create.js";
import { hashText } from "../hashing.js";
import { heading, node, paragraph } from "../testing/fixtures.js";
import { AnchorResolver } from "../anchor/resolver.js";

function buildSnapshot(version = "v1") {
  return createSnapshot({
    meta: { documentId: "d1", sessionId: "s1", hash: "h", version, fullName: null },
    nodes: [
      heading("h1", "第一章 绪论", 1),
      paragraph("p1", "研究背景说明。"),
      paragraph("p2", "本章介绍研究动机。"),
      heading("h2", "第二章 方法", 1),
      paragraph("p3", "我们采用问卷法。"),
      node({ anchorId: "t1", type: "table", text: "", formatSnapshot: { rowCount: 2 } }),
    ],
  });
}

describe("DocumentIndex 构造与查询", () => {
  it("构造后 snapshot 与入参一致", () => {
    const snapshot = buildSnapshot();
    const index = new DocumentIndex(snapshot);
    expect(index.snapshot).toBe(snapshot);
  });

  it("按类型查询只返回该类型", () => {
    const index = new DocumentIndex(buildSnapshot());
    const paragraphs = index.query({ type: "paragraph" });
    expect(paragraphs.map((n) => n.anchorId)).toEqual(["p1", "p2", "p3"]);
  });

  it("按章节前缀过滤", () => {
    const index = new DocumentIndex(buildSnapshot());
    const inChapter2 = index.query({ type: "paragraph", chapterPathPrefix: ["第二章 方法"] });
    expect(inChapter2.map((n) => n.anchorId)).toEqual(["p3"]);
  });

  it("前缀为空表示不限章节", () => {
    const index = new DocumentIndex(buildSnapshot());
    expect(index.query({ type: "paragraph", chapterPathPrefix: [] })).toHaveLength(3);
  });

  it("前缀比节点路径更深时不命中", () => {
    const index = new DocumentIndex(buildSnapshot());
    expect(index.query({ chapterPathPrefix: ["第二章 方法", "2.1"] })).toHaveLength(0);
  });

  it("按文本子串过滤，大小写不敏感", () => {
    const snapshot = createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes: [paragraph("p1", "Introduction to Methods"), paragraph("p2", "其他内容")],
    });
    const index = new DocumentIndex(snapshot);
    expect(index.query({ textContains: "methods" }).map((n) => n.anchorId)).toEqual(["p1"]);
    expect(index.query({ textContains: "  METHODS  " }).map((n) => n.anchorId)).toEqual(["p1"]);
  });

  it("空 textContains 不参与过滤", () => {
    const index = new DocumentIndex(buildSnapshot());
    expect(index.query({ type: "paragraph", textContains: "   " })).toHaveLength(3);
  });

  it("limit 截断结果", () => {
    const index = new DocumentIndex(buildSnapshot());
    expect(index.query({ type: "paragraph", limit: 2 })).toHaveLength(2);
    expect(index.query({ type: "paragraph", limit: 0 })).toHaveLength(0);
  });

  it("不带条件返回全部节点", () => {
    const index = new DocumentIndex(buildSnapshot());
    expect(index.query({})).toHaveLength(6);
  });

  it("getNode 命中与未命中", () => {
    const index = new DocumentIndex(buildSnapshot());
    expect(index.getNode("p1")?.text).toBe("研究背景说明。");
    expect(index.getNode("不存在")).toBeUndefined();
  });
});

describe("DocumentIndex.applyUpdate", () => {
  it("替换节点并递增版本", () => {
    const index = new DocumentIndex(buildSnapshot());
    const old = index.getNode("p1")!;
    const updated: DocumentNode = { ...old, text: "研究背景（已修改）。", textHash: hashText("研究背景（已修改）。"), version: 2 };

    index.applyUpdate({ version: "v2", changedNodes: [updated] });

    expect(index.snapshot.meta.version).toBe("v2");
    expect(index.getNode("p1")!.text).toBe("研究背景（已修改）。");
    expect(index.query({ type: "paragraph" })).toHaveLength(3);
  });

  it("删除节点", () => {
    const index = new DocumentIndex(buildSnapshot());
    index.applyUpdate({ version: "v2", changedNodes: [], removedAnchorIds: ["p2"] });
    expect(index.getNode("p2")).toBeUndefined();
    expect(index.query({ type: "paragraph" })).toHaveLength(2);
  });

  it("新增节点追加并进入类型桶", () => {
    const index = new DocumentIndex(buildSnapshot());
    index.applyUpdate({
      version: "v2",
      changedNodes: [paragraph("p9", "新增段落。")],
    });
    expect(index.getNode("p9")?.text).toBe("新增段落。");
    expect(index.query({ type: "paragraph" })).toHaveLength(4);
    expect(index.stats().nodes).toBe(7);
  });

  it("更新后重新计算章节路径与邻居哈希", () => {
    const index = new DocumentIndex(buildSnapshot());
    index.applyUpdate({
      version: "v2",
      changedNodes: [{ ...index.getNode("p1")!, text: "改写后的第一段。", textHash: hashText("改写后的第一段。") }],
    });
    expect(index.getNode("p1")!.neighborAfterHash).toBe(index.getNode("p2")!.textHash);
  });

  it("被删除的锚点不出现在索引中，也不出现在邻居链里", () => {
    const index = new DocumentIndex(buildSnapshot());
    index.applyUpdate({ version: "v2", changedNodes: [], removedAnchorIds: ["p1"] });
    expect(index.getNode("p1")).toBeUndefined();
    expect(index.getNode("p2")!.neighborBeforeHash).toBeNull();
  });

  it("applyUpdate 后旧 anchorId 仍可通过 resolver 重新解析", () => {
    const resolver = new AnchorResolver();
    const index = new DocumentIndex(buildSnapshot());

    // 模拟事务：改写 p3 的文本，锚点位置整体后移（插入一个新段落）
    const p3 = index.getNode("p3")!;
    index.applyUpdate({
      version: "v2",
      changedNodes: [
        paragraph("p0", "新插入的开头段落。"),
        { ...p3, text: "我们改用访谈法收集资料。", textHash: hashText("我们改用访谈法收集资料。") },
      ],
    });

    // 旧查询（来自修改前）用旧文本 + 旧版本号；哈希仍在快照里 → 不判 stale
    const resolution = resolver.resolve(
      {
        chapterPath: ["第二章 方法"],
        nodeType: "paragraph",
        targetText: "我们改用访谈法收集资料。",
        targetTextHash: hashText("我们改用访谈法收集资料。"),
        documentVersion: "v1",
      },
      index.snapshot,
    );

    expect(resolution.status).toBe("resolved");
    expect(resolution.anchorId).toBe("p3");
    expect(resolver.resolveOrThrow(
      {
        chapterPath: ["第二章 方法"],
        nodeType: "paragraph",
        targetText: "我们改用访谈法收集资料。",
        targetTextHash: hashText("我们改用访谈法收集资料。"),
        documentVersion: "v2",
      },
      index.snapshot,
    ).anchorId).toBe("p3");
  });

  it("版本号变化后 resolver 对已删除文本判 stale", () => {
    const resolver = new AnchorResolver();
    const index = new DocumentIndex(buildSnapshot());
    index.applyUpdate({ version: "v2", changedNodes: [], removedAnchorIds: ["p1"] });

    const resolution = resolver.resolve(
      {
        chapterPath: [],
        nodeType: "paragraph",
        targetText: "研究背景说明。",
        targetTextHash: hashText("研究背景说明。"),
        documentVersion: "v1",
      },
      index.snapshot,
    );
    expect(resolution.status).toBe("stale");
  });
});

describe("DocumentIndex.rebuild 与 stats", () => {
  it("rebuild 返回新实例，旧索引不受影响", () => {
    const index = new DocumentIndex(buildSnapshot());
    const rebuilt = index.rebuild(buildSnapshot("v9"));
    expect(rebuilt).not.toBe(index);
    expect(rebuilt.snapshot.meta.version).toBe("v9");
    expect(index.snapshot.meta.version).toBe("v1");
  });

  it("stats 给出总数、分类型计数与版本", () => {
    const index = new DocumentIndex(buildSnapshot("v3"));
    expect(index.stats()).toEqual({
      nodes: 6,
      byType: { heading: 2, paragraph: 3, table: 1 },
      version: "v3",
    });
  });

  it("空索引的 stats", () => {
    const index = new DocumentIndex(createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes: [],
    }));
    expect(index.stats()).toEqual({ nodes: 0, byType: {}, version: "v1" });
  });
});
