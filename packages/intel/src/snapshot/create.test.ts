import { describe, expect, it } from "vitest";
import { documentFingerprint, hashText, type StyleInfo } from "@word-agent/protocol";
import { heading, node, paragraph } from "../testing/fixtures.js";
import { createSnapshot, linkNeighborHashes, neighborIndexMap } from "./create.js";

const meta = { documentId: "d1", sessionId: "s1", hash: "", version: "v1", fullName: null };

describe("createSnapshot", () => {
  it("补全 textHash、章节路径与邻居哈希", () => {
    const snapshot = createSnapshot({
      meta,
      nodes: [heading("h1", "第一章", 1), paragraph("p1", "第一段。"), paragraph("p2", "第二段。")],
    });

    expect(snapshot.nodes).toHaveLength(3);
    expect(snapshot.nodes[0]!.textHash).toBe(hashText("第一章"));
    // textHash 为裸 64 位小写 hex（doc-fp-v1 契约），不再带 sha256: 前缀。
    expect(snapshot.nodes[0]!.textHash).toMatch(/^[0-9a-f]{64}$/);
    expect(snapshot.nodes[1]!.chapterPath).toEqual(["第一章"]);
    expect(snapshot.nodes[1]!.neighborBeforeHash).toBeNull();
    expect(snapshot.nodes[1]!.neighborAfterHash).toBe(hashText("第二段。"));
    expect(snapshot.nodes[2]!.neighborBeforeHash).toBe(hashText("第一段。"));
    expect(snapshot.nodes[2]!.neighborAfterHash).toBeNull();
  });

  it("邻居按同类型成链：小节第一段的前邻居不是标题", () => {
    const snapshot = createSnapshot({
      meta,
      nodes: [heading("h1", "第一章", 1), paragraph("p1", "第一段。"), paragraph("p2", "第二段。")],
    });
    // p1 的前邻居在段落链里不存在，因此是 null 而不是标题哈希
    expect(snapshot.nodes[1]!.neighborBeforeHash).toBeNull();
  });

  it("调用方给出的邻居哈希优先保留", () => {
    const custom = node({ anchorId: "p1", text: "甲", formatSnapshot: {} });
    custom.neighborBeforeHash = "preset-hash";
    const snapshot = createSnapshot({
      meta,
      nodes: [custom, paragraph("p2", "乙")],
    });
    expect(snapshot.nodes[0]!.neighborBeforeHash).toBe("preset-hash");
  });

  it("meta.hash 为空时按 doc-fp-v1 自动算文档指纹（节点数 + 首末节点原文）", () => {
    const snapshot = createSnapshot({ meta, nodes: [paragraph("p1", "甲")] });
    expect(snapshot.meta.hash).toBe(documentFingerprint({ paragraphCount: 1, firstText: "甲", lastText: "甲" }));
    expect(snapshot.meta.hash).toMatch(/^doc-fp-v1:[0-9a-f]{64}$/);
  });

  it("多节点时取节点数组首尾原文与节点总数（含标题节点）", () => {
    const nodes = [heading("h1", "第一章", 1), paragraph("p1", "第一段。"), paragraph("p2", "第二段。")];
    const snapshot = createSnapshot({ meta, nodes });
    expect(snapshot.meta.hash).toBe(
      documentFingerprint({ paragraphCount: 3, firstText: "第一章", lastText: "第二段。" }),
    );
    // 段落数变化（即使首末段相同）也会改变指纹。
    const shorter = createSnapshot({ meta, nodes: [heading("h1", "第一章", 1), paragraph("p1", "第二段。")] });
    expect(shorter.meta.hash).not.toBe(snapshot.meta.hash);
  });

  it("空文档按 paragraphCount=0 与空首末段计算（命中共享空文档向量）", () => {
    const snapshot = createSnapshot({ meta, nodes: [] });
    expect(snapshot.meta.hash).toBe(documentFingerprint({ paragraphCount: 0, firstText: "", lastText: "" }));
    expect(snapshot.meta.hash).toBe("doc-fp-v1:035a1d6550f7017ff7d05c9f2b96fd894a286d518406813de07cde465908606b");
  });

  it("首末段原文的空白/零宽变体得到同一指纹（内部先规范化）", () => {
    const plain = createSnapshot({ meta, nodes: [paragraph("p1", "第一章 绪论"), paragraph("p2", "本章 小结。")] });
    const variant = createSnapshot({
      meta,
      nodes: [paragraph("p1", "  第一章\u200b\t绪论  "), paragraph("p2", "本章\u3000小结。\r\n")],
    });
    expect(variant.meta.hash).toBe(plain.meta.hash);
  });

  it("meta.hash 已给出时原样保留", () => {
    const snapshot = createSnapshot({ meta: { ...meta, hash: "given" }, nodes: [paragraph("p1", "甲")] });
    expect(snapshot.meta.hash).toBe("given");
  });

  it("缺省集合字段补为空数组", () => {
    const snapshot = createSnapshot({ meta, nodes: [] });
    expect(snapshot.sections).toEqual([]);
    expect(snapshot.styles).toEqual([]);
    expect(snapshot.pages).toEqual([]);
    expect(snapshot.references).toEqual([]);
    expect(snapshot.builtAt).toMatch(/^\d{4}-\d{2}-\d{2}T/);
  });

  it("样式集合不参与 v1 指纹：有无样式得到相同 meta.hash（契约已知限制）", () => {
    const styles: StyleInfo[] = [
      { styleId: "Normal", name: "正文", type: "paragraph", baseStyleId: null, baseStyleChain: ["Normal"], builtIn: true },
    ];
    const withStyle = createSnapshot({ meta, nodes: [paragraph("p1", "甲")], styles });
    const withoutStyle = createSnapshot({ meta, nodes: [paragraph("p1", "甲")] });
    expect(withStyle.meta.hash).toBe(withoutStyle.meta.hash);
    expect(withStyle.meta.hash).toBe(documentFingerprint({ paragraphCount: 1, firstText: "甲", lastText: "甲" }));
  });

  it("不修改入参节点", () => {
    const input = [paragraph("p1", "甲")];
    const before = JSON.stringify(input);
    createSnapshot({ meta, nodes: input });
    expect(JSON.stringify(input)).toBe(before);
  });
});

describe("linkNeighborHashes", () => {
  it("同类型相邻，跨类型互不影响", () => {
    const nodes = [
      paragraph("p1", "甲"),
      heading("h1", "标题", 1),
      paragraph("p2", "乙"),
      paragraph("p3", "丙"),
    ];
    const linked = linkNeighborHashes(nodes);
    expect(linked[0]!.neighborAfterHash).toBe(hashText("乙"));
    expect(linked[2]!.neighborBeforeHash).toBe(hashText("甲"));
    expect(linked[3]!.neighborBeforeHash).toBe(hashText("乙"));
    expect(linked[1]!.neighborBeforeHash).toBeNull();
    expect(linked[1]!.neighborAfterHash).toBeNull();
  });

  it("空数组返回空数组", () => {
    expect(linkNeighborHashes([])).toEqual([]);
  });
});

describe("neighborIndexMap", () => {
  it("给出同类型邻居下标", () => {
    const nodes = [paragraph("p1", "甲"), heading("h1", "标题", 1), paragraph("p2", "乙")];
    const map = neighborIndexMap(nodes);
    expect(map[0]).toEqual({ before: null, after: 2 });
    expect(map[1]).toEqual({ before: null, after: null });
    expect(map[2]).toEqual({ before: 0, after: null });
  });

  it("空数组返回空数组", () => {
    expect(neighborIndexMap([])).toEqual([]);
  });
});
