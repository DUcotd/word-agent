import { describe, expect, it } from "vitest";
import { AmbiguousAnchorError, type AnchorQuery } from "@word-agent/protocol";
import { createSnapshot } from "../snapshot/create.js";
import { hashText } from "../hashing.js";
import { heading, paragraph, snapshotOf } from "../testing/fixtures.js";
import {
  AnchorResolver,
  DEFAULT_ANCHOR_MAX_CANDIDATES,
  DEFAULT_ANCHOR_MARGIN,
  DEFAULT_ANCHOR_THRESHOLD,
  DEFAULT_ANCHOR_WEIGHTS,
} from "./resolver.js";

/** 构造三章文档：每章一个小节 + 若干正文段落。 */
function buildDoc(version = "v1") {
  const nodes = [
    heading("h1", "第一章 绪论", 1),
    paragraph("p1", "研究背景说明。"),
    paragraph("p2", "本章介绍研究动机与意义。"),
    heading("h2", "第二章 方法", 1),
    heading("h3", "2.1 数据采集", 2),
    paragraph("p3", "我们采用问卷法收集数据。"),
    paragraph("p4", "样本量为三百人。"),
    heading("h4", "2.2 研究方法", 2),
    paragraph("p5", "本文采用定量分析方法。"),
    paragraph("p6", "结论部分讨论局限性。"),
  ];
  return createSnapshot({ meta: { documentId: "d1", sessionId: "s1", hash: "h", version, fullName: null }, nodes });
}

function queryOf(overrides: Partial<AnchorQuery> & { targetText: string }): AnchorQuery {
  return {
    chapterPath: [],
    nodeType: "paragraph",
    targetTextHash: hashText(overrides.targetText),
    documentVersion: "v1",
    ...overrides,
  };
}

describe("AnchorResolver 默认配置", () => {
  it("默认权重、阈值、分差、候选上限与契约一致", () => {
    const resolver = new AnchorResolver();
    expect(resolver.options.weights).toEqual(DEFAULT_ANCHOR_WEIGHTS);
    expect(resolver.options.threshold).toBe(DEFAULT_ANCHOR_THRESHOLD);
    expect(resolver.options.margin).toBe(DEFAULT_ANCHOR_MARGIN);
    expect(resolver.options.maxCandidates).toBe(DEFAULT_ANCHOR_MAX_CANDIDATES);
    expect(DEFAULT_ANCHOR_WEIGHTS).toEqual({
      text: 0.45,
      neighborBefore: 0.15,
      neighborAfter: 0.15,
      chapterPath: 0.1,
      style: 0.07,
      page: 0.05,
      index: 0.03,
    });
  });

  it("部分覆盖时其余项保留默认值", () => {
    const resolver = new AnchorResolver({ threshold: 0.9, weights: { text: 1 } as never });
    expect(resolver.options.threshold).toBe(0.9);
    expect(resolver.options.margin).toBe(DEFAULT_ANCHOR_MARGIN);
    expect(resolver.options.weights.text).toBe(1);
    // 未覆盖的权重仍取默认
    expect(resolver.options.weights.page).toBe(DEFAULT_ANCHOR_WEIGHTS.page);
  });
});

describe("精确哈希命中", () => {
  it("唯一文本 → resolved 且分数很高", () => {
    const snapshot = buildDoc();
    const resolver = new AnchorResolver();
    const resolution = resolver.resolve(
      queryOf({ targetText: "本文采用定量分析方法。", chapterPath: ["第二章 方法", "2.2 研究方法"] }),
      snapshot,
    );

    expect(resolution.status).toBe("resolved");
    expect(resolution.anchorId).toBe("p5");
    expect(resolution.node?.anchorId).toBe("p5");
    expect(resolution.score).toBeGreaterThan(0.95);
    expect(resolution.reason).toContain("exact textHash");
    expect(resolution.candidates.length).toBeGreaterThan(0);
  });

  it("resolveOrThrow 在成功时返回节点", () => {
    const snapshot = buildDoc();
    const node = new AnchorResolver().resolveOrThrow(
      queryOf({ targetText: "样本量为三百人。" }),
      snapshot,
    );
    expect(node.anchorId).toBe("p4");
  });
});

describe("重复文本", () => {
  /** 同一句话出现三次，章节路径与邻居都不同。 */
  function repeatedDoc() {
    const nodes = [
      heading("h1", "第一章", 1),
      paragraph("p1", "重复的一句话。"),
      paragraph("p2", "讨论实验设备与耗材清单。"),
      heading("h2", "第二章", 1),
      paragraph("p3", "重复的一句话。"),
      paragraph("p4", "过渡段落乙。"),
      heading("h3", "第三章", 1),
      paragraph("p5", "重复的一句话。"),
      paragraph("p6", "结尾段落。"),
    ];
    return createSnapshot({ meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null }, nodes });
  }

  it("三处相同文本且无章节线索 → ambiguous", () => {
    const snapshot = repeatedDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "重复的一句话。" }),
      snapshot,
    );

    expect(resolution.status).toBe("ambiguous");
    expect(resolution.reason).toContain("ambiguous");
    expect(resolution.margin).toBeLessThan(DEFAULT_ANCHOR_MARGIN);
    expect(resolution.candidates.length).toBeGreaterThanOrEqual(3);
    expect(resolution.anchorId).toBeUndefined();
  });

  it("章节路径可消歧 → resolved 到对应章节", () => {
    const snapshot = repeatedDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "重复的一句话。", chapterPath: ["第二章"] }),
      snapshot,
    );

    expect(resolution.status).toBe("resolved");
    expect(resolution.anchorId).toBe("p3");
  });

  it("两侧邻居文本可进一步消歧", () => {
    const snapshot = repeatedDoc();
    // 真实查询来自上一份快照，前后邻居都会带上；只给单侧邻居时
    // 分差（≈0.107）小于默认 margin 0.12，按契约仍应判 ambiguous —— 见下一个用例
    const resolution = new AnchorResolver().resolve(
      queryOf({
        targetText: "重复的一句话。",
        neighborBeforeText: "过渡段落乙。",
        neighborAfterText: "结尾段落。",
      }),
      snapshot,
    );
    expect(resolution.status).toBe("resolved");
    expect(resolution.anchorId).toBe("p5");
    expect(resolution.margin).toBeGreaterThanOrEqual(DEFAULT_ANCHOR_MARGIN);
  });

  it("只给单侧邻居时分差不足，仍然判 ambiguous（失败关闭）", () => {
    const snapshot = repeatedDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "重复的一句话。", neighborAfterText: "结尾段落。" }),
      snapshot,
    );
    expect(resolution.status).toBe("ambiguous");
    expect(resolution.margin).toBeLessThan(DEFAULT_ANCHOR_MARGIN);
  });

  it("resolveOrThrow 在 ambiguous 时抛出并携带 resolution", () => {
    const snapshot = repeatedDoc();
    const query = queryOf({ targetText: "重复的一句话。" });

    try {
      new AnchorResolver().resolveOrThrow(query, snapshot);
      throw new Error("应当抛错");
    } catch (error) {
      expect(error).toBeInstanceOf(AmbiguousAnchorError);
      const anchorError = error as AmbiguousAnchorError;
      expect(anchorError.code).toBe("AmbiguousAnchor");
      expect(anchorError.resolution.status).toBe("ambiguous");
      expect(anchorError.resolution.candidates.length).toBeGreaterThanOrEqual(3);
    }
  });
});

describe("章节路径放宽", () => {
  it("章节内插入子小节 → 前缀匹配并在 reason 记录放宽", () => {
    const nodes = [
      heading("h1", "第二章", 1),
      heading("h2", "2.1 小节", 2),
      paragraph("p1", "目标段落内容。"),
    ];
    const snapshot = createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes,
    });
    // 查询路径比节点路径浅一级
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "目标段落内容。", chapterPath: ["第二章"] }),
      snapshot,
    );

    expect(resolution.status).toBe("resolved");
    expect(resolution.anchorId).toBe("p1");
    expect(resolution.reason).toContain("chapter-path-exact-miss");
    expect(resolution.reason).toContain("chapter-path-prefix-match");
  });

  it("章节被下移（节点路径更浅）→ 祖先匹配并记录放宽", () => {
    const nodes = [
      heading("h1", "第二章", 1),
      paragraph("p1", "目标段落内容。"),
    ];
    const snapshot = createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes,
    });
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "目标段落内容。", chapterPath: ["第二章", "2.1 小节"] }),
      snapshot,
    );

    expect(resolution.status).toBe("resolved");
    expect(resolution.reason).toContain("chapter-path-ancestor-match");
  });

  it("章节完全对不上 → 丢弃章节约束并在 reason 记录", () => {
    const nodes = [heading("h1", "第一章", 1), paragraph("p1", "目标段落内容。")];
    const snapshot = createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes,
    });
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "目标段落内容。", chapterPath: ["第九章 不存在"] }),
      snapshot,
    );

    expect(resolution.status).toBe("resolved");
    expect(resolution.reason).toContain("chapter-path-dropped");
    // 放宽后章节维度得 0，总分仍应过阈值（文本完全一致）
    expect(resolution.score).toBeGreaterThan(DEFAULT_ANCHOR_THRESHOLD);
  });

  it("未放宽时 reason 不含 relaxed 标记", () => {
    const nodes = [heading("h1", "第一章", 1), paragraph("p1", "目标段落内容。")];
    const snapshot = createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes,
    });
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "目标段落内容。", chapterPath: ["第一章"] }),
      snapshot,
    );
    expect(resolution.status).toBe("resolved");
    expect(resolution.reason).not.toContain("relaxed");
  });
});

describe("版本判定", () => {
  it("documentVersion 不匹配且哈希解释不了 → stale", () => {
    // 快照已推进到 v2，而查询来自 v1 且其目标文本在 v2 中已不存在：
    // 说明文档被外部改过，旧计划必须失效（计划 5.4）
    const snapshot = buildDoc("v2");
    const resolution = new AnchorResolver().resolve(
      queryOf({
        targetText: "本文采用定量分析方法。",
        targetTextHash: hashText("一句已经被人删掉的话。"),
        documentVersion: "v1",
      }),
      snapshot,
    );

    expect(resolution.status).toBe("stale");
    expect(resolution.reason).toContain("documentVersion mismatch");
  });

  it("版本不匹配但目标哈希仍存在 → 不判 stale（可归因于自身事务）", () => {
    const snapshot = buildDoc("v2");
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "本文采用定量分析方法。", documentVersion: "v1" }),
      snapshot,
    );
    // 该文本确实存在，因此上面应被哈希解释；这里单独验证解释路径
    expect(resolution.status).not.toBe("stale");
  });

  it("版本一致时正常解析", () => {
    const snapshot = buildDoc("v1");
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "本文采用定量分析方法。", documentVersion: "v1" }),
      snapshot,
    );
    expect(resolution.status).toBe("resolved");
  });
});

describe("无候选与低分", () => {
  it("节点类型无匹配 → not-found", () => {
    const snapshot = buildDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "任意文本", nodeType: "equation" }),
      snapshot,
    );
    expect(resolution.status).toBe("not-found");
    expect(resolution.candidates).toEqual([]);
    expect(resolution.reason).toContain("no candidate of requested nodeType");
  });

  it("文本完全无关 → not-found 且 reason 给出分数", () => {
    const snapshot = buildDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "完全不相关的另外一段文字内容甲乙丙丁" }),
      snapshot,
    );
    expect(resolution.status).toBe("not-found");
    expect(resolution.reason).toContain("below threshold");
  });

  it("空快照 → not-found", () => {
    const snapshot = snapshotOf([]);
    const resolution = new AnchorResolver().resolve(queryOf({ targetText: "任意" }), snapshot);
    expect(resolution.status).toBe("not-found");
  });

  it("resolveOrThrow 在 not-found 时抛错", () => {
    const snapshot = buildDoc();
    expect(() =>
      new AnchorResolver().resolveOrThrow(queryOf({ targetText: "无关内容甲乙丙丁戊己庚辛" }), snapshot),
    ).toThrow(AmbiguousAnchorError);
  });
});

describe("阈值与候选上限", () => {
  it("提高阈值使原本解析成功的查询变为 not-found", () => {
    const snapshot = buildDoc();
    const query = queryOf({ targetText: "样本量为三百人。", chapterPath: ["第九章"] });
    const lenient = new AnchorResolver({ threshold: 0.5 }).resolve(query, snapshot);
    const strict = new AnchorResolver({ threshold: 0.999 }).resolve(query, snapshot);

    expect(lenient.status).toBe("resolved");
    expect(strict.status).toBe("not-found");
  });

  it("maxCandidates 截断候选列表", () => {
    const nodes = Array.from({ length: 20 }, (_, i) => paragraph(`p${i}`, "相同的一句话。"));
    const snapshot = createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes,
    });
    const resolution = new AnchorResolver({ maxCandidates: 5 }).resolve(
      queryOf({ targetText: "相同的一句话。" }),
      snapshot,
    );
    expect(resolution.candidates).toHaveLength(5);
    expect(resolution.status).toBe("ambiguous");
  });

  it("权重设为 0 的维度不参与打分（按剩余权重归一）", () => {
    const snapshot = buildDoc();
    const resolver = new AnchorResolver({
      weights: { text: 1, neighborBefore: 0, neighborAfter: 0, chapterPath: 0, style: 0, page: 0, index: 0 },
    });
    const resolution = resolver.resolve(
      queryOf({ targetText: "本文采用定量分析方法。", chapterPath: ["完全不存在的章节"] }),
      snapshot,
    );
    // 只按文本打分，章节不匹配也不影响
    expect(resolution.status).toBe("resolved");
    expect(resolution.score).toBe(1);
  });
});

describe("评分维度", () => {
  it("breakdown 覆盖全部七个维度", () => {
    const snapshot = buildDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({
        targetText: "本文采用定量分析方法。",
        chapterPath: ["第二章 方法", "2.2 研究方法"],
        styleId: "Normal",
        originalPageIndex: 3,
        originalIndex: 8,
        neighborBeforeText: "样本量为三百人。",
        neighborAfterText: "结论部分讨论局限性。",
      }),
      snapshot,
    );

    const candidate = resolution.candidates.find((c) => c.anchorId === "p5")!;
    expect(Object.keys(candidate.breakdown).sort()).toEqual(
      ["chapterPath", "index", "neighborAfter", "neighborBefore", "page", "style", "text"].sort(),
    );
    // 精确文本 + 精确邻居 + 章节全等 → 高分；样式不符与页码未知各扣一部分
    expect(candidate.breakdown["text"]).toBe(1);
    expect(candidate.breakdown["neighborBefore"]).toBe(1);
    expect(candidate.breakdown["neighborAfter"]).toBe(1);
    expect(candidate.breakdown["chapterPath"]).toBe(1);
    expect(candidate.breakdown["style"]).toBe(0);
    expect(candidate.breakdown["page"]).toBe(0.5);
    expect(candidate.breakdown["index"]).toBe(1);
    // 0.45+0.15+0.15+0.10+0+0.05*0.5+0.03 = 0.905
    expect(candidate.score).toBeCloseTo(0.905, 5);
  });

  it("邻居哈希不匹配时退回到文本相似度", () => {
    const snapshot = buildDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "本文采用定量分析方法。", neighborBeforeText: "完全不同的前一段" }),
      snapshot,
    );
    const candidate = resolution.candidates.find((c) => c.anchorId === "p5")!;
    expect(candidate.breakdown["neighborBefore"]).toBeLessThan(0.5);
  });

  it("未提供邻居/样式/页码时给中性分而不是 0", () => {
    const snapshot = buildDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "本文采用定量分析方法。" }),
      snapshot,
    );
    const candidate = resolution.candidates.find((c) => c.anchorId === "p5")!;
    expect(candidate.breakdown["neighborBefore"]).toBe(0.5);
    expect(candidate.breakdown["neighborAfter"]).toBe(0.5);
    expect(candidate.breakdown["style"]).toBe(0.5);
    expect(candidate.breakdown["page"]).toBe(0.5);
    expect(candidate.breakdown["index"]).toBe(0.5);
  });

  it("样式不匹配记 0", () => {
    const snapshot = buildDoc();
    const resolution = new AnchorResolver().resolve(
      queryOf({ targetText: "本文采用定量分析方法。", styleId: "Heading1" }),
      snapshot,
    );
    const candidate = resolution.candidates.find((c) => c.anchorId === "p5")!;
    expect(candidate.breakdown["style"]).toBe(0);
  });

  it("页码与索引差距越大得分越低", () => {
    const nodes = [
      paragraph("p1", "目标文本内容。", { pageIndex: 1 }),
      paragraph("p2", "另一个段落。", { pageIndex: 20 }),
    ];
    const snapshot = createSnapshot({
      meta: { documentId: "d1", sessionId: "s1", hash: "h", version: "v1", fullName: null },
      nodes,
    });
    const near = new AnchorResolver().resolve(
      queryOf({ targetText: "目标文本内容。", originalPageIndex: 1, originalIndex: 0 }),
      snapshot,
    );
    const nearCandidate = near.candidates.find((c) => c.anchorId === "p1")!;
    expect(nearCandidate.breakdown["page"]).toBe(1);
    expect(nearCandidate.breakdown["index"]).toBe(1);

    const far = new AnchorResolver().resolve(
      queryOf({ targetText: "目标文本内容。", originalPageIndex: 11, originalIndex: 60 }),
      snapshot,
    );
    const farCandidate = far.candidates.find((c) => c.anchorId === "p1")!;
    expect(farCandidate.breakdown["page"]).toBe(0);
    expect(farCandidate.breakdown["index"]).toBe(0);
  });
});
