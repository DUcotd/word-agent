import { describe, expect, it } from "vitest";
import { DEFAULT_PDF_ANALYZER_URL, CLASSIFICATION_LABEL, selectProblemPages, type AnalyzeResult } from "./client.js";

/**
 * 留白分析结果的处理逻辑必须能在 Node 里验证：
 * 服务端（Python）已经测过"怎么量"，这里测的是"量完之后怎么筛"。
 * 筛错了的后果很具体——要么把 30 页几何数据全塞进上下文（烧预算），
 * 要么把真正有问题的页漏掉（用户以为文档没问题）。
 */

function page(index: number, classification: AnalyzeResult["pages"][number]["blankSpace"]["classification"], bottomGapPt: number): AnalyzeResult["pages"][number] {
  return {
    index,
    width: 595.3,
    height: 841.9,
    margins: { top: 72, right: 90, bottom: 72, left: 90 },
    contentArea: { x0: 90, y0: 72, x1: 505, y1: 770 },
    textBlocks: [],
    imageBlocks: [],
    drawingBlocks: [],
    header: null,
    footer: null,
    coverage: 0.8,
    blankSpace: { bottomGapPt, topGapPt: 0, classification, reason: "test" },
  };
}

function result(pages: AnalyzeResult["pages"]): AnalyzeResult {
  return {
    ok: true,
    pageCount: pages.length,
    pages,
    documentContentArea: { x0: 90, y0: 72, x1: 505, y1: 770 },
    documentMargins: { top: 72, right: 90, bottom: 72, left: 90 },
  };
}

describe("selectProblemPages", () => {
  it("剔除 normal 与 whitelisted——它们不是问题", () => {
    const pages = [page(1, "normal", 0), page(2, "whitelisted", 300), page(3, "table-row-split", 120)];
    expect(selectProblemPages(result(pages)).map((p) => p.index)).toEqual([3]);
  });

  it("留白小于阈值的不算问题（排版正常抖动）", () => {
    const pages = [page(1, "paragraph-pagebreak", 10), page(2, "paragraph-pagebreak", 60)];
    expect(selectProblemPages(result(pages), { minGapPt: 40 }).map((p) => p.index)).toEqual([2]);
  });

  it("默认阈值是 40pt", () => {
    const pages = [page(1, "section-break", 39), page(2, "section-break", 41)];
    expect(selectProblemPages(result(pages)).map((p) => p.index)).toEqual([2]);
  });

  it("保留原页面顺序（用户按页翻）", () => {
    const pages = [page(5, "floating-object", 100), page(2, "table-row-split", 100), page(9, "style-inheritance", 100)];
    expect(selectProblemPages(result(pages)).map((p) => p.index)).toEqual([5, 2, 9]);
  });

  it("全部正常时返回空数组", () => {
    expect(selectProblemPages(result([page(1, "normal", 0), page(2, "whitelisted", 0)]))).toEqual([]);
  });
});

describe("CLASSIFICATION_LABEL", () => {
  it("每个分类都有中文标签（不能出现 undefined）", () => {
    const classifications: Array<keyof typeof CLASSIFICATION_LABEL> = [
      "normal",
      "paragraph-pagebreak",
      "table-row-split",
      "floating-object",
      "section-break",
      "style-inheritance",
      "whitelisted",
    ];
    for (const key of classifications) {
      expect(CLASSIFICATION_LABEL[key], key).toBeTruthy();
      expect(CLASSIFICATION_LABEL[key], key).not.toBe(key);
    }
  });
});

describe("默认地址", () => {
  it("与 services/pdf-analyzer 的 --port 默认值一致（5180）", () => {
    // 两边不一致的后果很具体：用户按默认装好也永远连不上。
    expect(DEFAULT_PDF_ANALYZER_URL).toBe("http://127.0.0.1:5180");
  });
});
