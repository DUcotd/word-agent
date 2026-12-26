import { describe, expect, it } from "vitest";
import { summarizeCoverage } from "./pageCoverage.js";

/**
 * "部分结果被当成全部"是最难发现的错误：
 * 数字自洽、语气肯定，用户没有任何理由怀疑。
 *
 * 真实场景：30 页论文，模型为了省时间传 `maxPages: 10`，
 * 分析器返回 `pageCount: 10`。如果把 10 当总页数，
 * 得到的就是"共 10 页，未发现异常留白"——一句完全错误、但看起来很确定的结论。
 */

describe("summarizeCoverage", () => {
  it("完整分析时不算 partial，也不给警告", () => {
    const r = summarizeCoverage({ pageCount: 30, documentPageCount: 30, analyzedPageCount: 30 });
    expect(r.partial).toBe(false);
    expect(r.totalPages).toBe(30);
    expect(r.samplingWarning).toBeUndefined();
  });

  it("只分析一部分时必须给警告（这是最重要的一条）", () => {
    const r = summarizeCoverage({ pageCount: 10, documentPageCount: 30, analyzedPageCount: 10 });
    expect(r.partial).toBe(true);
    expect(r.totalPages).toBe(30);
    expect(r.analyzedPages).toBe(10);
    expect(r.samplingWarning).toContain("10/30");
    expect(r.samplingWarning).toContain("不代表全文");
  });

  it("带页码范围时把范围写进警告", () => {
    const r = summarizeCoverage({
      pageCount: 10,
      documentPageCount: 30,
      analyzedPageCount: 10,
      analyzedRange: { from: 2, to: 11 },
    });
    expect(r.rangeText).toBe("（第 2–11 页）");
    expect(r.samplingWarning).toContain("第 2–11 页");
  });

  it("旧版分析器没有新字段时，退化为按 pageCount 判断（不误报 partial）", () => {
    const r = summarizeCoverage({ pageCount: 7 });
    expect(r.totalPages).toBe(7);
    expect(r.analyzedPages).toBe(7);
    expect(r.partial).toBe(false);
  });

  it("旧版分析器 + 范围时无法判断完整性，按完整处理（不制造假警告）", () => {
    // 没有 documentPageCount 就无从比较；宁可不说，也不要编一个"可能不全"。
    const r = summarizeCoverage({ pageCount: 5, analyzedRange: { from: 1, to: 5 } });
    expect(r.partial).toBe(false);
  });
});
