/**
 * 留白测量的"覆盖范围"摘要。
 *
 * 为什么要单独一层：分析器返回的 `pageCount` 是**本次分析的页数**。
 * 直接把它当文档总页数用，`maxPages: 10` 分析 30 页文档时会告诉模型
 * "共 10 页，未发现异常留白"——模型据此断定全文没问题，而剩下 20 页没看。
 *
 * 这类"部分结果被当成全部"的错误最难发现：数字自洽、语气肯定、
 * 用户没有任何理由怀疑。
 */

export interface AnalyzedCoverage {
  /** 本次分析的页数（分析器的历史字段）。 */
  pageCount: number;
  documentPageCount?: number;
  analyzedPageCount?: number;
  analyzedRange?: { from: number; to: number };
}

export interface CoverageSummary {
  totalPages: number;
  analyzedPages: number;
  /** true 表示只分析了文档的一部分。 */
  partial: boolean;
  /** 形如 "（第 2–11 页）"；没有范围信息时为空串。 */
  rangeText: string;
  /** 只分析了部分时给模型的明确警告；完整分析时为 undefined。 */
  samplingWarning?: string;
}

export function summarizeCoverage(analyzed: AnalyzedCoverage): CoverageSummary {
  const totalPages = analyzed.documentPageCount ?? analyzed.pageCount;
  const analyzedPages = analyzed.analyzedPageCount ?? analyzed.pageCount;
  const partial = analyzedPages < totalPages;
  const rangeText = analyzed.analyzedRange ? `（第 ${analyzed.analyzedRange.from}–${analyzed.analyzedRange.to} 页）` : "";
  return {
    totalPages,
    analyzedPages,
    partial,
    rangeText,
    ...(partial
      ? {
          samplingWarning:
            `只分析了 ${analyzedPages}/${totalPages} 页${rangeText}。` +
            `下面的"未发现问题"只对分析过的页面成立，不代表全文。`,
        }
      : {}),
  };
}
