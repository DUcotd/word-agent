/**
 * 页面与引用的读取能力。
 *
 * 为什么单独一个文件而不是塞进 reader.ts：reader 负责"整篇快照"（重、批量、分块），
 * 这里负责"按需单点查询"（轻、一次一两个）。两者失败模式不同——
 * 快照失败通常是文档太大，单点查询失败通常是该能力在旧版 Word 上不存在。
 * 混在一起会让错误处理变得含糊。
 *
 * 能力边界（计划 4.3.1）：Word.Page / Range.pages 属于 WordApiDesktop 1.2，
 * 不在所有 Word 版本上可用。拿不到时返回明确的 CapabilityMissing，
 * 而不是返回一个假页码——假页码会导致后续"按页码定位"全错。
 */

import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";

/** 页数查询结果。source 说明这个数字从哪来，便于判断可信度。 */
export interface PageCountResult {
  pageCount: number;
  source: "word-api" | "unavailable";
  detail: string;
}

/** 单个节点的页码查询结果。 */
export interface NodePageResult {
  pageIndex: number | null;
  source: "word-api" | "unavailable";
  detail: string;
}

/**
 * 查询文档总页数。
 *
 * 用 body.getRange("Start").pages 而不是 document.pages：
 * 后者在部分版本里只覆盖当前节，前者覆盖全文。
 */
export async function readPageCount(): Promise<PageCountResult> {
  try {
    return await runInWord(async (context) => {
      const pages = context.document.body.getRange("Start").pages;
      pages.load("items");
      await context.sync();
      const count = pages.items.length;
      return {
        pageCount: count,
        source: "word-api" as const,
        detail: `Word.Page API 返回 ${count} 页`,
      };
    });
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    // 旧版 Word 没有 pages 属性，这不是"错误"而是"不支持"，必须区分开。
    return {
      pageCount: 0,
      source: "unavailable",
      detail: `Word.Page API 不可用（${normalized.code}）：${normalized.message}。需要 WordApiDesktop 1.2（Windows 2502+）。`,
    };
  }
}

/**
 * 查询指定段落在第几页。
 *
 * 这是"按页定位"的基础。拿不到时返回 null 并说明原因，
 * 绝不用"估算的页码"糊弄——估算错一页，后续所有分页诊断都是错的。
 */
export async function readNodePage(paragraphIndex: number): Promise<NodePageResult> {
  try {
    return await runInWord(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();

      const paragraph = paragraphs.items[paragraphIndex];
      if (!paragraph) {
        throw new OfficeCallError("ItemNotFound", `段落下标越界：${paragraphIndex}`);
      }

      const range = paragraph.getRange("Content");
      const pages = range.pages;
      pages.load("items");
      await context.sync();

      const first = pages.items[0];
      if (!first) {
        return {
          pageIndex: null,
          source: "unavailable" as const,
          detail: "该段落没有关联页面（可能位于页眉页脚或文本框）",
        };
      }
      first.load("index");
      await context.sync();
      return {
        pageIndex: first.index,
        source: "word-api" as const,
        detail: `Word.Page.index = ${first.index}`,
      };
    });
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    return {
      pageIndex: null,
      source: "unavailable",
      detail: `页码查询失败（${normalized.code}）：${normalized.message}`,
    };
  }
}

/** 一条引用。 */
export interface CitationHit {
  paragraphIndex: number;
  anchorId: string;
  text: string;
  /** 命中的原始标记，例如 "[1]"、"[1,2]"、"［3］"（全角）。 */
  marker: string;
}

/** 引用扫描结果。 */
export interface CitationScanResult {
  citations: CitationHit[];
  /** 参考文献区起始段落；null 表示没找到。 */
  bibliographyStart: number | null;
  /** 被判定为参考文献区的段落索引（这些段落不得被上标操作修改）。 */
  bibliographyIndexes: number[];
  detail: string;
}

/** 默认引用模式：半角与全角方括号，支持 [1] / [1,2] / [1-3] / [1-3,5]。 */
export const DEFAULT_CITATION_PATTERN = "[\\[［]\\s*\\d+(?:\\s*[-–—~,，]\\s*\\d+)*\\s*[\\]］]";

/** 参考文献区标题的常见写法。 */
const BIBLIOGRAPHY_HEADINGS = [
  "参考文献",
  "引用文献",
  "参考资料",
  "文献列表",
  "references",
  "bibliography",
  "works cited",
];

/**
 * 扫描正文中的引用标记，并识别参考文献区。
 *
 * 为什么要识别参考文献区：用户说"把引用设成上标"时，参考文献列表里的 [1] 是条目编号，
 * 不该变成上标。不区分就会出现"参考文献整片被上标"的事故。
 */
export async function scanCitations(options: {
  pattern?: string;
  nodes: Array<{ anchorId: string; text: string; type: string }>;
}): Promise<CitationScanResult> {
  let regex: RegExp;
  try {
    regex = new RegExp(options.pattern ?? DEFAULT_CITATION_PATTERN, "g");
  } catch {
    regex = new RegExp(DEFAULT_CITATION_PATTERN, "g");
  }

  // 先找参考文献区起点：第一个匹配标题的段落。
  let bibliographyStart: number | null = null;
  const bibliographyIndexes: number[] = [];

  // 用显式循环而不是 forEach：forEach 的回调里对 let 变量的赋值
  // 会被 TS 的收窄分析判定为 never（它认为闭包可能在赋值前执行）。
  for (let index = 0; index < options.nodes.length; index += 1) {
    const text = options.nodes[index]!.text.trim();
    if (text.length === 0 || text.length > 30) continue;
    const lowered = text.toLowerCase();
    if (BIBLIOGRAPHY_HEADINGS.some((h) => lowered === h.toLowerCase() || lowered.startsWith(h.toLowerCase()))) {
      bibliographyStart = index;
      break;
    }
  }

  if (bibliographyStart !== null) {
    for (let i = bibliographyStart; i < options.nodes.length; i += 1) {
      bibliographyIndexes.push(i);
    }
  }

  const citations: CitationHit[] = [];
  options.nodes.forEach((node, index) => {
    // 参考文献区内的方括号是条目编号，不算正文引用。
    if (bibliographyIndexes.includes(index)) return;
    regex.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = regex.exec(node.text)) !== null) {
      citations.push({
        paragraphIndex: index,
        anchorId: node.anchorId,
        text: node.text,
        marker: match[0],
      });
      // 防止零宽匹配导致死循环。
      if (match.index === regex.lastIndex) regex.lastIndex += 1;
    }
  });

  return {
    citations,
    bibliographyStart,
    bibliographyIndexes,
    detail:
      bibliographyStart === null
        ? `找到 ${citations.length} 处引用；未识别到参考文献区`
        : `找到 ${citations.length} 处引用；参考文献区从第 ${bibliographyStart} 段开始（${bibliographyIndexes.length} 段）`,
  };
}
