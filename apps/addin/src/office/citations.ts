/**
 * 引用标记（[1] / [1,2] / [1-3]）的**子范围**上标。
 *
 * 为什么需要单独一个模块：之前的 setSuperscript 是把整段设成上标，
 * 结果是"引用所在的那句话整句变上标"——这在论文里是明显错误，
 * 用户一眼就能看出 AI 没理解"只把 [1] 变上标"。
 *
 * 做法：用 Range.search 在段内定位每个引用标记，拿到的是**独立 Range**，
 * 只对这些 Range 设置 font.superscript，正文其他字符不受影响。
 *
 * 能力边界：
 * - search 属于 WordApi 1.1，桌面版 Word 与 Word Online 均可用；
 * - 通配符搜索（matchWildcards）在部分旧版实现上行为不一致，因此这里
 *   优先用字面量搜索：先搜 "[1]"，再逐段枚举命中的编号，不依赖通配符；
 * - 搜索上限：一段内引用超过 50 处几乎不可能，超过则停止并如实报告，
 *   避免一个畸形段落把整个任务拖死。
 */

import type { VerificationCheck } from "@word-agent/protocol";
import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";

/** 默认引用识别：方括号内是数字、逗号、短横线、空格，例如 [1]、[1,2]、[1-3]、[1, 2]。 */
export const DEFAULT_CITATION_PATTERN = "\\[\\s*\\d+(?:\\s*[-,，–]\\s*\\d+)*\\s*\\]";

/** 单段内最多处理的引用数，防止畸形段落拖死任务。 */
const MAX_MATCHES_PER_PARAGRAPH = 50;

export interface SuperscriptRangeOutcome {
  changed: string[];
  already: string[];
  checks: VerificationCheck[];
  undoSteps: number;
  writeUncertain?: boolean;
}

/** 段落文本 + 每个引用片段的位置（供 dryRun 预览与断言）。 */
export interface CitationMatch {
  text: string;
  start: number;
  end: number;
}

/**
 * 纯函数：在给定文本里找出所有引用标记的位置。
 *
 * 单独抽出来是为了可单测——Range.search 需要真实 Word 才能跑，
 * 而"正则是否把 [1-3] 和 [1] 都识别对"这件事完全可以在 Node 里验证。
 */
export function findCitationMatches(text: string, pattern: string = DEFAULT_CITATION_PATTERN, limit = MAX_MATCHES_PER_PARAGRAPH): CitationMatch[] {
  let regex: RegExp;
  try {
    regex = new RegExp(pattern, "g");
  } catch {
    // 模型给的正则可能不合法：回退到默认模式而不是让整个工具失败。
    regex = new RegExp(DEFAULT_CITATION_PATTERN, "g");
  }
  const matches: CitationMatch[] = [];
  let match: RegExpExecArray | null;
  let guard = 0;
  while ((match = regex.exec(text)) !== null) {
    if (match[0].length === 0) {
      // 零宽匹配会让 exec 原地打转，必须手动前进。
      regex.lastIndex += 1;
      continue;
    }
    matches.push({ text: match[0], start: match.index, end: match.index + match[0].length });
    guard += 1;
    if (guard >= limit) break;
  }
  return matches;
}

export async function superscriptCitations(
  targets: Array<{ index: number; text?: string }>,
  options: { dryRun: boolean; pattern?: string },
): Promise<SuperscriptRangeOutcome> {
  return runInWord(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();

    const selected = targets.map(({ index, text }) => {
      const paragraph = paragraphs.items[index];
      if (!paragraph) throw new OfficeCallError("ItemNotFound", `段落下标越界：${index}`);
      paragraph.load("text");
      const range = paragraph.getRange("Content");
      range.load("text");
      return { paragraph, range, index, expected: text };
    });
    await context.sync();

    const searches = selected.flatMap(({ paragraph, range, index, expected }) => {
      if (expected !== undefined && paragraph.text !== expected) {
        throw new OfficeCallError("InvalidArgument", `第 ${index + 1} 段已变化，请重新预览。`);
      }
      const matches = findCitationMatches(range.text ?? "", options.pattern, MAX_MATCHES_PER_PARAGRAPH + 1);
      if (matches.length > MAX_MATCHES_PER_PARAGRAPH) {
        throw new OfficeCallError("InvalidArgument", `第 ${index + 1} 段的引用超过 ${MAX_MATCHES_PER_PARAGRAPH} 处，请缩小处理范围。`);
      }
      const counts = new Map<string, number>();
      for (const { text } of matches) counts.set(text, (counts.get(text) ?? 0) + 1);
      return [...counts].map(([text, count]) => {
        const found = range.search(text, { matchCase: true, matchWildcards: false, ignorePunct: false, ignoreSpace: false });
        found.load("items");
        return { text, count, found, index };
      });
    });
    if (searches.length === 0) return { changed: [], already: [], checks: [], undoSteps: 0 };
    await context.sync();

    const matches = searches.flatMap(({ text, count, found, index }) => {
      if (found.items.length !== count) {
        throw new OfficeCallError("ItemNotFound", `第 ${index + 1} 段的 ${text} 无法逐个定位，文档未修改。`);
      }
      return found.items.map((range) => {
        range.load("text");
        range.font.load("superscript");
        return { range, text, index };
      });
    });
    await context.sync();
    if (matches.some(({ range, text }) => range.text !== text)) {
      throw new OfficeCallError("InvalidArgument", "部分引用与预览不一致，文档未修改。");
    }

    const changes = matches.filter(({ range }) => range.font.superscript !== true);
    const already = matches.filter(({ range }) => range.font.superscript === true).map(({ text }) => text);
    const changed = changes.map(({ text }) => text);
    if (options.dryRun) return { changed, already, checks: [], undoSteps: 0 };

    let undoSteps = 0;
    try {
      if (changes.length > 0) {
        for (const { range } of changes) range.font.superscript = true;
        await context.sync();
        undoSteps = 1;
        for (const { range } of matches) range.font.load("superscript");
        await context.sync();
      }
      const checks = matches.map(({ range, text, index }) => ({
        name: `第 ${index + 1} 段 ${text} 上标`,
        expected: true,
        actual: range.font.superscript ?? null,
        passed: range.font.superscript === true,
      }));
      return { changed, already, undoSteps, checks, writeUncertain: checks.some((check) => !check.passed) };
    } catch (error) {
      return {
        changed, already, undoSteps, writeUncertain: true,
        checks: [{ name: "读取引用上标", expected: true, actual: normalizeOfficeError(error).message, passed: false }],
      };
    }
  });
}
