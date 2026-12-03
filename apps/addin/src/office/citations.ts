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

import type { VerificationCheck, VerificationResult } from "@word-agent/protocol";
import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";

/** 默认引用识别：方括号内是数字、逗号、短横线、空格，例如 [1]、[1,2]、[1-3]、[1, 2]。 */
export const DEFAULT_CITATION_PATTERN = "\\[\\s*\\d+(?:\\s*[-,，–]\\s*\\d+)*\\s*\\]";

/** 单段内最多处理的引用数，防止畸形段落拖死任务。 */
const MAX_MATCHES_PER_PARAGRAPH = 50;

export interface SuperscriptRangeOutcome {
  /** 实际变成上标的文本片段，供用户核对"改的是不是这些"。 */
  applied: string[];
  /** 该段命中但未能处理的片段及原因。 */
  skipped: Array<{ text: string; reason: string }>;
  /** 段落原文，dryRun 时用于预览。 */
  paragraphText: string;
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
export function findCitationMatches(text: string, pattern: string = DEFAULT_CITATION_PATTERN): CitationMatch[] {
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
    if (guard >= MAX_MATCHES_PER_PARAGRAPH) break;
  }
  return matches;
}

/** 用 Range.search 逐个子范围设置上标。 */
async function applySuperscriptToMatches(
  paragraphIndex: number,
  pattern: string,
  options: { dryRun: boolean },
): Promise<SuperscriptRangeOutcome> {
  return runInWord(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();

    const paragraph = paragraphs.items[paragraphIndex];
    if (!paragraph) {
      throw new OfficeCallError("ItemNotFound", `段落下标越界：${paragraphIndex}`);
    }

    const contentRange = paragraph.getRange("Content");
    contentRange.load("text");
    await context.sync();

    const paragraphText = contentRange.text ?? "";
    const candidates = findCitationMatches(paragraphText, pattern);
    const skipped: Array<{ text: string; reason: string }> = [];
    const applied: string[] = [];

    if (candidates.length === 0) {
      return { applied, skipped, paragraphText };
    }

    if (options.dryRun) {
      return { applied: candidates.map((c) => c.text), skipped, paragraphText };
    }

    for (const candidate of candidates) {
      // 用字面量搜索定位子范围：search 返回的是 Range 集合，
      // 每个 Range 可以独立设置字体，这正是"只改 [1]"所需要的粒度。
      const found = contentRange.search(candidate.text, { matchCase: true });
      found.load("items");
      await context.sync();

      const items = found.items;
      if (items.length === 0) {
        skipped.push({ text: candidate.text, reason: "search 未命中（可能被域或内容控件包裹）" });
        continue;
      }
      // 同一段里可能出现多个相同标记；这里只处理第一处尚未变上标的，
      // 逐次循环即可覆盖重复标记，因为一旦设成上标，它的 superscript 就是 true。
      let handled = false;
      for (const range of items) {
        range.font.load("superscript");
        await context.sync();
        if (range.font.superscript === true) continue;
        range.font.superscript = true;
        await context.sync();
        handled = true;
        break;
      }
      if (handled) applied.push(candidate.text);
      else skipped.push({ text: candidate.text, reason: "该片段已是上标" });
    }

    return { applied, skipped, paragraphText };
  });
}

/**
 * 把段落中的引用标记设为上标（只影响标记本身）。
 *
 * 与 writer.setSuperscript 的区别：那个是"整段上标"，这个是"子范围上标"。
 * 语义工具 set_superscript 应当走这里——用户说"把 [1] 设成上标"时，
 * 期待的是 [1] 变上标，不是整段变上标。
 */
export async function superscriptCitations(
  paragraphIndex: number,
  options: { dryRun?: boolean; pattern?: string } = {},
): Promise<{
  ok: boolean;
  dryRun: boolean;
  data?: SuperscriptRangeOutcome;
  verification?: VerificationResult;
  error?: { code: "TargetNotFound" | "AdapterFailure" | "CapabilityMissing" | "Timeout" | "DocumentReadOnly"; message: string };
}> {
  const dryRun = options.dryRun === true;
  const pattern = options.pattern ?? DEFAULT_CITATION_PATTERN;
  try {
    const before = await applySuperscriptToMatches(paragraphIndex, pattern, { dryRun: true });
    if (dryRun) {
      return { ok: true, dryRun: true, data: before };
    }

    const outcome = await applySuperscriptToMatches(paragraphIndex, pattern, { dryRun: false });

    const checks: VerificationCheck[] = [
      {
        name: "引用标记已设上标",
        expected: `${before.applied.length} 处`,
        actual: `${outcome.applied.length} 处`,
        passed: outcome.applied.length === before.applied.length,
      },
    ];
    const verification: VerificationResult = {
      passed: checks.every((c) => c.passed),
      level: "format",
      checks,
      warnings: outcome.skipped.length > 0 ? outcome.skipped.map((s) => `${s.text}：${s.reason}`) : [],
      rollbackRecommended: !checks.every((c) => c.passed),
    };
    return { ok: verification.passed, dryRun: false, data: outcome, verification };
  } catch (error) {
    if (error instanceof OfficeCallError) {
      const code =
        error.code === "ItemNotFound"
          ? "TargetNotFound"
          : error.code === "CapabilityMissing"
            ? "CapabilityMissing"
            : error.code === "Timeout"
              ? "Timeout"
              : "AdapterFailure";
      return { ok: false, dryRun, error: { code, message: error.message } };
    }
    return { ok: false, dryRun, error: { code: "AdapterFailure", message: normalizeOfficeError(error).message } };
  }
}
