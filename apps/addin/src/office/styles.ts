/**
 * 样式名解析。
 *
 * 为什么需要这一层：Office.js 的 `range.style` 只认**文档里真实存在的本地化名称**。
 * 中文版 Word 里没有「Heading 1」，只有「标题 1」；模型按英文习惯传参时，
 * 直接赋值会抛 GeneralException，而错误信息完全看不出"这是本地化差异"。
 *
 * 解析策略（按优先级）：
 * 1. 精确匹配 nameLocal（最常见：用户直接说「标题 1」）；
 * 2. 忽略大小写与多余空格后匹配 nameLocal；
 * 3. 内置样式别名映射（Heading 1 ↔ 标题 1 ↔ heading1）；
 * 4. 都失败 → 返回可用样式列表，让模型自己纠正，而不是猜一个相近的样式。
 *
 * 刻意**不**做"模糊匹配到最相似的样式"：把「标题 1」错配成「标题 2」
 * 会静默改错文档层级，比直接失败危险得多。
 */

import { normalizeOfficeError } from "./errors.js";
import { runInWord } from "./host.js";

/** 内置样式的跨语言别名。键为归一化后的名字（小写、去空格）。 */
const BUILTIN_ALIASES: Record<string, string[]> = {
  heading1: ["Heading 1", "标题 1", "标题1", "heading 1"],
  heading2: ["Heading 2", "标题 2", "标题2", "heading 2"],
  heading3: ["Heading 3", "标题 3", "标题3", "heading 3"],
  heading4: ["Heading 4", "标题 4", "标题4", "heading 4"],
  heading5: ["Heading 5", "标题 5", "标题5", "heading 5"],
  heading6: ["Heading 6", "标题 6", "标题6", "heading 6"],
  normal: ["Normal", "正文", "常规"],
  title: ["Title", "标题"],
  subtitle: ["Subtitle", "副标题"],
  caption: ["Caption", "题注"],
};

/** 归一化：去掉所有空白并转小写，让「标题 1」「标题1」「标题  1」视为同一个。 */
export function normalizeStyleName(name: string): string {
  return name.replace(/\s+/g, "").toLowerCase();
}

/** 由用户输入推导出候选名称（含别名），用于与文档里的样式表比对。 */
export function styleCandidates(requested: string): string[] {
  const normalized = normalizeStyleName(requested);
  const out = new Set<string>([requested]);
  for (const aliases of Object.values(BUILTIN_ALIASES)) {
    if (aliases.some((alias) => normalizeStyleName(alias) === normalized)) {
      for (const alias of aliases) out.add(alias);
    }
  }
  // "heading 1" 这种带空格的写法也归一到无空格形式再试一次。
  const compact = normalized.replace(/[\s_-]/g, "");
  for (const aliases of Object.values(BUILTIN_ALIASES)) {
    if (aliases.some((alias) => normalizeStyleName(alias).replace(/[\s_-]/g, "") === compact)) {
      for (const alias of aliases) out.add(alias);
    }
  }
  return [...out];
}

export interface StyleResolution {
  ok: true;
  /** 文档里真实存在的样式名，可直接赋给 range.style。 */
  name: string;
  /** 用户传入的名称（用于日志与提示）。 */
  requested: string;
}

export interface StyleResolutionFailure {
  ok: false;
  message: string;
  /** 文档里可用的样式名，供模型自我纠正。 */
  available: string[];
}

/**
 * 纯函数版解析：把"文档里有哪些样式"注入进来，便于单测。
 * 真实调用由 resolveStyleName 负责取样式表。
 */
export function matchStyle(
  requested: string,
  availableNames: string[],
): StyleResolution | StyleResolutionFailure {
  const exact = availableNames.find((name) => name === requested);
  if (exact) return { ok: true, name: exact, requested };

  const normalizedRequested = normalizeStyleName(requested);
  const caseInsensitive = availableNames.find((name) => normalizeStyleName(name) === normalizedRequested);
  if (caseInsensitive) return { ok: true, name: caseInsensitive, requested };

  const candidates = styleCandidates(requested).map(normalizeStyleName);
  const aliasHit = availableNames.find((name) => candidates.includes(normalizeStyleName(name)));
  if (aliasHit) return { ok: true, name: aliasHit, requested };

  return {
    ok: false,
    message: `样式「${requested}」在文档中不存在。请使用文档里已有的样式名。`,
    available: availableNames.slice(0, 40),
  };
}

/** 从当前文档读出全部样式名（nameLocal 优先），再解析目标样式。 */
export async function resolveStyleName(requested: string): Promise<StyleResolution | StyleResolutionFailure> {
  try {
    const names = await runInWord(async (context) => {
      const styles = context.document.styles;
      styles.load("items");
      await context.sync();
      const out: string[] = [];
      for (const style of styles.items) {
        // nameLocal 是本地化名称，正是 range.style 接受的形式。
        // 不退回 style.name：Office.js 的 Style 没有暴露 name（只有 nameLocal），
        // 写一个不存在的属性只会得到 undefined，反而掩盖问题。
        const name = (style as unknown as { nameLocal?: string }).nameLocal;
        if (typeof name === "string" && name.length > 0) out.push(name);
      }
      return out;
    });
    return matchStyle(requested, names);
  } catch (error) {
    return {
      ok: false,
      message: `读取文档样式表失败：${normalizeOfficeError(error).message}`,
      available: [],
    };
  }
}
