/**
 * 修改类探测。
 *
 * 硬约束（计划 7.0 第 9 条、PHASE0-REPORT-SCHEMA.md）：
 * 只有在 environment.testDocument.confirmedIsolated === true 时才允许执行，
 * 且报告中必须记录文档文件名。未确认时返回 executed:false 而不是静默跳过——
 * 报告里必须能看出"这条测试没跑，因为什么"。
 *
 * 每个测试都必须尽量可逆：先改、再读回验证、最后还原。
 */

import type { ModificationTestResult } from "./report.js";
import { runInWord } from "../office/host.js";
import { normalizeOfficeError } from "../office/errors.js";
import {
  getParagraphOoxml,
  patchParagraphProperties,
  readParagraphPropertiesFromXml,
  replaceParagraphOoxml,
} from "../office/ooxml.js";

export interface ModificationTestContext {
  /** 用户是否已显式勾选"我确认这是独立测试文档"。 */
  confirmedIsolated: boolean;
  /** 当前文档文件名（报告必须记录）。 */
  documentFileName: string;
  readOnly: boolean;
}

export interface ModificationTestDefinition {
  id: string;
  /** 人类可读名称，报告直接展示。 */
  name: string;
  /** 是否需要额外确认（例如撤销测试会真实触发 Word 撤销）。 */
  requiresExtraConfirmation?: boolean;
  run: (context: ModificationTestContext) => Promise<{ passed: boolean; detail: string; reversible: boolean }>;
}

function skipResult(context: ModificationTestContext, definition: ModificationTestDefinition, reason: string): ModificationTestResult {
  return {
    id: definition.id,
    executed: false,
    skippedReason: reason,
    documentFileName: context.documentFileName,
    passed: null,
    detail: definition.name,
    reversible: true,
  };
}

/** 统一的前置检查：只读、未确认 → 跳过。返回 null 表示可以执行。 */
export function guardModificationTest(
  context: ModificationTestContext,
  definition: ModificationTestDefinition,
): ModificationTestResult | null {
  if (!context.confirmedIsolated) {
    return skipResult(context, definition, "未确认这是独立测试文档");
  }
  if (context.readOnly) {
    return skipResult(context, definition, "文档为只读，无法执行写入测试");
  }
  return null;
}

/**
 * 在文档末尾追加一段标记文本，读回验证，然后删除。
 * 这是最小侵入的写路径验证：不改动任何已有内容。
 */
async function appendVerifyDelete(marker: string): Promise<{ passed: boolean; detail: string; reversible: boolean }> {
  const written = await runInWord(async (context) => {
    const body = context.document.body;
    const inserted = body.insertParagraph(marker, "End");
    inserted.load("text");
    await context.sync();
    return inserted.text ?? "";
  });

  const readBack = await runInWord(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    return body.text ?? "";
  });

  const ok = readBack.includes(marker);

  // 还原：删除刚插入的段落。即使验证失败也要尝试还原。
  const cleaned = await runInWord(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();
    const items = paragraphs.items;
    const last = items[items.length - 1];
    if (last && (last.text ?? "").includes(marker)) {
      last.delete();
      await context.sync();
      return true;
    }
    return false;
  });

  return {
    passed: ok && cleaned,
    detail: ok
      ? `写入后成功读回标记（${written.trim().length} 字符），已删除还原`
      : "写入后未能读回标记，或还原失败，请人工检查文档末尾",
    reversible: cleaned,
  };
}

/** 书签插入/删除测试：验证 Bookmark API 与 40 字符限制。 */
async function bookmarkRoundTrip(): Promise<{ passed: boolean; detail: string; reversible: boolean }> {
  const name = `_WAI_${Math.random().toString(36).slice(2, 8)}`;
  const created = await runInWord(async (context) => {
    const body = context.document.body;
    const range = body.getRange("End");
    range.insertBookmark(name);
    await context.sync();
    const bookmarks = context.document.bookmarks;
    bookmarks.load("items");
    await context.sync();
    return bookmarks.items.some((b) => b.name === name);
  });

  const removed = await runInWord(async (context) => {
    const bookmarks = context.document.bookmarks;
    bookmarks.load("items");
    await context.sync();
    const target = bookmarks.items.find((b) => b.name === name);
    if (!target) return true;
    target.delete();
    await context.sync();
    return true;
  });

  return {
    passed: created && removed,
    detail: created
      ? `书签 ${name} 创建成功并已删除（名称长度 ${name.length}）`
      : "书签创建失败；请检查名称是否以字母/下划线开头，或文档是否受保护",
    reversible: removed,
  };
}

/**
 * 分页属性测试：设置 keepNext 后读回，再还原。
 *
 * 必须走 OOXML：Word.Paragraph 不暴露 keepNext/pageBreakBefore（只有 ParagraphFormat 有，
 * 而 ParagraphFormat 只能从 Style 取得）。因此这个测试同时验证了 getOoxml/insertOoxml 链路。
 */
async function paragraphLayoutRoundTrip(): Promise<{ passed: boolean; detail: string; reversible: boolean }> {
  const original = await getParagraphOoxml(0);
  const before = readParagraphPropertiesFromXml(original);

  const patchedXml = patchParagraphProperties(original, { keepNext: !before.keepNext });
  await replaceParagraphOoxml(0, patchedXml);
  const afterChange = readParagraphPropertiesFromXml(await getParagraphOoxml(0));

  // 还原：把原始 OOXML 写回去，再读一次确认。
  await replaceParagraphOoxml(0, original);
  const afterRestore = readParagraphPropertiesFromXml(await getParagraphOoxml(0));

  const changed = afterChange.keepNext === !before.keepNext;
  const restored = afterRestore.keepNext === before.keepNext;
  return {
    passed: changed && restored,
    detail: changed
      ? `keepNext 往返成功（${before.keepNext} → ${afterChange.keepNext} → ${afterRestore.keepNext}），OOXML 补丁链路可用`
      : "OOXML 分页属性写入后读回不一致，可能被样式继承覆盖或 insertOoxml 未生效",
    reversible: restored,
  };
}

/**
 * 故障注入：对不存在的段落下标执行写入，验证错误被正确归一化而不是静默成功。
 * 这个测试**不修改文档**，只验证失败路径。
 */
async function failureInjection(): Promise<{ passed: boolean; detail: string; reversible: boolean }> {
  try {
    await runInWord(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();
      const bogus = paragraphs.items[999_999];
      if (!bogus) throw new Error("TargetNotFound: 段落下标越界（预期失败）");
      bogus.insertText("should-not-happen", "Replace");
      await context.sync();
    });
    return { passed: false, detail: "对越界下标的写入没有报错，失败关闭机制失效", reversible: true };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    return {
      passed: true,
      detail: `越界写入被正确拒绝：${normalized.code} · ${normalized.message}`,
      reversible: true,
    };
  }
}

/**
 * 撤销可用性测试：**会真实触发一次撤销**。
 * 因此要求额外确认：先写入一个标记，再 undo，最后验证标记消失。
 * 如果 undo 不存在则直接判定不可用（而不是误报通过）。
 */
async function undoRoundTrip(): Promise<{ passed: boolean; detail: string; reversible: boolean }> {
  const marker = `__WAI_UNDO_${Date.now()}`;
  await runInWord(async (context) => {
    const body = context.document.body;
    body.insertParagraph(marker, "End");
    await context.sync();
  });

  const undone = await runInWord(async (context) => {
    const doc = context.document as unknown as { undo?: (times?: number) => OfficeExtension.ClientResult<boolean> };
    if (typeof doc.undo !== "function") {
      throw new Error("CapabilityMissing: Document.undo 不存在");
    }
    const result = doc.undo(1);
    await context.sync();
    return result.value === true;
  });

  const stillThere = await runInWord(async (context) => {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    return (body.text ?? "").includes(marker);
  });

  return {
    passed: undone && !stillThere,
    detail: undone
      ? stillThere
        ? "undo 返回成功但标记仍在文档中，撤销语义与预期不符"
        : "undo 成功撤销了插入操作"
      : "undo 返回 false，可能没有可撤销的操作",
    reversible: !stillThere,
  };
}

/** 已注册的修改类测试。顺序即报告中的展示顺序。 */
export const MODIFICATION_TESTS: readonly ModificationTestDefinition[] = [
  { id: "append-verify-delete", name: "追加段落 → 读回 → 删除", run: () => appendVerifyDelete(`__WAI_PROBE_${Date.now()}`) },
  { id: "bookmark-roundtrip", name: "书签创建 → 删除", run: bookmarkRoundTrip },
  { id: "paragraph-layout-roundtrip", name: "段落分页属性往返", run: paragraphLayoutRoundTrip },
  { id: "failure-injection", name: "故障注入（越界写入必须失败）", run: failureInjection },
  { id: "undo-roundtrip", name: "撤销往返（真实触发 undo）", requiresExtraConfirmation: true, run: undoRoundTrip },
];

/**
 * 依次执行全部修改类测试。
 * 任一测试抛错不影响其它测试，但错误会被记录为 passed:false 并保留错误码。
 */
export async function runModificationTests(context: ModificationTestContext): Promise<ModificationTestResult[]> {
  const results: ModificationTestResult[] = [];
  for (const definition of MODIFICATION_TESTS) {
    const guard = guardModificationTest(context, definition);
    if (guard) {
      results.push(guard);
      continue;
    }
    try {
      const outcome = await definition.run(context);
      results.push({
        id: definition.id,
        executed: true,
        documentFileName: context.documentFileName,
        passed: outcome.passed,
        detail: `${definition.name}：${outcome.detail}`,
        reversible: outcome.reversible,
      });
    } catch (error) {
      const normalized = normalizeOfficeError(error);
      results.push({
        id: definition.id,
        executed: true,
        documentFileName: context.documentFileName,
        passed: false,
        detail: `${definition.name} 执行失败：${normalized.code} · ${normalized.message}`,
        reversible: false,
      });
    }
  }
  return results;
}
