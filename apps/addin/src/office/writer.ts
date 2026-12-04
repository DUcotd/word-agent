/**
 * 语义写操作。
 *
 * 每个写操作都必须同时支持：
 * - dryRun：只算出"将要改什么"，不写文档；
 * - verify：写完后读回实际值并与期望比对。
 *
 * 为什么把两者放进同一个函数：如果 dryRun 与真实执行走不同代码路径，
 * 预览就会与实际结果不一致——这正是"用户批准的计划"最不能出现的问题。
 */

import type { ToolErrorCode, VerificationCheck, VerificationResult } from "@word-agent/protocol";
import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";
import {
  getParagraphOoxml,
  getTableRowOoxml,
  patchParagraphProperties,
  patchTableRowProperties,
  readParagraphPropertiesFromXml,
  readTableRowPropertiesFromXml,
  replaceParagraphOoxml,
  replaceTableRowOoxml,
  type ParagraphLayoutPatch,
  type TableRowPatch,
} from "./ooxml.js";

/** 写操作统一结果。ok=false 时 error 一定有值，避免调用方猜。 */
export interface WriteOutcome<T = unknown> {
  ok: boolean;
  dryRun: boolean;
  /** dryRun 时的"将发生什么"；真实执行时是实际结果。 */
  data?: T;
  verification?: VerificationResult;
  error?: { code: ToolErrorCode; message: string };
}

/** 目标定位：段落索引优先，其次选区，最后文档末尾。语义工具最终由 AnchorResolver 解析成这些索引。 */
export interface TargetRef {
  paragraphIndex?: number;
  /** 使用当前选区作为目标。 */
  useSelection?: boolean;
  /**
   * 文档末尾。
   *
   * 为什么不能拿"选区末尾"凑合：insert_text 的 position=end 语义是**文档末尾**，
   * 而选区可能停在文档中间。用 useSelection 会让"追加到文末"变成
   * "插入到光标处"——一个几乎不会被发现的错误（插入确实成功了，只是位置错了）。
   */
  documentEnd?: boolean;
}

export interface FontFormatInput {
  fontName?: string;
  fontSize?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: "none" | "single" | "double" | "dotted" | "wave";
  color?: string;
  superscript?: boolean;
  subscript?: boolean;
  highlightColor?: string;
}

export interface ParagraphFormatInput {
  alignment?: "left" | "centered" | "right" | "justified";
  firstLineIndent?: number;
  leftIndent?: number;
  rightIndent?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  /**
   * 固定行距，单位**磅**。
   * 注意：1.5 磅会把文字挤成一团。要"1.5 倍行距"请用 lineSpacingMultiple。
   */
  lineSpacing?: number;
  /** 倍行距（1.5 = 1.5 倍）。走 OOXML，Office.js 没有对应属性。 */
  lineSpacingMultiple?: number;
  /** 首行缩进，单位**字符**（2 = 缩进 2 字符）。走 OOXML。 */
  firstLineIndentChars?: number;
  /** 左缩进，单位**字符**。走 OOXML。 */
  leftIndentChars?: number;
  /** 右缩进，单位**字符**。走 OOXML。 */
  rightIndentChars?: number;
  lineUnitBefore?: number;
  lineUnitAfter?: number;
}

const UNDERLINE_MAP: Record<NonNullable<FontFormatInput["underline"]>, string> = {
  none: "None",
  single: "Single",
  double: "Double",
  dotted: "Dotted",
  wave: "Wave",
};

const ALIGNMENT_MAP: Record<NonNullable<ParagraphFormatInput["alignment"]>, string> = {
  left: "Left",
  centered: "Centered",
  right: "Right",
  justified: "Justified",
};

function toOutcomeError(error: unknown): { code: ToolErrorCode; message: string } {
  if (error instanceof OfficeCallError) {
    const code: ToolErrorCode =
      error.code === "CapabilityMissing"
        ? "CapabilityMissing"
        : error.code === "ItemNotFound"
          ? "TargetNotFound"
          : error.code === "AccessDenied"
            ? "DocumentReadOnly"
            : error.code === "Timeout"
              ? "Timeout"
              : "AdapterFailure";
    return { code, message: error.message };
  }
  const normalized = normalizeOfficeError(error);
  return { code: "AdapterFailure", message: normalized.message };
}

/** 把目标解析成"某个 Range"，选区与段落索引共用同一套后续逻辑。 */
async function resolveTargetRange(context: Word.RequestContext, target: TargetRef): Promise<Word.Range> {
  if (target.useSelection === true) {
    return context.document.getSelection();
  }
  if (target.documentEnd === true) {
    // body.getRange("End") 是文末的零长度范围；插入用 "End" 即追加到正文最后。
    return context.document.body.getRange("End");
  }
  if (typeof target.paragraphIndex === "number") {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();
    const paragraph = paragraphs.items[target.paragraphIndex];
    if (!paragraph) {
      throw new OfficeCallError("ItemNotFound", `段落下标越界：${target.paragraphIndex}`);
    }
    return paragraph.getRange("Content");
  }
  throw new OfficeCallError("InvalidArgument", "必须指定 paragraphIndex 或 useSelection");
}

/** 读回目标文本，供内容级校验使用。 */
async function readTargetText(target: TargetRef): Promise<string> {
  return runInWord(async (context) => {
    // 文末是零长度范围，读它永远是空串；校验必须改读最后一段。
    if (target.documentEnd === true) {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();
      const last = paragraphs.items[paragraphs.items.length - 1];
      if (!last) return "";
      last.load("text");
      await context.sync();
      return last.text ?? "";
    }
    const range = await resolveTargetRange(context, target);
    range.load("text");
    await context.sync();
    return range.text ?? "";
  });
}


/**
 * 没有任何可校验的字段时，不能报「成功」。
 *
 * `[].every(...)` 返回 `true` —— 这是 JavaScript 里最容易被忽略的一个事实。
 * 当 checks 为空时，`passed: checks.every((c) => c.passed)` 无条件为真，
 * 于是「什么都没改」被报告成「已执行并读回验证」。
 *
 * 这类 bug 比失败更危险：用户看到绿色成功提示，就不会去检查文档。
 */
function emptyPatchOutcome<T>(tool: string, hint: string, dryRun: boolean): { ok: false; dryRun: boolean; error: { code: "SchemaValidation"; message: string } } {
  void dryRun;
  return {
    ok: false,
    dryRun,
    error: {
      code: "SchemaValidation",
      message: `${tool} 没有收到任何可改的字段。${hint}`,
    },
  };
}
function check(name: string, expected: unknown, actual: unknown, detail?: string): VerificationCheck {
  return { name, expected, actual, passed: JSON.stringify(expected) === JSON.stringify(actual), detail };
}

/**
 * 校验失败时的错误对象。
 *
 * 为什么必须有：写操作失败有两种，必须能区分开——
 * - 抛异常（读不到段落、OOXML 非法）→ 有 error；
 * - **写成功了但读回不一致** → 之前只返回 ok:false，error 是 undefined。
 *
 * 后者才是最危险的情况：文档已经被改了，但改得不对。
 * 没有错误对象时，上层只能拼出"1/1 处操作失败："这种没头没尾的消息，
 * 用户完全不知道哪里不对。
 */
function verificationFailure(verification: VerificationResult): { code: ToolErrorCode; message: string } {
  const failed = verification.checks.filter((c) => !c.passed);
  const detail = failed
    .map((c) => `${c.name}：期望 ${JSON.stringify(c.expected)}，实际 ${JSON.stringify(c.actual)}`)
    .join("；");
  return {
    code: "UnknownResult",
    message: failed.length > 0
      ? `写入后读回不一致（文档可能已被改动）：${detail}`
      : "写入后读回校验未通过",
  };
}

/**
 * 替换目标文本。
 *
 * dryRun 时只读回将被替换的原文，让 EditPlan 卡片能显示 Diff；
 * 真实执行后读回新文本并校验。
 */
export async function replaceText(
  target: TargetRef,
  newText: string,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ before: string; after: string }>> {
  const dryRun = options.dryRun === true;
  try {
    const before = await readTargetText(target);
    if (dryRun) {
      return { ok: true, dryRun: true, data: { before, after: newText } };
    }
    await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.insertText(newText, "Replace");
      await context.sync();
    });
    const after = await readTargetText(target);
    const verification: VerificationResult = {
      passed: after === newText,
      level: "content",
      checks: [check("替换后文本", newText, after)],
      warnings: after === newText ? [] : ["替换后读回的文本与期望不一致，建议回滚"],
      rollbackRecommended: after !== newText,
    };
    return { ok: verification.passed, dryRun: false, data: { before, after }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/**
 * 插入文本。
 *
 * 位置映射遵循 Office.js 的 InsertLocation：
 * before/after 相对目标整体，start/end 相对目标内部边界。
 */
export async function insertText(
  target: TargetRef,
  text: string,
  location: "before" | "after" | "start" | "end",
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ location: string; text: string; writeUncertain?: true }>> {
  const dryRun = options.dryRun === true;
  const data = { location, text };
  if (dryRun) return { ok: true, dryRun, data };

  let writeSent = false;
  try {
    const actual = await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      const map: Record<typeof location, "Before" | "After" | "Start" | "End"> = {
        before: "Before",
        after: "After",
        start: "Start",
        end: "End",
      };
      const inserted = range.insertText(text, map[location]);
      writeSent = true;
      await context.sync();
      inserted.load("text");
      await context.sync();
      return inserted.text;
    });
    // Word can represent a paragraph break as CR, LF, or CRLF.
    const expected = text.replace(/\r\n?/g, "\n");
    const after = actual.replace(/\r\n?/g, "\n");
    const matches = after === expected;
    const verification: VerificationResult = {
      passed: matches,
      level: "content",
      checks: [check("插入文本与批准内容一致", true, matches, `计划长度 ${expected.length}，读回长度 ${after.length}`)],
      warnings: matches ? [] : ["请核对插入位置的内容后再重试。"],
      rollbackRecommended: !matches,
    };
    if (matches) return { ok: true, dryRun, data, verification };
    return { ok: false, dryRun, data: { ...data, writeUncertain: true }, verification, error: verificationFailure(verification) };
  } catch (error) {
    if (!writeSent) return { ok: false, dryRun, error: toOutcomeError(error) };
    return {
      ok: false,
      dryRun,
      data: { ...data, writeUncertain: true },
      error: { code: "UnknownResult", message: `Word 未能确认插入结果（${toOutcomeError(error).message}）。请核对插入位置的内容。` },
    };
  }
}

/**
 * 删除目标范围。属于高风险操作，调用方必须已完成 Policy 判定与用户确认。
 * dryRun 返回将被删除的文本，让用户能看到"到底删什么"。
 */
export async function deleteRange(
  target: TargetRef,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ deletedText: string }>> {
  const dryRun = options.dryRun === true;
  try {
    const before = await readTargetText(target);
    if (dryRun) {
      return { ok: true, dryRun: true, data: { deletedText: before } };
    }
    await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.delete();
      await context.sync();
    });
    const after = await readTargetText(target);
    const verification: VerificationResult = {
      passed: after.trim().length === 0,
      level: "content",
      checks: [check("删除后范围为空", "", after)],
      warnings: after.trim().length === 0 ? [] : ["删除后范围仍有内容，可能命中了错误目标"],
      rollbackRecommended: after.trim().length !== 0,
    };
    return { ok: verification.passed, dryRun: false, data: { deletedText: before }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/** 读取目标字符格式，用于校验与 Diff。 */
async function readTargetFont(target: TargetRef): Promise<Record<string, unknown>> {
  return runInWord(async (context) => {
    const range = await resolveTargetRange(context, target);
    range.font.load("name,size,bold,italic,underline,color,superscript,subscript,highlightColor");
    await context.sync();
    const font = range.font;
    return {
      fontName: font.name,
      fontSize: font.size,
      bold: font.bold,
      italic: font.italic,
      underline: font.underline,
      color: font.color,
      superscript: font.superscript,
      subscript: font.subscript,
      highlightColor: font.highlightColor,
    };
  });
}

/**
 * 字符格式修改。
 * 上标与下标互斥：同时为 true 时以 superscript 为准并给出警告，因为 Word 不接受两者并存。
 */
export async function formatText(
  target: TargetRef,
  format: FontFormatInput,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ before: Record<string, unknown>; applied: FontFormatInput }>> {
  const dryRun = options.dryRun === true;
  try {
    const before = await readTargetFont(target);
    const normalized: FontFormatInput = { ...format };
    const warnings: string[] = [];
    if (normalized.superscript === true && normalized.subscript === true) {
      delete normalized.subscript;
      warnings.push("上标与下标互斥，已忽略 subscript");
    }
    /*
     * 没有任何可改的字段时必须报错，不能"成功"。
     *
     * 为什么：下面的 checks 是逐字段 push 的，一个字段都没有时 checks 为空，
     * 而 `[].every(...)` 返回 true —— 于是 verification.passed 无条件为真，
     * 结果报告"已执行并读回验证"，而文档一个字节都没动。
     *
     * 这种"什么都没做却报成功"比失败更糟：用户以为改好了，不会去检查。
     */
    const hasAnyField = Object.values(normalized).some((value) => value !== undefined);
    if (!hasAnyField) {
      return emptyPatchOutcome(
        "format_text",
        "字体/字号/粗体/斜体/下划线/颜色/上下标/高亮都为空。请至少指定一项；若要整段套格式，请改用 apply_style。",
        dryRun,
      );
    }
    if (dryRun) {
      return { ok: true, dryRun: true, data: { before, applied: normalized } };
    }
    await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      const font = range.font;
      if (normalized.fontName !== undefined) font.name = normalized.fontName;
      if (normalized.fontSize !== undefined) font.size = normalized.fontSize;
      if (normalized.bold !== undefined) font.bold = normalized.bold;
      if (normalized.italic !== undefined) font.italic = normalized.italic;
      if (normalized.underline !== undefined) {
        font.underline = UNDERLINE_MAP[normalized.underline] as Word.UnderlineType;
      }
      if (normalized.color !== undefined) font.color = normalized.color;
      if (normalized.superscript !== undefined) font.superscript = normalized.superscript;
      if (normalized.subscript !== undefined) font.subscript = normalized.subscript;
      if (normalized.highlightColor !== undefined) font.highlightColor = normalized.highlightColor;
      await context.sync();
    });
    const after = await readTargetFont(target);
    const checks: VerificationCheck[] = [];
    if (normalized.fontName !== undefined) checks.push(check("字体", normalized.fontName, after.fontName));
    if (normalized.fontSize !== undefined) checks.push(check("字号", normalized.fontSize, after.fontSize));
    if (normalized.bold !== undefined) checks.push(check("加粗", normalized.bold, after.bold));
    if (normalized.italic !== undefined) checks.push(check("斜体", normalized.italic, after.italic));
    if (normalized.superscript !== undefined) checks.push(check("上标", normalized.superscript, after.superscript));
    if (normalized.subscript !== undefined) checks.push(check("下标", normalized.subscript, after.subscript));
    if (normalized.color !== undefined) {
      checks.push(check("颜色", normalized.color.toUpperCase(), String(after.color ?? "").toUpperCase()));
    }
    const verification: VerificationResult = {
      passed: checks.every((c) => c.passed),
      level: "format",
      checks,
      warnings,
      rollbackRecommended: checks.some((c) => !c.passed),
    };
    return { ok: verification.passed, dryRun: false, data: { before, applied: normalized }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

export async function setParagraphsBold(
  targets: Array<{ index: number; text?: string }>,
  bold: boolean,
  dryRun: boolean,
): Promise<WriteOutcome<{ applied: number; undoSteps: number; changedCount: number; alreadyCount: number; writeUncertain?: boolean }>> {
  if (targets.length === 0) return emptyPatchOutcome("format_text", "请指定需要修改的段落。", dryRun);
  try {
    return await runInWord(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();
      const rows = targets.map(({ index, text }) => {
        const paragraph = paragraphs.items[index];
        if (!paragraph) throw new OfficeCallError("ItemNotFound", `段落下标越界：${index}`);
        paragraph.load("text");
        const font = paragraph.getRange("Content").font;
        font.load("bold");
        return { index, text, paragraph, font };
      });
      await context.sync();
      if (rows.some(({ text, paragraph }) => text !== undefined && paragraph.text !== text)) {
        throw new OfficeCallError("InvalidArgument", "部分目标段落已经变化，请重新预览。");
      }
      const changes = rows.filter(({ font }) => font.bold !== bold);
      const data = { applied: changes.length, undoSteps: 0, changedCount: changes.length, alreadyCount: rows.length - changes.length };
      if (dryRun) return { ok: true, dryRun, data };
      try {
        if (changes.length > 0) {
          for (const { font } of changes) font.bold = bold;
          await context.sync();
          data.undoSteps = 1;
          for (const { font } of rows) font.load("bold");
          await context.sync();
        }
      } catch (error) {
        return { ok: false, dryRun, data: { ...data, writeUncertain: true }, error: toOutcomeError(error) };
      }
      const checks = rows.map(({ index, font }) => check(`第 ${index + 1} 段加粗`, bold, font.bold));
      const passed = checks.every((item) => item.passed);
      const verification: VerificationResult = { passed, level: "format", checks, warnings: [], rollbackRecommended: !passed };
      return { ok: passed, dryRun, data: { ...data, writeUncertain: !passed }, verification, ...(passed ? {} : { error: verificationFailure(verification) }) };
    });
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

async function readTargetParagraphFormat(target: TargetRef): Promise<Record<string, unknown>> {
  return runInWord(async (context) => {
    const range = await resolveTargetRange(context, target);
    range.paragraphs.load("items");
    await context.sync();
    const first = range.paragraphs.items[0];
    if (!first) {
      throw new OfficeCallError("ItemNotFound", "目标范围内没有段落");
    }
    first.load("alignment,firstLineIndent,leftIndent,rightIndent,spaceBefore,spaceAfter,lineSpacing,outlineLevel,style");
    await context.sync();
    return {
      alignment: first.alignment,
      firstLineIndent: first.firstLineIndent,
      leftIndent: first.leftIndent,
      rightIndent: first.rightIndent,
      spaceBefore: first.spaceBefore,
      spaceAfter: first.spaceAfter,
      lineSpacing: first.lineSpacing,
      outlineLevel: first.outlineLevel,
      style: first.style,
    };
  });
}

/** 段落格式修改。作用于目标范围内的所有段落。 */
export async function formatParagraph(
  target: TargetRef,
  format: ParagraphFormatInput,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ before: Record<string, unknown>; applied: ParagraphFormatInput }>> {
  const dryRun = options.dryRun === true;
  try {
    /*
     * 空 patch 不能报成功：下面的 checks 会为空，而空数组的 every 恒为真。
     */
    if (!Object.values(format).some((value) => value !== undefined)) {
      return emptyPatchOutcome(
        "format_paragraph",
        "请至少指定一项（对齐/缩进/段前段后/行距）；若要套用整套样式，请改用 apply_style。",
        dryRun,
      );
    }
    const before = await readTargetParagraphFormat(target);
    if (dryRun) {
      return { ok: true, dryRun: true, data: { before, applied: format } };
    }
    await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      const paragraphs = range.paragraphs;
      paragraphs.load("items");
      await context.sync();
      for (const paragraph of paragraphs.items) {
        if (format.alignment !== undefined) paragraph.alignment = ALIGNMENT_MAP[format.alignment] as Word.Alignment;
        if (format.firstLineIndent !== undefined) paragraph.firstLineIndent = format.firstLineIndent;
        if (format.leftIndent !== undefined) paragraph.leftIndent = format.leftIndent;
        if (format.rightIndent !== undefined) paragraph.rightIndent = format.rightIndent;
        if (format.spaceBefore !== undefined) paragraph.spaceBefore = format.spaceBefore;
        if (format.spaceAfter !== undefined) paragraph.spaceAfter = format.spaceAfter;
        if (format.lineSpacing !== undefined) paragraph.lineSpacing = format.lineSpacing;
        if (format.lineUnitBefore !== undefined) paragraph.lineUnitBefore = format.lineUnitBefore;
        if (format.lineUnitAfter !== undefined) paragraph.lineUnitAfter = format.lineUnitAfter;
      }
      await context.sync();
    });
    const after = await readTargetParagraphFormat(target);
    const checks: VerificationCheck[] = [];
    if (format.alignment !== undefined) {
      checks.push(check("对齐", ALIGNMENT_MAP[format.alignment], after.alignment));
    }
    for (const key of ["firstLineIndent", "leftIndent", "rightIndent", "spaceBefore", "spaceAfter", "lineSpacing"] as const) {
      const expected = format[key];
      if (expected !== undefined) checks.push(check(key, expected, after[key]));
    }
    const verification: VerificationResult = {
      passed: checks.every((c) => c.passed),
      level: "format",
      checks,
      warnings: [],
      rollbackRecommended: checks.some((c) => !c.passed),
    };
    return { ok: verification.passed, dryRun: false, data: { before, applied: format }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/**
 * 设置倍行距（1.5 = 1.5 倍）。
 *
 * 为什么单独一个函数而不是塞进 formatParagraph：
 * 倍行距在 Office.js 里**没有对应属性**（`paragraph.lineSpacing` 的单位是磅），
 * 只能改 OOXML 的 `<w:spacing w:line=... w:lineRule="auto"/>`。
 * 把它与普通格式属性混在一条路径里，会让"这个属性走 Office.js、那个走 OOXML"
 * 变得不可见——而这条分界线正是最容易出错的边界。
 */
export async function setLineSpacingMultiple(
  target: TargetRef,
  multiple: number,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ applied: number }>> {
  const dryRun = options.dryRun === true;
  const index = target.paragraphIndex;
  if (typeof index !== "number") {
    return {
      ok: false,
      dryRun,
      error: { code: "SchemaValidation", message: "倍行距只能作用于已知段落索引（请不要用选区）" },
    };
  }
  try {
    if (dryRun) return { ok: true, dryRun: true, data: { applied: multiple } };

    const before = await getParagraphOoxml(index);
    const patched = patchParagraphProperties(before, { lineSpacingMultiple: multiple });
    if (patched === before) {
      return { ok: false, dryRun, error: { code: "AdapterFailure", message: "无法定位段落的 pPr，未做修改" } };
    }
    await replaceParagraphOoxml(index, patched);

    // 读回校验：必须真的变成 lineRule=auto 且 w:line 与倍数吻合。
    const after = await getParagraphOoxml(index);
    const read = readParagraphPropertiesFromXml(after);
    const ok = Math.abs(read.lineSpacingMultiple - multiple) < 0.02;
    const verification: VerificationResult = {
      passed: ok,
      level: "format",
      checks: [check("lineSpacingMultiple", multiple, Number(read.lineSpacingMultiple.toFixed(2)))],
      warnings: [],
      rollbackRecommended: !ok,
    };
    return {
      ok,
      dryRun: false,
      data: { applied: multiple },
      verification,
      ...(ok ? {} : { error: verificationFailure(verification) }),
    };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/**
 * 设置首行缩进（单位**字符**，中文排版的「首行缩进 2 字符」）。
 *
 * 为什么不用 Office.js 的 `firstLineIndent`：它的单位是磅。
 * 用户说"缩进 2 字符"、模型传 2，会得到 2 磅——几乎看不出来的缩进，
 * 而工具返回成功。OOXML 的 `w:firstLineChars` 才是"按字符"的语义，
 * 而且会随字号自动缩放（换字号不用重设）。
 */
export async function setParagraphIndentChars(
  target: TargetRef,
  patch: { firstLineIndentChars?: number; leftIndentChars?: number; rightIndentChars?: number },
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ applied: number }>> {
  const dryRun = options.dryRun === true;
  const index = target.paragraphIndex;
  if (typeof index !== "number") {
    return {
      ok: false,
      dryRun,
      error: { code: "SchemaValidation", message: "按字符的缩进只能作用于已知段落索引（请不要用选区）" },
    };
  }
  try {
    const count = Object.keys(patch).length;
    /*
     * 空 patch 不能报成功。
     *
     * 下面 checks 是逐字段 push 的：一个字段都没有时 checks 为空，
     * `[].every(...)` 返回 true → 报告"已应用 0 项并通过读回校验"，
     * 而文档没有任何变化。
     */
    if (count === 0) {
      return emptyPatchOutcome(
        "set_paragraph_indent",
        "请至少指定一项（firstLineIndentChars / leftIndentChars / rightIndentChars）。",
        dryRun,
      );
    }
    if (dryRun) return { ok: true, dryRun: true, data: { applied: count } };
    const before = await getParagraphOoxml(index);
    const patched = patchParagraphProperties(before, patch);
    if (patched === before) {
      return { ok: false, dryRun, error: { code: "AdapterFailure", message: "无法定位段落的 pPr，未做修改" } };
    }
    await replaceParagraphOoxml(index, patched);
    const after = await getParagraphOoxml(index);
    const read = readParagraphPropertiesFromXml(after);

    /*
     * 逐项读回校验。只校验传进来的那几项——
     * 没传的属性不该因为"读回值不等于 0"而判失败（用户可能本来就有缩进）。
     */
    const checks: VerificationCheck[] = [];
    if (patch.firstLineIndentChars !== undefined) {
      checks.push(check("firstLineIndentChars", patch.firstLineIndentChars, Number(read.firstLineIndentChars.toFixed(2))));
    }
    if (patch.leftIndentChars !== undefined) {
      checks.push(check("leftIndentChars", patch.leftIndentChars, Number(read.leftIndentChars.toFixed(2))));
    }
    if (patch.rightIndentChars !== undefined) {
      checks.push(check("rightIndentChars", patch.rightIndentChars, Number(read.rightIndentChars.toFixed(2))));
    }
    const ok = checks.every((c) => c.passed);
    const verification: VerificationResult = {
      passed: ok,
      level: "format",
      checks,
      warnings: [],
      rollbackRecommended: !ok,
    };
    return { ok, dryRun: false, data: { applied: count }, verification, ...(ok ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/** 应用样式（段落或字符样式名）。 */
export async function applyStyle(
  target: TargetRef,
  styleName: string,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ before: string; after: string }>> {
  const dryRun = options.dryRun === true;
  try {
    const before = await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.load("style");
      await context.sync();
      return range.style ?? "";
    });
    if (dryRun) {
      return { ok: true, dryRun: true, data: { before, after: styleName } };
    }
    await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.style = styleName;
      await context.sync();
    });
    const after = await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.load("style");
      await context.sync();
      return range.style ?? "";
    });
    const verification: VerificationResult = {
      passed: after === styleName,
      level: "format",
      checks: [check("样式", styleName, after)],
      warnings: after === styleName ? [] : ["样式名读回不一致，可能是本地化名称差异"],
      rollbackRecommended: after !== styleName,
    };
    return { ok: verification.passed, dryRun: false, data: { before, after }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/**
 * 引用上标专用。
 *
 * 为什么单独一个工具而不是让模型调 format_text：上标是论文场景里最高频、
 * 也最容易误伤（把参考文献区也改掉）的操作，需要独立的风险等级与独立校验。
 */
export async function setSuperscript(
  target: TargetRef,
  superscript: boolean,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ before: boolean | null; after: boolean | null }>> {
  const dryRun = options.dryRun === true;
  try {
    const before = await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.font.load("superscript");
      await context.sync();
      return range.font.superscript ?? null;
    });
    if (dryRun) {
      return { ok: true, dryRun: true, data: { before, after: superscript } };
    }
    await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.font.superscript = superscript;
      await context.sync();
    });
    const after = await runInWord(async (context) => {
      const range = await resolveTargetRange(context, target);
      range.font.load("superscript");
      await context.sync();
      return range.font.superscript ?? null;
    });
    const verification: VerificationResult = {
      passed: after === superscript,
      level: "format",
      checks: [check("上标状态", superscript, after)],
      warnings: [],
      rollbackRecommended: after !== superscript,
    };
    return { ok: verification.passed, dryRun: false, data: { before, after }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/**
 * 分页属性设置。
 *
 * 路由规则（计划 4.5.2）：pageBreakBefore / keepNext / keepLines / widowControl
 * 在 Word.Paragraph 上都**没有**暴露（只有 Word.ParagraphFormat 有，而 ParagraphFormat
 * 只能从 Style 取到），所以这一类属性统一走 OOXML 局部补丁。
 * 这也正是计划里"复杂分页属性 → COM（可用时）→ OOXML"这条路由的 OOXML 分支。
 */
export async function setParagraphLayout(
  paragraphIndex: number,
  patch: ParagraphLayoutPatch,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ applied: ParagraphLayoutPatch; before: Required<ParagraphLayoutPatch> }>> {
  const dryRun = options.dryRun === true;
  try {
    const beforeXml = await getParagraphOoxml(paragraphIndex);
    const before = readParagraphPropertiesFromXml(beforeXml);

    if (dryRun) {
      return { ok: true, dryRun: true, data: { applied: patch, before } };
    }

    /*
     * 空补丁在**写入前**就拒绝。
     *
     * 原来的检查在写入之后（checks.length === 0），虽然也返回失败，
     * 但那时 OOXML 已经被 replace 过一遍——文档被无谓地改了一次。
     * 检查应该在动手之前。
     */
    if (!Object.values(patch).some((value) => value !== undefined)) {
      return emptyPatchOutcome(
        "set_paragraph_layout",
        "请至少指定一项（pageBreakBefore / keepNext / keepLines / widowControl / 行距 / 缩进）。",
        dryRun,
      );
    }

    const patched = patchParagraphProperties(beforeXml, patch);
    await replaceParagraphOoxml(paragraphIndex, patched);

    const afterXml = await getParagraphOoxml(paragraphIndex);
    const after = readParagraphPropertiesFromXml(afterXml);
    const checks: VerificationCheck[] = [];
    if (patch.pageBreakBefore !== undefined) checks.push(check("pageBreakBefore", patch.pageBreakBefore, after.pageBreakBefore));
    if (patch.keepNext !== undefined) checks.push(check("keepNext", patch.keepNext, after.keepNext));
    if (patch.keepLines !== undefined) checks.push(check("keepLines", patch.keepLines, after.keepLines));
    if (patch.widowControl !== undefined) checks.push(check("widowControl", patch.widowControl, after.widowControl));
    /*
     * 没有校验项 = 什么都没应用。
     *
     * `[].every(...)` 是 true——这个语言的默认行为让"空补丁"看起来像成功。
     * 之前正是这样：schema 传 keepWithNext、实现读 keepNext，一个属性都没写进去，
     * 而 checks 为空 → passed=true → 工具报告成功。
     */
    if (checks.length === 0) {
      return {
        ok: false,
        dryRun: false,
        error: { code: "SchemaValidation", message: `layout 里没有可应用的属性：${Object.keys(patch).join("、") || "（空）"}` },
      };
    }

    const verification: VerificationResult = {
      passed: checks.every((c) => c.passed),
      level: "layout",
      checks,
      warnings: checks.every((c) => c.passed) ? [] : ["分页属性读回不一致，可能被样式继承覆盖"],
      rollbackRecommended: checks.some((c) => !c.passed),
    };
    return { ok: verification.passed, dryRun: false, data: { applied: patch, before }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}

/**
 * 表格行禁止跨页（cantSplit）。
 * Office.js 的 TableRow 没有这个属性，只能改 OOXML 的 w:trPr/w:cantSplit。
 */
export async function setTableRowCantSplit(
  tableIndex: number,
  rowIndex: number,
  cantSplit: boolean,
  options: { dryRun?: boolean } = {},
): Promise<WriteOutcome<{ applied: TableRowPatch; before: Required<TableRowPatch> }>> {
  const dryRun = options.dryRun === true;
  try {
    const beforeXml = await getTableRowOoxml(tableIndex, rowIndex);
    const before = readTableRowPropertiesFromXml(beforeXml);

    if (dryRun) {
      return { ok: true, dryRun: true, data: { applied: { cantSplit }, before } };
    }

    const patched = patchTableRowProperties(beforeXml, { cantSplit });
    await replaceTableRowOoxml(tableIndex, rowIndex, patched);

    const afterXml = await getTableRowOoxml(tableIndex, rowIndex);
    const after = readTableRowPropertiesFromXml(afterXml);
    const verification: VerificationResult = {
      passed: after.cantSplit === cantSplit,
      level: "layout",
      checks: [check("cantSplit", cantSplit, after.cantSplit)],
      warnings: after.cantSplit === cantSplit ? [] : ["cantSplit 读回不一致，可能需要 COM 路径"],
      rollbackRecommended: after.cantSplit !== cantSplit,
    };
    return { ok: verification.passed, dryRun: false, data: { applied: { cantSplit }, before }, verification, ...(verification.passed ? {} : { error: verificationFailure(verification) }) };
  } catch (error) {
    return { ok: false, dryRun, error: toOutcomeError(error) };
  }
}
