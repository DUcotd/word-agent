/**
 * OOXML 读写与局部补丁。
 *
 * 为什么需要这一层：Office.js 没有 pageBreakBefore、没有 TableRow.cantSplit、
 * 也无法访问域代码的底层标记。这些属性只能改 OOXML。但**整篇替换 OOXML 是危险操作**，
 * 因此这里只做"在一个段落/表格行的 pPr/trPr 上打补丁"的局部修改，
 * 补丁前先校验片段结构，补丁后再读回校验（见 writer.ts）。
 */

import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";

/** 需要写入 w:pPr 的分页属性。false 表示显式关闭（写 w:val="0"）。 */
export interface ParagraphLayoutPatch {
  pageBreakBefore?: boolean;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  /**
   * 倍行距（1.5 = 1.5 倍）。**只能走 OOXML**：
   * Office.js 的 `paragraph.lineSpacing` 单位是**磅**，
   * 设成 1.5 会得到 1.5 磅——文字挤成一团。
   * 而"1.5 倍行距"在 OOXML 里是 `w:line="360" w:lineRule="auto"`（240 twips × 1.5）。
   */
  lineSpacingMultiple?: number;
  /**
   * 首行缩进，单位**字符**（中文排版常说的「首行缩进 2 字符」）。
   *
   * 同样只能走 OOXML：`w:ind w:firstLineChars="200"`（100 = 1 字符）。
   * Office.js 的 `firstLineIndent` 单位是磅，填 2 只能得到 2 磅——
   * 几乎看不出来的缩进，而用户以为已经设好了。
   */
  firstLineIndentChars?: number;
  /** 左缩进，单位字符（中文排版常说的「左缩进 2 字符」）。 */
  leftIndentChars?: number;
  /** 右缩进，单位字符。 */
  rightIndentChars?: number;
}

/** 每"一倍"行距对应的 twips（Word 约定：240 twips = 1 行）。 */
export const TWIPS_PER_LINE = 240;

/**
 * 在 pPr 内部写入/合并 `<w:spacing>` 的 w:line 与 w:lineRule。
 *
 * 必须**合并而不是替换**：`<w:spacing>` 同时承载段前/段后间距，
 * 整个替换会把用户原本的 before/after 一起清掉。
 */
export function applyLineSpacingMultiple(pPrInner: string, multiple: number): string {
  const line = Math.round(TWIPS_PER_LINE * multiple);
  const existing = /<w:spacing\b[^>]*\/>/.exec(pPrInner);
  if (existing) {
    let attrs = existing[0];
    // 去掉旧的 w:line / w:lineRule，其余属性保留。
    attrs = attrs.replace(/\s+w:line="[^"]*"/g, "").replace(/\s+w:lineRule="[^"]*"/g, "");
    attrs = attrs.replace(/\/>$/, ` w:line="${line}" w:lineRule="auto"/>`);
    return pPrInner.replace(existing[0], attrs);
  }
  return `${pPrInner}<w:spacing w:line="${line}" w:lineRule="auto"/>`;
}

/** 需要写入 w:trPr 的表格行属性。 */
export interface TableRowPatch {
  cantSplit?: boolean;
}

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/** XML 片段问题，与 intel 的 OoxmlIssue 结构对齐（addin 不 import intel）。 */
export interface OoxmlIssue {
  code: string;
  message: string;
  severity: "error" | "warning";
}

/**
 * 轻量 XML 良构检查：只检查标签配对与命名空间声明。
 *
 * 为什么不用 DOMParser：诊断与补丁逻辑需要能在 Node 单测中运行，
 * 而 Node 没有内置 DOMParser；完整校验交给 Word（插入失败会抛错）与 intel 的 validateOoxmlFragment。
 */
export function checkXmlFragment(xml: string): { ok: boolean; issues: OoxmlIssue[] } {
  const issues: OoxmlIssue[] = [];
  if (!xml || xml.trim().length === 0) {
    return { ok: false, issues: [{ code: "EmptyFragment", message: "OOXML 片段为空", severity: "error" }] };
  }
  if (!xml.includes("xmlns:w=")) {
    issues.push({ code: "MissingWordNamespace", message: "片段缺少 w 命名空间声明", severity: "error" });
  }

  const stack: string[] = [];
  const tagRe = /<(\/?)([A-Za-z_][\w.:-]*)([^>]*?)(\/?)>/g;
  let match: RegExpExecArray | null;
  let sawRoot = false;
  while ((match = tagRe.exec(xml)) !== null) {
    const isClose = match[1] === "/";
    const name = match[2]!;
    const selfClose = match[4] === "/";
    if (!sawRoot && !isClose) sawRoot = true;
    if (selfClose) continue;
    if (isClose) {
      const top = stack.pop();
      if (top !== name) {
        issues.push({
          code: "UnbalancedTag",
          message: `标签未正确闭合：期望 </${top ?? "?"}>，实际 </${name}>`,
          severity: "error",
        });
        return { ok: false, issues };
      }
    } else {
      stack.push(name);
    }
  }
  if (stack.length > 0) {
    issues.push({ code: "UnclosedTag", message: `存在未闭合标签：<${stack[stack.length - 1]}>`, severity: "error" });
  }
  if (!sawRoot) {
    issues.push({ code: "NoRootElement", message: "片段没有根元素", severity: "error" });
  }
  return { ok: issues.every((i) => i.severity !== "error"), issues };
}

/** 布尔型 OOXML 属性：true 写 `w:val="1"` 或省略，false 写 `w:val="0"`。 */
function boolAttr(value: boolean): string {
  return value ? "" : ' w:val="0"';
}

/** 由补丁对象生成 pPr 子元素（不含 w:pPr 外壳）。只含分页类属性。 */
export function buildParagraphProperties(patch: ParagraphLayoutPatch): string {
  const parts: string[] = [];
  if (patch.pageBreakBefore !== undefined) parts.push(`<w:pageBreakBefore${boolAttr(patch.pageBreakBefore)}/>`);
  if (patch.keepNext !== undefined) parts.push(`<w:keepNext${boolAttr(patch.keepNext)}/>`);
  if (patch.keepLines !== undefined) parts.push(`<w:keepLines${boolAttr(patch.keepLines)}/>`);
  if (patch.widowControl !== undefined) parts.push(`<w:widowControl${boolAttr(patch.widowControl)}/>`);
  return parts.join("");
}

/** 把 pPr 的内部内容交给 transform；没有 pPr 时按 OOXML 要求补一个（pPr 必须是 p 的第一个子元素）。 */
export function withPPrInner(xml: string, transform: (inner: string) => string): string {
  const pPrMatch = /<w:pPr\s*\/>|<w:pPr(?:\s[^>]*)?>([\s\S]*?)<\/w:pPr>/.exec(xml);
  if (pPrMatch && pPrMatch[0] !== "<w:pPr />" && pPrMatch[0] !== "<w:pPr/>") {
    return xml.replace(pPrMatch[0], `<w:pPr>${transform(pPrMatch[1] ?? "")}</w:pPr>`);
  }
  const open = /<w:p(?:\s[^>]*)?>/.exec(xml);
  if (!open) {
    throw new OfficeCallError("InvalidArgument", "OOXML 片段中找不到 <w:p> 元素，无法应用段落属性补丁");
  }
  const inner = transform("");
  if (inner.length === 0) return xml;
  const insertAt = open.index + open[0].length;
  return `${xml.slice(0, insertAt)}<w:pPr>${inner}</w:pPr>${xml.slice(insertAt)}`;
}

/**
 * 取出某个 pPr 子元素（自闭合形式）并从内部串里移除它。
 *
 * 为什么要"取出再放回"而不是就地改：OOXML 对 pPr 子元素**有顺序要求**
 * （pStyle → keepNext → … → spacing → ind → … → jc）。就地改完留在原位置可能顺序非法；
 * 取出后按正确位置重新放回最稳。
 */
function takeElement(inner: string, name: string): { element: string; rest: string } {
  const found = new RegExp(`<w:${name}\\b[^>]*\\/>`).exec(inner);
  if (!found) return { element: "", rest: inner };
  return { element: found[0], rest: inner.replace(found[0], "") };
}

/** 在自闭合元素上设置属性（先删同名，再插入），并可额外删除若干属性。 */
function withAttributes(
  element: string,
  set: Array<[string, string]>,
  remove: string[] = [],
): string {
  let out = element;
  for (const key of [...remove, ...set.map(([key]) => key)]) {
    out = out.replace(new RegExp(`\\s+w:${key}="[^"]*"`, "g"), "");
  }
  const insert = set.map(([key, value]) => ` w:${key}="${value}"`).join("");
  return out.replace(/\/>$/, `${insert}/>`);
}

/** 由补丁对象生成 trPr 子元素（不含 w:trPr 外壳）。 */
export function buildTableRowProperties(patch: TableRowPatch): string {
  return patch.cantSplit === undefined ? "" : `<w:cantSplit${boolAttr(patch.cantSplit)}/>`;
}

/**
 * 在一个段落 OOXML 片段上打 pPr 补丁。
 *
 * 规则：
 * - 已有 <w:pPr> 时，替换同名子元素（避免重复元素让 Word 报错），其余属性原样保留；
 * - 没有 <w:pPr> 时，插到 <w:p> 开始标签之后（OOXML 要求 pPr 是 p 的第一个子元素）。
 */
export function patchParagraphProperties(xml: string, patch: ParagraphLayoutPatch): string {
  const elements = buildParagraphProperties(patch);
  const hasMerged =
    patch.lineSpacingMultiple !== undefined ||
    patch.firstLineIndentChars !== undefined ||
    patch.leftIndentChars !== undefined ||
    patch.rightIndentChars !== undefined;
  if (elements.length === 0 && !hasMerged) return xml;

  return withPPrInner(xml, (inner) => {
    let rest = inner;
    for (const name of ["pageBreakBefore", "keepNext", "keepLines", "widowControl"]) {
      rest = rest.replace(new RegExp(`<w:${name}(?:\\s[^>]*)?/>`, "g"), "");
    }

    /*
     * 顺序很重要：pPr 子元素在 OOXML 里是有序的
     * （… keepNext → keepLines → pageBreakBefore → widowControl → spacing → ind → …）。
     * 这里按 elements（分页）→ spacing → ind → 其余的顺序拼，正好合法。
     */
    let merged = "";
    if (patch.lineSpacingMultiple !== undefined) {
      const taken = takeElement(rest, "spacing");
      rest = taken.rest;
      const line = String(Math.round(TWIPS_PER_LINE * patch.lineSpacingMultiple));
      merged += withAttributes(taken.element || "<w:spacing/>", [
        ["line", line],
        ["lineRule", "auto"],
      ]);
    }
    /*
     * 三种"按字符"的缩进共用同一个 <w:ind> 元素，必须一次性合并——
     * 分三次改会把前一次写进去的属性覆盖掉。
     * OOXML 里 100 = 1 个字符；用"字符"而不是"磅"才能随字号自动缩放。
     */
    const indentChars: Array<[string, string]> = [];
    const indentRemove: string[] = [];
    if (patch.firstLineIndentChars !== undefined) {
      indentChars.push(["firstLineChars", String(Math.round(100 * patch.firstLineIndentChars))]);
      indentRemove.push("firstLine", "hanging", "hangingChars");
    }
    if (patch.leftIndentChars !== undefined) {
      indentChars.push(["leftChars", String(Math.round(100 * patch.leftIndentChars))]);
      indentRemove.push("left");
    }
    if (patch.rightIndentChars !== undefined) {
      indentChars.push(["rightChars", String(Math.round(100 * patch.rightIndentChars))]);
      indentRemove.push("right");
    }
    if (indentChars.length > 0) {
      const taken = takeElement(rest, "ind");
      rest = taken.rest;
      merged += withAttributes(taken.element || "<w:ind/>", indentChars, indentRemove);
    }
    return elements + merged + rest;
  });
}

/** 在一个表格行 OOXML 片段上打 trPr 补丁，规则同段落。 */
export function patchTableRowProperties(xml: string, patch: TableRowPatch): string {
  const elements = buildTableRowProperties(patch);
  if (elements.length === 0) return xml;

  const trPrMatch = /<w:trPr(?:\s[^>]*)?>([\s\S]*?)<\/w:trPr>/.exec(xml);
  if (trPrMatch) {
    const inner = (trPrMatch[1] ?? "").replace(/<w:cantSplit(?:\s[^>]*)?\/>/g, "");
    return xml.replace(trPrMatch[0], `<w:trPr>${elements}${inner}</w:trPr>`);
  }
  const openMatch = /<w:tr(?:\s[^>]*)?>/.exec(xml);
  if (!openMatch) {
    throw new OfficeCallError("InvalidArgument", "OOXML 片段中找不到 <w:tr> 元素，无法应用表格行补丁");
  }
  const insertAt = openMatch.index + openMatch[0].length;
  return `${xml.slice(0, insertAt)}<w:trPr>${elements}</w:trPr>${xml.slice(insertAt)}`;
}

/** 从 OOXML 中读出分页属性的实际值，用于写后校验。缺失即 false。 */
export function readParagraphPropertiesFromXml(xml: string): Required<ParagraphLayoutPatch> {
  const read = (name: string): boolean => {
    const m = new RegExp(`<w:${name}(\\s[^>]*)?/>`).exec(xml);
    if (!m) return false;
    const val = /w:val="([^"]*)"/.exec(m[0]);
    if (!val) return true;
    const raw = val[1]!.toLowerCase();
    return raw !== "0" && raw !== "false" && raw !== "off";
  };
  /*
   * 倍行距：只有 `w:lineRule="auto"` 才是"倍数"，此时 w:line 的单位是
   * 1/240 行。`w:lineRule="exact"` 是"固定值（磅）"，含义不同，不能混算。
   */
  let lineSpacingMultiple = 0;
  const spacing = /<w:spacing\b[^>]*\/>/.exec(xml);
  if (spacing) {
    const line = /w:line="(\d+)"/.exec(spacing[0]);
    const rule = /w:lineRule="([^"]*)"/.exec(spacing[0]);
    if (line && rule?.[1] === "auto") lineSpacingMultiple = Number(line[1]) / TWIPS_PER_LINE;
  }

  /*
   * 按字符的缩进：只有 *Chars 系列（单位 1/100 字符）才换算；
   * w:firstLine / w:left / w:right 是磅值，含义不同，不能混算。
   */
  let firstLineIndentChars = 0;
  let leftIndentChars = 0;
  let rightIndentChars = 0;
  const ind = /<w:ind\b[^>]*\/>/.exec(xml);
  if (ind) {
    const readChars = (name: string): number => {
      const m = new RegExp(`w:${name}="(\\d+)"`).exec(ind[0]);
      return m ? Number(m[1]) / 100 : 0;
    };
    firstLineIndentChars = readChars("firstLineChars");
    leftIndentChars = readChars("leftChars");
    rightIndentChars = readChars("rightChars");
  }

  return {
    pageBreakBefore: read("pageBreakBefore"),
    keepNext: read("keepNext"),
    keepLines: read("keepLines"),
    widowControl: read("widowControl"),
    lineSpacingMultiple,
    firstLineIndentChars,
    leftIndentChars,
    rightIndentChars,
  };
}

/**
 * 只改倍行距的快捷路径。
 *
 * 与通用补丁分开，是因为 `<w:spacing>` 是**属性合并**而不是元素替换：
 * 段前/段后间距也存在同一个元素上，整体替换会把它们清掉。
 */
export function patchLineSpacingOnly(xml: string, multiple: number): string {
  const pPrMatch = /<w:pPr\s*\/>|<w:pPr(?:\s[^>]*)?>([\s\S]*?)<\/w:pPr>/.exec(xml);
  if (pPrMatch && pPrMatch[0] !== "<w:pPr />" && pPrMatch[0] !== "<w:pPr/>") {
    const inner = pPrMatch[1] ?? "";
    return xml.replace(pPrMatch[0], `<w:pPr>${applyLineSpacingMultiple(inner, multiple)}</w:pPr>`);
  }
  const open = /<w:p(?:\s[^>]*)?>/.exec(xml);
  if (!open) return xml;
  const spacing = `<w:pPr><w:spacing w:line="${Math.round(TWIPS_PER_LINE * multiple)}" w:lineRule="auto"/></w:pPr>`;
  return xml.replace(open[0], `${open[0]}${spacing}`);
}

/** 从表格行 OOXML 中读出 cantSplit。 */
export function readTableRowPropertiesFromXml(xml: string): Required<TableRowPatch> {
  const m = /<w:cantSplit(\s[^>]*)?\/>/.exec(xml);
  if (!m) return { cantSplit: false };
  const val = /w:val="([^"]*)"/.exec(m[0]);
  if (!val) return { cantSplit: true };
  const raw = val[1]!.toLowerCase();
  return { cantSplit: raw !== "0" && raw !== "false" && raw !== "off" };
}

/** 包一层命名空间，Word 的 insertOoxml 要求片段自带命名空间声明。 */
export function ensureWordNamespace(xml: string): string {
  if (xml.includes("xmlns:w=")) return xml;
  return xml.replace(/<w:([A-Za-z]+)/, `<w:$1 xmlns:w="${W_NS}"`);
}

/** 读取某个段落的 OOXML（按段落下标）。 */
export async function getParagraphOoxml(paragraphIndex: number): Promise<string> {
  return runInWord(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();
    const paragraph = paragraphs.items[paragraphIndex];
    if (!paragraph) {
      throw new OfficeCallError("ItemNotFound", `段落下标越界：${paragraphIndex}`);
    }
    const result = paragraph.getOoxml();
    await context.sync();
    return result.value;
  });
}

/** 读取某个表格行的 OOXML。行级 OOXML 只能通过单元格的父行范围间接获取。 */
export async function getTableRowOoxml(tableIndex: number, rowIndex: number): Promise<string> {
  return runInWord(async (context) => {
    const tables = context.document.tables;
    tables.load("items");
    await context.sync();
    const table = tables.items[tableIndex];
    if (!table) {
      throw new OfficeCallError("ItemNotFound", `表格下标越界：${tableIndex}`);
    }
    const rows = table.rows;
    rows.load("items");
    await context.sync();
    const row = rows.items[rowIndex];
    if (!row) {
      throw new OfficeCallError("ItemNotFound", `表格行下标越界：${tableIndex}/${rowIndex}`);
    }
    const result = row.range.getOoxml();
    await context.sync();
    return result.value;
  });
}

/**
 * 用补丁后的 OOXML 替换原段落。
 *
 * 注意：这是**会改变文档**的操作，调用方必须已经完成 dryRun + 用户确认 + 快照。
 * 本函数只负责执行与错误归一化，不负责授权判断。
 */
export async function replaceParagraphOoxml(paragraphIndex: number, patchedXml: string): Promise<void> {
  const check = checkXmlFragment(patchedXml);
  if (!check.ok) {
    throw new OfficeCallError("InvalidArgument", `OOXML 补丁不合法：${check.issues.map((i) => i.message).join("；")}`);
  }
  try {
    await runInWord(async (context) => {
      const paragraphs = context.document.body.paragraphs;
      paragraphs.load("items");
      await context.sync();
      const paragraph = paragraphs.items[paragraphIndex];
      if (!paragraph) {
        throw new OfficeCallError("ItemNotFound", `段落下标越界：${paragraphIndex}`);
      }
      paragraph.insertOoxml(ensureWordNamespace(patchedXml), "Replace");
      await context.sync();
    });
  } catch (error) {
    if (error instanceof OfficeCallError) throw error;
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(normalized.code, `插入 OOXML 失败：${normalized.message}`, normalized.detail);
  }
}

/** 用补丁后的 OOXML 替换表格行。 */
export async function replaceTableRowOoxml(tableIndex: number, rowIndex: number, patchedXml: string): Promise<void> {
  const check = checkXmlFragment(patchedXml);
  if (!check.ok) {
    throw new OfficeCallError("InvalidArgument", `OOXML 补丁不合法：${check.issues.map((i) => i.message).join("；")}`);
  }
  try {
    await runInWord(async (context) => {
      const tables = context.document.tables;
      tables.load("items");
      await context.sync();
      const table = tables.items[tableIndex];
      if (!table) throw new OfficeCallError("ItemNotFound", `表格下标越界：${tableIndex}`);
      const rows = table.rows;
      rows.load("items");
      await context.sync();
      const row = rows.items[rowIndex];
      if (!row) throw new OfficeCallError("ItemNotFound", `表格行下标越界：${tableIndex}/${rowIndex}`);
      row.range.insertOoxml(ensureWordNamespace(patchedXml), "Replace");
      await context.sync();
    });
  } catch (error) {
    if (error instanceof OfficeCallError) throw error;
    const normalized = normalizeOfficeError(error);
    throw new OfficeCallError(normalized.code, `插入表格行 OOXML 失败：${normalized.message}`, normalized.detail);
  }
}

/** 读取正文 OOXML（整篇），仅用于诊断与快照，不用于写回。 */
export async function getBodyOoxml(): Promise<string> {
  return runInWord(async (context) => {
    const result = context.document.body.getOoxml();
    await context.sync();
    return result.value;
  });
}

/**
 * 用 OOXML 片段整体替换正文。
 *
 * 这是"恢复到执行前"里唯一能在 Office.js 内做成的路径：
 * - 无法用 docx 字节整体还原文档（Office.js 没有这个 API）；
 * - 但可以用 insertOoxml("Replace") 把正文换回快照里的 XML。
 *
 * 已知边界（必须如实告知用户）：
 * - 只覆盖**正文**。页眉页脚、脚注尾注、批注不在 body 里，不会被还原；
 * - 会清掉正文里的批注锚点（批注本身属于正文标记的一部分）。
 *
 * 因此恢复后必须重建索引与版本——正文换了，所有 anchorId 全部失效。
 */
export async function replaceBodyOoxml(ooxml: string): Promise<void> {
  if (ooxml.trim().length === 0) {
    throw new OfficeCallError("InvalidArgument", "快照内容为空，拒绝用空内容覆盖正文");
  }
  await runInWord(async (context) => {
    context.document.body.insertOoxml(ensureWordNamespace(ooxml), "Replace");
    await context.sync();
  });
}
