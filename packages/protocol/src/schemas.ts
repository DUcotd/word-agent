/**
 * 工具输入输出的 JSON Schema 片段复用器。
 *
 * 为什么单独一个文件：27 个语义工具大量复用相同的参数形状（锚点、范围、格式值），
 * 集中定义可以保证模型看到的 schema 与校验器用的是同一份定义。
 */

import type { JsonSchema } from "./tool.js";

export const anchorIdSchema: JsonSchema = {
  type: "string",
  description: "目标节点的锚点提示。服务端每次写入前会用 AnchorResolver 重新解析，不保证稳定。",
};

export const chapterPathSchema: JsonSchema = {
  type: "array",
  items: { type: "string" },
  description: "章节路径，例如 [\"第二章\", \"2.3 研究方法\"]。用于缩小锚点解析范围。",
};

export const nodeTypeSchema: JsonSchema = {
  type: "string",
  enum: ["heading", "paragraph", "table", "cell", "equation", "image", "field", "bookmark", "revision", "section"],
};

export const rangeSchema: JsonSchema = {
  type: "object",
  description: "文档范围。start/end 为段落序号（0 基）。",
  properties: {
    startParagraph: { type: "number", minimum: 0 },
    endParagraph: { type: "number", minimum: 0 },
    anchorId: anchorIdSchema,
  },
  additionalProperties: false,
};

export const fontFormatSchema: JsonSchema = {
  type: "object",
  description: "字符格式。只传需要修改的字段，未传的字段保持不变。",
  properties: {
    fontName: { type: "string" },
    fontSize: {
      type: "number",
      minimum: 1,
      maximum: 200,
      description:
        "字号，单位磅。中文字号对照：初号=42、小初=36、一号=26、小一=24、二号=22、小二=18、" +
        "三号=16、小三=15、四号=14、小四=12、五号=10.5、小五=9、六号=7.5、七号=5.5、八号=5。" +
        "例如「小四号宋体」应为 fontSize=12、fontName=宋体。",
    },
    bold: { type: "boolean" },
    italic: { type: "boolean" },
    underline: { type: "string", enum: ["none", "single", "double", "dotted", "wave"] },
    color: { type: "string", description: "十六进制颜色，例如 #FF0000" },
    superscript: { type: "boolean" },
    subscript: { type: "boolean" },
    highlightColor: { type: "string" },
  },
  additionalProperties: false,
};

export const paragraphFormatSchema: JsonSchema = {
  type: "object",
  description: "段落格式。只传需要修改的字段。",
  properties: {
    alignment: { type: "string", enum: ["left", "centered", "right", "justified"] },
    firstLineIndent: {
      type: "number",
      description: "首行缩进，单位磅（例如 24）。中文排版说「首行缩进 2 字符」请用 firstLineIndentChars。",
    },
    firstLineIndentChars: {
      type: "number",
      minimum: 0.5,
      maximum: 10,
      description: "首行缩进，单位字符：2 表示缩进 2 个字符（中文论文的常规做法）。会随字号自动缩放。",
    },
    leftIndent: { type: "number", description: "左缩进，单位磅。要「左缩进 2 字符」请用 leftIndentChars。" },
    rightIndent: { type: "number", description: "右缩进，单位磅。要「右缩进 2 字符」请用 rightIndentChars。" },
    leftIndentChars: { type: "number", minimum: 0.5, maximum: 20, description: "左缩进，单位字符（2 = 2 个字符）。" },
    rightIndentChars: { type: "number", minimum: 0.5, maximum: 20, description: "右缩进，单位字符。" },
    spaceBefore: { type: "number", description: "段前间距，磅" },
    spaceAfter: { type: "number", description: "段后间距，磅" },
    lineSpacing: {
      type: "number",
      minimum: 6,
      description: "固定行距，单位磅（例如 20）。要「1.5 倍行距」请用 lineSpacingMultiple，不要在这里填 1.5。",
    },
    lineSpacingMultiple: {
      type: "number",
      minimum: 0.5,
      maximum: 5,
      description: "倍行距：1.5 表示 1.5 倍。中文排版常说的「1.5 倍行距」用这个字段。",
    },
    lineUnitBefore: { type: "number" },
    lineUnitAfter: { type: "number" },
  },
  additionalProperties: false,
};

export const layoutSchema: JsonSchema = {
  type: "object",
  description: "分页相关属性。这些属性在 Office.js 中覆盖不全，通常走 OOXML 或 COM。",
  properties: {
    pageBreakBefore: { type: "boolean", description: "段前分页。" },
    keepWithNext: { type: "boolean", description: "与下段同页（Word 段落设置里的「与下段同页」）。" },
    keepLinesTogether: { type: "boolean", description: "段中不分页（Word 段落设置里的「段中不分页」）。" },
    widowControl: { type: "boolean", description: "孤行控制。" },
  },
  additionalProperties: false,
};

export const dryRunSchema: JsonSchema = {
  type: "boolean",
  description: "为 true 时只返回将要发生的修改，不写入文档。所有写工具都支持。",
  default: false,
};

export const pageRangeSchema: JsonSchema = {
  type: "object",
  properties: {
    startPage: { type: "number", minimum: 1 },
    endPage: { type: "number", minimum: 1 },
  },
  required: ["startPage", "endPage"],
  additionalProperties: false,
};

/** 组合出写工具的通用参数：目标 + dryRun。 */
export function withDryRun(props: Record<string, JsonSchema>, required: string[] = []): JsonSchema {
  return {
    type: "object",
    properties: { ...props, dryRun: dryRunSchema },
    required,
    additionalProperties: false,
  };
}
