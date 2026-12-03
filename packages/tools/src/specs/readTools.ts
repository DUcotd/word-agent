/**
 * 只读工具（计划 6.1 中不涉及页面的部分）。
 *
 * 只读工具的 riskLevel 一律 low 且 supportsDryRun=false：
 * dryRun 是写工具的概念，给只读工具加 dryRun 只会让模型困惑。
 *
 * 页面相关工具（get_page_count / get_page_of_node / measure_page_gaps）单独放在 pageTools.ts：
 * 它们依赖 WordApiDesktop / PDF 渲染这类**可能缺失**的能力，与基础读取的降级路径完全不同。
 */

import type { ToolSpec } from "@word-agent/protocol";
import { anchorIdSchema, chapterPathSchema, nodeTypeSchema, rangeSchema } from "@word-agent/protocol";

/** Phase 1–3 的基础读取工具定义。 */
export const READ_TOOLS: ToolSpec[] = [
  {
    name: "get_document_info",
    version: "1.0.0",
    description:
      "获取当前文档的基本信息：标题、段落数、字数、文件路径、是否只读、节数。任何任务开始前先调用它确认文档身份。",
    inputSchema: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "get_outline",
    version: "1.0.0",
    description: "获取标题大纲与章节路径，用于建立文档结构认知、定位章节。返回按文档顺序排列的标题节点。",
    inputSchema: {
      type: "object",
      properties: {
        maxDepth: {
          type: "number",
          minimum: 1,
          maximum: 9,
          description: "最大标题层级，默认 3。层级越大返回越多。",
          default: 3,
        },
      },
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "read_paragraphs",
    version: "1.0.0",
    description:
      "按范围读取段落及其样式。范围可以是段落序号区间或某个锚点。用于读取正文内容、检查格式。默认限制返回条数，避免大文档一次性塞满上下文。",
    inputSchema: {
      type: "object",
      properties: {
        range: rangeSchema,
        includeFormat: { type: "boolean", description: "是否返回字体/段落格式快照，默认 false。", default: false },
        limit: { type: "number", minimum: 1, maximum: 500, description: "最多返回段落数，默认 50。", default: 50 },
      },
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "read_node",
    version: "1.0.0",
    description:
      "读取指定节点的完整详情：文本、样式、层级、相邻节点哈希、可选的 OOXML 片段。用于写入前确认目标节点。",
    inputSchema: {
      type: "object",
      properties: {
        anchorId: anchorIdSchema,
        includeOoxml: { type: "boolean", description: "是否返回该节点的 OOXML 片段，默认 false。", default: false },
      },
      required: ["anchorId"],
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "search_text",
    version: "1.0.0",
    description:
      "全文检索，返回命中节点及其章节路径。查询可按空格/标点拆成多个词，" +
      "**所有词都出现**才算命中（AND），适合「研究方法 访谈」这类多概念查询；" +
      "匹配不区分大小写、忽略全角/半角差异与字间空格。" +
      "注意：重复文本会返回多个命中，写入前必须确认唯一性。",
    inputSchema: {
      type: "object",
      properties: {
        query: {
          type: "string",
          description: "要查找的文本。可写多个词（空格或标点分隔），全部出现才算命中。",
        },
        chapterPath: chapterPathSchema,
        nodeType: nodeTypeSchema,
        caseSensitive: { type: "boolean", description: "是否区分大小写，默认 false。", default: false },
        limit: { type: "number", minimum: 1, maximum: 100, description: "最多返回命中数，默认 20。", default: 20 },
      },
      required: ["query"],
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "get_selection",
    version: "1.0.0",
    description: "获取当前选区文本、所在段落与页码。用户说“这一段”“选中的内容”时先调用它。",
    inputSchema: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "inspect_layout",
    version: "1.0.0",
    description:
      "检查段落的分页相关属性（pageBreakBefore、keepNext、keepLines、widowControl）与 OOXML 标记。用于诊断分页异常。",
    inputSchema: {
      type: "object",
      properties: {
        anchorIds: { type: "array", items: anchorIdSchema, description: "要检查的节点锚点列表。" },
      },
      required: ["anchorIds"],
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "ooxml",
  },
  {
    name: "inspect_table",
    version: "1.0.0",
    description: "检查表格结构：列数、每行的单元格数、是否允许跨页断行、行高。用于诊断表格跨页问题。",
    inputSchema: {
      type: "object",
      properties: {
        anchorId: anchorIdSchema,
      },
      required: ["anchorId"],
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
];
