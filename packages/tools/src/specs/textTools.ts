/**
 * 文本与格式工具（计划 6.2）。
 *
 * 全部是写工具，因此必须 supportsDryRun=true（计划 6.4）。
 * delete_range 是高风险：删除无法通过格式验证发现，只能靠快照回滚兜底。
 */

import type { ToolSpec } from "@word-agent/protocol";
import { anchorIdSchema, fontFormatSchema, paragraphFormatSchema, rangeSchema, withDryRun } from "@word-agent/protocol";

/** Phase 2–3 的文本与格式工具定义。 */
export const TEXT_TOOLS: ToolSpec[] = [
  {
    name: "replace_selection",
    version: "1.0.0",
    description:
      "用新文本替换当前选区内容。只影响选区，不影响选区外文本。改写任务优先使用它，避免全文替换带来的越权风险。",
    inputSchema: withDryRun(
      {
        text: { type: "string", description: "替换后的文本。" },
      },
      ["text"],
    ),
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "officejs",
  },
  {
    name: "insert_text",
    version: "1.0.0",
    description:
      "在指定锚点前后或文档末尾插入文本。position=end 时不使用 anchorId。插入不删除任何已有内容。",
    inputSchema: withDryRun(
      {
        text: { type: "string", description: "要插入的文本。" },
        position: {
          type: "string",
          enum: ["before", "after", "end"],
          description: "插入位置：锚点前 / 锚点后 / 文档末尾。",
        },
        anchorId: anchorIdSchema,
      },
      ["text", "position"],
    ),
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "officejs",
  },
  {
    name: "delete_range",
    version: "1.0.0",
    description:
      "删除指定范围的段落内容。高风险操作：删除后无法通过文本验证发现误删，必须由用户单独确认，并依赖事务快照回滚。",
    inputSchema: withDryRun(
      {
        range: rangeSchema,
      },
      ["range"],
    ),
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "high",
    preferredAdapter: "officejs",
  },
  {
    name: "format_text",
    version: "1.0.0",
    description:
      "设置字符格式（字体、字号、粗体、斜体、颜色、下划线、上标/下标）。只修改传入的字段，未传字段保持不变。",
    inputSchema: withDryRun(
      {
        anchorIds: { type: "array", items: anchorIdSchema, description: "目标节点锚点列表。" },
        format: fontFormatSchema,
      },
      ["anchorIds", "format"],
    ),
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "officejs",
  },
  {
    name: "format_paragraph",
    version: "1.0.0",
    description: "设置段落格式（对齐、缩进、段前段后间距、行距）。只修改传入的字段。",
    inputSchema: withDryRun(
      {
        anchorIds: { type: "array", items: anchorIdSchema, description: "目标段落锚点列表。" },
        format: paragraphFormatSchema,
      },
      ["anchorIds", "format"],
    ),
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "officejs",
  },
  {
    name: "apply_style",
    version: "1.0.0",
    description:
      "为节点应用段落或字符样式。样式必须已存在于文档中；不会自动创建新样式，因为自动创建会让文档样式表失控。" +
      "中文版 Word 的样式名是「标题 1」而非「Heading 1」，可直接传中文名，工具会按 nameLocal 匹配。",
    inputSchema: withDryRun(
      {
        anchorIds: { type: "array", items: anchorIdSchema, description: "目标节点锚点列表。" },
        styleId: {
          type: "string",
          description: "样式名（本地化名称，例如「标题 1」或「Heading 1」）。不存在的样式会返回 TargetNotFound 并列出可用样式。",
        },
      },
      ["anchorIds", "styleId"],
    ),
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "officejs",
  },
  {
    name: "set_superscript",
    version: "1.0.0",
    description:
      "把正文中的引用标记（如 [1]、[1,2]、[1-3]）设为上标。默认不修改参考文献区，避免把文献列表本身变成上标。",
    inputSchema: withDryRun(
      {
        anchorIds: { type: "array", items: anchorIdSchema, description: "要处理的正文节点锚点列表。" },
        citationPattern: {
          type: "string",
          description: "识别引用的正则，默认匹配 [n] / [n,m] / [n-m]。仅用于本工具的匹配，不是文档内容。",
        },
      },
      ["anchorIds"],
    ),
    requires: ["WordApi.1.1"],
    sideEffect: "write",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "officejs",
  },
  {
    name: "scan_citations",
    version: "1.0.0",
    description:
      "识别正文引用标记与参考文献区，返回引用位置与需要保护的区域锚点。上标任务必须先调用它确认范围。",
    inputSchema: {
      type: "object",
      properties: {
        includeBibliography: { type: "boolean", description: "是否同时返回参考文献区锚点，默认 true。", default: true },
        pattern: { type: "string", description: "自定义引用识别正则，默认匹配 [n] / [n,m] / [n-m]。" },
      },
      additionalProperties: false,
    },
    requires: ["WordApi.1.1"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
];
