/**
 * 版面与表格工具（计划 6.3 中修改文档的部分）。
 *
 * 分页属性与表格行设置都走 COM/OOXML 双路径：Office.js 对这两类属性覆盖不全，
 * 所以 requires 里列出 ComBridge 能力，让 listToolsFor 在 COM 不可用时把它们从模型可见列表里剔除。
 *
 * 页面与视图工具（含只读的页数/页码查询）放在 pageTools.ts，
 * 因为它们的可用性取决于 WordApiDesktop / PDF 这类与分页写入完全不同的能力。
 */

import type { ToolSpec } from "@word-agent/protocol";
import { anchorIdSchema, layoutSchema, withDryRun } from "@word-agent/protocol";

/** Phase 3 的版面与表格写工具定义。 */
export const LAYOUT_TOOLS: ToolSpec[] = [
  {
    name: "set_paragraph_layout",
    version: "1.0.0",
    description:
      "设置段落的分页属性：pageBreakBefore（段前分页）、keepWithNext（与下段同页）、keepLinesTogether（段中不分页）、widowControl（孤行控制）。用于修复分页异常。",
    inputSchema: withDryRun(
      {
        anchorIds: { type: "array", items: anchorIdSchema, description: "目标段落锚点列表。" },
        layout: layoutSchema,
      },
      ["anchorIds", "layout"],
    ),
    requires: ["ComBridge.paragraphFormat"],
    sideEffect: "layout",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "com",
  },
  {
    name: "set_table_row_cant_split",
    version: "1.0.0",
    description:
      "设置表格行禁止跨页断行（AllowBreakAcrossPages=false）。不传 rowIndexes 时作用于整张表。用于修复表格被分页切开的问题。",
    inputSchema: withDryRun(
      {
        anchorId: anchorIdSchema,
        rowIndexes: {
          type: "array",
          items: { type: "number", minimum: 0 },
          description: "行序号（0 基）。不传表示整张表。",
        },
        cantSplit: { type: "boolean", description: "是否禁止跨页断行，默认 true。", default: true },
      },
      ["anchorId"],
    ),
    requires: ["ComBridge.tableRow"],
    sideEffect: "layout",
    supportsDryRun: true,
    riskLevel: "medium",
    preferredAdapter: "com",
  },
];
