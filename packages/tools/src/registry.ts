/**
 * 工具注册表：模型可见工具列表的唯一来源。
 *
 * 两个过滤维度缺一不可：
 * - 能力（matrix）：环境不支持的工具根本不该出现在模型视野里，否则模型会反复调用、
 *   反复失败，把轮数预算烧在不可能成功的操作上（计划 4.3.1 / 4.9.1）；
 * - 运行模式（mode）：Ask 模式只读，出现写工具就等于给了模型越权入口。
 */

import type { CapabilityId, CapabilityMatrix, SideEffect, ToolSpec } from "@word-agent/protocol";
import { READ_TOOLS } from "./specs/readTools.js";
import { PAGE_TOOLS } from "./specs/pageTools.js";
import { TEXT_TOOLS } from "./specs/textTools.js";
import { LAYOUT_TOOLS } from "./specs/layoutTools.js";
import { COM_TOOLS } from "./specs/comTools.js";

/** 运行模式与 engine 的 RunMode 同构；此处不 import engine 以免两个包互相依赖。 */
export type ToolRunMode = "ask" | "edit" | "agent";

/** 计划第 6 章表格里的 27 个工具名，顺序即契约顺序。 */
const CONTRACT_ORDER: readonly string[] = [
  // 6.1 只读
  "get_document_info",
  "get_outline",
  "read_paragraphs",
  "read_node",
  "search_text",
  "get_selection",
  "get_page_count",
  "get_page_of_node",
  "inspect_layout",
  "inspect_table",
  "measure_page_gaps",
  // 6.2 文本与格式
  "replace_selection",
  "insert_text",
  "delete_range",
  "format_text",
  "format_paragraph",
  "apply_style",
  "set_superscript",
  "scan_citations",
  // 6.3 版面与表格
  "set_paragraph_layout",
  "set_table_row_cant_split",
  "goto_page",
  "scroll_window",
  "toggle_ribbon",
  "get_range_information",
  "get_omaths",
  "export_pdf",
  /*
   * 第 71 轮补上：SaveCopyAs 备份。
   *
   * 服务端与 HTTP 契约早就实现了它，能力清单里却没有对应项，
   * 于是没有工具能声明依赖它，客户端的 saveCopy() 成了死代码。
   */
  "backup_copy",
];

/**
 * 全部语义工具。
 *
 * 顺序按计划第 6 章的契约顺序排列，而不是按文件分组顺序拼接：
 * 这个顺序就是模型看到的工具列表顺序，必须与文档一致，便于人工核对“工具是否齐全”。
 */
export const TOOL_SPECS: ToolSpec[] = (() => {
  const byName = new Map<string, ToolSpec>();
  for (const spec of [...READ_TOOLS, ...PAGE_TOOLS, ...TEXT_TOOLS, ...LAYOUT_TOOLS, ...COM_TOOLS]) {
    if (byName.has(spec.name)) throw new Error(`工具名重复：${spec.name}`);
    byName.set(spec.name, spec);
  }
  const missing = CONTRACT_ORDER.filter((name) => !byName.has(name));
  if (missing.length > 0) throw new Error(`缺少契约要求的工具：${missing.join(", ")}`);
  return CONTRACT_ORDER.map((name) => byName.get(name) as ToolSpec);
})();

const BY_NAME = new Map<string, ToolSpec>(TOOL_SPECS.map((spec) => [spec.name, spec]));

/** 按名字查工具定义。 */
export function getToolSpec(name: string): ToolSpec | undefined {
  return BY_NAME.get(name);
}

/**
 * 某运行模式允许的副作用集合。
 *
 * Ask 只读；Edit 与 Agent 都允许写，差别在授权方式（精确计划 vs 任务范围），
 * 而授权由 Policy Engine 判定，不属于工具列表过滤的职责。
 */
const MODE_SIDE_EFFECTS: Record<ToolRunMode, readonly SideEffect[]> = {
  ask: ["read"],
  edit: ["read", "write", "layout"],
  agent: ["read", "write", "layout"],
};

/** 工具声明的能力是否全部可用；未探测一律视为不可用。 */
export function capabilitiesSatisfied(matrix: CapabilityMatrix, requires: CapabilityId[]): boolean {
  return requires.every((id) => matrix.capabilities[id]?.status === "available");
}

/**
 * 列出当前环境与模式下可用的工具。
 *
 * 过滤而非报错：能力缺失是常态（旧版 Word、未安装 COM Bridge），
 * 让工具列表自然收缩，比让模型撞上 CapabilityMissing 更省轮次也更可解释。
 */
export function listToolsFor(input: { matrix: CapabilityMatrix; mode: ToolRunMode }): ToolSpec[] {
  const allowed = MODE_SIDE_EFFECTS[input.mode] ?? MODE_SIDE_EFFECTS.ask;
  return TOOL_SPECS.filter(
    (spec) => allowed.includes(spec.sideEffect) && capabilitiesSatisfied(input.matrix, spec.requires),
  );
}

/** 高风险工具名单，供 UI 提示“这些操作会单独要求确认”。 */
export function highRiskToolNames(): string[] {
  return TOOL_SPECS.filter((spec) => spec.riskLevel === "high").map((spec) => spec.name);
}
