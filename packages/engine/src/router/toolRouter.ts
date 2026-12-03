/**
 * Tool Router：把“语义工具”映射到具体适配器，并决定降级顺序。
 *
 * 两条硬规则（计划 4.5.3 / 6.4）：
 * - 不设全局优先级，路由按操作类型查表；表内容与计划 4.5.2 一致；
 * - 只有在**确认上一次尝试没有产生修改**时才允许切换适配器；
 *   COM 超时这类“结果未知”必须先协调，绝不能换个适配器再写一次。
 */

import type { AdapterId, CapabilityId, CapabilityMatrix, RoutePlan, ToolResult, ToolSpec } from "@word-agent/protocol";

/** 计划 4.5.2 的操作类型。路由表按它分桶，而不是按工具名逐个配置。 */
export type RouteCategory =
  | "text-read"
  | "font-format"
  | "paragraph-edit"
  | "pagination"
  | "page-position"
  | "equation"
  | "xml-attribute"
  | "visual-analysis"
  | "offline-batch";

export interface RouteRule {
  preferred: AdapterId;
  fallbacks: AdapterId[];
  reason: string;
}

export type RouteTable = Record<RouteCategory, RouteRule>;

export interface RouteInput {
  tool: ToolSpec;
  matrix: CapabilityMatrix;
  comBound: boolean;
  comHealthy: boolean;
}

/** 与计划 4.5.2 的路由表逐行对应。 */
export const DEFAULT_ROUTES: RouteTable = {
  "text-read": {
    preferred: "officejs",
    fallbacks: ["ooxml"],
    reason: "普通文本读取：Office.js 最快最稳定，OOXML 只读兜底",
  },
  "font-format": {
    preferred: "officejs",
    fallbacks: ["ooxml"],
    reason: "字体/字号/颜色/上标：Office.js 原生字体属性，OOXML 兜底",
  },
  "paragraph-edit": {
    preferred: "officejs",
    fallbacks: ["ooxml"],
    reason: "普通段落编辑（对齐、缩进、间距）：Office.js 优先",
  },
  pagination: {
    preferred: "com",
    fallbacks: ["ooxml"],
    reason: "复杂分页属性：COM 能精确设置 PageBreakBefore / AllowBreakAcrossPages，不可用时走 OOXML",
  },
  "page-position": {
    preferred: "com",
    fallbacks: ["pdf"],
    reason: "精确坐标/页码：COM Range.Information 最准，不可用时用 PDF 页信息兜底",
  },
  equation: {
    preferred: "com",
    fallbacks: ["ooxml"],
    reason: "原生数学公式：COM Range.OMaths 优先，OOXML m:oMath 兜底",
  },
  "xml-attribute": {
    preferred: "ooxml",
    fallbacks: ["com"],
    reason: "Office.js 缺失的 XML 属性：局部 OOXML 补丁优先",
  },
  "visual-analysis": {
    preferred: "pdf",
    fallbacks: ["com"],
    reason: "页面视觉分析：PDF 渲染优先，COM 页面信息兜底",
  },
  "offline-batch": {
    preferred: "ooxml",
    fallbacks: [],
    reason: "批量离线处理：由 Open XML SDK/离线工具承担，引擎侧只保留 OOXML 路径",
  },
};

/**
 * 工具名 → 操作类型。
 *
 * 显式列表而非按 sideEffect 猜：路由错了会导致写操作落到不合适的适配器上，
 * 这类错误必须能被代码审查直接看出来。
 */
const TOOL_CATEGORIES: Record<string, RouteCategory> = {
  get_document_info: "text-read",
  get_outline: "text-read",
  read_paragraphs: "text-read",
  read_node: "text-read",
  search_text: "text-read",
  get_selection: "text-read",
  get_page_count: "page-position",
  get_page_of_node: "page-position",
  inspect_layout: "xml-attribute",
  inspect_table: "text-read",
  measure_page_gaps: "visual-analysis",
  replace_selection: "paragraph-edit",
  insert_text: "paragraph-edit",
  delete_range: "paragraph-edit",
  format_text: "font-format",
  format_paragraph: "paragraph-edit",
  apply_style: "paragraph-edit",
  set_superscript: "font-format",
  scan_citations: "text-read",
  set_paragraph_layout: "pagination",
  set_table_row_cant_split: "pagination",
  goto_page: "page-position",
  scroll_window: "page-position",
  toggle_ribbon: "page-position",
  get_range_information: "page-position",
  get_omaths: "equation",
  export_pdf: "visual-analysis",
};

/** 未登记的工具按副作用保守归类：写操作走段落编辑路由，读操作走文本读取路由。 */
export function routeCategoryFor(tool: ToolSpec): RouteCategory {
  const known = TOOL_CATEGORIES[tool.name];
  if (known) return known;
  return tool.sideEffect === "read" ? "text-read" : "paragraph-edit";
}

/** 适配器当前是否可用。officejs/ooxml 都依赖 WordApi 1.1 的 getOoxml 能力。 */
export function adapterUsable(
  adapter: AdapterId,
  matrix: CapabilityMatrix,
  comBound: boolean,
  comHealthy: boolean,
): boolean {
  switch (adapter) {
    case "officejs":
    case "ooxml":
      return isAvailable(matrix, "WordApi.1.1");
    case "com":
      // 未安装、未启动、未绑定任一情况都视为不可用（计划 4.9.1）。
      return comBound && comHealthy && isAvailable(matrix, "ComBridge.health");
    case "pdf":
      return isAvailable(matrix, "PdfAnalyzer.layout") || isAvailable(matrix, "Office.getFile.Pdf");
    default:
      return false;
  }
}

function isAvailable(matrix: CapabilityMatrix, id: CapabilityId): boolean {
  return matrix.capabilities[id]?.status === "available";
}

/** 上一次失败是否“确认未产生修改”，从而允许换适配器重试。 */
const SAFE_TO_SWITCH: ReadonlySet<string> = new Set([
  "CapabilityMissing",
  "SchemaValidation",
  "TargetNotFound",
  "AmbiguousAnchor",
  "DocumentReadOnly",
  "DocumentChanged",
  "Cancelled",
]);

export class ToolRouter {
  private readonly routes: RouteTable;

  constructor(routes?: RouteTable) {
    this.routes = routes ?? DEFAULT_ROUTES;
  }

  /**
   * 计算候选适配器顺序。
   *
   * 不可用的适配器直接剔除而不是排到后面：让一个必然失败的适配器留在候选里，
   * 只会制造一次无意义的超时，甚至触发 Unknown 协调。
   *
   * 注意这里**不**用 tool.requires 过滤适配器：requires 描述的是“环境里必须有这个能力
   * 才能向模型暴露该工具”（见 listToolsFor），而同一语义操作在不同适配器下依赖不同的
   * 底层能力（例如分页属性走 COM 需要 ComBridge，走 OOXML 只需要 WordApi）。
   * 用 requires 逐个卡适配器会把合法兜底路径误杀。
   */
  plan(input: RouteInput): RoutePlan {
    const { tool, matrix, comBound, comHealthy } = input;
    const category = routeCategoryFor(tool);
    const rule = this.routes[category];
    const ordered = rule ? [rule.preferred, ...rule.fallbacks] : [tool.preferredAdapter ?? "officejs"];

    const seen = new Set<AdapterId>();
    const candidates: AdapterId[] = [];
    const rejected: string[] = [];

    for (const adapter of ordered) {
      if (seen.has(adapter)) continue;
      seen.add(adapter);
      if (!adapterUsable(adapter, matrix, comBound, comHealthy)) {
        rejected.push(`${adapter} 当前不可用`);
        continue;
      }
      candidates.push(adapter);
    }

    // 被剔除的适配器也要写进 reason：Tool Trace 必须能解释“为什么这次没走 COM”，
    // 否则用户看到降级结果却找不到原因。
    const skipped = rejected.length > 0 ? `；已跳过：${rejected.join("；")}` : "";
    const reason =
      candidates.length === 0
        ? `${tool.name}（${category}）无可用适配器：${rejected.join("；") || "路由表为空"}`
        : `${tool.name}（${category}）：${rule?.reason ?? "按首选适配器路由"}；候选 ${candidates.join(" → ")}${skipped}`;

    return { tool: tool.name, candidates, reason };
  }

  /**
   * 是否允许在失败后切换适配器。
   *
   * 默认返回 false（失败关闭）：只有当失败码明确表示“文档未被触碰”时才放行。
   * UnknownResult、Timeout、AdapterFailure 都可能已经写进去了，必须走事务协调。
   */
  canSwitch(previous: ToolResult): boolean {
    if (previous.ok) return false; // 已经成功修改，切换等于重复写入
    if ((previous.changedNodes?.length ?? 0) > 0) return false;
    const error = previous.error;
    if (!error) return false;
    if (error.requiresReconcile) return false;
    if (error.code === "UnknownResult") return false;
    return SAFE_TO_SWITCH.has(error.code);
  }
}
