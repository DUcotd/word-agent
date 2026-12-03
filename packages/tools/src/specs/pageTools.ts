/**
 * 页面与视图工具（计划 6.1 的页面项 + 6.3 的视图项）。
 *
 * 两类工具放在一起是因为它们共享同一个前提：**页面信息来自 WordApiDesktop 1.2+ 或 PDF/COM 兜底**。
 * 旧版 Word 上这些工具应当整体从模型视野消失，而不是逐个能力判断。
 *
 * 注意其中只有三个是“仅改视图”（goto_page / scroll_window / toggle_ribbon）：
 * 它们不修改文档内容，因此 supportsDryRun=false、riskLevel=low；
 * 其余是只读，dryRun 同样无意义。用 supportsDryRun 区分“改文档”与“不改文档”，
 * 而不是新造 sideEffect 值去改 protocol 契约。
 */

import type { ToolSpec } from "@word-agent/protocol";
import { anchorIdSchema, pageRangeSchema } from "@word-agent/protocol";

/** Phase 3–5 的页面与视图工具定义。 */
export const PAGE_TOOLS: ToolSpec[] = [
  {
    name: "get_page_count",
    version: "1.0.0",
    description:
      "获取文档总页数。页数来源会明确标注（Word 页面 API / PDF / COM），因为不同来源在同一文档上可能不一致。" +
      "来源由可用能力自动决定，调用方无需指定。",
    inputSchema: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
    requires: ["WordApiDesktop.1.2"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "get_page_of_node",
    version: "1.0.0",
    description:
      "查询指定节点所在的页码。不可见范围可能拿不到页码（返回 null 并标注来源），此时应改用 PDF 兜底而不是猜测。",
    inputSchema: {
      type: "object",
      properties: {
        anchorId: anchorIdSchema,
      },
      required: ["anchorId"],
      additionalProperties: false,
    },
    requires: ["WordApiDesktop.1.2"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "measure_page_gaps",
    version: "1.0.0",
    description:
      "测量页面留白并分类异常原因（段落分页属性 / 表格跨页 / 浮动对象 / 分节符 / 样式继承 / 合理留白）。" +
      "实现方式是先把文档导出为 PDF，再交给 PDF Analyzer 服务逐页量几何。" +
      "只返回**有问题的页**（normal 与合理留白会被剔除），避免几十页几何数据撑爆上下文。",
    inputSchema: {
      type: "object",
      properties: {
        fromPage: { type: "number", minimum: 1, description: "起始页（1 基），不传表示从头开始。" },
        toPage: { type: "number", minimum: 1, description: "结束页（含），不传表示到文档末尾。" },
        maxPages: { type: "number", minimum: 1, maximum: 200, description: "最多分析多少页，用于大文档快速取样。" },
        minGapPt: {
          type: "number",
          minimum: 0,
          description: "判定为异常的最小留白（pt），默认 40。几 pt 的差异是排版正常抖动，不算问题。",
          default: 40,
        },
      },
      additionalProperties: false,
    },
    requires: ["PdfAnalyzer.layout"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "pdf",
  },
  {
    name: "goto_page",
    version: "1.0.0",
    description:
      "滚动视图到指定页，可选选中该页。只改变视图位置，不修改文档内容。用于让用户看到将要修改的位置。",
    inputSchema: {
      type: "object",
      properties: {
        pageIndex: { type: "number", minimum: 1, description: "目标页码（1 基）。" },
        select: { type: "boolean", description: "是否选中该页内容，默认 false。", default: false },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
    requires: ["WordApiDesktop.1.4"],
    sideEffect: "layout",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "scroll_window",
    version: "1.0.0",
    description: "按页或按行滚动当前窗口。只改变视图，不修改文档。",
    inputSchema: {
      type: "object",
      properties: {
        direction: { type: "string", enum: ["up", "down"], description: "滚动方向。" },
        unit: { type: "string", enum: ["page", "line"], description: "滚动单位。" },
        count: { type: "number", minimum: 1, maximum: 100, description: "滚动数量，默认 1。", default: 1 },
      },
      required: ["direction", "unit"],
      additionalProperties: false,
    },
    requires: ["WordApiDesktop.1.4"],
    sideEffect: "layout",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "toggle_ribbon",
    version: "1.0.0",
    description:
      "切换功能区显示状态（显示↔隐藏），为文档内容腾出屏幕空间。可逆操作，不修改文档内容。" +
      "注意：Word 不提供读取功能区当前状态的 API，因此本工具只能**切换**，不能设置绝对状态。",
    inputSchema: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
    requires: ["WordApiDesktop.1.4"],
    sideEffect: "layout",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "get_range_information",
    version: "1.0.0",
    description:
      "获取范围的精确页码与纵向坐标（COM Range.Information）。不可见范围可能拿不到有效值，此时返回 visible=false 而不是猜测。",
    inputSchema: {
      type: "object",
      properties: {
        anchorId: anchorIdSchema,
      },
      required: ["anchorId"],
      additionalProperties: false,
    },
    requires: ["ComBridge.measure"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "com",
  },
  {
    name: "get_omaths",
    version: "1.0.0",
    description:
      "访问原生公式对象（COM Range.OMaths），返回规范化 XML 与线性文本。用于检查公式是否被破坏。",
    inputSchema: {
      type: "object",
      properties: {
        anchorIds: { type: "array", items: anchorIdSchema, description: "要读取的公式节点锚点；不传表示全文公式。" },
      },
      additionalProperties: false,
    },
    requires: ["ComBridge.omath"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "com",
  },
  {
    name: "export_pdf",
    version: "1.0.0",
    description:
      "导出当前文档为 PDF 并触发浏览器下载，用于页面级验证。返回字节数与页数。" +
      "注意：任务窗格运行在浏览器沙箱里，无法写任意磁盘路径，因此只能下载、不能指定保存位置。",
    inputSchema: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
    requires: ["Office.getFile.Pdf"],
    sideEffect: "read",
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "officejs",
  },
  {
    name: "backup_copy",
    version: "1.0.0",
    description:
      "用 Word 的 SaveCopyAs 另存一份副本（保存到 Word Agent 的临时目录），并**如实报告原文档路径与文件名是否被改变**。" +
      "在批量修改前做一次，可以在改坏时回到这一版；返回值里的 pathUnchanged / nameUnchanged 是「另存副本不会动到原文档」的证据。" +
      "需要 Word Bridge（COM）可用；不可用时返回 CapabilityMissing。",
    inputSchema: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
    requires: ["ComBridge.saveCopy"],
    sideEffect: "write",
    /*
     * 不支持 dryRun。
     *
     * dryRun 的语义是"演练一次写操作但不落盘"。而 backup_copy 的全部价值
     * 就是真的生成一份文件——演练版什么都不产出，对用户毫无意义，
     * 反而会让人以为"已经备份过了"。
     *
     * 执行器里仍然保留了 dryRun 分支（返回明确说明），
     * 以防模型自己传了这个参数。
     */
    supportsDryRun: false,
    riskLevel: "low",
    preferredAdapter: "com",
  },
];
