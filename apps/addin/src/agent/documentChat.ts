/**
 * 文档对话的 addin 薄适配层（M2 接线）。
 *
 * 识别意图、来源链接、计划绑定/校验/生成的全部逻辑都在 @word-agent/engine 的
 * chat/documentChat 里；本文件只负责把 addin 侧的三样东西注入引擎工厂：
 * - messages：逐个 i18n key 绑定的 t()（文案随当前 locale 变化，不在内核里固化）；
 * - scanCitations：office/pages.ts 的真实引用/参考文献区扫描；
 * - specs：agentClient 的 TOOL_SPEC_MAP（工具名 → 定义）。
 *
 * 对外保留迁移前的全部导出名，ChatPanel / EditPlanCard / App / store / 测试无需改 import 语义。
 */
import type { DocumentSnapshot, NodeLookup, OfficeDocumentSession } from "@word-agent/protocol";
import {
  bodyNodes,
  createDocumentChat,
  documentSources,
  identifyChatTask,
  type ChatTask,
  type DocumentSource,
} from "@word-agent/engine";
import { t } from "../i18n/index.js";
import { scanCitations } from "../office/pages.js";
import type { DocumentSessionTracker } from "../office/session.js";
import { TOOL_SPEC_MAP } from "./agentClient.js";

/* 纯识别 / 来源链接函数直接从引擎透传，不再在 addin 保留副本。 */
export { bodyNodes, documentSources, identifyChatTask };
export type { ChatTask, DocumentSource };

/**
 * 一轮文档对话的快照上下文。
 *
 * 字段与引擎的 DocumentTurn 结构兼容；tracker 保留 addin 的完整
 * DocumentSessionTracker（ChatPanel 会把它交给 createAgentDeps 做 refresh），
 * 比内核要求的最小形状更具体，可直接传入引擎函数。
 */
export interface DocumentTurn {
  session: OfficeDocumentSession;
  tracker: DocumentSessionTracker;
  snapshot: DocumentSnapshot;
  index: NodeLookup;
  coverage: { total: number; live: boolean };
}

/**
 * 引擎要求的 8 个文案端口：每个都绑定到迁移前使用的 i18n key。
 * 用箭头函数包一层而不是在模块加载时求值，语言切换后立即生效。
 */
const messages = {
  docReadOnly: () => t("chat.documentReadOnly"),
  writeCoverage: () => t("chat.writeCoverage"),
  rewriteSelectText: () => t("chat.rewrite.selectText"),
  rewriteProtected: () => t("chat.rewrite.protected"),
  planCheck: () => t("chat.planCheck"),
  planStale: () => t("chat.planStale"),
  rewriteReadback: () => t("chat.rewrite.readback"),
  rewriteSelectionChanged: () => t("chat.rewrite.selectionChanged"),
} as const;

const chat = createDocumentChat({
  messages,
  scanCitations: (input) => scanCitations(input),
  specs: TOOL_SPEC_MAP,
});

/** 三个计划步骤直接来自引擎工厂；签名与迁移前一致。 */
export const { bindChatPlan, validateChatPlan, prepareChatPlan } = chat;
