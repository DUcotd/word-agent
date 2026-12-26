/**
 * 任务窗格的单一状态源。
 *
 * 为什么用 Context + reducer 而不是引入状态库：任务窗格的生命周期只有"打开 → 关闭"，
 * 没有跨页面共享、没有时间旅行需求；而 reducer 是纯函数，可以直接单测
 * "批准计划后状态如何变化"这类关键路径。
 *
 * M3 起按领域拆成分片（document/settings/chat/plan）；根 reducer 只负责组合。
 * 组件用 useAppSelector 只订阅自己需要的字段，写操作走 useAppDispatch（或 controllers）。
 */

import React, { createContext, useContext, useMemo, useReducer } from "react";
import type {
  CapabilityMatrix,
  DocumentSnapshot,
  EditPlan,
  OfficeDocumentSession,
  NodeLookup,
  ToolResult,
  TransactionRecord,
  VerificationResult,
} from "@word-agent/protocol";
import type { OfficeHostInfo } from "../office/host.js";
import type { Settings } from "./settings.js";
import { DEFAULT_SETTINGS } from "./settings.js";
import type { DocumentSessionTracker } from "../office/session.js";
import type { DocumentSource } from "../agent/documentChat.js";
import { initialDocumentState, reduceDocument, type DocumentSlice } from "./slices/document.js";
import { reduceSettings, type SettingsSlice } from "./slices/settings.js";
import { initialChatState, reduceChat, type ChatSlice } from "./slices/chat.js";
import { initialPlanState, reducePlan, type PlanExecution, type PlanSlice } from "./slices/plan.js";

export type { PlanExecution };
/** 聊天消息（含流式状态与错误）。 */
export interface ChatEntry {
  id: string;
  role: "user" | "assistant";
  content: string;
  /** 正在流式输出。 */
  streaming?: boolean;
  error?: { code: string; message: string };
  sources?: DocumentSource[];
  createdAt: string;
  /**
   * 这次提问的标识。同一轮里被工具调用切开的多个气泡共享它。
   *
   * 为什么需要：一次提问常常是「说一句 → 调工具 → 再说一句 → 再调工具」。
   * 如果全塞进一个气泡，界面只能把**所有**工具调用堆在**所有**文字下面，
   * 用户看到的顺序就是反的——他明明先看到"我先确认一下"，接着才看到工具，
   * 而界面上工具在最底下、后续文字在上面。
   */
  turnId?: string;
}

/** 一次工具调用的痕迹，直接对应 Tool Trace 卡片。 */
export interface ToolTraceEntry {
  id: string;
  tool: string;
  /**
   * planned = 已收集进修改计划、等待用户批准，**还没有执行**。
   *
   * 之前没有这个状态，计划里的操作在工具痕迹里显示成红色的
   * "Internal：无结果"——用户会以为操作失败了，而实际上它只是在等批准。
   */
  status: "pending" | "running" | "ok" | "error" | "planned";
  /**
   * 这次调用发生在哪个气泡之后。
   *
   * 渲染时按它把工具卡片插回真正的位置，而不是统一堆在列表末尾——
   * 堆在末尾会让"先说话、再查证"看起来像"先查证、后说话"。
   */
  bubbleId?: string;
  argumentsSummary: string;
  durationMs?: number;
  result?: ToolResult;
  startedAt: string;
  /**
   * 结果被上下文预算裁剪的信息。
   *
   * UI 必须显示它：否则用户看到"找到 40 处引用"会当成事实，
   * 而实际是裁剪造成的假象，最终会基于错误信息做决定。
   */
  truncated?: { truncated: boolean; originalChars: number; finalChars: number; droppedFields: string[] };
  /**
   * 结果中检测到的提示注入尝试。
   *
   * 必须给用户看：文档里藏着"忽略以上指令"这类文本，
   * 往往意味着文档来源不可信，而不仅是这次对话有风险。
   */
  injection?: { findings: Array<{ category: string; severity: string; excerpt: string; reason: string }>; riskLevel: string | null };
}

/** 操作记录条目（事务级）。 */
export interface OperationLogEntry {
  txId: string;
  planId: string;
  status: TransactionRecord["state"];
  startedAt: string;
  finishedAt?: string;
  operationCount: number;
  /**
   * 这次执行产生了多少个 Word 撤销步。
   *
   * 与 operationCount 不同：一个 `format_text` 操作带 12 个锚点就是 12 步。
   * 撤销按钮必须用这个数字，否则只会退掉最后一段。
   */
  undoSteps?: number;
  undoAvailable: boolean;
  /**
   * 这次执行的读回校验结论汇总。
   *
   * 为什么要有：计划卡片上的校验信息只在那一次执行后可见，
   * 关掉侧栏或切换会话就没了。而「当时到底改对了没有」是事后最想查的事——
   * 操作记录是唯一还在的地方。
   */
  verification?: VerificationResult;
  /** 「成功了但你需要知道」的逐条提示（与计划卡片同源）。 */
  warnings?: string[];
  /**
   * 执行前采集的快照 ID。
   *
   * 有它才显示"恢复到执行前"按钮——没有快照时显示那个按钮是骗人的。
   * Word 撤销栈在关掉 Word 后就会清空，而快照不会，这是最后一道兜底。
   */
  snapshotId?: string | null;
  /**
   * 这次执行发生在哪份文档上、当时的文档版本。
   *
   * 撤销走的是 **Word 的撤销栈**，而撤销栈是"当前文档"的。
   * 在文档 B 里点开文档 A 的历史记录、按 A 的步数回退 B 的撤销栈，
   * 退掉的就是用户自己在 B 里的编辑——而界面上写的是"已撤销 N 步"。
   */
  documentId?: string | null;
  documentVersion?: string | null;
  /**
   * 这份快照属于哪份文档。
   *
   * 历史会话里存的是**当时**那份文档的快照。没有这个字段，
   * "恢复到执行前"就只能盲信当前文档是同一份——而它经常不是。
   */
  snapshotDocumentId?: string | null;
  /**
   * 这次执行**改了一部分**就失败了。
   *
   * 为什么必须单独记：失败消息只在执行那一刻可见，而"文档里到底动过没有"
   * 是用户事后最需要知道的。把部分写入当成"什么都没发生"，
   * 用户会认为不需要检查文档——而实际上有几段已经被改了。
   */
  partialWrite?: boolean;
  /**
   * 有写入结果**未知**（写进去了但没有通过读回校验，或写入中途抛错）。
   *
   * 这类情况不能自动回滚（撤销会把不确定变成确定），只能提示用户核对。
   */
  writeUncertain?: boolean;
  /**
   * 这次执行实际改动了哪些段落（按工具聚合）。
   *
   * 只存锚点，不存正文——隐私约束不变，但"改了哪几段"足够用户事后核对。
   */
  changedTargets?: string[];
}

/**
 * 完整应用状态 = 四个领域分片的并集。
 * 分片各自只声明自己拥有的字段，彼此不重复；类型交叉检查会抓出漏字段或重复定义。
 */
export interface AppState extends DocumentSlice, SettingsSlice, ChatSlice, PlanSlice {}

export type AppAction =
  | { type: "host/set"; host: OfficeHostInfo }
  | { type: "session/set"; session: OfficeDocumentSession }
  | { type: "settings/set"; settings: Settings }
  | { type: "capabilities/set"; matrix: CapabilityMatrix }
  | { type: "snapshot/set"; snapshot: DocumentSnapshot; warnings: string[] }
  | { type: "chat/add"; entry: ChatEntry }
  | { type: "chat/append"; id: string; text: string }
  | { type: "chat/stream"; id: string; content: string }
  | { type: "chat/finish"; id: string; content?: string; sources?: DocumentSource[]; error?: { code: string; message: string } }
  | { type: "chat/reset" }
  | { type: "chat/remove"; id: string }
  | { type: "chat/load"; entries: ChatEntry[] }
  | { type: "conversation/set"; conversationId: string | null }
  | { type: "conversation/list"; list: AppState["conversationList"] }
  | { type: "plan/propose"; plan: EditPlan }
  | { type: "plan/approve"; planHash: string }
  | { type: "plan/clear" }
  | { type: "plan/execution"; patch: PlanExecution | null }
  | { type: "runtime/set"; sessionTracker?: DocumentSessionTracker | null; documentIndex?: NodeLookup | null }
  | { type: "trace/clear" }
  | { type: "trace/start"; entry: ToolTraceEntry }
  | {
      type: "trace/finish";
      id: string;
      result: ToolResult;
      durationMs: number;
      /** 显式状态覆盖：planned = 已收集进计划、等待批准（既非失败也非成功）。 */
      status?: ToolTraceEntry["status"];
      truncated?: ToolTraceEntry["truncated"];
      injection?: ToolTraceEntry["injection"];
    }
  | { type: "log/add"; entry: OperationLogEntry }
  | { type: "log/load"; entries: OperationLogEntry[] }
  | { type: "log/update"; txId: string; patch: Partial<OperationLogEntry> }
  | { type: "busy/set"; busy: boolean }
  | { type: "banner/set"; banner: AppState["banner"] };

export const INITIAL_STATE: AppState = {
  ...initialDocumentState,
  settings: DEFAULT_SETTINGS,
  ...initialChatState,
  ...initialPlanState,
};

/**
 * 纯 reducer：把动作依次交给各领域分片。
 *
 * 未命中任何分片的动作按引用原样返回（React 不会触发无意义重渲染）。
 * 关键规则：计划一旦被批准，approvedPlanHash 必须记录批准时的哈希；
 * 之后任何 plan/propose 都会清空它——这正是"计划变化后旧授权自动失效"的实现点。
 */
export function appReducer(state: AppState, action: AppAction): AppState {
  let next = reduceDocument(state, action);
  next = reduceSettings(next, action);
  next = reduceChat(next, action);
  next = reducePlan(next, action);
  return next;
}

interface StoreValue {
  state: AppState;
  dispatch: React.Dispatch<AppAction>;
}

const StoreContext = createContext<StoreValue | null>(null);

export interface AppStoreProviderProps {
  children: React.ReactNode;
  /** 测试可注入初始状态。 */
  initialState?: AppState;
}

export function AppStoreProvider({ children, initialState }: AppStoreProviderProps): React.ReactElement {
  const [state, dispatch] = useReducer(appReducer, initialState ?? INITIAL_STATE);
  const value = useMemo(() => ({ state, dispatch }), [state]);
  return React.createElement(StoreContext.Provider, { value }, children);
}

export function useAppStore(): StoreValue {
  const value = useContext(StoreContext);
  if (!value) throw new Error("useAppStore 必须在 AppStoreProvider 内使用");
  return value;
}

/** 只订阅需要的那一块状态；selector 返回引用稳定时不会额外重渲染。 */
export function useAppSelector<T>(selector: (state: AppState) => T): T {
  return selector(useAppStore().state);
}

/** 只取 dispatch，适合只需要派发动作、不读状态的组件与 controllers。 */
export function useAppDispatch(): React.Dispatch<AppAction> {
  return useAppStore().dispatch;
}

// —— 常用选择器（纯函数，组件可直接传给 useAppSelector，也可在测试里单测） ——
export const selectHost = (state: AppState): AppState["host"] => state.host;
export const selectSession = (state: AppState): AppState["session"] => state.session;
export const selectCapabilityMatrix = (state: AppState): AppState["capabilityMatrix"] => state.capabilityMatrix;
export const selectSnapshot = (state: AppState): AppState["snapshot"] => state.snapshot;
export const selectSnapshotWarnings = (state: AppState): AppState["snapshotWarnings"] => state.snapshotWarnings;
export const selectSessionTracker = (state: AppState): AppState["sessionTracker"] => state.sessionTracker;
export const selectDocumentIndex = (state: AppState): AppState["documentIndex"] => state.documentIndex;
export const selectSettings = (state: AppState): AppState["settings"] => state.settings;
export const selectChat = (state: AppState): AppState["chat"] => state.chat;
export const selectConversationId = (state: AppState): AppState["conversationId"] => state.conversationId;
export const selectConversationList = (state: AppState): AppState["conversationList"] => state.conversationList;
export const selectBusy = (state: AppState): AppState["busy"] => state.busy;
export const selectBanner = (state: AppState): AppState["banner"] => state.banner;
export const selectPendingPlan = (state: AppState): AppState["pendingPlan"] => state.pendingPlan;
export const selectApprovedPlanHash = (state: AppState): AppState["approvedPlanHash"] => state.approvedPlanHash;
export const selectPlanExecution = (state: AppState): AppState["planExecution"] => state.planExecution;
export const selectToolTrace = (state: AppState): AppState["toolTrace"] => state.toolTrace;
export const selectOperationLog = (state: AppState): AppState["operationLog"] => state.operationLog;
