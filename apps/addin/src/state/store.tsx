/**
 * 任务窗格的单一状态源。
 *
 * 为什么用 Context + reducer 而不是引入状态库：任务窗格的生命周期只有"打开 → 关闭"，
 * 没有跨页面共享、没有时间旅行需求；而 reducer 是纯函数，可以直接单测
 * "批准计划后状态如何变化"这类关键路径。
 */

import React, { createContext, useContext, useMemo, useReducer } from "react";
import type {
  CapabilityMatrix,
  ChatMessage,
  DocumentSnapshot,
  EditPlan,
  OfficeDocumentSession,
  ToolResult,
  TransactionRecord,
  VerificationResult,
} from "@word-agent/protocol";
import type { OfficeHostInfo } from "../office/host.js";
import type { RunMode, Settings } from "./settings.js";
import { DEFAULT_SETTINGS } from "./settings.js";
import type { DocumentSessionTracker } from "../office/session.js";
import type { NodeLookup } from "@word-agent/tools";
import type { DocumentSource } from "../agent/documentChat.js";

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

export interface AppState {
  host: OfficeHostInfo | null;
  session: OfficeDocumentSession | null;
  settings: Settings;
  runMode: RunMode;
  capabilityMatrix: CapabilityMatrix | null;
  snapshot: DocumentSnapshot | null;
  snapshotWarnings: string[];
  chat: ChatEntry[];
  pendingPlan: EditPlan | null;
  approvedPlanHash: string | null;
  /**
   * 文档会话跟踪器（非可序列化）。
   *
   * 放进 store 而不是组件 ref，是因为计划执行发生在 EditPlanCard 里，
   * 而它需要与 ChatPanel 共享同一个 tracker——两份 tracker 会产生两个版本号，
   * "自身修改"就会被误判成外部改动。
   */
  sessionTracker: DocumentSessionTracker | null;
  /** 文档索引，用于把 anchorId 解析成真实段落。 */
  documentIndex: NodeLookup | null;
  /** 计划执行进度：null 表示未在执行。 */
  planExecution: {
    status: "idle" | "running" | "done" | "failed";
    message?: string;
    /** 成功的操作数。 */
    appliedCount?: number;
    /**
     * 实际产生的 Word 撤销步数。
     *
     * 与 appliedCount 不同：一个 format_text 带 12 个锚点是 1 个操作、12 次写入。
     * 撤销必须按这个数字退，否则只退掉最后一段。
     */
    undoSteps?: number;
    /**
     * 「成功了但你需要知道」的逐条提示。
     *
     * 上标与下标互斥被忽略、读回文本不符、样式名不一致……
     * 这些不是失败，但用户必须知道——否则他看到"全部成功"就不会去检查。
     */
    warnings?: string[];
    /** 读回校验失败的项。passed=false 意味着「改了但没改对」。 */
    verificationFailures?: string[];
  } | null;
  toolTrace: ToolTraceEntry[];
  operationLog: OperationLogEntry[];
  /**
   * 当前会话的持久化标识。
   *
   * 为什么单独一个字段而不是复用 session.officeDocumentId：
   * 同一份文档可以有多次对话（"先看结构"、"再改格式"），
   * 用文档 ID 当会话 ID 会让它们互相覆盖。
   */
  conversationId: string | null;
  /** 会话列表（来自 IndexedDB），用于侧栏的历史入口。 */
  conversationList: Array<{ id: string; title: string; updatedAt: string; messageCount: number }>;
  /** 当前任务是否正在执行（用于禁用输入框）。 */
  busy: boolean;
  /** 全局横幅错误（例如 Gateway 不可用）。 */
  banner: { kind: "error" | "warning" | "info"; message: string } | null;
}

export type AppAction =
  | { type: "host/set"; host: OfficeHostInfo }
  | { type: "session/set"; session: OfficeDocumentSession }
  /**
   * 更新设置。
   *
   * `syncRunMode` 只在**启动读回**时为 true：那时需要把"默认模式"变成"当前模式"。
   * 运行中改设置不传它——否则用户在设置里调一下别的字段，
   * 当前临时选择的模式会被悄悄重置。
   */
  | { type: "settings/set"; settings: Settings; syncRunMode?: boolean }
  | { type: "runMode/set"; runMode: RunMode }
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
  | { type: "plan/execution"; patch: NonNullable<AppState["planExecution"]> | null }
  | { type: "runtime/set"; sessionTracker?: DocumentSessionTracker | null; documentIndex?: NodeLookup | null }
  | { type: "trace/clear" }
  | { type: "trace/start"; entry: ToolTraceEntry }
  | {
      type: "trace/finish";
      id: string;
      result: ToolResult;
      durationMs: number;
      /**
       * 显式状态覆盖。
       *
       * "已收集进计划、等待批准"不是失败也不是成功——result 为空时
       * 默认按 error 处理会把每个待批准的操作显示成红色"无结果"。
       */
      status?: ToolTraceEntry["status"];
      truncated?: ToolTraceEntry["truncated"];
      injection?: ToolTraceEntry["injection"];
    }
  | { type: "log/add"; entry: OperationLogEntry }
  /** 从存储读回一份会话的操作记录（覆盖当前列表）。 */
  | { type: "log/load"; entries: OperationLogEntry[] }
  | { type: "log/update"; txId: string; patch: Partial<OperationLogEntry> }
  | { type: "busy/set"; busy: boolean }
  | { type: "banner/set"; banner: AppState["banner"] };

export const INITIAL_STATE: AppState = {
  host: null,
  session: null,
  settings: DEFAULT_SETTINGS,
  runMode: DEFAULT_SETTINGS.runModeDefault,
  capabilityMatrix: null,
  snapshot: null,
  snapshotWarnings: [],
  chat: [],
  conversationId: null,
  conversationList: [],
  pendingPlan: null,
  approvedPlanHash: null,
  planExecution: null,
  sessionTracker: null,
  documentIndex: null,
  toolTrace: [],
  operationLog: [],
  busy: false,
  banner: null,
};

/**
 * 纯 reducer。所有状态迁移都在这里，UI 只负责 dispatch。
 *
 * 关键规则：计划一旦被批准，approvedPlanHash 必须记录批准时的哈希；
 * 之后任何 plan/propose 都会清空它——这正是"计划变化后旧授权自动失效"的实现点。
 */
export function appReducer(state: AppState, action: AppAction): AppState {
  switch (action.type) {
    case "host/set":
      return { ...state, host: action.host };
    case "session/set":
      return { ...state, session: action.session };
    case "log/load":
      return { ...state, operationLog: action.entries };
    case "settings/set":
      /*
       * runMode 必须跟着走。
       *
       * 设置里有 runModeDefault（用户选的"下次打开用什么模式"），
       * 而 runMode 是当前生效的模式。两者分开是对的——用户可以临时切模式
       * 而不改默认值。但**启动读回设置时必须同步**，否则：
       * 用户把默认模式设成"编辑"，重启后仍然停在"问答"，每次都要手动切。
       *
       * 只在启动时同步：这里用 action 里的标记区分，
       * 避免运行中改设置把用户当前的临时选择冲掉。
       */
      return {
        ...state,
        settings: action.settings,
        ...(action.syncRunMode ? { runMode: action.settings.runModeDefault } : {}),
      };
    case "runMode/set":
      return { ...state, runMode: action.runMode };
    case "capabilities/set":
      return { ...state, capabilityMatrix: action.matrix };
    case "snapshot/set":
      return { ...state, snapshot: action.snapshot, snapshotWarnings: action.warnings };
    case "chat/add":
      return { ...state, chat: [...state.chat, action.entry] };
    case "chat/append":
      return {
        ...state,
        chat: state.chat.map((entry) =>
          entry.id === action.id ? { ...entry, content: entry.content + action.text } : entry,
        ),
      };
    case "chat/finish":
      return {
        ...state,
        chat: state.chat.map((entry) =>
          entry.id === action.id
            ? {
                ...entry,
                streaming: false,
                content: action.content ?? entry.content,
                sources: action.sources ?? entry.sources,
                error: action.error ?? entry.error,
              }
            : entry,
        ),
      };
    case "chat/stream":
      return { ...state, chat: state.chat.map((entry) => entry.id === action.id ? { ...entry, content: action.content } : entry) };
    case "chat/reset":
      return { ...state, chat: [] };
    case "chat/remove":
      return { ...state, chat: state.chat.filter((entry) => entry.id !== action.id) };
    case "chat/load":
      /*
       * 载入历史会话。
       *
       * 同时清空 pendingPlan 与 toolTrace：那些属于"上一次运行的现场"，
       * 载入一份几天前的对话却还挂着当时的待批准计划，用户会以为可以直接批准——
       * 而那份计划基于的文档版本早就变了。
       */
      return { ...state, chat: action.entries, pendingPlan: null, approvedPlanHash: null, planExecution: null, toolTrace: [] };
    case "conversation/set":
      return { ...state, conversationId: action.conversationId };
    case "conversation/list":
      return { ...state, conversationList: action.list };
    case "plan/propose":
      /*
       * 新计划 = 旧授权失效，**且旧执行结果必须清掉**。
       * 不清的话，上一份计划"已执行 3 处"的绿色结果条会挂在新计划卡片上——
       * 用户会以为新计划已经执行过了。
       */
      return { ...state, pendingPlan: action.plan, approvedPlanHash: null, planExecution: null };
    case "plan/approve":
      return { ...state, approvedPlanHash: action.planHash };
    case "plan/clear":
      return { ...state, pendingPlan: null, approvedPlanHash: null, planExecution: null };
    case "plan/execution":
      return { ...state, planExecution: action.patch };
    case "runtime/set":
      return {
        ...state,
        sessionTracker: action.sessionTracker !== undefined ? action.sessionTracker : state.sessionTracker,
        documentIndex: action.documentIndex !== undefined ? action.documentIndex : state.documentIndex,
      };
    case "trace/clear":
      // 每轮对话开始时清空：工具痕迹属于"这一次任务"，跨轮累积会让列表无限增长，
      // 而且用户会看到上一轮的调用混在这一次里，无法判断"刚才到底做了什么"。
      return { ...state, toolTrace: [] };
    case "trace/start":
      return { ...state, toolTrace: [...state.toolTrace, action.entry] };
    case "trace/finish":
      return {
        ...state,
        toolTrace: state.toolTrace.map((entry) =>
          entry.id === action.id
            ? {
                ...entry,
                status: action.status ?? (action.result.ok ? "ok" : "error"),
                result: action.result,
                durationMs: action.durationMs,
                ...(action.truncated ? { truncated: action.truncated } : {}),
                ...(action.injection ? { injection: action.injection } : {}),
              }
            : entry,
        ),
      };
    case "log/add":
      return { ...state, operationLog: [action.entry, ...state.operationLog] };
    case "log/update":
      return {
        ...state,
        operationLog: state.operationLog.map((entry) =>
          entry.txId === action.txId ? { ...entry, ...action.patch } : entry,
        ),
      };
    case "busy/set":
      return { ...state, busy: action.busy };
    case "banner/set":
      return { ...state, banner: action.banner };
    default:
      return state;
  }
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

/** 把 protocol 的 ChatMessage 转成 store 的 ChatEntry（反向用于请求体）。 */
export function toProtocolMessages(chat: ChatEntry[]): ChatMessage[] {
  return chat
    .filter((entry) => entry.error === undefined && entry.content.trim().length > 0)
    .map((entry) => ({ role: entry.role, content: entry.content }));
}
