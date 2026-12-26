/**
 * 聊天面板控制器（M3）。
 *
 * 这里承接从 ChatPanel.tsx 抽出的全部编排：
 * 发送/流式回复、网关健康检查、读取文档、选区捕获与释放、外发确认、
 * Agent 依赖装配、润色（rewrite）、工具循环与证据来源、IndexedDB 会话持久化，
 * 以及“跳到原文”（revealParagraph）和原文过期校验。
 *
 * 组件只负责渲染与本地交互（草稿输入、建议按钮、滚动、复制）；
 * 它通过 useAppSelector 读取 chat/toolTrace，通过本 hook 拿动作与瞬态 UI 状态。
 * 所有外部适配器都在模块顶层 import，测试可以 vi.mock 这些适配器来驱动真实控制器。
 */
import { useEffect, useRef, useState, type Dispatch, type SetStateAction } from "react";
import { DocumentIndex } from "@word-agent/intel";
import type { ChatMessage, DocumentSnapshot, EditPlan } from "@word-agent/protocol";
import {
  bodyNodes,
  documentSources,
  identifyChatTask,
  runToolLoop,
  type ToolCallRecord,
} from "@word-agent/engine";
import { buildInitialMessages, createAgentDeps } from "../agent/agentClient.js";
import {
  bindChatPlan, prepareChatPlan,
  type DocumentSource, type DocumentTurn,
} from "../agent/documentChat.js";
import { BUILTIN_SKILLS, buildSkillContext, selectSkills } from "../agent/skills.js";
import { checkGatewayConnection, type GatewayConnection } from "../gateway/connection.js";
import { t } from "../i18n/index.js";
import { readDocumentFacts } from "../office/host.js";
import { revealParagraph } from "../office/navigation.js";
import {
  captureSelection, identifySelection, paragraphBreak, releaseSelection,
  type CapturedSelection, type SelectionTarget,
} from "../office/selectionTarget.js";
import { isConsentValidFor, loadBridgeToken, loadBridgeUrl, loadGatewayToken, loadPdfToken, loadPdfUrl } from "../state/settings.js";
import { appendMessage, createSession } from "../state/sessionStore.js";
import {
  selectApprovedPlanHash, selectBusy, selectCapabilityMatrix, selectChat, selectConversationId,
  selectHost, selectPendingPlan, selectPlanExecution, selectSession, selectSettings,
  useAppDispatch, useAppSelector, type ChatEntry,
} from "../state/store.js";

export type { DocumentSource, DocumentTurn };

/** 助手消息里的原文引用标记，例如 [[p_12]]。 */
export const SOURCE_MARKER = /\[\[(p_\d+)\]\]/g;
const MAX_TURN_MS = 120_000;
const MAX_MODEL_ROUNDS = 8;

export type ChatPhase = "checking" | "reading" | "model";
type ReplyError = NonNullable<ChatEntry["error"]>;

const PHASE_LABEL_KEYS: Record<ChatPhase, "chat.phase.checking" | "chat.phase.reading" | "chat.phase.model"> = {
  checking: "chat.phase.checking",
  reading: "chat.phase.reading",
  model: "chat.phase.model",
};

class ReplyFailure extends Error {
  constructor(readonly code: string, message: string) {
    super(message);
  }
}

/**
 * 等待一个 Promise，但允许被本轮 AbortSignal 立即打断。
 *
 * 为什么不能只把 signal 传给下游：下游可能卡在 Word COM 或网络读取上，
 * 用户点“停止”后界面必须马上回来，而不是等下一次 sync 结束。
 */
export function waitForTurn<T>(pending: Promise<T>, signal: AbortSignal): Promise<T> {
  return new Promise((resolve, reject) => {
    const abort = () => reject(signal.reason);
    signal.addEventListener("abort", abort, { once: true });
    if (signal.aborted) abort();
    void pending.then(resolve, reject).finally(() => signal.removeEventListener("abort", abort));
  });
}

/** 从工具结果里收集可核对的段落锚点（不同工具字段名不同）。 */
export function paragraphAnchors(record: ToolCallRecord): string[] {
  if (!record.result?.ok || !record.result.data || typeof record.result.data !== "object") return [];
  const data = record.result.data as Record<string, unknown>;
  const list = record.name === "read_paragraphs" ? data.paragraphs :
    record.name === "get_outline" ? data.headings :
    record.name === "search_text" ? data.hits :
    record.name === "read_node" ? [data.node] : [];
  if (!Array.isArray(list)) return [];
  return list.flatMap((item) => {
    const id: unknown = item?.anchorId;
    return typeof id === "string" && /^p_\d+$/.test(id) ? [id] : [];
  });
}

/** 转义模型/文档文本里的 Markdown 元字符，避免标题里的 [1] 被渲染成链接。 */
export function markdownText(text: string): string {
  return text.trim().replace(/[\\[\]*_~<>]/g, "\\$&");
}

/**
 * 把文档快照压成一段模型上下文摘要。
 *
 * 注意：这里的“段落数：”与章节标题是发给模型的上下文，不是界面文案，
 * 所以不走 i18n（迁移前在 ChatPanel 的 i18n 守卫里也是显式例外）。
 */
export function contextSummary(snapshot: { meta: { version: string }; nodes: Array<{ anchorId?: string; type: string; text: string; outlineLevel: number | null }> } | null): string {
  if (!snapshot) return "";
  const paragraphs = snapshot.nodes.filter((node) => node.type === "paragraph" || node.type === "heading");
  const headings = paragraphs.filter((node) => node.type === "heading").slice(0, 30);
  return [
    "段落数：" + paragraphs.length + "，文档版本：" + snapshot.meta.version,
    ...headings.map((node) => (node.anchorId ? node.anchorId + " " : "") + node.text.trim().slice(0, 60)),
  ].join("\n");
}

export function createIndexFromSnapshot(snapshot: DocumentSnapshot): DocumentIndex {
  return new DocumentIndex(snapshot);
}

/** 计划预览：与 pendingPlan 绑定的是同一份文档读取结果与选区。 */
export interface PlanPreview {
  planId: string;
  document: DocumentTurn;
  selection: SelectionTarget | null;
}

export interface ChatControllerOptions {
  active: boolean;
  readDocument: (signal?: AbortSignal) => Promise<DocumentTurn>;
}

export interface ChatController {
  draft: string;
  setDraft: Dispatch<SetStateAction<string>>;
  phase: ChatPhase | null;
  connection: GatewayConnection | null;
  turnError: string;
  preview: PlanPreview | null;
  /** 仅当待批准计划与当前预览是同一份时才返回，避免旧计划挂在新预览上。 */
  plan: EditPlan | null;
  busy: boolean;
  status: string;
  canSubmit: boolean;
  send: (raw: string, retryOf?: string) => Promise<void>;
  retry: (id: string) => void;
  reveal: (source: DocumentSource) => Promise<void>;
  stop: () => void;
  recheckConnection: () => void;
}

/**
 * 聊天编排 hook：所有跨模块副作用都在这里发生，组件只消费返回的状态与动作。
 *
 * 状态读取全部走 selector；send 在调用时使用当次渲染闭包里的状态快照，
 * 与原实现一致：一轮进行中 store 的后续变化不会影响本轮已经读取的 history/settings。
 */
export function useChatController({ active, readDocument }: ChatControllerOptions): ChatController {
  const dispatch = useAppDispatch();
  const chat = useAppSelector(selectChat);
  const conversationIdState = useAppSelector(selectConversationId);
  const host = useAppSelector(selectHost);
  const session = useAppSelector(selectSession);
  const capabilityMatrix = useAppSelector(selectCapabilityMatrix);
  const settings = useAppSelector(selectSettings);
  const pendingPlan = useAppSelector(selectPendingPlan);
  const approvedPlanHash = useAppSelector(selectApprovedPlanHash);
  const planExecution = useAppSelector(selectPlanExecution);
  const stateBusy = useAppSelector(selectBusy);

  const [draft, setDraft] = useState("");
  const [phase, setPhase] = useState<ChatPhase | null>(null);
  const [connection, setConnection] = useState<GatewayConnection | null>(null);
  const [turnError, setTurnError] = useState("");
  const [connectionRevision, setConnectionRevision] = useState(0);
  const [preview, setPreview] = useState<PlanPreview | null>(null);
  const controllerRef = useRef<AbortController | null>(null);
  const retainedSelection = useRef<CapturedSelection | null>(null);

  const token = loadGatewayToken();
  const { gatewayUrl, providerId, model } = settings;
  const busy = stateBusy || planExecution?.status === "running";

  // 只要面板处于激活状态，就重新检查网关连接；地址/模型/token 变化或用户点“重试”都会触发。
  useEffect(() => {
    if (!active) return;
    const controller = new AbortController();
    void checkGatewayConnection({ gatewayUrl, providerId, model, token }, controller.signal).then((result) => {
      if (!controller.signal.aborted) setConnection(result);
    });
    return () => controller.abort();
  }, [active, connectionRevision, gatewayUrl, model, providerId, token]);

  /*
   * 计划离开待批准状态后释放选区跟踪，并清掉过期的预览。
   *
   * 选区是 Word 里真实跟踪的 range；不释放会一直占着跟踪状态。
   * 批准后到执行完成前（running）不能释放：执行层还要按选区校验替换目标。
   */
  useEffect(() => {
    const plan = pendingPlan;
    if (plan && plan.planId === preview?.planId && (!approvedPlanHash || planExecution?.status === "running")) return;
    const selection = retainedSelection.current;
    retainedSelection.current = null;
    if (selection) void releaseSelection(selection);
    if (!plan && preview) setPreview(null);
  }, [preview, pendingPlan, approvedPlanHash, planExecution?.status]);

  // 卸载时中止进行中的回合，并释放仍被保留的选区。
  useEffect(() => () => {
    controllerRef.current?.abort(new ReplyFailure("Cancelled", t("chat.stopped")));
    if (retainedSelection.current) void releaseSelection(retainedSelection.current);
  }, []);

  const send = async (raw: string, retryOf?: string) => {
    const text = raw.trim();
    if (!text || controllerRef.current || busy) return;
    const controller = new AbortController();
    const { signal } = controller;
    controllerRef.current = controller;
    const deadline = setTimeout(() => controller.abort(new ReplyFailure("RequestTimeout", t("chat.timeout"))), MAX_TURN_MS);
    dispatch({ type: "busy/set", busy: true });
    setTurnError("");

    let captured: CapturedSelection | null = null;
    let assistant: ChatEntry | null = null;
    let historyWrite: Promise<void> | null = null;
    let conversationId = conversationIdState;
    let responseText = "";
    let sources: DocumentSource[] = [];
    const task = identifyChatTask(text);
    const local = task.kind === "outline" || task.kind === "lookup" || task.kind === "citations" || task.kind === "headings";
    try {
      /*
       * 润色/对话/提问需要先抓住用户选区，再开始读文档或请求模型。
       *
       * 捕获必须发生在任何 await 之前（先 captureSelection 再等读取），
       * 否则用户在这期间点一下文档，选区就变了，替换的会是他没选过的位置。
       */
      if (task.kind === "rewrite" || task.kind === "conversation" || task.kind === "question") {
        setPhase("reading");
        if (host?.isWord) {
          captured = await waitForTurn(captureSelection().then((selection) => {
            if (signal.aborted && selection) {
              void releaseSelection(selection);
              return null;
            }
            return selection;
          }).catch(() => null), signal);
        }
        if (task.kind === "rewrite" && !captured) throw new ReplyFailure("TargetNotFound", t("chat.rewrite.selectText"));
      }

      // 本地任务（提纲/查找/引用/标题）不需要模型，也不该因为网关离线而失败。
      let modelConnection: GatewayConnection | null = null;
      if (!local) {
        setPhase("checking");
        modelConnection = await waitForTurn(checkGatewayConnection({ gatewayUrl, providerId, model, token }, signal), signal);
        setConnection(modelConnection);
        if (modelConnection.status !== "ready") return;
      }

      setPhase("reading");
      const document = await waitForTurn(readDocument(signal), signal);
      let selection: SelectionTarget | null = null;
      if (captured) {
        selection = await waitForTurn(identifySelection(captured, document.snapshot).catch(() => null), signal);
      }
      if (task.kind === "rewrite" && !selection) throw new ReplyFailure("TargetNotFound", t("chat.rewrite.selectionChanged"));
      if (document.session.readOnly && (task.kind === "rewrite" || task.kind === "citations" || task.kind === "headings")) {
        throw new ReplyFailure("DocumentReadOnly", t("chat.documentReadOnly"));
      }

      const turnId = crypto.randomUUID();
      const now = new Date().toISOString();
      const user: ChatEntry = { id: "u_" + turnId, role: "user", content: text, createdAt: now };
      assistant = { id: "a_" + turnId, role: "assistant", content: "", streaming: true, createdAt: now, turnId };
      dispatch({ type: "plan/clear" });
      dispatch({ type: "trace/clear" });
      dispatch({ type: "banner/set", banner: null });
      if (!retryOf) dispatch({ type: "chat/add", entry: user });
      else dispatch({ type: "chat/remove", id: retryOf });
      dispatch({ type: "chat/add", entry: assistant });
      setDraft((current) => current.trim() === text ? "" : current);

      // 会话历史异步落库；失败不阻断回复（IndexedDB 在隐私模式下可能不可用）。
      const newConversation = conversationId === null;
      conversationId ??= "c_" + turnId;
      const sessionId = conversationId;
      if (newConversation) dispatch({ type: "conversation/set", conversationId });
      historyWrite = (async () => {
        if (newConversation) await createSession({ id: sessionId, documentId: document.session.officeDocumentId, now });
        if (!retryOf || newConversation) await appendMessage({ sessionId, entry: user, seq: Date.now() });
      })().catch(() => undefined);

      const paragraphNodes = bodyNodes(document);
      const publish = (plan: EditPlan, count?: number) => {
        signal.throwIfAborted();
        const boundSelection = plan.operations.some((op) => op.tool === "replace_selection") ? selection : null;
        if (retainedSelection.current) void releaseSelection(retainedSelection.current);
        retainedSelection.current = boundSelection;
        setPreview({ planId: plan.planId, document, selection: boundSelection });
        dispatch({ type: "plan/propose", plan });
        responseText = t("chat.planWaiting") + (count === undefined ? "" : "\n\n" + t("chat.planTargets", { n: count }));
      };

      if (task.kind === "outline") {
        const headings = paragraphNodes.filter((node) => node.outlineLevel !== null && node.type === "heading");
        const visible = headings.slice(0, 30);
        sources = documentSources(document, visible.map((node) => node.anchorId));
        responseText = headings.length
          ? t("chat.outline") + "\n\n" + visible.map((node) => "- " + markdownText(node.text) + " [[" + node.anchorId + "]]").join("\n")
          : t("chat.outlineEmpty");
        if (headings.length > visible.length) responseText += "\n\n" + t("chat.outlineMore", { n: headings.length, shown: visible.length });
      } else if (task.kind === "lookup") {
        const hits = paragraphNodes.filter((node) => node.text.toLowerCase().includes(task.query.toLowerCase()));
        sources = documentSources(document, hits.slice(0, 20).map((node) => node.anchorId));
        responseText = t("chat.lookupCount", { n: hits.length, query: markdownText(task.query) });
        if (hits.length > 20) responseText += "\n\n" + t("chat.lookupMore", { shown: 20 });
        if (!document.coverage.live) responseText += "\n\n" + hits.slice(0, 6).map((node) => "- " + markdownText(node.text.slice(0, 160))).join("\n");
      } else if (task.kind === "citations" || task.kind === "headings") {
        const result = await prepareChatPlan(document, text, task.kind, null);
        if (result.plan) publish(result.plan, result.count);
        else responseText = t(task.kind === "citations" ? "chat.noCitations" : "chat.noHeadings");
      } else if (modelConnection?.status === "ready") {
        setPhase("model");
        const mode = task.kind === "question" || document.session.readOnly ? "ask" : "edit";
        /*
         * 远程模型必须先确认"发到哪个地址"。
         *
         * 之前这里是代码自动填的 vendorConsent: true——用户从未确认过任何目的地，
         * 而网关看到的是一份"已授权"的请求。现在只有用户为**当前地址**确认过才放行；
         * 服务地址一变，旧的同意自动失效（isConsentValidFor 比较的是归一化后的地址）。
         */
        if (!modelConnection.provider.isLocal && !isConsentValidFor(settings, modelConnection.provider.baseUrl)) {
          throw new ReplyFailure(
            "VendorConsentRequired",
            t("chat.consentNeeded", { target: modelConnection.provider.baseUrl }),
          );
        }

        const deps = createAgentDeps({
          gatewayUrl, gatewayToken: token, providerId, model,
          temperature: settings.temperature, maxTokens: settings.maxTokens,
          isLocalProvider: modelConnection.provider.isLocal,
          ...(!modelConnection.provider.isLocal ? { vendorConsentTarget: modelConnection.provider.baseUrl } : {}),
          mode, signal, maxRounds: MAX_MODEL_ROUNDS,
          sessionTracker: document.tracker, host: host!, capabilities: capabilityMatrix,
          index: document.index, selection,
          bridge: { baseUrl: loadBridgeUrl(), token: loadBridgeToken() },
          pdfAnalyzer: { baseUrl: loadPdfUrl(), token: loadPdfToken() },
        });

        if (task.kind === "rewrite" && selection) {
          // 润色走单轮纯文本流，不允许工具调用；结果必须是一段可直接替换的正文。
          const messages: ChatMessage[] = [
            { role: "system", content: t("chat.rewrite.system") },
            { role: "user", content: JSON.stringify({ request: text, selection: selection.text }) },
          ];
          const turns = deps.streamRound({ messages, tools: [] })[Symbol.asyncIterator]();
          let rewritten = "";
          try {
            for (;;) {
              const next = await waitForTurn(turns.next(), signal);
              if (next.done) break;
              const event = next.value;
              if (event.type === "error") throw new ReplyFailure(event.code ?? "ModelError", event.message);
              if (event.type === "round") rewritten = event.result.text.trim();
            }
          } finally {
            void turns.return?.(undefined).catch(() => undefined);
          }
          if (!rewritten || paragraphBreak.test(rewritten)) throw new ReplyFailure("InvalidResponse", t("chat.rewrite.invalid"));
          if (rewritten === selection.text) responseText = t("chat.rewrite.noChange");
          else {
            const result = await prepareChatPlan(document, text, "rewrite", selection, rewritten);
            if (result.plan) publish(result.plan);
          }
        } else {
          /*
           * 历史对话只带最近 16 条且每条截到 3000 字：
           * 既控制上下文预算，也避免旧错误消息污染新一轮。
           */
          const beforeRetry = retryOf ? chat.findIndex((entry) => entry.id === retryOf) : chat.length;
          const prior = chat.slice(0, Math.max(0, beforeRetry));
          if (retryOf && prior.at(-1)?.role === "user") prior.pop();
          const messages = buildInitialMessages({
            mode,
            history: prior.filter((entry) => !entry.error && entry.content.trim()).slice(-16)
              .map((entry) => ({ role: entry.role, content: entry.content.slice(0, 3000) })),
            userText: text,
            documentContext: contextSummary(document.snapshot) + "\n" + t("chat.coverage", { read: paragraphNodes.length, total: document.coverage.total }),
            skillContext: buildSkillContext(selectSkills(BUILTIN_SKILLS, text)),
          });
          /*
           * 证据集合只收本轮工具真正返回过的段落锚点。
           * 模型在正文里写了 [[p_12]] 但本轮没读过 p_12，就不能把它当"原文出处"展示。
           */
          const evidence = new Set<string>();
          let planProposed = false;
          let clearModelText = false;
          const events = runToolLoop({ messages, mode }, deps);
          try {
            for (;;) {
              const next = await waitForTurn(events.next(), signal);
              if (next.done) break;
              const event = next.value;
              if (event.type === "text") {
                if (clearModelText) responseText = "";
                clearModelText = false;
                responseText += event.text;
                dispatch({ type: "chat/stream", id: assistant.id, content: responseText });
              } else if (event.type === "tool-start") {
                setPhase("reading");
                clearModelText = true;
                dispatch({ type: "trace/start", entry: {
                  id: event.record.callId, tool: event.record.name, status: "running", argumentsSummary: event.record.argumentsSummary,
                  startedAt: new Date().toISOString(), bubbleId: assistant.id,
                } });
              } else if (event.type === "tool-end") {
                setPhase("model");
                const { record } = event;
                const planned = record.status === "planned";
                for (const anchor of paragraphAnchors(record)) evidence.add(anchor);
                if (record.name === "get_selection" && record.result?.ok && selection) evidence.add(selection.anchorId);
                dispatch({ type: "trace/finish", id: record.callId,
                  result: record.result ?? { ok: planned, data: { planned } }, durationMs: record.durationMs ?? 0,
                  ...(planned ? { status: "planned" as const } : {}),
                  ...(record.truncated ? { truncated: record.truncated } : {}),
                  ...(record.injection ? { injection: record.injection } : {}),
                });
              } else if (event.type === "plan") {
                publish(bindChatPlan(event.plan, document, selection));
                planProposed = true;
              } else if (event.type === "done") {
                if (event.finishReason === "error") {
                  throw new ReplyFailure(event.error?.code ?? "ModelError", event.error?.message ?? t("chat.incomplete"));
                }
                if (event.finishReason === "budget") throw new ReplyFailure("RoundLimit", t("chat.budgetReached"));
                if (event.finishReason === "cancelled") throw new ReplyFailure("Cancelled", t("chat.stopped"));
              }
            }
          } finally {
            void events.return(undefined).catch(() => undefined);
          }
          if (!planProposed) {
            const cited = [...responseText.matchAll(SOURCE_MARKER)].map((match) => match[1]!).filter((id) => evidence.has(id));
            sources = documentSources(document, cited.length ? cited : [...evidence].slice(0, 5));
            if (task.kind === "question" && evidence.size === 0) responseText = t("chat.noEvidence");
            else if (clearModelText || !responseText.trim()) responseText = t("chat.noReply");
          }
        }
      }

      // 本地提纲/查找/提问没读完整篇时，把覆盖率如实告诉用户，避免"找到 0 处"被当成全文结论。
      if ((task.kind === "outline" || task.kind === "lookup" || task.kind === "question") && paragraphNodes.length < document.coverage.total) {
        responseText += "\n\n" + t("chat.coverage", { read: paragraphNodes.length, total: document.coverage.total });
      }
      signal.throwIfAborted();
      dispatch({ type: "chat/finish", id: assistant.id, content: responseText, sources });
    } catch (error) {
      const failure = signal.aborted ? signal.reason : error;
      const issue: ReplyError = {
        code: failure instanceof ReplyFailure ? failure.code : "ClientError",
        message: failure instanceof Error ? failure.message : t("chat.incomplete"),
      };
      setDraft((current) => current || raw);
      if (assistant) {
        assistant.error = issue;
        dispatch({ type: "chat/finish", id: assistant.id, content: responseText, error: issue });
      } else {
        setTurnError(issue.message);
      }
    } finally {
      clearTimeout(deadline);
      // 异常/取消时选区没有被计划接管，必须立刻释放，避免 Word 里残留跟踪。
      if (captured && retainedSelection.current?.id !== captured.id) void releaseSelection(captured);
      if (assistant && historyWrite && conversationId) {
        const entry = { ...assistant, content: responseText.replace(SOURCE_MARKER, "") };
        const sessionId = conversationId;
        void historyWrite.then(() => appendMessage({ sessionId, entry, seq: Date.now() + 1 })).catch(() => undefined);
      }
      controllerRef.current = null;
      setPhase(null);
      dispatch({ type: "busy/set", busy: false });
    }
  };

  const reveal = async (source: DocumentSource) => {
    try {
      // 两个身份都要核对：文档换了、或同名文档已被外部改动，都不能按旧锚点跳。
      if (session?.officeDocumentId !== source.documentId || readDocumentFacts().fullName !== source.fullName) {
        throw new Error(t("chat.sourceStale"));
      }
      await revealParagraph(Number(source.anchorId.slice(2)), source.textHash);
    } catch {
      setTurnError(t("chat.sourceStale"));
    }
  };

  const retry = (id: string) => {
    const index = chat.findIndex((entry) => entry.id === id);
    const question = chat.slice(0, index).reverse().find((entry) => entry.role === "user");
    if (question && !busy) {
      setDraft((current) => current || question.content);
      void send(question.content, id);
    }
  };

  const stop = () => {
    controllerRef.current?.abort(new ReplyFailure("Cancelled", t("chat.stopped")));
  };

  const recheckConnection = () => {
    setConnection(null);
    setConnectionRevision((value) => value + 1);
  };

  const plan = pendingPlan?.planId === preview?.planId ? pendingPlan : null;
  const status = phase ? t(PHASE_LABEL_KEYS[phase]) :
    plan && planExecution?.status === "running" ? t("chat.phase.writing") :
    plan && approvedPlanHash && planExecution?.status === "done" ? t("chat.phase.verified") :
    plan && planExecution?.status === "failed" ? t("chat.phase.failed") :
    plan ? t("chat.phase.preview") : t("chat.phase.guidance");
  const canSubmit = !busy && draft.trim().length > 0;

  return {
    draft, setDraft, phase, connection, turnError, preview, plan, busy, status, canSubmit,
    send, retry, reveal, stop, recheckConnection,
  };
}
