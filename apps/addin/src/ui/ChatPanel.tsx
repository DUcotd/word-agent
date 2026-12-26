import React, { useEffect, useRef, useState } from "react";
import { Button, Spinner, Tooltip, makeStyles, tokens } from "@fluentui/react-components";
import {
  ArrowUp20Filled, DocumentBulletList20Regular, DocumentSparkle20Regular, Edit20Regular,
  Stop16Filled, TextSuperscript20Regular,
} from "@fluentui/react-icons";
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
import { useAppStore, type ChatEntry } from "../state/store.js";
import { EditPlanCard } from "./EditPlanCard.js";
import { errorHintKeyOf } from "./errorHints.js";
import { htmlToPlainText, renderMarkdown } from "./markdown.js";
import { ReadinessCheck } from "./ReadinessCheck.js";
import { ToolTrace } from "./ToolTrace.js";

const useStyles = makeStyles({
  user: {
    alignSelf: "flex-end", maxWidth: "90%", background: "var(--wa-accent-tint)", color: "var(--wa-text)",
    borderRadius: "14px 14px 4px 14px", padding: "10px 13px", fontSize: "13px", lineHeight: 1.55,
    whiteSpace: "pre-wrap", overflowWrap: "anywhere",
  },
  assistant: {
    alignSelf: "stretch", background: "var(--wa-surface)", border: "1px solid var(--wa-border)",
    borderRadius: "14px 14px 14px 4px", padding: "10px 13px", fontSize: "13px", overflowWrap: "anywhere",
  },
  markdown: {
    lineHeight: 1.6,
    "& pre": { overflowX: "auto", fontSize: "12px", background: tokens.colorNeutralBackground3, padding: "8px", borderRadius: "6px" },
    "& code": { fontSize: "12px" },
    "& table": { borderCollapse: "collapse", width: "100%", fontSize: "12px" },
    "& td, & th": { border: "1px solid " + tokens.colorNeutralStroke2, padding: "2px 4px" },
  },
  actions: { display: "flex", gap: "4px", marginTop: "4px", flexWrap: "wrap" },
  planDock: { flexShrink: 0, maxHeight: "55%", overflowY: "auto", paddingInline: "var(--wa-chat-inset)" },
  error: { color: tokens.colorPaletteRedForeground1, fontSize: "12px" },
  errorHint: { color: tokens.colorNeutralForeground2, fontSize: "11px", marginTop: "4px", lineHeight: 1.5 },
});

const SOURCE_MARKER = /\[\[(p_\d+)\]\]/g;
const MAX_TURN_MS = 120_000;
const MAX_MODEL_ROUNDS = 8;
const MODEL_SETUP_ERRORS = new Set(["Unauthorized", "ProviderNotFound", "SecretMissing", "UpstreamUnauthorized", "OriginNotAllowed"]);

const EXAMPLES = [
  { prompt: "chat.suggest.summary", title: "chat.task.summary", detail: "chat.task.summaryDetail", Icon: DocumentBulletList20Regular },
  { prompt: "chat.suggest.rewrite", title: "chat.task.rewrite", detail: "chat.task.rewriteDetail", Icon: Edit20Regular },
  { prompt: "chat.suggest.superscript", title: "chat.task.superscript", detail: "chat.task.superscriptDetail", Icon: TextSuperscript20Regular },
] as const;

type Phase = "checking" | "reading" | "model";
type ReplyError = NonNullable<ChatEntry["error"]>;

class ReplyFailure extends Error {
  constructor(readonly code: string, message: string) {
    super(message);
  }
}

function waitForTurn<T>(pending: Promise<T>, signal: AbortSignal): Promise<T> {
  return new Promise((resolve, reject) => {
    const abort = () => reject(signal.reason);
    signal.addEventListener("abort", abort, { once: true });
    if (signal.aborted) abort();
    void pending.then(resolve, reject).finally(() => signal.removeEventListener("abort", abort));
  });
}

function paragraphAnchors(record: ToolCallRecord): string[] {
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

function markdownText(text: string): string {
  return text.trim().replace(/[\\[\]*_~<>]/g, "\\$&");
}

function AssistantBubble({ entry, busy, onRetry, onReveal, onOpenSettings }: {
  entry: ChatEntry;
  busy: boolean;
  onRetry: (id: string) => void;
  onReveal: (source: DocumentSource) => void;
  onOpenSettings?: () => void;
}): React.ReactElement {
  const styles = useStyles();
  const [copied, setCopied] = useState(false);
  const sources = entry.sources ?? [];
  const html = renderMarkdown(entry.content.replace(SOURCE_MARKER, (_, anchorId: string) => {
    const index = sources.findIndex((source) => source.anchorId === anchorId);
    return index < 0 ? "" : "〔" + (index + 1) + "〕";
  }));
  const hint = errorHintKeyOf(entry.error?.code);
  return (
    <div className={styles.assistant}>
      {html && <div className={styles.markdown} dangerouslySetInnerHTML={{ __html: html }} />}
      {entry.streaming && <Spinner size="extra-tiny" aria-label={t("common.loading")} />}
      {entry.error && (
        <div className={styles.error} role="alert">
          {entry.error.message}
          {hint && <div className={styles.errorHint}>{t(hint as never)}</div>}
        </div>
      )}
      {sources.length > 0 && (
        <details className="wa-chat-sources" open>
          <summary>{t("chat.sources")}</summary>
          <ol>
            {sources.map((source) => (
              <li key={source.anchorId}><button type="button" onClick={() => onReveal(source)}>{source.text}</button></li>
            ))}
          </ol>
        </details>
      )}
      {!entry.streaming && (
        <div className={styles.actions}>
          {html && (
            <Button size="small" appearance="subtle" onClick={() => {
              void navigator.clipboard.writeText(htmlToPlainText(html)).then(() => {
                setCopied(true);
                setTimeout(() => setCopied(false), 1500);
              }).catch(() => undefined);
            }}>
              {copied ? t("chat.copied") : t("chat.copy")}
            </Button>
          )}
          <Button size="small" appearance="subtle" onClick={() => onRetry(entry.id)} disabled={busy}>
            {entry.error ? t("chat.retry") : t("chat.regenerate")}
          </Button>
          {entry.error && MODEL_SETUP_ERRORS.has(entry.error.code) && onOpenSettings && (
            <Button size="small" appearance="subtle" onClick={onOpenSettings}>{t("ready.openSettings")}</Button>
          )}
        </div>
      )}
    </div>
  );
}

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

export interface ChatPanelProps {
  active?: boolean;
  undoAvailable?: boolean;
  onAfterUndo?: () => void;
  onDocumentChanged?: () => void;
  readDocument: (signal?: AbortSignal) => Promise<DocumentTurn>;
  onOpenSettings?: () => void;
}

interface PlanPreview {
  planId: string;
  document: DocumentTurn;
  selection: SelectionTarget | null;
}

export function ChatPanel({
  active = true, undoAvailable = false, onAfterUndo, onDocumentChanged, readDocument, onOpenSettings,
}: ChatPanelProps): React.ReactElement {
  const styles = useStyles();
  const { state, dispatch } = useAppStore();
  const [draft, setDraft] = useState("");
  const [phase, setPhase] = useState<Phase | null>(null);
  const [connection, setConnection] = useState<GatewayConnection | null>(null);
  const [turnError, setTurnError] = useState("");
  const [connectionRevision, setConnectionRevision] = useState(0);
  const [preview, setPreview] = useState<PlanPreview | null>(null);
  const controllerRef = useRef<AbortController | null>(null);
  const retainedSelection = useRef<CapturedSelection | null>(null);
  const feed = useRef<HTMLDivElement | null>(null);
  const input = useRef<HTMLTextAreaElement | null>(null);
  const token = loadGatewayToken();
  const { gatewayUrl, providerId, model } = state.settings;
  const busy = state.busy || state.planExecution?.status === "running";

  useEffect(() => {
    if (!active) return;
    const controller = new AbortController();
    void checkGatewayConnection({ gatewayUrl, providerId, model, token }, controller.signal).then((result) => {
      if (!controller.signal.aborted) setConnection(result);
    });
    return () => controller.abort();
  }, [active, connectionRevision, gatewayUrl, model, providerId, token]);

  useEffect(() => {
    if (!active || !feed.current) return;
    feed.current.scrollTop = state.chat.length ? feed.current.scrollHeight : 0;
  }, [active, state.chat, state.toolTrace]);

  useEffect(() => {
    const plan = state.pendingPlan;
    if (plan && plan.planId === preview?.planId && (!state.approvedPlanHash || state.planExecution?.status === "running")) return;
    const selection = retainedSelection.current;
    retainedSelection.current = null;
    if (selection) void releaseSelection(selection);
    if (!plan && preview) setPreview(null);
  }, [preview, state.pendingPlan, state.approvedPlanHash, state.planExecution?.status]);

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
    let conversationId = state.conversationId;
    let responseText = "";
    let sources: DocumentSource[] = [];
    const task = identifyChatTask(text);
    const local = task.kind === "outline" || task.kind === "lookup" || task.kind === "citations" || task.kind === "headings";
    try {
      if (task.kind === "rewrite" || task.kind === "conversation" || task.kind === "question") {
        setPhase("reading");
        if (state.host?.isWord) {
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
        if (!modelConnection.provider.isLocal && !isConsentValidFor(state.settings, modelConnection.provider.baseUrl)) {
          throw new ReplyFailure(
            "VendorConsentRequired",
            t("chat.consentNeeded", { target: modelConnection.provider.baseUrl }),
          );
        }

        const deps = createAgentDeps({
          gatewayUrl, gatewayToken: token, providerId, model,
          temperature: state.settings.temperature, maxTokens: state.settings.maxTokens,
          isLocalProvider: modelConnection.provider.isLocal,
          ...(!modelConnection.provider.isLocal ? { vendorConsentTarget: modelConnection.provider.baseUrl } : {}),
          mode, signal, maxRounds: MAX_MODEL_ROUNDS,
          sessionTracker: document.tracker, host: state.host!, capabilities: state.capabilityMatrix,
          index: document.index, selection,
          bridge: { baseUrl: loadBridgeUrl(), token: loadBridgeToken() },
          pdfAnalyzer: { baseUrl: loadPdfUrl(), token: loadPdfToken() },
        });

        if (task.kind === "rewrite" && selection) {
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
          const beforeRetry = retryOf ? state.chat.findIndex((entry) => entry.id === retryOf) : state.chat.length;
          const prior = state.chat.slice(0, Math.max(0, beforeRetry));
          if (retryOf && prior.at(-1)?.role === "user") prior.pop();
          const messages = buildInitialMessages({
            mode,
            history: prior.filter((entry) => !entry.error && entry.content.trim()).slice(-16)
              .map((entry) => ({ role: entry.role, content: entry.content.slice(0, 3000) })),
            userText: text,
            documentContext: contextSummary(document.snapshot) + "\n" + t("chat.coverage", { read: paragraphNodes.length, total: document.coverage.total }),
            skillContext: buildSkillContext(selectSkills(BUILTIN_SKILLS, text)),
          });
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
      if (state.session?.officeDocumentId !== source.documentId || readDocumentFacts().fullName !== source.fullName) {
        throw new Error(t("chat.sourceStale"));
      }
      await revealParagraph(Number(source.anchorId.slice(2)), source.textHash);
    } catch {
      setTurnError(t("chat.sourceStale"));
    }
  };

  const retry = (id: string) => {
    const index = state.chat.findIndex((entry) => entry.id === id);
    const question = state.chat.slice(0, index).reverse().find((entry) => entry.role === "user");
    if (question && !busy) {
      setDraft((current) => current || question.content);
      void send(question.content, id);
    }
  };

  const plan = state.pendingPlan?.planId === preview?.planId ? state.pendingPlan : null;
  const status = phase ? t(("chat.phase." + phase) as "chat.phase.checking" | "chat.phase.reading" | "chat.phase.model") :
    plan && state.planExecution?.status === "running" ? t("chat.phase.writing") :
    plan && state.approvedPlanHash && state.planExecution?.status === "done" ? t("chat.phase.verified") :
    plan && state.planExecution?.status === "failed" ? t("chat.phase.failed") :
    plan ? t("chat.phase.preview") : t("chat.phase.guidance");
  const canSubmit = !busy && draft.trim().length > 0;

  return (
    <div className="wa-chat">
      <div className="wa-chat-controls">
        <div className="wa-chat-stage" role="status">{phase && <Spinner size="extra-tiny" />}{status}</div>
        <ReadinessCheck
          connection={connection}
          onRecheck={() => { setConnection(null); setConnectionRevision((value) => value + 1); }}
          onOpenSettings={onOpenSettings}
        />
        {turnError && <div className="wa-chat-connection" role="alert">{turnError}</div>}
      </div>

      <div className="wa-chat-feed" ref={feed}>
        {state.chat.length === 0 && (
          <section className="wa-chat-welcome" aria-labelledby="wa-chat-welcome-title">
            <div className="wa-chat-intro">
              <span className="wa-chat-emblem" aria-hidden="true"><DocumentSparkle20Regular /></span>
              <h1 id="wa-chat-welcome-title">{t("chat.empty")}</h1>
            </div>
            <ul className="wa-chat-suggestions">
              {EXAMPLES.map(({ prompt, title, detail, Icon }) => (
                <li key={prompt}>
                  <button type="button" className="wa-chat-suggestion" disabled={busy}
                    onClick={() => { setDraft(t(prompt)); input.current?.focus(); }}>
                    <span className="wa-chat-suggestion-icon" aria-hidden="true"><Icon /></span>
                    <span className="wa-chat-suggestion-text">
                      <span className="wa-chat-suggestion-title">{t(title)}</span>
                      <span className="wa-chat-suggestion-detail">{t(detail)}</span>
                    </span>
                  </button>
                </li>
              ))}
            </ul>
          </section>
        )}
        {state.chat.map((entry) => entry.role === "user" ? (
          <div key={entry.id} className={styles.user}>{entry.content}</div>
        ) : (
          <React.Fragment key={entry.id}>
            <AssistantBubble entry={entry} busy={busy} onRetry={retry} onReveal={(source) => void reveal(source)} onOpenSettings={onOpenSettings} />
            {state.toolTrace.some((trace) => trace.bubbleId === entry.id) && (
              <ToolTrace entries={state.toolTrace.filter((trace) => trace.bubbleId === entry.id)} />
            )}
          </React.Fragment>
        ))}
      </div>

      {plan && preview && (
        <div className={styles.planDock}>
          <EditPlanCard key={plan.planId} plan={plan} undoAvailable={undoAvailable}
            onAfterUndo={onAfterUndo} onDocumentChanged={onDocumentChanged}
            previewDocument={preview.document} readDocument={readDocument} selection={preview.selection} />
        </div>
      )}

      <div className="wa-chat-composer-dock">
        <form className="wa-chat-composer" onSubmit={(event) => {
          event.preventDefault();
          if (canSubmit) void send(draft);
        }}>
          <textarea
            ref={input}
            className="wa-chat-input"
            value={draft}
            onChange={(event) => setDraft(event.currentTarget.value)}
            aria-label={t("chat.inputLabel")}
            aria-describedby="wa-chat-shortcuts"
            placeholder={t("chat.placeholder")}
            rows={2}
            onKeyDown={(event) => {
              if (event.key !== "Enter" || event.nativeEvent.isComposing) return;
              if (event.ctrlKey || event.metaKey) {
                event.preventDefault();
                const target = event.currentTarget;
                const { selectionStart, selectionEnd } = target;
                setDraft((current) => current.slice(0, selectionStart) + "\n" + current.slice(selectionEnd));
                requestAnimationFrame(() => { target.selectionStart = target.selectionEnd = selectionStart + 1; });
              } else if (!event.shiftKey) {
                event.preventDefault();
                if (canSubmit) void send(draft);
              }
            }}
          />
          <div className="wa-chat-composer-footer">
            <span id="wa-chat-shortcuts">{t("chat.sendHint")}</span>
            {phase ? (
              <button type="button" className="wa-chat-stop"
                onClick={() => controllerRef.current?.abort(new ReplyFailure("Cancelled", t("chat.stopped")))}>
                <Stop16Filled aria-hidden="true" />{t("chat.stop")}
              </button>
            ) : (
              <Tooltip content={t("chat.send")} relationship="label">
                <button type="submit" className="wa-chat-send" aria-label={t("chat.send")} disabled={!canSubmit}>
                  <ArrowUp20Filled aria-hidden="true" />
                </button>
              </Tooltip>
            )}
          </div>
        </form>
      </div>
    </div>
  );
}
