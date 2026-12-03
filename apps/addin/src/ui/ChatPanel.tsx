import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { Badge, Button, Spinner, Textarea, Tooltip, makeStyles, tokens } from "@fluentui/react-components";
import { ArrowUp24Filled } from "@fluentui/react-icons";
import type { StreamEvent } from "@word-agent/protocol";
import { t } from "../i18n/index.js";
import { renderMarkdown, htmlToPlainText } from "./markdown.js";
import { useAppStore } from "../state/store.js";
import type { ChatEntry } from "../state/store.js";
import { buildInitialMessages, createAgentDeps, TOOL_SPEC_MAP } from "../agent/agentClient.js";
import { BUILTIN_SKILLS, buildSkillContext, selectSkills } from "../agent/skills.js";
import { ReadinessCheck } from "./ReadinessCheck.js";
import { errorHintKeyOf } from "./errorHints.js";
import { createDefaultScope, isCallWithinScope } from "../agent/planBuilder.js";
import { TOOL_SPECS } from "@word-agent/tools";
import type { ScopeAuthorization } from "@word-agent/protocol";
import { runToolLoop } from "../agent/toolLoop.js";
import { DocumentIndex } from "@word-agent/intel";
import type { DocumentSnapshot } from "@word-agent/protocol";
import { loadBridgeToken, loadBridgeUrl, loadGatewayToken, loadPdfToken, loadPdfUrl, saveSettings } from "../state/settings.js";
import { appendMessage, createSession } from "../state/sessionStore.js";
import type { NodeLookup } from "@word-agent/tools";
import { EditPlanCard } from "./EditPlanCard.js";
import { ToolTrace } from "./ToolTrace.js";
import type { RunMode } from "../state/settings.js";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "8px", minHeight: 0, flex: "1 1 auto", overflow: "hidden" },
  modeRow: { display: "flex", gap: "6px", flexWrap: "wrap", alignItems: "center" },
  list: { flex: 1, minHeight: 0, overflowY: "auto", display: "flex", flexDirection: "column", gap: "10px", paddingRight: "2px" },
  user: {
    alignSelf: "flex-end",
    maxWidth: "92%",
    background: tokens.colorBrandBackground2,
    color: tokens.colorNeutralForeground1,
    borderRadius: "10px 10px 2px 10px",
    padding: "8px 10px",
    fontSize: "13px",
    whiteSpace: "pre-wrap",
    wordBreak: "break-word",
  },
  assistant: {
    alignSelf: "stretch",
    background: tokens.colorNeutralBackground2,
    borderRadius: "10px 10px 10px 2px",
    padding: "8px 10px",
    fontSize: "13px",
    wordBreak: "break-word",
  },
  markdown: { lineHeight: 1.6, "& pre": { overflowX: "auto", fontSize: "12px", background: tokens.colorNeutralBackground3, padding: "8px", borderRadius: "6px" }, "& code": { fontSize: "12px" }, "& table": { borderCollapse: "collapse", width: "100%", fontSize: "12px" }, "& td, & th": { border: `1px solid ${tokens.colorNeutralStroke2}`, padding: "2px 4px" } },
  actions: { display: "flex", gap: "4px", marginTop: "4px", flexWrap: "wrap" },
  composer: { display: "flex", flexDirection: "column", gap: "6px" },
  planDock: { flexShrink: 0, maxHeight: "55%", overflowY: "auto", marginBottom: "4px" },
  inputRow: { display: "flex", gap: "6px", alignItems: "flex-end" },
  textarea: { flex: 1, minWidth: 0 },
  sendButton: { flexShrink: 0 },
  hint: { fontSize: "11px", color: tokens.colorNeutralForeground3 },
  error: { color: tokens.colorPaletteRedForeground1, fontSize: "12px" },
  errorHint: { color: tokens.colorNeutralForeground2, fontSize: "11px", marginTop: "4px", lineHeight: 1.5 },
  empty: { opacity: 0.85, fontSize: "12px", lineHeight: 1.6, display: "flex", flexDirection: "column", gap: "10px" },
  suggestions: { display: "flex", flexDirection: "column", gap: "6px", alignItems: "flex-start" },
  suggestion: { justifyContent: "flex-start", textAlign: "left", whiteSpace: "normal", height: "auto", padding: "4px 8px" },
});

/** 单个助手消息：Markdown 渲染 + 复制 + 重新生成。 */
function AssistantBubble({
  entry,
  onRegenerate,
}: {
  entry: ChatEntry;
  onRegenerate: (id: string) => void;
}): React.ReactElement {
  const styles = useStyles();
  const [copied, setCopied] = useState(false);
  const html = useMemo(() => renderMarkdown(entry.content), [entry.content]);

  const copy = useCallback(async () => {
    try {
      await navigator.clipboard.writeText(htmlToPlainText(html));
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    } catch {
      // 剪贴板在无用户手势时会被拒绝；此时不提示成功，避免误导。
    }
  }, [html]);

  return (
    <div className={styles.assistant}>
      {/* 这里的 HTML 已经过 sanitizeHtml 消毒，是唯一允许 innerHTML 的位置。 */}
      <div className={styles.markdown} dangerouslySetInnerHTML={{ __html: html }} />
      {entry.streaming && <Spinner size="extra-tiny" label={t("common.loading")} />}
      {entry.error && (
        <div className={styles.error}>
          {t("chat.error")}：{entry.error.message}
          {/*
            错误码后面跟一句"该做什么"。
            没有这一行时，用户看到"上游拒绝鉴权（HTTP 401）：invalid_api_key"
            完全不知道下一步该改什么。
          */}
          {(() => {
            const hintKey = errorHintKeyOf(entry.error!.code);
            return hintKey ? <div className={styles.errorHint}>{t(hintKey as never)}</div> : null;
          })()}
        </div>
      )}
      <div className={styles.actions}>
        <Button size="small" appearance="subtle" onClick={copy} disabled={entry.streaming}>
          {copied ? t("chat.copied") : t("chat.copy")}
        </Button>
        {/*
          失败的回复显示「重试」，成功的显示「重新生成」。
          两者动作相同，但意图不同：消息根本没发出去时，用户想的是"再试一次"，
          而不是"换一个回答"。
        */}
        <Button size="small" appearance="subtle" onClick={() => onRegenerate(entry.id)} disabled={entry.streaming}>
          {entry.error ? t("chat.retry") : t("chat.regenerate")}
        </Button>
      </div>
    </div>
  );
}

/**
 * 把文档快照压缩成给模型的简短上下文。
 *
 * 为什么只给摘要而不是全文：整篇文档进上下文既贵又容易让模型"分心"。
 * 具体段落让模型自己用 search_text / read_paragraphs 去取，
 * 这样上下文预算可控，也逼着模型先定位再修改（而不是凭印象改）。
 */
export function contextSummary(snapshot: { nodes: Array<{ type: string; text: string; outlineLevel: number | null }>; meta: { version: string } } | null): string {
  if (!snapshot) return "";
  const headings = snapshot.nodes.filter((n) => n.type === "heading").slice(0, 30);
  const paragraphs = snapshot.nodes.filter((n) => n.type === "paragraph").length;
  const lines: string[] = [`段落数：${paragraphs}，文档版本：${snapshot.meta.version}`];
  if (headings.length > 0) {
    lines.push("章节结构：");
    for (const heading of headings) {
      const indent = "  ".repeat(Math.max(0, (heading.outlineLevel ?? 1) - 1));
      lines.push(`${indent}- ${heading.text.trim().slice(0, 60)}`);
    }
  }
  return lines.join("\n");
}

/**
 * 从快照建立只读索引。
 *
 * 这里用 DocumentIndex 而不是手写 Map：索引还要支持 query（search_text 依赖它），
 * 手写一份等于把 intel 的逻辑复制一遍，迟早漂移。
 */
export function createIndexFromSnapshot(snapshot: DocumentSnapshot): NodeLookup {
  return new DocumentIndex(snapshot);
}

const MODE_HINT: Record<RunMode, "chat.mode.askHint" | "chat.mode.editHint" | "chat.mode.agentHint"> = {
  ask: "chat.mode.askHint",
  edit: "chat.mode.editHint",
  agent: "chat.mode.agentHint",
};

const MODE_LABEL: Record<RunMode, "chat.mode.ask" | "chat.mode.edit" | "chat.mode.agent"> = {
  ask: "chat.mode.ask",
  edit: "chat.mode.edit",
  agent: "chat.mode.agent",
};

/**
 * 聊天面板：流式 Markdown、取消、重新生成、EditPlan 卡片与工具痕迹。
 *
 * 运行模式切换放在这里而不是设置页：模式是"每次任务"的决策，
 * 放设置页会让用户误以为它是全局默认值而忘记当前处于 Agent 模式。
 */
export interface ChatPanelProps {
  /** 当前 Word 是否支持程序化撤销（由 App 探测一次后传入）。 */
  undoAvailable?: boolean;
  /** 撤销完成后通知外部刷新会话版本。 */
  onAfterUndo?: () => void;
  /** 计划执行完成（文档已变）后通知外部重建快照与索引。 */
  onDocumentChanged?: () => void;
  /**
   * 发送前确认索引最新。
   *
   * 用户可能在两次提问之间自己手动改了文档；不刷新的话 AI 会按旧锚点定位，
   * 改到相邻段落而读回校验仍然"通过"。
   */
  onBeforeSend?: () => Promise<void>;
  /** 跳到设置页（首次使用检查里的按钮用）。 */
  onOpenSettings?: () => void;
}

/**
 * 把失败原因作为一条助手消息落库。
 *
 * 为什么必须有：用户消息在发送时就写进历史了，而助手消息原本只在成功路径写。
 * 中途任何 return 或异常都会留下「只有提问、没有回答」的记录——
 * 用户下次打开只看到自己问过什么，以为 AI 一个字都没说。
 *
 * 落一条说明失败原因的回复，比留白诚实：他知道发生了什么，也知道这不是他记错了。
 */
async function persistAssistantFailure(
  conversationId: string | null,
  assistantId: string,
  reason: string,
): Promise<void> {
  if (!conversationId) return;
  await appendMessage({
    sessionId: conversationId,
    entry: {
      id: assistantId,
      role: "assistant",
      // 前缀让它在历史列表里一眼可辨：这不是模型的回答，是失败说明。
      content: `${t("chat.failedPrefix")}${reason}`,
      createdAt: new Date().toISOString(),
    },
    seq: Date.now() + 1,
  }).catch(() => undefined);
}
export function ChatPanel({
  undoAvailable = false,
  onAfterUndo,
  onDocumentChanged,
  onBeforeSend,
  onOpenSettings,
}: ChatPanelProps = {}): React.ReactElement {
  const styles = useStyles();
  const { state, dispatch } = useAppStore();
  const [draft, setDraft] = useState("");
  const [streamingId, setStreamingId] = useState<string | null>(null);
  const abortRef = useRef<AbortController | null>(null);
  const listRef = useRef<HTMLDivElement | null>(null);
  /**
   * Agent 模式的任务范围授权。
   *
   * 之前这里是 useRef(false) 且**从未被置为 true**，意味着自主模式下的写操作
   * 永远被判为"越界"、永远退回计划批准——用户选了"自主"却依然每步要点批准，
   * 模式名与实际行为不符。
   *
   * 现在存的是协议里真实的 ScopeAuthorization：带过期时间、工具白名单、
   * 风险上限与操作数预算。用一个布尔量代替它，等于"授权一次、永久放行"，
   * 那是最危险的失效方式。
   */
  const [scope, setScope] = useState<ScopeAuthorization | null>(null);
  /** 本次任务已执行的写操作数，用于判定是否超出授权预算。 */
  const executedWritesRef = useRef(0);
  const scopeGranted = scope !== null && new Date(scope.expiresAt).getTime() > Date.now();

  /**
   * 授权本任务：白名单只包含中低风险的文本/格式工具。
   * delete_range 等高风险工具永不自动放行——删除必须逐个确认。
   */
  const authorizeTask = useCallback(() => {
    const documentId = state.session?.officeDocumentId;
    const documentVersion = state.session?.observedVersion;
    if (!documentId || !documentVersion) return;
    const allowedTools = TOOL_SPECS.filter(
      (spec) => spec.sideEffect !== "read" && spec.riskLevel !== "high",
    ).map((spec) => spec.name);
    executedWritesRef.current = 0;
    setScope(createDefaultScope({ documentId, documentVersion, allowedTools }));
  }, [state.session?.officeDocumentId]);

  useEffect(() => {
    const list = listRef.current;
    if (list) list.scrollTop = list.scrollHeight;
  }, [state.chat, state.toolTrace]);

  useEffect(() => () => abortRef.current?.abort(), []);

  const send = useCallback(
    async (text: string, regenerateOf?: string) => {
      const trimmed = text.trim();
      if (trimmed.length === 0 || state.busy) return;

      // 新一轮操作开始，上一轮遗留的提示条（例如工具轮数上限）自动清掉。
      dispatch({ type: "banner/set", banner: null });

      const userId = `u_${Date.now()}`;
      const assistantId = `a_${Date.now() + 1}`;
      /**
       * 本次提问的标识：这一轮里被工具调用切开的每个气泡都带着它。
       * 渲染时按它把工具卡片插回正确位置。
       */
      const turnId = `t_${Date.now()}`;
      /** 本轮已创建的气泡。收尾时要全部 finish，否则前面的气泡会一直转圈。 */
      const bubbleIds: string[] = [assistantId];
      /** 当前正在写入的气泡。工具调用之后会换一个新的。 */
      let activeBubbleId = assistantId;
      /** 每个气泡各自的文字：落库时要按气泡分别存，否则历史里会合成一大段。 */
      const bubbleTexts = new Map<string, string>();
      /** 自上次写文字以来是否跑过工具——决定下一段文字要不要新开气泡。 */
      let toolRanSinceText = false;
      const now = new Date().toISOString();

      /*
       * 先确保有一份持久化会话再写消息。
       *
       * 为什么要在这里建而不是在 App 挂载时建：用户可能整场对话都在"问答"模式
       * 随便问问，那不该在历史里留下一堆空会话。只有真的要发消息时才落库。
       *
       * 会话 ID 用时间戳 + 随机串：任务窗格可能被打开多次，
       * 自增计数会在重开后从头开始，导致覆盖旧会话。
       */
      let conversationId = state.conversationId;
      if (!conversationId) {
        conversationId = `c_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
        await createSession({
          id: conversationId,
          documentId: state.session?.officeDocumentId ?? null,
          now,
        }).catch(() => undefined);
        dispatch({ type: "conversation/set", conversationId });
      }

      if (!regenerateOf) {
        const userEntry = { id: userId, role: "user" as const, content: trimmed, createdAt: now };
        dispatch({ type: "chat/add", entry: userEntry });
        // 落库失败不阻断对话：历史是便利功能，不是主流程。
        await appendMessage({ sessionId: conversationId, entry: userEntry, seq: Date.now(), now }).catch(() => undefined);
      }
      dispatch({
        type: "chat/add",
        entry: {
          id: assistantId,
          role: "assistant",
          content: "",
          streaming: true,
          createdAt: new Date().toISOString(),
          turnId,
        },
      });
      dispatch({ type: "busy/set", busy: true });
      dispatch({ type: "banner/set", banner: null });
      dispatch({ type: "trace/clear" });
      setStreamingId(assistantId);

      const controller = new AbortController();
      abortRef.current = controller;

      try {
        /*
         * 先确认索引最新：用户可能在上一轮之后自己手动改过文档。
         * 这一步放在 tracker 取用之前——刷新会替换 sessionTracker 实例，
         * 顺序反了就会拿着旧实例去构造 deps。
         */
        await onBeforeSend?.();

        // tracker 与索引由 App 在挂载时建立并放进 store。
        // 这里不做兜底新建：两份 tracker 会产生两个版本号，把"自身修改"误判成外部改动。
        const tracker = state.sessionTracker;
        if (!tracker) {
          dispatch({ type: "chat/finish", id: assistantId, error: { code: "NotReady", message: t("chat.notReady") } });
          /*
           * 这条 return 也要落库。
           *
           * 用户消息在上面已经写进历史了；如果这里直接返回不写助手消息，
           * 历史里就会留下一条**只有提问、没有回答**的记录——
           * 用户下次打开只看到自己问过什么，以为 AI 什么都没说。
           */
          await persistAssistantFailure(conversationId, assistantId, t("chat.notReady"));
          return;
        }

        const deps = createAgentDeps({
          gatewayUrl: state.settings.gatewayUrl,
          gatewayToken: loadGatewayToken(),
          providerId: state.settings.providerId,
          model: state.settings.model,
          temperature: state.settings.temperature,
          maxTokens: state.settings.maxTokens,
          isLocalProvider: state.settings.providerId === "ollama" || state.settings.providerId === "local",
          mode: state.runMode,
          signal: controller.signal,
          sessionTracker: tracker,
          host: state.host!,
          capabilities: state.capabilityMatrix,
          index: state.documentIndex,
          /*
           * 范围判定必须逐条评估：过期 / 工具不在白名单 / 风险超限 / 超出预算，
           * 任何一条不满足都转成待批准计划。这是"授权"与"永久放行"的分界线。
           */
          isWithinScope:
            state.runMode === "agent"
              ? (call) =>
                  isCallWithinScope({
                    scope,
                    call,
                    specs: TOOL_SPEC_MAP,
                    executedOperations: executedWritesRef.current,
                  })
              : undefined,
          // 本地服务的地址与凭证：留白测量、COM 增强都依赖它们。
          bridge: { baseUrl: loadBridgeUrl(), token: loadBridgeToken() },
          pdfAnalyzer: { baseUrl: loadPdfUrl(), token: loadPdfToken() },
          scope,
        });

        /*
         * 选出与本次请求相关的 Skill。
         *
         * 只在**当前这一条**用户消息上匹配，不看历史：
         * 用户上一轮问上标、这一轮问留白，如果按历史匹配就会把两份 Skill
         * 都注入，既占上下文又让模型混淆该听哪一份。
         */
        const relevantSkills = selectSkills(BUILTIN_SKILLS, trimmed);

        const messages = buildInitialMessages({
          mode: state.runMode,
          history: state.chat
            .filter((entry) => entry.id !== assistantId && entry.error === undefined && entry.content.trim().length > 0)
            .map((entry) => ({ role: entry.role, content: entry.content })),
          userText: trimmed,
          documentContext: contextSummary(state.snapshot),
          skillContext: buildSkillContext(relevantSkills),
        });

        let finishReason: string = "complete";
        /** 本轮是否有写操作真的落到了文档上（决定要不要重建索引）。 */
        let wroteToDocument = false;
        /**
         * 聚合后的助手文本。
         *
         * 为什么要单独累积：dispatch 是异步的，流式结束后立刻读 state.chat
         * 拿到的是这一轮开始前的快照（闭包捕获），内容会是空的。
         */
        let assistantText = "";
        for await (const event of runToolLoop({ messages, mode: state.runMode }, deps)) {
          if (event.type === "text") {
            /*
             * 工具调用之后的第一段文字，必须开一个新气泡。
             *
             * 否则它会被追加到调用**之前**那个气泡里——界面上就变成
             * "工具卡片在下、后续文字在上"，与真实发生顺序相反。
             * 用户会以为 AI 先说结论再去查证。
             */
            if (toolRanSinceText) {
              const nextId = `a_${Date.now()}_${bubbleIds.length}`;
              bubbleIds.push(nextId);
              activeBubbleId = nextId;
              toolRanSinceText = false;
              dispatch({
                type: "chat/add",
                entry: {
                  id: nextId,
                  role: "assistant",
                  content: "",
                  streaming: true,
                  createdAt: new Date().toISOString(),
                  turnId,
                },
              });
            }
            assistantText += event.text;
            bubbleTexts.set(activeBubbleId, (bubbleTexts.get(activeBubbleId) ?? "") + event.text);
            dispatch({ type: "chat/append", id: activeBubbleId, text: event.text });
          } else if (event.type === "tool-start") {
            toolRanSinceText = true;
            dispatch({
              type: "trace/start",
              entry: {
                id: event.record.callId,
                tool: event.record.name,
                status: "running",
                argumentsSummary: event.record.argumentsSummary,
                startedAt: new Date().toISOString(),
                bubbleId: activeBubbleId,
              },
            });
          } else if (event.type === "tool-end") {
            if (event.record.mutating && event.record.result?.ok === true && event.record.status === "ok") {
              wroteToDocument = true;
              executedWritesRef.current += 1;
            }
            /*
             * 待批准的操作不是失败。
             *
             * 之前这里对 planned 状态的记录也走同一条路径，
             * 而 record.result 是 undefined，于是回退成
             * "Internal：无结果" —— 用户看到每个待批准操作都是红色错误，
             * 会以为计划里的操作已经失败了。
             */
            const planned = event.record.status === "planned";
            dispatch({
              type: "trace/finish",
              id: event.record.callId,
              result:
                event.record.result ??
                (planned
                  ? { ok: true, data: { planned: true } }
                  : { ok: false, error: { code: "Internal", message: t("chat.noResult"), retryable: false } }),
              durationMs: event.record.durationMs ?? 0,
              ...(planned ? { status: "planned" as const } : {}),
              // 把裁剪与注入信息一并传给 UI：用户必须知道看到的是不是全部结果、
              // 以及这份文档里是否藏着试图操纵助手的文本。
              ...(event.record.truncated ? { truncated: event.record.truncated } : {}),
              ...(event.record.injection ? { injection: event.record.injection } : {}),
            });
          } else if (event.type === "plan") {
            dispatch({ type: "plan/propose", plan: event.plan });
          } else if (event.type === "notice") {
            dispatch({ type: "banner/set", banner: { kind: event.level === "warning" ? "warning" : "info", message: event.message } });
          } else if (event.type === "done") {
            finishReason = event.finishReason;
          }
        }

        /*
         * 空回复兜底。
         *
         * 模型在最后一轮只发了工具调用、没说话时，assistantText 是空的——
         * 界面会显示一个空气泡，落库时又被写成"已停止"（其实是轮数用尽）。
         * 两种情况都必须给用户一句解释，而不是留白。
         */
        if (assistantText.length === 0) {
          const fallback =
            finishReason === "budget"
              ? t("chat.budgetReached")
              : finishReason === "cancelled"
                ? t("chat.stopped")
                : t("chat.noReply");
          dispatch({ type: "chat/append", id: activeBubbleId, text: fallback });
          bubbleTexts.set(activeBubbleId, fallback);
          assistantText = fallback;
        }

        /*
         * 所有气泡都要收尾。
         *
         * 只 finish 第一个的话，被工具调用切开后新建的气泡会永远带着
         * streaming=true——转圈不停、复制/重新生成按钮永远是灰的。
         */
        for (const bubbleId of bubbleIds) dispatch({ type: "chat/finish", id: bubbleId });
        if (finishReason === "cancelled") {
          dispatch({ type: "banner/set", banner: { kind: "info", message: t("chat.stop") } });
        }

        /*
         * 落库助手回复。
         *
         * 必须在流式结束后写，且要取**最终的**内容：流式过程中 dispatch 是异步的，
         * 这里读 state.chat 拿到的是这一轮开始前的快照，所以改为从聚合后的文本取。
         * 取消时也要存——用户回来能看到"上一轮被中断了、说了一半"，
         * 比看到一条凭空消失的提问要好。
         */
        if (conversationId) {
          /*
           * 按气泡分别落库。
           *
           * 合成一大段的话，重新打开历史时所有文字会挤在一条消息里，
           * 工具调用位置全丢——用户回来复盘时看到的顺序又是错的。
           * 空气泡不落库（模型可能只说了一句就结束）。
           */
          const bubbles = [...bubbleTexts.entries()].filter(([, text]) => text.trim().length > 0);
          if (bubbles.length === 0) {
            bubbles.push([assistantId, assistantText.length > 0 ? assistantText : t("chat.stopped")]);
          }
          let seq = Date.now() + 1;
          for (const [bubbleId, text] of bubbles) {
            await appendMessage({
              sessionId: conversationId,
              entry: { id: bubbleId, role: "assistant", content: text, createdAt: new Date().toISOString() },
              seq,
            }).catch(() => undefined);
            seq += 1;
          }
        }

        /*
         * 自主模式下写工具是**直接执行**的，不经过 EditPlanCard，
         * 因此这里也必须触发索引重建——否则用户用了"自主"模式改完文档，
         * 后续对话仍在用旧锚点映射，越改越偏。
         */
        if (wroteToDocument) onDocumentChanged?.();
      } catch (error) {
        const message = (error as Error).message;
        // 同样要覆盖全部气泡：抛错时可能已经切出好几个。
        for (const bubbleId of bubbleIds) {
          dispatch({
            type: "chat/finish",
            id: bubbleId,
            error: bubbleId === activeBubbleId ? { code: "ClientError", message } : undefined,
          });
        }
        /*
         * 失败也要落库。
         *
         * 之前这里只 dispatch 内存状态，不写历史——于是用户消息已经落库、
         * 助手消息没有，历史里就留下一条只有提问没有回答的记录。
         * 实测中这表现为"我明明问过，回来一看 AI 什么都没说"。
         *
         * 落一条说明失败原因的助手消息，比留白诚实得多。
         */
        await persistAssistantFailure(conversationId, assistantId, message);
      } finally {
        abortRef.current = null;
        setStreamingId(null);
        dispatch({ type: "busy/set", busy: false });
      }
    },
    /*
     * 依赖里必须包含 documentIndex 与 sessionTracker：
     * 它们会在写入后被替换成新实例（重建索引 / 刷新版本）。
     * 漏掉的话 send 会一直闭包着旧索引——正是"改了文档之后越改越偏"的根因。
     */
    [
      dispatch,
      onBeforeSend,
      onDocumentChanged,
      scope,
      state.busy,
      state.chat,
      state.runMode,
      state.settings,
      state.host,
      state.capabilityMatrix,
      state.snapshot,
      state.documentIndex,
      state.sessionTracker,
      state.conversationId,
    ],
  );

  // 换文档 = 旧的任务授权失效。授权绑定的是"当前这份文档的这次任务"，
  // 跨文档沿用等于把 A 文档的授权带到 B 文档上。
  const documentKey = state.session?.officeDocumentId ?? "";
  useEffect(() => {
    setScope(null);
    executedWritesRef.current = 0;
  }, [documentKey]);

  /*
   * 离开自主模式即撤销授权。
   *
   * 否则用户"在自主模式授权 → 切到编辑模式 → 再切回自主"时，
   * 一个几十分钟前的授权会突然复活，而中间用户可能已经改过主意。
   * 授权必须与它被给出的那个上下文一起存在。
   */
  useEffect(() => {
    if (state.runMode !== "agent") setScope(null);
  }, [state.runMode]);

  const stop = useCallback(() => {
    abortRef.current?.abort();
  }, []);

  const regenerate = useCallback(
    (assistantId: string) => {
      // 找到该助手消息之前最后一条用户消息，重新发起。
      const index = state.chat.findIndex((entry) => entry.id === assistantId);
      const previousUser = [...state.chat.slice(0, index)].reverse().find((entry) => entry.role === "user");
      if (!previousUser) return;
      dispatch({ type: "chat/remove", id: assistantId });
      void send(previousUser.content, assistantId);
    },
    [dispatch, send, state.chat],
  );

  const submit = useCallback(() => {
    const text = draft;
    setDraft("");
    void send(text);
  }, [draft, send]);

  return (
    <div className={styles.root}>
      <div className={styles.modeRow}>
        {(["ask", "edit", "agent"] as RunMode[]).map((mode) => (
          <Tooltip key={mode} content={t(MODE_HINT[mode])} relationship="description">
            <Button
              size="small"
              appearance={state.runMode === mode ? "primary" : "secondary"}
              onClick={() => {
                dispatch({ type: "runMode/set", runMode: mode });
                /*
                 * 同时记住这个选择。
                 *
                 * 用户切到"编辑"模式后关掉侧栏，下次打开又回到"问答"——
                 * 他得每次重新切，而且会以为上次没点成功。
                 * 写进 settings.runModeDefault 后，启动读回设置时就会恢复。
                 *
                 * 只改这一个字段，其他设置保持原样（不是整体覆盖）。
                 */
                const next = { ...state.settings, runModeDefault: mode };
                saveSettings(next);
                dispatch({ type: "settings/set", settings: next });
              }}
            >
              {t(MODE_LABEL[mode])}
            </Button>
          </Tooltip>
        ))}
        {state.session?.readOnly && <Badge appearance="tint" color="warning">{t("app.readonly")}</Badge>}
        {scopeGranted && scope && (
          <Tooltip
            content={t("chat.scope.expires", {
              time: new Date(scope.expiresAt).toLocaleTimeString(),
              n: scope.maxOperations,
            })}
            relationship="description"
          >
            <Badge appearance="tint" color="important">
              {t("chat.scope.active")}
            </Badge>
          </Tooltip>
        )}
      </div>

      <div className={styles.list} ref={listRef}>
        {state.chat.length === 0 && (
          <div className={styles.empty}>
            <div>{t("chat.empty")}</div>
            {/*
              可点击的示例：空对话时用户最大的问题是"我该说什么"。
              纯文字提示需要用户自己组织语言，而一键示例把"第一次成功"的成本降到一次点击。
              示例按模式分组，因为问答模式下的用户不该看到"帮我改格式"这种写操作建议。
            */}
            {/*
              首次使用检查：把"Gateway 没启动""还没配模型"这类问题
              在用户输入第一句话之前就说清楚，而不是让他先撞一次
              "无法连接 Gateway：Failed to fetch"。
            */}
            <ReadinessCheck
          gatewayUrl={state.settings.gatewayUrl}
          providerId={state.settings.providerId}
          onOpenSettings={onOpenSettings}
        />
            <div className={styles.suggestions}>
              {(state.runMode === "ask"
                ? (["chat.suggest.summary", "chat.suggest.find", "chat.suggest.explain"] as const)
                : (["chat.suggest.superscript", "chat.suggest.heading", "chat.suggest.summary"] as const)
              ).map((key) => (
                <Button
                  key={key}
                  size="small"
                  appearance="outline"
                  className={styles.suggestion}
                  disabled={state.busy}
                  onClick={() => void send(t(key))}
                >
                  {t(key)}
                </Button>
              ))}
            </div>
          </div>
        )}
        {/*
          按时间顺序渲染：每条消息后面紧跟"发生在这条消息之后"的工具调用。

          之前所有工具卡片统一堆在列表末尾，于是"先说话 → 再查证 → 再总结"
          在界面上显示成"工具在最后、总结在工具上面"——顺序完全是反的，
          用户没法据此判断 AI 到底做了什么。
        */}
        {state.chat.map((entry) => {
          if (entry.role === "user") {
            return (
              <div key={entry.id} className={styles.user}>
                {entry.content}
              </div>
            );
          }
          const traces = state.toolTrace.filter((trace) => trace.bubbleId === entry.id);
          return (
            <React.Fragment key={entry.id}>
              <AssistantBubble entry={entry} onRegenerate={regenerate} />
              {traces.length > 0 && <ToolTrace entries={traces} />}
            </React.Fragment>
          );
        })}
        {/*
          没有归属气泡的调用（历史会话载入、或本轮还没产生任何气泡）兜底放在末尾。
          丢掉它们等于把"AI 做过什么"从界面上抹掉。
        */}
        {state.toolTrace.some((trace) => !trace.bubbleId) && (
          <ToolTrace entries={state.toolTrace.filter((trace) => !trace.bubbleId)} />
        )}
      </div>

      {state.pendingPlan && (
        <div className={styles.planDock}>
          <EditPlanCard
            plan={state.pendingPlan}
            scopeActive={scopeGranted}
            scope={scope}
            undoAvailable={undoAvailable}
            /*
              任务授权入口只在自主模式下出现。
              编辑模式的语义就是"每次修改都要批准"，在那里给一个"以后不用再批准"的按钮
              等于自相矛盾——用户会以为自己在编辑模式，实际已经进了自主模式。
            */
            onAuthorizeTask={state.runMode === "agent" ? authorizeTask : undefined}
            onRevokeTask={state.runMode === "agent" ? () => setScope(null) : undefined}
            onAfterUndo={() => void onAfterUndo?.()}
            onDocumentChanged={() => onDocumentChanged?.()}
          />
        </div>
      )}

      <div className={styles.composer}>
        <div className={styles.inputRow}>
          <Textarea
            className={styles.textarea}
            value={draft}
            onChange={(_, data) => setDraft(data.value)}
            placeholder={t("chat.placeholder")}
            rows={3}
            resize="vertical"
            onKeyDown={(event) => {
              if (event.key !== "Enter" || event.nativeEvent.isComposing) return;
              /*
               * Enter 发送，Ctrl+Enter 换行。
               *
               * Ctrl+Enter 在 textarea 里不一定会插入换行，因此这里手动插入，
               * 并把光标放到换行后的位置；Shift+Enter 保留浏览器默认换行。
               */
              if (event.ctrlKey || event.metaKey) {
                event.preventDefault();
                const target = event.currentTarget;
                const start = target.selectionStart ?? draft.length;
                const end = target.selectionEnd ?? start;
                setDraft((current) => `${current.slice(0, start)}\n${current.slice(end)}`);
                requestAnimationFrame(() => {
                  target.selectionStart = target.selectionEnd = start + 1;
                });
                return;
              }
              if (!event.shiftKey) {
                event.preventDefault();
                submit();
              }
            }}
          />
          <Tooltip content={t("chat.sendHint")} relationship="description">
            <Button
              className={styles.sendButton}
              appearance="primary"
              shape="circular"
              size="large"
              icon={<ArrowUp24Filled />}
              aria-label={t("chat.send")}
              onClick={submit}
              disabled={state.busy || draft.trim().length === 0}
            />
          </Tooltip>
        </div>
        {streamingId !== null && (
          <div className={styles.actions}>
            <Button appearance="secondary" onClick={stop}>
              {t("chat.stop")}
            </Button>
          </div>
        )}
      </div>
    </div>
  );
}