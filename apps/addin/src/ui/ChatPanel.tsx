/**
 * 聊天面板（M3 展示层）。
 *
 * 组件只做渲染与本地交互：草稿输入、建议按钮、自动滚动、复制按钮。
 * 发送/流式回复/选区/网关/读取文档/外发确认/工具循环/证据/持久化等编排
 * 全部在 controllers/chatController.ts 的 useChatController 里，组件不直接调用任何适配器。
 */
import React, { useEffect, useRef, useState } from "react";
import { Button, Spinner, Tooltip, makeStyles, tokens } from "@fluentui/react-components";
import {
  ArrowUp20Filled, DocumentBulletList20Regular, DocumentSparkle20Regular, Edit20Regular,
  Stop16Filled, TextSuperscript20Regular,
} from "@fluentui/react-icons";
import { SOURCE_MARKER, useChatController, type DocumentSource, type DocumentTurn } from "../controllers/chatController.js";
import { t } from "../i18n/index.js";
import { selectChat, selectToolTrace, useAppSelector, type ChatEntry } from "../state/store.js";
import { EditPlanCard } from "./EditPlanCard.js";
import { errorHintKeyOf } from "./errorHints.js";
import { htmlToPlainText, renderMarkdown } from "./markdown.js";
import { ReadinessCheck } from "./ReadinessCheck.js";
import { ToolTrace } from "./ToolTrace.js";

/*
 * 兼容旧 import 路径：App.tsx 仍从 ui/ChatPanel.js 取 createIndexFromSnapshot，
 * toolExecutor.test.ts 仍从这里取 contextSummary。实现已迁到控制器模块。
 */
export { contextSummary, createIndexFromSnapshot } from "../controllers/chatController.js";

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

/** 这些错误码意味着模型配置没弄好，额外给一个“打开设置”入口。 */
const MODEL_SETUP_ERRORS = new Set(["Unauthorized", "ProviderNotFound", "SecretMissing", "UpstreamUnauthorized", "OriginNotAllowed", "VendorConsentRequired"]);

const EXAMPLES = [
  { prompt: "chat.suggest.summary", title: "chat.task.summary", detail: "chat.task.summaryDetail", Icon: DocumentBulletList20Regular },
  { prompt: "chat.suggest.rewrite", title: "chat.task.rewrite", detail: "chat.task.rewriteDetail", Icon: Edit20Regular },
  { prompt: "chat.suggest.superscript", title: "chat.task.superscript", detail: "chat.task.superscriptDetail", Icon: TextSuperscript20Regular },
] as const;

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
  // 把 [[p_12]] 换成可读的〔n〕；引用了不在 sources 里的锚点就直接去掉，不显示假出处。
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

export interface ChatPanelProps {
  active?: boolean;
  undoAvailable?: boolean;
  onAfterUndo?: () => void;
  onDocumentChanged?: () => void;
  readDocument: (signal?: AbortSignal) => Promise<DocumentTurn>;
  onOpenSettings?: () => void;
}

/**
 * 任务窗格聊天页。
 *
 * 渲染数据来自两个 selector（chat / toolTrace）与 useChatController 返回的瞬态 UI 状态；
 * 它自身不 import 任何 Office.js、网关/SSE、桥接/PDF 客户端、IndexedDB 或 agent 依赖。
 */
export function ChatPanel({
  active = true, undoAvailable = false, onAfterUndo, onDocumentChanged, readDocument, onOpenSettings,
}: ChatPanelProps): React.ReactElement {
  const styles = useStyles();
  const chat = useAppSelector(selectChat);
  const toolTrace = useAppSelector(selectToolTrace);
  const {
    draft, setDraft, phase, connection, turnError, preview, plan, busy, status, canSubmit,
    send, retry, reveal, stop, recheckConnection,
  } = useChatController({ active, readDocument });
  const feed = useRef<HTMLDivElement | null>(null);
  const input = useRef<HTMLTextAreaElement | null>(null);

  // 新消息/流式更新/工具痕迹变化时滚到底；空会话回到顶部让欢迎区完整可见。
  useEffect(() => {
    if (!active || !feed.current) return;
    feed.current.scrollTop = chat.length ? feed.current.scrollHeight : 0;
  }, [active, chat, toolTrace]);

  return (
    <div className="wa-chat">
      <div className="wa-chat-controls">
        <div className="wa-chat-stage" role="status">{phase && <Spinner size="extra-tiny" />}{status}</div>
        <ReadinessCheck
          connection={connection}
          onRecheck={recheckConnection}
          onOpenSettings={onOpenSettings}
        />
        {turnError && <div className="wa-chat-connection" role="alert">{turnError}</div>}
      </div>

      <div className="wa-chat-feed" ref={feed}>
        {chat.length === 0 && (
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
        {chat.map((entry) => entry.role === "user" ? (
          <div key={entry.id} className={styles.user}>{entry.content}</div>
        ) : (
          <React.Fragment key={entry.id}>
            <AssistantBubble entry={entry} busy={busy} onRetry={retry} onReveal={(source) => void reveal(source)} onOpenSettings={onOpenSettings} />
            {toolTrace.some((trace) => trace.bubbleId === entry.id) && (
              <ToolTrace entries={toolTrace.filter((trace) => trace.bubbleId === entry.id)} />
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
                onClick={stop}>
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
