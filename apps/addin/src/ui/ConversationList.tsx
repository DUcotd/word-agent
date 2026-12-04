import React, { useCallback, useEffect, useState } from "react";
import {
  Button,
  Card,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Input,
  MessageBar,
  MessageBarBody,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { t } from "../i18n/index.js";
import type { OperationLogEntry } from "../state/store.js";
import { useAppStore } from "../state/store.js";
import {
  deleteSession,
  listSessions,
  loadMessages,
  loadOperations,
  purgeAllSessions,
  renameSession,
} from "../state/sessionStore.js";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "8px" },
  row: {
    display: "flex",
    gap: "6px",
    alignItems: "center",
    flexWrap: "wrap",
    padding: "6px 8px",
    borderRadius: "4px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  title: { flex: 1, minWidth: "100px", fontSize: "12px", wordBreak: "break-word" },
  meta: { fontSize: "11px", opacity: 0.65, flexBasis: "100%" },
  actions: { display: "flex", gap: "4px", flexWrap: "wrap" },
  empty: { fontSize: "12px", opacity: 0.7 },
  danger: { color: tokens.colorPaletteRedForeground1, fontSize: "11px" },
});

/**
 * 历史会话面板。
 *
 * 为什么需要它：任务窗格一关聊天记录就没了，用户回来面对空白，
 * 却不知道文档已经被改过几轮、上一轮 AI 说了什么。development-plan 第 4 节
 * 明确要求"新建、重命名、删除、IndexedDB 历史"，而在此之前这四项都没有。
 *
 * 隐私：这里只处理对话文本与标题，绝不碰 API Key / Token / 文档正文快照。
 * "清除全部历史"是计划 9.2 要求的用户权利，放在显眼位置而不是藏进设置深处。
 */
export function ConversationList(): React.ReactElement {
  const styles = useStyles();
  const { state, dispatch } = useAppStore();
  const [renaming, setRenaming] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState("");
  const [confirmPurge, setConfirmPurge] = useState(false);
  const [notice, setNotice] = useState<{ kind: "success" | "error"; text: string } | null>(null);

  // 进入面板时自动加载一次：用户不该为了看到历史而先点"刷新"。
  useEffect(() => {
    void (async () => {
      try {
        const list = await listSessions();
        dispatch({
          type: "conversation/list",
          list: list.map((s) => ({ id: s.id, title: s.title, updatedAt: s.updatedAt, messageCount: s.messageCount })),
        });
      } catch {
        // 读取失败时列表保持为空，不阻断其他面板。
      }
    })();
  }, [dispatch]);

  const refreshList = useCallback(async () => {
    try {
      const list = await listSessions();
      dispatch({
        type: "conversation/list",
        list: list.map((s) => ({ id: s.id, title: s.title, updatedAt: s.updatedAt, messageCount: s.messageCount })),
      });
    } catch (error) {
      setNotice({ kind: "error", text: t("history.loadFailed", { message: (error as Error).message }) });
    }
  }, [dispatch]);

  /** 打开一份历史会话：载入消息并切换当前会话 ID。 */
  const open = useCallback(
    async (id: string) => {
      try {
        const messages = await loadMessages(id);
        dispatch({
          type: "chat/load",
          entries: messages.map((m, index) => ({
            id: `${id}_${m.seq}_${index}`,
            role: m.role,
            content: m.content,
            createdAt: m.createdAt,
            ...(m.errorCode ? { error: { code: m.errorCode, message: m.errorMessage ?? "" } } : {}),
          })),
        });
        /*
         * 一并读回这份会话的操作记录。
         *
         * 用户点开一条历史会话，想看的不只是"当时聊了什么"，
         * 还有"当时改了文档的哪些地方、改对了没有"——
         * 而那部分在操作记录里，之前只存在于内存，关掉侧栏就没了。
         */
        try {
          const operations = await loadOperations(id);
          dispatch({
            type: "log/load",
            entries: operations.map((op) => ({
              txId: op.txId,
              planId: op.planId,
              status: op.status as OperationLogEntry["status"],
              startedAt: op.startedAt,
              ...(op.finishedAt ? { finishedAt: op.finishedAt } : {}),
              operationCount: op.operationCount,
              ...(op.undoSteps !== undefined ? { undoSteps: op.undoSteps } : {}),
              undoAvailable: op.operationCount > 0,
              ...(op.snapshotId ? { snapshotId: op.snapshotId } : {}),
              ...(op.snapshotDocumentId ? { snapshotDocumentId: op.snapshotDocumentId } : {}),
              ...(op.documentId ? { documentId: op.documentId } : {}),
              ...(op.documentVersion ? { documentVersion: op.documentVersion } : {}),
              ...(op.warnings ? { warnings: op.warnings } : {}),
              ...(op.partialWrite ? { partialWrite: true } : {}),
              ...(op.writeUncertain ? { writeUncertain: true } : {}),
              ...(op.changedTargets && op.changedTargets.length > 0 ? { changedTargets: op.changedTargets } : {}),
              ...(op.verificationPassed === false
                ? { verification: { passed: false, level: "content" as const, checks: [], warnings: [], rollbackRecommended: false } }
                : {}),
            })),
          });
        } catch {
          // 记录读失败不阻断会话打开：聊天内容才是用户此刻要看的。
        }
        dispatch({ type: "conversation/set", conversationId: id });
        setNotice(null);
      } catch (error) {
        setNotice({ kind: "error", text: t("history.openFailed", { message: (error as Error).message }) });
      }
    },
    [dispatch],
  );

  const commitRename = useCallback(
    async (id: string) => {
      try {
        await renameSession(id, renameDraft);
        setRenaming(null);
        setRenameDraft("");
        await refreshList();
      } catch (error) {
        setNotice({ kind: "error", text: t("history.renameFailed", { message: (error as Error).message }) });
      }
    },
    [refreshList, renameDraft],
  );

  const remove = useCallback(
    async (id: string) => {
      try {
        await deleteSession(id);
        // 删掉的正是当前会话时，清空聊天区——否则用户还在看一份已经不存在的记录。
        if (state.conversationId === id) {
          dispatch({ type: "chat/reset" });
          dispatch({ type: "conversation/set", conversationId: null });
        }
        await refreshList();
      } catch (error) {
        setNotice({ kind: "error", text: t("history.deleteFailed", { message: (error as Error).message }) });
      }
    },
    [dispatch, refreshList, state.conversationId],
  );

  const purge = useCallback(async () => {
    try {
      await purgeAllSessions();
      dispatch({ type: "chat/reset" });
      dispatch({ type: "conversation/set", conversationId: null });
      dispatch({ type: "conversation/list", list: [] });
      setConfirmPurge(false);
      setNotice({ kind: "success", text: t("history.purged") });
    } catch (error) {
      setNotice({ kind: "error", text: t("history.purgeFailed", { message: (error as Error).message }) });
    }
  }, [dispatch]);

  return (
    <div className={styles.root}>
      <div className={styles.actions}>
        <Button size="small" appearance="secondary" onClick={() => void refreshList()}>
          {t("history.refresh")}
        </Button>
        <Button
          size="small"
          appearance="subtle"
          onClick={() => {
            dispatch({ type: "chat/reset" });
            dispatch({ type: "conversation/set", conversationId: null });
            setNotice(null);
          }}
        >
          {t("history.new")}
        </Button>
        <Button
          size="small"
          appearance="subtle"
          disabled={state.conversationList.length === 0}
          onClick={() => setConfirmPurge(true)}
        >
          {t("history.purge")}
        </Button>
      </div>

      {notice && (
        <MessageBar intent={notice.kind}>
          <MessageBarBody>{notice.text}</MessageBarBody>
        </MessageBar>
      )}

      {state.conversationList.length === 0 ? (
        <div className={styles.empty}>{t("history.empty")}</div>
      ) : (
        state.conversationList.map((item) => (
          <Card key={item.id} appearance="outline" size="small">
            <div className={styles.row}>
              {renaming === item.id ? (
                <Input
                  size="small"
                  value={renameDraft}
                  autoFocus
                  onChange={(_, data) => setRenameDraft(data.value)}
                  onKeyDown={(event) => {
                    if (event.key === "Enter") void commitRename(item.id);
                    if (event.key === "Escape") setRenaming(null);
                  }}
                />
              ) : (
                <span className={styles.title}>{item.title}</span>
              )}
              <Button size="small" appearance="subtle" onClick={() => void open(item.id)}>
                {t("history.open")}
              </Button>
              {renaming === item.id ? (
                <Button size="small" appearance="subtle" onClick={() => void commitRename(item.id)}>
                  {t("common.yes")}
                </Button>
              ) : (
                <Button
                  size="small"
                  appearance="subtle"
                  onClick={() => {
                    setRenaming(item.id);
                    setRenameDraft(item.title);
                  }}
                >
                  {t("history.rename")}
                </Button>
              )}
              <Button size="small" appearance="subtle" onClick={() => void remove(item.id)}>
                {t("history.delete")}
              </Button>
              <div className={styles.meta}>
                {t("history.meta", { n: item.messageCount })} · {new Date(item.updatedAt).toLocaleString()}
              </div>
            </div>
          </Card>
        ))
      )}

      {/*
        "清除全部历史"必须二次确认：它不可撤销，而且用户可能只是想清掉一份。
        对话框里写明"不可撤销"与"不含文档内容"，避免误以为会删文档。
      */}
      <Dialog open={confirmPurge} onOpenChange={(_, data) => setConfirmPurge(data.open)}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>{t("history.purgeTitle")}</DialogTitle>
            <DialogContent>
              <Text>{t("history.purgeWarning")}</Text>
            </DialogContent>
            <DialogActions>
              <Button appearance="secondary" onClick={() => setConfirmPurge(false)}>
                {t("common.cancel")}
              </Button>
              <Button appearance="primary" onClick={() => void purge()}>
                {t("history.purgeConfirm")}
              </Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </div>
  );
}
