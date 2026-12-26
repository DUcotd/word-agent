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
import {
  conversationController,
  type ConversationController,
  type ConversationNotice,
  type ConversationOutcome,
} from "../controllers/conversationController.js";
import {
  selectConversationId,
  selectConversationList,
  useAppDispatch,
  useAppSelector,
} from "../state/store.js";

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

export interface ConversationListProps {
  /**
   * 历史会话控制器；仅测试注入假实现。生产使用共享单例（sessionStore/IndexedDB）。
   */
  controller?: ConversationController;
}

/**
 * 历史会话面板。
 *
 * 为什么需要它：任务窗格一关聊天记录就没了，用户回来面对空白，
 * 却不知道文档已经被改过几轮、上一轮 AI 说了什么。development-plan 第 4 节
 * 明确要求"新建、重命名、删除、IndexedDB 历史"，而在此之前这四项都没有。
 *
 * 隐私：这里只处理对话文本与标题，绝不碰 API Key / Token / 文档正文快照。
 * "清除全部历史"是计划 9.2 要求的用户权利，放在显眼位置而不是藏进设置深处。
 *
 * M3 起组件只负责显示与触发：所有 IndexedDB 读写与 store 联动都在
 * conversationController 里，组件不再直接 import sessionStore。
 */
export function ConversationList({ controller = conversationController }: ConversationListProps = {}): React.ReactElement {
  const styles = useStyles();
  const dispatch = useAppDispatch();
  const conversationList = useAppSelector(selectConversationList);
  const conversationId = useAppSelector(selectConversationId);
  const [renaming, setRenaming] = useState<string | null>(null);
  const [renameDraft, setRenameDraft] = useState("");
  const [confirmPurge, setConfirmPurge] = useState(false);
  const [notice, setNotice] = useState<ConversationNotice | null>(null);

  /** 应用控制器返回的提示：undefined 保持原样、null 清除、对象则显示。 */
  const applyNotice = useCallback((outcome: ConversationOutcome) => {
    if (outcome.notice !== undefined) setNotice(outcome.notice);
  }, []);

  // 进入面板时自动加载一次：用户不该为了看到历史而先点"刷新"。
  useEffect(() => {
    void controller.loadInitial(dispatch);
  }, [controller, dispatch]);

  const refreshList = useCallback(async () => {
    applyNotice(await controller.refreshList(dispatch));
  }, [applyNotice, controller, dispatch]);

  const open = useCallback(
    async (id: string) => {
      applyNotice(await controller.open(dispatch, id));
    },
    [applyNotice, controller, dispatch],
  );

  const commitRename = useCallback(
    async (id: string) => {
      const outcome = await controller.rename(dispatch, id, renameDraft);
      // 重命名已生效（即使随后刷新列表失败）时关闭输入框，避免用户重复提交。
      if (outcome.ok) {
        setRenaming(null);
        setRenameDraft("");
      }
      applyNotice(outcome);
    },
    [applyNotice, controller, dispatch, renameDraft],
  );

  const remove = useCallback(
    async (id: string) => {
      applyNotice(await controller.remove(dispatch, id, conversationId));
    },
    [applyNotice, controller, conversationId, dispatch],
  );

  const purge = useCallback(async () => {
    const outcome = await controller.purge(dispatch);
    if (outcome.ok) setConfirmPurge(false);
    applyNotice(outcome);
  }, [applyNotice, controller, dispatch]);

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
            controller.startNew(dispatch);
            setNotice(null);
          }}
        >
          {t("history.new")}
        </Button>
        <Button
          size="small"
          appearance="subtle"
          disabled={conversationList.length === 0}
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

      {conversationList.length === 0 ? (
        <div className={styles.empty}>{t("history.empty")}</div>
      ) : (
        conversationList.map((item) => (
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
