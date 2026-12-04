import React, { useCallback, useState } from "react";
import { Badge, Button, MessageBar, MessageBarBody, makeStyles, tokens } from "@fluentui/react-components";
import type { TransactionState } from "@word-agent/protocol";
import { t } from "../i18n/index.js";
import type { OperationLogEntry } from "../state/store.js";
import { redoDocument, undoDocument } from "../office/undo.js";
import { compareDocumentIdentity, planRestore, restoreWithBackup } from "../office/restoreWithBackup.js";
import { restoreSnapshotAsCopy } from "../office/snapshot.js";
import { loadGatewayToken, loadSettings } from "../state/settings.js";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "4px" },
  title: { fontSize: "11px", opacity: 0.7 },
  row: {
    display: "flex",
    gap: "6px",
    alignItems: "center",
    flexWrap: "wrap",
    fontSize: "11px",
    padding: "4px 6px",
    borderRadius: "4px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  tx: { fontFamily: "Consolas, monospace", opacity: 0.8 },
  empty: { fontSize: "12px", opacity: 0.7 },
  hint: { fontSize: "11px", opacity: 0.7 },
  verifyFailed: { fontSize: "11px", color: tokens.colorPaletteRedForeground1 },
  warnList: { flexBasis: "100%", fontSize: "11px", color: tokens.colorPaletteDarkOrangeForeground1, lineHeight: 1.5 },
});

/**
 * 事务状态 → 颜色。
 *
 * 必须**覆盖全部 12 个状态**。之前只写了 5 个、类型是 `Record<string, …>`，
 * 于是另外 7 个（Created / Validated / Prepared / Executing / PartiallyApplied /
 * Verified / RollbackPending）既不报错也没有样式，直接以英文枚举渲染——
 * 用户在中文界面里看到 "PartiallyApplied" 这样的词。
 *
 * 用 `Record<TransactionState, …>` 而不是 `Record<string, …>`：
 * 以后协议里新增状态时，这里会直接编译失败，逼着人补上。
 */
const STATE_COLOR: Record<TransactionState, "success" | "danger" | "warning" | "informative"> = {
  Created: "informative",
  Validated: "informative",
  Prepared: "informative",
  Executing: "informative",
  PartiallyApplied: "warning",
  Verified: "success",
  Committed: "success",
  Failed: "danger",
  RollbackPending: "warning",
  RolledBack: "warning",
  Unknown: "warning",
  Reconciling: "warning",
};

/** 状态标签：协议里是英文枚举，用户看的是中文。 */
const STATE_LABEL: Record<TransactionState, string> = {
  Created: "state.Created",
  Validated: "state.Validated",
  Prepared: "state.Prepared",
  Executing: "state.Executing",
  PartiallyApplied: "state.PartiallyApplied",
  Verified: "state.Verified",
  Committed: "state.Committed",
  Failed: "state.Failed",
  RollbackPending: "state.RollbackPending",
  RolledBack: "state.RolledBack",
  Unknown: "state.Unknown",
  Reconciling: "state.Reconciling",
};

export interface OperationLogProps {
  entries: OperationLogEntry[];
  /** 是否显示组件自己的「操作记录」标题；外层折叠栏用 summary 时可关掉。 */
  showTitle?: boolean;
  /** 当前 Word 是否支持 Document.undo/redo（WordApiDesktop 1.4）。 */
  undoAvailable: boolean;
  onUndo?: (txId: string) => void;
  onRedo?: (txId: string) => void;
  /** 撤销成功后通知外部刷新会话版本。 */
  onAfterUndoRedo?: (kind: "undo" | "redo") => void;
  /**
   * 从快照恢复正文后通知外部重建索引。
   *
   * 必须重建：正文被整体替换后，所有 anchorId 全部失效；
   * 不重建的话下一轮对话还在用旧映射，越改越偏。
   */
  onAfterRestore?: () => void;
  /**
   * 当前文档标识。
   *
   * 恢复前必须核对：历史会话里的快照属于**当时**那份文档，
   * 而用户现在很可能已经打开了另一份。没有它就无法判断"能不能整体替换"。
   */
  currentDocumentId?: string | null;
}

/**
 * 操作记录。
 * 只展示"事务级"状态，不展示每一步的细节——步骤细节在 Tool Trace 里，
 * 两个列表职责重叠会让用户在窄侧栏里失去定位能力。
 *
 * 撤销按钮的语义是"撤销这份计划里的 steps 步"：Word 的 undo(times) 是按**操作数**
 * 回退，而一份计划可能有十几步，所以按钮上显示的是该事务记录的操作数，
 * 用户看到的和实际回退的量才对得上。
 */
export function OperationLog({
  entries,
  showTitle = true,
  undoAvailable,
  onUndo,
  onRedo,
  onAfterUndoRedo,
  onAfterRestore,
  currentDocumentId = null,
}: OperationLogProps): React.ReactElement {
  const styles = useStyles();
  const [busy, setBusy] = useState(false);
  const [notice, setNotice] = useState<{ kind: "success" | "warning" | "error"; text: string } | null>(null);

  const run = useCallback(
    async (kind: "undo" | "redo", entry: OperationLogEntry) => {
      if (busy || !undoAvailable || !entry.undoAvailable || entry.undoSteps === 0) return;

      /*
       * 撤销前必须核对文档身份。
       *
       * 撤销走的是 **Word 的撤销栈**，而撤销栈是"当前文档"的。
       * 在文档 B 里点开文档 A 的历史记录、按 A 的步数回退 B 的撤销栈，
       * 退掉的就是用户自己在 B 里的编辑——而界面上写的是"已撤销 N 步"。
       *
       * 身份不明时也拒绝（fail-closed）：宁可让用户回 Word 里手动按 Ctrl+Z，
       * 也不能在不确定的文档上退别人的撤销栈。
       */
      const identity = compareDocumentIdentity(entry.documentId ?? null, currentDocumentId);
      if (identity !== "same") {
        setNotice({
          kind: "warning",
          text: t(identity === "different" ? "log.undoWrongDocument" : "log.undoUnknownDocument", {
            expected: entry.documentId ?? "—",
            current: currentDocumentId ?? "—",
          }),
        });
        return;
      }

      setBusy(true);
      setNotice(null);
      /*
       * 撤销按"写入次数"退，不是按"操作数"。
       *
       * 一个 format_text 带 12 个锚点 = 1 个操作、12 次 Word.run 写入。
       * 用 operationCount 退只会退掉最后一段，剩下 11 段留在文档里——
       * 而用户以为已经全部撤回。
       */
      const steps = Math.max(1, entry.undoSteps ?? entry.operationCount);
      try {
        const result = kind === "undo" ? await undoDocument(steps) : await redoDocument(steps);
        if (result.ok) {
          /*
           * truncated = 实际退的步数少于请求的步数（中途撤销栈见底）。
           * 这时候如果说"已撤销 12 步"（请求的是 20 步），用户会以为整份计划都退回去了。
           */
          setNotice({
            kind: result.truncated ? "warning" : "success",
            text: result.truncated
              ? t("log.undoPartial", { done: result.times, requested: result.requested })
              : t(kind === "undo" ? "log.undoDone" : "log.redoDone", { n: result.times }),
          });
          if (kind === "undo") onUndo?.(entry.txId);
          else onRedo?.(entry.txId);
          onAfterUndoRedo?.(kind);
        } else {
          // Word 返回 false 不是异常：说明没有可回退的内容，必须如实说明。
          setNotice({ kind: "warning", text: t(kind === "undo" ? "log.undoNothing" : "log.redoNothing") });
        }
      } catch (error) {
        setNotice({
          kind: "error",
          text: t(kind === "undo" ? "log.undoFailed" : "log.redoFailed", { message: (error as Error).message }),
        });
      } finally {
        setBusy(false);
      }
    },
    [busy, currentDocumentId, onAfterUndoRedo, onRedo, onUndo, undoAvailable],
  );

  /**
   * 从快照恢复。
   *
   * 与撤销的区别：撤销依赖 Word 的撤销栈（关掉 Word 就没了），
   * 而快照存在 Gateway 上，跨会话有效。这是失败后的最后一道兜底。
   *
   * 恢复是**破坏性的**（整体替换正文），所以必须让用户确认。
   */
  const restore = useCallback(
    async (entry: OperationLogEntry) => {
      if (busy || !entry.snapshotId) return;

      /*
       * 先判断"能不能整体替换"，再问用户。
       *
       * 顺序很重要：如果先弹"将整体替换正文"的确认框，用户点了"确定"，
       * 而实际上这份快照属于另一份文档——那个"确定"是在错误前提下给出的。
       * 所以身份核对必须发生在任何确认之前。
       */
      const plan = planRestore({
        snapshotDocumentId: entry.snapshotDocumentId ?? null,
        currentDocumentId,
      });

      const confirmed = window.confirm(
        plan.mode === "copy"
          ? t("log.restoreCopyConfirm", { reason: plan.warning ?? "" })
          : t("log.restoreConfirm"),
      );
      if (!confirmed) return;

      setBusy(true);
      setNotice(null);
      try {
        const gateway = { baseUrl: loadSettings().gatewayUrl, token: loadGatewayToken() };
        // 先备份再恢复：让"恢复到执行前"本身也可以再恢复回去。
        const result = await restoreWithBackup(
          {
            gateway,
            snapshotId: entry.snapshotId,
            snapshotDocumentId: entry.snapshotDocumentId ?? null,
            currentDocumentId,
          },
          // 跨文档时恢复成独立副本：当前文档一个字节都不动。
          { restoreAsCopy: restoreSnapshotAsCopy },
        );

        setNotice({
          kind: result.mode === "copy" ? "warning" : "success",
          text:
            result.mode === "copy"
              ? t("log.restoreCopied", { chars: result.restoredChars })
              : result.backupId
                ? t("log.restoreDoneWithBackup", { chars: result.restoredChars, backupId: result.backupId.slice(0, 8) })
                : t("log.restoreDoneNoBackup", { chars: result.restoredChars, reason: result.backupError ?? "未启用" }),
        });
        /*
         * 只有真的替换了当前正文才需要重建索引。
         * 恢复成副本时当前文档没变，重建索引纯属浪费，还会让版本号无谓地跳一次。
         */
        if (result.mode === "replace") onAfterRestore?.();
      } catch (error) {
        setNotice({ kind: "error", text: t("log.restoreFailed", { message: (error as Error).message }) });
      } finally {
        setBusy(false);
      }
    },
    [busy, currentDocumentId, onAfterRestore],
  );

  if (entries.length === 0) return <div className={styles.empty}>{t("log.empty")}</div>;
  return (
    <div className={styles.root}>
      {showTitle && <span className={styles.title}>{t("log.title")}</span>}
      {entries.map((entry) => (
        <div key={entry.txId} className={styles.row}>
          <span className={styles.tx}>{entry.txId.slice(0, 10)}</span>
          <Badge size="tiny" appearance="tint" color={STATE_COLOR[entry.status] ?? "informative"}>
            {t(STATE_LABEL[entry.status] as never)}
          </Badge>
          <span>{new Date(entry.startedAt).toLocaleTimeString()}</span>
          {/*
            显示"写入次数"而不是"操作数"：撤销按钮实际退的是前者。
            两个数字不一致时（一个 format_text 带 12 个锚点 = 1 个操作、12 次写入），
            按钮旁写 1 步而实际退 12 步，用户会以为多退了。
          */}
          <span>{t("log.steps", { n: entry.undoSteps ?? entry.operationCount })}</span>
          {/*
            校验结论必须留在记录里。
            计划卡片上的那些信息只在执行后那一刻可见，关掉侧栏就没了；
            而「当时到底改对了没有」恰恰是事后最想查的事。
          */}
          {entry.verification && !entry.verification.passed && (
            <span className={styles.verifyFailed}>{t("log.verifyFailed")}</span>
          )}
          {/*
            部分写入与"写入状态未知"必须留在记录里。
            失败消息只在执行那一刻可见，而"文档里到底动过没有"是事后最需要知道的：
            把部分写入当成"什么都没发生"，用户就不会去检查文档——
            而实际上已经有几段被改了。
          */}
          {entry.partialWrite && <span className={styles.warnList}>⚠ {t("log.partialWrite")}</span>}
          {entry.writeUncertain && <span className={styles.warnList}>⚠ {t("log.writeUncertain")}</span>}
          {(entry.changedTargets ?? []).length > 0 && (
            <span className={styles.hint}>{t("log.changedTargets", { ids: (entry.changedTargets ?? []).slice(0, 6).join("、") })}</span>
          )}
          {(entry.warnings ?? []).length > 0 && (
            <div className={styles.warnList}>
              {(entry.warnings ?? []).map((warning) => (
                <div key={warning}>⚠ {warning}</div>
              ))}
            </div>
          )}
          <Button
            size="small"
            appearance="subtle"
            /*
             * 文档身份不明/不同时按钮直接禁用。
             *
             * 只靠点击后的提示是不够的：用户看到按钮可点，就会以为"这条能在本文档撤销"。
             * 禁用它 + 一句 title，才能在点之前就传达"这里撤不了"。
             */
            disabled={
              !undoAvailable ||
              !entry.undoAvailable ||
              entry.undoSteps === 0 ||
              busy ||
              compareDocumentIdentity(entry.documentId ?? null, currentDocumentId) !== "same"
            }
            title={t("log.undoPlan")}
            onClick={() => void run("undo", entry)}
          >
            {t("log.undo")}
          </Button>
          <Button
            size="small"
            appearance="subtle"
            disabled={
              !undoAvailable ||
              !entry.undoAvailable ||
              entry.undoSteps === 0 ||
              busy ||
              compareDocumentIdentity(entry.documentId ?? null, currentDocumentId) !== "same"
            }
            title={t("log.redoPlan")}
            onClick={() => void run("redo", entry)}
          >
            {t("log.redo")}
          </Button>
          {/*
            只有"确实存过快照"时才显示恢复按钮。
            撤销栈在关掉 Word 后清空，而快照不会——这是最后一道兜底。
          */}
          {entry.snapshotId && (
            <Button
              size="small"
              appearance="subtle"
              disabled={busy}
              title={t("log.restoreHint")}
              onClick={() => void restore(entry)}
            >
              {t("log.restore")}
            </Button>
          )}
        </div>
      ))}
      {notice && (
        <MessageBar intent={notice.kind}>
          <MessageBarBody>{notice.text}</MessageBarBody>
        </MessageBar>
      )}
      {!undoAvailable && <div className={styles.hint}>{t("log.undoUnavailable")}</div>}
    </div>
  );
}
