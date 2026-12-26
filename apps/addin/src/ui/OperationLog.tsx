import React from "react";
import { Badge, Button, MessageBar, MessageBarBody, makeStyles, tokens } from "@fluentui/react-components";
import type { TransactionState } from "@word-agent/protocol";
import { t } from "../i18n/index.js";
import type { OperationLogEntry } from "../state/store.js";
import { useOperationLogController, type OperationLogControllerProps } from "../controllers/operationLogController.js";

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

export interface OperationLogProps extends OperationLogControllerProps {
  entries: OperationLogEntry[];
  /** 是否显示组件自己的「操作记录」标题；外层折叠栏用 summary 时可关掉。 */
  showTitle?: boolean;
}

/**
 * 操作记录。
 * 只展示"事务级"状态，不展示每一步的细节——步骤细节在 Tool Trace 里，
 * 两个列表职责重叠会让用户在窄侧栏里失去定位能力。
 *
 * 撤销按钮的语义是"撤销这份计划里的 steps 步"：Word 的 undo(times) 是按**操作数**
 * 回退，而一份计划可能有十几步，所以按钮上显示的是该事务记录的操作数，
 * 用户看到的和实际回退的量才对得上。
 *
 * 展示组件：撤销/重做/恢复的编排（身份核对、确认框、undoDocument/redoDocument、
 * restoreWithBackup、settings token）全部在 controllers/operationLogController.ts，
 * 本文件只渲染条目与提示，并调用控制器动作。
 */
export function OperationLog(props: OperationLogProps): React.ReactElement {
  const { entries, showTitle = true, undoAvailable, ...controllerProps } = props;
  const styles = useStyles();
  const { busy, notice, canUndo, canRedo, undo, redo, restore } = useOperationLogController({
    undoAvailable,
    ...controllerProps,
  });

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
            disabled={!canUndo(entry)}
            title={t("log.undoPlan")}
            onClick={() => void undo(entry)}
          >
            {t("log.undo")}
          </Button>
          <Button
            size="small"
            appearance="subtle"
            disabled={!canRedo(entry)}
            title={t("log.redoPlan")}
            onClick={() => void redo(entry)}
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
