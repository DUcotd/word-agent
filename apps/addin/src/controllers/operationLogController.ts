/**
 * 操作记录控制器（M3）。
 *
 * 迁移前 OperationLog.tsx 自己直接调 undoDocument / redoDocument、读 settings/localStorage、
 * 调 restoreWithBackup / restoreSnapshotAsCopy、弹 window.confirm 并拼各类提示文案。
 * M3 把这些编排收敛到本文件，组件只渲染条目并调用 useOperationLogController。
 *
 * 行为保持：
 * - 撤销/重做前必须核对文档身份（fail-closed：身份不明也拒绝），文档不同/不明时按钮禁用；
 * - 撤销按"写入次数"（undoSteps ?? operationCount）退，不是按操作数；
 * - truncated（只退了一部分）必须如实说明，不能显示成完整撤销；
 * - 恢复前先 planRestore 判定能否整体替换，再让用户确认；顺序不能反；
 * - 跨文档快照只恢复成独立副本（restoreAsCopy），当前文档一个字节都不动；
 * - 恢复前先备份（restoreWithBackup 内部保证），备份失败不阻断但要如实提示；
 * - 只有 mode === "replace" 才回调 onAfterRestore 重建索引。
 */
import { useCallback, useState } from "react";
import type { OperationLogEntry } from "../state/store.js";
import { redoDocument, undoDocument } from "../office/undo.js";
import { compareDocumentIdentity, planRestore, restoreWithBackup } from "../office/restoreWithBackup.js";
import { restoreSnapshotAsCopy } from "../office/snapshot.js";
import { loadGatewayToken, loadSettings } from "../state/settings.js";
import { t } from "../i18n/index.js";

/** 操作记录里的一条瞬时提示（成功/警告/错误）。 */
export interface OperationNotice {
  kind: "success" | "warning" | "error";
  text: string;
}

/** 控制器输入：即操作记录组件中与"做什么"有关的 props（条目与标题仍由组件渲染）。 */
export interface OperationLogControllerProps {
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

/** undoDocument / redoDocument 的公共结果形状。 */
export interface UndoRedoOutcome {
  ok: boolean;
  times: number;
  requested: number;
  truncated: boolean;
}

/** restoreWithBackup 的完整结果形状（含 mode / 备份信息 / warning）。 */
export type RestoreOutcome = Awaited<ReturnType<typeof restoreWithBackup>>;

/**
 * 一轮撤销/重做应回退多少步。
 *
 * 优先用实际写入步数 undoSteps；旧记录没有该字段时退回 operationCount。
 * 至少 1 步（与迁移前一致）。
 */
export function operationUndoSteps(entry: Pick<OperationLogEntry, "undoSteps" | "operationCount">): number {
  return Math.max(1, entry.undoSteps ?? entry.operationCount);
}

/**
 * 撤销/重做前的文档身份判定。
 *
 * 撤销走的是 **Word 的撤销栈**，而撤销栈是"当前文档"的。
 * 在文档 B 里点开文档 A 的历史记录、按 A 的步数回退 B 的撤销栈，
 * 退掉的就是用户自己在 B 里的编辑——而界面上写的是"已撤销 N 步"。
 * 身份不明时也拒绝（fail-closed）：宁可让用户回 Word 里手动按 Ctrl+Z，
 * 也不能在不确定的文档上退别人的撤销栈。
 */
export function operationDocumentVerdict(
  entry: Pick<OperationLogEntry, "documentId">,
  currentDocumentId: string | null | undefined,
): ReturnType<typeof compareDocumentIdentity> {
  return compareDocumentIdentity(entry.documentId ?? null, currentDocumentId);
}

/** 某条记录当前能否撤销/重做（禁用态与动作守卫共用同一判定）。 */
export function canOperateOperation(
  entry: OperationLogEntry,
  currentDocumentId: string | null | undefined,
  undoAvailable: boolean,
  busy: boolean,
): boolean {
  return (
    undoAvailable &&
    entry.undoAvailable &&
    entry.undoSteps !== 0 &&
    !busy &&
    operationDocumentVerdict(entry, currentDocumentId) === "same"
  );
}

/** 文档身份不符/不明时给用户的提示（动作守卫用；此时按钮通常已禁用）。 */
export function identityBlockNotice(
  entry: Pick<OperationLogEntry, "documentId">,
  currentDocumentId: string | null | undefined,
): OperationNotice {
  const identity = operationDocumentVerdict(entry, currentDocumentId);
  return {
    kind: "warning",
    text: t(identity === "different" ? "log.undoWrongDocument" : "log.undoUnknownDocument", {
      expected: entry.documentId ?? "—",
      current: currentDocumentId ?? "—",
    }),
  };
}

/**
 * 把撤销/重做结果翻译成提示。
 *
 * - ok=false：Word 返回 false 不是异常，说明没有可回退的内容，必须如实说明；
 * - truncated：实际退的步数少于请求的步数（中途撤销栈见底），
 *   此时说"已撤销 12 步"（请求的是 20 步）会让用户以为整份计划都退回去了；
 * - 其余按成功提示（撤销/重做分别用不同 key）。
 */
export function undoRedoNotice(kind: "undo" | "redo", result: UndoRedoOutcome): OperationNotice {
  if (!result.ok) {
    return { kind: "warning", text: t(kind === "undo" ? "log.undoNothing" : "log.redoNothing") };
  }
  if (result.truncated) {
    return { kind: "warning", text: t("log.undoPartial", { done: result.times, requested: result.requested }) };
  }
  return {
    kind: "success",
    text: t(kind === "undo" ? "log.undoDone" : "log.redoDone", { n: result.times }),
  };
}

/** 把 restoreWithBackup 的结果翻译成提示（副本恢复是警告色，不走 onAfterRestore）。 */
export function restoreResultNotice(result: RestoreOutcome): OperationNotice {
  if (result.mode === "copy") {
    return { kind: "warning", text: t("log.restoreCopied", { chars: result.restoredChars }) };
  }
  return {
    kind: "success",
    text: result.backupId
      ? t("log.restoreDoneWithBackup", { chars: result.restoredChars, backupId: result.backupId.slice(0, 8) })
      : t("log.restoreDoneNoBackup", { chars: result.restoredChars, reason: result.backupError ?? "未启用" }),
  };
}

/** 恢复前给用户看的确认文案：跨文档/身份不明时说明"只恢复为独立副本"。 */
export function restoreConfirmationText(plan: ReturnType<typeof planRestore>): string {
  return plan.mode === "copy"
    ? t("log.restoreCopyConfirm", { reason: plan.warning ?? "" })
    : t("log.restoreConfirm");
}

/** useOperationLogController 的返回值：瞬态提示 + 动作 + 禁用判定。 */
export interface OperationLogControllerValue {
  busy: boolean;
  notice: OperationNotice | null;
  canUndo: (entry: OperationLogEntry) => boolean;
  canRedo: (entry: OperationLogEntry) => boolean;
  undo: (entry: OperationLogEntry) => Promise<void>;
  redo: (entry: OperationLogEntry) => Promise<void>;
  restore: (entry: OperationLogEntry) => Promise<void>;
}

/**
 * 操作记录的 React 控制器。
 *
 * 组件只负责渲染条目与按钮：按钮 disabled 直接取 canUndo/canRedo，
 * 点击调用 undo/redo/restore，提示读取 notice。
 */
export function useOperationLogController(props: OperationLogControllerProps): OperationLogControllerValue {
  const { undoAvailable, onUndo, onRedo, onAfterUndoRedo, onAfterRestore, currentDocumentId = null } = props;
  const [busy, setBusy] = useState(false);
  const [notice, setNotice] = useState<OperationNotice | null>(null);

  const run = useCallback(
    async (kind: "undo" | "redo", entry: OperationLogEntry) => {
      if (busy || !undoAvailable || !entry.undoAvailable || entry.undoSteps === 0) return;

      const identity = operationDocumentVerdict(entry, currentDocumentId);
      if (identity !== "same") {
        setNotice(identityBlockNotice(entry, currentDocumentId));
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
      const steps = operationUndoSteps(entry);
      try {
        const result = kind === "undo" ? await undoDocument(steps) : await redoDocument(steps);
        setNotice(undoRedoNotice(kind, result));
        if (result.ok) {
          if (kind === "undo") onUndo?.(entry.txId);
          else onRedo?.(entry.txId);
          onAfterUndoRedo?.(kind);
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

      const confirmed = window.confirm(restoreConfirmationText(plan));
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

        setNotice(restoreResultNotice(result));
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

  const canUndo = useCallback(
    (entry: OperationLogEntry) => canOperateOperation(entry, currentDocumentId, undoAvailable, busy),
    [busy, currentDocumentId, undoAvailable],
  );
  const canRedo = useCallback(
    (entry: OperationLogEntry) => canOperateOperation(entry, currentDocumentId, undoAvailable, busy),
    [busy, currentDocumentId, undoAvailable],
  );
  const undo = useCallback((entry: OperationLogEntry) => run("undo", entry), [run]);
  const redo = useCallback((entry: OperationLogEntry) => run("redo", entry), [run]);

  return { busy, notice, canUndo, canRedo, undo, redo, restore };
}
