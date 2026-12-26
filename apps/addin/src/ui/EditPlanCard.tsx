import React, { useCallback, useMemo, useRef, useState } from "react";
import {
  Badge,
  Button,
  Card,
  Divider,
  MessageBar,
  MessageBarBody,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import type { EditPlan, Operation, VerificationResult } from "@word-agent/protocol";
import { approvePlan, targetAnchorIdsOf } from "@word-agent/engine";
import { t } from "../i18n/index.js";
import { useAppStore } from "../state/store.js";
import { DiffView } from "./DiffView.js";
import { buildLocalizedPlanDiff, describePlanImpact } from "./planMessages.js";
import { executePlan } from "../agent/planExecutor.js";
import { undoDocument } from "../office/undo.js";
import { loadBridgeToken, loadBridgeUrl, loadGatewayToken, loadPdfToken, loadPdfUrl } from "../state/settings.js";
import { appendOperation } from "../state/sessionStore.js";
import type { ToolExecutionContext } from "../agent/toolExecutor.js";
import { validateChatPlan, type DocumentTurn } from "../agent/documentChat.js";
import type { SelectionTarget } from "../office/selectionTarget.js";

const useStyles = makeStyles({
  /*
   * 计划卡限制在一个可视区域内：标题和操作按钮固定，真正长的操作清单/对照在中间滚动。
   * 否则用户点了「批准并执行」后，焦点会把底部按钮滚进视野，卡片顶部反而被裁掉。
   */
  card: { display: "flex", flexDirection: "column", gap: "6px", padding: "10px", maxHeight: "52vh", minHeight: 0, overflow: "hidden", boxSizing: "border-box" },
  headerRow: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap", flexShrink: 0 },
  scrollBody: { display: "flex", flexDirection: "column", gap: "6px", minHeight: 0, overflowY: "auto", overflowX: "hidden", paddingRight: "2px" },
  row: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap" },
  label: { fontSize: "11px", opacity: 0.7, minWidth: "56px" },
  value: { fontSize: "12px", wordBreak: "break-word" },
  ops: { display: "flex", flexDirection: "column", gap: "4px", margin: 0, paddingLeft: "18px", fontSize: "12px" },
  actions: { display: "flex", gap: "6px", flexWrap: "wrap", flexShrink: 0, position: "sticky", bottom: 0, background: tokens.colorNeutralBackground1, paddingTop: "6px", zIndex: 1 },
  hint: { fontSize: "11px", opacity: 0.7 },
  result: { marginTop: "4px", maxHeight: "18vh", flexShrink: 0, overflowY: "auto", overflowWrap: "anywhere" },
  verifyFailed: { marginTop: "6px", fontSize: "12px", color: tokens.colorPaletteRedForeground1, lineHeight: 1.6 },
  warnList: { marginTop: "6px", fontSize: "12px", color: tokens.colorPaletteDarkOrangeForeground1, lineHeight: 1.6 },
});

const RISK_COLOR: Record<EditPlan["riskLevel"], "success" | "warning" | "danger"> = {
  low: "success",
  medium: "warning",
  high: "danger",
};

const RISK_LABEL: Record<EditPlan["riskLevel"], "plan.risk.low" | "plan.risk.medium" | "plan.risk.high"> = {
  low: "plan.risk.low",
  medium: "plan.risk.medium",
  high: "plan.risk.high",
};

const EXECUTION_PLAN_STATUS = {
  idle: "rolled_back",
  running: "executing",
  done: "verified",
  failed: "failed",
} as const;

/** 操作参数摘要：只显示前 3 个键，避免卡片在 320px 宽度下被撑爆。 */
export function summarizeArguments(args: Record<string, unknown>, maxKeys = 3): string {
  const entries = Object.entries(args).slice(0, maxKeys);
  const rendered = entries.map(([key, value]) => {
    const text = typeof value === "string" ? value : JSON.stringify(value);
    const trimmed = text.length > 40 ? `${text.slice(0, 40)}…` : text;
    return `${key}=${trimmed}`;
  });
  const rest = Object.keys(args).length - entries.length;
  return rest > 0 ? `${rendered.join(", ")} …(+${rest})` : rendered.join(", ");
}

/**
 * 预计影响：按**受影响的段落数**统计，而不是操作数。
 * 纯逻辑在 @word-agent/engine 的 planImpact；界面走 ./planMessages.ts 的 i18n 绑定。
 */
export { describeImpact } from "@word-agent/engine";

/**
 * EditPlan 卡片。
 *
 * 批准按钮的可用性由 plan.status 与 planHash 决定：只有 proposed/draft 可批准，
 * 且批准时记录的是**当前** planHash——计划内容一变，哈希就变，旧授权自动失效。
 */
export interface EditPlanCardProps {
  plan: EditPlan;
  /** Agent 模式下任务范围授权是否已生效。 */
  scopeActive?: boolean;
  /** 用户点击"授权本任务"。 */
  onAuthorizeTask?: () => void;
  /** 用户收回授权。 */
  onRevokeTask?: () => void;
  /** Agent 模式下的任务范围授权；交给策略引擎判定是否越界。 */
  scope?: import("@word-agent/protocol").ScopeAuthorization | null;
  /** 当前 Word 是否支持程序化撤销（WordApiDesktop 1.4）。 */
  undoAvailable?: boolean;
  /** 撤销完成后的回调：调用方据此刷新会话版本。 */
  onAfterUndo?: () => void;
  /** 执行完成（文档已变）后回调：调用方据此重建快照与索引。 */
  onDocumentChanged?: () => void;
  previewDocument?: DocumentTurn;
  readDocument?: () => Promise<DocumentTurn>;
  selection?: SelectionTarget | null;
}

/**
 * EditPlan 卡片。
 *
 * 批准按钮的可用性由 plan.status 与 planHash 决定：只有 proposed/draft 可批准，
 * 且批准时记录的是**当前** planHash——计划内容一变，哈希就变，旧授权自动失效。
 */

/**
 * 把逐条操作的校验结果汇总成一份。
 *
 * 为什么要汇总而不是只取第一条：用户想知道的是「这份计划整体改对了没有」，
 * 而失败的检查项可能散落在不同操作里。
 */
function aggregateVerification(
  results: ReadonlyArray<{ verification?: VerificationResult }>,
): VerificationResult | null {
  const withVerification = results.filter((item) => item.verification);
  if (withVerification.length === 0) return null;
  return {
    passed: withVerification.every((item) => item.verification!.passed),
    // 沿用第一条的级别：同一份计划里的操作通常用同一种校验方式。
    level: withVerification[0]!.verification!.level,
    checks: withVerification.flatMap((item) => item.verification!.checks),
    warnings: withVerification.flatMap((item) => item.verification!.warnings),
    rollbackRecommended: withVerification.some((item) => item.verification!.rollbackRecommended),
  };
}
export function EditPlanCard(props: EditPlanCardProps): React.ReactElement {
  const { plan, scopeActive = false, scope = null, onAuthorizeTask, onRevokeTask, onDocumentChanged, previewDocument, readDocument, selection } = props;
  const styles = useStyles();
  const { state, dispatch } = useAppStore();
  const approved = state.approvedPlanHash === plan.planHash;
  const approvable = (plan.status === "proposed" || plan.status === "draft") && !approved;
  const [executing, setExecuting] = useState(false);
  const running = useRef(false);
  const [undoing, setUndoing] = useState(false);
  const execution = state.planExecution;
  let displayedStatus = plan.status;
  if (approved) {
    displayedStatus = execution ? EXECUTION_PLAN_STATUS[execution.status] : "approved";
    if (execution?.status === "failed" && execution.undoSteps === 0) displayedStatus = "unknown";
  }
  /**
   * 撤销可用性由外部探测结果决定（WordApiDesktop 1.4）。
   * 这里接受 prop 而不是自己探测：探测需要碰 Word 对象模型，
   * 每张卡片各探一次既慢又浪费。
   */
  const undoAvailable = props.undoAvailable === true;

  /**
   * 批准并立即执行。
   *
   * 为什么批准与执行在同一个动作里：拆成两步会让用户以为"批准=已经改了"，
   * 而实际上还需要再点一次。合并后语义明确：点下去就真的改，改完如实报告。
   *
   * 执行前必须重新生成授权计划（approvePlan），因为 planHash 是授权的载体；
   * 直接拿 pendingPlan 执行会因为没有 authorization 而被拒绝。
   *
   * 注意执行后**不清空** pendingPlan：卡片上要显示执行结果与撤销入口，
   * 立刻清掉会让"改了几处、能不能撤回"这些信息一闪而过。清空由用户点"拒绝"触发。
   */
  const runPlan = useCallback(
    async (mode: "execute" | "dryRun", confirmedOperationIds?: readonly string[]) => {
    if (running.current || state.busy) return;
    running.current = true;
    setExecuting(true);
    dispatch({ type: "plan/execution", patch: { status: "running" } });
    try {
      const authorized = approvePlan(plan);
      // 批准/试运行开始后，上一轮遗留的提示条不再占位置。
      dispatch({ type: "banner/set", banner: null });
      if (mode === "execute") dispatch({ type: "plan/approve", planHash: authorized.planHash });

      const gatewayToken = loadGatewayToken().trim();
      const ctx: ToolExecutionContext = {
        sessionTracker: previewDocument?.tracker ?? state.sessionTracker!,
        host: state.host!,
        capabilities: state.capabilityMatrix,
        index: previewDocument?.index ?? state.documentIndex,
        selection,
        writeAllowed: true,
        // 与 ChatPanel 保持一致：计划执行也可能调用依赖本地服务的工具。
        bridge: { baseUrl: loadBridgeUrl(), token: loadBridgeToken() },
        pdfAnalyzer: { baseUrl: loadPdfUrl(), token: loadPdfToken() },
        // Agent 模式下把任务范围授权交给策略引擎，让它判定每一步是否越界。
        scope: scope ?? null,
        // 快照存在 Gateway 侧（它有文件系统）。执行前拍一份，失败时可回滚。
        snapshot: gatewayToken ? { baseUrl: state.settings.gatewayUrl, token: gatewayToken } : null,
        /*
         * 计划生成时的文档指纹。
         *
         * 本地服务会在写入**之前**核对它：预览与写入之间用户改过文档时，
         * 段落下标已经偏移，按旧下标写下去就是改错地方——
         * 而读回校验看的是刚写进去的内容，所以还会"通过"。
         */
        expectedFingerprint: authorized.expectedCurrentVersion,
        // 隐私开关：用户在设置里关掉「持久化快照」时，这里必须真的不写盘。
        persistSnapshots: state.settings.persistSnapshots,
      };

      const startedAt = new Date().toISOString();
      const result = await executePlan(authorized, ctx, {
        dryRun: mode === "dryRun",
        beforeWrite: readDocument ? async () => validateChatPlan(authorized, await readDocument(), selection ?? null) : undefined,
        ...(confirmedOperationIds ? { confirmedOperationIds } : {}),
      });

      /*
       * 高风险操作需要**单独确认**（PolicyEngine 对 delete_range 的判定）。
       *
       * 这一步必须在"写操作记录"之前返回：此时一个字节都没写，
       * 记一条操作记录会让用户以为改过了。确认后带 confirmedOperationIds 重跑同一条路径，
       * 走的是完全相同的校验与执行代码——不给"确认过的计划"开任何后门。
       */
      if (result.requiresConfirmation && result.requiresConfirmation.length > 0) {
        const lines = result.requiresConfirmation.map((item) =>
          t("plan.highRiskItem", { tool: item.tool, targets: item.targets.join("、") }),
        );
        const ok = window.confirm(t("plan.highRiskConfirm", { count: result.requiresConfirmation.length, items: lines.join("\n") }));
        if (ok) {
          running.current = false;
          setExecuting(false);
          dispatch({ type: "plan/execution", patch: { status: "running", message: t("plan.highRiskConfirmed") } });
          await runPlan("execute", result.requiresConfirmation.map((item) => item.operationId));
        } else {
          dispatch({
            type: "plan/execution",
            patch: { status: "failed", message: t("plan.highRiskCancelled") },
          });
        }
        return;
      }
      const counts = result.results.flatMap((item) => item.changeCounts ? [item.changeCounts] : []);
      const changed = counts.reduce((total, item) => total + item.changed, 0);
      const already = counts.reduce((total, item) => total + item.already, 0);

      /*
       * 「改了一部分」「写入状态未知」必须从**每一笔**结果里汇出来。
       *
       * 汇总层（mergeOutcomes）现在会把批量写入的明细带回来，
       * 这里再把它落进操作记录与执行结果——否则失败消息一消失，
       * 用户就再也无法知道文档里到底动过没有。
       */
      const partialWrite = result.results.some((item) => item.partial === true);
      const writeUncertain = result.results.some((item) => item.writeUncertain === true);
      const changedTargets = [...new Set(result.results.flatMap((item) => item.changedTargets ?? []))];
      dispatch({
        type: "plan/execution",
        patch: {
          status: result.ok ? "done" : "failed",
          message: result.ok && mode === "execute" && counts.length > 0 && changed === 0 ? t("plan.alreadyVerified") : result.message,
          appliedCount: !result.ok && result.undoSteps === 0 ? undefined : result.applied,
          undoSteps: result.undoSteps,
          /*
           * 把逐条操作的「成功了但你需要知道」带进执行结果。
           *
           * 计划级 message 只说"5 个操作全部成功"，而其中某个的上标
           * 可能因为与下标互斥被忽略了、某处文本读回不符。
           * 这些细节不显示，用户就没有任何理由去检查文档。
           */
          warnings: result.results.flatMap((item) =>
            (item.warnings ?? []).map((warning) => `${item.tool}：${warning}`),
          )
            .concat(result.ok && counts.length > 0 ? [t(mode === "dryRun" ? "plan.previewCounts" : "plan.changeCounts", { changed, already })] : [])
            // 部分写入与状态未知是"失败了但你得去看看"，比成功提示更需要被看见。
            .concat(!result.ok && partialWrite ? [t("log.partialWrite")] : [])
            .concat(!result.ok && writeUncertain ? [t("log.writeUncertain")] : []),
          verificationFailures: result.results.flatMap((item) =>
            item.verification && !item.verification.passed
              ? item.verification.checks
                  .filter((check) => !check.passed)
                  .map(
                    (check) =>
                      `${item.tool}: ${check.name} expected=${JSON.stringify(check.expected)} actual=${JSON.stringify(check.actual)}`,
                  )
              : [],
          ),
        },
      });

      /*
       * 试运行到此为止。
       *
       * 不能记操作日志、不能推进会话版本、不能重建索引——
       * 那三件事都建立在"文档真的被改了"这个前提上。
       * 试运行一个字节都没写，做了反而会把状态搞乱。
       */
      if (mode === "dryRun" || (result.ok && result.applied === 0)) return;

      /*
       * 写入操作记录。
       *
       * 之前没有任何代码 dispatch log/add，导致"操作记录"面板永远是空的、
       * 撤销按钮永远不出现——用户既看不到改过什么，也无法一键回退。
       *
       * 关键点：**失败也要记录**。部分成功的计划最需要撤销，
       * 如果只在成功时记录，恰恰把最该能回退的情况漏掉了。
       * operationCount 用实际应用数（result.applied），撤销时按这个数回退才准确。
       */
      dispatch({
        type: "log/add",
        entry: {
          txId: `tx_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
          planId: plan.planId,
          status: result.ok ? "Committed" : result.applied > 0 ? "Reconciling" : "Failed",
          startedAt,
          finishedAt: new Date().toISOString(),
          operationCount: Math.max(1, result.applied),
          // 撤销按"写入次数"退，不是按"操作数"。一个 format_text 带 12 个锚点
          // 是一个操作、十二次写入；按操作数退只会退掉最后一段。
          undoSteps: result.undoSteps ?? Math.max(1, result.applied),
          undoAvailable: result.applied > 0 && result.undoSteps !== 0,
          // 失败时带上快照 ID：OperationLog 据此显示"恢复到执行前"。
          // 没有快照就不传——显示一个点了没用的按钮比不显示更糟。
          ...(result.snapshotId ? { snapshotId: result.snapshotId } : {}),
          // 撤销与恢复都必须知道"这是在哪个文档、哪个版本上发生的"。
          documentId: ctx.sessionTracker.current.officeDocumentId,
          documentVersion: ctx.sessionTracker.current.observedVersion,
          // 快照属于**执行时的这份文档**：恢复前必须核对，否则会用 A 的正文覆盖 B。
          ...(result.snapshotId ? { snapshotDocumentId: ctx.sessionTracker.current.officeDocumentId } : {}),
          /*
           * 校验结论与 warnings 也要进操作记录。
           *
           * 计划卡片上的这些信息只在执行后那一刻可见；关掉侧栏就没了。
           * 而「当时到底改对了没有」是事后最想查的事。
           */
          ...(aggregateVerification(result.results) ? { verification: aggregateVerification(result.results)! } : {}),
          ...(result.results.some((item) => (item.warnings ?? []).length > 0)
            ? { warnings: result.results.flatMap((item) => (item.warnings ?? []).map((w) => `${item.tool}: ${w}`)) }
            : {}),
          ...(partialWrite ? { partialWrite: true } : {}),
          ...(writeUncertain ? { writeUncertain: true } : {}),
          ...(changedTargets.length > 0 ? { changedTargets } : {}),
        },
      });

      /*
       * 操作记录落库。
       *
       * 它是用户事后唯一的回溯依据——"那次改格式到底改对了没有"只有这里能回答。
       * 之前只 dispatch 到内存，关掉侧栏就没了。
       *
       * 落库失败不阻断：记录丢了不该让用户以为这次修改失败了。
       */
      if (state.conversationId) {
        await appendOperation({
          sessionId: state.conversationId,
          operation: {
            txId: `tx_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`,
            planId: plan.planId,
            status: result.ok ? "Committed" : result.applied > 0 ? "Reconciling" : "Failed",
            startedAt,
            finishedAt: new Date().toISOString(),
            operationCount: Math.max(1, result.applied),
            ...(result.undoSteps !== undefined ? { undoSteps: result.undoSteps } : {}),
            ...(result.snapshotId ? { snapshotId: result.snapshotId } : {}),
            ...(result.snapshotId ? { snapshotDocumentId: ctx.sessionTracker.current.officeDocumentId } : {}),
            documentId: ctx.sessionTracker.current.officeDocumentId,
            documentVersion: ctx.sessionTracker.current.observedVersion,
            ...(result.results.some((item) => (item.warnings ?? []).length > 0)
              ? { warnings: result.results.flatMap((item) => (item.warnings ?? []).map((w) => `${item.tool}: ${w}`)) }
              : {}),
            ...(aggregateVerification(result.results)
              ? { verificationPassed: aggregateVerification(result.results)!.passed }
              : {}),
            ...(partialWrite ? { partialWrite: true } : {}),
            ...(writeUncertain ? { writeUncertain: true } : {}),
            ...(changedTargets.length > 0 ? { changedTargets } : {}),
          },
        }).catch(() => undefined);
      }

      // 执行后刷新会话版本，让"自身修改"被正确吸收，而不是被当成外部改动。
      if (result.ok) ctx.sessionTracker.commitOwnChange();
      dispatch({ type: "session/set", session: ctx.sessionTracker.current });

      /*
       * 文档已变 → 索引必须重建。
       *
       * anchorId 编码的是段落下标；删一段或插一段之后，后面所有锚点都会偏移。
       * 不重建的话，模型下一轮仍按旧映射定位，会改到相邻段落——
       * 而且读回校验用的也是旧文本，看起来还是"成功"。
       * 这是本项目最隐蔽的一类错误，所以只要有写入就无条件重建。
       */
      if (result.applied > 0) onDocumentChanged?.();
    } catch (error) {
      dispatch({
        type: "plan/execution",
        patch: { status: "failed", message: (error as Error).message },
      });
    } finally {
      running.current = false;
      setExecuting(false);
    }
    },
    [dispatch, onDocumentChanged, plan, previewDocument, readDocument, selection, scope, state.busy, state.capabilityMatrix, state.documentIndex, state.host, state.sessionTracker, state.settings],
  );

  /**
   * 撤销本次执行。
   *
   * 回退步数取**实际产生的撤销步数**（`execution.undoSteps`），不是写操作数。
   *
   * 为什么不能按写操作数：一个 `format_text` 带 12 个锚点是 1 个操作、
   * 12 次 `Word.run` 写入。按 1 步撤销只会退掉最后一段，
   * 剩下 11 段留在文档里，而用户看到"已撤销 1 步"会以为已经全部撤回。
   *
   * 同样不能用 operations.length：只读操作没有产生撤销记录，
   * 把它们算进去会多撤一步，把用户上一次自己的编辑也吃掉。
   */
  const undoLastPlan = useCallback(async () => {
    if (undoing) return;
    setUndoing(true);
    try {
      const steps = Math.max(
        1,
        execution?.undoSteps ?? plan.operations.filter((op) => op.mutating).length,
      );
      const result = await undoDocument(steps);
      /*
       * 只退了一部分时（truncated）不能显示"已撤销 N 步"——
       * 那会让人以为整份计划都退回去了。
       */
      const patch =
        result.ok && result.truncated
          ? { status: "done" as const, message: t("log.undoPartial", { done: result.times, requested: result.requested }) }
          : result.ok
            ? { status: "idle" as const, message: t("log.undoDone", { n: result.times }) }
            : { status: "done" as const, message: t("log.undoNothing") };
      dispatch({ type: "plan/execution", patch });
      props.onAfterUndo?.();
    } catch (error) {
      dispatch({ type: "plan/execution", patch: { status: "failed", message: t("log.undoFailed", { message: (error as Error).message }) } });
    } finally {
      setUndoing(false);
    }
  }, [dispatch, execution?.undoSteps, plan.operations, props, undoing]);

  /*
   * 三种情况必须分开说：
   * - 已知且为空   → 「无」（真的没有保护区）
   * - 已知且有内容 → 列出类型
   * - 未知         → 「无法确认」——绝不能显示成「无」，
   *                  那会让用户以为这份文档不需要保护，从而放心批准。
   */
  const protectedText = useMemo(() => {
    if (!plan.protectedRegionsKnown) return t("plan.protectedUnknown");
    if (plan.protectedRegions.length === 0) return t("common.none");
    return [...new Set(plan.protectedRegions.map((r) => r.type === "references" ? t("plan.references") : r.type))].join("、");
  }, [plan.protectedRegions, plan.protectedRegionsKnown]);

  const beforeAfter = useMemo(
    () =>
      buildLocalizedPlanDiff(
        plan.operations.map((op) => ({ tool: op.tool, arguments: op.arguments as Record<string, unknown> })),
        previewDocument?.index ?? state.documentIndex,
        selection?.text,
      ),
    [plan.operations, previewDocument, selection, state.documentIndex],
  );
  const targets = useMemo(() => {
    if (!previewDocument || selection) return [];
    const ids = new Set(plan.operations.flatMap((operation) => targetAnchorIdsOf(operation.arguments)));
    return [...ids].flatMap((id) => {
      const node = previewDocument.index.getNode(id);
      return node?.text.trim() ? [{ id, text: node.text.trim() }] : [];
    });
  }, [plan.operations, previewDocument, selection]);

  return (
    <Card className={styles.card} appearance="outline">
      <div className={styles.headerRow}>
        <Text weight="semibold" size={200}>
          {t("plan.title")}
        </Text>
        <Badge appearance="tint" color={RISK_COLOR[plan.riskLevel]}>
          {t("plan.risk")}: {t(RISK_LABEL[plan.riskLevel])}
        </Badge>
        {/* 协议里是英文枚举（proposed / rolled_back…），用户看的是中文。 */}
        <Badge appearance="outline">{t(`planStatus.${displayedStatus}`)}</Badge>
        <Button
          size="small"
          appearance="transparent"
          aria-label={t("common.close")}
          disabled={executing}
          onClick={() => dispatch({ type: "plan/clear" })}
        >
          ×
        </Button>
      </div>

      <div className={styles.scrollBody}>
        <div className={styles.row}>
          <span className={styles.label}>{t("plan.intent")}</span>
        <span className={styles.value}>{plan.intent}</span>
      </div>

      <div className={styles.row}>
        <span className={styles.label}>{t("plan.operations")}</span>
        <span className={styles.value}>{plan.operations.length}</span>
      </div>
      <ul className={styles.ops}>
        {plan.operations.map((op) => (
          <li key={op.operationId}>
            <strong>{op.tool}</strong>
            {op.mutating && <Badge size="tiny" appearance="tint" color="warning">{t("plan.writeBadge")}</Badge>} {op.description}
            <div className={styles.hint}>{summarizeArguments(op.arguments)}</div>
          </li>
        ))}
      </ul>

      <div className={styles.row}>
        <span className={styles.label}>{t("plan.protected")}</span>
        <span className={styles.value}>{protectedText}</span>
      </div>
      <div className={styles.row}>
        <span className={styles.label}>{t("plan.impact")}</span>
        <span className={styles.value}>{describePlanImpact(plan.operations)}</span>
      </div>
      {targets.length > 0 && (
        <details>
          <summary>{t("plan.targetParagraphs", { n: targets.length })}</summary>
          <ul className={styles.ops}>
            {targets.slice(0, 8).map(({ id, text }) => (
              <li key={id}>{text.length > 100 ? `${text.slice(0, 100)}…` : text}</li>
            ))}
          </ul>
          {targets.length > 8 && <div className={styles.hint}>{t("plan.targetSample", { shown: 8 })}</div>}
        </details>
      )}

      {beforeAfter && (
        <>
          <Divider />
          <DiffView before={beforeAfter.before} after={beforeAfter.after} />
        </>
      )}

      </div>

      <div className={styles.actions}>
        <Button
          size="small"
          appearance="primary"
          disabled={!approvable || executing || state.busy}
          onClick={() => void runPlan("execute")}
        >
          {executing ? t("plan.executing") : t("plan.approve")}
        </Button>
        {/*
          试运行：所有写工具都支持 dryRun，走同一条代码路径但停在写入之前。
          用户在点"批准"之前能看到"会改成什么样"，而不是只看到"改 12 个段落"。
        */}
        <Button
          size="small"
          appearance="secondary"
          disabled={!approvable || executing || state.busy}
          title={t("plan.dryRunHint")}
          onClick={() => void runPlan("dryRun")}
        >
          {t("plan.dryRun")}
        </Button>
        <Button size="small" appearance="secondary" disabled={executing || state.busy} onClick={() => dispatch({ type: "plan/clear" })}>
          {t("plan.reject")}
        </Button>
        {/*
          任务授权入口只在自主模式下出现，且必须由用户显式点击。
          它解决的问题：自主模式下每一轮都弹计划卡片，用户被迫反复点"批准"，
          "自主"名不副实。授权后同任务内的写操作直接执行，越界仍会回到这里。
        */}
        {onAuthorizeTask && !scopeActive && (
          <Button size="small" appearance="outline" onClick={onAuthorizeTask}>
            {t("plan.authorizeTask")}
          </Button>
        )}
        {onRevokeTask && scopeActive && (
          <Button size="small" appearance="subtle" onClick={onRevokeTask}>
            {t("plan.revokeTask")}
          </Button>
        )}
      </div>
      {approved && <div className={styles.hint}>{t("plan.approved", { hash: plan.planHash.slice(0, 12) })}</div>}

      {/*
        执行结果卡片里直接给出"撤销这份计划"的入口。
        用户改完之后最后悔的时刻就是"刚点完批准"——把撤销放在结果旁边，
        比让用户去下面的操作记录里找要少两步。
      */}
      {execution?.status === "done" && (execution.undoSteps ?? 0) > 0 && undoAvailable && (
        <Button size="small" appearance="subtle" onClick={() => void undoLastPlan()}>
          {t("plan.undoRun")}
        </Button>
      )}

      {/*
        执行结果必须展示在这里，而不是只写进 store。
        用户点了"批准"之后最想知道的就是"到底改了没有、改了几处、有没有失败"——
        如果这些只存在于内部状态里，用户会以为按钮没反应。
      */}
      {execution && execution.status !== "running" && (
        <MessageBar intent={execution.status === "done" ? "success" : "error"} className={styles.result}>
          <MessageBarBody>
            {execution.message}
            {typeof execution.appliedCount === "number" && (
              <span className={styles.hint}>{t("plan.appliedCount", { n: execution.appliedCount ?? 0 })}</span>
            )}
            {/*
              校验失败必须单独、醒目地说出来。
              "改了但没改对"比"没改"更危险：用户看到绿色横幅就不会再检查文档。
            */}
            {(execution.verificationFailures ?? []).length > 0 && (
              <div className={styles.verifyFailed}>
                <strong>{t("plan.verifyFailedTitle")}</strong>
                {(execution.verificationFailures ?? []).map((item) => (
                  <div key={item}>· {item}</div>
                ))}
              </div>
            )}
            {/*
              warnings 是"成功了但你需要知道"。不显示的话，
              用户看到"5 个操作全部成功"就没有理由去核对文档。
            */}
            {(execution.warnings ?? []).length > 0 && (
              <div className={styles.warnList}>
                <strong>{t("plan.warnTitle")}</strong>
                {(execution.warnings ?? []).map((item) => (
                  <div key={item}>· {item}</div>
                ))}
              </div>
            )}
          </MessageBarBody>
        </MessageBar>
      )}
    </Card>
  );
}
