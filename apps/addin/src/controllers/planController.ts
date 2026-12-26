/**
 * 计划卡片控制器（M3）。
 *
 * 迁移前 EditPlanCard.tsx 直接做这些事：批准计划（approvePlan）、组装 ToolExecutionContext、
 * 调 executePlan、处理高风险二次确认、拼执行结果、写操作记录（log/add + IndexedDB 落库）、
 * 刷新会话版本与通知外部重建索引、调 undoDocument 撤销本次执行。
 * M3 把这些编排全部收敛到本文件，组件只渲染并调用 usePlanCardController。
 *
 * 结构：
 * - 纯逻辑（状态派生 / 执行上下文 / 结果补丁 / 操作记录字段）以具名函数导出，可直接单测；
 * - usePlanCardController 是唯一接触 store、executePlan、undoDocument、sessionStore、settings 的地方；
 * - 外部适配器在模块顶层 import，DOM 测试用 vi.mock 替换它们即可驱动真实 hook 与真实 reducer。
 *
 * 行为保持：批准与 planHash 绑定、高风险操作单独确认（确认前不写任何记录，确认后带
 * confirmedOperationIds 重跑同一条执行路径）、试运行不落记录、失败也记录、撤销按实际
 * undoSteps 回退并如实处理 truncated。引擎侧回滚步数的既有口径不在本次结构迁移中调整。
 */
import { useCallback, useRef, useState } from "react";
import type {
  CapabilityMatrix,
  EditPlan,
  NodeLookup,
  PlanStatus,
  ScopeAuthorization,
  VerificationResult,
} from "@word-agent/protocol";
import { approvePlan } from "@word-agent/engine";
import { t } from "../i18n/index.js";
import {
  selectApprovedPlanHash,
  selectBusy,
  selectPlanExecution,
  useAppDispatch,
  useAppSelector,
  useAppStore,
  type AppState,
  type OperationLogEntry,
  type PlanExecution,
} from "../state/store.js";
import { executePlan, type ExecutionResult } from "../agent/planExecutor.js";
import { undoDocument } from "../office/undo.js";
import { appendOperation, type StoredOperation } from "../state/sessionStore.js";
import {
  loadBridgeToken,
  loadBridgeUrl,
  loadGatewayToken,
  loadPdfToken,
  loadPdfUrl,
  type Settings,
} from "../state/settings.js";
import type { ToolExecutionContext } from "../agent/toolExecutor.js";
import { validateChatPlan, type DocumentTurn } from "../agent/documentChat.js";
import type { SelectionTarget } from "../office/selectionTarget.js";
import type { DocumentSessionTracker } from "../office/session.js";
import type { OfficeHostInfo } from "../office/host.js";

/** 计划执行方式：真实执行或试运行（不写文档）。 */
export type PlanRunMode = "execute" | "dryRun";

/** 计划卡片控制器输入：计划卡片中与"做什么"有关的 props（纯展示项不在此列）。 */
export interface PlanCardControllerProps {
  plan: EditPlan;
  /** Agent 模式下的任务范围授权；交给策略引擎判定是否越界。 */
  scope?: ScopeAuthorization | null;
  /** 撤销完成后的回调：调用方据此刷新会话版本。 */
  onAfterUndo?: () => void;
  /** 执行完成（文档已变）后回调：调用方据此重建快照与索引。 */
  onDocumentChanged?: () => void;
  previewDocument?: DocumentTurn;
  readDocument?: () => Promise<DocumentTurn>;
  selection?: SelectionTarget | null;
}

/** 控制器从 store 读取的状态子集：只声明组装 ToolExecutionContext 真正用到的字段。 */
export interface PlanControllerState {
  sessionTracker: DocumentSessionTracker | null;
  host: OfficeHostInfo | null;
  capabilityMatrix: CapabilityMatrix | null;
  documentIndex: NodeLookup | null;
  settings: Settings;
}

/** 从根状态里挑出执行计划所需的字段（hooks 与纯函数共用）。 */
export function selectPlanControllerState(state: AppState): PlanControllerState {
  return {
    sessionTracker: state.sessionTracker,
    host: state.host,
    capabilityMatrix: state.capabilityMatrix,
    documentIndex: state.documentIndex,
    settings: state.settings,
  };
}

/** 执行状态 → 计划状态徽章文案键（协议枚举仍是英文，界面走 i18n）。 */
export const EXECUTION_PLAN_STATUS: Record<PlanExecution["status"], PlanStatus> = {
  idle: "rolled_back",
  running: "executing",
  done: "verified",
  failed: "failed",
};

export interface PlanCardView {
  approved: boolean;
  approvable: boolean;
  execution: PlanExecution | null;
  displayedStatus: PlanStatus;
}

/**
 * 计划卡片的纯状态派生。
 *
 * 批准按钮的可用性由 plan.status 与 planHash 决定：只有 proposed/draft 可批准，
 * 且批准时记录的是**当前** planHash——计划内容一变，哈希就变，旧授权自动失效。
 */
export function derivePlanCardState(
  plan: EditPlan,
  approvedPlanHash: string | null,
  execution: PlanExecution | null,
): PlanCardView {
  const approved = approvedPlanHash === plan.planHash;
  const approvable = (plan.status === "proposed" || plan.status === "draft") && !approved;
  let displayedStatus: PlanStatus = plan.status;
  if (approved) {
    displayedStatus = execution ? EXECUTION_PLAN_STATUS[execution.status] : "approved";
    if (execution?.status === "failed" && execution.undoSteps === 0) displayedStatus = "unknown";
  }
  return { approved, approvable, execution, displayedStatus };
}

/** 本地服务地址与 token 快照；只有控制器读 settings/localStorage，组件不碰。 */
export interface PlanServiceConfig {
  gatewayToken: string;
  bridge: { baseUrl: string; token: string };
  pdfAnalyzer: { baseUrl: string; token: string };
}

/** 读取计划执行所需的本地服务地址与 token（Gateway / Word Bridge / PDF Analyzer）。 */
export function loadPlanServiceConfig(): PlanServiceConfig {
  return {
    gatewayToken: loadGatewayToken().trim(),
    // 与 ChatPanel 保持一致：计划执行也可能调用依赖本地服务的工具。
    bridge: { baseUrl: loadBridgeUrl(), token: loadBridgeToken() },
    pdfAnalyzer: { baseUrl: loadPdfUrl(), token: loadPdfToken() },
  };
}

/**
 * 组装 ToolExecutionContext。
 *
 * 注意：
 * - 快照存在 Gateway 侧（它有文件系统），有 gateway token 才启用；执行前拍一份，失败时可回滚。
 * - expectedFingerprint 取授权计划里的 expectedCurrentVersion：本地服务在写入**之前**核对它，
 *   预览与写入之间用户改过文档时拒绝按旧下标写错位置。
 * - persistSnapshots 是隐私开关：用户在设置里关掉「持久化快照」时，这里必须真的不写盘。
 */
export function buildPlanExecutionContext(input: {
  state: PlanControllerState;
  authorized: EditPlan;
  previewDocument?: DocumentTurn;
  selection?: SelectionTarget | null;
  scope?: ScopeAuthorization | null;
  services?: PlanServiceConfig;
}): ToolExecutionContext {
  const { state, authorized, previewDocument, selection, scope } = input;
  const services = input.services ?? loadPlanServiceConfig();
  return {
    sessionTracker: previewDocument?.tracker ?? state.sessionTracker!,
    host: state.host!,
    capabilities: state.capabilityMatrix,
    index: previewDocument?.index ?? state.documentIndex,
    selection,
    writeAllowed: true,
    bridge: services.bridge,
    pdfAnalyzer: services.pdfAnalyzer,
    // Agent 模式下把任务范围授权交给策略引擎，让它判定每一步是否越界。
    scope: scope ?? null,
    // 快照存在 Gateway 侧（它有文件系统）。执行前拍一份，失败时可回滚。
    snapshot: services.gatewayToken ? { baseUrl: state.settings.gatewayUrl, token: services.gatewayToken } : null,
    expectedFingerprint: authorized.expectedCurrentVersion,
    // 隐私开关：用户在设置里关掉「持久化快照」时，这里必须真的不写盘。
    persistSnapshots: state.settings.persistSnapshots,
  };
}

/**
 * 把逐条操作的校验结果汇总成一份。
 *
 * 为什么要汇总而不是只取第一条：用户想知道的是「这份计划整体改对了没有」，
 * 而失败的检查项可能散落在不同操作里。
 */
export function aggregateVerification(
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

/**
 * 把一次 executePlan 的结果翻译成 plan/execution 补丁。
 *
 * - 成功但有操作没改动任何内容（changed === 0）时，明确告诉用户"目标已符合要求"；
 * - 一部分失败 / 写入状态未知必须从**每一笔**结果里汇出来，失败了也要让用户知道文档动过没有；
 * - 校验失败项必须单独列出来（"改了但没改对"比"没改"更危险）；
 * - 逐条 warnings 带上工具名，另附成功时的改动计数。
 */
export function buildExecutionPatch(mode: PlanRunMode, result: ExecutionResult): PlanExecution {
  const counts = result.results.flatMap((item) => (item.changeCounts ? [item.changeCounts] : []));
  const changed = counts.reduce((total, item) => total + item.changed, 0);
  const already = counts.reduce((total, item) => total + item.already, 0);
  const partialWrite = result.results.some((item) => item.partial === true);
  const writeUncertain = result.results.some((item) => item.writeUncertain === true);
  return {
    status: result.ok ? "done" : "failed",
    message: result.ok && mode === "execute" && counts.length > 0 && changed === 0 ? t("plan.alreadyVerified") : result.message,
    appliedCount: !result.ok && result.undoSteps === 0 ? undefined : result.applied,
    undoSteps: result.undoSteps,
    /*
     * 把逐条操作的「成功了但你需要知道」带进执行结果。
     *
     * 计划级 message 只说"5 个操作全部成功"，而其中某个的上标可能因为与下标互斥被忽略了、
     * 某处文本读回不符。这些细节不显示，用户就没有任何理由去检查文档。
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
  };
}

/**
 * 操作记录里两个出口共用的字段汇总。
 *
 * 内存里的 OperationLogEntry 与落库的 StoredOperation 字段名略有不同
 * （verification vs verificationPassed、undoSteps 是否有回退值），
 * 但来源相同；先在这里算一次，再分别映射，避免两个出口漂移。
 */
export interface OperationOutcomeSummary {
  status: OperationLogEntry["status"];
  applied: number;
  operationCount: number;
  /** 引擎返回的实际撤销步数；未提供时保持 undefined（落库时不写该字段）。 */
  undoSteps: number | undefined;
  snapshotId: string | undefined;
  documentId: string;
  documentVersion: string;
  verification: VerificationResult | null;
  /** 逐条 warnings，格式为 `工具名: 提示`（ASCII 冒号，与迁移前一致）。 */
  warnings: string[];
  partialWrite: boolean;
  writeUncertain: boolean;
  changedTargets: string[];
}

/** 汇总一次执行在操作记录 / 落库时需要的字段（纯函数）。 */
export function summarizeOperationOutcome(result: ExecutionResult, ctx: ToolExecutionContext): OperationOutcomeSummary {
  const verification = aggregateVerification(result.results);
  const hasWarnings = result.results.some((item) => (item.warnings ?? []).length > 0);
  return {
    status: result.ok ? "Committed" : result.applied > 0 ? "Reconciling" : "Failed",
    applied: result.applied,
    operationCount: Math.max(1, result.applied),
    undoSteps: result.undoSteps,
    snapshotId: result.snapshotId ? result.snapshotId : undefined,
    documentId: ctx.sessionTracker.current.officeDocumentId,
    documentVersion: ctx.sessionTracker.current.observedVersion,
    verification,
    warnings: hasWarnings ? result.results.flatMap((item) => (item.warnings ?? []).map((w) => `${item.tool}: ${w}`)) : [],
    partialWrite: result.results.some((item) => item.partial === true),
    writeUncertain: result.results.some((item) => item.writeUncertain === true),
    changedTargets: [...new Set(result.results.flatMap((item) => item.changedTargets ?? []))],
  };
}

/** 生成一次操作记录的事务号（与迁移前格式一致）。 */
export function createTransactionId(now: number = Date.now(), random: number = Math.random()): string {
  return `tx_${now.toString(36)}_${random.toString(36).slice(2, 6)}`;
}

export interface OperationRecordInput {
  plan: EditPlan;
  outcome: OperationOutcomeSummary;
  startedAt: string;
  finishedAt: string;
  txId: string;
}

/** 构造要 dispatch 到内存操作记录（log/add）的条目（纯函数）。 */
export function buildOperationLogEntry(input: OperationRecordInput): OperationLogEntry {
  const { plan, outcome, startedAt, finishedAt, txId } = input;
  return {
    txId,
    planId: plan.planId,
    status: outcome.status,
    startedAt,
    finishedAt,
    operationCount: outcome.operationCount,
    // 撤销按"写入次数"退，不是按"操作数"。一个 format_text 带 12 个锚点
    // 是一个操作、十二次写入；按操作数退只会退掉最后一段。
    undoSteps: outcome.undoSteps ?? Math.max(1, outcome.applied),
    undoAvailable: outcome.applied > 0 && outcome.undoSteps !== 0,
    // 失败时带上快照 ID：OperationLog 据此显示"恢复到执行前"。
    ...(outcome.snapshotId ? { snapshotId: outcome.snapshotId } : {}),
    // 撤销与恢复都必须知道"这是在哪个文档、哪个版本上发生的"。
    documentId: outcome.documentId,
    documentVersion: outcome.documentVersion,
    // 快照属于**执行时的这份文档**：恢复前必须核对，否则会用 A 的正文覆盖 B。
    ...(outcome.snapshotId ? { snapshotDocumentId: outcome.documentId } : {}),
    /*
     * 校验结论与 warnings 也要进操作记录。
     *
     * 计划卡片上的这些信息只在执行后那一刻可见；关掉侧栏就没了。
     * 而「当时到底改对了没有」是事后最想查的事。
     */
    ...(outcome.verification ? { verification: outcome.verification } : {}),
    ...(outcome.warnings.length > 0 ? { warnings: outcome.warnings } : {}),
    ...(outcome.partialWrite ? { partialWrite: true } : {}),
    ...(outcome.writeUncertain ? { writeUncertain: true } : {}),
    ...(outcome.changedTargets.length > 0 ? { changedTargets: outcome.changedTargets } : {}),
  };
}

/** 构造要写入 IndexedDB 的操作记录（字段与迁移前落库形状保持一致，纯函数）。 */
export function buildStoredOperation(input: OperationRecordInput): Omit<StoredOperation, "sessionId"> {
  const { plan, outcome, startedAt, finishedAt, txId } = input;
  return {
    txId,
    planId: plan.planId,
    status: outcome.status,
    startedAt,
    finishedAt,
    operationCount: outcome.operationCount,
    ...(outcome.undoSteps !== undefined ? { undoSteps: outcome.undoSteps } : {}),
    ...(outcome.snapshotId ? { snapshotId: outcome.snapshotId } : {}),
    ...(outcome.snapshotId ? { snapshotDocumentId: outcome.documentId } : {}),
    documentId: outcome.documentId,
    documentVersion: outcome.documentVersion,
    ...(outcome.warnings.length > 0 ? { warnings: outcome.warnings } : {}),
    ...(outcome.verification ? { verificationPassed: outcome.verification.passed } : {}),
    ...(outcome.partialWrite ? { partialWrite: true } : {}),
    ...(outcome.writeUncertain ? { writeUncertain: true } : {}),
    ...(outcome.changedTargets.length > 0 ? { changedTargets: outcome.changedTargets } : {}),
  };
}

/** usePlanCardController 的返回值：视图模型 + 动作。 */
export interface PlanCardControllerValue {
  approved: boolean;
  approvable: boolean;
  busy: boolean;
  executing: boolean;
  execution: PlanExecution | null;
  displayedStatus: PlanStatus;
  /** 当前文档索引（仅用于修改对照的纯展示推导；组件不直接读 store）。 */
  documentIndex: NodeLookup | null;
  runPlan: (mode: PlanRunMode, confirmedOperationIds?: readonly string[]) => Promise<void>;
  undoLastPlan: () => Promise<void>;
  clearPlan: () => void;
}

/**
 * 计划卡片的 React 控制器。
 *
 * 组件只负责渲染：读这里的 approved / approvable / executing / execution / displayedStatus，
 * 点击时调用 runPlan / undoLastPlan / clearPlan。组件本身不 import Office、网关、HTTP 客户端、
 * IndexedDB、settings 或任何编排函数。
 */
export function usePlanCardController(props: PlanCardControllerProps): PlanCardControllerValue {
  const { plan, scope = null, previewDocument, readDocument, selection, onDocumentChanged, onAfterUndo } = props;
  const { state, dispatch } = useAppStore();
  const approvedPlanHash = useAppSelector(selectApprovedPlanHash);
  const execution = useAppSelector(selectPlanExecution);
  const busy = useAppSelector(selectBusy);
  const [executing, setExecuting] = useState(false);
  const running = useRef(false);
  const [undoing, setUndoing] = useState(false);
  const { approved, approvable, displayedStatus } = derivePlanCardState(plan, approvedPlanHash, execution);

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
    async (mode: PlanRunMode, confirmedOperationIds?: readonly string[]) => {
      if (running.current || state.busy) return;
      running.current = true;
      setExecuting(true);
      dispatch({ type: "plan/execution", patch: { status: "running" } });
      try {
        const authorized = approvePlan(plan);
        // 批准/试运行开始后，上一轮遗留的提示条不再占位置。
        dispatch({ type: "banner/set", banner: null });
        if (mode === "execute") dispatch({ type: "plan/approve", planHash: authorized.planHash });

        const ctx = buildPlanExecutionContext({
          state: selectPlanControllerState(state),
          authorized,
          previewDocument,
          selection,
          scope,
        });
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

        dispatch({ type: "plan/execution", patch: buildExecutionPatch(mode, result) });

        /*
         * 试运行到此为止。
         *
         * 不能记操作日志、不能推进会话版本、不能重建索引——
         * 那三件事都建立在"文档真的被改了"这个前提上。
         * 试运行一个字节都没写，做了反而会把状态搞乱。
         */
        if (mode === "dryRun" || (result.ok && result.applied === 0)) return;

        /*
         * 写入操作记录（内存 + 落库）。
         *
         * 关键点：**失败也要记录**。部分成功的计划最需要撤销，
         * 如果只在成功时记录，恰恰把最该能回退的情况漏掉了。
         * operationCount 用实际应用数（result.applied），撤销时按这个数回退才准确。
         *
         * 落库失败不阻断：记录丢了不该让用户以为这次修改失败了。
         */
        const outcome = summarizeOperationOutcome(result, ctx);
        dispatch({
          type: "log/add",
          entry: buildOperationLogEntry({
            plan,
            outcome,
            startedAt,
            finishedAt: new Date().toISOString(),
            // 与迁移前一致：内存条目与落库记录各自生成事务号（两者互不引用）。
            txId: createTransactionId(),
          }),
        });

        if (state.conversationId) {
          await appendOperation({
            sessionId: state.conversationId,
            operation: buildStoredOperation({
              plan,
              outcome,
              startedAt,
              finishedAt: new Date().toISOString(),
              txId: createTransactionId(),
            }),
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
    [dispatch, onDocumentChanged, plan, previewDocument, readDocument, selection, scope, state],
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
      const patch: PlanExecution =
        result.ok && result.truncated
          ? { status: "done", message: t("log.undoPartial", { done: result.times, requested: result.requested }) }
          : result.ok
            ? { status: "idle", message: t("log.undoDone", { n: result.times }) }
            : { status: "done", message: t("log.undoNothing") };
      dispatch({ type: "plan/execution", patch });
      onAfterUndo?.();
    } catch (error) {
      dispatch({ type: "plan/execution", patch: { status: "failed", message: t("log.undoFailed", { message: (error as Error).message }) } });
    } finally {
      setUndoing(false);
    }
  }, [dispatch, execution?.undoSteps, onAfterUndo, plan.operations, undoing]);

  const clearPlan = useCallback(() => {
    dispatch({ type: "plan/clear" });
  }, [dispatch]);

  return {
    approved,
    approvable,
    busy,
    executing,
    execution,
    displayedStatus,
    documentIndex: state.documentIndex,
    runPlan,
    undoLastPlan,
    clearPlan,
  };
}
