/**
 * 执行已批准的计划。
 *
 * 这是"用户点了批准"之后真正发生的事。顺序刻意与 EditPipeline 的契约一致：
 * 逐个操作执行 → 每步读回验证 → 任何一步失败就停止并报告，
 * 不做"继续执行剩下的"——那会让文档停在半改状态，比全失败更难收拾。
 *
 * M2 之后本文件是 packages/engine 的执行内核：策略判定、结构性冲突、回滚记账、
 * 快照启用条件都在引擎内完成；真正的 Office.js 调用（工具执行、撤销、快照采集）
 * 通过 PlanExecutionRuntime<Ctx> 端口由 addin 的薄包装注入，内核不 import addin/tools。
 */

import type {
  EditPlan,
  OfficeDocumentSession,
  Operation,
  ScopeAuthorization,
  SnapshotRef,
  ToolResult,
  ToolSpec,
  VerificationResult,
} from "@word-agent/protocol";
import { isPlanStillApproved } from "../plan/authorization.js";
import { checkPolicy, defaultPolicyEngine, targetAnchorIdsOf } from "../policy/policyGate.js";
import { shiftsParagraphIndexes } from "../plan/planImpact.js";

/**
 * executePlan 需要的最小会话跟踪器形状。
 *
 * addin 的 DocumentSessionTracker 结构兼容；refresh 的返回值不被内核使用，
 * 只要求它在失败时抛错（内核据此拒绝在未知状态上写入）。
 */
export interface PlanSessionTracker {
  refresh(): Promise<unknown>;
  current: OfficeDocumentSession;
}

/**
 * 执行内核需要的最小上下文。
 *
 * addin 的 ToolExecutionContext 结构兼容，可直接作为泛型参数 Ctx 传给 executePlan。
 * 这里只声明内核真正读取的字段，不引入 OfficeHostInfo 等 addin 类型。
 */
export interface PlanExecutionContext {
  host: { readOnly: boolean };
  sessionTracker?: PlanSessionTracker | null;
  scope?: ScopeAuthorization | null;
  signal?: AbortSignal;
  persistSnapshots?: boolean;
  snapshot?: { baseUrl: string; token: string } | null;
}

/** 撤销端口返回值（addin 的 undoDocument 结构兼容）。 */
export interface UndoOutcome {
  ok: boolean;
  times: number;
  requested: number;
  truncated: boolean;
}

/** 撤销端口：addin 注入 office/undo.ts 的 undoDocument。 */
export interface UndoPort {
  undo(times: number): Promise<UndoOutcome>;
}

/** 一次快照采集的结果；ref 为 null 时 error 说明原因。 */
export interface SnapshotCaptureResult {
  ref: SnapshotRef | null;
  error?: string | null;
}

/**
 * 执行内核的外部动作端口，由 addin 的薄包装注入：
 * - getToolSpec：工具名 → 定义（addin 用 @word-agent/tools 的 getToolSpec）；
 * - executeTool：真正执行工具（addin 用 toolExecutor.executeTool）；
 * - undo：Word 撤销栈（addin 用 office/undo.ts 的 undoDocument）；
 * - captureSnapshot：执行前快照（addin 用 office/snapshot.ts 的 captureDocumentSnapshot
 *   包装成 (ctx, {txId, signal}) → {ref, error}）。
 */
export interface PlanExecutionRuntime<Ctx extends PlanExecutionContext = PlanExecutionContext> extends UndoPort {
  getToolSpec(name: string): ToolSpec | undefined;
  executeTool(tool: string, args: Record<string, unknown>, ctx: Ctx, spec: ToolSpec | undefined): Promise<ToolResult>;
  captureSnapshot?(ctx: Ctx, input: { txId: string; signal?: AbortSignal }): Promise<SnapshotCaptureResult>;
}

/** executePlan 的可选项（与迁移前一致）。 */
export interface ExecutePlanOptions {
  /** 试运行：把每个写操作的 dryRun 强制打开，不碰文档。 */
  dryRun?: boolean;
  beforeWrite?: () => Promise<void>;
  /** 用户已单独确认过的高风险操作 ID。 */
  confirmedOperationIds?: readonly string[];
}

/**
 * 计划与当前文档是否仍然对得上。
 *
 * 两种不一致，报错信息必须区分开：
 * - 换了文档（officeDocumentId 不同）：计划里的 anchorId 属于另一份文档，全都不成立；
 * - 同一文档但内容变了（版本不同）：anchorId 指向的段落可能已经偏移。
 *
 * 混成一句"文档已变化"会让用户以为是并发编辑，而实际上他可能只是切换了文档。
 */
export function checkDocumentIdentity(plan: EditPlan, session: OfficeDocumentSession): string | null {
  if (plan.documentId && session.officeDocumentId && plan.documentId !== session.officeDocumentId) {
    return (
      "这份计划是为另一份文档生成的，已拒绝执行。" +
      `（计划针对 ${shortName(plan.documentId)}，当前是 ${shortName(session.officeDocumentId)}）`
    );
  }
  if (session.readOnly) {
    return "文档当前为只读（实时读回），无法修改。";
  }
  if (session.observedVersion !== plan.expectedCurrentVersion) {
    return (
      "文档在计划生成后发生了变化，计划已失效，拒绝执行。请重新描述需求以生成新计划。" +
      `（计划基于 ${plan.expectedCurrentVersion.slice(0, 20)}…，当前为 ${session.observedVersion.slice(0, 20)}…）`
    );
  }
  return null;
}

/**
 * 把目标锚点列表渲染成一句能核对的话。
 *
 * 连续的下标压缩成区间（p_5–p_9），否则"删 50 段"会变成一屏锚点，
 * 用户只会看到一片 p_xx 而无法核对到底删的是哪里。
 */
export function describeTargets(targets: readonly string[]): string {
  if (targets.length === 0) return "未指定目标";
  const indexes = targets
    .map((id) => /^p_(\d+)$/.exec(id)?.[1])
    .filter((value): value is string => value !== undefined)
    .map((value) => Number.parseInt(value, 10))
    .sort((a, b) => a - b);
  if (indexes.length !== targets.length) return targets.slice(0, 5).join("、") + (targets.length > 5 ? "…" : "");

  const ranges: string[] = [];
  let start = indexes[0]!;
  let previous = start;
  for (let index = 1; index < indexes.length; index += 1) {
    const current = indexes[index]!;
    if (current === previous + 1) {
      previous = current;
      continue;
    }
    ranges.push(start === previous ? `p_${start}` : `p_${start}–p_${previous}`);
    start = current;
    previous = current;
  }
  ranges.push(start === previous ? `p_${start}` : `p_${start}–p_${previous}`);
  return ranges.join("、");
}

/** 文档标识可能是完整路径，报错里只显示文件名即可。 */
function shortName(id: string): string {
  const parts = id.split(/[\\/]/);
  return parts[parts.length - 1] || id;
}

/**
 * 操作失败时的错误快照。
 *
 * 为什么不是只留 code/message：`requiresReconcile` 是「这次写入结果需要与文档核对」
 * 的唯一信号（COM 超时/结果未知）；`detail` 里还有桥接层的结构化证据（applied/rejected）。
 * 之前只拷 code/message 会把它们静默丢掉，界面与回滚就只剩一个笼统的失败。
 */
export interface OperationError {
  code: string;
  message: string;
  retryable?: boolean;
  requiresReconcile?: boolean;
  detail?: unknown;
}

/** 单个操作的执行结果。 */
export interface OperationResult {
  operationId: string;
  tool: string;
  ok: boolean;
  error?: OperationError;
  durationMs: number;
  /**
   * 这次操作的「成功了但你需要知道」。
   *
   * 为什么必须带上：工具执行器已经产出了 warnings（上标与下标互斥被忽略、
   * 读回文本不符、样式名不一致…），但计划执行层之前**直接丢掉了它们**。
   * 用户在计划卡片上看到「5 个操作全部成功」，而其中一个的上标其实没设成。
   */
  warnings?: string[];
  /**
   * 读回校验的结论。passed=false 意味着「改了但没改对」，
   * 比直接失败更危险——不显示的话用户会以为成功了。
   */
  verification?: VerificationResult;
  /**
   * 这个操作实际产生了多少个 Word 撤销步。
   *
   * 为什么需要单独记：一个 `format_text` 操作带 12 个锚点时，
   * 执行器会做 12 次 `Word.run` 写入——也就是 12 个撤销步。
   * 而"操作数"是 1。撤销按操作数回退只会退掉最后一段，
   * 剩下 11 段留在文档里，用户以为已经全部撤回。
   */
  undoSteps?: number;
  changeCounts?: { changed: number; already: number };
  /**
   * 这一步实际改动的锚点。
   *
   * 失败时同样要填：批量写入改了一半就失败，那半批锚点是用户唯一能核对的线索。
   * 只存锚点、不存正文——隐私约束不变。
   */
  changedTargets?: string[];
  /**
   * 这一步写入了**一部分**就失败了（批量写入改到中途校验不通过）。
   *
   * 与 ok=false 同时出现：失败是真的，但"什么都没写"是假的。
   */
  partial?: boolean;
  /** 这一步的写入结果未知（写进去了但没有通过读回校验，或写入中途抛错）。 */
  writeUncertain?: boolean;
  /**
   * 工具层标记这次失败需要与文档核对（error.requiresReconcile）。
   *
   * 与 writeUncertain 分开：已确认写入了 applied 处的部分失败也会带
   * requiresReconcile（COM 部分生效），但它的写入范围是确定的，照常按
   * undoSteps 回滚；只有拿不出「确认写入」明细的协调请求才按 writeUncertain 处理。
   */
  requiresReconcile?: boolean;
}

/** 整个计划的执行结果。 */
export interface ExecutionResult {
  ok: boolean;
  applied: number;
  total: number;
  results: OperationResult[];
  /** 失败时停在哪个操作上；成功时为 null。 */
  stoppedAt: string | null;
  message: string;
  /**
   * 这次执行共产生多少个 Word 撤销步。
   *
   * 与 `applied`（成功的操作数）不同：一个操作可能包含多次写入。
   * 「操作记录」里的撤销按钮必须用这个数字，否则会漏退。
   */
  undoSteps?: number;
  /**
   * 执行前采集的快照 ID（没有则为 null）。
   *
   * UI 用它决定要不要显示"恢复到此快照"：没有快照时显示那个按钮是骗人的。
   */
  snapshotId?: string | null;
  /**
   * 需要用户**单独确认**的高风险操作。
   *
   * 非空时本次执行**一个字节都没写**：调用方必须把这几条展示给用户，
   * 拿到确认后带上 `confirmedOperationIds` 重新调用。
   *
   * 为什么不能只依赖"用户已经批准了整份计划"：批准是对整份计划的概括性同意，
   * 而删除是不可逆的——PolicyEngine 因此把 delete_range 标成 high，
   * 并要求单独确认。执行器之前**完全忽略**了这个标记，
   * 于是"高风险需单独确认"只是策略层的一句注释。
   */
  requiresConfirmation?: HighRiskConfirmation[];
}

/** 一条待确认的高风险操作，带上**解析后的完整目标**供用户核对。 */
export interface HighRiskConfirmation {
  operationId: string;
  tool: string;
  reason: string;
  /** 会被改动的锚点（删除区间已完整展开）。 */
  targets: string[];
}

/**
 * 执行计划。
 *
 * 前置校验（顺序即优先级，任何一条不满足都整体拒绝）：
 * 1. 计划必须有 exact-plan 授权且哈希未变（否则等于执行了用户没批准的内容）；
 * 2. 文档必须可写；
 * 3. **文档版本必须与计划生成时一致**（否则 anchorId 可能已指向别的段落）；
 * 4. 每个操作的工具必须存在。
 *
 * 第 3 条是最容易漏的一条：它不会报错，只会让修改落到错误的位置，
 * 而读回校验看的是自己刚写进去的内容，所以还会"通过"。
 */
export async function executePlan<Ctx extends PlanExecutionContext>(
  plan: EditPlan,
  ctx: Ctx,
  runtime: PlanExecutionRuntime<Ctx>,
  options: ExecutePlanOptions = {},
): Promise<ExecutionResult> {
  const results: OperationResult[] = [];
  const dryRun = options.dryRun === true;

  // 1) 授权校验——这是整个流程里最关键的一次检查。
  if (!isPlanStillApproved(plan)) {
    return {
      ok: false,
      applied: 0,
      total: plan.operations.length,
      results,
      stoppedAt: null,
      message: "计划未获批准或已在批准后被修改，拒绝执行。请重新确认计划。",
    };
  }

  /*
   * 1.5) 结构性冲突：纯计划属性，不依赖文档状态，所以放在读文档之前。
   *
   * 计划里的 anchorId 是 `p_<paragraphIndex>` —— 段落**下标**。
   * 一旦执行了 delete_range（删掉若干段），它后面所有段落的下标都会前移，
   * 于是计划里剩下那些操作指向的已经不是原来的段落了。
   *
   * 而逐操作校验用的是**计划生成时**的锚点快照，它不会随执行而更新——
   * 校验通过，写下去却改错了地方。读回校验看的是刚写进去的内容，所以还会"通过"。
   *
   * 这类错误在界面上完全看不出来：用户批准的计划写着"删第 5 段、加粗第 20 段"，
   * 执行后第 5 段确实删了，而"第 20 段"已经是原来的第 21 段。
   */
  {
    const mutating = plan.operations.filter((op) => op.mutating);
    /*
     * 判断"会不会移动后续段落下标"而不是"是不是 delete_range"：
     * insert_text / replace_selection 插入含换行的文本同样会增加段落数。
     * 只看 delete_range 会漏掉这两种。
     */
    const hasStructural = mutating.some((op) =>
      shiftsParagraphIndexes({ tool: op.tool, arguments: op.arguments }),
    );
    if (hasStructural && mutating.length > 1) {
      return {
        ok: false,
        applied: 0,
        total: plan.operations.length,
        results,
        stoppedAt: null,
        message:
          "这份计划里同时包含删除段落和其他修改。删除会让后面所有段落的下标前移，" +
          "其余操作原本指向的段落就变了——执行下去会改错地方。" +
          "请先单独执行删除，再基于最新的文档内容重新描述剩下的修改。",
      };
    }
  }

  // 2) 只读文档不能写。
  if (ctx.host.readOnly) {
    return {
      ok: false,
      applied: 0,
      total: plan.operations.length,
      results,
      stoppedAt: null,
      message: "当前文档为只读，无法修改。",
    };
  }

  /*
   * 3) 实时刷新会话状态。
   *
   * 为什么必须 refresh：observedVersion 与 readOnly 只在 refresh 时更新。
   * 不刷新就等于拿旧值比旧值——版本校验会永远通过，等于没有校验。
   *
   * 没有 tracker 时直接拒绝，而不是跳过校验：
   * "拿不到当前状态"与"当前状态没问题"是两件完全不同的事，
   * 前者下继续写入等于蒙着眼睛改文档。
   */
  if (!ctx.sessionTracker) {
    return {
      ok: false,
      applied: 0,
      total: plan.operations.length,
      results,
      stoppedAt: null,
      message: "文档会话尚未就绪，无法校验版本，已拒绝执行。请等待文档加载完成后重试。",
    };
  }
  try {
    await ctx.sessionTracker.refresh();
  } catch (error) {
    return {
      ok: false,
      applied: 0,
      total: plan.operations.length,
      results,
      stoppedAt: null,
      message: `无法读取文档当前状态，已中止执行（避免在未知状态上写入）：${(error as Error).message}`,
    };
  }

  /*
   * 4) 策略引擎判定——这是"批准的计划"与"实际文档"之间的完整闸门。
   *
   * 用 packages/engine 的 PolicyEngine 而不是手写 if 链：它是九步判定的契约实现
   * （只读 → 文档身份/版本 → 授权哈希 → 范围 → 风险上限 → 保护区域
   * → 高风险确认 → 预算），顺序本身是契约的一部分，且有 26 个单测覆盖。
   *
   * 之前执行路径完全没有这一步：checkWritable() 写好了、也有单测，
   * 但从来没有人调用它。计划在生成后如果文档被改过（用户自己改、或另一个程序改），
   * anchorId 指向的已经是别的段落，执行下去就改错地方——
   * 而读回校验看的是自己刚写进去的内容，所以还会"通过"。
   *
   * 这里对**每个写操作**逐一判定，而不是只看计划整体：
   * 保护区域与目标锚点是逐操作的，只看整体会漏掉"某一步命中了参考文献区"。
   */
  const session = ctx.sessionTracker.current;

  /*
   * 计划级判定：文档身份与版本。
   *
   * 为什么在逐操作判定之前还要单独做一次：逐操作判定只覆盖"有写操作"的计划，
   * 而"计划针对的是另一份文档"这种错误应该在任何情况下都被拦下，
   * 且它的报错信息比逐操作判定更准确（后者会说"版本不一致"，但真正的问题是换了文档）。
   */
  const identityIssue = checkDocumentIdentity(plan, session);
  if (identityIssue) {
    return { ok: false, applied: 0, total: plan.operations.length, results, stoppedAt: null, message: identityIssue };
  }

  const mutatingOperations = plan.operations.filter((op) => op.mutating);

  /*
   * 保护区未知时不能执行写操作（fail-closed）。
   *
   * 第五十九轮把「扫描失败」和「确认没有保护区」在界面上分开了，
   * 但执行层仍然直接拿 plan.protectedRegions 去做判定——
   * 扫描失败时它是空数组，PolicyEngine 的第 6 步因此永远不命中，
   * 参考文献区会被当作普通正文改写。
   *
   * 界面提示只是知情权，执行层拦截才是保护。
   */
  if (mutatingOperations.length > 0 && !plan.protectedRegionsKnown) {
    return {
      ok: false,
      applied: 0,
      total: plan.operations.length,
      results,
      stoppedAt: null,
      message:
        "无法确认受保护区域（参考文献区/页眉页脚等），为避免误改，本次未执行任何修改。" +
        "请重新生成计划；如果一直失败，请检查文档是否已完整加载。",
    };
  }

  const confirmations: HighRiskConfirmation[] = [];

  for (const operation of mutatingOperations) {
    const spec = runtime.getToolSpec(operation.tool);
    if (!spec) continue; // 未知工具在下面的逐条执行里会给出更准确的错误。

    /*
     * 目标锚点必须**先解析完整范围**再交给策略引擎。
     *
     * delete_range 的目标在 range 里，而 range 可能是
     * { startParagraph: 5, endParagraph: 9 } 这样的闭区间——
     * 只看顶层 anchorId 会让中间那几段完全绕过保护检查。
     */
    const targetAnchorIds = targetAnchorIdsOf(operation.arguments);

    const gate = checkPolicy(defaultPolicyEngine, {
      plan,
      tool: spec,
      args: operation.arguments,
      session,
      scope: ctx.scope ?? null,
      protectedRegions: plan.protectedRegions,
      targetAnchorIds,
      operationCountSoFar: results.length,
    });

    if (!gate.allow) {
      return {
        ok: false,
        applied: 0,
        total: plan.operations.length,
        results,
        stoppedAt: operation.operationId,
        message: `策略拒绝（${gate.code ?? "Denied"}）：${gate.reason ?? "未通过安全检查"}。未执行任何修改。`,
      };
    }

    /*
     * 高风险工具：策略允许，但要求用户**单独确认**（计划 4.1.3）。
     *
     * 这里不直接执行，也不静默忽略——把解析后的完整目标交给调用方去问。
     */
    if (gate.requiresConfirmation) {
      confirmations.push({
        operationId: operation.operationId,
        tool: operation.tool,
        reason: gate.reason ?? "高风险操作需要单独确认",
        targets: targetAnchorIds,
      });
    }
  }

  if (confirmations.length > 0) {
    const confirmed = new Set(options.confirmedOperationIds ?? []);
    const missing = confirmations.filter((item) => !confirmed.has(item.operationId));
    if (missing.length > 0) {
      return {
        ok: false,
        applied: 0,
        total: plan.operations.length,
        results,
        stoppedAt: missing[0]!.operationId,
        message:
          `有 ${missing.length} 个高风险操作需要你单独确认后才能执行，本次未做任何修改：` +
          missing.map((item) => `${item.tool}（${describeTargets(item.targets)}）`).join("；"),
        requiresConfirmation: missing,
      };
    }
  }

  /*
   * 4) 执行前采集快照（安全网）。
   *
   * 为什么必须有：Word 的撤销栈只在同一个 Word 会话里有效。
   * 用户关掉 Word 再打开，撤销栈就空了；旧版 Word 更是根本没有 Document.undo。
   * 而"任意失败可回滚"是计划 2 的验收标准。
   *
   * 采集失败**不阻断执行**：快照是兜底，不是前置条件。
   * 但失败原因会写进结果消息——"这次没有快照"意味着"失败时只能靠撤销栈"，
   * 用户有权知道。
   */
  let snapshotRef: SnapshotRef | null = null;
  let snapshotNote: string | null = null;
  const mutatingCount = plan.operations.filter((op) => op.mutating).length;
  /*
   * 试运行不写文档，也就没有"执行前状态"需要保存——拍快照纯属浪费。
   * 用户关闭「持久化快照」时同样跳过：那是隐私开关，必须真的生效。
   */
  const snapshotsEnabled = ctx.persistSnapshots !== false;
  if (!dryRun && snapshotsEnabled && mutatingCount > 0 && ctx.snapshot) {
    /*
     * 采集动作由 runtime 注入：addin 薄包装内部仍然调用 captureDocumentSnapshot({
     * txId, options: { gateway: ctx.snapshot, signal } })。内核只保留启用条件
     * （非试运行、未关闭持久化、有写操作、ctx.snapshot 存在）与失败原因的回填。
     *
     * 如果调用方给了 ctx.snapshot 却没有接 captureSnapshot，等价于采集失败：
     * 绝不能静默当成“没有快照也无所谓”，否则恢复提示会失去原因。
     */
    const captured: SnapshotCaptureResult = runtime.captureSnapshot
      ? await runtime.captureSnapshot(ctx, {
          txId: plan.planId,
          ...(ctx.signal ? { signal: ctx.signal } : {}),
        })
      : { ref: null, error: "快照采集未接入执行运行时" };
    snapshotRef = captured.ref;
    if (!captured.ref) snapshotNote = captured.error ?? null;
  } else if (!dryRun && !snapshotsEnabled && mutatingCount > 0) {
    snapshotNote = "你在设置里关闭了「持久化快照」";
  }

  if (mutatingCount > 0 && options.beforeWrite) {
    try {
      await options.beforeWrite();
    } catch (error) {
      return { ok: false, applied: 0, total: plan.operations.length, results, stoppedAt: null, message: (error as Error).message };
    }
  }

  // 5) 逐条执行，遇到失败立即停止。
  for (const operation of plan.operations) {
    if (ctx.signal?.aborted) {
      const applied = results.filter((r) => r.ok).length;
      /*
       * 取消也要回滚。
       *
       * 用户点"取消"的意思是"别改了"，不是"改到一半就停在这里"。
       * 把半成品留在文档里，用户还得自己去判断哪几处已经被改了。
       */
      const rollback = applied > 0 ? await rollbackApplied(ctx, sumUndoSteps(results), runtime) : { ok: true, message: "" };
      return {
        ok: false,
        applied,
        total: plan.operations.length,
        results,
        stoppedAt: operation.operationId,
        message: rollback.ok
          ? `执行被取消${applied > 0 ? `，已回滚 ${applied} 处修改` : ""}。`
          : `执行被取消，但回滚失败（${rollback.message}）。已完成的 ${applied} 处修改可能仍在文档中，请用 Ctrl+Z 检查。${recoveryNoteOf(snapshotRef, snapshotNote)}`,
      };
    }

    const spec = runtime.getToolSpec(operation.tool);
    if (!spec) {
      results.push({
        operationId: operation.operationId,
        tool: operation.tool,
        ok: false,
        error: { code: "CapabilityMissing", message: `未知工具 ${operation.tool}` },
        durationMs: 0,
      });
      /*
       * 未知工具也要回滚。
       *
       * 这看起来是"不可能发生的输入"（计划里的工具都来自契约），
       * 但它恰恰是最需要回滚的情况：说明计划与运行时的工具集不一致，
       * 已经执行的那几步用的可能是另一套语义，留在文档里毫无意义。
       */
      const appliedSoFar = results.filter((r) => r.ok).length;
      const rollback = appliedSoFar > 0 ? await rollbackApplied(ctx, sumUndoSteps(results), runtime) : { ok: true, message: "" };
      return {
        ok: false,
        applied: appliedSoFar,
        total: plan.operations.length,
        results,
        stoppedAt: operation.operationId,
        message: rollback.ok
          ? `工具 ${operation.tool} 不存在，执行中止${appliedSoFar > 0 ? `，已回滚 ${appliedSoFar} 处修改` : ""}。${recoveryNoteOf(snapshotRef, snapshotNote)}`
          : `工具 ${operation.tool} 不存在，执行中止；回滚失败（${rollback.message}），已完成的 ${appliedSoFar} 处修改可能仍在文档中。${recoveryNoteOf(snapshotRef, snapshotNote)}`,
        snapshotId: snapshotRef?.snapshotId ?? null,
      };
    }

    // 只读操作在计划里出现时直接跳过执行（它们没有副作用，也不该占预算）。
    if (spec.sideEffect === "read") {
      results.push({ operationId: operation.operationId, tool: operation.tool, ok: true, durationMs: 0, undoSteps: 0 });
      continue;
    }

    const started = Date.now();
    const result = await executeOperation(operation, ctx, spec, runtime, dryRun);
    const data = result.data as
      | {
          undoSteps?: number;
          changedCount?: number;
          alreadyCount?: number;
          writeUncertain?: boolean;
          partial?: boolean;
          requiresReconcile?: boolean;
        }
      | undefined;
    /*
     * error.requiresReconcile 是工具层（COM Bridge）发来的「结果未定，先核对」信号：
     * - 带 data 且明确确认了写入范围的（writeUncertain:false / partial / undoSteps>0），
     *   按确认数精确回滚（如 COM 部分生效，已确认写入 applied 处）；
     * - 缺少 data，或 data 里没有任何「确认写入」证据的，无法判断那一步到底写没写，
     *   只能按 writeUncertain 处理：不猜撤销步数，也不自动回滚
     *   （撤销栈无法跳过未知的一步，硬退会误伤用户自己的编辑）。
     */
    const errorRequiresReconcile = !result.ok && result.error?.requiresReconcile === true;
    const confirmedWriteData =
      data?.writeUncertain === false ||
      data?.partial === true ||
      (typeof data?.undoSteps === "number" && data.undoSteps > 0);
    const writeUncertain =
      !result.ok && (data?.writeUncertain === true || (errorRequiresReconcile && !confirmedWriteData));
    const requiresReconcile = !result.ok && (errorRequiresReconcile || data?.requiresReconcile === true);
    const partialWrite = !result.ok && data?.partial === true;
    const wroteSomething =
      result.ok ||
      (typeof data?.undoSteps === "number" && data.undoSteps > 0) ||
      partialWrite ||
      writeUncertain;
    const targets = targetAnchorIdsOf(operation.arguments);
    results.push({
      operationId: operation.operationId,
      tool: operation.tool,
      ok: result.ok,
      ...(result.ok ? {} : { error: result.error ?? { code: "Internal", message: "未知错误" } }),
      durationMs: Date.now() - started,
      ...(result.ok || typeof data?.undoSteps === "number" ? { undoSteps: dryRun ? 0 : undoStepsOf(result) } : {}),
      // 结果未知时不猜撤销步数：即使工具层给了部分步数，也不能保证撤销栈停在对的位置。
      ...(writeUncertain ? { undoSteps: 0 } : {}),
      // 失败但写过东西时也要带上目标——那是用户唯一能核对"动过哪儿"的线索。
      ...(!dryRun && wroteSomething && targets.length > 0 ? { changedTargets: targets } : {}),
      ...(typeof data?.changedCount === "number" && typeof data.alreadyCount === "number"
        ? { changeCounts: { changed: data.changedCount, already: data.alreadyCount } }
        : {}),
      /*
       * warnings 与 verification 必须带出去。
       *
       * 之前这里只保留了 ok/error/undoSteps，把工具层已经算出来的
       * 「成功了但你需要知道」整包丢掉了——用户在计划卡片上看到
       * 「5 个操作全部成功」，而其中一个的上标其实没设成。
       */
      ...(result.warnings && result.warnings.length > 0 ? { warnings: result.warnings } : {}),
      ...(result.verification ? { verification: result.verification } : {}),
      // 失败结果显式写出 partial / writeUncertain（false 也写）：调用方不必把「缺字段」
      // 与「明确没有」混为一谈；只有 requiresReconcile 为真时才出现。
      ...(result.ok ? {} : { partial: partialWrite, writeUncertain }),
      ...(requiresReconcile ? { requiresReconcile: true } : {}),
    });

    if (!result.ok) {
      const applied = results.filter((r) => r.ok).length;
      const reason = `第 ${results.length} 个操作（${operation.tool}）失败：${result.error?.message ?? "未知原因"}。`;
      /*
       * 这一次操作自己可能已经写了一部分（批量工具逐段写入，后面某段校验失败）。
       * 那部分**必须算进回滚步数**——否则它会留在文档里，
       * 而失败消息说的是"已回到执行前状态"。
       */
      const partial = data as
        | { undoSteps?: number; writeUncertain?: boolean; partial?: boolean; succeeded?: number }
        | undefined;
      const partialSteps = typeof partial?.undoSteps === "number" && partial.undoSteps > 0 ? partial.undoSteps : 0;

      /*
       * 失败即回滚。
       *
       * 计划 2.5 的验收标准是"任意失败可回滚或进入恢复向导"。
       * 之前这里的做法是"已中止，之前 N 处修改保留在文档中"——
       * 也就是**把文档留在半改状态**，让用户自己去收拾。
       * 那在格式类操作上尤其糟糕：改了一半的标题层级，用户根本看不出哪几段改过了。
       *
       * 回滚用 Word 自己的撤销栈（Document.undo(times)），不用快照重建文档：
       * 重建会把用户在这次计划之外的所有编辑一起冲掉。
       */
      /*
       * 回滚步数 = 已成功操作产生的步数 + 失败这一步**确认写入**的步数。
       *
       * 之前只算前者：一个 format_text 带 12 个锚点、改到第 7 个校验失败时，
       * 前 6 段已经改了，而回滚一步都不会退——文档停在半改状态。
       */
      const undoSteps = rollbackStepsForFailure(results, partialSteps);
      const rollback = !writeUncertain && undoSteps > 0 ? await rollbackApplied(ctx, undoSteps, runtime) : null;

      /*
       * 回滚失败时给出可操作的下一步，而不是只说"失败了"。
       * 有快照 → 可以走恢复向导（把执行前的 docx 另存为新文件）；
       * 没快照 → 只能靠 Word 撤销栈或手动检查。
       */
      const recovery = writeUncertain
        ? `请核对文档中刚才的修改位置，确认结果后再提交。写入结果未知时未自动撤销${applied > 0 ? `（包括此前已成功的 ${applied} 处）` : ""}，以免误退你之前的编辑。${snapshotRef ? recoveryNoteOf(snapshotRef, snapshotNote) : ""}`
        : rollback === null
        ? "这一步未确认有写入，请核对文档。"
        : rollback.ok
        ? "文档已回到执行前状态。"
        : snapshotRef
          ? `回滚失败（${rollback.message}）。已保存执行前快照 ${snapshotRef.snapshotId.slice(0, 8)}…，可在「操作记录」里点「恢复到执行前」用快照还原正文。`
          : `回滚失败（${rollback.message}）。本次未取得快照${snapshotNote ? `（${snapshotNote}）` : ""}，请用 Ctrl+Z 手动检查文档。`;

      return {
        ok: false,
        applied: applied + Number(partialSteps > 0 || writeUncertain),
        total: plan.operations.length,
        results,
        stoppedAt: operation.operationId,
        message:
          `${reason}` +
          (partialSteps > 0 ? `这一步已经写入了 ${partialSteps} 处，已计入回滚。` : "") +
          recovery,
        ...(writeUncertain ? { undoSteps: 0 } : {}),
        snapshotId: snapshotRef?.snapshotId ?? null,
      };
    }
  }

  const applied = dryRun ? results.filter((r) => r.ok).length : results.filter((r) => r.ok && r.undoSteps !== 0).length;
  const undoSteps = sumUndoSteps(results);
  return {
    ok: true,
    applied,
    total: plan.operations.length,
    results,
    stoppedAt: null,
    undoSteps,
    message: dryRun
      ? `试运行完成：${applied} 个操作都能执行，文档未被修改。`
      : `已执行 ${applied} 个操作（共 ${undoSteps} 次写入）并读回验证。`,
  };
}

/**
 * 回滚已应用的修改。
 *
 * 用 Word 的撤销栈而不是"重新应用反向操作"：
 * - 反向操作需要为每个工具写一份逆变换（改字号的反变换要读回原字号），
 *   而读回的原值可能已经被前一步改过——越滚越乱；
 * - 撤销栈是 Word 自己维护的，天然正确。
 *
 * 代价是撤销栈只能按"步"回退，粒度是 Office.js 的一次 sync 批次。
 * 我们的每个写工具恰好是一次批次，所以 applied 步就是 applied 次撤销。
 */
export async function rollbackApplied<Ctx extends PlanExecutionContext>(
  ctx: Ctx,
  applied: number,
  runtime: UndoPort,
): Promise<{ ok: boolean; message: string }> {
  void ctx;
  try {
    const result = await runtime.undo(applied);
    /*
     * 只回滚了一部分 = 没有回滚成功。
     *
     * 这一条至关重要：回滚是"失败时我们能撤回"这句承诺的兑现。
     * 如果只退了 30/50 步就报告"已撤销 30 步"，调用方会说"已回滚"，
     * 用户以为文档回到执行前了——而实际上还有 20 步的改动留在里面。
     *
     * 宁可说"回滚失败，还剩 20 步"，也不能给一个让人安心的错误结论。
     */
    if (result.times === 0) {
      // 一步都没退成：说"0/N 步"没有意义，直接说没有可撤销内容。
      return { ok: false, message: "Word 没有可撤销的内容（撤销栈可能已被其它操作清空）" };
    }
    if (result.truncated) {
      return {
        ok: false,
        message:
          `只回滚了 ${result.times}/${result.requested} 步——撤销栈里没有更早的记录了。` +
          `剩下的 ${result.requested - result.times} 步改动仍在文档里，请手动检查。`,
      };
    }
    return result.ok
      ? { ok: true, message: `已撤销 ${result.times} 步` }
      : { ok: false, message: "Word 没有可撤销的内容（撤销栈可能已被其它操作清空）" };
  } catch (error) {
    // 旧版 Word 没有 Document.undo：如实报告，让用户用 Ctrl+Z。
    return { ok: false, message: (error as Error).message };
  }
}

/**
 * 失败消息里"还能怎么恢复"的那一句话。
 *
 * 抽成统一函数而不是每个分支各写一遍：之前只有"某步执行失败"那条分支
 * 提到了快照，而"未知工具"与"取消"两条分支完全没说——
 * 同样的失败，用户能不能恢复取决于撞上哪条分支，这没有道理。
 */
export function recoveryNoteOf(snapshotRef: { snapshotId: string } | null, snapshotNote: string | null): string {
  if (snapshotRef) {
    return `已保存执行前快照 ${snapshotRef.snapshotId.slice(0, 8)}…，可在「操作记录」里点「恢复到执行前」用快照还原正文。`;
  }
  if (snapshotNote) {
    return `本次没有可用快照（${snapshotNote}），只能用 Word 撤销栈回退；关掉 Word 后撤销栈会清空。`;
  }
  return "只能用 Word 撤销栈回退。";
}

/**
 * 一次成功操作产生多少个撤销步。
 *
 * 约定：写工具在 `data.applied` 里返回**实际写入的次数**（合并多次写入的工具
 * 用这个数字；单次写入的工具通常不返回，按 1 算）。
 *
 * 注意不能直接信 `data.applied`：`format_text` 的 data 形如
 * `{ before, applied: { bold: true } }`——那里的 applied 是"应用了什么格式"，
 * 不是数量。只有 number 才是计数。
 */
/**
 * 失败时应该回滚多少步。
 *
 * = 已成功操作产生的步数 + **失败这一步确认写入的步数**。
 *
 * 为什么必须单独抽出来：之前只算前者，于是"一个 format_text 带 12 个锚点、
 * 改到第 7 个校验失败"时，前 6 段已经改了，而回滚一步都不会退——
 * 文档停在半改状态，失败消息却说"已回到执行前状态"。
 *
 * 反过来也不能多退：把失败的那一次也算进去会退掉用户自己的编辑。
 * 所以只认 writer 明确报告的 undoSteps，不按"尝试次数"估算。
 */
export function rollbackStepsForFailure(
  results: readonly OperationResult[],
  partialSteps: number,
): number {
  const succeeded = sumUndoSteps(results);
  const partial = Number.isFinite(partialSteps) && partialSteps > 0 ? Math.floor(partialSteps) : 0;
  return succeeded + partial;
}

/**
 * 已成功执行的那些操作一共产生了多少个撤销步。
 *
 * 失败结果即使带着 undoSteps（批量写入中途失败时的部分写入）也不在这里计入：
 * 那部分由 rollbackStepsForFailure 的 partialSteps 参数单独加一次。
 * 否则同一批已写入的步骤会被算两遍，回滚会多退用户自己的编辑。
 */
export function sumUndoSteps(results: readonly OperationResult[]): number {
  return results.reduce((sum, r) => (r.ok ? sum + (r.undoSteps ?? 1) : sum), 0);
}

export function undoStepsOf(result: { data?: unknown }): number {
  const data = result.data as { applied?: unknown; undoSteps?: unknown } | null | undefined;
  if (typeof data?.undoSteps === "number" && Number.isInteger(data.undoSteps) && data.undoSteps >= 0) return data.undoSteps;
  if (data && typeof data === "object" && typeof data.applied === "number" && Number.isFinite(data.applied)) {
    return Math.max(1, Math.floor(data.applied));
  }
  return 1;
}

/** 执行单个操作。抽出来是为了让 executePlan 的失败分支保持线性可读。 */
async function executeOperation<Ctx extends PlanExecutionContext>(
  operation: Operation,
  ctx: Ctx,
  spec: ToolSpec | undefined,
  runtime: PlanExecutionRuntime<Ctx>,
  dryRun = false,
): Promise<ToolResult> {
  /*
   * 试运行时强制打开 dryRun。
   *
   * 为什么不改计划里的 arguments：计划一旦被批准，它的 planHash 就固定了。
   * 往 arguments 里塞字段会让哈希变化，isPlanStillApproved 立刻判定"计划被篡改"，
   * 试运行永远走不通。所以只在调用这一层注入。
   */
  /*
   * dryRun 是执行控制项，绝不能从计划参数里继承。
   *
   * 旧计划或模型生成的计划可能带 dryRun:true；如果这里不剔除，
   * 用户点「批准并执行」得到的是一次静默试运行：界面报成功，文档没有变化，
   * 操作记录还会显示一条实际不存在的写入。只有显式 options.dryRun 才注入 true。
   */
  const { dryRun: _ignored, ...argsWithoutDryRun } = operation.arguments;
  const args = dryRun ? { ...argsWithoutDryRun, dryRun: true } : argsWithoutDryRun;
  return runtime.executeTool(operation.tool, args, ctx, spec ?? undefined);
}
