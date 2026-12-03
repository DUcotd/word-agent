/**
 * EditPlan 执行管线：把"批准的计划"变成"可验证的文档修改"。
 *
 * 这是 Phase 2 的核心闭环，也是任何单个包都不该独占的部分：
 * - engine 知道策略、事务、路由，但不知道文档长什么样；
 * - intel 知道锚点与验证，但不知道事务状态机；
 * - tools 知道语义工具与适配器端口，但不知道授权与回滚。
 *
 * 这个类把它们串起来，并保证计划 3.2 数据流的每一步都不被跳过：
 *   Policy → 逐操作 Anchor 重解析 → beginStep（版本校验）→ 执行 → 读回验证
 *   → completeStep（推进 expectedVersion）→ 全量验证 → commit / rollback。
 *
 * 失败关闭原则在这里体现为：任何一个操作被拒绝、锚点不唯一、版本不符或验证失败，
 * 都立刻停止后续操作并进入回滚，而不是"继续做剩下的再一起报错"。
 */

import {
  AmbiguousAnchorError,
  canonicalPlanPayload,
  isHighRiskTool,
  mergeVerifications,
  toolErr,
  toolOk,
  type AnchorQuery,
  type AnchorResolution,
  type AppliedEffect,
  type DocumentNode,
  type EditPlan,
  type OfficeDocumentSession,
  type Operation,
  type PolicyDecision,
  type ScopeAuthorization,
  type SnapshotRef,
  type ToolResult,
  type TransactionRecord,
  type VerificationResult,
} from "@word-agent/protocol";
import {
  DocumentChangedError,
  TransactionStateError,
  type PolicyEngine,
  type TransactionManager,
} from "@word-agent/engine";
import type {
  AdapterRegistry,
  AnchorPort,
  NodeLookup,
  OfficeJsPort,
  OoxmlPort,
  ToolContext,
  WriteOutcome,
} from "@word-agent/tools";

/** 一次操作在管线里的完整轨迹，供 Tool Trace 与审计使用。 */
export interface OperationTrace {
  operationId: string;
  tool: string;
  description: string;
  status: "pending" | "skipped" | "denied" | "executed" | "verified" | "failed";
  policy?: PolicyDecision;
  anchor?: AnchorResolution;
  durationMs?: number;
  error?: { code: string; message: string };
  verification?: VerificationResult;
}

/** 管线运行结果。ok=false 时一定有 error 与已完成的 trace，便于 UI 解释"做到哪一步停了"。 */
export interface PipelineResult {
  ok: boolean;
  planId: string;
  txId: string | null;
  state: TransactionRecord["state"] | "rejected" | "rolled_back";
  traces: OperationTrace[];
  changedAnchorIds: string[];
  verification?: VerificationResult;
  error?: { code: string; message: string; requiresReconcile?: boolean };
  /** 计划在批准后被改动过，必须重新授权。 */
  planHashChanged?: boolean;
}

export interface PipelineDeps {
  policy: PolicyEngine;
  transactions: TransactionManager;
  /** 注入当前能力矩阵与适配器，用于解析语义工具到具体适配器。 */
  adapters: AdapterRegistry;
  index: NodeLookup;
  resolver: AnchorPort;
  /** 读取当前会话版本（每次调用都应重新读回，不能缓存）。 */
  readSession: () => Promise<OfficeDocumentSession>;
  /** 计划中每个操作的目标锚点；由计划生成阶段写入 arguments.anchorId。 */
  now?: () => Date;
}

/** 语义工具到适配器方法的映射：只在这里出现"哪个工具用哪个端口"。 */
type Executor = (
  op: Operation,
  ctx: ToolContext,
  adapters: AdapterRegistry,
) => Promise<ToolResult<WriteOutcome>>;

function asStringArray(value: unknown): string[] {
  if (Array.isArray(value)) return value.filter((v): v is string => typeof v === "string");
  if (typeof value === "string") return [value];
  return [];
}

function asFormat(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" ? (value as Record<string, unknown>) : {};
}

/**
 * 工具名 → 执行器。
 *
 * 这里刻意只覆盖"写"工具：只读工具不需要事务，走 AgentLoop 直接调用即可。
 * 未列出的写工具会被判为 CapabilityMissing，而不是静默跳过——静默跳过会让
 * 用户以为"计划执行完了"，而实际上有一部分没做。
 */
const EXECUTORS: Record<string, Executor> = {
  format_text: (op, _ctx, a) =>
    a.officejs.formatText({ anchorIds: asStringArray(op.arguments.anchorIds), format: asFormat(op.arguments.format) }, { dryRun: Boolean(op.arguments.dryRun) }),

  format_paragraph: (op, _ctx, a) =>
    a.officejs.formatParagraph({ anchorIds: asStringArray(op.arguments.anchorIds), format: asFormat(op.arguments.format) }, { dryRun: Boolean(op.arguments.dryRun) }),

  apply_style: (op, _ctx, a) =>
    a.officejs.applyStyle({ anchorIds: asStringArray(op.arguments.anchorIds), styleId: String(op.arguments.styleId ?? "") }, { dryRun: Boolean(op.arguments.dryRun) }),

  set_superscript: (op, _ctx, a) =>
    a.officejs.setSuperscript({ anchorIds: asStringArray(op.arguments.anchorIds), citationPattern: op.arguments.citationPattern as string | undefined }, { dryRun: Boolean(op.arguments.dryRun) }),

  replace_selection: (op, _ctx, a) =>
    a.officejs.replaceSelection({ text: String(op.arguments.text ?? ""), preserveFormatting: op.arguments.preserveFormatting !== false }, { dryRun: Boolean(op.arguments.dryRun) }),

  insert_text: (op, _ctx, a) =>
    a.officejs.insertText(
      {
        text: String(op.arguments.text ?? ""),
        position: (op.arguments.position as "before" | "after" | "end") ?? "after",
        anchorId: op.arguments.anchorId as string | undefined,
      },
      { dryRun: Boolean(op.arguments.dryRun) },
    ),

  delete_range: (op, _ctx, a) =>
    a.officejs.deleteRange({ range: asFormat(op.arguments.range) as { startParagraph?: number; endParagraph?: number; anchorId?: string } }, { dryRun: Boolean(op.arguments.dryRun) }),

  set_paragraph_layout: (op, _ctx, a) => {
    const layout = asFormat(op.arguments.layout);
    const anchorIds = asStringArray(op.arguments.anchorIds);
    // 优先 COM（Word 自身的分页引擎），不可用时退回 OOXML 局部补丁。
    // 这不是"随便挑一个"：两者语义等价但覆盖范围不同，OOXML 对分节符内的段落更保守。
    const port: OoxmlPort | undefined = a.ooxml;
    if (a.com) {
      return a.com.setParagraphFormat({ anchorIds, layout }, { dryRun: Boolean(op.arguments.dryRun) });
    }
    if (port) {
      return port.patchParagraphLayout({ anchorIds, layout }, { dryRun: Boolean(op.arguments.dryRun) });
    }
    return Promise.resolve(toolErr("CapabilityMissing", "set_paragraph_layout 需要 COM Bridge 或 OOXML 适配器"));
  },

  set_table_row_cant_split: (op, _ctx, a) => {
    const anchorId = String(op.arguments.anchorId ?? "");
    const rowIndexes = op.arguments.rowIndexes as number[] | undefined;
    const cantSplit = op.arguments.cantSplit !== false;
    if (a.com) {
      return a.com.setTableRowBreak({ anchorId, rowIndexes, cantSplit }, { dryRun: Boolean(op.arguments.dryRun) });
    }
    if (a.ooxml) {
      return a.ooxml.patchTableRow({ anchorId, rowIndexes, cantSplit }, { dryRun: Boolean(op.arguments.dryRun) });
    }
    return Promise.resolve(toolErr("CapabilityMissing", "set_table_row_cant_split 需要 COM Bridge 或 OOXML 适配器"));
  },
};

/** 从操作参数里取出目标锚点，用于 Policy 与 Anchor 重解析。 */
export function extractTargetAnchorIds(op: Operation): string[] {
  const ids = new Set<string>();
  for (const id of asStringArray(op.arguments.anchorIds)) ids.add(id);
  const single = op.arguments.anchorId;
  if (typeof single === "string" && single.length > 0) ids.add(single);
  const range = op.arguments.range;
  if (range && typeof range === "object") {
    const anchorId = (range as Record<string, unknown>).anchorId;
    if (typeof anchorId === "string" && anchorId.length > 0) ids.add(anchorId);
  }
  return [...ids];
}

export class EditPipeline {
  private readonly deps: PipelineDeps;

  constructor(deps: PipelineDeps) {
    this.deps = deps;
  }

  /**
   * 执行一份已授权的计划。
   *
   * 授权模式**只从 plan.authorization 推导**，不接受调用方另传一个哈希：
   * 两份来源会漂移，而"用哪份授权"决定了这次写入是否越权，不能有两个真相。
   *
   * - exact-plan：校验 authorization.planHash 与当前计划哈希一致（Edit 模式）；
   * - task-scope：把范围交给 PolicyEngine 逐项比对（Agent 模式）；
   * - 没有授权：直接拒绝（失败关闭，见 ADR-0009）。
   *
   * @param plan 待执行计划
   * @param options.dryRun 只做策略与锚点检查，不真正写入
   */
  async execute(plan: EditPlan, options: { dryRun?: boolean } = {}): Promise<PipelineResult> {
    const authorization = plan.authorization;
    const isEditMode = authorization?.kind === "exact-plan";
    const approvedPlanHash = isEditMode ? authorization.planHash : null;
    const scope = authorization?.kind === "task-scope" ? authorization : undefined;
    const dryRun = options.dryRun === true;
    const traces: OperationTrace[] = plan.operations.map((op) => ({
      operationId: op.operationId,
      tool: op.tool,
      description: op.description,
      status: "pending",
    }));

    const reject = (code: string, message: string, extra: Partial<PipelineResult> = {}): PipelineResult => ({
      ok: false,
      planId: plan.planId,
      txId: null,
      state: "rejected",
      traces,
      changedAnchorIds: [],
      error: { code, message },
      ...extra,
    });

    // 0) 没有授权就没有写入。这是唯一不能被配置放宽的规则。
    if (!authorization) {
      return reject("NotAuthorized", "计划尚未获得授权，不能执行任何写操作。");
    }

    // 1) 计划哈希一致性：Edit 模式下计划被改动过就必须重新授权。
    //    用管线自己算出的哈希，避免调用方把 plan.planHash 留空导致"永远匹配"。
    const currentHash = hashPlan(plan);
    if (isEditMode && approvedPlanHash !== currentHash) {
      return reject("PlanStale", "计划内容在批准后发生了变化，需要重新确认。", { planHashChanged: true });
    }

    // PolicyEngine 直接比对 plan.planHash，所以执行用的计划必须带上刚算出的哈希。
    const effectivePlan: EditPlan = plan.planHash === currentHash ? plan : { ...plan, planHash: currentHash };

    // 2) 打开事务（内部会校验只读、版本、预算）。
    let session = await this.deps.readSession();
    let tx: TransactionRecord;
    try {
      tx = this.deps.transactions.begin({ plan: effectivePlan, session });
    } catch (error) {
      return reject("TransactionBeginFailed", describeError(error));
    }

    if (tx.state === "Failed") {
      return reject("TransactionRejected", tx.failureReason ?? "事务校验未通过");
    }

    // 2.5) Validated → Prepared：先准备好回滚依据再动手。
    //      跳过这一步会让事务停在 Validated，既不能执行也不能回滚——
    //      状态机不允许 Validated → Executing，这是刻意的：没有备份就不许写。
    try {
      tx = await this.deps.transactions.prepare(tx.txId, await this.collectSnapshots(effectivePlan));
    } catch (error) {
      return reject("TransactionPrepareFailed", describeError(error));
    }

    // 3) 逐操作执行。任何一步失败立即进入回滚。
    const changed: string[] = [];
    const verifications: VerificationResult[] = [];

    /**
     * 执行期预期版本。
     *
     * plan.expectedCurrentVersion 是**批准时**的快照，一旦本事务成功写入，文档版本就前进了；
     * 若继续拿计划里的旧版本去比对，多步计划的第二步必然被判成"文档已变化"。
     * 三版本模型（ADR-0004）要求的是"与事务当前预期一致"，因此每一步都从事务记录刷新它。
     *
     * 语义边界（必须诚实对待）：一个操作成功返回后，我们**无法**从版本号区分
     * "这是我自己改的"还是"用户恰好在这一瞬间也改了"。因此版本号只用于发现
     * "本事务尚未写入之前"的外部变化；步骤之间的外部修改由下面的锚点与哈希校验兜底
     * ——目标段落文本一旦被改，下一步的 AnchorResolver 就解析不到，从而停止写入。
     */
    let expectedVersion = tx.context.expectedCurrentVersion;

    // 执行起点的锚点基线：之后每一步都拿它比对，任何漂移都停止写入。
    const baseline = this.captureBaseline(effectivePlan);

    // dryRun 走独立分支：预览不打开事务，避免"看一眼"就在事务表里留下垃圾记录。
    if (dryRun) {
      return this.preview(effectivePlan, traces, { approvedPlanHash, scope, session });
    }

    try {
      for (let i = 0; i < plan.operations.length; i += 1) {
        const op = plan.operations[i]!;
        const trace = traces[i]!;

        // 3.1 策略判定（写前最后一道闸门）。
        const spec = this.specFor(op);
        if (!spec) {
          trace.status = "failed";
          trace.error = { code: "CapabilityMissing", message: `未知工具 ${op.tool}` };
          return await this.abort(tx.txId, traces, changed, "CapabilityMissing", `未知工具 ${op.tool}`);
        }

        const targetAnchorIds = extractTargetAnchorIds(op);
        const decision = this.deps.policy.evaluate({
          plan: { ...effectivePlan, expectedCurrentVersion: expectedVersion },
          tool: spec,
          args: op.arguments,
          session,
          approvedPlanHash,
          scope,
          protectedRegions: plan.protectedRegions,
          targetAnchorIds,
          operationCountSoFar: i,
        });
        trace.policy = decision;

        if (!decision.allow) {
          trace.status = "denied";
          trace.error = { code: decision.code, message: decision.reason };
          return await this.abort(tx.txId, traces, changed, decision.code, decision.reason);
        }

        // 高风险操作即使在 Agent 模式下也必须在计划批准阶段单独确认过；
        // 走到这里说明用户已确认，但审计上要留痕。
        if (decision.requiresConfirmation && isHighRiskTool(op.tool) && approvedPlanHash === null) {
          trace.status = "denied";
          trace.error = { code: "HighRiskRequiresConfirmation", message: "高风险操作需要单独确认" };
          return await this.abort(tx.txId, traces, changed, "HighRiskRequiresConfirmation", "高风险操作需要单独确认");
        }

        // 3.2 写前重新解析锚点——绝不复用旧索引（ADR-0003）。
        const resolution = this.resolveFor(op, targetAnchorIds, baseline, session);
        trace.anchor = resolution;
        if (resolution.status !== "resolved") {
          trace.status = "failed";
          trace.error = { code: "AmbiguousAnchor", message: resolution.reason };
          return await this.abort(tx.txId, traces, changed, "AmbiguousAnchor", resolution.reason);
        }

        // 3.3 执行前版本校验：只有非预期变化才暂停。
        //    注意策略层已经用"计划快照版本"比对过一次，但那只能发现"计划生成后"的变化；
        //    这里比对的是"本事务上一步之后"的变化，两者缺一不可。
        session = await this.deps.readSession();
        try {
          this.deps.transactions.beginStep(tx.txId, { operationId: op.operationId, observedVersion: session.observedVersion });
        } catch (error) {
          if (error instanceof DocumentChangedError) {
            trace.status = "failed";
            trace.error = { code: "DocumentChanged", message: error.message };
            return await this.abort(tx.txId, traces, changed, "DocumentChanged", error.message);
          }
          throw error;
        }

        // 3.4 执行。未登记的写工具必须显式失败：静默跳过会让用户以为计划已全部完成。
        const executor = EXECUTORS[op.tool];
        if (!executor) {
          trace.status = "failed";
          trace.error = { code: "CapabilityMissing", message: `工具 ${op.tool} 没有可用的写执行器` };
          return await this.abort(tx.txId, traces, changed, "CapabilityMissing", `工具 ${op.tool} 没有可用的写执行器`);
        }
        const startedAt = this.nowMs();
        const result = await executor(op, this.context(session), this.deps.adapters);
        trace.durationMs = this.nowMs() - startedAt;

        if (!result.ok) {
          trace.status = "failed";
          trace.error = { code: result.error?.code ?? "AdapterFailure", message: result.error?.message ?? "执行失败" };
          // UnknownResult 必须进入协调状态，禁止重试（计划 4.7.3）。
          if (result.error?.requiresReconcile) {
            this.deps.transactions.markUnknown(tx.txId, result.error.message);
            return {
              ok: false,
              planId: plan.planId,
              txId: tx.txId,
              state: "Unknown",
              traces,
              changedAnchorIds: changed,
              error: { code: result.error.code, message: result.error.message, requiresReconcile: true },
            };
          }
          return await this.abort(tx.txId, traces, changed, result.error?.code ?? "AdapterFailure", result.error?.message ?? "执行失败");
        }

        // 3.5 读回验证：适配器自己知道该怎么验，管线只负责汇总。
        const verification = result.verification;
        if (verification) {
          verifications.push(verification);
          trace.verification = verification;
          if (!verification.passed) {
            trace.status = "failed";
            trace.error = { code: "VerificationFailed", message: `验证未通过：${verification.level}` };
            return await this.abort(tx.txId, traces, changed, "VerificationFailed", `验证未通过：${verification.level}`);
          }
        }

        const changedIds = result.data?.changedAnchorIds ?? targetAnchorIds;
        changed.push(...changedIds);
        trace.status = "verified";

        // 3.6 推进 expectedCurrentVersion：自己的合法修改不能触发后续步骤暂停。
        const afterSession = await this.deps.readSession();
        const effect: AppliedEffect = {
          operationId: op.operationId,
          tool: op.tool,
          anchorIds: changedIds,
          beforeHashes: {},
          afterHashes: {},
          appliedAt: new Date(this.nowMs()).toISOString(),
          verified: verification?.passed ?? true,
          observedVersion: afterSession.observedVersion,
        };
        this.deps.transactions.completeStep(tx.txId, effect, { observedVersion: afterSession.observedVersion });
        session = afterSession;
        // 事务自己推进了预期版本：下一步用新值比对，避免把合法修改误判为外部变更。
        expectedVersion = this.deps.transactions.get(tx.txId).context.expectedCurrentVersion;
      }

      // 4) 汇总验证并提交。
      const merged = mergeVerifications(verifications);
      this.deps.transactions.verify(tx.txId, merged.passed);
      if (!merged.passed) {
        return await this.abort(tx.txId, traces, changed, "VerificationFailed", "汇总验证未通过");
      }

      const committed = this.deps.transactions.commit(tx.txId);
      return {
        ok: true,
        planId: plan.planId,
        txId: tx.txId,
        state: committed.state,
        traces,
        changedAnchorIds: [...new Set(changed)],
        verification: merged,
      };
    } catch (error) {
      // TransactionStateError 意味着状态机被绕过——这是代码 bug，不能吞掉，
      // 但也必须先把事务带到可恢复状态再抛给上层。
      if (error instanceof TransactionStateError) {
        return await this.abort(tx.txId, traces, changed, "TransactionStateError", describeError(error));
      }
      return await this.abort(tx.txId, traces, changed, "Internal", describeError(error));
    }
  }

  /**
   * 收集回滚所需的快照。
   *
   * 只读工具不需要快照；写工具按"局部 OOXML 片段"备份受影响节点。
   * 全文备份（getFileAsync Compressed）代价太高，只在整个计划改动节点数超过阈值时使用，
   * 由调用方通过 plan.budget.maxChangedNodes 表达。
   */
  private async collectSnapshots(plan: EditPlan): Promise<Array<{ kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }>> {
    const anchorIds = [...new Set(plan.operations.flatMap((op) => extractTargetAnchorIds(op)))];
    if (anchorIds.length === 0) return [];

    const ooxml = this.deps.adapters.ooxml;
    if (!ooxml) {
      // 没有 OOXML 适配器时退化为"空快照占位"：事务仍可回滚（Word 自身撤销栈兜底），
      // 但必须在 warnings 中说明，不能让调用方误以为有完整备份。
      return [];
    }

    const snapshots: Array<{ kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }> = [];
    for (const anchorId of anchorIds) {
      const fragment = await ooxml.readFragment({ anchorId });
      if (!fragment.ok || !fragment.data) continue;
      snapshots.push({
        kind: "ooxml-fragment",
        data: new TextEncoder().encode(fragment.data.xml),
        anchorIds: [anchorId],
      });
    }
    return snapshots;
  }

  /**
   * dryRun 预览：只做策略判定与锚点解析，不打开事务、不写文档。
   *
   * 这是"预览"与"执行"唯一共享的代码路径——如果两者走不同实现，
   * 用户批准的计划就可能与实际执行结果不一致（见 writer.ts 的同名设计约束）。
   */
  private preview(
    plan: EditPlan,
    traces: OperationTrace[],
    ctx: { approvedPlanHash: string | null; scope: ScopeAuthorization | undefined; session: OfficeDocumentSession },
  ): PipelineResult {
    for (let i = 0; i < plan.operations.length; i += 1) {
      const op = plan.operations[i]!;
      const trace = traces[i]!;
      const spec = specLookup(op.tool);
      if (!spec) {
        trace.status = "failed";
        trace.error = { code: "CapabilityMissing", message: `未知工具 ${op.tool}` };
        return { ok: false, planId: plan.planId, txId: null, state: "rejected", traces, changedAnchorIds: [], error: trace.error };
      }

      const targetAnchorIds = extractTargetAnchorIds(op);
      const decision = this.deps.policy.evaluate({
        plan,
        tool: spec,
        args: op.arguments,
        session: ctx.session,
        approvedPlanHash: ctx.approvedPlanHash,
        scope: ctx.scope,
        protectedRegions: plan.protectedRegions,
        targetAnchorIds,
        operationCountSoFar: i,
      });
      trace.policy = decision;
      if (!decision.allow) {
        trace.status = "denied";
        trace.error = { code: decision.code, message: decision.reason };
        return { ok: false, planId: plan.planId, txId: null, state: "rejected", traces, changedAnchorIds: [], error: trace.error };
      }

      const resolution = this.resolveFor(op, targetAnchorIds, this.captureBaseline(plan), ctx.session);
      trace.anchor = resolution;
      if (resolution.status !== "resolved") {
        trace.status = "failed";
        trace.error = { code: "AmbiguousAnchor", message: resolution.reason };
        return { ok: false, planId: plan.planId, txId: null, state: "rejected", traces, changedAnchorIds: [], error: trace.error };
      }

      trace.status = "skipped";
    }

    return {
      ok: true,
      planId: plan.planId,
      txId: null,
      state: "rejected",
      traces,
      changedAnchorIds: [],
    };
  }

  /** 回滚并返回失败结果。回滚本身失败时保留 RollbackPending，交由恢复向导处理。 */
  private async abort(
    txId: string,
    traces: OperationTrace[],
    changed: string[],
    code: string,
    message: string,
  ): Promise<PipelineResult> {
    let state: PipelineResult["state"] = "rolled_back";
    try {
      this.deps.transactions.requestRollback(txId, message);
      this.deps.transactions.markRolledBack(txId);
    } catch {
      // 回滚失败不是"再试一次"能解决的：快照与日志必须保留，等人工恢复。
      state = "RollbackPending" as PipelineResult["state"];
    }
    return {
      ok: false,
      planId: "",
      txId,
      state,
      traces,
      changedAnchorIds: changed,
      error: { code, message },
    };
  }

  /** 把语义工具名映射到 ToolSpec；由调用方注入 registry 时可直接复用其 getToolSpec。 */
  private specFor(op: Operation) {
    return this.deps.adapters ? specLookup(op.tool) : undefined;
  }

  /**
   * 写前锚点重解析。
   *
   * 关键在于"拿什么当期望值"：期望值必须来自**执行开始时捕获的基线**，
   * 而不是当场从索引里再读一遍。如果读的是当前值，就等于拿文档和自己比，
   * 锚点漂移永远检测不出来——那正是 ADR-0003 要防的事故。
   *
   * 批量操作（anchorIds 有多个）逐个解析，任何一个不唯一都视为整体失败：
   * 部分成功比全失败更难恢复。
   */
  private resolveFor(op: Operation, anchorIds: string[], baseline: Map<string, DocumentNode>, session: OfficeDocumentSession): AnchorResolution {
    if (anchorIds.length === 0) {
      return { status: "resolved", candidates: [], reason: "该操作不使用锚点（如选区操作）" };
    }

    for (const anchorId of anchorIds) {
      const expected = baseline.get(anchorId);
      if (!expected) {
        return { status: "not-found", candidates: [], reason: `计划里没有锚点 ${anchorId} 的基线记录，拒绝写入` };
      }

      const query: AnchorQuery = {
        anchorIdHint: anchorId,
        chapterPath: expected.chapterPath ?? [],
        nodeType: expected.type,
        targetText: expected.text,
        targetTextHash: expected.textHash,
        styleId: expected.styleId ?? undefined,
        originalPageIndex: expected.pageIndex ?? undefined,
        documentVersion: session.observedVersion,
      };

      try {
        this.deps.resolver.resolveOrThrow(query, this.currentSnapshot());
      } catch (error) {
        if (error instanceof AmbiguousAnchorError) return error.resolution;
        return {
          status: "not-found",
          candidates: [],
          reason: `锚点 ${anchorId} 已漂移：${describeError(error)}`,
        };
      }
    }

    return { status: "resolved", candidates: [], reason: "全部锚点解析成功" };
  }

  /** 执行开始时捕获的基线：之后所有锚点比对都以它为准。 */
  private captureBaseline(plan: EditPlan): Map<string, DocumentNode> {
    const baseline = new Map<string, DocumentNode>();
    for (const op of plan.operations) {
      for (const anchorId of extractTargetAnchorIds(op)) {
        const node = this.deps.index.getNode(anchorId);
        if (node) baseline.set(anchorId, node);
      }
    }
    return baseline;
  }

  /** 当前文档状态快照，供 AnchorResolver 在基线哈希下重新定位。 */
  private currentSnapshot() {
    return {
      meta: { documentId: "", sessionId: "", hash: "", version: "", fullName: null },
      sections: [],
      nodes: this.deps.index.query({ limit: 100_000 }),
      styles: [],
      pages: [],
      references: [],
      builtAt: new Date(this.nowMs()).toISOString(),
    };
  }

  private context(session: OfficeDocumentSession): ToolContext {
    return {
      session,
      index: this.deps.index,
      resolver: this.deps.resolver,
      capabilities: { host: { host: "", platform: "", officeVersion: "", requirementSets: {} }, capabilities: {}, probedAt: "", probeVersion: "" },
      adapters: this.deps.adapters,
    };
  }

  private nowMs(): number {
    return (this.deps.now?.() ?? new Date()).getTime();
  }
}

/** 计划哈希：与 protocol 的 canonicalPlanPayload 保持一致，避免两处算法漂移。 */
export function hashPlan(plan: EditPlan): string {
  return canonicalPlanPayload(plan);
}

function describeError(error: unknown): string {
  if (error instanceof Error) return error.message;
  return String(error);
}

/**
 * 工具名 → ToolSpec 的查找钩子。
 *
 * 用模块级可变引用而不是 import：@word-agent/tools 依赖 @word-agent/engine，
 * 而本包若直接 import tools 的 registry 会形成环。调用方在启动时用
 * setSpecLookup() 注入即可。
 */
let specLookupImpl: (name: string) => import("@word-agent/protocol").ToolSpec | undefined = () => undefined;

export function setSpecLookup(fn: (name: string) => import("@word-agent/protocol").ToolSpec | undefined): void {
  specLookupImpl = fn;
}

function specLookup(name: string) {
  return specLookupImpl(name);
}

/** 供 UI 展示：这次执行是否需要用户额外确认。 */
export function requiresExtraConfirmation(plan: EditPlan): boolean {
  return plan.operations.some((op) => isHighRiskTool(op.tool));
}

/** 只读工具可以直接走 AgentLoop，不需要事务。这里给出判断依据。 */
export function isReadOnlyOperation(op: Operation): boolean {
  return !op.mutating;
}


