# M2 内核 API 与 addin 接线说明（@word-agent/engine）

> 任务：task-6 / M2 核心。写范围：<code>packages/engine/**</code>、本文件。未改 addin/tools/intel/extensions/protocol 源码，未 commit/push。
> 构建产物：<code>packages/engine/dist</code>（addin 通过包名 <code>@word-agent/engine</code> 解析到它；engine 源码更新后需重新 build）。

## 0. 结论速览

- <code>packages/engine</code> 现在是唯一编排内核：策略判定 + 策略闸门、计划构建/授权/影响/对照、上下文预算与检索、文档对话、工具循环、计划执行与回滚记账、Skill 解析/选择。addin 之后只保留 UI、Office.js 适配器与薄包装。
- 旧的死代码已删除：AgentLoop（agent/agentLoop）、CapabilityRegistry、ToolRouter/DEFAULT_ROUTES、TransactionManager、settings（DEFAULT_SETTINGS/validateSettings/resolveProviderCapability）、errors（EngineError 等）及其测试。
- 保留 PolicyEngine（<code>policy/policyEngine.ts</code>）及 <code>policyEngine.test.ts</code>、<code>scopeVersion.test.ts</code>；行为未改。
- 依赖边界：engine 只依赖 <code>@word-agent/protocol</code> 与 <code>@word-agent/intel</code>（仅 injection 两个函数）。**不依赖 tools / addin / extensions / node:* / React / Office.js / IndexedDB / fetch**。<code>tsconfig.lib</code> 仅新增 DOM 以提供 AbortSignal 类型，不引入运行时代码。
- 实际验证（本机真实运行）：
  - <code>pnpm --config.verify-deps-before-run=false --filter @word-agent/engine run build</code> → 通过（exit 0）
  - <code>pnpm --config.verify-deps-before-run=false --filter @word-agent/engine run typecheck</code> → 通过（exit 0）
  - <code>pnpm --config.verify-deps-before-run=false --filter @word-agent/engine run test</code> → **22 个测试文件 / 360 个测试全部通过**（exit 0）
  - 构建后运行时导出 **66 个具名符号，无 default export**。
- 注意：<code>protocol/dist</code> 在本任务开始时是旧产物（不含 lead 新移入的 NodeLookup/NodeQuery）。为让 engine 能按「NodeLookup 从 protocol 导入」编译，我执行了 <code>pnpm --filter @word-agent/protocol run build</code> 刷新生成物（未改 protocol 源码）。

## 1. 文件布局

~~~text
packages/engine/src/
  index.ts                        公共出口（export *，66 个运行时导出）
  plan/planBuilder.ts             计划构建（原 addin/agent/planBuilder.ts，纯逻辑原样迁入）
  plan/authorization.ts           isPlanStillApproved（从 toolLoop 拆出，避免 execution→agent 反向依赖）
  plan/planImpact.ts              预计影响 + 结构性冲突（原 addin/ui/planImpact.ts；新增可选文案端口）
  plan/planDiff.ts                修改对照（原 addin/ui/planDiff.ts；新增可选文案端口）
  policy/policyEngine.ts          保留的九步策略引擎（未改）
  policy/policyGate.ts            策略闸门（原 addin/agent/policyGate.ts；改为同包 PolicyEngine + 结构化最小 ctx）
  context/contextBudget.ts        工具结果裁剪 + 提示注入扫描（原 addin/agent/contextBudget.ts，原样）
  context/roundAggregator.ts      流式事件聚合（原 addin/agent/roundAggregator.ts；仅改 StreamRoundResult import 路径）
  context/search.ts               检索匹配与排序（原 addin/agent/search.ts，原样）
  context/pageCoverage.ts         留白覆盖摘要（原 addin/agent/pageCoverage.ts，原样）
  agent/toolLoop.ts               工具循环（原 addin/agent/toolLoop.ts；泛型 Ctx + 注入 execution/messages）
  chat/documentChat.ts            文档对话计划（原 addin/agent/documentChat.ts；全 I/O 端口化 + 工厂）
  execution/planExecutor.ts       计划执行内核（原 addin/agent/planExecutor.ts；泛型 Ctx + runtime 端口）
  skills/types.ts, parse.ts       原 extensions/skills 的解析与类型（lead 已复制；parse.ts 含 withSource）
  skills/builtin.ts               loadBuiltinSkills/selectSkills/buildSkillContext/MAX_*（原 addin/agent/skills.ts 纯逻辑）
  skills/index.ts                 skills 子出口
  skills/*.test.ts, 其余 *.test.ts
packages/engine/skills/*.md       三份内置 Skill 原文（addin 继续用 ?raw 导入它们）
~~~

## 2. 最终导出清单与签名

以下均为具名导出；index 另有类型导出。运行时共 66 个（见 §7 清单）。

### 2.1 策略（policy）

~~~ts
// policy/policyEngine.ts（未改）
export interface PolicyRequest { plan: EditPlan; tool: ToolSpec; args: Record<string, unknown>; session: OfficeDocumentSession;
  approvedPlanHash: string | null; scope?: ScopeAuthorization; protectedRegions: ProtectedRegion[];
  targetAnchorIds: string[]; operationCountSoFar: number; }
export interface PolicyEngineOptions { highRiskTools?: readonly string[]; now?: () => Date; }
export function maxRiskLevel(a: RiskLevel, b: RiskLevel): RiskLevel;
export class PolicyEngine { constructor(opts?: PolicyEngineOptions); evaluate(req: PolicyRequest): PolicyDecision; }

// policy/policyGate.ts
export interface PolicyGateResult { allow: boolean; reason: string | null; code: string | null; requiresConfirmation: boolean; }
/** 最小结构化 ctx：不再 import addin ToolExecutionContext */
export interface PolicyGateContext { sessionTracker: { current: OfficeDocumentSession }; scope?: ScopeAuthorization | null; }
export function buildPolicyRequest(input: {
  plan: EditPlan; tool: ToolSpec; args: Record<string, unknown>; session: OfficeDocumentSession;
  scope?: ScopeAuthorization | null; protectedRegions?: ProtectedRegion[]; targetAnchorIds?: string[]; operationCountSoFar?: number;
}): PolicyRequest;
export function checkPolicy(engine: PolicyEngine, input: /* 同上 */): PolicyGateResult;
export function targetAnchorIdsOf(args: Record<string, unknown>): string[];
export function rangeAnchorIdsOf(range: unknown): string[];
export const MAX_RANGE_EXPANSION = 200;
export const defaultPolicyEngine: PolicyEngine;
export function protectedRegionsFor(input: { bibliographyIndexes: number[] }): ProtectedRegion[];
export function policyContextOf(ctx: PolicyGateContext): { session: OfficeDocumentSession; scope: ScopeAuthorization | null };
~~~
语义/默认值/顺序/拒绝文案未改；policyContextOf 只读取 ctx.sessionTracker.current 与 ctx.scope。

### 2.2 计划（plan）

~~~ts
// plan/planBuilder.ts（原样迁移；导出名/默认值/文案不变）
export interface BuildPlanInput { documentId: string; baseVersion: string; expectedCurrentVersion: string; intent: string;
  calls: ToolCall[]; specs: Map<string, ToolSpec>; protectedRegions?: ProtectedRegion[];
  protectedRegionsKnown?: boolean; budget?: EditPlan["budget"]; }
export function deriveRiskLevel(calls: ToolCall[], specs: Map<string, ToolSpec>): RiskLevel;
export function parseToolArguments(raw: string): Record<string, unknown>;
export function isExecutableCall(call: ToolCall, specs: Map<string, ToolSpec>): { ok: boolean; reason?: string };
export function toOperation(call: ToolCall, spec: ToolSpec | undefined, index: number): Operation;
export function buildEditPlan(input: BuildPlanInput): EditPlan;
export function hashPlan(plan: EditPlan): string;
export function approvePlan(plan: EditPlan, now?: Date): EditPlan;
export function createScopeAuthorization(input: { documentId: string; documentVersion: string; allowedTools: string[];
  maxOperations?: number; maxChangedNodes?: number; riskCeiling?: "low" | "medium"; ttlMinutes?: number; now?: Date }): ScopeAuthorization;
export function isCallWithinScope(input: { scope: ScopeAuthorization | null; call: ToolCall; specs: Map<string, ToolSpec>;
  executedOperations: number; now?: Date }): boolean;
export function createDefaultScope(input: { documentId: string; documentVersion: string; allowedTools: string[]; now?: Date }): ScopeAuthorization;
export function planHasHighRisk(plan: EditPlan): boolean;
export function summarizePlan(plan: EditPlan): string;

// plan/authorization.ts
export function isPlanStillApproved(plan: EditPlan): boolean; // 同时从 toolLoop 与根出口再导出

// plan/planImpact.ts
export interface PlanImpactMessages {
  readOnly(n: number): string;                  // 原 planImpact.readOnly
  structuralConflict(): string;                 // 原 planImpact.structuralConflict
  mutate(targets: number, ops: number): string; // 原 planImpact.mutate
  withReadOnly(base: string, n: number): string; // 原 planImpact.withReadOnly
}
export const DEFAULT_PLAN_IMPACT_MESSAGES: PlanImpactMessages; // 复刻 zh-CN t() 输出
export function affectedTargetsOf(operation: Pick<Operation, "arguments">): number;
export function shiftsParagraphIndexes(op: { tool: string; arguments?: Record<string, unknown> }): boolean;
export function structuralConflictOf(operations: readonly (Pick<Operation, "mutating"> & { tool?: string; arguments?: Record<string, unknown> })[]): boolean;
export function describeImpact(operations: readonly (Pick<Operation, "mutating" | "arguments"> & { tool?: string })[], messages?: PlanImpactMessages): string;

// plan/planDiff.ts
export interface NodeSource { getNode(anchorId: string): DocumentNode | undefined; }
export interface PlanDiff { before: string; after: string; }
export interface PlanDiffMessages {
  endOfDocument(): string;          // 原 planDiff.endOfDocument
  empty(): string;                  // 原 planDiff.empty
  selection(): string;              // 原 planDiff.selection
  deleteSummary(n: number): string; // 原 planDiff.deleteSummary
}
export const DEFAULT_PLAN_DIFF_MESSAGES: PlanDiffMessages; // 复刻 zh-CN t() 输出
export function buildPlanDiff(operations: readonly { tool: string; arguments: Record<string, unknown> }[],
  nodes: NodeSource | null, selectionText?: string, messages?: PlanDiffMessages): PlanDiff | null;
~~~
说明：describeImpact 原直接调用 addin 的 t()；现在默认输出与 zh-CN 逐字一致，addin 若要 en-US 必须传 messages（见 §4.4）。buildPlanDiff 同理，messages 是第 4 个可选参数。

### 2.3 上下文（context）

~~~ts
// context/contextBudget.ts（原样；依赖 @word-agent/intel 的 scanForInjection/formatInjectionWarning）
export const TOOL_RESULT_BUDGET_CHARS = 20000;
export interface TruncationInfo { truncated: boolean; originalChars: number; finalChars: number; droppedFields: string[]; }
export interface CompactResult { content: string; truncation: TruncationInfo; injection: InjectionScanResult; }
export function compactToolResult(result: { ok: boolean; data?: unknown; error?: unknown; warnings?: string[]; verification?: unknown },
  budgetChars?: number): CompactResult;

// context/roundAggregator.ts
export class RoundAggregator { accept(event: StreamEvent): void; finish(): StreamRoundResult; get accumulatedText(): string; }
export function toGatewayTools(specs: Array<{ name: string; description: string; inputSchema: unknown }>):
  Array<{ name: string; description: string; parameters: unknown }>;

// context/search.ts
export function normalizeForSearch(text: string, caseSensitive?: boolean): string;
export function tokenizeQuery(query: string, caseSensitive?: boolean): string[];
export interface SearchableNode { anchorId: string; text: string; type?: string; chapterPath?: string[]; styleId?: string; }
export const UNINDEXED_NODE_TYPES: ReadonlyMap<string, string>;
export function nodeTypeHintOf(nodeType: string | null | undefined): string | null;
export interface SearchHit<T extends SearchableNode = SearchableNode> { node: T; score: number; matchedTokens: string[]; }
export function searchNodes<T extends SearchableNode>(nodes: readonly T[], query: string, limit?: number,
  options?: { caseSensitive?: boolean }): SearchHit<T>[];

// context/pageCoverage.ts
export interface AnalyzedCoverage { pageCount: number; documentPageCount?: number; analyzedPageCount?: number; analyzedRange?: { from: number; to: number }; }
export interface CoverageSummary { totalPages: number; analyzedPages: number; partial: boolean; rangeText: string; samplingWarning?: string; }
export function summarizeCoverage(analyzed: AnalyzedCoverage): CoverageSummary;
~~~

### 2.4 工具循环（agent/toolLoop.ts）

~~~ts
export type LoopMode = "ask" | "edit" | "agent";
export interface ToolExecutionPort<Ctx = unknown> {
  execute(tool: string, args: Record<string, unknown>, ctx: Ctx, spec: ToolSpec | undefined): Promise<ToolResult>;
  isMutating(tool: string, spec: ToolSpec | undefined): boolean;
}
export interface ToolLoopMessages {
  askWriteDenied(): string; invalidArguments(): string; defaultPlanIntent(): string; budgetExhausted(maxRounds: number): string;
}
export const DEFAULT_TOOL_LOOP_MESSAGES: ToolLoopMessages; // 迁移前中文文案逐字一致
export interface ToolCallRecord { callId: string; name: string; argumentsSummary: string; mutating: boolean;
  status: "pending" | "running" | "ok" | "error" | "planned"; result?: ToolResult; durationMs?: number;
  truncated?: TruncationInfo; injection?: InjectionScanResult; }
export type LoopEvent = { type: "text"; text: string } | { type: "tool-start"; record: ToolCallRecord }
  | { type: "tool-end"; record: ToolCallRecord } | { type: "plan"; plan: EditPlan }
  | { type: "notice"; level: "info" | "warning"; message: string }
  | { type: "done"; finishReason: "complete" | "needs-approval" | "budget" | "cancelled" | "error"; error?: { code: string; message: string } };
export interface StreamRoundResult { text: string; toolCalls: ToolCall[]; finishReason: string; }
export interface ToolLoopDeps<Ctx = unknown> {
  streamRound(input: { messages: ChatMessage[]; tools: ToolSpec[] }): AsyncIterable<
    { type: "delta"; text: string } | { type: "round"; result: StreamRoundResult } | { type: "error"; message: string; code?: string }>;
  makeContext(): Promise<Ctx>;
  specs: Map<string, ToolSpec>;
  execution: ToolExecutionPort<Ctx>;              // 新增必填：原静态 import executeTool/isMutatingTool 的端口化
  exposedTools?: ToolSpec[];
  planIdentity(): Promise<{ documentId: string; baseVersion: string; expectedCurrentVersion: string }>;
  protectedRegions?(): Promise<ProtectedRegion[]>;
  isWithinScope?(call: ToolCall): boolean;
  guardDirectWrite?(call: ToolCall): Promise<true | string>;
  maxRounds?: number;                            // 默认 64
  signal?: AbortSignal;
  messages?: Partial<ToolLoopMessages>;          // 新增可选：覆盖工具循环自身生成的文案
}
export function summarizeArguments(raw: string, maxLength?: number): string;
export function runToolLoop<Ctx = unknown>(input: { messages: ChatMessage[]; mode: LoopMode },
  deps: ToolLoopDeps<Ctx>): AsyncGenerator<LoopEvent, void, undefined>;
export { isPlanStillApproved } from "../plan/authorization.js";
~~~
行为保持：模式过滤、只读直执行、ask 防御拒绝、agent 范围内 guardDirectWrite → 执行、越界/编辑转计划、protectedRegionsKnown 失败标 false、轮数上限、取消、流错误、tool 消息裁剪+注入扫描、SchemaValidation/PolicyDenied 错误码与默认上限 64 全部未变。仅把 executeTool/isMutatingTool 调用替换为 deps.execution.execute/isMutating，并让循环自身的中文文案可经 messages 覆盖。

### 2.5 文档对话（chat/documentChat.ts）

~~~ts
export interface ChatSessionTracker { current: OfficeDocumentSession; }
export interface DocumentTurn { session: OfficeDocumentSession; tracker: { current: OfficeDocumentSession };
  snapshot: DocumentSnapshot; index: NodeLookup; coverage: { total: number; live: boolean }; }
export interface DocumentSource { anchorId: string; text: string; textHash: string; documentId: string; fullName: string | null; }
export interface SelectionTarget { id: string; anchorId: string; text: string; } // 最小结构；addin SelectionTarget 可直接传入
export type ChatTask = { kind: "lookup"; query: string } | { kind: "outline" | "question" | "rewrite" | "citations" | "headings" | "conversation" };
export interface CitationScanInputNode { anchorId: string; text: string; type: string; }
export interface CitationScanPortResult { citations: ReadonlyArray<{ anchorId: string }>; bibliographyIndexes: number[]; }
export type ScanCitationsPort = (input: { nodes: CitationScanInputNode[] }) => CitationScanPortResult | Promise<CitationScanPortResult>;
export interface DocumentChatMessages {
  docReadOnly(): string;              // chat.documentReadOnly
  writeCoverage(): string;            // chat.writeCoverage
  rewriteSelectText(): string;        // chat.rewrite.selectText
  rewriteProtected(): string;         // chat.rewrite.protected
  planCheck(): string;                // chat.planCheck
  planStale(): string;                // chat.planStale
  rewriteReadback(): string;          // chat.rewrite.readback
  rewriteSelectionChanged(): string;  // chat.rewrite.selectionChanged
}
export interface DocumentChatPorts { messages: DocumentChatMessages; scanCitations: ScanCitationsPort; specs: Map<string, ToolSpec>; }
export interface DocumentChat {
  bindChatPlan(plan: EditPlan, document: DocumentTurn, selection: SelectionTarget | null): EditPlan;
  validateChatPlan(plan: EditPlan, document: DocumentTurn, selection: SelectionTarget | null): void;
  prepareChatPlan(document: DocumentTurn, intent: string, kind: "citations" | "headings" | "rewrite",
    selection: SelectionTarget | null, rewrittenText?: string): Promise<{ plan: EditPlan | null; count: number }>;
}
export function identifyChatTask(text: string): ChatTask; // 纯函数，正则与迁移前一致
export function bodyNodes(document: DocumentTurn): DocumentNode[];
export function documentSources(document: DocumentTurn, anchorIds: Iterable<string>): DocumentSource[];
export function createDocumentChat(ports: DocumentChatPorts): DocumentChat;
~~~
- 内核**不内置任何聊天文案**：所有 throw new Error(...) 与 condition.description 调 ports.messages.*；createDocumentChat 不提供默认文案，addin 必须按 locale 绑定。
- NodeLookup 从 @word-agent/protocol 导入；tracker 只需 { current }。
- 逻辑保持：只读/正文不完整/保护区未知拒绝；replace_selection 必须唯一写操作且选区不在保护区；文档签名条件 word-body-at-preview 与选区签名条件 word-selection-at-preview；bindChatPlan 后重算 planHash；prepareChatPlan 用 protectedRegionsFor(scan)、buildEditPlan；citations/headings 计数与零命中返回 { plan: null, count: 0 } 不变。

### 2.6 计划执行（execution/planExecutor.ts）

~~~ts
export interface PlanSessionTracker { refresh(): Promise<unknown>; current: OfficeDocumentSession; }
export interface PlanExecutionContext {
  host: { readOnly: boolean };
  sessionTracker?: PlanSessionTracker | null;
  scope?: ScopeAuthorization | null;
  signal?: AbortSignal;
  persistSnapshots?: boolean;
  snapshot?: { baseUrl: string; token: string } | null;
}
export interface UndoOutcome { ok: boolean; times: number; requested: number; truncated: boolean; }
export interface UndoPort { undo(times: number): Promise<UndoOutcome>; }
export interface SnapshotCaptureResult { ref: SnapshotRef | null; error?: string | null; }
export interface PlanExecutionRuntime<Ctx extends PlanExecutionContext = PlanExecutionContext> extends UndoPort {
  getToolSpec(name: string): ToolSpec | undefined;
  executeTool(tool: string, args: Record<string, unknown>, ctx: Ctx, spec: ToolSpec | undefined): Promise<ToolResult>;
  captureSnapshot?(ctx: Ctx, input: { txId: string; signal?: AbortSignal }): Promise<SnapshotCaptureResult>;
}
export interface ExecutePlanOptions { dryRun?: boolean; beforeWrite?: () => Promise<void>; confirmedOperationIds?: readonly string[]; }
export interface OperationResult { operationId: string; tool: string; ok: boolean; error?: { code: string; message: string };
  durationMs: number; warnings?: string[]; verification?: VerificationResult; undoSteps?: number;
  changeCounts?: { changed: number; already: number }; changedTargets?: string[]; partial?: boolean; writeUncertain?: boolean; }
export interface ExecutionResult { ok: boolean; applied: number; total: number; results: OperationResult[]; stoppedAt: string | null;
  message: string; undoSteps?: number; snapshotId?: string | null; requiresConfirmation?: HighRiskConfirmation[]; }
export interface HighRiskConfirmation { operationId: string; tool: string; reason: string; targets: string[]; }
export function checkDocumentIdentity(plan: EditPlan, session: OfficeDocumentSession): string | null;
export function describeTargets(targets: readonly string[]): string;
export async function executePlan<Ctx extends PlanExecutionContext>(plan: EditPlan, ctx: Ctx,
  runtime: PlanExecutionRuntime<Ctx>, options?: ExecutePlanOptions): Promise<ExecutionResult>;
export async function rollbackApplied<Ctx extends PlanExecutionContext>(ctx: Ctx, applied: number,
  runtime: UndoPort): Promise<{ ok: boolean; message: string }>;
export function recoveryNoteOf(snapshotRef: { snapshotId: string } | null, snapshotNote: string | null): string;
export function rollbackStepsForFailure(results: readonly OperationResult[], partialSteps: number): number;
export function sumUndoSteps(results: readonly OperationResult[]): number;
export function undoStepsOf(result: { data?: unknown }): number;
~~~
签名变化只有：executePlan(plan, ctx, runtime, options?)（runtime 第 3、options 第 4）与 rollbackApplied(ctx, applied, runtime)。其余 helper 签名/语义不变；内部改用引擎的 isPlanStillApproved/checkPolicy/defaultPolicyEngine/targetAnchorIdsOf/shiftsParagraphIndexes。

行为保持清单：exact-plan 哈希闸门 → 结构性冲突（先于读文档）→ host.readOnly → 必须 refresh（失败中止）→ 文档身份/版本（换文档、只读、版本变化三种文案区分）→ 保护区未知 fail-closed → 逐写操作策略判定（Deny* 文案、高风险确认列表）→ 确认缺省拒绝、只认精确 operationId → 快照（启用条件见 §3.4）→ beforeWrite → 逐条执行（只读操作跳过且不占撤销步）→ 未知工具 CapabilityMissing + 回滚 → 失败回滚/取消回滚/writeUncertain 不猜步数 → warnings/verification/changeCounts/changedTargets/partial 原样带出 → 试运行强制注入 dryRun:true 且剔除计划参数里的 dryRun → 成功/试运行/失败消息逐字保留。

### 2.7 Skill（skills）

~~~ts
// types.ts（原样）
export type SkillPermission = "read-document" | "write-document" | "network" | "filesystem";
export const SKILL_PERMISSIONS: readonly SkillPermission[];
export type SkillSource = "builtin" | "user" | "imported";
export interface SkillManifest { name: string; description: string; version: string; allowedTools: string[]; permissions: SkillPermission[];
  body: string; source: SkillSource; path?: string; }
export interface SkillValidation { ok: boolean; errors: string[]; }
// parse.ts（原 extensions 实现 + withSource）
export function parseSkillMarkdown(raw: string): { manifest: SkillManifest; errors: string[] };
export function validateSkill(manifest: SkillManifest): SkillValidation;
export function applyImportPolicy(manifest: SkillManifest): SkillManifest;
export function withSource(manifest: SkillManifest, source: SkillSource): SkillManifest;
// builtin.ts（原 addin/agent/skills.ts 纯逻辑）
export interface BuiltinSkillRaw { id: string; raw: string; }
export interface BuiltinSkillError { id: string; errors: string[]; }
export interface BuiltinSkillsResult { skills: SkillManifest[]; errors: BuiltinSkillError[]; }
export function buildBuiltinSkills(raw: ReadonlyArray<BuiltinSkillRaw>): BuiltinSkillsResult;
export function loadBuiltinSkills(raw: ReadonlyArray<BuiltinSkillRaw>): BuiltinSkillsResult; // 兼容名；签名改为必须传 raw
export function selectSkills(skills: SkillManifest[], userText: string): SkillManifest[];
export const MAX_SKILLS_PER_TURN = 2;
export const MAX_SKILL_CHARS = 6000;
export function buildSkillContext(skills: SkillManifest[]): string;
~~~
BUILTIN_SKILLS / BUILTIN_SKILL_ERRORS 两个模块级常量**不迁入 engine**：它们依赖 Vite ?raw 的构建期内联，留在 addin 的薄包装（见 §4.5）。engine 测试通过 node:fs 读取 packages/engine/skills/*.md 验证真实三份 Skill（测试文件不进构建产物）。

## 3. 端口定义摘要

### 3.1 ToolExecutionPort<Ctx>（toolLoop）
execute(tool, args, ctx, spec)：addin 注入 executeTool（参数已由引擎 parseToolArguments 解析）；isMutating(tool, spec)：判断是否写操作。toolLoop 中 spec 来自 deps.specs.get(call.name)，未知工具时可能是 undefined（随后会先被 isExecutableCall 以 SchemaValidation 拒绝，不会进入执行）。

### 3.2 ToolLoopMessages（toolLoop）
四个可选覆盖：askWriteDenied、invalidArguments（仅当 isExecutableCall 无 reason 的兜底）、defaultPlanIntent（计划意图兜底，原「修改文档」）、budgetExhausted(maxRounds)（原轮数提示）。默认 DEFAULT_TOOL_LOOP_MESSAGES 与迁移前逐字一致；addin 不传也能保持现状。

### 3.3 DocumentChatPorts（documentChat）
- messages：8 个无参函数，一一对应 §2.5 列出的 i18n key。
- scanCitations：({ nodes }) → { citations: [{ anchorId }], bibliographyIndexes: number[] }（可同步/异步）。addin 直接传 office/pages.ts 的 scanCitations（其 CitationScanResult 结构兼容，额外字段无妨）。nodes 只来自 bodyNodes，均带 type 字段。
- specs：Map<string, ToolSpec>，addin 传 TOOL_SPEC_MAP。

### 3.4 PlanExecutionRuntime<Ctx>（planExecutor）
- getToolSpec(name)：addin 传 @word-agent/tools 的 getToolSpec。
- executeTool(tool, args, ctx, spec)：addin 传 toolExecutor 的 executeTool；args 已剔除计划里的 dryRun 并按 options.dryRun 注入。
- undo(times)：addin 传 undoDocument 或 (n) => undoDocument(n)；返回 { ok, times, requested, truncated }。
- captureSnapshot(ctx, { txId, signal? })：**仅当** !dryRun && ctx.persistSnapshots !== false && 有写操作 && ctx.snapshot 时被调用；addin 薄包装内部保持原调用：captureDocumentSnapshot({ txId, options: { gateway: ctx.snapshot, ...(signal ? { signal } : {}) } })，返回 { ref, error }（error 可为 null）。
  - 若 ctx.snapshot 为真但 runtime 没接 captureSnapshot：内核按「采集失败」处理，snapshotNote = "快照采集未接入执行运行时"，不会静默当作有快照。
  - ctx.persistSnapshots === false 时跳过采集并保留 snapshotNote = "你在设置里关闭了「持久化快照」"。
- ctx：只需 host.readOnly、sessionTracker?: { refresh(); current }、scope?、signal?、persistSnapshots?、snapshot?: { baseUrl, token } | null。addin 的 ToolExecutionContext 结构兼容，可直接作为 Ctx。

### 3.5 PlanImpactMessages / PlanDiffMessages
见 §2.2。两者都是可选尾参；默认 zh-CN 与迁移前 t() 输出逐字一致。addin 需按 locale 注入（示例见 §4.4）。

### 3.6 BuiltinSkillRaw
不是函数端口而是数据注入：{ id, raw }[]；addin 负责 ?raw 导入，engine 纯解析。

## 4. addin 侧接线指南

> 目标形态：addin 只保留 UI + Office.js 适配器 + 薄包装；所有 import 路径可继续从原 ./agent/*、./ui/* 指向薄包装，组件改动最小。以下示例是建议接法。

### 4.1 直接变薄包装 / 删除的模块

| addin 旧文件 | 处理 |
|---|---|
| agent/planBuilder.ts | 删除，改从 @word-agent/engine 导入 |
| agent/policyGate.ts | 删除/重导出；policyContextOf(ctx) 可直接接收 ToolExecutionContext（结构化兼容） |
| agent/contextBudget.ts | 删除/重导出 compactToolResult、TOOL_RESULT_BUDGET_CHARS |
| agent/roundAggregator.ts | 删除/重导出 RoundAggregator、toGatewayTools |
| agent/search.ts | 删除/重导出 searchNodes、nodeTypeHintOf、UNINDEXED_NODE_TYPES 等 |
| agent/pageCoverage.ts | 删除/重导出 summarizeCoverage |
| ui/planImpact.ts | 薄包装：绑定 t() 的 PlanImpactMessages（见 §4.4） |
| ui/planDiff.ts | 薄包装：绑定 t() 的 PlanDiffMessages |
| agent/documentChat.ts | 薄包装：createDocumentChat({ messages: t 绑定, scanCitations, specs: TOOL_SPEC_MAP })（见 §4.3） |
| agent/skills.ts | 保留 ?raw 导入 + buildBuiltinSkills + 模块级常量（见 §4.5） |
| agent/toolLoop.ts | 薄包装：重导出 runToolLoop、summarizeArguments、isPlanStillApproved、DEFAULT_TOOL_LOOP_MESSAGES 等；或让调用方直接 import engine |
| agent/planExecutor.ts | 薄包装：组装 PlanExecutionRuntime<ToolExecutionContext> 并导出绑定版 executePlan/rollbackApplied 与所有 helper（见 §4.6） |

agentClient.ts：RoundAggregator/toGatewayTools/parseToolArguments/protectedRegionsFor 改从 @word-agent/engine 导入；TOOL_SPEC_MAP 仍留在 addin；createAgentDeps 中增加 execution 端口（见 §4.2）。
ui/ChatPanel.tsx、ui/EditPlanCard.tsx：approvePlan、targetAnchorIdsOf 从 engine 导入；describeImpact/buildPlanDiff/executePlan 继续从薄包装导入即可；SelectionTarget（addin）传给 engine 的 bindChatPlan/validateChatPlan/prepareChatPlan 无需转换；DocumentTurn 可直接用 engine 类型（tracker 仅需 current）。EditPlanCard.tsx:80 现在 export { describeImpact } from "./planImpact.js"，薄包装保持该导出。

### 4.2 createAgentDeps / runToolLoop 注入示例

~~~ts
// apps/addin/src/agent/agentClient.ts
import { RoundAggregator, toGatewayTools, parseToolArguments, protectedRegionsFor,
  type ToolLoopDeps, type ToolExecutionPort, type StreamRoundResult } from "@word-agent/engine";
import { getToolSpec } from "@word-agent/tools";
import { executeTool, isMutatingTool } from "./toolExecutor.js";
import type { ToolExecutionContext } from "./toolExecutor.js";

const execution: ToolExecutionPort<ToolExecutionContext> = {
  execute: (tool, args, ctx, spec) => executeTool(tool, args, ctx, spec),
  isMutating: (tool, spec) => {
    // addin 的 isMutatingTool(undefined) 返回 false；先按名字回查，未知工具保守视为写操作
    // （toolLoop 会先用 isExecutableCall 拒绝未知工具，这里只影响 Tool Trace 的 mutating 标记）。
    const resolved = spec ?? getToolSpec(tool);
    return resolved ? isMutatingTool(resolved) : true;
  },
};

// 在 createAgentDeps 返回的 ToolLoopDeps<ToolExecutionContext> 上补 execution；
// 其余 streamRound/makeContext/specs/exposedTools/planIdentity/protectedRegions/
// isWithinScope/guardDirectWrite/maxRounds/signal 保持原实现。
// 如需英文，另加 messages: { askWriteDenied: () => t("..."), ... }（可选，不传=原中文）。
~~~
runToolLoop<ToolExecutionContext>({ messages, mode }, deps) 的调用与事件消费无需改动。

### 4.3 documentChat 薄包装示例

~~~ts
// apps/addin/src/agent/documentChat.ts（变薄后）
import { createDocumentChat } from "@word-agent/engine";
import { t } from "../i18n/index.js";
import { scanCitations } from "../office/pages.js";
import { TOOL_SPEC_MAP } from "./agentClient.js";

export const { bindChatPlan, validateChatPlan, prepareChatPlan } = createDocumentChat({
  messages: {
    docReadOnly: () => t("chat.documentReadOnly"),
    writeCoverage: () => t("chat.writeCoverage"),
    rewriteSelectText: () => t("chat.rewrite.selectText"),
    rewriteProtected: () => t("chat.rewrite.protected"),
    planCheck: () => t("chat.planCheck"),
    planStale: () => t("chat.planStale"),
    rewriteReadback: () => t("chat.rewrite.readback"),
    rewriteSelectionChanged: () => t("chat.rewrite.selectionChanged"),
  },
  scanCitations,                 // CitationScanResult 结构兼容最小端口
  specs: TOOL_SPEC_MAP,
});
export { identifyChatTask, bodyNodes, documentSources,
  type DocumentTurn, type DocumentSource, type SelectionTarget } from "@word-agent/engine";
~~~
注意：documentChat.ts 与 agentClient.ts 现有循环依赖（documentChat → TOOL_SPEC_MAP，agentClient → RoundAggregator）；engine 化后 agentClient 不再 import addin documentChat，因此该循环应自然消失。若仍报循环初始化问题，可把 TOOL_SPEC_MAP 移到一个无依赖的 toolSpecs.ts。

### 4.4 planImpact / planDiff 文案端口

~~~ts
// apps/addin/src/ui/planImpact.ts
import { describeImpact as describeImpactCore, affectedTargetsOf, shiftsParagraphIndexes,
  structuralConflictOf, DEFAULT_PLAN_IMPACT_MESSAGES, type PlanImpactMessages } from "@word-agent/engine";
import { t } from "../i18n/index.js";

const messages: PlanImpactMessages = {
  readOnly: (n) => t("planImpact.readOnly", { n }),
  structuralConflict: () => t("planImpact.structuralConflict"),
  mutate: (targets, ops) => t("planImpact.mutate", { targets, ops }),
  withReadOnly: (base, n) => t("planImpact.withReadOnly", { base, n }),
};
export function describeImpact(operations: Parameters<typeof describeImpactCore>[0]): string {
  return describeImpactCore(operations, messages);
}
export { affectedTargetsOf, shiftsParagraphIndexes, structuralConflictOf };

// apps/addin/src/ui/planDiff.ts
import { buildPlanDiff as buildPlanDiffCore, type NodeSource, type PlanDiff, type PlanDiffMessages } from "@word-agent/engine";
import { t } from "../i18n/index.js";
const messages: PlanDiffMessages = {
  endOfDocument: () => t("planDiff.endOfDocument"),
  empty: () => t("planDiff.empty"),
  selection: () => t("planDiff.selection"),
  deleteSummary: (n) => t("planDiff.deleteSummary", { n }),
};
export function buildPlanDiff(operations: Parameters<typeof buildPlanDiffCore>[0], nodes: NodeSource | null, selectionText?: string): PlanDiff | null {
  return buildPlanDiffCore(operations, nodes, selectionText, messages);
}
~~~
（若暂时不包，直接 re-export 也能通过原中文测试，但 en-US 下会显示中文——务必在 M2 接线上绑定 t()。）

### 4.5 skills 薄包装示例

~~~ts
// apps/addin/src/agent/skills.ts（变薄后仍需 Vite ?raw）
import { buildBuiltinSkills, selectSkills, buildSkillContext, MAX_SKILLS_PER_TURN, MAX_SKILL_CHARS } from "@word-agent/engine";
import citationFormatting from "../../../../packages/engine/skills/citation-formatting.md?raw";
import thesisLayout from "../../../../packages/engine/skills/thesis-layout.md?raw";
import pageDiagnosis from "../../../../packages/engine/skills/page-diagnosis.md?raw";

const loaded = buildBuiltinSkills([
  { id: "citation-formatting", raw: citationFormatting },
  { id: "thesis-layout", raw: thesisLayout },
  { id: "page-diagnosis", raw: pageDiagnosis },
]);
export const BUILTIN_SKILLS = loaded.skills;       // 保持既有导入方（ChatPanel/diagnostics probes/agentClient.test）不变
export const BUILTIN_SKILL_ERRORS = loaded.errors;
export { selectSkills, buildSkillContext, MAX_SKILLS_PER_TURN, MAX_SKILL_CHARS };
~~~
注意 md 文件位置从 packages/extensions/skills/*.md 变为 packages/engine/skills/*.md；不要在 addin 再复制一份，避免两份漂移。

### 4.6 planExecutor 薄包装示例（executePlan 注入端口）

~~~ts
// apps/addin/src/agent/planExecutor.ts（变薄后）
import {
  executePlan as executePlanCore, rollbackApplied as rollbackAppliedCore,
  type ExecutePlanOptions, type PlanExecutionRuntime, type UndoOutcome,
} from "@word-agent/engine";
import { getToolSpec } from "@word-agent/tools";
import { captureDocumentSnapshot } from "../office/snapshot.js";
import { undoDocument } from "../office/undo.js";
import type { ToolExecutionContext } from "./toolExecutor.js";
import { executeTool } from "./toolExecutor.js";

const runtime: PlanExecutionRuntime<ToolExecutionContext> = {
  getToolSpec,
  executeTool: (tool, args, ctx, spec) => executeTool(tool, args, ctx, spec),
  undo: (times): Promise<UndoOutcome> => undoDocument(times),
  captureSnapshot: (ctx, { txId, signal }) => {
    // 引擎只在 ctx.snapshot 为真时调用；这里保留原 captureDocumentSnapshot 的参数形状。
    const gateway = ctx.snapshot!;
    return captureDocumentSnapshot({ txId, options: { gateway, ...(signal ? { signal } : {}) } });
  },
};

export function executePlan(plan: Parameters<typeof executePlanCore>[0], ctx: ToolExecutionContext, options: ExecutePlanOptions = {}) {
  return executePlanCore(plan, ctx, runtime, options);
}
export function rollbackApplied(ctx: ToolExecutionContext, applied: number) {
  return rollbackAppliedCore(ctx, applied, runtime);
}
export { describeTargets, checkDocumentIdentity, recoveryNoteOf, rollbackStepsForFailure,
  sumUndoSteps, undoStepsOf, type OperationResult, type ExecutionResult, type HighRiskConfirmation } from "@word-agent/engine";
~~~
- captureDocumentSnapshot 返回 { ref, error: string | null, byteSize }，结构满足 SnapshotCaptureResult（error 允许 null）。
- EditPlanCard 的 beforeWrite 回调（重新读文档 + validateChatPlan）与 confirmedOperationIds 仍通过 options 传入，无需改。
- executePlan 里 defaultPolicyEngine 仍是模块单例；addin 无需也不应再 new 一份给执行器。

## 5. 迁移文件 / 测试对照与删除清单

### 5.1 engine 新增/迁移源文件
见 §1。另删除旧死代码：
- src/errors.ts、src/errors.test.ts（EngineError/TransactionStateError/PolicyDeniedError/BudgetExceededError/DocumentChangedError/DuplicateOperationError/TransactionNotFoundError）
- src/agent/agentLoop.ts、src/agent/agentLoop.test.ts（AgentLoop/groupByParallelism）
- src/capability/registry.ts、registry.test.ts（CapabilityRegistry）
- src/router/toolRouter.ts、toolRouter.test.ts（ToolRouter/DEFAULT_ROUTES/routeCategoryFor/adapterUsable）
- src/transaction/transactionManager.ts、transactionManager.test.ts（TransactionManager）
- src/settings/settings.ts、settings.test.ts（DEFAULT_SETTINGS/validateSettings/resolveProviderCapability）
- src/index.ts 重写为 14 个 export *；src/index.test.ts 重写为导出清单 + 无 default + 旧符号不存在断言。
保留：src/policy/policyEngine.ts、policyEngine.test.ts、scopeVersion.test.ts（未改）。

### 5.2 engine 测试（22 文件 / 360 用例）
| engine 测试 | 来源/说明 |
|---|---|
| policy/policyEngine.test.ts、policy/scopeVersion.test.ts | 原有，保留 |
| policy/policyGate.test.ts | 迁自 addin policyGate.test；新增 policyContextOf 最小 ctx 测试 |
| plan/planBuilder.test.ts、plan/scope.test.ts | 迁自 addin 同名测试（原样） |
| plan/planImpact.test.ts | 迁自 addin ui/planImpact.test；新增 shifts/structuralConflict/英文端口测试 |
| plan/planDiff.test.ts | 迁自 addin ui/planDiff.test；新增文案端口/边界测试 |
| context/contextBudget.test.ts | 迁自 addin 同名测试（原样） |
| context/roundAggregator.test.ts | 迁自 addin 同名测试 |
| context/search.test.ts、nodeTypeHints.test.ts | 迁自 addin 同名测试 |
| context/pageCoverage.test.ts | 迁自 addin 同名测试 |
| agent/toolLoop.test.ts | 迁自 addin toolLoop.test，改为注入假 ToolExecutionPort<TestCtx>；补强 tool 消息往返、ask 防御拒绝、guard 放行/拒绝、流错误/取消、messages 端口覆盖等 |
| agent/protectedKnown.test.ts | 迁自 addin 同名测试，补 execution 端口 |
| chat/documentChat.test.ts | 迁自 addin documentChat.test（26 例）；用**假 scanCitations 端口**复刻引用扫描口径；新增 identifyChatTask、端口文案、绑定/校验失败分支、rewrite 选区前置条件等 |
| execution/planExecutor.test.ts | 重写/迁移 addin planExecutor.test 的行为断言（37 例）：全部前置闸门、高风险确认、失败/取消回滚、部分写入、writeUncertain、试运行、dryRun 注入、快照启用/失败、beforeWrite、元信息带出；用假 runtime 端口，不依赖 Office.js |
| execution/rollback.test.ts | 由 addin rollback.test 口径改写为假 undo 端口（全额/部分/零步/抛错） |
| execution/structuralConflict.test.ts | 迁自 addin structuralConflict.test；补强非冲突计划真正执行成功、取消/确认前置断言 |
| execution/undoSteps.test.ts | 迁自 addin undoSteps.test（原样） |
| skills/skills.test.ts | 迁自 addin skills.test；用 node:fs 读 packages/engine/skills/*.md（非 ?raw），新增坏文件跳过、空输入、来源策略等 |
| skills/parse.test.ts | 迁自原 extensions parse.test（28 例） |
| index.test.ts | 新导出清单 + 无 default + 旧符号已移除 |

### 5.3 addin 侧测试处理建议
**可删除（engine 已覆盖等价行为）**：planBuilder.test.ts、scope.test.ts、policyGate.test.ts、contextBudget.test.ts、roundAggregator.test.ts、search.test.ts、nodeTypeHints.test.ts、pageCoverage.test.ts、planImpact.test.ts、planDiff.test.ts、protectedKnown.test.ts、toolLoop.test.ts、undoSteps.test.ts、structuralConflict.test.ts（engine 版已用 fake runtime 完整覆盖；若保留可作真实 toolExecutor 的 wrapper 冒烟）、skills.test.ts（engine 版已用真实 md 验证解析；addin 若想验证 ?raw 内联，可保留一个只断言 BUILTIN_SKILLS.length === 3 && BUILTIN_SKILL_ERRORS.length === 0 的冒烟用例）、documentChat.test.ts 的纯逻辑部分（推荐整份改造为真实 scanCitations 的 wrapper 集成测试并保留）。
**建议保留/适配为 addin 集成测试（engine 版无法覆盖真实适配器）**：
- apps/addin/src/agent/planExecutor.test.ts：原文件依赖真实 executeTool + 模拟 Word.run + 真实 getToolSpec，验证薄包装 runtime 注入后从 executePlan 到 toolExecutor/Office.js mock 的端到端行为（尤其「中途失败真实撤销」「真实 insert_text 未校验结果」「试运行不写文档」）。应改为 import 薄包装 executePlan/approvePlan，保留 Office mock。
- apps/addin/src/agent/rollback.test.ts：验证 undoDocument 的真实 Word 撤销栈口径经薄包装 rollbackApplied 透传。
- apps/addin/src/agent/documentChat.test.ts：验证真实 scanCitations（office/pages.ts）接入端口后 citations/bibliography 计数与保护区域。
- apps/addin/src/agent/skills.test.ts、agentClient.test.ts：验证 ?raw 模块级 BUILTIN_SKILLS/BUILTIN_SKILL_ERRORS 与 ChatPanel 使用的旧导出名仍可用。
- 其余未迁移的 addin 集成测试（toolExecutor/guardDirectWrite/readParagraphs/undoCallSites/runModePersistence 等）不在本任务写范围，但其 import 需随薄包装调整（例如 runModePersistence 的 identifyChatTask 从薄包装 re-export 取；validateSettings 来自 addin state/settings.ts 未动）。

## 6. 取舍与遗留

1. **i18n（M3 收口）**：
   - planImpact/planDiff 已提供可选文案端口并保留 zh-CN 默认值；**addin 必须按 §4.4 绑定 t()**，否则 en-US 界面会显示中文。
   - toolLoop 自身生成的四类文案可经 messages 端口覆盖（默认中文逐字保留）；是否以及如何按 locale 传入由 addin 接线决定。
   - planExecutor 的策略/回滚/恢复消息、planBuilder 的参数与校验原因、policyEngine 的拒绝理由、toolExecutor 返回的 warnings/errors 仍是原中文硬编码；本次保持行为等价，未做全量 i18n（按要求留 M3）。
   - documentChat 无默认文案，全部走端口；DEFAULT_PLAN_*_MESSAGES 是唯一内置中文 UI 文案（仅为默认行为等价）。
2. **rollbackStepsForFailure 既有重复计数（未改，标识风险）**：失败操作结果在 results[] 中会带 undoSteps = data.undoSteps（确认写入步数），sumUndoSteps(results) 会把它计入；随后 rollbackStepsForFailure(results, partialSteps) 又加一次 partialSteps。按迁移前实现，部分写入失败（成功 2 + 失败步确认写入 3）会调用 undo(8) 而非 5。engine 测试 planExecutor.test.ts 已用注释与断言 [8] 钉住当前实际行为；修复它属于行为变更，建议 M3 单独评估（多退可能吃掉用户自己的编辑，与「只退确认步数」注释不符）。
3. **快照端口缺失行为**：ctx.snapshot 为真但 runtime 未提供 captureSnapshot 时按采集失败处理，新增唯一错误串 "快照采集未接入执行运行时"（仅误接线时出现）；addin 按 §4.6 接上即不会触发。其余快照错误信息（captured.error、关闭持久化提示）保持原文。
4. **isMutating(tool, spec)**：addin 的 isMutatingTool(undefined) 返回 false；建议薄包装对未解析到 spec 的未知工具返回 true（失败关闭展示）。不影响安全：未知工具在 toolLoop 中先被 isExecutableCall 以 SchemaValidation 拒绝，不会进入执行端口；仅影响 tool-end 记录的 mutating 标记。
5. **documentChat 引用扫描留在 addin**：engine 不复制 citation 正则与参考文献标题表；引用分析的精确行为由 addin 注入的 scanCitations 决定。engine 单测用假端口只验证 prepareChatPlan 对 scan 结果（count、anchorIds、protectedRegions）的消费与绑定/校验逻辑；**真实 scanCitations 的行为回归依赖 addin 保留的 documentChat.test.ts**。scanCitations 的 pattern 选项在端口类型中未暴露（prepareChatPlan 原本就不传 pattern）。
6. **skills**：loadBuiltinSkills 从零参变为必须传 raw；BUILTIN_SKILLS/BUILTIN_SKILL_ERRORS 仍由 addin 模块级计算（Vite ?raw）；buildBuiltinSkills 为推荐新名。Skill 的 evaluateSkillToolPolicy（原 extensions/skills/policy.ts）未被本任务迁入 engine（不在要求清单），随 extensions 清理一起删除；目前没有生产调用。
7. **协议依赖**：NodeLookup/NodeQuery 已由 lead 移入 protocol；engine 运行/类型均来自 @word-agent/protocol。protocol dist 若未重建，engine 会报无 NodeLookup；本次已重建。
8. **intel 并发清理**：engine 只从 @word-agent/intel 导入 scanForInjection/formatInjectionWarning（contextBudget）及 InjectionScanResult 类型；只要 intel 保留 injection 导出并重建 dist，engine 即可编译。本任务未改 intel。
9. **未做的事**：未改 addin（接线由 addin-wirer/task-8 完成）；未删 addin 侧任何旧文件/测试（由接线方执行）；未改根 package.json/lockfile；未 commit/push。
10. **验证范围**：engine 的 build/typecheck/test 均真实通过；addin 侧 typecheck/vitest 需在 addin-wirer 接线后由其运行（engine dist 已按本文件所述 API 构建，最终收尾若再改 engine 会重新 build 并通知）。

## 7. 运行时导出清单（dist 实测，66 个）

DEFAULT_PLAN_DIFF_MESSAGES, DEFAULT_PLAN_IMPACT_MESSAGES, DEFAULT_TOOL_LOOP_MESSAGES, MAX_RANGE_EXPANSION, MAX_SKILLS_PER_TURN, MAX_SKILL_CHARS, PolicyEngine, RoundAggregator, SKILL_PERMISSIONS, TOOL_RESULT_BUDGET_CHARS, UNINDEXED_NODE_TYPES, affectedTargetsOf, applyImportPolicy, approvePlan, bodyNodes, buildBuiltinSkills, buildEditPlan, buildPlanDiff, buildPolicyRequest, buildSkillContext, checkDocumentIdentity, checkPolicy, compactToolResult, createDefaultScope, createDocumentChat, createScopeAuthorization, defaultPolicyEngine, deriveRiskLevel, describeImpact, describeTargets, documentSources, executePlan, hashPlan, identifyChatTask, isCallWithinScope, isExecutableCall, isPlanStillApproved, loadBuiltinSkills, maxRiskLevel, nodeTypeHintOf, normalizeForSearch, parseSkillMarkdown, parseToolArguments, planHasHighRisk, policyContextOf, protectedRegionsFor, rangeAnchorIdsOf, recoveryNoteOf, rollbackApplied, rollbackStepsForFailure, runToolLoop, searchNodes, selectSkills, shiftsParagraphIndexes, structuralConflictOf, sumUndoSteps, summarizeArguments, summarizeCoverage, summarizePlan, targetAnchorIdsOf, toGatewayTools, toOperation, tokenizeQuery, undoStepsOf, validateSkill, withSource。（无 default export。）
