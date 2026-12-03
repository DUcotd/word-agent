# 工程接口契约（INTERFACES）

> 本文件是并行开发的**唯一**跨包契约。任何包对外暴露的符号必须与本文一致。
> 修改契约 = 修改本文件 + 通知所有相关方；不允许“先实现再补文档”。
> 版本：v1（2026-12-02）

## 0. 通用约定

- 全部 ESM（`"type": "module"`），导入路径带 `.js` 后缀（NodeNext 风格，虽然 tsconfig 用 Bundler 解析，但保持可移植）。
- 只导出**具名**符号，不使用 default export。
- 纯逻辑包（protocol/intel/engine/tools）**禁止**引用 `office-js`、DOM、Node 专有 API（`node:fs` 等），
  除非该文件明确命名为 `*.node.ts` 并由 addin/gateway 侧使用。
- 所有公共函数必须有 TSDoc，注明“为什么”而不是“做什么”。
- 错误一律用 `ToolResult.error` 或抛出带 `code` 的 Error 子类，不用裸 `throw new Error("...")` 表达业务语义。

## 1. `@word-agent/protocol`（已完成，只读）

已实现并编译通过。导出：`capability.ts` / `document.ts` / `editplan.ts` / `transaction.ts` /
`tool.ts` / `verification.ts` / `policy.ts` / `events.ts`。

下游**不得修改** protocol 的既有类型；需要新字段时先在本文件提出，由 lead 统一变更。

## 2. `@word-agent/intel`（Agent A）

### 2.1 哈希与规范化 —— `src/hashing.ts`

```ts
/** 文本规范化：NFC + 去零宽字符 + 折叠连续空白 + trim。所有哈希都基于规范化文本。 */
export function normalizeText(text: string): string;
/** 规范化后的 SHA-256（hex，小写）。 */
export function hashText(text: string): string;
/** 任意字节的 SHA-256（hex，小写）。 */
export function sha256Hex(data: string | Uint8Array): string;
/** 文档级指纹：对 (节点数, 首段哈希, 末段哈希, 样式集合哈希) 组合哈希。 */
export function documentFingerprint(input: { nodeCount: number; firstTextHash: string; lastTextHash: string; styleIds: string[] }): string;
```

### 2.2 相似度与 Anchor Resolver —— `src/anchor/`

```ts
export interface AnchorWeights {
  text: number;            // 默认 0.45
  neighborBefore: number;  // 0.15
  neighborAfter: number;   // 0.15
  chapterPath: number;     // 0.10
  style: number;           // 0.07
  page: number;            // 0.05
  index: number;           // 0.03  （弱提示）
}
export interface AnchorResolverOptions {
  weights: AnchorWeights;
  /** 最高分必须 ≥ threshold 才允许写入。默认 0.72 */
  threshold: number;
  /** 最高分与次高分差必须 ≥ margin。默认 0.12 */
  margin: number;
  /** 候选数量上限，避免大文档全量评分。默认 50 */
  maxCandidates: number;
}
export class AnchorResolver {
  constructor(options?: Partial<AnchorResolverOptions>);
  /** 只返回解析结果，不抛异常。 */
  resolve(query: AnchorQuery, snapshot: DocumentSnapshot): AnchorResolution;
  /** 需要写入时必须用这个：未解析成功则抛 AmbiguousAnchorError。 */
  resolveOrThrow(query: AnchorQuery, snapshot: DocumentSnapshot): DocumentNode;
  readonly options: AnchorResolverOptions;
}
/** 归一化编辑距离相似度，0..1。用于文本/邻居比较。 */
export function similarity(a: string, b: string): number;
```

**算法要求**（对应计划 4.4.2）：
1. 先按 `chapterPath` 前缀筛选，再按 `nodeType` 筛选；候选不足时逐级放宽（放宽必须在 `reason` 中记录）。
2. 精确 `textHash` 命中给满分，并作为强先验。
3. 打分维度见 `AnchorWeights`，每维归一到 0..1，加权求和后截断到 0..1。
4. `status` 判定：无候选 → `not-found`；最高分 < threshold → `not-found`（reason 说明分数）；
   分差 < margin → `ambiguous`；`query.documentVersion !== snapshot.meta.version` 且无法用哈希解释 → `stale`。

### 2.3 快照构建与章节路径 —— `src/snapshot/`

```ts
/** 从扁平节点列表构建快照：计算 chapterPath、补全 neighborBeforeHash/neighborAfterHash。 */
export function createSnapshot(input: {
  meta: DocumentSnapshot["meta"];
  nodes: Array<Omit<DocumentNode, "neighborBeforeHash" | "neighborAfterHash" | "chapterPath"> & Partial<Pick<DocumentNode, "neighborBeforeHash" | "neighborAfterHash" | "chapterPath">>>;
  sections?: SectionInfo[];
  styles?: StyleInfo[];
  pages?: PageInfo[];
  references?: ReferenceEntry[];
}): DocumentSnapshot;
/** 依据 heading 层级计算每个节点的章节路径。 */
export function computeChapterPaths(nodes: DocumentNode[]): DocumentNode[];
/** 统计结构计数，用于验证层。 */
export interface StructureCounts {
  paragraphs: number; tables: number; rows: number; cells: number;
  headings: number; images: number; fields: number; bookmarks: number; equations: number; sections: number;
}
export function countStructure(snapshot: DocumentSnapshot): StructureCounts;
```

### 2.4 增量索引 —— `src/index/documentIndex.ts`

```ts
export class DocumentIndex {
  constructor(snapshot: DocumentSnapshot);
  get snapshot(): DocumentSnapshot;
  /** 查询：按章节前缀 / 类型 / 文本子串过滤。 */
  query(q: { chapterPathPrefix?: string[]; type?: DocumentNodeType; textContains?: string; limit?: number }): DocumentNode[];
  getNode(anchorId: string): DocumentNode | undefined;
  /** 事务提交后调用：替换受影响子树并递增版本。 */
  applyUpdate(update: { version: string; changedNodes: DocumentNode[]; removedAnchorIds?: string[] }): void;
  /** 需要重建时（大改动）返回新索引。 */
  rebuild(snapshot: DocumentSnapshot): DocumentIndex;
  stats(): { nodes: number; byType: Record<string, number>; version: string };
}
```

### 2.5 验证引擎 —— `src/verification/`

```ts
export function verifyTextUnchanged(input: {
  before: Record<string, string>;   // anchorId -> textHash
  after: Record<string, string>;
  allowedChangedAnchorIds: string[];
}): VerificationResult;

export function verifyStructure(before: StructureCounts, after: StructureCounts, expectedDelta?: Partial<StructureCounts>): VerificationResult;

export function verifyFormat(expected: Record<string, unknown>, actual: Record<string, unknown>): VerificationResult;

/** OOXML 片段校验：well-formed、命名空间、关系引用、修订标记。 */
export interface OoxmlIssue { code: string; message: string; severity: "error" | "warning"; path?: string }
export function validateOoxmlFragment(xml: string, opts?: { requireNamespaces?: string[] }): { ok: boolean; issues: OoxmlIssue[] };
export function diffOoxml(beforeXml: string, afterXml: string): { changed: boolean; addedPaths: string[]; removedPaths: string[]; issues: OoxmlIssue[] };

export interface NodeDiff {
  added: string[]; removed: string[]; changed: Array<{ anchorId: string; fields: string[] }>;
}
export function diffNodes(before: DocumentNode[], after: DocumentNode[]): NodeDiff;
```

**OOXML 校验必须检查对象关系与语义完整性**（计划 4.8.2），不能只比较节点数量：
图片 `r:embed`、`m:oMath` 规范化 XML、域代码、书签范围、修订标记。

### 2.6 上下文预算 —— `src/budget/contextBudgeter.ts`

```ts
export interface BudgetInput {
  selection?: string;
  currentChapter?: string;
  searchHits?: string[];
  fullSummary?: string;
  maxChars: number;
}
export interface BudgetOutput { parts: Array<{ source: "selection" | "chapter" | "search" | "summary"; text: string }>; truncated: boolean; droppedSources: string[] }
/** 裁剪顺序：选区 > 当前章节 > 搜索结果 > 全文摘要（计划 4.2.3）。 */
export function budgetContext(input: BudgetInput): BudgetOutput;
```

### 2.7 规则包（论文）—— `src/rules/`

```ts
export interface RulePack {
  id: string; name: string; version: string; description: string;
  rules: Array<{ id: string; title: string; severity: "error" | "warning" | "info"; check: string; fix?: string; params?: Record<string, unknown> }>;
}
export function validateRulePack(pack: unknown): { ok: boolean; errors: string[] };
export function loadRulePack(json: unknown): RulePack;
```

### 2.8 测试要求

vitest，覆盖率 ≥ 85%（语句）。**必须**覆盖：
- 重复文本导致 ambiguous 的场景；
- 章节路径放宽；
- 版本不一致 → stale；
- 增量更新后锚点仍然可解析；
- OOXML 非法片段（未闭合标签、缺命名空间、悬空 r:embed）。

---

## 3. `@word-agent/engine`（Agent B）

### 3.1 能力注册表 —— `src/capability/registry.ts`

```ts
export type CapabilityProber = () => Promise<{ status: CapabilityRecord["status"]; detail?: string; error?: string }>;
export class CapabilityRegistry {
  constructor(opts?: { probeVersion?: string });
  register(id: CapabilityId, prober: CapabilityProber, source?: CapabilityRecord["source"]): void;
  /** 并发探测，单项失败不影响其他项；未注册的能力不出现在结果中。 */
  probeAll(host: HostDiagnostics): Promise<CapabilityMatrix>;
  /** 便捷查询：未探测过一律 false（失败关闭）。 */
  isAvailable(matrix: CapabilityMatrix, id: CapabilityId): boolean;
  filterByCapabilities<T extends { requires: CapabilityId[] }>(matrix: CapabilityMatrix, items: T[]): T[];
}
```

### 3.2 Policy Engine —— `src/policy/policyEngine.ts`

```ts
export interface PolicyRequest {
  plan: EditPlan;
  tool: ToolSpec;
  args: Record<string, unknown>;
  session: OfficeDocumentSession;
  /** Edit 模式下用户已批准的 planHash；Agent 模式为 null。 */
  approvedPlanHash: string | null;
  scope?: ScopeAuthorization;
  protectedRegions: ProtectedRegion[];
  targetAnchorIds: string[];
  operationCountSoFar: number;
}
export class PolicyEngine {
  constructor(opts?: { highRiskTools?: readonly string[] });
  evaluate(req: PolicyRequest): PolicyDecision;
}
```

判定顺序（任一失败立即返回，**失败关闭**）：
1. 文档只读 → `DenyReadOnly`
2. `session.observedVersion !== plan.expectedCurrentVersion` → `DenyDocumentMismatch`
3. Edit 模式 `approvedPlanHash !== plan.planHash` → `DenyStalePlan`
4. Agent 模式越界（工具不在 allowedTools / 节点越界 / 页范围越界）→ `DenyOutOfScope`
5. 风险等级 > scope.riskCeiling → `DenyRiskCeiling`
6. 命中保护区域 → `DenyProtectedRegion`
7. 高风险工具 → `AllowWithConfirmation`
8. 超出预算 → `DenyBudgetExceeded`
9. 否则 `Allow`

### 3.3 Transaction Manager —— `src/transaction/transactionManager.ts`

```ts
export interface SnapshotStore {
  put(input: { txId: string; kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }): Promise<SnapshotRef>;
  get(snapshotId: string): Promise<Uint8Array>;
  delete(snapshotId: string): Promise<void>;
  list(txId: string): Promise<SnapshotRef[]>;
}
export interface TransactionManagerDeps {
  snapshots: SnapshotStore;
  now?: () => Date;
  idFactory?: () => string;
}
export class TransactionManager {
  constructor(deps: TransactionManagerDeps);
  /** Created → Validated：校验计划与文档版本。失败返回 ToolResult 风格错误。 */
  begin(input: { plan: EditPlan; session: OfficeDocumentSession }): TransactionRecord;
  /** Validated → Prepared：保存回滚所需快照。 */
  prepare(txId: string, snapshots: Array<{ kind: SnapshotRef["kind"]; data: Uint8Array; anchorIds?: string[] }>): Promise<TransactionRecord>;
  /** Prepared → Executing；每步执行前调用，校验 observedVersion === expectedCurrentVersion。 */
  beginStep(txId: string, step: { operationId: string; observedVersion: string }): void;
  /** 记录一步成功：更新 expectedCurrentVersion、幂等键、appliedEffects。 */
  completeStep(txId: string, effect: AppliedEffect): void;
  /** Executing/PartiallyApplied → Verified。 */
  verify(txId: string, passed: boolean): void;
  /** Verified → Committed。 */
  commit(txId: string): TransactionRecord;
  /** 任意 → RollbackPending → RolledBack。返回需要回滚的快照列表。 */
  requestRollback(txId: string, reason: string): TransactionRecord;
  markRolledBack(txId: string): TransactionRecord;
  /** 超时/结果未知 → Unknown。 */
  markUnknown(txId: string, reason: string): TransactionRecord;
  /** Unknown → Reconciling，返回需人工/自动核对的状态。 */
  startReconcile(txId: string): TransactionRecord;
  resolveReconcile(txId: string, outcome: "Committed" | "RolledBack" | "Failed"): TransactionRecord;
  get(txId: string): TransactionRecord;
  list(filter?: { state?: TransactionState; documentId?: string }): TransactionRecord[];
  /** 崩溃恢复：扫描未终结事务。 */
  scanForRecovery(): RecoveryFinding[];
  /** 幂等：同一 operationKey 只允许执行一次。 */
  isOperationApplied(txId: string, operationKey: string): boolean;
}
```

非法迁移必须抛出 `TransactionStateError`（导出该类，带 `from`/`to` 字段）。

### 3.4 Tool Router —— `src/router/toolRouter.ts`

```ts
export interface RouteInput { tool: ToolSpec; matrix: CapabilityMatrix; comBound: boolean; comHealthy: boolean }
export class ToolRouter {
  constructor(routes?: RouteTable);
  /** 返回可用适配器顺序；全部不可用时 candidates 为空。 */
  plan(input: RouteInput): RoutePlan;
  /** 只有确认“未产生修改”才允许切换适配器（计划 4.5.3）。 */
  canSwitch(previous: ToolResult): boolean;
}
export const DEFAULT_ROUTES: RouteTable;
```

路由表必须与计划 4.5.2 一致；`UnknownResult` 时 `canSwitch` 返回 false。

### 3.5 Agent Loop —— `src/agent/agentLoop.ts`

```ts
export interface LlmClient {
  stream(request: ChatRequest, signal: AbortSignal): AsyncIterable<StreamEvent>;
}
export interface ToolExecutor {
  execute(call: ToolCall, signal: AbortSignal): Promise<ToolResult>;
  listTools(mode: RunMode): ToolSpec[];
}
export type RunMode = "ask" | "edit" | "agent";
export interface AgentLoopDeps {
  llm: LlmClient;
  tools: ToolExecutor;
  budget: TaskBudget;
  now?: () => Date;
  idFactory?: () => string;
}
export type AgentEvent =
  | { type: "text"; text: string }
  | { type: "tool-start"; call: ToolCall }
  | { type: "tool-end"; call: ToolCall; result: ToolResult }
  | { type: "plan-proposed"; plan: EditPlan }
  | { type: "budget-exceeded"; reason: string }
  | { type: "error"; message: string; retryable: boolean }
  | { type: "done"; finishReason: "complete" | "cancelled" | "budget" | "error" };
export class AgentLoop {
  constructor(deps: AgentLoopDeps);
  run(input: { mode: RunMode; messages: ChatMessage[]; signal: AbortSignal; plan?: EditPlan }): AsyncIterable<AgentEvent>;
}
```

要求：工具调用串行（写工具）、只读工具可并行；预算（轮数/token/时长/改动节点数）超限即停并发出
`budget-exceeded`；`signal` 取消后不再发起新工具调用。

### 3.6 设置与 Provider —— `src/settings/`

```ts
export interface Settings {
  gatewayUrl: string;
  providerId: string;
  model: string;
  temperature: number;
  maxTokens: number;
  locale: "zh-CN" | "en-US";
  runModeDefault: RunMode;
  snapshotRetentionDays: number;
  snapshotDiskLimitMb: number;
  persistSnapshots: boolean;
  telemetry: boolean;
}
export const DEFAULT_SETTINGS: Settings;
export function validateSettings(input: unknown): { ok: true; value: Settings } | { ok: false; errors: string[] };
export function resolveProviderCapability(declared: ProviderCapability, probed?: Partial<ProviderCapability>): ProviderCapability;
```

### 3.7 测试要求

vitest，覆盖率 ≥ 85%。**必须**覆盖：
- 事务状态机所有合法/非法迁移；
- 三版本模型：自身修改不触发暂停、外部修改触发暂停；
- 幂等：同 operationKey 重复 completeStep 被拒绝；
- Policy 九条判定各至少一例；
- Router 在 COM 不可用时降级、UnknownResult 禁止切换；
- AgentLoop 预算超限与取消。

---

## 4. `@word-agent/tools`（Agent B 收尾 / 由 lead 合并）

```ts
export interface ToolContext {
  session: OfficeDocumentSession;
  index: DocumentIndex;
  resolver: AnchorResolver;
  capabilities: CapabilityMatrix;
  /** 由 addin 注入的真实适配器；纯逻辑测试用 fake。 */
  adapters: AdapterRegistry;
}
export interface AdapterRegistry {
  officejs: OfficeJsPort;
  ooxml?: OoxmlPort;
  com?: ComPort;
  pdf?: PdfPort;
}
export const TOOL_SPECS: ToolSpec[];
export function getToolSpec(name: string): ToolSpec | undefined;
export function listToolsFor(input: { matrix: CapabilityMatrix; mode: RunMode }): ToolSpec[];
export function validateToolInput(name: string, input: unknown): { ok: true; value: unknown } | { ok: false; errors: string[] };
```

工具名与阶段严格按计划第 6 章表格（`get_document_info`、`get_outline`、`read_paragraphs`、`read_node`、
`search_text`、`get_selection`、`get_page_count`、`get_page_of_node`、`inspect_layout`、`inspect_table`、
`measure_page_gaps`、`replace_selection`、`insert_text`、`delete_range`、`format_text`、`format_paragraph`、
`apply_style`、`set_superscript`、`scan_citations`、`set_paragraph_layout`、`set_table_row_cant_split`、
`goto_page`、`scroll_window`、`toggle_ribbon`、`get_range_information`、`get_omaths`、`export_pdf`）。

---

## 5. `apps/addin`（Agent C）

对外只暴露一个入口：`src/main.tsx`。内部目录：

```
src/
  office/          # Office.js / OOXML 适配器实现（唯一允许 import office-js 的地方）
    host.ts        # Office.onReady、diagnostics
    session.ts     # OfficeDocumentSession 维护（版本三件套）
    capabilities.ts# 要求集 + 实测探测
    reader.ts      # 段落/样式/表格/域 读取 → DocumentSnapshot
    writer.ts      # 语义写操作（dryRun + verify）
    file.ts        # getFileAsync(Pdf/Compressed) 切片收集
    ooxml.ts       # getOoxml / insertOoxml 局部补丁
  bridge/          # Word Bridge 客户端（health/sessions/bind/measure/export）
  gateway/         # LLM Gateway 客户端（SSE）
  state/           # React 状态（会话、设置、计划、事务）
  ui/              # 组件
  diagnostics/     # Phase 0 诊断页与报告导出
```

**硬性要求**：
- `office-js` 只允许在 `src/office/` 与 `src/bridge/` 中出现。
- 所有写操作必须走 `dryRun → PolicyEngine → EditPlan → 确认 → TransactionManager`，诊断页的
  “修改测试”只允许在**独立测试文档**上运行，并在 UI 上强制用户勾选确认。
- 诊断报告结构见 `docs/engineering/PHASE0-REPORT-SCHEMA.md`。

## 6. `apps/gateway`（Agent D）

HTTP 契约（仅监听 127.0.0.1）：

| 方法 | 路径 | 说明 |
|---|---|---|
| GET | `/health` | `{ ok, version, uptimeMs, providers: number }` |
| GET | `/v1/providers` | Provider 列表（不含密钥） |
| POST | `/v1/providers` | 新增/更新 Provider（密钥写入 SecretStore） |
| POST | `/v1/providers/:id/probe` | 探测 ProviderCapability |
| POST | `/v1/chat` | SSE 流式对话，事件与 `StreamEvent` 一致 |
| POST | `/v1/chat/cancel` | 取消指定 requestId |
| GET | `/v1/sessions` / PUT | 会话持久化（SQLite 或 JSONL） |

要求：`Origin` 白名单、`X-WAI-Token` 校验、请求日志脱敏（不记录 messages 正文与密钥）、
限流、超时、上游错误归一化为 `StreamEvent.error`。

## 7. `benchmarks`（Agent D）

- `fixtures/` 下 10 个 docx（用 Python 脚本生成，见 `tools/fixtures/Generate-Fixtures.py`）。
- `cases/` 下 YAML 用例，格式见计划 8.5。
- `src/run.ts`：加载用例、调用被测系统、产出 `reports/latest.json` 与 `reports/latest.md`。
- 不依赖产品运行时代码，只依赖 `@word-agent/protocol` 的类型。
