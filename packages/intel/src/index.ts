/**
 * @word-agent/intel：Document Intelligence 核心。
 *
 * 对外只暴露具名符号（INTERFACES 0 节约定）。内部实现文件（verification/xml.ts）
 * 不在此导出，避免下游依赖"恰好能用"的内部工具。
 */

// 哈希与规范化：规范实现位于 @word-agent/protocol（doc-fp-v1），此处重导出保持 intel 对外 API
export { normalizeText, hashText, sha256Hex, documentFingerprint } from "./hashing.js";

// 锚点解析
export {
  AnchorResolver,
  DEFAULT_ANCHOR_WEIGHTS,
  DEFAULT_ANCHOR_THRESHOLD,
  DEFAULT_ANCHOR_MARGIN,
  DEFAULT_ANCHOR_MAX_CANDIDATES,
  type AnchorWeights,
  type AnchorResolverOptions,
} from "./anchor/resolver.js";
export { similarity, SIMILARITY_MAX_CHARS } from "./anchor/similarity.js";

// 快照
export { createSnapshot, type CreateSnapshotInput } from "./snapshot/create.js";
export { computeChapterPaths } from "./snapshot/chapterPath.js";
export { countStructure, type StructureCounts } from "./snapshot/counts.js";

// 索引
export {
  DocumentIndex,
  type DocumentIndexQuery,
  type DocumentIndexUpdate,
  type DocumentIndexStats,
} from "./index/documentIndex.js";

// 验证
export {
  verifyTextUnchanged,
  verifyStructure,
  verifyFormat,
  diffNodes,
  validateOoxmlFragment,
  diffOoxml,
  ooxmlSignature,
  type NodeDiff,
  type OoxmlIssue,
  type OoxmlSignature,
  type ValidateOoxmlOptions,
} from "./verification/index.js";

// 上下文预算
export {
  budgetContext,
  type BudgetInput,
  type BudgetOutput,
} from "./budget/contextBudgeter.js";

// 安全：提示注入检测（计划 Phase 2 任务 4）
export {
  scanForInjection,
  formatInjectionWarning,
  type InjectionCategory,
  type InjectionSeverity,
  type InjectionFinding,
  type InjectionScanResult,
} from "./security/injection.js";

// 规则包
export {
  validateRulePack,
  loadRulePack,
  type RulePack,
  type RulePackRule,
} from "./rules/rulePack.js";
