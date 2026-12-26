/**
 * @word-agent/intel：Document Intelligence 核心。
 *
 * 对外只暴露具名符号（INTERFACES 0 节约定）。
 * M2 清理后仅保留：规范哈希重导出、快照构建与章节路径、DocumentIndex、
 * 以及提示注入检测；锚点解析/验证/上下文预算/规则包已删除，不再导出。
 */

// 哈希与规范化：规范实现位于 @word-agent/protocol（doc-fp-v1），此处重导出保持 intel 对外 API
export { normalizeText, hashText, sha256Hex, documentFingerprint } from "./hashing.js";

// 快照
export { createSnapshot, type CreateSnapshotInput } from "./snapshot/create.js";
export { computeChapterPaths } from "./snapshot/chapterPath.js";

// 索引
export {
  DocumentIndex,
  type DocumentIndexQuery,
  type DocumentIndexUpdate,
  type DocumentIndexStats,
} from "./index/documentIndex.js";

// 安全：提示注入检测（计划 Phase 2 任务 4）
export {
  scanForInjection,
  formatInjectionWarning,
  type InjectionCategory,
  type InjectionSeverity,
  type InjectionFinding,
  type InjectionScanResult,
} from "./security/injection.js";
