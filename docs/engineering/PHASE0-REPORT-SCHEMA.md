# Phase 0 诊断报告 Schema

诊断页导出的 `phase-0-report.json` 必须符合本结构；`phase-0-report.md` 由同一份数据渲染。
**不允许**在报告中写入任何未经真机验证的"通过"结论——无法验证的项必须是 `unverified`。

## JSON 结构

```ts
interface Phase0Report {
  schemaVersion: "1.0";
  generatedAt: string;          // ISO 8601
  probeVersion: string;         // 诊断脚本版本
  environment: {
    host: string;               // "Word"
    platform: string;           // "PC" | "Mac" | "OfficeOnline"
    officeVersion: string;      // 16.0.20326.20318
    wordBuild: string | null;
    osVersion: string | null;
    userAgent: string;
    locale: string;
    testDocument: {
      fileName: string;
      readOnly: boolean;
      /** 用户是否显式确认这是独立测试文档。修改类测试必须为 true 才允许执行。 */
      confirmedIsolated: boolean;
    };
  };
  requirementSets: Record<string, { supported: boolean; version: string | null }>;
  capabilities: CapabilityRecord[];       // 见 @word-agent/protocol
  probes: ProbeResult[];
  performance: PerformanceSample[];
  fileExports: FileExportResult[];
  comBridge: ComBridgeProbeResult | null;
  pdfAnalyzer: PdfAnalyzerProbeResult | null;
  modificationTests: ModificationTestResult[];
  verdict: {
    goNoGo: "go" | "no-go" | "conditional";
    blockers: string[];
    degradations: string[];    // 不可用能力对应的降级方案
    pendingVerification: string[];
  };
}

interface ProbeResult {
  id: string;                  // 例如 "Word.Page.index"
  name: string;
  method: "requirement-set" | "runtime-call" | "service-health";
  status: "available" | "unavailable" | "unverified" | "version-dependent";
  detail: string;              // 人类可读结论
  errorCode?: string;
  errorMessage?: string;
  durationMs: number;
}

interface PerformanceSample {
  id: string;                  // "first-paint" | "read-100-paragraphs" | "page-collection-load"
  label: string;
  durationMs: number;
  sampleCount: number;
}

interface FileExportResult {
  kind: "pdf" | "compressed";
  ok: boolean;
  sliceCount?: number;
  byteSize?: number;
  pageCount?: number;
  /** 与 Word 状态栏页数对比（PDF 导出时）。 */
  statusBarPageCount?: number;
  /** Compressed 快照完整性检查：图片/域/公式/表格/批注/修订 是否保留。 */
  integrity?: {
    images: boolean;
    fields: boolean;
    equations: boolean;
    tables: boolean;
    comments: boolean;
    revisions: boolean;
    unsavedContent: boolean;
  };
  errorCode?: string;
  errorMessage?: string;
  durationMs: number;
}

interface ComBridgeProbeResult {
  reachable: boolean;
  healthOk: boolean;
  wordVersion: string | null;
  wordBuild: string | null;
  staThread: boolean;
  documentCount: number;
  bindingTrials: Array<{ method: "path" | "fingerprint" | "user-confirmed"; attempted: number; correct: number; wrong: number }>;
  latencyMs: { startup: number | null; firstCall: number | null; steadyCall: number | null };
  error?: string;
}

interface PdfAnalyzerProbeResult {
  reachable: boolean;
  version: string | null;
  pymupdfVersion: string | null;
  analyzedPages?: number;
  error?: string;
}

interface ModificationTestResult {
  id: string;
  /** 只有在 confirmedIsolated === true 时才会执行。 */
  executed: boolean;
  skippedReason?: string;
  documentFileName: string;
  passed: boolean | null;
  detail: string;
  reversible: boolean;
}
```

## Markdown 报告章节顺序

1. 结论摘要（Go / No-Go / Conditional + 阻塞项）
2. 环境
3. 要求集支持矩阵
4. 能力实测（表格：能力 / 状态 / 依据 / 说明）
5. 性能基线
6. 文件导出（PDF / Compressed 快照）
7. COM Bridge
8. PDF Analyzer
9. 修改类测试（含"仅在独立测试文档执行"声明）
10. 待验证项
11. 降级方案
