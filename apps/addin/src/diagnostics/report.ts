/**
 * Phase 0 诊断报告生成。
 *
 * 结构必须逐字符合 docs/engineering/PHASE0-REPORT-SCHEMA.md。
 * 核心约束：**不允许**把未验证的东西写成"通过"。因此 verdict 的推导只依据
 * 实测数据，缺少证据一律进入 pendingVerification。
 */

import type { CapabilityRecord, HostDiagnostics } from "@word-agent/protocol";
import type { RequirementSetResults } from "../office/capabilities.js";
import { DEFAULT_COLLECTOR_URL, postCollectorLog, postCollectorReport } from "./collector.js";

export const REPORT_SCHEMA_VERSION = "1.0" as const;
export const OFFICE_CONNECTION_PROBE_ID = "Office.hostConnection";

export interface ReportTestDocument {
  fileName: string;
  readOnly: boolean;
  confirmedIsolated: boolean;
}

export interface ReportEnvironment {
  host: string;
  platform: string;
  officeVersion: string;
  wordBuild: string | null;
  osVersion: string | null;
  userAgent: string;
  locale: string;
  testDocument: ReportTestDocument;
}

export interface ProbeResult {
  id: string;
  name: string;
  method: "requirement-set" | "runtime-call" | "service-health";
  status: "available" | "unavailable" | "unverified" | "version-dependent";
  detail: string;
  errorCode?: string;
  errorMessage?: string;
  durationMs: number;
}

export interface PerformanceSample {
  id: "first-paint" | "read-100-paragraphs" | "page-collection-load" | string;
  label: string;
  durationMs: number;
  sampleCount: number;
}

export interface FileExportIntegrity {
  images: boolean;
  fields: boolean;
  equations: boolean;
  tables: boolean;
  comments: boolean;
  revisions: boolean;
  unsavedContent: boolean;
}

export interface FileExportResult {
  kind: "pdf" | "compressed";
  ok: boolean;
  sliceCount?: number;
  byteSize?: number;
  pageCount?: number;
  statusBarPageCount?: number;
  integrity?: FileExportIntegrity;
  errorCode?: string;
  errorMessage?: string;
  durationMs: number;
}

export interface ComBridgeProbeResult {
  reachable: boolean;
  healthOk: boolean;
  wordVersion: string | null;
  wordBuild: string | null;
  staThread: boolean;
  documentCount: number;
  /**
   * Bridge 列出的文档会话及其指纹（doc-fp-v1）。
   * 诊断页用它与任务窗格当前会话的 expectedCurrentVersion 做跨端对拍：
   * 两边算法不一致时，这里必须如实报不一致，而不是让写入阶段才 409。
   */
  documentFingerprints?: Array<{ documentId: string; fingerprint: string }>;
  bindingTrials: Array<{ method: "path" | "fingerprint" | "user-confirmed"; attempted: number; correct: number; wrong: number }>;
  latencyMs: { startup: number | null; firstCall: number | null; steadyCall: number | null };
  error?: string;
}

export interface PdfAnalyzerProbeResult {
  reachable: boolean;
  version: string | null;
  pymupdfVersion: string | null;
  analyzedPages?: number;
  /** 探活往返耗时，用于判断"慢"还是"不通"。 */
  latencyMs?: number;
  error?: string;
}

export interface ModificationTestResult {
  id: string;
  executed: boolean;
  skippedReason?: string;
  documentFileName: string;
  passed: boolean | null;
  detail: string;
  reversible: boolean;
}

export interface Phase0Verdict {
  goNoGo: "go" | "no-go" | "conditional";
  blockers: string[];
  degradations: string[];
  pendingVerification: string[];
}

export interface Phase0Report {
  schemaVersion: typeof REPORT_SCHEMA_VERSION;
  generatedAt: string;
  probeVersion: string;
  environment: ReportEnvironment;
  requirementSets: Record<string, { supported: boolean; version: string | null }>;
  capabilities: CapabilityRecord[];
  probes: ProbeResult[];
  performance: PerformanceSample[];
  fileExports: FileExportResult[];
  comBridge: ComBridgeProbeResult | null;
  pdfAnalyzer: PdfAnalyzerProbeResult | null;
  /** 内置 Skill 的加载结果；失败不阻断功能但会让回答质量下降。 */
  skills?: { loaded: string[]; errors: Array<{ id: string; errors: string[] }> };
  modificationTests: ModificationTestResult[];
  verdict: Phase0Verdict;
}

/** 判定阻塞项所需的"必须有明确结论"的能力（计划 Phase 0 验收标准）。 */
const REQUIRED_CAPABILITIES: ReadonlyArray<{ id: string; label: string; degradation: string }> = [
  { id: "Word.Range.pages", label: "Range.pages", degradation: "Phase 3 页数/页码改用 PDF 或 COM 获取" },
  { id: "Word.Page", label: "Word.Page", degradation: "页面级操作延后到 COM 路径" },
  { id: "Word.Document.windows", label: "Document.windows", degradation: "多窗口能力关闭，只操作活动窗口" },
  { id: "Word.Window.view", label: "Window.view", degradation: "视图控制工具（goto_page/scroll_window）不下发" },
  { id: "Word.Document.undo", label: "Document.undo", degradation: "撤销改走 OOXML 快照回滚" },
  { id: "Office.getFile.Pdf", label: "getFileAsync(Pdf)", degradation: "PDF 导出改用 COM ExportAsFixedFormat" },
  { id: "Office.getFile.Compressed", label: "getFileAsync(Compressed)", degradation: "全文快照改用 COM SaveCopyAs（需先验证无副作用）" },
];

/**
 * 由实测数据推导 Go/No-Go。
 *
 * 规则（保守）：
 * - 任何 REQUIRED 能力 unavailable 且没有降级证据 → blocker；
 * - 任何 REQUIRED 能力 unverified → pendingVerification（不是 blocker，但不能说"通过"）；
 * - 有 blocker → no-go；只有 pending → conditional；全部 available → go。
 */
export function deriveVerdict(input: {
  capabilities: CapabilityRecord[];
  probes: ProbeResult[];
  fileExports: FileExportResult[];
  modificationTests?: ModificationTestResult[];
}): Phase0Verdict {
  const blockers: string[] = [];
  const degradations: string[] = [];
  const pendingVerification: string[] = [];

  const officeBlocker = input.probes.find((probe) =>
    probe.id === OFFICE_CONNECTION_PROBE_ID && probe.status === "unavailable",
  );
  if (officeBlocker) blockers.push(officeBlocker.detail);

  const byId = new Map(input.capabilities.map((c) => [c.id as string, c]));
  for (const required of officeBlocker ? [] : REQUIRED_CAPABILITIES) {
    const record = byId.get(required.id);
    if (!record) {
      pendingVerification.push(`${required.label}：未探测（无记录）`);
      continue;
    }
    if (record.status === "available") continue;
    if (record.status === "unverified") {
      pendingVerification.push(`${required.label}：${record.detail ?? "待真机验证"}`);
      continue;
    }
    // unavailable / version-dependent：能力缺失，记录阻塞项与降级方案。
    blockers.push(`${required.label} 不可用：${record.detail ?? record.error ?? "未知原因"}`);
    degradations.push(`${required.label} → ${required.degradation}`);
  }

  // 文件导出：两种都必须有明确结论（成功或带错误码的失败）。
  for (const kind of officeBlocker ? [] : (["pdf", "compressed"] as const)) {
    const result = input.fileExports.find((e) => e.kind === kind);
    if (!result) {
      pendingVerification.push(`${kind} 导出：未执行`);
      continue;
    }
    if (!result.ok) {
      // 失败本身是有效结论，但必须带错误码，否则视为"未验证"。
      if (result.errorCode) {
        degradations.push(`${kind} 导出失败（${result.errorCode}）→ ${kind === "pdf" ? "改用 COM ExportAsFixedFormat" : "改用 COM SaveCopyAs"}`);
      } else {
        pendingVerification.push(`${kind} 导出失败但缺少错误码，无法归因`);
      }
    }
  }

  /*
   * 探针失败必须出现在报告里，不能静默。
   *
   * 之前的条件要求"有错误码"——于是**没带错误码的失败被完全丢弃**。
   * 那是最糟的一种：探针明明失败了，报告里却既不是 blocker 也不是 pending，
   * 最后推导出「go」——一份说"全部可用"的报告，而其中某项根本没测成。
   *
   * 现在的口径：
   * - unavailable：一律记入，有错误码就写错误码，没有就写"未提供错误码"；
   * - version-dependent：同样记入（它意味着"这个 Word 版本行为不确定"）；
   * - unverified：记入（本来就是"待验证"）。
   * 只有 available 才不记。
   */
  for (const probe of input.probes) {
    if (probe.status === "available" || probe === officeBlocker) continue;
    const reason = probe.errorCode ?? probe.detail ?? "未提供原因";
    const label = PROBE_STATUS_LABEL[probe.status] ?? probe.status;
    pendingVerification.push(`${probe.name}：${label}（${reason}）`);
  }

  /*
   * 修改类测试：这是整个产品最该验证的事——"改了会不会坏文档"。
   *
   * 之前它完全没进入判定：一次真的跑失败了，报告照样可以得出「go」。
   * 三种情况必须区分开：
   * - 跑了且失败 → blocker（这是真问题，不是"待验证"）；
   * - 跑了且通过 → 不影响结论；
   * - 没跑（用户没勾选确认）→ pending（不能算通过，也不能算失败）。
   */
  const modifications = input.modificationTests ?? [];
  if (modifications.length === 0 && !officeBlocker) {
    pendingVerification.push("修改类测试：未执行（需要用户在诊断页勾选确认后才会在独立文档上运行）");
  } else {
    for (const test of modifications) {
      if (!test.executed) {
        pendingVerification.push(
          `修改类测试 ${test.id}：未执行（${test.skippedReason ?? "未说明原因"}）`,
        );
        continue;
      }
      if (test.passed === false) {
        blockers.push(`修改类测试 ${test.id} 失败：${test.detail}`);
        continue;
      }
      if (test.passed === null) {
        // 执行了但没判定，等于没测出结论。
        pendingVerification.push(`修改类测试 ${test.id}：已执行但未判定结果`);
      }
    }
  }

  const goNoGo: Phase0Verdict["goNoGo"] =
    blockers.length > 0 ? "no-go" : pendingVerification.length > 0 ? "conditional" : "go";

  return { goNoGo, blockers, degradations, pendingVerification };
}

/** 组装完整报告。所有输入都来自真实探测；缺数据就留空数组，不编造。 */
export function buildReport(input: {
  generatedAt?: string;
  probeVersion: string;
  environment: ReportEnvironment;
  requirementSets: RequirementSetResults;
  capabilities: CapabilityRecord[];
  probes: ProbeResult[];
  performance: PerformanceSample[];
  fileExports: FileExportResult[];
  comBridge: ComBridgeProbeResult | null;
  pdfAnalyzer: PdfAnalyzerProbeResult | null;
  skills?: { loaded: string[]; errors: Array<{ id: string; errors: string[] }> };
  modificationTests: ModificationTestResult[];
}): Phase0Report {
  const verdict = deriveVerdict({
    capabilities: input.capabilities,
    probes: input.probes,
    fileExports: input.fileExports,
    modificationTests: input.modificationTests,
  });
  return {
    schemaVersion: REPORT_SCHEMA_VERSION,
    generatedAt: input.generatedAt ?? new Date().toISOString(),
    probeVersion: input.probeVersion,
    environment: input.environment,
    requirementSets: input.requirementSets,
    capabilities: input.capabilities,
    probes: input.probes,
    performance: input.performance,
    fileExports: input.fileExports,
    comBridge: input.comBridge,
    pdfAnalyzer: input.pdfAnalyzer,
    ...(input.skills ? { skills: input.skills } : {}),
    modificationTests: input.modificationTests,
    verdict,
  };
}

/** 从 HostDiagnostics 构造报告环境段。 */
export function buildEnvironment(input: {
  host: HostDiagnostics;
  userAgent: string;
  locale: string;
  testDocument: ReportTestDocument;
  osVersion?: string | null;
}): ReportEnvironment {
  return {
    host: input.host.host,
    platform: input.host.platform,
    officeVersion: input.host.officeVersion,
    wordBuild: input.host.wordBuild ?? null,
    osVersion: input.osVersion ?? null,
    userAgent: input.userAgent,
    locale: input.locale,
    testDocument: input.testDocument,
  };
}

const STATUS_LABEL: Record<CapabilityRecord["status"], string> = {
  available: "已验证",
  unavailable: "不支持",
  unverified: "待验证",
  "version-dependent": "依赖版本",
};

/** 每种结论对用户意味着什么。术语必须配一句人话，否则读者不知道下一步做什么。 */
const VERDICT_MEANING: Record<Phase0Verdict["goNoGo"], string> = {
  go: "全部关键能力已在真机上验证通过，修改类测试也通过了——可以正常使用。",
  "no-go":
    "存在阻塞项，**不建议在真实文档上使用**。请先按下面的降级方案处理，或在独立测试文档上继续验证。",
  conditional:
    "没有发现阻塞问题，但仍有**未验证的项**。可以试用，但建议先在一份副本上操作，确认无误后再用于正式文档。",
};

const PROBE_STATUS_LABEL: Record<ProbeResult["status"], string> = {
  available: "已验证",
  unavailable: "不支持",
  unverified: "待验证",
  "version-dependent": "依赖版本",
};

function escapeCell(value: string): string {
  return value.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
}

/**
 * 渲染 Markdown 报告。章节顺序严格按 PHASE0-REPORT-SCHEMA.md 第 117 行起的列表，
 * 因为 docs/phase-0-report.md 会按这个顺序被人工评审。
 */
export function renderMarkdown(report: Phase0Report): string {
  const lines: string[] = [];
  const v = report.verdict;

  lines.push("# Phase 0 诊断报告", "");
  lines.push(`- 生成时间：${report.generatedAt}`);
  lines.push(`- 诊断脚本版本：${report.probeVersion}`);
  lines.push(`- 报告结构版本：${report.schemaVersion}`, "");

  /*
   * 1. 结论摘要
   *
   * 只写 "Go" / "Conditional" / "No-Go" 是不够的——这三个词是内部术语，
   * 用户看到 "Conditional" 并不知道自己该做什么。
   * 每个结论后面必须跟一句"这意味着什么、你现在能做什么"。
   */
  lines.push("## 1. 结论摘要", "");
  lines.push(`**${v.goNoGo === "go" ? "Go" : v.goNoGo === "no-go" ? "No-Go" : "Conditional"}**`, "");
  lines.push("", VERDICT_MEANING[v.goNoGo], "");
  if (v.blockers.length > 0) {
    lines.push("### 阻塞项", "");
    for (const item of v.blockers) lines.push(`- ${item}`);
    lines.push("");
  }
  if (v.degradations.length > 0) {
    lines.push("### 降级方案", "");
    for (const item of v.degradations) lines.push(`- ${item}`);
    lines.push("");
  }
  if (v.pendingVerification.length > 0) {
    lines.push("### 待验证", "");
    for (const item of v.pendingVerification) lines.push(`- ${item}`);
    lines.push("");
  }
  if (v.blockers.length === 0 && v.degradations.length === 0 && v.pendingVerification.length === 0) {
    lines.push("所有关键能力均已在真机上验证通过。", "");
  }

  // 2. 环境
  lines.push("## 2. 环境", "");
  lines.push("| 项 | 值 |", "|---|---|");
  lines.push(`| 宿主 | ${escapeCell(report.environment.host)} |`);
  lines.push(`| 平台 | ${escapeCell(report.environment.platform)} |`);
  lines.push(`| Office 版本 | ${escapeCell(report.environment.officeVersion)} |`);
  lines.push(`| Word Build | ${escapeCell(report.environment.wordBuild ?? "未知")} |`);
  lines.push(`| 操作系统 | ${escapeCell(report.environment.osVersion ?? "未知")} |`);
  lines.push(`| 区域 | ${escapeCell(report.environment.locale)} |`);
  lines.push(`| 测试文档 | ${escapeCell(report.environment.testDocument.fileName)} |`);
  lines.push(`| 只读 | ${report.environment.testDocument.readOnly ? "是" : "否"} |`);
  lines.push(`| 已确认独立测试文档 | ${report.environment.testDocument.confirmedIsolated ? "是" : "否"} |`);
  lines.push("");

  // 3. 要求集支持矩阵
  lines.push("## 3. 要求集支持矩阵", "");
  lines.push("| 要求集 | 支持 | 版本 |", "|---|---|---|");
  for (const [key, value] of Object.entries(report.requirementSets)) {
    lines.push(`| ${escapeCell(key)} | ${value.supported ? "是" : "否"} | ${escapeCell(value.version ?? "-")} |`);
  }
  lines.push("");

  // 4. 能力实测
  lines.push("## 4. 能力实测", "");
  lines.push("| 能力 | 状态 | 依据 | 说明 |", "|---|---|---|---|");
  for (const record of report.capabilities) {
    lines.push(
      `| ${escapeCell(record.id)} | ${STATUS_LABEL[record.status]} | ${escapeCell(record.source)} | ${escapeCell(record.detail ?? record.error ?? "")} |`,
    );
  }
  lines.push("");
  if (report.probes.length > 0) {
    lines.push("### 实测探针明细", "");
    lines.push("| 探针 | 方式 | 状态 | 耗时 | 说明 |", "|---|---|---|---|---|");
    for (const probe of report.probes) {
      lines.push(
        `| ${escapeCell(probe.name)} | ${probe.method} | ${PROBE_STATUS_LABEL[probe.status]} | ${probe.durationMs}ms | ${escapeCell(probe.detail)}${probe.errorCode ? `（${escapeCell(probe.errorCode)}）` : ""} |`,
      );
    }
    lines.push("");
  }

  // 5. 性能基线
  lines.push("## 5. 性能基线", "");
  if (report.performance.length === 0) {
    lines.push("_未采集到性能样本。_", "");
  } else {
    lines.push("| 指标 | 耗时 | 样本数 |", "|---|---|---|");
    for (const sample of report.performance) {
      lines.push(`| ${escapeCell(sample.label)} | ${sample.durationMs}ms | ${sample.sampleCount} |`);
    }
    lines.push("");
  }

  // 6. 文件导出
  lines.push("## 6. 文件导出（PDF / Compressed 快照）", "");
  if (report.fileExports.length === 0) {
    lines.push("_未执行文件导出探测。_", "");
  } else {
    lines.push("| 类型 | 结果 | 切片数 | 字节数 | 页数 | 状态栏页数 | 耗时 | 错误 |", "|---|---|---|---|---|---|---|---|");
    for (const item of report.fileExports) {
      lines.push(
        `| ${item.kind} | ${item.ok ? "成功" : "失败"} | ${item.sliceCount ?? "-"} | ${item.byteSize ?? "-"} | ${item.pageCount ?? "-"} | ${item.statusBarPageCount ?? "-"} | ${item.durationMs}ms | ${escapeCell(item.errorCode ?? "")} ${escapeCell(item.errorMessage ?? "")} |`,
      );
    }
    lines.push("");
    const compressed = report.fileExports.find((e) => e.kind === "compressed");
    if (compressed?.integrity) {
      lines.push("### Compressed 快照完整性", "");
      lines.push("| 部件 | 保留 |", "|---|---|");
      const labels: Record<keyof FileExportIntegrity, string> = {
        images: "图片",
        fields: "域",
        equations: "公式",
        tables: "表格",
        comments: "批注",
        revisions: "修订",
        unsavedContent: "未保存内容",
      };
      for (const [key, label] of Object.entries(labels) as Array<[keyof FileExportIntegrity, string]>) {
        lines.push(`| ${label} | ${compressed.integrity[key] ? "是" : "否"} |`);
      }
      lines.push("");
    }
  }

  // 7. COM Bridge
  lines.push("## 7. COM Bridge", "");
  if (!report.comBridge) {
    lines.push("_未探测（Bridge 未安装或未启动）。Office.js 基础编辑不受影响。_", "");
  } else {
    lines.push("| 项 | 值 |", "|---|---|");
    lines.push(`| 可达 | ${report.comBridge.reachable ? "是" : "否"} |`);
    lines.push(`| 健康检查 | ${report.comBridge.healthOk ? "通过" : "失败"} |`);
    lines.push(`| Word 版本 | ${escapeCell(report.comBridge.wordVersion ?? "未知")} |`);
    lines.push(`| STA 线程 | ${report.comBridge.staThread ? "是" : "否"} |`);
    lines.push(`| 打开文档数 | ${report.comBridge.documentCount} |`);
    lines.push("");
    if (report.comBridge.error) lines.push(`错误：${escapeCell(report.comBridge.error)}`, "");
  }

  // 8. PDF Analyzer
  lines.push("## 8. PDF Analyzer", "");
  if (!report.pdfAnalyzer) {
    lines.push("_未探测（PDF Analyzer 未安装或未启动）。_", "");
  } else {
    lines.push("| 项 | 值 |", "|---|---|");
    lines.push(`| 可达 | ${report.pdfAnalyzer.reachable ? "是" : "否"} |`);
    lines.push(`| 版本 | ${escapeCell(report.pdfAnalyzer.version ?? "未知")} |`);
    lines.push(`| PyMuPDF | ${escapeCell(report.pdfAnalyzer.pymupdfVersion ?? "未知")} |`);
    lines.push("");
  }

  // 9. 修改类测试
  lines.push("## 9. 修改类测试", "");
  lines.push("> 所有修改类测试**仅在独立测试文档**上执行；未确认时全部跳过。", "");
  if (report.modificationTests.length === 0) {
    lines.push("_未执行修改类测试。_", "");
  } else {
    lines.push("| 测试 | 文档 | 执行 | 结果 | 可逆 | 说明 |", "|---|---|---|---|---|---|");
    for (const test of report.modificationTests) {
      lines.push(
        `| ${escapeCell(test.id)} | ${escapeCell(test.documentFileName)} | ${test.executed ? "是" : "否"} | ${test.passed === null ? "未判定" : test.passed ? "通过" : "失败"} | ${test.reversible ? "是" : "否"} | ${escapeCell(test.detail)}${test.skippedReason ? `（跳过：${escapeCell(test.skippedReason)}）` : ""} |`,
      );
    }
    lines.push("");
  }

  // 10. 待验证项
  lines.push("## 10. 待验证项", "");
  if (v.pendingVerification.length === 0) {
    lines.push("_无。_", "");
  } else {
    for (const item of v.pendingVerification) lines.push(`- ${item}`);
    lines.push("");
  }

  // 11. 降级方案
  lines.push("## 11. 降级方案", "");
  if (v.degradations.length === 0) {
    lines.push("_无。_", "");
  } else {
    for (const item of v.degradations) lines.push(`- ${item}`);
    lines.push("");
  }

  return lines.join("\n");
}

/** 序列化 JSON。缩进 2 空格，便于人工 diff 两次探测结果。 */
export function renderJson(report: Phase0Report): string {
  return JSON.stringify(report, null, 2);
}

/** 触发浏览器下载。在 Node 测试环境下不执行。 */
export function downloadFile(fileName: string, content: string, mimeType: string): void {
  if (typeof document === "undefined" || typeof URL.createObjectURL !== "function") return;
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  // 立即回收会让部分浏览器的下载中断，延迟释放。
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

/** 导出两种格式：JSON（机器可读）与 Markdown（人工评审）。 */
export function exportPhase0Report(report: Phase0Report): { json: string; markdown: string } {
  const json = renderJson(report);
  const markdown = renderMarkdown(report);
  downloadFile("phase-0-report.json", json, "application/json");
  downloadFile("phase-0-report.md", markdown, "text/markdown");
  return { json, markdown };
}
/** 收集器地址的存储键。默认 5199，可在设置里改。 */
export const COLLECTOR_URL_KEY = "wa.phase0.collectorUrl";

/** 读取收集器地址；存储不可用时回退默认值。 */
export function loadCollectorUrl(): string {
  try {
    return window.localStorage.getItem(COLLECTOR_URL_KEY) ?? DEFAULT_COLLECTOR_URL;
  } catch {
    return DEFAULT_COLLECTOR_URL;
  }
}

export function saveCollectorUrl(url: string): void {
  try {
    window.localStorage.setItem(COLLECTOR_URL_KEY, url);
  } catch {
    // 存储不可用时本次会话仍可用，不阻断。
  }
}

/**
 * 报告信封：schema 字段 + markdown 全文。
 *
 * 为什么要多带一个 markdown 字段：收集器只接收一个 JSON body，
 * 但人工评审看的是 .md。把两者放进同一个请求，能保证 .json 与 .md
 * 一定来自**同一次**探测，不会出现"报告和结论对不上"。
 */
export interface ReportEnvelope extends Phase0Report {
  markdown: string;
}

/** 组装报告信封。 */
export function buildReportEnvelope(report: Phase0Report): ReportEnvelope {
  return { ...report, markdown: renderMarkdown(report) };
}

/**
 * 运行结束后的报告投递：先尝试本机收集器，失败则降级为本地下载。
 *
 * 无论走哪条路都会返回投递结果，UI 据此提示用户报告去了哪里——
 * 静默失败会让"报告没生成"和"报告生成了但没送到"无法区分。
 */
export async function deliverPhase0Report(
  report: Phase0Report,
  options: { collectorUrl?: string; allowDownloadFallback?: boolean } = {},
): Promise<{
  channel: "collector" | "download" | "none";
  delivered: boolean;
  detail: string;
  jsonPath?: string;
  markdownPath?: string;
}> {
  const collectorUrl = options.collectorUrl ?? loadCollectorUrl();
  const allowDownload = options.allowDownloadFallback !== false;
  const envelope = buildReportEnvelope(report);

  const delivery = await postCollectorReport(collectorUrl, envelope as unknown as Record<string, unknown>);
  if (delivery.delivered) {
    return {
      channel: "collector",
      delivered: true,
      detail: `已发送到收集器（${delivery.durationMs}ms）`,
      jsonPath: delivery.jsonPath,
      markdownPath: delivery.markdownPath,
    };
  }

  // 失败原因写回 /log：如果连 /log 也写不进去，说明收集器根本没起。
  const logged = await postCollectorLog(
    collectorUrl,
    `报告投递失败：${delivery.error ?? "未知原因"}；已降级为本地下载。`,
  );

  if (!allowDownload) {
    return {
      channel: "none",
      delivered: false,
      detail: `收集器投递失败：${delivery.error ?? "未知原因"}（已禁用本地下载降级）`,
    };
  }

  const { json, markdown } = exportPhase0Report(report);
  return {
    channel: "download",
    delivered: true,
    detail: `收集器投递失败（${delivery.error ?? "未知原因"}），已降级为本地下载${logged ? "，失败原因已写入 /log" : ""}（JSON ${json.length} 字符 / Markdown ${markdown.length} 字符）`,
  };
}
