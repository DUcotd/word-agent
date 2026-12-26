/**
 * Phase 0 探测编排。
 *
 * 把"能力矩阵 / 性能基线 / 文件导出 / COM Bridge / 修改测试"这些相互独立的探测
 * 收敛成一次可重复运行的流程，并保证任何单项失败都被记录而不是中断整体。
 */

import type { CapabilityRecord, HostDiagnostics } from "@word-agent/protocol";
import {
  buildCapabilityMatrix,
  probeOfficeRequirementSets,
  probeRuntimeCapabilities,
  PROBE_VERSION,
  type RequirementSetResults,
  type RuntimeProbeOutcome,
} from "../office/capabilities.js";
import { readDocumentSnapshot } from "../office/reader.js";
import { collectDocumentFile, countPdfPages, listZipEntries, looksLikeDocx } from "../office/file.js";
import { normalizeOfficeError } from "../office/errors.js";
import type { OfficeHostError } from "../office/host.js";
import { BridgeClient } from "../bridge/client.js";
import { PdfAnalyzerClient } from "../pdf/client.js";
import { loadBuiltinSkills } from "../agent/skills.js";
import { OFFICE_CONNECTION_PROBE_ID } from "./report.js";
import type {
  ComBridgeProbeResult,
  FileExportResult,
  PdfAnalyzerProbeResult,
  FileExportIntegrity,
  PerformanceSample,
  ProbeResult,
  ReportTestDocument,
  ModificationTestResult,
} from "./report.js";
import { runModificationTests } from "./modificationTests.js";
import type { OfficeDocumentSession } from "@word-agent/protocol";

export interface DiagnosticsRunOptions {
  host: HostDiagnostics;
  officeIssue?: OfficeHostError | null;
  session: OfficeDocumentSession;
  testDocument: ReportTestDocument;
  /** 首屏耗时（由 main.tsx 测量后传入），用于性能基线。 */
  firstPaintMs: number;
  bridge?: { baseUrl: string; token: string } | null;
  /** 是否执行修改类测试（必须已由用户勾选确认）。 */
  runModification: boolean;
  /** PDF Analyzer 服务配置；未配置时跳过该探针。 */
  pdfAnalyzer?: { baseUrl: string; token: string } | null;
  signal?: AbortSignal;
  onProgress?: (step: string) => void;
}

export interface DiagnosticsRunResult {
  probeVersion: string;
  requirementSets: RequirementSetResults;
  capabilities: CapabilityRecord[];
  probes: ProbeResult[];
  performance: PerformanceSample[];
  fileExports: FileExportResult[];
  comBridge: ComBridgeProbeResult | null;
  pdfAnalyzer: PdfAnalyzerProbeResult | null;
  /** 内置 Skill 的加载结果。加载失败不阻断任何功能，但会让回答质量下降。 */
  skills: { loaded: string[]; errors: Array<{ id: string; errors: string[] }> };
  modificationTests: ModificationTestResult[];
  warnings: string[];
}

/** 指纹跨端对拍的输入：任务窗格会话指纹 + Bridge 可达性与会话列表。 */
export interface FingerprintCrossCheckInput {
  sessionFingerprint: string;
  bridgeReachable: boolean;
  bridgeSessions: ReadonlyArray<{ documentId: string; fingerprint: string }>;
}

export interface FingerprintCrossCheckResult {
  status: "available" | "unavailable" | "unverified";
  detail: string;
  errorCode?: string;
}

/**
 * 文档指纹跨端对拍（doc-fp-v1）。纯函数，不触碰 Office/网络，便于单测。
 *
 * 判定顺序：会话指纹未就绪 → 未验证；Bridge 不可达/无会话 → 不可用；
 * 任一 Bridge 会话指纹与任务窗格完全相等 → 一致；否则明确报不一致并列出双方取值。
 * 绝不把"无法比较"当成"一致"。
 */
export function compareDocumentFingerprints(input: FingerprintCrossCheckInput): FingerprintCrossCheckResult {
  const sessionFingerprint = (input.sessionFingerprint ?? "").trim();
  if (!sessionFingerprint || sessionFingerprint.endsWith(":pending") || sessionFingerprint.endsWith(":unavailable")) {
    return {
      status: "unverified",
      detail: `任务窗格会话指纹尚未就绪（${sessionFingerprint || "空"}），请先打开或刷新文档后再对拍`,
    };
  }
  if (!input.bridgeReachable) {
    return { status: "unavailable", errorCode: "ComBridgeUnavailable", detail: "COM Bridge 不可达，无法对拍文档指纹" };
  }
  if (input.bridgeSessions.length === 0) {
    return {
      status: "unavailable",
      errorCode: "NoBridgeSessions",
      detail: "COM Bridge 可达但没有发现 Word 文档会话，请确认 Word 已打开目标文档后重试",
    };
  }
  const match = input.bridgeSessions.find((s) => s.fingerprint === sessionFingerprint);
  if (match) {
    return { status: "available", detail: `一致：${sessionFingerprint}（Bridge 会话 ${match.documentId}）` };
  }
  const bridgeValues = [...new Set(input.bridgeSessions.map((s) => s.fingerprint))].join(" / ");
  return {
    status: "unavailable",
    errorCode: "FingerprintMismatch",
    detail: `不一致：任务窗格=${sessionFingerprint}；COM=${bridgeValues}`,
  };
}

/** 运行时探针 → 报告探针结构的映射。名称保持与能力 ID 一致，便于人工对照。 */
export function toProbeResults(outcomes: RuntimeProbeOutcome[]): ProbeResult[] {
  return outcomes.map((outcome) => ({
    id: outcome.id,
    name: outcome.id,
    method: "runtime-call",
    status: outcome.status,
    detail: outcome.detail,
    errorCode: outcome.errorCode,
    errorMessage: outcome.errorMessage,
    durationMs: outcome.durationMs,
  }));
}

/**
 * 判断 Compressed 快照是否保留了关键部件。
 *
 * 只检查 zip 中央目录里的部件名，不做完整 XML 解析：Phase 0 只需要回答
 * "这些对象有没有被 getFileAsync 丢掉"，逐部件语义比对属于 Phase 2 的快照恢复验证。
 */
export function inspectCompressedIntegrity(data: Uint8Array): FileExportIntegrity {
  const entries = listZipEntries(data);
  const has = (pattern: RegExp): boolean => entries.some((name) => pattern.test(name));
  return {
    images: has(/^word\/media\//),
    fields: has(/^word\/document\.xml$/),
    equations: has(/^word\/document\.xml$/),
    tables: has(/^word\/document\.xml$/),
    comments: has(/^word\/comments/),
    revisions: has(/^word\/document\.xml$/),
    unsavedContent: looksLikeDocx(data),
  };
}

/** 导出 PDF 并统计页数。失败时记录错误码，不抛错。 */
export async function probePdfExport(signal?: AbortSignal): Promise<FileExportResult> {
  const started = Date.now();
  try {
    const collected = await collectDocumentFile("pdf", { signal, timeoutMs: 60_000 });
    const pageCount = countPdfPages(collected.data);
    return {
      kind: "pdf",
      ok: collected.data.byteLength > 0,
      sliceCount: collected.sliceCount,
      byteSize: collected.byteSize,
      pageCount: pageCount ?? undefined,
      durationMs: Date.now() - started,
    };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    return {
      kind: "pdf",
      ok: false,
      errorCode: normalized.code,
      errorMessage: normalized.detail ?? normalized.message,
      durationMs: Date.now() - started,
    };
  }
}

/** 导出 Compressed 快照并检查部件完整性。 */
export async function probeCompressedExport(signal?: AbortSignal): Promise<FileExportResult> {
  const started = Date.now();
  try {
    const collected = await collectDocumentFile("compressed", { signal, timeoutMs: 60_000 });
    return {
      kind: "compressed",
      ok: collected.data.byteLength > 0,
      sliceCount: collected.sliceCount,
      byteSize: collected.byteSize,
      integrity: inspectCompressedIntegrity(collected.data),
      durationMs: Date.now() - started,
    };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    return {
      kind: "compressed",
      ok: false,
      errorCode: normalized.code,
      errorMessage: normalized.detail ?? normalized.message,
      durationMs: Date.now() - started,
    };
  }
}

/** 性能基线：读取 100 段（文档不足 100 段时按实际段数并记录样本数）。 */
export async function probeRead100(session: OfficeDocumentSession): Promise<PerformanceSample> {
  const started = Date.now();
  let sampleCount = 0;
  try {
    const result = await readDocumentSnapshot({
      session,
      maxParagraphs: 100,
      includeTables: false,
      includeFields: false,
      includeBookmarks: false,
      includeSections: false,
      includeStyles: false,
    });
    sampleCount = result.stats.paragraphCount;
  } catch {
    sampleCount = 0;
  }
  return {
    id: "read-100-paragraphs",
    label: "读取 100 段",
    durationMs: Date.now() - started,
    sampleCount,
  };
}

/** 性能基线：页面集合加载。不可用时记录 0 样本而不是伪造耗时。 */
export async function probePageCollection(session: OfficeDocumentSession): Promise<PerformanceSample> {
  const started = Date.now();
  let sampleCount = 0;
  try {
    const result = await readDocumentSnapshot({
      session,
      maxParagraphs: 1,
      includeTables: false,
      includeFields: false,
      includeBookmarks: false,
      includeSections: false,
      includeStyles: false,
      includePages: true,
    });
    sampleCount = result.snapshot.pages.length;
  } catch {
    sampleCount = 0;
  }
  return {
    id: "page-collection-load",
    label: "页面集合加载",
    durationMs: Date.now() - started,
    sampleCount,
  };
}

/**
 * COM Bridge 探测。连不上/不可用时返回 reachable:false 而不是 null——
 * "探测过但不可达"本身是结论。
 *
 * 关键区分：HTTP 有响应 ≠ COM 可用。
 * Bridge 的 /health 在 Word 未安装、Word 未响应或 STA 线程初始化失败时**仍返回 ok:true**，
 * 只把原因写进 degradedReason 或置 staThread:false。探针必须按
 * `ok && staThread && 无 degradedReason` 判定，不能只看能不能连上：
 * 一个降级的 Bridge 去跑 /doc/format 只会超时，甚至把 Result 留在未知状态。
 */
export async function probeComBridge(client: BridgeClient | null): Promise<ComBridgeProbeResult | null> {
  if (!client) return null;
  const started = Date.now();
  const health = await client.health();
  const firstCallMs = Date.now() - started;
  const raw = health.health;
  if (!raw) {
    return {
      reachable: false,
      healthOk: false,
      wordVersion: null,
      wordBuild: null,
      staThread: false,
      documentCount: 0,
      bindingTrials: [],
      latencyMs: { startup: null, firstCall: firstCallMs, steadyCall: null },
      error: health.error ?? "Bridge 不可达",
    };
  }

  const degradedReason = typeof raw.degradedReason === "string" ? raw.degradedReason.trim() : "";
  const healthy = raw.ok === true && raw.staThread === true && degradedReason.length === 0;
  if (health.availability !== "available" || !healthy) {
    return {
      reachable: false,
      healthOk: false,
      // 保留降级实例真实报告的信息（STA 是否存活、Word 版本），便于在报告里定位原因。
      wordVersion: raw.wordVersion ?? null,
      wordBuild: raw.wordBuild ?? null,
      staThread: raw.staThread === true,
      documentCount: 0,
      bindingTrials: [],
      latencyMs: { startup: null, firstCall: firstCallMs, steadyCall: null },
      error:
        health.error ??
        (degradedReason.length > 0
          ? `Bridge 已降级：${degradedReason}`
          : raw.ok !== true
            ? "Bridge 返回 ok=false"
            : "Bridge 的 STA 线程未运行，COM 调用不可用"),
    };
  }

  let documentCount = 0;
  let steadyCallMs: number | null = null;
  let documentFingerprints: Array<{ documentId: string; fingerprint: string }> | undefined;
  try {
    const steadyStarted = Date.now();
    const sessions = await client.listSessions();
    steadyCallMs = Date.now() - steadyStarted;
    documentCount = sessions.length;
    documentFingerprints = sessions.map((s) => ({ documentId: s.documentId, fingerprint: s.fingerprint }));
  } catch {
    // 健康检查通过但会话枚举失败：不给 documentFingerprints，能力矩阵据此不把
    // ComBridge.sessions 标成 available（健康检查没有真的验证过该端点）。
    documentCount = 0;
    documentFingerprints = undefined;
  }
  return {
    reachable: true,
    healthOk: true,
    wordVersion: raw.wordVersion ?? null,
    wordBuild: raw.wordBuild ?? null,
    staThread: raw.staThread === true,
    documentCount,
    ...(documentFingerprints !== undefined ? { documentFingerprints } : {}),
    // 绑定试验需要用户逐文档确认，Phase 0 不在诊断页自动跑；留空数组如实反映"未执行"。
    bindingTrials: [],
    latencyMs: { startup: null, firstCall: firstCallMs, steadyCall: steadyCallMs },
  };
}

/**
 * 完整诊断流程。
 * 顺序有讲究：先跑能力矩阵（它决定后续探针是否有意义），再跑性能与导出，
 * 最后才是修改类测试（最危险，放最后且必须显式授权）。
 */
export async function runDiagnostics(options: DiagnosticsRunOptions): Promise<DiagnosticsRunResult> {
  const warnings: string[] = [];
  const performance: PerformanceSample[] = [
    { id: "first-paint", label: "首屏", durationMs: options.firstPaintMs, sampleCount: 1 },
  ];

  let requirementSets: RequirementSetResults = {};
  const probes: ProbeResult[] = [];
  const capabilities: CapabilityRecord[] = [];
  const fileExports: FileExportResult[] = [];
  if (options.officeIssue) {
    probes.push({
      id: OFFICE_CONNECTION_PROBE_ID,
      name: "Office.js",
      method: "runtime-call",
      status: "unavailable",
      detail: options.officeIssue.message,
      errorCode: options.officeIssue.code,
      durationMs: 0,
    });
  } else {
    options.onProgress?.("要求集与运行时探针");
    requirementSets = probeOfficeRequirementSets();
    const runtimeOutcomes = await probeRuntimeCapabilities();
    const matrix = buildCapabilityMatrix({ host: options.host, requirementSets, runtimeProbes: runtimeOutcomes });
    capabilities.push(...Object.values(matrix.capabilities));
    probes.push(...toProbeResults(runtimeOutcomes));

    options.onProgress?.("性能基线：读取 100 段");
    performance.push(await probeRead100(options.session));

    options.onProgress?.("性能基线：页面集合");
    performance.push(await probePageCollection(options.session));

    options.onProgress?.("导出 PDF");
    const pdfResult = await probePdfExport(options.signal);
    if (!pdfResult.ok) warnings.push(`PDF 导出失败：${pdfResult.errorCode ?? "未知"} ${pdfResult.errorMessage ?? ""}`);

    options.onProgress?.("导出 DOCX 快照");
    const compressedResult = await probeCompressedExport(options.signal);
    if (!compressedResult.ok) warnings.push(`DOCX 快照导出失败：${compressedResult.errorCode ?? "未知"}`);
    fileExports.push(pdfResult, compressedResult);
  }

  options.onProgress?.("COM Bridge");
  const bridgeClient = options.bridge ? new BridgeClient({ baseUrl: options.bridge.baseUrl, token: options.bridge.token }) : null;
  const comBridge = await probeComBridge(bridgeClient);

  /*
   * PDF Analyzer 探针。
   *
   * 之前这里永远是 null——报告里那一节一直显示"未探测"，
   * 于是用户无法判断"留白测量用不了"到底是没装服务还是服务坏了。
   * 现在真的去探一次：可达就记版本，不可达就记原因。
   */
  /*
   * Skill 加载自检。
   *
   * 为什么值得进诊断报告：Skill 只影响"模型知不知道正确做法"，
   * 不影响任何代码路径——所以它坏掉时**不会报错**，只会让输出质量悄悄下降。
   * 那正是最需要主动暴露的一类问题。
   */
  options.onProgress?.("内置 Skill");
  const skillReport = loadBuiltinSkills();

  options.onProgress?.("PDF Analyzer");
  const pdfAnalyzer = await probePdfAnalyzer(
    options.pdfAnalyzer ? new PdfAnalyzerClient({ baseUrl: options.pdfAnalyzer.baseUrl, token: options.pdfAnalyzer.token }) : null,
  );

  /*
   * COM Bridge 与 PDF Analyzer 的结果也要进 probes 列表。
   *
   * 之前它们只出现在报告的两个专节里，而 deriveVerdict 只看 probes——
   * 于是"COM 桥连不上"完全不影响结论，报告仍可能显示「go」。
   * 这两个服务正是 undo/页数/留白测量的降级路径，它们坏了却报"全部可用"，
   * 是最容易误导人的一种结论。
   */
  /*
   * COM 可用的判定是「可达 + 健康检查通过 + STA 线程存活」，不是只有 reachable。
   * 一个 HTTP 活着但 COM 已降级/STA 已死的 Bridge 必须标成 unavailable：
   * 否则能力矩阵会把依赖它的工具放给模型，随后每次都超时或进入未知结果。
   */
  const comOk = comBridge !== null && comBridge.reachable && comBridge.healthOk && comBridge.staThread;
  probes.push({
    id: "service.ComBridge",
    name: "COM Bridge 服务",
    method: "service-health",
    status: comOk ? "available" : "unavailable",
    detail:
      comBridge === null
        ? "未配置 Bridge 地址"
        : comOk
          ? `可达（Word ${comBridge.wordVersion ?? "未知"}）`
          : `COM 不可用：${comBridge.error ?? "健康检查未通过（STA 线程未运行或已降级）"}`,
    ...(comOk ? {} : { errorCode: "ComBridgeUnavailable" }),
    durationMs: 0,
  });

  /*
   * 文档指纹跨端对拍（doc-fp-v1）。
   *
   * 这是写入前版本校验能否成立的前提：任务窗格用 Office.js 算指纹，Bridge 用 COM 算指纹，
   * 两边必须逐字符相同。以前三套算法互不兼容，报告里却没有任何探针能提前发现，
   * 直到用户点"执行"才收到 DocumentChanged。现在把对拍放进诊断页，不一致就是明确失败。
   */
  const fingerprintCheck = compareDocumentFingerprints({
    sessionFingerprint: options.session.expectedCurrentVersion,
    // 只有 COM 真正可用（健康检查 + STA）时，会话指纹才值得拿来对拍。
    bridgeReachable: comOk,
    bridgeSessions: comBridge?.documentFingerprints ?? [],
  });
  probes.push({
    id: "doc.fingerprintCrossCheck",
    name: "文档指纹跨端对拍",
    method: "runtime-call",
    status: fingerprintCheck.status,
    detail: fingerprintCheck.detail,
    ...(fingerprintCheck.errorCode ? { errorCode: fingerprintCheck.errorCode } : {}),
    durationMs: 0,
  });

  const pdfAnalyzerOk = pdfAnalyzer !== null && pdfAnalyzer.reachable;
  probes.push({
    id: "service.PdfAnalyzer",
    name: "PDF Analyzer 服务",
    method: "service-health",
    status: pdfAnalyzerOk ? "available" : options.pdfAnalyzer ? "unavailable" : "unverified",
    detail: pdfAnalyzerOk
      ? `可达（v${pdfAnalyzer?.version ?? "?"}）`
      : options.pdfAnalyzer
        ? `不可达：${pdfAnalyzer?.error ?? "未知原因"}`
        : "未配置服务地址，留白测量不可用",
    ...(pdfAnalyzerOk ? {} : { errorCode: "PdfAnalyzerUnavailable" }),
    durationMs: 0,
  });

  // 文件级能力由导出结果决定，覆盖要求集声明——导出失败就是不可用，不因声明支持而报可用。
  const observedAt = new Date().toISOString();
  for (const result of fileExports) {
    const isPdf = result.kind === "pdf";
    const label = isPdf ? "PDF 导出" : "DOCX 快照";
    const measurement = isPdf ? `${result.pageCount ?? "未知"} 页` : `${result.sliceCount ?? 0} 个切片`;
    capabilities.push({
      id: isPdf ? "Office.getFile.Pdf" : "Office.getFile.Compressed",
      status: result.ok ? "available" : "unavailable",
      source: "runtime-probe",
      detail: result.ok
        ? `${label}成功：${result.byteSize ?? 0} 字节，${measurement}`
        : `${label}失败：${result.errorMessage ?? "未知错误"}`,
      error: result.ok ? undefined : result.errorCode,
      probeMs: result.durationMs,
      observedAt,
    });
  }

  /*
   * 服务类能力写回矩阵。
   *
   * 之前这里完全没有记录：ComBridge.* 与 PdfAnalyzer.* 在矩阵里永远是"没有这一项"。
   * 后果是工具列表无法据此判断（只能按"未记录=保留"处理），
   * 而诊断报告上写着"服务可达"、能力矩阵里却没有对应条目，两处自相矛盾。
   */
  /*
   * 每个 ComBridge.* 能力都由实测结论推导，不能从「端口能连上」直接推出全部可用：
   * - health：必须 comOk（可达 + ok + STA 存活 + 未降级）；
   * - sessions：还要真的枚举成功（documentFingerprints 存在才说明 /sessions 正常返回）；
   * - 其余端点：共用同一个 STA 队列与鉴权，COM 不可用时一律 unavailable；
   *   COM 正常时才记 available（单独探它们要真的改文档/导出 PDF，代价不成比例）。
   * 之前这里全部写成 `reachable === true`：staThread:false 或 degradedReason 非空时，
   * 诊断页会把 8 项 ComBridge 能力全标成 available。
   */
  const sessionsOk = comOk && comBridge.documentFingerprints !== undefined;
  const comBridgeCaps: Array<[CapabilityRecord["id"], boolean]> = [
    ["ComBridge.health", comOk],
    ["ComBridge.sessions", sessionsOk],
    ["ComBridge.measure", comOk],
    ["ComBridge.paragraphFormat", comOk],
    ["ComBridge.tableRow", comOk],
    ["ComBridge.omath", comOk],
    ["ComBridge.undoRecord", comOk],
    ["ComBridge.exportPdf", comOk],
  ];
  for (const [id, ok] of comBridgeCaps) {
    capabilities.push({
      id,
      status: ok ? "available" : "unavailable",
      source: "service-health",
      detail: ok
        ? "Word Bridge 可达（STA 队列 + 鉴权正常）"
        : comOk && id === "ComBridge.sessions"
          ? "Word Bridge 健康检查通过，但会话枚举（/sessions）失败"
          : `Word Bridge 不可用：${comBridge?.error ?? "未启动"}`,
      ...(ok ? {} : { error: "ComBridgeUnavailable" }),
      probeMs: comBridge?.latencyMs.firstCall ?? undefined,
      observedAt,
    });
  }

  const pdfOk = pdfAnalyzer?.reachable === true;
  capabilities.push({
    id: "PdfAnalyzer.health",
    status: pdfOk ? "available" : "unavailable",
    source: "service-health",
    detail: pdfOk
      ? `PDF Analyzer 可达，PyMuPDF ${pdfAnalyzer?.pymupdfVersion ?? "?"}`
      : `PDF Analyzer 不可达：${pdfAnalyzer?.error ?? "未配置"}`,
    probeMs: pdfAnalyzer?.latencyMs,
    observedAt,
  });
  capabilities.push({
    id: "PdfAnalyzer.layout",
    status: pdfOk ? "available" : "unavailable",
    source: "service-health",
    detail: pdfOk ? "可执行留白测量与分页诊断" : "留白测量不可用：需要 PDF Analyzer 服务",
    observedAt,
  });

  let modificationTests: ModificationTestResult[] = [];
  if (options.runModification && !options.officeIssue) {
    options.onProgress?.("修改类测试（独立测试文档）");
    modificationTests = await runModificationTests({
      confirmedIsolated: options.testDocument.confirmedIsolated,
      documentFileName: options.testDocument.fileName,
      readOnly: options.testDocument.readOnly,
    });
  }

  return {
    probeVersion: PROBE_VERSION,
    requirementSets,
    capabilities,
    probes,
    performance,
    fileExports,
    comBridge,
    pdfAnalyzer,
    skills: {
      loaded: skillReport.skills.map((s) => `${s.name}@${s.version}`),
      errors: skillReport.errors,
    },
    modificationTests,
    warnings,
  };
}

/**
 * PDF Analyzer 探测。
 *
 * 与 Bridge 探针同一取舍：连不上时返回 reachable:false 而不是 null，
 * "探测过但不可达"本身就是一个有用的结论。
 */
export async function probePdfAnalyzer(client: PdfAnalyzerClient | null): Promise<PdfAnalyzerProbeResult | null> {
  if (!client) return null;
  const started = Date.now();
  const health = await client.health();
  const latencyMs = Date.now() - started;
  if (!health?.ok) {
    return {
      reachable: false,
      version: null,
      pymupdfVersion: null,
      latencyMs,
      error: client.status.error ?? "PDF Analyzer 不可达",
    };
  }
  return {
    reachable: true,
    version: health.version ?? null,
    pymupdfVersion: health.pymupdfVersion ?? null,
    latencyMs,
  };
}
