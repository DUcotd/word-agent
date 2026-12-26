/**
 * 诊断面板控制器（M3）。
 *
 * 诊断页原先在组件里直接调用 runDiagnostics（Office 探针 / Bridge / PDF 客户端）、
 * 组装报告、探测收集器、投递与导出下载。M3 把这些编排收敛到这里：
 * 组件只渲染结论/能力矩阵/探针明细，并调用 run / exportReport 等动作。
 *
 * 外部能力通过 DiagnosticsAdapters 注入：默认实现调用真实探针、报告与收集器；
 * 测试传入假实现即可驱动真实 hook（报告仍由真实 buildReport/deriveVerdict 组装）。
 */
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { CapabilityRecord, HostDiagnostics } from "@word-agent/protocol";
import { t } from "../i18n/index.js";
import { describeOfficeConnectionIssue } from "../office/host.js";
import { selectHost, selectSession, useAppDispatch, useAppSelector } from "../state/store.js";
import { loadBridgeToken, loadBridgeUrl, loadPdfToken, loadPdfUrl } from "../state/settings.js";
import { runDiagnostics, type DiagnosticsRunOptions, type DiagnosticsRunResult } from "../diagnostics/probes.js";
import { getCollectorHealth, type CollectorHealth } from "../diagnostics/collector.js";
import {
  buildEnvironment,
  buildReport,
  deliverPhase0Report,
  exportPhase0Report,
  loadCollectorUrl,
  saveCollectorUrl,
  type ModificationTestResult,
  type Phase0Report,
} from "../diagnostics/report.js";

/** 报告投递结果（收集器优先，失败降级为本地下载）。 */
export interface DiagnosticsDelivery {
  channel: string;
  delivered: boolean;
  detail: string;
}

/** 诊断页依赖的外部能力端口（探针 / 报告 / 收集器 / 导出下载 / 本地服务配置）。 */
export interface DiagnosticsAdapters {
  /** 读取 Bridge 与 PDF Analyzer 的地址与 token（来自本地存储）。 */
  loadServiceConfig(): {
    bridge: { baseUrl: string; token: string };
    pdfAnalyzer: { baseUrl: string; token: string };
  };
  /** 运行全部探针（要求集/运行时/性能/文件导出/COM/PDF/Skill/修改类测试）。 */
  runProbes(options: DiagnosticsRunOptions): Promise<DiagnosticsRunResult>;
  /** 首屏耗时：main.tsx 首次渲染后写入 window；没有时回退 performance.now()。 */
  readFirstPaintMs(): number;
  /** 探测报告收集器是否在线；不在线返回 null。 */
  probeCollector(collectorUrl: string): Promise<CollectorHealth | null>;
  loadCollectorUrl(): string;
  saveCollectorUrl(url: string): void;
  /** 运行结束后自动投递报告。 */
  deliverReport(report: Phase0Report, collectorUrl: string): Promise<DiagnosticsDelivery>;
  /** 手动导出 JSON + Markdown 报告（浏览器下载）。 */
  exportReport(report: Phase0Report): void;
}

export type DiagnosticsAdapterOverrides = Partial<DiagnosticsAdapters>;

/** 生产默认适配器：真实探针、报告收集器、浏览器下载与本地存储。 */
export const defaultDiagnosticsAdapters: DiagnosticsAdapters = {
  loadServiceConfig: () => ({
    bridge: { baseUrl: loadBridgeUrl(), token: loadBridgeToken() },
    pdfAnalyzer: { baseUrl: loadPdfUrl(), token: loadPdfToken() },
  }),
  runProbes: (options) => runDiagnostics(options),
  readFirstPaintMs: () =>
    (window as unknown as { __waFirstPaintMs?: number }).__waFirstPaintMs ??
    (typeof performance !== "undefined" ? Math.round(performance.now()) : 0),
  probeCollector: (collectorUrl) => getCollectorHealth(collectorUrl),
  loadCollectorUrl,
  saveCollectorUrl,
  deliverReport: (report, collectorUrl) => deliverPhase0Report(report, { collectorUrl }),
  exportReport: (report) => {
    exportPhase0Report(report);
  },
};

/** 合并覆盖项；未覆盖的端口保持真实实现。 */
export function resolveDiagnosticsAdapters(overrides: DiagnosticsAdapterOverrides = {}): DiagnosticsAdapters {
  return {
    loadServiceConfig: overrides.loadServiceConfig ?? defaultDiagnosticsAdapters.loadServiceConfig,
    runProbes: overrides.runProbes ?? defaultDiagnosticsAdapters.runProbes,
    readFirstPaintMs: overrides.readFirstPaintMs ?? defaultDiagnosticsAdapters.readFirstPaintMs,
    probeCollector: overrides.probeCollector ?? defaultDiagnosticsAdapters.probeCollector,
    loadCollectorUrl: overrides.loadCollectorUrl ?? defaultDiagnosticsAdapters.loadCollectorUrl,
    saveCollectorUrl: overrides.saveCollectorUrl ?? defaultDiagnosticsAdapters.saveCollectorUrl,
    deliverReport: overrides.deliverReport ?? defaultDiagnosticsAdapters.deliverReport,
    exportReport: overrides.exportReport ?? defaultDiagnosticsAdapters.exportReport,
  };
}

export interface DiagnosticsControllerOptions {
  /** 测试注入点；不传则使用真实探针/报告/收集器/下载适配器。 */
  adapters?: DiagnosticsAdapterOverrides;
}

export interface DiagnosticsController {
  running: boolean;
  progress: string;
  report: Phase0Report | null;
  error: string | null;
  confirmedIsolated: boolean;
  runModification: boolean;
  collectorUrl: string;
  collectorOnline: boolean | null;
  delivery: DiagnosticsDelivery | null;
  wordReady: boolean;
  /** 能力矩阵按 id 排序后的行（纯展示派生）。 */
  capabilityRows: CapabilityRecord[];
  modificationRows: ModificationTestResult[];
  testDocumentName: string;
  testDocumentReadOnly: boolean;
  run(): Promise<void>;
  exportReport(): void;
  updateCollectorUrl(value: string): void;
  setRunModification(checked: boolean): void;
  setConfirmedIsolated(checked: boolean): void;
}

/**
 * 诊断面板控制器 hook。
 *
 * 两条硬性规则在动作里守住：
 * 1. 修改类测试必须同时满足「显式勾选运行」+「确认独立测试文档」+「Word 宿主」；
 * 2. 实测结论写回全局能力矩阵，否则诊断页"全绿"而工具层仍按不可用收缩。
 */
export function useDiagnosticsController(options: DiagnosticsControllerOptions = {}): DiagnosticsController {
  const { adapters } = options;
  const dispatch = useAppDispatch();
  const host = useAppSelector(selectHost);
  const session = useAppSelector(selectSession);
  const resolved = useMemo(() => resolveDiagnosticsAdapters(adapters), [adapters]);
  const adaptersRef = useRef(resolved);
  adaptersRef.current = resolved;

  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState("");
  const [report, setReport] = useState<Phase0Report | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [confirmedIsolated, setConfirmedIsolatedState] = useState(false);
  const [runModification, setRunModificationState] = useState(false);
  const [collectorUrl, setCollectorUrlState] = useState<string>(() => resolved.loadCollectorUrl());
  const [collectorOnline, setCollectorOnline] = useState<boolean | null>(null);
  const [delivery, setDelivery] = useState<DiagnosticsDelivery | null>(null);
  const wordReady = host?.isWord === true;

  // 进入诊断页时探测一次收集器：让用户在点"开始探测"之前就知道报告会送去哪。
  useEffect(() => {
    let cancelled = false;
    void (async () => {
      const health = await adaptersRef.current.probeCollector(collectorUrl);
      if (!cancelled) setCollectorOnline(health !== null);
    })();
    return () => {
      cancelled = true;
    };
  }, [collectorUrl]);

  /** 修改收集器地址：立即保存（与原实现一致，逐次输入即落盘）并重新探测在线状态。 */
  const updateCollectorUrl = useCallback((value: string) => {
    setCollectorUrlState(value);
    adaptersRef.current.saveCollectorUrl(value);
  }, []);

  /** 勾选/取消修改类测试；取消时同时撤销"独立测试文档"确认，避免确认状态被记住。 */
  const setRunModification = useCallback((checked: boolean) => {
    setRunModificationState(checked);
    if (!checked) setConfirmedIsolatedState(false);
  }, []);

  const setConfirmedIsolated = useCallback((checked: boolean) => {
    setConfirmedIsolatedState(checked);
  }, []);

  const run = useCallback(async () => {
    if (!host || !session) {
      setError(t("diag.notReady"));
      return;
    }
    setRunning(true);
    setError(null);
    setProgress("");
    // 修改测试必须双重条件：显式选择运行 + 勾选"独立测试文档"，缺一即跳过。
    const modificationAuthorized = host.isWord && runModification && confirmedIsolated;
    const testDocument = {
      fileName: host.fullName ?? t("diag.unsavedDocument"),
      readOnly: host.readOnly,
      confirmedIsolated: modificationAuthorized,
    };
    const hostDiagnostics: HostDiagnostics = {
      host: host.host,
      platform: host.platform,
      officeVersion: host.officeVersion,
      wordBuild: host.wordBuild ?? undefined,
      requirementSets: {},
      locale: host.locale,
      isReadOnly: host.readOnly,
      fullName: host.fullName,
    };
    try {
      const target = adaptersRef.current;
      const services = target.loadServiceConfig();
      const result = await target.runProbes({
        host: hostDiagnostics,
        officeIssue: describeOfficeConnectionIssue(host),
        session,
        testDocument,
        // 首屏耗时由 main.tsx 在首次渲染后写入 window，避免把性能数据放进 React 状态。
        firstPaintMs: target.readFirstPaintMs(),
        bridge: services.bridge,
        pdfAnalyzer: services.pdfAnalyzer,
        runModification: modificationAuthorized,
        onProgress: setProgress,
      });

      const built = buildReport({
        probeVersion: result.probeVersion,
        environment: buildEnvironment({
          host: hostDiagnostics,
          userAgent: host.userAgent,
          locale: host.locale,
          testDocument,
        }),
        requirementSets: result.requirementSets,
        capabilities: result.capabilities,
        probes: result.probes,
        performance: result.performance,
        fileExports: result.fileExports,
        comBridge: result.comBridge,
        pdfAnalyzer: result.pdfAnalyzer,
        skills: result.skills,
        modificationTests: result.modificationTests,
      });
      setReport(built);

      /*
       * 把实测结论写回全局能力矩阵。
       *
       * 启动时只做了要求集声明探测（零副作用）；真正的实测探针
       * （Range.pages / Document.undo / Window.view 等）在这里跑。
       * 不写回 store 的话，诊断页跑完"全绿"，而工具层仍然按"未探测=不可用"
       * 收缩工具列表——用户会觉得"诊断说能用，怎么还是不给用"。
       */
      const probedAt = new Date().toISOString();
      dispatch({
        type: "capabilities/set",
        matrix: {
          host: hostDiagnostics,
          capabilities: Object.fromEntries(result.capabilities.map((record) => [record.id, record])),
          probedAt,
          probeVersion: result.probeVersion,
        },
      });

      if (result.warnings.length > 0) {
        dispatch({ type: "banner/set", banner: { kind: "warning", message: result.warnings.join("；") } });
      }
      // 运行结束自动投递：先试收集器，失败降级为本地下载，结果如实回报给用户。
      const delivered = await target.deliverReport(built, collectorUrl);
      setDelivery(delivered);
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setRunning(false);
      setProgress("");
    }
  }, [collectorUrl, confirmedIsolated, dispatch, host, runModification, session]);

  const exportReport = useCallback(() => {
    if (!report) return;
    adaptersRef.current.exportReport(report);
  }, [report]);

  const capabilityRows = useMemo(() => {
    if (!report) return [];
    return [...report.capabilities].sort((a, b) => a.id.localeCompare(b.id));
  }, [report]);

  const modificationRows = report?.modificationTests ?? [];
  const testDocumentName = host?.fullName ?? t("diag.unsavedDocument");
  const testDocumentReadOnly = host?.readOnly === true;

  return {
    running,
    progress,
    report,
    error,
    confirmedIsolated,
    runModification,
    collectorUrl,
    collectorOnline,
    delivery,
    wordReady,
    capabilityRows,
    modificationRows,
    testDocumentName,
    testDocumentReadOnly,
    run,
    exportReport,
    updateCollectorUrl,
    setRunModification,
    setConfirmedIsolated,
  };
}
