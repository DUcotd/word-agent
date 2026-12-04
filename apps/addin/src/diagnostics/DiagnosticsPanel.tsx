import React, { useCallback, useEffect, useMemo, useState } from "react";
import {
  Badge,
  Button,
  Checkbox,
  Divider,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Spinner,
  Table,
  TableBody,
  TableCell,
  TableHeader,
  TableHeaderCell,
  TableRow,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import type { CapabilityRecord } from "@word-agent/protocol";
import { t } from "../i18n/index.js";
import { describeOfficeConnectionIssue } from "../office/host.js";
import { useAppStore } from "../state/store.js";
import { runDiagnostics } from "./probes.js";
import {
  buildEnvironment,
  buildReport,
  deliverPhase0Report,
  exportPhase0Report,
  loadCollectorUrl,
  saveCollectorUrl,
  type Phase0Report,
  type ModificationTestResult,
} from "./report.js";
import { getCollectorHealth } from "./collector.js";
import { loadBridgeToken, loadBridgeUrl, loadPdfToken, loadPdfUrl } from "../state/settings.js";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "10px", paddingBottom: "20px" },
  header: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap" },
  section: { display: "flex", flexDirection: "column", gap: "4px" },
  sectionTitle: { fontSize: "12px", fontWeight: 600, marginTop: "6px" },
  warn: { fontSize: "11px", color: tokens.colorPaletteRedForeground1 },
  hint: { fontSize: "11px", opacity: 0.75 },
  table: {
    fontSize: "11px",
    tableLayout: "fixed",
    width: "100%",
    overflowWrap: "anywhere",
    "& th:first-child": { width: "41%" },
    "& th:nth-child(2)": { width: "23%" },
  },
  statusBadge: { maxWidth: "100%", whiteSpace: "normal", height: "auto" },
  verdict: { display: "flex", gap: "8px", alignItems: "center", flexWrap: "wrap" },
});

const STATUS_COLOR: Record<CapabilityRecord["status"], "success" | "danger" | "warning" | "informative"> = {
  available: "success",
  unavailable: "danger",
  unverified: "warning",
  "version-dependent": "informative",
};

const STATUS_KEY: Record<CapabilityRecord["status"], "diag.status.available" | "diag.status.unavailable" | "diag.status.unverified" | "diag.status.versionDependent"> = {
  available: "diag.status.available",
  unavailable: "diag.status.unavailable",
  unverified: "diag.status.unverified",
  "version-dependent": "diag.status.versionDependent",
};

/**
 * Phase 0 诊断页。
 *
 * 两条硬性规则体现在 UI 上：
 * 1. 修改类测试的勾选框**必须**由用户手动点（不记忆、不默认勾选）；
 * 2. 报告导出按钮在探测完成前禁用——不允许导出半成品报告让人误读为结论。
 */
export function DiagnosticsPanel(): React.ReactElement {
  const styles = useStyles();
  const { state, dispatch } = useAppStore();
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState<string>("");
  const [report, setReport] = useState<Phase0Report | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [confirmedIsolated, setConfirmedIsolated] = useState(false);
  const [runModification, setRunModification] = useState(false);
  const [collectorUrl, setCollectorUrl] = useState(loadCollectorUrl());
  const [collectorOnline, setCollectorOnline] = useState<boolean | null>(null);
  const [delivery, setDelivery] = useState<{ channel: string; delivered: boolean; detail: string } | null>(null);
  const wordReady = state.host?.isWord === true;

  // 进入诊断页时探测一次收集器：让用户在点"开始探测"之前就知道报告会送去哪。
  useEffect(() => {
    let cancelled = false;
    void (async () => {
      const health = await getCollectorHealth(collectorUrl);
      if (!cancelled) setCollectorOnline(health !== null);
    })();
    return () => {
      cancelled = true;
    };
  }, [collectorUrl]);

  const capabilityRows = useMemo(() => {
    if (!report) return [];
    return [...report.capabilities].sort((a, b) => a.id.localeCompare(b.id));
  }, [report]);

  const run = useCallback(async () => {
    if (!state.host || !state.session) {
      setError(t("diag.notReady"));
      return;
    }
    setRunning(true);
    setError(null);
    setProgress("");
    // 修改测试必须双重条件：显式选择运行 + 勾选"独立测试文档"，缺一即跳过。
    const modificationAuthorized = state.host.isWord && runModification && confirmedIsolated;
    const testDocument = {
      fileName: state.host.fullName ?? t("diag.unsavedDocument"),
      readOnly: state.host.readOnly,
      confirmedIsolated: modificationAuthorized,
    };
    const hostDiagnostics = {
      host: state.host.host,
      platform: state.host.platform,
      officeVersion: state.host.officeVersion,
      wordBuild: state.host.wordBuild ?? undefined,
      requirementSets: {},
      locale: state.host.locale,
      isReadOnly: state.host.readOnly,
      fullName: state.host.fullName,
    };
    try {
      const result = await runDiagnostics({
        host: hostDiagnostics,
        officeIssue: describeOfficeConnectionIssue(state.host),
        session: state.session,
        testDocument,
        // 首屏耗时由 main.tsx 在首次渲染后写入 window，避免把性能数据放进 React 状态。
        firstPaintMs:
          (window as unknown as { __waFirstPaintMs?: number }).__waFirstPaintMs ??
          (typeof performance !== "undefined" ? Math.round(performance.now()) : 0),
        bridge: { baseUrl: loadBridgeUrl(), token: loadBridgeToken() },
        pdfAnalyzer: { baseUrl: loadPdfUrl(), token: loadPdfToken() },
        runModification: modificationAuthorized,
        onProgress: setProgress,
      });

      const built = buildReport({
        probeVersion: result.probeVersion,
        environment: buildEnvironment({
          host: hostDiagnostics,
          userAgent: state.host.userAgent,
          locale: state.host.locale,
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
      const delivered = await deliverPhase0Report(built, { collectorUrl });
      setDelivery(delivered);
    } catch (caught) {
      setError((caught as Error).message);
    } finally {
      setRunning(false);
      setProgress("");
    }
  }, [collectorUrl, confirmedIsolated, dispatch, runModification, state.host, state.session]);

  const exportReport = useCallback(() => {
    if (!report) return;
    exportPhase0Report(report);
  }, [report]);

  const modificationRows: ModificationTestResult[] = report?.modificationTests ?? [];

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <Text weight="semibold">{t("diag.title")}</Text>
        <Button appearance="primary" size="small" onClick={run} disabled={running}>
          {running ? t("diag.running") : t("diag.run")}
        </Button>
        <Button size="small" onClick={exportReport} disabled={!report}>
          {t("diag.exportJson")}
        </Button>
        <Button size="small" onClick={exportReport} disabled={!report}>
          {t("diag.exportMd")}
        </Button>
      </div>

      <Field label={t("diag.collectorLabel")} hint={t("diag.collectorHint")}>
        <Input
          value={collectorUrl}
          onChange={(_, data) => {
            setCollectorUrl(data.value);
            saveCollectorUrl(data.value);
          }}
        />
      </Field>
      <div className={styles.hint}>
        {t("diag.collectorStatus")}
        {collectorOnline === null ? t("diag.collectorChecking") : collectorOnline ? t("diag.collectorOnline") : t("diag.collectorOffline")}
      </div>

      {running && progress.length > 0 && <Spinner size="tiny" label={progress} />}
      {delivery && (
        <MessageBar intent={delivery.delivered ? "success" : "warning"}>
          <MessageBarBody>
            {t("diag.delivery", { channel: delivery.channel, detail: delivery.detail })}
          </MessageBarBody>
        </MessageBar>
      )}
      {error && (
        <MessageBar intent="error">
          <MessageBarBody>
            {t("diag.error")}：{error}
          </MessageBarBody>
        </MessageBar>
      )}

      <div className={styles.section}>
        <Checkbox
          checked={runModification}
          disabled={!wordReady}
          onChange={(_, data) => {
            setRunModification(data.checked === true);
            // 关闭修改测试时同时撤销确认，避免"确认状态"被记住。
            if (data.checked !== true) setConfirmedIsolated(false);
          }}
          label={t("diag.modification")}
        />
        {runModification && (
          <>
            <MessageBar intent="warning">
              <MessageBarBody>{t("diag.isolatedWarning")}</MessageBarBody>
            </MessageBar>
            <Checkbox
              checked={confirmedIsolated}
              onChange={(_, data) => setConfirmedIsolated(data.checked === true)}
              label={t("diag.isolatedConfirm")}
            />
          </>
        )}
        <span className={styles.hint}>
          {t("diag.testDocument")}：{state.host?.fullName ?? t("diag.unsavedDocument")}
          {state.host?.readOnly ? ` · ${t("app.readonly")}` : ""}
        </span>
      </div>

      <Divider />

      {report && (
        <>
          <div className={styles.verdict}>
            <Text weight="semibold">{t("diag.verdict")}</Text>
            <Badge
              appearance="tint"
              color={report.verdict.goNoGo === "go" ? "success" : report.verdict.goNoGo === "no-go" ? "danger" : "warning"}
            >
              {report.verdict.goNoGo === "go"
                ? t("diag.verdict.go")
                : report.verdict.goNoGo === "no-go"
                  ? t("diag.verdict.noGo")
                  : t("diag.verdict.conditional")}
            </Badge>
            <span className={styles.hint}>{t("diag.generatedAt", { time: new Date(report.generatedAt).toLocaleString() })}</span>
          </div>
          {/*
            结论下面必须有"这意味着什么"。只显示一个黄色徽章，
            用户不知道是该继续用还是先做点什么。
            Markdown 报告里已经有这句解释，界面上不能漏。
          */}
          <div className={styles.hint}>
            {report.verdict.goNoGo === "go"
              ? t("diag.meaning.go")
              : report.verdict.goNoGo === "no-go"
                ? t("diag.meaning.noGo")
                : t("diag.meaning.conditional")}
          </div>
          {report.verdict.blockers.map((blocker) => (
            <div key={blocker} className={styles.warn}>
              ⛔ {blocker}
            </div>
          ))}
          {report.verdict.degradations.map((item) => (
            <div key={item} className={styles.hint}>
              ↩ {item}
            </div>
          ))}
          {report.verdict.pendingVerification.map((item) => (
            <div key={item} className={styles.hint}>
              ⏳ {item}
            </div>
          ))}

          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("diag.capability")}</span>
            <Table size="extra-small" className={styles.table}>
              <TableHeader>
                <TableRow>
                  <TableHeaderCell>{t("diag.colCapability")}</TableHeaderCell>
                  <TableHeaderCell>{t("diag.colStatus")}</TableHeaderCell>
                  <TableHeaderCell>{t("diag.colEvidence")}</TableHeaderCell>
                </TableRow>
              </TableHeader>
              <TableBody>
                {capabilityRows.map((record) => (
                  <TableRow key={record.id}>
                    <TableCell>{record.id}</TableCell>
                    <TableCell>
                      <Badge className={styles.statusBadge} size="tiny" appearance="tint" color={STATUS_COLOR[record.status]}>
                        {t(STATUS_KEY[record.status])}
                      </Badge>
                    </TableCell>
                    <TableCell>{record.detail ?? record.error ?? ""}</TableCell>
                  </TableRow>
                ))}
              </TableBody>
            </Table>
          </div>

          {/*
            要求集支持矩阵：报告第 3 节有，界面上一直没有。
            它回答的是"这台机器的 Word 到底支持哪些 API"——
            能力表只显示我们探测过的那些，而要求集是更底层的事实来源。
            排查"为什么某个功能不可用"时，这一节比能力表更直接。
          */}
          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("diag.requirementSetMatrix")}</span>
            {Object.keys(report.requirementSets).length === 0 ? (
              <span className={styles.hint}>{t("diag.requirementSetsEmpty")}</span>
            ) : (
              <Table size="extra-small" className={styles.table}>
                <TableHeader>
                  <TableRow>
                    <TableHeaderCell>{t("diag.colRequirementSet")}</TableHeaderCell>
                    <TableHeaderCell>{t("diag.colSupported")}</TableHeaderCell>
                    <TableHeaderCell>{t("diag.colVersion")}</TableHeaderCell>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {Object.entries(report.requirementSets).map(([name, info]) => (
                    <TableRow key={name}>
                      <TableCell>{name}</TableCell>
                      <TableCell>{info.supported ? t("common.yes") : t("common.no")}</TableCell>
                      <TableCell>{info.version ?? "-"}</TableCell>
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            )}
          </div>

          {/*
            探针明细：之前探针只影响结论，界面上看不到"具体哪个探针失败了、失败原因是什么"。
            结论说 Conditional，用户却在页面上找不到是哪一项——那等于没告诉他。
          */}
          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("diag.probes")}</span>
            {report.probes.length === 0 ? (
              <span className={styles.hint}>{t("diag.probesEmpty")}</span>
            ) : (
              <Table size="extra-small" className={styles.table}>
                <TableHeader>
                  <TableRow>
                    <TableHeaderCell>{t("diag.colProbe")}</TableHeaderCell>
                    <TableHeaderCell>{t("diag.colStatus")}</TableHeaderCell>
                    <TableHeaderCell>{t("diag.colEvidence")}</TableHeaderCell>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {report.probes.map((probe) => (
                    <TableRow key={probe.id}>
                      <TableCell>{probe.name}</TableCell>
                      <TableCell>
                        <Badge className={styles.statusBadge} size="tiny" appearance="tint" color={STATUS_COLOR[probe.status]}>
                          {t(STATUS_KEY[probe.status])}
                        </Badge>
                      </TableCell>
                      <TableCell>{probe.errorCode ? `${probe.detail}（${probe.errorCode}）` : probe.detail}</TableCell>
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            )}
          </div>

          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("diag.performance")}</span>
            {report.performance.map((sample) => (
              <div key={sample.id} className={styles.hint}>
                {t("diag.perfSample", { label: sample.label, ms: sample.durationMs, n: sample.sampleCount })}
              </div>
            ))}
          </div>

          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("diag.fileExport")}</span>
            {report.fileExports.length === 0 && <span className={styles.hint}>{t("diag.wordChecksSkipped")}</span>}
            {report.fileExports.map((item) => (
              <div key={item.kind} className={item.ok ? styles.hint : styles.warn}>
                {item.ok
                  ? t("diag.exportOk", { kind: item.kind, bytes: item.byteSize ?? 0, slices: item.sliceCount ?? 0 })
                  : t("diag.exportFailed", { kind: item.kind, code: item.errorCode ?? "", message: item.errorMessage ?? "" })}
                {item.pageCount !== undefined ? t("diag.exportPages", { n: item.pageCount }) : ""}
              </div>
            ))}
          </div>

          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("diag.modification")}</span>
            {modificationRows.length === 0 ? (
              <span className={styles.hint}>{t(wordReady ? "diag.isolatedBlocked" : "diag.wordChecksSkipped")}</span>
            ) : (
              modificationRows.map((row) => (
                <div key={row.id} className={row.passed === false ? styles.warn : styles.hint}>
                  {row.executed
                    ? t(row.passed ? "diag.testPassed" : "diag.testFailed", { id: row.id, detail: row.detail })
                    : t("diag.testSkipped", { id: row.id, reason: row.skippedReason ?? "" })}
                </div>
              ))
            )}
          </div>

          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("diag.comBridge")}</span>
            {report.comBridge ? (
              <div className={report.comBridge.reachable ? styles.hint : styles.warn}>
                {report.comBridge.reachable
                  ? t("diag.bridgeReachable", { version: report.comBridge.wordVersion ?? "?", count: report.comBridge.documentCount })
                  : t("diag.bridgeUnreachable", { error: report.comBridge.error ?? "" })}
              </div>
            ) : (
              <div className={styles.hint}>{t("settings.offline")}</div>
            )}
          </div>

          {/*
            PDF Analyzer 单独一节：它和 COM Bridge 是两件独立的事，
            混在一起会让"COM 可用但 PDF 不可用"这种状态看不出来。
          */}
          <div className={styles.section}>
            <span className={styles.sectionTitle}>{t("settings.pdfSection")}</span>
            {report.pdfAnalyzer ? (
              <div className={report.pdfAnalyzer.reachable ? styles.hint : styles.warn}>
                {report.pdfAnalyzer.reachable
                  ? t("diag.pdfReachable", {
                      version: report.pdfAnalyzer.version ?? "?",
                      pymupdf: report.pdfAnalyzer.pymupdfVersion ?? "?",
                      ms: report.pdfAnalyzer.latencyMs ?? "?",
                    })
                  : t("diag.pdfUnreachable", { error: report.pdfAnalyzer.error ?? "" })}
              </div>
            ) : (
              <div className={styles.hint}>{t("diag.pdfNotConfigured")}</div>
            )}
          </div>
        </>
      )}
    </div>
  );
}
