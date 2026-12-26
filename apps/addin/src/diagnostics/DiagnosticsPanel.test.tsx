// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import React from "react";
import { act, cleanup, render, screen, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import type { CapabilityRecord, OfficeDocumentSession } from "@word-agent/protocol";
import type { OfficeHostInfo } from "../office/host.js";
import {
  AppStoreProvider,
  INITIAL_STATE,
  selectBanner,
  selectCapabilityMatrix,
  useAppSelector,
  type AppState,
} from "../state/store.js";
import { setLocale } from "../i18n/index.js";
import { DiagnosticsPanel } from "./DiagnosticsPanel.js";
import type { DiagnosticsAdapterOverrides } from "../controllers/diagnosticsController.js";
import type { DiagnosticsRunOptions, DiagnosticsRunResult } from "./probes.js";
import type { Phase0Report, ProbeResult } from "./report.js";

/*
 * 诊断面板 DOM 行为测试。
 *
 * 面板与真实 diagnosticsController 一起渲染：报告组装/结论推导/能力矩阵写回/
 * 投递结果渲染都走真实代码，只有探针执行、收集器、导出下载与本地服务配置用假适配器。
 */

// Fluent MessageBar 挂载时会用 ResizeObserver；jsdom 没有，补一个最小桩。
if (typeof globalThis.ResizeObserver === "undefined") {
  class ResizeObserverStub {
    observe(): void {}
    unobserve(): void {}
    disconnect(): void {}
  }
  (globalThis as unknown as { ResizeObserver: typeof ResizeObserverStub }).ResizeObserver = ResizeObserverStub;
}

afterEach(() => {
  cleanup();
  setLocale("zh-CN");
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  window.localStorage.clear();
  window.sessionStorage.clear();
});

const WORD_HOST: OfficeHostInfo = {
  host: "Word",
  platform: "PC",
  officeVersion: "16.0.20326.20318",
  wordBuild: "20326.20318",
  fullName: "C:\\docs\\sample.docx",
  readOnly: false,
  diagnosticsAvailable: true,
  locale: "zh-CN",
  userAgent: "word-agent-test",
  isWord: true,
};

const SESSION: OfficeDocumentSession = {
  sessionId: "sess_1",
  officeDocumentId: "doc_1",
  documentHash: "hash_1",
  baseVersion: "doc-fp-v1:aaa",
  expectedCurrentVersion: "doc-fp-v1:bbb",
  observedVersion: "doc-fp-v1:bbb",
  fullName: "C:\\docs\\sample.docx",
  readOnly: false,
  lastValidatedAt: "2026-01-01T00:00:00.000Z",
};

const REQUIRED_IDS: CapabilityRecord["id"][] = [
  "Word.Range.pages",
  "Word.Page",
  "Word.Document.windows",
  "Word.Window.view",
  "Word.Document.undo",
  "Office.getFile.Pdf",
  "Office.getFile.Compressed",
];

function cap(id: CapabilityRecord["id"], status: CapabilityRecord["status"] = "available", detail?: string): CapabilityRecord {
  return {
    id,
    status,
    source: status === "available" ? "runtime-probe" : "requirement-set",
    detail: detail ?? `${id} 实测依据`,
    observedAt: "2026-01-01T00:00:00.000Z",
  };
}

function defaultCapabilities(): CapabilityRecord[] {
  return [
    cap("Word.Range.pages", "available", "Range.pages 分页可读"),
    cap("Word.Page", "available", "Word.Page 可调用"),
    cap("Word.Document.windows", "available", "Document.windows 可枚举"),
    cap("Word.Window.view", "available", "Window.view 可读写"),
    cap("Word.Document.undo", "available", "Document.undo 可调用"),
    cap("Office.getFile.Pdf", "available", "PDF 导出可用"),
    cap("Office.getFile.Compressed", "available", "DOCX 快照导出可用"),
    cap("ComBridge.health", "available", "Word Bridge 可达（STA 队列 + 鉴权正常）"),
    cap("PdfAnalyzer.health", "available", "PDF Analyzer 可达，PyMuPDF 1.24.0"),
  ];
}

function defaultProbes(): ProbeResult[] {
  return [
    { id: "Word.Range.pages", name: "Word.Range.pages", method: "runtime-call", status: "available", detail: "分页可读", durationMs: 12 },
    {
      id: "service.ComBridge",
      name: "COM Bridge 服务",
      method: "service-health",
      status: "unavailable",
      detail: "不可达（服务未启动或端口未开放）",
      errorCode: "ComBridgeUnavailable",
      durationMs: 0,
    },
  ];
}

function allAvailableProbes(): ProbeResult[] {
  return [
    { id: "Word.Range.pages", name: "Word.Range.pages", method: "runtime-call", status: "available", detail: "分页可读", durationMs: 12 },
    { id: "service.ComBridge", name: "COM Bridge 服务", method: "service-health", status: "available", detail: "可达（Word 16.0）", durationMs: 0 },
  ];
}

function makeRunResult(overrides: Partial<DiagnosticsRunResult> = {}): DiagnosticsRunResult {
  return {
    probeVersion: "phase0-test-1",
    requirementSets: {
      "WordApi.1.9": { supported: true, version: "1.9" },
      "WordApiDesktop.1.4": { supported: true, version: "1.4" },
      "WordApiHiddenDocument.1.5": { supported: false, version: null },
    },
    capabilities: defaultCapabilities(),
    probes: defaultProbes(),
    performance: [
      { id: "first-paint", label: "首屏", durationMs: 42, sampleCount: 1 },
      { id: "read-100-paragraphs", label: "读取 100 段", durationMs: 18, sampleCount: 12 },
    ],
    fileExports: [
      { kind: "pdf", ok: true, sliceCount: 1, byteSize: 2048, pageCount: 3, durationMs: 100 },
      { kind: "compressed", ok: true, sliceCount: 2, byteSize: 4096, durationMs: 80 },
    ],
    comBridge: {
      reachable: true,
      healthOk: true,
      wordVersion: "16.0",
      wordBuild: "20326",
      staThread: true,
      documentCount: 1,
      documentFingerprints: [{ documentId: "doc_1", fingerprint: "doc-fp-v1:bbb" }],
      bindingTrials: [],
      latencyMs: { startup: null, firstCall: 5, steadyCall: 2 },
    },
    pdfAnalyzer: { reachable: true, version: "0.2.0", pymupdfVersion: "1.24.0", latencyMs: 9 },
    skills: { loaded: ["word@1.0.0"], errors: [] },
    modificationTests: [
      { id: "format.apply", executed: true, documentFileName: "sample.docx", passed: true, detail: "读回一致", reversible: true },
    ],
    warnings: ["PDF 导出失败：Timeout"],
    ...overrides,
  };
}

function makeState(overrides: Partial<AppState> = {}): AppState {
  return { ...INITIAL_STATE, host: WORD_HOST, session: SESSION, ...overrides };
}

function makeAdapters(overrides: DiagnosticsAdapterOverrides = {}) {
  return {
    loadServiceConfig: vi.fn(() => ({
      bridge: { baseUrl: "http://127.0.0.1:5181", token: "bridge-token" },
      pdfAnalyzer: { baseUrl: "http://127.0.0.1:5180", token: "pdf-token" },
    })),
    runProbes: vi.fn(async (_options: DiagnosticsRunOptions) => makeRunResult()),
    readFirstPaintMs: vi.fn(() => 42),
    probeCollector: vi.fn(async (_url: string) => ({ ok: true, outDir: "/tmp/out" })),
    loadCollectorUrl: vi.fn(() => "http://127.0.0.1:5199"),
    saveCollectorUrl: vi.fn((_url: string) => undefined),
    deliverReport: vi.fn(async (_report: Phase0Report, _collectorUrl: string) => ({
      channel: "collector",
      delivered: true,
      detail: "已发送到收集器（12ms）",
    })),
    exportReport: vi.fn((_report: Phase0Report) => undefined),
    ...overrides,
  };
}

function StoreProbe(): React.ReactElement {
  const matrix = useAppSelector(selectCapabilityMatrix);
  const banner = useAppSelector(selectBanner);
  return <output data-testid="store-matrix">{JSON.stringify({ matrix, banner })}</output>;
}

function storeValue(): { matrix: AppState["capabilityMatrix"]; banner: AppState["banner"] } {
  return JSON.parse(screen.getByTestId("store-matrix").textContent ?? "null") as {
    matrix: AppState["capabilityMatrix"];
    banner: AppState["banner"];
  };
}

function renderPanel(adapters: DiagnosticsAdapterOverrides, state: AppState = makeState()) {
  return render(
    <AppStoreProvider initialState={state}>
      <DiagnosticsPanel adapters={adapters} />
      <StoreProbe />
    </AppStoreProvider>,
  );
}

function exportButtons(): { json: HTMLButtonElement; markdown: HTMLButtonElement } {
  return {
    json: screen.getByRole("button", { name: "导出 JSON 报告" }) as HTMLButtonElement,
    markdown: screen.getByRole("button", { name: "导出 Markdown 报告" }) as HTMLButtonElement,
  };
}

async function waitForRunToFinish(): Promise<void> {
  await waitFor(() => {
    const button = screen.getByRole("button", { name: "开始探测" }) as HTMLButtonElement;
    expect(button.disabled).toBe(false);
  });
}

function section(title: string): HTMLElement {
  const heading = screen.getByText(title);
  return heading.parentElement as HTMLElement;
}

describe("DiagnosticsPanel 挂载与运行", () => {
  it("挂载时探测收集器；探测完成前导出按钮禁用、运行按钮可用", async () => {
    const probeCollector = vi.fn(async (_url: string) => ({ ok: true, outDir: "/tmp/out" }));
    const runProbes = vi.fn(async (_options: DiagnosticsRunOptions) => makeRunResult());
    renderPanel(makeAdapters({ probeCollector, runProbes }));

    expect(screen.getByText("Phase 0 诊断")).toBeTruthy();
    expect((screen.getByRole("button", { name: "开始探测" }) as HTMLButtonElement).disabled).toBe(false);
    // 探测完成前不允许导出半成品报告。
    expect(exportButtons().json.disabled).toBe(true);
    expect(exportButtons().markdown.disabled).toBe(true);

    const collectorInput = screen.getByLabelText("报告收集器地址") as HTMLInputElement;
    expect(collectorInput.value).toBe("http://127.0.0.1:5199");
    await waitFor(() => expect(probeCollector).toHaveBeenCalledWith("http://127.0.0.1:5199"));
    await waitFor(() => expect(screen.getByText(/收集器：/).textContent).toContain("已连接"));
    expect(screen.getByText(/测试文档/).textContent).toContain("C:\\docs\\sample.docx");
    expect(screen.getByText(/测试文档/).textContent).not.toContain("只读");
    // 只进页面不会自动跑探针。
    expect(runProbes).not.toHaveBeenCalled();
  });

  it("运行探测：展示进度/结论/能力矩阵/要求集/探针行/性能/导出/修改测试/服务，并写回能力矩阵与投递结果；导出触发控制器", async () => {
    let resolveRun: ((value: DiagnosticsRunResult) => void) | undefined;
    const runProbes = vi.fn((options: DiagnosticsRunOptions) => {
      options.onProgress?.("要求集与运行时探针");
      return new Promise<DiagnosticsRunResult>((resolve) => {
        resolveRun = resolve;
      });
    });
    const deliverReport = vi.fn(async (_report: Phase0Report, _collectorUrl: string) => ({
      channel: "collector",
      delivered: true,
      detail: "已发送到收集器（12ms）",
    }));
    const exportReport = vi.fn((_report: Phase0Report) => undefined);
    const adapters = makeAdapters({ runProbes, deliverReport, exportReport });
    renderPanel(adapters);
    const user = userEvent.setup();
    await waitFor(() => expect(adapters.probeCollector).toHaveBeenCalled());
    const result = makeRunResult();

    await user.click(screen.getByRole("button", { name: "开始探测" }));
    await waitFor(() => expect(runProbes).toHaveBeenCalledTimes(1));

    // 运行中：按钮切换为「探测中…」并禁用，进度显示为 Spinner 文案。
    const runningButton = screen.getByRole("button", { name: "探测中…" }) as HTMLButtonElement;
    expect(runningButton.disabled).toBe(true);
    expect(await screen.findByText("要求集与运行时探针")).toBeTruthy();
    expect(exportButtons().json.disabled).toBe(true);

    // 传入探针的上下文：宿主诊断、测试文档、两份服务配置、首屏耗时、修改测试未授权。
    expect(runProbes.mock.calls[0]?.[0]).toMatchObject({
      host: {
        host: "Word",
        platform: "PC",
        officeVersion: "16.0.20326.20318",
        wordBuild: "20326.20318",
        requirementSets: {},
        locale: "zh-CN",
        isReadOnly: false,
        fullName: "C:\\docs\\sample.docx",
      },
      officeIssue: null,
      session: SESSION,
      testDocument: { fileName: "C:\\docs\\sample.docx", readOnly: false, confirmedIsolated: false },
      firstPaintMs: 42,
      bridge: { baseUrl: "http://127.0.0.1:5181", token: "bridge-token" },
      pdfAnalyzer: { baseUrl: "http://127.0.0.1:5180", token: "pdf-token" },
      runModification: false,
    });
    expect(adapters.loadServiceConfig).toHaveBeenCalledTimes(1);

    await act(async () => {
      resolveRun?.(result);
    });
    await waitForRunToFinish();
    expect(screen.queryByText("要求集与运行时探针")).toBeNull();

    // 结论：一个服务探针不可用 → Conditional + 解释 + 待验证条目。
    expect(await screen.findByText("Conditional")).toBeTruthy();
    expect(screen.getByText("没有发现阻塞问题，但仍有未验证的项。可以试用，但建议先在一份副本上操作，确认无误后再用于正式文档。")).toBeTruthy();
    expect(screen.getByText(/COM Bridge 服务：不支持（ComBridgeUnavailable）/)).toBeTruthy();
    expect(screen.getByText(/生成于/)).toBeTruthy();

    // 能力矩阵按 id 排序展示，证据列可见。
    const capabilityRows = within(section("能力矩阵")).getAllByRole("row").slice(1);
    expect(capabilityRows.map((row) => within(row).getAllByRole("cell")[0]?.textContent)).toEqual(
      result.capabilities.map((record) => record.id).sort((a, b) => a.localeCompare(b)),
    );
    expect(within(section("能力矩阵")).getByText("Range.pages 分页可读")).toBeTruthy();
    expect(within(section("能力矩阵")).getAllByText("可用").length).toBe(result.capabilities.length);

    // 要求集支持矩阵。
    const requirementSection = section("要求集支持矩阵");
    expect(requirementSection.textContent).toContain("WordApi.1.9");
    expect(requirementSection.textContent).toContain("1.9");
    expect(requirementSection.textContent).toContain("WordApiHiddenDocument.1.5");
    expect(requirementSection.textContent).toContain("否");

    // 探针明细：名称、状态徽章、证据（带错误码）。
    const probeRows = within(section("运行时探针")).getAllByRole("row").slice(1);
    expect(probeRows.map((row) => within(row).getAllByRole("cell").map((cell) => cell.textContent))).toEqual([
      ["Word.Range.pages", "可用", "分页可读"],
      ["COM Bridge 服务", "不可用", "不可达（服务未启动或端口未开放）（ComBridgeUnavailable）"],
    ]);

    // 性能基线 / 文件导出 / 修改类测试 / COM Bridge / PDF Analyzer。
    expect(screen.getByText("首屏：42ms（样本 1）")).toBeTruthy();
    expect(screen.getByText("读取 100 段：18ms（样本 12）")).toBeTruthy();
    expect(screen.getByText(/pdf：成功 2048 字节 \/ 1 切片 · 3 页/)).toBeTruthy();
    expect(screen.getByText(/compressed：成功 4096 字节 \/ 2 切片/)).toBeTruthy();
    expect(screen.getByText("format.apply：通过 · 读回一致")).toBeTruthy();
    expect(screen.getByText("可达 · Word 16.0 · 文档 1")).toBeTruthy();
    expect(screen.getByText("可达 · 版本 0.2.0 · PyMuPDF 1.24.0 · 9ms")).toBeTruthy();

    // 自动投递结果与控制器调用参数。
    expect(screen.getByText("报告投递（collector）：已发送到收集器（12ms）")).toBeTruthy();
    expect(deliverReport).toHaveBeenCalledTimes(1);
    expect(deliverReport.mock.calls[0]?.[1]).toBe("http://127.0.0.1:5199");
    const built = deliverReport.mock.calls[0]?.[0] as Phase0Report;
    expect(built.verdict.goNoGo).toBe("conditional");
    expect(built.probeVersion).toBe("phase0-test-1");
    expect(built.environment.testDocument).toEqual({ fileName: "C:\\docs\\sample.docx", readOnly: false, confirmedIsolated: false });
    expect(built.environment.userAgent).toBe("word-agent-test");

    // 实测结论写回能力矩阵 + 探针 warnings 进 banner。
    const { matrix, banner } = storeValue();
    expect(matrix?.probeVersion).toBe("phase0-test-1");
    expect(matrix?.probedAt).toBeTruthy();
    expect(matrix?.host.fullName).toBe("C:\\docs\\sample.docx");
    expect(matrix?.capabilities["Word.Range.pages"]?.status).toBe("available");
    expect(matrix?.capabilities["ComBridge.health"]?.status).toBe("available");
    expect(banner).toEqual({ kind: "warning", message: "PDF 导出失败：Timeout" });

    // 完成后可导出：两个按钮都调用控制器导出同一份报告对象。
    expect(exportButtons().json.disabled).toBe(false);
    expect(exportButtons().markdown.disabled).toBe(false);
    expect(exportReport).not.toHaveBeenCalled();
    await user.click(exportButtons().json);
    expect(exportReport).toHaveBeenCalledTimes(1);
    expect(exportReport.mock.calls[0]?.[0]).toBe(built);
    await user.click(exportButtons().markdown);
    expect(exportReport).toHaveBeenCalledTimes(2);
    expect(exportReport.mock.calls[1]?.[0]).toBe(built);
  });

  it("结论随报告变化：阻塞能力 → No-Go（阻塞项+降级方案）；全部可用 → Go", async () => {
    const blocked = makeRunResult({
      capabilities: [
        cap("Word.Range.pages", "unavailable", "分页 API 不可用"),
        ...defaultCapabilities().filter((record) => record.id !== "Word.Range.pages"),
      ],
      probes: allAvailableProbes(),
      warnings: [],
    });
    const go = makeRunResult({ probes: allAvailableProbes(), warnings: [] });
    const runProbes = vi.fn(async (_options: DiagnosticsRunOptions) => blocked);
    const deliverReport = vi
      .fn(async (_report: Phase0Report, _collectorUrl: string) => ({
        channel: "collector",
        delivered: true,
        detail: "已发送到收集器（12ms）",
      }))
      .mockResolvedValueOnce({ channel: "download", delivered: false, detail: "收集器不可用，已降级" });
    const adapters = makeAdapters({ runProbes, deliverReport });
    renderPanel(adapters);
    const user = userEvent.setup();
    await waitFor(() => expect(adapters.probeCollector).toHaveBeenCalled());

    await user.click(screen.getByRole("button", { name: "开始探测" }));
    expect(await screen.findByText("No-Go")).toBeTruthy();
    expect(screen.getByText("存在阻塞项，不建议在真实文档上使用。请先按下面的降级方案处理，或在独立测试文档上继续验证。")).toBeTruthy();
    expect(screen.getByText(/Range.pages 不可用：分页 API 不可用/)).toBeTruthy();
    expect(screen.getByText(/Range.pages → Phase 3 页数\/页码改用 PDF 或 COM 获取/)).toBeTruthy();
    // 投递失败（delivered=false）显示 warning 文案，但不影响报告已生成。
    expect(await screen.findByText("报告投递（download）：收集器不可用，已降级")).toBeTruthy();
    await waitForRunToFinish();
    expect(storeValue().banner).toBeNull();

    runProbes.mockResolvedValueOnce(go);
    await user.click(screen.getByRole("button", { name: "开始探测" }));
    expect(await screen.findByText("Go")).toBeTruthy();
    expect(screen.getByText("全部关键能力已在真机上验证通过，修改类测试也通过了——可以正常使用。")).toBeTruthy();
    expect(screen.queryByText("No-Go")).toBeNull();
    expect(await screen.findByText("报告投递（collector）：已发送到收集器（12ms）")).toBeTruthy();
    await waitForRunToFinish();
    expect(runProbes).toHaveBeenCalledTimes(2);
  });

  it("未就绪或探针抛错：显示错误文案，不投递、不导出", async () => {
    const adapters = makeAdapters();
    const first = renderPanel(adapters, makeState({ host: null, session: null }));
    const user = userEvent.setup();
    await user.click(screen.getByRole("button", { name: "开始探测" }));
    expect(await screen.findByText("诊断出错：宿主信息或文档会话尚未就绪，请稍后重试")).toBeTruthy();
    expect(adapters.runProbes).not.toHaveBeenCalled();
    expect(adapters.deliverReport).not.toHaveBeenCalled();
    expect(exportButtons().json.disabled).toBe(true);
    first.unmount();
    cleanup();

    const failing = makeAdapters({
      runProbes: vi.fn(async () => {
        throw new Error("探针进程崩溃");
      }),
    });
    renderPanel(failing);
    await waitFor(() => expect(failing.probeCollector).toHaveBeenCalled());
    await user.click(screen.getByRole("button", { name: "开始探测" }));
    expect(await screen.findByText("诊断出错：探针进程崩溃")).toBeTruthy();
    await waitForRunToFinish();
    expect(failing.deliverReport).not.toHaveBeenCalled();
    expect(exportButtons().json.disabled).toBe(true);
    expect(exportButtons().markdown.disabled).toBe(true);
    expect(storeValue().matrix).toBeNull();
  });
});

describe("DiagnosticsPanel 修改类测试授权", () => {
  it("必须显式勾选并确认独立测试文档才传 runModification=true；取消勾选会撤销确认", async () => {
    const runProbes = vi.fn(async (_options: DiagnosticsRunOptions) => makeRunResult({ modificationTests: [] }));
    const adapters = makeAdapters({ runProbes });
    renderPanel(adapters);
    const user = userEvent.setup();
    await waitFor(() => expect(adapters.probeCollector).toHaveBeenCalled());

    const modification = screen.getByRole("checkbox", { name: "修改类测试" }) as HTMLInputElement;
    expect(modification.disabled).toBe(false);
    expect(modification.checked).toBe(false);
    // 默认不勾选、不显示警告与独立文档确认。
    expect(screen.queryByText(/修改类测试会写入文档/)).toBeNull();
    expect(screen.queryByRole("checkbox", { name: "我确认这是独立测试文档" })).toBeNull();

    await user.click(modification);
    expect(modification.checked).toBe(true);
    expect(screen.getByText("修改类测试会写入文档。只有在你确认当前文档是副本、可以随意修改时才可勾选。")).toBeTruthy();
    const confirm = screen.getByRole("checkbox", { name: "我确认这是独立测试文档" }) as HTMLInputElement;
    expect(confirm.checked).toBe(false);

    // 只勾选修改测试、未确认独立文档：runModification 仍为 false。
    await user.click(screen.getByRole("button", { name: "开始探测" }));
    await waitFor(() => expect(runProbes).toHaveBeenCalledTimes(1));
    expect(runProbes.mock.calls[0]?.[0].runModification).toBe(false);
    expect(runProbes.mock.calls[0]?.[0].testDocument.confirmedIsolated).toBe(false);
    await waitForRunToFinish();

    // 确认后取消勾选修改测试：确认状态被撤销（重新勾选时不再保留）。
    await user.click(confirm);
    expect(confirm.checked).toBe(true);
    await user.click(modification);
    expect(modification.checked).toBe(false);
    expect(screen.queryByRole("checkbox", { name: "我确认这是独立测试文档" })).toBeNull();
    await user.click(modification);
    const reconfirm = screen.getByRole("checkbox", { name: "我确认这是独立测试文档" }) as HTMLInputElement;
    expect(reconfirm.checked).toBe(false);

    // 显式勾选 + 确认：才允许在独立文档上运行修改类测试。
    await user.click(reconfirm);
    expect(reconfirm.checked).toBe(true);
    await user.click(screen.getByRole("button", { name: "开始探测" }));
    await waitFor(() => expect(runProbes).toHaveBeenCalledTimes(2));
    expect(runProbes.mock.calls[1]?.[0].runModification).toBe(true);
    expect(runProbes.mock.calls[1]?.[0].testDocument).toEqual({
      fileName: "C:\\docs\\sample.docx",
      readOnly: false,
      confirmedIsolated: true,
    });
    await waitForRunToFinish();
    // 未执行修改测试时报告列出「已跳过」。
    expect(screen.getByText("未确认独立测试文档，修改类测试已跳过")).toBeTruthy();
  });

  it("非 Word 宿主：修改类测试复选框禁用，运行仍带上 Office 连接问题", async () => {
    const runProbes = vi.fn(async (_options: DiagnosticsRunOptions) => makeRunResult({ modificationTests: [] }));
    const adapters = makeAdapters({ runProbes });
    renderPanel(adapters, makeState({ host: { ...WORD_HOST, host: "unknown", isWord: false, readyError: undefined } }));
    const user = userEvent.setup();
    await waitFor(() => expect(adapters.probeCollector).toHaveBeenCalled());

    const modification = screen.getByRole("checkbox", { name: "修改类测试" }) as HTMLInputElement;
    expect(modification.disabled).toBe(true);
    await user.click(screen.getByRole("button", { name: "开始探测" }));
    await waitFor(() => expect(runProbes).toHaveBeenCalledTimes(1));
    const options = runProbes.mock.calls[0]?.[0];
    expect(options?.runModification).toBe(false);
    expect(options?.officeIssue).toEqual({ code: "NotWordHost", message: expect.any(String) });
    await waitForRunToFinish();
  });
});

describe("DiagnosticsPanel 收集器地址", () => {
  it("修改收集器地址会持久化并重新探测在线状态", async () => {
    const probeCollector = vi.fn(async (url: string) => (url === "http://127.0.0.1:5199" ? { ok: true, outDir: "/tmp/out" } : null));
    const adapters = makeAdapters({ probeCollector });
    renderPanel(adapters);
    const user = userEvent.setup();
    await waitFor(() => expect(screen.getByText(/收集器：/).textContent).toContain("已连接"));

    const input = screen.getByLabelText("报告收集器地址") as HTMLInputElement;
    await user.clear(input);
    await user.type(input, "http://127.0.0.1:6000");

    await waitFor(() => expect(probeCollector).toHaveBeenLastCalledWith("http://127.0.0.1:6000"));
    expect(adapters.saveCollectorUrl).toHaveBeenLastCalledWith("http://127.0.0.1:6000");
    await waitFor(() => expect(screen.getByText(/收集器：/).textContent).toContain("未启动（将降级为本地下载）"));
  });
});
