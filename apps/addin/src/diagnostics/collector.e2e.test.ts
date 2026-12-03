import { describe, expect, it } from "vitest";
import { DEFAULT_COLLECTOR_URL, getCollectorHealth, getCollectorStatus, postCollectorLog } from "../diagnostics/collector.js";
import { buildReportEnvelope, deliverPhase0Report } from "../diagnostics/report.js";
import type { Phase0Report } from "../diagnostics/report.js";

/**
 * 端到端验证：需要真实运行 node tools/phase0/collector.mjs（默认 5199）。
 * 未启动时整组跳过，避免把"环境没准备好"误报成测试失败。
 */
const health = await getCollectorHealth(DEFAULT_COLLECTOR_URL, 800);
const available = health !== null;

function sample(): Phase0Report {
  return {
    schemaVersion: "1.0",
    generatedAt: new Date().toISOString(),
    probeVersion: "0.1.0-e2e",
    environment: {
      host: "Word",
      platform: "PC",
      officeVersion: "16.0.0.0",
      wordBuild: null,
      osVersion: null,
      userAgent: "vitest-e2e",
      locale: "zh-CN",
      testDocument: { fileName: "e2e.docx", readOnly: false, confirmedIsolated: false },
    },
    requirementSets: {},
    capabilities: [],
    probes: [],
    performance: [],
    fileExports: [],
    comBridge: null,
    pdfAnalyzer: null,
    modificationTests: [],
    verdict: { goNoGo: "conditional", blockers: [], degradations: [], pendingVerification: ["e2e"] },
  };
}

describe.skipIf(!available)("collector 端到端（真实进程）", () => {
  it("/health 返回输出目录", () => {
    expect(health?.ok).toBe(true);
    expect(typeof health?.outDir).toBe("string");
  });

  it("投递报告后 /status 显示已收到", async () => {
    const result = await deliverPhase0Report(sample(), { collectorUrl: DEFAULT_COLLECTOR_URL });
    expect(result.channel).toBe("collector");
    expect(result.delivered).toBe(true);
    const status = await getCollectorStatus(DEFAULT_COLLECTOR_URL);
    expect(status?.received).toBe(true);
  });

  it("信封带 markdown 字段", () => {
    const envelope = buildReportEnvelope(sample());
    expect(envelope.markdown).toContain("# Phase 0 诊断报告");
  });

  it("/log 接受文本", async () => {
    await expect(postCollectorLog(DEFAULT_COLLECTOR_URL, "e2e 测试日志")).resolves.toBe(true);
  });
});
