import { describe, expect, it, vi, beforeEach, afterEach } from "vitest";
import {
  DEFAULT_COLLECTOR_URL,
  getCollectorHealth,
  getCollectorStatus,
  postCollectorLog,
  postCollectorReport,
} from "../diagnostics/collector.js";
import { buildReportEnvelope, deliverPhase0Report, loadCollectorUrl } from "../diagnostics/report.js";
import type { Phase0Report } from "../diagnostics/report.js";

function report(): Phase0Report {
  return {
    schemaVersion: "1.0",
    generatedAt: "2026-12-02T10:00:00.000Z",
    probeVersion: "0.1.0",
    environment: {
      host: "Word",
      platform: "PC",
      officeVersion: "16.0.20326.20318",
      wordBuild: "20326.20318",
      osVersion: null,
      userAgent: "ua",
      locale: "zh-CN",
      testDocument: { fileName: "a.docx", readOnly: false, confirmedIsolated: false },
    },
    requirementSets: {},
    capabilities: [],
    probes: [],
    performance: [],
    fileExports: [],
    comBridge: null,
    pdfAnalyzer: null,
    modificationTests: [],
    verdict: { goNoGo: "conditional", blockers: [], degradations: [], pendingVerification: ["x"] },
  };
}

const originalFetch = globalThis.fetch;
const calls: Array<{ url: string; init?: RequestInit }> = [];

function mockFetch(handler: (url: string, init?: RequestInit) => Response | Promise<Response>): void {
  calls.length = 0;
  globalThis.fetch = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
    const url = String(input);
    calls.push({ url, init });
    return handler(url, init);
  }) as unknown as typeof fetch;
}

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });
}

beforeEach(() => {
  calls.length = 0;
});

afterEach(() => {
  globalThis.fetch = originalFetch;
});

describe("DEFAULT_COLLECTOR_URL", () => {
  it("默认端口与 collector.mjs 一致（5199）", () => {
    expect(DEFAULT_COLLECTOR_URL).toBe("http://127.0.0.1:5199");
  });
});

describe("getCollectorHealth", () => {
  it("返回 outDir", async () => {
    mockFetch(() => json({ ok: true, outDir: "D:/repo/docs/phase0" }));
    await expect(getCollectorHealth(DEFAULT_COLLECTOR_URL)).resolves.toEqual({
      ok: true,
      outDir: "D:/repo/docs/phase0",
    });
  });

  it("连不上时返回 null 而不是抛错（收集器未启动是预期状态）", async () => {
    mockFetch(() => {
      throw new TypeError("Failed to fetch");
    });
    await expect(getCollectorHealth(DEFAULT_COLLECTOR_URL)).resolves.toBeNull();
  });

  it("非 2xx 返回 null", async () => {
    mockFetch(() => new Response("", { status: 500 }));
    await expect(getCollectorHealth(DEFAULT_COLLECTOR_URL)).resolves.toBeNull();
  });
});

describe("getCollectorStatus", () => {
  it("解析 received/path", async () => {
    mockFetch(() => json({ received: true, path: "D:/x/phase-0-report.json" }));
    await expect(getCollectorStatus(DEFAULT_COLLECTOR_URL)).resolves.toEqual({
      received: true,
      path: "D:/x/phase-0-report.json",
    });
  });
});

describe("postCollectorLog", () => {
  it("POST 纯文本并以时间戳前缀", async () => {
    mockFetch(() => new Response(null, { status: 204 }));
    await expect(postCollectorLog(DEFAULT_COLLECTOR_URL, "hello")).resolves.toBe(true);
    expect(calls[0]?.url).toBe("http://127.0.0.1:5199/log");
    expect(calls[0]?.init?.method).toBe("POST");
    expect(String(calls[0]?.init?.body)).toContain("hello");
  });

  it("失败返回 false", async () => {
    mockFetch(() => {
      throw new Error("nope");
    });
    await expect(postCollectorLog(DEFAULT_COLLECTOR_URL, "x")).resolves.toBe(false);
  });
});

describe("postCollectorReport", () => {
  it("成功时返回落盘路径", async () => {
    mockFetch(() => json({ ok: true, jsonPath: "D:/out/phase-0-report.json", mdPath: "D:/out/phase-0-report.md" }));
    const result = await postCollectorReport(DEFAULT_COLLECTOR_URL, { a: 1 });
    expect(result.delivered).toBe(true);
    expect(result.jsonPath).toBe("D:/out/phase-0-report.json");
    expect(result.markdownPath).toBe("D:/out/phase-0-report.md");
    expect(calls[0]?.url).toBe("http://127.0.0.1:5199/report");
  });

  it("非 2xx 时 delivered=false 且带错误", async () => {
    mockFetch(() => new Response("", { status: 400 }));
    const result = await postCollectorReport(DEFAULT_COLLECTOR_URL, {});
    expect(result.delivered).toBe(false);
    expect(result.error).toContain("400");
  });

  it("连接失败时给出可读错误", async () => {
    mockFetch(() => {
      throw new TypeError("Failed to fetch");
    });
    const result = await postCollectorReport(DEFAULT_COLLECTOR_URL, {});
    expect(result.delivered).toBe(false);
    expect(result.error).toContain("无法连接收集器");
  });

  it("超时被识别为超时而不是普通连接失败", async () => {
    mockFetch(() => {
      const error = new Error("timed out");
      error.name = "TimeoutError";
      throw error;
    });
    const result = await postCollectorReport(DEFAULT_COLLECTOR_URL, {});
    expect(result.error).toContain("超时");
  });
});

describe("buildReportEnvelope", () => {
  it("在 schema 字段之外附带 markdown 全文", () => {
    const envelope = buildReportEnvelope(report());
    expect(envelope.schemaVersion).toBe("1.0");
    expect(typeof envelope.markdown).toBe("string");
    expect(envelope.markdown).toContain("# Phase 0 诊断报告");
    expect(envelope.markdown).toContain("## 1. 结论摘要");
  });

  it("markdown 与 JSON 来自同一份报告（结论一致）", () => {
    const source = report();
    const envelope = buildReportEnvelope(source);
    expect(envelope.markdown).toContain(source.generatedAt);
  });
});

describe("deliverPhase0Report", () => {
  it("收集器可用时走 collector 通道", async () => {
    mockFetch(() => json({ ok: true, jsonPath: "D:/out/phase-0-report.json", mdPath: "D:/out/phase-0-report.md" }));
    const result = await deliverPhase0Report(report(), { collectorUrl: DEFAULT_COLLECTOR_URL });
    expect(result.channel).toBe("collector");
    expect(result.delivered).toBe(true);
    expect(result.jsonPath).toBe("D:/out/phase-0-report.json");
  });

  it("收集器不可用时降级为本地下载，并把原因写回 /log", async () => {
    mockFetch((url) => {
      if (url.endsWith("/report")) throw new TypeError("Failed to fetch");
      return new Response(null, { status: 204 });
    });
    const result = await deliverPhase0Report(report(), { collectorUrl: DEFAULT_COLLECTOR_URL });
    expect(result.channel).toBe("download");
    expect(result.delivered).toBe(true);
    expect(result.detail).toContain("降级为本地下载");
    expect(result.detail).toContain("已写入 /log");
    // 第二个请求必须是 /log
    expect(calls[1]?.url).toBe("http://127.0.0.1:5199/log");
    expect(String(calls[1]?.init?.body)).toContain("报告投递失败");
  });

  it("禁用降级且收集器不可用时 channel=none", async () => {
    mockFetch(() => {
      throw new TypeError("Failed to fetch");
    });
    const result = await deliverPhase0Report(report(), {
      collectorUrl: DEFAULT_COLLECTOR_URL,
      allowDownloadFallback: false,
    });
    expect(result.channel).toBe("none");
    expect(result.delivered).toBe(false);
  });

  it("投递的是带 markdown 的信封而不是裸报告", async () => {
    mockFetch(() => json({ ok: true }));
    await deliverPhase0Report(report(), { collectorUrl: DEFAULT_COLLECTOR_URL });
    const body = JSON.parse(String(calls[0]?.init?.body)) as { markdown?: string; schemaVersion?: string };
    expect(body.schemaVersion).toBe("1.0");
    expect(typeof body.markdown).toBe("string");
  });
});

describe("loadCollectorUrl", () => {
  it("存储不可用时回退默认地址", () => {
    expect(loadCollectorUrl()).toBe(DEFAULT_COLLECTOR_URL);
  });
});
