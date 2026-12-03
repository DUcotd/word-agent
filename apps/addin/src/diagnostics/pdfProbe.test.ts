import { describe, expect, it, vi, afterEach } from "vitest";
import { probePdfAnalyzer } from "./probes.js";
import type { PdfAnalyzerClient } from "../pdf/client.js";

/**
 * 探针的价值在于"如实"：可达就记版本，不可达就记原因。
 * 最糟的失败方式是返回 null —— 报告里显示"未探测"，
 * 用户无法判断到底是没装服务还是服务坏了。
 */

function fakeClient(overrides: Partial<Record<"health" | "status", unknown>>): PdfAnalyzerClient {
  return overrides as unknown as PdfAnalyzerClient;
}

afterEach(() => {
  vi.restoreAllMocks();
});

describe("probePdfAnalyzer", () => {
  it("未配置服务时返回 null（而不是假装探测过）", async () => {
    expect(await probePdfAnalyzer(null)).toBeNull();
  });

  it("可达时记录版本与 PyMuPDF 版本", async () => {
    const client = fakeClient({
      health: async () => ({ ok: true, version: "0.1.0", pymupdfVersion: "2.1" }),
      status: { reachable: true, health: null, error: null },
    });
    const result = await probePdfAnalyzer(client);
    expect(result?.reachable).toBe(true);
    expect(result?.version).toBe("0.1.0");
    expect(result?.pymupdfVersion).toBe("2.1");
    expect(result?.error).toBeUndefined();
  });

  it("不可达时返回 reachable:false 并带上原因", async () => {
    const client = fakeClient({
      health: async () => null,
      status: { reachable: false, health: null, error: "NetworkError: 无法连接" },
    });
    const result = await probePdfAnalyzer(client);
    expect(result?.reachable).toBe(false);
    expect(result?.version).toBeNull();
    expect(result?.error).toContain("无法连接");
  });

  it("记录探活耗时（用于区分「慢」与「不通」）", async () => {
    const client = fakeClient({
      health: async () => ({ ok: true, version: "0.1.0" }),
      status: { reachable: true, health: null, error: null },
    });
    const result = await probePdfAnalyzer(client);
    expect(typeof result?.latencyMs).toBe("number");
    expect(result!.latencyMs!).toBeGreaterThanOrEqual(0);
  });

  it("服务返回 ok=false 时按不可达处理", async () => {
    const client = fakeClient({
      health: async () => ({ ok: false, version: "0.1.0" }),
      status: { reachable: false, health: null, error: "服务返回 ok=false" },
    });
    const result = await probePdfAnalyzer(client);
    expect(result?.reachable).toBe(false);
  });
});
