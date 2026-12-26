import { afterEach, describe, expect, it, vi } from "vitest";
import { BridgeClient } from "../bridge/client.js";
import { createPlaceholderSession } from "../office/session.js";
import { probeComBridge, runDiagnostics } from "./probes.js";
import { deriveVerdict } from "./report.js";

/**
 * P1-7：诊断页对 ComBridge 的结论必须来自真实健康状态，而不是「端口能连上」。
 *
 * Bridge /health 在 Word 未安装/未响应/STA 挂掉时仍返回 ok:true + degradedReason
 * （或 staThread:false）。这些情况下 ComBridge.* 能力必须全部不可用（否则工具
 * 会被放给模型、随后超时）；只有健康检查 + STA + 未降级同时成立才可用。
 */

function healthPayload(overrides: Record<string, unknown> = {}) {
  return {
    ok: true,
    version: "0.2.0",
    wordVersion: "16.0",
    wordBuild: "20326.20318",
    staThread: true,
    uptimeMs: 100,
    documentCount: 1,
    ...overrides,
  };
}

interface BridgeResponses {
  health?: unknown;
  healthStatus?: number;
  sessions?: unknown;
  sessionsStatus?: number;
}

function stubBridgeFetch(responses: BridgeResponses = {}) {
  const calls: string[] = [];
  const fetchMock = vi.fn(async (input: RequestInfo | URL) => {
    const url = String(input);
    calls.push(url);
    if (url.endsWith("/health")) {
      return new Response(JSON.stringify(responses.health ?? healthPayload()), {
        status: responses.healthStatus ?? 200,
        headers: { "Content-Type": "application/json" },
      });
    }
    if (url.endsWith("/sessions")) {
      return new Response(JSON.stringify(responses.sessions ?? []), {
        status: responses.sessionsStatus ?? 200,
        headers: { "Content-Type": "application/json" },
      });
    }
    return new Response(JSON.stringify({ code: "NotFound", message: `unexpected ${url}` }), { status: 404 });
  });
  vi.stubGlobal("fetch", fetchMock);
  return { calls, fetchMock };
}

function bridgeClient(): BridgeClient {
  return new BridgeClient({
    baseUrl: "http://127.0.0.1:5181",
    token: "t",
    now: () => 1_700_000_000_000,
    nonceFactory: () => "n",
  });
}

async function diagnose(bridge: { baseUrl: string; token: string }) {
  return runDiagnostics({
    host: { host: "unknown", platform: "unknown", officeVersion: "0.0.0.0", requirementSets: {} },
    officeIssue: { code: "OfficeScriptMissing", message: "Office.js failed to load." },
    session: createPlaceholderSession({ fullName: null, readOnly: false }),
    testDocument: { fileName: "sample.docx", readOnly: false, confirmedIsolated: false },
    firstPaintMs: 1,
    bridge,
    runModification: false,
  });
}

const BRIDGE = { baseUrl: "http://127.0.0.1:5181", token: "bridge-token" };

function comBridgeCapabilities(result: Awaited<ReturnType<typeof diagnose>>) {
  return result.capabilities.filter((record) => String(record.id).startsWith("ComBridge."));
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe("probeComBridge：探活按 ok + STA + 未降级判定", () => {
  it("未配置 Bridge 时返回 null（没有探测过，不编造结论）", async () => {
    expect(await probeComBridge(null)).toBeNull();
  });

  it("健康且 STA 存活：可达、健康检查通过，并枚举文档与会话指纹", async () => {
    const { calls } = stubBridgeFetch({
      sessions: [
        { documentId: "d_1", fullName: "C:/t.docx", saved: true, readOnly: false, wordInstanceId: "w1", paragraphCount: 3, fingerprint: "doc-fp-v1:aaa" },
      ],
    });
    const result = await probeComBridge(bridgeClient());

    expect(calls.filter((url) => url.endsWith("/health"))).toHaveLength(1);
    expect(calls.filter((url) => url.endsWith("/sessions"))).toHaveLength(1);
    expect(result).toMatchObject({
      reachable: true,
      healthOk: true,
      staThread: true,
      wordVersion: "16.0",
      wordBuild: "20326.20318",
      documentCount: 1,
      documentFingerprints: [{ documentId: "d_1", fingerprint: "doc-fp-v1:aaa" }],
    });
    expect(result?.error).toBeUndefined();
  });

  it("staThread:false（ok:true）：不可达/健康检查失败，不调用 /sessions", async () => {
    const { calls } = stubBridgeFetch({ health: healthPayload({ staThread: false }) });
    const result = await probeComBridge(bridgeClient());

    expect(result).toMatchObject({
      reachable: false,
      healthOk: false,
      staThread: false,
      documentCount: 0,
    });
    expect(result?.error).toContain("STA");
    expect(result?.documentFingerprints).toBeUndefined();
    expect(calls.some((url) => url.endsWith("/sessions"))).toBe(false);
  });

  it("degradedReason 非空（ok:true、staThread:true）：仍然判为不可用，并写明降级原因", async () => {
    stubBridgeFetch({ health: healthPayload({ degradedReason: "COM 探测失败：Word 未响应" }) });
    const result = await probeComBridge(bridgeClient());

    expect(result).toMatchObject({
      reachable: false,
      healthOk: false,
      // 保留降级实例真实报告的状态，便于在报告中定位原因。
      staThread: true,
      wordVersion: "16.0",
      documentCount: 0,
    });
    expect(result?.error).toContain("已降级");
    expect(result?.error).toContain("COM 探测失败：Word 未响应");
    expect(result?.documentFingerprints).toBeUndefined();
  });

  it("网络不可达：reachable/healthOk 均为 false，保留错误文案", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () => {
        throw new Error("connect ECONNREFUSED");
      }),
    );
    const result = await probeComBridge(bridgeClient());
    expect(result).toMatchObject({ reachable: false, healthOk: false, staThread: false, wordVersion: null });
    expect(result?.error).toContain("无法连接本地服务");
  });

  it("健康检查通过但 /sessions 失败：仍可达，但不给出会话指纹（能力矩阵据此不标 sessions 可用）", async () => {
    stubBridgeFetch({ sessionsStatus: 500, sessions: { code: "Internal", message: "枚举失败" } });
    const result = await probeComBridge(bridgeClient());
    expect(result).toMatchObject({ reachable: true, healthOk: true, staThread: true, documentCount: 0 });
    expect(result?.documentFingerprints).toBeUndefined();
  });
});

describe("诊断能力矩阵：ComBridge.* 不能从 reachability 推出全部可用", () => {
  it("健康 Bridge：health/sessions 与端点能力可用，service.ComBridge 探针 available", async () => {
    stubBridgeFetch({
      sessions: [
        { documentId: "d_1", fullName: "C:/t.docx", saved: true, readOnly: false, wordInstanceId: "w1", paragraphCount: 3, fingerprint: "doc-fp-v1:aaa" },
      ],
    });
    const result = await diagnose(BRIDGE);
    const caps = comBridgeCapabilities(result);

    expect(caps.map((record) => record.id)).toEqual([
      "ComBridge.health",
      "ComBridge.sessions",
      "ComBridge.measure",
      "ComBridge.paragraphFormat",
      "ComBridge.tableRow",
      "ComBridge.omath",
      "ComBridge.undoRecord",
      "ComBridge.exportPdf",
    ]);
    expect(caps.every((record) => record.status === "available")).toBe(true);
    expect(result.comBridge).toMatchObject({ reachable: true, healthOk: true, staThread: true });
    expect(result.probes.find((probe) => probe.id === "service.ComBridge")).toMatchObject({
      status: "available",
      detail: "可达（Word 16.0）",
    });
  });

  it("staThread:false：所有 ComBridge.* 能力 unavailable，服务探针给出原因", async () => {
    stubBridgeFetch({ health: healthPayload({ staThread: false }) });
    const result = await diagnose(BRIDGE);
    const caps = comBridgeCapabilities(result);

    expect(caps).toHaveLength(8);
    for (const record of caps) {
      expect(record.status, String(record.id)).toBe("unavailable");
      expect(record.error, String(record.id)).toBe("ComBridgeUnavailable");
      expect(record.detail, String(record.id)).toContain("Word Bridge 不可用");
    }
    expect(result.comBridge).toMatchObject({ reachable: false, healthOk: false, staThread: false });
    const probe = result.probes.find((item) => item.id === "service.ComBridge");
    expect(probe).toMatchObject({ status: "unavailable", errorCode: "ComBridgeUnavailable" });
    expect(probe?.detail).toContain("COM 不可用");
    // 降级/不可用必须影响总判定：不能给出 go。
    const verdict = deriveVerdict(result);
    expect(verdict.goNoGo).not.toBe("go");
    expect(verdict.pendingVerification.join("\n")).toContain("COM Bridge");
  });

  it("degradedReason 非空（ok:true、staThread:true）：所有 ComBridge.* 能力仍为 unavailable", async () => {
    stubBridgeFetch({ health: healthPayload({ degradedReason: "COM 探测失败：Word 未安装" }) });
    const result = await diagnose(BRIDGE);
    const caps = comBridgeCapabilities(result);

    expect(caps).toHaveLength(8);
    expect(caps.every((record) => record.status === "unavailable")).toBe(true);
    expect(result.comBridge).toMatchObject({ reachable: false, healthOk: false, staThread: true });
    expect(result.probes.find((probe) => probe.id === "service.ComBridge")?.detail).toContain("Word 未安装");
  });

  it("健康检查通过但 /sessions 失败：仅 ComBridge.sessions 不可用，不靠可达性把它标成可用", async () => {
    stubBridgeFetch({ sessionsStatus: 500, sessions: { code: "Internal", message: "枚举失败" } });
    const result = await diagnose(BRIDGE);
    const caps = new Map(comBridgeCapabilities(result).map((record) => [String(record.id), record]));

    expect(caps.get("ComBridge.health")?.status).toBe("available");
    expect(caps.get("ComBridge.sessions")?.status).toBe("unavailable");
    expect(caps.get("ComBridge.sessions")?.detail).toContain("会话枚举");
    expect(caps.get("ComBridge.paragraphFormat")?.status).toBe("available");
  });

  it("网络不可达：所有 ComBridge.* 能力 unavailable", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () => {
        throw new Error("connect ECONNREFUSED");
      }),
    );
    const result = await diagnose(BRIDGE);
    const caps = comBridgeCapabilities(result);
    expect(caps).toHaveLength(8);
    expect(caps.every((record) => record.status === "unavailable")).toBe(true);
    expect(result.comBridge).toMatchObject({ reachable: false, healthOk: false });
    expect(result.probes.find((probe) => probe.id === "service.ComBridge")?.status).toBe("unavailable");
  });
});
