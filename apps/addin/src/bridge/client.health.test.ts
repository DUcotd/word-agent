import { afterEach, describe, expect, it, vi } from "vitest";
import { BridgeClient } from "./client.js";

/**
 * P1-7：Bridge 可用性不能只看 /health 的 ok。
 *
 * Bridge 的 /health 在 Word 未安装、Word 未响应或 STA 线程初始化失败时
 * **仍然返回 ok:true**，只把原因写进 degradedReason，或置 staThread:false。
 * 之前客户端只看 ok，把这些降级状态报成 available；诊断页与设置页显示「可用」，
 * 随后每次 COM 写入都超时/进入未知结果。
 */

function healthPayload(overrides: Record<string, unknown> = {}) {
  return {
    ok: true,
    version: "0.1.0",
    wordVersion: "16.0",
    wordBuild: "20326.20318",
    staThread: true,
    uptimeMs: 1234,
    documentCount: 1,
    ...overrides,
  };
}

function stubFetch(payload: unknown, status = 200) {
  const fetchMock = vi.fn(async () =>
    new Response(JSON.stringify(payload), { status, headers: { "Content-Type": "application/json" } }),
  );
  vi.stubGlobal("fetch", fetchMock);
  return fetchMock;
}

function client(): BridgeClient {
  return new BridgeClient({ baseUrl: "http://127.0.0.1:5181", token: "t", now: () => 1_700_000_000_000, nonceFactory: () => "n" });
}

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

describe("BridgeClient.health 可用性判定", () => {
  it("ok && staThread 且无 degradedReason → available", async () => {
    stubFetch(healthPayload());
    const result = await client().health();
    expect(result.availability).toBe("available");
    expect(result.error).toBeNull();
    expect(result.health).toMatchObject({ ok: true, staThread: true, wordVersion: "16.0" });
  });

  it("degradedReason 为 null / 空串不算降级（旧版 Bridge 不发该字段同样可用）", async () => {
    stubFetch(healthPayload({ degradedReason: null }));
    expect((await client().health()).availability).toBe("available");

    stubFetch(healthPayload({ degradedReason: "   " }));
    expect((await client().health()).availability).toBe("available");

    stubFetch(healthPayload());
    expect((await client().health()).availability).toBe("available");
  });

  it("staThread:false 即使 ok:true 也判为 unavailable，并说明 STA/COM 不可用", async () => {
    stubFetch(healthPayload({ staThread: false }));
    const result = await client().health();
    expect(result.availability).toBe("unavailable");
    expect(result.error).toContain("STA");
    expect(result.error).toContain("COM");
    // 健康响应仍保留：诊断页要能展示 staThread:false 的真实状态。
    expect(result.health?.staThread).toBe(false);
  });

  it("ok:true、staThread:true 但 degradedReason 非空 → unavailable，并保留降级原因", async () => {
    stubFetch(healthPayload({ degradedReason: "COM 探测失败：Word 未安装或未响应" }));
    const result = await client().health();
    expect(result.availability).toBe("unavailable");
    expect(result.error).toContain("已降级");
    expect(result.error).toContain("COM 探测失败：Word 未安装或未响应");
    expect(result.health?.degradedReason).toContain("Word 未安装");
  });

  it("STA 初始化失败（staThread:false + degradedReason）→ unavailable，原因可读", async () => {
    stubFetch(healthPayload({ staThread: false, degradedReason: "STA 线程初始化失败：COM 未注册" }));
    const result = await client().health();
    expect(result.availability).toBe("unavailable");
    expect(result.error).toContain("STA 线程初始化失败");
  });

  it("ok:false → unavailable", async () => {
    stubFetch(healthPayload({ ok: false }));
    const result = await client().health();
    expect(result.availability).toBe("unavailable");
    expect(result.error).toBe("Bridge 返回 ok=false");
  });

  it("连不上 → unavailable，health 为 null，保留网络错误文案", async () => {
    vi.stubGlobal(
      "fetch",
      vi.fn(async () => {
        throw new Error("connect ECONNREFUSED 127.0.0.1:5181");
      }),
    );
    const result = await client().health();
    expect(result.availability).toBe("unavailable");
    expect(result.health).toBeNull();
    expect(result.error).toContain("无法连接本地服务");
  });

  it("status 反映最近一次结论；reconfigure 后重置为 unknown 并清空旧 health/error", async () => {
    stubFetch(healthPayload({ staThread: false }));
    const bridge = client();
    await bridge.health();
    expect(bridge.status.availability).toBe("unavailable");
    expect(bridge.status.error).toContain("STA");
    expect(bridge.status.health?.staThread).toBe(false);

    bridge.reconfigure({ baseUrl: "http://127.0.0.1:5182" });
    expect(bridge.status).toMatchObject({ availability: "unknown", error: null, health: null });
  });
});
