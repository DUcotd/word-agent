import { describe, expect, it } from "vitest";
import type { CapabilityId, HostDiagnostics } from "@word-agent/protocol";
import { CapabilityRegistry } from "./registry.js";

const host: HostDiagnostics = {
  host: "Word",
  platform: "PC",
  officeVersion: "16.0.20326.20318",
  requirementSets: { WordApi: ["1.1", "1.2"] },
};

/** 可手动结算的 Promise，用来证明探测确实是并发发起的。 */
function deferred<T>(): { promise: Promise<T>; resolve: (value: T) => void } {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((res) => {
    resolve = res;
  });
  return { promise, resolve };
}

describe("CapabilityRegistry", () => {
  it("并发探测：所有探测在任何一项完成前都已启动", async () => {
    const registry = new CapabilityRegistry();
    const first = deferred<{ status: "available" }>();
    const second = deferred<{ status: "unavailable"; error: string }>();
    let started = 0;

    registry.register("WordApi.1.1", () => {
      started += 1;
      return first.promise;
    });
    registry.register("WordApi.1.2", () => {
      started += 1;
      return second.promise;
    });

    const probing = registry.probeAll(host);
    expect(started).toBe(2); // 两个探测都已发起，没有被串行 await 挡住

    first.resolve({ status: "available" });
    second.resolve({ status: "unavailable", error: "not supported" });
    const matrix = await probing;

    expect(matrix.capabilities["WordApi.1.1"]?.status).toBe("available");
    expect(matrix.capabilities["WordApi.1.2"]?.status).toBe("unavailable");
    expect(matrix.capabilities["WordApi.1.2"]?.error).toBe("not supported");
    expect(matrix.host).toBe(host);
  });

  it("单项抛异常不影响其他项", async () => {
    const registry = new CapabilityRegistry();
    registry.register("Word.Page", async () => {
      throw new Error("boom");
    });
    registry.register("Word.Range.pages", async () => ({ status: "available" }));

    const matrix = await registry.probeAll(host);
    expect(matrix.capabilities["Word.Page"]?.status).toBe("unavailable");
    expect(matrix.capabilities["Word.Page"]?.error).toBe("boom");
    expect(matrix.capabilities["Word.Range.pages"]?.status).toBe("available");
  });

  it("未注册的能力不出现在矩阵里，查询一律 false", async () => {
    const registry = new CapabilityRegistry();
    registry.register("WordApi.1.1", async () => ({ status: "available" }));
    const matrix = await registry.probeAll(host);
    expect(Object.keys(matrix.capabilities)).toEqual(["WordApi.1.1"]);
    expect(registry.isAvailable(matrix, "ComBridge.health")).toBe(false);
  });

  it("非 available 状态一律视为不可用（失败关闭）", async () => {
    const registry = new CapabilityRegistry();
    registry.register("WordApi.1.1", async () => ({ status: "version-dependent", detail: "需要 2502+" }));
    registry.register("WordApi.1.2", async () => ({ status: "unverified" }));
    const matrix = await registry.probeAll(host);
    expect(registry.isAvailable(matrix, "WordApi.1.1")).toBe(false);
    expect(registry.isAvailable(matrix, "WordApi.1.2")).toBe(false);
    expect(matrix.capabilities["WordApi.1.1"]?.detail).toBe("需要 2502+");
  });

  it("filterByCapabilities 剔除缺任一能力的条目", async () => {
    const registry = new CapabilityRegistry();
    registry.register("WordApi.1.1", async () => ({ status: "available" }));
    registry.register("ComBridge.health", async () => ({ status: "unavailable" }));
    const matrix = await registry.probeAll(host);

    const items: Array<{ name: string; requires: CapabilityId[] }> = [
      { name: "basic", requires: ["WordApi.1.1"] },
      { name: "combo", requires: ["WordApi.1.1", "ComBridge.health"] },
      { name: "none", requires: [] },
    ];
    expect(registry.filterByCapabilities(matrix, items).map((item) => item.name)).toEqual(["basic", "none"]);
  });

  it("重复注册同一能力以后者为准，并记录探测来源与耗时", async () => {
    const registry = new CapabilityRegistry({ probeVersion: "9.9.9" });
    registry.register("WordApi.1.1", async () => ({ status: "unverified" }), "requirement-set");
    registry.register("WordApi.1.1", async () => ({ status: "available" }), "runtime-probe");

    expect(registry.registeredIds()).toEqual(["WordApi.1.1"]);
    const matrix = await registry.probeAll(host);
    const record = matrix.capabilities["WordApi.1.1"];
    expect(record?.status).toBe("available");
    expect(record?.source).toBe("runtime-probe");
    expect(typeof record?.probeMs).toBe("number");
    expect(matrix.probeVersion).toBe("9.9.9");
    expect(matrix.probedAt).toBeTruthy();
  });

  it("默认探测来源是 runtime-probe，默认探测版本是 0.1.0", async () => {
    const registry = new CapabilityRegistry();
    registry.register("WordApi.1.1", async () => ({ status: "available" }));
    const matrix = await registry.probeAll(host);
    expect(matrix.capabilities["WordApi.1.1"]?.source).toBe("runtime-probe");
    expect(matrix.probeVersion).toBe("0.1.0");
  });
});
