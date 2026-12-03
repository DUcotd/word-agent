import { describe, expect, it } from "vitest";
import {
  buildCapabilityMatrix,
  isCapabilityAvailable,
  probeRequirementSets,
  requirementSetCapabilityId,
  summarizeMatrix,
  toRequirementSetMap,
  REQUIREMENT_SET_MATRIX,
  type RuntimeProbeOutcome,
} from "../office/capabilities.js";
import type { HostDiagnostics } from "@word-agent/protocol";

const HOST: HostDiagnostics = {
  host: "Word",
  platform: "PC",
  officeVersion: "16.0.20326.20318",
  wordBuild: "20326.20318",
  requirementSets: {},
};

describe("REQUIREMENT_SET_MATRIX", () => {
  it("覆盖计划要求的四个要求集", () => {
    const names = REQUIREMENT_SET_MATRIX.map((s) => s.name);
    expect(names).toContain("WordApi");
    expect(names).toContain("WordApiDesktop");
    expect(names).toContain("WordApiHiddenDocument");
    expect(names).toContain("WordApiOnline");
  });

  it("WordApi 覆盖 1.1 - 1.9", () => {
    const wordApi = REQUIREMENT_SET_MATRIX.find((s) => s.name === "WordApi");
    expect(wordApi?.versions).toEqual(["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9"]);
  });

  it("WordApiDesktop 覆盖 1.1 - 1.5", () => {
    const desktop = REQUIREMENT_SET_MATRIX.find((s) => s.name === "WordApiDesktop");
    expect(desktop?.versions).toEqual(["1.1", "1.2", "1.3", "1.4", "1.5"]);
  });
});

describe("probeRequirementSets", () => {
  it("只把返回 true 的版本记为 supported", () => {
    const result = probeRequirementSets((name, version) => name === "WordApi" && Number(version) <= 1.4);
    expect(result["WordApi.1.1"]).toEqual({ supported: true, version: "1.1" });
    expect(result["WordApi.1.4"]).toEqual({ supported: true, version: "1.4" });
    expect(result["WordApi.1.5"]).toEqual({ supported: false, version: null });
    expect(result["WordApiDesktop.1.2"]?.supported).toBe(false);
  });

  it("探测函数抛错时记为不支持而不是让整批失败", () => {
    const result = probeRequirementSets((name) => {
      if (name === "WordApiDesktop") throw new Error("boom");
      return true;
    });
    expect(result["WordApi.1.1"]?.supported).toBe(true);
    expect(result["WordApiDesktop.1.1"]?.supported).toBe(false);
    expect(result["WordApiHiddenDocument.1.3"]?.supported).toBe(true);
  });

  it("返回的键数量等于矩阵声明的总数", () => {
    const result = probeRequirementSets(() => true);
    const expected = REQUIREMENT_SET_MATRIX.reduce((sum, spec) => sum + spec.versions.length, 0);
    expect(Object.keys(result)).toHaveLength(expected);
  });
});

describe("requirementSetCapabilityId", () => {
  it("WordApi 系列映射为同名 CapabilityId", () => {
    expect(requirementSetCapabilityId("WordApi.1.2")).toBe("WordApi.1.2");
    expect(requirementSetCapabilityId("WordApiDesktop.1.4")).toBe("WordApiDesktop.1.4");
  });

  it("WordApiOnline 在 protocol 中没有对应 ID，返回 null", () => {
    expect(requirementSetCapabilityId("WordApiOnline.1.1")).toBeNull();
  });
});

describe("buildCapabilityMatrix", () => {
  const runtimeProbes: RuntimeProbeOutcome[] = [
    { id: "Word.Range.pages", status: "available", detail: "可访问", durationMs: 12 },
    { id: "Word.Page", status: "unavailable", detail: "探测失败", errorCode: "ItemNotFound", errorMessage: "no page", durationMs: 8 },
    { id: "Word.Document.undo", status: "unverified", detail: "仅存在性检查", durationMs: 1 },
  ];

  const matrix = buildCapabilityMatrix({
    host: HOST,
    requirementSets: {
      "WordApi.1.1": { supported: true, version: "1.1" },
      "WordApi.1.2": { supported: true, version: "1.2" },
      "WordApiDesktop.1.2": { supported: false, version: null },
      "WordApiOnline.1.1": { supported: true, version: "1.1" },
    },
    runtimeProbes,
    now: () => new Date("2026-12-02T00:00:00.000Z"),
  });

  it("要求集转成 CapabilityRecord 并保留来源", () => {
    expect(matrix.capabilities["WordApi.1.1"]).toMatchObject({
      status: "available",
      source: "requirement-set",
      observedAt: "2026-12-02T00:00:00.000Z",
    });
    expect(matrix.capabilities["WordApiDesktop.1.2"]?.status).toBe("unavailable");
  });

  it("protocol 未定义的 WordApiOnline 不出现在能力表中", () => {
    expect(matrix.capabilities["WordApiOnline.1.1"]).toBeUndefined();
  });

  it("实测结论覆盖并保留错误码", () => {
    expect(matrix.capabilities["Word.Range.pages"]).toMatchObject({
      status: "available",
      source: "runtime-probe",
      probeMs: 12,
    });
    expect(matrix.capabilities["Word.Page"]?.error).toBe("ItemNotFound: no page");
  });

  it("仅存在性检查的探针保持 unverified", () => {
    expect(matrix.capabilities["Word.Document.undo"]?.status).toBe("unverified");
  });

  it("HostDiagnostics.requirementSets 汇总为 name → 版本数组（含没有 CapabilityId 的 WordApiOnline）", () => {
    expect(matrix.host.requirementSets).toEqual({ WordApi: ["1.1", "1.2"], WordApiOnline: ["1.1"] });
  });

  it("probeVersion 与 probedAt 被记录", () => {
    expect(matrix.probeVersion).toBe("0.1.0");
    expect(matrix.probedAt).toBe("2026-12-02T00:00:00.000Z");
  });
});

describe("isCapabilityAvailable", () => {
  const matrix = buildCapabilityMatrix({
    host: HOST,
    requirementSets: { "WordApi.1.1": { supported: true, version: "1.1" } },
    runtimeProbes: [{ id: "Word.Page", status: "unavailable", detail: "x", durationMs: 1 }],
  });

  it("available 才算可用", () => {
    expect(isCapabilityAvailable(matrix, "WordApi.1.1")).toBe(true);
    expect(isCapabilityAvailable(matrix, "Word.Page")).toBe(false);
  });

  it("未探测的能力一律视为不可用（失败关闭）", () => {
    expect(isCapabilityAvailable(matrix, "Word.Document.undo")).toBe(false);
  });

  it("矩阵为 null 时视为不可用", () => {
    expect(isCapabilityAvailable(null, "WordApi.1.1")).toBe(false);
  });
});

describe("summarizeMatrix", () => {
  it("按状态计数", () => {
    const matrix = buildCapabilityMatrix({
      host: HOST,
      requirementSets: {
        "WordApi.1.1": { supported: true, version: "1.1" },
        "WordApi.1.2": { supported: false, version: null },
      },
      runtimeProbes: [
        { id: "Word.Page", status: "unverified", detail: "x", durationMs: 1 },
        { id: "Word.Range.pages", status: "available", detail: "x", durationMs: 1 },
      ],
    });
    expect(summarizeMatrix(matrix)).toEqual({
      available: 2,
      unavailable: 1,
      unverified: 1,
      "version-dependent": 0,
    });
  });
});

describe("toRequirementSetMap", () => {
  it("按要求集名分组并保留版本顺序", () => {
    expect(
      toRequirementSetMap({
        "WordApi.1.1": { supported: true, version: "1.1" },
        "WordApi.1.2": { supported: true, version: "1.2" },
        "WordApi.1.3": { supported: false, version: null },
        "WordApiDesktop.1.2": { supported: true, version: "1.2" },
      }),
    ).toEqual({ WordApi: ["1.1", "1.2"], WordApiDesktop: ["1.2"] });
  });

  it("全部不支持时返回空对象", () => {
    expect(toRequirementSetMap({ "WordApi.1.1": { supported: false, version: null } })).toEqual({});
  });
});
