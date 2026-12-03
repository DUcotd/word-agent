import { describe, expect, it } from "vitest";
import type { ProviderCapability } from "@word-agent/protocol";
import { DEFAULT_SETTINGS, resolveProviderCapability, validateSettings } from "./settings.js";

function makeCapability(overrides: Partial<ProviderCapability> = {}): ProviderCapability {
  return {
    providerId: "p1",
    model: "m1",
    streaming: true,
    functionCalling: false,
    parallelToolCalls: false,
    structuredOutput: false,
    visionInput: false,
    contextWindow: 8192,
    maxOutputTokens: 1024,
    reasoningParams: {},
    strictToolSchema: false,
    verifiedAt: new Date(0).toISOString(),
    source: "declared",
    ...overrides,
  };
}

describe("DEFAULT_SETTINGS", () => {
  it("默认值符合计划 4.7.5 / 9.2", () => {
    expect(DEFAULT_SETTINGS.snapshotRetentionDays).toBe(7);
    expect(DEFAULT_SETTINGS.snapshotDiskLimitMb).toBe(2048);
    expect(DEFAULT_SETTINGS.persistSnapshots).toBe(true);
    expect(DEFAULT_SETTINGS.telemetry).toBe(false);
    expect(DEFAULT_SETTINGS.locale).toBe("zh-CN");
  });

  it("默认值本身可以通过校验", () => {
    const result = validateSettings(DEFAULT_SETTINGS);
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.value).toEqual(DEFAULT_SETTINGS);
  });
});

describe("validateSettings", () => {
  it("缺失字段用默认值补齐", () => {
    const result = validateSettings({ model: "custom-model" });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.model).toBe("custom-model");
    expect(result.value.maxTokens).toBe(DEFAULT_SETTINGS.maxTokens);
    expect(result.value.telemetry).toBe(DEFAULT_SETTINGS.telemetry);
  });

  it("拒绝非对象输入", () => {
    for (const input of [null, undefined, 42, "x", []]) {
      const result = validateSettings(input);
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.errors[0]).toContain("对象");
    }
  });

  it("类型错误的字段逐条报错并带字段名", () => {
    const result = validateSettings({
      temperature: "hot",
      maxTokens: 1.5,
      telemetry: "yes",
      locale: "fr-FR",
      runModeDefault: "turbo",
      gatewayUrl: "ftp://x",
      providerId: "",
    });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    const joined = result.errors.join("\n");
    expect(joined).toContain("temperature");
    expect(joined).toContain("maxTokens");
    expect(joined).toContain("telemetry");
    expect(joined).toContain("locale");
    expect(joined).toContain("runModeDefault");
    expect(joined).toContain("gatewayUrl");
    expect(joined).toContain("providerId");
    expect(result.errors).toHaveLength(7);
  });

  it("数值越界被拒绝，边界值被接受", () => {
    expect(validateSettings({ temperature: 2.1 }).ok).toBe(false);
    expect(validateSettings({ temperature: 0 }).ok).toBe(true);
    expect(validateSettings({ temperature: 2 }).ok).toBe(true);
    expect(validateSettings({ snapshotRetentionDays: 0 }).ok).toBe(false);
    expect(validateSettings({ snapshotRetentionDays: 30 }).ok).toBe(true);
    expect(validateSettings({ snapshotRetentionDays: 31 }).ok).toBe(false);
    expect(validateSettings({ snapshotDiskLimitMb: -1 }).ok).toBe(false);
    expect(validateSettings({ maxTokens: 0 }).ok).toBe(false);
  });

  it("NaN / Infinity 被拒绝", () => {
    expect(validateSettings({ temperature: Number.NaN }).ok).toBe(false);
    expect(validateSettings({ maxTokens: Number.POSITIVE_INFINITY }).ok).toBe(false);
  });

  it("显式 undefined 视为缺失，不报错", () => {
    const result = validateSettings({ model: undefined, maxTokens: undefined });
    expect(result.ok).toBe(true);
  });
});

describe("resolveProviderCapability", () => {
  it("没有探测结果时原样返回声明值（副本）", () => {
    const declared = makeCapability();
    const merged = resolveProviderCapability(declared);
    expect(merged).toEqual(declared);
    expect(merged).not.toBe(declared);
  });

  it("探测结果覆盖声明值，并把来源标为 probed", () => {
    const declared = makeCapability();
    const merged = resolveProviderCapability(declared, {
      functionCalling: true,
      strictToolSchema: true,
      verifiedAt: "2026-12-02T00:00:00Z",
    });
    expect(merged.functionCalling).toBe(true);
    expect(merged.strictToolSchema).toBe(true);
    expect(merged.source).toBe("probed");
    expect(merged.verifiedAt).toBe("2026-12-02T00:00:00Z");
    expect(merged.streaming).toBe(true);
  });

  it("用户手动覆盖优先于探测结果（整份档案不被探测改写）", () => {
    const declared = makeCapability({ source: "user-override", functionCalling: true });
    const merged = resolveProviderCapability(declared, { functionCalling: false, streaming: false });
    // 档案来源是 user-override 时，无法区分用户改了哪些字段，
    // 因此整份能力字段都以用户为准，探测结果只用来刷新 verifiedAt。
    expect(merged.functionCalling).toBe(true);
    expect(merged.streaming).toBe(true);
    expect(merged.source).toBe("user-override");
  });

  it("不覆盖 providerId / model 等身份字段", () => {
    const declared = makeCapability();
    const merged = resolveProviderCapability(declared, { providerId: "hijack", model: "hijack" } as never);
    expect(merged.providerId).toBe("p1");
    expect(merged.model).toBe("m1");
    expect(merged.source).toBe("declared"); // 没有可应用的能力字段时不改来源
  });

  it("输出上限超过上下文窗口时收敛", () => {
    const merged = resolveProviderCapability(makeCapability(), { contextWindow: 4096, maxOutputTokens: 8192 });
    expect(merged.maxOutputTokens).toBe(4096);
  });

  it("contextWindow 为 0 时不做收敛", () => {
    const merged = resolveProviderCapability(makeCapability({ maxOutputTokens: 8192 }), { contextWindow: 0 });
    expect(merged.maxOutputTokens).toBe(8192);
  });
});
