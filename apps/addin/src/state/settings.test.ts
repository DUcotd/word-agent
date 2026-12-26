import { describe, expect, it } from "vitest";
import { DEFAULT_SETTINGS, validateSettings } from "../state/settings.js";

describe("validateSettings", () => {
  it("接受默认设置", () => {
    const result = validateSettings(DEFAULT_SETTINGS);
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.value).toEqual(DEFAULT_SETTINGS);
  });

  it("拒绝非对象", () => {
    expect(validateSettings(null).ok).toBe(false);
    expect(validateSettings("x").ok).toBe(false);
  });

  it("temperature 超范围时钳制到 0..2", () => {
    const high = validateSettings({ ...DEFAULT_SETTINGS, temperature: 5 });
    expect(high.ok && high.value.temperature).toBe(2);
    const low = validateSettings({ ...DEFAULT_SETTINGS, temperature: -1 });
    expect(low.ok && low.value.temperature).toBe(0);
  });

  it("maxTokens 钳制到 1..200000", () => {
    const result = validateSettings({ ...DEFAULT_SETTINGS, maxTokens: 0 });
    expect(result.ok && result.value.maxTokens).toBe(1);
  });

  it("已移除的本地快照字段被忽略，不会留在结果里假装生效", () => {
    /*
     * 保留天数与磁盘上限属于 Gateway（它有文件系统），任务窗格改不了。
     * 这两个字段之前留在 Settings 里，用户改了以为生效，实际一切照 Gateway 默认走。
     * 现在解析时直接丢弃——旧版本存下来的 localStorage 也会被静默清理。
     */
    const legacy = validateSettings({
      ...DEFAULT_SETTINGS,
      snapshotRetentionDays: 90,
      snapshotDiskLimitMb: 1,
    } as never);
    expect(legacy.ok).toBe(true);
    expect(legacy.ok && "snapshotRetentionDays" in legacy.value).toBe(false);
    expect(legacy.ok && "snapshotDiskLimitMb" in legacy.value).toBe(false);
  });

  it("非法 model 返回错误而不是静默接受", () => {
    const result = validateSettings({ ...DEFAULT_SETTINGS, model: "" });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.errors.join()).toContain("model");
  });

  it("旧版本的三模式开关被忽略（不是设置项，也不写回）", () => {
    for (const legacyMode of ["hacker", "agent", "ask"]) {
      const result = validateSettings({ ...DEFAULT_SETTINGS, runModeDefault: legacyMode });
      expect(result.ok).toBe(true);
      expect(result.ok && "runModeDefault" in result.value).toBe(false);
    }
  });

  it("locale 只接受 zh-CN / en-US", () => {
    const result = validateSettings({ ...DEFAULT_SETTINGS, locale: "fr-FR" });
    expect(result.ok && result.value.locale).toBe("zh-CN");
  });
});
