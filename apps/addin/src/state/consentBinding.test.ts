import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { isConsentValidFor, DEFAULT_SETTINGS, validateSettings, type Settings } from "./settings.js";

/**
 * 数据外发授权必须**绑定目的地**。
 *
 * 之前 `vendorConsent` 是代码里硬编码的 true：用户从未确认过任何地址，
 * 而网关看到的是一份"已授权"的请求。现在只有用户为**当前地址**确认过才放行；
 * 服务地址一变，旧的同意自动失效。
 */

const here = dirname(fileURLToPath(import.meta.url));

function settings(overrides: Partial<Settings> = {}): Settings {
  return { ...DEFAULT_SETTINGS, ...overrides };
}

describe("isConsentValidFor", () => {
  it("从未确认过时无效（默认值就是空字符串）", () => {
    expect(DEFAULT_SETTINGS.vendorConsentTarget).toBe("");
    expect(isConsentValidFor(settings(), "https://api.example.com/v1")).toBe(false);
  });

  it("确认过同一地址时有效", () => {
    const s = settings({ vendorConsentTarget: "https://api.example.com/v1" });
    expect(isConsentValidFor(s, "https://api.example.com/v1")).toBe(true);
  });

  it("大小写、末尾斜杠、默认端口的写法差异不影响判定", () => {
    const s = settings({ vendorConsentTarget: "https://API.example.com/v1/" });
    expect(isConsentValidFor(s, "https://api.example.com/v1")).toBe(true);
  });

  it("地址变了就失效（旧同意不能跟着走）", () => {
    const s = settings({ vendorConsentTarget: "https://api.example.com/v1" });
    expect(isConsentValidFor(s, "https://other.example.com/v1")).toBe(false);
  });

  it("Provider 地址未知时按未确认处理（失败关闭）", () => {
    const s = settings({ vendorConsentTarget: "https://api.example.com/v1" });
    expect(isConsentValidFor(s, null)).toBe(false);
    expect(isConsentValidFor(s, "")).toBe(false);
  });
});

describe("设置校验", () => {
  it("vendorConsentTarget 会被保存并去空白", () => {
    const result = validateSettings({ vendorConsentTarget: "  https://api.example.com/v1  " });
    expect(result.ok).toBe(true);
    expect(result.ok ? result.value.vendorConsentTarget : null).toBe("https://api.example.com/v1");
  });

  it("旧版本设置（没有该字段）回落到空，即「未确认」", () => {
    const result = validateSettings({});
    expect(result.ok).toBe(true);
    expect(result.ok ? result.value.vendorConsentTarget : null).toBe("");
  });
});

describe("外发授权不再由代码自动填写", () => {
  const source = readFileSync(resolve(here, "../agent/agentClient.ts"), "utf8");

  it("agentClient 里不存在硬编码的 vendorConsent: true", () => {
    // 这是"授权由代码自动填写"这个问题的直接守卫：
    // 只要有人再写回 vendorConsent: true，这条就会失败。
    expect(source).not.toMatch(/vendorConsent:\s*true\s*,?\s*$/m);
  });

  it("只有拿到用户确认的目的地时才发送授权", () => {
    expect(source).toMatch(/vendorConsentTarget/);
    expect(source).toMatch(/options\.vendorConsentTarget/);
  });
});
