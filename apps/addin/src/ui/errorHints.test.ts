import { describe, expect, it } from "vitest";
import { errorHintKeyOf } from "./errorHints.js";
import { zhCN } from "../i18n/zh-CN.js";
import { enUS } from "../i18n/en-US.js";

/**
 * 错误提示的价值全在"能照着做"。
 *
 * 两条硬约束：
 * 1. 每个已知错误码都要有一条能执行的建议——否则用户看到一条技术错误就卡住；
 * 2. 建议必须在**两种语言**里都存在——英文用户看到裸 key 比看到错误本身更糟。
 */

/** Gateway 与工具层实际会产生的错误码（见 apps/gateway/src/errors.ts 与 protocol）。 */
const KNOWN_CODES = [
  "UpstreamUnauthorized",
  "UpstreamRateLimited",
  "UpstreamTimeout",
  "UpstreamUnavailable",
  "UpstreamInvalidResponse",
  "ProviderNotFound",
  "SecretMissing",
  "VendorConsentRequired",
  "RateLimited",
  "RequestTimeout",
  "NetworkError",
  "Unauthorized",
  "DocumentChanged",
  "DocumentReadOnly",
  "ProtectedRegion",
  "PolicyDenied",
  "CapabilityMissing",
  "TargetNotFound",
  "AmbiguousAnchor",
  "SchemaValidation",
  "UnknownResult",
  "ClientError",
];

describe("错误码覆盖", () => {
  it("所有常见错误码都有处置建议", () => {
    const missing = KNOWN_CODES.filter((code) => errorHintKeyOf(code) === null);
    expect(missing).toEqual([]);
  });

  it("未知错误码返回 null（不编造建议）", () => {
    expect(errorHintKeyOf("SomethingNobodyDefined")).toBeNull();
    expect(errorHintKeyOf("")).toBeNull();
    expect(errorHintKeyOf(null)).toBeNull();
    expect(errorHintKeyOf(undefined)).toBeNull();
  });

  it("返回的是 i18n key，不是句子本身", () => {
    // 返回句子会绕过 i18n，英文用户永远看到中文。
    expect(errorHintKeyOf("NetworkError")).toBe("err.NetworkError");
  });
});

describe("两种语言都齐全", () => {
  it("每个 err.* 在中文里存在", () => {
    for (const code of KNOWN_CODES) {
      expect(Object.prototype.hasOwnProperty.call(zhCN, `err.${code}`), code).toBe(true);
    }
  });

  it("每个 err.* 在英文里存在（缺失会回退成中文）", () => {
    for (const code of KNOWN_CODES) {
      expect(Object.prototype.hasOwnProperty.call(enUS, `err.${code}`), code).toBe(true);
    }
  });

  it("建议不是空的，也不是错误码本身", () => {
    for (const code of KNOWN_CODES) {
      const zh = (zhCN as Record<string, string>)[`err.${code}`];
      const en = (enUS as Record<string, string>)[`err.${code}`];
      expect(zh?.trim().length ?? 0, code).toBeGreaterThan(10);
      expect(en?.trim().length ?? 0, code).toBeGreaterThan(10);
      expect(zh).not.toBe(code);
    }
  });
});

describe("建议的质量", () => {
  it("鉴权失败指向「设置」（这是唯一能改 Key 的地方）", () => {
    const text = (zhCN as Record<string, string>)["err.UpstreamUnauthorized"]!;
    expect(text).toContain("设置");
  });

  it("连不上 Gateway 时给出启动命令", () => {
    const text = (zhCN as Record<string, string>)["err.NetworkError"]!;
    expect(text).toMatch(/pnpm dev|Start-Dev/);
  });

  it("文档变了时告诉用户重新描述需求，而不是让他自己找原因", () => {
    const text = (zhCN as Record<string, string>)["err.DocumentChanged"]!;
    expect(text).toContain("重新描述");
  });
});
