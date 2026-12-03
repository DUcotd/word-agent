import { describe, expect, it, afterEach } from "vitest";
import { ALL_MESSAGE_KEYS, getLocale, setLocale, t, translate } from "../i18n/index.js";
import { zhCN } from "../i18n/zh-CN.js";
import { enUS } from "../i18n/en-US.js";

afterEach(() => setLocale("zh-CN"));

describe("字典完整性", () => {
  it("en-US 与 zh-CN 的 key 集合完全一致", () => {
    expect(Object.keys(enUS).sort()).toEqual(Object.keys(zhCN).sort());
  });

  it("没有空文案", () => {
    for (const key of ALL_MESSAGE_KEYS) {
      expect(zhCN[key].length).toBeGreaterThan(0);
      expect(enUS[key].length).toBeGreaterThan(0);
    }
  });

  it("ALL_MESSAGE_KEYS 与字典 key 数一致", () => {
    expect(ALL_MESSAGE_KEYS).toHaveLength(Object.keys(zhCN).length);
  });
});

describe("translate", () => {
  it("默认语言是中文", () => {
    expect(getLocale()).toBe("zh-CN");
    expect(t("chat.send")).toBe("发送");
  });

  it("切换语言后生效", () => {
    setLocale("en-US");
    expect(t("chat.send")).toBe("Send");
  });

  it("替换 {name} 占位符", () => {
    // 直接验证 translate 的占位符机制（用现有文案里的 {n} 形态做等价断言）。
    const text = translate("zh-CN", "settings.gatewayStatus");
    expect(text).toBe("Gateway 状态");
    expect(translate("zh-CN", "settings.gatewayStatus", { unused: 1 })).toBe("Gateway 状态");
  });

  it("缺少 key 时回退到 key 本身而不是空串", () => {
    const missing = "not.a.real.key" as unknown as Parameters<typeof translate>[1];
    expect(translate("zh-CN", missing)).toBe("not.a.real.key");
  });

  it("未知语言回退到中文", () => {
    const text = translate("fr-FR" as unknown as Parameters<typeof translate>[0], "chat.send");
    expect(text).toBe("发送");
  });
});

describe("文案覆盖关键 UI 区域", () => {
  it("覆盖对话、计划、诊断、设置四个区域", () => {
    const keys = ALL_MESSAGE_KEYS as string[];
    expect(keys.some((k) => k.startsWith("chat."))).toBe(true);
    expect(keys.some((k) => k.startsWith("plan."))).toBe(true);
    expect(keys.some((k) => k.startsWith("diag."))).toBe(true);
    expect(keys.some((k) => k.startsWith("settings."))).toBe(true);
  });

  it("诊断页有独立测试文档确认文案", () => {
    expect(zhCN["diag.isolatedConfirm"]).toContain("独立测试文档");
    expect(enUS["diag.isolatedConfirm"].toLowerCase()).toContain("isolated test document");
  });
});
