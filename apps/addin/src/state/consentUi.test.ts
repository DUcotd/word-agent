import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 外发确认必须**真的能点**。
 *
 * 背景：ChatPanel 在发出请求前检查 isConsentValidFor()，未确认就抛
 * VendorConsentRequired，文案是"请在设置里确认后重试"。
 * 但设置面板当时只把 consentTarget / consentConfirmed 算了出来，
 * 从来没渲染任何能写入 vendorConsentTarget 的控件——
 * 于是远程模型永远发不出去，用户看到的是一句指向空处的指引。
 *
 * 这类 bug 不会让 tsc 报错（tsconfig 未开 noUnusedLocals），
 * 也不会让任何既有测试失败，只能靠静态守卫盯着。
 */

const here = dirname(fileURLToPath(import.meta.url));
const settingsPanel = readFileSync(resolve(here, "../ui/SettingsPanel.tsx"), "utf8");
const chatPanel = readFileSync(resolve(here, "../ui/ChatPanel.tsx"), "utf8");

describe("外发确认 UI 存在且可写入", () => {
  it("设置面板渲染了确认文案", () => {
    expect(settingsPanel).toContain("settings.consentNeeded");
    expect(settingsPanel).toContain("settings.consentConfirm");
  });

  it("确认按钮会写入 vendorConsentTarget", () => {
    // 光有按钮不够：必须真的把它 dispatch 进 settings，否则 isConsentValidFor 永远 false。
    expect(settingsPanel).toMatch(/vendorConsentTarget:\s*consentTarget/);
  });

  it("聊天面板的拦截文案与设置面板的入口对应", () => {
    expect(chatPanel).toContain("chat.consentNeeded");
  });

  it("只对远程 Provider 显示确认条（本地模型不该被要求确认）", () => {
    expect(settingsPanel).toMatch(/!selectedProvider\.isLocal/);
  });
});

describe("侧栏不替网关决定 isLocal", () => {
  const client = readFileSync(resolve(here, "../gateway/client.ts"), "utf8");

  it("不再无条件发送 isLocal: false", () => {
    // 回归守卫：这条曾经让 127.0.0.1 的本地模型被判定为远程。
    expect(client).not.toMatch(/isLocal:\s*input\.isLocal\s*\?\?\s*false/);
  });

  it("仅在用户显式声明 true 时才传 isLocal", () => {
    expect(client).toMatch(/input\.isLocal === true/);
  });
});
