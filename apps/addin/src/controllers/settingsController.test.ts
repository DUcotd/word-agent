import { afterEach, describe, expect, it, vi } from "vitest";
import {
  defaultSettingsAdapters,
  resolveSettingsAdapters,
  validateProviderDraft,
  type ProviderDraft,
} from "./settingsController.js";
import { t, setLocale } from "../i18n/index.js";
import { DEFAULT_SETTINGS } from "../state/settings.js";

/*
 * 设置控制器纯逻辑与默认适配器测试。
 *
 * DOM 测试用假适配器驱动界面；这里补上真实默认适配器里移动过的两段逻辑：
 * 模型服务草稿校验（纯函数）与快照统计的 fetch 解析/错误归一化。
 */

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
  setLocale("zh-CN");
});

function draft(overrides: Partial<ProviderDraft> = {}): ProviderDraft {
  return { id: "sheapi", label: "", baseUrl: "https://api.example.com/v1", model: "deepseek-v4-pro", apiKey: "sk-key", ...overrides };
}

describe("validateProviderDraft", () => {
  const okContext = { registeredProviderIds: ["existing"], hasGatewayToken: true };

  it("去空白并把空 label 回落到 id；返回值只含注册所需字段", () => {
    const result = validateProviderDraft(
      draft({ id: "  newsvc  ", label: "  ", baseUrl: "  https://new.example.com/v1  ", model: "  model-x  ", apiKey: "  sk-secret  " }),
      okContext,
    );
    expect(result).toEqual({
      ok: true,
      providerId: "newsvc",
      model: "model-x",
      input: {
        id: "newsvc",
        label: "newsvc",
        baseUrl: "https://new.example.com/v1",
        model: "model-x",
        apiKey: "sk-secret",
      },
    });
  });

  it("保留显式 label", () => {
    const result = validateProviderDraft(draft({ label: "  My Service  " }), okContext);
    expect(result.ok && result.input.label).toBe("My Service");
  });

  it.each(["", "bad id!", "-leading", "has.dot", "中文"])("非法 Provider ID 被拦截：%j", (id) => {
    const result = validateProviderDraft(draft({ id }), okContext);
    expect(result).toEqual({ ok: false, errorKey: "settings.invalidProviderId" });
  });

  it.each(["", "ftp://example.com/v1", "api.example.com/v1", "ws://example.com"])("非法服务地址被拦截：%j", (baseUrl) => {
    const result = validateProviderDraft(draft({ baseUrl }), okContext);
    expect(result).toEqual({ ok: false, errorKey: "settings.invalidBaseUrl" });
  });

  it("http 与 https 都接受", () => {
    expect(validateProviderDraft(draft({ baseUrl: "http://127.0.0.1:11434/v1" }), okContext).ok).toBe(true);
    expect(validateProviderDraft(draft({ baseUrl: "HTTPS://API.EXAMPLE.COM/v1" }), okContext).ok).toBe(true);
    expect(validateProviderDraft(draft({ baseUrl: "https://api.example.com/v1" }), okContext).ok).toBe(true);
  });

  it("模型名为空被拦截（仅空白也算空）", () => {
    expect(validateProviderDraft(draft({ model: "   " }), okContext)).toEqual({ ok: false, errorKey: "settings.invalidModel" });
  });

  it("未注册服务必须填 API Key；已注册服务留空表示不改密钥", () => {
    expect(validateProviderDraft(draft({ id: "newsvc", apiKey: "  " }), okContext)).toEqual({
      ok: false,
      errorKey: "settings.apiKeyRequired",
    });
    const existing = validateProviderDraft(draft({ id: "existing", apiKey: "" }), okContext);
    expect(existing.ok).toBe(true);
    expect(existing.ok && existing.input.apiKey).toBe("");
  });

  it("缺少 Gateway Token 时拦截（在 API Key 校验之后），并保持原校验顺序", () => {
    const noToken = { ...okContext, hasGatewayToken: false };
    expect(validateProviderDraft(draft({ id: "newsvc", apiKey: "" }), noToken)).toEqual({
      ok: false,
      errorKey: "settings.apiKeyRequired",
    });
    expect(validateProviderDraft(draft({ id: "newsvc", apiKey: "sk-x" }), noToken)).toEqual({
      ok: false,
      errorKey: "settings.needGatewayToken",
    });
    expect(validateProviderDraft(draft({ id: "existing", apiKey: "" }), noToken)).toEqual({
      ok: false,
      errorKey: "settings.needGatewayToken",
    });
  });
});

describe("resolveSettingsAdapters", () => {
  it("只覆盖指定端口，其他端口（含 tokens/persist 子项）保持默认实现", () => {
    const probeGateway = vi.fn(async () => true);
    const tokens = { loadGatewayToken: () => "custom-token" };
    const resolved = resolveSettingsAdapters({ probeGateway, tokens });
    expect(resolved.probeGateway).toBe(probeGateway);
    expect(resolved.probeBridge).toBe(defaultSettingsAdapters.probeBridge);
    expect(resolved.saveProvider).toBe(defaultSettingsAdapters.saveProvider);
    expect(resolved.tokens.loadGatewayToken).toBe(tokens.loadGatewayToken);
    expect(resolved.tokens.loadBridgeUrl).toBe(defaultSettingsAdapters.tokens.loadBridgeUrl);
    expect(resolved.persist.saveSettings).toBe(defaultSettingsAdapters.persist.saveSettings);
    expect(resolved.applyLocale).toBe(defaultSettingsAdapters.applyLocale);
  });
});

describe("defaultSettingsAdapters.probeSnapshots", () => {
  it("缺少 Gateway Token 时直接给出错误文案，不发请求", async () => {
    const fetchMock = vi.fn();
    vi.stubGlobal("fetch", fetchMock);
    expect(await defaultSettingsAdapters.probeSnapshots({ baseUrl: "http://127.0.0.1:5178", token: "  " })).toEqual({
      error: t("settings.needGatewayToken"),
    });
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("成功时返回 stats，并把地址/token 正确带入请求", async () => {
    const stats = { count: 3, totalBytes: 1024, limitBytes: 2048, retentionDays: 5 };
    const fetchMock = vi.fn(async () => Response.json({ stats }));
    vi.stubGlobal("fetch", fetchMock);
    const result = await defaultSettingsAdapters.probeSnapshots({ baseUrl: "http://127.0.0.1:5178/", token: "  gw-token  " });
    expect(result).toEqual(stats);
    expect(fetchMock).toHaveBeenCalledTimes(1);
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe("http://127.0.0.1:5178/v1/snapshots/stats");
    expect(init.method ?? "GET").toBe("GET");
    expect((init.headers as Record<string, string>)["X-WAI-Token"]).toBe("gw-token");
  });

  it("HTTP 非 2xx 归一化为 settings.snapshotHttp 文案", async () => {
    vi.stubGlobal("fetch", vi.fn(async () => new Response("nope", { status: 503 })));
    expect(await defaultSettingsAdapters.probeSnapshots({ baseUrl: "http://127.0.0.1:5178", token: "gw-token" })).toEqual({
      error: t("settings.snapshotHttp", { status: 503 }),
    });
  });

  it("网络错误归一化为 settings.snapshotReadFailed 文案（不抛出）", async () => {
    vi.stubGlobal("fetch", vi.fn(async () => {
      throw new Error("connect ECONNREFUSED");
    }));
    expect(await defaultSettingsAdapters.probeSnapshots({ baseUrl: "http://127.0.0.1:5178", token: "gw-token" })).toEqual({
      error: t("settings.snapshotReadFailed", { message: "connect ECONNREFUSED" }),
    });
  });

  it("tokens/persist 默认实现读写真实浏览器存储接口（此处仅确认导出函数存在且挂载正确）", () => {
    expect(defaultSettingsAdapters.tokens.loadBridgeUrl).toBeTypeOf("function");
    expect(defaultSettingsAdapters.tokens.loadPdfToken).toBeTypeOf("function");
    expect(defaultSettingsAdapters.persist.saveSettings).toBeTypeOf("function");
    expect(defaultSettingsAdapters.persist.savePdfToken).toBeTypeOf("function");
    expect(defaultSettingsAdapters.applyLocale).toBeTypeOf("function");
    // 默认设置结构仍由 state/settings 提供，这里只确认常量存在且包含 vendorConsentTarget 字段。
    expect(DEFAULT_SETTINGS.vendorConsentTarget).toBe("");
  });
});
