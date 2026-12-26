// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import React from "react";
import { cleanup, render, screen, waitFor, within } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { AppStoreProvider, INITIAL_STATE, selectSettings, useAppSelector, type AppState } from "../state/store.js";
import { DEFAULT_SETTINGS, STORAGE_KEYS, type Settings } from "../state/settings.js";
import { getLocale, setLocale } from "../i18n/index.js";
import type { GatewayProvider } from "../gateway/client.js";
import { SettingsPanel } from "./SettingsPanel.js";
import type { SettingsAdapterOverrides } from "../controllers/settingsController.js";

/*
 * 设置面板 DOM 行为测试。
 *
 * 面板与真实 settingsController 一起渲染；只有网络探活/模型服务/Gateway 客户端被
 * 适配器替换成假实现，设置校验、token 落盘、语言切换、store 同步都走真实代码。
 * 由此验证的不只是"文案在不在"，而是"点了之后到底调了哪个端口、写了什么、界面怎么变"。
 */

// Fluent MessageBar 挂载时会用 ResizeObserver；jsdom 没有，补一个最小桩。
if (typeof globalThis.ResizeObserver === "undefined") {
  class ResizeObserverStub {
    observe(): void {}
    unobserve(): void {}
    disconnect(): void {}
  }
  (globalThis as unknown as { ResizeObserver: typeof ResizeObserverStub }).ResizeObserver = ResizeObserverStub;
}

afterEach(() => {
  cleanup();
  setLocale("zh-CN");
  vi.restoreAllMocks();
  window.localStorage.clear();
  window.sessionStorage.clear();
});

const SHEAPI: GatewayProvider = {
  id: "sheapi",
  label: "SheAPI",
  model: "deepseek-v4-pro",
  baseUrl: "https://api.example.com/v1",
  enabled: true,
  isLocal: false,
};

const LOCAL: GatewayProvider = {
  id: "local",
  label: "Local",
  model: "llama3",
  baseUrl: "http://127.0.0.1:11434/v1",
  enabled: true,
  isLocal: true,
};

const DISABLED: GatewayProvider = {
  id: "disabled",
  label: "Disabled",
  model: "old-model",
  baseUrl: "https://old.example.com/v1",
  enabled: false,
  isLocal: false,
};

function StoreProbe(): React.ReactElement {
  const settings = useAppSelector(selectSettings);
  return <output data-testid="store-settings">{JSON.stringify(settings)}</output>;
}

function makeState(overrides: Partial<Settings> = {}): AppState {
  return { ...INITIAL_STATE, settings: { ...DEFAULT_SETTINGS, ...overrides } };
}

const DEFAULT_TOKENS = {
  loadGatewayToken: () => "gw-token",
  loadBridgeUrl: () => "http://127.0.0.1:5181",
  loadBridgeToken: () => "bridge-token",
  loadPdfUrl: () => "http://127.0.0.1:5180",
  loadPdfToken: () => "pdf-token",
};

const SNAPSHOT_STATS = { count: 2, totalBytes: 12 * 1024 * 1024, limitBytes: 200 * 1024 * 1024, retentionDays: 7 };

function makeAdapters(overrides: SettingsAdapterOverrides = {}): SettingsAdapterOverrides {
  return {
    probeGateway: vi.fn(async () => true),
    probeBridge: vi.fn(async () => true),
    probePdf: vi.fn(async () => true),
    probeSnapshots: vi.fn(async () => SNAPSHOT_STATS),
    listProviders: vi.fn(async () => [SHEAPI, LOCAL]),
    saveProvider: vi.fn(async () => ({ ok: true, message: "", capability: null, provider: null })),
    tokens: DEFAULT_TOKENS,
    ...overrides,
  };
}

function renderPanel(
  adapters: SettingsAdapterOverrides,
  options: { state?: AppState; openGateway?: boolean } = {},
) {
  const state = options.state ?? makeState();
  return render(
    <AppStoreProvider initialState={state}>
      <SettingsPanel adapters={adapters} openGateway={options.openGateway} />
      <StoreProbe />
    </AppStoreProvider>,
  );
}

function storeSettings(): Settings {
  return JSON.parse(screen.getByTestId("store-settings").textContent ?? "null") as Settings;
}

function storedSettings(): Settings | null {
  const raw = window.localStorage.getItem(STORAGE_KEYS.settings);
  return raw ? (JSON.parse(raw) as Settings) : null;
}

function allStoredValues(): string {
  const local = Object.keys(window.localStorage).map((key) => window.localStorage.getItem(key) ?? "");
  return local.join("\n");
}

function providerSelect(): HTMLSelectElement {
  return screen.getAllByRole("combobox")[0] as HTMLSelectElement;
}

function localeSelect(): HTMLSelectElement {
  // 高级设置展开后，页面上第二个 select 是语言选择（第一个是模型选择器）。
  return screen.getAllByRole("combobox")[1] as HTMLSelectElement;
}

async function expandAdvanced(user: ReturnType<typeof userEvent.setup>): Promise<void> {
  if (!screen.queryByLabelText("Gateway 地址")) {
    await user.click(screen.getByRole("button", { name: "高级设置" }));
  }
  await screen.findByLabelText("Gateway 地址");
}

async function expandServices(user: ReturnType<typeof userEvent.setup>): Promise<void> {
  if (!screen.queryByLabelText("Word Bridge 地址")) {
    await user.click(screen.getByRole("button", { name: "本地增强服务（可选）" }));
  }
  await screen.findByLabelText("Word Bridge 地址");
}

function recheckButtonFor(statusText: RegExp): HTMLElement {
  const badge = screen.getByText(statusText);
  return within(badge.parentElement as HTMLElement).getByRole("button", { name: "重新检测" });
}

async function replaceValue(user: ReturnType<typeof userEvent.setup>, label: string | RegExp, value: string): Promise<void> {
  const input = screen.getByLabelText(label) as HTMLInputElement;
  await user.clear(input);
  if (value.length > 0) await user.type(input, value);
}

async function fillModelService(
  user: ReturnType<typeof userEvent.setup>,
  values: { id?: string; baseUrl?: string; model?: string; apiKey?: string },
): Promise<void> {
  if (values.id !== undefined) await replaceValue(user, "服务标识（Provider ID）", values.id);
  if (values.baseUrl !== undefined) await replaceValue(user, "服务地址（Base URL）", values.baseUrl);
  if (values.model !== undefined) await replaceValue(user, "模型名", values.model);
  if (values.apiKey !== undefined) await replaceValue(user, "API Key", values.apiKey);
}

describe("SettingsPanel 渲染与探活", () => {
  it("渲染模型列表/占位项，并用当前草稿与本地 token 各探活一次", async () => {
    const adapters = makeAdapters({
      probePdf: vi.fn(async () => false),
      listProviders: vi.fn(async () => [SHEAPI, LOCAL, DISABLED]),
    });
    renderPanel(adapters);

    expect(screen.getByText("设置")).toBeTruthy();
    await waitFor(() => {
      expect(adapters.probeGateway).toHaveBeenCalledWith({ baseUrl: "http://127.0.0.1:5178", token: "gw-token" });
      expect(adapters.probeSnapshots).toHaveBeenCalledWith({ baseUrl: "http://127.0.0.1:5178", token: "gw-token" });
      expect(adapters.listProviders).toHaveBeenCalledWith({ baseUrl: "http://127.0.0.1:5178", token: "gw-token" });
      expect(adapters.probeBridge).toHaveBeenCalledWith({ baseUrl: "http://127.0.0.1:5181", token: "bridge-token" });
      expect(adapters.probePdf).toHaveBeenCalledWith({ baseUrl: "http://127.0.0.1:5180", token: "pdf-token" });
    });
    expect(adapters.probeGateway).toHaveBeenCalledTimes(1);
    expect(adapters.probeBridge).toHaveBeenCalledTimes(1);
    expect(adapters.probePdf).toHaveBeenCalledTimes(1);
    expect(adapters.probeSnapshots).toHaveBeenCalledTimes(1);
    expect(adapters.listProviders).toHaveBeenCalledTimes(1);

    // 模型选择器：占位项 + 已注册条目 + 添加新模型；禁用的条目保持 disabled。
    await waitFor(() => expect(screen.getByRole("option", { name: "SheAPI · deepseek-v4-pro" })).toBeTruthy());
    expect(screen.getByRole("option", { name: "（未选择）" })).toBeTruthy();
    expect(screen.getByRole("option", { name: "Local · llama3" })).toBeTruthy();
    expect(screen.getByRole("option", { name: "＋ 添加新的模型…" })).toBeTruthy();
    expect((screen.getByRole("option", { name: "Disabled · old-model" }) as HTMLOptionElement).disabled).toBe(true);
    // 设置里的 openai-compatible 不在已注册列表里 → 回到占位项，不误回显。
    expect(providerSelect().value).toBe("");
    expect(screen.getByRole("button", { name: "修改这个模型的地址或密钥" })).toBeTruthy();

    // 折叠状态下高级设置内容不渲染（保持原有信息层级）。
    expect(screen.queryByLabelText("Gateway 地址")).toBeNull();
    const user = userEvent.setup();
    await expandAdvanced(user);
    expect((screen.getByLabelText("Gateway 地址") as HTMLInputElement).value).toBe("http://127.0.0.1:5178");
    expect((screen.getByLabelText("Gateway Token") as HTMLInputElement).value).toBe("gw-token");
    expect((screen.getByLabelText("最大 Token") as HTMLInputElement).value).toBe("8192");
    // 折叠区没有把温度滑块删掉：高级模型参数仍然保留。
    expect(screen.getByRole("slider")).toBeTruthy();
    await waitFor(() => expect(screen.getByText(/Gateway 状态/).textContent).toContain("可用"));
    // 快照占用只读展示 Gateway 返回的统计。
    expect(screen.getByText("2 份 · 12.0 MB / 200 MB · 保留 7 天")).toBeTruthy();

    await expandServices(user);
    await waitFor(() => expect(screen.getByText(/Bridge 状态/).textContent).toContain("可用"));
    await waitFor(() => expect(screen.getByText(/PDF Analyzer 状态/).textContent).toContain("不可用"));
    expect((screen.getByLabelText("Word Bridge 地址") as HTMLInputElement).value).toBe("http://127.0.0.1:5181");
    expect((screen.getByLabelText("PDF Analyzer Token") as HTMLInputElement).value).toBe("pdf-token");
  });

  it("openGateway 或缺少 Gateway Token 时默认展开高级设置", async () => {
    const withToken = makeAdapters();
    const first = renderPanel(withToken);
    await waitFor(() => expect(withToken.probeGateway).toHaveBeenCalled());
    expect(screen.queryByLabelText("Gateway 地址")).toBeNull();
    first.unmount();
    cleanup();

    renderPanel(makeAdapters(), { openGateway: true });
    expect(await screen.findByLabelText("Gateway 地址")).toBeTruthy();
    cleanup();

    // token 为空：首次连接场景，直接展开高级设置让用户先填 Gateway Token。
    await renderPanel(makeAdapters({ tokens: { ...DEFAULT_TOKENS, loadGatewayToken: () => "" } }));
    expect(await screen.findByLabelText("Gateway Token")).toBeTruthy();
  });

  it("重新检测会再次调用对应探针，并把最新结果反映到状态/快照占用", async () => {
    const probeGateway = vi.fn(async () => true);
    const probeBridge = vi.fn(async () => false);
    const probePdf = vi.fn(async () => false);
    const probeSnapshots = vi.fn(async (): Promise<{ count: number; totalBytes: number; limitBytes: number; retentionDays: number } | { error: string }> => ({ error: "Gateway 返回 HTTP 503" }));
    const adapters = makeAdapters({ probeGateway, probeBridge, probePdf, probeSnapshots });
    renderPanel(adapters);
    const user = userEvent.setup();

    await waitFor(() => expect(probeGateway).toHaveBeenCalledTimes(1));
    await expandAdvanced(user);
    await expandServices(user);
    await waitFor(() => expect(screen.getByText(/Gateway 状态/).textContent).toContain("可用"));
    await waitFor(() => expect(screen.getByText(/Bridge 状态/).textContent).toContain("不可用"));
    await waitFor(() => expect(screen.getByText(/PDF Analyzer 状态/).textContent).toContain("不可用"));
    expect(screen.getByText("Gateway 返回 HTTP 503")).toBeTruthy();
    expect(screen.getAllByRole("button", { name: "重新检测" })).toHaveLength(4);

    probeGateway.mockResolvedValueOnce(false);
    await user.click(recheckButtonFor(/Gateway 状态/));
    await waitFor(() => expect(probeGateway).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(screen.getByText(/Gateway 状态/).textContent).toContain("不可用"));

    probeSnapshots.mockResolvedValueOnce({ count: 1, totalBytes: 1024 * 1024, limitBytes: 100 * 1024 * 1024, retentionDays: 3 });
    await user.click(recheckButtonFor(/Gateway 返回 HTTP 503/));
    await waitFor(() => expect(probeSnapshots).toHaveBeenCalledTimes(2));
    expect(await screen.findByText("1 份 · 1.0 MB / 100 MB · 保留 3 天")).toBeTruthy();

    probeBridge.mockResolvedValueOnce(true);
    await user.click(recheckButtonFor(/Bridge 状态/));
    await waitFor(() => expect(probeBridge).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(screen.getByText(/Bridge 状态/).textContent).toContain("可用"));

    probePdf.mockResolvedValueOnce(true);
    await user.click(recheckButtonFor(/PDF Analyzer 状态/));
    await waitFor(() => expect(probePdf).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(screen.getByText(/PDF Analyzer 状态/).textContent).toContain("可用"));
  });
});

describe("SettingsPanel 保存设置", () => {
  it("保存设置：校验、归一化后落盘设置与全部 token、同步 store，并按新语言提示", async () => {
    const applyLocale = vi.fn((locale: Settings["locale"]) => setLocale(locale));
    const adapters = makeAdapters({ applyLocale });
    renderPanel(adapters);
    const user = userEvent.setup();
    await waitFor(() => expect(adapters.probeGateway).toHaveBeenCalled());
    await expandAdvanced(user);

    await replaceValue(user, "Gateway 地址", "  http://127.0.0.1:6000  ");
    // 数字输入框清空会立刻回退默认值（原有行为），所以用全选替换而不是先清空再逐字输入。
    const maxTokensInput = screen.getByLabelText("最大 Token") as HTMLInputElement;
    await user.click(maxTokensInput);
    await user.keyboard("{Control>}a{/Control}4096");
    expect(maxTokensInput.value).toBe("4096");
    await user.selectOptions(localeSelect(), "en-US");
    // 保存前只是草稿：不改 store / 存储 / 当前语言。
    expect(getLocale()).toBe("zh-CN");
    expect(storedSettings()).toBeNull();
    expect(storeSettings().gatewayUrl).toBe("http://127.0.0.1:5178");

    await user.click(screen.getByRole("button", { name: "保存" }));

    // 保存后按新语言（en-US）提示并重渲染标题。
    expect(await screen.findByText("Saved")).toBeTruthy();
    expect(screen.getByText("Settings")).toBeTruthy();
    expect(applyLocale).toHaveBeenCalledWith("en-US");
    expect(getLocale()).toBe("en-US");

    const expected: Settings = {
      ...DEFAULT_SETTINGS,
      gatewayUrl: "http://127.0.0.1:6000",
      maxTokens: 4096,
      locale: "en-US",
    };
    expect(storedSettings()).toEqual(expected);
    expect(storeSettings()).toEqual(expected);
    expect(window.localStorage.getItem(STORAGE_KEYS.gatewayToken)).toBe("gw-token");
    expect(window.localStorage.getItem(STORAGE_KEYS.bridgeUrl)).toBe("http://127.0.0.1:5181");
    expect(window.localStorage.getItem(STORAGE_KEYS.bridgeToken)).toBe("bridge-token");
    expect(window.localStorage.getItem(STORAGE_KEYS.pdfUrl)).toBe("http://127.0.0.1:5180");
    expect(window.localStorage.getItem(STORAGE_KEYS.pdfToken)).toBe("pdf-token");
  });

  it("非法设置（空 Gateway 地址）显示错误且不落盘、不写 token、不改 store", async () => {
    const adapters = makeAdapters();
    renderPanel(adapters);
    const user = userEvent.setup();
    await waitFor(() => expect(adapters.probeGateway).toHaveBeenCalled());
    await expandAdvanced(user);

    await replaceValue(user, "Gateway 地址", "");
    await user.click(screen.getByRole("button", { name: "保存" }));

    expect(await screen.findByText("设置不合法：gatewayUrl 必须是非空字符串")).toBeTruthy();
    expect(storedSettings()).toBeNull();
    expect(storeSettings().gatewayUrl).toBe("http://127.0.0.1:5178");
    for (const key of [STORAGE_KEYS.gatewayToken, STORAGE_KEYS.bridgeUrl, STORAGE_KEYS.bridgeToken, STORAGE_KEYS.pdfUrl, STORAGE_KEYS.pdfToken]) {
      expect(window.localStorage.getItem(key)).toBeNull();
    }
    expect(getLocale()).toBe("zh-CN");
  });
});

describe("SettingsPanel 模型选择与外发确认", () => {
  it("选择模型立即生效并持久化；远程模型需绑定目的地确认，切到本地模型后确认条消失", async () => {
    const adapters = makeAdapters();
    renderPanel(adapters, { state: makeState({ providerId: "sheapi", model: "deepseek-v4-pro" }) });
    const user = userEvent.setup();
    await waitFor(() => expect(providerSelect().value).toBe("sheapi"));

    // 远程 Provider：显示警告与确认按钮。
    expect(screen.getByText("远程模型会把文档内容发送到 https://api.example.com/v1，你还没有确认过这个地址。")).toBeTruthy();
    const consentButton = screen.getByRole("button", { name: "确认发送到 https://api.example.com/v1" });
    await user.click(consentButton);

    expect(await screen.findByText("已确认发送到 https://api.example.com/v1。地址变更后需要重新确认。")).toBeTruthy();
    expect(screen.queryByRole("button", { name: "确认发送到 https://api.example.com/v1" })).toBeNull();
    expect(storedSettings()?.vendorConsentTarget).toBe("https://api.example.com/v1");
    expect(storeSettings().vendorConsentTarget).toBe("https://api.example.com/v1");
    expect(screen.getByText("已确认。之后如果服务地址改变，需要重新确认。")).toBeTruthy();

    // 选择本地模型：立即持久化，且不涉及数据外发 → 确认条消失。
    await user.selectOptions(providerSelect(), "local");
    expect(await screen.findByText("已切换到 llama3")).toBeTruthy();
    expect(screen.queryByText(/远程模型会把文档内容发送到/)).toBeNull();
    expect(screen.queryByText(/已确认发送到/)).toBeNull();
    expect(storedSettings()).toMatchObject({ providerId: "local", model: "llama3", vendorConsentTarget: "https://api.example.com/v1" });
    expect(storeSettings()).toMatchObject({ providerId: "local", model: "llama3" });
    expect(providerSelect().value).toBe("local");

    // 切回远程：之前针对同一地址的确认仍然有效（重新确认无需再点）。
    await user.selectOptions(providerSelect(), "sheapi");
    expect(await screen.findByText("已切换到 deepseek-v4-pro")).toBeTruthy();
    expect(await screen.findByText("已确认发送到 https://api.example.com/v1。地址变更后需要重新确认。")).toBeTruthy();
    expect(screen.queryByRole("button", { name: "确认发送到 https://api.example.com/v1" })).toBeNull();
  });

  it("本地模型不显示外发确认条", async () => {
    const adapters = makeAdapters();
    renderPanel(adapters, { state: makeState({ providerId: "local", model: "llama3" }) });
    await waitFor(() => expect(providerSelect().value).toBe("local"));
    expect(screen.queryByText(/远程模型会把文档内容发送到/)).toBeNull();
    expect(screen.queryByText(/已确认发送到/)).toBeNull();
    expect(screen.queryByRole("button", { name: /确认发送到/ })).toBeNull();
  });

  it("选择「添加新的模型」展开空表单，取消后恢复选择器状态", async () => {
    const adapters = makeAdapters();
    renderPanel(adapters);
    const user = userEvent.setup();
    await waitFor(() => expect(screen.getByRole("option", { name: "SheAPI · deepseek-v4-pro" })).toBeTruthy());
    expect(screen.queryByLabelText("服务标识（Provider ID）")).toBeNull();

    await user.selectOptions(providerSelect(), "__new__");
    const idInput = (await screen.findByLabelText("服务标识（Provider ID）")) as HTMLInputElement;
    expect(idInput.value).toBe("");
    expect((screen.getByLabelText("服务地址（Base URL）") as HTMLInputElement).value).toBe("");
    expect((screen.getByLabelText("模型名") as HTMLInputElement).value).toBe("");
    const apiKeyInput = screen.getByLabelText("API Key") as HTMLInputElement;
    expect(apiKeyInput.value).toBe("");
    // 密钥输入框必须是密码类型，不能把用户填的 Key 明文显示在侧栏里。
    expect(apiKeyInput.type).toBe("password");
    // 已有已注册服务时出现「取消」。
    await user.click(screen.getByRole("button", { name: "取消" }));
    await waitFor(() => expect(screen.queryByLabelText("服务标识（Provider ID）")).toBeNull());
    expect(screen.getByRole("button", { name: "修改这个模型的地址或密钥" })).toBeTruthy();
    // 只切到「添加新的」不应改写设置。
    expect(storedSettings()).toBeNull();
  });
});

describe("SettingsPanel 模型服务表单校验", () => {
  it("依次拦截非法 Provider ID / 地址 / 空模型 / 缺 API Key / 缺 Gateway Token，缺 Token 时自动展开高级设置", async () => {
    const listProviders = vi.fn(async () => [] as GatewayProvider[]);
    const saveProvider = vi.fn(async () => ({ ok: true, message: "", capability: null, provider: null }));
    const adapters = makeAdapters({
      tokens: { ...DEFAULT_TOKENS, loadGatewayToken: () => "" },
      listProviders,
      saveProvider,
    });
    renderPanel(adapters);
    const user = userEvent.setup();
    await screen.findByRole("button", { name: "保存并测试" });
    // 无 Gateway Token → 高级设置默认展开。
    expect(await screen.findByLabelText("Gateway Token")).toBeTruthy();

    await user.click(screen.getByRole("button", { name: "保存并测试" }));
    expect(await screen.findByText("服务标识只允许字母、数字、下划线和短横线，且必须以字母或数字开头")).toBeTruthy();
    expect(saveProvider).not.toHaveBeenCalled();

    await fillModelService(user, { id: "bad id!" });
    await user.click(screen.getByRole("button", { name: "保存并测试" }));
    expect(screen.getByText("服务标识只允许字母、数字、下划线和短横线，且必须以字母或数字开头")).toBeTruthy();
    expect(saveProvider).not.toHaveBeenCalled();

    await fillModelService(user, { id: "my-svc", baseUrl: "ftp://example.com/v1" });
    await user.click(screen.getByRole("button", { name: "保存并测试" }));
    expect(await screen.findByText("服务地址必须是 http(s) 链接")).toBeTruthy();
    expect(saveProvider).not.toHaveBeenCalled();

    await fillModelService(user, { baseUrl: "https://api.example.com/v1" });
    await user.click(screen.getByRole("button", { name: "保存并测试" }));
    expect(await screen.findByText("模型名不能为空")).toBeTruthy();
    expect(saveProvider).not.toHaveBeenCalled();

    await fillModelService(user, { model: "model-x" });
    await user.click(screen.getByRole("button", { name: "保存并测试" }));
    expect(await screen.findByText("第一次配置必须填 API Key")).toBeTruthy();
    expect(saveProvider).not.toHaveBeenCalled();

    // 填了密钥但没填 Gateway Token：先收起高级设置，验证失败时会替用户重新展开。
    await fillModelService(user, { apiKey: "sk-should-not-leak" });
    await user.click(screen.getByRole("button", { name: "高级设置" }));
    await waitFor(() => expect(screen.queryByLabelText("Gateway Token")).toBeNull());
    await user.click(screen.getByRole("button", { name: "保存并测试" }));
    const needToken = await screen.findByText(/还差一步：展开下面的「高级设置」，把 Gateway Token 填上/);
    expect(needToken).toBeTruthy();
    expect(await screen.findByLabelText("Gateway Token")).toBeTruthy();
    expect(needToken.textContent).not.toContain("sk-should-not-leak");
    expect(saveProvider).not.toHaveBeenCalled();
    expect(storedSettings()).toBeNull();
  });

  it("填写有效模型服务并保存：调用 saveProvider（不落盘密钥）、对齐 providerId/model、收起表单并刷新列表", async () => {
    let saved = false;
    const MY_SERVICE: GatewayProvider = {
      id: "my-svc",
      label: "my-svc",
      model: "model-x",
      baseUrl: "https://api.example.com/v1",
      enabled: true,
      isLocal: false,
    };
    const listProviders = vi.fn(async () => (saved ? [SHEAPI, MY_SERVICE] : []));
    const saveProvider = vi.fn(async (input: { provider: { id: string; model: string } }) => {
      saved = true;
      return {
        ok: true,
        message: "",
        capability: { streaming: true, functionCalling: true, parallelToolCalls: false, source: "probe" },
        provider: { id: input.provider.id, model: input.provider.model, hasSecret: true },
      };
    });
    const adapters = makeAdapters({
      tokens: { ...DEFAULT_TOKENS, loadGatewayToken: () => "" },
      listProviders,
      saveProvider,
    });
    renderPanel(adapters);
    const user = userEvent.setup();
    await screen.findByRole("button", { name: "保存并测试" });

    await fillModelService(user, {
      id: " my-svc ",
      baseUrl: " https://api.example.com/v1 ",
      model: " model-x ",
      apiKey: " sk-live-secret ",
    });
    // 在高级设置里填上 Gateway Token（此前为空）。
    await replaceValue(user, "Gateway Token", " gw-live-token ");
    await waitFor(() => expect(listProviders).toHaveBeenCalledWith({ baseUrl: "http://127.0.0.1:5178", token: " gw-live-token " }));
    // 列表仍为空 → 表单保持展开，用户不会丢输入。
    expect(screen.getByRole("button", { name: "保存并测试" })).toBeTruthy();

    await user.click(screen.getByRole("button", { name: "保存并测试" }));

    expect(
      await screen.findByText("已保存：my-svc · model-x。上游探测：流式 ✓，工具调用 ✓"),
    ).toBeTruthy();
    expect(saveProvider).toHaveBeenCalledTimes(1);
    expect(saveProvider).toHaveBeenCalledWith({
      baseUrl: "http://127.0.0.1:5178",
      token: " gw-live-token ",
      provider: {
        id: "my-svc",
        label: "my-svc",
        baseUrl: "https://api.example.com/v1",
        model: "model-x",
        apiKey: "sk-live-secret",
      },
    });
    // 注册成功：表单收起，设置里的 providerId/model 一并对齐并持久化。
    await waitFor(() => expect(screen.queryByRole("button", { name: "保存并测试" })).toBeNull());
    expect(storedSettings()).toMatchObject({ providerId: "my-svc", model: "model-x" });
    expect(storeSettings()).toMatchObject({ providerId: "my-svc", model: "model-x" });
    // 新列表生效后选择器回显新模型。
    await waitFor(() => expect(providerSelect().value).toBe("my-svc"));
    expect(screen.getByRole("option", { name: "my-svc · model-x" })).toBeTruthy();
    // 密钥只在注册请求里经过内存：浏览器存储、错误/成功文案都不含它。
    expect(window.localStorage.getItem(STORAGE_KEYS.gatewayToken)).toBe(" gw-live-token ");
    expect(allStoredValues()).not.toContain("sk-live-secret");
    expect(document.body.textContent).not.toContain("sk-live-secret");
  });

  it("保存失败或适配器抛错：显示失败原因、保持表单可重试、不落盘、不回显密钥", async () => {
    const saveProvider = vi.fn(async () => ({ ok: false, message: "HTTP 400：invalid_api_key", capability: null, provider: null }));
    const adapters = makeAdapters({
      listProviders: vi.fn(async () => []),
      saveProvider,
    });
    renderPanel(adapters, { state: makeState({ gatewayUrl: "http://127.0.0.1:5178" }) });
    const user = userEvent.setup();
    await screen.findByRole("button", { name: "保存并测试" });

    await fillModelService(user, {
      id: "newsvc",
      baseUrl: "https://new.example.com/v1",
      model: "model-n",
      apiKey: "sk-bad-secret",
    });
    await user.click(screen.getByRole("button", { name: "保存并测试" }));

    const failure = await screen.findByText("保存失败：HTTP 400：invalid_api_key");
    expect(failure.textContent).not.toContain("sk-bad-secret");
    expect(saveProvider).toHaveBeenCalledTimes(1);
    expect(storedSettings()).toBeNull();
    expect(storeSettings()).toMatchObject({ providerId: "openai-compatible", model: "gpt-4o-mini" });
    expect(allStoredValues()).not.toContain("sk-bad-secret");
    // 失败后按钮恢复可点、表单仍保持展开。
    const retry = screen.getByRole("button", { name: "保存并测试" }) as HTMLButtonElement;
    expect(retry.disabled).toBe(false);
    expect(screen.getByLabelText("服务标识（Provider ID）")).toBeTruthy();
    expect(document.body.textContent).not.toContain("sk-bad-secret");

    // 适配器抛错（如网络层异常）同样落到失败提示，不把按钮卡在「正在保存」。
    saveProvider.mockRejectedValueOnce(new Error("网络中断"));
    await user.click(retry);
    expect(await screen.findByText("保存失败：网络中断")).toBeTruthy();
    expect((screen.getByRole("button", { name: "保存并测试" }) as HTMLButtonElement).disabled).toBe(false);
    expect(storedSettings()).toBeNull();
  });

  it("已在 Gateway 注册的服务留空 API Key 合法；从「添加新的」保存成功后密钥被清空", async () => {
    const NEW_PROVIDER: GatewayProvider = {
      id: "newsvc",
      label: "newsvc",
      model: "model-n",
      baseUrl: "https://new.example.com/v1",
      enabled: true,
      isLocal: false,
    };
    const listProviders = vi
      .fn<() => Promise<GatewayProvider[]>>()
      .mockResolvedValueOnce([SHEAPI, LOCAL])
      .mockResolvedValue([SHEAPI, LOCAL, NEW_PROVIDER]);
    const saveProvider = vi.fn(async () => ({
      ok: true,
      message: "",
      capability: { streaming: true, functionCalling: false, parallelToolCalls: false, source: "probe" },
      provider: null,
    }));
    const adapters = makeAdapters({ listProviders, saveProvider });
    renderPanel(adapters, { state: makeState({ providerId: "sheapi", model: "deepseek-v4-pro" }) });
    const user = userEvent.setup();
    await waitFor(() => expect(providerSelect().value).toBe("sheapi"));
    await waitFor(() => expect(screen.getByRole("option", { name: "SheAPI · deepseek-v4-pro" })).toBeTruthy());

    // 修改已注册服务：API Key 提示为留空不改密钥；留空可通过校验并调用 saveProvider。
    await user.click(screen.getByRole("button", { name: "修改这个模型的地址或密钥" }));
    expect(await screen.findByText("这个服务已注册过，留空表示不修改已保存的密钥。")).toBeTruthy();
    expect((screen.getByLabelText("服务标识（Provider ID）") as HTMLInputElement).value).toBe("sheapi");
    expect((screen.getByLabelText("服务地址（Base URL）") as HTMLInputElement).value).toBe("https://api.example.com/v1");
    expect((screen.getByLabelText("模型名") as HTMLInputElement).value).toBe("deepseek-v4-pro");
    expect((screen.getByLabelText("API Key") as HTMLInputElement).value).toBe("");

    await user.click(screen.getByRole("button", { name: "保存并测试" }));
    expect(await screen.findByText("已保存：sheapi · deepseek-v4-pro。上游探测：流式 ✓，工具调用 ✗")).toBeTruthy();
    expect(saveProvider).toHaveBeenLastCalledWith({
      baseUrl: "http://127.0.0.1:5178",
      token: "gw-token",
      provider: {
        id: "sheapi",
        label: "SheAPI",
        baseUrl: "https://api.example.com/v1",
        model: "deepseek-v4-pro",
        apiKey: "",
      },
    });
    await waitFor(() => expect(screen.queryByRole("button", { name: "保存并测试" })).toBeNull());

    // 添加新服务：成功后 providerId/model 对齐，密钥用完即弃（重新打开表单时输入框为空），列表刷新。
    await user.selectOptions(providerSelect(), "__new__");
    await fillModelService(user, {
      id: "newsvc",
      baseUrl: "https://new.example.com/v1",
      model: "model-n",
      apiKey: "sk-ephemeral-secret",
    });
    await user.click(screen.getByRole("button", { name: "保存并测试" }));

    expect(
      await screen.findByText("已保存：newsvc · model-n。上游探测：流式 ✓，工具调用 ✗"),
    ).toBeTruthy();
    expect(saveProvider).toHaveBeenLastCalledWith({
      baseUrl: "http://127.0.0.1:5178",
      token: "gw-token",
      provider: {
        id: "newsvc",
        label: "newsvc",
        baseUrl: "https://new.example.com/v1",
        model: "model-n",
        apiKey: "sk-ephemeral-secret",
      },
    });
    await waitFor(() => expect(screen.queryByRole("button", { name: "保存并测试" })).toBeNull());
    expect(storedSettings()).toMatchObject({ providerId: "newsvc", model: "model-n" });
    expect(storeSettings()).toMatchObject({ providerId: "newsvc", model: "model-n" });
    await waitFor(() => expect(providerSelect().value).toBe("newsvc"));
    expect(allStoredValues()).not.toContain("sk-ephemeral-secret");
    expect(document.body.textContent).not.toContain("sk-ephemeral-secret");

    // 重新打开表单：密钥输入框为空（用完即弃，不回显）。
    await user.click(screen.getByRole("button", { name: "修改这个模型的地址或密钥" }));
    expect((await screen.findByLabelText("API Key") as HTMLInputElement).value).toBe("");
  });
});
