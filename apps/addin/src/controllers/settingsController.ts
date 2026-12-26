/**
 * 设置面板控制器（M3）。
 *
 * 设置页原先在组件里直接 new GatewayClient / BridgeClient / PdfAnalyzerClient、
 * 直接 fetch 快照统计、直接把设置与 token 写进浏览器存储。M3 把这些编排全部
 * 收敛到这里：组件只渲染视图模型并调用动作，不再接触网络、存储或语言切换。
 *
 * 外部能力通过 SettingsAdapters 注入：默认实现用真实客户端与 state/settings 的
 * 存取函数；测试传入假实现即可驱动真实 hook（校验 / 持久化 / 探活 / 模型服务注册）。
 */
import { useCallback, useEffect, useMemo, useRef, useState, type Dispatch, type SetStateAction } from "react";
import { setLocale, t } from "../i18n/index.js";
import { selectSettings, useAppDispatch, useAppSelector } from "../state/store.js";
import {
  DEFAULT_SETTINGS,
  isConsentValidFor,
  loadBridgeToken,
  loadBridgeUrl,
  loadGatewayToken,
  loadPdfToken,
  loadPdfUrl,
  saveBridgeToken,
  saveBridgeUrl,
  saveGatewayToken,
  savePdfToken,
  savePdfUrl,
  saveSettings,
  validateSettings,
  type Settings,
} from "../state/settings.js";
import {
  GatewayClient,
  type GatewayProvider,
  type ProviderSetupInput,
  type ProviderSetupResult,
} from "../gateway/client.js";
import { buildAuthHeaders, joinUrl } from "../bridge/http.js";
import { BridgeClient } from "../bridge/client.js";
import { PdfAnalyzerClient } from "../pdf/client.js";

/** Gateway 侧快照占用统计（只读；保留天数与磁盘上限由 Gateway 决定）。 */
export interface SnapshotStats {
  count: number;
  totalBytes: number;
  limitBytes: number;
  retentionDays: number;
}

/** 快照统计的加载结果：null 表示加载中，error 表示读取失败。 */
export type SnapshotStatsState = SnapshotStats | { error: string };

export type ConnectivityStatus = boolean | null;
export type Notice = { kind: "success" | "error"; text: string };
export type SetupStatus = "idle" | "saving";

/** 「模型服务」表单草稿；apiKey 只在这一次请求里经过内存，用完即弃。 */
export interface ProviderDraft {
  id: string;
  label: string;
  baseUrl: string;
  model: string;
  apiKey: string;
}

export interface SettingsTokenSnapshot {
  gatewayToken: string;
  bridgeUrl: string;
  bridgeToken: string;
  pdfUrl: string;
  pdfToken: string;
}

/** 设置页依赖的外部能力端口（网络探活 / 模型服务 / 存储 / 语言）。 */
export interface SettingsAdapters {
  probeGateway(input: { baseUrl: string; token: string }): Promise<boolean>;
  probeBridge(input: { baseUrl: string; token: string }): Promise<boolean>;
  probePdf(input: { baseUrl: string; token: string }): Promise<boolean>;
  probeSnapshots(input: { baseUrl: string; token: string }): Promise<SnapshotStatsState>;
  listProviders(input: { baseUrl: string; token: string }): Promise<GatewayProvider[] | null>;
  saveProvider(input: { baseUrl: string; token: string; provider: ProviderSetupInput }): Promise<ProviderSetupResult>;
  tokens: {
    loadGatewayToken(): string;
    loadBridgeUrl(): string;
    loadBridgeToken(): string;
    loadPdfUrl(): string;
    loadPdfToken(): string;
  };
  persist: {
    saveSettings(settings: Settings): void;
    saveBridgeUrl(url: string): void;
    saveBridgeToken(token: string): void;
    saveGatewayToken(token: string): void;
    savePdfUrl(url: string): void;
    savePdfToken(token: string): void;
  };
  applyLocale(locale: Settings["locale"]): void;
}

/** 测试/调用方可只覆盖需要的端口；tokens 与 persist 支持部分覆盖。 */
export interface SettingsAdapterOverrides {
  probeGateway?: SettingsAdapters["probeGateway"];
  probeBridge?: SettingsAdapters["probeBridge"];
  probePdf?: SettingsAdapters["probePdf"];
  probeSnapshots?: SettingsAdapters["probeSnapshots"];
  listProviders?: SettingsAdapters["listProviders"];
  saveProvider?: SettingsAdapters["saveProvider"];
  tokens?: Partial<SettingsAdapters["tokens"]>;
  persist?: Partial<SettingsAdapters["persist"]>;
  applyLocale?: SettingsAdapters["applyLocale"];
}

/** 生产默认适配器：真实 HTTP 客户端、fetch 与浏览器存储。 */
export const defaultSettingsAdapters: SettingsAdapters = {
  async probeGateway({ baseUrl, token }) {
    const client = new GatewayClient({ baseUrl, token });
    const health = await client.health(3000);
    return health !== null && health.ok;
  },
  async probeBridge({ baseUrl, token }) {
    const client = new BridgeClient({ baseUrl, token });
    const result = await client.health();
    return result.availability === "available";
  },
  async probePdf({ baseUrl, token }) {
    const client = new PdfAnalyzerClient({ baseUrl, token });
    const health = await client.health();
    return health?.ok === true;
  },
  async probeSnapshots({ baseUrl, token }) {
    if (!token.trim()) return { error: t("settings.needGatewayToken") };
    try {
      const response = await fetch(joinUrl(baseUrl, "/v1/snapshots/stats"), {
        headers: buildAuthHeaders({ baseUrl, token: token.trim() }),
        signal: AbortSignal.timeout(5000),
      });
      if (!response.ok) {
        return { error: t("settings.snapshotHttp", { status: response.status }) };
      }
      const body = (await response.json()) as { stats: SnapshotStats };
      return body.stats;
    } catch (error) {
      return { error: t("settings.snapshotReadFailed", { message: (error as Error).message }) };
    }
  },
  async listProviders({ baseUrl, token }) {
    if (!token.trim()) return null;
    const client = new GatewayClient({ baseUrl, token });
    return client.listProviders();
  },
  async saveProvider({ baseUrl, token, provider }) {
    const client = new GatewayClient({ baseUrl, token });
    return client.saveProvider(provider);
  },
  tokens: {
    loadGatewayToken,
    loadBridgeUrl,
    loadBridgeToken,
    loadPdfUrl,
    loadPdfToken,
  },
  persist: {
    saveSettings,
    saveBridgeUrl,
    saveBridgeToken,
    saveGatewayToken,
    savePdfUrl,
    savePdfToken,
  },
  applyLocale: setLocale,
};

/** 合并覆盖项；未覆盖的端口保持真实实现。 */
export function resolveSettingsAdapters(overrides: SettingsAdapterOverrides = {}): SettingsAdapters {
  return {
    probeGateway: overrides.probeGateway ?? defaultSettingsAdapters.probeGateway,
    probeBridge: overrides.probeBridge ?? defaultSettingsAdapters.probeBridge,
    probePdf: overrides.probePdf ?? defaultSettingsAdapters.probePdf,
    probeSnapshots: overrides.probeSnapshots ?? defaultSettingsAdapters.probeSnapshots,
    listProviders: overrides.listProviders ?? defaultSettingsAdapters.listProviders,
    saveProvider: overrides.saveProvider ?? defaultSettingsAdapters.saveProvider,
    tokens: { ...defaultSettingsAdapters.tokens, ...overrides.tokens },
    persist: { ...defaultSettingsAdapters.persist, ...overrides.persist },
    applyLocale: overrides.applyLocale ?? defaultSettingsAdapters.applyLocale,
  };
}

/** 模型服务表单校验失败时对应的 i18n 键。 */
export type ProviderDraftErrorKey =
  | "settings.invalidProviderId"
  | "settings.invalidBaseUrl"
  | "settings.invalidModel"
  | "settings.apiKeyRequired"
  | "settings.needGatewayToken";

export type ProviderDraftValidation =
  | { ok: true; providerId: string; model: string; input: ProviderSetupInput }
  | { ok: false; errorKey: ProviderDraftErrorKey };

/**
 * 校验「模型服务」草稿（纯函数）。
 *
 * 密钥留空的两种情况必须分开：
 * - 这个 Provider 已经注册过 → 留空表示"不改密钥"，合法；
 * - 从没注册过 → 留空就是没配，必须拦住，否则会得到一个没有密钥的 Provider。
 */
export function validateProviderDraft(
  draft: ProviderDraft,
  context: { registeredProviderIds: ReadonlyArray<string>; hasGatewayToken: boolean },
): ProviderDraftValidation {
  const id = draft.id.trim();
  const baseUrl = draft.baseUrl.trim();
  const model = draft.model.trim();
  const apiKey = draft.apiKey.trim();

  if (!/^[A-Za-z0-9][A-Za-z0-9_-]*$/.test(id)) {
    return { ok: false, errorKey: "settings.invalidProviderId" };
  }
  if (!/^https?:\/\//i.test(baseUrl)) {
    return { ok: false, errorKey: "settings.invalidBaseUrl" };
  }
  if (model.length === 0) {
    return { ok: false, errorKey: "settings.invalidModel" };
  }
  const alreadyRegistered = context.registeredProviderIds.includes(id);
  if (apiKey.length === 0 && !alreadyRegistered) {
    return { ok: false, errorKey: "settings.apiKeyRequired" };
  }
  // 没有 Gateway Token 时先拦住：否则这次保存会得到 401，用户会误以为是 API Key 填错了。
  if (!context.hasGatewayToken) {
    return { ok: false, errorKey: "settings.needGatewayToken" };
  }
  return {
    ok: true,
    providerId: id,
    model,
    input: {
      id,
      label: draft.label.trim() || id,
      baseUrl,
      model,
      apiKey,
    },
  };
}

export interface SettingsControllerOptions {
  /** 从对话页跳转过来时默认展开高级设置（需要先填 Gateway Token）。 */
  openGateway?: boolean;
  /** 测试注入点；不传则使用真实客户端与浏览器存储。 */
  adapters?: SettingsAdapterOverrides;
}

export interface SettingsController {
  // —— 表单草稿与派生值 ——
  draft: Settings;
  patch<K extends keyof Settings>(key: K, value: Settings[K]): void;
  updateMaxTokens(raw: string): void;
  updateLocale(value: string): void;
  gatewayToken: string;
  setGatewayToken: Dispatch<SetStateAction<string>>;
  bridgeUrl: string;
  setBridgeUrl: Dispatch<SetStateAction<string>>;
  bridgeToken: string;
  setBridgeToken: Dispatch<SetStateAction<string>>;
  pdfUrl: string;
  setPdfUrl: Dispatch<SetStateAction<string>>;
  pdfToken: string;
  setPdfToken: Dispatch<SetStateAction<string>>;
  // —— 提示与探活状态 ——
  message: Notice | null;
  gatewayStatus: ConnectivityStatus;
  bridgeStatus: ConnectivityStatus;
  pdfStatus: ConnectivityStatus;
  snapshotStats: SnapshotStatsState | null;
  providers: GatewayProvider[] | null;
  // —— 模型服务表单 ——
  providerDraft: ProviderDraft;
  setProviderField<K extends keyof ProviderDraft>(key: K, value: ProviderDraft[K]): void;
  apiKeyOptional: boolean;
  addingNew: boolean;
  setAddingNew: Dispatch<SetStateAction<boolean>>;
  openSections: string[];
  setOpenSections: Dispatch<SetStateAction<string[]>>;
  setupStatus: SetupStatus;
  setupMessage: Notice | null;
  // —— 派生视图状态 ——
  selectedProviderId: string;
  hasProviders: boolean;
  consentTarget: string | null;
  consentConfirmed: boolean;
  // —— 动作 ——
  probeGateway(): Promise<void>;
  probeBridge(): Promise<void>;
  probeSnapshots(): Promise<void>;
  probePdf(): Promise<void>;
  save(): void;
  selectModel(providerId: string): void;
  saveModelService(): Promise<void>;
  confirmConsent(): void;
}

/**
 * 设置面板控制器 hook。
 *
 * 所有状态变更与外部调用都在这里：探活失败只把状态置为 false，不阻断设置保存；
 * 保存设置先校验再落盘并同步到 store；模型服务注册成功后把 providerId/model 一并对齐。
 */
export function useSettingsController(options: SettingsControllerOptions = {}): SettingsController {
  const { openGateway = false, adapters } = options;
  const dispatch = useAppDispatch();
  const settings = useAppSelector(selectSettings);
  const resolved = useMemo(() => resolveSettingsAdapters(adapters), [adapters]);
  const adaptersRef = useRef(resolved);
  adaptersRef.current = resolved;

  const [draft, setDraft] = useState<Settings>(settings);
  // 密钥与本地服务配置只在挂载时读一次，避免受控输入被异步覆盖。
  const [gatewayToken, setGatewayToken] = useState<string>(() => resolved.tokens.loadGatewayToken());
  const [bridgeUrl, setBridgeUrl] = useState<string>(() => resolved.tokens.loadBridgeUrl());
  const [bridgeToken, setBridgeToken] = useState<string>(() => resolved.tokens.loadBridgeToken());
  const [pdfUrl, setPdfUrl] = useState<string>(() => resolved.tokens.loadPdfUrl());
  const [pdfToken, setPdfToken] = useState<string>(() => resolved.tokens.loadPdfToken());
  const [message, setMessage] = useState<Notice | null>(null);
  /** Gateway 真实可用性；null 表示正在检测。 */
  const [gatewayStatus, setGatewayStatus] = useState<ConnectivityStatus>(null);
  /** 本地服务的可用性；null 表示正在检测。 */
  const [bridgeStatus, setBridgeStatus] = useState<ConnectivityStatus>(null);
  const [pdfStatus, setPdfStatus] = useState<ConnectivityStatus>(null);
  const [snapshotStats, setSnapshotStats] = useState<SnapshotStatsState | null>(null);
  const [providers, setProviders] = useState<GatewayProvider[] | null>(null);
  const [providerDraft, setProviderDraft] = useState<ProviderDraft>({ id: "", label: "", baseUrl: "", model: "", apiKey: "" });
  const [addingNew, setAddingNew] = useState(false);
  /**
   * 折叠区的展开状态（受控）。
   *
   * 需要受控是因为有一个场景必须替用户展开：点了「保存并测试」但还没填 Gateway Token——
   * 提示说"展开下面的高级设置"，不替他展开就等于让他自己去找。
   * 首次连接或从对话页打开设置时也直接展开高级设置。
   */
  const [openSections, setOpenSections] = useState<string[]>(() =>
    openGateway || !gatewayToken.trim() ? ["advanced"] : [],
  );
  const [setupStatus, setSetupStatus] = useState<SetupStatus>("idle");
  const [setupMessage, setSetupMessage] = useState<Notice | null>(null);

  /**
   * Gateway 真实探活：直接打 /health。
   *
   * 用当前草稿里的地址与 token，而不是已保存的值——用户刚改完地址就想验证，
   * 却要先保存再刷新，是很别扭的交互。
   */
  const probeGateway = useCallback(async () => {
    setGatewayStatus(null);
    const ok = await adaptersRef.current.probeGateway({ baseUrl: draft.gatewayUrl, token: gatewayToken });
    setGatewayStatus(ok);
  }, [draft.gatewayUrl, gatewayToken]);

  useEffect(() => {
    void probeGateway();
  }, [probeGateway]);

  /** Bridge 探活：失败只影响 COM 增强能力，不影响基础编辑。 */
  const probeBridge = useCallback(async () => {
    setBridgeStatus(null);
    const ok = await adaptersRef.current.probeBridge({ baseUrl: bridgeUrl, token: bridgeToken });
    setBridgeStatus(ok);
  }, [bridgeToken, bridgeUrl]);

  /** 读取 Gateway 已注册的模型。 */
  const probeProviders = useCallback(async () => {
    if (!gatewayToken.trim()) {
      setProviders(null);
      return;
    }
    const list = await adaptersRef.current.listProviders({ baseUrl: draft.gatewayUrl, token: gatewayToken });
    setProviders(list);
  }, [draft.gatewayUrl, gatewayToken]);

  /** 读取 Gateway 侧的快照占用（只读）。 */
  const probeSnapshots = useCallback(async () => {
    setSnapshotStats(null);
    const stats = await adaptersRef.current.probeSnapshots({ baseUrl: draft.gatewayUrl, token: gatewayToken });
    setSnapshotStats(stats);
  }, [draft.gatewayUrl, gatewayToken]);

  /** PDF Analyzer 探活。 */
  const probePdf = useCallback(async () => {
    setPdfStatus(null);
    const ok = await adaptersRef.current.probePdf({ baseUrl: pdfUrl, token: pdfToken });
    setPdfStatus(ok);
  }, [pdfToken, pdfUrl]);

  // 顺序与原实现一致：Gateway → 快照占用 → 模型列表 → Bridge → PDF。
  useEffect(() => {
    void probeSnapshots();
  }, [probeSnapshots]);

  useEffect(() => {
    void probeProviders();
  }, [probeProviders]);

  useEffect(() => {
    void probeBridge();
  }, [probeBridge]);

  useEffect(() => {
    void probePdf();
  }, [probePdf]);

  // 启动时 App 会异步把本地读回的设置 dispatch 进 store；草稿跟着 store 走。
  useEffect(() => {
    setDraft(settings);
  }, [settings]);

  /*
   * 用已注册的 Provider 预填表单。
   *
   * 只在草稿还空着时填：用户一旦开始打字，任何异步回来的列表都不该覆盖他。
   * 这类问题的表现是"我打的字自己没了"，比不预填糟糕得多。
   */
  useEffect(() => {
    if (!providers || providers.length === 0) return;
    setProviderDraft((prev) => {
      if (prev.id.length > 0 || prev.baseUrl.length > 0 || prev.model.length > 0) return prev;
      const current = providers.find((item) => item.id === settings.providerId) ?? providers[0]!;
      return {
        id: current.id,
        label: current.label,
        baseUrl: current.baseUrl,
        model: current.model,
        apiKey: "",
      };
    });
  }, [providers, settings.providerId]);

  const patch = useCallback(<K extends keyof Settings>(key: K, value: Settings[K]) => {
    setDraft((prev) => ({ ...prev, [key]: value }));
  }, []);

  const updateMaxTokens = useCallback((raw: string) => {
    setDraft((prev) => ({ ...prev, maxTokens: Number(raw) || DEFAULT_SETTINGS.maxTokens }));
  }, []);

  const updateLocale = useCallback((value: string) => {
    if (value === "zh-CN" || value === "en-US") {
      setDraft((prev) => ({ ...prev, locale: value }));
    }
  }, []);

  const setProviderField = useCallback(<K extends keyof ProviderDraft>(key: K, value: ProviderDraft[K]) => {
    setProviderDraft((prev) => ({ ...prev, [key]: value }));
  }, []);

  /**
   * 保存设置（校验 + 落盘 + 同步到 store）。
   *
   * 返回是否成功，供调用方决定要不要继续（例如"选模型"失败时不该改状态）。
   */
  const persist = useCallback(
    (next: Settings, tokens: SettingsTokenSnapshot = { gatewayToken, bridgeUrl, bridgeToken, pdfUrl, pdfToken }): boolean => {
      const result = validateSettings(next);
      if (!result.ok) {
        setMessage({ kind: "error", text: `${t("settings.invalid")}：${result.errors.join("；")}` });
        return false;
      }
      const target = adaptersRef.current;
      target.persist.saveSettings(result.value);
      target.persist.saveBridgeUrl(tokens.bridgeUrl);
      target.persist.saveBridgeToken(tokens.bridgeToken);
      target.persist.saveGatewayToken(tokens.gatewayToken);
      target.persist.savePdfUrl(tokens.pdfUrl);
      target.persist.savePdfToken(tokens.pdfToken);
      target.applyLocale(result.value.locale);
      dispatch({ type: "settings/set", settings: result.value });
      return true;
    },
    [bridgeToken, bridgeUrl, dispatch, gatewayToken, pdfToken, pdfUrl],
  );

  const save = useCallback(() => {
    if (!persist(draft)) return;
    setMessage({ kind: "success", text: t("settings.saved") });
  }, [draft, persist]);

  /**
   * 当前选中 Provider 的实际服务地址。
   *
   * 只对**远程** Provider 显示确认条：本地模型不涉及数据外发。
   */
  const selectedProvider = useMemo(
    () => providers?.find((item) => item.id === draft.providerId) ?? null,
    [draft.providerId, providers],
  );
  const consentTarget = selectedProvider && !selectedProvider.isLocal ? selectedProvider.baseUrl : null;
  const consentConfirmed = consentTarget !== null && isConsentValidFor(draft, consentTarget);

  /**
   * 确认把文档内容发往当前远程 Provider 的地址。
   *
   * 授权绑定目的地：只写入当前 consentTarget；地址一变，isConsentValidFor 自动失效。
   */
  const confirmConsent = useCallback(() => {
    if (consentTarget === null) return;
    const next: Settings = { ...draft, vendorConsentTarget: consentTarget };
    setDraft(next);
    if (persist(next)) setMessage({ kind: "success", text: t("settings.consentSaved") });
  }, [consentTarget, draft, persist]);

  /**
   * 在模型选择器里换一个模型。
   *
   * 选了就**立刻生效**：普通人对"选择器"的预期就是"选完就能用"，
   * 而不是"选完还要滚到页面底部再点一次保存"。
   * 同时把地址回填进表单，方便他在这基础上改一改。
   */
  const selectModel = useCallback(
    (providerId: string) => {
      if (providerId === "__new__") {
        setAddingNew(true);
        setProviderDraft({ id: "", label: "", baseUrl: "", model: "", apiKey: "" });
        return;
      }
      const picked = providers?.find((item) => item.id === providerId);
      if (!picked?.enabled) return;
      setAddingNew(false);
      setProviderDraft({ id: picked.id, label: picked.label, baseUrl: picked.baseUrl, model: picked.model, apiKey: "" });
      const next: Settings = { ...draft, providerId: picked.id, model: picked.model };
      setDraft(next);
      if (persist(next)) setMessage({ kind: "success", text: t("settings.modelSwitched", { model: picked.model }) });
    },
    [draft, persist, providers],
  );

  /**
   * 保存「模型服务」并立刻真打一次上游。
   *
   * 为什么必须当场测试：地址写错、key 无效、模型名不存在——这三种错
   * 都不会在保存时报出来，只会在用户第一次提问时变成一句"上游服务异常"。
   * 那时他已经在等回答了，而且完全不知道是自己填错了。
   */
  const saveModelService = useCallback(async () => {
    const validation = validateProviderDraft(providerDraft, {
      registeredProviderIds: (providers ?? []).map((item) => item.id),
      hasGatewayToken: gatewayToken.trim().length > 0,
    });
    if (!validation.ok) {
      setSetupMessage({ kind: "error", text: t(validation.errorKey) });
      if (validation.errorKey === "settings.needGatewayToken") {
        // 提示说"展开下面的高级设置"，那就替用户展开——否则他还要自己找。
        setOpenSections((prev) => (prev.includes("advanced") ? prev : [...prev, "advanced"]));
      }
      return;
    }

    const { providerId: id, model, input } = validation;
    setSetupStatus("saving");
    setSetupMessage(null);
    let result: ProviderSetupResult;
    try {
      result = await adaptersRef.current.saveProvider({ baseUrl: draft.gatewayUrl, token: gatewayToken, provider: input });
    } catch (error) {
      // 适配器抛错时也必须把按钮恢复可点，并把错误留在原来的失败提示位置。
      setSetupStatus("idle");
      setSetupMessage({ kind: "error", text: t("settings.saveFailed", { message: (error as Error).message }) });
      return;
    }
    setSetupStatus("idle");

    if (!result.ok) {
      setSetupMessage({ kind: "error", text: t("settings.saveFailed", { message: result.message }) });
      return;
    }

    // 注册成功：把设置里的 providerId / model 一并对齐，否则用户还得再选一次。
    const next = { ...draft, providerId: id, model };
    setDraft(next);
    persist(next);
    /*
     * 保存成功就把表单收起来，回到"只有一个选择器"的干净状态。
     *
     * 留着表单会让用户以为还要再做一步；而他真正要做的事（换模型）
     * 已经由上面的选择器完成了。
     */
    setAddingNew(false);
    // 密钥用完即弃：不回显、不留在组件状态里。
    setProviderDraft((prev) => ({ ...prev, apiKey: "" }));
    await probeProviders();
    setSetupMessage({
      kind: "success",
      text: result.capability
        ? t("settings.saveOkTested", {
            id,
            model,
            streaming: result.capability.streaming ? "✓" : "✗",
            tools: result.capability.functionCalling ? "✓" : "✗",
          })
        : t("settings.saveOkUntested", { id, model }),
    });
  }, [draft, gatewayToken, persist, probeProviders, providerDraft, providers]);

  /** 选择器当前值：只有已注册且与设置一致时才回显，否则回到占位项。 */
  const selectedProviderId = providers?.some(
    (item) => item.enabled && item.id === draft.providerId && item.model === draft.model,
  )
    ? draft.providerId
    : "";
  const hasProviders = Boolean(providers && providers.length > 0);
  const apiKeyOptional = Boolean(providers?.some((item) => item.id === providerDraft.id.trim()));

  return {
    draft,
    patch,
    updateMaxTokens,
    updateLocale,
    gatewayToken,
    setGatewayToken,
    bridgeUrl,
    setBridgeUrl,
    bridgeToken,
    setBridgeToken,
    pdfUrl,
    setPdfUrl,
    pdfToken,
    setPdfToken,
    message,
    gatewayStatus,
    bridgeStatus,
    pdfStatus,
    snapshotStats,
    providers,
    providerDraft,
    setProviderField,
    apiKeyOptional,
    addingNew,
    setAddingNew,
    openSections,
    setOpenSections,
    setupStatus,
    setupMessage,
    selectedProviderId,
    hasProviders,
    consentTarget,
    consentConfirmed,
    probeGateway,
    probeBridge,
    probeSnapshots,
    probePdf,
    save,
    selectModel,
    saveModelService,
    confirmConsent,
  };
}
