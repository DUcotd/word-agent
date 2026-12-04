import React, { useCallback, useEffect, useState } from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Badge,
  Button,
  Divider,
  Field,
  Input,
  Label,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  Slider,
  Switch,
  Text,
  makeStyles,
} from "@fluentui/react-components";
import { setLocale, t } from "../i18n/index.js";
import { useAppStore } from "../state/store.js";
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
import { GatewayClient, type GatewayProvider } from "../gateway/client.js";
import { buildAuthHeaders, joinUrl } from "../bridge/http.js";
import { BridgeClient } from "../bridge/client.js";
import { PdfAnalyzerClient } from "../pdf/client.js";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "10px", paddingBottom: "16px" },
  row: { display: "flex", flexDirection: "column", gap: "2px" },
  inline: { display: "flex", gap: "8px", alignItems: "center", flexWrap: "wrap" },
  hint: { fontSize: "11px", opacity: 0.7 },
  actions: { display: "flex", gap: "8px", flexWrap: "wrap" },
  /** 折叠区里的每一组：间距比主区域小，避免展开后一屏塞满。 */
  panel: { display: "flex", flexDirection: "column", gap: "8px", paddingBottom: "8px" },
  select: { padding: "6px", borderRadius: "4px", width: "100%" },
});

/**
 * 设置面板。
 *
 * 安全约束（计划 9.1）：API Key 只进 sessionStorage，且本组件**绝不**把它写进
 * console/错误文案——错误提示只说"保存失败"，不回显密钥。
 */
export function SettingsPanel({ openGateway = false }: { openGateway?: boolean }): React.ReactElement {
  const styles = useStyles();
  const { state, dispatch } = useAppStore();
  const [draft, setDraft] = useState<Settings>(state.settings);
  const [bridgeUrl, setBridgeUrl] = useState("");
  const [bridgeToken, setBridgeToken] = useState("");
  const [gatewayToken, setGatewayToken] = useState(loadGatewayToken);
  const [message, setMessage] = useState<{ kind: "success" | "error"; text: string } | null>(null);
  /** Gateway 真实可用性；null 表示正在检测。 */
  const [gatewayStatus, setGatewayStatus] = useState<boolean | null>(null);
  /** 本地服务的可用性；null 表示正在检测。 */
  const [bridgeStatus, setBridgeStatus] = useState<boolean | null>(null);
  const [pdfStatus, setPdfStatus] = useState<boolean | null>(null);
  const [pdfUrl, setPdfUrl] = useState("");
  const [pdfToken, setPdfToken] = useState("");
  /**
   * Gateway 侧的快照占用统计。
   *
   * 保留天数与磁盘上限由 Gateway 决定（任务窗格没有文件系统），
   * 所以这里只能**读**，不能改。之前那两个输入框改了也没用。
   */
  const [snapshotStats, setSnapshotStats] = useState<
    { count: number; totalBytes: number; limitBytes: number; retentionDays: number } | { error: string } | null
  >(null);
  /**
   * Gateway 已注册的模型列表。
   *
   * Provider ID 与模型名是手工填的字符串，必须与 Gateway 侧完全一致。
   * 填错不会在保存时报错，只会在第一次对话时得到 ProviderNotFound——
   * 那时用户已经在等回答了。拉一次列表就能从源头消灭拼写错误。
   */
  const [providers, setProviders] = useState<GatewayProvider[] | null>(
    null,
  );
  /**
   * 「模型服务」表单的草稿。
   *
   * 为什么不直接用 settings：地址与密钥属于 **Gateway 的 Provider 记录**，
   * 不是任务窗格的设置。混进 Settings 会让"保存设置"顺手把密钥写进浏览器存储——
   * 那正是之前那个只写不读的假输入框做的事。
   */
  const [providerDraft, setProviderDraft] = useState({ id: "", label: "", baseUrl: "", model: "", apiKey: "" });
  /**
   * 是否处于"添加新模型"状态。
   *
   * 模型选择器默认只列出**已注册**的条目——普通人要做的就是"选一个"。
   * 只有选了「＋ 添加新的」才展开地址/密钥/模型名，避免一进来就被四个输入框劝退。
   */
  const [addingNew, setAddingNew] = useState(false);
  /**
   * 折叠区的展开状态（受控）。
   *
   * 需要受控是因为有一个场景必须替用户展开：
   * 他点了「保存并测试」，但还没填 Gateway Token——那条提示说的是
   * "展开下面的高级设置"，不替他展开就等于让他自己去找。
   */
  const [openSections, setOpenSections] = useState<string[]>(() => openGateway || !loadGatewayToken().trim() ? ["advanced"] : []);
  const [setupStatus, setSetupStatus] = useState<"idle" | "saving">("idle");
  const [setupMessage, setSetupMessage] = useState<{ kind: "success" | "error"; text: string } | null>(null);

  /**
   * 真实探活：直接打 /health。
   *
   * 用当前草稿里的地址与 token，而不是已保存的值——用户刚改完地址就想验证，
   * 却要先保存再刷新，是很别扭的交互。
   */
  const probeGateway = useCallback(async () => {
    setGatewayStatus(null);
    const client = new GatewayClient({ baseUrl: draft.gatewayUrl, token: gatewayToken });
    const health = await client.health(3000);
    setGatewayStatus(health !== null && health.ok);
  }, [draft.gatewayUrl, gatewayToken]);

  useEffect(() => {
    void probeGateway();
  }, [probeGateway]);

  /** Bridge 探活：失败只影响 COM 增强能力，不影响基础编辑。 */
  const probeBridge = useCallback(async () => {
    setBridgeStatus(null);
    const client = new BridgeClient({ baseUrl: bridgeUrl, token: bridgeToken });
    const result = await client.health();
    setBridgeStatus(result.availability === "available");
  }, [bridgeToken, bridgeUrl]);

  /** 读取 Gateway 已注册的模型。 */
  const probeProviders = useCallback(async () => {
    if (!gatewayToken.trim()) {
      setProviders(null);
      return;
    }
    const client = new GatewayClient({ baseUrl: draft.gatewayUrl, token: gatewayToken });
    setProviders(await client.listProviders());
  }, [draft.gatewayUrl, gatewayToken]);

  /** 读取 Gateway 侧的快照占用（只读）。 */
  const probeSnapshots = useCallback(async () => {
    setSnapshotStats(null);
    if (!gatewayToken.trim()) {
      setSnapshotStats({ error: t("settings.needGatewayToken") });
      return;
    }
    try {
      const response = await fetch(joinUrl(draft.gatewayUrl, "/v1/snapshots/stats"), {
        headers: buildAuthHeaders({ baseUrl: draft.gatewayUrl, token: gatewayToken.trim() }),
        signal: AbortSignal.timeout(5000),
      });
      if (!response.ok) {
        setSnapshotStats({ error: t("settings.snapshotHttp", { status: response.status }) });
        return;
      }
      const body = (await response.json()) as {
        stats: { count: number; totalBytes: number; limitBytes: number; retentionDays: number };
      };
      setSnapshotStats(body.stats);
    } catch (error) {
      setSnapshotStats({ error: t("settings.snapshotReadFailed", { message: (error as Error).message }) });
    }
  }, [draft.gatewayUrl, gatewayToken]);

  /** PDF Analyzer 探活。 */
  const probePdf = useCallback(async () => {
    setPdfStatus(null);
    const client = new PdfAnalyzerClient({ baseUrl: pdfUrl, token: pdfToken });
    const health = await client.health();
    setPdfStatus(health?.ok === true);
  }, [pdfToken, pdfUrl]);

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

  useEffect(() => {
    setDraft(state.settings);
  }, [state.settings]);

  useEffect(() => {
    // 密钥只在挂载时读一次，避免受控输入被异步覆盖。
    setBridgeUrl(loadBridgeUrl());
    setBridgeToken(loadBridgeToken());
    setGatewayToken(loadGatewayToken());
    setPdfUrl(loadPdfUrl());
    setPdfToken(loadPdfToken());
  }, []);

  /*
   * 用已注册的 Provider 预填表单。
   *
   * 只在草稿还空着时填：用户一旦开始打字，任何异步回来的列表都不该覆盖他。
   * 之前设置项被异步覆盖过（密钥输入框被"挂载时读一次"救回来了），
   * 这类问题的表现是"我打的字自己没了"，比不预填糟糕得多。
   */
  useEffect(() => {
    if (!providers || providers.length === 0) return;
    setProviderDraft((prev) => {
      if (prev.id.length > 0 || prev.baseUrl.length > 0 || prev.model.length > 0) return prev;
      const current = providers.find((item) => item.id === state.settings.providerId) ?? providers[0]!;
      return {
        id: current.id,
        label: current.label,
        baseUrl: current.baseUrl,
        model: current.model,
        apiKey: "",
      };
    });
  }, [providers, state.settings.providerId]);

  const patch = useCallback(<K extends keyof Settings>(key: K, value: Settings[K]) => {
    setDraft((prev) => ({ ...prev, [key]: value }));
  }, []);

  /**
   * 保存设置（校验 + 落盘 + 同步到 store）。
   *
   * 返回是否成功，供调用方决定要不要继续（例如"选模型"失败时不该改状态）。
   */
  const persist = useCallback(
    (next: Settings, tokens = { gatewayToken, bridgeUrl, bridgeToken, pdfUrl, pdfToken }): boolean => {
      const result = validateSettings(next);
      if (!result.ok) {
        setMessage({ kind: "error", text: `${t("settings.invalid")}：${result.errors.join("；")}` });
        return false;
      }
      saveSettings(result.value);
      saveBridgeUrl(tokens.bridgeUrl);
      saveBridgeToken(tokens.bridgeToken);
      saveGatewayToken(tokens.gatewayToken);
      savePdfUrl(tokens.pdfUrl);
      savePdfToken(tokens.pdfToken);
      setLocale(result.value.locale);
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
    const id = providerDraft.id.trim();
    const baseUrl = providerDraft.baseUrl.trim();
    const model = providerDraft.model.trim();
    const apiKey = providerDraft.apiKey.trim();

    if (!/^[A-Za-z0-9][A-Za-z0-9_-]*$/.test(id)) {
      setSetupMessage({ kind: "error", text: t("settings.invalidProviderId") });
      return;
    }
    if (!/^https?:\/\//i.test(baseUrl)) {
      setSetupMessage({ kind: "error", text: t("settings.invalidBaseUrl") });
      return;
    }
    if (model.length === 0) {
      setSetupMessage({ kind: "error", text: t("settings.invalidModel") });
      return;
    }
    /*
     * 密钥留空的两种情况必须分开：
     * - 这个 Provider 已经注册过 → 留空表示"不改密钥"，合法；
     * - 从没注册过 → 留空就是没配，必须拦住，否则会得到一个没有密钥的 Provider，
     *   而错误要到第一次对话才出现。
     */
    const alreadyRegistered = providers?.some((item) => item.id === id) ?? false;
    if (apiKey.length === 0 && !alreadyRegistered) {
      setSetupMessage({ kind: "error", text: t("settings.apiKeyRequired") });
      return;
    }

    /*
     * 没有 Gateway Token 时先拦住。
     *
     * 否则这次保存会得到 401，而 401 的文案是"缺少或错误的 X-WAI-Token"——
     * 用户会以为是自己填的 API Key 有问题，然后一遍遍改 key。
     */
    if (gatewayToken.trim().length === 0) {
      setSetupMessage({ kind: "error", text: t("settings.needGatewayToken") });
      // 提示说"展开下面的高级设置"，那就替用户展开——否则他还要自己找。
      setOpenSections((prev) => (prev.includes("advanced") ? prev : [...prev, "advanced"]));
      return;
    }

    setSetupStatus("saving");
    setSetupMessage(null);
    const client = new GatewayClient({ baseUrl: draft.gatewayUrl, token: gatewayToken });
    const result = await client.saveProvider({
      id,
      label: providerDraft.label.trim() || id,
      baseUrl,
      model,
      apiKey,
    });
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
     * 留着表单会让用户以为还要再做一步；而他真正要做的事
     * （换模型）已经由上面的选择器完成了。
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
  }, [
    dispatch,
    draft,
    gatewayToken,
    probeProviders,
    providerDraft,
    providers,
  ]);

  /**
   * 当前选中 Provider 的实际服务地址。
   *
   * 只对**远程** Provider 显示确认条：本地模型不涉及数据外发。
   */
  const selectedProvider = providers?.find((item) => item.id === draft.providerId) ?? null;
  const consentTarget = selectedProvider && !selectedProvider.isLocal ? selectedProvider.baseUrl : null;
  const consentConfirmed = consentTarget !== null && isConsentValidFor(draft, consentTarget);

  /** 选择器当前值：只有已注册且与设置一致时才回显，否则回到占位项。 */
  const selectedProviderId = providers?.some((item) => item.enabled && item.id === draft.providerId && item.model === draft.model) ? draft.providerId : "";
  const hasProviders = Boolean(providers && providers.length > 0);

  return (
    <div className={styles.root}>
      <Text weight="semibold">{t("settings.title")}</Text>

      {message && (
        <MessageBar intent={message.kind === "success" ? "success" : "error"}>
          <MessageBarBody>{message.text}</MessageBarBody>
        </MessageBar>
      )}

      {/*
        主区域只放三样：模型、地址、密钥。

        为什么：之前把温度、maxTokens、快照占用、Bridge、PDF 全平铺，
        一屏十几个控件，而其中**真正必须填的只有一个**——用哪个模型。
        其余的要么有合理默认值，要么是可选服务。折叠不是藏功能，
        是让真正要改的那一项看得见。
      */}
      <Field label={t("settings.modelSection")} hint={t("settings.modelSectionHint")}>
        <select
          value={selectedProviderId}
          onChange={(event) => selectModel(event.target.value)}
          className={styles.select}
        >
          <option value="">{t("settings.providerNotSelected")}</option>
          {(providers ?? []).map((item) => (
            <option key={item.id} value={item.id} disabled={!item.enabled}>
              {item.label ? `${item.label} · ${item.model}` : `${item.id} · ${item.model}`}
            </option>
          ))}
          <option value="__new__">{t("settings.addNewModel")}</option>
        </select>
      </Field>

      {!addingNew && hasProviders && (
        <Button size="small" appearance="subtle" onClick={() => setAddingNew(true)}>
          {t("settings.editService")}
        </Button>
      )}

      {/*
        数据外发确认条。

        为什么必须在这里：ChatPanel 在发出请求前会检查 isConsentValidFor()，
        未确认就抛 VendorConsentRequired。但此前整个界面**没有任何地方**能写入
        vendorConsentTarget——文案 key 早就写好了，JSX 却从来没引用过。
        结果是远程模型永远发不出去：用户看到"请在设置里确认"，而设置里没有那个按钮。

        只对远程 Provider 显示：本地模型（127.0.0.1 / localhost）不涉及外发。
      */}
      {consentTarget !== null && (
        <MessageBar intent={consentConfirmed ? "success" : "warning"}>
          <MessageBarBody>
            {consentConfirmed
              ? t("settings.consentConfirmed", { target: consentTarget })
              : t("settings.consentNeeded", { target: consentTarget })}
          </MessageBarBody>
          {!consentConfirmed && (
            <MessageBarActions
              containerAction={
                <Button
                  size="small"
                  appearance="primary"
                  onClick={() => {
                    const next: Settings = { ...draft, vendorConsentTarget: consentTarget };
                    setDraft(next);
                    if (persist(next)) setMessage({ kind: "success", text: t("settings.consentSaved") });
                  }}
                >
                  {t("settings.consentConfirm", { target: consentTarget })}
                </Button>
              }
            />
          )}
        </MessageBar>
      )}

      {/*
        地址 / 密钥 / 模型名只在"新增或修改"时展开。
        已经注册好的模型，用户只需要在上面选一个。
      */}
      {(addingNew || !hasProviders) && (
        <>
          <Field label={t("settings.baseUrlModel")} hint={t("settings.baseUrlModelHint")}>
            <Input
              value={providerDraft.baseUrl}
              placeholder="https://cf.sheapi.cc/v1"
              onChange={(_, data) => setProviderDraft((prev) => ({ ...prev, baseUrl: data.value }))}
            />
          </Field>

          <Field
            label={t("settings.apiKey")}
            hint={
              providers?.some((item) => item.id === providerDraft.id.trim())
                ? t("settings.apiKeyKeep")
                : t("settings.apiKeyHint")
            }
          >
            <Input
              type="password"
              value={providerDraft.apiKey}
              placeholder="sk-..."
              onChange={(_, data) => setProviderDraft((prev) => ({ ...prev, apiKey: data.value }))}
            />
          </Field>

          <Field label={t("settings.modelName")}>
            <Input
              value={providerDraft.model}
              placeholder="deepseek-v4-pro"
              onChange={(_, data) => setProviderDraft((prev) => ({ ...prev, model: data.value }))}
            />
          </Field>

          <Field label={t("settings.providerId")} hint={t("settings.providerIdHint")}>
            <Input
              value={providerDraft.id}
              placeholder="sheapi"
              onChange={(_, data) => setProviderDraft((prev) => ({ ...prev, id: data.value }))}
            />
          </Field>

          <div className={styles.inline}>
            <Button
              appearance="primary"
              size="small"
              disabled={setupStatus === "saving"}
              onClick={() => void saveModelService()}
            >
              {setupStatus === "saving" ? t("settings.saving") : t("settings.saveAndTest")}
            </Button>
            {hasProviders && (
              <Button size="small" appearance="subtle" onClick={() => setAddingNew(false)}>
                {t("settings.cancel")}
              </Button>
            )}
          </div>
          <div className={styles.hint}>{t("settings.apiKeyWhere")}</div>
        </>
      )}

      {setupMessage && (
        <MessageBar intent={setupMessage.kind === "success" ? "success" : "error"}>
          <MessageBarBody>{setupMessage.text}</MessageBarBody>
        </MessageBar>
      )}

      {/*
        其余全部折叠，默认收起。
        这些项要么有合理默认值（温度 / maxTokens / 运行模式），
        要么是可选服务（Bridge / PDF），普通用户不需要看第二眼。
      */}
      <Accordion
        multiple
        collapsible
        openItems={openSections}
        onToggle={(_, data) => setOpenSections(data.openItems as string[])}
      >
        <AccordionItem value="advanced">
          <AccordionHeader>{t("settings.advanced")}</AccordionHeader>
          <AccordionPanel>
            <div className={styles.panel}>
              <Field label={t("settings.baseUrl")} hint={t("settings.baseUrlHint")}>
                <Input value={draft.gatewayUrl} onChange={(_, data) => patch("gatewayUrl", data.value)} />
              </Field>
              <Field label={t("settings.gatewayToken")} hint={t("settings.gatewayTokenHint")}>
                <Input
                  type="password"
                  value={gatewayToken}
                  onChange={(_, data) => setGatewayToken(data.value)}
                  autoComplete="off"
                />
              </Field>
              <div className={styles.inline}>
                <Badge
                  appearance="outline"
                  color={gatewayStatus === null ? "informative" : gatewayStatus ? "success" : "danger"}
                >
                  {t("settings.gatewayStatus")}:{" "}
                  {gatewayStatus === null ? t("common.loading") : gatewayStatus ? t("settings.online") : t("settings.offline")}
                </Badge>
                <Button size="small" appearance="subtle" onClick={() => void probeGateway()}>
                  {t("settings.recheck")}
                </Button>
              </div>

              <div className={styles.row}>
                <Label>
                  {t("settings.temperature")}：{draft.temperature.toFixed(2)}
                </Label>
                <Slider
                  min={0}
                  max={2}
                  step={0.05}
                  value={draft.temperature}
                  onChange={(_, data) => patch("temperature", data.value)}
                />
              </div>

              <Field label={t("settings.maxTokens")}>
                <Input
                  type="number"
                  value={String(draft.maxTokens)}
                  onChange={(_, data) => patch("maxTokens", Number(data.value) || DEFAULT_SETTINGS.maxTokens)}
                />
              </Field>

              <Field label={t("settings.language")}>
                <select
                  value={draft.locale}
                  onChange={(event) => patch("locale", event.target.value as Settings["locale"])}
                  className={styles.select}
                >
                  <option value="zh-CN">{t("settings.localeZh")}</option>
                  <option value="en-US">English</option>
                </select>
              </Field>

              {/*
                保留天数与磁盘上限由 **Gateway** 决定，不是任务窗格。
                之前这里有两个输入框，但它们的值从来没有被发送出去——
                用户改了以为生效，实际一切照 Gateway 的默认值走。
                现在改成只读展示 Gateway 的真实统计。
              */}
              <Field label={t("settings.snapshotUsage")} hint={t("settings.snapshotUsageHint")}>
                <div className={styles.inline}>
                  <Text size={200}>
                    {snapshotStats === null
                      ? t("common.loading")
                      : "error" in snapshotStats
                        ? snapshotStats.error
                        : t("settings.snapshotStats", {
                            count: snapshotStats.count,
                            used: (snapshotStats.totalBytes / 1024 / 1024).toFixed(1),
                            limit: Math.round(snapshotStats.limitBytes / 1024 / 1024),
                            days: snapshotStats.retentionDays,
                          })}
                  </Text>
                  <Button size="small" appearance="subtle" onClick={() => void probeSnapshots()}>
                    {t("settings.recheck")}
                  </Button>
                </div>
              </Field>

              <div className={styles.inline}>
                <Switch
                  checked={draft.persistSnapshots}
                  onChange={(_, data) => patch("persistSnapshots", data.checked)}
                  label={t("settings.persistSnapshots")}
                />
              </div>
              <div className={styles.hint}>{t("settings.persistSnapshotsHint")}</div>

              <div className={styles.actions}>
                <Button appearance="primary" onClick={save}>
                  {t("settings.save")}
                </Button>
              </div>
            </div>
          </AccordionPanel>
        </AccordionItem>

        <AccordionItem value="services">
          <AccordionHeader>{t("settings.localServices")}</AccordionHeader>
          <AccordionPanel>
            <div className={styles.panel}>
              <Text weight="semibold">{t("diag.comBridge")}</Text>
              <Field label={t("settings.bridgeUrl")} hint={t("settings.bridgeHint")}>
                <Input value={bridgeUrl} onChange={(_, data) => setBridgeUrl(data.value)} />
              </Field>
              <Field label={t("settings.bridgeToken")} hint={t("settings.tokenHint")}>
                <Input
                  type="password"
                  value={bridgeToken}
                  onChange={(_, data) => setBridgeToken(data.value)}
                  autoComplete="off"
                />
              </Field>
              <div className={styles.inline}>
                <Badge
                  appearance="outline"
                  color={bridgeStatus === null ? "informative" : bridgeStatus ? "success" : "danger"}
                >
                  {t("settings.bridgeStatus")}:{" "}
                  {bridgeStatus === null ? t("common.loading") : bridgeStatus ? t("settings.online") : t("settings.offline")}
                </Badge>
                <Button size="small" appearance="subtle" onClick={() => void probeBridge()}>
                  {t("settings.recheck")}
                </Button>
              </div>

              <Divider />

              {/*
                PDF Analyzer 单独一组：它是可选服务（用户可以不装），
                但一旦装了，"留白测量"这个工具才真正可用。
              */}
              <Text weight="semibold">{t("settings.pdfSection")}</Text>
              <Field label={t("settings.pdfUrl")} hint={t("settings.pdfHint")}>
                <Input value={pdfUrl} onChange={(_, data) => setPdfUrl(data.value)} />
              </Field>
              <Field label={t("settings.pdfToken")} hint={t("settings.tokenHint")}>
                <Input
                  type="password"
                  value={pdfToken}
                  onChange={(_, data) => setPdfToken(data.value)}
                  autoComplete="off"
                />
              </Field>
              <div className={styles.inline}>
                <Badge appearance="outline" color={pdfStatus === null ? "informative" : pdfStatus ? "success" : "danger"}>
                  {t("settings.pdfStatus")}:{" "}
                  {pdfStatus === null ? t("common.loading") : pdfStatus ? t("settings.online") : t("settings.offline")}
                </Badge>
                <Button size="small" appearance="subtle" onClick={() => void probePdf()}>
                  {t("settings.recheck")}
                </Button>
              </div>

              <div className={styles.actions}>
                <Button appearance="primary" onClick={save}>
                  {t("settings.save")}
                </Button>
              </div>
            </div>
          </AccordionPanel>
        </AccordionItem>
      </Accordion>

      <div className={styles.hint}>{t("settings.footerNote")}</div>
    </div>
  );
}
