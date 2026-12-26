import React from "react";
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
import { t } from "../i18n/index.js";
import { useSettingsController, type SettingsAdapterOverrides } from "../controllers/settingsController.js";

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

export interface SettingsPanelProps {
  openGateway?: boolean;
  /** 测试注入点：默认使用真实 Gateway/Bridge/PDF 客户端与浏览器存储。 */
  adapters?: SettingsAdapterOverrides;
}

/**
 * 设置面板（纯展示层）。
 *
 * M3 起探活、模型服务注册、设置校验与持久化都在 settingsController 中；
 * 本组件只渲染视图模型并调用动作。安全约束（计划 9.1）不变：API Key 只经过内存，
 * **绝不**写进 console/错误文案或浏览器存储——错误提示只说"保存失败"，不回显密钥。
 */
export function SettingsPanel({ openGateway = false, adapters }: SettingsPanelProps): React.ReactElement {
  const styles = useStyles();
  const {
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
  } = useSettingsController({ openGateway, adapters });
  /*
   * 说明：表单草稿、探活状态与全部网络/存储编排都在 settingsController 中；
   * 本组件只负责渲染，通过上面的视图模型读取状态并调用动作。
   */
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
                  onClick={confirmConsent}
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
              onChange={(_, data) => setProviderField("baseUrl", data.value)}
            />
          </Field>

          <Field
            label={t("settings.apiKey")}
            hint={apiKeyOptional ? t("settings.apiKeyKeep") : t("settings.apiKeyHint")}
          >
            <Input
              type="password"
              value={providerDraft.apiKey}
              placeholder="sk-..."
              onChange={(_, data) => setProviderField("apiKey", data.value)}
            />
          </Field>

          <Field label={t("settings.modelName")}>
            <Input
              value={providerDraft.model}
              placeholder="deepseek-v4-pro"
              onChange={(_, data) => setProviderField("model", data.value)}
            />
          </Field>

          <Field label={t("settings.providerId")} hint={t("settings.providerIdHint")}>
            <Input
              value={providerDraft.id}
              placeholder="sheapi"
              onChange={(_, data) => setProviderField("id", data.value)}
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
                  onChange={(_, data) => updateMaxTokens(data.value)}
                />
              </Field>

              <Field label={t("settings.language")}>
                <select
                  value={draft.locale}
                  onChange={(event) => updateLocale(event.target.value)}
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
