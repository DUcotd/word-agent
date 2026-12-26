import React, { Suspense, lazy, useState } from "react";
import { Badge, Button, MessageBar, MessageBarBody, Tab, TabList, makeStyles, tokens } from "@fluentui/react-components";
import {
  Chat20Regular,
  DocumentBulletList20Regular,
  DocumentSparkle20Regular,
  History20Regular,
  Pulse20Regular,
  Settings20Regular,
} from "@fluentui/react-icons";
import type { OfficeHostInfo } from "./office/host.js";
import type { AppController } from "./controllers/appController.js";
import { useAppBootstrap } from "./hooks/useAppBootstrap.js";
import { ChatPanel } from "./ui/ChatPanel.js";
import { SettingsPanel } from "./ui/SettingsPanel.js";
/**
 * 诊断页按需加载。
 *
 * 为什么单独拆：诊断面板包含能力矩阵、性能基线、PDF/快照探测与报告生成，
 * 是包里最大的一块，但它**不在首屏路径上**——用户打开侧栏是为了聊天，
 * 不是来看能力矩阵的。把它留在主包里会让冷启动多背几百 KB。
 */
const DiagnosticsPanel = lazy(() =>
  import("./diagnostics/DiagnosticsPanel.js").then((m) => ({ default: m.DiagnosticsPanel })),
);
import {
  AppStoreProvider,
  selectBanner,
  selectBusy,
  selectOperationLog,
  selectPlanExecution,
  selectSession,
  selectSettings,
  selectSnapshot,
  selectSnapshotWarnings,
  useAppDispatch,
  useAppSelector,
} from "./state/store.js";
import { t } from "./i18n/index.js";
import { DocumentMap } from "./ui/DocumentMap.js";
import { ConversationList } from "./ui/ConversationList.js";
import { OperationLog } from "./ui/OperationLog.js";

/**
 * 索引上限随启动控制器迁到 appController.ts；这里保留导出，
 * 避免依赖 App 常量的调用方（测试、诊断）改 import。
 */
export { MAX_INDEXED_PARAGRAPHS } from "./controllers/appController.js";

export type ShellTab = "chat" | "map" | "history" | "diagnostics" | "settings";

const SHELL_TABS = [
  { value: "chat", label: "app.tab.chat", Icon: Chat20Regular },
  { value: "map", label: "app.tab.map", Icon: DocumentBulletList20Regular },
  { value: "history", label: "app.tab.history", Icon: History20Regular },
  { value: "diagnostics", label: "app.tab.diagnostics", Icon: Pulse20Regular },
  { value: "settings", label: "app.tab.settings", Icon: Settings20Regular },
] as const;

const useStyles = makeStyles({
  operationDetails: { flexShrink: 0, maxHeight: "28%", overflowY: "auto", borderTop: `1px solid ${tokens.colorNeutralStroke2}`, padding: "6px var(--wa-pane-padding)" },
  operationSummary: { cursor: "pointer", fontSize: "11px", opacity: 0.8, userSelect: "none" },
  /*
   * 横幅必须能换行。
   *
   * MessageBar 的正文默认不换行，而我们的文案（索引降级、错误建议）
   * 往往有上百字——在 320px 的侧栏里会被右侧裁掉，用户只看到半句话，
   * 正好丢掉"该怎么办"那一半。
   */
  banner: { margin: "8px var(--wa-pane-padding) 0", minWidth: 0 },
  bannerBody: { wordBreak: "break-word", overflowWrap: "anywhere", whiteSpace: "normal", lineHeight: 1.5, display: "flex", alignItems: "flex-start", gap: "6px" },
  bannerText: { flex: 1, minWidth: 0 },
  bannerClose: { flexShrink: 0 },
  loading: { padding: "16px", fontSize: "12px", opacity: 0.7 },
});

/**
 * 初始标签页从 URL 的 ?tab= 读取。
 *
 * 为什么需要：功能区的「诊断」按钮与「打开 Word Agent」打开的是同一个任务窗格，
 * 如果不带参数，用户点「诊断」得到的是聊天界面——按钮名字与实际行为不符。
 * 带上 ?tab=diagnostics 后，两个入口才能各自落到正确的页面。
 *
 * 只接受已知取值：URL 是外部输入，直接塞进 state 会让类型假设失效。
 */
function readInitialTab(): ShellTab {
  try {
    const requested = new URLSearchParams(window.location.search).get("tab");
    const allowed: ShellTab[] = ["chat", "map", "history", "diagnostics", "settings"];
    return allowed.includes(requested as ShellTab) ? (requested as ShellTab) : "chat";
  } catch {
    return "chat";
  }
}

/**
 * 任务窗格外壳。
 *
 * 窄侧栏（~320px）是默认场景：所有布局都用 flex-wrap 与 100% 宽度，
 * 不使用固定列宽，也不需要使用 hover 才能发现的操作。
 *
 * M3 起这里只做组合与渲染：启动、文档读取、重建与事件编排都在
 * useAppBootstrap + AppController 里；状态通过 selector 按需订阅。
 */
function Shell({ host, controller }: { host: OfficeHostInfo; controller?: AppController }): React.ReactElement {
  const styles = useStyles();
  const dispatch = useAppDispatch();
  const banner = useAppSelector(selectBanner);
  const busy = useAppSelector(selectBusy);
  const operationLog = useAppSelector(selectOperationLog);
  const planExecution = useAppSelector(selectPlanExecution);
  const session = useAppSelector(selectSession);
  const settings = useAppSelector(selectSettings);
  const snapshot = useAppSelector(selectSnapshot);
  const storedWarnings = useAppSelector(selectSnapshotWarnings);
  const {
    undoAvailable,
    rebuildDocumentView,
    handleAfterUndoRedo,
    handleAfterRestore,
    readChatDocument,
    revealDocumentNode,
  } = useAppBootstrap(host, controller);
  const [openGatewaySettings, setOpenGatewaySettings] = useState(false);
  const [tab, setTab] = useState<ShellTab>(readInitialTab);

  /*
   * 同一条降级说明只展示一次。即使上层某条路径重复追加了警告，
   * 界面也不应该把同一句话渲染成两个问题。
   */
  const snapshotWarnings = [...new Set(storedWarnings)];

  return (
    <div className="wa-shell" lang={settings.locale}>
      <header className="wa-shell-header">
        <div className="wa-shell-masthead">
          <div className="wa-shell-wordmark">
            <span className="wa-shell-mark" aria-hidden="true"><DocumentSparkle20Regular /></span>
            <span>{t("app.title")}</span>
          </div>
          {host.isWord && (
            <div className="wa-shell-status">
              {(session?.readOnly ?? host.readOnly) && (
                <Badge appearance="tint" color="warning" size="small">{t("app.readonly")}</Badge>
              )}
              <span className="wa-host-status" title={`${host.host} · ${host.platform} · ${host.officeVersion}`}>
                <span className="wa-host-dot" aria-hidden="true" />
                {t("app.hostConnected")}
              </span>
            </div>
          )}
        </div>
        <TabList
          className="wa-shell-nav"
          aria-label={t("app.navigation")}
          selectedValue={tab}
          onTabSelect={(_, data) => { setOpenGatewaySettings(false); setTab(data.value as ShellTab); }}
          size="small"
        >
          {SHELL_TABS.map(({ value, label, Icon }) => (
            <Tab key={value} value={value} id={`wa-tab-${value}`} aria-controls="wa-panel" className="wa-shell-tab"
              disabled={value === "history" && (busy || planExecution?.status === "running")}>
              <span className="wa-shell-tab-label">
                <Icon aria-hidden="true" />
                <span>{t(label)}</span>
              </span>
            </Tab>
          ))}
        </TabList>
      </header>
      {banner && (
        <div className={styles.banner}>
          <MessageBar intent={banner.kind === "error" ? "error" : banner.kind === "warning" ? "warning" : "info"}>
            <MessageBarBody className={styles.bannerBody}>
              <span className={styles.bannerText}>{banner.message}</span>
              <Button
                className={styles.bannerClose}
                appearance="transparent"
                size="small"
                aria-label={t("common.close")}
                onClick={() => dispatch({ type: "banner/set", banner: null })}
              >
                ×
              </Button>
            </MessageBarBody>
          </MessageBar>
        </div>
      )}
      {/*
        读取警告必须显示。
        之前 snapshotWarnings 存进了 store 却没有任何地方渲染——
        而里面装的正是"只索引了前 N 段""某批次同步失败"这类
        **用户必须知道才能正确判断 AI 行为**的信息。
        静默丢弃比不收集更糟：收集了却不用，等于给了自己一个错觉。
      */}
      {snapshotWarnings.length > 0 && (
        <div className={styles.banner}>
          <MessageBar intent="warning">
            <MessageBarBody className={styles.bannerBody}>
              {snapshotWarnings.slice(0, 2).join("；")}
              {snapshotWarnings.length > 2 ? t("banner.moreWarnings", { n: snapshotWarnings.length - 2 }) : ""}
            </MessageBarBody>
          </MessageBar>
        </div>
      )}
      <div
        id="wa-panel"
        role="tabpanel"
        aria-labelledby={`wa-tab-${tab}`}
        className={tab === "chat" ? "wa-shell-body wa-shell-body-chat" : "wa-shell-body"}
      >
        <div className="wa-chat-tab" hidden={tab !== "chat"}>
            <ChatPanel
              active={tab === "chat"}
              undoAvailable={undoAvailable}
              onAfterUndo={() => void handleAfterUndoRedo()}
              onDocumentChanged={() => void rebuildDocumentView()}
              readDocument={readChatDocument}
              onOpenSettings={() => { setOpenGatewaySettings(true); setTab("settings"); }}
            />
            {operationLog.length > 0 && (
              <details className={styles.operationDetails}>
                <summary className={styles.operationSummary}>
                  {t("log.title")}（{operationLog.length}）
                </summary>
                <OperationLog
                  entries={operationLog}
                  showTitle={false}
                  undoAvailable={undoAvailable}
                  // 恢复前要核对文档身份：历史会话里的快照属于**当时**那份文档。
                  currentDocumentId={session?.officeDocumentId ?? null}
                  onAfterUndoRedo={() => void handleAfterUndoRedo()}
                  onAfterRestore={() => void handleAfterRestore()}
                />
              </details>
            )}
        </div>
        {tab === "map" && (
          <DocumentMap
            snapshot={snapshot}
            onRefresh={() => void rebuildDocumentView()}
            /*
              点击节点跳到该段落：地图的价值不只是"看见结构"，
              而是"从结构直接跳到正文"。只显示不跳转，用户还得自己回 Word 里找。
            */
            onSelect={(node) => void revealDocumentNode(node.anchorId)}
          />
        )}
        {tab === "history" && <ConversationList />}
        {tab === "diagnostics" && (
          <Suspense fallback={<div className={styles.loading}>{t("common.loading")}</div>}>
            <DiagnosticsPanel />
          </Suspense>
        )}
        {tab === "settings" && <SettingsPanel openGateway={openGatewaySettings} />}
      </div>
    </div>
  );
}

export interface AppProps {
  host: OfficeHostInfo;
  /**
   * 启动控制器；仅测试注入假实现。生产由 main.tsx 只传 host，使用共享单例。
   */
  controller?: AppController;
}

/** 顶层组件：提供 store，再渲染 Shell。 */
export function App({ host, controller }: AppProps): React.ReactElement {
  return (
    <AppStoreProvider>
      <Shell host={host} controller={controller} />
    </AppStoreProvider>
  );
}
