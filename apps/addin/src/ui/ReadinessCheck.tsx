import React, { useCallback, useEffect, useState } from "react";
import { Badge, Button, Spinner, Text, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n/index.js";
import { GatewayClient } from "../gateway/client.js";
import { loadGatewayToken } from "../state/settings.js";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
    padding: "10px 12px",
    borderRadius: "6px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    background: tokens.colorNeutralBackground2,
    fontSize: "12px",
  },
  row: { display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" },
  label: { flex: 1, minWidth: "120px" },
  hint: { fontSize: "11px", color: tokens.colorNeutralForeground3, lineHeight: 1.5 },
  done: { color: tokens.colorPaletteGreenForeground1, fontSize: "11px" },
});

type CheckState = "checking" | "ok" | "fail";

interface Readiness {
  gateway: CheckState;
  auth: CheckState;
  provider: CheckState;
  detail: string;
}

/**
 * 把 health + 鉴权探针的结果翻译成检查清单的状态。
 *
 * 抽成纯函数是为了能在 Node 里断言——"什么情况下该报错、报什么"
 * 是这块 UI 唯一需要动脑的地方，渲染反而没什么可测的。
 *
 * 为什么必须有 auth 这一项：`/health` 不鉴权，所以它成功了完全不代表
 * token 是对的。真实发生过：检查清单三项全绿，用户一开口就 401，
 * 而 401 的原因（第一次使用还没填 token）他根本猜不到。
 */
export function interpretHealth(
  health: { ok: boolean; providers: number } | null,
  messages: { gatewayDown: string; noProvider: string; unauthorized: string; providerMismatch?: string },
  auth: "ok" | "unauthorized" | "unreachable" = "ok",
): Readiness {
  if (!health || !health.ok) {
    return { gateway: "fail", auth: "fail", provider: "fail", detail: messages.gatewayDown };
  }
  if (auth === "unauthorized") {
    // Gateway 活着但拒绝了我们：只可能是 token 问题，其他都不用查。
    return { gateway: "ok", auth: "fail", provider: "fail", detail: messages.unauthorized };
  }
  if (health.providers === 0) {
    return { gateway: "ok", auth: "ok", provider: "fail", detail: messages.noProvider };
  }
  /*
   * 有模型 ≠ 你选的那个存在。
   *
   * 默认设置里写的是 `openai-compatible` / `gpt-4o-mini`，而 Gateway 上注册的
   * 可能是 `sheapi` / `deepseek-v4-pro`。两者不一致时检查清单会全绿，
   * 第一句话却得到 ProviderNotFound——用户完全不知道"配了模型"和"配对了模型"是两件事。
   */
  if (messages.providerMismatch) {
    return { gateway: "ok", auth: "ok", provider: "fail", detail: messages.providerMismatch };
  }
  return { gateway: "ok", auth: "ok", provider: "ok", detail: "" };
}

/**
 * 首次使用检查清单。
 *
 * 为什么需要：新用户打开侧栏看到的是一个聊天框，输入一句话后
 * 得到的却是"无法连接 Gateway：Failed to fetch"。
 * 这句话对开发者有用，对用户毫无意义——他不知道 Gateway 是什么，
 * 更不知道该先启动它。
 *
 * 所以在空对话时就把三件事摊开说清楚：服务在不在、有没有配模型、能不能用。
 * 全部就绪时整块**不显示**（不打扰老用户）。
 */
export function ReadinessCheck({
  gatewayUrl,
  providerId,
  onOpenSettings,
}: {
  /** 当前配置的 Gateway 地址（由父组件从 settings 传入，保证与聊天用的是同一个）。 */
  gatewayUrl: string;
  /** 当前设置的 Provider ID。用于检查它是否真的在 Gateway 上注册过。 */
  providerId?: string;
  onOpenSettings?: () => void;
}): React.ReactElement | null {
  const styles = useStyles();
  const [state, setState] = useState<Readiness>({ gateway: "checking", auth: "checking", provider: "checking", detail: "" });

  const probe = useCallback(async () => {
    setState({ gateway: "checking", auth: "checking", provider: "checking", detail: "" });
    const token = loadGatewayToken();
    const client = new GatewayClient({ baseUrl: gatewayUrl, token });
    const health = await client.health();
    // 只有 Gateway 活着才值得去探鉴权：连不上时探也只会得到 unreachable。
    const auth = health?.ok ? await client.probeAuth() : "unreachable";

    // 鉴权通过后才有必要核对 Provider ID 是否真的注册过。
    let providerMismatch: string | undefined;
    if (auth === "ok" && providerId) {
      const list = await client.listProviders();
      if (list && list.length > 0 && !list.some((item) => item.id === providerId)) {
        providerMismatch = t("ready.providerMismatch", {
          configured: providerId,
          available: list.map((item) => item.id).join("、"),
        });
      }
    }

    setState(
      interpretHealth(
        health,
        {
          gatewayDown: t("ready.gatewayDownHint"),
          noProvider: t("ready.noProviderHint"),
          unauthorized: token.trim().length === 0 ? t("ready.tokenMissing") : t("ready.tokenWrong"),
          ...(providerMismatch ? { providerMismatch } : {}),
        },
        auth,
      ),
    );
  }, [gatewayUrl, providerId]);

  useEffect(() => {
    void probe();
  }, [probe]);

  // 全部就绪时不占用空间：老用户不需要每次开侧栏都看一遍"一切正常"。
  if (state.gateway === "ok" && state.auth === "ok" && state.provider === "ok") return null;

  return (
    <div className={styles.root}>
      <div className={styles.row}>
        <Text weight="semibold">{t("ready.title")}</Text>
        <Button size="small" appearance="subtle" onClick={() => void probe()}>
          {t("settings.recheck")}
        </Button>
      </div>

      <div className={styles.row}>
        {state.gateway === "checking" ? (
          <Spinner size="extra-tiny" />
        ) : (
          <Badge size="tiny" appearance="tint" color={state.gateway === "ok" ? "success" : "danger"}>
            {state.gateway === "ok" ? "✓" : "✕"}
          </Badge>
        )}
        <span className={styles.label}>{t("ready.gateway")}</span>
      </div>

      {state.gateway === "fail" && (
        <>
          <div className={styles.hint}>{state.detail}</div>
          <div className={styles.hint}>{t("ready.gatewayHowTo")}</div>
        </>
      )}

      {/* 鉴权单独一行：Gateway 连得上 ≠ token 是对的。 */}
      {state.gateway === "ok" && (
        <div className={styles.row}>
          {state.auth === "checking" ? (
            <Spinner size="extra-tiny" />
          ) : (
            <Badge size="tiny" appearance="tint" color={state.auth === "ok" ? "success" : "danger"}>
              {state.auth === "ok" ? "✓" : "✕"}
            </Badge>
          )}
          <span className={styles.label}>{t("ready.auth")}</span>
        </div>
      )}

      {state.auth === "fail" && <div className={styles.hint}>{state.detail}</div>}

      {state.gateway === "ok" && state.auth === "ok" && (
        <div className={styles.row}>
          {state.provider === "checking" ? (
            <Spinner size="extra-tiny" />
          ) : (
            <Badge size="tiny" appearance="tint" color={state.provider === "ok" ? "success" : "warning"}>
              {state.provider === "ok" ? "✓" : "!"}
            </Badge>
          )}
          <span className={styles.label}>{t("ready.provider")}</span>
        </div>
      )}

      {state.provider === "fail" && state.auth === "ok" && <div className={styles.hint}>{state.detail}</div>}

      {state.gateway === "ok" && state.auth === "ok" && state.provider === "ok" && (
        <div className={styles.done}>{t("ready.allGood")}</div>
      )}

      {onOpenSettings && (
        <div className={styles.row}>
          <Button size="small" appearance="primary" onClick={onOpenSettings}>
            {t("ready.openSettings")}
          </Button>
        </div>
      )}
    </div>
  );
}
