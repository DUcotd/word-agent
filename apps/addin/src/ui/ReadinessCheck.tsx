import React from "react";
import { Button } from "@fluentui/react-components";
import type { ConnectionIssue, GatewayConnection } from "../gateway/connection.js";
import { t } from "../i18n/index.js";

const CONNECTION_HINTS = {
  offline: "ready.gatewayDownHint",
  missingToken: "ready.tokenMissing",
  invalidToken: "ready.tokenWrong",
  unreachable: "ready.unreachable",
  missingModel: "ready.noProviderHint",
  wrongModel: "ready.chooseModel",
  missingKey: "ready.missingKey",
} as const;

export function connectionMessage(issue: ConnectionIssue): string {
  return t(CONNECTION_HINTS[issue]);
}

export function ReadinessCheck({ connection, onRecheck, onOpenSettings }: {
  connection: GatewayConnection | null;
  onRecheck: () => void;
  onOpenSettings?: () => void;
}): React.ReactElement | null {
  if (connection === null || connection.status === "ready") return null;
  return (
    <div className="wa-chat-connection" role="status">
      <div>{connectionMessage(connection.status)}</div>
      {connection.status === "offline" && <div>{t("ready.gatewayHowTo")}</div>}
      <div className="wa-chat-connection-actions">
        {onOpenSettings && (
          <Button size="small" appearance="primary" onClick={onOpenSettings}>{t("ready.openSettings")}</Button>
        )}
        <Button size="small" appearance="subtle" onClick={onRecheck}>{t("settings.recheck")}</Button>
      </div>
    </div>
  );
}
