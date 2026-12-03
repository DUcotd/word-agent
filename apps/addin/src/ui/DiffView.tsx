import React from "react";
import { makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n/index.js";

const useStyles = makeStyles({
  root: { display: "grid", gridTemplateColumns: "1fr", gap: "6px" },
  sideBySide: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: "6px" },
  pane: { display: "flex", flexDirection: "column", gap: "2px", minWidth: 0 },
  title: { fontSize: "11px", opacity: 0.7 },
  body: {
    fontFamily: "Consolas, 'Cascadia Mono', monospace",
    fontSize: "11px",
    lineHeight: 1.5,
    whiteSpace: "pre-wrap",
    wordBreak: "break-word",
    background: tokens.colorNeutralBackground3,
    borderRadius: "4px",
    padding: "6px",
    maxHeight: "160px",
    overflowY: "auto",
  },
  empty: { fontSize: "12px", opacity: 0.7 },
});

export interface DiffViewProps {
  before: string;
  after: string;
  /** 窄侧栏（< 360px）时改为上下堆叠。 */
  stacked?: boolean;
}

/**
 * 修改前后对照。
 * 不做行级 diff 着色：在 320px 宽度下逐行 diff 反而更难读，
 * 这里优先保证"两边都能完整看到"，差异交给用户判断（高风险操作本来就要人工确认）。
 */
export function DiffView({ before, after, stacked = false }: DiffViewProps): React.ReactElement {
  const styles = useStyles();
  if (before.length === 0 && after.length === 0) {
    return <div className={styles.empty}>{t("diff.empty")}</div>;
  }
  return (
    <div className={stacked ? styles.root : styles.sideBySide}>
      <div className={styles.pane}>
        <span className={styles.title}>{t("diff.before")}</span>
        <div className={styles.body}>{before.length > 0 ? before : t("common.none")}</div>
      </div>
      <div className={styles.pane}>
        <span className={styles.title}>{t("diff.after")}</span>
        <div className={styles.body}>{after.length > 0 ? after : t("common.none")}</div>
      </div>
    </div>
  );
}
