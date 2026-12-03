import React, { useMemo, useState } from "react";
import { Button, Spinner, makeStyles, tokens } from "@fluentui/react-components";
import type { DocumentSnapshot, DocumentNode } from "@word-agent/protocol";
import { t } from "../i18n/index.js";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "6px" },
  header: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap" },
  title: { fontSize: "12px", fontWeight: 600 },
  counts: { display: "flex", gap: "8px", flexWrap: "wrap", fontSize: "11px", opacity: 0.8 },
  list: { display: "flex", flexDirection: "column", gap: "1px", maxHeight: "240px", overflowY: "auto" },
  item: {
    fontSize: "11px",
    padding: "2px 4px",
    borderRadius: "3px",
    cursor: "default",
    whiteSpace: "nowrap",
    overflow: "hidden",
    textOverflow: "ellipsis",
    borderLeft: `2px solid transparent`,
  },
  heading: { fontWeight: 600 },
  table: { color: tokens.colorPaletteBlueForeground2 },
  field: { color: tokens.colorPalettePurpleForeground2 },
  empty: { fontSize: "12px", opacity: 0.7 },
});

export interface DocumentMapProps {
  snapshot: DocumentSnapshot | null;
  loading?: boolean;
  onRefresh?: () => void;
  /** 点击节点时把锚点回传给上层（Phase 2 用于定位）。 */
  onSelect?: (node: DocumentNode) => void;
}

/** 按 outlineLevel 缩进，让章节层级在 320px 宽度下仍可辨认。 */
function indentFor(node: DocumentNode): number {
  if (node.type !== "heading" || node.outlineLevel === null) return 0;
  return Math.max(0, Math.min(5, node.outlineLevel - 1)) * 8;
}

/**
 * 文档地图：章节 / 段落 / 表格 / 域的可视化索引。
 * 只渲染前 300 个节点：任务窗格不是大纲导航器，超长列表在侧栏里没有可读性，
 * 完整浏览交给 Word 自己的导航窗格。
 */
export function DocumentMap({ snapshot, loading = false, onRefresh, onSelect }: DocumentMapProps): React.ReactElement {
  const styles = useStyles();
  const [filter, setFilter] = useState<"all" | "heading" | "table" | "field">("all");

  const counts = useMemo(() => {
    const nodes = snapshot?.nodes ?? [];
    return {
      headings: nodes.filter((n) => n.type === "heading").length,
      paragraphs: nodes.filter((n) => n.type === "paragraph").length,
      tables: nodes.filter((n) => n.type === "table").length,
      fields: nodes.filter((n) => n.type === "field").length,
    };
  }, [snapshot]);

  const visible = useMemo(() => {
    const nodes = snapshot?.nodes ?? [];
    const filtered =
      filter === "all"
        ? nodes.filter((n) => n.type !== "cell")
        : nodes.filter((n) => n.type === filter);
    return filtered.slice(0, 300);
  }, [filter, snapshot]);

  if (loading) {
    return (
      <div className={styles.root}>
        <Spinner size="tiny" label={t("map.loading")} />
      </div>
    );
  }

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <span className={styles.title}>{t("map.title")}</span>
        <Button size="small" appearance="subtle" onClick={onRefresh} disabled={!onRefresh}>
          {t("map.refresh")}
        </Button>
      </div>
      {!snapshot ? (
        <div className={styles.empty}>{t("map.empty")}</div>
      ) : (
        <>
          {/*
            计数同时充当筛选器：用户看到"表格 3"时最自然的动作就是点它看是哪 3 个。
            用 Fluent Button 而不是裸 <button style={{all:"unset"}}>：
            裸按钮会丢掉键盘焦点环与对比度，在 Word 的高对比度主题下几乎不可见。
          */}
          <div className={styles.counts}>
            {(
              [
                ["heading", "map.headings", counts.headings],
                ["all", "map.paragraphs", counts.paragraphs],
                ["table", "map.tables", counts.tables],
                ["field", "map.fields", counts.fields],
              ] as const
            ).map(([value, labelKey, count]) => (
              <Button
                key={value}
                size="small"
                appearance={filter === value ? "primary" : "subtle"}
                onClick={() => setFilter(value)}
              >
                {t(labelKey)} {count}
              </Button>
            ))}
          </div>
          <div className={styles.list}>
            {visible.map((node) => (
              <div
                key={node.anchorId}
                className={[styles.item, node.type === "heading" ? styles.heading : "", node.type === "table" ? styles.table : "", node.type === "field" ? styles.field : ""].join(" ")}
                style={{ paddingLeft: 4 + indentFor(node) }}
                title={`${node.anchorId} · ${node.type}`}
                onClick={() => onSelect?.(node)}
                role="button"
                tabIndex={0}
                onKeyDown={(event) => {
                  if (event.key === "Enter") onSelect?.(node);
                }}
              >
                {node.text.trim().length > 0 ? node.text : `(${node.type})`}
              </div>
            ))}
          </div>
        </>
      )}
    </div>
  );
}
