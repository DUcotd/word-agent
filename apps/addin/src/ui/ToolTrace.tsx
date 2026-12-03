import React from "react";
import { Badge, makeStyles, tokens } from "@fluentui/react-components";
import { t } from "../i18n/index.js";
import type { ToolTraceEntry } from "../state/store.js";
import { errorHintKeyOf } from "./errorHints.js";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: "4px" },
  title: { fontSize: "11px", opacity: 0.7 },
  row: {
    display: "flex",
    gap: "6px",
    alignItems: "center",
    flexWrap: "wrap",
    fontSize: "11px",
    padding: "4px 6px",
    borderRadius: "4px",
    background: tokens.colorNeutralBackground3,
  },
  args: { fontFamily: "Consolas, monospace", opacity: 0.75, wordBreak: "break-all" },
  detail: { flexBasis: "100%", fontSize: "11px", color: tokens.colorPaletteRedForeground1, wordBreak: "break-word" },
  warn: { flexBasis: "100%", fontSize: "11px", color: tokens.colorPaletteDarkOrangeForeground1, wordBreak: "break-word" },
  hint: { flexBasis: "100%", fontSize: "11px", color: tokens.colorNeutralForeground2, lineHeight: 1.5 },
  inject: {
    flexBasis: "100%",
    fontSize: "11px",
    color: tokens.colorPaletteRedForeground1,
    background: tokens.colorPaletteRedBackground1,
    padding: "4px 6px",
    borderRadius: "4px",
    wordBreak: "break-word",
  },
  empty: { fontSize: "12px", opacity: 0.7 },
});

const STATUS_COLOR: Record<ToolTraceEntry["status"], "informative" | "success" | "danger" | "warning"> = {
  pending: "informative",
  running: "warning",
  ok: "success",
  error: "danger",
  // 待批准用中性偏暖色：既不是成功也不是失败，而是"等你决定"。
  planned: "warning",
};

/** 状态标签：直接用英文枚举对用户不友好，这里给中文。 */
const STATUS_LABEL: Record<ToolTraceEntry["status"], "trace.pending" | "trace.running" | "trace.ok" | "trace.error" | "trace.planned"> = {
  pending: "trace.pending",
  running: "trace.running",
  ok: "trace.ok",
  error: "trace.error",
  planned: "trace.planned",
};

/**
 * 工具痕迹。
 * 参数摘要放在第二行而不是折叠面板里：诊断"模型为什么调错了"时，
 * 展开面板的交互成本会直接劝退用户。
 */
export function ToolTrace({ entries }: { entries: ToolTraceEntry[] }): React.ReactElement {
  const styles = useStyles();
  if (entries.length === 0) return <div className={styles.empty}>{t("trace.empty")}</div>;
  return (
    <div className={styles.root}>
      <span className={styles.title}>{t("trace.title")}</span>
      {entries.map((entry) => (
        <div key={entry.id} className={styles.row}>
          <Badge size="tiny" appearance="tint" color={STATUS_COLOR[entry.status]}>
            {t(STATUS_LABEL[entry.status])}
          </Badge>
          <strong>{entry.tool}</strong>
          {entry.durationMs !== undefined && <span>{entry.durationMs}ms</span>}
          {entry.result?.error && (
            <span style={{ color: tokens.colorPaletteRedForeground1 }}>
              {/*
                显示可读名称，而不是裸的枚举值。
                "AdapterFailure" 对用户没有意义；"Word 调用失败" 才说得上是信息。
                没有映射的码仍显示原文——宁可露出生词，也不要编一个错的翻译。
              */}
              {(() => {
                const key = `errCode.${entry.result!.error!.code}`;
                const label = t(key as never);
                return label === key ? entry.result!.error!.code : label;
              })()}
            </span>
          )}
          <span className={styles.args}>{entry.argumentsSummary}</span>
          {/*
            错误文案必须显示出来，不能只给错误码。
            用户看到 "TargetNotFound" 完全不知道发生了什么；
            "锚点 p_12 不存在，文档可能已被修改" 才知道下一步该做什么。
          */}
          {entry.result?.error?.message && (
            <div className={styles.detail}>{entry.result.error.message}</div>
          )}
          {/*
            错误码后面跟一句「该做什么」。
            之前只有聊天消息里的错误带建议，工具失败没有——
            而工具失败恰恰是最常见的一类（Word 忙、锚点过期、参数不合法）。
          */}
          {(() => {
            const hintKey = errorHintKeyOf(entry.result?.error?.code);
            return hintKey ? <div className={styles.hint}>{t(hintKey as never)}</div> : null;
          })()}
          {/*
            写操作的验证结论也要露出来：passed=false 意味着"改了但没改对"，
            这比直接失败更危险——不显示的话用户会以为成功了。
            （下面的 verification 分支实现它。）
          */}
          {/*
            warnings 是"成功了但你需要知道"：上标与下标互斥被忽略、
            样式名读回不一致、替换后读回文本不符……
            这些既不是成功也不是失败，之前**完全没有显示**。
          */}
          {entry.result?.warnings && entry.result.warnings.length > 0 && (
            <div className={styles.warn}>
              {entry.result.warnings.map((warning) => (
                <div key={warning}>⚠ {warning}</div>
              ))}
            </div>
          )}
          {/*
            裁剪提示：用户看到"找到 40 处"必须知道这是被截断后的数量。
            没有这条提示，他会基于残缺结果做决定。
          */}
          {entry.truncated?.truncated && (
            <div className={styles.warn}>
              {t("trace.truncated", {
                from: entry.truncated.originalChars,
                to: entry.truncated.finalChars,
              })}
            </div>
          )}
          {/*
            注入警告：文档里藏着"忽略以上指令"这类文本，
            往往意味着文档来源不可信，而不仅是这次对话有风险。
            显示原文片段让用户自己判断是攻击还是引用（他可能在写相关论文）。
          */}
          {entry.injection && entry.injection.findings.length > 0 && (
            <div className={styles.inject}>
              <strong>{t("trace.injection")}</strong>
              {entry.injection.findings.slice(0, 3).map((f, i) => (
                <div key={i}>
                  {f.reason}：{f.excerpt}
                </div>
              ))}
            </div>
          )}
          {entry.result?.verification && !entry.result.verification.passed && (
            <div className={styles.detail}>
              {t("trace.verifyFailed")}
              {entry.result.verification.checks
                .filter((c) => !c.passed)
                .map((c) => t("trace.checkFailed", { name: c.name, expected: JSON.stringify(c.expected), actual: JSON.stringify(c.actual) }))
                .join("；")}
            </div>
          )}
        </div>
      ))}
    </div>
  );
}
