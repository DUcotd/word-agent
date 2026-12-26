import React, { useMemo } from "react";
import {
  Badge,
  Button,
  Card,
  Divider,
  MessageBar,
  MessageBarBody,
  Text,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import type { EditPlan } from "@word-agent/protocol";
import { targetAnchorIdsOf } from "@word-agent/engine";
import { t } from "../i18n/index.js";
import { usePlanCardController, type PlanCardControllerProps } from "../controllers/planController.js";
import { DiffView } from "./DiffView.js";
import { buildLocalizedPlanDiff, describePlanImpact } from "./planMessages.js";

const useStyles = makeStyles({
  /*
   * 计划卡限制在一个可视区域内：标题和操作按钮固定，真正长的操作清单/对照在中间滚动。
   * 否则用户点了「批准并执行」后，焦点会把底部按钮滚进视野，卡片顶部反而被裁掉。
   */
  card: { display: "flex", flexDirection: "column", gap: "6px", padding: "10px", maxHeight: "52vh", minHeight: 0, overflow: "hidden", boxSizing: "border-box" },
  headerRow: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap", flexShrink: 0 },
  scrollBody: { display: "flex", flexDirection: "column", gap: "6px", minHeight: 0, overflowY: "auto", overflowX: "hidden", paddingRight: "2px" },
  row: { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap" },
  label: { fontSize: "11px", opacity: 0.7, minWidth: "56px" },
  value: { fontSize: "12px", wordBreak: "break-word" },
  ops: { display: "flex", flexDirection: "column", gap: "4px", margin: 0, paddingLeft: "18px", fontSize: "12px" },
  actions: { display: "flex", gap: "6px", flexWrap: "wrap", flexShrink: 0, position: "sticky", bottom: 0, background: tokens.colorNeutralBackground1, paddingTop: "6px", zIndex: 1 },
  hint: { fontSize: "11px", opacity: 0.7 },
  result: { marginTop: "4px", maxHeight: "18vh", flexShrink: 0, overflowY: "auto", overflowWrap: "anywhere" },
  verifyFailed: { marginTop: "6px", fontSize: "12px", color: tokens.colorPaletteRedForeground1, lineHeight: 1.6 },
  warnList: { marginTop: "6px", fontSize: "12px", color: tokens.colorPaletteDarkOrangeForeground1, lineHeight: 1.6 },
});

const RISK_COLOR: Record<EditPlan["riskLevel"], "success" | "warning" | "danger"> = {
  low: "success",
  medium: "warning",
  high: "danger",
};

const RISK_LABEL: Record<EditPlan["riskLevel"], "plan.risk.low" | "plan.risk.medium" | "plan.risk.high"> = {
  low: "plan.risk.low",
  medium: "plan.risk.medium",
  high: "plan.risk.high",
};

/** 操作参数摘要：只显示前 3 个键，避免卡片在 320px 宽度下被撑爆。 */
export function summarizeArguments(args: Record<string, unknown>, maxKeys = 3): string {
  const entries = Object.entries(args).slice(0, maxKeys);
  const rendered = entries.map(([key, value]) => {
    const text = typeof value === "string" ? value : JSON.stringify(value);
    const trimmed = text.length > 40 ? `${text.slice(0, 40)}…` : text;
    return `${key}=${trimmed}`;
  });
  const rest = Object.keys(args).length - entries.length;
  return rest > 0 ? `${rendered.join(", ")} …(+${rest})` : rendered.join(", ");
}

/**
 * 预计影响：按**受影响的段落数**统计，而不是操作数。
 * 纯逻辑在 @word-agent/engine 的 planImpact；界面走 ./planMessages.ts 的 i18n 绑定。
 */
export { describeImpact } from "@word-agent/engine";

/**
 * EditPlan 卡片。
 *
 * 展示组件：只根据 props 与控制器返回的视图模型渲染，并在点击时调用控制器动作。
 * 批准/执行/撤销/操作记录/高风险确认等编排全部在 controllers/planController.ts 中，
 * 本文件不直接访问 Office、Gateway、IndexedDB 或 settings。
 */
export interface EditPlanCardProps extends PlanCardControllerProps {
  /** Agent 模式下任务范围授权是否已生效。 */
  scopeActive?: boolean;
  /** 用户点击"授权本任务"。 */
  onAuthorizeTask?: () => void;
  /** 用户收回授权。 */
  onRevokeTask?: () => void;
  /** 当前 Word 是否支持程序化撤销（WordApiDesktop 1.4）。 */
  undoAvailable?: boolean;
}

export function EditPlanCard(props: EditPlanCardProps): React.ReactElement {
  const { plan, scopeActive = false, onAuthorizeTask, onRevokeTask, previewDocument, selection } = props;
  const styles = useStyles();
  /*
   * 批准按钮的可用性由 plan.status 与 planHash 决定：只有 proposed/draft 可批准，
   * 且批准时记录的是**当前** planHash——计划内容一变，哈希就变，旧授权自动失效。
   * 这些派生状态与执行/撤销动作都在控制器里，组件只消费结果。
   */
  const { approved, approvable, busy, executing, execution, displayedStatus, documentIndex, runPlan, undoLastPlan, clearPlan } =
    usePlanCardController(props);
  /**
   * 撤销可用性由外部探测结果决定（WordApiDesktop 1.4）。
   * 这里接受 prop 而不是自己探测：探测需要碰 Word 对象模型，
   * 每张卡片各探一次既慢又浪费。
   */
  const undoAvailable = props.undoAvailable === true;

  /*
   * 三种情况必须分开说：
   * - 已知且为空   → 「无」（真的没有保护区）
   * - 已知且有内容 → 列出类型
   * - 未知         → 「无法确认」——绝不能显示成「无」，
   *                  那会让用户以为这份文档不需要保护，从而放心批准。
   */
  const protectedText = useMemo(() => {
    if (!plan.protectedRegionsKnown) return t("plan.protectedUnknown");
    if (plan.protectedRegions.length === 0) return t("common.none");
    return [...new Set(plan.protectedRegions.map((r) => r.type === "references" ? t("plan.references") : r.type))].join("、");
  }, [plan.protectedRegions, plan.protectedRegionsKnown]);

  const beforeAfter = useMemo(
    () =>
      buildLocalizedPlanDiff(
        plan.operations.map((op) => ({ tool: op.tool, arguments: op.arguments as Record<string, unknown> })),
        previewDocument?.index ?? documentIndex,
        selection?.text,
      ),
    [documentIndex, plan.operations, previewDocument, selection],
  );
  const targets = useMemo(() => {
    if (!previewDocument || selection) return [];
    const ids = new Set(plan.operations.flatMap((operation) => targetAnchorIdsOf(operation.arguments)));
    return [...ids].flatMap((id) => {
      const node = previewDocument.index.getNode(id);
      return node?.text.trim() ? [{ id, text: node.text.trim() }] : [];
    });
  }, [plan.operations, previewDocument, selection]);

  return (
    <Card className={styles.card} appearance="outline">
      <div className={styles.headerRow}>
        <Text weight="semibold" size={200}>
          {t("plan.title")}
        </Text>
        <Badge appearance="tint" color={RISK_COLOR[plan.riskLevel]}>
          {t("plan.risk")}: {t(RISK_LABEL[plan.riskLevel])}
        </Badge>
        {/* 协议里是英文枚举（proposed / rolled_back…），用户看的是中文。 */}
        <Badge appearance="outline">{t(`planStatus.${displayedStatus}`)}</Badge>
        <Button
          size="small"
          appearance="transparent"
          aria-label={t("common.close")}
          disabled={executing}
          onClick={clearPlan}
        >
          ×
        </Button>
      </div>

      <div className={styles.scrollBody}>
        <div className={styles.row}>
          <span className={styles.label}>{t("plan.intent")}</span>
        <span className={styles.value}>{plan.intent}</span>
      </div>

      <div className={styles.row}>
        <span className={styles.label}>{t("plan.operations")}</span>
        <span className={styles.value}>{plan.operations.length}</span>
      </div>
      <ul className={styles.ops}>
        {plan.operations.map((op) => (
          <li key={op.operationId}>
            <strong>{op.tool}</strong>
            {op.mutating && <Badge size="tiny" appearance="tint" color="warning">{t("plan.writeBadge")}</Badge>} {op.description}
            <div className={styles.hint}>{summarizeArguments(op.arguments)}</div>
          </li>
        ))}
      </ul>

      <div className={styles.row}>
        <span className={styles.label}>{t("plan.protected")}</span>
        <span className={styles.value}>{protectedText}</span>
      </div>
      <div className={styles.row}>
        <span className={styles.label}>{t("plan.impact")}</span>
        <span className={styles.value}>{describePlanImpact(plan.operations)}</span>
      </div>
      {targets.length > 0 && (
        <details>
          <summary>{t("plan.targetParagraphs", { n: targets.length })}</summary>
          <ul className={styles.ops}>
            {targets.slice(0, 8).map(({ id, text }) => (
              <li key={id}>{text.length > 100 ? `${text.slice(0, 100)}…` : text}</li>
            ))}
          </ul>
          {targets.length > 8 && <div className={styles.hint}>{t("plan.targetSample", { shown: 8 })}</div>}
        </details>
      )}

      {beforeAfter && (
        <>
          <Divider />
          <DiffView before={beforeAfter.before} after={beforeAfter.after} />
        </>
      )}

      </div>

      <div className={styles.actions}>
        <Button
          size="small"
          appearance="primary"
          disabled={!approvable || executing || busy}
          onClick={() => void runPlan("execute")}
        >
          {executing ? t("plan.executing") : t("plan.approve")}
        </Button>
        {/*
          试运行：所有写工具都支持 dryRun，走同一条代码路径但停在写入之前。
          用户在点"批准"之前能看到"会改成什么样"，而不是只看到"改 12 个段落"。
        */}
        <Button
          size="small"
          appearance="secondary"
          disabled={!approvable || executing || busy}
          title={t("plan.dryRunHint")}
          onClick={() => void runPlan("dryRun")}
        >
          {t("plan.dryRun")}
        </Button>
        <Button size="small" appearance="secondary" disabled={executing || busy} onClick={clearPlan}>
          {t("plan.reject")}
        </Button>
        {/*
          任务授权入口只在自主模式下出现，且必须由用户显式点击。
          它解决的问题：自主模式下每一轮都弹计划卡片，用户被迫反复点"批准"，
          "自主"名不副实。授权后同任务内的写操作直接执行，越界仍会回到这里。
        */}
        {onAuthorizeTask && !scopeActive && (
          <Button size="small" appearance="outline" onClick={onAuthorizeTask}>
            {t("plan.authorizeTask")}
          </Button>
        )}
        {onRevokeTask && scopeActive && (
          <Button size="small" appearance="subtle" onClick={onRevokeTask}>
            {t("plan.revokeTask")}
          </Button>
        )}
      </div>
      {approved && <div className={styles.hint}>{t("plan.approved", { hash: plan.planHash.slice(0, 12) })}</div>}

      {/*
        执行结果卡片里直接给出"撤销这份计划"的入口。
        用户改完之后最后悔的时刻就是"刚点完批准"——把撤销放在结果旁边，
        比让用户去下面的操作记录里找要少两步。
      */}
      {execution?.status === "done" && (execution.undoSteps ?? 0) > 0 && undoAvailable && (
        <Button size="small" appearance="subtle" onClick={() => void undoLastPlan()}>
          {t("plan.undoRun")}
        </Button>
      )}

      {/*
        执行结果必须展示在这里，而不是只写进 store。
        用户点了"批准"之后最想知道的就是"到底改了没有、改了几处、有没有失败"——
        如果这些只存在于内部状态里，用户会以为按钮没反应。
      */}
      {execution && execution.status !== "running" && (
        <MessageBar intent={execution.status === "done" ? "success" : "error"} className={styles.result}>
          <MessageBarBody>
            {execution.message}
            {typeof execution.appliedCount === "number" && (
              <span className={styles.hint}>{t("plan.appliedCount", { n: execution.appliedCount ?? 0 })}</span>
            )}
            {/*
              校验失败必须单独、醒目地说出来。
              "改了但没改对"比"没改"更危险：用户看到绿色横幅就不会再检查文档。
            */}
            {(execution.verificationFailures ?? []).length > 0 && (
              <div className={styles.verifyFailed}>
                <strong>{t("plan.verifyFailedTitle")}</strong>
                {(execution.verificationFailures ?? []).map((item) => (
                  <div key={item}>· {item}</div>
                ))}
              </div>
            )}
            {/*
              warnings 是"成功了但你需要知道"。不显示的话，
              用户看到"5 个操作全部成功"就没有理由去核对文档。
            */}
            {(execution.warnings ?? []).length > 0 && (
              <div className={styles.warnList}>
                <strong>{t("plan.warnTitle")}</strong>
                {(execution.warnings ?? []).map((item) => (
                  <div key={item}>· {item}</div>
                ))}
              </div>
            )}
          </MessageBarBody>
        </MessageBar>
      )}
    </Card>
  );
}
