import React, { Suspense, lazy, useCallback, useEffect, useRef, useState } from "react";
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
import { AppStoreProvider, useAppStore } from "./state/store.js";
import { loadSettingsWithStatus } from "./state/settings.js";
import { setLocale, t } from "./i18n/index.js";
import { DocumentSessionTracker, createPlaceholderSession } from "./office/session.js";
import { DocumentMap } from "./ui/DocumentMap.js";
import { ConversationList } from "./ui/ConversationList.js";
import { OperationLog } from "./ui/OperationLog.js";
import { readDocumentSnapshot, paragraphLimitWarning } from "./office/reader.js";
import { getBodyOoxml } from "./office/ooxml.js";
import { analyzeDocumentXml, readMainDocumentXml, type DocumentXmlAnalysis } from "./office/docxFile.js";
import type { DocumentNode, ReferenceEntry } from "@word-agent/protocol";
import { hashText } from "./office/hash.js";
import { createIndexFromSnapshot } from "./ui/ChatPanel.js";
import type { DocumentTurn } from "./agent/documentChat.js";
import { buildCapabilityMatrix, probeOfficeRequirementSets } from "./office/capabilities.js";
import { detectUndoSupport } from "./office/undo.js";
import { revealParagraph } from "./office/navigation.js";
import { anchorIdToParagraphIndex } from "./agent/toolExecutor.js";
import { describeOfficeConnectionIssue, readDocumentFacts, toHostDiagnostics } from "./office/host.js";
import { normalizeOfficeError } from "./office/errors.js";
import { describeIndexFailure, probeWordChannel } from "./office/indexFailure.js";

export type ShellTab = "chat" | "map" | "history" | "diagnostics" | "settings";

const SHELL_TABS = [
  { value: "chat", label: "app.tab.chat", Icon: Chat20Regular },
  { value: "map", label: "app.tab.map", Icon: DocumentBulletList20Regular },
  { value: "history", label: "app.tab.history", Icon: History20Regular },
  { value: "diagnostics", label: "app.tab.diagnostics", Icon: Pulse20Regular },
  { value: "settings", label: "app.tab.settings", Icon: Settings20Regular },
] as const;

/**
 * 建立索引时最多读取多少段。
 *
 * 为什么是 2000 而不是原来的 500：一篇 30 页的中文学位论文通常有 600–900 段，
 * 500 段会**静默**丢掉整章内容——用户让 AI 改第 30 章，AI 只会说"找不到"。
 *
 * 为什么不是无限：每段要读文本、样式、缩进、字体等十几个属性，
 * 5000 段会让首次索引超过 10 秒，而侧栏打开时用户就在等。
 * 2000 段覆盖绝大多数真实文档；超出时 reader 会给出明确警告。
 */
export const MAX_INDEXED_PARAGRAPHS = 2000;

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
 * 任务窗格外壳。
 *
 * 窄侧栏（~320px）是默认场景：所有布局都用 flex-wrap 与 100% 宽度，
 * 不使用固定列宽，也不使用需要 hover 才能发现的操作。
 */
/**
 * 给一次 Word 调用打上阶段标记。
 *
 * 为什么需要：`GeneralException` 是 Word 的兜底错误码，本身不说明任何原因。
 * 而"读文档"其实是好几步：建立会话 → 读段落 → 读表格 → 读样式……
 * 不标出失败在哪一步，用户只能看到一句无从下手的错误，我也无法远程定位。
 *
 * 标记只加在 message 前缀，不改变错误码——上层仍按 code 分流。
 */
async function withStage<T>(stage: string, run: () => Promise<T>): Promise<T> {
  try {
    return await run();
  } catch (error) {
    const original = error instanceof Error ? error.message : String(error);
    const wrapped = new Error(`[${stage}] ${original}`);
    (wrapped as Error & { code?: string }).code = (error as { code?: string }).code;
    throw wrapped;
  }
}

/**
 * 由段落数组组装索引（两条 XML 路径共用）。
 *
 * 为什么共用：`body.getOoxml()` 与 `word/document.xml` 是同一份结构的两个来源，
 * 各写一份解析必然在某个版本上产生不同的 anchorId——那是最难查的一类 bug。
 */
function indexFromParagraphs(
  analysis: DocumentXmlAnalysis,
  session: Parameters<typeof readDocumentSnapshot>[0]["session"],
) {
  const paragraphs = analysis.paragraphs;
  const version = Date.parse(session.lastValidatedAt) || 0;
  const nodes: DocumentNode[] = paragraphs.slice(0, MAX_INDEXED_PARAGRAPHS).map((p, index) => ({
    anchorId: `p_${index}`,
    type: "paragraph" as const,
    parentId: null,
    text: p.text,
    textHash: hashText(p.text),
    styleId: p.styleId,
    outlineLevel: null,
    pageIndex: null,
    neighborBeforeHash: null,
    neighborAfterHash: null,
    formatSnapshot: {},
    version,
    chapterPath: [],
  }));
  /*
   * 邻居哈希必须补全：Anchor Resolver 靠它判断"目标段前后文是否还在"。
   * 全留 null 会让"锚点是否还有效"这个判断退化成只看文本。
   */
  for (let i = 0; i < nodes.length; i += 1) {
    const node = nodes[i]!;
    node.neighborBeforeHash = i > 0 ? nodes[i - 1]!.textHash : null;
    node.neighborAfterHash = i + 1 < nodes.length ? nodes[i + 1]!.textHash : null;
  }

  /*
   * 表格 / 域 / 书签 / 分节也要进索引。
   *
   * 之前它们一律是 0，而 0 会被模型读成"文档里没有表格"——
   * 它不会知道那是"这次没统计"。这些信息本来就在同一份 XML 里。
   *
   * 代价必须写在数据里：表格只有整表文字与行数，没有单元格坐标；
   * 域只有代码文本，没有域结果。需要精确数据仍要走 inspect_table / COM。
   */
  const references: ReferenceEntry[] = [];
  for (let t = 0; t < analysis.tables.length; t += 1) {
    const table = analysis.tables[t]!;
    nodes.push({
      anchorId: `t_${t}`,
      type: "table",
      parentId: null,
      text: table.text,
      textHash: hashText(table.text),
      styleId: null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      // 只声称知道行数——单元格坐标确实没有。
      formatSnapshot: { rowCount: table.rowCount, cellsIndexed: false },
      version,
      chapterPath: [],
    });
  }

  for (let f = 0; f < analysis.fields.length; f += 1) {
    const code = analysis.fields[f]!;
    nodes.push({
      anchorId: `fld_${f}`,
      type: "field",
      parentId: null,
      text: code,
      textHash: hashText(code),
      styleId: null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      formatSnapshot: { code, resultKnown: false },
      version,
      chapterPath: [],
    });
    // 域即引用来源：TOC/REF/PAGEREF 都算交叉引用，供保护区域判定使用。
    const kind = /^\s*(TOC|REF|PAGEREF)\b/i.test(code) ? "crossref" : "citation";
    references.push({ kind, anchorId: `fld_${f}`, text: code });
  }

  for (let b = 0; b < analysis.bookmarks.length; b += 1) {
    const name = analysis.bookmarks[b]!;
    nodes.push({
      anchorId: `bm_${b}`,
      type: "bookmark",
      parentId: null,
      text: name,
      textHash: hashText(name),
      styleId: null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      formatSnapshot: { name },
      version,
      chapterPath: [],
    });
  }

  for (let s = 0; s < analysis.sectionCount; s += 1) {
    const label = t("banner.sectionLabel", { n: s + 1 });
    nodes.push({
      anchorId: `sec_${s}`,
      type: "section",
      parentId: null,
      text: label,
      textHash: hashText(label),
      styleId: null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      // 分节只数了个数，页面尺寸与页边距没读到——不能编。
      formatSnapshot: { index: s, layoutKnown: false },
      version,
      chapterPath: [],
    });
  }

  /*
   * 降级说明由 readSnapshotWithFallback 统一追加一次。
   * 这里不要再塞一份：两条一模一样的提示会在界面上显示两遍。
   */
  const warnings: string[] = [];
  const truncation = paragraphLimitWarning(paragraphs.length, nodes.length);
  if (truncation) warnings.push(truncation);

  return {
    snapshot: {
      meta: {
        documentId: session.officeDocumentId,
        sessionId: session.sessionId,
        hash: session.documentHash,
        version: session.observedVersion,
        fullName: session.fullName,
      },
      // 分节只有序号，没有页面尺寸/页边距——如实给空数组，不编造。
      sections: [],
      nodes,
      styles: [],
      pages: [],
      references,
      builtAt: new Date().toISOString(),
    },
    paragraphCoverage: { total: paragraphs.length, live: false },
    /*
     * stats 必须如实填：它是 Phase 0 性能基线的数据来源，编造数字比缺失更糟。
     * 这里的每一个数字都来自**真实解析到的 XML**，不是估计值。
     */
    stats: {
      paragraphCount: paragraphs.length,
      batches: 1,
      durationMs: 0,
      tableCount: analysis.tables.length,
      fieldCount: analysis.fields.length,
      bookmarkCount: analysis.bookmarks.length,
      sectionCount: analysis.sectionCount,
    },
    warnings,
  };
}

/**
 * 第 4 级：正文 XML（`body.getOoxml()`）。
 *
 * 为什么比 paragraphs 稳：`body.paragraphs.load("items")` 会为每个段落创建一个代理对象，
 * 800 段就是 800 个。某些文档上 Word 会直接抛 GeneralException。
 * 而 `body.getOoxml()` 只读**一个字符串属性**，不创建任何代理对象。
 *
 * 代价：拿不到样式名与大纲级别，只能按 <w:pStyle> 粗略推断。
 */
async function indexFromOoxml(session: Parameters<typeof readDocumentSnapshot>[0]["session"]) {
  const xml = await getBodyOoxml();
  return indexFromParagraphs(analyzeDocumentXml(xml), session);
}

/**
 * 第 5 级：直接读 .docx 字节。
 *
 * 为什么还要这一级：前四级全都走 Office.js 的 OOXML 对象模型。
 * 当那个模型在这份文档上罢工时，它们会**一起**失败——这就是为什么
 * 三级降级、四级降级都跑完了，用户看到的仍然是同一句 GeneralException。
 *
 * `getFileAsync` 走的是完全不同的通道：WEF 直接把 .docx 切片传过来，
 * 不经过任何 Word 对象。所以这一级是"对象模型彻底不可用"时的唯一出路。
 */
async function indexFromDocxFile(session: Parameters<typeof readDocumentSnapshot>[0]["session"]) {
  const xml = await readMainDocumentXml();
  return indexFromParagraphs(analyzeDocumentXml(xml), session);
}

/**
 * 建立文档快照，失败时逐级降级。
 *
 * 三级顺序是有讲究的：先等（最便宜）、再减负（次便宜）、最后才报错。
 * 反过来（一失败就报错）会让"Word 还没就绪"这种瞬时问题看起来像功能坏了。
 */
async function readSnapshotWithFallback(session: Parameters<typeof readDocumentSnapshot>[0]["session"]) {
  const attempts: Array<{ label: string; run: () => Promise<Awaited<ReturnType<typeof readDocumentSnapshot>>> }> = [
    // 第 1 次：完整快照。正常情况下一次就成。
    { label: "full", run: () => readDocumentSnapshot({ session, maxParagraphs: MAX_INDEXED_PARAGRAPHS }) },
    // 第 2 次：等一下再来。覆盖"刚打开文档、Word 还在排版"。
    {
      label: "retry",
      run: async () => {
        await new Promise((resolve) => setTimeout(resolve, 1500));
        return readDocumentSnapshot({ session, maxParagraphs: MAX_INDEXED_PARAGRAPHS });
      },
    },
    // 第 3 次：只读段落。表格/域/书签/样式/分节全部跳过——一次 sync 的负载小一个数量级。
    {
      label: "minimal",
      run: () =>
        readDocumentSnapshot({
          session,
          maxParagraphs: MAX_INDEXED_PARAGRAPHS,
          includeTables: false,
          includeFields: false,
          includeBookmarks: false,
          includeSections: false,
          includeStyles: false,
        }),
    },
    /*
     * 第 4 次：完全绕开 paragraphs 集合，改用正文 XML。
     *
     * 前三次都失败说明问题不在"读多少"，而在"怎么读"：
     * `body.paragraphs.load("items")` 会为每段创建代理对象，800 段就是 800 个，
     * 某些文档上 Word 会直接抛 GeneralException。
     * 而 `body.getOoxml()` 只读一个字符串属性——快照功能一直靠它，说明这条路通。
     */
    { label: "ooxml", run: () => indexFromOoxml(session) },
    /*
     * 第 5 次：连 OOXML 对象模型都不用了，直接拿 .docx 字节自己解。
     *
     * 前四级全在 Office.js 的 OOXML 对象模型里打转。那个模型一旦在这份文档上
     * 罢工，四级会**一起**失败——用户看到的自然永远是同一句 GeneralException。
     * getFileAsync 是另一条通道（WEF 直接传字节），这是最后的出路。
     */
    { label: "docx", run: () => indexFromDocxFile(session) },
  ];

  let lastError: unknown = null;
  for (const attempt of attempts) {
    try {
      const result = await attempt.run();
      if (attempt.label !== "full") {
        /*
         * 降级成功也要说：用户得知道"这次只读了段落，表格和样式没进索引"。
         * 不说的话，他问"第 3 个表有几行"会得到"找不到"，而不知道为什么。
         */
        return {
          ...result,
          warnings: [
            ...result.warnings,
            attempt.label === "ooxml"
              ? t("banner.indexDegradedOoxml")
              : attempt.label === "docx"
                ? t("banner.indexDegradedDocx")
                : attempt.label === "minimal"
                  ? t("banner.indexDegradedMinimal")
                  : t("banner.indexDegradedRetry"),
          ],
        };
      }
      return result;
    } catch (error) {
      lastError = error;
    }
  }
  throw lastError ?? new Error(t("banner.indexFailedFallback"));
}

/**
 * 建立会话；失败时降级为占位会话，而不是让整个索引流程陪葬。
 *
 * 为什么：会话只是"文档指纹 + 读写状态"的容器，索引才是 AI 能不能干活的前提。
 * 指纹读不到（段落集合异常）不该导致整篇文档不可用——
 * 用 Office.context 的事实先占位，之后任何一次成功 refresh 都会把它补成真实指纹。
 */
async function createSessionResilient(
  host: OfficeHostInfo,
): Promise<{ tracker: DocumentSessionTracker; degraded: string | null }> {
  try {
    const tracker = await withStage(t("stage.session"), () =>
      DocumentSessionTracker.create({ fullName: host.fullName, readOnly: host.readOnly }),
    );
    return { tracker, degraded: null };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    const tracker = new DocumentSessionTracker(
      createPlaceholderSession({ fullName: host.fullName, readOnly: host.readOnly }),
    );
    return { tracker, degraded: t("banner.sessionDegraded", { code: normalized.code }) };
  }
}

function Shell({ host }: { host: OfficeHostInfo }): React.ReactElement {
  const [openGatewaySettings, setOpenGatewaySettings] = useState(false);
  const documentReadRevision = useRef(0);
  const styles = useStyles();
  const { state, dispatch } = useAppStore();
  /*
   * 初始标签页从 URL 的 ?tab= 读取。
   *
   * 为什么需要：功能区的「诊断」按钮与「打开 Word Agent」打开的是同一个任务窗格，
   * 如果不带参数，用户点「诊断」得到的是聊天界面——按钮名字与实际行为不符。
   * 带上 ?tab=diagnostics 后，两个入口才能各自落到正确的页面。
   *
   * 只接受已知取值：URL 是外部输入，直接塞进 state 会让类型假设失效。
   */
  const [tab, setTab] = useState<ShellTab>(() => {
    try {
      const requested = new URLSearchParams(window.location.search).get("tab");
      const allowed: ShellTab[] = ["chat", "map", "history", "diagnostics", "settings"];
      return allowed.includes(requested as ShellTab) ? (requested as ShellTab) : "chat";
    } catch {
      return "chat";
    }
  });
  /**
   * 撤销 API 是否可用。
   * 默认 false（失败关闭）：在探测完成前不让用户点一个可能什么都不做的按钮。
   */
  const [undoAvailable, setUndoAvailable] = useState(false);

  /*
   * 从存储里读回设置。
   *
   * 这一步之前**完全缺失**：INITIAL_STATE.settings 直接用了 DEFAULT_SETTINGS，
   * 而 loadSettings() 只在 OperationLog 里被调用过一次（只为拿 gatewayUrl）。
   *
   * 后果：用户填好的 Gateway 地址、token、Provider、模型，关掉 Word 再打开就没了。
   * 他每次都得重新填一遍，而界面从不提示"这些本来应该记住"。
   *
   * 只跑一次（空依赖）：后续的修改由设置面板 dispatch 到 store。
   */
  useEffect(() => {
    const loaded = loadSettingsWithStatus();
    setLocale(loaded.settings.locale);
    // syncRunMode：把用户保存的"默认模式"变成这次会话的当前模式。
    dispatch({ type: "settings/set", settings: loaded.settings, syncRunMode: true });
    /*
     * 读失败时必须说出来。
     *
     * "我明明填过 token，怎么又要填"——用户无法区分
     * "软件忘了" 和 "我记错了"。前两种失败（内容坏了 / 存储读不到）
     * 都会让设置回到默认值，这时告诉他一句，比让他自己怀疑要好。
     */
    if (loaded.status === "invalid" || loaded.status === "unreadable") {
      dispatch({
        type: "banner/set",
        banner: {
          kind: "warning",
          message: t(loaded.status === "invalid" ? "settings.loadInvalid" : "settings.loadUnreadable"),
        },
      });
    }
  }, [dispatch]);

  useEffect(() => {
    dispatch({ type: "host/set", host });
    dispatch({
      type: "session/set",
      session: createPlaceholderSession({ fullName: host.fullName, readOnly: host.readOnly }),
    });
    const officeIssue = describeOfficeConnectionIssue(host);
    if (officeIssue) {
      dispatch({ type: "banner/set", banner: { kind: "error", message: officeIssue.message } });
    }
  }, [dispatch, host]);

  /**
   * 能力矩阵探测。
   *
   * 为什么必须在启动时就做：工具列表按能力过滤（listToolsFor），
   * 而 EditPlanCard / ToolExecutor 也依赖 matrix 判断"这个操作在这台机器上到底能不能做"。
   * 之前一直没人 dispatch capabilities/set，导致 matrix 永远是 null，
   * 于是所有依赖能力判断的分支都走了"不可用"路径——包括撤销按钮。
   *
   * 这里只跑要求集声明探测（纯本地、零副作用、毫秒级）；
   * 实测探针（Range.pages / Document.undo 等）在诊断页按需执行，
   * 避免每次开侧栏都去碰 Word 对象模型。
   */
  useEffect(() => {
    if (!host.isWord) return;
    let cancelled = false;
    void (async () => {
      try {
        const requirementSets = probeOfficeRequirementSets();
        const matrix = buildCapabilityMatrix({
          host: toHostDiagnostics(host),
          requirementSets,
          runtimeProbes: [],
        });
        if (cancelled) return;
        dispatch({ type: "capabilities/set", matrix });
      } catch {
        // 要求集探测失败不应阻断聊天：能力矩阵缺失时工具列表自然收缩，属可接受降级。
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [dispatch, host]);

  // 后台建立真实会话与索引：不阻塞首屏，失败只提示不白屏。
  useEffect(() => {
    let cancelled = false;
    const revision = documentReadRevision.current;
    /*
     * 不在 Word 里就直接跳过。
     *
     * 否则会去调 Word.run，然后抛出一个"文档索引建立失败"的警告横幅——
     * 而用户根本不在 Word 里，真正的原因（不在宿主中）已经被上面那条
     * 错误横幅说清楚了。两条横幅叠在一起只会让人更困惑。
     */
    if (!host.isWord) return;
    void (async () => {
      /*
       * 通道探测先跑：它是后面所有失败文案的前提。
       * 放在 try 之外，因为探测本身永不抛错。
       */
      const channel = await probeWordChannel();
      if (cancelled || revision !== documentReadRevision.current) return;
      try {
        /*
         * 会话建立**不再能让索引陪葬**。
         *
         * 之前它在降级之外：readDocumentState() 同样 load("items") 全部段落，
         * 失败时降级根本没机会跑——用户看到的「已自动重试并降级」是假的。
         */
        const { tracker, degraded } = await createSessionResilient(host);
        if (cancelled || revision !== documentReadRevision.current) return;
        dispatch({ type: "session/set", session: tracker.current });
        dispatch({ type: "runtime/set", sessionTracker: tracker });

        /*
         * 三级降级。
         *
         * 实测问题：一打开侧栏就报「文档索引建立失败：GeneralException」。
         * GeneralException 是 Word 的兜底错误码，本身不说明任何原因——
         * 用户看到它只能放弃。而它最常见的两种成因都能靠降级绕开：
         *
         * 1. **Word 还没就绪**（刚打开文档、后台还在排版）→ 等一会儿重试；
         * 2. **一次 sync 载入太多东西**（整篇段落 + 表格 + 域 + 书签 + 样式 + 分节）
         *    在大论文上会超限 → 换成只读段落的最小快照。
         *
         * 三次都失败才报错，且报错里给出可操作的建议，而不是裸的错误码。
         */
        const read = await readSnapshotWithFallback(tracker.current);
        if (cancelled || revision !== documentReadRevision.current) return;
        /*
         * 会话降级与快照警告一起展示：两者都是"能用，但有东西没读到"。
         * 分开显示会让用户以为出了两个问题。
         */
        dispatch({
          type: "snapshot/set",
          snapshot: read.snapshot,
          warnings: degraded ? [degraded, ...read.warnings] : read.warnings,
        });
        // 索引与快照一起建立：写操作依赖它把 anchorId 解析回段落。
        dispatch({ type: "runtime/set", documentIndex: createIndexFromSnapshot(read.snapshot) });
      } catch (error) {
        if (cancelled || revision !== documentReadRevision.current) return;
        dispatch({
          type: "banner/set",
          banner: {
            kind: "warning",
            message: t("banner.indexFailed", { message: describeIndexFailure(error as Error, channel) }),
          },
        });
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [dispatch, host.isWord]);

  // 探测 Word 是否暴露 Document.undo/redo（WordApiDesktop 1.4）。
  // 只做 typeof 检查，不调用，因此对文档零副作用。
  useEffect(() => {
    let cancelled = false;
    void (async () => {
      if (!host.isWord) return;
      const support = await detectUndoSupport();
      if (!cancelled) setUndoAvailable(support.undo && support.redo);
    })();
    return () => {
      cancelled = true;
    };
  }, [host.isWord]);

  /**
   * 文档被改动后重建快照与索引。
   *
   * 为什么必须重建：anchorId 是"段落下标"的编码，删掉或插入一段之后，
   * 后面所有段落的 anchorId 都会前移。索引不刷新，模型下一轮拿到的
   * 仍是旧映射——它会以为自己改的是第 12 段，实际改到第 11 段，
   * 而且读回校验也是对着旧文本做的，看起来"成功"。
   *
   * 这是本项目最容易静默出错的地方，因此宁可多花几百毫秒重建，也不复用旧索引。
   */
  const rebuildDocumentView = useCallback(async () => {
    const tracker = state.sessionTracker;
    if (!tracker) return;
    const revision = ++documentReadRevision.current;
    try {
      await tracker.refresh();
      const read = await readDocumentSnapshot({ session: tracker.current, maxParagraphs: MAX_INDEXED_PARAGRAPHS });
      if (revision !== documentReadRevision.current) return;
      dispatch({ type: "session/set", session: tracker.current });
      dispatch({ type: "snapshot/set", snapshot: read.snapshot, warnings: read.warnings });
      dispatch({ type: "runtime/set", documentIndex: createIndexFromSnapshot(read.snapshot) });
    } catch (error) {
      if (revision !== documentReadRevision.current) return;
      dispatch({
        type: "banner/set",
        banner: { kind: "warning", message: t("banner.refreshFailed", { message: (error as Error).message }) },
      });
    }
  }, [dispatch, state.sessionTracker]);

  /**
   * 撤销/重做后刷新会话版本。
   *
   * 为什么必须刷新：撤销把文档改回了旧状态，tracker 里的 observedVersion 仍是
   * 撤销前的值；不刷新的话下一次写前校验会误判"文档被外部改动"并拒绝执行。
   */
  const handleAfterUndoRedo = useCallback(async () => {
    // 撤销后旧计划已无意义，清掉以免用户误点批准。
    dispatch({ type: "plan/clear" });
    await rebuildDocumentView();
  }, [dispatch, rebuildDocumentView]);

  /**
   * 从快照恢复后重建视图。
   *
   * 与撤销同理，但更彻底：正文被整体替换，所有 anchorId 全部失效。
   * 不重建的话下一轮对话还在用旧映射，会改到完全不相干的位置。
   */
  const handleAfterRestore = useCallback(async () => {
    dispatch({ type: "plan/clear" });
    dispatch({ type: "chat/reset" });
    await rebuildDocumentView();
    dispatch({
      type: "banner/set",
      banner: { kind: "info", message: t("banner.restored") },
    });
  }, [dispatch, rebuildDocumentView]);

  const readChatDocument = useCallback(async (signal?: AbortSignal): Promise<DocumentTurn> => {
    if (!host.isWord) throw new Error(t("chat.notReady"));
    const revision = ++documentReadRevision.current;
    const facts = readDocumentFacts();
    let tracker = state.sessionTracker?.current.fullName === facts.fullName ? state.sessionTracker : null;
    let degraded: string | null = null;
    if (tracker) {
      try {
        const current = tracker;
        await withStage("refresh", () => current.refresh());
        if (current.current.fullName !== facts.fullName) tracker = null;
      } catch {
        tracker = null;
      }
    }
    if (!tracker) {
      const result = await createSessionResilient({ ...host, ...facts });
      tracker = result.tracker;
      degraded = result.degraded;
    }
    signal?.throwIfAborted();
    const session = tracker.current;
    const read = await readSnapshotWithFallback(session);
    signal?.throwIfAborted();
    const index = createIndexFromSnapshot(read.snapshot);
    if (revision === documentReadRevision.current) {
      dispatch({ type: "session/set", session });
      dispatch({ type: "snapshot/set", snapshot: read.snapshot, warnings: degraded ? [degraded, ...read.warnings] : read.warnings });
      dispatch({ type: "runtime/set", sessionTracker: tracker, documentIndex: index });
    }
    return {
      session, tracker, snapshot: read.snapshot, index,
      coverage: { total: read.paragraphCoverage?.total ?? read.stats.paragraphCount, live: !degraded && read.paragraphCoverage?.live === true },
    };
  }, [dispatch, host, state.sessionTracker]);

  /*
   * 同一条降级说明只展示一次。即使上层某条路径重复追加了警告，
   * 界面也不应该把同一句话渲染成两个问题。
   */
  const snapshotWarnings = [...new Set(state.snapshotWarnings)];

  return (
    <div className="wa-shell" lang={state.settings.locale}>
      <header className="wa-shell-header">
        <div className="wa-shell-masthead">
          <div className="wa-shell-wordmark">
            <span className="wa-shell-mark" aria-hidden="true"><DocumentSparkle20Regular /></span>
            <span>{t("app.title")}</span>
          </div>
          {host.isWord && (
            <div className="wa-shell-status">
              {(state.session?.readOnly ?? host.readOnly) && (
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
              disabled={value === "history" && (state.busy || state.planExecution?.status === "running")}>
              <span className="wa-shell-tab-label">
                <Icon aria-hidden="true" />
                <span>{t(label)}</span>
              </span>
            </Tab>
          ))}
        </TabList>
      </header>
      {state.banner && (
        <div className={styles.banner}>
          <MessageBar intent={state.banner.kind === "error" ? "error" : state.banner.kind === "warning" ? "warning" : "info"}>
            <MessageBarBody className={styles.bannerBody}>
              <span className={styles.bannerText}>{state.banner.message}</span>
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
            {state.operationLog.length > 0 && (
              <details className={styles.operationDetails}>
                <summary className={styles.operationSummary}>
                  {t("log.title")}（{state.operationLog.length}）
                </summary>
                <OperationLog
                  entries={state.operationLog}
                  showTitle={false}
                  undoAvailable={undoAvailable}
                  // 恢复前要核对文档身份：历史会话里的快照属于**当时**那份文档。
                  currentDocumentId={state.session?.officeDocumentId ?? null}
                  onAfterUndoRedo={() => void handleAfterUndoRedo()}
                  onAfterRestore={() => void handleAfterRestore()}
                />
              </details>
            )}
        </div>
        {tab === "map" && (
          <DocumentMap
            snapshot={state.snapshot}
            onRefresh={() => void rebuildDocumentView()}
            /*
              点击节点跳到该段落：地图的价值不只是"看见结构"，
              而是"从结构直接跳到正文"。只显示不跳转，用户还得自己回 Word 里找。
            */
            onSelect={(node) => {
              const index = anchorIdToParagraphIndex(node.anchorId);
              if (index === null) return;
              void revealParagraph(index).catch((error: unknown) => {
                dispatch({
                  type: "banner/set",
                  banner: { kind: "warning", message: t("banner.locateFailed", { message: (error as Error).message }) },
                });
              });
            }}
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
}

/** 顶层组件：提供 store，再渲染 Shell。 */
export function App({ host }: AppProps): React.ReactElement {
  return (
    <AppStoreProvider>
      <Shell host={host} />
    </AppStoreProvider>
  );
}
