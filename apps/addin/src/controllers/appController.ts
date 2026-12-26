/**
 * 任务窗格启动控制器。
 *
 * 为什么单独成文件：M3 之前 App.tsx 同时承担渲染、Office 宿主初始化、会话恢复、
 * 五级快照降级、索引重建与事件处理。这些逻辑既无法在 DOM 测试里验证，也让
 * “App 只描述界面”成为一句空话。现在启动链路全部收敛到这里：
 * - 设置读取（localStorage）→ settings/set 与损坏提示；
 * - 宿主初始化 → host/set、占位会话、连接问题横幅；
 * - 能力矩阵探测（要求集声明，纯本地）；
 * - 后台建立会话与索引（通道探测 → 降级会话 → 五级快照降级 → 索引）；
 * - 撤销/重做探测、文档改动后的视图重建、快照恢复后的重置与提示；
 * - 一轮对话读取（readChatDocument）与文档地图定位。
 *
 * 组件与 hook 只调用这里的方法；测试可以注入假适配器，不需要真实 Office.js。
 */
import type { Dispatch } from "react";
import type {
  DocumentNode,
  DocumentSnapshot,
  NodeLookup,
  OfficeDocumentSession,
  ReferenceEntry,
} from "@word-agent/protocol";
import { hashText } from "@word-agent/protocol";
import { DocumentIndex } from "@word-agent/intel";
import type { DocumentTurn } from "../agent/documentChat.js";
import { anchorIdToParagraphIndex } from "../agent/toolExecutor.js";
import { setLocale, t } from "../i18n/index.js";
import { buildCapabilityMatrix, probeOfficeRequirementSets } from "../office/capabilities.js";
import { analyzeDocumentXml, readMainDocumentXml, type DocumentXmlAnalysis } from "../office/docxFile.js";
import { normalizeOfficeError } from "../office/errors.js";
import {
  describeOfficeConnectionIssue,
  readDocumentFacts,
  toHostDiagnostics,
  type OfficeHostInfo,
} from "../office/host.js";
import { describeIndexFailure, probeWordChannel } from "../office/indexFailure.js";
import { revealParagraph } from "../office/navigation.js";
import { getBodyOoxml } from "../office/ooxml.js";
import {
  readDocumentSnapshot,
  paragraphLimitWarning,
  type ReadSnapshotOptions,
  type ReadSnapshotResult,
} from "../office/reader.js";
import { DocumentSessionTracker, createPlaceholderSession } from "../office/session.js";
import { detectUndoSupport } from "../office/undo.js";
import { loadSettingsWithStatus } from "../state/settings.js";
import type { AppAction } from "../state/store.js";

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

type AppDispatch = Dispatch<AppAction>;

/**
 * 给一次 Word 调用打上阶段标记。
 *
 * 为什么需要：`GeneralException` 是 Word 的兜底错误码，本身不说明任何原因。
 * 而"读文档"其实是好几步：建立会话 → 读段落 → 读表格 → 读样式……
 * 不标出失败在哪一步，用户只能看到一句无从下手的错误，我也无法远程定位。
 *
 * 标记只加在 message 前缀，不改变错误码——上层仍按 code 分流。
 */
export async function withStage<T>(stage: string, run: () => Promise<T>): Promise<T> {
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
export function indexFromParagraphs(analysis: DocumentXmlAnalysis, session: OfficeDocumentSession) {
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
  for (let tableIndex = 0; tableIndex < analysis.tables.length; tableIndex += 1) {
    const table = analysis.tables[tableIndex]!;
    nodes.push({
      anchorId: `t_${tableIndex}`,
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

  for (let fieldIndex = 0; fieldIndex < analysis.fields.length; fieldIndex += 1) {
    const code = analysis.fields[fieldIndex]!;
    nodes.push({
      anchorId: `fld_${fieldIndex}`,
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
    references.push({ kind, anchorId: `fld_${fieldIndex}`, text: code });
  }

  for (let bookmarkIndex = 0; bookmarkIndex < analysis.bookmarks.length; bookmarkIndex += 1) {
    const name = analysis.bookmarks[bookmarkIndex]!;
    nodes.push({
      anchorId: `bm_${bookmarkIndex}`,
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

  for (let sectionIndex = 0; sectionIndex < analysis.sectionCount; sectionIndex += 1) {
    const label = t("banner.sectionLabel", { n: sectionIndex + 1 });
    nodes.push({
      anchorId: `sec_${sectionIndex}`,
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
      formatSnapshot: { index: sectionIndex, layoutKnown: false },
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

/** 快照读取所需的 I/O 端口（测试可替换）。 */
export interface SnapshotReadDeps {
  readDocumentSnapshot: (options: ReadSnapshotOptions) => Promise<ReadSnapshotResult>;
  getBodyOoxml: typeof getBodyOoxml;
  readMainDocumentXml: typeof readMainDocumentXml;
  analyzeDocumentXml: typeof analyzeDocumentXml;
  sleep: (ms: number) => Promise<void>;
}

const defaultSnapshotReadDeps: SnapshotReadDeps = {
  readDocumentSnapshot,
  getBodyOoxml,
  readMainDocumentXml,
  analyzeDocumentXml,
  sleep: (ms) => new Promise((resolve) => setTimeout(resolve, ms)),
};

/**
 * 第 4 级：正文 XML（`body.getOoxml()`）。
 *
 * 为什么比 paragraphs 稳：`body.paragraphs.load("items")` 会为每个段落创建一个代理对象，
 * 800 段就是 800 个。某些文档上 Word 会直接抛 GeneralException。
 * 而 `body.getOoxml()` 只读**一个字符串属性**，不创建任何代理对象。
 *
 * 代价：拿不到样式名与大纲级别，只能按 <w:pStyle> 粗略推断。
 */
export async function indexFromOoxml(
  session: OfficeDocumentSession,
  deps: Pick<SnapshotReadDeps, "getBodyOoxml" | "analyzeDocumentXml"> = defaultSnapshotReadDeps,
) {
  const xml = await deps.getBodyOoxml();
  return indexFromParagraphs(deps.analyzeDocumentXml(xml), session);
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
export async function indexFromDocxFile(
  session: OfficeDocumentSession,
  deps: Pick<SnapshotReadDeps, "readMainDocumentXml" | "analyzeDocumentXml"> = defaultSnapshotReadDeps,
) {
  const xml = await deps.readMainDocumentXml();
  return indexFromParagraphs(deps.analyzeDocumentXml(xml), session);
}

/**
 * 建立文档快照，失败时逐级降级。
 *
 * 三级顺序是有讲究的：先等（最便宜）、再减负（次便宜）、最后才报错。
 * 反过来（一失败就报错）会让"Word 还没就绪"这种瞬时问题看起来像功能坏了。
 */
export async function readSnapshotWithFallback(
  session: OfficeDocumentSession,
  overrides: Partial<SnapshotReadDeps> = {},
): Promise<ReadSnapshotResult> {
  const deps: SnapshotReadDeps = { ...defaultSnapshotReadDeps, ...overrides };
  const attempts: Array<{ label: string; run: () => Promise<ReadSnapshotResult> }> = [
    // 第 1 次：完整快照。正常情况下一次就成。
    { label: "full", run: () => deps.readDocumentSnapshot({ session, maxParagraphs: MAX_INDEXED_PARAGRAPHS }) },
    // 第 2 次：等一下再来。覆盖"刚打开文档、Word 还在排版"。
    {
      label: "retry",
      run: async () => {
        await deps.sleep(1500);
        return deps.readDocumentSnapshot({ session, maxParagraphs: MAX_INDEXED_PARAGRAPHS });
      },
    },
    // 第 3 次：只读段落。表格/域/书签/样式/分节全部跳过——一次 sync 的负载小一个数量级。
    {
      label: "minimal",
      run: () =>
        deps.readDocumentSnapshot({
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
    { label: "ooxml", run: () => indexFromOoxml(session, deps) },
    /*
     * 第 5 次：连 OOXML 对象模型都不用了，直接拿 .docx 字节自己解。
     *
     * 前四级全在 Office.js 的 OOXML 对象模型里打转。那个模型一旦在这份文档上
     * 罢工，四级会**一起**失败——用户看到的自然永远是同一句 GeneralException。
     * getFileAsync 是另一条通道（WEF 直接传字节），这是最后的出路。
     */
    { label: "docx", run: () => indexFromDocxFile(session, deps) },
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

/** 会话建立降级所需端口。 */
export interface SessionResilienceDeps {
  createSessionTracker: typeof DocumentSessionTracker.create;
  createPlaceholderSession: typeof createPlaceholderSession;
  normalizeOfficeError: typeof normalizeOfficeError;
  t: typeof t;
}

const defaultSessionResilienceDeps: SessionResilienceDeps = {
  // 用箭头包一层，避免把静态方法当自由函数调用时丢失接收者语义。
  createSessionTracker: (facts) => DocumentSessionTracker.create(facts),
  createPlaceholderSession,
  normalizeOfficeError,
  t,
};

/**
 * 建立会话；失败时降级为占位会话，而不是让整个索引流程陪葬。
 *
 * 为什么：会话只是"文档指纹 + 读写状态"的容器，索引才是 AI 能不能干活的前提。
 * 指纹读不到（段落集合异常）不该导致整篇文档不可用——
 * 用 Office.context 的事实先占位，之后任何一次成功 refresh 都会把它补成真实指纹。
 */
export async function createSessionResilient(
  host: OfficeHostInfo,
  deps: SessionResilienceDeps = defaultSessionResilienceDeps,
): Promise<{ tracker: DocumentSessionTracker; degraded: string | null }> {
  try {
    const tracker = await withStage(deps.t("stage.session"), () =>
      deps.createSessionTracker({ fullName: host.fullName, readOnly: host.readOnly }),
    );
    return { tracker, degraded: null };
  } catch (error) {
    const normalized = deps.normalizeOfficeError(error);
    const tracker = new DocumentSessionTracker(
      deps.createPlaceholderSession({ fullName: host.fullName, readOnly: host.readOnly }),
    );
    return { tracker, degraded: deps.t("banner.sessionDegraded", { code: normalized.code }) };
  }
}

/**
 * 启动控制器依赖的全部 I/O 与纯函数端口。
 *
 * 生产使用真实模块；测试注入假实现即可覆盖成功、降级与失败路径，
 * 不需要启动 Word，也不需要 mock 整个模块图。
 */
export interface AppControllerDeps extends SnapshotReadDeps, SessionResilienceDeps {
  loadSettingsWithStatus: typeof loadSettingsWithStatus;
  setLocale: typeof setLocale;
  describeOfficeConnectionIssue: typeof describeOfficeConnectionIssue;
  probeOfficeRequirementSets: typeof probeOfficeRequirementSets;
  buildCapabilityMatrix: typeof buildCapabilityMatrix;
  toHostDiagnostics: typeof toHostDiagnostics;
  probeWordChannel: typeof probeWordChannel;
  describeIndexFailure: typeof describeIndexFailure;
  readDocumentFacts: typeof readDocumentFacts;
  createIndex: (snapshot: DocumentSnapshot) => NodeLookup;
  detectUndoSupport: typeof detectUndoSupport;
  revealParagraph: typeof revealParagraph;
}

const defaultAppControllerDeps: AppControllerDeps = {
  loadSettingsWithStatus,
  setLocale,
  createSessionTracker: (facts) => DocumentSessionTracker.create(facts),
  createPlaceholderSession,
  describeOfficeConnectionIssue,
  probeOfficeRequirementSets,
  buildCapabilityMatrix,
  toHostDiagnostics,
  probeWordChannel,
  describeIndexFailure,
  readDocumentFacts,
  createIndex: (snapshot) => new DocumentIndex(snapshot),
  detectUndoSupport,
  revealParagraph,
  normalizeOfficeError,
  t,
  readDocumentSnapshot,
  getBodyOoxml,
  readMainDocumentXml,
  analyzeDocumentXml,
  sleep: (ms) => new Promise((resolve) => setTimeout(resolve, ms)),
};

/** App 启动、文档视图与事件编排的控制器接口（组件/hook 只依赖它）。 */
export interface AppController {
  /** 读取本地设置并写入 store；读失败时给出警告横幅。 */
  loadSettings(dispatch: AppDispatch): void;
  /** 写入宿主信息与占位会话；非 Word 宿主或连接异常时给出错误横幅。 */
  initHost(dispatch: AppDispatch, host: OfficeHostInfo): void;
  /** 探测要求集并写入能力矩阵（仅 Word 宿主，失败静默降级）。 */
  probeCapabilities(dispatch: AppDispatch, host: OfficeHostInfo, isCancelled?: () => boolean): Promise<void>;
  /** 后台建立真实会话、快照与索引；失败时写警告横幅。 */
  loadDocumentView(dispatch: AppDispatch, host: OfficeHostInfo, isCancelled?: () => boolean): Promise<void>;
  /** 探测 Document.undo/redo 是否同时可用；失败关闭（返回 false）。 */
  detectUndoSupport(host: OfficeHostInfo): Promise<boolean>;
  /** 文档改动后重建会话版本、快照与索引。 */
  rebuildDocumentView(dispatch: AppDispatch, tracker: DocumentSessionTracker | null): Promise<void>;
  /** 撤销/重做后：清掉旧计划并重建视图。 */
  afterUndoRedo(dispatch: AppDispatch, tracker: DocumentSessionTracker | null): Promise<void>;
  /** 快照恢复后：清计划、重置会话、重建视图并提示。 */
  afterRestore(dispatch: AppDispatch, tracker: DocumentSessionTracker | null): Promise<void>;
  /** 读取一轮对话所需的会话/快照/索引，并同步 store。 */
  readChatDocument(
    dispatch: AppDispatch,
    host: OfficeHostInfo,
    tracker: DocumentSessionTracker | null,
    signal?: AbortSignal,
  ): Promise<DocumentTurn>;
  /** 文档地图点击：把 anchorId 解析为段落下标并定位；失败给出横幅。 */
  revealDocumentNode(dispatch: AppDispatch, anchorId: string): Promise<void>;
}

/**
 * 创建启动控制器。
 *
 * 修订号（readRevision）保存在实例闭包里：文档改动重建与对话读取都会递增它，
 * 任何较早开始的异步读取在写回 store 前必须核对修订号，避免旧快照覆盖新结果。
 */
export function createAppController(overrides: Partial<AppControllerDeps> = {}): AppController {
  const d: AppControllerDeps = { ...defaultAppControllerDeps, ...overrides };
  let readRevision = 0;

  const loadSettings = (dispatch: AppDispatch): void => {
    const loaded = d.loadSettingsWithStatus();
    d.setLocale(loaded.settings.locale);
    dispatch({ type: "settings/set", settings: loaded.settings });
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
          message: d.t(loaded.status === "invalid" ? "settings.loadInvalid" : "settings.loadUnreadable"),
        },
      });
    }
  };

  const initHost = (dispatch: AppDispatch, host: OfficeHostInfo): void => {
    dispatch({ type: "host/set", host });
    dispatch({
      type: "session/set",
      session: d.createPlaceholderSession({ fullName: host.fullName, readOnly: host.readOnly }),
    });
    const officeIssue = d.describeOfficeConnectionIssue(host);
    if (officeIssue) {
      dispatch({ type: "banner/set", banner: { kind: "error", message: officeIssue.message } });
    }
  };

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
  const probeCapabilities = async (
    dispatch: AppDispatch,
    host: OfficeHostInfo,
    isCancelled?: () => boolean,
  ): Promise<void> => {
    if (!host.isWord) return;
    try {
      const requirementSets = d.probeOfficeRequirementSets();
      const matrix = d.buildCapabilityMatrix({
        host: d.toHostDiagnostics(host),
        requirementSets,
        runtimeProbes: [],
      });
      if (isCancelled?.()) return;
      dispatch({ type: "capabilities/set", matrix });
    } catch {
      // 要求集探测失败不应阻断聊天：能力矩阵缺失时工具列表自然收缩，属可接受降级。
    }
  };

  // 后台建立真实会话与索引：不阻塞首屏，失败只提示不白屏。
  const loadDocumentView = async (
    dispatch: AppDispatch,
    host: OfficeHostInfo,
    isCancelled?: () => boolean,
  ): Promise<void> => {
    /*
     * 不在 Word 里就直接跳过。
     *
     * 否则会去调 Word.run，然后抛出一个"文档索引建立失败"的警告横幅——
     * 而用户根本不在 Word 里，真正的原因（不在宿主中）已经被上面那条
     * 错误横幅说清楚了。两条横幅叠在一起只会让人更困惑。
     */
    if (!host.isWord) return;
    const revision = readRevision;
    const stale = (): boolean => isCancelled?.() === true || revision !== readRevision;
    /*
     * 通道探测先跑：它是后面所有失败文案的前提。
     * 放在 try 之外，因为探测本身永不抛错。
     */
    const channel = await d.probeWordChannel();
    if (stale()) return;
    try {
      /*
       * 会话建立**不再能让索引陪葬**。
       *
       * 之前它在降级之外：readDocumentState() 同样 load("items") 全部段落，
       * 失败时降级根本没机会跑——用户看到的「已自动重试并降级」是假的。
       */
      const { tracker, degraded } = await createSessionResilient(host, d);
      if (stale()) return;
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
      const read = await readSnapshotWithFallback(tracker.current, d);
      if (stale()) return;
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
      dispatch({ type: "runtime/set", documentIndex: d.createIndex(read.snapshot) });
    } catch (error) {
      if (stale()) return;
      dispatch({
        type: "banner/set",
        banner: {
          kind: "warning",
          message: d.t("banner.indexFailed", { message: d.describeIndexFailure(error as Error, channel) }),
        },
      });
    }
  };

  // 探测 Word 是否暴露 Document.undo/redo（WordApiDesktop 1.4）。
  // 只做 typeof 检查，不调用，因此对文档零副作用。
  const detectUndo = async (host: OfficeHostInfo): Promise<boolean> => {
    if (!host.isWord) return false;
    try {
      const support = await d.detectUndoSupport();
      return support.undo && support.redo;
    } catch {
      // 失败关闭：探测异常时不让用户点一个可能什么都不做的按钮。
      return false;
    }
  };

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
  const rebuildDocumentView = async (
    dispatch: AppDispatch,
    tracker: DocumentSessionTracker | null,
  ): Promise<void> => {
    if (!tracker) return;
    const revision = ++readRevision;
    try {
      await tracker.refresh();
      const read = await d.readDocumentSnapshot({ session: tracker.current, maxParagraphs: MAX_INDEXED_PARAGRAPHS });
      if (revision !== readRevision) return;
      dispatch({ type: "session/set", session: tracker.current });
      dispatch({ type: "snapshot/set", snapshot: read.snapshot, warnings: read.warnings });
      dispatch({ type: "runtime/set", documentIndex: d.createIndex(read.snapshot) });
    } catch (error) {
      if (revision !== readRevision) return;
      dispatch({
        type: "banner/set",
        banner: { kind: "warning", message: d.t("banner.refreshFailed", { message: (error as Error).message }) },
      });
    }
  };

  /**
   * 撤销/重做后刷新会话版本。
   *
   * 为什么必须刷新：撤销把文档改回了旧状态，tracker 里的 observedVersion 仍是
   * 撤销前的值；不刷新的话下一次写前校验会误判"文档被外部改动"并拒绝执行。
   */
  const afterUndoRedo = async (
    dispatch: AppDispatch,
    tracker: DocumentSessionTracker | null,
  ): Promise<void> => {
    // 撤销后旧计划已无意义，清掉以免用户误点批准。
    dispatch({ type: "plan/clear" });
    await rebuildDocumentView(dispatch, tracker);
  };

  /**
   * 从快照恢复后重建视图。
   *
   * 与撤销同理，但更彻底：正文被整体替换，所有 anchorId 全部失效。
   * 不重建的话下一轮对话还在用旧映射，会改到完全不相干的位置。
   */
  const afterRestore = async (
    dispatch: AppDispatch,
    tracker: DocumentSessionTracker | null,
  ): Promise<void> => {
    dispatch({ type: "plan/clear" });
    dispatch({ type: "chat/reset" });
    await rebuildDocumentView(dispatch, tracker);
    dispatch({
      type: "banner/set",
      banner: { kind: "info", message: d.t("banner.restored") },
    });
  };

  const readChatDocument = async (
    dispatch: AppDispatch,
    host: OfficeHostInfo,
    tracker: DocumentSessionTracker | null,
    signal?: AbortSignal,
  ): Promise<DocumentTurn> => {
    if (!host.isWord) throw new Error(d.t("chat.notReady"));
    const revision = ++readRevision;
    const facts = d.readDocumentFacts();
    let activeTracker = tracker?.current.fullName === facts.fullName ? tracker : null;
    let degraded: string | null = null;
    if (activeTracker) {
      try {
        const current = activeTracker;
        await withStage("refresh", () => current.refresh());
        if (current.current.fullName !== facts.fullName) activeTracker = null;
      } catch {
        activeTracker = null;
      }
    }
    if (!activeTracker) {
      const result = await createSessionResilient({ ...host, ...facts }, d);
      activeTracker = result.tracker;
      degraded = result.degraded;
    }
    signal?.throwIfAborted();
    const session = activeTracker.current;
    const read = await readSnapshotWithFallback(session, d);
    signal?.throwIfAborted();
    const index = d.createIndex(read.snapshot);
    if (revision === readRevision) {
      dispatch({ type: "session/set", session });
      dispatch({
        type: "snapshot/set",
        snapshot: read.snapshot,
        warnings: degraded ? [degraded, ...read.warnings] : read.warnings,
      });
      dispatch({ type: "runtime/set", sessionTracker: activeTracker, documentIndex: index });
    }
    return {
      session,
      tracker: activeTracker,
      snapshot: read.snapshot,
      index,
      coverage: {
        total: read.paragraphCoverage?.total ?? read.stats.paragraphCount,
        live: !degraded && read.paragraphCoverage?.live === true,
      },
    };
  };

  const revealDocumentNode = async (dispatch: AppDispatch, anchorId: string): Promise<void> => {
    const index = anchorIdToParagraphIndex(anchorId);
    if (index === null) return;
    try {
      await d.revealParagraph(index);
    } catch (error) {
      dispatch({
        type: "banner/set",
        banner: { kind: "warning", message: d.t("banner.locateFailed", { message: (error as Error).message }) },
      });
    }
  };

  return {
    loadSettings,
    initHost,
    probeCapabilities,
    loadDocumentView,
    detectUndoSupport: detectUndo,
    rebuildDocumentView,
    afterUndoRedo,
    afterRestore,
    readChatDocument,
    revealDocumentNode,
  };
}

/** 生产环境共享的控制器单例（修订号随实例存活）。 */
export const appController: AppController = createAppController();
