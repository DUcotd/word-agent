/**
 * 文档读取：段落 / 样式 / 表格 / 域 / 书签 → DocumentSnapshot。
 *
 * 为什么要分块：一次 load 全部段落属性时，Office.js 会把整篇文档的文本塞进一次
 * sync 的响应里；在 100 页论文上这会阻塞 UI 数秒并可能触发 WebView2 消息体积上限。
 * 这里只一次性取"对象句柄"，属性按 ≤200 段一批加载。
 */

import type {
  DocumentNode,
  DocumentNodeType,
  DocumentSnapshot,
  OfficeDocumentSession,
  PageInfo,
  ReferenceEntry,
  SectionInfo,
  StyleInfo,
} from "@word-agent/protocol";
import { hashText } from "@word-agent/protocol";
import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";

/** 每批读取的段落数上限。200 是经验值：再大单次 sync 响应超过 ~2MB。 */
export const PARAGRAPH_BATCH_SIZE = 200;

export interface ReadSnapshotOptions {
  session: OfficeDocumentSession;
  /** 每批段落数，默认 200；测试可调小以验证分批逻辑。 */
  batchSize?: number;
  includeStyles?: boolean;
  includeTables?: boolean;
  includeFields?: boolean;
  includeBookmarks?: boolean;
  includeSections?: boolean;
  includePages?: boolean;
  /** 只读取前 N 段，用于上下文预算不足时的按需读取。 */
  maxParagraphs?: number;
  onProgress?: (done: number, total: number) => void;
}

export interface ReadSnapshotResult {
  snapshot: DocumentSnapshot;
  /** Total before the paragraph limit and whether these anchors came from the live body collection. */
  paragraphCoverage?: { total: number; live: boolean };
  /** 读取过程的分批与耗时，直接进 Phase 0 性能基线。 */
  stats: {
    paragraphCount: number;
    batches: number;
    durationMs: number;
    tableCount: number;
    fieldCount: number;
    bookmarkCount: number;
    sectionCount: number;
  };
  /** 非致命问题（某个集合读取失败等），不静默吞掉。 */
  warnings: string[];
}

/** 由样式名推断节点类型：标题层级同时看 style 名称与 outlineLevel。 */
export function inferNodeType(input: { styleName: string; outlineLevel: number | null; text: string }): DocumentNodeType {
  const style = input.styleName.trim().toLowerCase();
  if (/^heading\s*[1-9]$/.test(style) || /^标题\s*[1-9]$/.test(input.styleName.trim())) return "heading";
  if (style === "title" || style === "标题" || style === "subtitle" || style === "副标题") return "heading";
  if (input.outlineLevel !== null && input.outlineLevel >= 1 && input.outlineLevel <= 9) return "heading";
  return "paragraph";
}

/** 标题层级：1-9 表示标题，正文为 null。 */
export function inferOutlineLevel(styleName: string, rawOutlineLevel: number | null): number | null {
  if (rawOutlineLevel !== null && rawOutlineLevel >= 1 && rawOutlineLevel <= 9) return rawOutlineLevel;
  const m = /^heading\s*([1-9])$/i.exec(styleName.trim());
  if (m) return Number(m[1]);
  const zh = /^标题\s*([1-9])$/.exec(styleName.trim());
  if (zh) return Number(zh[1]);
  return null;
}

/**
 * 轻量章节路径计算。
 *
 * 正式实现由 @word-agent/intel 的 computeChapterPaths 提供；addin 不允许 import intel，
 * 因此这里保留一份最小实现，仅用于诊断页的文档地图展示，不参与锚点解析。
 */
export function computeChapterPath(headings: Array<{ level: number; text: string }>, index: number): string[] {
  const path: string[] = [];
  for (let i = 0; i < index; i += 1) {
    const h = headings[i];
    if (!h) continue;
    while (path.length >= h.level) path.pop();
    path.push(h.text);
  }
  return path;
}

function safeLoad(loader: () => void, warnings: string[], label: string): void {
  try {
    loader();
  } catch (error) {
    warnings.push(`${label} 加载失败：${normalizeOfficeError(error).message}`);
  }
}

/**
 * 段落被截断时的警告文案；未截断返回 null。
 *
 * 抽成纯函数是因为"该怎么措辞"比"怎么算"更需要被测试：
 * 用户看到这句话要能立刻明白"AI 不是没找到，是根本没看到"。
 */
export function paragraphLimitWarning(total: number, indexed: number): string | null {
  if (!Number.isFinite(total) || !Number.isFinite(indexed) || indexed >= total) return null;
  return (
    `文档共 ${total} 段，本次只索引了前 ${indexed} 段。` +
    `第 ${indexed + 1} 段之后的内容 AI 看不到，也无法修改。` +
    `如需处理后半部分，请先拆分成较小的文档。`
  );
}

/** 读取段落文本与格式，按批 sync。 */
async function readParagraphs(
  context: Word.RequestContext,
  paragraphs: Word.Paragraph[],
  batchSize: number,
  warnings: string[],
  onProgress?: (done: number, total: number) => void,
): Promise<Array<{ text: string; styleName: string; outlineLevel: number | null; format: Record<string, unknown> }>> {
  const out: Array<{ text: string; styleName: string; outlineLevel: number | null; format: Record<string, unknown> }> = [];
  const total = paragraphs.length;
  for (let offset = 0; offset < total; offset += batchSize) {
    const chunk = paragraphs.slice(offset, offset + batchSize);
    for (const paragraph of chunk) paragraph.load("text,style");
    await context.sync();

    for (const paragraph of chunk) {
      safeLoad(
        () => {
          // 注意：Word.Paragraph 不暴露 keepWithNext/keepTogether（这两个属性只在
          // Word.ParagraphFormat 上，而 ParagraphFormat 只能从 Style 取得），因此这里不加载它们，
          // 分页属性一律走 OOXML 读取（见 ooxml.ts 的 readParagraphPropertiesFromXml）。
          paragraph.load("outlineLevel,alignment,firstLineIndent,leftIndent,rightIndent,spaceBefore,spaceAfter,lineSpacing");
          paragraph.font.load("bold,italic,size,name,superscript,subscript");
        },
        warnings,
        "段落属性",
      );
    }
    try {
      await context.sync();
    } catch (error) {
      warnings.push(`部分段落格式不可读：${normalizeOfficeError(error).message}`);
    }
    for (const paragraph of chunk) {
      const text = paragraph.text ?? "";
      let styleName = "";
      try {
        styleName = paragraph.style ?? "";
      } catch {
        styleName = "";
      }
      let outlineLevel: number | null = null;
      try {
        const raw = paragraph.outlineLevel;
        outlineLevel = typeof raw === "number" && raw >= 1 && raw <= 9 ? raw : null;
      } catch {
        outlineLevel = null;
      }
      const format: Record<string, unknown> = {};
      try {
        format.alignment = paragraph.alignment;
        format.firstLineIndent = paragraph.firstLineIndent;
        format.leftIndent = paragraph.leftIndent;
        format.spaceBefore = paragraph.spaceBefore;
        format.spaceAfter = paragraph.spaceAfter;
        format.lineSpacing = paragraph.lineSpacing;
      } catch {
        warnings.push("段落格式属性不可读（可能低于 WordApi 1.5）");
      }
      try {
        format.bold = paragraph.font.bold;
        format.italic = paragraph.font.italic;
        format.size = paragraph.font.size;
        format.name = paragraph.font.name;
        format.superscript = paragraph.font.superscript;
        format.subscript = paragraph.font.subscript;
      } catch {
        warnings.push("字符格式属性不可读");
      }
      out.push({ text, styleName, outlineLevel, format });
    }
    onProgress?.(Math.min(offset + chunk.length, total), total);
  }
  return out;
}

/** 读取表格：行列数与单元格文本。表格数量通常远小于段落数，按表分批即可。 */
async function readTables(
  context: Word.RequestContext,
  tables: Word.Table[],
  warnings: string[],
): Promise<Array<{ rowCount: number; values: string[][]; styleName: string; headerRowCount: number }>> {
  const out: Array<{ rowCount: number; values: string[][]; styleName: string; headerRowCount: number }> = [];
  for (const table of tables) {
    try {
      table.load("rowCount,values,style,headerRowCount,isUniform");
      await context.sync();
      out.push({
        rowCount: table.rowCount ?? 0,
        values: (table.values as string[][] | undefined) ?? [],
        styleName: table.style ?? "",
        headerRowCount: table.headerRowCount ?? 0,
      });
    } catch (error) {
      warnings.push(`表格读取失败：${normalizeOfficeError(error).message}`);
      out.push({ rowCount: 0, values: [], styleName: "", headerRowCount: 0 });
    }
  }
  return out;
}

/** 读取域代码与结果文本。 */
async function readFields(
  context: Word.RequestContext,
  fields: Word.Field[],
  warnings: string[],
): Promise<Array<{ code: string; resultText: string }>> {
  const out: Array<{ code: string; resultText: string }> = [];
  const batchSize = PARAGRAPH_BATCH_SIZE;
  for (let offset = 0; offset < fields.length; offset += batchSize) {
    const chunk = fields.slice(offset, offset + batchSize);
    for (const field of chunk) {
      safeLoad(
        () => {
          field.load("code");
          field.result.load("text");
        },
        warnings,
        "域",
      );
    }
    try {
      await context.sync();
    } catch (error) {
      warnings.push(`域批次同步失败：${normalizeOfficeError(error).message}`);
    }
    for (const field of chunk) {
      let code = "";
      let resultText = "";
      try {
        code = field.code ?? "";
      } catch {
        code = "";
      }
      try {
        resultText = field.result.text ?? "";
      } catch {
        resultText = "";
      }
      out.push({ code, resultText });
    }
  }
  return out;
}

/** 读取书签。 */
async function readBookmarks(
  context: Word.RequestContext,
  bookmarks: Word.Bookmark[],
  warnings: string[],
): Promise<Array<{ name: string; start: number; end: number; isEmpty: boolean }>> {
  const out: Array<{ name: string; start: number; end: number; isEmpty: boolean }> = [];
  for (const bookmark of bookmarks) {
    safeLoad(() => bookmark.load("name,start,end,isEmpty"), warnings, "书签");
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`书签同步失败：${normalizeOfficeError(error).message}`);
  }
  for (const bookmark of bookmarks) {
    try {
      out.push({
        name: bookmark.name ?? "",
        start: bookmark.start ?? 0,
        end: bookmark.end ?? 0,
        isEmpty: bookmark.isEmpty === true,
      });
    } catch {
      out.push({ name: "", start: 0, end: 0, isEmpty: true });
    }
  }
  return out;
}

/** 读取节与页面设置。 */
async function readSections(
  context: Word.RequestContext,
  sections: Word.Section[],
  warnings: string[],
): Promise<SectionInfo[]> {
  const out: SectionInfo[] = [];
  for (let i = 0; i < sections.length; i += 1) {
    const section = sections[i]!;
    safeLoad(
      () =>
        section.pageSetup.load(
          "pageWidth,pageHeight,topMargin,bottomMargin,leftMargin,rightMargin,orientation",
        ),
      warnings,
      "页面设置",
    );
  }
  try {
    await context.sync();
  } catch (error) {
    warnings.push(`页面设置同步失败：${normalizeOfficeError(error).message}`);
  }
  for (let i = 0; i < sections.length; i += 1) {
    const setup = sections[i]!.pageSetup;
    try {
      const orientation = String(setup.orientation ?? "");
      out.push({
        sectionId: `sec_${i}`,
        index: i,
        pageWidth: typeof setup.pageWidth === "number" ? setup.pageWidth : null,
        pageHeight: typeof setup.pageHeight === "number" ? setup.pageHeight : null,
        margins:
          typeof setup.topMargin === "number"
            ? {
                top: setup.topMargin,
                right: setup.rightMargin,
                bottom: setup.bottomMargin,
                left: setup.leftMargin,
              }
            : null,
        orientation: orientation === "Landscape" ? "landscape" : orientation === "Portrait" ? "portrait" : "unknown",
      });
    } catch {
      out.push({
        sectionId: `sec_${i}`,
        index: i,
        pageWidth: null,
        pageHeight: null,
        margins: null,
        orientation: "unknown",
      });
    }
  }
  return out;
}

/** 读取页面集合（WordApiDesktop 1.2）；不可用时返回空数组并记录原因。 */
async function readPages(context: Word.RequestContext, warnings: string[]): Promise<PageInfo[]> {
  try {
    const pages = context.document.body.getRange("Start").pages;
    pages.load("items");
    await context.sync();
    const items = pages.items;
    for (const page of items) page.load("index,width,height");
    if (items.length > 0) await context.sync();
    return items.map((page) => ({
      index: page.index,
      width: typeof page.width === "number" ? page.width : null,
      height: typeof page.height === "number" ? page.height : null,
      source: "word-api" as const,
    }));
  } catch (error) {
    warnings.push(`页面集合不可用：${normalizeOfficeError(error).message}`);
    return [];
  }
}

/** 读取样式表（含 baseStyle 继承链）。 */
async function readStyles(context: Word.RequestContext, styles: Word.Style[], warnings: string[]): Promise<StyleInfo[]> {
  const out: StyleInfo[] = [];
  const batchSize = PARAGRAPH_BATCH_SIZE;
  for (let offset = 0; offset < styles.length; offset += batchSize) {
    const chunk = styles.slice(offset, offset + batchSize);
    for (const style of chunk) {
      safeLoad(() => style.load("nameLocal,baseStyle,builtIn,type,priority"), warnings, "样式");
    }
    try {
      await context.sync();
    } catch (error) {
      warnings.push(`样式批次同步失败：${normalizeOfficeError(error).message}`);
    }
    for (const style of chunk) {
      let name = "";
      let baseStyle = "";
      let type = "paragraph";
      let builtIn = false;
      try {
        name = style.nameLocal ?? "";
        baseStyle = style.baseStyle ?? "";
        type = String(style.type ?? "Paragraph").toLowerCase();
        builtIn = style.builtIn === true;
      } catch {
        // 单个样式不可读时保留空值，不影响其它样式。
      }
      out.push({
        styleId: name,
        name,
        type: type === "character" ? "character" : type === "table" ? "table" : type === "list" ? "list" : "paragraph",
        baseStyleId: baseStyle.length > 0 ? baseStyle : null,
        baseStyleChain: [],
        builtIn,
      });
    }
  }
  // 补全继承链：从根到自身，深度上限 10 防止循环定义导致死循环。
  const byId = new Map(out.map((s) => [s.styleId, s]));
  for (const style of out) {
    const chain: string[] = [];
    let cursor: StyleInfo | undefined = style;
    let guard = 0;
    while (cursor && guard < 10) {
      chain.unshift(cursor.styleId);
      cursor = cursor.baseStyleId ? byId.get(cursor.baseStyleId) : undefined;
      guard += 1;
    }
    style.baseStyleChain = chain;
  }
  return out;
}

/**
 * 读取整篇文档为 DocumentSnapshot。
 * 单个集合失败不会中断整体读取，但会在 warnings 中留下记录——诊断页必须能看到"哪里没读到"。
 */
export async function readDocumentSnapshot(options: ReadSnapshotOptions): Promise<ReadSnapshotResult> {
  const batchSize = Math.max(1, options.batchSize ?? PARAGRAPH_BATCH_SIZE);
  const warnings: string[] = [];
  const startedAt = Date.now();

  const raw = await runInWord(async (context) => {
    const doc = context.document;
    const body = doc.body;
    const paragraphsCollection = body.paragraphs;
    paragraphsCollection.load("items");
    /*
     * 只先把段落这一项拉回来。
     *
     * 旧实现把 paragraphs / tables / fields / bookmarks / sections / styles 六个集合
     * 放进同一次 sync：只要其中任意一个集合在某个文档上抛 GeneralException，
     * 整个快照就失败，最后统一掉到正文 XML。更糟的是"最小快照"虽然传了
     * includeTables:false，却仍然 load 了 tables 集合，所谓降级根本没有降级。
     */
    await context.sync();

    const allParagraphs = paragraphsCollection.items;
    const limit = typeof options.maxParagraphs === "number" ? Math.max(0, options.maxParagraphs) : allParagraphs.length;
    const limited = allParagraphs.slice(0, limit);

    /*
     * 截断必须留痕。
     *
     * 静默截断的后果很具体：一份 800 段的论文按 500 段截断后，
     * 索引里根本没有 p_500 之后的锚点——用户让 AI "改第 30 章"，
     * AI 只会说"找不到"，而用户完全无从判断是文档太大还是 AI 太笨。
     *
     * 警告会一路带到 UI（snapshotWarnings），由界面明确告知"只索引了前 N 段"。
     */
    const truncationWarning = paragraphLimitWarning(allParagraphs.length, limited.length);
    if (truncationWarning) warnings.push(truncationWarning);

    const paragraphData = await readParagraphs(context, limited, batchSize, warnings, options.onProgress);

    /*
     * 可选集合逐个加载。任何一个集合失败只影响它自己，并在 warnings 里留下具体原因；
     * 不能再让某一个集合的异常把整篇段落索引一起拖进 XML 兜底。
     */
    let tableData: Awaited<ReturnType<typeof readTables>> = [];
    if (options.includeTables !== false) {
      try {
        const tablesCollection = doc.tables;
        tablesCollection.load("items");
        await context.sync();
        tableData = await readTables(context, tablesCollection.items, warnings);
      } catch (error) {
        warnings.push(`表格集合读取失败：${normalizeOfficeError(error).message}`);
      }
    }

    let fieldData: Awaited<ReturnType<typeof readFields>> = [];
    if (options.includeFields !== false) {
      try {
        const fieldsCollection = doc.fields;
        fieldsCollection.load("items");
        await context.sync();
        fieldData = await readFields(context, fieldsCollection.items, warnings);
      } catch (error) {
        warnings.push(`域集合读取失败：${normalizeOfficeError(error).message}`);
      }
    }

    let bookmarkData: Awaited<ReturnType<typeof readBookmarks>> = [];
    if (options.includeBookmarks !== false) {
      try {
        const bookmarksCollection = doc.bookmarks;
        bookmarksCollection.load("items");
        await context.sync();
        bookmarkData = await readBookmarks(context, bookmarksCollection.items, warnings);
      } catch (error) {
        warnings.push(`书签集合读取失败：${normalizeOfficeError(error).message}`);
      }
    }

    let sectionData: Awaited<ReturnType<typeof readSections>> = [];
    if (options.includeSections !== false) {
      try {
        const sectionsCollection = doc.sections;
        sectionsCollection.load("items");
        await context.sync();
        sectionData = await readSections(context, sectionsCollection.items, warnings);
      } catch (error) {
        warnings.push(`分节集合读取失败：${normalizeOfficeError(error).message}`);
      }
    }

    /*
     * 样式表是可选数据：snapshot.styles 不被索引或工具消费（apply_style 会按需单独解析）。
     * doc.styles 在部分中文 Word 文档上会抛 GeneralException——失败就当作没有样式清单，
     * 不写入 warnings，更不该因为它把整篇索引拖进 XML 兜底。
     */
    let styleData: StyleInfo[] = [];
    if (options.includeStyles !== false) {
      const styleWarnings: string[] = [];
      try {
        const stylesCollection = doc.styles;
        stylesCollection.load("items");
        await context.sync();
        styleData = await readStyles(context, stylesCollection.items, styleWarnings);
      } catch {
        styleData = [];
      }
    }

    const pageData = options.includePages === true ? await readPages(context, warnings) : [];

    return { paragraphData, tableData, fieldData, bookmarkData, sectionData, styleData, pageData, totalParagraphs: allParagraphs.length };
  });

  const nodes: DocumentNode[] = [];
  const version = Date.parse(options.session.lastValidatedAt) || 0;

  // 先建立标题索引，再回填章节路径——章节路径需要"前面所有标题"的上下文。
  const headingLevels = raw.paragraphData.map((p) => {
    const level = inferOutlineLevel(p.styleName, p.outlineLevel);
    return level !== null ? { level, text: p.text.trim() } : null;
  });

  let paragraphIndex = 0;
  for (let i = 0; i < raw.paragraphData.length; i += 1) {
    const data = raw.paragraphData[i]!;
    const outlineLevel = inferOutlineLevel(data.styleName, data.outlineLevel);
    const type = inferNodeType({ styleName: data.styleName, outlineLevel, text: data.text });
    const anchorId = `p_${paragraphIndex}`;
    const headingPrefix = headingLevels.slice(0, i).filter((h): h is { level: number; text: string } => h !== null);
    nodes.push({
      anchorId,
      type,
      parentId: null,
      text: data.text,
      textHash: hashText(data.text),
      styleId: data.styleName.length > 0 ? data.styleName : null,
      outlineLevel,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      formatSnapshot: data.format,
      version,
      chapterPath: computeChapterPath(headingPrefix, headingPrefix.length),
    });
    paragraphIndex += 1;
  }

  // 补全邻居哈希：Anchor Resolver 依赖它判断"目标段前后文是否还在"。
  for (let i = 0; i < nodes.length; i += 1) {
    const node = nodes[i]!;
    node.neighborBeforeHash = i > 0 ? nodes[i - 1]!.textHash : null;
    node.neighborAfterHash = i + 1 < nodes.length ? nodes[i + 1]!.textHash : null;
  }

  const references: ReferenceEntry[] = [];

  for (let t = 0; t < raw.tableData.length; t += 1) {
    const table = raw.tableData[t]!;
    const tableAnchor = `t_${t}`;
    const cellText = table.values.flat().join(" ");
    nodes.push({
      anchorId: tableAnchor,
      type: "table",
      parentId: null,
      text: cellText,
      textHash: hashText(cellText),
      styleId: table.styleName.length > 0 ? table.styleName : null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      formatSnapshot: { rowCount: table.rowCount, headerRowCount: table.headerRowCount },
      version,
      chapterPath: [],
    });
    for (let r = 0; r < table.values.length; r += 1) {
      const row = table.values[r] ?? [];
      for (let c = 0; c < row.length; c += 1) {
        const text = row[c] ?? "";
        nodes.push({
          anchorId: `${tableAnchor}r${r}c${c}`,
          type: "cell",
          parentId: tableAnchor,
          text,
          textHash: hashText(text),
          styleId: null,
          outlineLevel: null,
          pageIndex: null,
          neighborBeforeHash: null,
          neighborAfterHash: null,
          formatSnapshot: { row: r, column: c },
          version,
          chapterPath: [],
        });
      }
    }
  }

  for (let f = 0; f < raw.fieldData.length; f += 1) {
    const field = raw.fieldData[f]!;
    const text = field.code || field.resultText;
    nodes.push({
      anchorId: `fld_${f}`,
      type: "field",
      parentId: null,
      text,
      textHash: hashText(text),
      styleId: null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      formatSnapshot: { code: field.code, result: field.resultText },
      version,
      chapterPath: [],
    });
    // 域即引用来源：TOC/REF/PAGEREF 都算交叉引用，供保护区域判定使用。
    const kind = /^\s*(TOC|REF|PAGEREF)\b/i.test(field.code) ? "crossref" : "citation";
    references.push({ kind, anchorId: `fld_${f}`, text });
  }

  /*
   * 节节点。
   *
   * `nodeTypeSchema` 的枚举里有 "section"，但索引里一直没有 section 节点——
   * 模型按 nodeType=section 查会得到 0 条，然后断定"文档没有分节"，
   * 而实际上每个文档至少有一节。
   *
   * 页面设置数据本来就读了（readSections），只是没进索引。
   */
  for (let s = 0; s < raw.sectionData.length; s += 1) {
    const section = raw.sectionData[s]!;
    const label = `第 ${section.index + 1} 节`;
    nodes.push({
      anchorId: `sec_${s}`,
      type: "section",
      parentId: null,
      text:
        `${label}（${section.orientation}，` +
        `${section.pageWidth ?? "?"}×${section.pageHeight ?? "?"}pt，` +
        `页边距 上${section.margins?.top ?? "?"} 下${section.margins?.bottom ?? "?"} ` +
        `左${section.margins?.left ?? "?"} 右${section.margins?.right ?? "?"}）`,
      textHash: hashText(label),
      styleId: null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      formatSnapshot: section as unknown as Record<string, unknown>,
      version,
      chapterPath: [],
    });
  }

  for (let b = 0; b < raw.bookmarkData.length; b += 1) {
    const bookmark = raw.bookmarkData[b]!;
    nodes.push({
      anchorId: `bm_${b}`,
      type: "bookmark",
      parentId: null,
      text: bookmark.name,
      textHash: hashText(bookmark.name),
      styleId: null,
      outlineLevel: null,
      pageIndex: null,
      neighborBeforeHash: null,
      neighborAfterHash: null,
      formatSnapshot: { start: bookmark.start, end: bookmark.end, isEmpty: bookmark.isEmpty },
      version,
      chapterPath: [],
    });
  }

  const snapshot: DocumentSnapshot = {
    meta: {
      documentId: options.session.officeDocumentId,
      sessionId: options.session.sessionId,
      hash: options.session.documentHash,
      version: String(version),
      fullName: options.session.fullName,
    },
    sections: raw.sectionData,
    nodes,
    styles: raw.styleData,
    pages: raw.pageData,
    references,
    builtAt: new Date().toISOString(),
  };

  return {
    snapshot,
    paragraphCoverage: { total: raw.totalParagraphs, live: true },
    stats: {
      paragraphCount: raw.paragraphData.length,
      batches: Math.ceil(raw.paragraphData.length / batchSize),
      durationMs: Date.now() - startedAt,
      tableCount: raw.tableData.length,
      fieldCount: raw.fieldData.length,
      bookmarkCount: raw.bookmarkData.length,
      sectionCount: raw.sectionData.length,
    },
    warnings,
  };
}

/**
 * 只读取前 N 段，用于"选区/当前章节"优先的上下文裁剪。
 * 与 readDocumentSnapshot 共用实现，避免两条读取路径产生不一致的节点结构。
 */
export async function readParagraphWindow(
  session: OfficeDocumentSession,
  count: number,
  batchSize = PARAGRAPH_BATCH_SIZE,
): Promise<ReadSnapshotResult> {
  return readDocumentSnapshot({
    session,
    batchSize,
    maxParagraphs: count,
    includeTables: false,
    includeFields: false,
    includeBookmarks: false,
    includeSections: false,
    includeStyles: false,
  });
}

/** 读取当前选区文本；无选区时返回空串而不是抛错。 */
export async function readSelectionText(): Promise<string> {
  try {
    return await runInWord(async (context) => {
      const range = context.document.getSelection();
      range.load("text");
      await context.sync();
      return range.text ?? "";
    });
  } catch (error) {
    throw new OfficeCallError(
      normalizeOfficeError(error).code,
      `读取选区失败：${normalizeOfficeError(error).message}`,
    );
  }
}
