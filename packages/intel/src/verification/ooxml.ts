/**
 * OOXML 片段语义校验与差异比较。
 *
 * 计划 4.8.2 的核心要求：不能只比较"数量相同"。数量相同但图片关系 ID 指向别的
 * 图片、公式结构变了、域代码被拆开，都会让文档在 Word 里打开时崩或者悄悄丢内容。
 * 这里把语法层（xml.ts）与语义层分开，语义层检查四类对象身份：
 * 命名空间声明、r:embed 关系引用、m:oMath 结构、fldChar/instrText 域配对、w:ins/w:del 修订。
 */
import { elementShape, prefixOf, scanXml, type XmlTag } from "./xml.js";

/** 校验问题。severity=error 表示该片段不能写入文档。 */
export interface OoxmlIssue {
  code: string;
  message: string;
  severity: "error" | "warning";
  path?: string;
}

/**
 * 校验选项。
 *
 * relationshipIds 是对 INTERFACES 2.5 的**追加**可选字段（不传时行为与契约完全一致）：
 * 片段本身不含 .rels，只有调用方拿得到关系表时才可能判定"悬空 r:embed"。
 * 没有它就只能做"ID 非空"这种弱检查，而那不足以发现真正的悬空引用。
 */
export interface ValidateOoxmlOptions {
  /** 额外要求的命名空间前缀，例如 ["w", "r", "m"]。 */
  requireNamespaces?: string[];
  /** 已知关系表里的关系 ID；提供后 r:embed/r:id/r:link 指向不存在的 ID 会被判为悬空。 */
  relationshipIds?: string[];
}

/** OOXML 命名空间 URI → 前缀的固定映射；Word 只认这些 URI，前缀可任意。 */
const KNOWN_NAMESPACES: Record<string, string> = {
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
  "http://schemas.openxmlformats.org/officeDocument/2006/math": "m",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing": "wp",
  "http://schemas.openxmlformats.org/officeDocument/2006/customXml": "w15",
};

/** 收集片段中声明的命名空间前缀（xmlns:xxx 属性）。 */
function declaredPrefixes(tags: XmlTag[]): Set<string> {
  const prefixes = new Set<string>();
  for (const tag of tags) {
    for (const key of Object.keys(tag.attributes)) {
      if (key === "xmlns") {
        prefixes.add("");
      } else if (key.startsWith("xmlns:")) {
        prefixes.add(key.slice("xmlns:".length));
      }
    }
  }
  return prefixes;
}

/**
 * 检查元素使用到的命名空间前缀是否都有声明。
 *
 * 为什么要单独查：Word 对未声明前缀的处理是**整段丢弃**而不是报错，
 * 于是"写入成功但内容消失"，这是最危险的静默失败。
 */
function checkNamespaceDeclarations(tags: XmlTag[]): OoxmlIssue[] {
  const issues: OoxmlIssue[] = [];
  const declared = declaredPrefixes(tags);
  const reported = new Set<string>();

  for (const tag of tags) {
    const prefix = prefixOf(tag.name);
    if (prefix.length === 0 || declared.has(prefix) || reported.has(prefix)) {
      continue;
    }
    reported.add(prefix);
    issues.push({
      code: "undeclared-namespace-prefix",
      message: `前缀 "${prefix}" 未声明（缺少 xmlns:${prefix}），Word 会静默丢弃该元素`,
      severity: "error",
      path: tag.name,
    });
  }

  return issues;
}

/** 检查调用方额外要求的前缀是否已声明。 */
function checkRequiredNamespaces(tags: XmlTag[], required: string[]): OoxmlIssue[] {
  const declared = declaredPrefixes(tags);
  const issues: OoxmlIssue[] = [];
  for (const prefix of required) {
    if (!declared.has(prefix)) {
      issues.push({
        code: "missing-required-namespace",
        message: `缺少必需的命名空间声明 xmlns:${prefix}`,
        severity: "error",
        path: `xmlns:${prefix}`,
      });
    }
  }
  return issues;
}

/**
 * 检查 r:embed / r:id 等关系引用。
 *
 * 片段本身不带 .rels 文件，因此：
 * - 永远能查的：r:embed/r:id/r:link 的值为空（必然错误）；
 * - 传入 knownRelationshipIds 时才查的：ID 不在关系表里（真正的悬空引用）。
 * 不传关系表时不做悬空判定，避免把"片段外的合法引用"误报成错误。
 */
function checkRelationshipReferences(tags: XmlTag[], knownRelationshipIds?: string[]): OoxmlIssue[] {
  const issues: OoxmlIssue[] = [];
  const known = knownRelationshipIds ? new Set(knownRelationshipIds) : undefined;

  for (const tag of tags) {
    for (const attr of ["r:embed", "r:id", "r:link"]) {
      const value = tag.attributes[attr];
      if (value === undefined) {
        continue;
      }
      if (value.trim().length === 0) {
        issues.push({
          code: "empty-relationship-id",
          message: `<${tag.name}> 的 ${attr} 为空`,
          severity: "error",
          path: tag.name,
        });
        continue;
      }
      if (known && !known.has(value)) {
        issues.push({
          code: "dangling-relationship",
          message: `<${tag.name}> 引用的关系 ID "${value}" 不在关系表中`,
          severity: "error",
          path: tag.name,
        });
      }
    }
  }

  return issues;
}

/**
 * 检查 m:oMath 结构完整性。
 *
 * 公式必须包在 m:oMath 里，且每个 m:oMath 至少要有一个 m:r 或 m:f 之类的运行内容；
 * 空的 m:oMath 在 Word 里会显示成空占位符，属于"写坏了但看不出来"的情况。
 */
function checkMath(tags: XmlTag[]): OoxmlIssue[] {
  const issues: OoxmlIssue[] = [];
  for (let i = 0; i < tags.length; i += 1) {
    const tag = tags[i]!;
    if (tag.closing || tag.name !== "m:oMath") {
      continue;
    }
    const shape = elementShape(tags, i);
    // 至少要有运行内容；只有 <m:oMath></m:oMath> 是空的
    const hasContent = shape.some((name) => name === "m:r" || name === "m:f" || name === "m:sSup" || name === "m:rad");
    if (!hasContent) {
      issues.push({
        code: "empty-omath",
        message: "m:oMath 没有任何数学运行内容（m:r/m:f/m:sSup/m:rad）",
        severity: "error",
        path: "m:oMath",
      });
    }
    // m:oMathPara 之外的裸 m:oMath 是合法的行内公式，这里不报
    const stray = shape.find((name) => name === "m:oMathPara" && tags[i]!.name !== "m:oMathPara");
    if (stray) {
      issues.push({
        code: "nested-omathpara",
        message: "m:oMathPara 不应嵌套在 m:oMath 内部",
        severity: "warning",
        path: "m:oMathPara",
      });
    }
  }
  return issues;
}

/**
 * 检查域代码配对：w:fldChar begin → w:instrText → w:fldChar separate → 结果 → w:fldChar end。
 *
 * 域是最容易"看起来正常但实际坏了"的对象：begin 没有 end 时 Word 会把后续整段
 * 当成域结果，用户此后所有编辑都可能被域吞掉。这里按出现顺序做状态机校验。
 */
function checkFields(tags: XmlTag[]): OoxmlIssue[] {
  const issues: OoxmlIssue[] = [];
  let depth = 0;
  let sawInstrText = false;

  for (const tag of tags) {
    if (tag.name === "w:fldChar") {
      const type = tag.attributes["w:fldCharType"];
      if (type === "begin") {
        depth += 1;
        sawInstrText = false;
      } else if (type === "end") {
        if (depth === 0) {
          issues.push({
            code: "unbalanced-field",
            message: "出现 w:fldChar end 但没有对应的 begin",
            severity: "error",
            path: "w:fldChar",
          });
        } else {
          depth -= 1;
        }
      }
    } else if (tag.name === "w:instrText") {
      sawInstrText = true;
    }
  }

  if (depth > 0) {
    issues.push({
      code: "unclosed-field",
      message: `有 ${depth} 个域没有闭合（缺少 w:fldChar w:fldCharType="end"）`,
      severity: "error",
      path: "w:fldChar",
    });
  }

  if (sawInstrText) {
    // instrText 出现在域外是常见的手写 OOXML 错误
    let inField = false;
    for (const tag of tags) {
      if (tag.name === "w:fldChar" && tag.attributes["w:fldCharType"] === "begin") {
        inField = true;
      } else if (tag.name === "w:fldChar" && tag.attributes["w:fldCharType"] === "end") {
        inField = false;
      } else if (tag.name === "w:instrText" && !inField) {
        issues.push({
          code: "instrtext-outside-field",
          message: "w:instrText 出现在域之外，Word 不会把它当域代码",
          severity: "error",
          path: "w:instrText",
        });
        break;
      }
    }
  }

  return issues;
}

/**
 * 检查修订标记配对：w:ins / w:del 必须有 w:id 与 w:author。
 *
 * 缺少属性的修订标记会被 Word 当成损坏内容拒绝打开（"无法读取的内容"），
 * 而这在纯文本比较里完全看不出来。
 */
function checkRevisions(tags: XmlTag[]): OoxmlIssue[] {
  const issues: OoxmlIssue[] = [];
  for (const tag of tags) {
    if (tag.closing || (tag.name !== "w:ins" && tag.name !== "w:del")) {
      continue;
    }
    if (tag.attributes["w:id"] === undefined) {
      issues.push({
        code: "revision-missing-id",
        message: `<${tag.name}> 缺少 w:id，Word 会拒绝打开`,
        severity: "error",
        path: tag.name,
      });
    }
    if (tag.attributes["w:author"] === undefined) {
      issues.push({
        code: "revision-missing-author",
        message: `<${tag.name}> 缺少 w:author`,
        severity: "warning",
        path: tag.name,
      });
    }
  }
  return issues;
}

/** 检查必需的 w 命名空间。正文片段没有 w 命名空间时整段无效。 */
function checkWordNamespace(tags: XmlTag[]): OoxmlIssue[] {
  const declared = declaredPrefixes(tags);
  const usesW = tags.some((tag) => prefixOf(tag.name) === "w");
  if (usesW && !declared.has("w")) {
    return [
      {
        code: "missing-word-namespace",
        message: "使用了 w: 前缀但没有声明 xmlns:w（WordprocessingML 主命名空间）",
        severity: "error",
        path: "xmlns:w",
      },
    ];
  }
  return [];
}

/**
 * OOXML 片段校验：well-formed、命名空间、关系引用、修订标记。
 *
 * 顺序：先语法后语义。语法不通时语义检查的结论没有意义，直接返回可避免
 * 用一堆"命名空间缺失"掩盖真正的"标签未闭合"。
 */
export function validateOoxmlFragment(
  xml: string,
  opts?: ValidateOoxmlOptions,
): { ok: boolean; issues: OoxmlIssue[] } {
  const issues: OoxmlIssue[] = [];

  if (typeof xml !== "string" || xml.trim().length === 0) {
    return {
      ok: false,
      issues: [{ code: "empty-fragment", message: "OOXML 片段为空", severity: "error" }],
    };
  }

  const scan = scanXml(xml);
  for (const issue of scan.issues) {
    issues.push({ code: issue.code, message: issue.message, severity: "error", path: issue.path });
  }

  // 语法错误已足够判定失败；继续做语义检查只会产生噪音
  const syntaxBroken = issues.length > 0;

  const semantic: OoxmlIssue[] = [
    ...checkWordNamespace(scan.tags),
    ...checkNamespaceDeclarations(scan.tags),
    ...(opts?.requireNamespaces ? checkRequiredNamespaces(scan.tags, opts.requireNamespaces) : []),
    ...checkRelationshipReferences(scan.tags, opts?.relationshipIds),
    ...checkMath(scan.tags),
    ...checkFields(scan.tags),
    ...checkRevisions(scan.tags),
  ];

  if (!syntaxBroken) {
    issues.push(...semantic);
  }

  return { ok: issues.every((issue) => issue.severity !== "error"), issues };
}

/**
 * 提取片段中"对象身份"要素，用于修改前后对比。
 *
 * 取的是计划 4.8.2 列出的可比对项：关系 ID、公式结构、域代码、书签名、修订标识。
 */
export interface OoxmlSignature {
  relationshipIds: string[];
  mathShapes: string[][];
  fieldCodes: string[];
  bookmarks: string[];
  revisions: string[];
}

/** 从原始 XML 文本里取 w:instrText 的内容（标签流不保留文本）。 */
function extractInstrTexts(xml: string): string[] {
  const results: string[] = [];
  const pattern = /<w:instrText[^>]*>([\s\S]*?)<\/w:instrText>/g;
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(xml)) !== null) {
    results.push(match[1]!.trim());
  }
  return results;
}

/**
 * 计算 OOXML 片段的身份签名。
 *
 * 为什么要签名而不是直接比字符串：属性顺序、空白、命名空间声明顺序的差异
 * 不改变语义，直接比字符串会把"没变"判成"变了"，让验证层失去可信度。
 */
export function ooxmlSignature(xml: string): OoxmlSignature {
  const { tags } = scanXml(xml);
  const relationshipIds: string[] = [];
  const mathShapes: string[][] = [];
  const bookmarks: string[] = [];
  const revisions: string[] = [];

  for (let i = 0; i < tags.length; i += 1) {
    const tag = tags[i]!;
    if (tag.closing) {
      continue;
    }
    for (const attr of ["r:embed", "r:id", "r:link"]) {
      const value = tag.attributes[attr];
      if (value !== undefined && value.length > 0) {
        relationshipIds.push(`${attr}=${value}`);
      }
    }
    if (tag.name === "m:oMath") {
      mathShapes.push(elementShape(tags, i));
    }
    if (tag.name === "w:bookmarkStart") {
      const name = tag.attributes["w:name"];
      if (name !== undefined) {
        bookmarks.push(name);
      }
    }
    if (tag.name === "w:ins" || tag.name === "w:del") {
      revisions.push(`${tag.name}#${tag.attributes["w:id"] ?? "?"}`);
    }
  }

  return {
    relationshipIds,
    mathShapes,
    fieldCodes: extractInstrTexts(xml),
    bookmarks,
    revisions,
  };
}

/**
 * 比较修改前后的 OOXML 片段。
 *
 * 返回的 addedPaths/removedPaths 用**对象身份**而不是 XPath 表达
 * （例如 "r:embed=rId5"、"m:oMath[0]"）：调用方要回答的问题是
 * "哪张图片/哪个公式变了"，而不是"第几个字节变了"。
 */
export function diffOoxml(
  beforeXml: string,
  afterXml: string,
): { changed: boolean; addedPaths: string[]; removedPaths: string[]; issues: OoxmlIssue[] } {
  const issues: OoxmlIssue[] = [];

  const beforeValidation = validateOoxmlFragment(beforeXml);
  const afterValidation = validateOoxmlFragment(afterXml);
  // 修改前的片段可能本来就带着历史问题（例如打开就有的旧域），降级为警告，
  // 只有修改后新出现的问题才是阻塞项
  for (const issue of beforeValidation.issues) {
    issues.push({ ...issue, severity: issue.severity === "error" ? "warning" : issue.severity });
  }
  issues.push(...afterValidation.issues);

  const before = ooxmlSignature(beforeXml);
  const after = ooxmlSignature(afterXml);

  const addedPaths: string[] = [];
  const removedPaths: string[] = [];

  const compareList = (label: string, beforeList: string[], afterList: string[]) => {
    const beforeSet = new Set(beforeList);
    const afterSet = new Set(afterList);
    for (const item of afterSet) {
      if (!beforeSet.has(item)) {
        addedPaths.push(`${label}:${item}`);
      }
    }
    for (const item of beforeSet) {
      if (!afterSet.has(item)) {
        removedPaths.push(`${label}:${item}`);
      }
    }
  };

  compareList("relationship", before.relationshipIds, after.relationshipIds);
  compareList("field", before.fieldCodes, after.fieldCodes);
  compareList("bookmark", before.bookmarks, after.bookmarks);
  compareList("revision", before.revisions, after.revisions);

  // 公式按位置比较结构形状：数量变化与形状变化都算改动
  const mathCount = Math.max(before.mathShapes.length, after.mathShapes.length);
  for (let i = 0; i < mathCount; i += 1) {
    const beforeShape = before.mathShapes[i];
    const afterShape = after.mathShapes[i];
    const beforeKey = beforeShape ? beforeShape.join(">") : "";
    const afterKey = afterShape ? afterShape.join(">") : "";
    if (beforeKey === afterKey) {
      continue;
    }
    if (beforeShape && !afterShape) {
      removedPaths.push(`m:oMath[${i}]`);
    } else if (!beforeShape && afterShape) {
      addedPaths.push(`m:oMath[${i}]`);
    } else {
      addedPaths.push(`m:oMath[${i}]:${afterKey}`);
      removedPaths.push(`m:oMath[${i}]:${beforeKey}`);
    }
  }

  return {
    changed: addedPaths.length > 0 || removedPaths.length > 0,
    addedPaths,
    removedPaths,
    issues,
  };
}
