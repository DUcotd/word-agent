/**
 * 轻量 XML 扫描器。
 *
 * 为什么不引第三方解析器：intel 要求零依赖跨运行时，而这里需要的只是
 * "标签是否闭合、属性是什么、元素结构形状如何"，不需要 DTD、实体展开或 XPath。
 * 刻意不做实体解码——OOXML 片段里实体不影响结构判定；但**必须**跳过 CDATA 与注释，
 * 否则其中的 "<" 会被误认成标签起始。
 *
 * 扫描结果保留**完整的标签流**（开始、结束、自闭合），因为"结构形状比较"
 * （例如 m:oMath 规范化比较）依赖结束标签的位置，只记开始标签无法判断子树边界。
 */

/** 标签流中的一项。 */
export interface XmlTag {
  /** 含前缀的标签名，例如 "w:p"、"m:oMath"。 */
  name: string;
  /** 属性表；结束标签为空对象。值已去掉引号，保留原始转义。 */
  attributes: Record<string, string>;
  /** 自闭合标签（<w:br/>）。 */
  selfClosing: boolean;
  /** 结束标签（</w:p>）。 */
  closing: boolean;
  /** 在原始文本中的起始偏移。 */
  start: number;
  /** 在原始文本中的结束偏移（指向标签之后）。 */
  end: number;
}

/** 结构问题；code 供调用方分类，message 面向日志与 UI。 */
export interface XmlScanIssue {
  code: string;
  message: string;
  path?: string;
}

/** 扫描结果。 */
export interface XmlScanResult {
  tags: XmlTag[];
  issues: XmlScanIssue[];
}

const TAG_NAME = /^<\/?([A-Za-z_][\w.\-]*(?::[A-Za-z_][\w.\-]*)?)/;
const ATTRIBUTE = /([A-Za-z_][\w.\-]*(?::[A-Za-z_][\w.\-]*)?)\s*=\s*("([^"]*)"|'([^']*)')/g;

/** 从标签原文里抽取属性；同名属性后写覆盖前写（XML 本身非法，由上层决定是否报告）。 */
function parseAttributes(raw: string): Record<string, string> {
  const attributes: Record<string, string> = {};
  ATTRIBUTE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = ATTRIBUTE.exec(raw)) !== null) {
    attributes[match[1]!] = match[3] !== undefined ? match[3] : (match[4] ?? "");
  }
  return attributes;
}

/**
 * 扫描 XML 文本，产出完整标签流与结构问题。
 *
 * 只校验 XML 语法层（闭合、根元素唯一、根外文本、注释/CDATA 未闭合）。
 * 命名空间声明、关系引用、域配对、修订标记属于 OOXML 语义，由 ooxml.ts 基于
 * 这里产出的标签流再判断——两层分开才能给出"语法错"与"语义错"的不同修复建议。
 */
export function scanXml(xml: string): XmlScanResult {
  const tags: XmlTag[] = [];
  const issues: XmlScanIssue[] = [];
  /** 未闭合元素栈，仅用于闭合校验与错误定位。 */
  const stack: string[] = [];
  let rootSeen = false;
  let rootClosed = false;
  let index = 0;

  const reportText = (from: number, to: number) => {
    const text = xml.slice(from, to).trim();
    if (text.length === 0) {
      return;
    }
    if (!rootSeen) {
      issues.push({ code: "text-before-root", message: `根元素之前存在文本: "${text.slice(0, 32)}"` });
    } else if (rootClosed) {
      issues.push({ code: "text-after-root", message: `根元素之后存在文本: "${text.slice(0, 32)}"` });
    }
  };

  while (index < xml.length) {
    const lt = xml.indexOf("<", index);
    if (lt === -1) {
      reportText(index, xml.length);
      break;
    }
    if (lt > index) {
      reportText(index, lt);
    }

    if (xml.startsWith("<!--", lt)) {
      const close = xml.indexOf("-->", lt + 4);
      if (close === -1) {
        issues.push({ code: "unclosed-comment", message: "注释未闭合" });
        break;
      }
      index = close + 3;
      continue;
    }

    if (xml.startsWith("<![CDATA[", lt)) {
      const close = xml.indexOf("]]>", lt + 9);
      if (close === -1) {
        issues.push({ code: "unclosed-cdata", message: "CDATA 段未闭合" });
        break;
      }
      index = close + 3;
      continue;
    }

    if (xml.startsWith("<?", lt)) {
      const close = xml.indexOf("?>", lt + 2);
      if (close === -1) {
        issues.push({ code: "unclosed-processing-instruction", message: "处理指令未闭合" });
        break;
      }
      index = close + 2;
      continue;
    }

    if (xml.startsWith("<!", lt)) {
      const close = xml.indexOf(">", lt + 2);
      if (close === -1) {
        issues.push({ code: "unclosed-declaration", message: "声明未闭合" });
        break;
      }
      index = close + 1;
      continue;
    }

    const gt = xml.indexOf(">", lt);
    if (gt === -1) {
      issues.push({ code: "unclosed-tag", message: `标签未闭合: ${xml.slice(lt, lt + 40)}` });
      break;
    }
    const rawTag = xml.slice(lt, gt + 1);
    const closing = rawTag.startsWith("</");
    const nameMatch = TAG_NAME.exec(rawTag);
    if (!nameMatch) {
      issues.push({ code: "invalid-tag", message: `无法解析的标签: ${rawTag.slice(0, 40)}` });
      index = gt + 1;
      continue;
    }
    const name = nameMatch[1]!;
    const selfClosing = !closing && rawTag.endsWith("/>");

    if (closing) {
      tags.push({ name, attributes: {}, selfClosing: false, closing: true, start: lt, end: gt + 1 });
      const open = stack.pop();
      if (open === undefined) {
        issues.push({ code: "unexpected-close", message: `多余的结束标签 </${name}>`, path: name });
      } else if (open !== name) {
        issues.push({
          code: "mismatched-close",
          message: `结束标签 </${name}> 与最近的开始标签 <${open}> 不匹配`,
          path: name,
        });
      }
      if (stack.length === 0) {
        rootClosed = true;
      }
      index = gt + 1;
      continue;
    }

    const attributeSource = rawTag.slice(1 + name.length, selfClosing ? rawTag.length - 2 : rawTag.length - 1);
    tags.push({
      name,
      attributes: parseAttributes(attributeSource),
      selfClosing,
      closing: false,
      start: lt,
      end: gt + 1,
    });

    if (stack.length === 0) {
      if (rootSeen && rootClosed) {
        issues.push({ code: "multiple-roots", message: `存在多个根元素，第二个是 <${name}>`, path: name });
      }
      rootSeen = true;
      rootClosed = false;
    }

    if (!selfClosing) {
      stack.push(name);
    } else if (stack.length === 0) {
      rootClosed = true;
    }

    index = gt + 1;
  }

  for (const open of stack) {
    issues.push({ code: "unclosed-element", message: `元素 <${open}> 未闭合`, path: open });
  }

  if (!rootSeen) {
    issues.push({ code: "no-root-element", message: "片段中没有根元素" });
  }

  return { tags, issues };
}

/** 标签的命名空间前缀（"w:p" → "w"）；无前缀返回空串。 */
export function prefixOf(name: string): string {
  const colon = name.indexOf(":");
  return colon === -1 ? "" : name.slice(0, colon);
}

/** 标签的本地名（"w:p" → "p"）。 */
export function localNameOf(name: string): string {
  const colon = name.indexOf(":");
  return colon === -1 ? name : name.slice(colon + 1);
}

/**
 * 求从第 startIndex 项开始的子树在标签流中的结束下标（含）。
 *
 * 用于比较公式/域的结构形状：只关心嵌套了哪些元素、顺序如何，
 * 不关心属性与文本——这正是计划 4.8.2 要求的"m:oMath 规范化 XML"比较。
 * 结构不完整时返回标签流末尾，由调用方的良构检查负责报错。
 */
export function elementEndIndex(tags: XmlTag[], startIndex: number): number {
  const start = tags[startIndex];
  if (!start || start.closing) {
    return -1;
  }
  if (start.selfClosing) {
    return startIndex;
  }
  let depth = 1;
  for (let i = startIndex + 1; i < tags.length; i += 1) {
    const tag = tags[i]!;
    if (tag.closing) {
      depth -= 1;
    } else if (!tag.selfClosing) {
      depth += 1;
    }
    if (depth === 0) {
      return i;
    }
  }
  return tags.length - 1;
}

/**
 * 子树的规范化形状：标签名序列（结束标签记为 "/name"）。
 * 同名同序即视为结构等价；文本与属性差异不参与比较。
 */
export function elementShape(tags: XmlTag[], startIndex: number): string[] {
  const start = tags[startIndex];
  if (!start || start.closing) {
    return [];
  }
  const end = elementEndIndex(tags, startIndex);
  if (end < startIndex) {
    return [];
  }
  const shape: string[] = [];
  for (let i = startIndex; i <= end; i += 1) {
    const tag = tags[i]!;
    shape.push(tag.closing ? `/${tag.name}` : tag.name);
  }
  return shape;
}
