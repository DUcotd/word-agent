/**
 * 文档内容泄漏防护（计划 4.6 权限隔离）。
 *
 * 问题：MCP 服务是第三方进程，调用时模型会把参数拼成 JSON 交给它。
 * 如果参数里混进了正文段落，那么"这个服务不许接触文档内容"就形同虚设——
 * 权限配置写在注册表里，泄漏却发生在参数字符串里。
 *
 * 做法：把当前文档的已知文本片段登记进来，调用前递归扫描参数；
 * 命中即视为泄漏。没有登记过文本时，退化为按键名判定（fail closed：
 * 参数里出现 documentText 这类键就拒绝，因为无法证明它不含正文）。
 *
 * 比较时**去掉全部空白**而不是折叠空白：往每个汉字之间插一个空格就能让
 * "折叠空白"的比较失效（"本 文 提 出" 与 "本文提出" 折叠后仍不相等）。
 * 片段最短 16 字符，去掉空白后的误命中风险可以接受。
 */

/** 明确承载文档正文的参数键名。命中即拒绝（即使内容看起来很短）。 */
const DOCUMENT_KEYS = new Set([
  "documenttext",
  "documentbody",
  "documentcontent",
  "fulltext",
  "rawtext",
  "paragraphs",
  "selectiontext",
  "ooxml",
  "snapshot",
]);

/** 片段最小长度：太短的片段（"的"、"因此"）会在任何文本里误命中。 */
const MIN_FRAGMENT_LENGTH = 16;

/** 比较用的归一化：去掉全部空白。见文件头注释中关于"插入空格绕过"的说明。 */
function stripWhitespace(text: string): string {
  return text.replace(/\s+/g, "");
}

/** 单次扫描的字符串长度上限，避免超长参数导致 O(n·m) 卡死。 */
const MAX_SCAN_LENGTH = 200_000;

export interface LeakFinding {
  /** 泄漏所在的参数路径，例如 `args.paragraphs[2].text`。 */
  path: string;
  /** 命中方式：按键名 / 命中已登记的正文片段。 */
  reason: "document-key" | "document-text";
}

export interface GuardInspection {
  /** 是否发现文档内容。 */
  leaked: boolean;
  findings: LeakFinding[];
}

/**
 * 文档文本守卫。
 *
 * 按"句子级片段"登记而不是整篇登记：整篇做子串匹配代价太高，
 * 而 MCP 参数里真正会出现的泄漏形态是"复制了其中几段"。
 */
export class DocumentContentGuard {
  private fragments: string[] = [];

  /** 登记一段文档文本。空文本或过短文本会被忽略。 */
  registerDocumentText(text: string): void {
    const compact = stripWhitespace(text);
    if (compact.length < MIN_FRAGMENT_LENGTH) return;
    // 按中英文句末标点切句，再过滤掉过短的句子。
    const pieces = compact.split(/(?<=[。！？；.!?;])/);
    const next: string[] = [];
    for (const piece of pieces) {
      const fragment = piece.trim();
      if (fragment.length >= MIN_FRAGMENT_LENGTH) next.push(fragment);
    }
    // 整段也作为一个片段：跨句的复制同样应被识别。
    if (next.length > 1) next.push(compact);
    this.fragments = next;
  }

  /** 已登记的片段数（诊断用）。 */
  get fragmentCount(): number {
    return this.fragments.length;
  }

  clear(): void {
    this.fragments = [];
  }

  /**
   * 递归扫描任意 JSON 值。
   *
   * 键名判定先于内容判定：键名命中说明调用方"打算"传正文，
   * 哪怕内容是空的也应当拒绝——空值往往是模板渲染失败的征兆。
   */
  inspect(value: unknown): GuardInspection {
    const findings: LeakFinding[] = [];
    const walk = (node: unknown, path: string): void => {
      if (typeof node === "string") {
        const trimmed = node.trim();
        if (trimmed.length === 0) return;
        const scanned = trimmed.length > MAX_SCAN_LENGTH ? trimmed.slice(0, MAX_SCAN_LENGTH) : trimmed;
        const normalized = stripWhitespace(scanned);
        for (const fragment of this.fragments) {
          if (normalized.includes(fragment)) {
            findings.push({ path, reason: "document-text" });
            return;
          }
        }
        return;
      }
      if (Array.isArray(node)) {
        node.forEach((item, index) => walk(item, path + "[" + index + "]"));
        return;
      }
      if (typeof node === "object" && node !== null) {
        for (const [key, child] of Object.entries(node as Record<string, unknown>)) {
          const childPath = path.length === 0 ? key : path + "." + key;
          if (DOCUMENT_KEYS.has(key.toLowerCase())) {
            findings.push({ path: childPath, reason: "document-key" });
          }
          walk(child, childPath);
        }
      }
    };
    walk(value, "args");
    return { leaked: findings.length > 0, findings };
  }
}
