/**
 * Markdown 渲染与消毒。
 *
 * 安全前提：模型输出是不可信内容（文档里的提示注入也会回流到回答里）。
 * 这里采用**两道独立防线**，任何一道失效都不至于直接执行脚本：
 *
 * 1. 渲染层：marked 的 raw HTML 被整体转义，链接协议在白名单内才渲染成 <a>。
 *    这样输出里只可能出现 marked 自己生成的标签，模型的任意 HTML 永远进不来。
 * 2. 消毒层：对渲染结果再做一次标签/属性白名单过滤。
 *
 * 为什么不用 DOMPurify 单打独斗：DOMPurify 依赖真实 DOM，而本包的单测运行在 Node
 * （没有 DOM）。如果只在浏览器里消毒、在其它环境退化成"全部转义"，那么要么测试测不到
 * 真实行为，要么在无 DOM 环境里把 Markdown 全变成纯文本。因此这里自带一个可测试的
 * 白名单消毒器，DOMPurify 可用时再叠加一层。
 */

import { Marked, Renderer } from "marked";
import DOMPurify from "dompurify";

/** 允许保留的标签：只放行 Markdown 会产出的排版标签，不含 iframe/form/input/script。 */
const ALLOWED_TAGS = new Set([
  "a", "p", "br", "hr", "strong", "em", "del", "code", "pre", "blockquote",
  "ul", "ol", "li", "table", "thead", "tbody", "tr", "th", "td",
  "h1", "h2", "h3", "h4", "h5", "h6", "span", "sup", "sub",
]);

/** 允许保留的属性。刻意不含 style / on* / src（Markdown 不需要图片外链）。 */
const ALLOWED_ATTR = new Set(["href", "title", "class", "target", "rel", "data-lang"]);

/** 只允许这些协议的链接。javascript:/data:/vbscript: 一律拒绝。 */
const SAFE_PROTOCOL = /^(https?:|mailto:|#|\/)/i;

/** 无 DOM 环境下的兜底：全部转义。 */
export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function unescapeHtml(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, "&");
}

/** 属性值是否安全：拒绝事件处理器与危险协议。 */
function isSafeAttribute(name: string, value: string): boolean {
  if (!ALLOWED_ATTR.has(name)) return false;
  if (name === "href") return SAFE_PROTOCOL.test(unescapeHtml(value).trim());
  return true;
}

/**
 * 基于白名单的 HTML 消毒（不依赖 DOM，可在 Node 单测中验证）。
 *
 * 做法：把标签整体切出来逐个判断，允许的标签重建（只保留白名单属性），
 * 不允许的标签直接丢弃、其文本内容保留。注释与 <script>/<style> 的内容连同标签一起丢弃。
 * 这不是通用 HTML 解析器——它只处理 marked 的产出，配合"渲染层禁用 raw HTML"使用。
 */
export function sanitizeHtml(html: string): string {
  let out = html.replace(/<!--[\s\S]*?-->/g, "");
  // script/style 连内容一起丢弃：它们的文本不是文档正文，保留反而会造成误读。
  out = out.replace(/<(script|style)\b[\s\S]*?<\/\1\s*>/gi, "");

  return out.replace(/<(\/?)([a-zA-Z][\w-]*)((?:\s+[^<>]*?)?)(\/?)>/g, (_match, closing: string, rawName: string, rawAttrs: string, selfClose: string) => {
    const name = rawName.toLowerCase();
    if (!ALLOWED_TAGS.has(name)) {
      // 不在白名单：丢弃标签本身，内容仍然保留（由后续文本原样输出）。
      return "";
    }
    if (closing === "/") return `</${name}>`;

    const attrs: string[] = [];
    const attrRe = /([a-zA-Z_:][\w:.-]*)(?:\s*=\s*("([^"]*)"|'([^']*)'|([^\s"'>]+)))?/g;
    let match: RegExpExecArray | null;
    while ((match = attrRe.exec(rawAttrs)) !== null) {
      const attrName = match[1]!.toLowerCase();
      const rawValue = match[3] ?? match[4] ?? match[5] ?? "";
      if (!isSafeAttribute(attrName, rawValue)) continue;
      attrs.push(`${attrName}="${rawValue.replace(/"/g, "&quot;")}"`);
    }
    const attrText = attrs.length > 0 ? ` ${attrs.join(" ")}` : "";
    return selfClose === "/" ? `<${name}${attrText} />` : `<${name}${attrText}>`;
  });
}

/** DOMPurify 是否可用（浏览器/WebView2 里为 true，Node 单测里为 false）。 */
export function isDomPurifyAvailable(): boolean {
  try {
    return DOMPurify.isSupported === true;
  } catch {
    return false;
  }
}

/** 叠加 DOMPurify 的最终过滤（仅在真实 DOM 环境）。 */
function purify(html: string): string {
  if (!isDomPurifyAvailable()) return html;
  return DOMPurify.sanitize(html, {
    ALLOWED_TAGS: [...ALLOWED_TAGS],
    ALLOWED_ATTR: [...ALLOWED_ATTR],
    ALLOW_DATA_ATTR: false,
    FORBID_TAGS: ["script", "style", "iframe", "object", "embed", "form", "input", "link", "meta"],
    FORBID_ATTR: ["onerror", "onload", "onclick", "onmouseover", "style", "src"],
    ALLOWED_URI_REGEXP: SAFE_PROTOCOL,
  });
}

/** 渲染器：禁用 raw HTML，链接做协议白名单，代码块加复制按钮所需标记。 */
function createRenderer(): Renderer {
  const renderer = new Renderer();

  // 第一道防线：模型的任意 HTML 一律转义成文本，永远不进入 DOM。
  renderer.html = (token) => escapeHtml(token.text ?? token.raw ?? "");

  // 链接：协议不安全时降级为纯文本，而不是渲染一个可点击的 javascript: 链接。
  renderer.link = (token) => {
    const href = token.href ?? "";
    const text = token.text ?? "";
    if (!SAFE_PROTOCOL.test(href.trim())) return text;
    const title = token.title ? ` title="${escapeHtml(token.title)}"` : "";
    return `<a href="${escapeHtml(href)}"${title} rel="noopener noreferrer" target="_blank">${text}</a>`;
  };

  // 代码块：加 data-lang 与 wa-code 类，供"复制"按钮定位。
  const originalCode = renderer.code.bind(renderer);
  renderer.code = (token) => {
    const lang = token.lang ?? "";
    return originalCode(token).replace("<pre>", `<pre class="wa-code" data-lang="${escapeHtml(lang)}">`);
  };

  return renderer;
}

const marked = new Marked({ gfm: true, breaks: true, renderer: createRenderer() });

/** 渲染 Markdown → 已消毒的 HTML。这是 UI 唯一允许插入 innerHTML 的来源。 */
export function renderMarkdown(markdownText: string): string {
  const raw = marked.parse(markdownText ?? "", { async: false }) as string;
  return purify(sanitizeHtml(raw));
}

/**
 * 从渲染后的 HTML 中提取纯文本，用于"复制整段回答"。
 * 用正则而不是 DOM：保持该函数可在 Node 单测中运行。
 */
export function htmlToPlainText(html: string): string {
  return html
    .replace(/<pre[^>]*>([\s\S]*?)<\/pre>/g, (_m, code: string) => `\n${code}\n`)
    .replace(/<br\s*\/?>/g, "\n")
    .replace(/<\/(p|div|li|h[1-6]|tr)>/g, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, "&")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}
