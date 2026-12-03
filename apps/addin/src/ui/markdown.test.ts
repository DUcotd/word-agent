import { describe, expect, it } from "vitest";
import { escapeHtml, htmlToPlainText, isDomPurifyAvailable, renderMarkdown, sanitizeHtml } from "../ui/markdown.js";

describe("renderMarkdown", () => {
  it("渲染基础 Markdown", () => {
    const html = renderMarkdown("# 标题\n\n**加粗** 与 \`代码\`");
    expect(html).toContain("<h1>标题</h1>");
    expect(html).toContain("<strong>加粗</strong>");
    expect(html).toContain("<code>代码</code>");
  });

  it("渲染 GFM 表格", () => {
    const html = renderMarkdown("| a | b |\n|---|---|\n| 1 | 2 |");
    expect(html).toContain("<table>");
    expect(html).toContain("<td>1</td>");
  });

  it("渲染列表与引用", () => {
    const html = renderMarkdown("- 一\n- 二\n\n> 引用");
    expect(html).toContain("<ul>");
    expect(html).toContain("<li>一</li>");
    expect(html).toContain("<blockquote>");
  });

  it("给代码块加 wa-code 标记与语言", () => {
    const html = renderMarkdown("\`\`\`ts\nconst a = 1;\n\`\`\`");
    expect(html).toContain('class="wa-code"');
    expect(html).toContain('data-lang="ts"');
  });

  it("空输入返回空串而不是崩溃", () => {
    expect(renderMarkdown("")).toBe("");
  });

  it("保留 https 链接并加 rel=noopener", () => {
    const html = renderMarkdown("[示例](https://example.com)");
    expect(html).toContain('href="https://example.com"');
    expect(html).toContain('rel="noopener noreferrer"');
  });
});

describe("消毒：渲染层禁用 raw HTML", () => {
  it("模型输出的 script 标签被转义成文本", () => {
    const html = renderMarkdown("正文<script>alert(1)</script>");
    expect(html).not.toContain("<script");
    expect(html).toContain("&lt;script&gt;");
  });

  it("模型输出的 img onerror 被转义而不是变成真实标签", () => {
    const html = renderMarkdown('<img src="x" onerror="alert(1)">');
    expect(html).not.toContain("<img");
    expect(html).toContain("&lt;img");
  });

  it("javascript: 链接降级为纯文本", () => {
    const html = renderMarkdown("[点我](javascript:alert(1))");
    expect(html.toLowerCase()).not.toContain("href");
    expect(html).toContain("点我");
  });

  it("data: 协议同样被拒绝", () => {
    const html = renderMarkdown("[x](data:text/html;base64,PHNjcmlwdD4=)");
    expect(html.toLowerCase()).not.toContain("href");
  });
});

describe("sanitizeHtml（白名单消毒，不依赖 DOM）", () => {
  it("在无 DOM 环境下也能过滤（本测试即运行在 node）", () => {
    expect(isDomPurifyAvailable()).toBe(false);
    expect(sanitizeHtml('<img src="x" onerror="alert(1)">')).not.toContain("onerror");
  });

  it("移除 script 标签及其内容", () => {
    expect(sanitizeHtml("<p>a</p><script>alert(1)</script>")).toBe("<p>a</p>");
  });

  it("移除 style 标签及其内容", () => {
    expect(sanitizeHtml("<style>body{display:none}</style><p>ok</p>")).toBe("<p>ok</p>");
  });

  it("移除 HTML 注释", () => {
    expect(sanitizeHtml("<p>a</p><!-- secret -->")).toBe("<p>a</p>");
  });

  it("移除 iframe / form / input / object / embed", () => {
    const html = sanitizeHtml('<iframe src="x"></iframe><form><input></form><object></object><embed>');
    expect(html).toBe("");
  });

  it("移除 style 与 on* 属性，保留白名单属性", () => {
    const html = sanitizeHtml('<a href="https://x" style="color:red" onclick="evil()" title="t">ok</a>');
    expect(html).toBe('<a href="https://x" title="t">ok</a>');
  });

  it("拒绝 javascript: 与 vbscript: 链接的 href", () => {
    expect(sanitizeHtml('<a href="javascript:alert(1)">x</a>')).toBe("<a>x</a>");
    expect(sanitizeHtml('<a href="vbscript:x">x</a>')).toBe("<a>x</a>");
  });

  it("允许 https / mailto / 锚点链接", () => {
    expect(sanitizeHtml('<a href="https://a">x</a>')).toContain('href="https://a"');
    expect(sanitizeHtml('<a href="mailto:a@b">x</a>')).toContain('href="mailto:a@b"');
    expect(sanitizeHtml('<a href="#sec">x</a>')).toContain('href="#sec"');
  });

  it("保留未知标签的文字内容（不丢正文）", () => {
    expect(sanitizeHtml("<custom-tag>正文</custom-tag>")).toBe("正文");
  });

  it("保留自闭合白名单标签", () => {
    expect(sanitizeHtml("a<br />b")).toBe("a<br />b");
  });

  it("保留 data-lang 用于代码块", () => {
    expect(sanitizeHtml('<pre class="wa-code" data-lang="ts">x</pre>')).toContain('data-lang="ts"');
  });
});

describe("escapeHtml", () => {
  it("转义所有 HTML 元字符", () => {
    const input = "<a href=\"x\"> & " + String.fromCharCode(39);
    expect(escapeHtml(input)).toBe("&lt;a href=&quot;x&quot;&gt; &amp; &#39;");
  });
});

describe("htmlToPlainText", () => {
  it("去掉标签并保留换行结构", () => {
    expect(htmlToPlainText("<p>第一段</p><p>第二段</p>")).toBe("第一段\n第二段");
  });

  it("解码 HTML 实体", () => {
    expect(htmlToPlainText("<p>a &amp; b &lt;c&gt;</p>")).toBe("a & b <c>");
  });

  it("代码块内容单独成段", () => {
    expect(htmlToPlainText("<pre><code>const a = 1;</code></pre>")).toBe("const a = 1;");
  });

  it("br 转成换行", () => {
    expect(htmlToPlainText("a<br>b")).toBe("a\nb");
  });
});
