import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import {
  analyzeDocumentXml,
  listZipEntries,
  paragraphsFromDocumentXml,
  readDocumentXmlFromDocx,
  readZipEntry,
} from "./docxFile.js";

/**
 * 第五级读取路径的守卫：自己解 .docx。
 *
 * 为什么必须真的用一份 .docx 测：这段代码的价值完全建立在"它能解真实的 Word 文件"上。
 * 用手写的小 XML 测，等于只验证了正则；而 ZIP 的中央目录、本地头偏移、
 * deflate 流这些地方错一个字节就是 null——必须用真文件跑。
 */

const here = dirname(fileURLToPath(import.meta.url));
const fixture = resolve(here, "../../../../benchmarks/fixtures/report-quarterly.docx");

describe("自己解 .docx", () => {
  const bytes = new Uint8Array(readFileSync(fixture));

  it("能列出 ZIP 条目并找到 word/document.xml", () => {
    const names = listZipEntries(bytes).map((entry) => entry.name);
    expect(names).toContain("word/document.xml");
    expect(names.length).toBeGreaterThan(3);
  });

  it("能取出并解压正文 XML", async () => {
    const xml = await readDocumentXmlFromDocx(bytes);
    expect(xml).not.toBeNull();
    // 断言的是解压后的**内容**，而不是"非空"——空字符串也能通过非空检查之外的任何弱断言。
    expect(xml ?? "").toMatch(/<w:body>/);
  });

  it("缺条目时返回 null 而不是抛错", async () => {
    expect(await readZipEntry(bytes, "word/nope.xml")).toBeNull();
  });

  it("解析出的段落与文档内容一致", async () => {
    const xml = await readDocumentXmlFromDocx(bytes);
    const paragraphs = paragraphsFromDocumentXml(xml ?? "");
    expect(paragraphs.length).toBeGreaterThan(5);
    expect(paragraphs[0]?.text).toBe("2026 年第三季度项目进展报告");
    expect(paragraphs[1]?.text).toBe("一、总体进展");
  });

  it("标题段的 pStyle 被读出来", async () => {
    const xml = await readDocumentXmlFromDocx(bytes);
    const paragraphs = paragraphsFromDocumentXml(xml ?? "");
    // 标题用的是内置 Heading 样式，样式名必须能取到，否则大纲级别无从推断。
    expect(paragraphs.some((p) => p.styleId !== null)).toBe(true);
  });
});

/**
 * 手工构造一个"存储（不压缩）"的 ZIP。
 *
 * 为什么需要：真实 .docx 里所有条目都是 deflate（method 8），
 * 只测真实文件就永远走不到 method 0 那条分支。
 * 这里不写 CRC（置 0）——本模块不解 CRC，写 0 不影响读取。
 */
function buildStoredZip(entries: Array<{ name: string; data: string }>): Uint8Array {
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    const name = encoder.encode(entry.name);
    const data = encoder.encode(entry.data);
    const local = new Uint8Array(30 + name.length + data.length);
    const localView = new DataView(local.buffer);
    localView.setUint32(0, 0x04034b50, true);
    localView.setUint16(4, 20, true);
    localView.setUint16(8, 0, true);
    localView.setUint32(18, data.length, true);
    localView.setUint32(22, data.length, true);
    localView.setUint16(26, name.length, true);
    local.set(name, 30);
    local.set(data, 30 + name.length);
    chunks.push(local);

    const dir = new Uint8Array(46 + name.length);
    const dirView = new DataView(dir.buffer);
    dirView.setUint32(0, 0x02014b50, true);
    dirView.setUint16(4, 20, true);
    dirView.setUint16(6, 20, true);
    dirView.setUint16(10, 0, true);
    dirView.setUint32(20, data.length, true);
    dirView.setUint32(24, data.length, true);
    dirView.setUint16(28, name.length, true);
    dirView.setUint32(42, offset, true);
    dir.set(name, 46);
    central.push(dir);

    offset += local.length;
  }

  const centralSize = central.reduce((sum, part) => sum + part.length, 0);
  const eocd = new Uint8Array(22);
  const eocdView = new DataView(eocd.buffer);
  eocdView.setUint32(0, 0x06054b50, true);
  eocdView.setUint16(8, entries.length, true);
  eocdView.setUint16(10, entries.length, true);
  eocdView.setUint32(12, centralSize, true);
  eocdView.setUint32(16, offset, true);

  const all = [...chunks, ...central, eocd];
  const total = all.reduce((sum, part) => sum + part.length, 0);
  const out = new Uint8Array(total);
  let cursor = 0;
  for (const part of all) {
    out.set(part, cursor);
    cursor += part.length;
  }
  return out;
}

describe("存储式（未压缩）条目", () => {
  it("method 0 的条目能原样取出", async () => {
    const zip = buildStoredZip([{ name: "word/document.xml", data: "<w:body><w:p/></w:body>" }]);
    const xml = await readDocumentXmlFromDocx(zip);
    expect(xml).toBe("<w:body><w:p/></w:body>");
  });
});

/**
 * 降级索引必须带出表格/域/书签/分节。
 *
 * 为什么这条重要：这些数字之前一律是 0，而 0 会被模型读成
 * "文档里没有表格"——它不会知道那是"这次没统计"。
 * 一个假数字比一个缺失字段危险得多。
 */
describe("结构解析（表格/域/书签/分节）", () => {
  const xml = `<w:body>
    <w:p><w:t>正文一</w:t></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:t>A</w:t></w:p></w:tc><w:tc><w:p><w:t>B</w:t></w:p></w:tc></w:tr>
           <w:tr><w:tc><w:p><w:t>C</w:t></w:p></w:tc><w:tc><w:p><w:t>D</w:t></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:fldSimple w:instr=" TOC \\o &quot;1-3&quot; "><w:r><w:t>目录</w:t></w:r></w:fldSimple></w:p>
    <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF _Ref1 </w:instrText></w:r></w:p>
    <w:bookmarkStart w:id="1" w:name="章节一"/><w:bookmarkStart w:id="2" w:name="_GoBack"/>
    <w:p><w:pPr><w:sectPr/></w:pPr></w:p>
    <w:sectPr/>
  </w:body>`;

  const analysis = analyzeDocumentXml(xml);

  it("表格：整表文字与行数", () => {
    expect(analysis.tables).toHaveLength(1);
    expect(analysis.tables[0]!.rowCount).toBe(2);
    // 单元格文字都要进整表文本，否则"搜表格里的内容"会搜不到。
    expect(analysis.tables[0]!.text).toMatch(/A/);
    expect(analysis.tables[0]!.text).toMatch(/D/);
  });

  it("域：fldSimple 与 instrText 两种写法都收", () => {
    expect(analysis.fields).toHaveLength(2);
    expect(analysis.fields.join("|")).toMatch(/TOC/);
    expect(analysis.fields.join("|")).toMatch(/REF/);
  });

  it("书签：跳过 Word 内部的 _GoBack", () => {
    expect(analysis.bookmarks).toEqual(["章节一"]);
  });

  it("分节数来自 w:sectPr 出现次数", () => {
    expect(analysis.sectionCount).toBe(2);
  });

  it("正文没有分节标记时仍算一节（Word 文档至少一节）", () => {
    expect(analyzeDocumentXml("<w:body><w:p/></w:body>").sectionCount).toBe(1);
  });
});

describe("段落解析", () => {
  it("XML 实体被还原", () => {
    const paragraphs = paragraphsFromDocumentXml("<w:p><w:t>A &amp; B &lt;C&gt;</w:t></w:p>");
    expect(paragraphs[0]?.text).toBe("A & B <C>");
  });

  it("一个段落里的多个 run 会拼成一段", () => {
    const paragraphs = paragraphsFromDocumentXml("<w:p><w:t>前</w:t><w:t>后</w:t></w:p>");
    expect(paragraphs.length).toBe(1);
    expect(paragraphs[0]?.text).toBe("前后");
  });

  it("空段落不会被丢掉（否则后面所有 anchorId 都会错位）", () => {
    const paragraphs = paragraphsFromDocumentXml("<w:p/><w:p><w:t>x</w:t></w:p>");
    // 空段落必须占位：anchorId 是段落下标，少一段就是全线偏移。
    expect(paragraphs.length).toBe(2);
    expect(paragraphs[0]?.text).toBe("");
  });
});
