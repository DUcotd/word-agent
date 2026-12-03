import { describe, expect, it } from "vitest";
import { applyLineSpacingMultiple, patchParagraphProperties, readParagraphPropertiesFromXml } from "./ooxml.js";

/**
 * 倍行距的语义陷阱。
 *
 * 中文排版里「1.5 倍行距」是日常说法，而 Office.js 的 `paragraph.lineSpacing`
 * 单位是**磅**。把 1.5 直接写进去会得到 1.5 磅——文字挤成一团，
 * 而工具会返回"写入成功"。
 *
 * 正确做法只能走 OOXML：`<w:spacing w:line="360" w:lineRule="auto"/>`（240 × 1.5）。
 */

const PARA = '<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>正文</w:t></w:r></w:p>';

describe("applyLineSpacingMultiple", () => {
  it("没有 spacing 时插入一个", () => {
    const out = applyLineSpacingMultiple('<w:jc w:val="both"/>', 1.5);
    expect(out).toContain('<w:spacing w:line="360" w:lineRule="auto"/>');
  });

  it("已有 spacing 时只改 line/lineRule，保留段前段后", () => {
    const inner = '<w:spacing w:before="120" w:after="240" w:line="240" w:lineRule="exact"/>';
    const out = applyLineSpacingMultiple(inner, 1.5);
    expect(out).toContain('w:before="120"');
    expect(out).toContain('w:after="240"');
    expect(out).toContain('w:line="360"');
    expect(out).toContain('w:lineRule="auto"');
    // 旧的 line/lineRule 不能残留两份
    expect(out.match(/w:line=/g)?.length).toBe(1);
    expect(out.match(/w:lineRule=/g)?.length).toBe(1);
  });

  it("2 倍行距 = 480 twips", () => {
    expect(applyLineSpacingMultiple("", 2)).toContain('w:line="480"');
  });

  it("小数倍数四舍五入到整数 twips", () => {
    // 1.15 × 240 = 276
    expect(applyLineSpacingMultiple("", 1.15)).toContain('w:line="276"');
  });
});

describe("patchParagraphProperties：倍行距", () => {
  it("有 pPr 时插在 pPr 内部", () => {
    const out = patchParagraphProperties(PARA, { lineSpacingMultiple: 1.5 });
    expect(out).toMatch(/<w:pPr>[\s\S]*<w:spacing w:line="360" w:lineRule="auto"\/>[\s\S]*<\/w:pPr>/);
    expect(out).toContain('<w:jc w:val="both"/>');
  });

  it("没有 pPr 时插在 <w:p> 之后（OOXML 要求 pPr 是第一个子元素）", () => {
    const out = patchParagraphProperties("<w:p><w:r><w:t>x</w:t></w:r></w:p>", { lineSpacingMultiple: 1.5 });
    expect(out.indexOf("<w:pPr>")).toBeLessThan(out.indexOf("<w:r>"));
  });

  it("自闭合 pPr 也能处理", () => {
    const out = patchParagraphProperties("<w:p><w:pPr/><w:r><w:t>x</w:t></w:r></w:p>", { lineSpacingMultiple: 1.5 });
    expect(out).toContain('w:lineRule="auto"');
  });
});

describe("首行缩进（字符）", () => {
  /*
   * 中文排版说「首行缩进 2 字符」。Office.js 的 firstLineIndent 单位是磅，
   * 填 2 会得到 2 磅——几乎看不出来的缩进。只有 OOXML 的 w:firstLineChars
   * 才是"按字符"的语义，而且会随字号自动缩放。
   */

  it("2 字符写成 firstLineChars=200（100 = 1 字符）", () => {
    const out = patchParagraphProperties(PARA, { firstLineIndentChars: 2 });
    expect(out).toContain('w:firstLineChars="200"');
  });

  it("与已有 w:ind 合并：保留左缩进", () => {
    const xml = '<w:p><w:pPr><w:ind w:left="360"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>';
    const out = patchParagraphProperties(xml, { firstLineIndentChars: 2 });
    expect(out).toContain('w:left="360"');
    expect(out).toContain('w:firstLineChars="200"');
  });

  it("已有 firstLine（磅）时被移除，避免与字符缩进冲突", () => {
    const xml = '<w:p><w:pPr><w:ind w:firstLine="480"/></w:pPr></w:p>';
    const out = patchParagraphProperties(xml, { firstLineIndentChars: 2 });
    expect(out).not.toContain('w:firstLine="480"');
    expect(out).toContain('w:firstLineChars="200"');
  });

  it("读回时按 firstLineChars 换算成字符数", () => {
    const xml = '<w:p><w:pPr><w:ind w:firstLineChars="200"/></w:pPr></w:p>';
    expect(readParagraphPropertiesFromXml(xml).firstLineIndentChars).toBeCloseTo(2, 5);
  });

  it("只有 firstLine（磅）时不当作字符数", () => {
    const xml = '<w:p><w:pPr><w:ind w:firstLine="480"/></w:pPr></w:p>';
    expect(readParagraphPropertiesFromXml(xml).firstLineIndentChars).toBe(0);
  });

  it("左/右缩进（字符）写进同一个 w:ind，且互不覆盖", () => {
    const out = patchParagraphProperties(PARA, {
      firstLineIndentChars: 2,
      leftIndentChars: 0.5,
      rightIndentChars: 1,
    });
    expect(out).toContain('w:firstLineChars="200"');
    expect(out).toContain('w:leftChars="50"');
    expect(out).toContain('w:rightChars="100"');
    // 必须只有一个 w:ind 元素——分三次写会产生三个，Word 行为未定义。
    expect(out.match(/<w:ind\b/g)?.length).toBe(1);
  });

  it("设置 leftChars 时移除旧的 left（磅值），避免冲突", () => {
    const xml = '<w:p><w:pPr><w:ind w:left="360" w:right="180"/></w:pPr></w:p>';
    const out = patchParagraphProperties(xml, { leftIndentChars: 2 });
    expect(out).not.toContain('w:left="360"');
    expect(out).toContain('w:leftChars="200"');
    // 没动 right，必须保留
    expect(out).toContain('w:right="180"');
  });

  it("读回左/右缩进字符数", () => {
    const xml = '<w:p><w:pPr><w:ind w:leftChars="50" w:rightChars="100"/></w:pPr></w:p>';
    const read = readParagraphPropertiesFromXml(xml);
    expect(read.leftIndentChars).toBeCloseTo(0.5, 5);
    expect(read.rightIndentChars).toBeCloseTo(1, 5);
  });

  it("spacing 与 ind 同时存在时都写入，且 spacing 在 ind 之前（pPr 有序）", () => {
    const out = patchParagraphProperties(PARA, { lineSpacingMultiple: 1.5, firstLineIndentChars: 2 });
    const spacingAt = out.indexOf("<w:spacing");
    const indAt = out.indexOf("<w:ind");
    expect(spacingAt).toBeGreaterThan(-1);
    expect(indAt).toBeGreaterThan(spacingAt);
  });
});

describe("readParagraphPropertiesFromXml 读取倍行距", () => {
  it("lineRule=auto 时按 240 换算成倍数", () => {
    const xml = '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:p>';
    expect(readParagraphPropertiesFromXml(xml).lineSpacingMultiple).toBeCloseTo(1.5, 5);
  });

  it("lineRule=exact 不当作倍数（那是固定磅值）", () => {
    const xml = '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr></w:p>';
    expect(readParagraphPropertiesFromXml(xml).lineSpacingMultiple).toBe(0);
  });

  it("没有 spacing 时为 0", () => {
    expect(readParagraphPropertiesFromXml("<w:p/>").lineSpacingMultiple).toBe(0);
  });
});
