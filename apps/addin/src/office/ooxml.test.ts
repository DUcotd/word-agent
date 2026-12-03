import { describe, expect, it } from "vitest";
import {
  buildParagraphProperties,
  buildTableRowProperties,
  checkXmlFragment,
  ensureWordNamespace,
  patchParagraphProperties,
  patchTableRowProperties,
  readParagraphPropertiesFromXml,
  readTableRowPropertiesFromXml,
} from "../office/ooxml.js";

const PARAGRAPH_NO_PPR = '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>正文</w:t></w:r></w:p>';
const PARAGRAPH_WITH_PPR =
  '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>标题</w:t></w:r></w:p>';
const TABLE_ROW =
  '<w:tr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:trPr><w:trHeight w:val="400"/></w:trPr><w:tc><w:p><w:r><w:t>x</w:t></w:r></w:p></w:tc></w:tr>';

describe("checkXmlFragment", () => {
  it("接受良构片段", () => {
    expect(checkXmlFragment(PARAGRAPH_NO_PPR).ok).toBe(true);
  });

  it("拒绝空片段", () => {
    const result = checkXmlFragment("");
    expect(result.ok).toBe(false);
    expect(result.issues[0]?.code).toBe("EmptyFragment");
  });

  it("拒绝缺少 w 命名空间的片段", () => {
    const result = checkXmlFragment("<w:p><w:r/></w:p>");
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "MissingWordNamespace")).toBe(true);
  });

  it("检测未闭合标签", () => {
    const result = checkXmlFragment('<w:p xmlns:w="x"><w:r><w:t>a</w:t></w:p>');
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "UnbalancedTag")).toBe(true);
  });

  it("检测自闭合标签不算未闭合", () => {
    expect(checkXmlFragment('<w:p xmlns:w="x"><w:br/></w:p>').ok).toBe(true);
  });
});

describe("buildParagraphProperties", () => {
  it("true 省略 w:val（Word 默认真）", () => {
    expect(buildParagraphProperties({ pageBreakBefore: true })).toBe("<w:pageBreakBefore/>");
  });

  it("false 写 w:val=\"0\"", () => {
    expect(buildParagraphProperties({ pageBreakBefore: false })).toBe('<w:pageBreakBefore w:val="0"/>');
  });

  it("多个属性按固定顺序拼接", () => {
    expect(buildParagraphProperties({ pageBreakBefore: true, keepNext: true, keepLines: false, widowControl: true })).toBe(
      '<w:pageBreakBefore/><w:keepNext/><w:keepLines w:val="0"/><w:widowControl/>',
    );
  });

  it("空补丁返回空串", () => {
    expect(buildParagraphProperties({})).toBe("");
  });
});

describe("buildTableRowProperties", () => {
  it("cantSplit=true", () => {
    expect(buildTableRowProperties({ cantSplit: true })).toBe("<w:cantSplit/>");
  });

  it("cantSplit=false", () => {
    expect(buildTableRowProperties({ cantSplit: false })).toBe('<w:cantSplit w:val="0"/>');
  });

  it("未指定时不生成元素", () => {
    expect(buildTableRowProperties({})).toBe("");
  });
});

describe("patchParagraphProperties", () => {
  it("无 pPr 时插到 <w:p> 之后（pPr 必须是第一个子元素）", () => {
    const patched = patchParagraphProperties(PARAGRAPH_NO_PPR, { pageBreakBefore: true });
    expect(patched).toContain("<w:pPr><w:pageBreakBefore/></w:pPr>");
    expect(patched.indexOf("<w:pPr>")).toBeLessThan(patched.indexOf("<w:r>"));
  });

  it("已有 pPr 时保留其它属性", () => {
    const patched = patchParagraphProperties(PARAGRAPH_WITH_PPR, { keepNext: true });
    expect(patched).toContain('<w:jc w:val="center"/>');
    expect(patched).toContain("<w:keepNext/>");
    expect(patched).toContain("<w:pPr><w:keepNext/><w:jc");
  });

  it("重复设置同一属性不会产生重复元素", () => {
    const once = patchParagraphProperties(PARAGRAPH_NO_PPR, { keepNext: true });
    const twice = patchParagraphProperties(once, { keepNext: false });
    expect(twice.match(/<w:keepNext/g)).toHaveLength(1);
    expect(twice).toContain('<w:keepNext w:val="0"/>');
  });

  it("空补丁原样返回", () => {
    expect(patchParagraphProperties(PARAGRAPH_NO_PPR, {})).toBe(PARAGRAPH_NO_PPR);
  });

  it("找不到 <w:p> 时抛错而不是静默返回", () => {
    expect(() => patchParagraphProperties('<w:tbl xmlns:w="x"></w:tbl>', { keepNext: true })).toThrow(/w:p/);
  });
});

describe("patchTableRowProperties", () => {
  it("无 trPr 时插到 <w:tr> 之后", () => {
    const row = '<w:tr xmlns:w="x"><w:tc/></w:tr>';
    expect(patchTableRowProperties(row, { cantSplit: true })).toContain("<w:trPr><w:cantSplit/></w:trPr>");
  });

  it("已有 trPr 时保留其它属性并去重 cantSplit", () => {
    const patched = patchTableRowProperties(TABLE_ROW, { cantSplit: false });
    expect(patched).toContain('<w:trHeight w:val="400"/>');
    expect(patched.match(/<w:cantSplit/g)).toHaveLength(1);
    expect(patched).toContain('<w:cantSplit w:val="0"/>');
  });

  it("找不到 <w:tr> 时抛错", () => {
    expect(() => patchTableRowProperties('<w:p xmlns:w="x"/>', { cantSplit: true })).toThrow(/w:tr/);
  });
});

describe("readParagraphPropertiesFromXml", () => {
  it("缺失属性一律 false", () => {
    expect(readParagraphPropertiesFromXml(PARAGRAPH_NO_PPR)).toEqual({
      pageBreakBefore: false,
      keepNext: false,
      keepLines: false,
      widowControl: false,
      // 倍行距 / 首行缩进（字符）：没有对应元素就是 0（表示"未显式设置"）。
      lineSpacingMultiple: 0,
      firstLineIndentChars: 0,
      leftIndentChars: 0,
      rightIndentChars: 0,
    });
  });

  it("无 w:val 视为 true", () => {
    expect(readParagraphPropertiesFromXml("<w:pageBreakBefore/>").pageBreakBefore).toBe(true);
  });

  it("w:val=\"0\"/\"false\"/\"off\" 视为 false", () => {
    for (const val of ["0", "false", "off"]) {
      expect(readParagraphPropertiesFromXml(`<w:keepNext w:val="${val}"/>`).keepNext).toBe(false);
    }
  });

  it("与 patch 往返一致", () => {
    const patched = patchParagraphProperties(PARAGRAPH_NO_PPR, {
      pageBreakBefore: true,
      keepNext: false,
      keepLines: true,
    });
    expect(readParagraphPropertiesFromXml(patched)).toMatchObject({
      pageBreakBefore: true,
      keepNext: false,
      keepLines: true,
      widowControl: false,
    });
  });
});

describe("readTableRowPropertiesFromXml", () => {
  it("无 cantSplit 时为 false", () => {
    expect(readTableRowPropertiesFromXml(TABLE_ROW).cantSplit).toBe(false);
  });

  it("往返一致", () => {
    const patched = patchTableRowProperties(TABLE_ROW, { cantSplit: true });
    expect(readTableRowPropertiesFromXml(patched).cantSplit).toBe(true);
  });
});

describe("ensureWordNamespace", () => {
  it("已有命名空间时不变", () => {
    expect(ensureWordNamespace(PARAGRAPH_NO_PPR)).toBe(PARAGRAPH_NO_PPR);
  });

  it("缺失时补上 w 命名空间", () => {
    expect(ensureWordNamespace("<w:p><w:r/></w:p>")).toContain('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"');
  });
});
