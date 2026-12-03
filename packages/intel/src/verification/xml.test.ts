import { describe, expect, it } from "vitest";
import { elementEndIndex, elementShape, localNameOf, prefixOf, scanXml } from "./xml.js";

describe("scanXml 语法层", () => {
  it("接受良构片段并记录开始/结束/自闭合标签", () => {
    const result = scanXml('<w:p xmlns:w="urn:w"><w:r><w:t>甲</w:t></w:r></w:p>');
    expect(result.issues).toEqual([]);
    expect(result.tags.map((t) => (t.closing ? `/${t.name}` : t.name))).toEqual([
      "w:p",
      "w:r",
      "w:t",
      "/w:t",
      "/w:r",
      "/w:p",
    ]);
  });

  it("检测未闭合标签", () => {
    const result = scanXml('<w:p xmlns:w="urn:w"><w:r>');
    expect(result.issues.map((i) => i.code)).toContain("unclosed-element");
    expect(result.issues.some((i) => i.message.includes("w:r"))).toBe(true);
  });

  it("检测结束标签与开始标签不匹配", () => {
    const result = scanXml("<a><b></a></b>");
    expect(result.issues.map((i) => i.code)).toContain("mismatched-close");
  });

  it("检测多余结束标签", () => {
    const result = scanXml("<a></a></b>");
    expect(result.issues.map((i) => i.code)).toContain("unexpected-close");
  });

  it("检测多个根元素", () => {
    const result = scanXml("<a/><b/>");
    expect(result.issues.map((i) => i.code)).toContain("multiple-roots");
  });

  it("检测无根元素", () => {
    expect(scanXml("   ").issues.map((i) => i.code)).toContain("no-root-element");
    expect(scanXml("<!-- 只有注释 -->").issues.map((i) => i.code)).toContain("no-root-element");
  });

  it("检测根元素之前的文本", () => {
    const result = scanXml("散落文本<a/>");
    expect(result.issues.map((i) => i.code)).toContain("text-before-root");
  });

  it("检测根元素之后的文本", () => {
    const result = scanXml("<a/>尾巴");
    expect(result.issues.map((i) => i.code)).toContain("text-after-root");
  });

  it("跳过注释与 CDATA，不把其中的 < 当标签", () => {
    const result = scanXml('<a><!-- <b> --><![CDATA[ <c> ]]></a>');
    expect(result.issues).toEqual([]);
    expect(result.tags.map((t) => (t.closing ? `/${t.name}` : t.name))).toEqual(["a", "/a"]);
  });

  it("检测未闭合的注释与 CDATA", () => {
    expect(scanXml("<a><!-- 未闭合</a>").issues.map((i) => i.code)).toContain("unclosed-comment");
    expect(scanXml("<a><![CDATA[ 未闭合</a>").issues.map((i) => i.code)).toContain("unclosed-cdata");
  });

  it("跳过 XML 声明与处理指令", () => {
    const result = scanXml('<?xml version="1.0"?><a/>');
    expect(result.issues).toEqual([]);
    expect(result.tags.map((t) => t.name)).toEqual(["a"]);
  });

  it("检测未闭合的标签起始", () => {
    expect(scanXml("<a").issues.map((i) => i.code)).toContain("unclosed-tag");
  });

  it("解析属性（单双引号都支持）", () => {
    const result = scanXml("<a x=\"1\" y='2'/>");
    expect(result.tags[0]!.attributes).toEqual({ x: "1", y: "2" });
  });

  it("自闭合标签使根元素立即闭合", () => {
    expect(scanXml("<a/>").issues).toEqual([]);
    expect(scanXml("<a/><b/>").issues.map((i) => i.code)).toContain("multiple-roots");
  });
});

describe("名称工具", () => {
  it("prefixOf 与 localNameOf", () => {
    expect(prefixOf("w:p")).toBe("w");
    expect(localNameOf("w:p")).toBe("p");
    expect(prefixOf("p")).toBe("");
    expect(localNameOf("p")).toBe("p");
  });
});

describe("elementShape 与 elementEndIndex", () => {
  const tags = scanXml("<a><b/><c><d/></c></a>").tags;

  it("给出含结束标签的规范化形状", () => {
    expect(elementShape(tags, 0)).toEqual(["a", "b", "c", "d", "/c", "/a"]);
    expect(elementShape(tags, 2)).toEqual(["c", "d", "/c"]);
  });

  it("自闭合元素形状只含自身", () => {
    expect(elementShape(tags, 1)).toEqual(["b"]);
    expect(elementEndIndex(tags, 1)).toBe(1);
  });

  it("非法下标返回空形状", () => {
    expect(elementShape(tags, -1)).toEqual([]);
    expect(elementShape(tags, 999)).toEqual([]);
    expect(elementEndIndex(tags, 999)).toBe(-1);
  });

  it("结构不完整时退回到标签流末尾", () => {
    const broken = scanXml("<a><b>").tags;
    expect(elementEndIndex(broken, 0)).toBe(broken.length - 1);
  });
});
