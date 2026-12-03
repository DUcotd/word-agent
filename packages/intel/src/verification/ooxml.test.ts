import { describe, expect, it } from "vitest";
import { diffOoxml, ooxmlSignature, validateOoxmlFragment } from "./ooxml.js";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';

/** 一段合法正文片段。 */
const validParagraph = `<w:p ${W}><w:r><w:t>正文内容</w:t></w:r></w:p>`;

/** 一段合法公式片段。 */
const validMath = `<m:oMathPara ${W} ${M}><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>`;

/** 一段带图片关系引用的合法片段。 */
const validImage = `<w:p ${W} ${R}><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rId5"/></w:drawing></w:r></w:p>`;

/** 一段带完整域的合法片段。 */
const validField = `<w:p ${W}><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;

/** 一段带修订标记的合法片段。 */
const validRevision = `<w:p ${W}><w:ins w:id="1" w:author="作者" w:date="2026-01-01T00:00:00Z"><w:r><w:t>插入的文字</w:t></w:r></w:ins></w:p>`;

describe("validateOoxmlFragment：合法片段", () => {
  it("普通段落通过", () => {
    const result = validateOoxmlFragment(validParagraph);
    expect(result.ok).toBe(true);
    expect(result.issues).toEqual([]);
  });

  it("行内公式通过", () => {
    expect(validateOoxmlFragment(validMath).ok).toBe(true);
  });

  it("带 r:embed 的图片片段通过", () => {
    expect(validateOoxmlFragment(validImage).ok).toBe(true);
  });

  it("完整的域代码通过", () => {
    const result = validateOoxmlFragment(validField);
    expect(result.ok).toBe(true);
    expect(result.issues).toEqual([]);
  });

  it("带 w:id/w:author 的修订标记通过", () => {
    expect(validateOoxmlFragment(validRevision).ok).toBe(true);
  });

  it("requireNamespaces 满足时通过", () => {
    expect(validateOoxmlFragment(validMath, { requireNamespaces: ["w", "m"] }).ok).toBe(true);
  });
});

describe("validateOoxmlFragment：未闭合标签", () => {
  it("缺少结束标签 → 失败", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><w:r><w:t>正文</w:t></w:r>`);
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "unclosed-element")).toBe(true);
    expect(result.issues.every((i) => i.severity === "error")).toBe(true);
  });

  it("结束标签不匹配 → 失败", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><w:r></w:p></w:r>`);
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "mismatched-close")).toBe(true);
  });

  it("空片段 → 失败", () => {
    const result = validateOoxmlFragment("   ");
    expect(result.ok).toBe(false);
    expect(result.issues[0]!.code).toBe("empty-fragment");
  });

  it("非字符串输入 → 失败", () => {
    expect(validateOoxmlFragment(null as unknown as string).ok).toBe(false);
  });
});

describe("validateOoxmlFragment：命名空间", () => {
  it("使用 w: 前缀但缺 xmlns:w → 失败", () => {
    const result = validateOoxmlFragment("<w:p><w:r><w:t>正文</w:t></w:r></w:p>");
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "missing-word-namespace")).toBe(true);
  });

  it("使用未声明的前缀 → 失败并指出前缀", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>`);
    expect(result.ok).toBe(false);
    const issue = result.issues.find((i) => i.code === "undeclared-namespace-prefix");
    expect(issue?.message).toContain("m");
  });

  it("requireNamespaces 缺项 → 失败", () => {
    const result = validateOoxmlFragment(validParagraph, { requireNamespaces: ["w", "m"] });
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "missing-required-namespace")).toBe(true);
  });
});

describe("validateOoxmlFragment：关系引用", () => {
  it("r:embed 为空 → 失败", () => {
    const result = validateOoxmlFragment(
      `<w:p ${W} ${R}><w:r><w:drawing><a:blip xmlns:a="urn:a" r:embed=""/></w:drawing></w:r></w:p>`,
    );
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "empty-relationship-id")).toBe(true);
  });

  it("不传关系表时不误报悬空引用", () => {
    const result = validateOoxmlFragment(
      `<w:p ${W} ${R}><w:r><w:drawing><a:blip xmlns:a="urn:a" r:embed="rId99"/></w:drawing></w:r></w:p>`,
    );
    // 片段本身拿不到 .rels，无法证明悬空；宁可漏报也不误报
    expect(result.ok).toBe(true);
  });

  it("传入关系表后，悬空 r:embed → 失败", () => {
    const result = validateOoxmlFragment(
      `<w:p ${W} ${R}><w:r><w:drawing><a:blip xmlns:a="urn:a" r:embed="rId99"/></w:drawing></w:r></w:p>`,
      { relationshipIds: ["rId1", "rId2"] },
    );
    expect(result.ok).toBe(false);
    const issue = result.issues.find((i) => i.code === "dangling-relationship");
    expect(issue?.message).toContain("rId99");
    expect(issue?.severity).toBe("error");
  });

  it("传入关系表且 ID 存在时通过", () => {
    const result = validateOoxmlFragment(
      `<w:p ${W} ${R}><w:r><w:drawing><a:blip xmlns:a="urn:a" r:embed="rId5"/></w:drawing></w:r></w:p>`,
      { relationshipIds: ["rId5"] },
    );
    expect(result.ok).toBe(true);
  });
});

describe("validateOoxmlFragment：公式结构", () => {
  it("空的 m:oMath → 失败", () => {
    const result = validateOoxmlFragment(`<m:oMathPara ${W} ${M}><m:oMath></m:oMath></m:oMathPara>`);
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "empty-omath")).toBe(true);
  });

  it("含 m:f 分式的公式通过", () => {
    const result = validateOoxmlFragment(
      `<m:oMathPara ${W} ${M}><m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>`,
    );
    expect(result.ok).toBe(true);
  });
});

describe("validateOoxmlFragment：域代码", () => {
  it("域未闭合 → 失败", () => {
    const result = validateOoxmlFragment(
      `<w:p ${W}><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r></w:p>`,
    );
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "unclosed-field")).toBe(true);
  });

  it("多余的 end → 失败", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`);
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "unbalanced-field")).toBe(true);
  });

  it("instrText 出现在域外 → 失败", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><w:r><w:instrText> PAGE </w:instrText></w:r></w:p>`);
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "instrtext-outside-field")).toBe(true);
  });
});

describe("validateOoxmlFragment：修订标记", () => {
  it("缺 w:id → 失败", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><w:ins w:author="作者"><w:r><w:t>甲</w:t></w:r></w:ins></w:p>`);
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "revision-missing-id")).toBe(true);
  });

  it("缺 w:author → 警告（不阻塞）", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><w:ins w:id="2"><w:r><w:t>甲</w:t></w:r></w:ins></w:p>`);
    expect(result.ok).toBe(true);
    expect(result.issues.some((i) => i.code === "revision-missing-author" && i.severity === "warning")).toBe(true);
  });

  it("w:del 同样校验", () => {
    const result = validateOoxmlFragment(`<w:p ${W}><w:del><w:r><w:delText>甲</w:delText></w:r></w:del></w:p>`);
    expect(result.ok).toBe(false);
    expect(result.issues.some((i) => i.code === "revision-missing-id")).toBe(true);
  });
});

describe("ooxmlSignature", () => {
  it("提取关系 ID、公式形状、域代码、书签、修订", () => {
    const xml = `<w:p ${W} ${R} ${M}><w:bookmarkStart w:id="0" w:name="_Toc1"/><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:ins w:id="7" w:author="a"><w:r><w:t>甲</w:t></w:r></w:ins><a:blip xmlns:a="urn:a" r:embed="rId2"/></w:p>`;
    const signature = ooxmlSignature(xml);
    expect(signature.relationshipIds).toEqual(["r:embed=rId2"]);
    expect(signature.mathShapes).toEqual([["m:oMath", "m:r", "m:t", "/m:t", "/m:r", "/m:oMath"]]);
    expect(signature.fieldCodes).toEqual(["PAGE"]);
    expect(signature.bookmarks).toEqual(["_Toc1"]);
    expect(signature.revisions).toEqual(["w:ins#7"]);
  });

  it("空片段给出空签名", () => {
    const signature = ooxmlSignature("<w:p xmlns:w=\"urn:w\"/>");
    expect(signature.relationshipIds).toEqual([]);
    expect(signature.mathShapes).toEqual([]);
  });
});

describe("diffOoxml", () => {
  it("相同片段 → changed=false", () => {
    const result = diffOoxml(validParagraph, validParagraph);
    expect(result.changed).toBe(false);
    expect(result.addedPaths).toEqual([]);
    expect(result.removedPaths).toEqual([]);
  });

  it("属性顺序/空白差异不算改动", () => {
    const a = `<w:p ${W}><w:r><w:t>甲</w:t></w:r></w:p>`;
    const b = `<w:p   ${W} ><w:r>\n<w:t>甲</w:t></w:r></w:p>`;
    expect(diffOoxml(a, b).changed).toBe(false);
  });

  it("文本内容变化不改变对象签名（内容验证由哈希负责）", () => {
    const a = `<w:p ${W}><w:r><w:t>旧文字</w:t></w:r></w:p>`;
    const b = `<w:p ${W}><w:r><w:t>新文字</w:t></w:r></w:p>`;
    expect(diffOoxml(a, b).changed).toBe(false);
  });

  it("新增图片关系 → 记为 addedPaths", () => {
    const before = `<w:p ${W} ${R}><w:r><a:blip xmlns:a="urn:a" r:embed="rId1"/></w:r></w:p>`;
    const after = `<w:p ${W} ${R}><w:r><a:blip xmlns:a="urn:a" r:embed="rId1"/><a:blip xmlns:a="urn:a" r:embed="rId2"/></w:r></w:p>`;
    const result = diffOoxml(before, after);
    expect(result.changed).toBe(true);
    expect(result.addedPaths).toContain("relationship:r:embed=rId2");
  });

  it("图片关系被替换 → 同时记 added 与 removed", () => {
    const before = `<w:p ${W} ${R}><w:r><a:blip xmlns:a="urn:a" r:embed="rId1"/></w:r></w:p>`;
    const after = `<w:p ${W} ${R}><w:r><a:blip xmlns:a="urn:a" r:embed="rId9"/></w:r></w:p>`;
    const result = diffOoxml(before, after);
    expect(result.addedPaths).toContain("relationship:r:embed=rId9");
    expect(result.removedPaths).toContain("relationship:r:embed=rId1");
  });

  it("公式结构变化 → 记为 m:oMath 差异", () => {
    const before = `<m:oMathPara ${W} ${M}><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>`;
    const after = `<m:oMathPara ${W} ${M}><m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>y</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara>`;
    const result = diffOoxml(before, after);
    expect(result.changed).toBe(true);
    expect(result.addedPaths.some((p) => p.startsWith("m:oMath[0]"))).toBe(true);
    expect(result.removedPaths.some((p) => p.startsWith("m:oMath[0]"))).toBe(true);
  });

  it("公式被删除 → removedPaths 记录", () => {
    const before = `<m:oMathPara ${W} ${M}><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>`;
    const after = `<m:oMathPara ${W} ${M}></m:oMathPara>`;
    const result = diffOoxml(before, after);
    expect(result.removedPaths).toContain("m:oMath[0]");
  });

  it("域代码变化 → 记为 field 差异", () => {
    const before = `<w:p ${W}><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
    const after = `<w:p ${W}><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`;
    const result = diffOoxml(before, after);
    expect(result.addedPaths).toContain("field:NUMPAGES");
    expect(result.removedPaths).toContain("field:PAGE");
  });

  it("书签与修订变化 → 记为对应差异", () => {
    const before = `<w:p ${W}><w:bookmarkStart w:id="0" w:name="甲"/></w:p>`;
    const after = `<w:p ${W}><w:bookmarkStart w:id="0" w:name="乙"/><w:ins w:id="3" w:author="a"><w:r><w:t>x</w:t></w:r></w:ins></w:p>`;
    const result = diffOoxml(before, after);
    expect(result.addedPaths).toContain("bookmark:乙");
    expect(result.removedPaths).toContain("bookmark:甲");
    expect(result.addedPaths).toContain("revision:w:ins#3");
  });

  it("修改前的历史问题降级为警告，修改后的问题保持 error", () => {
    const broken = "<w:p><w:r></w:p>";
    const result = diffOoxml(broken, validParagraph);
    const fromBefore = result.issues.filter((i) => i.code === "mismatched-close");
    expect(fromBefore.every((i) => i.severity === "warning")).toBe(true);
  });

  it("修改后新出现的错误保持 error 级别", () => {
    const result = diffOoxml(validParagraph, "<w:p><w:r></w:p>");
    expect(result.issues.some((i) => i.severity === "error")).toBe(true);
  });
});
