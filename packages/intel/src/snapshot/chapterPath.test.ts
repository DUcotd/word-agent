import { describe, expect, it } from "vitest";
import { computeChapterPaths } from "./chapterPath.js";
import { heading, node, paragraph } from "../testing/fixtures.js";

describe("computeChapterPaths", () => {
  it("按层级嵌套：一级标题后跟二级标题形成两级路径", () => {
    const result = computeChapterPaths([
      heading("h1", "第二章", 1),
      heading("h2", "2.1 小节", 2),
      paragraph("p1", "正文。"),
    ]);
    expect(result[0]!.chapterPath).toEqual(["第二章"]);
    expect(result[1]!.chapterPath).toEqual(["第二章", "2.1 小节"]);
    expect(result[2]!.chapterPath).toEqual(["第二章", "2.1 小节"]);
  });

  it("同级标题替换而不是追加", () => {
    const result = computeChapterPaths([
      heading("h1", "第二章", 1),
      heading("h2", "2.1 甲", 2),
      heading("h3", "2.2 乙", 2),
      paragraph("p1", "正文。"),
    ]);
    expect(result[3]!.chapterPath).toEqual(["第二章", "2.2 乙"]);
  });

  it("更高级标题弹出所有深层标题", () => {
    const result = computeChapterPaths([
      heading("h1", "第一章", 1),
      heading("h2", "1.1 甲", 2),
      heading("h3", "1.1.1 乙", 3),
      heading("h4", "第二章", 1),
      paragraph("p1", "正文。"),
    ]);
    expect(result[3]!.chapterPath).toEqual(["第二章"]);
    expect(result[4]!.chapterPath).toEqual(["第二章"]);
  });

  it("首个标题之前的节点路径为空", () => {
    const result = computeChapterPaths([paragraph("p0", "封面文字。"), heading("h1", "第一章", 1)]);
    expect(result[0]!.chapterPath).toEqual([]);
    expect(result[1]!.chapterPath).toEqual(["第一章"]);
  });

  it("outlineLevel 为 null 的标题按一级处理", () => {
    const result = computeChapterPaths([
      node({ anchorId: "h1", type: "heading", text: "标题甲", outlineLevel: null }),
      heading("h2", "子标题", 2),
    ]);
    expect(result[1]!.chapterPath).toEqual(["标题甲", "子标题"]);
  });

  it("outlineLevel 为 0 时也按一级处理（Word 用它表示正文级别）", () => {
    const result = computeChapterPaths([
      node({ anchorId: "h1", type: "heading", text: "标题甲", outlineLevel: 0 }),
      heading("h2", "子标题", 2),
    ]);
    expect(result[1]!.chapterPath).toEqual(["标题甲", "子标题"]);
  });

  it("普通段落即使带 outlineLevel 也不改变路径", () => {
    const result = computeChapterPaths([
      heading("h1", "第一章", 1),
      node({ anchorId: "p1", type: "paragraph", text: "正文。", outlineLevel: 3 }),
      heading("h2", "第二章", 1),
    ]);
    expect(result[1]!.chapterPath).toEqual(["第一章"]);
    expect(result[2]!.chapterPath).toEqual(["第二章"]);
  });

  it("标题文字会 trim", () => {
    const result = computeChapterPaths([heading("h1", "  第一章  ", 1)]);
    expect(result[0]!.chapterPath).toEqual(["第一章"]);
  });

  it("返回新数组且不修改入参", () => {
    const input = [heading("h1", "第一章", 1), paragraph("p1", "正文。")];
    const before = JSON.stringify(input);
    const result = computeChapterPaths(input);
    expect(result).not.toBe(input);
    expect(JSON.stringify(input)).toBe(before);
    expect(input[1]!.chapterPath).toBeUndefined();
  });

  it("空数组返回空数组", () => {
    expect(computeChapterPaths([])).toEqual([]);
  });
});
