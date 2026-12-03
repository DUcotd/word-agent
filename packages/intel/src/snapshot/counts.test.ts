import { describe, expect, it } from "vitest";
import type { SectionInfo } from "@word-agent/protocol";
import { countStructure } from "./counts.js";
import { node, paragraph, snapshotOf } from "../testing/fixtures.js";

const section: SectionInfo = {
  sectionId: "s1",
  index: 0,
  pageWidth: 595,
  pageHeight: 842,
  margins: null,
  orientation: "portrait",
};

describe("countStructure", () => {
  it("统计各类节点数量", () => {
    const snapshot = snapshotOf([
      node({ anchorId: "h1", type: "heading", text: "标题" }),
      paragraph("p1", "正文。"),
      paragraph("p2", "正文二。"),
      node({ anchorId: "t1", type: "table", text: "", formatSnapshot: { rowCount: 3 } }),
      node({ anchorId: "c1", type: "cell", text: "格" }),
      node({ anchorId: "c2", type: "cell", text: "格" }),
      node({ anchorId: "i1", type: "image", text: "" }),
      node({ anchorId: "f1", type: "field", text: "" }),
      node({ anchorId: "b1", type: "bookmark", text: "" }),
      node({ anchorId: "e1", type: "equation", text: "" }),
    ]);
    snapshot.sections = [section];

    expect(countStructure(snapshot)).toEqual({
      paragraphs: 2,
      tables: 1,
      rows: 3,
      cells: 2,
      headings: 1,
      images: 1,
      fields: 1,
      bookmarks: 1,
      equations: 1,
      sections: 1,
    });
  });

  it("表格缺 rowCount 时行数为 0 而不是猜测", () => {
    const snapshot = snapshotOf([node({ anchorId: "t1", type: "table", text: "" })]);
    expect(countStructure(snapshot).rows).toBe(0);
  });

  it("rowCount 非法（负数/非数字/非有限值）时按 0 处理", () => {
    const snapshot = snapshotOf([
      node({ anchorId: "t1", type: "table", text: "", formatSnapshot: { rowCount: -2 } }),
      node({ anchorId: "t2", type: "table", text: "", formatSnapshot: { rowCount: "3" } }),
      node({ anchorId: "t3", type: "table", text: "", formatSnapshot: { rowCount: Number.NaN } }),
      node({ anchorId: "t4", type: "table", text: "", formatSnapshot: { rowCount: 2.7 } }),
    ]);
    // 只有最后一个是合法正数，且向下取整
    expect(countStructure(snapshot).rows).toBe(2);
  });

  it("空快照全为 0", () => {
    expect(countStructure(snapshotOf([]))).toEqual({
      paragraphs: 0,
      tables: 0,
      rows: 0,
      cells: 0,
      headings: 0,
      images: 0,
      fields: 0,
      bookmarks: 0,
      equations: 0,
      sections: 0,
    });
  });

  it("section 类型节点不重复计入 sections（以 sectPr 为准）", () => {
    const snapshot = snapshotOf([node({ anchorId: "s1", type: "section", text: "" })]);
    snapshot.sections = [section];
    expect(countStructure(snapshot).sections).toBe(1);
  });

  it("未知节点类型不抛错也不计入任何计数", () => {
    const snapshot = snapshotOf([node({ anchorId: "x", type: "revision", text: "" })]);
    const counts = countStructure(snapshot);
    expect(Object.values(counts).reduce((a, b) => a + b, 0)).toBe(0);
  });
});
