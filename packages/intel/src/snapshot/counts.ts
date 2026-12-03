/**
 * 结构计数：验证层"结构"一级的输入（计划 4.8.1）。
 *
 * 计数只回答"数量对不对"，不能替代对象身份校验（计划 4.8.2 明确要求不能只比数量）；
 * 这里刻意只做纯统计，把语义比较留给 verifyStructure 与 diffNodes。
 */
import type { DocumentSnapshot, DocumentNode } from "@word-agent/protocol";

/** 结构计数。字段与 INTERFACES.md 2.3 逐字一致。 */
export interface StructureCounts {
  paragraphs: number;
  tables: number;
  rows: number;
  cells: number;
  headings: number;
  images: number;
  fields: number;
  bookmarks: number;
  equations: number;
  sections: number;
}

/**
 * 表格行与单元格不是独立节点类型（DocumentNodeType 里只有 table 与 cell），
 * 因此行数从表格节点的 formatSnapshot.rowCount 读取；缺失时退化为 0 而不是猜。
 */
function readRowCount(node: DocumentNode): number {
  const raw = node.formatSnapshot["rowCount"];
  return typeof raw === "number" && Number.isFinite(raw) && raw > 0 ? Math.floor(raw) : 0;
}

/**
 * 统计结构计数，用于验证层。
 *
 * sections 取 snapshot.sections.length 而不是节点里的 section 类型节点：
 * 分节信息来自 sectPr，是权威来源；节点列表里的 section 节点可能因采集粒度而缺失。
 */
export function countStructure(snapshot: DocumentSnapshot): StructureCounts {
  const counts: StructureCounts = {
    paragraphs: 0,
    tables: 0,
    rows: 0,
    cells: 0,
    headings: 0,
    images: 0,
    fields: 0,
    bookmarks: 0,
    equations: 0,
    sections: Array.isArray(snapshot.sections) ? snapshot.sections.length : 0,
  };

  for (const node of snapshot.nodes) {
    switch (node.type) {
      case "paragraph":
        counts.paragraphs += 1;
        break;
      case "table":
        counts.tables += 1;
        counts.rows += readRowCount(node);
        break;
      case "cell":
        counts.cells += 1;
        break;
      case "heading":
        counts.headings += 1;
        break;
      case "image":
        counts.images += 1;
        break;
      case "field":
        counts.fields += 1;
        break;
      case "bookmark":
        counts.bookmarks += 1;
        break;
      case "equation":
        counts.equations += 1;
        break;
      default:
        break;
    }
  }

  return counts;
}
