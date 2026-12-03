/**
 * 表格结构读取。
 *
 * 为什么不用 Office.js 的 Table 对象直接读行属性：cantSplit（禁止行跨页）
 * 在 Office.js 里没有对应属性，只能从 trPr XML 里读。
 * 因此这里把"结构用 Office.js 读、属性用 OOXML 读"分开——
 * 两边各自做擅长的事，而不是硬用一个 API 硬扛。
 */

import { normalizeOfficeError, OfficeCallError } from "./errors.js";
import { runInWord } from "./host.js";
import { getTableRowOoxml, readTableRowPropertiesFromXml } from "./ooxml.js";

export interface TableRowInfo {
  rowIndex: number;
  cellCount: number;
  /** null 表示无法从 OOXML 读到该属性。 */
  cantSplit: boolean | null;
}

export interface TableInfo {
  tableIndex: number;
  rowCount: number;
  columnCount: number;
  styleId: string | null;
  rows: TableRowInfo[];
  detail: string;
}

/**
 * 读取指定表格的结构与行属性。
 *
 * @param tableIndex 表格在文档中的序号（0 基）
 * @param maxRows 最多读取多少行属性；大表格逐行读 OOXML 会很慢
 */
export async function readTableInfo(tableIndex: number, maxRows = 30): Promise<TableInfo> {
  const structure = await runInWord(async (context) => {
    const tables = context.document.tables;
    tables.load("items");
    await context.sync();

    const table = tables.items[tableIndex];
    if (!table) {
      throw new OfficeCallError("ItemNotFound", `表格下标越界：${tableIndex}`);
    }

    table.load("rowCount,values,style");
    table.rows.load("items");
    await context.sync();

    const rowCount = table.rowCount;
    const rows: Array<{ rowIndex: number; cellCount: number }> = [];
    const limit = Math.min(rowCount, maxRows);
    for (let i = 0; i < limit; i += 1) {
      const row = table.rows.items[i];
      if (!row) continue;
      row.cells.load("items");
      await context.sync();
      rows.push({ rowIndex: i, cellCount: row.cells.items.length });
    }

    return {
      rowCount,
      // values 是二维数组，取第一行长度作为列数；空表时为 0。
      columnCount: Array.isArray(table.values?.[0]) ? (table.values[0] as unknown[]).length : 0,
      styleId: typeof table.style === "string" && table.style.length > 0 ? table.style : null,
      rows,
    };
  });

  // 行属性从 OOXML 读：cantSplit 不在 Office.js 的对象模型里。
  const rows: TableRowInfo[] = [];
  for (const row of structure.rows) {
    let cantSplit: boolean | null = null;
    try {
      const xml = await getTableRowOoxml(tableIndex, row.rowIndex);
      cantSplit = readTableRowPropertiesFromXml(xml).cantSplit;
    } catch (error) {
      // 单行读不到不该让整个表格查询失败——如实标 null 即可。
      cantSplit = null;
      void normalizeOfficeError(error);
    }
    rows.push({ ...row, cantSplit });
  }

  return {
    tableIndex,
    rowCount: structure.rowCount,
    columnCount: structure.columnCount,
    styleId: structure.styleId,
    rows,
    detail:
      rows.length < structure.rowCount
        ? `共 ${structure.rowCount} 行，仅读取前 ${rows.length} 行的跨页属性（避免大表格过慢）`
        : `共 ${structure.rowCount} 行 × ${structure.columnCount} 列`,
  };
}
