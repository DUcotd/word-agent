import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 降级索引下，只读工具不得再回头读 Word。
 *
 * 实测问题（用户截图）：横幅已经写着"完整索引建立失败，已改用正文 XML"，
 * 说明对象模型在这份文档上不可用；但 get_document_info 紧接着又去 load
 * paragraphs + tables + fields + bookmarks + sections 五个集合——
 * 那正是刚刚失败过的那套调用，于是它稳定地再失败一次，
 * 用户在对话里看到两条"Word 调用失败：GeneralException"。
 *
 * 索引里本来就有这些数字。工具层必须优先用索引。
 */

const here = dirname(fileURLToPath(import.meta.url));
const source = readFileSync(resolve(here, "../agent/toolExecutor.ts"), "utf8");

describe("get_document_info 优先走索引", () => {
  it("先判断 ctx.index，再决定要不要读 Word", () => {
    const start = source.indexOf('case "get_document_info"');
    expect(start).toBeGreaterThan(-1);
    const block = source.slice(start, start + 2600);
    // 断言顺序：索引分支必须出现在 readDocumentSnapshot 之前。
    const indexBranch = block.indexOf("if (fromIndex)");
    const wordCall = block.indexOf("await readDocumentSnapshot(");
    expect(indexBranch).toBeGreaterThan(-1);
    expect(wordCall).toBeGreaterThan(indexBranch);
  });

  it("从索引里分别统计各类型，而不是只数总数", () => {
    const start = source.indexOf('case "get_document_info"');
    const block = source.slice(start, start + 2600);
    // 只用总数会让"3 个表格"和"3 个域"无法区分。
    expect(block).toMatch(/query\(\{ type \}\)/);
    expect(block).toMatch(/count\("table"\)/);
    expect(block).toMatch(/count\("field"\)/);
  });

  it("结构数量为 0 时必须说明「未统计」，不能让它读成「没有」", () => {
    const start = source.indexOf('case "get_document_info"');
    const block = source.slice(start, start + 2600);
    expect(block).toMatch(/未统计/);
    expect(block).toMatch(/不代表文档里没有/);
  });
});
