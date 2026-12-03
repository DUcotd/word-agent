import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 空补丁不能报「成功」。
 *
 * `[].every(...)` 返回 `true` —— JavaScript 里最容易被忽略的一个事实。
 * 每个写工具都是这样校验的：
 *
 *   const checks = [];
 *   if (patch.bold !== undefined) checks.push(...);
 *   if (patch.size !== undefined) checks.push(...);
 *   passed: checks.every((c) => c.passed)
 *
 * 传入空 patch 时 checks 为空，`every` 恒真 → passed=true →
 * 工具报告「已执行并读回验证」，而**文档一个字节都没动**。
 *
 * 这类 bug 比失败更糟：用户看到绿色成功提示，就不会去检查文档。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("空补丁必须被拒绝", () => {
  const writer = read("office/writer.ts");

  it("有统一的空补丁拒绝函数", () => {
    expect(writer).toMatch(/function emptyPatchOutcome<[^>]*>\(/);
    expect(writer).toContain("SchemaValidation");
  });

  it("format_text 在写入前拒绝空 patch", () => {
    /*
     * 必须匹配「检查 + 拒绝」的形态，不是名字出现。
     * 区间取到 runInWord 为止 —— 拒绝必须发生在真正写文档之前。
     */
    const block = /export async function formatText[\s\S]{0,3000}?await runInWord\(/.exec(writer)?.[0] ?? "";
    /*
     * 查的是**条件与拒绝的配对**：
     *   if (!hasAnyField) { return emptyPatchOutcome(...) }
     * 只查名字出现的话，把条件改成 false 仍然通过（第七十八轮体检发现）。
     */
    expect(block).toMatch(/const hasAnyField = Object\.values\(normalized\)\.some\(/);
    expect(block).toMatch(/if \(!hasAnyField\) \{[\s\S]{0,200}?emptyPatchOutcome\(/);
  });

  it("format_paragraph 在写入前拒绝空 patch", () => {
    const block = /export async function formatParagraph[\s\S]{0,3000}?await runInWord\(/.exec(writer)?.[0] ?? "";
    expect(block).toMatch(/if \(!Object\.values\(format\)\.some\(\(value\) => value !== undefined\)\) \{/);
    expect(block).toMatch(/if \(!Object\.values\(format\)[\s\S]{0,200}?emptyPatchOutcome\(/);
  });

  it("set_paragraph_layout 的空检查发生在写入之前", () => {
    /*
     * 原来它在 replaceParagraphOoxml **之后**才检查：
     * 虽然也返回失败，但文档已经被无谓地改了一遍。
     */
    const before = writer.indexOf("Object.values(patch).some((value) => value !== undefined)") ;
    const write = writer.indexOf("await replaceParagraphOoxml(paragraphIndex, patched)");
    expect(before).toBeGreaterThan(-1);
    expect(write).toBeGreaterThan(-1);
    expect(before).toBeLessThan(write);
  });
});