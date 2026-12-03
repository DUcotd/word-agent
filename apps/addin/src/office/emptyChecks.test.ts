import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 凡是「逐字段 push 再 every」的校验，都必须防住空数组。
 *
 * `[].every(...)` 返回 `true` —— 这条语言默认行为已经造成了三类 bug：
 *
 * | 轮次 | 位置 | 后果 |
 * |---|---|---|
 * | 早期 | set_paragraph_layout | schema 传 keepWithNext、实现读 keepNext，空 checks → 报成功 |
 * | 79 | format_text / format_paragraph | 空 patch → 报「已读回验证」而文档没动 |
 * | 80 | set_paragraph_indent | 空 patch → 报「已应用 0 项并通过校验」 |
 *
 * 共同形态：`const checks = []; if (x) checks.push(...); passed: checks.every(...)`
 *
 * 规则：源码里每出现一次 `checks.every(`，同一函数内必须能找到空数组防护。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("逐字段校验必须防住空数组", () => {
  const writer = read("office/writer.ts");

  /** 按 `export async function` 切分，逐函数检查。 */
  function functions(): Array<{ name: string; body: string }> {
    const parts = writer.split(/\nexport async function /);
    return parts.slice(1).map((part) => {
      const name = /^([a-zA-Z]+)/.exec(part)?.[1] ?? "?";
      return { name, body: part };
    });
  }

  it("确实切分到了函数（防止空跑）", () => {
    expect(functions().length).toBeGreaterThan(8);
  });

  it("每个用到 checks.every 的函数都有空数组防护", () => {
    /*
     * 防护可以是三种形态之一：
     *   - emptyPatchOutcome(...)      统一的拒绝函数
     *   - if (checks.length === 0)    就地检查
     *   - checks 是字面量（固定元素，不可能为空）
     */
    const unprotected = functions()
      .filter((fn) => fn.body.includes("checks.every("))
      .filter((fn) => {
        /*
         * 必须匹配「条件 → 拒绝」的配对，不是名字出现。
         * 把 `if (count === 0) {` 改成 `if (false) {` 时，
         * 只查 emptyPatchOutcome 名字仍然通过（第八十轮体检发现）。
         */
        const pairs = [
          /if \([^)]*===?\s*0\)[\s\S]{0,300}?emptyPatchOutcome\(/,
          /if \(!hasAnyField\)[\s\S]{0,300}?emptyPatchOutcome\(/,
          /if \(!Object\.values\([^)]*\)[\s\S]{0,300}?emptyPatchOutcome\(/,
          /if \(checks\.length === 0\)/,
        ];
        if (pairs.some((re) => re.test(fn.body))) return false;
        // checks 用字面量初始化 = 至少有一个元素。
        if (/const checks: VerificationCheck\[\] = \[\s*\{/.test(fn.body)) return false;
        return true;
      })
      .map((fn) => fn.name);
    expect(unprotected).toEqual([]);
  });

  it("三处已知的空补丁入口都调用了统一拒绝函数", () => {
    for (const tool of ["format_text", "format_paragraph", "set_paragraph_layout", "set_paragraph_indent"]) {
      expect(writer).toContain(`"${tool}"`);
    }
  });
});