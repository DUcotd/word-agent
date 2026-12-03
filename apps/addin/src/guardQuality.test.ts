import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 守卫测试自身的一致性检查。
 *
 * 「出现过」vs「被使用」这个区别，在第七十七轮已经是**第五次**栽在上面：
 *
 * | 轮次 | 守卫 | 漏在哪 |
 * |---|---|---|
 * | 64 | truncationDisclosure | 注释里出现也算披露 |
 * | 67 | errorSurfaces | import 行里出现也算调用 |
 * | 68 | toolResultSurfaces | 常量假的条件块内仍算读取 |
 * | 73 | wiringAccounted | 相邻方法的说明被误算 |
 * | 77 | operationPersistence | transaction([...]) 里的名字也算 |
 *
 * 靠记性防不住（五次都证明了）。所以这里把规则机械化：
 * **对源码文本的断言，如果只用 toContain("字面量")，就无法区分"出现"与"使用"。**
 *
 * 这条测试不禁止 toContain——它要求每个这类断言旁边有说明，
 * 或者断言的对象本身是消息/内容（那些场景 toContain 是正确选择）。
 */

// here 就是 apps/addin/src（本文件在 src 根下）。
const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = here;

function walk(dir: string): string[] {
  const out: string[] = [];
  let entries: string[];
  try {
    entries = readdirSync(dir);
  } catch {
    return out;
  }
  for (const entry of entries) {
    const full = join(dir, entry);
    let info;
    try {
      info = statSync(full);
    } catch {
      continue;
    }
    if (info.isDirectory()) {
      if (!["node_modules", "dist"].includes(entry)) out.push(...walk(full));
      continue;
    }
    if (/\.test\.tsx?$/.test(entry)) out.push(full);
  }
  return out;
}

/** 读取源码文件的守卫（对文本断言，而不是对运行结果断言）。 */
const SOURCE_GUARDS = [
  "agent/planResultSurfaces.test.ts",
  "agent/knownFields.test.ts",
  "agent/truncationDisclosure.test.ts",
  "ui/errorSurfaces.test.ts",
  "ui/toolResultSurfaces.test.ts",
  "state/operationPersistence.test.ts",
  "state/runModePersistence.test.ts",
  "state/settingsLoad.test.ts",
  "ui/failurePersistence.test.ts",
  "bridge/wiring.test.ts",
  "bridge/wiringAccounted.test.ts",
  "office/sessionBootstrap.test.ts",
  "ui/modelServiceForm.test.ts",
  "agent/indexFirstReads.test.ts",
  "agent/anchorAndTimeline.test.ts",
];

describe("源码守卫必须区分「出现」与「使用」", () => {
  it("守卫清单里的文件都存在", () => {
    const missing = SOURCE_GUARDS.filter((rel) => {
      try {
        statSync(resolve(srcRoot, rel));
        return false;
      } catch {
        return true;
      }
    });
    expect(missing).toEqual([]);
  });

  it("每个源码守卫都至少有一处正则或调用形态断言（不能全是 toContain）", () => {
    /*
     * 全用 toContain 的守卫无法发现"改名了但还在注释里"这类回归。
     * 要求至少一处 toMatch（可表达结构）或 toEqual（可表达集合）。
     */
    const weak = SOURCE_GUARDS.filter((rel) => {
      const source = readFileSync(resolve(srcRoot, rel), "utf8");
      return !/\.toMatch\(|\.toEqual\(/.test(source);
    });
    expect(weak).toEqual([]);
  });

  it("对源码断言 toContain 的地方，附近有解释为什么够用", () => {
    /*
     * 不禁止 toContain——断言"类型里声明了字段"用它是合理的。
     * 但要求 6 行内有注释说明，否则读者无法判断这是有意的还是偷懒。
     */
    const unexplained: string[] = [];
    for (const rel of SOURCE_GUARDS) {
      const lines = readFileSync(resolve(srcRoot, rel), "utf8").split("\n");
      lines.forEach((line, index) => {
        if (!/expect\(\w+\)\.toContain\(/.test(line)) return;
        const nearby = lines.slice(Math.max(0, index - 6), index + 2).join("\n");
        if (/\/\/|\*/.test(nearby)) return;
        unexplained.push(`${rel}:${index + 1}`);
      });
    }
    expect(unexplained).toEqual([]);
  });
});