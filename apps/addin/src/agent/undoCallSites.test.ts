import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 「新增返回字段但漏改调用点」的守卫。
 *
 * 这个测试来自一次真实的疏漏：`undoDocument` 增加了 `truncated`
 * （只退了一部分），但只有 `OperationLog` 处理了它。
 * `rollbackApplied` 与 `EditPlanCard` 仍然只看 `ok`——
 * 于是"只回滚了 25/100 步"被报告成"已回滚"，
 * 用户以为文档回到执行前，实际上还有 75 步改动留在里面。
 *
 * 规则：**每个调用 `undoDocument(` 或 `redoDocument(` 的位置，
 * 必须在同一文件里提到 `truncated`**。没提到就说明它把"部分完成"当成了"完成"。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function collectSources(): Array<{ path: string; text: string }> {
  const out: Array<{ path: string; text: string }> = [];
  const walk = (dir: string): void => {
    for (const entry of readdirSync(dir)) {
      const full = join(dir, entry);
      if (statSync(full).isDirectory()) {
        walk(full);
        continue;
      }
      if (!/\.(ts|tsx)$/.test(entry)) continue;
      if (/\.test\.tsx?$/.test(entry)) continue;
      out.push({ path: full, text: readFileSync(full, "utf8") });
    }
  };
  walk(srcRoot);
  return out;
}

describe("undo / redo 的所有调用点都必须处理 truncated", () => {
  const sources = collectSources();

  /** 真正"调用"的行：排除 import 与注释里的提及。 */
  const callSites = sources.flatMap((file) =>
    file.text
      .split("\n")
      .map((line, index) => ({ file: file.path, line, index }))
      .filter(({ line }) => /await\s+(undoDocument|redoDocument)\(/.test(line)),
  );

  it("确实找到了调用点（防止这个测试空跑）", () => {
    expect(callSites.length).toBeGreaterThanOrEqual(3);
  });

  it("每个调用所在文件都提到了 truncated", () => {
    const missing = callSites
      .map(({ file }) => file)
      .filter((file, index, all) => all.indexOf(file) === index)
      .filter((file) => {
        const source = sources.find((s) => s.path === file)!;
        return !source.text.includes("truncated");
      })
      .map((file) => file.replace(srcRoot + "\\", "").replace(srcRoot + "/", ""));

    expect(missing).toEqual([]);
  });
});
