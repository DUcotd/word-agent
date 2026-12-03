import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 空 catch 必须写清为什么可以吞。
 *
 * 静默吞错是这个项目里最反复的一类问题：
 *
 * | 轮次 | 位置 | 后果 |
 * |---|---|---|
 * | 49 | 保护区扫描 | 参考文献区失去保护 |
 * | 51 | 诊断探针 | 报告得出「go」而某项没测成 |
 * | 59 | 计划生成 | 「无法确认」显示成「无」 |
 *
 * 三者都不是"抛异常没接住"，而是**接住了但什么都没做，也没告诉任何人**。
 *
 * 这条守卫不禁止空 catch——有些降级确实是正确的（关闭服务失败不该阻断其余）。
 * 它要求的是：**旁边必须有一句人话解释**。
 */

const here = dirname(fileURLToPath(import.meta.url));
// here = apps/addin/src/agent → 上四级才是仓库根。
const repoRoot = resolve(here, "../../../..");

const ROOTS = [
  "apps/addin/src",
  "apps/gateway/src",
  "packages/intel/src",
  "packages/tools/src",
  "packages/engine/src",
  "packages/extensions/src",
];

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
      if (!["node_modules", "dist", "bin", "obj", "__pycache__"].includes(entry)) out.push(...walk(full));
      continue;
    }
    if (/\.(ts|tsx)$/.test(entry) && !/\.test\.tsx?$/.test(entry)) out.push(full);
  }
  return out;
}

describe("空 catch 必须写明原因", () => {
  const files = ROOTS.flatMap((root) => walk(join(repoRoot, root)));

  /** 收集所有"catch 块内只有注释或空"的位置。 */
  function silentCatches(): Array<{ file: string; line: number; explained: boolean }> {
    const found: Array<{ file: string; line: number; explained: boolean }> = [];
    for (const file of files) {
      const lines = readFileSync(file, "utf8").split("\n");
      for (let i = 0; i < lines.length; i += 1) {
        /*
         * 两种写法都要覆盖：
         *   catch {          ← 块体在下一行
         *   catch { }        ← 单行空块（上一版正则漏了这种，守卫自身有洞）
         */
        const line = lines[i] ?? "";
        if (/catch\s*(\([^)]*\))?\s*\{\s*\}/.test(line)) {
          found.push({ file, line: i + 1, explained: false });
          continue;
        }
        if (!/catch\s*(\([^)]*\))?\s*\{\s*$/.test(line)) continue;
        const body = lines.slice(i + 1, i + 5);
        const hasCode = body.some(
          (l) => l.trim().length > 0 && !/^\s*(\/\/|\*)/.test(l) && l.trim() !== "}",
        );
        if (hasCode) continue;
        // 有注释且注释不是空话 → 视为已解释。
        const comment = body
          .filter((l) => /^\s*(\/\/|\*)/.test(l))
          .map((l) => l.replace(/^\s*(\/\/|\*)\s?/, "").trim())
          .join(" ");
        found.push({ file, line: i + 1, explained: comment.length >= 8 });
      }
    }
    return found;
  }

  it("扫描到了源码（防止空跑）", () => {
    expect(files.length).toBeGreaterThan(50);
  });

  it("每个空 catch 都写了至少 8 个字的理由", () => {
    const unexplained = silentCatches()
      .filter((item) => !item.explained)
      .map((item) => `${item.file.replace(repoRoot + "\\", "").replace(repoRoot + "/", "")}:${item.line}`);
    expect(unexplained).toEqual([]);
  });
});