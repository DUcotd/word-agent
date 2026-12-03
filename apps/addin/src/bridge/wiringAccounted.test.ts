import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * Bridge 客户端方法：要么被调用，要么写清为什么不调。
 *
 * 第七十二轮发现 `saveCopy` / `exportPdf` / `undoRecord` 三个方法从未被调用。
 * 但「没被调用」有两种完全不同的原因：
 *
 * | 原因 | 该怎么办 |
 * |---|---|
 * | 漏了（功能该有却没有） | 接通 |
 * | 有意不接（接上会更糟） | 写清原因 |
 *
 * 不加区分的话，后来的人无法判断是「还没做」还是「决定不做」，
 * 于是要么重复踩坑，要么把有意的设计当成 bug 改掉。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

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
    if (/\.tsx?$/.test(entry) && !/\.test\.tsx?$/.test(entry)) out.push(full);
  }
  return out;
}

describe("Bridge 客户端方法都有交代", () => {
  const client = read("bridge/client.ts");
  /*
   * 扫描**整个 src**，不只是执行器。
   * 第七十三轮第一版只查了 toolExecutor，把诊断页里的 listSessions 误判为未使用。
   */
  const others = walk(srcRoot)
    .filter((file) => !file.endsWith("bridge" + require("node:path").sep + "client.ts"))
    .map((file) => readFileSync(file, "utf8"))
    .join("\n");

  const methods = [...client.matchAll(/\n  async ([a-zA-Z]+)\(/g)].map((m) => m[1] ?? "");

  it("确实解析到了方法（防止空跑）", () => {
    expect(methods.length).toBeGreaterThanOrEqual(6);
  });

  it("每个方法要么在别处被调用，要么在注释里写明「有意不接线」", () => {
    const silent = methods.filter((name) => {
      if (new RegExp(`\\.${name}\\(`).test(others)) return false;
      /*
       * 未调用时必须能找到说明。
       * 关键词固定为「有意不接线」——含糊的"暂不"不算，
       * 因为它无法区分"计划中"与"决定不做"。
       *
       * 必须取**紧邻的上一段注释**（到上一个方法定义为止），
       * 不能只看 800 字窗口：相邻方法的说明会被误算进来，
       * 于是删掉某一个的说明时守卫仍然通过（第七十三轮体检发现）。
       */
      const index = client.indexOf(`async ${name}(`);
      const before = client.slice(Math.max(0, index - 800), index);
      const lastMethod = Math.max(before.lastIndexOf("\n  async "), before.lastIndexOf("\n  /**"));
      const docBlock = lastMethod >= 0 ? before.slice(lastMethod) : before;
      return !docBlock.includes("有意不接线");
    });
    expect(silent).toEqual([]);
  });

  it("exportPdf 有 COM 降级路径（Office.js 失败时）", () => {
    const executor = read("agent/toolExecutor.ts");
    expect(executor).toMatch(/client\.exportPdf\(/);
    /*
     * toContain 够用：officeJsError 是 catch 里赋值的变量，
     * 它出现就说明确实捕获了 Office.js 的失败——
     * 上面的 toMatch 已经锁住了「真的调用了 COM」这个关键点。
     */
    expect(executor).toContain("officeJsError");
  });

  it("exportPdf 降级时如实说明「文件不在下载目录」", () => {
    const executor = read("agent/toolExecutor.ts");
    expect(executor).toMatch(/下载不可用|不在下载目录/);
  });
});