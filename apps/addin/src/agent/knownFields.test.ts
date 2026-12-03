import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 「未知」标志必须同时有界面渲染与执行拦截。
 *
 * 这是「两个出口」问题的守卫。已经发生过六次：
 *
 * | 轮次 | 两个出口 | 漏了哪个 |
 * |---|---|---|
 * | 44 | 撤销底层 / 调用点 | 调用点 |
 * | 45 | 撤销 / 回滚 | 回滚 |
 * | 54 | Markdown 报告 / 界面 | 界面 |
 * | 55 | 报告 11 节 / 界面 7 节 | 界面整节 |
 * | 56 | 代码 / Skill 文档 | 文档 |
 * | 57 | 代码 / 用户文档 | 文档 |
 * | 60 | 界面提示 / 执行层拦截 | 拦截 |
 *
 * 第 60 轮最典型：第五十九轮加了 protectedRegionsKnown 并改了界面，
 * 但执行层仍然拿空数组当"没有保护区"——**提示了，没拦**。
 *
 * 规则：EditPlan 里每个表达"未知"的布尔字段（*Known），
 * 必须在**界面**里被读取，也必须在**执行层**被读取。
 * 只有一处 = 那个字段只起装饰作用。
 */

const here = dirname(fileURLToPath(import.meta.url));
const srcRoot = resolve(here, "..");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("「未知」标志必须两处都生效", () => {
  /** 从 protocol 的 EditPlan 定义里找出所有 *Known 字段。 */
  function knownFields(): string[] {
    const source = readFileSync(resolve(srcRoot, "../../../packages/protocol/src/editplan.ts"), "utf8");
    const planBlock = /export interface EditPlan \{([\s\S]*?)\n\}/.exec(source)?.[1] ?? "";
    return [...planBlock.matchAll(/^\s{2}([a-zA-Z][A-Za-z0-9]*Known):/gm)].map((m) => m[1] ?? "");
  }

  it("至少有一个 *Known 字段（否则这个守卫没意义）", () => {
    expect(knownFields().length).toBeGreaterThan(0);
  });

  it("每个 *Known 字段都在界面里被读取", () => {
    const ui = ["ui/EditPlanCard.tsx", "ui/ChatPanel.tsx"].map(read).join("\n");
    const missing = knownFields().filter((field) => !ui.includes(field));
    expect(missing).toEqual([]);
  });

  it("每个 *Known 字段都在执行层被读取", () => {
    const executor = read("agent/planExecutor.ts");
    const missing = knownFields().filter((field) => !executor.includes(field));
    expect(missing).toEqual([]);
  });

  it("界面读取 *Known 的分支里，未知状态有专门的文案（不能复用「无」）", () => {
    const ui = read("ui/EditPlanCard.tsx");
    // 至少出现一次"未知时用另一个键"的写法。
    expect(ui).toMatch(/!plan\.protectedRegionsKnown[\s\S]{0,80}t\("plan\.protectedUnknown"\)/);
  });
});
