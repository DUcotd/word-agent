import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 计划执行层不能丢掉工具层的 warnings / verification。
 *
 * 第六十八轮修好了「ToolTrace 不显示 warnings」，但那只覆盖**单次工具调用**。
 * 用户点「批准」执行计划时走的是 planExecutor，它把每个操作的结果
 * 重新打包成 OperationResult——而那个结构里**根本没有这两个字段**。
 *
 * 于是：工具层算出了「上标与下标互斥，已忽略 subscript」，
 * 计划层丢掉它，用户在卡片上看到「5 个操作全部成功」。
 *
 * 这是「两个出口」的第九次。
 */

const here = dirname(fileURLToPath(import.meta.url));
// here = apps/addin/src/agent → 上一级是 src。
const srcRoot = resolve(here, "..");
/** 计划执行内核在 M2 迁到 packages/engine：warnings/verification 的落盘逻辑在那里。 */
const engineRoot = resolve(srcRoot, "../../../packages/engine/src");

function read(rel: string): string {
  return readFileSync(resolve(srcRoot, rel), "utf8");
}

describe("计划执行不能吞掉 warnings 与 verification", () => {
  const executor = readFileSync(resolve(engineRoot, "execution/planExecutor.ts"), "utf8");
  const wrapper = read("agent/planExecutor.ts");
  const card = read("ui/EditPlanCard.tsx");
  const store = [read("state/store.tsx"), read("state/slices/plan.ts")].join("\n");

  it("OperationResult 结构里带这两个字段", () => {
    const block = /export interface OperationResult \{([\s\S]*?)\n\}/.exec(executor)?.[1] ?? "";
    expect(block).toContain("warnings");
    expect(block).toContain("verification");
  });

  it("执行时真的把这两个字段写进结果", () => {
    // 不能只在类型里声明，赋值处也必须有。
    expect(executor).toMatch(/warnings:\s*result\.warnings/);
    expect(executor).toMatch(/verification:\s*result\.verification/);
  });

  it("addin 薄包装从 engine 再导出执行结果类型（界面仍拿到带 warnings 的结构）", () => {
    expect(wrapper).toMatch(/export type \{[^}]*OperationResult[^}]*\} from "@word-agent\/engine"/);
    expect(wrapper).toMatch(/export type \{[^}]*ExecutionResult[^}]*\} from "@word-agent\/engine"/);
  });

  it("计划执行状态能承载这两个字段", () => {
    expect(store).toContain("warnings?: string[]");
    expect(store).toContain("verificationFailures?: string[]");
  });

  it("计划卡片真的渲染它们（不是只存进 state）", () => {
    expect(card).toMatch(/execution\.warnings/);
    expect(card).toMatch(/execution\.verificationFailures/);
  });
});
