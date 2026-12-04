import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 高风险确认的接线守卫。
 *
 * PolicyEngine 早就把 delete_range 判成"允许但需要单独确认"，
 * 而执行器**完全忽略**了这个标记：用户批准整份计划 = 删除直接执行。
 * 现在执行器会返回 requiresConfirmation，界面必须据此二次确认，
 * 并且确认后走**同一条**执行路径（不给"确认过的计划"开后门）。
 */

const here = dirname(fileURLToPath(import.meta.url));
const read = (rel: string): string => readFileSync(resolve(here, rel), "utf8");

describe("高风险操作必须经过单独确认", () => {
  const card = read("EditPlanCard.tsx");

  it("界面处理了执行器返回的 requiresConfirmation", () => {
    expect(card).toMatch(/result\.requiresConfirmation/);
  });

  it("确认前不会写操作记录（此时一个字节都没写）", () => {
    // 高风险分支必须在 dispatch log/add 之前 return。
    const gate = card.indexOf("result.requiresConfirmation && result.requiresConfirmation.length > 0");
    const logAdd = card.indexOf('type: "log/add"');
    expect(gate).toBeGreaterThan(-1);
    expect(logAdd).toBeGreaterThan(-1);
    expect(gate).toBeLessThan(logAdd);
  });

  it("确认后带着 confirmedOperationIds 重跑同一条执行路径", () => {
    expect(card).toMatch(/confirmedOperationIds/);
    // 不允许为"已确认"另开一条绕过校验的执行分支。
    expect(card).not.toMatch(/executePlanUnchecked|bypassPolicy/);
  });

  it("用户拒绝确认时不执行，并如实说明文档未被修改", () => {
    expect(card).toMatch(/plan\.highRiskCancelled/);
  });

  it("确认对话框里列出了解析后的目标（用户要能核对删的是哪儿）", () => {
    expect(card).toMatch(/plan\.highRiskItem/);
    expect(card).toMatch(/item\.targets/);
  });
});
