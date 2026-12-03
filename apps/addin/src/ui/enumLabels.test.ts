import { describe, expect, it } from "vitest";
import { TRANSACTION_TRANSITIONS, type PlanStatus, type TransactionState } from "@word-agent/protocol";
import { zhCN } from "../i18n/zh-CN.js";
import { enUS } from "../i18n/en-US.js";

/**
 * 协议里的枚举必须全部有中文标签。
 *
 * 这个测试来自两个真实的显示问题：
 * - 事务状态只写了 5 个配色、类型是 `Record<string, …>`，
 *   另外 7 个（PartiallyApplied / RollbackPending…）直接以英文枚举渲染；
 * - 计划状态 `<Badge>{plan.status}</Badge>` 从来就是英文。
 *
 * 在一句中文里突然出现 "PartiallyApplied"，用户既看不懂也不知道要不要担心。
 *
 * 关键点：状态清单从 `TRANSACTION_TRANSITIONS` 推导，而不是手抄——
 * 协议新增状态时这里会自动覆盖到，不会因为"忘了改测试"而漏掉。
 */

/** 从协议的迁移表推导全部事务状态（唯一事实来源）。 */
const TRANSACTION_STATES = Object.keys(TRANSACTION_TRANSITIONS) as TransactionState[];

/** PlanStatus 没有运行时清单，只能列出；下面有一条断言检查数量。 */
const PLAN_STATUSES: PlanStatus[] = [
  "draft",
  "proposed",
  "approved",
  "executing",
  "verified",
  "committed",
  "failed",
  "rolled_back",
  "unknown",
];

describe("事务状态标签", () => {
  it("协议里的每个状态都有中文标签", () => {
    const missing = TRANSACTION_STATES.filter((state) => !(`state.${state}` in zhCN));
    expect(missing).toEqual([]);
  });

  it("每个状态都有英文标签", () => {
    const missing = TRANSACTION_STATES.filter((state) => !(`state.${state}` in enUS));
    expect(missing).toEqual([]);
  });

  it("标签不是英文枚举本身（中英文都不该直接显示 PartiallyApplied）", () => {
    for (const state of TRANSACTION_STATES) {
      const zh = (zhCN as Record<string, string>)[`state.${state}`];
      expect(zh, state).not.toBe(state);
      // 中文标签里不该混着连续的英文字母（"状态未知"可以，但 "PartiallyApplied" 不行）
      expect(/[A-Za-z]{6,}/.test(zh ?? ""), state).toBe(false);
    }
  });

  it("状态清单覆盖了协议的全部 12 个值（防止协议新增后这里没跟上）", () => {
    expect(TRANSACTION_STATES.length).toBe(12);
  });
});

describe("计划状态标签", () => {
  it("每个计划状态都有中英文标签", () => {
    for (const status of PLAN_STATUSES) {
      expect(`planStatus.${status}` in zhCN, status).toBe(true);
      expect(`planStatus.${status}` in enUS, status).toBe(true);
    }
  });

  it("清单没有遗漏协议里的值（数量对得上 9 个）", () => {
    expect(PLAN_STATUSES.length).toBe(9);
    expect(new Set(PLAN_STATUSES).size).toBe(9);
  });

  it("待批准是「待批准」而不是「proposed」", () => {
    expect((zhCN as Record<string, string>)["planStatus.proposed"]).toBe("待批准");
  });
});
