import { describe, expect, it } from "vitest";
import { appReducer, INITIAL_STATE, toProtocolMessages, type AppState } from "../state/store.js";
import type { EditPlan } from "@word-agent/protocol";
import { DEFAULT_BUDGET } from "@word-agent/protocol";

function plan(planHash: string): EditPlan {
  return {
    planId: "plan_1",
    documentId: "d_1",
    baseVersion: "sha256:a",
    expectedCurrentVersion: "sha256:a",
    intent: "把正文引用设为上标",
    constraints: [],
    operations: [],
    protectedRegions: [],
    protectedRegionsKnown: true,
    preconditions: [],
    postconditions: [],
    riskLevel: "medium",
    authorization: null,
    budget: DEFAULT_BUDGET,
    status: "proposed",
    planHash,
    createdAt: "2026-12-02T00:00:00.000Z",
  };
}

describe("appReducer", () => {
  it("新计划让旧授权失效（计划变化 → 必须重新确认）", () => {
    const approved = appReducer(INITIAL_STATE, { type: "plan/approve", planHash: "hash-1" });
    expect(approved.approvedPlanHash).toBe("hash-1");
    const next = appReducer(approved, { type: "plan/propose", plan: plan("hash-2") });
    expect(next.approvedPlanHash).toBeNull();
    expect(next.pendingPlan?.planHash).toBe("hash-2");
  });

  it("批准记录的是批准时的哈希", () => {
    const proposed = appReducer(INITIAL_STATE, { type: "plan/propose", plan: plan("hash-x") });
    const approved = appReducer(proposed, { type: "plan/approve", planHash: "hash-x" });
    expect(approved.approvedPlanHash).toBe("hash-x");
  });

  it("plan/clear 同时清空计划与授权", () => {
    const approved = appReducer(INITIAL_STATE, { type: "plan/approve", planHash: "h" });
    const cleared = appReducer(approved, { type: "plan/clear" });
    expect(cleared.pendingPlan).toBeNull();
    expect(cleared.approvedPlanHash).toBeNull();
  });

  it("chat/append 只追加到目标消息", () => {
    const state: AppState = {
      ...INITIAL_STATE,
      chat: [
        { id: "a", role: "assistant", content: "", streaming: true, createdAt: "" },
        { id: "b", role: "assistant", content: "keep", createdAt: "" },
      ],
    };
    const next = appReducer(state, { type: "chat/append", id: "a", text: "hi" });
    expect(next.chat[0]?.content).toBe("hi");
    expect(next.chat[1]?.content).toBe("keep");
  });

  it("chat/finish 清除 streaming 并可附带错误", () => {
    const state: AppState = {
      ...INITIAL_STATE,
      chat: [{ id: "a", role: "assistant", content: "x", streaming: true, createdAt: "" }],
    };
    const next = appReducer(state, { type: "chat/finish", id: "a", error: { code: "E", message: "m" } });
    expect(next.chat[0]?.streaming).toBe(false);
    expect(next.chat[0]?.error?.code).toBe("E");
  });

  it("trace/finish 按结果设置 ok/error 状态", () => {
    const started = appReducer(INITIAL_STATE, {
      type: "trace/start",
      entry: { id: "t1", tool: "format_text", status: "running", argumentsSummary: "", startedAt: "" },
    });
    const ok = appReducer(started, { type: "trace/finish", id: "t1", result: { ok: true }, durationMs: 12 });
    expect(ok.toolTrace[0]?.status).toBe("ok");
    expect(ok.toolTrace[0]?.durationMs).toBe(12);
    const failed = appReducer(started, {
      type: "trace/finish",
      id: "t1",
      result: { ok: false, error: { code: "PolicyDenied", message: "x", retryable: false } },
      durationMs: 5,
    });
    expect(failed.toolTrace[0]?.status).toBe("error");
  });

  it("trace/finish 可以显式指定 planned（待批准不是失败）", () => {
    /*
     * 计划里的操作在批准前没有 result。之前它走同一条路径，
     * 回退成 "Internal：无结果" 并标红——用户看到每个待批准操作都是错误，
     * 会以为计划已经失败了。
     */
    const started = appReducer(INITIAL_STATE, {
      type: "trace/start",
      entry: { id: "t1", tool: "format_text", status: "running", argumentsSummary: "", startedAt: "" },
    });
    const planned = appReducer(started, {
      type: "trace/finish",
      id: "t1",
      result: { ok: true, data: { planned: true } },
      durationMs: 0,
      status: "planned",
    });
    expect(planned.toolTrace[0]?.status).toBe("planned");
    // 显式状态优先于 result.ok 的推导
    expect(planned.toolTrace[0]?.result?.ok).toBe(true);
  });

  it("log/add 把新记录放在最前", () => {
    const base = appReducer(INITIAL_STATE, {
      type: "log/add",
      entry: { txId: "tx1", planId: "p1", status: "Created", startedAt: "", operationCount: 1, undoAvailable: false },
    });
    const next = appReducer(base, {
      type: "log/add",
      entry: { txId: "tx2", planId: "p2", status: "Created", startedAt: "", operationCount: 2, undoAvailable: false },
    });
    expect(next.operationLog.map((e) => e.txId)).toEqual(["tx2", "tx1"]);
  });

  it("log/update 只更新目标事务", () => {
    const base: AppState = {
      ...INITIAL_STATE,
      operationLog: [
        { txId: "tx1", planId: "p1", status: "Created", startedAt: "", operationCount: 1, undoAvailable: false },
        { txId: "tx2", planId: "p2", status: "Created", startedAt: "", operationCount: 1, undoAvailable: false },
      ],
    };
    const next = appReducer(base, { type: "log/update", txId: "tx1", patch: { status: "Committed" } });
    expect(next.operationLog[0]?.status).toBe("Committed");
    expect(next.operationLog[1]?.status).toBe("Created");
  });

  it("新计划清掉旧的执行结果（否则绿色结果条会挂在新计划上）", () => {
    const withResult = appReducer(INITIAL_STATE, {
      type: "plan/execution",
      patch: { status: "done", message: "已执行 3 个操作", appliedCount: 3 },
    });
    expect(withResult.planExecution?.status).toBe("done");
    const next = appReducer(withResult, { type: "plan/propose", plan: plan("hash-3") });
    expect(next.planExecution).toBeNull();
  });

  it("trace/clear 清空上一轮的工具痕迹", () => {
    const started = appReducer(INITIAL_STATE, {
      type: "trace/start",
      entry: { id: "t1", tool: "format_text", status: "running", argumentsSummary: "", startedAt: "" },
    });
    expect(started.toolTrace).toHaveLength(1);
    const cleared = appReducer(started, { type: "trace/clear" });
    expect(cleared.toolTrace).toEqual([]);
  });

  it("未知动作返回原状态", () => {
    const next = appReducer(INITIAL_STATE, { type: "unknown" } as never);
    expect(next).toBe(INITIAL_STATE);
  });
});

describe("toProtocolMessages", () => {
  it("过滤掉空内容与出错的消息", () => {
    const messages = toProtocolMessages([
      { id: "1", role: "user", content: "问题", createdAt: "" },
      { id: "2", role: "assistant", content: "", createdAt: "" },
      { id: "3", role: "assistant", content: "回答", createdAt: "", error: { code: "E", message: "m" } },
      { id: "4", role: "assistant", content: "正常回答", createdAt: "" },
    ]);
    expect(messages).toEqual([
      { role: "user", content: "问题" },
      { role: "assistant", content: "正常回答" },
    ]);
  });
});
