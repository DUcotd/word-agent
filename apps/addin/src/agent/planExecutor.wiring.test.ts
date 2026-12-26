/**
 * planExecutor 薄包装的运行时端口接线证据（M2）。
 *
 * 真实的 executeTool / undoDocument / getToolSpec 已由 planExecutor.test.ts 与 rollback.test.ts 覆盖；
 * 这里只 mock ../office/snapshot.js，验证包装层确实把 captureSnapshot 端口注入给了引擎：
 * 入参转换（(ctx,{txId,signal}) → captureDocumentSnapshot({txId,options:{gateway,signal}})）、
 * 返回转换（{ref,error} 交给引擎写进 snapshotId 与恢复提示）、以及引擎的启用条件（dryRun、
 * persistSnapshots=false 时不调用）都通过这份包装生效。
 */
import { beforeEach, describe, expect, it, vi } from "vitest";
import { approvePlan, buildEditPlan } from "@word-agent/engine";
import type { ToolSpec } from "@word-agent/protocol";

const mocks = vi.hoisted(() => ({ captureDocumentSnapshot: vi.fn() }));
vi.mock("../office/snapshot.js", () => ({ captureDocumentSnapshot: mocks.captureDocumentSnapshot }));

import { executePlan } from "./planExecutor.js";
import type { ToolExecutionContext } from "./toolExecutor.js";

/** 引擎只读取 snapshotId；完整 SnapshotRef 字段由 Gateway 决定，测试里用最小形状。 */
const SNAPSHOT_REF = { snapshotId: "snap_12345678" };

const WRITE_SPEC: ToolSpec = {
  name: "fake_write",
  version: "1.0.0",
  description: "测试写工具",
  inputSchema: { type: "object" },
  requires: [],
  sideEffect: "write",
  supportsDryRun: true,
  riskLevel: "low",
};

function approvedPlan() {
  const built = buildEditPlan({
    documentId: "d1",
    baseVersion: "v1",
    expectedCurrentVersion: "v1",
    intent: "快照端口接线",
    calls: [{ id: "c1", name: "fake_write", arguments: "{}" }],
    specs: new Map([[WRITE_SPEC.name, WRITE_SPEC]]),
    protectedRegionsKnown: true,
  });
  return approvePlan(built);
}

const SESSION = {
  sessionId: "s1",
  officeDocumentId: "d1",
  documentHash: "v1",
  baseVersion: "v1",
  expectedCurrentVersion: "v1",
  observedVersion: "v1",
  fullName: "t.docx",
  readOnly: false,
  lastValidatedAt: "2026-12-03T00:00:00Z",
};

function ctx(overrides: Partial<ToolExecutionContext> = {}): ToolExecutionContext {
  return {
    sessionTracker: { refresh: async () => ({}), current: SESSION } as never,
    host: { host: "Word", platform: "PC", officeVersion: "16.0", fullName: "t.docx", readOnly: false } as never,
    capabilities: null,
    index: null,
    writeAllowed: true,
    snapshot: { baseUrl: "http://127.0.0.1:5178", token: "gw-token" },
    ...overrides,
  };
}

describe("planExecutor 薄包装注入的 captureSnapshot 运行时生效", () => {
  beforeEach(() => {
    mocks.captureDocumentSnapshot.mockReset();
  });

  it("把引擎的 (ctx, {txId, signal}) 转成 captureDocumentSnapshot({txId, options:{gateway, signal}})，并把 ref 交回引擎", async () => {
    mocks.captureDocumentSnapshot.mockResolvedValue({ ref: SNAPSHOT_REF, error: null, byteSize: 42 });
    const approved = approvedPlan();
    const signal = new AbortController().signal;
    const context = ctx({ signal });

    const result = await executePlan(approved, context);

    expect(mocks.captureDocumentSnapshot).toHaveBeenCalledTimes(1);
    expect(mocks.captureDocumentSnapshot).toHaveBeenCalledWith({
      txId: approved.planId,
      options: { gateway: context.snapshot, signal },
    });
    expect(result.snapshotId).toBe(SNAPSHOT_REF.snapshotId);
    // fake_write 在真实工具表里不存在：失败提示里仍带着快照号，说明 ref 真的回到了内核。
    expect(result.message).toContain("snap_123");
    expect(result.message).toContain("恢复到执行前");
  });

  it("采集失败时把 error 原样交给引擎写进恢复提示（不伪装成有快照）", async () => {
    mocks.captureDocumentSnapshot.mockResolvedValue({ ref: null, error: "Gateway 拒绝了快照（HTTP 500）", byteSize: 0 });
    const result = await executePlan(approvedPlan(), ctx());

    expect(mocks.captureDocumentSnapshot).toHaveBeenCalledTimes(1);
    expect(result.snapshotId).toBeNull();
    expect(result.message).toContain("Gateway 拒绝了快照（HTTP 500）");
  });

  it("persistSnapshots=false 时引擎不调用采集端口（薄包装原样转发 ctx 的隐私开关）", async () => {
    mocks.captureDocumentSnapshot.mockResolvedValue({ ref: SNAPSHOT_REF, error: null, byteSize: 42 });
    const result = await executePlan(approvedPlan(), ctx({ persistSnapshots: false }));

    expect(mocks.captureDocumentSnapshot).not.toHaveBeenCalled();
    expect(result.snapshotId).toBeNull();
    expect(result.message).toContain("持久化快照");
  });

  it("试运行（dryRun）不采集快照，也不写文档", async () => {
    mocks.captureDocumentSnapshot.mockResolvedValue({ ref: SNAPSHOT_REF, error: null, byteSize: 42 });
    const result = await executePlan(approvedPlan(), ctx(), { dryRun: true });

    expect(mocks.captureDocumentSnapshot).not.toHaveBeenCalled();
    expect(result.snapshotId ?? null).toBeNull();
  });
});
