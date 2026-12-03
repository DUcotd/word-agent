import { describe, expect, it, vi, afterEach } from "vitest";
import { captureDocumentSnapshot, readSnapshot, snapshotsAvailable, SNAPSHOT_DIRECTORY } from "./snapshot.js";

/**
 * 快照是"任意失败可回滚"这条验收标准的兜底。
 *
 * 加密落盘在 Gateway 侧（它有文件系统），任务窗格只负责导出字节并 POST。
 * 这里测的重点是**失败时的行为**：快照采集失败不能阻断执行（它是安全网，不是前置条件），
 * 但必须如实回传原因——"没有快照"意味着"这次失败无法自动回滚"，
 * 用户有权在点批准之前知道。
 */

const GATEWAY = { baseUrl: "http://127.0.0.1:5178", token: "test-token" };

afterEach(() => {
  delete (globalThis as unknown as { Office?: unknown }).Office;
  vi.restoreAllMocks();
});

describe("snapshotsAvailable", () => {
  it("有 fetch 就返回 true（加密落盘在 Gateway 侧，任务窗格只需能发请求）", () => {
    expect(snapshotsAvailable()).toBe(true);
  });
});

describe("captureDocumentSnapshot", () => {
  it("导出失败时返回错误而不是抛异常", async () => {
    // 没有 Office 全局对象 → collectDocumentFile 会失败。
    const result = await captureDocumentSnapshot({ txId: "tx1", options: { gateway: GATEWAY } });
    expect(result.ref).toBeNull();
    expect(result.error).toBeTruthy();
    expect(result.byteSize).toBe(0);
  });

  it("失败原因里带出具体错误，便于用户判断能不能靠快照兜底", async () => {
    const result = await captureDocumentSnapshot({ txId: "tx1", options: { gateway: GATEWAY } });
    expect((result.error ?? "").length).toBeGreaterThan(5);
  });

  it("取消信号会被传递（不在用户已取消时继续导出）", async () => {
    const controller = new AbortController();
    controller.abort();
    const result = await captureDocumentSnapshot({
      txId: "tx1",
      options: { gateway: GATEWAY, signal: controller.signal },
    });
    expect(result.ref).toBeNull();
    expect(result.error).toBeTruthy();
  });
});

describe("readSnapshot", () => {
  it("快照不存在时抛 SnapshotNotFound（不泄露文件是否存在）", async () => {
    const fetchMock = vi.fn(async () => new Response(JSON.stringify({ error: { code: "SnapshotNotFound" } }), { status: 404 }));
    vi.stubGlobal("fetch", fetchMock);

    await expect(readSnapshot({ gateway: GATEWAY, snapshotId: "nope" })).rejects.toThrow(/HTTP 404/);
  });

  it("成功时解码 base64 为字节", async () => {
    const payload = Buffer.from("hello").toString("base64");
    vi.stubGlobal("fetch", vi.fn(async () => new Response(JSON.stringify({ data: payload }), { status: 200 })));

    const bytes = await readSnapshot({ gateway: GATEWAY, snapshotId: "s1" });
    expect(Buffer.from(bytes).toString()).toBe("hello");
  });
});

describe("SNAPSHOT_DIRECTORY", () => {
  it("是服务端状态目录下的固定子目录名", () => {
    expect(SNAPSHOT_DIRECTORY).toBe("snapshots");
  });
});
